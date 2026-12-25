{ Writing text into a file: letters of the fonts of this computer are taken along as a small font
  of their own, so that the text looks the same everywhere and can be searched. Also how text is
  broken into lines, and the operators that draw it. }
unit Office.Pdf.Embed;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.Pdf.Objects, Office.Pdf.Raster, Office.Pdf.SysFonts;

type
  { Letters of one font file that are used }
  TPdfSubset = class
  private
    FFace: TFontFace;
    FGlyphs: array of Integer;
    FTexts: array of string;
    FWidths: array of Integer;
    FIsBold, FIsItalic: Boolean;
    function CidOf(Glyph: Integer; const Text: string): Integer;
    function CffData(const FontName: string): TBytes;
    function Charstring(Glyph, Width: Integer): string;
    function Build(Pdf: TPdfFile; IsLoose: Boolean): TPdfObj;
  public
    { In the resources }
    Name: string;
  end;

  { Letters that follow each other with the same font }
  TPdfTextRun = record
    Subset: TPdfSubset;
    Bytes: string;
    { In parts of the size }
    Width: Double;
  end;

  TPdfLaidLine = record
    Text: string;
    Runs: array of TPdfTextRun;
    Width: Double;
    { The line ends here because there was no more room. }
    IsBroken: Boolean;
  end;
  TPdfLaidLines = array of TPdfLaidLine;

  TPdfWriter = class
  private
    FPdf: TPdfFile;
    FFamily: string;
    FStyle: TFontStyleOf;
    FSubsets: TFPObjectList;
    FMain: TFontFace;
    function SubsetFor(Code: LongWord; out Glyph: Integer): TPdfSubset;
  public
    { Prefix goes in front of the names in the resources. }
    Prefix: string;
    { For something that is only shown: its objects get no numbers in the file. }
    IsLoose: Boolean;
    constructor Create(APdf: TPdfFile; const Family: string; IsBold, IsItalic: Boolean);
    destructor Destroy; override;
    { Of the main font, in parts of the size }
    function Ascent: Double;
    function Descent: Double;
    function WidthOf(const Text: string): Double;
    { One line for each line of the text, and more when they are wider than this. 0 is any width. }
    function Lay(const Text: string; MaxWidth: Double = 0): TPdfLaidLines;
    { The operators for a line, between BT and ET, from where the text is }
    function Show(const Line: TPdfLaidLine; Size: Double): string;
    { All lines, with the upper left corner at 0. Align is 0, 1 or 2. }
    function Block(const Lines: TPdfLaidLines; Size, LineHeight, Width: Double; Align: Integer;
      Color: TRgba): string;
    { Puts the fonts into the dictionary of fonts. Nothing more can be written after it. }
    procedure Finish(Fonts: TPdfObj);
  end;

{ Operators }
function PdfNumbers(const Values: array of Double): string;
function PdfColorOps(Color: TRgba; IsStroke: Boolean): string;
function PdfHex(const Bytes: string): string;
function PdfPathOps(const Path: TPdfPath): string;

implementation

uses
  Math, Office.Pdf.Names, Office.Pdf.Crypt;

function PdfNumbers(const Values: array of Double): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Values) do
    Result := Result + PdfNumber(Values[I]) + ' ';
end;

function PdfColorOps(Color: TRgba; IsStroke: Boolean): string;
var
  R, G, B: Double;
begin
  R := (Color and $FF) / 255;
  G := (Color shr 8 and $FF) / 255;
  B := (Color shr 16 and $FF) / 255;
  Result := PdfNumbers([R, G, B]);
  if IsStroke then
    Result := Result + 'RG'#10
  else
    Result := Result + 'rg'#10;
end;

function PdfHex(const Bytes: string): string;
const
  Digits: array[0..15] of AnsiChar = '0123456789ABCDEF';
var
  I: Integer;
begin
  SetLength(Result, Length(Bytes) * 2 + 2);
  Result[1] := '<';
  for I := 1 to Length(Bytes) do
  begin
    Result[I * 2] := Digits[Ord(Bytes[I]) shr 4];
    Result[I * 2 + 1] := Digits[Ord(Bytes[I]) and 15];
  end;
  Result[Length(Result)] := '>';
end;

function PdfPathOps(const Path: TPdfPath): string;
var
  I, P: Integer;
  B: TStringBuilder;
begin
  B := TStringBuilder.Create;
  try
    P := 0;
    for I := 0 to Path.VerbCount - 1 do
      case Path.Verbs[I] of
        pvMove, pvLine:
          begin
            B.Append(PdfNumbers([Path.Points[P], Path.Points[P + 1]]));
            if Path.Verbs[I] = pvMove then
              B.Append('m'#10)
            else
              B.Append('l'#10);
            Inc(P, 2);
          end;
        pvCurve:
          begin
            B.Append(PdfNumbers([Path.Points[P], Path.Points[P + 1], Path.Points[P + 2],
              Path.Points[P + 3], Path.Points[P + 4], Path.Points[P + 5]]));
            B.Append('c'#10);
            Inc(P, 6);
          end;
        pvClose: B.Append('h'#10);
      end;
    Result := B.ToString;
  finally
    B.Free;
  end;
end;

{ TPdfSubset }

function TPdfSubset.CidOf(Glyph: Integer; const Text: string): Integer;
var
  I: Integer;
begin
  for I := 0 to High(FGlyphs) do
    if (FGlyphs[I] = Glyph) and (FTexts[I] = Text) then Exit(I + 1);
  Result := Length(FGlyphs) + 1;
  SetLength(FGlyphs, Result);
  SetLength(FTexts, Result);
  SetLength(FWidths, Result);
  FGlyphs[Result - 1] := Glyph;
  FTexts[Result - 1] := Text;
  FWidths[Result - 1] := Round(Max(0, FFace.Font.Advance(Glyph)) * 1000);
end;

{ A number in a program for a glyph }
function GlyphNumber(Value: Integer): string;
begin
  if (Value >= -107) and (Value <= 107) then
    Result := AnsiChar(Value + 139)
  else if (Value >= 108) and (Value <= 1131) then
    Result := AnsiChar((Value - 108) shr 8 + 247) + AnsiChar((Value - 108) and 255)
  else if (Value >= -1131) and (Value <= -108) then
    Result := AnsiChar((-Value - 108) shr 8 + 251) + AnsiChar((-Value - 108) and 255)
  else
  begin
    Value := EnsureRange(Value, -32768, 32767);
    Result := #28 + AnsiChar(Value shr 8 and 255) + AnsiChar(Value and 255);
  end;
end;

function TPdfSubset.Charstring(Glyph, Width: Integer): string;
var
  Path, Own: TPdfPath;
  M: TPdfMatrix;
  I, P, X, Y: Integer;
  B: TStringBuilder;

  procedure Go(Count: Integer);
  var
    K, NX, NY: Integer;
  begin
    for K := 0 to Count - 1 do
    begin
      NX := Round(Path.Points[P + K * 2] * 1000);
      NY := Round(Path.Points[P + K * 2 + 1] * 1000);
      B.Append(GlyphNumber(NX - X));
      B.Append(GlyphNumber(NY - Y));
      X := NX;
      Y := NY;
    end;
    Inc(P, Count * 2);
  end;

begin
  Own := Default(TPdfPath);
  Path := Default(TPdfPath);
  if Glyph >= 0 then
    FFace.Font.Outline(Glyph, Own);
  M := UnitMatrix;
  if FIsItalic and not FFace.IsItalic then
    M.C := 0.2;
  Path.Append(Own, M);
  { Fonts without bold letters get thicker ones, as on the screen. }
  if FIsBold and (FFace.Weight < 600) then
  begin
    M.E := 0.025;
    Path.Append(Own, M);
  end;
  B := TStringBuilder.Create;
  try
    B.Append(GlyphNumber(Width));
    P := 0;
    X := 0;
    Y := 0;
    for I := 0 to Path.VerbCount - 1 do
      case Path.Verbs[I] of
        pvMove:
          begin
            Go(1);
            B.Append(#21);
          end;
        pvLine:
          begin
            Go(1);
            B.Append(#5);
          end;
        pvCurve:
          begin
            Go(3);
            B.Append(#8);
          end;
        pvClose: ;
      end;
    B.Append(#14);
    Result := B.ToString;
  finally
    B.Free;
  end;
end;

function CffIndex(const Items: array of string): string;
var
  I, At, Size: Integer;
begin
  if Length(Items) = 0 then Exit(#0#0);
  Size := 1;
  for I := 0 to High(Items) do
    Inc(Size, Length(Items[I]));
  SetLength(Result, 3 + (Length(Items) + 1) * 4);
  Result[1] := AnsiChar(Length(Items) shr 8);
  Result[2] := AnsiChar(Length(Items) and 255);
  Result[3] := #4;
  At := 1;
  for I := 0 to Length(Items) do
  begin
    Result[4 + I * 4] := AnsiChar(At shr 24 and 255);
    Result[5 + I * 4] := AnsiChar(At shr 16 and 255);
    Result[6 + I * 4] := AnsiChar(At shr 8 and 255);
    Result[7 + I * 4] := AnsiChar(At and 255);
    if I < Length(Items) then
      Inc(At, Length(Items[I]));
  end;
  Size := Length(Result);
  SetLength(Result, Size + At - 1);
  Inc(Size);
  for I := 0 to High(Items) do
    if Items[I] <> '' then
    begin
      Move(Items[I][1], Result[Size], Length(Items[I]));
      Inc(Size, Length(Items[I]));
    end;
end;

{ A number in a dictionary, always as long as any other so that places can be worked out }
function CffNumber(Value: Integer): string;
begin
  Result := #29 + AnsiChar(Value shr 24 and 255) + AnsiChar(Value shr 16 and 255) +
    AnsiChar(Value shr 8 and 255) + AnsiChar(Value and 255);
end;

function CffWord(Value: Integer): string;
begin
  Result := AnsiChar(Value shr 8 and 255) + AnsiChar(Value and 255);
end;

function TPdfSubset.CffData(const FontName: string): TBytes;
var
  Head, Strings, Charset, Select, Chars, FontDict, Text: string;
  Programs: array of string;
  I, N, At, AtSelect, AtChars, AtFonts: Integer;

  function Top: string;
  begin
    Result := CffNumber(391) + CffNumber(392) + CffNumber(0) + #12#30 +
      CffNumber(-500) + CffNumber(-500) + CffNumber(2000) + CffNumber(1500) + #5 +
      CffNumber(N) + #12#34 + CffNumber(At) + #15 + CffNumber(AtSelect) + #12#37 +
      CffNumber(AtChars) + #17 + CffNumber(AtFonts) + #12#36;
  end;

begin
  N := Length(FGlyphs) + 1;
  SetLength(Programs, N);
  Programs[0] := Charstring(-1, 500);
  for I := 1 to N - 1 do
    Programs[I] := Charstring(FGlyphs[I - 1], FWidths[I - 1]);
  Strings := CffIndex(['Adobe', 'Identity']) + CffIndex([]);
  Charset := #2 + CffWord(1) + CffWord(N - 2);
  Select := #3 + CffWord(1) + CffWord(0) + #0 + CffWord(N);
  Chars := CffIndex(Programs);
  Head := #1#0#4#4 + CffIndex([FontName]);
  At := 0;
  AtSelect := 0;
  AtChars := 0;
  AtFonts := 0;
  At := Length(Head) + Length(CffIndex([Top])) + Length(Strings);
  AtSelect := At + Length(Charset);
  AtChars := AtSelect + Length(Select);
  AtFonts := AtChars + Length(Chars);
  FontDict := CffIndex([CffNumber(0) + CffNumber(0) + #18]);
  Text := Head + CffIndex([Top]) + Strings + Charset + Select + Chars + FontDict;
  Result := TextToBytes(Text);
end;

function TPdfSubset.Build(Pdf: TPdfFile; IsLoose: Boolean): TPdfObj;
var
  Font, Desc, Data, List, Info: TPdfObj;
  I: Integer;
  FontName, Map: string;
  Wide: UnicodeString;
  K: Integer;

  function Numbered(Obj: TPdfObj): TPdfObj;
  begin
    if IsLoose then
      Result := Obj
    else
      Result := Pdf.AddObject(Obj);
  end;

begin
  FontName := '';
  for I := 1 to 6 do
    FontName := FontName + AnsiChar(65 + Random(26));
  FontName := FontName + '+';
  for I := 1 to Length(FFace.Title) do
    if FFace.Title[I] in ['A'..'Z', 'a'..'z', '0'..'9', '-'] then
      FontName := FontName + FFace.Title[I];
  if Length(FontName) = 7 then
    FontName := FontName + 'Font';
  if FIsBold then
    FontName := FontName + '-Bold';
  Data := Pdf.NewStream(CffData(FontName));
  Data.PutName('Subtype', 'CIDFontType0C');
  Desc := Pdf.NewDict('FontDescriptor');
  Desc.PutName('FontName', FontName);
  Desc.PutInt('Flags', 4 + 64 * Ord(FIsItalic));
  Desc.Put('FontBBox', Pdf.NewNumbers([-500, -500, 2000, 1500]));
  Desc.PutInt('ItalicAngle', -12 * Ord(FIsItalic));
  Desc.PutInt('Ascent', Round(FFace.Font.Ascent * 1000));
  Desc.PutInt('Descent', Round(FFace.Font.Descent * 1000));
  Desc.PutInt('CapHeight', 700);
  Desc.PutInt('StemV', 80 + 60 * Ord(FIsBold));
  Desc.Put('FontFile3', Numbered(Data));
  Font := Pdf.NewDict('Font');
  Font.PutName('Subtype', 'CIDFontType0');
  Font.PutName('BaseFont', FontName);
  Info := Pdf.NewDict;
  Info.Put('Registry', Pdf.NewString('Adobe'));
  Info.Put('Ordering', Pdf.NewString('Identity'));
  Info.PutInt('Supplement', 0);
  Font.Put('CIDSystemInfo', Info);
  Font.Put('FontDescriptor', Numbered(Desc));
  Font.PutInt('DW', 1000);
  List := Pdf.NewArray;
  List.Add(Pdf.NewInt(1));
  List.Add(Pdf.NewArray);
  for I := 0 to High(FWidths) do
    List[1].Add(Pdf.NewInt(FWidths[I]));
  Font.Put('W', List);
  Map := '/CIDInit /ProcSet findresource begin'#10'12 dict begin'#10'begincmap'#10 +
    '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def'#10 +
    '/CMapName /Adobe-Identity-UCS def'#10'/CMapType 2 def'#10 +
    '1 begincodespacerange'#10'<0000> <FFFF>'#10'endcodespacerange'#10;
  for I := 0 to High(FTexts) do
  begin
    if I mod 100 = 0 then
      Map := Map + IntToStr(Min(100, Length(FTexts) - I)) + ' beginbfchar'#10;
    Map := Map + '<' + IntToHex(I + 1, 4) + '> <';
    Wide := UTF8Decode(FTexts[I]);
    for K := 1 to Length(Wide) do
      Map := Map + IntToHex(Ord(Wide[K]), 4);
    Map := Map + '>'#10;
    if (I mod 100 = 99) or (I = High(FTexts)) then
      Map := Map + 'endbfchar'#10;
  end;
  Map := Map + 'endcmap'#10'CMapName currentdict /CMap defineresource pop'#10'end'#10'end'#10;
  Result := Pdf.NewDict('Font');
  Result.PutName('Subtype', 'Type0');
  Result.PutName('BaseFont', FontName);
  Result.PutName('Encoding', 'Identity-H');
  List := Pdf.NewArray;
  List.Add(Numbered(Font));
  Result.Put('DescendantFonts', List);
  Result.Put('ToUnicode', Numbered(Pdf.NewStream(TextToBytes(Map))));
  Result := Numbered(Result);
end;

{ TPdfWriter }

constructor TPdfWriter.Create(APdf: TPdfFile; const Family: string; IsBold, IsItalic: Boolean);
begin
  inherited Create;
  FPdf := APdf;
  FFamily := Family;
  FStyle.IsBold := IsBold;
  FStyle.IsItalic := IsItalic;
  FSubsets := TFPObjectList.Create(True);
  Prefix := 'AO';
  FMain := FindFace(Family, IsBold, IsItalic);
  if (FMain = nil) or (FMain.Font = nil) then
    FMain := FaceFor(Family, FStyle, Ord('a'));
end;

destructor TPdfWriter.Destroy;
begin
  FSubsets.Free;
  inherited;
end;

function TPdfWriter.Ascent: Double;
begin
  Result := 0.88;
  if (FMain <> nil) and (FMain.Font <> nil) and (FMain.Font.Ascent > 0.3) then
    Result := Min(FMain.Font.Ascent, 1.2);
end;

function TPdfWriter.Descent: Double;
begin
  Result := -0.12;
  if (FMain <> nil) and (FMain.Font <> nil) and (FMain.Font.Descent < -0.05) then
    Result := Max(FMain.Font.Descent, -0.5);
end;

function TPdfWriter.SubsetFor(Code: LongWord; out Glyph: Integer): TPdfSubset;
var
  Face: TFontFace;
  I: Integer;
begin
  Face := FMain;
  Glyph := 0;
  if (Face <> nil) and (Face.Font <> nil) then
    Glyph := Face.Font.GlyphOfUnicode(Code);
  if Glyph <= 0 then
  begin
    { One that is used already is better than yet another. }
    for I := 0 to FSubsets.Count - 1 do
    begin
      Result := TPdfSubset(FSubsets[I]);
      Glyph := Result.FFace.Font.GlyphOfUnicode(Code);
      if Glyph > 0 then Exit;
    end;
    Face := FaceFor(FFamily, FStyle, Code);
    if (Face <> nil) and (Face.Font <> nil) then
      Glyph := Face.Font.GlyphOfUnicode(Code);
    if (Glyph <= 0) and (FMain <> nil) and (FMain.Font <> nil) then
    begin
      Face := FMain;
      Glyph := 0;
    end;
  end;
  if (Face = nil) or (Face.Font = nil) then Exit(nil);
  for I := 0 to FSubsets.Count - 1 do
    if TPdfSubset(FSubsets[I]).FFace = Face then Exit(TPdfSubset(FSubsets[I]));
  Result := TPdfSubset.Create;
  Result.FFace := Face;
  Result.FIsBold := FStyle.IsBold;
  Result.FIsItalic := FStyle.IsItalic;
  Result.Name := Prefix + IntToStr(FSubsets.Count + 1);
  FSubsets.Add(Result);
end;

function TPdfWriter.WidthOf(const Text: string): Double;
var
  P, Glyph: Integer;
  Subset: TPdfSubset;
begin
  Result := 0;
  P := 1;
  while P <= Length(Text) do
  begin
    Subset := SubsetFor(NextCode(Text, P), Glyph);
    if Subset <> nil then
      Result := Result + Round(Max(0, Subset.FFace.Font.Advance(Glyph)) * 1000) / 1000;
  end;
end;

{ Letters that a line may end behind without a space }
function BreaksAnywhere(Code: LongWord): Boolean;
begin
  Result := (Code >= $2E80) and (Code < $A000) or (Code >= $AC00) and (Code < $D7A4) or
    (Code >= $20000) and (Code < $30000);
end;

{ Signs that no line begins with }
function StaysBehind(Code: LongWord): Boolean;
begin
  if Code < 128 then
    Result := AnsiChar(Code) in ['.', ',', '!', '?', ')', ']', '}', ':', ';', '%']
  else
    Result := (Code = $3001) or (Code = $3002) or (Code = $2019) or (Code = $201D) or
      (Code = $300D) or (Code = $300F) or (Code = $FF0C) or (Code = $FF0E) or (Code = $FF09);
end;

function TPdfWriter.Lay(const Text: string; MaxWidth: Double): TPdfLaidLines;
var
  Lines: TStringList;
  I, P, From, Space, Before, Glyph, Next: Integer;
  Line, Part: string;
  Width, W: Double;
  Subset: TPdfSubset;
  Code: LongWord;

  procedure Put(const S: string; IsBroken: Boolean);
  var
    L: TPdfLaidLine;
    At, From_, Cid: Integer;
    C: LongWord;
    Font: TPdfSubset;
  begin
    L := Default(TPdfLaidLine);
    L.Text := S;
    L.IsBroken := IsBroken;
    At := 1;
    while At <= Length(S) do
    begin
      From_ := At;
      C := NextCode(S, At);
      Font := SubsetFor(C, Glyph);
      if Font = nil then Continue;
      Cid := Font.CidOf(Glyph, Copy(S, From_, At - From_));
      if (L.Runs = nil) or (L.Runs[High(L.Runs)].Subset <> Font) then
      begin
        SetLength(L.Runs, Length(L.Runs) + 1);
        L.Runs[High(L.Runs)].Subset := Font;
      end;
      with L.Runs[High(L.Runs)] do
      begin
        Bytes := Bytes + AnsiChar(Cid shr 8) + AnsiChar(Cid and 255);
        Width := Width + Font.FWidths[Cid - 1] / 1000;
      end;
      L.Width := L.Width + Font.FWidths[Cid - 1] / 1000;
    end;
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := L;
  end;

begin
  Result := nil;
  Lines := TStringList.Create;
  try
    Lines.Text := Text;
    if (Text = '') or (Text[Length(Text)] = #10) then
      Lines.Add('');
    for I := 0 to Lines.Count - 1 do
    begin
      Line := StringReplace(Lines[I], #9, '    ', [rfReplaceAll]);
      From := 1;
      P := 1;
      Space := 0;
      Width := 0;
      while (MaxWidth > 0) and (P <= Length(Line)) do
      begin
        Before := P;
        Code := NextCode(Line, P);
        Subset := SubsetFor(Code, Glyph);
        W := 0;
        if Subset <> nil then
          W := Max(0, Subset.FFace.Font.Advance(Glyph));
        if (Width + W > MaxWidth + 1E-6) and (Before > From) and (Code <> 32) then
        begin
          if BreaksAnywhere(Code) or (Space <= From) then
            Space := Before;
          Part := Copy(Line, From, Space - From);
          Put(TrimRight(Part), True);
          From := Space;
          P := Space;
          Space := 0;
          Width := 0;
          Continue;
        end;
        { There is a place before every letter of these scripts. }
        if BreaksAnywhere(Code) and (Before > From) then
          Space := Before;
        Width := Width + W;
        { Behind them too, for a word of Latin letters, but not for a sign that belongs to them }
        if BreaksAnywhere(Code) and (P <= Length(Line)) then
        begin
          Next := P;
          if not StaysBehind(NextCode(Line, Next)) then
            Space := P;
        end;
        if (Code = 32) or (Code = Ord('-')) then
          Space := P;
      end;
      Put(Copy(Line, From, MaxInt), False);
    end;
  finally
    Lines.Free;
  end;
end;

function TPdfWriter.Show(const Line: TPdfLaidLine; Size: Double): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Line.Runs) do
    Result := Result + '/' + Line.Runs[I].Subset.Name + ' ' + PdfNumber(Size) + ' Tf ' +
      PdfHex(Line.Runs[I].Bytes) + ' Tj'#10;
end;

function TPdfWriter.Block(const Lines: TPdfLaidLines; Size, LineHeight, Width: Double;
  Align: Integer; Color: TRgba): string;
var
  I: Integer;
  X, Y, LastX, LastY: Double;
begin
  Result := 'BT'#10 + PdfColorOps(Color, False);
  LastX := 0;
  LastY := 0;
  for I := 0 to High(Lines) do
  begin
    X := (Width - Lines[I].Width * Size) * Align / 2;
    Y := -(I * LineHeight + (LineHeight - (Ascent - Descent) * Size) / 2 + Ascent * Size);
    Result := Result + PdfNumbers([X - LastX, Y - LastY]) + 'Td'#10 + Show(Lines[I], Size);
    LastX := X;
    LastY := Y;
  end;
  Result := Result + 'ET'#10;
end;

procedure TPdfWriter.Finish(Fonts: TPdfObj);
var
  I: Integer;
begin
  for I := 0 to FSubsets.Count - 1 do
    with TPdfSubset(FSubsets[I]) do
      if FGlyphs <> nil then
        Fonts.Put(Name, Build(FPdf, IsLoose));
end;

initialization
  Randomize;
end.
