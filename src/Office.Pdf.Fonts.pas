{ The fonts of a PDF file: which characters the bytes of a text are, how wide they are, what they
  look like, and which letters they stand for. }
unit Office.Pdf.Fonts;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.Pdf.Objects, Office.Pdf.Raster, Office.Pdf.Glyphs,
  Office.Pdf.CMaps, Office.Pdf.SysFonts;

type
  { One character of a font. Lengths are in parts of the size. }
  TPdfGlyph = class
  public
    Code: LongWord;
    Size: Integer;
    Cid: Integer;
    Width: Double;
    { For lines from top to bottom: how far down the next one is, and where the middle is }
    Down, MiddleX, MiddleY: Double;
    { In UTF-8. Empty when it is not known. }
    Text: string;
    Path: TPdfPath;
    { For fonts whose characters are drawn by the page itself }
    Proc: TPdfObj;
    { A single byte with the number 32, which the space between words is added to }
    IsWordSpace: Boolean;
    { The font only has a sign for letters that it lacks. }
    IsMissing: Boolean;
  end;

  TPdfFont = class
  private
    FFile: TPdfFile;
    FGlyphs: TFPHashList;
    FList: TFPObjectList;
    FEmbedded: TGlyphFont;
    FCMap, FUnicode: TPdfCMap;
    FNames: array[0..255] of string;
    FHasNames, FUsesNames: Boolean;
    FWidths: TFPHashList;
    FDefaultWidth: Double;
    FHasDefault: Boolean;
    FDowns: TFPHashList;
    FDownDefault: array[0..1] of Double;
    FCollection: string;
    FGlyphMap: TBytes;
    FHasGlyphMap: Boolean;
    FStandard: string;
    FFlags: Integer;
    procedure ReadSimple;
    procedure ReadCid;
    procedure ReadDescriptor(Desc: TPdfObj);
    function MakeGlyph(Code: LongWord; Size: Integer): TPdfGlyph;
    procedure SetSimple(G: TPdfGlyph);
    procedure SetCid(G: TPdfGlyph);
    procedure Substitute(G: TPdfGlyph; Code: LongWord; HasWidth: Boolean; ByGlyph: Integer = 0);
  public
    Dict: TPdfObj;
    { Without the mark of a part }
    Name: string;
    IsCid, IsType3, IsVertical: Boolean;
    Style: TFontStyleOf;
    Ascent, Descent: Double;
    { For Type 3 }
    Matrix: TPdfMatrix;
    constructor Create(ADict: TPdfObj);
    destructor Destroy; override;
    { The next character of a text }
    function Next(const Text: string; var Pos: Integer): TPdfGlyph;
    function GlyphOf(Code: LongWord; Size: Integer): TPdfGlyph;
    { The bytes for a letter, or nothing when the font does not have it }
    function BytesFor(const Letter: string): string;
    function IsEmbedded: Boolean;
  end;

implementation

uses
  Math, Office.Pdf.Names;

constructor TPdfFont.Create(ADict: TPdfObj);
var
  Kind: string;
begin
  inherited Create;
  Dict := ADict;
  FFile := ADict.Owner;
  FGlyphs := TFPHashList.Create;
  FList := TFPObjectList.Create(True);
  Matrix := Office.Pdf.Raster.Matrix(0.001, 0, 0, 0.001, 0, 0);
  Name := Dict.Get('BaseFont').Str;
  if (Length(Name) > 7) and (Name[7] = '+') then
    System.Delete(Name, 1, 7);
  Ascent := 0.8;
  Descent := -0.2;
  Kind := Dict.Get('Subtype').Str;
  IsType3 := Kind = 'Type3';
  IsCid := Kind = 'Type0';
  FUnicode := TPdfCMap.OfUnicodeMap(Dict.Get('ToUnicode'));
  if IsCid then
    ReadCid
  else
    ReadSimple;
end;

destructor TPdfFont.Destroy;
begin
  FEmbedded.Free;
  FCMap.Free;
  FUnicode.Free;
  FWidths.Free;
  FDowns.Free;
  FGlyphs.Free;
  FList.Free;
  inherited;
end;

function TPdfFont.IsEmbedded: Boolean;
begin
  Result := (FEmbedded <> nil) or IsType3;
end;

procedure TPdfFont.ReadDescriptor(Desc: TPdfObj);
var
  Key, Low: string;
  V: Double;
begin
  Low := LowerCase(Name);
  FFlags := Desc.Get('Flags').AsInt;
  Style.IsFixed := (FFlags and 1 <> 0) or (Pos('courier', Low) > 0) or (Pos('mono', Low) > 0) or
    (Pos('consolas', Low) > 0);
  Style.IsSerif := (FFlags and 2 <> 0) or (Pos('times', Low) > 0) or (Pos('batang', Low) > 0) or
    (Pos('myeongjo', Low) > 0) or (Pos('myungjo', Low) > 0) or (Pos('mincho', Low) > 0) or
    (Pos('song', Low) > 0) or (Pos('serif', Low) > 0) and (Pos('sans', Low) = 0) or
    (Pos('바탕', Low) > 0) or (Pos('명조', Low) > 0) or (Pos('georgia', Low) > 0) or
    (Pos('cambria', Low) > 0) or (Pos('garamond', Low) > 0) or (Pos('palatino', Low) > 0);
  Style.IsItalic := (FFlags and 64 <> 0) or (Pos('italic', Low) > 0) or (Pos('oblique', Low) > 0) or
    (Desc.Get('ItalicAngle').Num <> 0);
  Style.IsBold := (Pos('bold', Low) > 0) or (Pos('black', Low) > 0) or
    (Desc.Get('FontWeight').Num >= 600) or (FFlags and $40000 <> 0);
  V := Desc.Get('Ascent').Num / 1000;
  if (V > 0.2) and (V < 3) then
    Ascent := V;
  V := Desc.Get('Descent').Num / 1000;
  if V > 0 then
    V := -V;
  if (V < 0) and (V > -2) then
    Descent := V;
  for Key in TStringArray.Create('FontFile2', 'FontFile3', 'FontFile') do
    if (FEmbedded = nil) and (Desc.Get(Key).Kind = pkStream) then
      FEmbedded := LoadGlyphFont(FFile.Decode(Desc.Get(Key)));
end;

procedure TPdfFont.ReadSimple;
var
  Encoding, Desc, List: TPdfObj;
  Base: string;
  I, Code, First: Integer;
  Names: TCodeNames;
  HasDifferences: Boolean;
begin
  Desc := Dict.Get('FontDescriptor');
  FStandard := StandardFontOf(Name);
  ReadDescriptor(Desc);
  if IsType3 then
  begin
    List := Dict.Get('FontMatrix');
    if List.Count = 6 then
      Matrix := Office.Pdf.Raster.Matrix(List[0].Num, List[1].Num, List[2].Num, List[3].Num,
        List[4].Num, List[5].Num);
  end;
  Encoding := Dict.Get('Encoding');
  HasDifferences := False;
  if Encoding.Kind = pkName then
    Base := Encoding.Str
  else
    Base := Encoding.Get('BaseEncoding').Str;
  if FEmbedded = nil then
    if (FStandard = 'Symbol') or (FStandard = 'ZapfDingbats') then
      Base := FStandard
    else if (Base = '') and not IsType3 then
      if (Dict.Get('Subtype').Str = 'TrueType') then
        Base := 'WinAnsiEncoding'
      else
        Base := 'StandardEncoding';
  FHasNames := EncodingNames(Base, Names);
  for I := 0 to 255 do
    FNames[I] := Names[I];
  List := Encoding.Get('Differences');
  Code := 0;
  for I := 0 to List.Count - 1 do
    if List[I].IsNum then
      Code := List[I].AsInt
    else if List[I].Kind = pkName then
    begin
      if (Code >= 0) and (Code < 256) then
      begin
        FNames[Code] := List[I].Str;
        HasDifferences := True;
        FHasNames := True;
      end;
      Inc(Code);
    end;
  { Which way leads to the glyphs of TrueType fonts }
  FUsesNames := (FFlags and 4 = 0) or
    ((Base = 'WinAnsiEncoding') or (Base = 'MacRomanEncoding')) and not HasDifferences;
  FWidths := TFPHashList.Create;
  List := Dict.Get('Widths');
  First := Dict.Get('FirstChar').AsInt;
  for I := 0 to Min(List.Count, 256) - 1 do
    if List[I].IsNum then
      FWidths.Add(IntToHex(First + I, 1), Pointer(PtrInt(Round(List[I].Num * 1024) + 1)));
  FHasDefault := Desc.Has('MissingWidth') and (List.Count > 0);
  FDefaultWidth := Desc.Get('MissingWidth').Num / 1000;
end;

procedure TPdfFont.ReadCid;
var
  Child, List, Info: TPdfObj;
  I, K, First, Last: Integer;
begin
  Child := Dict.Get('DescendantFonts');
  if Child.Kind = pkArray then
    Child := Child.At(0);
  if Name = '' then
    Name := Child.Get('BaseFont').Str;
  FCMap := TPdfCMap.OfObject(Dict.Get('Encoding'));
  if FCMap = nil then
    FCMap := TPdfCMap.OfName('Identity-H');
  IsVertical := FCMap.IsVertical;
  Info := Child.Get('CIDSystemInfo');
  if (Info.Get('Registry').Str = 'Adobe') or (Info.Get('Registry').Str = '') then
    FCollection := Info.Get('Ordering').Str;
  if FCollection = 'KR' then
    FCollection := 'Korea1';
  ReadDescriptor(Child.Get('FontDescriptor'));
  if Child.Get('CIDToGIDMap').Kind = pkStream then
  begin
    FGlyphMap := FFile.Decode(Child.Get('CIDToGIDMap'));
    FHasGlyphMap := True;
  end;
  FHasDefault := True;
  FDefaultWidth := Child.Get('DW').Num(1000) / 1000;
  FWidths := TFPHashList.Create;
  List := Child.Get('W');
  I := 0;
  while I + 1 < List.Count do
  begin
    First := List[I].AsInt;
    if List[I + 1].Kind = pkArray then
    begin
      for K := 0 to List[I + 1].Count - 1 do
        FWidths.Add(IntToHex(First + K, 1),
          Pointer(PtrInt(Round(List[I + 1][K].Num * 1024) + 1)));
      Inc(I, 2);
    end
    else
    begin
      if I + 2 >= List.Count then Break;
      Last := Min(List[I + 1].AsInt, 65535);
      for K := First to Last do
        FWidths.Add(IntToHex(K, 1), Pointer(PtrInt(Round(List[I + 2].Num * 1024) + 1)));
      Inc(I, 3);
    end;
  end;
  FDownDefault[0] := 0.88;
  FDownDefault[1] := -1;
  if Child.Get('DW2').Count >= 2 then
  begin
    FDownDefault[0] := Child.Get('DW2')[0].Num / 1000;
    FDownDefault[1] := Child.Get('DW2')[1].Num / 1000;
  end;
  if not IsVertical then Exit;
  { Where in the list the three numbers of a character are }
  FDowns := TFPHashList.Create;
  List := Child.Get('W2');
  I := 0;
  while I + 1 < List.Count do
  begin
    First := List[I].AsInt;
    if List[I + 1].Kind = pkArray then
    begin
      for K := 0 to List[I + 1].Count div 3 - 1 do
        FDowns.Add(IntToHex(First + K, 1), Pointer(PtrInt((I + 1) * 65536 + 3 * K + 1)));
      Inc(I, 2);
    end
    else
    begin
      for K := First to Min(List[I + 1].AsInt, 65535) do
        FDowns.Add(IntToHex(K, 1), Pointer(PtrInt((I + 2) * 65536)));
      Inc(I, 5);
    end;
  end;
end;

function TPdfFont.GlyphOf(Code: LongWord; Size: Integer): TPdfGlyph;
var
  Key: string;
begin
  Key := IntToHex(Code, 1) + '.' + IntToStr(Size);
  Result := TPdfGlyph(FGlyphs.Find(Key));
  if Result = nil then
  begin
    Result := MakeGlyph(Code, Size);
    FGlyphs.Add(Key, Result);
  end;
end;

function TPdfFont.Next(const Text: string; var Pos: Integer): TPdfGlyph;
var
  Size: Integer;
  Code: LongWord;
begin
  if IsCid then
    Code := FCMap.Next(Text, Pos, Size)
  else
  begin
    Code := Ord(Text[Pos]);
    Size := 1;
    Inc(Pos);
  end;
  Result := GlyphOf(Code, Size);
end;

function TPdfFont.MakeGlyph(Code: LongWord; Size: Integer): TPdfGlyph;
begin
  Result := TPdfGlyph.Create;
  FList.Add(Result);
  Result.Code := Code;
  Result.Size := Size;
  Result.IsWordSpace := (Size = 1) and (Code = 32);
  if IsCid then
    SetCid(Result)
  else
    SetSimple(Result);
end;

{ Draws the letter with a font of the computer. ByGlyph is a number of a glyph in the very font. }
procedure TPdfFont.Substitute(G: TPdfGlyph; Code: LongWord; HasWidth: Boolean; ByGlyph: Integer);
var
  Face: TFontFace;
  Font: TOpenFont;
  Glyph: Integer;
  Own: Double;
  M: TPdfMatrix;
  Path: TPdfPath;
begin
  Face := nil;
  Glyph := 0;
  if ByGlyph > 0 then
  begin
    Face := FindFace(Name, Style.IsBold, Style.IsItalic);
    if (Face <> nil) and (Face.Font <> nil) then
      Glyph := ByGlyph;
  end;
  if Glyph = 0 then
  begin
    if (Code = 0) or (Code = 32) or (Code = $A0) then
    begin
      if not HasWidth then
      begin
        Face := FaceFor(Name, Style, 32);
        G.Width := 0.278;
        if (Face <> nil) and (Code <> 0) then
          G.Width := Max(0, Face.Font.Advance(Face.Font.GlyphOfUnicode(32)));
      end;
      Exit;
    end;
    { Signs that fonts have in one of two places }
    if Code = $2126 then
      Code := $3A9
    else if Code = $2206 then
      Code := $394
    else if Code = $B5 then
      Code := $3BC;
    Face := FaceFor(Name, Style, Code);
    if Face = nil then Exit;
    Glyph := Face.Font.GlyphOfUnicode(Code);
  end;
  if Face.Font = nil then Exit;
  Font := Face.Font;
  Own := Font.Advance(Glyph);
  if not HasWidth then
    G.Width := Max(Own, 0);
  M := UnitMatrix;
  { A letter that is too wide would run into the next one. }
  if HasWidth and (Own > 0) and (G.Width > 0) and (Own > G.Width * 1.005) then
    M.A := G.Width / Own;
  if Style.IsItalic and not Face.IsItalic then
    M.C := 0.2;
  Path := Default(TPdfPath);
  Font.Outline(Glyph, Path);
  G.Path.Append(Path, M);
  if Style.IsBold and (Face.Weight < 600) then
  begin
    M.E := 0.025;
    G.Path.Append(Path, M);
  end;
end;

procedure TPdfFont.SetSimple(G: TPdfGlyph);
var
  Glyph, I, V: Integer;
  GlyphName: string;
  C: LongWord;
  Open: TOpenFont;
  HasWidth: Boolean;
  Mac: TCodeNames;
begin
  G.Cid := G.Code;
  GlyphName := FNames[G.Code and 255];
  { The letters }
  if FUnicode <> nil then
    G.Text := FUnicode.TextOf(G.Code);
  if G.Text = '' then
  begin
    G.Text := TextOfGlyphName(GlyphName);
    if (G.Text = '') and (GlyphName = '') and (FEmbedded <> nil) and
      not (FEmbedded is TOpenFont) then
      G.Text := TextOfGlyphName(FEmbedded.NameOfGlyph(FEmbedded.GlyphOfCode(G.Code)));
    if (G.Text = '') and (G.Code >= 32) and ((GlyphName = '') or IsType3 and
      (Length(GlyphName) < 6) and (FUnicode = nil)) then
    begin
      EncodingNames('WinAnsiEncoding', Mac);
      G.Text := TextOfGlyphName(Mac[G.Code]);
    end;
  end;
  { The width }
  V := PtrInt(FWidths.Find(IntToHex(G.Code, 1)));
  HasWidth := V <> 0;
  if HasWidth then
  begin
    G.Width := (V - 1) / 1024 / 1000;
    if IsType3 then
      G.Width := (V - 1) / 1024 * Matrix.A;
  end
  else if FHasDefault then
  begin
    G.Width := FDefaultWidth;
    HasWidth := G.Width > 0;
  end;
  if IsType3 then
  begin
    if GlyphName <> '' then
      G.Proc := Dict.Get('CharProcs').Get(GlyphName);
    if (G.Proc <> nil) and (G.Proc.Kind <> pkStream) then
      G.Proc := nil;
    Exit;
  end;
  if not HasWidth and (FStandard <> '') then
  begin
    V := StandardWidth(FStandard, UnicodeOfName(GlyphName));
    if V >= 0 then
    begin
      G.Width := V / 1000;
      HasWidth := True;
    end;
  end;
  { The outline }
  if FEmbedded = nil then
  begin
    C := UnicodeOfName(GlyphName);
    if (C = 0) and (G.Text <> '') then
    begin
      I := 1;
      C := NextCode(G.Text, I);
    end;
    Substitute(G, C, HasWidth);
    Exit;
  end;
  Glyph := 0;
  if (FEmbedded is TOpenFont) and (TOpenFont(FEmbedded).Cff = nil) then
  begin
    Open := TOpenFont(FEmbedded);
    if FUsesNames and (GlyphName <> '') then
    begin
      C := UnicodeOfName(GlyphName);
      if C <> 0 then
        Glyph := Open.GlyphOfUnicode(C);
      if (Glyph = 0) and Open.HasMap(1, 0) then
      begin
        EncodingNames('MacRomanEncoding', Mac);
        for I := 32 to 255 do
          if Mac[I] = GlyphName then
          begin
            Glyph := Open.GlyphOfMap(1, 0, I);
            Break;
          end;
      end;
      if Glyph = 0 then
        Glyph := Max(0, Open.GlyphOfName(GlyphName));
    end;
    if Glyph = 0 then
      Glyph := Open.GlyphOfMap(3, 0, G.Code);
    for I := 0 to 2 do
      if Glyph = 0 then
        Glyph := Open.GlyphOfMap(3, 0, $F000 + LongWord(I) * 256 + G.Code);
    if (Glyph = 0) and (not FUsesNames or not FHasNames) then
      Glyph := Open.GlyphOfMap(1, 0, G.Code);
    if (Glyph = 0) and (GlyphName <> '') and not FUsesNames then
    begin
      Glyph := Max(0, Open.GlyphOfName(GlyphName));
      C := UnicodeOfName(GlyphName);
      if (Glyph = 0) and (C <> 0) then
        Glyph := Open.GlyphOfUnicode(C);
    end;
    if (Glyph = 0) and (GlyphName = '') then
      Glyph := Open.GlyphOfAnyMap(G.Code);
    if (Glyph = 0) and FUsesNames then
      Glyph := Open.GlyphOfMap(1, 0, G.Code);
    if (Glyph = 0) and (Length(Open.NameText(0)) = 0) and not Open.HasMap(3, 1) and
      not Open.HasMap(1, 0) and not Open.HasMap(3, 0) and not Open.HasMap(0, 3) then
      Glyph := G.Code;
  end
  else
  begin
    if FEmbedded is TOpenFont then
      if TOpenFont(FEmbedded).Cff.IsCid then
        Glyph := TOpenFont(FEmbedded).GlyphOfUnicode(UnicodeOfName(GlyphName));
    Glyph := Max(Glyph, 0);
    if GlyphName <> '' then
      Glyph := Max(Glyph, FEmbedded.GlyphOfName(GlyphName));
    if Glyph <= 0 then
    begin
      if FEmbedded is TOpenFont then
        Glyph := TOpenFont(FEmbedded).Cff.GlyphOfCode(G.Code)
      else if (GlyphName = '') or not (FEmbedded is TType1Font) then
        Glyph := FEmbedded.GlyphOfCode(G.Code);
      if (Glyph < 0) and (FEmbedded is TCffFont) and TCffFont(FEmbedded).IsCid then
        Glyph := G.Code;
      if (Glyph <= 0) and (GlyphName <> '') then
      begin
        { The same letter with another name }
        C := UnicodeOfName(GlyphName);
        if C <> 0 then
          Glyph := FEmbedded.GlyphOfUnicode(C);
      end;
    end;
    if Glyph < 0 then
      Glyph := Max(0, FEmbedded.GlyphOfName('.notdef'));
  end;
  if not HasWidth then
    G.Width := Max(0, FEmbedded.Advance(Glyph));
  G.IsMissing := Glyph = Max(0, FEmbedded.GlyphOfName('.notdef'));
  FEmbedded.Outline(Glyph, G.Path);
end;

procedure TPdfFont.SetCid(G: TPdfGlyph);
var
  V, Glyph, At, I: Integer;
  C: LongWord;
  HasWidth: Boolean;
  List: TPdfObj;
begin
  G.Cid := FCMap.CidOf(G.Code, G.Size);
  if FUnicode <> nil then
    G.Text := FUnicode.TextOf(G.Code);
  if (G.Text = '') and (FCollection <> '') and (FCollection <> 'Identity') then
  begin
    C := UnicodeOfCid(FCollection, G.Cid);
    if C <> 0 then
      G.Text := Utf8Of(C);
  end;
  V := PtrInt(FWidths.Find(IntToHex(G.Cid, 1)));
  HasWidth := True;
  if V <> 0 then
    G.Width := (V - 1) / 1024 / 1000
  else
    G.Width := FDefaultWidth;
  G.MiddleX := G.Width / 2;
  G.MiddleY := FDownDefault[0];
  G.Down := FDownDefault[1];
  if FDowns <> nil then
  begin
    V := PtrInt(FDowns.Find(IntToHex(G.Cid, 1)));
    if V <> 0 then
    begin
      List := Dict.Get('DescendantFonts');
      if List.Kind = pkArray then
        List := List.At(0);
      List := List.Get('W2');
      At := V shr 16;
      if V and $FFFF <> 0 then
      begin
        List := List[At];
        At := V and $FFFF - 1;
      end;
      G.Down := List[At].Num / 1000;
      G.MiddleX := List[At + 1].Num / 1000;
      G.MiddleY := List[At + 2].Num / 1000;
    end;
  end;
  if FEmbedded = nil then
  begin
    C := 0;
    if G.Text <> '' then
    begin
      I := 1;
      C := NextCode(G.Text, I);
    end;
    if C <> 0 then
      Substitute(G, C, HasWidth)
    else if (FCollection = 'Identity') or (FCollection = '') then
      Substitute(G, 0, HasWidth, G.Cid);
    Exit;
  end;
  Glyph := G.Cid;
  if FHasGlyphMap then
  begin
    Glyph := 0;
    if 2 * G.Cid + 1 < Length(FGlyphMap) then
      Glyph := FGlyphMap[2 * G.Cid] shl 8 or FGlyphMap[2 * G.Cid + 1];
  end
  else if FEmbedded is TCffFont then
    Glyph := TCffFont(FEmbedded).GlyphOfCid(G.Cid)
  else if (FEmbedded is TOpenFont) and (TOpenFont(FEmbedded).Cff <> nil) then
    Glyph := TOpenFont(FEmbedded).Cff.GlyphOfCid(G.Cid)
  else if FEmbedded is TType1Font then
    Glyph := Max(0, FEmbedded.GlyphOfCode(G.Cid));
  G.IsMissing := Glyph <= 0;
  FEmbedded.Outline(Glyph, G.Path);
end;

function TPdfFont.BytesFor(const Letter: string): string;
var
  I: Integer;
  Code: Int64;
begin
  Result := '';
  if IsCid then
  begin
    if FUnicode = nil then Exit;
    Code := FUnicode.CodeOfText(Letter);
    if (Code < 0) or (Code > $FFFF) then Exit;
    if FCMap.Rules in [crTwo, crUtf16] then
      Result := AnsiChar(Code shr 8) + AnsiChar(Code and 255);
    Exit;
  end;
  for I := 32 to 255 do
    if (GlyphOf(I, 1).Text = Letter) and (Letter <> '') and
      ((Letter = ' ') or not GlyphOf(I, 1).Path.IsEmpty or (GlyphOf(I, 1).Proc <> nil)) then
      Exit(AnsiChar(I));
end;

end.
