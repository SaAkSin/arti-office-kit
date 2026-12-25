{ What a PDF says, as headings, paragraphs, lists, tables and pictures, which its pages do not tell
  themselves. It is found out from where the letters stand and which lines are drawn. From that
  come files for Word, Markdown and EPUB, and pages as pictures. }
unit Office.Pdf.Convert;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.ZipArchive, Office.Pdf.Objects, Office.Pdf.Raster,
  Office.Pdf.Text, Office.Pdf.Document;

type
  TPdfSpan = record
    Text: string;
    IsBold, IsItalic: Boolean;
    Size: Double;
    Color: TRgba;
    Family: string;
  end;
  TPdfSpans = array of TPdfSpan;

  TPdfBlockKind = (bkHeading, bkParagraph, bkItem, bkTable, bkPicture, bkPageBreak);

  TPdfCell = record
    Spans: TPdfSpans;
    { 0 for a place that another cell goes over }
    ColSpan, RowSpan: Integer;
    { As for blocks }
    Align: Integer;
    HasFill: Boolean;
    Fill: TRgba;
  end;

  TPdfBlock = class
  public
    Kind: TPdfBlockKind;
    { Of a heading from 1 on, or how deep an item is, from 0 }
    Level: Integer;
    { Numbers go on by themselves in some files, so that the sign is kept apart from the text. }
    Sign: string;
    IsNumbered: Boolean;
    Spans: TPdfSpans;
    { 0 is left, 1 is in the middle, and 2 is right. }
    Align: Integer;
    { Of the first line, and of all }
    Indent, Left: Double;
    Page: Integer;
    Cells: array of array of TPdfCell;
    { In points }
    ColWidths: array of Double;
    Picture: TBytes;
    Extension: string;
    Width, Height: Double;
    X1, Y1, X2, Y2: Double;
    function Text: string;
  end;

  TPdfProgress = procedure(Done, Total: Integer; var Stops: Boolean) of object;

  TPdfContents = class
  private
    FBlocks: TFPObjectList;
    FDoc: TPdfDocument;
    { The size of most of the text }
    FBody: Double;
    { Of headings, the largest first }
    FHeads: array of Double;
    FHasSpaceEnds: Boolean;
    FFamily: string;
    function GetBlock(Index: Integer): TPdfBlock;
    procedure Measure(const Texts: array of TPdfPageText);
    procedure ReadPage(Index: Integer; Text: TPdfPageText; const Repeated: TStringList);
  public
    constructor Create(Doc: TPdfDocument; const List: TIntegers; OnProgress: TPdfProgress = nil);
    destructor Destroy; override;
    function Count: Integer;
    property Blocks[Index: Integer]: TPdfBlock read GetBlock; default;
    { The size and the family of most of the text }
    property BodySize: Double read FBody;
    property BodyFamily: string read FFamily;
  end;

{ Pictures go into Files, under names in the folder that is given. }
function PdfToMarkdown(Contents: TPdfContents; const Folder: string;
  out Files: TNamedBytesArray): string;
function PdfToWord(Contents: TPdfContents; Doc: TPdfDocument): TBytes;
{ Chapters begin at the largest headings. The first page is the cover. }
function PdfToEpub(Contents: TPdfContents; Doc: TPdfDocument; const Title: string): TBytes;
{ A page as a PNG or JPEG file. Dpi is points for an inch. }
function PageToPicture(Doc: TPdfDocument; Page: Integer; Dpi: Double; IsJpeg: Boolean): TBytes;
function PngOf(const Pixels: TRgbaArray; Width, Height: Integer; HasAlpha: Boolean): TBytes;
{ The bytes of a picture of the file as a JPEG or PNG file, or nil }
function PictureFile(Stream: TPdfObj; out Extension: string; out Width, Height: Integer): TBytes;
function XmlEscape(const Text: string): string;

implementation

uses
  Math, zlib, Office.ZipGate, Office.Epub.Book, Office.Pdf.Names, Office.Pdf.Images, Office.Pdf.Paint,
  Office.Pdf.Notes;

{ Pictures }

function PngOf(const Pixels: TRgbaArray; Width, Height: Integer; HasAlpha: Boolean): TBytes;
var
  Raw, Packed_: TBytes;
  X, Y, N, Step, A: Integer;
  C: TRgba;

  procedure Chunk(const Name: string; const Data: TBytes);
  var
    At: Integer;
    Sum: LongWord;

    procedure Put(Value: LongWord);
    begin
      Result[At] := Value shr 24;
      Result[At + 1] := Value shr 16 and 255;
      Result[At + 2] := Value shr 8 and 255;
      Result[At + 3] := Value and 255;
      Inc(At, 4);
    end;

  begin
    At := Length(Result);
    SetLength(Result, At + 12 + Length(Data));
    Put(Length(Data));
    Move(Name[1], Result[At], 4);
    Inc(At, 4);
    if Data <> nil then
      Move(Data[0], Result[At], Length(Data));
    Sum := crc32(0, @Result[At - 4], Length(Data) + 4);
    Inc(At, Length(Data));
    Put(Sum);
  end;

  function Head: TBytes;
  begin
    Result := nil;
    SetLength(Result, 13);
    Result[0] := Width shr 24;
    Result[1] := Width shr 16 and 255;
    Result[2] := Width shr 8 and 255;
    Result[3] := Width and 255;
    Result[4] := Height shr 24;
    Result[5] := Height shr 16 and 255;
    Result[6] := Height shr 8 and 255;
    Result[7] := Height and 255;
    Result[8] := 8;
    Result[9] := 2 + 4 * Ord(HasAlpha);
  end;

const
  Sign: array[0..7] of Byte = (137, 80, 78, 71, 13, 10, 26, 10);
var
  Size: uLongf;
begin
  Step := 3 + Ord(HasAlpha);
  SetLength(Raw, (Width * Step + 1) * Height);
  N := 0;
  for Y := 0 to Height - 1 do
  begin
    { Differences to the point before pack better. }
    Raw[N] := 1;
    Inc(N);
    for X := 0 to Width - 1 do
    begin
      C := Pixels[Y * Width + X];
      if HasAlpha then
      begin
        { The colors are not multiplied there. }
        A := C shr 24;
        if (A > 0) and (A < 255) then
          C := RgbaBytes(Min(255, Integer(C and $FF) * 255 div A),
            Min(255, Integer(C shr 8 and $FF) * 255 div A),
            Min(255, Integer(C shr 16 and $FF) * 255 div A), A);
      end;
      Raw[N] := C and $FF;
      Raw[N + 1] := C shr 8 and $FF;
      Raw[N + 2] := C shr 16 and $FF;
      if HasAlpha then
        Raw[N + 3] := C shr 24;
      Inc(N, Step);
    end;
    for X := Width * Step - 1 downto Step do
      Raw[N - Width * Step + X] := Byte(Raw[N - Width * Step + X] -
        Raw[N - Width * Step + X - Step]);
  end;
  Size := compressBound(Length(Raw));
  SetLength(Packed_, Size);
  compress2(@Packed_[0], @Size, @Raw[0], Length(Raw), 6);
  SetLength(Packed_, Size);
  SetLength(Result, 8);
  Move(Sign[0], Result[0], 8);
  Chunk('IHDR', Head);
  Chunk('IDAT', Packed_);
  Chunk('IEND', nil);
end;

function PictureFile(Stream: TPdfObj; out Extension: string; out Width, Height: Integer): TBytes;
var
  Picture: TPdfPicture;
  Pixels: TRgbaArray;
  I, A, Parts: Integer;
  Filter: string;
  Parms: TPdfObj;
  C: TRgba;
begin
  Result := nil;
  Width := 0;
  Height := 0;
  if (Stream = nil) or (Stream.Kind <> pkStream) then Exit;
  { Photos go along as they are. }
  if not Stream.Has('SMask') and not Stream.Has('Mask') and not Stream.Has('Decode') then
  begin
    Result := Stream.Owner.Decode(Stream, Filter, Parms);
    if ((Filter = 'DCTDecode') or (Filter = 'DCT')) and
      JpegSize(Result, Width, Height, Parts) and (Parts in [1, 3]) then
    begin
      Extension := 'jpeg';
      Exit;
    end;
  end;
  Result := nil;
  try
    Picture := LoadPicture(Stream, Stream.Owner.Null);
  except
    on E: Exception do Exit;
  end;
  if Picture = nil then Exit;
  try
    Width := Picture.Width;
    Height := Picture.Height;
    SetLength(Pixels, Width * Height);
    for I := 0 to High(Pixels) do
    begin
      if Picture.IsStencil then
      begin
        Pixels[I] := RgbaBytes(0, 0, 0, Picture.Gray[I]);
        Continue;
      end;
      C := Picture.Point(I mod Width, I div Width);
      if (Picture.Mask <> nil) and (Picture.Mask.Gray <> nil) then
      begin
        A := Picture.Mask.Gray[(I div Width) * Picture.Mask.Height div Height *
          Picture.Mask.Width + (I mod Width) * Picture.Mask.Width div Width];
        C := RgbaBytes(Div255(Integer(C and $FF) * A), Div255(Integer(C shr 8 and $FF) * A),
          Div255(Integer(C shr 16 and $FF) * A), A);
      end;
      Pixels[I] := C;
    end;
    Extension := 'png';
    Result := PngOf(Pixels, Width, Height, Picture.IsStencil or (Picture.Mask <> nil));
  finally
    Picture.Free;
  end;
end;

function PageToPicture(Doc: TPdfDocument; Page: Integer; Dpi: Double; IsJpeg: Boolean): TBytes;
var
  Surface: TPdfSurface;
  M: TPdfMatrix;
  W, H: Double;
begin
  M := PageMatrix(Doc[Page], Dpi / 72, W, H);
  if (W * H > 200E6) or (W < 1) or (H < 1) then
    raise Exception.Create('페이지가 너무 커서 그림으로 만들 수 없습니다');
  Surface := TPdfSurface.Create(Max(1, Round(W)), Max(1, Round(H)));
  try
    Surface.Clear($FFFFFFFF);
    PaintPage(Doc.Store, Doc[Page], Surface, M);
    if IsJpeg then
      Result := EncodeJpeg(Surface.Pixels, Surface.Width, Surface.Height, 90)
    else
      Result := PngOf(Surface.Pixels, Surface.Width, Surface.Height, False);
  finally
    Surface.Free;
  end;
end;

{ Blocks }

function TPdfBlock.Text: string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Spans) do
    Result := Result + Spans[I].Text;
end;

procedure AddSpan(var Spans: TPdfSpans; const Text: string; const Look: TPdfSpan);
begin
  if Text = '' then Exit;
  if (Spans <> nil) and (Spans[High(Spans)].IsBold = Look.IsBold) and
    (Spans[High(Spans)].IsItalic = Look.IsItalic) and
    (Abs(Spans[High(Spans)].Size - Look.Size) < 0.4) and
    (Spans[High(Spans)].Color = Look.Color) and (Spans[High(Spans)].Family = Look.Family) then
  begin
    Spans[High(Spans)].Text := Spans[High(Spans)].Text + Text;
    Exit;
  end;
  SetLength(Spans, Length(Spans) + 1);
  Spans[High(Spans)] := Look;
  Spans[High(Spans)].Text := Text;
end;

function SpanOf(const L: TPdfLetter): TPdfSpan;
const
  { Names within PDF files, and those that other programs know }
  Known: array[0..13, 0..1] of string = (('timesnewroman', 'Times New Roman'),
    ('times', 'Times New Roman'), ('nimbusrom', 'Times New Roman'), ('cmr', 'Times New Roman'),
    ('cmbx', 'Times New Roman'), ('cmti', 'Times New Roman'), ('arial', 'Arial'),
    ('helvetica', 'Arial'), ('nimbussan', 'Arial'), ('couriernew', 'Courier New'),
    ('courier', 'Courier New'), ('nimbusmon', 'Courier New'), ('malgungothic', 'Malgun Gothic'),
    ('applesdgothicneo', 'Apple SD Gothic Neo'));
var
  Name: string;
  I: Integer;
begin
  Result := Default(TPdfSpan);
  { Half points, as in Word }
  Result.Size := Round(L.Size * 2) / 2;
  Result.Color := L.Color;
  if L.Font = nil then Exit;
  Name := LowerCase(L.Font.Name);
  Result.IsBold := L.Font.Style.IsBold or (Pos('bold', Name) > 0) or
    (Copy(Name, Length(Name) - 4, 5) = '-medi') or (Pos('cmbx', Name) = 1);
  Result.IsItalic := L.Font.Style.IsItalic or (Pos('italic', Name) > 0) or
    (Pos('oblique', Name) > 0);
  { Names may be in any encoding. }
  Result.Family := UTF8Encode(UTF8Decode(L.Font.Name));
  if Pos('-', Result.Family) > 1 then
    Result.Family := Copy(Result.Family, 1, Pos('-', Result.Family) - 1);
  if Pos(',', Result.Family) > 1 then
    Result.Family := Copy(Result.Family, 1, Pos(',', Result.Family) - 1);
  for I := 0 to High(Known) do
    if Pos(Known[I, 0], Name) = 1 then
    begin
      Result.Family := Known[I, 1];
      Break;
    end;
end;

type
  { A piece of a line, with nothing but its own column in it }
  TPiece = record
    X1, Y1, X2, Y2, Base, Size: Double;
    { Letters of the page }
    First, Last: Integer;
    IsTaken: Boolean;
    { A table or a picture that stands between the text }
    Block: TPdfBlock;
  end;
  TPieces = array of TPiece;
  TPieceList = array of Integer;

  TGrid = record
    Xs, Ys: array of Double;
    X1, Y1, X2, Y2: Double;
  end;

function LastCode(const Text: string): LongWord;
var
  P: Integer;
begin
  if Text = '' then Exit(0);
  P := Length(Text);
  while (P > 1) and (Ord(Text[P]) and $C0 = $80) do
    Dec(P);
  Result := NextCode(Text, P);
end;

function FirstCode(const Text: string): LongWord;
var
  P: Integer;
begin
  if Text = '' then Exit(0);
  P := 1;
  Result := NextCode(Text, P);
end;

function IsHan(Code: LongWord): Boolean;
begin
  Result := (Code >= $2E80) and (Code < $A000) or (Code >= $FF00) and (Code < $FFEF);
end;

function IsHangul(Code: LongWord): Boolean;
begin
  Result := (Code >= $AC00) and (Code < $D7A4);
end;

{ Tells lists by their first sign. Rest is where the text goes on. }
{ Whether there is a letter or a number in it }
function HasWords(const Text: string): Boolean;
var
  P: Integer;
  Code: LongWord;
begin
  P := 1;
  while P <= Length(Text) do
  begin
    Code := NextCode(Text, P);
    if (Code < 128) and (Chr(Code) in ['0'..'9', 'A'..'Z', 'a'..'z']) or (Code >= $AA) and
      not ((Code >= $2000) and (Code < $2C00)) and not ((Code >= $3000) and (Code < $3040)) and
      (Code <> $B7) then Exit(True);
  end;
  Result := False;
end;

function ReadSign(const Text: string; out Sign: string; out IsNumbered: Boolean;
  out Rest: Integer): Boolean;
var
  P, N: Integer;
  C: LongWord;
begin
  Result := False;
  Sign := '';
  IsNumbered := False;
  Rest := 1;
  if Text = '' then Exit;
  P := 1;
  C := NextCode(Text, P);
  if (C = $2022) or (C = $25CF) or (C = $25CB) or (C = $25A0) or (C = $25A1) or (C = $25AA) or
    (C = $25AB) or (C = $25C6) or (C = $25C7) or (C = $25B6) or (C = $2023) or (C = $2043) or
    (C = $F0B7) or (C = $F0A7) or (C = $F06C) or (C = $B7) or (C = $2219) or (C = $2756) or
    (((C = Ord('-')) or (C = Ord('*')) or (C = $2013)) and (P <= Length(Text)) and
    (Text[P] = ' ')) then
  begin
    Sign := '-';
    while (P <= Length(Text)) and (Text[P] = ' ') do
      Inc(P);
    Rest := P;
    Exit(P <= Length(Text));
  end;
  { 1. or 1) or (1) or a) }
  P := 1;
  if Text[1] = '(' then
    Inc(P);
  N := P;
  while (P <= Length(Text)) and (Text[P] in ['0'..'9']) do
    Inc(P);
  if (P = N) and (P < Length(Text)) and (Text[P] in ['a'..'z', 'A'..'Z']) and
    (Text[P + 1] = ')') then
    Inc(P);
  if (P = N) or (P - N > 3) or (P > Length(Text)) or not (Text[P] in ['.', ')']) then Exit;
  if (Text[1] = '(') and (Text[P] <> ')') then Exit;
  if (P + 1 > Length(Text)) or (Text[P + 1] <> ' ') then Exit;
  Sign := Copy(Text, 1, P);
  IsNumbered := True;
  while (P < Length(Text)) and (Text[P + 1] = ' ') do
    Inc(P);
  Rest := P + 1;
  Result := Rest <= Length(Text);
end;

constructor TPdfContents.Create(Doc: TPdfDocument; const List: TIntegers;
  OnProgress: TPdfProgress);
var
  Texts: array of TPdfPageText;
  I, K, N: Integer;
  Repeated, Seen: TStringList;
  Block: TPdfBlock;
  Stops: Boolean;

  { Digits differ from page to page. }
  procedure Note(const Text: TPdfPageText; Line: Integer);
  var
    Key: string;
    P: Integer;
  begin
    Key := Trim(Text.LineText(Line));
    if Key = '' then Exit;
    for P := 1 to Length(Key) do
      if Key[P] in ['0'..'9'] then
        Key[P] := '#';
    while Pos('##', Key) > 0 do
      Key := StringReplace(Key, '##', '#', [rfReplaceAll]);
    Key := IntToStr(Round(Text.Lines[Line].Y1 / 6)) + ' ' + Key;
    P := Seen.IndexOf(Key);
    if P < 0 then
      Seen.AddObject(Key, TObject(PtrInt(1)))
    else
      Seen.Objects[P] := TObject(PtrInt(Seen.Objects[P]) + 1);
  end;

begin
  inherited Create;
  FDoc := Doc;
  FBlocks := TFPObjectList.Create(True);
  Repeated := TStringList.Create;
  Seen := TStringList.Create;
  Seen.Sorted := True;
  Seen.CaseSensitive := True;
  Repeated.CaseSensitive := True;
  Texts := nil;
  SetLength(Texts, Length(List));
  Stops := False;
  try
    for I := 0 to High(List) do
    begin
      Texts[I] := TPdfPageText.Create(Doc.Store, Doc[List[I]]);
      if Assigned(OnProgress) then
        OnProgress(I, Length(List) * 2, Stops);
      if Stops then
        raise EAbort.Create('');
      for K := 0 to High(Texts[I].Lines) do
        Note(Texts[I], K);
    end;
    N := Max(3, Length(List) div 2);
    for I := 0 to Seen.Count - 1 do
      if PtrInt(Seen.Objects[I]) >= N then
        Repeated.Add(Seen[I]);
    Repeated.Sorted := True;
    Measure(Texts);
    for I := 0 to High(List) do
    begin
      if I > 0 then
      begin
        Block := TPdfBlock.Create;
        Block.Kind := bkPageBreak;
        Block.Page := List[I];
        FBlocks.Add(Block);
      end;
      ReadPage(List[I], Texts[I], Repeated);
      if Assigned(OnProgress) then
        OnProgress(Length(List) + I, Length(List) * 2, Stops);
      if Stops then
        raise EAbort.Create('');
    end;
  finally
    for I := 0 to High(Texts) do
      Texts[I].Free;
    Seen.Free;
    Repeated.Free;
  end;
end;

destructor TPdfContents.Destroy;
begin
  FBlocks.Free;
  inherited;
end;

function TPdfContents.GetBlock(Index: Integer): TPdfBlock;
begin
  Result := TPdfBlock(FBlocks[Index]);
end;

function TPdfContents.Count: Integer;
begin
  Result := FBlocks.Count;
end;

procedure TPdfContents.Measure(const Texts: array of TPdfPageText);
var
  Sizes: array[0..400] of Integer;
  Families: TStringList;
  I, K, S, Best, Ends, Lines: Integer;
  L: ^TPdfLetter;
begin
  FillChar(Sizes, SizeOf(Sizes), 0);
  Families := TStringList.Create;
  Families.Sorted := True;
  Ends := 0;
  Lines := 0;
  for I := 0 to High(Texts) do
  begin
    for K := 0 to High(Texts[I].Letters) do
    begin
      L := @Texts[I].Letters[K];
      if Trim(L.Text) = '' then Continue;
      Inc(Sizes[EnsureRange(Round(L.Size * 2), 0, 400)]);
      if K and 7 = 0 then
      begin
        S := Families.Add(SpanOf(L^).Family);
        Families.Objects[S] := TObject(PtrInt(Families.Objects[S]) + 1);
      end;
    end;
    for K := 0 to High(Texts[I].Lines) do
      if Texts[I].Lines[K].Last - Texts[I].Lines[K].First > 10 then
      begin
        Inc(Lines);
        if Texts[I].Letters[Texts[I].Lines[K].Last].Text = ' ' then
          Inc(Ends);
      end;
  end;
  { Programs that write the space at the end of a line do it always. }
  FHasSpaceEnds := Ends * 5 > Lines;
  Best := 20;
  for I := 2 to 400 do
    if Sizes[I] > Sizes[Best] then
      Best := I;
  FBody := Best / 2;
  Best := -1;
  for I := 0 to Families.Count - 1 do
    if (Best < 0) or (PtrInt(Families.Objects[I]) > PtrInt(Families.Objects[Best])) then
      Best := I;
  if Best >= 0 then
    FFamily := Families[Best];
  Families.Free;
  FHeads := nil;
  for I := 400 downto Round(FBody * 2 * 1.15) + 1 do
    if (Sizes[I] > 0) and (Length(FHeads) < 6) then
    begin
      { Nearly the same size is the same level. }
      if (FHeads <> nil) and (FHeads[High(FHeads)] - I / 2 < 1) then Continue;
      SetLength(FHeads, Length(FHeads) + 1);
      FHeads[High(FHeads)] := I / 2;
    end;
end;

procedure SortNumbers(var List: array of Double);
var
  I, K: Integer;
  V: Double;
begin
  for I := 1 to High(List) do
  begin
    V := List[I];
    K := I - 1;
    while (K >= 0) and (List[K] > V) do
    begin
      List[K + 1] := List[K];
      Dec(K);
    end;
    List[K + 1] := V;
  end;
end;

{ Tables that are drawn with lines: groups of level and upright lines that meet }
function FindGrids(Text: TPdfPageText): TArray<TGrid>;
type
  TLine = record
    At, From, Till: Double;
    Group: Integer;
  end;
var
  Level, Upright: array of TLine;
  I, K, N, G, Groups: Integer;
  R: TPdfRule;
  Grid: TGrid;
  Changed: Boolean;

  procedure AddLevel(At, From, Till: Double);
  begin
    if Till - From < 8 then Exit;
    SetLength(Level, Length(Level) + 1);
    Level[High(Level)].At := At;
    Level[High(Level)].From := From;
    Level[High(Level)].Till := Till;
    Level[High(Level)].Group := -1;
  end;

  procedure AddUpright(At, From, Till: Double);
  begin
    if Till - From < 5 then Exit;
    SetLength(Upright, Length(Upright) + 1);
    Upright[High(Upright)].At := At;
    Upright[High(Upright)].From := From;
    Upright[High(Upright)].Till := Till;
    Upright[High(Upright)].Group := -1;
  end;

  function Meet(const H, V: TLine): Boolean;
  begin
    Result := (V.At >= H.From - 2) and (V.At <= H.Till + 2) and (H.At >= V.From - 2) and
      (H.At <= V.Till + 2);
  end;

  { Places that are nearly the same are one. }
  procedure Collect(const List: array of TLine; Group: Integer; out Places: TArray<Double>);
  var
    J, M: Integer;
    Found: TArray<Double>;
  begin
    Found := nil;
    for J := 0 to High(List) do
      if List[J].Group = Group then
      begin
        SetLength(Found, Length(Found) + 1);
        Found[High(Found)] := List[J].At;
      end;
    SortNumbers(Found);
    M := 0;
    for J := 0 to High(Found) do
      if (M = 0) or (Found[J] - Found[M - 1] > 3) then
      begin
        Found[M] := Found[J];
        Inc(M);
      end;
    SetLength(Found, M);
    Places := Found;
  end;

var
  Xs, Ys: TArray<Double>;
begin
  Result := nil;
  Level := nil;
  Upright := nil;
  if Length(Text.Rules) > 6000 then Exit;
  for I := 0 to High(Text.Rules) do
  begin
    R := Text.Rules[I];
    if not R.IsFill or (Min(R.X2 - R.X1, R.Y2 - R.Y1) < 3) then
    begin
      if R.X2 - R.X1 > R.Y2 - R.Y1 then
        AddLevel((R.Y1 + R.Y2) / 2, R.X1, R.X2)
      else
        AddUpright((R.X1 + R.X2) / 2, R.Y1, R.Y2);
    end;
  end;
  if (Length(Level) < 2) or (Length(Upright) < 2) or (Length(Level) * Length(Upright) > 4000000)
    then Exit;
  Groups := 0;
  { A group grows as long as another line meets one of it. }
  for I := 0 to High(Level) do
  begin
    if Level[I].Group >= 0 then Continue;
    Level[I].Group := Groups;
    repeat
      Changed := False;
      for K := 0 to High(Upright) do
        if Upright[K].Group < 0 then
          for N := 0 to High(Level) do
            if (Level[N].Group = Groups) and Meet(Level[N], Upright[K]) then
            begin
              Upright[K].Group := Groups;
              Changed := True;
              Break;
            end;
      for N := 0 to High(Level) do
        if Level[N].Group < 0 then
          for K := 0 to High(Upright) do
            if (Upright[K].Group = Groups) and Meet(Level[N], Upright[K]) then
            begin
              Level[N].Group := Groups;
              Changed := True;
              Break;
            end;
    until not Changed;
    Inc(Groups);
  end;
  for G := 0 to Groups - 1 do
  begin
    Collect(Upright, G, Xs);
    Collect(Level, G, Ys);
    { One box alone is a frame, and no table. }
    if (Length(Xs) < 2) or (Length(Ys) < 2) or ((Length(Xs) - 1) * (Length(Ys) - 1) < 2) or
      (Length(Xs) > 80) or (Length(Ys) > 400) then Continue;
    Grid := Default(TGrid);
    SetLength(Grid.Xs, Length(Xs));
    for I := 0 to High(Xs) do
      Grid.Xs[I] := Xs[I];
    { From the top down }
    SetLength(Grid.Ys, Length(Ys));
    for I := 0 to High(Ys) do
      Grid.Ys[I] := Ys[High(Ys) - I];
    Grid.X1 := Xs[0];
    Grid.X2 := Xs[High(Xs)];
    Grid.Y1 := Ys[0];
    Grid.Y2 := Ys[High(Ys)];
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := Grid;
  end;
end;

procedure TPdfContents.ReadPage(Index: Integer; Text: TPdfPageText; const Repeated: TStringList);
var
  Pieces: TPieces;
  Grids: TArray<TGrid>;
  PageX1, PageX2, PageY1, PageY2: Double;

  function IsRepeated(Line: Integer): Boolean;
  var
    Key: string;
    P: Integer;
    Edge: Double;
  begin
    { Only what is near the upper or the lower edge }
    Edge := (PageY2 - PageY1) * 0.12;
    if (Text.Lines[Line].Y1 > PageY1 + Edge) and (Text.Lines[Line].Y2 < PageY2 - Edge) then
      Exit(False);
    Key := Trim(Text.LineText(Line));
    for P := 1 to Length(Key) do
      if Key[P] in ['0'..'9'] then
        Key[P] := '#';
    while Pos('##', Key) > 0 do
      Key := StringReplace(Key, '##', '#', [rfReplaceAll]);
    Result := Repeated.IndexOf(IntToStr(Round(Text.Lines[Line].Y1 / 6)) + ' ' + Key) >= 0;
  end;

  procedure MakePieces;
  var
    I, K, N, From: Integer;
    Q: TPdfQuad;
    L: ^TPdfLetter;
    LastEnd: Double;

    procedure Finish(Till: Integer);
    var
      J: Integer;
      Q: TPdfQuad;
    begin
      while (Till >= From) and (Trim(Text.Letters[Till].Text) = '') and
        (Till > Text.Lines[I].First) and (Till <> Text.Lines[I].Last) do
        Dec(Till);
      if Trim(Text.TextOf(From, Till)) = '' then Exit;
      SetLength(Pieces, N + 1);
      with Pieces[N] do
      begin
        First := From;
        Last := Till;
        X1 := 1E30;
        Y1 := 1E30;
        X2 := -1E30;
        Y2 := -1E30;
        for J := From to Till do
        begin
          if Trim(Text.Letters[J].Text) = '' then Continue;
          Q := Text.Letters[J].Quad;
          X1 := Min(X1, Q.Left);
          X2 := Max(X2, Q.Right);
          Y1 := Min(Y1, Q.Bottom);
          Y2 := Max(Y2, Q.Top);
          Size := Max(Size, Text.Letters[J].Size);
        end;
        Base := Text.Letters[From].Matrix.F;
      end;
      Inc(N);
    end;

    { Whether an upright line of a table is between two letters }
    function Crosses(A, B, Y: Double): Boolean;
    var
      G, X: Integer;
    begin
      for G := 0 to High(Grids) do
        if (Y > Grids[G].Y1) and (Y < Grids[G].Y2) then
          for X := 0 to High(Grids[G].Xs) do
            if (Grids[G].Xs[X] > A - 1) and (Grids[G].Xs[X] < B + 1) then Exit(True);
      Result := False;
    end;

  begin
    N := 0;
    for I := 0 to High(Text.Lines) do
    begin
      if IsRepeated(I) then Continue;
      From := Text.Lines[I].First;
      LastEnd := 0;
      for K := Text.Lines[I].First to Text.Lines[I].Last do
      begin
        L := @Text.Letters[K];
        if Trim(L.Text) = '' then Continue;
        Q := L.Quad;
        { A wide space is the gap between two columns. }
        if (K > From) and (LastEnd <> 0) and ((Q.Left - LastEnd > L.Size * 1.8) or
          Crosses(LastEnd, Q.Left, (Q.Bottom + Q.Top) / 2)) then
        begin
          Finish(K - 1);
          From := K;
        end;
        LastEnd := Q.Right;
      end;
      Finish(Text.Lines[I].Last);
    end;
  end;

  procedure AddBlock(Block: TPdfBlock);
  var
    Last: TPdfBlock;
    I: Integer;
    S: string;
  begin
    Block.Page := Index;
    { A paragraph that goes on in the next column }
    if (Block.Kind = bkParagraph) and (Count > 0) then
    begin
      Last := Blocks[Count - 1];
      S := Block.Spans[0].Text;
      if (Last.Kind = bkParagraph) and (Last.Page = Index) and (Last.Align = 0) and
        (Block.Align = 0) and (Block.Y2 > Last.Y1) and (S[1] in ['a'..'z']) and
        (Last.Text[Length(Last.Text)] in ['a'..'z', ',', '-']) then
      begin
        S := Last.Spans[High(Last.Spans)].Text;
        if S[Length(S)] = '-' then
          SetLength(S, Length(S) - 1)
        else
          S := S + ' ';
        Last.Spans[High(Last.Spans)].Text := S;
        for I := 0 to High(Block.Spans) do
          AddSpan(Last.Spans, Block.Spans[I].Text, Block.Spans[I]);
        Block.Free;
        Exit;
      end;
    end;
    FBlocks.Add(Block);
  end;

  { Tables and pictures take their place among the lines. }
  procedure AddThing(Block: TPdfBlock; const X1, Y1, X2, Y2: Double);
  var
    N: Integer;
  begin
    Block.X1 := X1;
    Block.Y1 := Y1;
    Block.X2 := X2;
    Block.Y2 := Y2;
    N := Length(Pieces);
    SetLength(Pieces, N + 1);
    Pieces[N] := Default(TPiece);
    Pieces[N].X1 := X1;
    Pieces[N].Y1 := Y1;
    Pieces[N].X2 := X2;
    Pieces[N].Y2 := Y2;
    Pieces[N].Base := Y2;
    Pieces[N].Size := 1;
    Pieces[N].Block := Block;
  end;

  { The text of a piece behind another one }
  procedure Join(var Spans: TPdfSpans; const Piece: TPiece; IsFirst: Boolean; From: Integer);
  var
    I: Integer;
    A, B: LongWord;
    Look: TPdfSpan;
    S: string;
  begin
    if not IsFirst and (Spans <> nil) then
    begin
      S := Spans[High(Spans)].Text;
      { A hyphen at the end of a line, with the space behind it }
      if (Length(S) > 2) and (S[Length(S)] = ' ') and (S[Length(S) - 1] = '-') then
        SetLength(S, Length(S) - 1);
      A := LastCode(S);
      B := FirstCode(Text.Letters[From].Text);
      if (A = Ord('-')) and (Length(S) > 1) and (S[Length(S) - 1] in ['a'..'z']) and
        (B >= Ord('a')) and (B <= Ord('z')) then
        { A word that was cut in two }
        Spans[High(Spans)].Text := Copy(S, 1, Length(S) - 1)
      else if (A = 32) or (B = 32) or IsHan(A) or IsHan(B) then
      else if IsHangul(A) and IsHangul(B) and FHasSpaceEnds then
      else
        Spans[High(Spans)].Text := S + ' ';
    end;
    for I := From to Piece.Last do
    begin
      Look := SpanOf(Text.Letters[I]);
      if (Trim(Text.Letters[I].Text) = '') and (Spans <> nil) then
        Look := Spans[High(Spans)];
      AddSpan(Spans, Text.Letters[I].Text, Look);
    end;
  end;

  procedure TrimSpans(var Spans: TPdfSpans);
  begin
    while Spans <> nil do
    begin
      Spans[0].Text := TrimLeft(Spans[0].Text);
      if Spans[0].Text <> '' then Break;
      Delete(Spans, 0, 1);
    end;
    while Spans <> nil do
    begin
      Spans[High(Spans)].Text := TrimRight(Spans[High(Spans)].Text);
      if Spans[High(Spans)].Text <> '' then Break;
      SetLength(Spans, High(Spans));
    end;
  end;

  procedure SortPieces(var List: TPieceList);
  var
    I, K, V: Integer;

    function Before(A, B: Integer): Boolean;
    begin
      { The same line from left to right, and otherwise from the top down }
      if Abs(Pieces[A].Base - Pieces[B].Base) < Min(Pieces[A].Size, Pieces[B].Size) * 0.4 then
        Result := Pieces[A].X1 < Pieces[B].X1
      else
        Result := Pieces[A].Base > Pieces[B].Base;
    end;

  begin
    for I := 1 to High(List) do
    begin
      V := List[I];
      K := I - 1;
      while (K >= 0) and Before(V, List[K]) do
      begin
        List[K + 1] := List[K];
        Dec(K);
      end;
      List[K + 1] := V;
    end;
  end;

  { Where the text of a cell stands between its sides }
  function AlignOf(const List: TPieceList; Left, Right: Double): Integer;
  var
    I: Integer;
    A, B: Double;
  begin
    A := 1E30;
    B := 1E30;
    for I := 0 to High(List) do
    begin
      A := Min(A, Pieces[List[I]].X1 - Left);
      B := Min(B, Right - Pieces[List[I]].X2);
    end;
    Result := 0;
    if (A > 5) and (Abs(A - B) < Max(3, (Right - Left) * 0.06)) then
      Result := 1
    else if (B < 9) and (A > B + 8) then
      Result := 2;
  end;

  procedure MakeTable(const Grid: TGrid);
  var
    Block: TPdfBlock;
    R, C, I, K, Rows, Cols: Integer;
    CX, CY: Double;
    List: TPieceList;
    LastBase: Double;
    Used: Boolean;

    { Whether a line is drawn along the side of a cell }
    function HasLevel(Y, A, B: Double): Boolean;
    var
      J: Integer;
      Covered: Double;
    begin
      Covered := 0;
      for J := 0 to High(Text.Rules) do
        with Text.Rules[J] do
          if (Abs((Y1 + Y2) / 2 - Y) < 3) and (Y2 - Y1 < 4) then
            Covered := Covered + Max(0, Min(X2, B) - Max(X1, A));
      Result := Covered > (B - A) * 0.5;
    end;

    function HasUpright(X, A, B: Double): Boolean;
    var
      J: Integer;
      Covered: Double;
    begin
      Covered := 0;
      for J := 0 to High(Text.Rules) do
        with Text.Rules[J] do
          if (Abs((X1 + X2) / 2 - X) < 3) and (X2 - X1 < 4) then
            Covered := Covered + Max(0, Min(Y2, B) - Max(Y1, A));
      Result := Covered > (B - A) * 0.5;
    end;

  begin
    Rows := High(Grid.Ys);
    Cols := High(Grid.Xs);
    Block := TPdfBlock.Create;
    Block.Kind := bkTable;
    SetLength(Block.Cells, Rows, Cols);
    SetLength(Block.ColWidths, Cols);
    for C := 0 to Cols - 1 do
      Block.ColWidths[C] := Grid.Xs[C + 1] - Grid.Xs[C];
    for R := 0 to Rows - 1 do
      for C := 0 to Cols - 1 do
      begin
        Block.Cells[R][C].ColSpan := 1;
        Block.Cells[R][C].RowSpan := 1;
      end;
    { Cells without a line between them are one. }
    for R := 0 to Rows - 1 do
      for C := 0 to Cols - 1 do
      begin
        if Block.Cells[R][C].ColSpan = 0 then Continue;
        while (C + Block.Cells[R][C].ColSpan < Cols) and
          (Block.Cells[R][C + Block.Cells[R][C].ColSpan].ColSpan = 1) and
          not HasUpright(Grid.Xs[C + Block.Cells[R][C].ColSpan], Grid.Ys[R + 1], Grid.Ys[R]) do
        begin
          Block.Cells[R][C + Block.Cells[R][C].ColSpan].ColSpan := 0;
          Inc(Block.Cells[R][C].ColSpan);
        end;
        repeat
          I := R + Block.Cells[R][C].RowSpan;
          if (I >= Rows) or HasLevel(Grid.Ys[I], Grid.Xs[C], Grid.Xs[C +
            Block.Cells[R][C].ColSpan]) then Break;
          Used := False;
          for K := C to C + Block.Cells[R][C].ColSpan - 1 do
            Used := Used or (Block.Cells[I][K].ColSpan <> 1);
          for K := C + 1 to C + Block.Cells[R][C].ColSpan - 1 do
            Used := Used or HasUpright(Grid.Xs[K], Grid.Ys[I + 1], Grid.Ys[I]);
          if Used then Break;
          for K := C to C + Block.Cells[R][C].ColSpan - 1 do
            Block.Cells[I][K].ColSpan := 0;
          Inc(Block.Cells[R][C].RowSpan);
        until False;
      end;
    for R := 0 to Rows - 1 do
      for C := 0 to Cols - 1 do
      begin
        if Block.Cells[R][C].ColSpan = 0 then Continue;
        List := nil;
        for I := 0 to High(Pieces) do
        begin
          if Pieces[I].IsTaken or (Pieces[I].Block <> nil) then Continue;
          CX := (Pieces[I].X1 + Pieces[I].X2) / 2;
          CY := (Pieces[I].Y1 + Pieces[I].Y2) / 2;
          if (CX > Grid.Xs[C]) and (CX < Grid.Xs[C + Block.Cells[R][C].ColSpan]) and
            (CY < Grid.Ys[R]) and (CY > Grid.Ys[R + Block.Cells[R][C].RowSpan]) then
          begin
            Pieces[I].IsTaken := True;
            SetLength(List, Length(List) + 1);
            List[High(List)] := I;
          end;
        end;
        SortPieces(List);
        LastBase := 0;
        for I := 0 to High(List) do
        begin
          with Block.Cells[R][C] do
          begin
            { Lines of a cell that end early stay lines. }
            if (I > 0) and (Abs(LastBase - Pieces[List[I]].Base) > Pieces[List[I]].Size * 0.4) and
              (Spans <> nil) and (Pieces[List[I - 1]].X2 < Grid.Xs[C + ColSpan] -
              (Grid.Xs[C + ColSpan] - Grid.Xs[C]) * 0.25) then
            begin
              Spans[High(Spans)].Text := TrimRight(Spans[High(Spans)].Text) + #10;
              Join(Spans, Pieces[List[I]], True, Pieces[List[I]].First);
            end
            else
              Join(Spans, Pieces[List[I]], I = 0, Pieces[List[I]].First);
          end;
          LastBase := Pieces[List[I]].Base;
        end;
        TrimSpans(Block.Cells[R][C].Spans);
        if List <> nil then
          Block.Cells[R][C].Align := AlignOf(List, Grid.Xs[C], Grid.Xs[C +
            Block.Cells[R][C].ColSpan]);
        CX := (Grid.Xs[C] + Grid.Xs[C + 1]) / 2;
        CY := (Grid.Ys[R] + Grid.Ys[R + 1]) / 2;
        for I := 0 to High(Text.Rules) do
          with Text.Rules[I] do
            if IsFill and (X1 < CX) and (X2 > CX) and (Y1 < CY) and (Y2 > CY) and
              (Color <> $FFFFFFFF) and (X2 - X1 < (PageX2 - PageX1) * 0.98) then
            begin
              Block.Cells[R][C].HasFill := True;
              Block.Cells[R][C].Fill := Color;
            end;
      end;
    AddThing(Block, Grid.X1, Grid.Y1, Grid.X2, Grid.Y2);
  end;

  { Lines that belong together become a paragraph, a heading or an item. }
  procedure MakeParagraphs(const List: TPieceList; Left, Right: Double);
  var
    I, K, Rest, From: Integer;
    Block: TPdfBlock;
    P, Before: ^TPiece;
    Sign, S: string;
    IsNumbered, IsItem, IsNew, IsCentered, WasCentered: Boolean;
    Gap, LastGap, Head, Edge: Double;
    Lines, Bold: Integer;
    { For each line, how far to the right the lines around it go }
    Runs: array of Double;

    { Text beside a picture is narrower than its column. }
    procedure FindRuns;
    var
      A, B, J: Integer;
      Far: Double;
    begin
      Runs := nil;
      SetLength(Runs, Length(List));
      A := 0;
      while A <= High(List) do
      begin
        B := A;
        Far := Pieces[List[A]].X2;
        while (B < High(List)) and (Pieces[List[B + 1]].Block = nil) and
          (Pieces[List[B]].Block = nil) and
          (Pieces[List[B]].Base - Pieces[List[B + 1]].Base < Pieces[List[A]].Size * 2) and
          (Abs(Pieces[List[B + 1]].X1 - Pieces[List[A]].X1) < Pieces[List[A]].Size * 2.5) do
        begin
          Inc(B);
          Far := Max(Far, Pieces[List[B]].X2);
        end;
        if (B - A < 3) or (Far - Pieces[List[A]].X1 < (Right - Left) * 0.35) then
          Far := Right;
        for J := A to B do
          Runs[J] := Far;
        A := B + 1;
      end;
    end;

    procedure Finish;
    var
      J: Integer;
    begin
      if Block = nil then Exit;
      TrimSpans(Block.Spans);
      if Block.Spans = nil then
      begin
        FreeAndNil(Block);
        Exit;
      end;
      { Larger than the text, and not too long. A row of dashes is no heading. }
      Head := 0;
      Bold := 0;
      for J := 0 to High(Block.Spans) do
      begin
        Head := Max(Head, Block.Spans[J].Size);
        Bold := Bold + Ord(Block.Spans[J].IsBold);
      end;
      if (Block.Kind = bkParagraph) and (Length(Block.Text) < 300) and (Lines <= 4) and
        HasWords(Block.Text) then
      begin
        for J := 0 to High(FHeads) do
          if (Head > FHeads[J] - 1) and (Block.Kind = bkParagraph) then
          begin
            Block.Kind := bkHeading;
            Block.Level := J + 1;
          end;
        { A short line in bold letters alone }
        if (Block.Kind = bkParagraph) and (Lines = 1) and (Bold = Length(Block.Spans)) and
          (Length(Block.Text) < 120) and (Head >= FBody - 0.6) and
          not (Block.Text[Length(Block.Text)] in ['.', ',', ':', ';']) and
          (Pos(#10, Block.Text) = 0) then
        begin
          Block.Kind := bkHeading;
          Block.Level := Min(6, Length(FHeads) + 1);
        end;
      end;
      if IsCentered and (Block.Kind <> bkItem) then
        Block.Align := 1
      else if (Block.X1 > Left + (Right - Left) * 0.45) and (Abs(Block.X2 - Right) < 6) and
        (Lines = 1) then
        Block.Align := 2;
      AddBlock(Block);
      Block := nil;
    end;

    { In the middle of the column, with room on both sides }
    function IsMiddle(const A: TPiece): Boolean;
    begin
      Result := (Abs((A.X1 - Left) - (Right - A.X2)) < Max(4, (Right - Left) * 0.02)) and
        (A.X1 - Left > (Right - Left) * 0.06);
    end;

  begin
    Block := nil;
    Before := nil;
    LastGap := 0;
    Lines := 0;
    IsCentered := False;
    FindRuns;
    for I := 0 to High(List) do
    begin
      P := @Pieces[List[I]];
      if P.Block <> nil then
      begin
        Finish;
        P.Block.Left := P.X1 - Left;
        if (P.Block.Kind = bkPicture) and IsMiddle(P^) then
          P.Block.Align := 1;
        AddBlock(P.Block);
        Before := nil;
        Continue;
      end;
      From := P.First;
      while (From < P.Last) and (Trim(Text.Letters[From].Text) = '') do
        Inc(From);
      S := Text.TextOf(From, P.Last);
      IsItem := ReadSign(S, Sign, IsNumbered, Rest);
      WasCentered := IsCentered;
      IsNew := Block = nil;
      Gap := 0;
      if not IsNew then
      begin
        Gap := Before.Base - P.Base;
        if Gap < P.Size * 0.4 then
          { The same line, after a gap }
          IsNew := False
        else
        begin
          IsNew := IsItem or (Abs(P.Size - Before.Size) > 1.1) or (Gap > Max(P.Size,
            Before.Size) * 1.95) or (LastGap > 0) and (Gap > LastGap * 1.35);
          { The line before had room for the next word. }
          if not IsNew and not (IsMiddle(P^) and WasCentered) then
          begin
            K := From;
            while (K < P.Last) and (Text.Letters[K].Text <> ' ') and
              not IsHan(FirstCode(Text.Letters[K].Text)) do
              Inc(K);
            Edge := Runs[I - 1];
            if Lines > 1 then
              Edge := Block.X2;
            IsNew := Edge - Before.X2 > Text.Letters[K].Quad.Right - P.X1 + P.Size * 1.5;
          end;
          { It begins further in, and the lines before did not. }
          if not IsNew and (Block.Kind = bkParagraph) and (Lines > 1) and
            (P.X1 > Before.X1 + P.Size * 0.8) and not IsMiddle(P^) then
            IsNew := True;
          { The first letters are bold, and those before were not, or the other way round. }
          if not IsNew and (SpanOf(Text.Letters[From]).IsBold <> SpanOf(Text.Letters[
            Before.Last]).IsBold) and (Before.X2 < Right - (Right - Left) * 0.12) then
            IsNew := True;
          if not IsNew and WasCentered and not IsMiddle(P^) then
            IsNew := True;
        end;
      end;
      if IsNew then
      begin
        Finish;
        Block := TPdfBlock.Create;
        Block.Kind := bkParagraph;
        Block.X1 := P.X1;
        Block.X2 := P.X2;
        Block.Y1 := P.Y1;
        Block.Y2 := P.Y2;
        Block.Left := P.X1 - Left;
        Lines := 1;
        LastGap := 0;
        IsCentered := IsMiddle(P^);
        if IsItem then
        begin
          Block.Kind := bkItem;
          Block.Sign := Sign;
          Block.IsNumbered := IsNumbered;
          Block.Level := EnsureRange(Trunc((P.X1 - Left) / Max(P.Size * 1.6, 12)), 0, 5);
          { Behind the sign }
          K := 1;
          while (From < P.Last) and (K < Rest) do
          begin
            Inc(K, Length(Text.Letters[From].Text));
            Inc(From);
          end;
        end;
        Join(Block.Spans, P^, True, From);
      end
      else
      begin
        if Gap >= P.Size * 0.4 then
        begin
          Inc(Lines);
          LastGap := Gap;
          if Lines = 2 then
            Block.Indent := Block.X1 - P.X1;
        end;
        { Lines that begin at the same place are full, and only narrower than the column. }
        IsCentered := IsCentered and IsMiddle(P^) and ((Gap < P.Size * 0.4) or
          (Abs(P.X1 - Before.X1) > 1.5) or (Abs(P.X2 - Before.X2) > 6));
        Join(Block.Spans, P^, False, From);
        Block.X1 := Min(Block.X1, P.X1);
        Block.X2 := Max(Block.X2, P.X2);
        Block.Y1 := Min(Block.Y1, P.Y1);
        Block.Left := Block.X1 - Left;
      end;
      Before := P;
    end;
    Finish;
  end;

  { Columns of text without lines around them, whose rows stand side by side: a table }
  procedure MakeOpenTable(const List: TPieceList; const Edges: array of Double);
  var
    Table: TPdfBlock;
    I, K, C, Rows, Cols: Integer;
    LastBase: Double;
    X1, X2, Y1, Y2: Double;
  begin
    Table := TPdfBlock.Create;
    Table.Kind := bkTable;
    Cols := High(Edges);
    SetLength(Table.ColWidths, Cols);
    for C := 0 to Cols - 1 do
      Table.ColWidths[C] := Edges[C + 1] - Edges[C];
    Rows := 0;
    LastBase := 0;
    X1 := 1E30;
    X2 := -1E30;
    Y1 := 1E30;
    Y2 := -1E30;
    for I := 0 to High(List) do
      with Pieces[List[I]] do
      begin
        if (Rows = 0) or (LastBase - Base > Size * 0.4) then
        begin
          Inc(Rows);
          SetLength(Table.Cells, Rows, Cols);
          for C := 0 to Cols - 1 do
          begin
            Table.Cells[Rows - 1][C].ColSpan := 1;
            Table.Cells[Rows - 1][C].RowSpan := 1;
          end;
          LastBase := Base;
        end;
        K := 0;
        while (K < Cols - 1) and ((X1 + X2) / 2 > Edges[K + 1]) do
          Inc(K);
        Join(Table.Cells[Rows - 1][K].Spans, Pieces[List[I]],
          Table.Cells[Rows - 1][K].Spans = nil, First);
      end;
    for I := 0 to High(List) do
    begin
      X1 := Min(X1, Pieces[List[I]].X1);
      X2 := Max(X2, Pieces[List[I]].X2);
      Y1 := Min(Y1, Pieces[List[I]].Y1);
      Y2 := Max(Y2, Pieces[List[I]].Y2);
    end;
    for I := 0 to Rows - 1 do
      for C := 0 to Cols - 1 do
        TrimSpans(Table.Cells[I][C].Spans);
    Table.X1 := X1;
    Table.Y1 := Y1;
    Table.X2 := X2;
    Table.Y2 := Y2;
    AddBlock(Table);
  end;

  { Columns stand beside each other for some lines, and what goes over all of them is between. So
    the lines are gone through from the top as long as a gap goes on through them. }
  procedure Cut(const List: TPieceList; Depth: Integer);
  var
    Order, Plain, Part: TPieceList;
    Used: array of Boolean;
    Edges, BestEdges: array of Double;
    I, J, K, N, C, BestTill, Since, Rows, Even: Integer;
    Left, Right, Fill, W: Double;
    Counts: array of Integer;
    SameBefore, IsTable, IsGood, HasThing: Boolean;

    { The middles of all gaps, with the outer edges around them }
    procedure FindEdges;
    var
      X, From: Integer;
    begin
      SetLength(Edges, 1);
      Edges[0] := Left - 1;
      X := 0;
      while (X < Length(Used)) and not Used[X] do
        Inc(X);
      From := -1;
      while X < Length(Used) do
      begin
        if Used[X] then
        begin
          if (From >= 0) and (X - From >= Max(7, FBody * 0.8)) then
          begin
            SetLength(Edges, Length(Edges) + 1);
            Edges[High(Edges)] := Left + (X + From) / 2;
          end;
          From := -1;
        end
        else if From < 0 then
          From := X;
        Inc(X);
      end;
      SetLength(Edges, Length(Edges) + 1);
      Edges[High(Edges)] := Right + 1;
    end;

    procedure Flush;
    begin
      if Plain <> nil then
        MakeParagraphs(Plain, Left, Right);
      Plain := nil;
    end;

    procedure Put(var Target: TPieceList; Item: Integer);
    begin
      SetLength(Target, Length(Target) + 1);
      Target[High(Target)] := Item;
    end;

    function ColumnOf(const P: TPiece): Integer;
    begin
      Result := 0;
      while (Result < High(BestEdges) - 1) and ((P.X1 + P.X2) / 2 > BestEdges[Result + 1]) do
        Inc(Result);
    end;

  begin
    if List = nil then Exit;
    Order := Copy(List);
    SortPieces(Order);
    Left := 1E30;
    Right := -1E30;
    for I := 0 to High(Order) do
    begin
      Left := Min(Left, Pieces[Order[I]].X1);
      Right := Max(Right, Pieces[Order[I]].X2);
    end;
    if (Depth > 5) or (Length(Order) < 6) or (Right - Left > 5000) then
    begin
      MakeParagraphs(Order, Left, Right);
      Exit;
    end;
    Plain := nil;
    I := 0;
    while I <= High(Order) do
    begin
      Used := nil;
      SetLength(Used, Ceil(Right - Left) + 2);
      BestTill := -1;
      BestEdges := nil;
      Since := 0;
      for J := I to High(Order) do
      begin
        with Pieces[Order[J]] do
          for K := Max(0, Trunc(X1 - Left)) to Min(High(Used), Trunc(X2 - Left)) do
            Used[K] := True;
        FindEdges;
        if Length(Edges) > 2 then
        begin
          { Fewer gaps are the better sign as long as one is left. }
          BestTill := J;
          SetLength(BestEdges, Length(Edges));
          for K := 0 to High(Edges) do
            BestEdges[K] := Edges[K];
          Since := 0;
        end
        else
        begin
          Inc(Since);
          if (BestTill >= 0) or (Since > 3) then Break;
        end;
      end;
      IsGood := BestTill - I >= 5;
      IsTable := False;
      if IsGood then
      begin
        N := High(BestEdges);
        Counts := nil;
        SetLength(Counts, N);
        Fill := 0;
        Rows := 0;
        Even := 0;
        SameBefore := True;
        HasThing := False;
        for J := I to BestTill do
        begin
          C := ColumnOf(Pieces[Order[J]]);
          Inc(Counts[C]);
          HasThing := HasThing or (Pieces[Order[J]].Block <> nil);
          W := BestEdges[C + 1] - BestEdges[C];
          Fill := Fill + (Pieces[Order[J]].X2 - Pieces[Order[J]].X1) / Max(1, W);
          if (J > I) and (Abs(Pieces[Order[J]].Base - Pieces[Order[J - 1]].Base) < 1.5) then
          begin
            if not SameBefore then
              Inc(Even);
            SameBefore := True;
          end
          else
          begin
            Inc(Rows);
            SameBefore := False;
          end;
        end;
        Fill := Fill / (BestTill - I + 1);
        IsTable := not HasThing and (Rows >= 3) and (Even >= Rows * 0.7) and (N <= 20) and
          ((Fill < 0.62) or (N >= 3) and (Fill < 0.75));
        for C := 0 to N - 1 do
          IsGood := IsGood and ((Counts[C] >= 3) or IsTable and (Counts[C] >= 2));
        if not IsTable then
          for C := 0 to N - 1 do
            IsGood := IsGood and (BestEdges[C + 1] - BestEdges[C] > (Right - Left) * 0.13);
      end;
      if not IsGood then
      begin
        Put(Plain, Order[I]);
        Inc(I);
        Continue;
      end;
      Flush;
      if IsTable then
      begin
        Part := Copy(Order, I, BestTill - I + 1);
        MakeOpenTable(Part, BestEdges);
      end
      else
        for C := 0 to High(BestEdges) - 1 do
        begin
          Part := nil;
          for J := I to BestTill do
            if ColumnOf(Pieces[Order[J]]) = C then
              Put(Part, Order[J]);
          Cut(Part, Depth + 1);
        end;
      I := BestTill + 1;
    end;
    Flush;
  end;

  procedure AddPicture(const Data: TBytes; const Extension: string; X1, Y1, X2, Y2: Double);
  var
    Block: TPdfBlock;
  begin
    if Data = nil then Exit;
    Block := TPdfBlock.Create;
    Block.Kind := bkPicture;
    Block.Picture := Data;
    Block.Extension := Extension;
    Block.Width := X2 - X1;
    Block.Height := Y2 - Y1;
    AddThing(Block, X1, Y1, X2, Y2);
  end;

var
  I, W, H, Before: Integer;
  List: TPieceList;
  Data: TBytes;
  Extension: string;
begin
  PageBox(FDoc[Index], PageX1, PageY1, PageX2, PageY2);
  Pieces := nil;
  Grids := FindGrids(Text);
  MakePieces;
  Before := Length(Pieces);
  { Small tables within a larger one are taken first. }
  for I := High(Grids) downto 0 do
    MakeTable(Grids[I]);
  for I := 0 to High(Text.Pictures) do
    with Text.Pictures[I] do
    begin
      if (Right - Left < 16) or (Top - Bottom < 16) then Continue;
      if (Right < PageX1) or (Left > PageX2) or (Top < PageY1) or (Bottom > PageY2) then Continue;
      { What is behind all of the text is only the ground. }
      if (Before > 8) and ((Right - Left) * (Top - Bottom) > (PageX2 - PageX1) *
        (PageY2 - PageY1) * 0.85) then Continue;
      Data := PictureFile(Stream, Extension, W, H);
      AddPicture(Data, Extension, Max(Left, PageX1), Max(Bottom, PageY1), Min(Right, PageX2),
        Min(Top, PageY2));
    end;
  { A page that has only drawings goes along as a picture. }
  if (Pieces = nil) and (Text.Rules <> nil) then
    AddPicture(PageToPicture(FDoc, Index, 150, False), 'png', PageX1, PageY1, PageX2, PageY2);
  List := nil;
  for I := 0 to High(Pieces) do
    if not Pieces[I].IsTaken then
    begin
      SetLength(List, Length(List) + 1);
      List[High(List)] := I;
    end;
  Cut(List, 0);
end;

{ Writers }

function XmlEscape(const Text: string): string;
var
  I: Integer;
begin
  Result := '';
  for I := 1 to Length(Text) do
    case Text[I] of
      '&': Result := Result + '&amp;';
      '<': Result := Result + '&lt;';
      '>': Result := Result + '&gt;';
      '"': Result := Result + '&quot;';
      #9, #10, #13: Result := Result + Text[I];
      #0..#8, #11, #12, #14..#31: ;
    else
      Result := Result + Text[I];
    end;
end;

function PdfToMarkdown(Contents: TPdfContents; const Folder: string;
  out Files: TNamedBytesArray): string;
var
  Lines: TStringBuilder;
  Block: TPdfBlock;
  I, R, C, N: Integer;
  S: string;
  WasItem: Boolean;

  function Escape(const Text: string; InTable: Boolean): string;
  var
    P: Integer;
  begin
    Result := '';
    for P := 1 to Length(Text) do
    begin
      if (Text[P] in ['\', '*', '_', '`', '[', ']', '<']) or InTable and (Text[P] = '|') then
        Result := Result + '\';
      if Text[P] <> #10 then
        Result := Result + Text[P]
      else if InTable then
        Result := Result + '<br>'
      else
        Result := Result + '  '#10;
    end;
  end;

  function Inline_(const Spans: TPdfSpans; InTable, IsPlain: Boolean): string;
  var
    K, From, Till: Integer;
    T, Mark: string;
  begin
    Result := '';
    for K := 0 to High(Spans) do
    begin
      T := Spans[K].Text;
      Mark := '';
      if Spans[K].IsBold and not IsPlain then
        Mark := '**';
      if Spans[K].IsItalic then
        Mark := Mark + '*';
      if (Mark = '') or (Trim(T) = '') then
      begin
        Result := Result + Escape(T, InTable);
        Continue;
      end;
      { Signs stand right beside letters. }
      From := 1;
      while T[From] <= ' ' do
        Inc(From);
      Till := Length(T);
      while T[Till] <= ' ' do
        Dec(Till);
      Result := Result + Copy(T, 1, From - 1) + Mark + Escape(Copy(T, From, Till - From + 1),
        InTable) + Mark + Copy(T, Till + 1, MaxInt);
    end;
    { Spans that differ only in size or color }
    Result := StringReplace(Result, '****', '', [rfReplaceAll]);
  end;

begin
  Files := nil;
  N := 0;
  WasItem := False;
  Lines := TStringBuilder.Create;
  try
    for I := 0 to Contents.Count - 1 do
    begin
      Block := Contents[I];
      if Block.Kind = bkPageBreak then Continue;
      if (Lines.Length > 0) then
        if WasItem and (Block.Kind = bkItem) then
          Lines.Append(#10)
        else
          Lines.Append(#10#10);
      WasItem := Block.Kind = bkItem;
      case Block.Kind of
        bkHeading:
          Lines.Append(StringOfChar('#', Min(6, Block.Level)) + ' ' +
            StringReplace(Inline_(Block.Spans, False, True), '  '#10, ' ', [rfReplaceAll]));
        bkParagraph:
        begin
          S := Inline_(Block.Spans, False, False);
          if (S <> '') and (S[1] in ['#', '+', '-', '>']) then
            S := '\' + S;
          Lines.Append(S);
        end;
        bkItem:
        begin
          S := '-';
          if Block.IsNumbered then
          begin
            S := StringReplace(Block.Sign, '(', '', []);
            if not (S[1] in ['0'..'9']) then
              S := '- ' + Block.Sign;
          end;
          Lines.Append(StringOfChar(' ', Block.Level * 4) + S + ' ' + Inline_(Block.Spans,
            False, False));
        end;
        bkPicture:
        begin
          Inc(N);
          S := Folder + '/image-' + IntToStr(N) + '.' + Block.Extension;
          SetLength(Files, N);
          Files[N - 1] := NamedBytes(S, Block.Picture);
          Lines.Append('![](' + StringReplace(S, ' ', '%20', [rfReplaceAll]) + ')');
        end;
        bkTable:
          for R := 0 to High(Block.Cells) do
          begin
            if R > 0 then
              Lines.Append(#10);
            Lines.Append('|');
            for C := 0 to High(Block.Cells[R]) do
              Lines.Append(' ' + Inline_(Block.Cells[R][C].Spans, True, False) + ' |');
            if R = 0 then
            begin
              Lines.Append(#10'|');
              for C := 0 to High(Block.Cells[R]) do
                Lines.Append(' --- |');
            end;
          end;
      end;
    end;
    if Lines.Length > 0 then
      Lines.Append(#10);
    Result := Lines.ToString;
  finally
    Lines.Free;
  end;
end;

function HexColor(Color: TRgba): string;
begin
  Result := IntToHex(Color and $FF, 2) + IntToHex(Color shr 8 and $FF, 2) +
    IntToHex(Color shr 16 and $FF, 2);
end;

const
  XmlHead = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10;
  WordSpace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  RelsSpace = 'http://schemas.openxmlformats.org/package/2006/relationships';
  OfficeRels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function PdfToWord(Contents: TPdfContents; Doc: TPdfDocument): TBytes;
var
  Body, Rels: TStringBuilder;
  Files: TNamedBytesArray;
  Pictures, I, Page: Integer;
  Block: TPdfBlock;
  IsBroken: Boolean;
  Left, Right, Top, Bottom, W, H, X1, X2, Y1, Y2: Double;

  function Twips(Points: Double): string;
  begin
    Result := IntToStr(Round(Points * 20));
  end;

  function Runs(const Spans: TPdfSpans; IsHeading: Boolean): string;
  var
    K, P: Integer;
    Look, T: string;
  begin
    Result := '';
    for K := 0 to High(Spans) do
    begin
      Look := '';
      if (Spans[K].Family <> '') and (Spans[K].Family <> Contents.BodyFamily) then
        Look := Look + '<w:rFonts w:ascii="' + XmlEscape(Spans[K].Family) + '" w:eastAsia="' +
          XmlEscape(Spans[K].Family) + '" w:hAnsi="' + XmlEscape(Spans[K].Family) + '"/>';
      if Spans[K].IsBold then
        Look := Look + '<w:b/>'
      else if IsHeading then
        Look := Look + '<w:b w:val="0"/>';
      if Spans[K].IsItalic then
        Look := Look + '<w:i/>';
      if Spans[K].Color and $FFFFFF <> 0 then
        Look := Look + '<w:color w:val="' + HexColor(Spans[K].Color) + '"/>';
      if IsHeading or (Abs(Spans[K].Size - Contents.BodySize) > 0.4) then
        Look := Look + '<w:sz w:val="' + IntToStr(Max(2, Round(Spans[K].Size * 2))) +
          '"/><w:szCs w:val="' + IntToStr(Max(2, Round(Spans[K].Size * 2))) + '"/>';
      if Look <> '' then
        Look := '<w:rPr>' + Look + '</w:rPr>';
      T := Spans[K].Text;
      repeat
        P := Pos(#10, T);
        if P = 0 then
          P := Length(T) + 1;
        Result := Result + '<w:r>' + Look + '<w:t xml:space="preserve">' +
          XmlEscape(Copy(T, 1, P - 1)) + '</w:t></w:r>';
        if P <= Length(T) then
          Result := Result + '<w:r><w:br/></w:r>';
        System.Delete(T, 1, P);
      until T = '';
    end;
  end;

  procedure AddParagraph(const Look, Inner: string);
  begin
    Body.Append('<w:p><w:pPr>');
    { The order of the parts is fixed: the style, and then the break. }
    if Pos('<w:pStyle', Look) = 1 then
    begin
      Body.Append(Copy(Look, 1, Pos('/>', Look) + 1));
      if IsBroken then
        Body.Append('<w:pageBreakBefore/>');
      Body.Append(Copy(Look, Pos('/>', Look) + 2, MaxInt));
    end
    else
    begin
      if IsBroken then
        Body.Append('<w:pageBreakBefore/>');
      Body.Append(Look);
    end;
    Body.Append('</w:pPr>' + Inner + '</w:p>');
    IsBroken := False;
  end;

  function Aligned(Align: Integer): string;
  begin
    case Align of
      1: Result := '<w:jc w:val="center"/>';
      2: Result := '<w:jc w:val="right"/>';
    else
      Result := '';
    end;
  end;

  procedure AddTable;
  var
    R, C, K, Span: Integer;
    Total, Scale: Double;
    Merge: string;
  begin
    { Two tables that touch would become one. }
    if IsBroken or (I > 0) and (Contents[I - 1].Kind = bkTable) then
      AddParagraph('<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>', '');
    Total := 0;
    for C := 0 to High(Block.ColWidths) do
      Total := Total + Block.ColWidths[C];
    Scale := Min(1, (W - Left - Right) / Max(1, Total));
    Body.Append('<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="' +
      Twips(Total * Scale) + '" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>');
    for C := 0 to High(Block.ColWidths) do
      Body.Append('<w:gridCol w:w="' + Twips(Block.ColWidths[C] * Scale) + '"/>');
    Body.Append('</w:tblGrid>');
    for R := 0 to High(Block.Cells) do
    begin
      Body.Append('<w:tr>');
      C := 0;
      while C <= High(Block.Cells[R]) do
      begin
        Merge := '';
        Span := Block.Cells[R][C].ColSpan;
        if Span = 0 then
        begin
          { The cell above goes over this one. }
          for K := R - 1 downto 0 do
            if Block.Cells[K][C].ColSpan > 0 then
            begin
              Span := Block.Cells[K][C].ColSpan;
              Break;
            end;
          Span := Max(1, Span);
          Merge := '<w:vMerge/>';
        end
        else if Block.Cells[R][C].RowSpan > 1 then
          Merge := '<w:vMerge w:val="restart"/>';
        Total := 0;
        for K := C to Min(High(Block.ColWidths), C + Span - 1) do
          Total := Total + Block.ColWidths[K];
        Body.Append('<w:tc><w:tcPr><w:tcW w:w="' + Twips(Total * Scale) + '" w:type="dxa"/>');
        if Span > 1 then
          Body.Append('<w:gridSpan w:val="' + IntToStr(Span) + '"/>');
        Body.Append(Merge);
        if Block.Cells[R][C].HasFill then
          Body.Append('<w:shd w:val="clear" w:color="auto" w:fill="' +
            HexColor(Block.Cells[R][C].Fill) + '"/>');
        Body.Append('</w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/>' +
          Aligned(Block.Cells[R][C].Align) + '</w:pPr>' + Runs(Block.Cells[R][C].Spans, False) + '</w:p></w:tc>');
        Inc(C, Span);
      end;
      Body.Append('</w:tr>');
    end;
    Body.Append('</w:tbl>');
  end;

  procedure AddPicture;
  var
    CX, CY, Scale: Double;
    Size: string;
  begin
    Inc(Pictures);
    SetLength(Files, Length(Files) + 1);
    Files[High(Files)] := NamedBytes('word/media/image' + IntToStr(Pictures) + '.' +
      Block.Extension, Block.Picture);
    Rels.Append('<Relationship Id="rIdP' + IntToStr(Pictures) + '" Type="' + OfficeRels +
      '/image" Target="media/image' + IntToStr(Pictures) + '.' + Block.Extension + '"/>');
    Scale := Min(1, Min((W - Left - Right) / Block.Width, (H - Top - Bottom - 20) /
      Block.Height));
    CX := Block.Width * Scale * 12700;
    CY := Block.Height * Scale * 12700;
    Size := 'cx="' + IntToStr(Round(CX)) + '" cy="' + IntToStr(Round(CY)) + '"';
    AddParagraph(Aligned(Block.Align), '<w:r><w:drawing><wp:inline distT="0" distB="0" ' +
      'distL="0" distR="0"><wp:extent ' + Size + '/><wp:docPr id="' + IntToStr(Pictures) +
      '" name="Picture ' + IntToStr(Pictures) + '"/><a:graphic><a:graphicData uri="' +
      'http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr>' +
      '<pic:cNvPr id="' + IntToStr(Pictures) + '" name="Picture ' + IntToStr(Pictures) +
      '"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdP' +
      IntToStr(Pictures) + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>' +
      '<a:xfrm><a:off x="0" y="0"/><a:ext ' + Size + '/></a:xfrm><a:prstGeom prst="rect">' +
      '<a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline>' +
      '</w:drawing></w:r>');
  end;

  function Styles: string;
  var
    K: Integer;
    Family: string;
  begin
    Family := XmlEscape(Contents.BodyFamily);
    if Family = '' then
      Family := 'Calibri';
    Result := XmlHead + '<w:styles xmlns:w="' + WordSpace + '"><w:docDefaults><w:rPrDefault>' +
      '<w:rPr><w:rFonts w:ascii="' + Family + '" w:eastAsia="' + Family + '" w:hAnsi="' +
      Family + '" w:cs="' + Family + '"/><w:sz w:val="' +
      IntToStr(Max(2, Round(Contents.BodySize * 2))) + '"/><w:szCs w:val="' +
      IntToStr(Max(2, Round(Contents.BodySize * 2))) + '"/></w:rPr></w:rPrDefault>' +
      '<w:pPrDefault><w:pPr><w:spacing w:after="80" w:line="259" w:lineRule="auto"/></w:pPr>' +
      '</w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" ' +
      'w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>';
    for K := 1 to 6 do
      Result := Result + '<w:style w:type="paragraph" w:styleId="Heading' + IntToStr(K) +
        '"><w:name w:val="heading ' + IntToStr(K) + '"/><w:basedOn w:val="Normal"/>' +
        '<w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="160" ' +
        'w:after="80"/><w:outlineLvl w:val="' + IntToStr(K - 1) + '"/></w:pPr><w:rPr><w:b/>' +
        '</w:rPr></w:style>';
    Result := Result + '<w:style w:type="table" w:default="1" w:styleId="TableNormal">' +
      '<w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar>' +
      '<w:top w:w="0" w:type="dxa"/><w:left w:w="50" w:type="dxa"/><w:bottom w:w="0" ' +
      'w:type="dxa"/><w:right w:w="50" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' +
      '<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/>' +
      '<w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders>';
    for K := 0 to 5 do
      Result := Result + '<w:' + Copy('top    left   bottom right  insideHinsideV',
        K * 7 + 1, 7).Trim + ' w:val="single" w:sz="4" w:space="0" w:color="auto"/>';
    Result := Result + '</w:tblBorders></w:tblPr></w:style></w:styles>';
  end;

  function Numbering: string;
  var
    K: Integer;
  begin
    Result := XmlHead + '<w:numbering xmlns:w="' + WordSpace +
      '"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>';
    for K := 0 to 5 do
      Result := Result + '<w:lvl w:ilvl="' + IntToStr(K) + '"><w:start w:val="1"/>' +
        '<w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr>' +
        '<w:ind w:left="' + IntToStr(360 * (K + 1)) + '" w:hanging="360"/></w:pPr></w:lvl>';
    Result := Result + '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      '</w:numbering>';
  end;

  procedure Add(const Name, Text: string);
  begin
    SetLength(Files, Length(Files) + 1);
    Files[High(Files)] := NamedBytes(Name, Text);
  end;

begin
  Files := nil;
  Pictures := 0;
  IsBroken := False;
  { The first page says how large the paper is, and the text how wide the edges are. }
  W := 595;
  H := 842;
  Left := 1E30;
  Right := 1E30;
  Top := 1E30;
  Bottom := 1E30;
  Page := -1;
  for I := 0 to Contents.Count - 1 do
  begin
    Block := Contents[I];
    if Block.Kind = bkPageBreak then Continue;
    if Page < 0 then
    begin
      Page := Block.Page;
      Doc.PageSize(Page, W, H);
    end;
    PageBox(Doc[Block.Page], X1, Y1, X2, Y2);
    Left := Min(Left, Block.X1 - X1);
    Right := Min(Right, X2 - Block.X2);
    Top := Min(Top, Y2 - Block.Y2);
    Bottom := Min(Bottom, Block.Y1 - Y1);
  end;
  Left := EnsureRange(Left, 28, Min(100, W / 5));
  Right := EnsureRange(Right, 28, Min(100, W / 5));
  Top := EnsureRange(Top, 28, Min(100, H / 6));
  { More lines may be needed there than before. }
  Bottom := EnsureRange(Bottom, 28, 57);
  Body := TStringBuilder.Create;
  Rels := TStringBuilder.Create;
  try
    for I := 0 to Contents.Count - 1 do
    begin
      Block := Contents[I];
      case Block.Kind of
        bkPageBreak:
          IsBroken := I > 0;
        bkHeading:
          AddParagraph('<w:pStyle w:val="Heading' + IntToStr(Min(6, Block.Level)) + '"/>' +
            Aligned(Block.Align), Runs(Block.Spans, True));
        bkParagraph:
          if (Block.Align = 0) and (Block.Indent > 4) then
            AddParagraph('<w:ind w:left="' + Twips(Max(0, Block.Left)) + '" w:firstLine="' +
              Twips(Min(Block.Indent, 60)) + '"/>', Runs(Block.Spans, False))
          else if (Block.Align = 0) and (Block.Left > 8) and (Block.Left < W / 2) then
            AddParagraph('<w:ind w:left="' + Twips(Block.Left) + '"/>', Runs(Block.Spans, False))
          else
            AddParagraph(Aligned(Block.Align), Runs(Block.Spans, False));
        bkItem:
          if Block.IsNumbered then
            { The number stays as it is written, since lists may go on over other text. }
            AddParagraph('<w:tabs><w:tab w:val="left" w:pos="' + IntToStr(400 * (Block.Level +
              1)) + '"/></w:tabs><w:ind w:left="' + IntToStr(400 * (Block.Level + 1)) +
              '" w:hanging="400"/>', '<w:r><w:t>' + XmlEscape(Block.Sign) +
              '</w:t></w:r><w:r><w:tab/></w:r>' + Runs(Block.Spans, False))
          else
            AddParagraph('<w:numPr><w:ilvl w:val="' + IntToStr(Block.Level) +
              '"/><w:numId w:val="1"/></w:numPr>', Runs(Block.Spans, False));
        bkTable:
          AddTable;
        bkPicture:
          if (Block.Width > 0) and (Block.Height > 0) then
            AddPicture;
      end;
    end;
    { Behind a table a paragraph has to follow. }
    if (Contents.Count = 0) or (Contents[Contents.Count - 1].Kind = bkTable) then
      AddParagraph('', '');
    Add('[Content_Types].xml', XmlHead + '<Types xmlns="http://schemas.openxmlformats.org/' +
      'package/2006/content-types"><Default Extension="rels" ContentType="application/' +
      'vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="' +
      'application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension=' +
      '"jpeg" ContentType="image/jpeg"/><Override PartName="/word/document.xml" ContentType="' +
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-' +
      'officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ' +
      'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+' +
      'xml"/></Types>');
    Add('_rels/.rels', XmlHead + '<Relationships xmlns="' + RelsSpace + '"><Relationship ' +
      'Id="rId1" Type="' + OfficeRels + '/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>');
    Add('word/document.xml', XmlHead + '<w:document xmlns:w="' + WordSpace + '" xmlns:r="' +
      OfficeRels + '" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/' +
      'wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>' +
      Body.ToString + '<w:sectPr><w:pgSz w:w="' + Twips(W) + '" w:h="' + Twips(H) + '"' +
      Copy(' w:orient="landscape"', 1, 21 * Ord(W > H)) + '/><w:pgMar w:top="' + Twips(Top) +
      '" w:right="' + Twips(Right) + '" w:bottom="' + Twips(Bottom) + '" w:left="' +
      Twips(Left) + '" w:header="400" w:footer="400" w:gutter="0"/></w:sectPr></w:body>' +
      '</w:document>');
    Add('word/_rels/document.xml.rels', XmlHead + '<Relationships xmlns="' + RelsSpace +
      '"><Relationship Id="rId1" Type="' + OfficeRels + '/styles" Target="styles.xml"/>' +
      '<Relationship Id="rId2" Type="' + OfficeRels + '/numbering" Target="numbering.xml"/>' +
      Rels.ToString + '</Relationships>');
    Add('word/styles.xml', Styles);
    Add('word/numbering.xml', Numbering);
    Result := BuildZip(Files, LocalTimeToUniversal(Now));
  finally
    Body.Free;
    Rels.Free;
  end;
end;

{ The language that most letters are of }
function LanguageOf(Contents: TPdfContents): string;
var
  I, P: Integer;
  Hangul, Kana, Han, Latin: Integer;
  S: string;
  C: LongWord;
begin
  Hangul := 0;
  Kana := 0;
  Han := 0;
  Latin := 0;
  for I := 0 to Contents.Count - 1 do
  begin
    S := Contents[I].Text;
    P := 1;
    while P <= Length(S) do
    begin
      C := NextCode(S, P);
      if IsHangul(C) then
        Inc(Hangul)
      else if (C >= $3040) and (C < $3100) then
        Inc(Kana)
      else if (C >= $4E00) and (C < $A000) then
        Inc(Han)
      else if (C >= 65) and (C < $250) then
        Inc(Latin);
    end;
    if Hangul + Kana + Han + Latin > 20000 then Break;
  end;
  { Every syllable is a whole word of letters in others. }
  if (Hangul * 4 > Latin) and (Hangul >= Han div 2) then
    Result := 'ko'
  else if (Kana > 0) and (Kana * 10 > Han) and (Kana * 4 > Latin) then
    Result := 'ja'
  else if Han * 4 > Latin then
    Result := 'zh'
  else
    Result := 'en';
end;

function PdfToEpub(Contents: TPdfContents; Doc: TPdfDocument; const Title: string): TBytes;
var
  Book: TNewBook;
  Block: TPdfBlock;
  I, R, C, Top, N: Integer;
  Body, Tag, Target: string;
  OpenLists: Integer;

  function Runs(const Spans: TPdfSpans; IsPlain: Boolean): string;
  var
    K: Integer;
    T: string;
  begin
    Result := '';
    for K := 0 to High(Spans) do
    begin
      T := StringReplace(XmlEscape(Spans[K].Text), #10, '<br/>', [rfReplaceAll]);
      if Spans[K].IsItalic then
        T := '<em>' + T + '</em>';
      if Spans[K].IsBold and not IsPlain then
        T := '<strong>' + T + '</strong>';
      Result := Result + T;
    end;
    Result := StringReplace(Result, '</strong><strong>', '', [rfReplaceAll]);
    Result := StringReplace(Result, '</em><em>', '', [rfReplaceAll]);
  end;

  procedure CloseLists(Till: Integer);
  begin
    while OpenLists > Till do
    begin
      Body := Body + '</li>'#10'</ul>'#10;
      Dec(OpenLists);
    end;
  end;

  procedure FinishChapter;
  begin
    CloseLists(0);
    if Trim(Body) = '' then Exit;
    SetLength(Book.Chapters, Length(Book.Chapters) + 1);
    Book.Chapters[High(Book.Chapters)].Title := Target;
    Book.Chapters[High(Book.Chapters)].Body := Body;
    Body := '';
  end;

begin
  Book := Default(TNewBook);
  Book.Title := Title;
  if Book.Title = '' then
    Book.Title := Doc.Info.Title;
  for I := 0 to Contents.Count - 1 do
    if (Book.Title = '') and (Contents[I].Kind = bkHeading) then
      Book.Title := StringReplace(Contents[I].Text, #10, ' ', [rfReplaceAll]);
  Book.Creator := Doc.Info.Author;
  Book.Language := LanguageOf(Contents);
  Book.Cover := PageToPicture(Doc, 0, 110, True);
  Top := 99;
  for I := 0 to Contents.Count - 1 do
    if Contents[I].Kind = bkHeading then
      Top := Min(Top, Contents[I].Level);
  { One heading alone is the title, and chapters are below it. }
  N := 0;
  for I := 0 to Contents.Count - 1 do
    if (Contents[I].Kind = bkHeading) and (Contents[I].Level = Top) then
      Inc(N);
  R := 99;
  for I := 0 to Contents.Count - 1 do
    if (Contents[I].Kind = bkHeading) and (Contents[I].Level > Top) then
      R := Min(R, Contents[I].Level);
  if (N = 1) and (R < 99) then
    Top := R;
  Body := '';
  Target := '';
  OpenLists := 0;
  N := 0;
  for I := 0 to Contents.Count - 1 do
  begin
    Block := Contents[I];
    if Block.Kind = bkPageBreak then Continue;
    if (Block.Kind = bkHeading) and (Block.Level <= Top) then
    begin
      FinishChapter;
      Target := StringReplace(Block.Text, #10, ' ', [rfReplaceAll]);
    end;
    if Block.Kind <> bkItem then
      CloseLists(0);
    case Block.Kind of
      bkHeading:
      begin
        SetLength(Book.Headings, Length(Book.Headings) + 1);
        with Book.Headings[High(Book.Headings)] do
        begin
          Level := Block.Level;
          Chapter := Length(Book.Chapters);
          Id := 'h-' + IntToStr(Length(Book.Headings));
          Text := StringReplace(Block.Text, #10, ' ', [rfReplaceAll]);
        end;
        Tag := 'h' + IntToStr(Min(6, Block.Level));
        Body := Body + '<' + Tag + ' id="h-' + IntToStr(Length(Book.Headings)) + '">' +
          Runs(Block.Spans, True) + '</' + Tag + '>'#10;
      end;
      bkParagraph:
      begin
        Tag := '';
        if Block.Align = 1 then
          Tag := ' style="text-align: center"'
        else if Block.Align = 2 then
          Tag := ' style="text-align: right"';
        Body := Body + '<p' + Tag + '>' + Runs(Block.Spans, False) + '</p>'#10;
      end;
      bkItem:
      begin
        CloseLists(Block.Level + 1);
        if OpenLists = Block.Level + 1 then
          Body := Body + '</li>'#10
        else
          while OpenLists < Block.Level + 1 do
          begin
            { Levels between are left without a sign. }
            if OpenLists < Block.Level then
              Body := Body + '<ul style="list-style-type: none">'#10'<li>'
            else
              Body := Body + '<ul>'#10;
            Inc(OpenLists);
          end;
        if Block.IsNumbered then
          Body := Body + '<li style="list-style-type: none">' + XmlEscape(Block.Sign) + ' ' +
            Runs(Block.Spans, False)
        else
          Body := Body + '<li>' + Runs(Block.Spans, False);
      end;
      bkPicture:
      begin
        Inc(N);
        Tag := 'images/' + IntToStr(N) + '.' + Block.Extension;
        SetLength(Book.Pictures, N);
        Book.Pictures[N - 1] := NamedBytes(Tag, Block.Picture);
        Body := Body + '<figure><img src="' + Tag + '" alt=""/></figure>'#10;
      end;
      bkTable:
      begin
        Body := Body + '<table>'#10;
        for R := 0 to High(Block.Cells) do
        begin
          Body := Body + '<tr>';
          for C := 0 to High(Block.Cells[R]) do
            with Block.Cells[R][C] do
            begin
              if ColSpan = 0 then Continue;
              Body := Body + '<td';
              if ColSpan > 1 then
                Body := Body + ' colspan="' + IntToStr(ColSpan) + '"';
              if RowSpan > 1 then
                Body := Body + ' rowspan="' + IntToStr(RowSpan) + '"';
              Body := Body + '>' + Runs(Spans, False) + '</td>';
            end;
          Body := Body + '</tr>'#10;
        end;
        Body := Body + '</table>'#10;
      end;
    end;
  end;
  FinishChapter;
  if Book.Chapters = nil then
  begin
    SetLength(Book.Chapters, 1);
    Book.Chapters[0].Body := '<p></p>'#10;
  end;
  Result := BuildEpub(Book, LocalTimeToUniversal(Now));
end;

end.
