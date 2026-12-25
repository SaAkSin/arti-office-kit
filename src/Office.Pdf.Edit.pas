{ Changing what a page is made of: taking letters out and writing others, taking what must not be
  read out of the file for good, moving pictures, and stamps for many pages at once. }
unit Office.Pdf.Edit;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.Pdf.Objects, Office.Pdf.Raster, Office.Pdf.Content,
  Office.Pdf.Fonts, Office.Pdf.Text, Office.Pdf.Document, Office.Pdf.Notes;

type
  { Lines that belong together and are edited at once }
  TPdfTextBlock = record
    FirstLine, LastLine: Integer;
    Text: string;
    Rect: TPdfRect;
    { Family is the name that the file gives the font. }
    Look: TPdfTextLook;
    IsFound: Boolean;
  end;

  TPdfRects = array of TPdfRect;

  TPdfStampPlace = (spHeadLeft, spHeadMiddle, spHeadRight, spFootLeft, spFootMiddle, spFootRight);

  TPdfHeadFoot = record
    // {n} stands for the number of the page, and {total} for how many there are.
    Texts: array[TPdfStampPlace] of string;
    StartAt: Integer;
    Look: TPdfTextLook;
  end;

function BlockAt(Text: TPdfPageText; X, Y: Double): TPdfTextBlock;
{ Writes other text in place of a block. Lines that stay the same are not touched. }
procedure ReplaceBlock(Doc: TPdfDocument; Page: Integer; Text: TPdfPageText;
  const Block: TPdfTextBlock; const NewText: string; const Look: TPdfTextLook);
{ Replaces found places within their lines }
procedure ReplaceFound(Doc: TPdfDocument; Page: Integer; Text: TPdfPageText;
  const Found: array of TPdfFound; const NewText: string);
{ Text that becomes part of the page. X and Y are the upper left corner. }
procedure InsertText(Doc: TPdfDocument; Page: Integer; X, Y, Width: Double; const Text: string;
  const Look: TPdfTextLook);

{ Takes all that is within the rectangles out of the page and paints them over. It cannot be
  found in the file any more once that is saved. }
procedure RedactPage(Doc: TPdfDocument; Page: Integer; const Rects: TPdfRects;
  Color: TRgba = $FF000000);

procedure InsertPicture(Doc: TPdfDocument; Page: Integer; const Rect: TPdfRect;
  Picture: Integer);
procedure DeletePicture(Doc: TPdfDocument; Page: Integer; const Picture: TPdfPlaced);
{ Rect is where its corners come to be. A picture that is turned stays turned. }
procedure MovePicture(Doc: TPdfDocument; Page: Integer; const Picture: TPdfPlaced;
  const Rect: TPdfRect);
procedure ReplacePicture(Doc: TPdfDocument; Page: Integer; const Picture: TPdfPlaced;
  NewPicture: Integer);

{ Angle is against the clock. SizeRatio is the size of the letters in parts of the width of the
  page. An empty text takes the watermark away. }
procedure SetWatermark(Doc: TPdfDocument; const List: TIntegers; const Text: string;
  Angle, Opacity, SizeRatio: Double; Color: TRgba; Above: Boolean = True);
procedure SetHeadFoot(Doc: TPdfDocument; const List: TIntegers; const Value: TPdfHeadFoot);
procedure RemoveStamps(Doc: TPdfDocument; const List: TIntegers);
{ Numbers that go on over all pages, as for files of a court }
procedure SetBates(Doc: TPdfDocument; const List: TIntegers; const Prefix, Suffix: string;
  Start, Digits: Integer; Place: TPdfStampPlace; const Look: TPdfTextLook);

{ The file with smaller pictures: none has more points than this on its longer side. }
function Reduced(Doc: TPdfDocument; MaxSide: Integer = 2480; Quality: Integer = 78): TBytes;

implementation

uses
  Math, Office.Pdf.Crypt, Office.Pdf.Embed, Office.Pdf.Images, Office.Pdf.Paint,
  Office.Pdf.Names, Office.Pdf.Colors;

type
  TLevel = record
    Out_: TMemoryStream;
    Copied: Integer;
    IsChanged: Boolean;
    { Names for the resources and what they lead to }
    Names: TStringList;
    PathFrom: Integer;
    { What takes the place of the operator that runs }
    Instead: string;
    HasInstead: Boolean;
    Form: TPdfObj;
  end;

  { Runs through the contents and writes them again, with changes }
  TRewriter = class(TPdfRunner)
  private
    FDoc: TPdfDocument;
    FLevels: array of TLevel;
    FRects: TPdfRects;
    { Letters to be taken out, by where they stand }
    FPlaces: TFPHashList;
    FItems: string;
    FHex: string;
    FAdjust: Double;
    FNextItem: Integer;
    FShowChanged, FShows: Boolean;
    FPath: TPdfPath;
    FPathChanged: Boolean;
    { Letters that cut what follows to their shapes }
    FClipGone, FClipKept: Boolean;
    function Level: Integer;
    procedure Push_(Form: TPdfObj);
    procedure Copy_(Till: Integer);
    procedure Write_(const Text: string);
    procedure Instead(const Text: string);
    function NewName(const Prefix: string; Num: Integer): string;
    function Goes(Glyph: TPdfGlyph; const M: TPdfMatrix): Boolean;
    procedure FlushHex;
    procedure FlushAdjust;
    procedure TakeNumbers(Till: Integer);
    procedure CheckPath;
    function Blackened(Stream: TPdfObj; const M: TPdfMatrix): Integer;
  protected
    procedure DrawGlyph(Glyph: TPdfGlyph; const M: TPdfMatrix); override;
    procedure DrawPicture(Stream: TPdfObj; IsInline: Boolean); override;
    procedure FillPath(EvenOdd: Boolean); override;
    procedure StrokePath; override;
    procedure DrawForm(Form: TPdfObj); override;
    procedure OperatorDone(const Op: string); override;
  public
    destructor Destroy; override;
    { False when nothing had to be changed }
    function Rewrite(Page: Integer): Boolean;
  end;

function PlaceKey(X, Y: Double): string;
begin
  Result := IntToStr(Round(X * 20)) + ',' + IntToStr(Round(Y * 20));
end;

destructor TRewriter.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(FLevels) do
  begin
    FLevels[I].Out_.Free;
    FLevels[I].Names.Free;
  end;
  inherited;
end;

function TRewriter.Level: Integer;
begin
  Result := High(FLevels);
end;

procedure TRewriter.Push_(Form: TPdfObj);
begin
  SetLength(FLevels, Length(FLevels) + 1);
  FLevels[Level] := Default(TLevel);
  FLevels[Level].Out_ := TMemoryStream.Create;
  FLevels[Level].Names := TStringList.Create;
  FLevels[Level].PathFrom := -1;
  FLevels[Level].Form := Form;
end;

procedure TRewriter.Copy_(Till: Integer);
begin
  with FLevels[Level] do
  begin
    if Till > Copied then
      Out_.WriteBuffer(Contents[Copied], Till - Copied);
    Copied := Till;
  end;
end;

procedure TRewriter.Write_(const Text: string);
begin
  if Text <> '' then
    FLevels[Level].Out_.WriteBuffer(Text[1], Length(Text));
end;

procedure TRewriter.Instead(const Text: string);
begin
  FLevels[Level].Instead := Text;
  FLevels[Level].HasInstead := True;
end;

function TRewriter.NewName(const Prefix: string; Num: Integer): string;
var
  N: Integer;
begin
  N := 1;
  while Resources.Get('XObject').Has(Prefix + IntToStr(N)) or
    (FLevels[Level].Names.IndexOfName(Prefix + IntToStr(N)) >= 0) do
    Inc(N);
  Result := Prefix + IntToStr(N);
  FLevels[Level].Names.Add(Result + '=' + IntToStr(Num));
end;

{ Whether a letter has to go. For places that are painted over it is enough that a third of it is
  in there. }
function TRewriter.Goes(Glyph: TPdfGlyph; const M: TPdfMatrix): Boolean;
var
  L: TPdfLetter;
  Q: TPdfQuad;
  I: Integer;
  X1, Y1, X2, Y2, H: Double;
begin
  if FPlaces <> nil then
    Exit(FPlaces.FindIndexOf(PlaceKey(M.E, M.F)) >= 0);
  Result := False;
  if FRects = nil then Exit;
  L := Default(TPdfLetter);
  L.Matrix := M;
  L.Width := Max(Glyph.Width, 0.05);
  L.Font := State.Font;
  L.IsVertical := State.Font.IsVertical;
  Q := L.Quad;
  { The outer parts of the height are mostly empty. }
  H := (Q.Top - Q.Bottom) * 0.15;
  for I := 0 to High(FRects) do
  begin
    X1 := Max(Q.Left, FRects[I].X1);
    X2 := Min(Q.Right, FRects[I].X2);
    Y1 := Max(Q.Bottom + H, FRects[I].Y1);
    Y2 := Min(Q.Top - H, FRects[I].Y2);
    if (X2 > X1) and (Y2 > Y1) and ((X2 - X1) * 3 >= Q.Right - Q.Left) and
      ((Y2 - Y1) * 4 >= Q.Top - Q.Bottom - 2 * H) then Exit(True);
  end;
end;

procedure TRewriter.FlushHex;
begin
  if FHex = '' then Exit;
  FItems := FItems + PdfHex(FHex);
  FHex := '';
end;

procedure TRewriter.FlushAdjust;
begin
  if Abs(FAdjust) < 1E-4 then Exit;
  FlushHex;
  FItems := FItems + ' ' + PdfNumber(FAdjust) + ' ';
  FAdjust := 0;
end;

{ The numbers between the texts of an array }
procedure TRewriter.TakeNumbers(Till: Integer);
var
  List: TPdfObj;
begin
  if (ShowIndex < 0) or (ArgCount = 0) or (Args[0].Obj = nil) then Exit;
  List := Args[0].Obj;
  while (FNextItem < Till) and (FNextItem < List.Count) do
  begin
    if List[FNextItem].IsNum then
      FAdjust := FAdjust + List[FNextItem].Num;
    Inc(FNextItem);
  end;
end;

procedure TRewriter.DrawGlyph(Glyph: TPdfGlyph; const M: TPdfMatrix);
var
  Text: string;
  Step: Double;
begin
  if not FShows then
  begin
    FShows := True;
    FShowChanged := False;
    FItems := '';
    FHex := '';
    FAdjust := 0;
    FNextItem := 0;
  end;
  TakeNumbers(ShowIndex);
  if Goes(Glyph, M) then
  begin
    FShowChanged := True;
    FClipGone := FClipGone or (State.TextMode >= 4);
    Step := Glyph.Width;
    if State.Font.IsVertical then
      Step := Glyph.Down;
    FAdjust := FAdjust - Step * 1000;
    if Abs(State.FontSize) > 1E-9 then
    begin
      FAdjust := FAdjust - State.CharSpace / State.FontSize * 1000;
      if Glyph.IsWordSpace then
        FAdjust := FAdjust - State.WordSpace / State.FontSize * 1000;
    end;
    Exit;
  end;
  FClipKept := FClipKept or (State.TextMode >= 4);
  if ShowIndex >= 0 then
    Text := Args[0].Obj[ShowIndex].Str
  else
    Text := Args[ArgCount - 1].Obj.Str;
  FlushAdjust;
  FHex := FHex + Copy(Text, ShowFrom, ShowTill - ShowFrom);
end;

procedure TRewriter.CheckPath;
var
  I, P, Size: Integer;
  Part: TPdfPath;
  Changed: Boolean;

  procedure Flush;
  var
    X1, Y1, X2, Y2: Double;
    K: Integer;
  begin
    if Part.VerbCount = 0 then Exit;
    if Part.Bounds(State.Matrix, X1, Y1, X2, Y2) then
      for K := 0 to High(FRects) do
        if (X1 >= FRects[K].X1 - 1) and (X2 <= FRects[K].X2 + 1) and (Y1 >= FRects[K].Y1 - 1) and
          (Y2 <= FRects[K].Y2 + 1) then
        begin
          Changed := True;
          Part.Clear;
          Exit;
        end;
    FPath.Append(Part, UnitMatrix);
    Part.Clear;
  end;

begin
  if FRects = nil then Exit;
  Part := Default(TPdfPath);
  FPath := Default(TPdfPath);
  Changed := False;
  P := 0;
  for I := 0 to Path.VerbCount - 1 do
  begin
    Size := 2;
    case Path.Verbs[I] of
      pvMove:
        begin
          Flush;
          Part.Move(Path.Points[P], Path.Points[P + 1]);
        end;
      pvLine: Part.Line(Path.Points[P], Path.Points[P + 1]);
      pvCurve:
        begin
          Part.Curve(Path.Points[P], Path.Points[P + 1], Path.Points[P + 2], Path.Points[P + 3],
            Path.Points[P + 4], Path.Points[P + 5]);
          Size := 6;
        end;
    else
      Part.Close;
      Size := 0;
    end;
    Inc(P, Size);
  end;
  Flush;
  FPathChanged := Changed;
end;

procedure TRewriter.FillPath(EvenOdd: Boolean);
begin
  CheckPath;
end;

procedure TRewriter.StrokePath;
begin
  CheckPath;
end;

{ A copy of the picture with black where it is not to be seen }
function TRewriter.Blackened(Stream: TPdfObj; const M: TPdfMatrix): Integer;
var
  Picture: TPdfPicture;
  Obj, Mask: TPdfObj;
  Data, Bits: TBytes;
  Pixels: TRgbaArray;
  X, Y, I, K, Row: Integer;
  PX, PY: Double;
  Back, Cell: TPdfMatrix;
  C: TRgba;
  Inside: Boolean;
begin
  Result := 0;
  Picture := LoadPicture(Stream, Resources);
  if Picture = nil then Exit;
  try
    { From the points of the picture to the page }
    Cell := Matrix(1 / Picture.Width, 0, 0, -1 / Picture.Height, 0, 1).Times(M);
    Back := Cell;
    SetLength(Data, Picture.Width * Picture.Height * 3);
    SetLength(Pixels, Picture.Width * Picture.Height);
    Row := (Picture.Width + 7) div 8;
    if Picture.IsStencil then
      SetLength(Bits, Row * Picture.Height);
    I := 0;
    for Y := 0 to Picture.Height - 1 do
      for X := 0 to Picture.Width - 1 do
      begin
        Back.Apply(X + 0.5, Y + 0.5, PX, PY);
        Inside := False;
        for K := 0 to High(FRects) do
          Inside := Inside or FRects[K].Holds(PX, PY);
        if Picture.IsStencil then
        begin
          { A bit that is set is not painted. }
          if Inside or (Picture.Gray[I] < 128) then
            Bits[Y * Row + X div 8] := Bits[Y * Row + X div 8] or ($80 shr (X and 7));
        end
        else
        begin
          C := Rgba(0, 0, 0);
          if not Inside then
            C := Picture.Point(X, Y);
          Pixels[I] := C;
          Data[I * 3] := C and $FF;
          Data[I * 3 + 1] := C shr 8 and $FF;
          Data[I * 3 + 2] := C shr 16 and $FF;
        end;
        Inc(I);
      end;
    if Picture.IsStencil then
    begin
      Obj := FDoc.Pdf.NewStream(Bits);
      Obj.Put('ImageMask', FDoc.Pdf.NewBool(True));
      Obj.PutInt('BitsPerComponent', 1);
    end
    else
    begin
      if (Stream.Get('Filter').IsName('DCTDecode') or
        Stream.Get('Filter')[0].IsName('DCTDecode')) then
      begin
        Obj := FDoc.Pdf.NewStream(nil);
        Obj.SetData(EncodeJpeg(Pixels, Picture.Width, Picture.Height, 90), False);
        Obj.PutName('Filter', 'DCTDecode');
      end
      else
        Obj := FDoc.Pdf.NewStream(Data);
      Obj.PutName('ColorSpace', 'DeviceRGB');
      Obj.PutInt('BitsPerComponent', 8);
      if (Picture.Mask <> nil) and (Picture.Mask.Gray <> nil) then
      begin
        Mask := FDoc.Pdf.NewStream(Copy(Picture.Mask.Gray));
        Mask.PutName('Type', 'XObject');
        Mask.PutName('Subtype', 'Image');
        Mask.PutInt('Width', Picture.Mask.Width);
        Mask.PutInt('Height', Picture.Mask.Height);
        Mask.PutInt('BitsPerComponent', 8);
        Mask.PutName('ColorSpace', 'DeviceGray');
        Obj.Put('SMask', FDoc.Pdf.AddObject(Mask));
      end;
    end;
    Obj.PutName('Type', 'XObject');
    Obj.PutName('Subtype', 'Image');
    Obj.PutInt('Width', Picture.Width);
    Obj.PutInt('Height', Picture.Height);
    if Picture.IsSmooth then
      Obj.Put('Interpolate', FDoc.Pdf.NewBool(True));
    Result := FDoc.Pdf.AddObject(Obj).Int;
  finally
    Picture.Free;
  end;
end;

procedure TRewriter.DrawPicture(Stream: TPdfObj; IsInline: Boolean);
var
  Q: TPdfQuad;
  I, Num: Integer;
  IsCut, IsAll: Boolean;
begin
  if FRects = nil then Exit;
  Q := UnitQuad(State.Matrix, 0, 0, 1, 1);
  IsCut := False;
  IsAll := False;
  for I := 0 to High(FRects) do
    if (Q.Left < FRects[I].X2) and (Q.Right > FRects[I].X1) and (Q.Bottom < FRects[I].Y2) and
      (Q.Top > FRects[I].Y1) then
    begin
      IsCut := True;
      IsAll := IsAll or (Q.Left >= FRects[I].X1 - 0.5) and (Q.Right <= FRects[I].X2 + 0.5) and
        (Q.Bottom >= FRects[I].Y1 - 0.5) and (Q.Top <= FRects[I].Y2 + 0.5);
    end;
  if not IsCut then Exit;
  Num := 0;
  if not IsAll then
    Num := Blackened(Stream, State.Matrix);
  if Num = 0 then
    { A picture that cannot be read is better gone than still there. }
    Instead('')
  else
    Instead('/' + NewName('AOP', Num) + ' Do');
end;

procedure TRewriter.DrawForm(Form: TPdfObj);
var
  Made, Res, Names: TPdfObj;
  Data: TBytes;
  I, Num: Integer;
  Old: TLevel;
  Shows: Boolean;
begin
  Shows := FShows;
  FShows := False;
  Push_(Form);
  RunForm(Form);
  Old := FLevels[Level];
  SetLength(FLevels, High(FLevels));
  FShows := Shows;
  try
    if not Old.IsChanged then Exit;
    Data := Form.Owner.Decode(Form);
    if Length(Data) > Old.Copied then
      Old.Out_.WriteBuffer(Data[Old.Copied], Length(Data) - Old.Copied);
    SetLength(Data, Old.Out_.Size);
    if Data <> nil then
      Move(Old.Out_.Memory^, Data[0], Length(Data));
    Made := FDoc.Pdf.NewStream(Data);
    for I := 0 to Form.Count - 1 do
      if (Form.Keys[I] <> 'Length') and (Form.Keys[I] <> 'Filter') and
        (Form.Keys[I] <> 'DecodeParms') and (Form.Keys[I] <> 'PieceInfo') then
        Made.Put(Form.Keys[I], FDoc.Pdf.Clone(Form.Items[I]));
    if Old.Names.Count > 0 then
    begin
      Res := Form.Get('Resources');
      if not Res.IsDict then
        Res := Resources;
      Res := FDoc.Pdf.Clone(Res);
      Names := FDoc.Pdf.NewDict;
      if Res.Get('XObject').IsDict then
        Names := FDoc.Pdf.Clone(Res.Get('XObject'));
      for I := 0 to Old.Names.Count - 1 do
        Names.Put(Old.Names.Names[I], FDoc.Pdf.NewRef(StrToInt(Old.Names.ValueFromIndex[I])));
      Res.Put('XObject', Names);
      Made.Put('Resources', Res);
    end;
    Num := FDoc.Pdf.AddObject(Made).Int;
    Instead('/' + NewName('AOX', Num) + ' Do');
  finally
    Old.Out_.Free;
    Old.Names.Free;
  end;
end;

procedure TRewriter.OperatorDone(const Op: string);
var
  Text: string;
  I: Integer;

  procedure Replace(From: Integer; const Text: string);
  begin
    Copy_(From);
    Write_(Text);
    FLevels[Level].Copied := OpTill;
    FLevels[Level].IsChanged := True;
  end;

begin
  if FLevels[Level].HasInstead then
  begin
    FLevels[Level].HasInstead := False;
    Replace(OpFrom, FLevels[Level].Instead);
    Exit;
  end;
  if FShows then
  begin
    FShows := False;
    if FShowChanged then
    begin
      if ShowIndex >= 0 then
        TakeNumbers(MaxInt);
      { The next text goes on from here. }
      FlushAdjust;
      FlushHex;
      Text := '';
      if (Op = '"') and (ArgCount >= 3) then
        Text := PdfNumber(Args[0].Num) + ' Tw ' + PdfNumber(Args[1].Num) + ' Tc ';
      if (Op = '"') or (Op = '''') then
        Text := Text + 'T* ';
      Replace(OpFrom, Text + '[' + FItems + '] TJ');
    end;
    Exit;
  end;
  if Op = 'ET' then
  begin
    { Without any letters, nothing would be cut any more. }
    if FClipGone and not FClipKept then
      Replace(OpFrom, 'ET 0 0 0 0 re W n');
    FClipGone := False;
    FClipKept := False;
  end
  else if (Op = 'm') or (Op = 're') then
  begin
    if FLevels[Level].PathFrom < 0 then
      FLevels[Level].PathFrom := OpFrom;
  end
  else if (Op = 'S') or (Op = 's') or (Op = 'f') or (Op = 'F') or (Op = 'f*') or (Op = 'B') or
    (Op = 'B*') or (Op = 'b') or (Op = 'b*') or (Op = 'n') then
  begin
    if FPathChanged and (FLevels[Level].PathFrom >= 0) then
    begin
      Text := Op;
      if FPath.VerbCount = 0 then
        Text := 'n';
      Replace(FLevels[Level].PathFrom, PdfPathOps(FPath) + Text);
    end;
    FPathChanged := False;
    FLevels[Level].PathFrom := -1;
  end
  else if (Op = 'BDC') and (FRects <> nil) and (ArgCount >= 2) and (Args[1].Obj <> nil) then
    { What is read aloud instead of the letters would still tell it. }
    for I := 0 to Args[1].Obj.Count - 1 do
      if Args[1].Obj.IsDict and ((Args[1].Obj.Keys[I] = 'ActualText') or
        (Args[1].Obj.Keys[I] = 'Alt') or (Args[1].Obj.Keys[I] = 'E')) then
      begin
        Replace(OpFrom, '/' + Args[0].Obj.Str + ' BMC');
        Break;
      end;
end;

function TRewriter.Rewrite(Page: Integer): Boolean;
var
  Data: TBytes;
  I: Integer;
begin
  ShowsHidden := True;
  Push_(nil);
  I := 0;
  Data := FDoc.OwnContents(Page, I);
  State.Matrix := UnitMatrix;
  BaseMatrix := UnitMatrix;
  Run(Data, PageValue(FDoc[Page], 'Resources'));
  Result := FLevels[0].IsChanged;
  if not Result then Exit;
  with FLevels[0] do
  begin
    if Length(Data) > Copied then
      Out_.WriteBuffer(Data[Copied], Length(Data) - Copied);
    SetLength(Data, Out_.Size);
    if Data <> nil then
      Move(Out_.Memory^, Data[0], Length(Data));
    for I := 0 to Names.Count - 1 do
      FDoc.EditResourceList(Page, 'XObject').Put(Names.Names[I],
        FDoc.Pdf.NewRef(StrToInt(Names.ValueFromIndex[I])));
  end;
  FDoc.SetContents(Page, Data);
end;

{ Takes letters out by where they stand }
procedure RemoveLetters(Doc: TPdfDocument; Page: Integer; Text: TPdfPageText; const List:
  TIntegers);
var
  Writer: TRewriter;
  I: Integer;
begin
  Writer := TRewriter.Create(Doc.Store);
  Writer.FPlaces := TFPHashList.Create;
  try
    Writer.FDoc := Doc;
    for I := 0 to High(List) do
      if not Text.Letters[List[I]].IsMade then
        with Text.Letters[List[I]].Matrix do
          Writer.FPlaces.Add(PlaceKey(E, F), Pointer(1));
    Writer.Rewrite(Page);
  finally
    FreeAndNil(Writer.FPlaces);
    Writer.Free;
  end;
end;

{ Text }

function FontLook(const L: TPdfLetter): TPdfTextLook;
begin
  Result := TextLook('Helvetica', L.Size, L.Color);
  if L.Font = nil then Exit;
  Result.Family := L.Font.Name;
  Result.IsBold := L.Font.Style.IsBold;
  Result.IsItalic := L.Font.Style.IsItalic;
end;

{ The lines around one that belong to its paragraph }
function BlockOfLine(Text: TPdfPageText; Line: Integer): TPdfTextBlock;
var
  I: Integer;
  Q: TPdfQuads;
  Pitch, Left, Right: Double;

  function FirstOf(Index: Integer): PPdfLetter;
  begin
    Result := @Text.Letters[Text.Lines[Index].First];
  end;

  { How far a line begins along the direction of the first one, and where it ends }
  procedure SpanOf(Index: Integer; out From, Till: Double);
  var
    L, Last, Base: PPdfLetter;
    X, Y, Long: Double;
    K: Integer;
  begin
    Base := FirstOf(Line);
    Long := Max(Sqrt(Sqr(Base.Matrix.A) + Sqr(Base.Matrix.B)), 1E-9);
    L := FirstOf(Index);
    K := Text.Lines[Index].Last;
    while (K > Text.Lines[Index].First) and (Trim(Text.Letters[K].Text) = '') do
      Dec(K);
    Last := @Text.Letters[K];
    From := (L.Matrix.E * Base.Matrix.A + L.Matrix.F * Base.Matrix.B) / Long;
    Last.Matrix.Apply(Last.Width, 0, X, Y);
    Till := (X * Base.Matrix.A + Y * Base.Matrix.B) / Long;
  end;

  { How far line B is below line A, in parts of the size. 0 when they do not go together. }
  function GapOf(A, B: Integer): Double;
  var
    LA, LB: PPdfLetter;
    Up, FromA, TillA, FromB, TillB: Double;
  begin
    LA := FirstOf(A);
    LB := FirstOf(B);
    Result := 0;
    if LA.IsVertical or LB.IsVertical or (LA.Size < 0.01) then Exit;
    if Abs(LA.Size - LB.Size) > LA.Size * 0.06 then Exit;
    if Abs(LA.Matrix.A - LB.Matrix.A) + Abs(LA.Matrix.B - LB.Matrix.B) > LA.Size * 0.1 then Exit;
    Up := Sqrt(Sqr(LA.Matrix.C) + Sqr(LA.Matrix.D));
    if Up < 1E-9 then Exit;
    Up := ((LA.Matrix.E - LB.Matrix.E) * LA.Matrix.C + (LA.Matrix.F - LB.Matrix.F) *
      LA.Matrix.D) / Up / LA.Size;
    if (Up < 0.7) or (Up > 2.1) then Exit;
    SpanOf(A, FromA, TillA);
    SpanOf(B, FromB, TillB);
    if (FromB > TillA) or (FromA > TillB) then Exit;
    if (Abs(FromA - FromB) > LA.Size * 3) and
      (Abs(FromA + TillA - FromB - TillB) > LA.Size) then Exit;
    Result := Up;
  end;

  { Whether all letters of a line are bold }
  function IsBold(Index: Integer): Boolean;
  var
    K: Integer;
  begin
    Result := False;
    for K := Text.Lines[Index].First to Text.Lines[Index].Last do
      if Trim(Text.Letters[K].Text) <> '' then
      begin
        if (Text.Letters[K].Font = nil) or not Text.Letters[K].Font.Style.IsBold then Exit(False);
        Result := True;
      end;
  end;

  { Whether a line begins with a sign or a number of a list. IsAfterEnd tells that a sentence
    ends before it. }
  function HasSign(Index: Integer; IsAfterEnd: Boolean): Boolean;
  const
    Signs: array[0..11] of string = ('•', '◦', '▪', '■', '□', '○', '●', '※', '▶', '·', '-', '–');
  var
    S: string;
    P: Integer;
  begin
    S := TrimLeft(Text.LineText(Index));
    for P := 0 to High(Signs) do
      if (Copy(S, 1, Length(Signs[P])) = Signs[P]) and (Copy(S, Length(Signs[P]) + 1, 1) = ' ') then
        Exit(True);
    P := 1;
    if Copy(S, 1, 1) = '(' then
      Inc(P);
    if (P <= Length(S)) and (S[P] in ['A'..'Z', 'a'..'z']) then
      Inc(P)
    else if Copy(S, P, 3) = '' then
      Exit(False)
    else if (Ord(S[P]) and $F0 = $E0) and IsEastAsian(Copy(S, P, 3)) then
    begin
      { A sentence may end with one letter in a new line, too. }
      if not IsAfterEnd and (P = 1) then Exit(False);
      Inc(P, 3);
    end
    else
      while (P <= Length(S)) and (P < 5) and (S[P] in ['0'..'9']) do
        Inc(P);
    Result := (P > 1) and (P < Length(S)) and (S[P] in ['.', ')']) and (S[P + 1] = ' ');
  end;

  function EndsSentence(Index: Integer): Boolean;
  var
    S: string;
  begin
    S := TrimRight(Text.LineText(Index));
    Result := (S <> '') and (S[Length(S)] in ['.', ':', ';', '!', '?', ')']);
  end;

  { Whether a new paragraph begins at line B, which is below A }
  function Begins(A, B: Integer): Boolean;
  var
    FromA, TillA, FromB, TillB, FromC, TillC, Size, Word: Double;
    K: Integer;
    IsMiddle: Boolean;
  begin
    if (GapOf(A, B) > Pitch * 1.18) or (IsBold(A) <> IsBold(B)) or
      HasSign(B, EndsSentence(A)) then Exit(True);
    SpanOf(A, FromA, TillA);
    SpanOf(B, FromB, TillB);
    Size := FirstOf(Line).Size;
    IsMiddle := (Abs(FromA - FromB) > Size * 0.5) and
      (Abs(FromA + TillA - FromB - TillB) < Size * 0.6);
    if IsMiddle then Exit(False);
    { The first word of B would still have had room at the end of A. }
    Word := 0;
    for K := Text.Lines[B].First to Text.Lines[B].Last do
    begin
      if Trim(Text.Letters[K].Text) = '' then Break;
      Word := Word + Text.Letters[K].Width * Text.Letters[K].Size;
      if IsWide(Text.Letters[K].Text) then Break;
    end;
    if TillA + Size * 0.3 + Word * Sqrt(Sqr(FirstOf(B).Matrix.A) + Sqr(FirstOf(B).Matrix.B)) /
      Max(FirstOf(B).Size, 1E-6) < Right - Size * 1.5 then Exit(True);
    { Further in than the line above, while the one below is not }
    if (FromB > FromA + Size * 0.8) and (B < High(Text.Lines)) and (GapOf(B, B + 1) > 0) then
    begin
      SpanOf(B + 1, FromC, TillC);
      Exit(FromC < FromB - Size * 0.5);
    end;
    Result := False;
  end;

  procedure Widen(Index: Integer);
  var
    From, Till: Double;
  begin
    SpanOf(Index, From, Till);
    Left := Min(Left, From);
    Right := Max(Right, Till);
  end;

begin
  Result := Default(TPdfTextBlock);
  { Lines from top to bottom, and letters without a size, cannot be written anew. }
  if FirstOf(Line).IsVertical or (Abs(FirstOf(Line).Matrix.Det) < 1E-9) then Exit;
  Result.IsFound := True;
  Result.FirstLine := Line;
  Result.LastLine := Line;
  { All that is near tells how far lines reach and how close they are. }
  Pitch := 1E9;
  SpanOf(Line, Left, Right);
  I := Line;
  while (I > 0) and (GapOf(I - 1, I) > 0) do
  begin
    Pitch := Min(Pitch, GapOf(I - 1, I));
    Dec(I);
    Widen(I);
  end;
  I := Line;
  while (I < High(Text.Lines)) and (GapOf(I, I + 1) > 0) do
  begin
    Pitch := Min(Pitch, GapOf(I, I + 1));
    Inc(I);
    Widen(I);
  end;
  while (Result.FirstLine > 0) and (GapOf(Result.FirstLine - 1, Result.FirstLine) > 0) and
    not Begins(Result.FirstLine - 1, Result.FirstLine) do
    Dec(Result.FirstLine);
  while (Result.LastLine < High(Text.Lines)) and (GapOf(Result.LastLine, Result.LastLine + 1) > 0)
    and not Begins(Result.LastLine, Result.LastLine + 1) do
    Inc(Result.LastLine);
  Result.Text := '';
  for I := Result.FirstLine to Result.LastLine do
  begin
    if I > Result.FirstLine then
      Result.Text := Result.Text + #10;
    Result.Text := Result.Text + TrimRight(Text.LineText(I));
  end;
  Q := Text.Quads(Text.Lines[Result.FirstLine].First, Text.Lines[Result.LastLine].Last);
  for I := 0 to High(Q) do
    if I = 0 then
      Result.Rect := PdfRect(Q[I].Left, Q[I].Bottom, Q[I].Right, Q[I].Top)
    else
      Result.Rect := PdfRect(Min(Result.Rect.X1, Q[I].Left), Min(Result.Rect.Y1, Q[I].Bottom),
        Max(Result.Rect.X2, Q[I].Right), Max(Result.Rect.Y2, Q[I].Top));
  Result.Look := FontLook(FirstOf(Line)^);
end;

function BlockAt(Text: TPdfPageText; X, Y: Double): TPdfTextBlock;
var
  I: Integer;
begin
  Result := Default(TPdfTextBlock);
  I := Text.LetterAt(X, Y, False);
  if I < 0 then
  begin
    { Between two letters of a line }
    I := Text.LetterAt(X, Y, True);
    if I < 0 then Exit;
    with Text.Lines[Text.Letters[I].Line] do
      if (X < X1 - 2) or (X > X2 + 2) or (Y < Y1) or (Y > Y2) then Exit;
  end;
  Result := BlockOfLine(Text, Text.Letters[I].Line);
end;

{ The font of the resources of the page or a form, as a reference when it has a number }
function FontObject(Doc: TPdfDocument; Font: TPdfFont): TPdfObj;
var
  I: Integer;
begin
  for I := 1 to Doc.Pdf.Count - 1 do
    if Doc.Pdf.Load(I) = Font.Dict then Exit(Doc.Pdf.NewRef(I));
  Result := Font.Dict;
end;

type
  { Text of which each byte tells the letter of the page that it looks like. With -1 it has the
    look that was asked for. }
  TStyledText = record
    Text: string;
    Like: TIntegers;
    procedure Add(const Part: string; Letter: Integer);
    procedure Append(const Other: TStyledText);
    function Part(From, Count: Integer): TStyledText;
    function Trimmed(AtStart, AtEnd: Boolean): TStyledText;
  end;

procedure TStyledText.Add(const Part: string; Letter: Integer);
var
  I, Old: Integer;
begin
  Old := Length(Like);
  Text := Text + Part;
  SetLength(Like, Length(Text));
  for I := Old to High(Like) do
    Like[I] := Letter;
end;

procedure TStyledText.Append(const Other: TStyledText);
begin
  Text := Text + Other.Text;
  Like := Concat(Like, Other.Like);
end;

function TStyledText.Part(From, Count: Integer): TStyledText;
begin
  Result.Text := Copy(Text, From, Count);
  Result.Like := Copy(Like, From - 1, Length(Result.Text));
end;

function TStyledText.Trimmed(AtStart, AtEnd: Boolean): TStyledText;
var
  From, Till: Integer;
begin
  From := 1;
  Till := Length(Text);
  while AtEnd and (Till > 0) and (Text[Till] <= ' ') do
    Dec(Till);
  while AtStart and (From <= Till) and (Text[From] <= ' ') do
    Inc(From);
  Result := Part(From, Till - From + 1);
end;

type
  { One font of the page, and the one of this computer that helps out }
  TLineFont = class
  private
    { By their codes, or below 0 when they are not known yet }
    FWidths: array of Double;
  public
    Font: TPdfFont;
    Name: string;
    Writer: TPdfWriter;
    destructor Destroy; override;
    function Has(const Letter: string; out Bytes: string; out Width: Double): Boolean;
    function WidthOf(const Letter: string): Double;
  end;

  { Writes lines with the fonts of the file as far as they have the letters, and with those of this
    computer for the others }
  TLineWriter = class
  private
    FDoc: TPdfDocument;
    FPage: Integer;
    FText: TPdfPageText;
    FFonts: TFPObjectList;
    FLook: TPdfTextLook;
    FScale: Double;
    FKeepsColors: Boolean;
    FOps: string;
    function FontOf(Letter: Integer): TLineFont;
    function SizeOf_(Letter: Integer): Double;
    function ColorOf(Letter: Integer): TRgba;
  public
    { Letters that are to be taken from the page }
    Gone: TIntegers;
    constructor Create(Doc: TPdfDocument; Page: Integer; Text: TPdfPageText);
    destructor Destroy; override;
    { What letters without an example look like, how much larger the others become, and whether
      those keep their colors }
    procedure SetLook(const Look: TPdfTextLook; Scale: Double; KeepsColors: Boolean);
    procedure Take(Line: Integer);
    { In units of the text space }
    function WidthOf(const Line: TStyledText): Double;
    { M leads from the text, one unit to a point, to the page. Squeeze makes it narrower. }
    procedure Line(const Line: TStyledText; const M: TPdfMatrix; Squeeze: Double = 1);
    procedure Finish;
  end;

destructor TLineFont.Destroy;
begin
  Writer.Free;
  inherited;
end;

function TLineFont.Has(const Letter: string; out Bytes: string; out Width: Double): Boolean;
var
  G: TPdfGlyph;
  P: Integer;
begin
  Result := False;
  Width := 0;
  if (Font = nil) or Font.IsVertical then Exit;
  Bytes := Font.BytesFor(Letter);
  if Bytes = '' then Exit;
  P := 1;
  G := Font.Next(Bytes, P);
  Width := G.Width;
  { A part of a font has only the letters that were used. }
  Result := not G.IsMissing and ((Letter = ' ') or (G.Path.VerbCount > 0)) or (G.Proc <> nil);
end;

function TLineFont.WidthOf(const Letter: string): Double;
var
  Bytes: string;
  P, Code, I: Integer;
begin
  P := 1;
  Code := NextCode(Letter, P);
  if Code >= Length(FWidths) then
  begin
    I := Length(FWidths);
    SetLength(FWidths, Code + 256);
    for I := I to High(FWidths) do
      FWidths[I] := -1;
  end;
  if FWidths[Code] >= 0 then Exit(FWidths[Code]);
  if not Has(Letter, Bytes, Result) then
    Result := Writer.WidthOf(Letter);
  FWidths[Code] := Result;
end;

constructor TLineWriter.Create(Doc: TPdfDocument; Page: Integer; Text: TPdfPageText);
begin
  inherited Create;
  FDoc := Doc;
  FPage := Page;
  FText := Text;
  FFonts := TFPObjectList.Create(True);
  FScale := 1;
  FKeepsColors := True;
end;

destructor TLineWriter.Destroy;
begin
  FFonts.Free;
  inherited;
end;

procedure TLineWriter.SetLook(const Look: TPdfTextLook; Scale: Double; KeepsColors: Boolean);
begin
  FLook := Look;
  FScale := Scale;
  FKeepsColors := KeepsColors;
end;

function TLineWriter.FontOf(Letter: Integer): TLineFont;
var
  I: Integer;
  Font: TPdfFont;
  Look: TPdfTextLook;
begin
  Font := nil;
  Look := FLook;
  if Letter >= 0 then
  begin
    Font := FText.Letters[Letter].Font;
    Look := FontLook(FText.Letters[Letter]);
  end;
  for I := 0 to FFonts.Count - 1 do
  begin
    Result := TLineFont(FFonts[I]);
    if Result.Font = Font then Exit;
  end;
  Result := TLineFont.Create;
  FFonts.Add(Result);
  Result.Font := Font;
  Result.Writer := TPdfWriter.Create(FDoc.Pdf, Look.Family, Look.IsBold, Look.IsItalic);
  Result.Writer.Prefix := 'AOT' + IntToHex(Random($FFFF), 4) + '_';
end;

function TLineWriter.SizeOf_(Letter: Integer): Double;
begin
  if Letter < 0 then
    Result := FLook.Size
  else
    Result := FText.Letters[Letter].Size * FScale;
end;

function TLineWriter.ColorOf(Letter: Integer): TRgba;
begin
  if (Letter < 0) or not FKeepsColors then
    Result := FLook.Color
  else
    Result := FText.Letters[Letter].Color;
end;

procedure TLineWriter.Take(Line: Integer);
var
  I: Integer;
begin
  for I := FText.Lines[Line].First to FText.Lines[Line].Last do
  begin
    SetLength(Gone, Length(Gone) + 1);
    Gone[High(Gone)] := I;
  end;
end;

function TLineWriter.WidthOf(const Line: TStyledText): Double;
var
  P, From: Integer;
begin
  Result := 0;
  P := 1;
  while P <= Length(Line.Text) do
  begin
    From := P;
    NextCode(Line.Text, P);
    Result := Result + FontOf(Line.Like[From - 1]).WidthOf(Copy(Line.Text, From, P - From)) *
      SizeOf_(Line.Like[From - 1]);
  end;
end;

procedure TLineWriter.Line(const Line: TStyledText; const M: TPdfMatrix; Squeeze: Double);
var
  P, From, Like: Integer;
  Letter, Bytes, Own, Other: string;
  W, Size: Double;
  Color: TRgba;
  Font, Next: TLineFont;

  procedure Flush;
  var
    Lines: TPdfLaidLines;
  begin
    if Own <> '' then
    begin
      if Font.Name = '' then
        Font.Name := FDoc.AddResource(FPage, 'Font', 'AOF', FontObject(FDoc, Font.Font));
      FOps := FOps + '/' + Font.Name + ' ' + PdfNumber(Size) + ' Tf ' + PdfHex(Own) + ' Tj'#10;
    end;
    if Other <> '' then
    begin
      Lines := Font.Writer.Lay(Other);
      if Lines <> nil then
        FOps := FOps + Font.Writer.Show(Lines[0], Size);
    end;
    Own := '';
    Other := '';
  end;

begin
  if Line.Text = '' then Exit;
  FOps := FOps + 'BT'#10 + PdfNumber(Squeeze * 100) + ' Tz'#10 + PdfNumbers([M.A, M.B, M.C, M.D,
    M.E, M.F]) + 'Tm'#10;
  Own := '';
  Other := '';
  Font := nil;
  Size := 0;
  Color := 0;
  P := 1;
  while P <= Length(Line.Text) do
  begin
    From := P;
    NextCode(Line.Text, P);
    Letter := Copy(Line.Text, From, P - From);
    Like := Line.Like[From - 1];
    Next := FontOf(Like);
    if (Next <> Font) or (Abs(SizeOf_(Like) - Size) > 0.001) or (ColorOf(Like) <> Color) then
    begin
      Flush;
      if (Font = nil) or (ColorOf(Like) <> Color) then
        FOps := FOps + PdfColorOps(ColorOf(Like), False);
      Font := Next;
      Size := SizeOf_(Like);
      Color := ColorOf(Like);
    end;
    if Font.Has(Letter, Bytes, W) and not ((Letter = ' ') and (Other <> '')) then
    begin
      if Other <> '' then
        Flush;
      Own := Own + Bytes;
    end
    else
    begin
      if Own <> '' then
        Flush;
      Other := Other + Letter;
    end;
  end;
  Flush;
  FOps := FOps + 'ET'#10;
end;

procedure TLineWriter.Finish;
var
  I: Integer;
  Fonts: TPdfObj;
begin
  if Gone <> nil then
    RemoveLetters(FDoc, FPage, FText, Gone);
  if FOps = '' then Exit;
  Fonts := FDoc.EditResourceList(FPage, 'Font');
  for I := 0 to FFonts.Count - 1 do
    TLineFont(FFonts[I]).Writer.Finish(Fonts);
  FDoc.AddContents(FPage, '/' + EditMark + ' BMC 0 Tc 0 Tw 100 Tz 0 Ts 0 Tr'#10 + FOps + 'EMC',
    True);
end;

{ A line with its letters, without space at its end }
function StyledLine(Text: TPdfPageText; Line: Integer): TStyledText;
var
  I: Integer;
begin
  Result := Default(TStyledText);
  for I := Text.Lines[Line].First to Text.Lines[Line].Last do
    Result.Add(Text.Letters[I].Text, I);
  Result := Result.Trimmed(False, True);
end;

type
  TStyledLines = array of TStyledText;

{ The lines of a new text. What is the same at both ends of it keeps its look, and what is new
  takes that of the letter before it. }
function StyledLike(const Old: TStyledLines; const NewText: string): TStyledLines;
var
  Whole, New_: TStyledText;
  I, Head, Tail, From, N: Integer;
begin
  Whole := Default(TStyledText);
  for I := 0 to High(Old) do
  begin
    if I > 0 then
      if Whole.Like = nil then
        Whole.Add(#10, -1)
      else
        Whole.Add(#10, Whole.Like[High(Whole.Like)]);
    Whole.Append(Old[I]);
  end;
  Head := 0;
  while (Head < Length(NewText)) and (Head < Length(Whole.Text)) and
    (NewText[Head + 1] = Whole.Text[Head + 1]) do
    Inc(Head);
  Tail := 0;
  while (Tail < Length(NewText) - Head) and (Tail < Length(Whole.Text) - Head) and
    (NewText[Length(NewText) - Tail] = Whole.Text[Length(Whole.Text) - Tail]) do
    Inc(Tail);
  New_ := Whole.Part(1, Head);
  N := -1;
  if (Head > 0) and (Whole.Text[Head] <> #10) then
    N := Whole.Like[Head - 1]
  else if Head < Length(Whole.Like) then
    N := Whole.Like[Head]
  else if Head > 0 then
    N := Whole.Like[Head - 1];
  New_.Add(Copy(NewText, Head + 1, Length(NewText) - Head - Tail), N);
  New_.Append(Whole.Part(Length(Whole.Text) - Tail + 1, Tail));
  { The bytes of one letter have one look. }
  for I := 1 to High(New_.Like) do
    if Ord(New_.Text[I + 1]) and $C0 = $80 then
      New_.Like[I] := New_.Like[I - 1];
  Result := nil;
  From := 1;
  for I := 1 to Length(New_.Text) + 1 do
    if (I > Length(New_.Text)) or (New_.Text[I] = #10) then
    begin
      if (I > Length(New_.Text)) and (From = I) and (Result <> nil) then Break;
      SetLength(Result, Length(Result) + 1);
      Result[High(Result)] := New_.Part(From, I - From).Trimmed(False, True);
      From := I + 1;
    end;
end;

{ How much of a line fits: up to a space, or between two letters that need none, or anywhere }
function BreakOf(Writer: TLineWriter; const Line: TStyledText; Room: Double): Integer;
var
  P, From, AtSpace: Integer;
  Used: Double;
  Letter, Before: string;
begin
  P := 1;
  AtSpace := 0;
  Used := 0;
  Before := '';
  while P <= Length(Line.Text) do
  begin
    From := P;
    NextCode(Line.Text, P);
    Letter := Copy(Line.Text, From, P - From);
    if (From > 1) and (Before <> ' ') and IsWide(Before) and IsWide(Letter) then
      AtSpace := From - 1;
    Used := Used + Writer.WidthOf(Line.Part(From, P - From));
    if Letter = ' ' then
      AtSpace := P - 1
    else if (Used > Room) and (From > 1) then
    begin
      if AtSpace > 0 then
        Exit(AtSpace);
      Exit(From - 1);
    end;
    Before := Letter;
  end;
  Result := Length(Line.Text);
end;

{ Puts other lines where those of a block are. When KeepsPlace is set, they do not reach below it:
  they are made narrower instead. }
procedure ChangeBlock(Writer: TLineWriter; Text: TPdfPageText; const Block: TPdfTextBlock;
  const Old: TStyledLines; New_: TStyledLines; const Look: TPdfTextLook; KeepsPlace: Boolean);
const
  { How much narrower letters may become }
  Least = 0.9;
var
  I, K, Same, Count, N: Integer;
  Base: TPdfMatrix;
  L, Last: ^TPdfLetter;
  Size, Factor, DX, DY, Room, Width, Long, Squeeze: Double;
  IsSame, Fits: Boolean;
  Out_: TStyledLines;

  { Where line I of the block stands }
  function PlaceOf(Index: Integer): TPdfMatrix;
  begin
    Result := Base;
    if Index < Count then
    begin
      L := @Text.Letters[Text.Lines[Block.FirstLine + Index].First];
      Result.E := L.Matrix.E;
      Result.F := L.Matrix.F;
    end
    else
    begin
      Last := @Text.Letters[Text.Lines[Block.LastLine].First];
      Result.E := Last.Matrix.E + DX * (Index - Count + 1);
      Result.F := Last.Matrix.F + DY * (Index - Count + 1);
      if Count > 1 then
      begin
        { Below the beginning of the lines, and not of the first one, which may be further in }
        L := @Text.Letters[Text.Lines[Block.FirstLine + 1].First];
        Result.E := L.Matrix.E + DX * (Index - 1);
        Result.F := L.Matrix.F + DY * (Index - 1);
      end;
    end;
  end;

  procedure Put(const Line: TStyledText);
  begin
    SetLength(Out_, Length(Out_) + 1);
    Out_[High(Out_)] := Line;
  end;

  { Whether the words of two lines had a space between them }
  function HasSpace(Index: Integer): Boolean;
  var
    A, B: string;
  begin
    if (Index < 0) or (Index + 1 >= Count) then Exit(True);
    A := Text.Letters[Text.Lines[Block.FirstLine + Index].Last].Text;
    B := Text.Letters[Text.Lines[Block.FirstLine + Index + 1].First].Text;
    { Addresses are broken without any sign. }
    if (A = '/') or (B = '/') then Exit(False);
    Result := (Trim(A) = '') or not (IsEastAsian(A) and IsEastAsian(B)) and (A <> '-');
  end;

  { The last letter of a line that is no space. Spaces may reach over the margin. }
  function LastInk(Line: Integer): Integer;
  begin
    Result := Text.Lines[Line].Last;
    while (Result > Text.Lines[Line].First) and (Trim(Text.Letters[Result].Text) = '') do
      Dec(Result);
  end;

  { The lines from the first other one on, broken for a width }
  function Wrapped(Wide: Double): TStyledLines;
  var
    I, K: Integer;
    Part, Rest: TStyledText;
  begin
    Out_ := nil;
    Rest := Default(TStyledText);
    for I := Same to High(New_) do
    begin
      { What is left of a line goes in front of the next one, as in any paragraph. }
      Part := New_[I];
      if Rest.Text <> '' then
        if Part.Text = '' then
          Put(Rest)
        else
        begin
          if HasSpace(I - 1) then
            Rest.Add(' ', Rest.Like[High(Rest.Like)]);
          Rest.Append(Part);
          Part := Rest;
        end;
      Rest := Default(TStyledText);
      if (Count = 1) or (Part.Text = '') then
      begin
        Put(Part);
        Continue;
      end;
      while Part.Text <> '' do
      begin
        if Writer.WidthOf(Part) <= Wide * 1.003 then
          K := Length(Part.Text)
        else
          K := Max(1, BreakOf(Writer, Part, Wide * 1.003));
        { The end of a changed line. Behind it the next one goes on, unless nothing was left
          over. }
        if (K = Length(Part.Text)) and (Out_ <> nil) and (I < High(New_)) and
          (Part.Text <> New_[I].Text) and (New_[I + 1].Text <> '') then
        begin
          Rest := Part;
          Break;
        end;
        Put(Part.Part(1, K).Trimmed(False, True));
        Part := Part.Part(K + 1, MaxInt).Trimmed(True, False);
      end;
    end;
    if Rest.Text <> '' then
      Put(Rest);
    Result := Out_;
  end;

begin
  Count := Block.LastLine - Block.FirstLine + 1;
  L := @Text.Letters[Text.Lines[Block.FirstLine].First];
  Size := Look.Size;
  if Size <= 0 then
    Size := Block.Look.Size;
  Factor := Size / Max(Block.Look.Size, 1E-6);
  IsSame := (LowerCase(Look.Family) = LowerCase(Block.Look.Family)) and
    (Look.IsBold = Block.Look.IsBold) and (Look.IsItalic = Block.Look.IsItalic);
  Writer.SetLook(Look, Factor, Look.Color = Block.Look.Color);
  if not IsSame then
    for I := 0 to High(New_) do
      for K := 0 to High(New_[I].Like) do
        New_[I].Like[K] := -1;
  IsSame := IsSame and (Look.Color = Block.Look.Color) and (Abs(Factor - 1) < 0.001);
  { Lines with the same text and the same look stay. }
  Same := 0;
  if IsSame then
    while (Same < Count) and (Same < Length(New_)) and (New_[Same].Text = Old[Same].Text) do
      Inc(Same);
  if (Same = Count) and (Length(New_) = Count) then Exit;
  { The matrix of the letters without their size }
  Base := L.Matrix;
  Width := L.Size;
  if Width < 1E-6 then Exit;
  Base.A := Base.A / Width;
  Base.B := Base.B / Width;
  Base.C := Base.C / Width;
  Base.D := Base.D / Width;
  Long := Max(Sqrt(Sqr(Base.A) + Sqr(Base.B)), 1E-6);
  Room := 0;
  for I := Block.FirstLine to Block.LastLine do
  begin
    Last := @Text.Letters[LastInk(I)];
    L := @Text.Letters[Text.Lines[I].First];
    Last.Matrix.Apply(Last.Width, 0, DX, DY);
    Room := Max(Room, Sqrt(Sqr(DX - L.Matrix.E) + Sqr(DY - L.Matrix.F)) / Long);
  end;
  if (Count = 1) and KeepsPlace then
  begin
    { As far as other lines around it go }
    L := @Text.Letters[Text.Lines[Block.FirstLine].First];
    for I := Max(0, Block.FirstLine - 6) to Min(High(Text.Lines), Block.FirstLine + 6) do
      if (Abs(Text.Letters[Text.Lines[I].First].Size - L.Size) < L.Size * 0.1) and
        (Text.Lines[I].X1 < Block.Rect.X2) and (Text.Lines[I].X2 > Block.Rect.X1) and
        (Abs(Base.B) < 0.001) then
        Room := Max(Room, (Text.Letters[LastInk(I)].Quad.Right - L.Matrix.E) / Long);
  end;
  if Count > 1 then
  begin
    L := @Text.Letters[Text.Lines[Block.FirstLine].First];
    Last := @Text.Letters[Text.Lines[Block.LastLine].First];
    { Only what is down, and not what is aside }
    Width := ((L.Matrix.E - Last.Matrix.E) * Base.C + (L.Matrix.F - Last.Matrix.F) * Base.D) /
      (Sqr(Base.C) + Sqr(Base.D)) / (Count - 1);
  end
  else
    Width := Size * 1.25;
  Width := Width * Max(1, Factor);
  DX := -Base.C * Width;
  DY := -Base.D * Width;
  { The same count of lines leaves those in place that did not change. }
  if Length(New_) = Count then
  begin
    Fits := True;
    if (Count > 1) or KeepsPlace then
      for I := 0 to Count - 1 do
        Fits := Fits and ((New_[I].Text = Old[I].Text) or (Writer.WidthOf(New_[I]) <=
          Room * 1.003));
    if Fits then
    begin
      for I := Same to Count - 1 do
        if (New_[I].Text <> Old[I].Text) or not IsSame then
        begin
          Writer.Take(Block.FirstLine + I);
          Writer.Line(New_[I], PlaceOf(I));
        end;
      Exit;
    end;
  end;
  { From the first other line on, all is written anew, and broken where the block ends. When that
    makes more lines, all of them become a little narrower, as long as it is hard to see. }
  Squeeze := 1;
  Out_ := Wrapped(Room);
  if (Same + Length(Out_) > Count) and (Count > 1) and
    (Same + Length(Wrapped(Room / Least)) <= Count) then
    repeat
      Squeeze := Max(Squeeze - 0.01, Least);
      Out_ := Wrapped(Room / Squeeze);
    until (Same + Length(Out_) <= Count) or (Squeeze <= Least);
  if (Same + Length(Out_) > Count) or (Count = 1) and KeepsPlace then
  begin
    if KeepsPlace then
    begin
      { There is no room for more lines. }
      for I := Same to Count - 1 do
        if New_[I].Text <> Old[I].Text then
        begin
          Writer.Take(Block.FirstLine + I);
          Writer.Line(New_[I], PlaceOf(I), EnsureRange(Room / Max(Writer.WidthOf(New_[I]),
            1E-6), 0.4, 1));
        end;
      Exit;
    end;
    Squeeze := 1;
    Out_ := Wrapped(Room);
  end;
  for I := Same to Count - 1 do
    Writer.Take(Block.FirstLine + I);
  N := Same;
  for I := 0 to High(Out_) do
  begin
    Writer.Line(Out_[I], PlaceOf(N), Squeeze);
    Inc(N);
  end;
end;

function LinesOf(Text: TPdfPageText; const Block: TPdfTextBlock): TStyledLines;
var
  I: Integer;
begin
  SetLength(Result, Block.LastLine - Block.FirstLine + 1);
  for I := 0 to High(Result) do
    Result[I] := StyledLine(Text, Block.FirstLine + I);
end;

procedure ReplaceBlock(Doc: TPdfDocument; Page: Integer; Text: TPdfPageText;
  const Block: TPdfTextBlock; const NewText: string; const Look: TPdfTextLook);
var
  Writer: TLineWriter;
  Old: TStyledLines;
begin
  if not Block.IsFound then Exit;
  Doc.BeginStep('텍스트 편집');
  Writer := TLineWriter.Create(Doc, Page, Text);
  try
    Old := LinesOf(Text, Block);
    ChangeBlock(Writer, Text, Block, Old, StyledLike(Old, StringReplace(NewText, #13, '',
      [rfReplaceAll])), Look, False);
    Writer.Finish;
  finally
    Writer.Free;
    Doc.EndStep;
  end;
end;

procedure ReplaceFound(Doc: TPdfDocument; Page: Integer; Text: TPdfPageText;
  const Found: array of TPdfFound; const NewText: string);
var
  I, K, Line, Like: Integer;
  Writer: TLineWriter;
  Block: TPdfTextBlock;
  Old, New_: TStyledLines;
begin
  if Length(Found) = 0 then Exit;
  Doc.BeginStep('바꾸기');
  Writer := TLineWriter.Create(Doc, Page, Text);
  try
    I := 0;
    while I <= High(Found) do
    begin
      Block := BlockOfLine(Text, Text.Letters[Found[I].First].Line);
      { A place may go on into a line that looks like another paragraph. }
      Block.LastLine := Max(Block.LastLine, Text.Letters[Found[I].Last].Line);
      Old := LinesOf(Text, Block);
      New_ := nil;
      SetLength(New_, Length(Old));
      for Line := Block.FirstLine to Block.LastLine do
      begin
        K := Text.Lines[Line].First;
        while K <= Text.Lines[Line].Last do
        begin
          while (I <= High(Found)) and (K > Found[I].Last) do
            Inc(I);
          if (I <= High(Found)) and (K >= Found[I].First) then
          begin
            Like := K;
            if K = Found[I].First then
              New_[Line - Block.FirstLine].Add(NewText, Like);
          end
          else
            New_[Line - Block.FirstLine].Add(Text.Letters[K].Text, K);
          Inc(K);
        end;
      end;
      for K := 0 to High(New_) do
        New_[K] := New_[K].Trimmed(False, True);
      while (I <= High(Found)) and (Text.Letters[Found[I].First].Line <= Block.LastLine) do
        Inc(I);
      if Block.IsFound then
        ChangeBlock(Writer, Text, Block, Old, New_, Block.Look, True);
    end;
    Writer.Finish;
  finally
    Writer.Free;
    Doc.EndStep;
  end;
end;

{ From the page as it is shown, with up as the larger numbers, to its own space }
function ShownToPage(Page: TPdfObj; out W, H: Double): TPdfMatrix;
var
  M: TPdfMatrix;
begin
  M := PageMatrix(Page, 1, W, H);
  Result := Matrix(1, 0, 0, -1, 0, H).Times(M.Inverse);
end;

function MatrixOps(const M: TPdfMatrix): string;
begin
  Result := PdfNumbers([M.A, M.B, M.C, M.D, M.E, M.F]) + 'cm'#10;
end;

procedure InsertText(Doc: TPdfDocument; Page: Integer; X, Y, Width: Double; const Text: string;
  const Look: TPdfTextLook);
var
  Writer: TPdfWriter;
  Lines: TPdfLaidLines;
  M: TPdfMatrix;
  W, H: Double;
begin
  if Trim(Text) = '' then Exit;
  Doc.BeginStep('텍스트 넣기');
  Writer := TPdfWriter.Create(Doc.Pdf, Look.Family, Look.IsBold, Look.IsItalic);
  try
    Writer.Prefix := 'AOT' + IntToHex(Random($FFFF), 4) + '_';
    Lines := Writer.Lay(Text, Width / Look.Size);
    M := ShownToPage(Doc[Page], W, H);
    { It stands upright, however the page is turned. }
    M.E := X;
    M.F := Y;
    Writer.Finish(Doc.EditResourceList(Page, 'Font'));
    Doc.AddContents(Page, MatrixOps(M) + Writer.Block(Lines, Look.Size,
      Look.Size * (Writer.Ascent - Writer.Descent), Width, Look.Align, Look.Color), True);
  finally
    Writer.Free;
  end;
  Doc.EndStep;
end;

{ Redaction }

procedure RedactPage(Doc: TPdfDocument; Page: Integer; const Rects: TPdfRects; Color: TRgba);
var
  Writer: TRewriter;
  Ops: string;
  I, K: Integer;
  Notes: TPdfNotes;
  Holder, Root: TPdfObj;
begin
  if Rects = nil then Exit;
  Doc.BeginStep('마스킹');
  Writer := TRewriter.Create(Doc.Store);
  try
    Writer.FDoc := Doc;
    Writer.FRects := Rects;
    Writer.Rewrite(Page);
  finally
    Writer.Free;
  end;
  Notes := ReadNotes(Doc, Page, True);
  for I := 0 to High(Notes) do
    for K := 0 to High(Rects) do
      if (Notes[I].Num > 0) and (Notes[I].Rect.X1 < Rects[K].X2) and
        (Notes[I].Rect.X2 > Rects[K].X1) and (Notes[I].Rect.Y1 < Rects[K].Y2) and
        (Notes[I].Rect.Y2 > Rects[K].Y1) then
      begin
        if Notes[I].Kind = 'Widget' then
          DeleteWidget(Doc, Page, Notes[I].Num)
        else
          DeleteNote(Doc, Page, Notes[I].Num);
        Break;
      end;
  Ops := PdfColorOps(Color, False);
  for I := 0 to High(Rects) do
    Ops := Ops + PdfNumbers([Rects[I].X1, Rects[I].Y1, Rects[I].Width, Rects[I].Height]) +
      're f'#10;
  Doc.AddContents(Page, Ops, True);
  { Small pictures of the page, and what programs keep beside it }
  Holder := Doc.EditPage(Page);
  Holder.Remove('Thumb');
  Holder.Remove('PieceInfo');
  Holder.Remove('StructParents');
  { The text is there a second time for reading aloud. }
  Root := Doc.Pdf.Trailer.Get('Root');
  if Root.Has('StructTreeRoot') then
  begin
    Root := Doc.Pdf.Edit(Doc.Pdf.Trailer.Raw('Root').Int);
    Root.Remove('StructTreeRoot');
    Root.Remove('MarkInfo');
  end;
  Doc.MustBeNew;
  Doc.EndStep;
end;

{ Pictures }

procedure InsertPicture(Doc: TPdfDocument; Page: Integer; const Rect: TPdfRect;
  Picture: Integer);
var
  Name: string;
begin
  Doc.BeginStep('이미지 삽입');
  Name := Doc.AddResource(Page, 'XObject', 'AOP', Doc.Pdf.NewRef(Picture));
  Doc.AddContents(Page, PdfNumbers([Rect.Width, 0, 0, Rect.Height, Rect.X1, Rect.Y1]) +
    'cm /' + Name + ' Do'#10, True);
  Doc.EndStep;
end;

procedure CutOut(Doc: TPdfDocument; Page: Integer; const Picture: TPdfPlaced;
  const Instead: string);
var
  Text: string;
  From: Integer;
begin
  From := Picture.OpFrom;
  Text := BytesToText(Doc.OwnContents(Page, From));
  Text := Copy(Text, 1, From) + Instead + Copy(Text, From + Picture.OpTill - Picture.OpFrom + 1,
    MaxInt);
  Doc.SetContents(Page, TextToBytes(Text));
end;

procedure DeletePicture(Doc: TPdfDocument; Page: Integer; const Picture: TPdfPlaced);
begin
  if Picture.IsDeep then Exit;
  Doc.BeginStep('이미지 삭제');
  CutOut(Doc, Page, Picture, ' ');
  Doc.EndStep;
end;

procedure MovePicture(Doc: TPdfDocument; Page: Integer; const Picture: TPdfPlaced;
  const Rect: TPdfRect);
var
  Op: string;
  M, Fit: TPdfMatrix;
  W, H: Double;
begin
  if Picture.IsDeep then Exit;
  Doc.BeginStep('이미지 편집');
  Op := Copy(BytesToText(PageContents(Doc[Page])), Picture.OpFrom + 1,
    Picture.OpTill - Picture.OpFrom);
  W := Max(Picture.Right - Picture.Left, 1E-3);
  H := Max(Picture.Top - Picture.Bottom, 1E-3);
  Fit := Matrix(Rect.Width / W, 0, 0, Rect.Height / H, 0, 0);
  Fit.E := Rect.X1 - Picture.Left * Fit.A;
  Fit.F := Rect.Y1 - Picture.Bottom * Fit.D;
  M := Picture.Matrix.Times(Fit);
  { On top of all, since the place where it was may be cut to its old size }
  CutOut(Doc, Page, Picture, ' ');
  Doc.AddContents(Page, MatrixOps(M) + Op, True);
  Doc.EndStep;
end;

procedure ReplacePicture(Doc: TPdfDocument; Page: Integer; const Picture: TPdfPlaced;
  NewPicture: Integer);
begin
  if Picture.IsDeep then Exit;
  Doc.BeginStep('이미지 바꾸기');
  CutOut(Doc, Page, Picture, '/' + Doc.AddResource(Page, 'XObject', 'AOP',
    Doc.Pdf.NewRef(NewPicture)) + ' Do');
  Doc.EndStep;
end;

{ Stamps }

procedure SetWatermark(Doc: TPdfDocument; const List: TIntegers; const Text: string;
  Angle, Opacity, SizeRatio: Double; Color: TRgba; Above: Boolean);
var
  Writer: TPdfWriter;
  Lines: TPdfLaidLines;
  Form, Fonts, Res, State, Ref: TPdfObj;
  I: Integer;
  W, H, TW, TH, S, C: Double;
  M: TPdfMatrix;
  Name, StateName: string;
begin
  Doc.BeginStep('워터마크');
  for I := 0 to High(List) do
    Doc.RemoveContents(List[I], 'Watermark');
  if Trim(Text) <> '' then
  begin
    Writer := TPdfWriter.Create(Doc.Pdf, 'Apple SD Gothic Neo', True, False);
    try
      Lines := Writer.Lay(Text);
      TW := 0;
      for I := 0 to High(Lines) do
        TW := Max(TW, Lines[I].Width * 100);
      TH := 120 * Length(Lines);
      { One form for all pages, with letters of the size 100 }
      Form := Doc.Pdf.NewStream(TextToBytes('1 0 0 1 0 ' + PdfNumber(TH) + ' cm'#10 +
        Writer.Block(Lines, 100, 120, TW, 1, Color)));
      Form.PutName('Type', 'XObject');
      Form.PutName('Subtype', 'Form');
      Form.Put('BBox', Doc.Pdf.NewNumbers([-10, -10, TW + 10, TH + 10]));
      Fonts := Doc.Pdf.NewDict;
      Writer.Finish(Fonts);
      Res := Doc.Pdf.NewDict;
      Res.Put('Font', Fonts);
      Form.Put('Resources', Res);
      Ref := Doc.Pdf.AddObject(Form);
    finally
      Writer.Free;
    end;
    for I := 0 to High(List) do
    begin
      M := ShownToPage(Doc[List[I]], W, H);
      State := Doc.Pdf.NewDict('ExtGState');
      State.Put('ca', Opacity);
      StateName := Doc.AddResource(List[I], 'ExtGState', 'AOS', State);
      Name := Doc.AddResource(List[I], 'XObject', 'AOW', Ref);
      S := Sin(DegToRad(Angle)) * SizeRatio * W / 100;
      C := Cos(DegToRad(Angle)) * SizeRatio * W / 100;
      Doc.AddContents(List[I], '/Artifact <</Type /Pagination /Subtype /Watermark>> BDC'#10 +
        '/' + StateName + ' gs'#10 + MatrixOps(Matrix(1, 0, 0, 1, -TW / 2, -TH / 2)
        .Times(Matrix(C, S, -S, C, W / 2, H / 2)).Times(M)) + '/' + Name + ' Do'#10'EMC',
        Above, 'Watermark');
    end;
  end;
  Doc.EndStep;
end;

procedure MergeFonts(Doc: TPdfDocument; Page: Integer; Fonts: TPdfObj);
var
  I: Integer;
  List: TPdfObj;
begin
  List := Doc.EditResourceList(Page, 'Font');
  for I := 0 to Fonts.Count - 1 do
    List.Put(Fonts.Keys[I], Fonts.Items[I]);
end;

{ Writes a text for each page into the margins }
procedure PutInMargins(Doc: TPdfDocument; const List: TIntegers; const Mark: string;
  const Look: TPdfTextLook; const Texts: array of TPdfHeadFoot);
var
  Writer: TPdfWriter;
  I: Integer;
  Place: TPdfStampPlace;
  Laid: array of array[TPdfStampPlace] of TPdfLaidLines;
  Fonts: TPdfObj;
  Ops, Text: string;
  W, H, Edge, Up, Y, X: Double;
  M: TPdfMatrix;
const
  Side = 36;
begin
  Writer := TPdfWriter.Create(Doc.Pdf, Look.Family, Look.IsBold, Look.IsItalic);
  try
    Writer.Prefix := 'AO' + Copy(Mark, 1, 1) + IntToHex(Random($FFFF), 4) + '_';
    SetLength(Laid, Length(List));
    for I := 0 to High(List) do
      for Place := Low(Place) to High(Place) do
      begin
        Text := Texts[Min(I, High(Texts))].Texts[Place];
        if Text = '' then Continue;
        Text := StringReplace(Text, '{n}', IntToStr(Texts[Min(I, High(Texts))].StartAt + I),
          [rfReplaceAll]);
        Text := StringReplace(Text, '{total}', IntToStr(Length(List)), [rfReplaceAll]);
        Laid[I][Place] := Writer.Lay(Text);
      end;
    Fonts := Doc.Pdf.NewDict;
    Writer.Finish(Fonts);
    for I := 0 to High(List) do
    begin
      M := ShownToPage(Doc[List[I]], W, H);
      Ops := '';
      Up := Look.Size * 1.3;
      Edge := Min(Side, W / 10);
      for Place := Low(Place) to High(Place) do
      begin
        if Laid[I][Place] = nil then Continue;
        if Place <= spHeadRight then
          Y := H - Min(24, H / 20)
        else
          Y := Min(24, H / 20) + Up;
        X := Edge;
        Ops := Ops + 'q 1 0 0 1 ' + PdfNumbers([X, Y]) + 'cm'#10 + Writer.Block(Laid[I][Place],
          Look.Size, Up, W - 2 * Edge, Ord(Place) mod 3, Look.Color) + 'Q'#10;
      end;
      if Ops = '' then Continue;
      MergeFonts(Doc, List[I], Fonts);
      Doc.AddContents(List[I], '/Artifact <</Type /Pagination>> BDC'#10 + MatrixOps(M) + Ops +
        'EMC', True, Mark);
    end;
  finally
    Writer.Free;
  end;
end;

procedure SetHeadFoot(Doc: TPdfDocument; const List: TIntegers; const Value: TPdfHeadFoot);
var
  I: Integer;
begin
  Doc.BeginStep('머리글/바닥글');
  for I := 0 to High(List) do
    Doc.RemoveContents(List[I], 'HeadFoot');
  PutInMargins(Doc, List, 'HeadFoot', Value.Look, [Value]);
  Doc.EndStep;
end;

procedure SetBates(Doc: TPdfDocument; const List: TIntegers; const Prefix, Suffix: string;
  Start, Digits: Integer; Place: TPdfStampPlace; const Look: TPdfTextLook);
var
  I: Integer;
  Texts: array of TPdfHeadFoot;
begin
  Doc.BeginStep('Bates 번호');
  SetLength(Texts, Length(List));
  for I := 0 to High(List) do
  begin
    Doc.RemoveContents(List[I], 'Bates');
    Texts[I] := Default(TPdfHeadFoot);
    Texts[I].Texts[Place] := Prefix + Format('%.*d', [Digits, Start + I]) + Suffix;
  end;
  if Texts <> nil then
    PutInMargins(Doc, List, 'Bates', Look, Texts);
  Doc.EndStep;
end;

procedure RemoveStamps(Doc: TPdfDocument; const List: TIntegers);
var
  I: Integer;
begin
  Doc.BeginStep('워터마크 지우기');
  for I := 0 to High(List) do
  begin
    Doc.RemoveContents(List[I], 'Watermark');
    Doc.RemoveContents(List[I], 'HeadFoot');
    Doc.RemoveContents(List[I], 'Bates');
  end;
  Doc.EndStep;
end;

{ Smaller files }

function Reduced(Doc: TPdfDocument; MaxSide, Quality: Integer): TBytes;
var
  I, K, W, H, NW, NH: Integer;
  Obj, New_: TPdfObj;
  Picture: TPdfPicture;
  Colors: TRgbaArray;
  Small, Jpeg, Gray: TBytes;
  Steps: TPdfChanges;
  IsPhoto: Boolean;
begin
  { It is only for the copy. Nothing of it stays in the document. }
  Doc.Pdf.BeginStep;
  try
    for I := 1 to Doc.Pdf.Count - 1 do
    begin
      Obj := Doc.Pdf.Load(I);
      if Obj.Kind <> pkStream then Continue;
      if not Obj.Get('Subtype').IsName('Image') then
      begin
        { Streams without any packing }
        if not Obj.Has('Filter') and (Obj.Get('Length').AsInt > 200) then
        begin
          Gray := Doc.Pdf.Decode(Obj);
          Doc.Pdf.Edit(I).SetData(Gray);
        end;
        Continue;
      end;
      W := Obj.Get('Width').AsInt;
      H := Obj.Get('Height').AsInt;
      if Obj.Get('ImageMask').AsBool or (W < 32) or (H < 32) or
        (Obj.Get('BitsPerComponent').AsInt(8) = 1) then Continue;
      IsPhoto := Obj.Get('Filter').IsName('DCTDecode') or
        Obj.Get('Filter')[0].IsName('DCTDecode') or Obj.Get('Filter').IsName('JPXDecode');
      if (Max(W, H) <= MaxSide) and not IsPhoto then Continue;
      Picture := LoadPicture(Obj, Doc.Pdf.Null);
      if Picture = nil then Continue;
      try
        if Picture.Mask <> nil then
          { Its cover is read with it and must stay the same size only in relation. }
          FreeAndNil(Picture.Mask);
        W := Picture.Width;
        H := Picture.Height;
        NW := W;
        NH := H;
        if Max(W, H) > MaxSide then
        begin
          NW := Max(1, Round(W * (MaxSide / Max(W, H))));
          NH := Max(1, Round(H * (MaxSide / Max(W, H))));
        end;
        SetLength(Colors, W * H);
        for K := 0 to W * H - 1 do
          Colors[K] := Picture.Point(K mod W, K div W);
        if (NW <> W) or (NH <> H) then
        begin
          Small := Resample(@Colors[0], 4, W, H, NW, NH, 0, 0, NW, NH);
          SetLength(Colors, NW * NH);
          Move(Small[0], Colors[0], Length(Small));
        end;
        Jpeg := EncodeJpeg(Colors, NW, NH, Quality);
        if Length(Jpeg) >= Length(Doc.Pdf.RawData(Obj)) then Continue;
        New_ := Doc.Pdf.Edit(I);
        New_.SetData(Jpeg, False);
        New_.PutName('Filter', 'DCTDecode');
        New_.PutName('ColorSpace', 'DeviceRGB');
        New_.PutInt('BitsPerComponent', 8);
        New_.PutInt('Width', NW);
        New_.PutInt('Height', NH);
        New_.Remove('DecodeParms');
        New_.Remove('Decode');
        { Colors that are not painted are of the old kind. }
        if New_.Get('Mask').Kind = pkArray then
          New_.Remove('Mask');
      finally
        Picture.Free;
      end;
    end;
    Result := Doc.Pdf.SaveNew(Doc.Pdf.Crypt, Doc.Pdf.Crypt <> nil);
  finally
    Steps := Doc.Pdf.EndStep;
    Doc.Pdf.TakeBack(Steps);
  end;
end;

end.
