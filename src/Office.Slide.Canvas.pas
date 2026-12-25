{ What slides are drawn on. Shapes on slides are turned and mirrored, see-through, and filled with
  ramps of colors and pictures, which the canvas of the VCL does not do. This one has it all. There
  is one for files in the SVG format, one that draws on any canvas as well as that can, and the one
  of macOS is in Office.Slide.MacCanvas. }
unit Office.Slide.Canvas;

{$mode objfpc}{$H+}{$modeswitch advancedrecords}

interface

uses
  Classes, SysUtils, Math, Types, Vcl.Graphics, Vcl.VectorGraphics, Office.Slide.Shapes,
  Office.Slide.Theme, Office.Slide.Text, Office.Word.Fonts;

type
  { x' = A x + C y + E and y' = B x + D y + F }
  TSlideMatrix = record
    A, B, C, D, E, F: Double;
    procedure Reset;
    { What is done first is Other. }
    function Times(const Other: TSlideMatrix): TSlideMatrix;
    procedure Apply(var X, Y: Double);
    function Inverse: TSlideMatrix;
  end;

  TInkKind = (inkNone, inkSolid, inkLinear, inkRadial);
  { What a path is filled with. The colors of a ramp go from the first point to the second, or
    from the first point out to the radius. }
  TSlideInk = record
    Kind: TInkKind;
    Color: TSlideColor;
    Stops: TGradientStops;
    X1, Y1, X2, Y2, Radius: Double;
  end;

  TSlidePen = record
    { Nothing is drawn with NoColor. }
    Color: TSlideColor;
    Width: Double;
    Dash: TDoubles;
    { flat, round or square, and miter, round or bevel }
    Cap, Join: string;
  end;

  TSlideLetters = record
    Text: string;
    Style: TLetterStyle;
    Color: TSlideColor;
    { The left end, and the line that the letters stand on }
    X, Baseline: Double;
    { How wide they were taken to be }
    Width: Double;
    Spacing: Double;
    Underline, Strike, RightToLeft: Boolean;
    OutlineColor: TSlideColor;
    OutlineWidth: Double;
  end;

  { A picture of the file, ready to be drawn }
  TSlidePicture = class
  private
    FGraphic: TPicture;
    FTriedGraphic: Boolean;
    FMark: Pointer;
  public
    { The file. For a picture of plain points it has red, green, blue and opacity of each, from
      the upper left on. }
    Data: TBytes;
    IsPlain: Boolean;
    { The size in points of the picture. 0 when it is of a kind that is not known. }
    Width, Height: Integer;
    { Points of the picture for one inch, or 0 }
    Density: Double;
    { What the system made of it, for the canvas of the system }
    Native: Pointer;
    HasNative: Boolean;
    constructor Create(const AData: TBytes);
    constructor CreatePlain(const AData: TBytes; AWidth, AHeight: Integer);
    destructor Destroy; override;
    { Nil when the VCL cannot read it }
    function Graphic: TPicture;
  end;

  TMediaEvent = function(const Name: string): TBytes of object;
  { Something that is another when the name stands for other bytes }
  TMediaMarkEvent = function(const Name: string): Pointer of object;

  { The pictures of a file by the names of their parts }
  TSlidePictures = class
  private
    FList: TStringList;
    FOnMedia: TMediaEvent;
    FOnMark: TMediaMarkEvent;
  public
    constructor Create(AOnMedia: TMediaEvent; AOnMark: TMediaMarkEvent);
    destructor Destroy; override;
    procedure Clear;
    { Nil when there is none }
    function Find(const Name: string): TSlidePicture;
    { Width divided by height, or 0 }
    function AspectOf(const Name: string): Double;
  end;

  { Everything is in the units of the slide, which are pixels at 96 to the inch. }
  TSlideCanvas = class
  private
    FMatrices: array of TSlideMatrix;
  protected
    FMatrix: TSlideMatrix;
    procedure MatrixChanged(const Change: TSlideMatrix); virtual;
  public
    constructor Create;
    { Keeps the place, the clip and the shadow, and brings them back }
    procedure Save; virtual;
    procedure Restore; virtual;
    procedure Concat(const Change: TSlideMatrix);
    procedure Move(DX, DY: Double);
    procedure Stretch(SX, SY: Double);
    { Degrees, clockwise }
    procedure Turn(Angle: Double);
    procedure Clip(const Path: TSlidePath); virtual; abstract;
    { What is drawn from now on throws a shadow. NoColor ends it. }
    procedure SetShadow(Color: TSlideColor; DX, DY, Blur: Double); virtual; abstract;
    { EvenOdd leaves out what lies inside of an odd number of parts. }
    procedure FillPath(const Path: TSlidePath; const Ink: TSlideInk;
      EvenOdd: Boolean = False); virtual; abstract;
    procedure StrokePath(const Path: TSlidePath; const Pen: TSlidePen); virtual; abstract;
    { Source has the parts of the picture that are cut off. }
    procedure DrawPicture(Picture: TSlidePicture; const Source: TSlideRect; X, Y, W, H: Double;
      Opacity: Double); virtual; abstract;
    { Colors in rows from the top, stretched over the rectangle }
    procedure DrawColors(const Colors: array of TSlideColor; Columns: Integer; X, Y, W,
      H: Double); virtual; abstract;
    procedure DrawLetters(const Letters: TSlideLetters); virtual; abstract;
    { What is drawn between these is one picture with this opacity. From the height Y1 to the
      height Y2 it fades away when they differ. }
    procedure BeginLayer(Opacity: Double); virtual; abstract;
    procedure EndLayer(X, W, Y1, Y2: Double); virtual; abstract;
    property Matrix: TSlideMatrix read FMatrix;
  end;

  TSvgSlideCanvas = class(TSlideCanvas)
  private
    FLines, FDefs: TStringList;
    FIds: Integer;
    { How many groups were opened since the last Save }
    FGroups: array of Integer;
    FShadow: string;
    FShadows: array of string;
    FLayer: array of Integer;
    FPictures: TStringList;
    function NewId(const Prefix: string): string;
    function InkText(const Ink: TSlideInk): string;
    procedure Open(const Attributes: string);
  protected
    procedure MatrixChanged(const Change: TSlideMatrix); override;
  public
    Width, Height: Double;
    constructor Create(AWidth, AHeight: Double);
    destructor Destroy; override;
    procedure Save; override;
    procedure Restore; override;
    procedure Clip(const Path: TSlidePath); override;
    procedure SetShadow(Color: TSlideColor; DX, DY, Blur: Double); override;
    procedure FillPath(const Path: TSlidePath; const Ink: TSlideInk;
      EvenOdd: Boolean = False); override;
    procedure StrokePath(const Path: TSlidePath; const Pen: TSlidePen); override;
    procedure DrawPicture(Picture: TSlidePicture; const Source: TSlideRect; X, Y, W, H: Double;
      Opacity: Double); override;
    procedure DrawColors(const Colors: array of TSlideColor; Columns: Integer; X, Y, W,
      H: Double); override;
    procedure DrawLetters(const Letters: TSlideLetters); override;
    procedure BeginLayer(Opacity: Double); override;
    procedure EndLayer(X, W, Y1, Y2: Double); override;
    function Content: string;
  end;

  { Without turned letters, shadows and clips. Colors that let something through are mixed with
    white. }
  TPlainSlideCanvas = class(TSlideCanvas)
  private
    FCanvas: TVectorCanvas;
    FPath: TVectorPath;
    FOpacity: Double;
    FOpacities: array of Double;
    function Plain(Color: TSlideColor): TColor;
    function PlainInk(const Ink: TSlideInk): TColor;
    procedure SetPath(const Path: TSlidePath);
    function Factor: Double;
  public
    { The canvas stays with the caller. }
    constructor Create(ACanvas: TVectorCanvas);
    destructor Destroy; override;
    procedure Clip(const Path: TSlidePath); override;
    procedure SetShadow(Color: TSlideColor; DX, DY, Blur: Double); override;
    procedure FillPath(const Path: TSlidePath; const Ink: TSlideInk;
      EvenOdd: Boolean = False); override;
    procedure StrokePath(const Path: TSlidePath; const Pen: TSlidePen); override;
    procedure DrawPicture(Picture: TSlidePicture; const Source: TSlideRect; X, Y, W, H: Double;
      Opacity: Double); override;
    procedure DrawColors(const Colors: array of TSlideColor; Columns: Integer; X, Y, W,
      H: Double); override;
    procedure DrawLetters(const Letters: TSlideLetters); override;
    procedure BeginLayer(Opacity: Double); override;
    procedure EndLayer(X, W, Y1, Y2: Double); override;
  end;

var
  { Gives back what a canvas of the system made of a picture }
  FreeNativePicture: procedure(Native: Pointer) = nil;

function SolidInk(Color: TSlideColor): TSlideInk;
{ One color for a whole ramp }
function MeanColor(const Stops: TGradientStops): TSlideColor;
{ The size and the density of a PNG, JPEG, GIF or BMP }
function PictureSize(const Data: TBytes; out Width, Height: Integer; out Density: Double): Boolean;
function OpacityOf(Color: TSlideColor): Double;
function WithOpacity(Color: TSlideColor; Opacity: Double): TSlideColor;
{ The script of the first letters that tell one }
function ScriptOf(const Text: string): TWordScript;
{ The font on this computer that stands for the one of a file, and whether it can be bold }
function DrawnStyle(const Style: TLetterStyle; const Text: string): TLetterStyle;
function NoCut: TSlideRect;

implementation

uses
  Base64, Zstream, Office.Word.Paint;

function SolidInk(Color: TSlideColor): TSlideInk;
begin
  Result := Default(TSlideInk);
  if Color = NoColor then Exit;
  Result.Kind := inkSolid;
  Result.Color := Color;
end;

function NoCut: TSlideRect;
begin
  Result := Default(TSlideRect);
end;

function OpacityOf(Color: TSlideColor): Double;
begin
  Result := (Color shr 24) / 255;
end;

function WithOpacity(Color: TSlideColor; Opacity: Double): TSlideColor;
begin
  Result := (Color and $FFFFFF) or
    (LongWord(EnsureRange(Round((Color shr 24) * Opacity), 0, 255)) shl 24);
end;

function MeanColor(const Stops: TGradientStops): TSlideColor;
var
  I, Shift: Integer;
  Sum: Double;
begin
  Result := NoColor;
  if Stops = nil then Exit;
  Shift := 0;
  while Shift <= 24 do
  begin
    Sum := 0;
    for I := 0 to High(Stops) do
      Sum := Sum + ((Stops[I].Color shr Shift) and $FF);
    Result := Result or (LongWord(Round(Sum / Length(Stops))) shl Shift);
    Inc(Shift, 8);
  end;
end;

function ScriptOf(const Text: string): TWordScript;
var
  I: Integer;
  Code: LongWord;
begin
  I := 1;
  while I <= Length(Text) - 2 do
  begin
    { Three bytes hold all letters of East Asia that matter here. }
    if Ord(Text[I]) and $F0 <> $E0 then
    begin
      Inc(I);
      Continue;
    end;
    Code := (Ord(Text[I]) and $F) shl 12 or (Ord(Text[I + 1]) and $3F) shl 6 or
      Ord(Text[I + 2]) and $3F;
    case Code of
      $1100..$11FF, $3130..$318F, $A960..$A97F, $AC00..$D7FF: Exit(wfKorean);
      $3040..$30FF, $31F0..$31FF, $FF66..$FF9F: Exit(wfJapanese);
      $2E80..$2FDF, $3400..$9FFF, $F900..$FAFF: Exit(wfChinese);
    end;
    Inc(I, 3);
  end;
  Result := wfLatin;
end;

function DrawnStyle(const Style: TLetterStyle; const Text: string): TLetterStyle;
begin
  Result := Style;
  Result.Font := ScreenFont(Style.Font, ScriptOf(Text));
  if Result.Bold and HasNoBold(Result.Font) then
    Result.Bold := False;
end;

{ The sizes of pictures }

function PictureSize(const Data: TBytes; out Width, Height: Integer; out Density: Double): Boolean;

  function Big(At, Count: Integer): Integer;
  begin
    Result := 0;
    while Count > 0 do
    begin
      if At > High(Data) then Exit(0);
      Result := Result shl 8 or Data[At];
      Inc(At);
      Dec(Count);
    end;
  end;

  function Little(At, Count: Integer): Integer;
  begin
    Result := 0;
    if At + Count > Length(Data) then Exit;
    while Count > 0 do
    begin
      Dec(Count);
      Result := Result shl 8 or Data[At + Count];
    end;
  end;

  procedure ReadPng;
  var
    At, Size: Integer;
  begin
    Width := Big(16, 4);
    Height := Big(20, 4);
    At := 8;
    while At + 12 <= Length(Data) do
    begin
      Size := Big(At, 4);
      if (Size < 0) or (Size > Length(Data)) then Exit;
      if (Data[At + 4] = Ord('p')) and (Data[At + 5] = Ord('H')) and (Size >= 9) then
      begin
        if Big(At + 16, 1) = 1 then
          Density := Big(At + 8, 4) * 0.0254;
        Exit;
      end;
      if Data[At + 4] = Ord('I') then
        if Data[At + 5] <> Ord('H') then Exit;
      Inc(At, Size + 12);
    end;
  end;

  procedure ReadJpeg;
  var
    At, Size: Integer;
  begin
    At := 2;
    while At + 9 < Length(Data) do
    begin
      if Data[At] <> $FF then Exit;
      if Data[At + 1] = $FF then
      begin
        Inc(At);
        Continue;
      end;
      Size := Big(At + 2, 2);
      case Data[At + 1] of
        $E0:
          if (Data[At + 4] = Ord('J')) and (Data[At + 5] = Ord('F')) then
            case Big(At + 11, 1) of
              1: Density := Big(At + 12, 2);
              2: Density := Big(At + 12, 2) * 2.54;
            end;
        $C0..$C3, $C5..$C7, $C9..$CB, $CD..$CF:
          begin
            Height := Big(At + 5, 2);
            Width := Big(At + 7, 2);
            Exit;
          end;
        $D9, $DA:
          Exit;
      end;
      Inc(At, Size + 2);
    end;
  end;

begin
  Width := 0;
  Height := 0;
  Density := 0;
  if Length(Data) > 26 then
    if (Data[0] = $89) and (Data[1] = Ord('P')) then
      ReadPng
    else if (Data[0] = $FF) and (Data[1] = $D8) then
      ReadJpeg
    else if (Data[0] = Ord('G')) and (Data[1] = Ord('I')) then
    begin
      Width := Little(6, 2);
      Height := Little(8, 2);
    end
    else if (Data[0] = Ord('B')) and (Data[1] = Ord('M')) then
    begin
      Width := Little(18, 4);
      Height := Abs(Little(22, 4));
    end;
  if (Density < 1) or (Density > 10000) then
    Density := 0;
  Result := (Width > 0) and (Height > 0);
  if not Result then
  begin
    Width := 0;
    Height := 0;
  end;
end;

{ TSlidePicture }

constructor TSlidePicture.Create(const AData: TBytes);
begin
  inherited Create;
  Data := AData;
  PictureSize(Data, Width, Height, Density);
end;

constructor TSlidePicture.CreatePlain(const AData: TBytes; AWidth, AHeight: Integer);
begin
  inherited Create;
  Data := AData;
  Width := AWidth;
  Height := AHeight;
  IsPlain := True;
end;

destructor TSlidePicture.Destroy;
begin
  if (Native <> nil) and Assigned(FreeNativePicture) then
    FreeNativePicture(Native);
  FGraphic.Free;
  inherited;
end;

function TSlidePicture.Graphic: TPicture;
begin
  if not FTriedGraphic then
  begin
    FTriedGraphic := True;
    if not IsPlain then
      FGraphic := LoadGraphic(Data);
  end;
  Result := FGraphic;
end;

{ TSlidePictures }

constructor TSlidePictures.Create(AOnMedia: TMediaEvent; AOnMark: TMediaMarkEvent);
begin
  inherited Create;
  FList := TStringList.Create;
  FList.OwnsObjects := True;
  FList.Sorted := True;
  FOnMedia := AOnMedia;
  FOnMark := AOnMark;
end;

destructor TSlidePictures.Destroy;
begin
  FList.Free;
  inherited;
end;

procedure TSlidePictures.Clear;
begin
  FList.Clear;
end;

function TSlidePictures.Find(const Name: string): TSlidePicture;
var
  Index: Integer;
  Data: TBytes;
begin
  Result := nil;
  if Name = '' then Exit;
  if FList.Find(Name, Index) then
  begin
    Result := TSlidePicture(FList.Objects[Index]);
    { After a change was taken back, a name can stand for something else. }
    if Result.FMark = FOnMark(Name) then Exit;
    Result := nil;
    FList.Delete(Index);
  end;
  Data := FOnMedia(Name);
  if Data = nil then Exit;
  Result := TSlidePicture.Create(Data);
  Result.FMark := FOnMark(Name);
  FList.AddObject(Name, Result);
end;

function TSlidePictures.AspectOf(const Name: string): Double;
var
  Picture: TSlidePicture;
begin
  Result := 0;
  Picture := Find(Name);
  if (Picture <> nil) and (Picture.Height > 0) then
    Result := Picture.Width / Picture.Height;
end;

{ TSlideMatrix }

procedure TSlideMatrix.Reset;
begin
  A := 1;
  B := 0;
  C := 0;
  D := 1;
  E := 0;
  F := 0;
end;

function TSlideMatrix.Times(const Other: TSlideMatrix): TSlideMatrix;
begin
  Result.A := A * Other.A + C * Other.B;
  Result.B := B * Other.A + D * Other.B;
  Result.C := A * Other.C + C * Other.D;
  Result.D := B * Other.C + D * Other.D;
  Result.E := A * Other.E + C * Other.F + E;
  Result.F := B * Other.E + D * Other.F + F;
end;

procedure TSlideMatrix.Apply(var X, Y: Double);
var
  Old: Double;
begin
  Old := X;
  X := A * Old + C * Y + E;
  Y := B * Old + D * Y + F;
end;

function TSlideMatrix.Inverse: TSlideMatrix;
var
  Size: Double;
begin
  Size := A * D - B * C;
  if Size = 0 then
  begin
    Result.Reset;
    Exit;
  end;
  Result.A := D / Size;
  Result.B := -B / Size;
  Result.C := -C / Size;
  Result.D := A / Size;
  Result.E := (C * F - D * E) / Size;
  Result.F := (B * E - A * F) / Size;
end;

{ TSlideCanvas }

constructor TSlideCanvas.Create;
begin
  inherited Create;
  FMatrix.Reset;
end;

procedure TSlideCanvas.MatrixChanged(const Change: TSlideMatrix);
begin
end;

procedure TSlideCanvas.Save;
begin
  SetLength(FMatrices, Length(FMatrices) + 1);
  FMatrices[High(FMatrices)] := FMatrix;
end;

procedure TSlideCanvas.Restore;
begin
  FMatrix := FMatrices[High(FMatrices)];
  SetLength(FMatrices, High(FMatrices));
end;

procedure TSlideCanvas.Concat(const Change: TSlideMatrix);
begin
  FMatrix := FMatrix.Times(Change);
  MatrixChanged(Change);
end;

procedure TSlideCanvas.Move(DX, DY: Double);
var
  Change: TSlideMatrix;
begin
  Change.Reset;
  Change.E := DX;
  Change.F := DY;
  Concat(Change);
end;

procedure TSlideCanvas.Stretch(SX, SY: Double);
var
  Change: TSlideMatrix;
begin
  Change.Reset;
  Change.A := SX;
  Change.D := SY;
  Concat(Change);
end;

procedure TSlideCanvas.Turn(Angle: Double);
var
  Change: TSlideMatrix;
  S, C: Double;
begin
  Change.Reset;
  SinCos(Angle * Pi / 180, S, C);
  Change.A := C;
  Change.B := S;
  Change.C := -S;
  Change.D := C;
  Concat(Change);
end;

{ TSvgSlideCanvas }

function Num(Value: Double): string;
var
  Settings: TFormatSettings;
begin
  Settings := DefaultFormatSettings;
  Settings.DecimalSeparator := '.';
  Result := FloatToStrF(Round(Value * 1000) / 1000, ffGeneral, 12, 0, Settings);
end;

function Attribute(const Name, Value: string): string;
begin
  Result := ' ' + Name + '="' + Value + '"';
end;

function EscapeText(const Text: string): string;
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
      #0..#8, #11..#31: ;
    else
      Result := Result + Text[I];
    end;
end;

function HexOf(Color: TSlideColor): string;
begin
  Result := '#' + IntToHex(Color and $FFFFFF, 6);
end;

function PathText(const Path: TSlidePath): string;
var
  I, P: Integer;
  Text: TStringBuilder;

  procedure Put(Count: Integer);
  begin
    while Count > 0 do
    begin
      Text.Append(Num(Path.Points[P]));
      if Count > 1 then
        Text.Append(' ');
      Inc(P);
      Dec(Count);
    end;
  end;

begin
  Text := TStringBuilder.Create;
  try
    P := 0;
    for I := 0 to High(Path.Verbs) do
      case Path.Verbs[I] of
        pvMove:
          begin
            Text.Append('M');
            Put(2);
          end;
        pvLine:
          begin
            Text.Append('L');
            Put(2);
          end;
        pvCurve:
          begin
            Text.Append('C');
            Put(6);
          end;
        pvClose: Text.Append('Z');
      end;
    Result := Text.ToString;
  finally
    Text.Free;
  end;
end;

function Base64Of(const Data: TBytes): string;
var
  Raw: RawByteString;
begin
  SetLength(Raw, Length(Data));
  if Data <> nil then
    System.Move(Data[0], Raw[1], Length(Data));
  Result := EncodeStringBase64(Raw);
end;

{ A PNG with an opacity for every point }
function PngOf(const Colors: array of TSlideColor; Columns: Integer): TBytes;
var
  Table: array[0..255] of LongWord;
  Out_: TBytesStream;
  Packer: TCompressionStream;
  Raw: TBytesStream;
  I, K: Integer;
  Sum: LongWord;
  Head: TBytes;

  procedure Put(Stream: TStream; Value: LongWord);
  begin
    Value := NtoBE(Value);
    Stream.WriteBuffer(Value, 4);
  end;

  procedure Chunk(const Name: string; const Data: TBytes; Size: Integer);
  var
    N: Integer;
  begin
    Put(Out_, Size);
    Out_.WriteBuffer(Name[1], 4);
    if Size > 0 then
      Out_.WriteBuffer(Data[0], Size);
    Sum := $FFFFFFFF;
    for N := 1 to 4 do
      Sum := Table[(Sum xor Ord(Name[N])) and $FF] xor (Sum shr 8);
    for N := 0 to Size - 1 do
      Sum := Table[(Sum xor Data[N]) and $FF] xor (Sum shr 8);
    Put(Out_, Sum xor $FFFFFFFF);
  end;

const
  Signature: array[0..7] of Byte = ($89, $50, $4E, $47, $0D, $0A, $1A, $0A);
begin
  for I := 0 to 255 do
  begin
    Sum := I;
    for K := 1 to 8 do
      if Odd(Sum) then
        Sum := $EDB88320 xor (Sum shr 1)
      else
        Sum := Sum shr 1;
    Table[I] := Sum;
  end;
  Out_ := TBytesStream.Create;
  Raw := TBytesStream.Create;
  try
    Out_.WriteBuffer(Signature, 8);
    Head := nil;
    SetLength(Head, 13);
    PLongWord(@Head[0])^ := NtoBE(LongWord(Columns));
    PLongWord(@Head[4])^ := NtoBE(LongWord(Length(Colors) div Columns));
    Head[8] := 8;
    Head[9] := 6;
    Chunk('IHDR', Head, 13);
    Packer := TCompressionStream.Create(clDefault, Raw);
    try
      for I := 0 to High(Colors) do
      begin
        if I mod Columns = 0 then
          Packer.WriteByte(0);
        { Red, green, blue and the opacity }
        Sum := NtoBE((Colors[I] shl 8) or (Colors[I] shr 24));
        Packer.WriteBuffer(Sum, 4);
      end;
    finally
      Packer.Free;
    end;
    Chunk('IDAT', Raw.Bytes, Raw.Size);
    Chunk('IEND', nil, 0);
    Result := Copy(Out_.Bytes, 0, Out_.Size);
  finally
    Raw.Free;
    Out_.Free;
  end;
end;

constructor TSvgSlideCanvas.Create(AWidth, AHeight: Double);
begin
  inherited Create;
  Width := AWidth;
  Height := AHeight;
  FLines := TStringList.Create;
  FDefs := TStringList.Create;
  FPictures := TStringList.Create;
  SetLength(FGroups, 1);
end;

destructor TSvgSlideCanvas.Destroy;
begin
  FPictures.Free;
  FDefs.Free;
  FLines.Free;
  inherited;
end;

function TSvgSlideCanvas.NewId(const Prefix: string): string;
begin
  Inc(FIds);
  Result := Prefix + IntToStr(FIds);
end;

procedure TSvgSlideCanvas.Open(const Attributes: string);
begin
  FLines.Add('<g' + Attributes + '>');
  Inc(FGroups[High(FGroups)]);
end;

procedure TSvgSlideCanvas.MatrixChanged(const Change: TSlideMatrix);
begin
  Open(Attribute('transform', 'matrix(' + Num(Change.A) + ' ' + FloatToStrF(Change.B, ffGeneral,
    9, 0) + ' ' + FloatToStrF(Change.C, ffGeneral, 9, 0) + ' ' + Num(Change.D) + ' ' +
    Num(Change.E) + ' ' + Num(Change.F) + ')'));
end;

procedure TSvgSlideCanvas.Save;
begin
  inherited;
  SetLength(FGroups, Length(FGroups) + 1);
  SetLength(FShadows, Length(FShadows) + 1);
  FShadows[High(FShadows)] := FShadow;
end;

procedure TSvgSlideCanvas.Restore;
begin
  inherited;
  while FGroups[High(FGroups)] > 0 do
  begin
    FLines.Add('</g>');
    Dec(FGroups[High(FGroups)]);
  end;
  SetLength(FGroups, High(FGroups));
  FShadow := FShadows[High(FShadows)];
  SetLength(FShadows, High(FShadows));
end;

procedure TSvgSlideCanvas.Clip(const Path: TSlidePath);
var
  Id: string;
begin
  Id := NewId('c');
  FDefs.Add('<clipPath' + Attribute('id', Id) + '><path' + Attribute('d', PathText(Path)) +
    '/></clipPath>');
  Open(Attribute('clip-path', 'url(#' + Id + ')'));
end;

procedure TSvgSlideCanvas.SetShadow(Color: TSlideColor; DX, DY, Blur: Double);
var
  Id: string;
begin
  FShadow := '';
  if Color = NoColor then Exit;
  Id := NewId('s');
  FDefs.Add('<filter' + Attribute('id', Id) + Attribute('x', '-50%') + Attribute('y', '-50%') +
    Attribute('width', '200%') + Attribute('height', '200%') + '><feDropShadow' +
    Attribute('dx', Num(DX)) + Attribute('dy', Num(DY)) +
    Attribute('stdDeviation', Num(Blur / 2)) + Attribute('flood-color', HexOf(Color)) +
    Attribute('flood-opacity', Num(OpacityOf(Color))) + '/></filter>');
  FShadow := Attribute('filter', 'url(#' + Id + ')');
end;

function TSvgSlideCanvas.InkText(const Ink: TSlideInk): string;
var
  Id, Text: string;
  I: Integer;
begin
  case Ink.Kind of
    inkSolid:
      begin
        Result := Attribute('fill', HexOf(Ink.Color));
        if Ink.Color shr 24 < 255 then
          Result := Result + Attribute('fill-opacity', Num(OpacityOf(Ink.Color)));
      end;
    inkLinear, inkRadial:
      begin
        Id := NewId('g');
        if Ink.Kind = inkLinear then
          Text := '<linearGradient' + Attribute('x1', Num(Ink.X1)) + Attribute('y1', Num(Ink.Y1)) +
            Attribute('x2', Num(Ink.X2)) + Attribute('y2', Num(Ink.Y2))
        else
          Text := '<radialGradient' + Attribute('cx', Num(Ink.X1)) + Attribute('cy', Num(Ink.Y1)) +
            Attribute('r', Num(Ink.Radius));
        Text := Text + Attribute('id', Id) + Attribute('gradientUnits', 'userSpaceOnUse') + '>';
        for I := 0 to High(Ink.Stops) do
          Text := Text + '<stop' + Attribute('offset', Num(EnsureRange(Ink.Stops[I].Pos, 0, 1))) +
            Attribute('stop-color', HexOf(Ink.Stops[I].Color)) +
            Attribute('stop-opacity', Num(OpacityOf(Ink.Stops[I].Color))) + '/>';
        if Ink.Kind = inkLinear then
          FDefs.Add(Text + '</linearGradient>')
        else
          FDefs.Add(Text + '</radialGradient>');
        Result := Attribute('fill', 'url(#' + Id + ')');
      end;
  else
    Result := Attribute('fill', 'none');
  end;
end;

procedure TSvgSlideCanvas.FillPath(const Path: TSlidePath; const Ink: TSlideInk;
  EvenOdd: Boolean);
var
  Rule: string;
begin
  if (Ink.Kind = inkNone) or Path.IsEmpty then Exit;
  Rule := '';
  if EvenOdd then
    Rule := Attribute('fill-rule', 'evenodd');
  FLines.Add('<path' + Attribute('d', PathText(Path)) + InkText(Ink) + Rule + FShadow + '/>');
end;

procedure TSvgSlideCanvas.StrokePath(const Path: TSlidePath; const Pen: TSlidePen);
var
  Text, Dash: string;
  I: Integer;
begin
  if (Pen.Color = NoColor) or (Pen.Width <= 0) or Path.IsEmpty then Exit;
  Text := Attribute('fill', 'none') + Attribute('stroke', HexOf(Pen.Color)) +
    Attribute('stroke-width', Num(Pen.Width));
  if Pen.Color shr 24 < 255 then
    Text := Text + Attribute('stroke-opacity', Num(OpacityOf(Pen.Color)));
  if Pen.Dash <> nil then
  begin
    Dash := '';
    for I := 0 to High(Pen.Dash) do
      Dash := Dash + ' ' + Num(Pen.Dash[I]);
    Text := Text + Attribute('stroke-dasharray', Trim(Dash));
  end;
  if (Pen.Cap = 'round') or (Pen.Cap = 'square') then
    Text := Text + Attribute('stroke-linecap', Pen.Cap);
  if (Pen.Join = 'round') or (Pen.Join = 'bevel') then
    Text := Text + Attribute('stroke-linejoin', Pen.Join);
  FLines.Add('<path' + Attribute('d', PathText(Path)) + Text + FShadow + '/>');
end;

procedure TSvgSlideCanvas.DrawPicture(Picture: TSlidePicture; const Source: TSlideRect; X, Y, W,
  H: Double; Opacity: Double);
var
  Kind, Id, Key, Text: string;
  Wide, High_: Double;
begin
  Wide := 1 - Source.Left - Source.Right;
  High_ := 1 - Source.Top - Source.Bottom;
  if (Wide <= 0) or (High_ <= 0) or (Picture.Width = 0) then Exit;
  case GraphicExtension(Picture.Data) of
    'jpg', 'jpeg': Kind := 'jpeg';
    'bmp': Kind := 'bmp';
    'gif': Kind := 'gif';
  else
    Kind := 'png';
  end;
  { Every picture is in the file once. }
  Key := IntToHex(PtrUInt(Picture), 16);
  Id := FPictures.Values[Key];
  if Id = '' then
  begin
    Id := NewId('p');
    FPictures.Values[Key] := Id;
    FDefs.Add('<image' + Attribute('id', Id) + Attribute('width', '1') +
      Attribute('height', '1') + Attribute('preserveAspectRatio', 'none') +
      Attribute('href', 'data:image/' + Kind + ';base64,' + Base64Of(Picture.Data)) + '/>');
  end;
  Text := '';
  if Opacity < 1 then
    Text := Attribute('opacity', Num(Opacity));
  FLines.Add('<svg' + Attribute('x', Num(X)) + Attribute('y', Num(Y)) +
    Attribute('width', Num(W)) + Attribute('height', Num(H)) +
    Attribute('viewBox', FloatToStr(Source.Left) + ' ' + FloatToStr(Source.Top) + ' ' +
    FloatToStr(Wide) + ' ' + FloatToStr(High_)) +
    Attribute('preserveAspectRatio', 'none') + Text + FShadow + '><use' +
    Attribute('href', '#' + Id) + '/></svg>');
end;

procedure TSvgSlideCanvas.DrawColors(const Colors: array of TSlideColor; Columns: Integer; X, Y,
  W, H: Double);
begin
  if Length(Colors) = 0 then Exit;
  FLines.Add('<image' + Attribute('x', Num(X)) + Attribute('y', Num(Y)) +
    Attribute('width', Num(W)) + Attribute('height', Num(H)) +
    Attribute('preserveAspectRatio', 'none') + Attribute('href', 'data:image/png;base64,' +
    Base64Of(PngOf(Colors, Columns))) + '/>');
end;

procedure TSvgSlideCanvas.DrawLetters(const Letters: TSlideLetters);
var
  Text, Lines: string;
begin
  if (Letters.Text = '') or (Letters.Color = NoColor) then Exit;
  Text := Attribute('x', Num(Letters.X)) + Attribute('y', Num(Letters.Baseline)) +
    Attribute('font-family', EscapeText(Letters.Style.Font)) +
    Attribute('font-size', Num(Letters.Style.Size)) + Attribute('fill', HexOf(Letters.Color)) +
    Attribute('xml:space', 'preserve');
  if Letters.Color shr 24 < 255 then
    Text := Text + Attribute('fill-opacity', Num(OpacityOf(Letters.Color)));
  if Letters.Style.Bold then
    Text := Text + Attribute('font-weight', '700');
  if Letters.Style.Italic then
    Text := Text + Attribute('font-style', 'italic');
  if Letters.Spacing <> 0 then
    Text := Text + Attribute('letter-spacing', Num(Letters.Spacing));
  Lines := '';
  if Letters.Underline then
    Lines := 'underline';
  if Letters.Strike then
    Lines := Trim(Lines + ' line-through');
  if Lines <> '' then
    Text := Text + Attribute('text-decoration', Lines);
  if (Letters.Width - Letters.Spacing > 0) and (Length(Letters.Text) > 1) and
    (Trim(Letters.Text) <> '') then
    Text := Text + Attribute('textLength', Num(Letters.Width - Letters.Spacing)) +
      Attribute('lengthAdjust', 'spacingAndGlyphs');
  if (Letters.OutlineColor <> NoColor) and (Letters.OutlineWidth > 0) then
    Text := Text + Attribute('stroke', HexOf(Letters.OutlineColor)) +
      Attribute('stroke-width', Num(Letters.OutlineWidth)) + Attribute('paint-order', 'stroke') +
      Attribute('stroke-linejoin', 'round');
  FLines.Add('<text' + Text + FShadow + '>' + EscapeText(Letters.Text) + '</text>');
end;

procedure TSvgSlideCanvas.BeginLayer(Opacity: Double);
begin
  SetLength(FLayer, Length(FLayer) + 1);
  FLayer[High(FLayer)] := FLines.Count;
  FLines.Add(Attribute('opacity', Num(Opacity)));
end;

procedure TSvgSlideCanvas.EndLayer(X, W, Y1, Y2: Double);
var
  Fade, Mask: string;
  Line: Integer;
begin
  Line := FLayer[High(FLayer)];
  SetLength(FLayer, High(FLayer));
  if Y1 <> Y2 then
  begin
    Fade := NewId('f');
    Mask := NewId('m');
    FDefs.Add('<linearGradient' + Attribute('id', Fade) +
      Attribute('gradientUnits', 'userSpaceOnUse') + Attribute('x1', '0') +
      Attribute('x2', '0') + Attribute('y1', Num(Y1)) + Attribute('y2', Num(Y2)) +
      '><stop offset="0" stop-color="#fff"/><stop offset="1" stop-color="#000"/>' +
      '</linearGradient>');
    FDefs.Add('<mask' + Attribute('id', Mask) + Attribute('maskUnits', 'userSpaceOnUse') +
      Attribute('x', Num(X)) + Attribute('width', Num(W)) +
      Attribute('y', Num(Min(Y1, Y2))) + Attribute('height', Num(Abs(Y2 - Y1))) + '><rect' +
      Attribute('x', Num(X)) + Attribute('width', Num(W)) +
      Attribute('y', Num(Min(Y1, Y2))) + Attribute('height', Num(Abs(Y2 - Y1))) +
      Attribute('fill', 'url(#' + Fade + ')') + '/></mask>');
    FLines[Line] := FLines[Line] + Attribute('mask', 'url(#' + Mask + ')');
  end;
  FLines[Line] := '<g' + FLines[Line] + '>';
  FLines.Add('</g>');
end;

function TSvgSlideCanvas.Content: string;
begin
  Result := '<svg xmlns="http://www.w3.org/2000/svg"' + Attribute('width', Num(Width)) +
    Attribute('height', Num(Height)) + Attribute('viewBox', '0 0 ' + Num(Width) + ' ' +
    Num(Height)) + '>' + LineEnding + '<defs>' + LineEnding + FDefs.Text + '</defs>' +
    LineEnding + FLines.Text;
  { What was opened without Save }
  if FGroups[0] > 0 then
    Result := Result + StringReplace(StringOfChar('/', FGroups[0]), '/', '</g>', [rfReplaceAll]);
  Result := Result + '</svg>' + LineEnding;
end;

{ TPlainSlideCanvas }

constructor TPlainSlideCanvas.Create(ACanvas: TVectorCanvas);
begin
  inherited Create;
  FCanvas := ACanvas;
  FPath := TVectorPath.Create;
  FOpacity := 1;
end;

destructor TPlainSlideCanvas.Destroy;
begin
  FPath.Free;
  inherited;
end;

function TPlainSlideCanvas.Plain(Color: TSlideColor): TColor;
var
  Part: Double;

  function Mixed(Shift: Integer): Integer;
  begin
    Result := Round(((Color shr Shift) and $FF) * Part + 255 * (1 - Part));
  end;

begin
  if Color = NoColor then Exit(Vcl.Graphics.clNone);
  Part := OpacityOf(Color) * FOpacity;
  Result := TColor(Mixed(16) or (Mixed(8) shl 8) or (Mixed(0) shl 16));
end;

function TPlainSlideCanvas.PlainInk(const Ink: TSlideInk): TColor;
begin
  case Ink.Kind of
    inkSolid: Result := Plain(Ink.Color);
    inkLinear, inkRadial: Result := Plain(MeanColor(Ink.Stops));
  else
    Result := Vcl.Graphics.clNone;
  end;
end;

{ How much larger everything gets }
function TPlainSlideCanvas.Factor: Double;
begin
  Result := Sqrt(Abs(FMatrix.A * FMatrix.D - FMatrix.B * FMatrix.C));
end;

procedure TPlainSlideCanvas.SetPath(const Path: TSlidePath);
var
  I, P: Integer;
  X, Y, X1, Y1, X2, Y2: Double;

  procedure Next(out AX, AY: Double);
  begin
    AX := Path.Points[P];
    AY := Path.Points[P + 1];
    Inc(P, 2);
    FMatrix.Apply(AX, AY);
  end;

begin
  FPath.Clear;
  P := 0;
  for I := 0 to High(Path.Verbs) do
    case Path.Verbs[I] of
      pvMove:
        begin
          Next(X, Y);
          FPath.MoveTo(X, Y);
        end;
      pvLine:
        begin
          Next(X, Y);
          FPath.LineTo(X, Y);
        end;
      pvCurve:
        begin
          Next(X1, Y1);
          Next(X2, Y2);
          Next(X, Y);
          FPath.CurveTo(X1, Y1, X2, Y2, X, Y);
        end;
      pvClose: FPath.Close;
    end;
end;

procedure TPlainSlideCanvas.Clip(const Path: TSlidePath);
begin
end;

procedure TPlainSlideCanvas.SetShadow(Color: TSlideColor; DX, DY, Blur: Double);
begin
end;

procedure TPlainSlideCanvas.FillPath(const Path: TSlidePath; const Ink: TSlideInk;
  EvenOdd: Boolean);
begin
  if (Ink.Kind = inkNone) or Path.IsEmpty or EvenOdd then Exit;
  SetPath(Path);
  FCanvas.FillColor := PlainInk(Ink);
  FCanvas.StrokeColor := Vcl.Graphics.clNone;
  FCanvas.StrokeWidth := 0;
  FCanvas.DrawPath(FPath);
end;

procedure TPlainSlideCanvas.StrokePath(const Path: TSlidePath; const Pen: TSlidePen);
var
  Dash: TDoubles;
  I: Integer;
begin
  if (Pen.Color = NoColor) or (Pen.Width <= 0) or Path.IsEmpty then Exit;
  SetPath(Path);
  Dash := Copy(Pen.Dash);
  for I := 0 to High(Dash) do
    Dash[I] := Dash[I] * Factor;
  FCanvas.FillColor := Vcl.Graphics.clNone;
  FCanvas.StrokeColor := Plain(Pen.Color);
  FCanvas.StrokeWidth := Pen.Width * Factor;
  FCanvas.SetDash(Dash);
  FCanvas.DrawPath(FPath);
  FCanvas.SetDash([]);
end;

procedure TPlainSlideCanvas.DrawPicture(Picture: TSlidePicture; const Source: TSlideRect; X, Y, W,
  H: Double; Opacity: Double);
var
  Right, Bottom: Double;
begin
  Right := X + W;
  Bottom := Y + H;
  FMatrix.Apply(X, Y);
  FMatrix.Apply(Right, Bottom);
  if Picture.Graphic <> nil then
    FCanvas.DrawGraphic(Min(X, Right), Min(Y, Bottom), Abs(Right - X), Abs(Bottom - Y),
      Picture.Graphic.Graphic);
end;

procedure TPlainSlideCanvas.DrawColors(const Colors: array of TSlideColor; Columns: Integer; X, Y,
  W, H: Double);
var
  Path: TSlidePath;
begin
  if Length(Colors) = 0 then Exit;
  Path.Clear;
  Path.Rect(X, Y, W, H);
  FillPath(Path, SolidInk(Colors[0]));
end;

procedure TPlainSlideCanvas.DrawLetters(const Letters: TSlideLetters);
var
  X, Y: Double;
begin
  if (Letters.Text = '') or (Letters.Color = NoColor) then Exit;
  X := Letters.X;
  Y := Letters.Baseline;
  FMatrix.Apply(X, Y);
  FCanvas.Font.Name := Letters.Style.Font;
  FCanvas.Font.Style := [];
  if Letters.Style.Bold then
    FCanvas.Font.Style := FCanvas.Font.Style + [fsBold];
  if Letters.Style.Italic then
    FCanvas.Font.Style := FCanvas.Font.Style + [fsItalic];
  if Letters.Underline then
    FCanvas.Font.Style := FCanvas.Font.Style + [fsUnderline];
  if Letters.Strike then
    FCanvas.Font.Style := FCanvas.Font.Style + [fsStrikeOut];
  FCanvas.Font.Color := Plain(Letters.Color);
  FCanvas.FontSize := Letters.Style.Size * Factor;
  FCanvas.DrawText(X, Y, Letters.Text);
end;

procedure TPlainSlideCanvas.BeginLayer(Opacity: Double);
begin
  SetLength(FOpacities, Length(FOpacities) + 1);
  FOpacities[High(FOpacities)] := FOpacity;
  FOpacity := FOpacity * Opacity;
end;

procedure TPlainSlideCanvas.EndLayer(X, W, Y1, Y2: Double);
begin
  FOpacity := FOpacities[High(FOpacities)];
  SetLength(FOpacities, High(FOpacities));
end;

end.
