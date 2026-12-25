{ Paints pages of PDF files into pictures: colors, patterns, shadings, pictures, letters, groups
  and what is seen through. }
unit Office.Pdf.Paint;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Office.Pdf.Objects, Office.Pdf.Raster, Office.Pdf.Colors, Office.Pdf.Fonts,
  Office.Pdf.Images, Office.Pdf.Content;

type
  TPdfPainter = class(TPdfRunner)
  private
    FTextClip: TPdfPath;
    FHasTextClip: Boolean;
    FNested: Integer;
    { Surfaces without anything on them, to be used again }
    FFree: array of TPdfSurface;
    procedure PaintPath(const APath: TPdfPath; const M: TPdfMatrix; EvenOdd: Boolean);
    procedure StrokeWith(const APath: TPdfPath; const M: TPdfMatrix);
    procedure WithPattern(const Clip: TPdfClip; Pattern: TPdfObj; const Color: TPdfColor;
      Alpha: Double);
    procedure Tile(const Clip: TPdfClip; Pattern: TPdfObj; const Color: TPdfColor;
      Alpha: Double);
    procedure Shade(const Clip: TPdfClip; Shading: TPdfObj; const M: TPdfMatrix; Alpha: Double;
      HasBack: Boolean);
    function NewLayer: TPdfSurface;
    { Only the area was drawn on. }
    procedure FreeLayer(Layer: TPdfSurface; const Area: TPdfClip);
    procedure DrawGroup(Form: TPdfObj);
  protected
    procedure FillPath(EvenOdd: Boolean); override;
    procedure StrokePath; override;
    procedure ClipPath(EvenOdd: Boolean); override;
    procedure DrawShading(Shading: TPdfObj); override;
    procedure DrawPicture(Stream: TPdfObj; IsInline: Boolean); override;
    procedure DrawGlyph(Glyph: TPdfGlyph; const M: TPdfMatrix); override;
    procedure BeginText; override;
    procedure EndText; override;
    procedure DrawForm(Form: TPdfObj); override;
    procedure SetSoftMask(Mask: TPdfObj); override;
  public
    Surface: TPdfSurface;
    constructor Create(AStore: TPdfStore; ASurface: TPdfSurface);
    destructor Destroy; override;
    { Draws what an annotation looks like. M leads from the page to the surface. }
    procedure DrawNote(Note: TPdfObj; const M: TPdfMatrix);
  end;

{ The space of a page to points with the first one in the upper left corner: Zoom points for 1/72
  inch. Width and Height are those of the picture. }
function PageMatrix(Page: TPdfObj; Zoom: Double; out Width, Height: Double): TPdfMatrix;
{ The part of a page that is shown }
procedure PageBox(Page: TPdfObj; out X1, Y1, X2, Y2: Double);
function PageRotation(Page: TPdfObj): Integer;
{ Paints a page with its annotations on white. Skipped annotations are those with a number in
  Except_. }
procedure PaintPage(Store: TPdfStore; Page: TPdfObj; Surface: TPdfSurface; const M: TPdfMatrix;
  WithNotes: Boolean = True; Except_: TPdfObj = nil);
{ The look of an annotation, or an object that is no stream }
function NoteLook(Note: TPdfObj): TPdfObj;

implementation

uses
  Math;

{$R-}{$Q-}

procedure PageBox(Page: TPdfObj; out X1, Y1, X2, Y2: Double);
var
  Box, Crop: TPdfObj;
  A1, B1, A2, B2: Double;

  procedure Read(Box: TPdfObj; out L, B, R, T: Double);
  begin
    L := Min(Box[0].Num, Box[2].Num);
    R := Max(Box[0].Num, Box[2].Num);
    B := Min(Box[1].Num, Box[3].Num);
    T := Max(Box[1].Num, Box[3].Num);
  end;

begin
  X1 := 0;
  Y1 := 0;
  X2 := 612;
  Y2 := 792;
  Box := PageValue(Page, 'MediaBox');
  if Box.Count = 4 then
  begin
    Read(Box, A1, B1, A2, B2);
    if (A2 - A1 > 0) and (B2 - B1 > 0) then
    begin
      X1 := A1;
      Y1 := B1;
      X2 := A2;
      Y2 := B2;
    end;
  end;
  Crop := PageValue(Page, 'CropBox');
  if Crop.Count = 4 then
  begin
    Read(Crop, A1, B1, A2, B2);
    A1 := Max(A1, X1);
    B1 := Max(B1, Y1);
    A2 := Min(A2, X2);
    B2 := Min(B2, Y2);
    if (A2 - A1 > 0) and (B2 - B1 > 0) then
    begin
      X1 := A1;
      Y1 := B1;
      X2 := A2;
      Y2 := B2;
    end;
  end;
end;

function PageRotation(Page: TPdfObj): Integer;
begin
  Result := PageValue(Page, 'Rotate').AsInt div 90 mod 4;
  if Result < 0 then
    Inc(Result, 4);
  Result := Result * 90;
end;

function PageMatrix(Page: TPdfObj; Zoom: Double; out Width, Height: Double): TPdfMatrix;
var
  X1, Y1, X2, Y2, W, H: Double;
begin
  PageBox(Page, X1, Y1, X2, Y2);
  W := (X2 - X1) * Zoom;
  H := (Y2 - Y1) * Zoom;
  Width := W;
  Height := H;
  case PageRotation(Page) of
    90:
      begin
        Result := Matrix(0, Zoom, Zoom, 0, -Y1 * Zoom, -X1 * Zoom);
        Width := H;
        Height := W;
      end;
    180: Result := Matrix(-Zoom, 0, 0, Zoom, X2 * Zoom, -Y1 * Zoom);
    270:
      begin
        Result := Matrix(0, -Zoom, -Zoom, 0, Y2 * Zoom, X2 * Zoom);
        Width := H;
        Height := W;
      end;
  else
    Result := Matrix(Zoom, 0, 0, -Zoom, -X1 * Zoom, Y2 * Zoom);
  end;
end;

{ TPdfPainter }

constructor TPdfPainter.Create(AStore: TPdfStore; ASurface: TPdfSurface);
begin
  inherited Create(AStore);
  Surface := ASurface;
  State.Clip := Surface.FullClip;
end;

destructor TPdfPainter.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(FFree) do
    FFree[I].Free;
  inherited;
end;

function TPdfPainter.NewLayer: TPdfSurface;
var
  I: Integer;
begin
  for I := High(FFree) downto 0 do
    if (FFree[I].Width = Surface.Width) and (FFree[I].Height = Surface.Height) then
    begin
      Result := FFree[I];
      FFree[I] := FFree[High(FFree)];
      SetLength(FFree, Length(FFree) - 1);
      Exit;
    end;
  Result := TPdfSurface.Create(Surface.Width, Surface.Height);
end;

procedure TPdfPainter.FreeLayer(Layer: TPdfSurface; const Area: TPdfClip);
var
  Y: Integer;
begin
  if Layer = nil then Exit;
  if not Area.IsEmpty then
    for Y := Area.Y1 to Area.Y2 - 1 do
      FillDWord(Layer.Pixels[Y * Layer.Width + Area.X1], Area.X2 - Area.X1, 0);
  SetLength(FFree, Length(FFree) + 1);
  FFree[High(FFree)] := Layer;
end;

function Alpha255(Alpha: Double): Integer;
begin
  Result := Round(EnsureRange(Alpha, 0, 1) * 255);
end;

{ What was drawn as the part that may be painted }
function CoverOf(Layer: TPdfSurface; const Area: TPdfClip): TPdfClip;
var
  X, Y, W: Integer;
begin
  Result := Area;
  Result.Cover := nil;
  W := Area.X2 - Area.X1;
  SetLength(Result.Cover, W * (Area.Y2 - Area.Y1));
  for Y := 0 to Area.Y2 - Area.Y1 - 1 do
    for X := 0 to W - 1 do
      Result.Cover[Y * W + X] := Layer.Pixels[(Y + Area.Y1) * Layer.Width + X + Area.X1] shr 24;
end;

procedure TPdfPainter.PaintPath(const APath: TPdfPath; const M: TPdfMatrix; EvenOdd: Boolean);
var
  X1, Y1, X2, Y2, BX1, BY1, BX2, BY2: Double;
  Whole: TPdfPath;
  Area: TPdfClip;

  { Straight rectangles fill whole points, and never less than one, so that thin lines of tables
    look the same everywhere. }
  procedure Snap(var Low, High_: Double);
  var
    First, Last, Size: Integer;
  begin
    Low := EnsureRange(Low, -1E6, 1E6);
    High_ := EnsureRange(High_, -1E6, 1E6);
    First := Floor(Low);
    Last := Ceil(High_);
    Size := Ceil(High_ - Low - 0.00001);
    if Size < 1 then
    begin
      Size := 1;
      if First = Last then
        Inc(Last);
    end;
    if Last - First >= Size + 1 then
      if Low - First > Last - High_ then
        Inc(First)
      else
        Dec(Last);
    Low := First;
    High_ := Last;
  end;

begin
  if State.Fill.Space.Kind = skPattern then
  begin
    if State.Fill.Pattern = nil then Exit;
    Area := Surface.ClipWith(State.Clip, APath, M, EvenOdd);
    WithPattern(Area, State.Fill.Pattern, State.Fill, State.FillAlpha);
    Exit;
  end;
  if State.Fill.Color shr 24 = 0 then Exit;
  if APath.IsRect(X1, Y1, X2, Y2) and ((M.B = 0) and (M.C = 0) or (M.A = 0) and (M.D = 0)) then
  begin
    APath.Bounds(M, BX1, BY1, BX2, BY2);
    Snap(BX1, BX2);
    Snap(BY1, BY2);
    Whole := Default(TPdfPath);
    Whole.Rect(BX1, BY1, BX2 - BX1, BY2 - BY1);
    Surface.Fill(Whole, UnitMatrix, False, State.Clip, State.Mask, State.Fill.Color, nil,
      Alpha255(State.FillAlpha), State.Blend);
    Exit;
  end;
  Surface.Fill(APath, M, EvenOdd, State.Clip, State.Mask, State.Fill.Color, nil,
    Alpha255(State.FillAlpha), State.Blend);
end;

procedure TPdfPainter.StrokeWith(const APath: TPdfPath; const M: TPdfMatrix);
var
  Area: TPdfClip;
  Layer: TPdfSurface;
begin
  if State.Stroke.Space.Kind = skPattern then
  begin
    if State.Stroke.Pattern = nil then Exit;
    { The line itself becomes what is painted within. }
    if State.Clip.IsEmpty then Exit;
    Layer := NewLayer;
    try
      Layer.Stroke(APath, State.Pen, M, State.Clip, nil, $FF000000, nil, 255, bmNormal);
      Area := CoverOf(Layer, State.Clip);
    finally
      FreeLayer(Layer, State.Clip);
    end;
    WithPattern(Area, State.Stroke.Pattern, State.Stroke, State.StrokeAlpha);
    Exit;
  end;
  if State.Stroke.Color shr 24 = 0 then Exit;
  Surface.Stroke(APath, State.Pen, M, State.Clip, State.Mask, State.Stroke.Color, nil,
    Alpha255(State.StrokeAlpha), State.Blend);
end;

procedure TPdfPainter.FillPath(EvenOdd: Boolean);
begin
  if State.Clip.IsEmpty or Path.IsEmpty then Exit;
  PaintPath(Path, State.Matrix, EvenOdd);
end;

procedure TPdfPainter.StrokePath;
begin
  if State.Clip.IsEmpty or Path.IsEmpty then Exit;
  StrokeWith(Path, State.Matrix);
end;

procedure TPdfPainter.ClipPath(EvenOdd: Boolean);
begin
  State.Clip := Surface.ClipWith(State.Clip, Path, State.Matrix, EvenOdd);
end;

procedure TPdfPainter.BeginText;
begin
  FTextClip.Clear;
  FHasTextClip := False;
end;

procedure TPdfPainter.EndText;
begin
  if FHasTextClip then
    State.Clip := Surface.ClipWith(State.Clip, FTextClip, UnitMatrix, False);
  FTextClip.Clear;
  FHasTextClip := False;
end;

procedure TPdfPainter.DrawGlyph(Glyph: TPdfGlyph; const M: TPdfMatrix);
var
  Mode: Integer;
  X1, Y1, X2, Y2: Double;
  Pen: TPdfPen;
  Back: TPdfMatrix;
  Whole: TPdfPath;
begin
  Mode := State.TextMode;
  if Mode >= 4 then
  begin
    FHasTextClip := True;
    FTextClip.Append(Glyph.Path, M);
    Mode := Mode - 4;
  end;
  if (Mode = 3) or State.Clip.IsEmpty then Exit;
  if Glyph.Proc <> nil then
  begin
    RunGlyph(Glyph, M);
    Exit;
  end;
  if Glyph.Path.IsEmpty then Exit;
  Glyph.Path.Bounds(M, X1, Y1, X2, Y2);
  if (X2 < State.Clip.X1) or (X1 > State.Clip.X2) or (Y2 < State.Clip.Y1) or
    (Y1 > State.Clip.Y2) then Exit;
  if Mode in [0, 2] then
    if State.Fill.Space.Kind = skPattern then
      PaintPath(Glyph.Path, M, False)
    else if State.Fill.Color shr 24 <> 0 then
      Surface.Fill(Glyph.Path, M, False, State.Clip, State.Mask, State.Fill.Color, nil,
        Alpha255(State.FillAlpha), State.Blend);
  if Mode in [1, 2] then
  begin
    { The line is as wide as the page says, whatever the size of the letters is. }
    Whole := Default(TPdfPath);
    if Abs(State.Matrix.Det) < 1E-12 then Exit;
    Back := State.Matrix.Inverse;
    Whole.Append(Glyph.Path, M.Times(Back));
    Pen := State.Pen;
    StrokeWith(Whole, State.Matrix);
    State.Pen := Pen;
  end;
end;

{ Pictures }

procedure TPdfPainter.DrawPicture(Stream: TPdfObj; IsInline: Boolean);
var
  Picture: TPdfPicture;
  Paint: TPicturePaint;
  Color: TRgba;
  Reduce, W, H: Integer;
  SizeX, SizeY: Double;
  Box: TPdfPath;
  Layer: TPdfSurface;
  Area: TPdfClip;
  Kept: TPdfSurface;
  Old: TPdfState;
begin
  if State.Clip.IsEmpty then Exit;
  W := Stream.Get('Width', 'W').AsInt;
  H := Stream.Get('Height', 'H').AsInt;
  SizeX := Max(1, Sqrt(Sqr(State.Matrix.A) + Sqr(State.Matrix.B)));
  SizeY := Max(1, Sqrt(Sqr(State.Matrix.C) + Sqr(State.Matrix.D)));
  { Large photographs that are shown small need not be read as a whole. }
  Reduce := 1;
  while (Reduce < 8) and (W / SizeX >= Reduce * 4) and (H / SizeY >= Reduce * 4) do
    Reduce := Reduce * 2;
  if IsInline then
  try
    Picture := LoadPicture(Stream, Resources, Reduce);
  except
    on E: Exception do
      Picture := nil;
  end
  else
    Picture := Store.Picture(Stream, Resources, Reduce);
  if (Picture = nil) or (Picture.Width = 0) or (Picture.Height = 0) then Exit;
  Color := $FF000000;
  if State.Fill.Space.Kind <> skPattern then
    Color := State.Fill.Color;
  Paint := TPicturePaint.Create(Picture, State.Matrix, State.Clip, Color);
  try
    Box := Paint.Place;
    if Box.IsEmpty then Exit;
    if Picture.IsStencil and (State.Fill.Space.Kind = skPattern) then
    begin
      if State.Fill.Pattern = nil then Exit;
      Layer := NewLayer;
      try
        Layer.Fill(Box, UnitMatrix, False, State.Clip, nil, 0, Paint, 255, bmNormal);
        Area := CoverOf(Layer, State.Clip);
      finally
        FreeLayer(Layer, State.Clip);
      end;
      Old := State;
      Kept := Surface;
      WithPattern(Area, State.Fill.Pattern, State.Fill, State.FillAlpha);
      Surface := Kept;
      State := Old;
      Exit;
    end;
    Surface.Fill(Box, UnitMatrix, False, State.Clip, State.Mask, 0, Paint,
      Alpha255(State.FillAlpha), State.Blend);
  finally
    Paint.Free;
    if IsInline then
      Picture.Free;
  end;
end;

{ Groups }

function UsesBlend(Resources: TPdfObj; Depth: Integer): Boolean;
var
  I: Integer;
  List: TPdfObj;
begin
  Result := False;
  if Depth > 3 then Exit;
  List := Resources.Get('ExtGState');
  for I := 0 to List.Count - 1 do
    if List.Get(List.Keys[I]).Has('BM') and
      (BlendOf(List.Get(List.Keys[I]).Get('BM')) <> bmNormal) then Exit(True);
  List := Resources.Get('XObject');
  for I := 0 to Min(List.Count, 50) - 1 do
    if List.Get(List.Keys[I]).Get('Subtype').IsName('Form') then
      if UsesBlend(List.Get(List.Keys[I]).Get('Resources'), Depth + 1) then Exit(True);
end;

procedure TPdfPainter.DrawForm(Form: TPdfObj);
var
  Group: TPdfObj;
  NeedsLayer: Boolean;
begin
  if State.Clip.IsEmpty then Exit;
  Group := Form.Get('Group');
  NeedsLayer := (State.Blend <> bmNormal) or (State.Mask <> nil);
  if Group.Get('S').IsName('Transparency') then
  begin
    if State.FillAlpha < 1 then
      NeedsLayer := True;
    if not NeedsLayer and (Group.Get('I').AsBool or Group.Get('K').AsBool) then
      NeedsLayer := UsesBlend(Form.Get('Resources'), 0);
  end
  else
    NeedsLayer := False;
  if NeedsLayer and (FNested < 16) then
    DrawGroup(Form)
  else
    RunForm(Form);
end;

procedure TPdfPainter.DrawGroup(Form: TPdfObj);
var
  Kept, Layer: TPdfSurface;
  Old: TPdfState;
begin
  Kept := Surface;
  Old := State;
  Layer := NewLayer;
  Inc(FNested);
  try
    Surface := Layer;
    State.Mask := nil;
    State.FillAlpha := 1;
    State.StrokeAlpha := 1;
    State.Blend := bmNormal;
    { The clip cuts the group as a whole. }
    State.Clip.Cover := nil;
    RunForm(Form);
    State := Old;
    Surface := Kept;
    Surface.DrawSurface(Layer, State.Clip, State.Mask, Alpha255(State.FillAlpha), State.Blend);
  finally
    Dec(FNested);
    State := Old;
    Surface := Kept;
    FreeLayer(Layer, State.Clip);
  end;
end;

procedure TPdfPainter.SetSoftMask(Mask: TPdfObj);
var
  Form, Back: TPdfObj;
  Kept, Layer: TPdfSurface;
  Old: TPdfState;
  IsLight, IsOpen: Boolean;
  Space: TPdfColorSpace;
  Inks: TInks;
  I, V, X, Y: Integer;
  C: TRgba;
  Transfer: TPdfFunction;
  Table: array[0..255] of Byte;
  Output: TInks;
  Bytes: TBytes;
begin
  if not Mask.IsDict then
  begin
    State.Mask := nil;
    Exit;
  end;
  Form := Mask.Get('G');
  if (Form.Kind <> pkStream) or (FNested > 8) or State.Clip.IsEmpty then Exit;
  IsLight := Mask.Get('S').Str = 'Luminosity';
  Kept := Surface;
  Old := State;
  Layer := NewLayer;
  Transfer := nil;
  Inc(FNested);
  try
    if IsLight then
    begin
      { What the group does not cover has the color behind it, which is black mostly. }
      C := $FF000000;
      Back := Mask.Get('BC');
      if (Back.Count > 0) and not Form.Get('Group').Get('CS').IsNull then
      begin
        Space := Store.Space(Form.Get('Group').Get('CS'), Form.Get('Resources'));
        FillChar(Inks, SizeOf(Inks), 0);
        for I := 0 to Min(Back.Count, MaxInks) - 1 do
          Inks[I] := Back[I].Num;
        C := Space.Color(Inks) or $FF000000;
      end;
      for I := Old.Clip.Y1 to Old.Clip.Y2 - 1 do
        FillDWord(Layer.Pixels[I * Layer.Width + Old.Clip.X1], Old.Clip.X2 - Old.Clip.X1, C);
    end;
    Surface := Layer;
    State.Mask := nil;
    State.FillAlpha := 1;
    State.StrokeAlpha := 1;
    State.Blend := bmNormal;
    { Nothing is drawn outside of the clip while the mask is in use. }
    State.Clip.Cover := nil;
    RunForm(Form);
    for I := 0 to 255 do
      Table[I] := I;
    if not Mask.Get('TR').IsNull and (Mask.Get('TR').Kind <> pkName) then
    begin
      Transfer := TPdfFunction.OfObject(Mask.Get('TR'));
      if Transfer <> nil then
        for I := 0 to 255 do
        begin
          Inks[0] := I / 255;
          Transfer.Run(Inks, Output);
          Table[I] := Alpha255(Output[0]);
        end;
    end;
    SetLength(Bytes, Length(Layer.Pixels));
    IsOpen := True;
    for Y := Old.Clip.Y1 to Old.Clip.Y2 - 1 do
      for X := Old.Clip.X1 to Old.Clip.X2 - 1 do
      begin
        I := Y * Layer.Width + X;
        C := Layer.Pixels[I];
        if IsLight then
          V := (Integer(C and $FF) * 77 + Integer(C shr 8 and $FF) * 151 +
            Integer(C shr 16 and $FF) * 28 + 128) shr 8
        else
          V := C shr 24;
        Bytes[I] := Table[V];
        IsOpen := IsOpen and (Bytes[I] = 255);
      end;
    { One that hides nothing costs time only. }
    if IsOpen then
      Bytes := nil;
  finally
    Dec(FNested);
    State := Old;
    Surface := Kept;
    FreeLayer(Layer, Old.Clip);
    Transfer.Free;
  end;
  State.Mask := Bytes;
end;

{ Patterns }

type
  TTilePaint = class(TPdfPaint)
    Cell: TPdfSurface;
    Back: TPdfMatrix;
    procedure Row(X, Y, Count: Integer; Dest: PRgba); override;
  end;

procedure TTilePaint.Row(X, Y, Count: Integer; Dest: PRgba);
var
  I, SX, SY: Integer;
  PX, PY: Double;
begin
  for I := 0 to Count - 1 do
  begin
    { The space of Back has one cell for each whole number. }
    Back.Apply(X + I + 0.5, Y + 0.5, PX, PY);
    PX := PX - Floor(PX);
    PY := PY - Floor(PY);
    SX := Min(Trunc(PX * Cell.Width), Cell.Width - 1);
    SY := Min(Trunc(PY * Cell.Height), Cell.Height - 1);
    Dest^ := Cell.Pixels[SY * Cell.Width + SX];
    Inc(Dest);
  end;
end;

procedure TPdfPainter.WithPattern(const Clip: TPdfClip; Pattern: TPdfObj; const Color: TPdfColor;
  Alpha: Double);
var
  M: TPdfMatrix;
  List: TPdfObj;
  Old: TPdfState;
begin
  if Clip.IsEmpty then Exit;
  if Pattern.Get('PatternType').AsInt = 2 then
  begin
    M := UnitMatrix;
    List := Pattern.Get('Matrix');
    if List.Count = 6 then
      M := Matrix(List[0].Num, List[1].Num, List[2].Num, List[3].Num, List[4].Num, List[5].Num);
    Old := State;
    Shade(Clip, Pattern.Get('Shading'), M.Times(BaseMatrix), Alpha, True);
    State := Old;
  end
  else if Pattern.Kind = pkStream then
    Tile(Clip, Pattern, Color, Alpha);
end;

procedure TPdfPainter.Tile(const Clip: TPdfClip; Pattern: TPdfObj; const Color: TPdfColor;
  Alpha: Double);
var
  M, Back, Cell: TPdfMatrix;
  List, Res: TPdfObj;
  StepX, StepY, BX1, BY1, BX2, BY2, X1, Y1, X2, Y2, W, H: Double;
  I, J, FromI, TillI, FromJ, TillJ: Integer;
  Old: TPdfState;
  OldBase: TPdfMatrix;
  Kept, Layer: TPdfSurface;
  KeptPath, Box: TPdfPath;
  Paint: TTilePaint;
  Data: TBytes;

  { One cell at a place }
  procedure DrawCell(const Place: TPdfMatrix);
  begin
    State.Matrix := Place;
    BaseMatrix := Place;
    State.FillAlpha := 1;
    State.StrokeAlpha := 1;
    State.Blend := bmNormal;
    State.Mask := nil;
    State.Pen := Default(TPdfPen);
    State.Pen.Width := 1;
    State.Pen.Miter := 10;
    State.TextMode := 0;
    if Pattern.Get('PaintType').AsInt(1) = 2 then
    begin
      State.Fill := Color;
      State.Fill.Space := Store.Space(Pattern.Owner.NewName('DeviceRGB'), nil);
      State.Fill.Pattern := nil;
      State.Stroke := State.Fill;
    end
    else
    begin
      State.Fill.Space := Store.Space(Pattern.Owner.NewName('DeviceGray'), nil);
      State.Fill.Pattern := nil;
      State.Fill.Color := $FF000000;
      State.Stroke := State.Fill;
    end;
    Path.Clear;
    Path.Rect(BX1, BY1, BX2 - BX1, BY2 - BY1);
    ClipPath(False);
    Path.Clear;
    Run(Data, Res);
  end;

begin
  if FNested > 6 then Exit;
  M := UnitMatrix;
  List := Pattern.Get('Matrix');
  if List.Count = 6 then
    M := Matrix(List[0].Num, List[1].Num, List[2].Num, List[3].Num, List[4].Num, List[5].Num);
  M := M.Times(BaseMatrix);
  List := Pattern.Get('BBox');
  if (List.Count <> 4) or (Abs(M.Det) < 1E-12) then Exit;
  BX1 := Min(List[0].Num, List[2].Num);
  BX2 := Max(List[0].Num, List[2].Num);
  BY1 := Min(List[1].Num, List[3].Num);
  BY2 := Max(List[1].Num, List[3].Num);
  StepX := Abs(Pattern.Get('XStep').Num);
  StepY := Abs(Pattern.Get('YStep').Num);
  if StepX = 0 then
    StepX := BX2 - BX1;
  if StepY = 0 then
    StepY := BY2 - BY1;
  if (StepX <= 0) or (StepY <= 0) then Exit;
  Data := Pattern.Owner.Decode(Pattern);
  Res := Pattern.Get('Resources');
  { Which cells touch the part that is painted }
  Back := M.Inverse;
  Box := Default(TPdfPath);
  Box.Rect(Clip.X1, Clip.Y1, Clip.X2 - Clip.X1, Clip.Y2 - Clip.Y1);
  Box.Bounds(Back, X1, Y1, X2, Y2);
  FromI := Floor(EnsureRange((X1 - BX2) / StepX, -1E8, 1E8)) + 1;
  TillI := Ceil(EnsureRange((X2 - BX1) / StepX, -1E8, 1E8)) - 1;
  FromJ := Floor(EnsureRange((Y1 - BY2) / StepY, -1E8, 1E8)) + 1;
  TillJ := Ceil(EnsureRange((Y2 - BY1) / StepY, -1E8, 1E8)) - 1;
  if (TillI < FromI) or (TillJ < FromJ) then Exit;
  Old := State;
  OldBase := BaseMatrix;
  Kept := Surface;
  KeptPath := Path;
  Path := Default(TPdfPath);
  Inc(FNested);
  Layer := nil;
  try
    if Int64(TillI - FromI + 1) * (TillJ - FromJ + 1) <= 30 then
    begin
      Layer := NewLayer;
      Surface := Layer;
      for J := FromJ to TillJ do
        for I := FromI to TillI do
        begin
          State.Clip := Layer.FullClip;
          State.Clip.X1 := Clip.X1;
          State.Clip.X2 := Clip.X2;
          State.Clip.Y1 := Clip.Y1;
          State.Clip.Y2 := Clip.Y2;
          DrawCell(Matrix(1, 0, 0, 1, I * StepX, J * StepY).Times(M));
        end;
      Surface := Kept;
      Surface.DrawSurface(Layer, Clip, Old.Mask, Alpha255(Alpha), Old.Blend);
      Exit;
    end;
    { Many cells: one is drawn, and the others are taken from it. }
    W := EnsureRange(StepX * Sqrt(Sqr(M.A) + Sqr(M.B)), 1, 2000);
    H := EnsureRange(StepY * Sqrt(Sqr(M.C) + Sqr(M.D)), 1, 2000);
    Layer := TPdfSurface.Create(Max(1, Round(W)), Max(1, Round(H)));
    Surface := Layer;
    { With the first corner of the box as the start, and up as in the pattern }
    Cell := Matrix(Layer.Width / StepX, 0, 0, Layer.Height / StepY, -BX1 * Layer.Width / StepX,
      -BY1 * Layer.Height / StepY);
    for J := -1 to 0 do
      for I := -1 to 0 do
      begin
        { Boxes that are larger than the steps reach into the next cell. }
        if ((I < 0) and (BX2 - BX1 <= StepX * 1.001)) or
          ((J < 0) and (BY2 - BY1 <= StepY * 1.001)) then Continue;
        State.Clip := Layer.FullClip;
        DrawCell(Matrix(1, 0, 0, 1, I * StepX, J * StepY).Times(Cell));
      end;
    Surface := Kept;
    Paint := TTilePaint.Create;
    try
      Paint.Cell := Layer;
      Paint.Back := Back.Times(Matrix(1 / StepX, 0, 0, 1 / StepY, -BX1 / StepX, -BY1 / StepY));
      Surface.FillClip(Clip, Old.Mask, 0, Paint, Alpha255(Alpha), Old.Blend);
    finally
      Paint.Free;
    end;
  finally
    Dec(FNested);
    Surface := Kept;
    State := Old;
    BaseMatrix := OldBase;
    Path := KeptPath;
    Layer.Free;
  end;
end;

{ Shadings }

type
  TShadePaint = class(TPdfPaint)
    Kind: Integer;
    Back: TPdfMatrix;
    { Colors along the line, or for functions of two values the function itself }
    Colors: array[0..1023] of TRgba;
    X0, Y0, R0, X1, Y1, R1: Double;
    BeforeStart, BehindEnd: Boolean;
    Behind: TRgba;
    Func: TPdfFunction;
    Space: TPdfColorSpace;
    D: array[0..3] of Double;
    Inner: TPdfMatrix;
    procedure Row(X, Y, Count: Integer; Dest: PRgba); override;
  end;

procedure TShadePaint.Row(X, Y, Count: Integer; Dest: PRgba);
var
  I: Integer;
  PX, PY, T, DX, DY, L, A, B, C, S, Root, DR: Double;
  Has: Boolean;
  Input, Output: TInks;
begin
  DX := X1 - X0;
  DY := Y1 - Y0;
  L := DX * DX + DY * DY;
  DR := R1 - R0;
  for I := 0 to Count - 1 do
  begin
    Back.Apply(X + I + 0.5, Y + 0.5, PX, PY);
    Has := True;
    T := 0;
    case Kind of
      1:
        begin
          Inner.Apply(PX, PY, PX, PY);
          Has := (PX >= D[0]) and (PX <= D[1]) and (PY >= D[2]) and (PY <= D[3]);
          if Has then
          begin
            Input[0] := PX;
            Input[1] := PY;
            Func.Run(Input, Output);
            Dest^ := Space.Color(Output) or $FF000000;
            Inc(Dest);
            Continue;
          end;
        end;
      2:
        if L > 0 then
          T := ((PX - X0) * DX + (PY - Y0) * DY) / L;
      3:
        begin
          { The largest circle whose edge the point is on }
          A := L - DR * DR;
          B := (PX - X0) * DX + (PY - Y0) * DY + R0 * DR;
          C := Sqr(PX - X0) + Sqr(PY - Y0) - R0 * R0;
          Has := False;
          if Abs(A) < 1E-9 then
          begin
            if Abs(B) > 1E-12 then
            begin
              T := C / (2 * B);
              Has := (R0 + T * DR >= 0) and ((T >= 0) or BeforeStart) and
                ((T <= 1) or BehindEnd);
            end;
          end
          else
          begin
            Root := B * B - A * C;
            if Root >= 0 then
            begin
              Root := Sqrt(Root);
              S := Max((B + Root) / A, (B - Root) / A);
              if (R0 + S * DR >= 0) and ((S >= 0) or BeforeStart) and ((S <= 1) or BehindEnd) then
              begin
                T := S;
                Has := True;
              end
              else
              begin
                S := Min((B + Root) / A, (B - Root) / A);
                if (R0 + S * DR >= 0) and ((S >= 0) or BeforeStart) and
                  ((S <= 1) or BehindEnd) then
                begin
                  T := S;
                  Has := True;
                end;
              end;
            end;
          end;
        end;
    end;
    if Has and (Kind > 1) and ((T < 0) and not BeforeStart or (T > 1) and not BehindEnd) then
      Has := False;
    if Has and (Kind > 1) then
      Dest^ := Colors[EnsureRange(Round(EnsureRange(T, 0, 1) * 1023), 0, 1023)]
    else
      Dest^ := Behind;
    Inc(Dest);
  end;
end;

type
  TMeshPoint = record
    X, Y: Double;
    Inks: array[0..7] of Double;
  end;

  TBitReader = record
    Data: TBytes;
    Pos: Int64;
    function Read(Bits: Integer): LongWord;
    function AtEnd: Boolean;
    procedure Align;
  end;

function TBitReader.Read(Bits: Integer): LongWord;
var
  I: Integer;
begin
  Result := 0;
  if Pos and 7 = 0 then
    while Bits >= 8 do
    begin
      Result := Result shl 8;
      if Pos shr 3 < Length(Data) then
        Result := Result or Data[Pos shr 3];
      Inc(Pos, 8);
      Dec(Bits, 8);
    end;
  for I := 1 to Bits do
  begin
    Result := Result shl 1;
    if Pos shr 3 < Length(Data) then
      Result := Result or (Data[Pos shr 3] shr (7 - Pos and 7)) and 1;
    Inc(Pos);
  end;
end;

function TBitReader.AtEnd: Boolean;
begin
  Result := Pos shr 3 >= Length(Data);
end;

procedure TBitReader.Align;
begin
  Pos := (Pos + 7) and not Int64(7);
end;

procedure TPdfPainter.Shade(const Clip: TPdfClip; Shading: TPdfObj; const M: TPdfMatrix;
  Alpha: Double; HasBack: Boolean);
var
  Paint: TShadePaint;
  Space: TPdfColorSpace;
  Func: TPdfFunction;
  Coords, Domain: TPdfNumbers;
  Kind, I, InkCount: Integer;
  Input, Output: TInks;
  Area: TPdfClip;
  Box: TPdfPath;
  List: TPdfObj;
  Layer: TPdfSurface;
  T0, T1: Double;

  function ColorOf(const P: TMeshPoint): TRgba;
  var
    N: Integer;
    A, B: TInks;
  begin
    FillChar(A, SizeOf(A), 0);
    for N := 0 to Min(InkCount, 8) - 1 do
      A[N] := P.Inks[N];
    if Func <> nil then
    begin
      Func.Run(A, B);
      Result := Space.Color(B) or $FF000000;
    end
    else
      Result := Space.Color(A) or $FF000000;
  end;

  { Colors that change evenly between three points }
  procedure Triangle(const A, B, C: TMeshPoint);
  var
    X, Y, FromX, TillX, FromY, TillY, N: Integer;
    D, WA, WB, WC, Low, High_, CX, CY: Double;
    P: TMeshPoint;

    procedure Cross(const P, Q: TMeshPoint);
    var
      V: Double;
    begin
      if (P.Y <= CY) = (Q.Y <= CY) then Exit;
      V := P.X + (CY - P.Y) * (Q.X - P.X) / (Q.Y - P.Y);
      Low := Min(Low, V);
      High_ := Max(High_, V);
    end;

  begin
    D := (B.Y - C.Y) * (A.X - C.X) + (C.X - B.X) * (A.Y - C.Y);
    if (Abs(D) < 1E-9) or IsNan(D) then Exit;
    FromY := Max(Clip.Y1, Floor(EnsureRange(Min(A.Y, Min(B.Y, C.Y)), -1E6, 1E6)));
    TillY := Min(Clip.Y2, Ceil(EnsureRange(Max(A.Y, Max(B.Y, C.Y)), -1E6, 1E6)) + 1);
    for Y := FromY to TillY - 1 do
    begin
      CY := Y + 0.5;
      Low := 1E9;
      High_ := -1E9;
      Cross(A, B);
      Cross(B, C);
      Cross(C, A);
      if High_ < Low then Continue;
      { A little more, so that no gap is left between two of them }
      FromX := Max(Clip.X1, Ceil(EnsureRange(Low - 0.75, -1E6, 1E6)));
      TillX := Min(Clip.X2, Floor(EnsureRange(High_ - 0.25, -1E6, 1E6)) + 1);
      for X := FromX to TillX - 1 do
      begin
        CX := EnsureRange(X + 0.5, Low, High_);
        WA := ((B.Y - C.Y) * (CX - C.X) + (C.X - B.X) * (CY - C.Y)) / D;
        WB := ((C.Y - A.Y) * (CX - C.X) + (A.X - C.X) * (CY - C.Y)) / D;
        WC := 1 - WA - WB;
        for N := 0 to Min(InkCount, 8) - 1 do
          P.Inks[N] := A.Inks[N] * WA + B.Inks[N] * WB + C.Inks[N] * WC;
        Layer.Pixels[Y * Layer.Width + X] := ColorOf(P);
      end;
    end;
  end;

  procedure Mesh;
  var
    Reader: TBitReader;
    Dec: TPdfNumbers;
    CoordBits, InkBits, FlagBits, Flag, N, Row, Wide: Integer;
    A, B, C, P: TMeshPoint;
    Points, Above: array of TMeshPoint;

    function ReadPlace(var P: TMeshPoint): Boolean;
    var
      V, W: Double;
      Most: Double;
    begin
      Most := Power(2, CoordBits) - 1;
      V := Dec[0] + Reader.Read(CoordBits) * (Dec[1] - Dec[0]) / Most;
      W := Dec[2] + Reader.Read(CoordBits) * (Dec[3] - Dec[2]) / Most;
      M.Apply(V, W, P.X, P.Y);
      Result := True;
    end;

    procedure ReadInks(var P: TMeshPoint);
    var
      N: Integer;
      Most: Double;
    begin
      Most := Power(2, InkBits) - 1;
      for N := 0 to InkCount - 1 do
        if N < 8 then
          P.Inks[N] := Dec[4 + 2 * N] + Reader.Read(InkBits) *
            (Dec[5 + 2 * N] - Dec[4 + 2 * N]) / Most
        else
          Reader.Read(InkBits);
    end;

    { Four curves with a color in each corner }
    procedure Patches;
    var
      G: array[0..3, 0..3] of TMeshPoint;
      Q: array[0..15] of TMeshPoint;
      Inks, OldInks: array[0..3] of TMeshPoint;
      Before: array[0..11] of TMeshPoint;
      I, J, N, U, V, Steps, First, Count: Integer;
      Grid: array of TMeshPoint;
      BU, BV: array[0..3] of Double;
      S, T, Size: Double;

      procedure Bern(T: Double; out B: array of Double);
      begin
        B[0] := Sqr(1 - T) * (1 - T);
        B[1] := 3 * T * Sqr(1 - T);
        B[2] := 3 * T * T * (1 - T);
        B[3] := T * T * T;
      end;

    begin
      FillChar(Q, SizeOf(Q), 0);
      FillChar(Inks, SizeOf(Inks), 0);
      while not Reader.AtEnd do
      begin
        Flag := Reader.Read(FlagBits) and 3;
        First := 0;
        Count := 12;
        if Kind = 7 then
          Count := 16;
        if Flag <> 0 then
        begin
          { One side is the one of the patch before. }
          for I := 0 to 11 do
            Before[I] := Q[I];
          OldInks := Inks;
          for I := 0 to 3 do
            Q[I] := Before[(3 * Flag + I) mod 12];
          Inks[0] := OldInks[Flag];
          Inks[1] := OldInks[(Flag + 1) mod 4];
          First := 4;
        end;
        for I := First to Count - 1 do
          ReadPlace(Q[I]);
        for I := First div 2 to 3 do
          ReadInks(Inks[I]);
        Reader.Align;
        if Reader.Pos shr 3 > Length(Reader.Data) then Break;
        { The points run round the edge. }
        G[0, 0] := Q[0]; G[0, 1] := Q[1]; G[0, 2] := Q[2]; G[0, 3] := Q[3];
        G[1, 3] := Q[4]; G[2, 3] := Q[5]; G[3, 3] := Q[6];
        G[3, 2] := Q[7]; G[3, 1] := Q[8]; G[3, 0] := Q[9];
        G[2, 0] := Q[10]; G[1, 0] := Q[11];
        if Kind = 7 then
        begin
          G[1, 1] := Q[12];
          G[1, 2] := Q[13];
          G[2, 2] := Q[14];
          G[2, 1] := Q[15];
        end
        else
        begin
          G[1, 1].X := (-4 * G[0, 0].X + 6 * (G[0, 1].X + G[1, 0].X) - 2 * (G[0, 3].X +
            G[3, 0].X) + 3 * (G[3, 1].X + G[1, 3].X) - G[3, 3].X) / 9;
          G[1, 1].Y := (-4 * G[0, 0].Y + 6 * (G[0, 1].Y + G[1, 0].Y) - 2 * (G[0, 3].Y +
            G[3, 0].Y) + 3 * (G[3, 1].Y + G[1, 3].Y) - G[3, 3].Y) / 9;
          G[1, 2].X := (-4 * G[0, 3].X + 6 * (G[0, 2].X + G[1, 3].X) - 2 * (G[0, 0].X +
            G[3, 3].X) + 3 * (G[3, 2].X + G[1, 0].X) - G[3, 0].X) / 9;
          G[1, 2].Y := (-4 * G[0, 3].Y + 6 * (G[0, 2].Y + G[1, 3].Y) - 2 * (G[0, 0].Y +
            G[3, 3].Y) + 3 * (G[3, 2].Y + G[1, 0].Y) - G[3, 0].Y) / 9;
          G[2, 1].X := (-4 * G[3, 0].X + 6 * (G[3, 1].X + G[2, 0].X) - 2 * (G[3, 3].X +
            G[0, 0].X) + 3 * (G[0, 1].X + G[2, 3].X) - G[0, 3].X) / 9;
          G[2, 1].Y := (-4 * G[3, 0].Y + 6 * (G[3, 1].Y + G[2, 0].Y) - 2 * (G[3, 3].Y +
            G[0, 0].Y) + 3 * (G[0, 1].Y + G[2, 3].Y) - G[0, 3].Y) / 9;
          G[2, 2].X := (-4 * G[3, 3].X + 6 * (G[3, 2].X + G[2, 3].X) - 2 * (G[3, 0].X +
            G[0, 3].X) + 3 * (G[0, 2].X + G[2, 0].X) - G[0, 0].X) / 9;
          G[2, 2].Y := (-4 * G[3, 3].Y + 6 * (G[3, 2].Y + G[2, 3].Y) - 2 * (G[3, 0].Y +
            G[0, 3].Y) + 3 * (G[0, 2].Y + G[2, 0].Y) - G[0, 0].Y) / 9;
        end;
        Size := 0;
        for I := 0 to 3 do
          for J := 0 to 3 do
            Size := Max(Size, Max(Abs(G[I, J].X - G[0, 0].X), Abs(G[I, J].Y - G[0, 0].Y)));
        if not (Size < 1E6) then Continue;
        Steps := EnsureRange(Ceil(Size / 12), 4, 24);
        SetLength(Grid, Sqr(Steps + 1));
        for U := 0 to Steps do
        begin
          S := U / Steps;
          Bern(S, BU);
          for V := 0 to Steps do
          begin
            T := V / Steps;
            Bern(T, BV);
            P := Default(TMeshPoint);
            for I := 0 to 3 do
              for J := 0 to 3 do
              begin
                P.X := P.X + G[I, J].X * BU[I] * BV[J];
                P.Y := P.Y + G[I, J].Y * BU[I] * BV[J];
              end;
            { Corners run in the same way as the points. }
            for N := 0 to Min(InkCount, 8) - 1 do
              P.Inks[N] := (Inks[0].Inks[N] * (1 - T) + Inks[1].Inks[N] * T) * (1 - S) +
                (Inks[3].Inks[N] * (1 - T) + Inks[2].Inks[N] * T) * S;
            Grid[U * (Steps + 1) + V] := P;
          end;
        end;
        for U := 0 to Steps - 1 do
          for V := 0 to Steps - 1 do
          begin
            I := U * (Steps + 1) + V;
            Triangle(Grid[I], Grid[I + 1], Grid[I + Steps + 1]);
            Triangle(Grid[I + 1], Grid[I + Steps + 2], Grid[I + Steps + 1]);
          end;
      end;
    end;

  begin
    Reader.Data := Shading.Owner.Decode(Shading);
    Reader.Pos := 0;
    Dec := Shading.Get('Decode').Numbers;
    CoordBits := Shading.Get('BitsPerCoordinate').AsInt;
    InkBits := Shading.Get('BitsPerComponent').AsInt;
    FlagBits := Shading.Get('BitsPerFlag').AsInt;
    if (CoordBits < 1) or (CoordBits > 32) or (InkBits < 1) or (InkBits > 16) or
      (Length(Dec) < 4 + 2 * InkCount) then Exit;
    if Kind >= 6 then
    begin
      Patches;
      Exit;
    end;
    if Kind = 4 then
    begin
      N := 0;
      while not Reader.AtEnd do
      begin
        Flag := Reader.Read(FlagBits) and 3;
        ReadPlace(P);
        ReadInks(P);
        Reader.Align;
        if Reader.Pos shr 3 > Length(Reader.Data) then Break;
        if (Flag = 0) or (N < 3) then
        begin
          if N >= 3 then
            N := 0;
          case N of
            0: A := P;
            1: B := P;
          else
            C := P;
          end;
          Inc(N);
          if N < 3 then Continue;
        end
        else
        begin
          if Flag = 1 then
            A := B;
          B := C;
          C := P;
        end;
        Triangle(A, B, C);
      end;
      Exit;
    end;
    Wide := Shading.Get('VerticesPerRow').AsInt;
    if (Wide < 2) or (Wide > 100000) then Exit;
    SetLength(Points, Wide);
    Row := 0;
    while not Reader.AtEnd do
    begin
      for N := 0 to Wide - 1 do
      begin
        Points[N] := Default(TMeshPoint);
        ReadPlace(Points[N]);
        ReadInks(Points[N]);
        Reader.Align;
      end;
      if Reader.Pos shr 3 > Length(Reader.Data) then Break;
      if Row > 0 then
        for N := 0 to Wide - 2 do
        begin
          Triangle(Above[N], Above[N + 1], Points[N]);
          Triangle(Above[N + 1], Points[N + 1], Points[N]);
        end;
      Above := Copy(Points);
      Inc(Row);
    end;
  end;

begin
  if not Shading.IsDict and (Shading.Kind <> pkStream) or Clip.IsEmpty then Exit;
  Kind := Shading.Get('ShadingType').AsInt;
  if Abs(M.Det) < 1E-14 then Exit;
  Space := Store.Space(Shading.Get('ColorSpace', 'CS'), Resources);
  Func := nil;
  if not Shading.Get('Function').IsNull then
    Func := TPdfFunction.OfObject(Shading.Get('Function'));
  Paint := TShadePaint.Create;
  Layer := nil;
  try
    Area := Clip;
    List := Shading.Get('BBox');
    if List.Count = 4 then
    begin
      Box := Default(TPdfPath);
      Box.Rect(List[0].Num, List[1].Num, List[2].Num - List[0].Num, List[3].Num - List[1].Num);
      Area := Surface.ClipWith(Area, Box, M, False);
    end;
    List := Shading.Get('Background');
    if HasBack and (List.Count > 0) then
    begin
      FillChar(Input, SizeOf(Input), 0);
      for I := 0 to Min(List.Count, MaxInks) - 1 do
        Input[I] := List[I].Num;
      Paint.Behind := Space.Color(Input) or $FF000000;
    end;
    FillChar(Input, SizeOf(Input), 0);
    Paint.Kind := Kind;
    Paint.Back := M.Inverse;
    Paint.Space := Space;
    Paint.Func := Func;
    Domain := Shading.Get('Domain').Numbers;
    case Kind of
      1:
        begin
          if (Func = nil) or (Func.Inputs < 2) then Exit;
          Paint.D[0] := 0;
          Paint.D[1] := 1;
          Paint.D[2] := 0;
          Paint.D[3] := 1;
          if Length(Domain) = 4 then
            for I := 0 to 3 do
              Paint.D[I] := Domain[I];
          Paint.Inner := UnitMatrix;
          List := Shading.Get('Matrix');
          if List.Count = 6 then
            Paint.Inner := Matrix(List[0].Num, List[1].Num, List[2].Num, List[3].Num,
              List[4].Num, List[5].Num).Inverse;
        end;
      2, 3:
        begin
          Coords := Shading.Get('Coords').Numbers;
          if (Length(Coords) < 4 + 2 * Ord(Kind = 3)) or (Func = nil) then Exit;
          Paint.X0 := Coords[0];
          Paint.Y0 := Coords[1];
          if Kind = 2 then
          begin
            Paint.X1 := Coords[2];
            Paint.Y1 := Coords[3];
          end
          else
          begin
            Paint.R0 := Coords[2];
            Paint.X1 := Coords[3];
            Paint.Y1 := Coords[4];
            Paint.R1 := Coords[5];
          end;
          Paint.BeforeStart := Shading.Get('Extend').At(0).AsBool;
          Paint.BehindEnd := Shading.Get('Extend').At(1).AsBool;
          T0 := 0;
          T1 := 1;
          if Length(Domain) >= 2 then
          begin
            T0 := Domain[0];
            T1 := Domain[1];
          end;
          for I := 0 to 1023 do
          begin
            Input[0] := T0 + (T1 - T0) * I / 1023;
            Func.Run(Input, Output);
            Paint.Colors[I] := Space.Color(Output) or $FF000000;
          end;
        end;
      4..7:
        begin
          InkCount := Space.Count;
          if Func <> nil then
            InkCount := 1;
          Layer := NewLayer;
          if Paint.Behind <> 0 then
            Layer.Clear(Paint.Behind);
          Mesh;
          Surface.DrawSurface(Layer, Area, State.Mask, Alpha255(Alpha), State.Blend);
          Exit;
        end;
    else
      Exit;
    end;
    Surface.FillClip(Area, State.Mask, 0, Paint, Alpha255(Alpha), State.Blend);
  finally
    Layer.Free;
    Paint.Free;
    Func.Free;
  end;
end;

procedure TPdfPainter.DrawShading(Shading: TPdfObj);
begin
  Shade(State.Clip, Shading, State.Matrix, State.FillAlpha, False);
end;

{ Annotations }

function NoteLook(Note: TPdfObj): TPdfObj;
var
  Look, One: TPdfObj;
  Name: string;
begin
  Look := Note.Get('AP').Get('N');
  if Look.Kind = pkStream then Exit(Look);
  Result := Look;
  if not Look.IsDict then Exit;
  Name := Note.Get('AS').Str;
  if Name = '' then
    Name := Note.Get('V').Str;
  if Name = '' then
    Name := Note.Get('Parent').Get('V').Str;
  if (Name = '') or not Look.Has(Name) then
    Name := 'Off';
  One := Look.Get(Name);
  Result := One;
end;

procedure TPdfPainter.DrawNote(Note: TPdfObj; const M: TPdfMatrix);
var
  Look, Box, List: TPdfObj;
  Flags: Integer;
  X1, Y1, X2, Y2, RX1, RY1, RX2, RY2: Double;
  Inner, Fit: TPdfMatrix;
  P: TPdfPath;
begin
  Flags := Note.Get('F').AsInt;
  { Hidden, or not for screens }
  if (Flags and 2 <> 0) or (Flags and 32 <> 0) then Exit;
  if Note.Get('Subtype').Str = 'Popup' then Exit;
  if Note.Has('OC') and Store.IsHidden(Note.Get('OC')) then Exit;
  Look := NoteLook(Note);
  if Look.Kind <> pkStream then
  begin
    { A box that is not ticked may have no look for that. }
    if (Look.IsDict or (Note.Get('AP').Get('N').Kind = pkDict)) and (Note.Has('AS') or
      not Note.Get('Subtype').IsName('Widget')) then Exit;
    Look := Store.LookFor(Note);
    if Look = nil then Exit;
  end;
  Box := Look.Get('BBox');
  if Box.Count <> 4 then Exit;
  List := Look.Get('Matrix');
  Inner := UnitMatrix;
  if List.Count = 6 then
    Inner := Matrix(List[0].Num, List[1].Num, List[2].Num, List[3].Num, List[4].Num, List[5].Num);
  P := Default(TPdfPath);
  P.Rect(Box[0].Num, Box[1].Num, Box[2].Num - Box[0].Num, Box[3].Num - Box[1].Num);
  P.Bounds(Inner, X1, Y1, X2, Y2);
  Box := Note.Get('Rect');
  if Box.Count <> 4 then Exit;
  RX1 := Min(Box[0].Num, Box[2].Num);
  RX2 := Max(Box[0].Num, Box[2].Num);
  RY1 := Min(Box[1].Num, Box[3].Num);
  RY2 := Max(Box[1].Num, Box[3].Num);
  if (X2 - X1 < 1E-6) or (Y2 - Y1 < 1E-6) then Exit;
  Fit := Matrix((RX2 - RX1) / (X2 - X1), 0, 0, (RY2 - RY1) / (Y2 - Y1), 0, 0);
  Fit.E := RX1 - X1 * Fit.A;
  Fit.F := RY1 - Y1 * Fit.D;
  State.Matrix := Fit.Times(M);
  BaseMatrix := State.Matrix;
  { Marks for text let it be read. }
  if (Note.Get('Subtype').Str = 'Highlight') and not Look.Get('Resources').Has('ExtGState') and
    not Look.Has('Group') then
    State.Blend := bmMultiply;
  if State.Blend <> bmNormal then
    DrawGroup(Look)
  else
    DrawForm(Look);
end;

procedure PaintPage(Store: TPdfStore; Page: TPdfObj; Surface: TPdfSurface; const M: TPdfMatrix;
  WithNotes: Boolean; Except_: TPdfObj);
var
  Painter: TPdfPainter;
  Notes: TPdfObj;
  I: Integer;
begin
  Painter := TPdfPainter.Create(Store, Surface);
  try
    try
      Painter.RunPage(Page, M);
    except
      { What came before is still shown. }
      on E: Exception do ;
    end;
  finally
    Painter.Free;
  end;
  if not WithNotes then Exit;
  Notes := Page.Get('Annots');
  for I := 0 to Notes.Count - 1 do
  begin
    if not Notes[I].IsDict or (Notes[I] = Except_) then Continue;
    Painter := TPdfPainter.Create(Store, Surface);
    try
      try
        Painter.DrawNote(Notes[I], M);
      except
        on E: Exception do ;
      end;
    finally
      Painter.Free;
    end;
  end;
end;

end.
