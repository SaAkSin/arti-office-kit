{ Goes through the contents of a page and tells what is drawn where. Who wants to paint the page, to
  read its text or to change it makes a class of this one. }
unit Office.Pdf.Content;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.Pdf.Objects, Office.Pdf.Raster, Office.Pdf.Colors,
  Office.Pdf.Fonts, Office.Pdf.Images;

type
  { What several pages of a file need: fonts, color spaces and pictures }
  TPdfStore = class
  private
    FFonts, FSpaces, FPictures: TFPHashList;
    FFontList, FSpaceList, FPictureList: TFPObjectList;
    FPictureSize: Int64;
    FHidden: TFPHashList;
    { By the address of the annotation, which is another one after every change }
    FLooks: TFPHashList;
    procedure ReadLayers;
  public
    Pdf: TPdfFile;
    { How many bytes pictures may take that stay in memory }
    MaxPictures: Int64;
    constructor Create(APdf: TPdfFile);
    destructor Destroy; override;
    { Nil when it is no font }
    function Font(Dict: TPdfObj): TPdfFont;
    function Space(Obj, Resources: TPdfObj): TPdfColorSpace;
    { Owned by the store. Good until the next picture is asked for. }
    function Picture(Stream, Resources: TPdfObj; Reduce: Integer): TPdfPicture;
    { Whether a layer is not to be seen }
    function IsHidden(Layer: TPdfObj): Boolean;
    { After anything was changed }
    procedure ForgetLayers;
    { What an annotation without a look of its own is shown as, or nil }
    function LookFor(Note: TPdfObj): TPdfObj;
  end;

  TPdfColor = record
    Space: TPdfColorSpace;
    Inks: TInks;
    Pattern: TPdfObj;
    { Opaque, for all but patterns }
    Color: TRgba;
  end;

  TPdfState = record
    { From the space of the user to the points of the surface }
    Matrix: TPdfMatrix;
    Fill, Stroke: TPdfColor;
    FillAlpha, StrokeAlpha: Double;
    Blend: TBlendMode;
    Pen: TPdfPen;
    Font: TPdfFont;
    FontDict: TPdfObj;
    FontName: string;
    FontSize, CharSpace, WordSpace, Leading, Rise: Double;
    Stretch: Double;
    TextMode: Integer;
    { What a painter keeps for itself }
    Clip: TPdfClip;
    Mask: TBytes;
  end;

  { A value in front of an operator }
  TPdfOperand = record
    IsNum: Boolean;
    Num: Double;
    Obj: TPdfObj;
  end;

  TPdfRunner = class
  private
    FStack: array of TPdfState;
    FStackCount: Integer;
    FTemp: TPdfFile;
    FOld: TFPObjectList;
    FPathClip: Integer;
    FResources: TPdfObj;
    FDepth: Integer;
    FData: TBytes;
    FHiddenDepth: Integer;
    FMarks: array of Boolean;
    FMarkCount: Integer;
    FFormStack: array of TPdfObj;
    FTextMatrix, FLineMatrix: TPdfMatrix;
    function Num(Index: Integer): Double;
    function Whole(Index: Integer): Integer;
    function Obj(Index: Integer): TPdfObj;
    procedure RunOperator(const Op: string);
    procedure EndPath;
    procedure SetColor(var Color: TPdfColor; Space: TPdfColorSpace);
    procedure SetInks(var Color: TPdfColor);
    procedure SetDevice(var Color: TPdfColor; const Name: string);
    procedure SetGraphics(Dict: TPdfObj);
    procedure SetFont(Dict: TPdfObj; const Name: string; Size: Double);
    procedure ShowText(const Text: string);
    procedure RunObject(const Name: string);
    procedure InlinePicture(Lexer: TPdfLexer);
    procedure BeginMark(const Tag: string; Info: TPdfObj);
    procedure EndMark;
    procedure Push;
    procedure Pop;
  protected
    { Operands of the operator that runs }
    Args: array of TPdfOperand;
    ArgCount: Integer;
    { Where it stands in the contents. The end is behind the operator. }
    OpFrom, OpTill: Integer;
    { Which text of an array is shown, or -1, and where the bytes of the character are in it }
    ShowIndex, ShowFrom, ShowTill: Integer;
    { How deep within forms it is }
    FormDepth: Integer;
    procedure FillPath(EvenOdd: Boolean); virtual;
    procedure StrokePath; virtual;
    procedure ClipPath(EvenOdd: Boolean); virtual;
    procedure DrawShading(Shading: TPdfObj); virtual;
    procedure DrawPicture(Stream: TPdfObj; IsInline: Boolean); virtual;
    { M leads from the size 1 to the points of the surface }
    procedure DrawGlyph(Glyph: TPdfGlyph; const M: TPdfMatrix); virtual;
    procedure BeginText; virtual;
    procedure EndText; virtual;
    { Whether the form is drawn at all }
    procedure DrawForm(Form: TPdfObj); virtual;
    procedure StateLeft(const Old: TPdfState); virtual;
    procedure SetSoftMask(Mask: TPdfObj); virtual;
    procedure MarkBegins(const Tag: string; Info: TPdfObj); virtual;
    procedure MarkEnds; virtual;
    { After every operator }
    procedure OperatorDone(const Op: string); virtual;
    function IsVisible: Boolean;
    { Draws what a form contains, with its matrix and its box }
    procedure RunForm(Form: TPdfObj);
    { A glyph that is contents of its own }
    procedure RunGlyph(Glyph: TPdfGlyph; const M: TPdfMatrix);
  public
    Store: TPdfStore;
    State: TPdfState;
    { The path that is being made, in the space of the user }
    Path: TPdfPath;
    { For patterns, the matrix of the page or of the form }
    BaseMatrix: TPdfMatrix;
    { Set by another thread or by a timer, to stop }
    IsStopped: Boolean;
    { Runs through layers that are not to be seen, too }
    ShowsHidden: Boolean;
    constructor Create(AStore: TPdfStore);
    destructor Destroy; override;
    procedure Run(const Data: TBytes; Resources: TPdfObj);
    procedure RunPage(Page: TPdfObj; const M: TPdfMatrix);
    property Resources: TPdfObj read FResources;
    property Contents: TBytes read FData;
    property TextMatrix: TPdfMatrix read FTextMatrix;
  end;

{ All streams of a page behind each other }
function PageContents(Page: TPdfObj): TBytes;
{ A value that a page may have from the pages above it }
function PageValue(Page: TPdfObj; const Key: string): TPdfObj;
function BlendOf(Obj: TPdfObj): TBlendMode;

var
  { Makes one for an annotation that has none, or gives nil. Set by the unit for annotations. }
  MissingLook: function(Note: TPdfObj): TPdfObj;

implementation

uses
  Math, Office.Pdf.Names;

function PageValue(Page: TPdfObj; const Key: string): TPdfObj;
var
  Guard: Integer;
begin
  Guard := 0;
  repeat
    Result := Page.Get(Key);
    if not Result.IsNull then Exit;
    Page := Page.Get('Parent');
    Inc(Guard);
  until not Page.IsDict or (Guard > 64);
end;

function PageContents(Page: TPdfObj): TBytes;
var
  Contents: TPdfObj;
  I, N: Integer;
  Part: TBytes;
begin
  Contents := Page.Get('Contents');
  if Contents.Kind = pkStream then Exit(Contents.Owner.Decode(Contents));
  Result := nil;
  if Contents.Kind <> pkArray then Exit;
  for I := 0 to Contents.Count - 1 do
  begin
    if Contents[I].Kind <> pkStream then Continue;
    Part := Contents.Owner.Decode(Contents[I]);
    N := Length(Result);
    SetLength(Result, N + Length(Part) + 1);
    if Part <> nil then
      Move(Part[0], Result[N], Length(Part));
    Result[High(Result)] := 10;
  end;
end;

function BlendOf(Obj: TPdfObj): TBlendMode;
const
  Names: array[TBlendMode] of string = ('Normal', 'Multiply', 'Screen', 'Overlay', 'Darken',
    'Lighten', 'ColorDodge', 'ColorBurn', 'HardLight', 'SoftLight', 'Difference', 'Exclusion',
    'Hue', 'Saturation', 'Color', 'Luminosity');
var
  I: Integer;
  B: TBlendMode;
begin
  Result := bmNormal;
  if Obj.Kind = pkArray then
  begin
    { The first one that is known }
    for I := 0 to Obj.Count - 1 do
      for B := Low(TBlendMode) to High(TBlendMode) do
        if Names[B] = Obj[I].Str then Exit(B);
    Exit;
  end;
  for B := Low(TBlendMode) to High(TBlendMode) do
    if Names[B] = Obj.Str then Exit(B);
end;

{ TPdfStore }

function KeyOf(Obj: TPdfObj): string;
begin
  Result := IntToHex(PtrUInt(Pointer(Obj)), 1);
end;

constructor TPdfStore.Create(APdf: TPdfFile);
begin
  inherited Create;
  Pdf := APdf;
  FFonts := TFPHashList.Create;
  FLooks := TFPHashList.Create;
  FSpaces := TFPHashList.Create;
  FPictures := TFPHashList.Create;
  FFontList := TFPObjectList.Create(True);
  FSpaceList := TFPObjectList.Create(True);
  FPictureList := TFPObjectList.Create(True);
  MaxPictures := 200 * 1024 * 1024;
end;

destructor TPdfStore.Destroy;
begin
  FHidden.Free;
  FLooks.Free;
  FFonts.Free;
  FSpaces.Free;
  FPictures.Free;
  FFontList.Free;
  FSpaceList.Free;
  FPictureList.Free;
  inherited;
end;

function TPdfStore.Font(Dict: TPdfObj): TPdfFont;
var
  Key: string;
begin
  Result := nil;
  if not Dict.IsDict then Exit;
  Key := KeyOf(Dict);
  Result := TPdfFont(FFonts.Find(Key));
  if Result = nil then
  begin
    Result := TPdfFont.Create(Dict);
    FFontList.Add(Result);
    FFonts.Add(Key, Result);
  end;
end;

function TPdfStore.Space(Obj, Resources: TPdfObj): TPdfColorSpace;
var
  Key: string;
  Named: TPdfObj;
begin
  { Names that are not of the file itself are the same everywhere. }
  if Obj.Kind = pkName then
  begin
    Named := nil;
    if Resources <> nil then
      Named := Resources.Get('ColorSpace').Get(Obj.Str);
    if (Named <> nil) and not Named.IsNull and (Copy(Obj.Str, 1, 6) <> 'Device') and
      (Obj.Str <> 'Pattern') then
      Obj := Named;
  end;
  if Obj.Kind = pkName then
    Key := '/' + Obj.Str
  else
    Key := KeyOf(Obj);
  if Length(Key) > 255 then
    Key := Copy(Key, 1, 255);
  Result := TPdfColorSpace(FSpaces.Find(Key));
  if Result = nil then
  begin
    Result := LoadColorSpace(Obj, Resources);
    FSpaceList.Add(Result);
    FSpaces.Add(Key, Result);
  end;
end;

function TPdfStore.Picture(Stream, Resources: TPdfObj; Reduce: Integer): TPdfPicture;
var
  Key: string;
  I: Integer;
begin
  Key := KeyOf(Stream) + ':' + IntToStr(Reduce);
  I := FPictures.FindIndexOf(Key);
  if I >= 0 then Exit(TPdfPicture(FPictures[I]));
  if FPictureSize > MaxPictures then
  begin
    FPictures.Clear;
    FPictureList.Clear;
    FPictureSize := 0;
  end;
  try
    Result := LoadPicture(Stream, Resources, Reduce);
  except
    on E: Exception do
      Result := nil;
  end;
  if Result <> nil then
  begin
    FPictureList.Add(Result);
    FPictureSize := FPictureSize + Length(Result.Gray) + Length(Result.Colors) * 4;
    if Result.Mask <> nil then
      FPictureSize := FPictureSize + Length(Result.Mask.Gray);
  end;
  FPictures.Add(Key, Result);
end;

procedure TPdfStore.ReadLayers;
var
  All, Config, List, Usage: TPdfObj;
  I, K: Integer;
begin
  FHidden := TFPHashList.Create;
  All := Pdf.Trailer.Get('Root').Get('OCProperties');
  if not All.IsDict then Exit;
  Config := All.Get('D');
  if Config.Get('BaseState').Str = 'OFF' then
  begin
    List := All.Get('OCGs');
    for I := 0 to List.Count - 1 do
      FHidden.Add(KeyOf(List[I]), Pointer(1));
    List := Config.Get('ON');
    for I := 0 to List.Count - 1 do
    begin
      K := FHidden.FindIndexOf(KeyOf(List[I]));
      if K >= 0 then
        FHidden.Delete(K);
    end;
  end;
  List := Config.Get('OFF');
  for I := 0 to List.Count - 1 do
    if FHidden.Find(KeyOf(List[I])) = nil then
      FHidden.Add(KeyOf(List[I]), Pointer(1));
  { What a layer says itself about being viewed comes first, as in PDFium. }
  List := All.Get('OCGs');
  for I := 0 to List.Count - 1 do
  begin
    Usage := List[I].Get('Usage').Get('View').Get('ViewState');
    if Usage.IsNull then Continue;
    K := FHidden.FindIndexOf(KeyOf(List[I]));
    if (Usage.Str = 'OFF') and (K < 0) then
      FHidden.Add(KeyOf(List[I]), Pointer(1))
    else if (Usage.Str <> 'OFF') and (K >= 0) then
      FHidden.Delete(K);
  end;
end;

procedure TPdfStore.ForgetLayers;
begin
  FreeAndNil(FHidden);
  FLooks.Clear;
end;

function TPdfStore.LookFor(Note: TPdfObj): TPdfObj;
var
  Key: string;
  I: Integer;
begin
  Result := nil;
  if not Assigned(MissingLook) then Exit;
  Key := HexStr(Note);
  I := FLooks.FindIndexOf(Key);
  if I >= 0 then
  begin
    if FLooks[I] <> Pointer(Self) then
      Result := TPdfObj(FLooks[I]);
    Exit;
  end;
  Result := MissingLook(Note);
  if Result = nil then
    { Remembered as none }
    FLooks.Add(Key, Self)
  else
    FLooks.Add(Key, Result);
end;

function TPdfStore.IsHidden(Layer: TPdfObj): Boolean;
var
  List: TPdfObj;
  I, Seen, Hidden: Integer;
  Policy: string;
begin
  Result := False;
  if not Layer.IsDict then Exit;
  if FHidden = nil then
    ReadLayers;
  if Layer.Get('Type').Str <> 'OCMD' then Exit(FHidden.Find(KeyOf(Layer)) <> nil);
  List := Layer.Get('OCGs');
  if List.IsDict then Exit(FHidden.Find(KeyOf(List)) <> nil);
  Seen := 0;
  Hidden := 0;
  for I := 0 to List.Count - 1 do
    if List[I].IsDict then
      if FHidden.Find(KeyOf(List[I])) <> nil then
        Inc(Hidden)
      else
        Inc(Seen);
  if Seen + Hidden = 0 then Exit;
  Policy := Layer.Get('P').Str;
  if Policy = 'AllOn' then
    Result := Hidden > 0
  else if Policy = 'AnyOff' then
    Result := Hidden = 0
  else if Policy = 'AllOff' then
    Result := Seen > 0
  else
    Result := Seen = 0;
end;

{ TPdfRunner }

constructor TPdfRunner.Create(AStore: TPdfStore);
begin
  inherited Create;
  Store := AStore;
  FTemp := TPdfFile.CreateEmpty;
  FOld := TFPObjectList.Create(True);
  State := Default(TPdfState);
  State.Matrix := UnitMatrix;
  State.FillAlpha := 1;
  State.StrokeAlpha := 1;
  State.Stretch := 1;
  State.Pen.Width := 1;
  State.Pen.Miter := 10;
  SetDevice(State.Fill, 'DeviceGray');
  SetDevice(State.Stroke, 'DeviceGray');
  BaseMatrix := UnitMatrix;
  FPathClip := -1;
  SetLength(Args, 64);
  FTextMatrix := UnitMatrix;
  FLineMatrix := UnitMatrix;
  ShowIndex := -1;
end;

destructor TPdfRunner.Destroy;
begin
  FOld.Free;
  FTemp.Free;
  inherited;
end;

procedure TPdfRunner.FillPath(EvenOdd: Boolean);
begin
end;

procedure TPdfRunner.StrokePath;
begin
end;

procedure TPdfRunner.ClipPath(EvenOdd: Boolean);
begin
end;

procedure TPdfRunner.DrawShading(Shading: TPdfObj);
begin
end;

procedure TPdfRunner.DrawPicture(Stream: TPdfObj; IsInline: Boolean);
begin
end;

procedure TPdfRunner.DrawGlyph(Glyph: TPdfGlyph; const M: TPdfMatrix);
begin
end;

procedure TPdfRunner.BeginText;
begin
end;

procedure TPdfRunner.EndText;
begin
end;

procedure TPdfRunner.DrawForm(Form: TPdfObj);
begin
  RunForm(Form);
end;

procedure TPdfRunner.StateLeft(const Old: TPdfState);
begin
end;

procedure TPdfRunner.SetSoftMask(Mask: TPdfObj);
begin
end;

procedure TPdfRunner.MarkBegins(const Tag: string; Info: TPdfObj);
begin
end;

procedure TPdfRunner.MarkEnds;
begin
end;

procedure TPdfRunner.OperatorDone(const Op: string);
begin
end;

function TPdfRunner.IsVisible: Boolean;
begin
  Result := ShowsHidden or (FHiddenDepth = 0);
end;

procedure TPdfRunner.Push;
begin
  if FStackCount = Length(FStack) then
    SetLength(FStack, FStackCount * 2 + 8);
  FStack[FStackCount] := State;
  Inc(FStackCount);
end;

procedure TPdfRunner.Pop;
var
  Old: TPdfState;
begin
  if FStackCount = 0 then Exit;
  Old := State;
  Dec(FStackCount);
  State := FStack[FStackCount];
  FStack[FStackCount] := Default(TPdfState);
  StateLeft(Old);
end;

function TPdfRunner.Num(Index: Integer): Double;
begin
  Result := 0;
  if (Index >= 0) and (Index < ArgCount) and Args[Index].IsNum then
    Result := Args[Index].Num;
end;

function TPdfRunner.Whole(Index: Integer): Integer;
begin
  Result := Trunc(EnsureRange(Num(Index), -1E9, 1E9));
end;

function TPdfRunner.Obj(Index: Integer): TPdfObj;
begin
  if (Index >= 0) and (Index < ArgCount) and not Args[Index].IsNum then
    Result := Args[Index].Obj
  else
    Result := FTemp.Null;
end;

procedure TPdfRunner.RunPage(Page: TPdfObj; const M: TPdfMatrix);
begin
  State.Matrix := M;
  BaseMatrix := M;
  Run(PageContents(Page), PageValue(Page, 'Resources'));
end;

procedure TPdfRunner.Run(const Data: TBytes; Resources: TPdfObj);
var
  Lexer: TPdfLexer;
  Pos, First, Sign, Stack0, Marks0, OldFrom, OldTill, OldCount: Integer;
  V, Part: Double;
  Obj: TPdfObj;
  Word: string;
  OldResources: TPdfObj;
  OldData: TBytes;
  OldArgs: array of TPdfOperand;
  B: Byte;
  Digits: Integer;
  I: Integer;

  { Numbers are most of what there is, and need no objects. }
  function ReadNumber: Boolean;
  var
    P: Integer;
  begin
    P := Pos;
    Sign := 1;
    while (P < Length(Data)) and (Data[P] in [Ord('+'), Ord('-')]) do
    begin
      if Data[P] = Ord('-') then
        Sign := -1;
      Inc(P);
    end;
    V := 0;
    Digits := 0;
    while (P < Length(Data)) and (Data[P] in [48..57]) do
    begin
      V := V * 10 + (Data[P] - 48);
      Inc(P);
      Inc(Digits);
    end;
    if (P < Length(Data)) and (Data[P] = Ord('.')) then
    begin
      Inc(P);
      Part := 0.1;
      while (P < Length(Data)) and (Data[P] in [48..57]) do
      begin
        V := V + (Data[P] - 48) * Part;
        Part := Part / 10;
        Inc(P);
        Inc(Digits);
      end;
    end;
    { Some files have a sign in the middle, which ends the number. }
    if (P < Length(Data)) and (Data[P] = Ord('-')) then
      while (P < Length(Data)) and (Data[P] in [Ord('-'), Ord('.'), 48..57]) do
        Inc(P);
    Result := (Digits > 0) and ((P >= Length(Data)) or (Data[P] in [0, 9, 10, 12, 13, 32,
      Ord('['), Ord('('), Ord('/'), Ord('<'), Ord('>'), Ord(']'), Ord('%'), Ord('A')..Ord('Z'),
      Ord('a')..Ord('z'), Ord(''''), Ord('"')]));
    if Result then
      Pos := P;
  end;

begin
  if FDepth > 24 then Exit;
  Inc(FDepth);
  OldResources := FResources;
  OldData := FData;
  OldFrom := OpFrom;
  OldTill := OpTill;
  OldCount := ArgCount;
  SetLength(OldArgs, ArgCount);
  for I := 0 to ArgCount - 1 do
    OldArgs[I] := Args[I];
  FResources := Resources;
  FData := Data;
  Stack0 := FStackCount;
  Marks0 := FMarkCount;
  Lexer := TPdfLexer.Create(FTemp, Data);
  try
    Lexer.WithRefs := False;
    ArgCount := 0;
    Pos := 0;
    First := -1;
    while not IsStopped do
    begin
      while (Pos < Length(Data)) and (Data[Pos] in [0, 9, 10, 12, 13, 32]) do
        Inc(Pos);
      if Pos >= Length(Data) then Break;
      if First < 0 then
        First := Pos;
      B := Data[Pos];
      if (B in [48..57, Ord('-'), Ord('+'), Ord('.')]) and ReadNumber then
      begin
        if ArgCount = Length(Args) then
        begin
          { Too many. The last ones count. }
          for I := 1 to ArgCount - 1 do
            Args[I - 1] := Args[I];
          Dec(ArgCount);
        end;
        Args[ArgCount].IsNum := True;
        Args[ArgCount].Num := V * Sign;
        Inc(ArgCount);
        Continue;
      end;
      Lexer.Pos := Pos;
      Obj := Lexer.Read(Word);
      if Obj <> nil then
      begin
        if ArgCount = Length(Args) then
        begin
          for I := 1 to ArgCount - 1 do
            Args[I - 1] := Args[I];
          Dec(ArgCount);
        end;
        Args[ArgCount].IsNum := Obj.IsNum;
        if Obj.IsNum then
          Args[ArgCount].Num := Obj.Num;
        Args[ArgCount].Obj := Obj;
        Inc(ArgCount);
        Pos := Max(Lexer.Pos, Pos + 1);
        Continue;
      end;
      Pos := Max(Lexer.Pos, Pos + 1);
      if Word = '' then
      begin
        ArgCount := 0;
        First := -1;
        Continue;
      end;
      OpFrom := First;
      OpTill := Pos;
      if Word = 'BI' then
      begin
        InlinePicture(Lexer);
        Pos := Max(Lexer.Pos, Pos);
        OpTill := Pos;
      end
      else if (Word = 'Q') and (FStackCount <= Stack0) then
        { More are closed than were opened. }
      else
        RunOperator(Word);
      OperatorDone(Word);
      ArgCount := 0;
      First := -1;
      { The objects of the operands are given back from time to time. }
      if (FDepth = 1) and (FTemp.ObjectCount > 20000) then
      begin
        FOld.Add(FTemp);
        FTemp := TPdfFile.CreateEmpty;
        Lexer.Free;
        Lexer := TPdfLexer.Create(FTemp, Data);
        Lexer.WithRefs := False;
        if FOld.Count > 2 then
          FOld.Delete(0);
      end;
    end;
  finally
    Lexer.Free;
    while FStackCount > Stack0 do
      Pop;
    while FMarkCount > Marks0 do
      EndMark;
    FResources := OldResources;
    FData := OldData;
    OpFrom := OldFrom;
    OpTill := OldTill;
    for I := 0 to High(OldArgs) do
      Args[I] := OldArgs[I];
    ArgCount := OldCount;
    Dec(FDepth);
  end;
end;

procedure TPdfRunner.SetColor(var Color: TPdfColor; Space: TPdfColorSpace);
begin
  Color.Space := Space;
  Space.Start(Color.Inks);
  Color.Pattern := nil;
  if Space.Kind = skPattern then
    Color.Color := $FF000000
  else
    Color.Color := Space.Color(Color.Inks);
end;

procedure TPdfRunner.SetInks(var Color: TPdfColor);
var
  I, N: Integer;
begin
  N := 0;
  for I := 0 to Min(ArgCount, MaxInks) - 1 do
    if Args[I].IsNum then
    begin
      Color.Inks[N] := Args[I].Num;
      Inc(N);
    end;
  if (ArgCount > 0) and not Args[ArgCount - 1].IsNum and
    (Args[ArgCount - 1].Obj.Kind = pkName) then
  begin
    Color.Pattern := FResources.Get('Pattern').Get(Args[ArgCount - 1].Obj.Str);
    if (Color.Space.Base <> nil) and (N > 0) then
      Color.Color := Color.Space.Base.Color(Color.Inks);
    Exit;
  end;
  if Color.Space.Kind <> skPattern then
  begin
    Color.Pattern := nil;
    Color.Color := Color.Space.Color(Color.Inks);
  end;
end;

procedure TPdfRunner.SetDevice(var Color: TPdfColor; const Name: string);
begin
  SetColor(Color, Store.Space(FTemp.NewName(Name), nil));
end;

procedure TPdfRunner.SetFont(Dict: TPdfObj; const Name: string; Size: Double);
begin
  State.FontDict := Dict;
  State.FontName := Name;
  State.FontSize := Size;
  State.Font := Store.Font(Dict);
end;

procedure TPdfRunner.SetGraphics(Dict: TPdfObj);
var
  I, K: Integer;
  Key: string;
  V, List: TPdfObj;
begin
  for I := 0 to Dict.Count - 1 do
  begin
    Key := Dict.Keys[I];
    V := Dict.Get(Key);
    if Key = 'LW' then
      State.Pen.Width := V.Num
    else if Key = 'LC' then
      State.Pen.Cap := V.AsInt
    else if Key = 'LJ' then
      State.Pen.Join := V.AsInt
    else if Key = 'ML' then
      State.Pen.Miter := V.Num
    else if Key = 'D' then
    begin
      List := V.At(0);
      SetLength(State.Pen.Dash, List.Count);
      for K := 0 to List.Count - 1 do
        State.Pen.Dash[K] := Max(List[K].Num, 0);
      State.Pen.Phase := V.At(1).Num;
    end
    else if Key = 'ca' then
      State.FillAlpha := EnsureRange(V.Num(1), 0, 1)
    else if Key = 'CA' then
      State.StrokeAlpha := EnsureRange(V.Num(1), 0, 1)
    else if Key = 'BM' then
      State.Blend := BlendOf(V)
    else if Key = 'SMask' then
      SetSoftMask(V)
    else if Key = 'Font' then
      SetFont(V.At(0), '', V.At(1).Num);
  end;
end;

procedure TPdfRunner.EndPath;
begin
  if FPathClip >= 0 then
    ClipPath(FPathClip = 1);
  FPathClip := -1;
  Path.Clear;
end;

procedure TPdfRunner.ShowText(const Text: string);
var
  Pos, First: Integer;
  G: TPdfGlyph;
  M, T: TPdfMatrix;
  Step: Double;
begin
  if State.Font = nil then
  begin
    { Something has to be there to show the text with. }
    State.Font := Store.Font(FResources.Get('Font').Get(State.FontName));
    if State.Font = nil then Exit;
  end;
  Pos := 1;
  while Pos <= Length(Text) do
  begin
    First := Pos;
    G := State.Font.Next(Text, Pos);
    ShowFrom := First;
    ShowTill := Pos;
    M := Matrix(State.FontSize * State.Stretch, 0, 0, State.FontSize, 0, State.Rise)
      .Times(FTextMatrix).Times(State.Matrix);
    if State.Font.IsVertical then
      M := Matrix(1, 0, 0, 1, -G.MiddleX, -G.MiddleY).Times(M);
    if IsVisible then
      DrawGlyph(G, M);
    T := UnitMatrix;
    if State.Font.IsVertical then
    begin
      Step := G.Down * State.FontSize + State.CharSpace;
      if G.IsWordSpace then
        Step := Step + State.WordSpace;
      T.F := Step;
    end
    else
    begin
      Step := G.Width * State.FontSize + State.CharSpace;
      if G.IsWordSpace then
        Step := Step + State.WordSpace;
      T.E := Step * State.Stretch;
    end;
    FTextMatrix := T.Times(FTextMatrix);
  end;
end;

procedure TPdfRunner.RunGlyph(Glyph: TPdfGlyph; const M: TPdfMatrix);
var
  Font: TPdfFont;
  Res: TPdfObj;
  OldText, OldLine: TPdfMatrix;
  Kept: TPdfPath;
  OldIndex: Integer;
begin
  if (Glyph.Proc = nil) or (FDepth > 12) then Exit;
  Font := State.Font;
  Push;
  OldText := FTextMatrix;
  OldLine := FLineMatrix;
  OldIndex := ShowIndex;
  Kept := Path;
  Path := Default(TPdfPath);
  try
    State.Matrix := Font.Matrix.Times(M);
    Res := Font.Dict.Get('Resources');
    if not Res.IsDict then
      Res := FResources;
    { The line of the page does not count within the glyph. }
    State.Pen := Default(TPdfPen);
    State.Pen.Width := 1;
    State.Pen.Miter := 10;
    State.TextMode := 0;
    State.CharSpace := 0;
    State.WordSpace := 0;
    State.Stretch := 1;
    State.Rise := 0;
    State.Stroke := State.Fill;
    Inc(FormDepth);
    Run(Glyph.Proc.Owner.Decode(Glyph.Proc), Res);
    Dec(FormDepth);
  finally
    Pop;
    Path := Kept;
    FTextMatrix := OldText;
    FLineMatrix := OldLine;
    ShowIndex := OldIndex;
  end;
end;

procedure TPdfRunner.RunForm(Form: TPdfObj);
var
  M, Box, Res: TPdfObj;
  OldBase, OldText, OldLine: TPdfMatrix;
  I: Integer;
  Kept: TPdfPath;
begin
  { A form must not lead back to itself. }
  for I := 0 to High(FFormStack) do
    if FFormStack[I] = Form then Exit;
  SetLength(FFormStack, Length(FFormStack) + 1);
  FFormStack[High(FFormStack)] := Form;
  Push;
  OldBase := BaseMatrix;
  OldText := FTextMatrix;
  OldLine := FLineMatrix;
  Kept := Path;
  Path := Default(TPdfPath);
  try
    M := Form.Get('Matrix');
    if M.Count = 6 then
      State.Matrix := Matrix(M[0].Num, M[1].Num, M[2].Num, M[3].Num, M[4].Num, M[5].Num)
        .Times(State.Matrix);
    BaseMatrix := State.Matrix;
    Box := Form.Get('BBox');
    if Box.Count = 4 then
    begin
      Path.Rect(Box[0].Num, Box[1].Num, Box[2].Num - Box[0].Num, Box[3].Num - Box[1].Num);
      ClipPath(False);
      Path.Clear;
    end;
    Res := Form.Get('Resources');
    if not Res.IsDict then
      Res := FResources;
    Inc(FormDepth);
    Run(Form.Owner.Decode(Form), Res);
    Dec(FormDepth);
  finally
    Pop;
    Path := Kept;
    BaseMatrix := OldBase;
    FTextMatrix := OldText;
    FLineMatrix := OldLine;
    SetLength(FFormStack, Length(FFormStack) - 1);
  end;
end;

procedure TPdfRunner.RunObject(const Name: string);
var
  X: TPdfObj;
  Kind: string;
begin
  X := FResources.Get('XObject').Get(Name);
  if (X.Kind <> pkStream) or not IsVisible then Exit;
  if X.Has('OC') and not ShowsHidden and Store.IsHidden(X.Get('OC')) then Exit;
  Kind := X.Get('Subtype').Str;
  if Kind = 'Image' then
    DrawPicture(X, False)
  else if (Kind = 'Form') or X.Has('BBox') then
    DrawForm(X);
end;

procedure TPdfRunner.BeginMark(const Tag: string; Info: TPdfObj);
var
  Hides: Boolean;
begin
  if Info.Kind = pkName then
    Info := FResources.Get('Properties').Get(Info.Str);
  Hides := (Tag = 'OC') and Store.IsHidden(Info);
  if FMarkCount = Length(FMarks) then
    SetLength(FMarks, FMarkCount * 2 + 8);
  FMarks[FMarkCount] := Hides;
  Inc(FMarkCount);
  if Hides then
    Inc(FHiddenDepth);
  MarkBegins(Tag, Info);
end;

procedure TPdfRunner.EndMark;
begin
  if FMarkCount = 0 then Exit;
  Dec(FMarkCount);
  if FMarks[FMarkCount] then
    Dec(FHiddenDepth);
  MarkEnds;
end;

procedure TPdfRunner.InlinePicture(Lexer: TPdfLexer);
var
  Stream, Obj: TPdfObj;
  Word, Key, Filter: string;
  First, Last, Size, W, H, N, Bits, I: Integer;
  Data, Bytes: TBytes;
  Space: TPdfColorSpace;

  function IsSpace(B: Byte): Boolean; inline;
  begin
    Result := B in [0, 9, 10, 12, 13, 32];
  end;

  { Whether what follows looks like contents and not like a picture }
  function LooksLikeText(At: Integer): Boolean;
  var
    K: Integer;
  begin
    for K := At to Min(At + 12, Length(Data)) - 1 do
      if (Data[K] > 127) or (Data[K] < 32) and not IsSpace(Data[K]) then Exit(False);
    Result := True;
  end;

begin
  Data := FData;
  Stream := FTemp.NewStream(nil);
  Key := '';
  repeat
    Obj := Lexer.Read(Word);
    if Obj = nil then
    begin
      if (Word = 'ID') or (Lexer.Pos >= Length(Data)) then Break;
      if Word = 'EI' then Exit;
      Continue;
    end;
    if Key = '' then
      Key := Obj.Str
    else
    begin
      Stream.Put(Key, Obj);
      Key := '';
    end;
  until False;
  First := Lexer.Pos;
  if (First < Length(Data)) and IsSpace(Data[First]) then
    Inc(First);
  if (First < Length(Data)) and (Data[First - 1] = 13) and (Data[First] = 10) then
    Inc(First);
  Obj := Stream.Get('Filter', 'F');
  if Obj.Kind = pkArray then
    Obj := Obj.At(0);
  Filter := Obj.Str;
  W := Stream.Get('Width', 'W').AsInt;
  H := Stream.Get('Height', 'H').AsInt;
  Last := First;
  if Filter = '' then
  begin
    { Without a filter the size is known. }
    N := 1;
    Bits := Stream.Get('BitsPerComponent', 'BPC').AsInt(8);
    if Stream.Get('ImageMask', 'IM').AsBool then
      Bits := 1
    else if not Stream.Get('ColorSpace', 'CS').IsNull then
    begin
      Space := LoadColorSpace(Stream.Get('ColorSpace', 'CS'), FResources);
      N := Max(1, Space.Count);
      Space.Free;
    end;
    Last := Min(Int64(First) + (Int64(W) * N * Bits + 7) div 8 * H, Length(Data));
    if Last < First then
      Last := First;
  end;
  Size := -1;
  I := Last;
  while I + 1 < Length(Data) do
  begin
    if (Data[I] = Ord('E')) and (Data[I + 1] = Ord('I')) and
      ((I + 2 >= Length(Data)) or IsSpace(Data[I + 2])) and
      ((I = First) or IsSpace(Data[I - 1]) or (Filter <> '')) and LooksLikeText(I + 2) then
    begin
      Size := I - First;
      Break;
    end;
    Inc(I);
  end;
  if Size < 0 then
  begin
    Size := Length(Data) - First;
    Lexer.Pos := Length(Data);
  end
  else
    Lexer.Pos := I + 2;
  Bytes := Copy(Data, First, Size);
  Stream.SetData(Bytes, False);
  if (Stream.Raw('Filter') = nil) and Stream.Has('F') then
    Stream.Put('Filter', Stream.Get('F'));
  if Stream.Has('DP') then
    Stream.Put('DecodeParms', Stream.Get('DP'));
  if IsVisible then
    DrawPicture(Stream, True);
end;

procedure TPdfRunner.RunOperator(const Op: string);
var
  X, Y, X2, Y2, X3, Y3, W, H: Double;
  M: TPdfMatrix;
  I: Integer;
  List: TPdfObj;

  procedure At(Index: Integer; out PX, PY: Double);
  begin
    PX := Num(Index);
    PY := Num(Index + 1);
  end;

  procedure NextLine(DX, DY: Double);
  begin
    FLineMatrix := Matrix(1, 0, 0, 1, DX, DY).Times(FLineMatrix);
    FTextMatrix := FLineMatrix;
  end;

begin
  case Op[1] of
    'a'..'z', 'A'..'Z', '''', '"': ;
  else
    Exit;
  end;
  if Length(Op) = 1 then
  begin
    case Op[1] of
      'q': Push;
      'Q': Pop;
      'm':
        begin
          At(0, X, Y);
          Path.Move(X, Y);
        end;
      'l':
        begin
          At(0, X, Y);
          Path.Line(X, Y);
        end;
      'c':
        begin
          At(0, X, Y);
          At(2, X2, Y2);
          At(4, X3, Y3);
          Path.Curve(X, Y, X2, Y2, X3, Y3);
        end;
      'v':
        begin
          At(0, X2, Y2);
          At(2, X3, Y3);
          Path.Curve(Path.LastX, Path.LastY, X2, Y2, X3, Y3);
        end;
      'y':
        begin
          At(0, X, Y);
          At(2, X3, Y3);
          Path.Curve(X, Y, X3, Y3, X3, Y3);
        end;
      'h': Path.Close;
      'n': EndPath;
      'W': FPathClip := 0;
      'f', 'F':
        begin
          if IsVisible then
            FillPath(False);
          EndPath;
        end;
      'S', 's':
        begin
          if Op = 's' then
            Path.Close;
          if IsVisible then
            StrokePath;
          EndPath;
        end;
      'B', 'b':
        begin
          if Op = 'b' then
            Path.Close;
          if IsVisible then
          begin
            FillPath(False);
            StrokePath;
          end;
          EndPath;
        end;
      'w': State.Pen.Width := Abs(Num(0));
      'J': State.Pen.Cap := Whole(0);
      'j': State.Pen.Join := Whole(0);
      'M': State.Pen.Miter := Num(0);
      'd':
        begin
          List := Obj(0);
          SetLength(State.Pen.Dash, 0);
          SetLength(State.Pen.Dash, List.Count);
          for I := 0 to List.Count - 1 do
            State.Pen.Dash[I] := Max(List[I].Num, 0);
          State.Pen.Phase := Num(1);
        end;
      'g':
        begin
          SetDevice(State.Fill, 'DeviceGray');
          SetInks(State.Fill);
        end;
      'G':
        begin
          SetDevice(State.Stroke, 'DeviceGray');
          SetInks(State.Stroke);
        end;
      'k':
        begin
          SetDevice(State.Fill, 'DeviceCMYK');
          SetInks(State.Fill);
        end;
      'K':
        begin
          SetDevice(State.Stroke, 'DeviceCMYK');
          SetInks(State.Stroke);
        end;
      '''':
        begin
          NextLine(0, -State.Leading);
          ShowIndex := -1;
          ShowText(Obj(0).Str);
        end;
      '"':
        begin
          State.WordSpace := Num(0);
          State.CharSpace := Num(1);
          NextLine(0, -State.Leading);
          ShowIndex := -1;
          ShowText(Obj(2).Str);
        end;
    end;
    Exit;
  end;
  if Op = 'cm' then
  begin
    M := Matrix(Num(0), Num(1), Num(2), Num(3), Num(4), Num(5));
    State.Matrix := M.Times(State.Matrix);
  end
  else if Op = 're' then
  begin
    At(0, X, Y);
    At(2, W, H);
    Path.Rect(X, Y, W, H);
  end
  else if Op = 'Td' then
    NextLine(Num(0), Num(1))
  else if Op = 'TD' then
  begin
    State.Leading := -Num(1);
    NextLine(Num(0), Num(1));
  end
  else if Op = 'Tm' then
  begin
    FLineMatrix := Matrix(Num(0), Num(1), Num(2), Num(3), Num(4), Num(5));
    FTextMatrix := FLineMatrix;
  end
  else if Op = 'T*' then
    NextLine(0, -State.Leading)
  else if Op = 'Tj' then
  begin
    ShowIndex := -1;
    ShowText(Obj(0).Str);
  end
  else if Op = 'TJ' then
  begin
    List := Obj(0);
    for I := 0 to List.Count - 1 do
      if List[I].Kind = pkString then
      begin
        ShowIndex := I;
        ShowText(List[I].Str);
      end
      else
      begin
        X := -List[I].Num / 1000 * State.FontSize;
        if (State.Font <> nil) and State.Font.IsVertical then
          FTextMatrix := Matrix(1, 0, 0, 1, 0, X).Times(FTextMatrix)
        else
          FTextMatrix := Matrix(1, 0, 0, 1, X * State.Stretch, 0).Times(FTextMatrix);
      end;
    ShowIndex := -1;
  end
  else if Op = 'Tf' then
    SetFont(FResources.Get('Font').Get(Obj(0).Str), Obj(0).Str, Num(1))
  else if Op = 'BT' then
  begin
    FTextMatrix := UnitMatrix;
    FLineMatrix := UnitMatrix;
    BeginText;
  end
  else if Op = 'ET' then
    EndText
  else if Op = 'Tc' then
    State.CharSpace := Num(0)
  else if Op = 'Tw' then
    State.WordSpace := Num(0)
  else if Op = 'Tz' then
    State.Stretch := Num(0) / 100
  else if Op = 'TL' then
    State.Leading := Num(0)
  else if Op = 'Tr' then
    State.TextMode := Whole(0)
  else if Op = 'Ts' then
    State.Rise := Num(0)
  else if Op = 'Do' then
    RunObject(Obj(0).Str)
  else if Op = 'gs' then
    SetGraphics(FResources.Get('ExtGState').Get(Obj(0).Str))
  else if Op = 'rg' then
  begin
    SetDevice(State.Fill, 'DeviceRGB');
    SetInks(State.Fill);
  end
  else if Op = 'RG' then
  begin
    SetDevice(State.Stroke, 'DeviceRGB');
    SetInks(State.Stroke);
  end
  else if Op = 'cs' then
    SetColor(State.Fill, Store.Space(Obj(0), FResources))
  else if Op = 'CS' then
    SetColor(State.Stroke, Store.Space(Obj(0), FResources))
  else if (Op = 'sc') or (Op = 'scn') then
    SetInks(State.Fill)
  else if (Op = 'SC') or (Op = 'SCN') then
    SetInks(State.Stroke)
  else if (Op = 'f*') then
  begin
    if IsVisible then
      FillPath(True);
    EndPath;
  end
  else if (Op = 'B*') or (Op = 'b*') then
  begin
    if Op = 'b*' then
      Path.Close;
    if IsVisible then
    begin
      FillPath(True);
      StrokePath;
    end;
    EndPath;
  end
  else if Op = 'W*' then
    FPathClip := 1
  else if Op = 'sh' then
  begin
    if IsVisible then
      DrawShading(FResources.Get('Shading').Get(Obj(0).Str));
  end
  else if Op = 'BMC' then
    BeginMark(Obj(0).Str, FTemp.Null)
  else if Op = 'BDC' then
    BeginMark(Obj(0).Str, Obj(1))
  else if Op = 'EMC' then
    EndMark;
end;

end.
