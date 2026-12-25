{ Shows a Markdown document as a page and lets it be edited there. What the keys and commands do
  to the document is in Office.Markdown.Edit. }
unit Office.MarkdownView;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, Math, StrUtils, SysUtils, Types, Vcl.Graphics, Vcl.Controls, Vcl.StdCtrls,
  Vcl.ExtCtrls, Vcl.Menus, Vcl.VectorGraphics, Office.Markdown.Types, Office.Markdown.Blocks,
  Office.Markdown.Edit, Office.Markdown.Layout, Office.Ui;

type
  TMdLinkEvent = procedure(Sender: TObject; const Link: string) of object;
  { A picture or a formula was double-clicked. }
  TMdThingEvent = procedure(Sender: TObject; const Place: TMdPlace) of object;

  TOfficeMarkdownView = class(TCustomControl)
  private
    FBlink: TTimer;
    FBlinkOn: Boolean;
    FBoxes: TList;
    FClicks: Integer;
    FContentHeight: Double;
    FDirectory: string;
    FDirty: Boolean;
    FEditor: TMdEditor;
    FLastClick: QWord;
    FLastPoint: TPoint;
    FLayout: TMdLayout;
    FOutsideColor: TColor;
    { Pictures by their address. One that cannot be shown is nil. }
    FPictures: TStringList;
    FPlaceholder: string;
    FPlacedRoom: Double;
    FPlacing: Boolean;
    FReadOnly: Boolean;
    FScale: Double;
    FScroll: Double;
    FScrollBar: TScrollBar;
    FSelecting: Boolean;
    { Where the caret goes to when it moves up and down }
    FWantedX: Double;
    FHasWantedX: Boolean;
    FOnChange, FOnZoom: TNotifyEvent;
    FOnLink: TMdLinkEvent;
    FOnThing: TMdThingEvent;
    procedure BlinkTimer(Sender: TObject);
    procedure ClearBoxes;
    procedure ClearPictures;
    procedure EditorChanged(Sender: TObject);
    function FindPicture(const Source: string): TPicture;
    function FindLine(const Place: TMdPlace; out Box: TMdBox; out Line: Integer): Boolean;
    function LineAt(X, Y: Double; out Box: TMdBox): Integer;
    procedure MoveLines(Count: Double; Selecting: Boolean);
    function PageLeft: Double;
    function PageWidth: Double;
    function PagePadding: Double;
    function PieceAt(X, Y: Integer; out Piece: TMdPiece): Boolean;
    procedure PlaceBoxes;
    procedure ScrollBarChanged(Sender: TObject);
    procedure SetDirectory(const Value: string);
    procedure SetScale(Value: Double);
    procedure SetScroll(Value: Double);
    procedure ShowCaret;
    function TaskAt(X, Y: Integer): TMdNode;
    function ToPageX(X: Double): Double;
    function ToPageY(Y: Double): Double;
    function RoomWidth: Integer;
    procedure DrawSelection(Canvas: TVectorCanvas; Box: TMdBox; const Line: TMdLine);
  protected
    procedure DoEnter; override;
    procedure DoExit; override;
    function DoMouseWheel(Shift: TShiftState; WheelDelta: Integer; MousePos: TPoint): Boolean; override;
    procedure FontChanged; override;
    procedure KeyDown(var Key: Word; Shift: TShiftState); override;
    procedure MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure MouseMove(Shift: TShiftState; X, Y: Integer); override;
    procedure MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure Paint; override;
    procedure Resize; override;
    procedure TextComposition(const S: string); override;
    procedure TextInput(const S: string); override;
    function TextInputRect(out R: TRect): Boolean; override;
    function WantsKey(Key: Word; Shift: TShiftState): Boolean; override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    procedure Load(const Text: string);
    procedure LoadFromFile(const FileName: string);
    { Writes to a file next to it first, so that the old one stays when this fails }
    procedure SaveToFile(const FileName: string);
    procedure CopyToClipboard;
    procedure CutToClipboard;
    procedure PasteFromClipboard;
    { As text, without what its signs mean }
    procedure PastePlain;
    function PlaceAt(X, Y: Integer): TMdPlace;
    { Where the caret would stand, on the control }
    function CaretRect(const Place: TMdPlace): TRect;
    { Brings a block to the top }
    procedure ScrollToLeaf(Leaf: Integer);
    { Draws the page on any canvas }
    procedure Draw(ACanvas: TVectorCanvas; AWidth, AHeight: Double);
    procedure Zoom(Factor: Double);
    { The place of the thing before or behind the caret, for a command that changes it }
    function FindThing(out Place: TMdPlace; Kind: TMdSpanKind): Boolean;
    property Editor: TMdEditor read FEditor;
    { Pictures of the document are looked for here. }
    property Directory: string read FDirectory write SetDirectory;
    property Scale: Double read FScale write SetScale;
    property Scroll: Double read FScroll write SetScroll;
    property ContentHeight: Double read FContentHeight;
  published
    property Align;
    property Anchors;
    property Enabled;
    property Font;
    { Gives the page round corners and a thin frame. This is the color around them. }
    property OutsideColor: TColor read FOutsideColor write FOutsideColor default clNone;
    { What an empty document shows }
    property Placeholder: string read FPlaceholder write FPlaceholder;
    property PopupMenu;
    property ReadOnly: Boolean read FReadOnly write FReadOnly default False;
    property TabOrder;
    property TabStop default True;
    property Visible;
    { The document, or what is selected in it, has changed }
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
    property OnEnter;
    property OnExit;
    property OnKeyDown;
    { A link was clicked with Command }
    property OnLink: TMdLinkEvent read FOnLink write FOnLink;
    property OnThing: TMdThingEvent read FOnThing write FOnThing;
    property OnZoom: TNotifyEvent read FOnZoom write FOnZoom;
  end;

{ Whether a text has signs of Markdown that mean something }
function LooksLikeMarkdown(const Text: string): Boolean;

{ One block, for others that show text in this notation }
procedure DrawMdShape(Canvas: TVectorCanvas; Box: TMdBox; const Shape: TMdShape);
procedure DrawMdLine(Canvas: TVectorCanvas; Layout: TMdLayout; Box: TMdBox;
  const Line: TMdLine);

implementation

uses
  System.UITypes, Vcl.Clipbrd, Vcl.Imaging.pngimage, Vcl.Imaging.jpeg, Office.Markdown.Inline;

const
  PageMax = 860;
  PageTop = 40;
  PageBottom = 120;
  SelectionColor = TColor($F2C9C5);
  QuietSelection = TColor($E6E2E0);
  MaxPictureFile = 20 * 1024 * 1024;
  MaxPixels = 60000000;

function LooksLikeMarkdown(const Text: string): Boolean;
var
  Root: TMdNode;
  I, J: Integer;
begin
  Result := False;
  Root := ParseMarkdown(Text);
  try
    for I := 0 to Root.Count - 1 do
    begin
      if Root[I].Kind = nkHtml then
        Exit(False);
      if Root[I].Kind <> nkParagraph then
        Result := True;
      for J := 0 to High(Root[I].Spans) do
        with Root[I].Spans[J] do
          if (Kind in [skImage, skMath, skFootnote]) or (Marks <> []) or
            (IsLink and (Link <> Text)) then
            Result := True;
    end;
  finally
    Root.Free;
  end;
end;

constructor TOfficeMarkdownView.Create(AOwner: TComponent);
begin
  FEditor := TMdEditor.Create;
  FLayout := TMdLayout.Create;
  FBoxes := TList.Create;
  FPictures := TStringList.Create;
  FPictures.CaseSensitive := True;
  FScale := 1;
  FOutsideColor := clNone;
  FDirty := True;
  inherited Create(AOwner);
  FLayout.OnPicture := FindPicture;
  FEditor.OnChange := EditorChanged;
  TabStop := True;
  Width := 600;
  Height := 400;
  Cursor := crIBeam;
  FScrollBar := TScrollBar.Create(Self);
  FScrollBar.Kind := sbVertical;
  FScrollBar.Align := alRight;
  FScrollBar.Visible := False;
  FScrollBar.SmallChange := 40;
  FScrollBar.OnChange := ScrollBarChanged;
  FScrollBar.Cursor := crArrow;
  InsertInternal(FScrollBar);
  FBlink := TTimer.Create(Self);
  FBlink.Interval := 530;
  FBlink.Enabled := False;
  FBlink.OnTimer := BlinkTimer;
end;

destructor TOfficeMarkdownView.Destroy;
begin
  FEditor.OnChange := nil;
  ClearBoxes;
  inherited Destroy;
  FBoxes.Free;
  ClearPictures;
  FPictures.Free;
  FLayout.Free;
  FEditor.Free;
end;

{ Files }

procedure TOfficeMarkdownView.Load(const Text: string);
begin
  FLayout.Typing := Default(TMdTyping);
  FScroll := 0;
  FEditor.Load(Text);
end;

procedure TOfficeMarkdownView.LoadFromFile(const FileName: string);
var
  Stream: TFileStream;
  Text: string;
begin
  Text := '';
  Stream := TFileStream.Create(FileName, fmOpenRead or fmShareDenyNone);
  try
    SetLength(Text, Stream.Size);
    if Text <> '' then
      Stream.ReadBuffer(Text[1], Length(Text));
  finally
    Stream.Free;
  end;
  Directory := ExtractFilePath(ExpandFileName(FileName));
  Load(Text);
end;

procedure TOfficeMarkdownView.SaveToFile(const FileName: string);
var
  Stream: TFileStream;
  Text, Fresh: string;
begin
  Text := FEditor.Save;
  Fresh := FileName + '.new';
  try
    Stream := TFileStream.Create(Fresh, fmCreate);
    try
      if Text <> '' then
        Stream.WriteBuffer(Text[1], Length(Text));
    finally
      Stream.Free;
    end;
    if not RenameFile(Fresh, FileName) then
      raise EInOutError.CreateFmt('%s: %s', [FileName, SysErrorMessage(GetLastOSError)]);
  except
    SysUtils.DeleteFile(Fresh);
    raise;
  end;
  Directory := ExtractFilePath(ExpandFileName(FileName));
  FEditor.MarkSaved;
end;

procedure TOfficeMarkdownView.SetDirectory(const Value: string);
begin
  if Value = FDirectory then
    Exit;
  FDirectory := Value;
  ClearPictures;
  ClearBoxes;
  FDirty := True;
  Invalidate;
end;

procedure TOfficeMarkdownView.ClearPictures;
var
  I: Integer;
begin
  for I := 0 to FPictures.Count - 1 do
    FPictures.Objects[I].Free;
  FPictures.Clear;
end;

{ Only from files: a picture from the internet would tell its server who reads the document. }
function TOfficeMarkdownView.FindPicture(const Source: string): TPicture;
var
  FileName: string;
  I: Integer;
  Stream: TFileStream;
  Head: array[0..23] of Byte;
  IsFine: Boolean;
begin
  I := FPictures.IndexOf(Source);
  if I >= 0 then
    Exit(TPicture(FPictures.Objects[I]));
  Result := nil;
  if (Source <> '') and (Pos(':', Source) = 0) and not StartsStr('//', Source) then
  begin
    FileName := StringReplace(Source, '%20', ' ', [rfReplaceAll]);
    if FileName[1] <> '/' then
      FileName := ExpandFileName(FDirectory + FileName);
    if ((FDirectory <> '') or (FileName[1] = '/')) and FileExists(FileName) and
      (Pos(LowerCase(ExtractFileExt(FileName)) + ';', '.png;.jpg;.jpeg;.bmp;') > 0) then
      try
        Stream := TFileStream.Create(FileName, fmOpenRead or fmShareDenyNone);
        try
          IsFine := Stream.Size <= MaxPictureFile;
          { A small file can have a picture that needs all of the memory. }
          if IsFine and SameText(ExtractFileExt(FileName), '.png') then
            IsFine := (Stream.Read(Head, SizeOf(Head)) = SizeOf(Head)) and
              (Int64(BEtoN(PLongWord(@Head[16])^)) * BEtoN(PLongWord(@Head[20])^) <= MaxPixels);
        finally
          Stream.Free;
        end;
        if IsFine then
        begin
          Result := TPicture.Create;
          Result.LoadFromFile(FileName);
          if (Result.Width <= 0) or (Result.Height <= 0) then
            FreeAndNil(Result);
        end;
      except
        { It is not a picture, whatever its name says. }
        on Exception do
          FreeAndNil(Result);
      end;
  end;
  FPictures.AddObject(Source, Result);
end;

{ The places on the page }

procedure TOfficeMarkdownView.ClearBoxes;
var
  I: Integer;
begin
  for I := 0 to FBoxes.Count - 1 do
    TMdBox(FBoxes[I]).Free;
  FBoxes.Clear;
end;

function TOfficeMarkdownView.RoomWidth: Integer;
begin
  Result := ClientWidth;
  if (FScrollBar <> nil) and FScrollBar.Visible then
    Dec(Result, FScrollBar.Width);
  Result := Max(60, Result);
end;

function TOfficeMarkdownView.PageWidth: Double;
begin
  Result := Min(PageMax, RoomWidth / FScale);
end;

function TOfficeMarkdownView.PagePadding: Double;
begin
  Result := 72;
  if PageWidth < 640 then
    Result := 28;
end;

function TOfficeMarkdownView.PageLeft: Double;
begin
  Result := (RoomWidth / FScale - PageWidth) / 2;
end;

function TOfficeMarkdownView.ToPageX(X: Double): Double;
begin
  Result := X / FScale - PageLeft - PagePadding;
end;

function TOfficeMarkdownView.ToPageY(Y: Double): Double;
begin
  Result := (Y + FScroll) / FScale - PageTop;
end;

{ Blocks that did not change keep their boxes. }
procedure TOfficeMarkdownView.PlaceBoxes;
var
  Old: TList;
  Root: TMdNode;
  Room, Y, Margin: Double;
  I, First, Behind, Turn: Integer;
  Box: TMdBox;

  function Fits(Box: TMdBox; Node: TMdNode): Boolean;
  begin
    Result := (Box <> nil) and (Box.Stamp = Node.Stamp) and
      (Box.FollowsNote = FollowsNote(Node));
  end;

  procedure Place(Turn: Integer);
  var
    I: Integer;
    Needs: Boolean;
  begin
    if (Turn = 1) or (Abs(PageWidth - 2 * PagePadding - FPlacedRoom) > 0.01) then
    begin
      Room := PageWidth - 2 * PagePadding;
      if Abs(Room - FPlacedRoom) > 0.01 then
        ClearBoxes;
      FPlacedRoom := Room;
    end;
    Old := FBoxes;
    FBoxes := TList.Create;
    FBoxes.Count := Root.Count;
    First := 0;
    while (First < Old.Count) and (First < Root.Count) and Fits(TMdBox(Old[First]), Root[First]) do
    begin
      FBoxes[First] := Old[First];
      Inc(First);
    end;
    Behind := 0;
    while (Behind < Old.Count - First) and (Behind < Root.Count - First) and
      Fits(TMdBox(Old[Old.Count - 1 - Behind]), Root[Root.Count - 1 - Behind]) do
    begin
      FBoxes[Root.Count - 1 - Behind] := Old[Old.Count - 1 - Behind];
      Inc(Behind);
    end;
    for I := First to Old.Count - 1 - Behind do
      TMdBox(Old[I]).Free;
    Old.Free;
    for I := First to Root.Count - 1 - Behind do
      FBoxes[I] := FLayout.Place(Root[I], Room);
    Y := 0;
    Margin := 0;
    for I := 0 to FBoxes.Count - 1 do
    begin
      Box := TMdBox(FBoxes[I]);
      if I > 0 then
        Y := Y + Max(Margin, Box.MarginTop);
      Box.Top := Y;
      Y := Y + Box.Height;
      Margin := Box.MarginBottom;
    end;
    FContentHeight := Y + PageTop + PageBottom;
    Needs := FContentHeight * FScale > ClientHeight;
    if Needs <> FScrollBar.Visible then
    begin
      FScrollBar.Visible := Needs;
      if Turn < 3 then
        Place(Turn + 1);
    end;
  end;

begin
  if not FDirty or FPlacing or (FScrollBar = nil) or (csDestroying in ComponentState) then
    Exit;
  FPlacing := True;
  try
    FDirty := False;
    Root := FEditor.Root;
    Room := PageWidth - 2 * PagePadding;
    Turn := 1;
    Place(Turn);
    I := Ceil(FContentHeight * FScale);
    FScrollBar.PageSize := 0;
    FScrollBar.Max := Max(0, I - 1);
    FScrollBar.PageSize := Max(1, ClientHeight);
    FScrollBar.LargeChange := Max(1, ClientHeight - 60);
    FScroll := EnsureRange(FScroll, 0, Max(0, I - ClientHeight));
    FScrollBar.Position := Round(FScroll);
  finally
    FPlacing := False;
  end;
end;

procedure TOfficeMarkdownView.SetScroll(Value: Double);
begin
  PlaceBoxes;
  Value := EnsureRange(Value, 0, Max(0, FContentHeight * FScale - ClientHeight));
  if Value = FScroll then
    Exit;
  FScroll := Value;
  FPlacing := True;
  FScrollBar.Position := Round(Value);
  FPlacing := False;
  Invalidate;
end;

procedure TOfficeMarkdownView.ScrollBarChanged(Sender: TObject);
begin
  if FPlacing then
    Exit;
  FScroll := FScrollBar.Position;
  Invalidate;
end;

procedure TOfficeMarkdownView.SetScale(Value: Double);
var
  Middle: Double;
begin
  Value := EnsureRange(Value, 0.5, 3);
  if Value = FScale then
    Exit;
  Middle := FScroll / FScale;
  FScale := Value;
  FScroll := Middle * Value;
  FDirty := True;
  Invalidate;
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TOfficeMarkdownView.Zoom(Factor: Double);
begin
  Scale := FScale * Factor;
end;

{ The line with a place of the text. Between two lines it is in the lower one. }
function TOfficeMarkdownView.FindLine(const Place: TMdPlace; out Box: TMdBox;
  out Line: Integer): Boolean;
var
  I: Integer;
  Leaf: TMdNode;
begin
  PlaceBoxes;
  Result := False;
  Line := -1;
  Leaf := FEditor.Leaves[Place.Leaf];
  Box := TMdBox(FBoxes[FEditor.TopIndex(Place.Leaf)]);
  for I := 0 to Box.LineCount - 1 do
    if (Box.Lines[I].Leaf = Leaf) and ((Line < 0) or (Box.Lines[I].First <= Place.Offset)) then
    begin
      Line := I;
      Result := True;
    end;
end;

function TOfficeMarkdownView.CaretRect(const Place: TMdPlace): TRect;
var
  Box: TMdBox;
  Shown: TMdLine;
  Line, I: Integer;
  X, Top, Size, Baseline: Double;
begin
  Result := Rect(0, 0, 0, 0);
  if not FindLine(Place, Box, Line) then
    Exit;
  Shown := Box.Lines[Line];
  X := FLayout.XOf(Shown, Place.Offset);
  if FLayout.Typing.Text <> '' then
    for I := 0 to High(Shown.Pieces) do
      if Shown.Pieces[I].IsTyping then
        X := Shown.Pieces[I].X + Shown.Pieces[I].Width;
  { As high as the letters }
  Size := Shown.Height * 0.62;
  Baseline := Shown.Top + Shown.Height * 0.7;
  for I := 0 to High(Shown.Pieces) do
    if Shown.Pieces[I].Kind <> pkPicture then
    begin
      Size := Shown.Pieces[I].FontSize;
      Baseline := Shown.Pieces[I].Baseline;
      if Shown.Pieces[I].First + Shown.Pieces[I].Size >= Place.Offset then
        Break;
    end;
  Top := Box.Top + Baseline - Size * 0.98 + PageTop;
  Result := Bounds(Round((X + PageLeft + PagePadding) * FScale), Round(Top * FScale - FScroll),
    2, Round(Size * 1.25 * FScale));
end;

{ The line at a place, or the closest one. X and Y are on the page. }
function TOfficeMarkdownView.LineAt(X, Y: Double; out Box: TMdBox): Integer;
var
  I, First, Last, Middle: Integer;
  Far, Best, Side: Double;
  Below: Boolean;
begin
  PlaceBoxes;
  Box := nil;
  Result := -1;
  { The last box that begins above }
  First := 0;
  Last := FBoxes.Count - 1;
  while First < Last do
  begin
    Middle := (First + Last + 1) div 2;
    if TMdBox(FBoxes[Middle]).Top <= Y then
      First := Middle
    else
      Last := Middle - 1;
  end;
  Best := MaxDouble;
  for Below := False to True do
  begin
    I := First + Ord(Below);
    if I >= FBoxes.Count then
      Break;
    with TMdBox(FBoxes[I]) do
      for Middle := 0 to LineCount - 1 do
        if Lines[Middle].Leaf <> nil then
        begin
          Far := Max(Top + Lines[Middle].Top - Y, Y - Top - Lines[Middle].Top -
            Lines[Middle].Height);
          Side := Max(Lines[Middle].X - X, X - Lines[Middle].X - Lines[Middle].Room);
          Far := Max(0, Far) * 1000 + Max(0, Side);
          { The one beside it in another cell is closer than the one above. }
          if Far < Best then
          begin
            Best := Far;
            Box := TMdBox(FBoxes[I]);
            Result := Middle;
          end;
        end;
  end;
end;

function TOfficeMarkdownView.PlaceAt(X, Y: Integer): TMdPlace;
var
  Box: TMdBox;
  Line: Integer;
begin
  Result := MdPlace(0, 0);
  Line := LineAt(ToPageX(X), ToPageY(Y), Box);
  if Line < 0 then
    Exit;
  Result.Leaf := FEditor.IndexOfLeaf(Box.Lines[Line].Leaf);
  Result.Offset := FLayout.OffsetAt(Box.Lines[Line], ToPageX(X));
end;

function TOfficeMarkdownView.PieceAt(X, Y: Integer; out Piece: TMdPiece): Boolean;
var
  Box: TMdBox;
  Line, I: Integer;
  PageX, PageY: Double;
begin
  Result := False;
  PageX := ToPageX(X);
  PageY := ToPageY(Y);
  Line := LineAt(PageX, PageY, Box);
  if (Line < 0) or (PageY < Box.Top + Box.Lines[Line].Top) or
    (PageY > Box.Top + Box.Lines[Line].Top + Box.Lines[Line].Height) then
    Exit;
  for I := 0 to High(Box.Lines[Line].Pieces) do
    with Box.Lines[Line].Pieces[I] do
      if (PageX >= X) and (PageX < X + Width) then
      begin
        Piece := Box.Lines[Line].Pieces[I];
        Exit(True);
      end;
end;

{ The text of the task whose box is there }
function TOfficeMarkdownView.TaskAt(X, Y: Integer): TMdNode;
var
  I, J: Integer;
  PageX, PageY: Double;
begin
  Result := nil;
  PageX := ToPageX(X);
  PageY := ToPageY(Y);
  for I := 0 to FBoxes.Count - 1 do
    with TMdBox(FBoxes[I]) do
      if (PageY >= Top - 4) and (PageY <= Top + Height + 4) then
        for J := 0 to ShapeCount - 1 do
          if (Shapes[J].Kind = skCheck) and (PageX >= Shapes[J].X - 3) and
            (PageX <= Shapes[J].X + Shapes[J].Width + 3) and
            (PageY >= Top + Shapes[J].Y - 3) and
            (PageY <= Top + Shapes[J].Y + Shapes[J].Height + 3) then
            Exit(Shapes[J].Leaf);
end;

procedure TOfficeMarkdownView.ShowCaret;
var
  R: TRect;
begin
  R := CaretRect(FEditor.Caret);
  if ClientHeight <= 0 then
    Exit;
  if R.Top < 24 then
    Scroll := FScroll + R.Top - 24
  else if R.Bottom > ClientHeight - 32 then
    Scroll := FScroll + R.Bottom - ClientHeight + 32;
end;

procedure TOfficeMarkdownView.ScrollToLeaf(Leaf: Integer);
var
  Box: TMdBox;
  Line: Integer;
begin
  if FindLine(MdPlace(Leaf, 0), Box, Line) then
    Scroll := (Box.Top + Box.Lines[Line].Top + PageTop - 20) * FScale;
end;

{ What happens }

procedure TOfficeMarkdownView.EditorChanged(Sender: TObject);
begin
  FDirty := True;
  FBlinkOn := True;
  Invalidate;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TOfficeMarkdownView.BlinkTimer(Sender: TObject);
begin
  FBlinkOn := not FBlinkOn;
  Invalidate;
end;

procedure TOfficeMarkdownView.DoEnter;
begin
  inherited DoEnter;
  FBlinkOn := True;
  FBlink.Enabled := True;
  Invalidate;
end;

procedure TOfficeMarkdownView.DoExit;
begin
  FBlink.Enabled := False;
  FBlinkOn := False;
  Invalidate;
  inherited DoExit;
end;

procedure TOfficeMarkdownView.FontChanged;
begin
  inherited FontChanged;
  if (FLayout = nil) or (FLayout.FontName = Font.Name) then
    Exit;
  FLayout.FontName := Font.Name;
  ClearBoxes;
  FDirty := True;
end;

procedure TOfficeMarkdownView.Resize;
begin
  inherited Resize;
  FDirty := True;
  Invalidate;
end;

function TOfficeMarkdownView.DoMouseWheel(Shift: TShiftState; WheelDelta: Integer;
  MousePos: TPoint): Boolean;
begin
  if Shift * [ssCtrl, ssMeta] <> [] then
    Zoom(Exp(WheelDelta / 1200))
  else
    Scroll := FScroll - WheelDelta / 2;
  Result := True;
end;

function TOfficeMarkdownView.WantsKey(Key: Word; Shift: TShiftState): Boolean;
begin
  Result := (Key = vkReturn) or (Key = vkTab);
end;

function TOfficeMarkdownView.TextInputRect(out R: TRect): Boolean;
begin
  R := CaretRect(FEditor.Caret);
  Result := not FReadOnly;
end;

procedure TOfficeMarkdownView.TextInput(const S: string);
begin
  if FReadOnly then
    Exit;
  FLayout.Typing := Default(TMdTyping);
  FHasWantedX := False;
  FEditor.InsertText(S);
  ShowCaret;
end;

{ Hangul that is still being put together stands at the caret, but is not in the document. }
procedure TOfficeMarkdownView.TextComposition(const S: string);
begin
  if FReadOnly then
    Exit;
  if (S <> '') and FEditor.HasSelection then
    FEditor.DeleteSelection;
  if (S <> '') and (FEditor.Leaves[FEditor.Caret.Leaf].Kind = nkRule) then
    FEditor.Split;
  FLayout.Typing.Text := S;
  FLayout.Typing.Leaf := nil;
  if S <> '' then
    FLayout.Typing.Leaf := FEditor.Leaves[FEditor.Caret.Leaf];
  FLayout.Typing.Offset := FEditor.Caret.Offset;
  { The box is made anew. }
  if FBoxes.Count = FEditor.Root.Count then
    TMdBox(FBoxes[FEditor.TopIndex(FEditor.Caret.Leaf)]).Stamp := -1;
  FDirty := True;
  FBlinkOn := True;
  ShowCaret;
  Invalidate;
end;

procedure TOfficeMarkdownView.CopyToClipboard;
begin
  if FEditor.HasSelection then
    Clipboard.AsText := FEditor.SelectedText;
end;

procedure TOfficeMarkdownView.CutToClipboard;
begin
  if not FEditor.HasSelection or FReadOnly then
    Exit;
  CopyToClipboard;
  FEditor.DeleteSelection;
  ShowCaret;
end;

procedure TOfficeMarkdownView.PasteFromClipboard;
var
  Text: string;
begin
  if FReadOnly then
    Exit;
  Text := Clipboard.AsText;
  if not (FEditor.Leaves[FEditor.Caret.Leaf].Kind in PlainKinds) and not FEditor.IsClip(Text) and
    LooksLikeMarkdown(Text) then
    FEditor.PasteMarkdown(Text)
  else
    FEditor.Paste(Text);
  ShowCaret;
end;

procedure TOfficeMarkdownView.PastePlain;
begin
  if FReadOnly then
    Exit;
  FEditor.ForgetClip;
  FEditor.Paste(Clipboard.AsText);
  ShowCaret;
end;

function TOfficeMarkdownView.FindThing(out Place: TMdPlace; Kind: TMdSpanKind): Boolean;
var
  First, Last: TMdPlace;
  Span: TMdSpan;
begin
  FEditor.GetSelection(First, Last);
  Place := First;
  if FEditor.ThingAt(Place, Span) and (Span.Kind = Kind) then
    Exit(True);
  Dec(Place.Offset, Length(ThingSign));
  Result := (Place.Offset >= 0) and FEditor.ThingAt(Place, Span) and (Span.Kind = Kind);
end;

{ Up or down, as many lines or as far as a page }
procedure TOfficeMarkdownView.MoveLines(Count: Double; Selecting: Boolean);
var
  Box, Other: TMdBox;
  Line, Next: Integer;
  X, Y, Start: Double;
  Place: TMdPlace;
  Wanted: Double;
begin
  if not FindLine(FEditor.Caret, Box, Line) then
    Exit;
  X := FLayout.XOf(Box.Lines[Line], FEditor.Caret.Offset);
  if FHasWantedX then
    X := FWantedX;
  Wanted := X;
  Start := Box.Top + Box.Lines[Line].Top;
  if Abs(Count) > 1 then
    Next := LineAt(X, Start + Count, Other)
  else
  begin
    { Step by step until there is another line. A margin can be large. }
    if Count < 0 then
      Y := Start - 2
    else
      Y := Start + Box.Lines[Line].Height + 2;
    repeat
      Next := LineAt(X, Y, Other);
      if (Next >= 0) and ((Other <> Box) or (Next <> Line)) and
        ((Other.Top + Other.Lines[Next].Top + Other.Lines[Next].Height / 2 > Start +
        Box.Lines[Line].Height) = (Count > 0)) and
        ((Other.Top + Other.Lines[Next].Top + Other.Lines[Next].Height / 2 < Start) =
        (Count < 0)) then
        Break;
      Y := Y + Sign(Count) * 8;
      if (Y < -20) or (Y > FContentHeight) then
      begin
        { There is no other line: to the start or the end. }
        if Count < 0 then
          FEditor.MoveTo(FEditor.FirstPlace, Selecting)
        else if not Selecting and not FReadOnly and
          (FEditor.Root[FEditor.Root.Count - 1].Kind in PlainKinds + [nkTable, nkRule]) then
          FEditor.AddLineAtEnd
        else
          FEditor.MoveTo(FEditor.LastPlace, Selecting);
        Exit;
      end;
    until False;
  end;
  if Next < 0 then
    Exit;
  Place.Leaf := FEditor.IndexOfLeaf(Other.Lines[Next].Leaf);
  Place.Offset := FLayout.OffsetAt(Other.Lines[Next], X);
  FEditor.MoveTo(Place, Selecting);
  FWantedX := Wanted;
  FHasWantedX := True;
end;

procedure TOfficeMarkdownView.KeyDown(var Key: Word; Shift: TShiftState);
var
  Selecting, Command, Word, IsUsed, KeepsX: Boolean;
  First, Last: TMdPlace;
  Box: TMdBox;
  Line: Integer;
begin
  inherited KeyDown(Key, Shift);
  if Key = 0 then
    Exit;
  Selecting := ssShift in Shift;
  Command := Shift * [ssCtrl, ssMeta] <> [];
  { Mac: Option goes over words, and Command to the ends. Elsewhere Ctrl goes over words. }
  Word := (ssAlt in Shift) {$ifndef DARWIN} or Command {$endif};
  IsUsed := True;
  KeepsX := False;
  FEditor.GetSelection(First, Last);
  case Key of
    vkLeft, vkRight:
      if Word then
        FEditor.MoveTo(FEditor.WordPlace(FEditor.Caret, Key = vkRight), Selecting)
      else if Command then
      begin
        if FindLine(FEditor.Caret, Box, Line) then
          if Key = vkLeft then
            FEditor.MoveTo(MdPlace(FEditor.Caret.Leaf, Box.Lines[Line].First), Selecting)
          else
            FEditor.MoveTo(MdPlace(FEditor.Caret.Leaf,
              FLayout.OffsetAt(Box.Lines[Line], 100000)), Selecting);
      end
      else if FEditor.HasSelection and not Selecting then
      begin
        if Key = vkLeft then
          FEditor.MoveTo(First)
        else
          FEditor.MoveTo(Last);
      end
      else if Key = vkLeft then
        FEditor.MoveTo(FEditor.PreviousPlace(FEditor.Caret), Selecting)
      else
        FEditor.MoveTo(FEditor.NextPlace(FEditor.Caret), Selecting);
    vkUp, vkDown:
      if (ssAlt in Shift) and not FReadOnly then
        FEditor.MoveBlock(Key = vkDown)
      else if Command then
      begin
        if Key = vkUp then
          FEditor.MoveTo(FEditor.FirstPlace, Selecting)
        else
          FEditor.MoveTo(FEditor.LastPlace, Selecting);
      end
      else
      begin
        MoveLines(1 - 2 * Ord(Key = vkUp), Selecting);
        KeepsX := FHasWantedX;
      end;
    vkPrior, vkNext:
      begin
        MoveLines((1 - 2 * Ord(Key = vkPrior)) * Max(40, ClientHeight / FScale - 60), Selecting);
        KeepsX := FHasWantedX;
      end;
    vkHome, vkEnd:
      if Command then
      begin
        if Key = vkHome then
          FEditor.MoveTo(FEditor.FirstPlace, Selecting)
        else
          FEditor.MoveTo(FEditor.LastPlace, Selecting);
      end
      else if FindLine(FEditor.Caret, Box, Line) then
        if Key = vkHome then
          FEditor.MoveTo(MdPlace(FEditor.Caret.Leaf, Box.Lines[Line].First), Selecting)
        else
          FEditor.MoveTo(MdPlace(FEditor.Caret.Leaf,
            FLayout.OffsetAt(Box.Lines[Line], 100000)), Selecting);
    vkEscape:
      if FEditor.HasSelection then
        FEditor.MoveTo(FEditor.Caret)
      else
        IsUsed := False;
  else
    IsUsed := False;
  end;
  if not IsUsed and not FReadOnly then
  begin
    IsUsed := True;
    case Key of
      vkBack: FEditor.DeleteBackward(Word);
      vkDelete: FEditor.DeleteForward(Word);
      vkReturn:
        if Command then
          IsUsed := False
        else if Selecting then
          FEditor.InsertBreak
        else
          FEditor.Split;
      vkTab:
        if Command then
          IsUsed := False
        else if Selecting then
          IsUsed := FEditor.Outdent
        else
          IsUsed := FEditor.Indent;
    else
      IsUsed := False;
    end;
  end;
  if not IsUsed and Command and not (ssAlt in Shift) then
  begin
    { The menu of a program may have these too, and then goes first. }
    IsUsed := True;
    case Key of
      Ord('A'): FEditor.SelectAll;
      Ord('C'): CopyToClipboard;
    else
      IsUsed := False;
    end;
    if not IsUsed and not FReadOnly then
    begin
      IsUsed := True;
      case Key of
        Ord('X'): CutToClipboard;
        Ord('V'):
          if Selecting then
            PastePlain
          else
            PasteFromClipboard;
        Ord('Z'):
          if Selecting then
            FEditor.Redo
          else
            FEditor.Undo;
        Ord('Y'): FEditor.Redo;
        Ord('B'): FEditor.ToggleMark(mmBold);
        Ord('I'): FEditor.ToggleMark(mmItalic);
        Ord('E'): FEditor.ToggleMark(mmCode);
      else
        IsUsed := False;
      end;
    end;
  end;
  if not KeepsX then
    FHasWantedX := False;
  if not IsUsed then
    Exit;
  Key := 0;
  ShowCaret;
end;

procedure TOfficeMarkdownView.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
const
  ClickTime = 450;
var
  Place, First, Last: TMdPlace;
  Task: TMdNode;
  Piece: TMdPiece;
  Now: QWord;
begin
  if CanFocus and not Focused then
    SetFocus;
  inherited MouseDown(Button, Shift, X, Y);
  if X >= RoomWidth then
    Exit;
  PlaceBoxes;
  FHasWantedX := False;
  FBlinkOn := True;
  Place := PlaceAt(X, Y);
  if Button <> mbLeft then
  begin
    { The menu is for what is selected, when it was opened there. }
    FEditor.GetSelection(First, Last);
    if (ComparePlaces(Place, First) < 0) or (ComparePlaces(Place, Last) > 0) then
      FEditor.MoveTo(Place);
    Exit;
  end;
  Task := TaskAt(X, Y);
  if (Task <> nil) and not FReadOnly then
  begin
    FEditor.ToggleTask(FEditor.IndexOfLeaf(Task));
    Exit;
  end;
  if (Shift * [ssMeta, ssCtrl] <> []) and PieceAt(X, Y, Piece) and (Piece.Link <> '') then
  begin
    if Assigned(FOnLink) then
      FOnLink(Self, Piece.Link);
    Exit;
  end;
  Now := GetTickCount64;
  if (Now - FLastClick < ClickTime) and (Abs(X - FLastPoint.X) < 5) and
    (Abs(Y - FLastPoint.Y) < 5) then
    Inc(FClicks)
  else
    FClicks := 1;
  FLastClick := Now;
  FLastPoint := Point(X, Y);
  { Below the text there is always room for more of it. }
  if (FClicks = 1) and not FReadOnly and (ToPageY(Y) > FContentHeight - PageTop - PageBottom + 12) and
    not (ssShift in Shift) then
  begin
    FEditor.AddLineAtEnd;
    Exit;
  end;
  if (FClicks = 2) and PieceAt(X, Y, Piece) and (Piece.Kind in [pkPicture, pkChip]) then
  begin
    Place.Offset := Piece.First;
    FEditor.MoveTo(Place);
    if Assigned(FOnThing) and not FReadOnly then
      FOnThing(Self, Place);
    Exit;
  end;
  case FClicks of
    1:
      begin
        FEditor.MoveTo(Place, ssShift in Shift);
        FSelecting := True;
      end;
    2: FEditor.SelectWord(Place);
  else
    FEditor.Select(MdPlace(Place.Leaf, 0), MdPlace(Place.Leaf, FEditor.LeafLength(Place.Leaf)));
  end;
end;

procedure TOfficeMarkdownView.MouseMove(Shift: TShiftState; X, Y: Integer);
var
  Piece: TMdPiece;
begin
  inherited MouseMove(Shift, X, Y);
  if FSelecting and (ssLeft in Shift) then
  begin
    if Y < 0 then
      Scroll := FScroll + Y / 2
    else if Y > ClientHeight then
      Scroll := FScroll + (Y - ClientHeight) / 2;
    FEditor.MoveTo(PlaceAt(X, EnsureRange(Y, 0, ClientHeight)), True);
    Exit;
  end;
  if FDirty or (FBoxes.Count = 0) then
    Exit;
  if (TaskAt(X, Y) <> nil) or ((Shift * [ssMeta, ssCtrl] <> []) and PieceAt(X, Y, Piece) and
    (Piece.Link <> '')) then
    Cursor := crHandPoint
  else
    Cursor := crIBeam;
end;

procedure TOfficeMarkdownView.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
begin
  FSelecting := False;
  inherited MouseUp(Button, Shift, X, Y);
end;

{ Drawing }

procedure DrawMdShape(Canvas: TVectorCanvas; Box: TMdBox; const Shape: TMdShape);
var
  Path: TVectorPath;
  Y: Double;
begin
  Y := Box.Top + Shape.Y;
  case Shape.Kind of
    skDisc:
      DrawBox(Canvas, Shape.X, Y, Shape.Width, Shape.Height, Shape.Radius, Shape.Fill,
        Shape.Border);
  else
    DrawBox(Canvas, Shape.X, Y, Shape.Width, Shape.Height, Shape.Radius, Shape.Fill, Shape.Border,
      Shape.LineWidth);
  end;
  if (Shape.Kind = skCheck) and Shape.IsChecked then
  begin
    Path := TVectorPath.Create;
    try
      Path.MoveTo(Shape.X + 3.5, Y + 7.2);
      Path.LineTo(Shape.X + 6, Y + 9.8);
      Path.LineTo(Shape.X + 10.6, Y + 4.4);
      Canvas.FillColor := clNone;
      Canvas.StrokeColor := clWhite;
      Canvas.StrokeWidth := 1.6;
      Canvas.DrawPath(Path);
    finally
      Path.Free;
    end;
  end;
end;

procedure TOfficeMarkdownView.DrawSelection(Canvas: TVectorCanvas; Box: TMdBox; const Line: TMdLine);
var
  First, Last: TMdPlace;
  Leaf: Integer;
  Left, Right: Double;
  Color: TColor;
begin
  if (Line.Leaf = nil) or not FEditor.HasSelection then
    Exit;
  FEditor.GetSelection(First, Last);
  { Most lines are not selected, and to find the number of a leaf takes long. }
  Leaf := FEditor.IndexOfLeaf(Line.Leaf);
  if (Leaf < First.Leaf) or (Leaf > Last.Leaf) then
    Exit;
  if ((Leaf = First.Leaf) and (First.Offset > Line.Behind)) or
    ((Leaf = Last.Leaf) and (Last.Offset < Line.First)) or
    ((Leaf = First.Leaf) and (First.Offset = Line.Behind) and Line.GoesOn) then
    Exit;
  Left := Line.X;
  if (Leaf = First.Leaf) and (First.Offset > Line.First) then
    Left := FLayout.XOf(Line, First.Offset);
  if (Leaf = Last.Leaf) and (Last.Offset < Line.Behind) then
    Right := FLayout.XOf(Line, Last.Offset)
  else
  begin
    Right := FLayout.XOf(Line, Line.Behind);
    if (Leaf < Last.Leaf) and not Line.GoesOn then
      Right := Right + 6;
  end;
  if Line.Leaf.Kind = nkRule then
    Right := Line.X + Line.Room;
  Color := SelectionColor;
  if not Focused then
    Color := QuietSelection;
  if Right > Left then
    DrawBox(Canvas, Left, Box.Top + Line.Top, Right - Left, Line.Height, 0, Color);
end;

procedure DrawMdLine(Canvas: TVectorCanvas; Layout: TMdLayout; Box: TMdBox;
  const Line: TMdLine);
var
  I: Integer;
  Base: Double;

  procedure Rule(X, Y, Width: Double; Color: TColor);
  begin
    DrawBox(Canvas, X, Y, Width, Max(1, Line.Pieces[I].FontSize / 15), 0, Color);
  end;

begin
  for I := 0 to High(Line.Pieces) do
    with Line.Pieces[I] do
    begin
      Base := Box.Top + Baseline;
      case Kind of
        pkText:
          begin
            if Ground <> clNone then
              DrawBox(Canvas, X - 2 * Ord(Mono), Base - FontSize * 1.05, Width + 4 * Ord(Mono),
                FontSize * 1.42, 4 * Ord(Mono), Ground);
            Layout.SetFont(Canvas, Line.Pieces[I]);
            Canvas.Font.Color := Color;
            { A tab has a width, but no picture. }
            Canvas.DrawText(X, Base, StringReplace(Text, #9, ' ', [rfReplaceAll]));
            if Underline then
              Rule(X, Base + FontSize * 0.12, Width, Color);
            if Strike then
              Rule(X, Base - FontSize * 0.3, Width, Color);
          end;
        pkPicture:
          Canvas.DrawGraphic(X, Base - Height, Width, Height, Picture.Graphic);
        pkChip:
          begin
            Layout.SetFont(Canvas, Line.Pieces[I]);
            Canvas.Font.Color := Color;
            if Copy(Link, 1, 2) = '[^' then
              Canvas.DrawText(X + 1, Base - FontSize * 0.4, Text)
            else
            begin
              DrawBox(Canvas, X + 1, Base - FontSize * 1.1, Width - 2, FontSize * 1.5, 4,
                MdCodeGround, UiBorderStrong);
              Canvas.DrawText(X + 5, Base, Text);
            end;
          end;
      end;
    end;
end;

procedure TOfficeMarkdownView.Draw(ACanvas: TVectorCanvas; AWidth, AHeight: Double);
var
  I, J: Integer;
  Box: TMdBox;
  Top, Bottom, Left: Double;
begin
  PlaceBoxes;
  ACanvas.Scale := FScale;
  ACanvas.OffsetX := 0;
  ACanvas.OffsetY := 0;
  Left := PageLeft;
  DrawBox(ACanvas, 0, 0, AWidth / FScale, AHeight / FScale, 0, UiCanvas);
  if Left > 1 then
    { A shadow at both sides }
    DrawBox(ACanvas, Left - 2, 0, PageWidth + 4, AHeight / FScale, 0, TColor($DCDCDC));
  DrawBox(ACanvas, Left, 0, PageWidth, AHeight / FScale, 0, UiSurface);
  ACanvas.OffsetX := (Left + PagePadding) * FScale;
  ACanvas.OffsetY := PageTop * FScale - FScroll;
  Top := FScroll / FScale - PageTop;
  Bottom := Top + AHeight / FScale;
  for I := 0 to FBoxes.Count - 1 do
  begin
    Box := TMdBox(FBoxes[I]);
    if (Box.Top + Box.Height < Top - 20) or (Box.Top > Bottom) then
      Continue;
    for J := 0 to Box.ShapeCount - 1 do
      DrawMdShape(ACanvas, Box, Box.Shapes[J]);
    for J := 0 to Box.LineCount - 1 do
      if (Box.Top + Box.Lines[J].Top <= Bottom) and
        (Box.Top + Box.Lines[J].Top + Box.Lines[J].Height >= Top) then
      begin
        DrawSelection(ACanvas, Box, Box.Lines[J]);
        DrawMdLine(ACanvas, FLayout, Box, Box.Lines[J]);
      end;
  end;
  if (FPlaceholder <> '') and (FEditor.LeafCount = 1) and (FEditor.LeafLength(0) = 0) and
    (FEditor.Leaves[0].Kind = nkParagraph) and (FLayout.Typing.Text = '') then
  begin
    ACanvas.Font.Name := FLayout.FontName;
    ACanvas.Font.Style := [];
    ACanvas.Font.Color := TColor($C7BFB9);
    ACanvas.FontSize := MdBodySize;
    ACanvas.DrawText(1, 20, FPlaceholder);
  end;
end;

procedure TOfficeMarkdownView.Paint;
var
  Drawing: TVectorCanvas;
  R: TRect;
begin
  Drawing := TVectorCanvas.Create(Canvas);
  try
    Draw(Drawing, ClientWidth, ClientHeight);
    Drawing.Scale := 1;
    Drawing.OffsetX := 0;
    Drawing.OffsetY := 0;
    if Focused and FBlinkOn and not FEditor.HasSelection then
    begin
      R := CaretRect(FEditor.Caret);
      DrawBox(Drawing, R.Left, R.Top, Max(1, 1.5 * FScale), R.Bottom - R.Top, 0, UiText);
    end;
    if FOutsideColor <> clNone then
      DrawCorners(Drawing, 0, 0, ClientWidth, ClientHeight, 10, FOutsideColor, UiBorder);
  finally
    Drawing.Free;
  end;
end;

end.
