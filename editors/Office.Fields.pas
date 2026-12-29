{ A panel next to a document with fields to fill in }
unit Office.Fields;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Vcl.Graphics, Vcl.Controls, Vcl.Dialogs, Vcl.Menus, Vcl.StdCtrls,
  Vcl.VectorGraphics, Office.Ui, Office.Panels;

type
  { A panel with fields, lists, sliders and buttons, each of which has a name }
  TFieldPanel = class(TSidePanel)
  private
    FEdits: TStringList;
    FIsPlain: Boolean;
    FNames: TStringArray;
    FPlacedAt, FY, FLeft, FWide: Double;
    FPopup: TPopupMenu;
    FPopupName: string;
    procedure ButtonClick(Sender: TObject);
    procedure DrawRound(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure EditDone(Sender: TObject);
    procedure EditKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure ListClick(Sender: TObject);
    procedure ListPick(Sender: TObject);
    procedure PlaceEdits;
    procedure SlideMove(Sender: TObject);
    procedure SlideEnd(Sender: TObject);
    procedure RoundClick(Sender: TObject);
    procedure OtherColorClick(Sender: TObject);
  protected
    function ArrangeBody(Left, Top, Wide: Double): Double; override;
    procedure Arrange; override;
    procedure DrawBack(ACanvas: TVectorCanvas); override;
    procedure DrawFixed(ACanvas: TVectorCanvas); override;
    { Adds the fields from the top down }
    procedure Build; virtual; abstract;
    procedure Pressed(const Name: string; Tag: Integer); virtual;
    procedure Picked(const Name: string; Index: Integer); virtual;
    procedure Slid(const Name: string; Value: Double; IsDone: Boolean); virtual;
    procedure ColorPicked(const Name, Color: string); virtual;
    { After Return, or when the field is left }
    procedure Typed(const Name, Text: string); virtual;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { For Build. The next field comes below. }
    procedure AddTitle(const Text: string);
    procedure AddHint(const Text: string);
    procedure AddLabel(const Text: string);
    function AddButton(Column, Columns: Integer; const Name, Caption: string; Tag: Integer = 0;
      IsMain: Boolean = False): TUiPart;
    procedure EndRow;
    procedure AddCheck(const Name, Caption: string; IsOn: Boolean; const Hint: string = '');
    procedure AddList(const Name, Caption: string; const Names: TStringArray; Index: Integer);
    procedure AddSlide(const Name, Caption: string; Value, Low, High, Step: Double;
      const Suffix: string = '');
    { Without a value where nothing has a color. Then "none" can be picked too. }
    procedure AddColors(const Name, Caption, Value: string; HasNone: Boolean = False);
    { Column of two, or of one that is as wide as the panel }
    procedure AddEdit(Column: Integer; const Name, Caption, Value: string; Columns: Integer = 2);
    procedure EndEdits;
    { A field for more than one line }
    procedure AddMemo(const Name, Value: string; Tall: Integer = 72);
    procedure AddFact(const Caption, Value: string);
    procedure AddSpace(Tall: Double);
    function EditOf(const Name: string): TEdit;
    function MemoOf(const Name: string): TMemo;
    { Takes what is typed, as if the fields were left }
    procedure EndFields;
    { As if a line of a list were picked }
    procedure PickLine(const Name: string; Index: Integer);
    { Without the frame and the title of a panel }
    property IsPlain: Boolean read FIsPlain write FIsPlain;
  end;

function Listed(const Names: array of string): TStringArray;
{ With a point, and at most so many digits behind it }
function PlainNumber(Value: Double; Digits: Integer): string;

implementation

uses
  Math, StrUtils, System.UITypes, Office.Xmind.Picture, Office.FieldUndo;

const
  NoteColors: array[0..7] of string = ('#e03131', '#f08c00', '#ffd43b', '#2f9e44', '#1971c2',
    '#7048e8', '#000000', '#ffffff');

function Listed(const Names: array of string): TStringArray;
var
  I: Integer;
begin
  SetLength(Result, Length(Names));
  for I := 0 to High(Names) do
    Result[I] := Names[I];
end;

function PlainNumber(Value: Double; Digits: Integer): string;
var
  Dot: TFormatSettings;
begin
  Dot := DefaultFormatSettings;
  Dot.DecimalSeparator := '.';
  Result := FloatToStrF(RoundTo(Value, -Digits), ffGeneral, 9, 0, Dot);
end;

{ TFieldPanel }

constructor TFieldPanel.Create(AOwner: TComponent);
begin
  FEdits := TStringList.Create;
  inherited Create(AOwner);
  FPopup := TPopupMenu.Create(Self);
end;

destructor TFieldPanel.Destroy;
var
  I: Integer;
begin
  { They tell that they are left when they go. }
  if FEdits <> nil then
    for I := 0 to FEdits.Count - 1 do
      TEdit(FEdits.Objects[I]).OnExit := nil;
  inherited Destroy;
  FreeAndNil(FEdits);
end;

procedure TFieldPanel.Arrange;
var
  I: Integer;
begin
  for I := 0 to FEdits.Count - 1 do
    TCustomEdit(FEdits.Objects[I]).Tag := -1;
  if FIsPlain then
  begin
    FixedHeight := 0;
    ContentHeight := ArrangeBody(20, 18, Width - 40) + 20;
  end
  else
    inherited Arrange;
  FPlacedAt := -1;
  PlaceEdits;
end;

function TFieldPanel.ArrangeBody(Left, Top, Wide: Double): Double;
begin
  FLeft := Left;
  FWide := Wide;
  FY := Top;
  FNames := nil;
  Build;
  Result := FY;
end;

procedure TFieldPanel.DrawBack(ACanvas: TVectorCanvas);
begin
  if FIsPlain then
    DrawBox(ACanvas, 0, 0, Width, Height, 0, UiSurface)
  else
    inherited DrawBack(ACanvas);
end;

procedure TFieldPanel.DrawFixed(ACanvas: TVectorCanvas);
begin
  PlaceEdits;
  if not FIsPlain then
    inherited DrawFixed(ACanvas);
end;

{ The fields are controls of their own, which do not scroll by themselves. Tag is the place. }
procedure TFieldPanel.PlaceEdits;
var
  I: Integer;
  Edit: TCustomEdit;
begin
  if FPlacedAt = Scroll then Exit;
  FPlacedAt := Scroll;
  for I := 0 to FEdits.Count - 1 do
  begin
    Edit := TCustomEdit(FEdits.Objects[I]);
    if Edit.Tag >= 0 then
      Edit.Top := Edit.Tag - Round(Scroll);
    Edit.Visible := (Edit.Tag >= 0) and (Edit.Top >= FixedHeight);
  end;
end;

procedure TFieldPanel.AddLabel(const Text: string);
begin
  AddHeading(FLeft + 2, FY, Text);
  FY := FY + 24;
end;

procedure TFieldPanel.AddHint(const Text: string);
begin
  if Text <> '' then
    FY := AddWrapped(FLeft + 2, FY, FWide - 4, Text, 12, UiSecondary) + 10;
end;

function TFieldPanel.AddButton(Column, Columns: Integer; const Name, Caption: string; Tag: Integer;
  IsMain: Boolean): TUiPart;
var
  Kind: TUiPartKind;
begin
  Kind := upOutline;
  if IsMain then
    Kind := upFilled;
  Result := AddPart(Kind, FLeft + Column * (FWide + 6) / Columns, FY, (FWide + 6) / Columns - 6, 28,
    Caption);
  Result.Data := Name;
  Result.Tag := Tag;
  Result.OnClick := ButtonClick;
end;

procedure TFieldPanel.EndRow;
begin
  FY := FY + 40;
end;

procedure TFieldPanel.AddCheck(const Name, Caption: string; IsOn: Boolean; const Hint: string);
var
  Part: TUiPart;
begin
  Part := AddPart(upSwitch, FLeft + 2, FY, FWide, 26, Caption);
  Part.Checked := IsOn;
  Part.Data := Name;
  Part.OnClick := ButtonClick;
  FY := FY + 30;
  if Hint <> '' then
    FY := AddWrapped(FLeft + 2 + UiSwitchText, FY - 2, FWide - 4 - UiSwitchText, Hint, 11,
      UiSecondary) + 10;
end;

procedure TFieldPanel.AddList(const Name, Caption: string; const Names: TStringArray;
  Index: Integer);
var
  Part: TUiPart;
begin
  AddLabel(Caption);
  Part := AddPart(upDrop, FLeft, FY, FWide, 28, Names[Index]);
  Part.Data := Name;
  { The names are made anew when the list opens. }
  Part.Hint := '';
  Part.Tag := Index;
  Part.Icon := '';
  Part.OnClick := ListClick;
  SetLength(FNames, Length(FNames) + 1);
  FNames[High(FNames)] := Name + '=' + string.Join('|', Names);
  FY := FY + 40;
end;

procedure TFieldPanel.ListClick(Sender: TObject);
var
  Part: TUiPart;
  Item: TMenuItem;
  Names: TStringArray;
  I: Integer;
begin
  Part := TUiPart(Sender);
  Names := nil;
  { The last one with this name is the newest. }
  for I := High(FNames) downto 0 do
    if AnsiStartsStr(Part.Data + '=', FNames[I]) then
    begin
      Names := string(Copy(FNames[I], Length(Part.Data) + 2, MaxInt)).Split(['|']);
      Break;
    end;
  FPopupName := Part.Data;
  FPopup.Items.Clear;
  for I := 0 to High(Names) do
  begin
    Item := NewItem(Names[I], scNone, ListPick, FPopup);
    Item.Tag := I;
    Item.RadioItem := True;
    Item.Checked := I = Part.Tag;
    FPopup.Items.Add(Item);
  end;
  FPopup.PopupAt(Self, Round(Part.X), Round(Part.Y - Scroll + Part.Height + 2));
end;

procedure TFieldPanel.ListPick(Sender: TObject);
begin
  PickLine(FPopupName, TMenuItem(Sender).Tag);
end;

procedure TFieldPanel.PickLine(const Name: string; Index: Integer);
begin
  Picked(Name, Index);
  Renew;
end;

procedure TFieldPanel.AddSlide(const Name, Caption: string; Value, Low, High, Step: Double;
  const Suffix: string);
var
  Part: TUiPart;
begin
  Part := AddSlider(FLeft + 2, FY, FWide - 4, Caption, Value, Low, High, Step, Suffix);
  Part.Data := Name;
  Part.OnSlide := SlideMove;
  Part.OnSlideEnd := SlideEnd;
  FY := FY + 48;
end;

procedure TFieldPanel.SlideMove(Sender: TObject);
begin
  Slid(TUiPart(Sender).Data, TUiPart(Sender).Value, False);
end;

procedure TFieldPanel.SlideEnd(Sender: TObject);
begin
  Slid(TUiPart(Sender).Data, TUiPart(Sender).Value, True);
  Renew;
end;

procedure TFieldPanel.AddColors(const Name, Caption, Value: string; HasNone: Boolean);
const
  Side = 25;
var
  I, First: Integer;
  Part: TUiPart;
  X: Double;
  IsUsual: Boolean;
begin
  AddLabel(Caption);
  X := FLeft;
  First := 0;
  if HasNone then
    First := -1;
  IsUsual := Value = '';
  for I := First to High(NoteColors) + 1 do
  begin
    Part := AddPart(upCustom, X, FY, Side, Side);
    Part.Data := Name;
    Part.OnDraw := DrawRound;
    Part.OnClick := RoundClick;
    if I < 0 then
    begin
      Part.Hint := '없음';
      Part.Checked := Value = '';
    end
    else if I <= High(NoteColors) then
    begin
      Part.Caption := NoteColors[I];
      Part.Hint := NoteColors[I];
      Part.Checked := SameText(Value, NoteColors[I]);
      IsUsual := IsUsual or Part.Checked;
    end
    else
    begin
      { Any other one }
      Part.Hint := '다른 색…';
      Part.OnClick := OtherColorClick;
      Part.Tag := 1;
      Part.Checked := not IsUsual;
      if not IsUsual then
        Part.Caption := Value;
    end;
    X := X + Min(FWide / 10, Side + 2.0);
  end;
  FY := FY + 36;
end;

procedure TFieldPanel.DrawRound(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Color: TColor;
begin
  if Part.IsChecked then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 12.5, clNone, UiAccent, 2)
  else if Part.IsHot then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 12.5, UiHoverStrong);
  if Part.Caption = '' then
  begin
    DrawBox(ACanvas, Part.X + 4, Part.Y + 4, 17, 17, 8.5, UiSurface, UiTertiary);
    if Part.Tag = 1 then
      DrawIcon(ACanvas, 'Plus', Part.X + 12.5 - IconSize('Plus') / 2, Part.Y + 12.5 -
        IconSize('Plus') / 2, UiSecondary)
    else
      DrawLines(ACanvas, Format('M%d %dL%d %d', [Round(Part.X) + 8, Round(Part.Y) + 17,
        Round(Part.X) + 17, Round(Part.Y) + 8]), $3131E0, 1.5);
    Exit;
  end;
  Color := MapColor(Part.Caption, clWhite);
  DrawBox(ACanvas, Part.X + 4, Part.Y + 4, 17, 17, 8.5, Color, Office.Ui.MixColor(Color, UiText,
    0.22));
end;

procedure TFieldPanel.RoundClick(Sender: TObject);
begin
  ColorPicked(TUiPart(Sender).Data, TUiPart(Sender).Caption);
  Renew;
end;

procedure TFieldPanel.OtherColorClick(Sender: TObject);
var
  Name: string;
  Color: LongInt;
begin
  Name := TUiPart(Sender).Data;
  if ColorDialog = nil then Exit;
  ColorDialog.Color := MapColor(TUiPart(Sender).Caption, clBlack);
  if not ColorDialog.Execute then Exit;
  Color := ColorToRGB(ColorDialog.Color);
  ColorPicked(Name, LowerCase(Format('#%.2x%.2x%.2x', [Color and 255, Color shr 8 and 255,
    Color shr 16 and 255])));
  Renew;
end;

function TFieldPanel.EditOf(const Name: string): TEdit;
begin
  Result := nil;
  if FEdits.IndexOf(Name) >= 0 then
    Result := TEdit(FEdits.Objects[FEdits.IndexOf(Name)]);
end;

procedure TFieldPanel.AddEdit(Column: Integer; const Name, Caption, Value: string;
  Columns: Integer);
var
  Edit: TEdit;
  X, Wide: Double;
begin
  Wide := (FWide + 8) / Columns - 8;
  X := FLeft + Column * (Wide + 8);
  AddHeading(X + 2, FY, Caption);
  AddPart(upField, X, FY + 22, Wide, 28);
  Edit := EditOf(Name);
  if Edit = nil then
  begin
    Edit := TEdit.Create(Self);
    Edit.Visible := False;
    Edit.BorderStyle := bsNone;
    Edit.AutoSize := False;
    Edit.ParentFont := False;
    Edit.Font.Height := -13;
    Edit.Parent := Self;
    Edit.OnExit := EditDone;
    Edit.OnKeyDown := EditKeyDown;
    Edit.AccessibleName := Caption;
    FEdits.AddObject(Name, Edit);
  end;
  if not (Edit.Visible and Edit.Focused and Edit.Modified) and (Edit.Text <> Value) then
    SetFieldText(Edit, Value);
  Edit.SetBounds(Round(X) + 9, Edit.Top, Round(Wide) - 18, 18);
  Edit.Tag := Round(FY) + 27;
end;

procedure TFieldPanel.EndEdits;
begin
  FY := FY + 62;
end;

procedure TFieldPanel.AddMemo(const Name, Value: string; Tall: Integer);
var
  Memo: TMemo;
begin
  AddPart(upField, FLeft, FY, FWide, Tall);
  if FEdits.IndexOf(Name) >= 0 then
    Memo := TMemo(FEdits.Objects[FEdits.IndexOf(Name)])
  else
  begin
    Memo := TMemo.Create(Self);
    Memo.Visible := False;
    Memo.BorderStyle := bsNone;
    Memo.ParentFont := False;
    Memo.Font.Height := -13;
    Memo.Parent := Self;
    Memo.OnExit := EditDone;
    FEdits.AddObject(Name, Memo);
  end;
  if not (Memo.Visible and Memo.Focused and Memo.Modified) and (Memo.Text <> Value) then
  begin
    SetFieldText(Memo, Value);
    Memo.Modified := False;
  end;
  Memo.SetBounds(Round(FLeft) + 6, Memo.Top, Round(FWide) - 12, Tall - 12);
  Memo.Tag := Round(FY) + 6;
  FY := FY + Tall + 12;
end;

function TFieldPanel.MemoOf(const Name: string): TMemo;
begin
  Result := nil;
  if FEdits.IndexOf(Name) >= 0 then
    Result := TMemo(FEdits.Objects[FEdits.IndexOf(Name)]);
end;

procedure TFieldPanel.EndFields;
var
  I: Integer;
begin
  for I := 0 to FEdits.Count - 1 do
    EditDone(FEdits.Objects[I]);
end;

procedure TFieldPanel.EditDone(Sender: TObject);
var
  Edit: TCustomEdit;
begin
  Edit := TCustomEdit(Sender);
  if not Edit.Modified then Exit;
  Edit.Modified := False;
  Typed(FEdits[FEdits.IndexOfObject(Edit)], Edit.Text);
  Renew;
end;

procedure TFieldPanel.EditKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key <> vkReturn then Exit;
  Key := 0;
  EditDone(Sender);
end;

procedure TFieldPanel.AddFact(const Caption, Value: string);
begin
  AddText(FLeft + 2, FY, FWide / 2, Caption, 12, UiSecondary);
  AddText(FLeft + FWide * 0.4, FY, FWide * 0.6, Value, 12, UiText);
  FY := FY + 24;
end;

procedure TFieldPanel.ButtonClick(Sender: TObject);
begin
  Pressed(TUiPart(Sender).Data, TUiPart(Sender).Tag);
  { The window may be gone. }
  if Parent <> nil then
    Renew;
end;

procedure TFieldPanel.Pressed(const Name: string; Tag: Integer);
begin
end;

procedure TFieldPanel.Picked(const Name: string; Index: Integer);
begin
end;

procedure TFieldPanel.Slid(const Name: string; Value: Double; IsDone: Boolean);
begin
end;

procedure TFieldPanel.ColorPicked(const Name, Color: string);
begin
end;

procedure TFieldPanel.Typed(const Name, Text: string);
begin
end;

procedure TFieldPanel.AddTitle(const Text: string);
begin
  AddText(FLeft, FY, FWide, Text, 17, UiText, True);
  FY := FY + 40;
end;

procedure TFieldPanel.AddSpace(Tall: Double);
begin
  FY := FY + Tall;
end;

end.
