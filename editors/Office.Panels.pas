{ What several formats have next to their documents: a panel at the right, the colors to choose
  from, the list of headings and the bar for searching }
unit Office.Panels;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Vcl.Graphics, Vcl.Controls, Vcl.StdCtrls, Vcl.Menus, Vcl.Dialogs,
  Vcl.VectorGraphics, Office.Ui, Office.Chrome;

const
  { With the gap to the map }
  SidePanelWidth = 298;

  PaletteSwatch = 20;
  { The usual colors, as the palette of the original has them }
  UsualColors: array[0..9] of LongWord = ($C00000, $FF0000, $FFC000, $FFFF00, $92D050, $00B050,
    $00B0F0, $0070C0, $002060, $7030A0);
  { How the rows below the first change the colors of the theme }
  PaletteTints: array[0..3, 0..4] of Double = ((-0.05, -0.15, -0.25, -0.35, -0.5),
    (0.5, 0.35, 0.25, 0.15, 0.05), (-0.1, -0.25, -0.5, -0.75, -0.9), (0.8, 0.6, 0.4, -0.25, -0.5));

type
  TPaletteColors = array of LongWord;

  TSidePanel = class(TOfficeSurface)
  private
    FColorDialog: TColorDialog;
    { Which color has its palette open: a name of the file, or '' }
    FPalette: string;
    FTitle: string;
    FOnClose: TNotifyEvent;
    procedure ColorClick(Sender: TObject);
    procedure DrawColor(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure DrawSwatch(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure MoreColorsClick(Sender: TObject);
    procedure SwatchClick(Sender: TObject);
  protected
    { A color, and below it the palette when it is open. Returns the place where they end.
      Automatic is what no color of its own is called. }
    function AddColor(Left, Top, Wide: Double; const Style, Automatic: string): Double;
    { What is set for a style, or '' }
    function StyleOf(const Name: string): string; virtual;
    { More than one value within what is selected }
    function IsMixed(const Name: string): Boolean; virtual;
    procedure SetStyle(const Name, Value: string); virtual;
    { The ten colors above the standard ones, and what they are called }
    procedure GetColors(var Colors: array of string; out Caption: string); virtual;
    property Palette: string read FPalette write FPalette;
    { Makes what is below the title. Returns the place where it ends. }
    function ArrangeBody(Left, Top, Wide: Double): Double; virtual; abstract;
    procedure Arrange; override;
    procedure DrawBack(ACanvas: TVectorCanvas); override;
    procedure DrawFixed(ACanvas: TVectorCanvas); override;
    function AddHeading(X, Y: Double; const Caption: string): TUiPart;
  public
    constructor Create(AOwner: TComponent); override;
    property Title: string read FTitle write FTitle;
    property ColorDialog: TColorDialog read FColorDialog write FColorDialog;
    property OnClose: TNotifyEvent read FOnClose write FOnClose;
  end;

  { The colors of the theme and the usual ones, or those for marking text, over the page until one
    is chosen }
  TColorPalette = class(TOfficeSurface)
  private
    FNoneText: string;
    FRgbs: TPaletteColors;
    FSource: string;
    FOnMore: TNotifyEvent;
    FOnPick: TIndexEvent;
    procedure ColorClick(Sender: TObject);
    procedure DrawColor(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure MoreClick(Sender: TObject);
  protected
    procedure Arrange; override;
    procedure DrawBack(ACanvas: TVectorCanvas); override;
  public
    constructor Create(AOwner: TComponent); override;
    { Sixty colors of a theme in rows of ten, with the usual ones behind them, or just a few for
      all there is. Source tells what the color is for. NoneText is what no color is called
      there. }
    procedure Open(const Rgbs: TPaletteColors; const Source, NoneText: string; X, Y: Integer);
    procedure Close;
    property Source: string read FSource;
    property OnMore: TNotifyEvent read FOnMore write FOnMore;
    { Gives the place among the colors, or -1 for none }
    property OnPick: TIndexEvent read FOnPick write FOnPick;
  end;

  { The headings of a document, or the like. A click goes to one. }
  THeadingPanel = class(TOfficeSurface)
  private
    FTop: Double;
    procedure DrawHeading(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure HeadingClick(Sender: TObject);
  protected
    { What stands above the list, and in place of an empty one }
    function Heading: string; virtual;
    function EmptyText: string; virtual;
    procedure Arrange; override;
    procedure DrawBack(ACanvas: TVectorCanvas); override;
    procedure AddLine(const Text: string; Level, Place: Integer);
    { Adds a line for each of them. False when no document is in front. }
    function ListHeadings: Boolean; virtual; abstract;
    procedure GoToHeading(Place: Integer); virtual; abstract;
  public
    constructor Create(AOwner: TComponent); override;
  end;

  { Searching and replacing, above a document. Each kind of document searches in its own way. }
  TFindBar = class(TOfficeSurface)
  private
    FFind, FReplace: TEdit;
    FHasCase, FMatchCase, FOnlyFinds: Boolean;
    FStatus: string;
    FView: TWinControl;
    procedure CaseClick(Sender: TObject);
    procedure CloseClick(Sender: TObject);
    procedure EditChange(Sender: TObject);
    procedure EditKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure FindClick(Sender: TObject);
    procedure ReplaceClick(Sender: TObject);
  protected
    procedure Arrange; override;
    { Selects the next place with the text }
    function Search(const Text: string; Backward: Boolean): Boolean; virtual; abstract;
    { What the bar looks for first when it opens }
    function SelectedText: string; virtual; abstract;
    function ReplaceEvery(const Text, Replacement: string): Integer; virtual; abstract;
    { Replaces the text when it is what is selected }
    procedure ReplaceFound(const Text, Replacement: string); virtual; abstract;
    { Whether capital letters can be told from small ones }
    property HasCase: Boolean read FHasCase write FHasCase;
    { For documents in which nothing is replaced }
    property OnlyFinds: Boolean read FOnlyFinds write FOnlyFinds;
  public
    constructor Create(AOwner: TComponent); override;
    procedure Open(AView: TWinControl);
    procedure Close; virtual;
    function FindNext(Backward: Boolean = False): Boolean;
    property View: TWinControl read FView write FView;
    property FindEdit: TEdit read FFind;
    property ReplaceEdit: TEdit read FReplace;
    property MatchCase: Boolean read FMatchCase;
    property Status: string read FStatus;
  end;

{ From red, green and blue in the usual order }
function RgbToColor(Rgb: LongWord): TColor;

implementation

uses
  Math, System.UITypes, Office.Xmind.Picture;

const
  PanelGap = 10;
  HeadHeight = 40;
  Edge = 12;

{ TSidePanel }

constructor TSidePanel.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  Background := UiCanvas;
  FixedHeight := HeadHeight + 1;
  Width := SidePanelWidth;
end;

function TSidePanel.AddHeading(X, Y: Double; const Caption: string): TUiPart;
begin
  Result := AddText(X, Y, Width, Caption, 12, UiSecondary, True);
end;

procedure TSidePanel.Arrange;
var
  Part: TUiPart;
begin
  ContentHeight := ArrangeBody(PanelGap + Edge, HeadHeight + 13, Width - PanelGap - 2 * Edge) +
    Edge;
  Part := AddText(PanelGap + 16, 10, 200, FTitle, 13, UiText, True);
  Part.Fixed := True;
  Part := AddPart(upIcon, Width - 34, 6, 28, 28);
  Part.Icon := 'Close';
  Part.Color := UiSecondary;
  Part.Hint := '닫기';
  Part.Fixed := True;
  Part.OnClick := FOnClose;
end;

procedure TSidePanel.DrawBack(ACanvas: TVectorCanvas);
begin
  inherited DrawBack(ACanvas);
  DrawBox(ACanvas, PanelGap, 0, Width - PanelGap, Height, 10, UiSurface);
end;

procedure TSidePanel.DrawFixed(ACanvas: TVectorCanvas);
begin
  DrawBox(ACanvas, PanelGap, 0, Width - PanelGap, HeadHeight, 0, UiSurface);
  DrawBox(ACanvas, PanelGap, HeadHeight, Width - PanelGap, 1, 0, UiBorderSubtle);
  DrawCorners(ACanvas, PanelGap, 0, Width - PanelGap, Height, 10, UiCanvas, UiBorder);
end;

function TSidePanel.StyleOf(const Name: string): string;
begin
  Result := '';
end;

procedure TSidePanel.SetStyle(const Name, Value: string);
begin
end;

procedure TSidePanel.GetColors(var Colors: array of string; out Caption: string);
begin
  Caption := '';
end;

{ A color, and below it the palette when it is open. Returns the place where they end. }
function TSidePanel.IsMixed(const Name: string): Boolean;
begin
  Result := False;
end;

function TSidePanel.AddColor(Left, Top, Wide: Double; const Style, Automatic: string): Double;
const
  Standard: array[0..9] of string = ('#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050',
    '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0');
  Swatch = 20;
var
  Colors: array[0..9] of string;
  Caption: string;
  Part: TUiPart;
  Row, I: Integer;
  Gap: Double;
begin
  Part := AddPart(upDrop, Left, Top, Wide, 28);
  Part.OnClick := ColorClick;
  Part.Data := Style;
  Part.Checked := FPalette = Style;
  Part := AddPart(upCustom, Left + 7, Top + 5, Wide - 40, 18, StyleOf(Style));
  Part.OnDraw := DrawColor;
  if IsMixed(Style) then
    Part.Hint := '여러 색'
  else if Part.Caption = '' then
    Part.Hint := Automatic;
  Result := Top + 28;
  if FPalette <> Style then Exit;

  Part := AddPart(upOutline, Left, Result + 6, Wide, 28, Automatic);
  Part.Data := Style;
  Part.OnClick := SwatchClick;
  Result := Result + 42;
  GetColors(Colors, Caption);
  Gap := (Wide - 10 * Swatch) / 9;
  for Row := 0 to 1 do
  begin
    if Row = 1 then
      Caption := '표준 색';
    AddText(Left + 2, Result, Wide, Caption, 12, UiText);
    Result := Result + 22;
    for I := 0 to 9 do
    begin
      if Row = 1 then
        Colors[I] := Standard[I];
      Part := AddPart(upCustom, Left + I * (Swatch + Gap), Result, Swatch, Swatch, Colors[I]);
      Part.Hint := UpperCase(Colors[I]);
      Part.Data := Style;
      Part.OnClick := SwatchClick;
      Part.OnDraw := DrawSwatch;
    end;
    Result := Result + 28;
  end;
  Part := AddPart(upOutline, Left, Result, Wide, 28, '다른 색…');
  Part.Data := Style;
  Part.OnClick := MoreColorsClick;
  Result := Result + 28;
end;

procedure TSidePanel.DrawColor(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Color: TColor;
begin
  Color := MapColor(Part.Caption);
  if Color = clNone then
  begin
    ACanvas.SetDash([3, 2]);
    DrawBox(ACanvas, Part.X, Part.Y, 18, 18, 4, clNone, UiTertiary);
    ACanvas.SetDash([]);
    DrawLabel(ACanvas, Part.X + 26, Part.Y + 9, Part.Hint, 13, UiText);
  end
  else
  begin
    DrawBox(ACanvas, Part.X, Part.Y, 18, 18, 4, Color, MixColor(Color, UiText, 0.22));
    DrawLabel(ACanvas, Part.X + 26, Part.Y + 9, UpperCase(Part.Caption), 13, UiText);
  end;
end;

procedure TSidePanel.DrawSwatch(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Color: TColor;
begin
  Color := MapColor(Part.Caption, clWhite);
  DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 3, Color,
    MixColor(Color, UiText, 0.15));
  if Part.IsHot or SameText(StyleOf(Part.Data), Part.Caption) then
    DrawBox(ACanvas, Part.X - 2, Part.Y - 2, Part.Width + 4, Part.Height + 4, 5, clNone,
      UiAccent, 1.5);
end;

procedure TSidePanel.ColorClick(Sender: TObject);
begin
  if FPalette = TUiPart(Sender).Data then
    FPalette := ''
  else
    FPalette := TUiPart(Sender).Data;
  Renew;
end;

procedure TSidePanel.SwatchClick(Sender: TObject);
var
  Part: TUiPart;
  Color: string;
begin
  Part := TUiPart(Sender);
  Color := '';
  if Copy(Part.Caption, 1, 1) = '#' then
    Color := LowerCase(Part.Caption);
  FPalette := '';
  SetStyle(Part.Data, Color);
end;

procedure TSidePanel.MoreColorsClick(Sender: TObject);
var
  Style: string;
  Color: LongInt;
begin
  Style := TUiPart(Sender).Data;
  FColorDialog.Color := MapColor(StyleOf(Style), clBlack);
  if not FColorDialog.Execute then Exit;
  Color := ColorToRGB(FColorDialog.Color);
  FPalette := '';
  SetStyle(Style, LowerCase(Format('#%.2x%.2x%.2x', [Color and $FF, (Color shr 8) and $FF,
    (Color shr 16) and $FF])));
end;

{ TColorPalette }

function RgbToColor(Rgb: LongWord): TColor;
begin
  Result := TColor((Rgb and $FF) shl 16 or Rgb and $FF00 or (Rgb shr 16) and $FF);
end;

constructor TColorPalette.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  Visible := False;
end;

procedure TColorPalette.Open(const Rgbs: TPaletteColors; const Source, NoneText: string;
  X, Y: Integer);
var
  Tall: Integer;
begin
  { The same button closes it again. }
  if Visible and (Source = FSource) then
  begin
    Close;
    Exit;
  end;
  FRgbs := Copy(Rgbs);
  FSource := Source;
  FNoneText := NoneText;
  Tall := 246;
  if Length(Rgbs) < 60 then
    Tall := 44 + 22 * ((Length(Rgbs) + 9) div 10);
  SetBounds(EnsureRange(X, 4, Max(4, Parent.ClientWidth - 238)), Y, 234, Tall);
  Renew;
  Visible := True;
  BringToFront;
end;

procedure TColorPalette.Close;
begin
  Visible := False;
  FSource := '';
end;

procedure TColorPalette.Arrange;

  procedure Cell(Top: Double; Index: Integer);
  var
    Part: TUiPart;
  begin
    Part := AddPart(upCustom, 12 + Index mod 10 * 21, Top, PaletteSwatch, PaletteSwatch);
    Part.Tag := Index;
    Part.Color := RgbToColor(FRgbs[Index]);
    Part.Data := LowerCase(Format('#%.6x', [FRgbs[Index] and $FFFFFF]));
    Part.Hint := Part.Data;
    Part.OnClick := ColorClick;
    Part.OnDraw := DrawColor;
  end;

var
  Part: TUiPart;
  I: Integer;
begin
  if FRgbs = nil then
    Exit;
  Part := AddPart(upQuick, 8, 6, Width - 16, 26, FNoneText);
  Part.Tag := -1;
  Part.OnClick := ColorClick;
  if Length(FRgbs) < 60 then
  begin
    for I := 0 to High(FRgbs) do
      Cell(38 + I div 10 * 22, I);
    Exit;
  end;
  AddText(12, 38, 200, '테마 색', 11, UiSecondary);
  for I := 0 to 59 do
    Cell(56 + I div 10 * 20 + 4 * Ord(I > 9), I);
  AddText(12, 184, 200, '표준 색', 11, UiSecondary);
  for I := 60 to High(FRgbs) do
    Cell(200, I);
  Part := AddPart(upQuick, 8, 222, Width - 16, 22, '다른 색...');
  Part.OnClick := MoreClick;
end;

procedure TColorPalette.DrawBack(ACanvas: TVectorCanvas);
begin
  DrawBox(ACanvas, 0, 0, Width, Height, 0, UiSurface, UiBorderStrong);
end;

procedure TColorPalette.DrawColor(ACanvas: TVectorCanvas; Part: TUiPart);
begin
  DrawBox(ACanvas, Part.X + 1, Part.Y + 1, PaletteSwatch - 2, PaletteSwatch - 2, 2, Part.Color,
    UiBorderStrong);
  if Part.IsHot then
    DrawBox(ACanvas, Part.X, Part.Y, PaletteSwatch, PaletteSwatch, 3, clNone, UiAccent, 2);
end;

procedure TColorPalette.ColorClick(Sender: TObject);
begin
  if Assigned(FOnPick) then
    FOnPick(Self, TUiPart(Sender).Tag);
end;

procedure TColorPalette.MoreClick(Sender: TObject);
begin
  if Assigned(FOnMore) then
    FOnMore(Self);
end;

{ THeadingPanel }

constructor THeadingPanel.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  Background := UiCanvas;
  Width := 232;
end;

procedure THeadingPanel.AddLine(const Text: string; Level, Place: Integer);
var
  Part: TUiPart;
begin
  Part := AddPart(upCustom, 6, FTop, Width - 22, 26, Text);
  Part.Tag := Place;
  Part.Size := Level;
  Part.Hint := Text;
  Part.OnClick := HeadingClick;
  Part.OnDraw := DrawHeading;
  FTop := FTop + 26;
end;

function THeadingPanel.Heading: string;
begin
  Result := '개요';
end;

function THeadingPanel.EmptyText: string;
begin
  Result := '제목이 없습니다';
end;

procedure THeadingPanel.Arrange;
begin
  AddText(16, 12, Width - 40, Heading, 12, UiSecondary, True);
  FTop := 36;
  if not ListHeadings then Exit;
  if FTop = 36 then
    AddText(16, FTop, Width - 40, EmptyText, 13, UiMuted);
  ContentHeight := FTop + 10;
end;

procedure THeadingPanel.DrawBack(ACanvas: TVectorCanvas);
begin
  inherited DrawBack(ACanvas);
  DrawBox(ACanvas, 0, 0, Width - 10, Height, 10, UiSurface, UiBorder);
end;

procedure THeadingPanel.DrawHeading(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Left: Double;
begin
  if Part.IsHot then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 6, UiHover);
  Left := Part.X + 10 + 12 * (Part.Size - 1);
  DrawLabel(ACanvas, Left, Part.Y + 13, Fit(Part.Caption, Part.X + Part.Width - 8 - Left, 13), 13,
    UiText);
end;

procedure THeadingPanel.HeadingClick(Sender: TObject);
begin
  GoToHeading(TUiPart(Sender).Tag);
end;

{ TFindBar }

constructor TFindBar.Create(AOwner: TComponent);

  function NewEdit(Left: Integer; const Hint: string): TEdit;
  begin
    Result := TEdit.Create(Self);
    Result.Parent := Self;
    Result.BorderStyle := bsNone;
    Result.TextHint := Hint;
    Result.AccessibleName := Hint;
    Result.AutoSize := False;
    Result.ParentFont := False;
    Result.Font.Height := -13;
    Result.SetBounds(Left, 13, 182, 18);
    Result.OnKeyDown := EditKeyDown;
  end;

begin
  inherited Create(AOwner);
  Background := UiSurface;
  FHasCase := True;
  Height := 45;
  FFind := NewEdit(22, '찾기');
  FFind.OnChange := EditChange;
  FReplace := NewEdit(332, '바꿀 말');
end;

procedure TFindBar.Arrange;
var
  Left: Double;

  procedure Field(X: Double);
  begin
    AddPart(upField, X, 8, 200, 28);
  end;

  function Button(Kind: TUiPartKind; const Icon, Caption, Hint: string; Click: TNotifyEvent;
    Tag: Integer): TUiPart;
  var
    Wide: Double;
  begin
    Wide := 28;
    if Caption <> '' then
      Wide := Ceil(WidthOf(Caption, 13)) + 20;
    Result := AddPart(Kind, Left, 8, Wide, 28, Caption);
    Result.Icon := Icon;
    Result.Hint := Hint;
    Result.Tag := Tag;
    Result.OnClick := Click;
    Left := Left + Wide + 4;
  end;

begin
  { The fields are made after the surface. }
  if FReplace = nil then Exit;
  AddPart(upLine, 0, Height - 1, Width, 1).Color := UiBorder;
  Field(12);
  Left := 220;
  Button(upQuick, '', '이전', '이전 찾기 (Shift+Return)', FindClick, 1);
  Button(upQuick, '', '다음', '다음 찾기 (Return)', FindClick, 0);
  FReplace.Visible := not FOnlyFinds;
  if not FOnlyFinds then
  begin
    FReplace.Left := Round(Left) + 18;
    Field(Left + 8);
    Left := Left + 216;
    Button(upQuick, '', '바꾸기', '', ReplaceClick, 0);
    Button(upQuick, '', '모두 바꾸기', '', ReplaceClick, 1);
  end;
  if FHasCase then
    Button(upQuick, '', 'Aa', '대소문자 구분', CaseClick, 0).Checked := FMatchCase;
  AddText(Left + 6, 14, Max(0, Width - Left - 54), FStatus, 12, UiSecondary);
  Left := Width - 40;
  Button(upIcon, 'Close', '', '닫기', CloseClick, 0);
end;

type
  TStage = class(TWinControl);

procedure TFindBar.Open(AView: TWinControl);
var
  Text: string;
  Space: TPadding;
begin
  FView := AView;
  { At the edges of the stage, below the tools, with a gap above the document }
  if Parent <> nil then
  begin
    Space := TStage(Parent).Padding;
    Margins.SetBounds(-Space.Left, -Space.Top, -Space.Right, Space.Top);
    AlignWithMargins := True;
  end;
  Visible := True;
  FStatus := '';
  Text := SelectedText;
  if (Text <> '') and (Pos(#10, Text) = 0) then
    FFind.Text := Text;
  if FFind.CanFocus then
    FFind.SetFocus;
  FFind.SelectAll;
  Renew;
end;

procedure TFindBar.Close;
begin
  if not Visible then Exit;
  Visible := False;
  if (FView <> nil) and FView.CanFocus then
    FView.SetFocus;
  FView := nil;
end;

function TFindBar.FindNext(Backward: Boolean): Boolean;
begin
  Result := False;
  if (FView = nil) or (FFind.Text = '') then Exit;
  Result := Search(FFind.Text, Backward);
  FStatus := '';
  if not Result then
    FStatus := '찾는 말이 없습니다';
  Renew;
end;

procedure TFindBar.FindClick(Sender: TObject);
begin
  FindNext(TUiPart(Sender).Tag = 1);
end;

procedure TFindBar.ReplaceClick(Sender: TObject);
begin
  if (FView = nil) or (FFind.Text = '') then Exit;
  if TUiPart(Sender).Tag = 1 then
  begin
    FStatus := Format('%d개를 바꾸었습니다', [ReplaceEvery(FFind.Text, FReplace.Text)]);
    Renew;
    Exit;
  end;
  { What is found is replaced first, and then the next one is looked for. }
  ReplaceFound(FFind.Text, FReplace.Text);
  FindNext;
end;

procedure TFindBar.CaseClick(Sender: TObject);
begin
  FMatchCase := not FMatchCase;
  Renew;
end;

procedure TFindBar.CloseClick(Sender: TObject);
begin
  Close;
end;

procedure TFindBar.EditChange(Sender: TObject);
begin
  FStatus := '';
  Renew;
end;

procedure TFindBar.EditKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = vkReturn then
    FindNext(ssShift in Shift)
  else if Key = vkEscape then
    Close
  else
    Exit;
  Key := 0;
end;

end.
