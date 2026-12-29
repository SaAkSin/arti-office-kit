{ What is around a document: the tabs of the window, the buttons above the map and the row with
  the sheets below it }
unit Office.Chrome;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Vcl.Graphics, Vcl.Controls, Vcl.Menus, Vcl.VectorGraphics, Office.Ui;

type
  TIndexEvent = procedure(Sender: TObject; Index: Integer) of object;

  { The tabs of the window. They stand where other windows have their title. }
  TTabStrip = class(TOfficeSurface)
  private
    FActive: Integer;
    { The first tab that is shown, and how many there is room for }
    FFirst, FShown: Integer;
    FKinds, FTitles: TStringList;
    FListPopup: TPopupMenu;
    FOnSelect, FOnCloseTab: TIndexEvent;
    FOnNew: TNotifyEvent;
    procedure CloseClick(Sender: TObject);
    procedure ListClick(Sender: TObject);
    procedure ListPick(Sender: TObject);
    procedure DrawTab(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure TabClick(Sender: TObject);
  protected
    procedure Arrange; override;
    procedure Loaded; override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { The start page is the active tab when Active is -1. }
    procedure SetTabs(Titles, Kinds: TStrings; Modified: TBits; Active: Integer);
    property OnSelect: TIndexEvent read FOnSelect write FOnSelect;
    property OnCloseTab: TIndexEvent read FOnCloseTab write FOnCloseTab;
    property OnNew: TNotifyEvent read FOnNew write FOnNew;
  end;

  { Two rows: files and undoing, and below them the tools for the kind of document. A kind with
    many tools has them on several pages, whose tabs are in the upper row. Its tools are in two
    lines, or as high as both. }
  TRibbon = class(TOfficeSurface)
  private
    { For each kind of document the menu items that the buttons stand for. A name without an
      item is a gap. An item with others below it is a list. }
    FSets: TStringList;
    FTools: TStringList;
    { The page that is open for each kind }
    FPages: TStringList;
    { The colors below some signs }
    FColors: TStringList;
    FKind: string;
    FSaveItem, FPrintItem, FUndoItem, FRedoItem, FAutoSaveItem: TMenuItem;
    FListMenu: TMenuItem;
    FListPopup: TPopupMenu;
    { The first tool of the page that there is no room for }
    FMoreFrom: Integer;
    FStatus, FToolSet: string;
    FAiItem: TMenuItem;
    function AddAi: Double;
    procedure ArrangePage;
    procedure DrawChoice(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure DrawLarge(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure DrawPageTab(ACanvas: TVectorCanvas; Part: TUiPart);
    function GetPage: string;
    procedure SetPage(const Value: string);
    procedure PageClick(Sender: TObject);
    procedure ListClick(Sender: TObject);
    procedure ListPick(Sender: TObject);
    procedure MoreClick(Sender: TObject);
    procedure MorePick(Sender: TObject);
    procedure SetToolSet(const Value: string);
    procedure SetStatus(const Value: string);
  protected
    procedure Arrange; override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { The tools that follow are for this kind of document. }
    procedure BeginTools(const Kind: string);
    procedure AddTool(const Icon: string; Item: TMenuItem);
    { A list shows which of its items is checked. }
    procedure AddList(const Icon: string; Menu: TMenuItem; Wide: Integer);
    procedure AddGap;
    { The tools that follow are on a page of the kind. }
    procedure BeginPage(const Caption: string);
    { The next line of the page, below what came since the last gap }
    procedure AddRow;
    { A tool that is as high as the page and has its name below }
    procedure AddLarge(const Icon: string; Item: TMenuItem);
    { A list that shows only its sign }
    procedure AddChoice(const Icon: string; Menu: TMenuItem);
    { What a sign shows as its color }
    procedure SetColor(const Icon: string; Color: TColor);
    procedure SetItems(Save, Print, Undo, Redo, AutoSave: TMenuItem);
    { What opens the helper. It stands first for every kind of document while it is visible. }
    property AiItem: TMenuItem read FAiItem write FAiItem;
    { The kind of document in front. Without tools there is only the upper row. }
    property ToolSet: string read FToolSet write SetToolSet;
    { The page of tools that is open, or '' for a kind without pages }
    property Page: string read GetPage write SetPage;
    { What happened last, next to the buttons }
    property Status: string read FStatus write SetStatus;
  end;

  { The sheets of a map or the pages of a diagram, and how large it is shown. Other documents
    have a text there. }
  TSheetBar = class(TOfficeSurface)
  private
    { FFirst is the first tab that is shown when there is no room for all of them. }
    FActive, FFirst, FPercent: Integer;
    { For which width the tab in front was brought into view }
    FShownWidth: Integer;
    FSheets: TStringList;
    FOnSelect, FOnDelete, FOnRename: TIndexEvent;
    FOnAdd, FOnZoomReset: TNotifyEvent;
    FItemName, FNote, FText: string;
    procedure DrawSheet(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure SheetClick(Sender: TObject);
    procedure SheetDblClick(Sender: TObject);
    procedure SheetDelete(Sender: TObject);
    procedure ScrollClick(Sender: TObject);
  protected
    procedure Arrange; override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { ItemName is what one of them is called. }
    procedure SetSheets(Names: TStrings; Active: Integer; const ItemName: string = '시트');
    procedure SetText(const Value: string);
    procedure SetPercent(Value: Integer);
    { A text at the right, such as the sum of what is selected }
    procedure SetNote(const Value: string);
    property Active: Integer read FActive;
    property Sheets: TStringList read FSheets;
    property OnSelect: TIndexEvent read FOnSelect write FOnSelect;
    property OnDelete: TIndexEvent read FOnDelete write FOnDelete;
    property OnRename: TIndexEvent read FOnRename write FOnRename;
    property OnAdd: TNotifyEvent read FOnAdd write FOnAdd;
    property OnZoomReset: TNotifyEvent read FOnZoomReset write FOnZoomReset;
  end;

{ "Save (⌘S)": what a button does, and the keys for it }
function HintOf(Item: TMenuItem): string;

implementation

uses
  Math, Vcl.Backend;

const
{$ifdef DARWIN}
  { Lower than in the other versions, to be level with the three buttons of the window }
  TabStripHeight = 30;
  TabTop = 2;
{$else}
  TabStripHeight = 40;
  TabTop = 6;
{$endif}
  TabHeight = TabStripHeight - TabTop;
{$ifdef DARWIN}
  TabMiddle = 15;
  TabGlow = 24;
{$else}
  TabMiddle = TabTop + TabHeight div 2;
  TabGlow = 28;
{$endif}
  QuickHeight = 39;
  ToolsHeight = 42;
  PageHeight = 73;
  SheetBarHeight = 30;

function HintOf(Item: TMenuItem): string;
var
  Keys: string;
  Plain: TShortCut;
{$ifdef DARWIN}
  Signs: string;
{$endif}
begin
  Result := StringReplace(Item.Caption, '&', '', []);
  { That a dialog comes is of no use here. }
  Result := StringReplace(Result, '...', '', []);
  if Item.ShortCut = scNone then Exit;
  { The VCL has no names for these two. }
  Plain := Item.ShortCut and not (scAlt or scShift or scCtrl);
  case Plain of
    $BB: Keys := '+';
    $BD: Keys := '-';
  else
    Keys := ShortCutToText(Plain);
  end;
{$ifdef DARWIN}
  { As menus have it there }
  Signs := '';
  if Item.ShortCut and scAlt <> 0 then
    Signs := Signs + '⌥';
  if Item.ShortCut and scShift <> 0 then
    Signs := Signs + '⇧';
  if Item.ShortCut and scCtrl <> 0 then
    Signs := Signs + '⌘';
  Keys := Signs + Keys;
{$else}
  if Item.ShortCut and scAlt <> 0 then
    Keys := 'Alt+' + Keys;
  if Item.ShortCut and scCtrl <> 0 then
    Keys := 'Ctrl+' + Keys;
  if Item.ShortCut and scShift <> 0 then
    Keys := 'Shift+' + Keys;
{$endif}
  Result := Format('%s (%s)', [Result, Keys]);
end;

{ TTabStrip }

constructor TTabStrip.Create(AOwner: TComponent);
begin
  FActive := -1;
  FTitles := TStringList.Create;
  FKinds := TStringList.Create;
  inherited Create(AOwner);
  FListPopup := TPopupMenu.Create(Self);
  Background := UiStrip;
  DragsWindow := True;
  Height := TabStripHeight;
end;

destructor TTabStrip.Destroy;
begin
  FTitles.Free;
  FKinds.Free;
  inherited Destroy;
end;

{ A form made on another system has the height of that one. The tabs would not reach the row below. }
procedure TTabStrip.Loaded;
begin
  inherited Loaded;
  Height := TabStripHeight;
end;

procedure TTabStrip.SetTabs(Titles, Kinds: TStrings; Modified: TBits; Active: Integer);
var
  I: Integer;
begin
  FTitles.Assign(Titles);
  FKinds.Assign(Kinds);
  for I := 0 to FTitles.Count - 1 do
    FTitles.Objects[I] := TObject(PtrInt(Ord(Modified[I])));
  FActive := Active;
  Renew;
end;

procedure TTabStrip.Arrange;
const
  HomeWidth = 40;
  { Enough for the sign, a few letters and the button }
  Least = 104;
var
  Left, TabWidth, Room: Double;
  I: Integer;
  Part, Tab: TUiPart;
begin
  Left := 8;
{$ifdef DARWIN}
  { Room for the three buttons of the window }
  Left := Max(78, Backend.TitleButtonsWidth);
{$endif}
  Part := AddPart(upCustom, Left, TabTop, HomeWidth, TabHeight);
  Part.Data := 'home';
  Part.Hint := '홈';
  Part.Tag := -1;
  Part.OnClick := TabClick;
  Part.OnDraw := DrawTab;
  Left := Left + HomeWidth;
  TabWidth := 0;
  Room := Width - Left - 60;
  FShown := FTitles.Count;
  if FShown > 0 then
  begin
    if Room / FShown < Least then
    begin
      { The others are in a list at the end. }
      Room := Room - 32;
      FShown := EnsureRange(Trunc(Room / Least), 1, FShown);
    end;
    TabWidth := EnsureRange(Room / FShown, 60, 240);
  end;
  if FActive >= FFirst + FShown then
    FFirst := FActive - FShown + 1;
  if (FActive >= 0) and (FActive < FFirst) then
    FFirst := FActive;
  FFirst := EnsureRange(FFirst, 0, FTitles.Count - FShown);
  for I := FFirst to FFirst + FShown - 1 do
  begin
    Part := AddPart(upCustom, Left, TabTop, TabWidth, TabHeight, FTitles[I]);
    Part.Data := FKinds[I];
    Part.Hint := FTitles[I];
    Part.Tag := I;
    Part.Checked := FTitles.Objects[I] <> nil;
    Part.OnClick := TabClick;
    Part.OnDraw := DrawTab;
    Tab := Part;
    Part := AddPart(upIcon, Left + TabWidth - 28, TabMiddle - 10, 20, 20);
    if I <> FActive then
      Part.Host := Tab;
    Part.Icon := 'Close';
    Part.Color := UiSecondary;
    Part.Hint := '탭 닫기';
    Part.Tag := I;
    Part.OnClick := CloseClick;
    Left := Left + TabWidth;
  end;
  if FShown < FTitles.Count then
  begin
    Part := AddPart(upIcon, Left + 4, TabMiddle - 14, 28, 28);
    Part.Icon := 'More';
    Part.Color := UiSecondary;
    Part.Hint := '열린 문서 모두 보기';
    Part.OnClick := ListClick;
    Left := Left + 32;
  end;
  Part := AddPart(upIcon, Left + 6, TabMiddle - 14, 28, 28);
  Part.Icon := 'Plus';
  Part.Color := UiSecondary;
  Part.Hint := '새로 만들기';
  Part.OnClick := OnNew;
end;

procedure TTabStrip.DrawTab(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Path: TVectorPath;
  Middle, Left: Double;
  Ink: TColor;
begin
  Middle := TabMiddle;
  Ink := UiSecondary;
  if Part.Tag = FActive then
  begin
    Ink := UiText;
    { Open below, with small feet where it meets the row }
    Path := TVectorPath.Create;
    try
      Path.MoveTo(Part.X - 8, Part.Y + Part.Height);
      Path.CurveTo(Part.X - 3, Part.Y + Part.Height, Part.X, Part.Y + Part.Height - 3, Part.X,
        Part.Y + Part.Height - 8);
      Path.Arc(Part.X + 10, Part.Y + 10, 10, 180, 90);
      Path.Arc(Part.X + Part.Width - 10, Part.Y + 10, 10, 270, 90);
      Path.LineTo(Part.X + Part.Width, Part.Y + Part.Height - 8);
      Path.CurveTo(Part.X + Part.Width, Part.Y + Part.Height - 3, Part.X + Part.Width + 3,
        Part.Y + Part.Height, Part.X + Part.Width + 8, Part.Y + Part.Height);
      Path.Close;
      ACanvas.FillColor := UiSurface;
      ACanvas.StrokeColor := clNone;
      ACanvas.DrawPath(Path);
    finally
      Path.Free;
    end;
  end
  else if Part.IsUnder then
    DrawBox(ACanvas, Part.X + 2, Middle - TabGlow div 2, Part.Width - 4, TabGlow, 6, UiCanvas)
  { A line between two tabs that both lie behind }
  else if (Part.Tag + 1 <> FActive) and ((Part.Tag >= 0) or (FTitles.Count > 0)) then
    DrawBox(ACanvas, Part.X + Part.Width - 1, Middle - 8, 1, 16, 0, TColor($D0CCC9));
  if Part.Tag < 0 then
  begin
    DrawIcon(ACanvas, 'Home', Part.X + 10, Middle - 10, Ink);
    Exit;
  end;
  Left := Part.X + 12;
  DrawFileIcon(ACanvas, Part.Data, Left, Middle - 8, 16);
  Left := Left + 22;
  { Not saved yet }
  if Part.Checked then
  begin
    DrawBox(ACanvas, Left, Middle - 3, 6, 6, 3, UiAccent);
    Left := Left + 11;
  end;
  DrawLabel(ACanvas, Left, Middle, Fit(Part.Caption, Part.X + Part.Width - 30 - Left, 13), 13, Ink);
end;

procedure TTabStrip.TabClick(Sender: TObject);
begin
  if Assigned(FOnSelect) then
    FOnSelect(Self, TUiPart(Sender).Tag);
end;

{ All tabs as a menu, when there is no room for them }
procedure TTabStrip.ListClick(Sender: TObject);
var
  I: Integer;
  Item: TMenuItem;
begin
  FListPopup.Items.Clear;
  for I := 0 to FTitles.Count - 1 do
  begin
    Item := NewItem(StringReplace(FTitles[I], '&', '&&', [rfReplaceAll]), scNone, ListPick,
      FListPopup);
    Item.Tag := I;
    Item.Checked := I = FActive;
    FListPopup.Items.Add(Item);
  end;
  FListPopup.PopupAt(Self, Round(TUiPart(Sender).X), Height - 2);
end;

procedure TTabStrip.ListPick(Sender: TObject);
begin
  if Assigned(FOnSelect) then
    FOnSelect(Self, TMenuItem(Sender).Tag);
end;

procedure TTabStrip.CloseClick(Sender: TObject);
begin
  if Assigned(FOnCloseTab) then
    FOnCloseTab(Self, TUiPart(Sender).Tag);
end;

{ TRibbon }

constructor TRibbon.Create(AOwner: TComponent);
begin
  FSets := TStringList.Create;
  FSets.OwnsObjects := True;
  FPages := TStringList.Create;
  FColors := TStringList.Create;
  inherited Create(AOwner);
  FListPopup := TPopupMenu.Create(Self);
  Height := QuickHeight + 1;
end;

destructor TRibbon.Destroy;
begin
  FSets.Free;
  FPages.Free;
  FColors.Free;
  inherited Destroy;
end;

procedure TRibbon.BeginTools(const Kind: string);
begin
  FKind := Kind;
  FTools := TStringList.Create;
  FSets.AddObject(Kind, FTools);
end;

procedure TRibbon.BeginPage(const Caption: string);
begin
  if FPages.IndexOfName(FKind) < 0 then
    FPages.Add(FKind + '=' + Caption);
  FTools := TStringList.Create;
  FSets.AddObject(FKind + '#' + Caption, FTools);
end;

procedure TRibbon.AddRow;
begin
  FTools.Add('/');
end;

procedure TRibbon.AddLarge(const Icon: string; Item: TMenuItem);
begin
  FTools.AddObject('!' + Icon, Item);
end;

procedure TRibbon.AddChoice(const Icon: string; Menu: TMenuItem);
begin
  FTools.AddObject('+' + Icon, Menu);
end;

procedure TRibbon.SetColor(const Icon: string; Color: TColor);
begin
  FColors.Values[Icon] := IntToStr(Color);
end;

function TRibbon.GetPage: string;
begin
  Result := FPages.Values[FToolSet];
end;

procedure TRibbon.SetPage(const Value: string);
begin
  if (Value = Page) or (FSets.IndexOf(FToolSet + '#' + Value) < 0) then Exit;
  FPages.Values[FToolSet] := Value;
  Renew;
end;

procedure TRibbon.PageClick(Sender: TObject);
begin
  Page := TUiPart(Sender).Caption;
end;

procedure TRibbon.AddTool(const Icon: string; Item: TMenuItem);
begin
  FTools.AddObject(Icon, Item);
end;

procedure TRibbon.AddList(const Icon: string; Menu: TMenuItem; Wide: Integer);
begin
  FTools.AddObject(Format('%s=%d', [Icon, Wide]), Menu);
end;

procedure TRibbon.AddGap;
begin
  FTools.Add('');
end;

procedure TRibbon.SetItems(Save, Print, Undo, Redo, AutoSave: TMenuItem);
begin
  FSaveItem := Save;
  FPrintItem := Print;
  FUndoItem := Undo;
  FRedoItem := Redo;
  FAutoSaveItem := AutoSave;
end;

procedure TRibbon.SetToolSet(const Value: string);
begin
  if Value = FToolSet then Exit;
  FToolSet := Value;
  FTools := nil;
  { A kind that has no tools of its own does not have an empty row for them. }
  if (FSets.IndexOf(Value) >= 0) and ((FPages.IndexOfName(Value) >= 0) or
    (TStringList(FSets.Objects[FSets.IndexOf(Value)]).Count > 0)) then
    FTools := TStringList(FSets.Objects[FSets.IndexOf(Value)]);
  if Page <> '' then
    Height := QuickHeight + PageHeight + 1
  else
    Height := QuickHeight + Ord(FTools <> nil) * ToolsHeight + 1;
  Renew;
end;

procedure TRibbon.SetStatus(const Value: string);
begin
  if Value = FStatus then Exit;
  FStatus := Value;
  Renew;
end;

procedure TRibbon.Arrange;
const
  QuickTop = 7;
  ToolTop = QuickHeight + 5;
var
  Left: Double;
  I, J: Integer;
  Part: TUiPart;
  Menu: TMenuItem;
  Shown: string;

  function Add(Kind: TUiPartKind; const Icon, Caption: string; Item: TMenuItem;
    Top, Wide: Double): TUiPart;
  begin
    Result := AddPart(Kind, Left, Top, Wide, 28, Caption);
    Result.Icon := Icon;
    Result.Item := Item;
    if Caption = '' then
      Result.Hint := HintOf(Item);
    Left := Left + Wide + 2;
  end;

begin
  if FSaveItem = nil then Exit;
  Part := AddPart(upLine, 0, Height - 1, Width, 1);
  Part.Color := UiBorder;
  Left := 12;
  Add(upQuick, 'Save', '', FSaveItem, QuickTop, 30);
  Add(upQuick, 'Undo', '', FUndoItem, QuickTop, 30);
  Add(upQuick, 'Redo', '', FRedoItem, QuickTop, 30);
  { Where a kind does not print there is no gap. }
  if FPrintItem.Visible and FPrintItem.Enabled then
    Add(upQuick, 'Print', '', FPrintItem, QuickTop, 30);
  Left := Left + 6;
  Part := Add(upSwitch, '', '자동 저장', FAutoSaveItem, QuickTop,
    Ceil(WidthOf('자동 저장', 12)) + UiSwitchText + 4);
  Part.Size := 12;
  Part.Color := UiSecondary;
  Part.Hint := '30초마다, 그리고 다른 창으로 넘어갈 때 저장합니다';
  Left := Left + 10;
  if Page <> '' then
    for I := 0 to FSets.Count - 1 do
      if Pos(FToolSet + '#', FSets[I]) = 1 then
      begin
        Shown := Copy(FSets[I], Length(FToolSet) + 2, MaxInt);
        Part := AddPart(upCustom, Left, 0, Ceil(WidthOf(Shown, 13, True)) + 24, QuickHeight, Shown);
        Part.Checked := Shown = Page;
        Part.OnClick := PageClick;
        Part.OnDraw := DrawPageTab;
        Left := Left + Part.Width;
      end;
  if (FTools = nil) and (FAiItem <> nil) and FAiItem.Visible then
  begin
    Part := Add(upTool, 'Ai', '', FAiItem, QuickTop, 32);
    Part.Color := UiAccent;
    Left := Left + 8;
  end;
  if (Page <> '') and (FStatus <> '') then
  begin
    { At the right, so that it does not run into the tabs }
    Shown := Fit(FStatus, Max(0, Width - Left - 28), 12);
    AddText(Width - 16 - WidthOf(Shown, 12), 13, WidthOf(Shown, 12) + 2, Shown, 12, UiSecondary);
  end
  else if FStatus <> '' then
    AddText(Left, 13, Max(0, Width - Left - 12), FStatus, 12, UiSecondary);
  if FTools = nil then Exit;
  if Page <> '' then
  begin
    ArrangePage;
    Exit;
  end;

  Left := AddAi;
  for I := 0 to FTools.Count - 1 do
    if FTools[I] = '' then
    begin
      Part := AddPart(upLine, Left + 8, ToolTop + 4, 1, 20);
      Part.Color := UiBorder;
      Left := Left + 19;
    end
    else if FTools.Names[I] <> '' then
    begin
      Menu := TMenuItem(FTools.Objects[I]);
      if FTools.Names[I] <> 'None' then
      begin
        Part := AddPart(upText, Left + 4, ToolTop, 20, 28);
        Part.Icon := FTools.Names[I];
        Left := Left + 28;
      end;
      Part := AddPart(upDrop, Left, ToolTop, StrToInt(FTools.ValueFromIndex[I]), 28);
      Part.Data := Menu.Name;
      Part.Tag := I;
      Part.Hint := HintOf(Menu);
      Part.Enabled := Menu.Enabled;
      Part.OnClick := ListClick;
      { Without a choice, what the list is for }
      Part.Caption := StringReplace(Menu.Caption, '&', '', []);
      for J := 0 to Menu.Count - 1 do
        if Menu[J].Checked then
          Part.Caption := StringReplace(Menu[J].Caption, '&', '', []);
      Left := Left + Part.Width + 6;
    end
    else
      Add(upTool, FTools[I], '', TMenuItem(FTools.Objects[I]), ToolTop, 32);
end;

{ The place where the other tools begin }
function TRibbon.AddAi: Double;
var
  Part: TUiPart;
  Line: TUiPart;
begin
  Result := 12;
  if (FAiItem = nil) or not FAiItem.Visible then Exit;
  if Page <> '' then
  begin
    Part := AddPart(upCustom, Result, QuickHeight + 6, 46, 60, 'AI');
    Part.OnDraw := DrawLarge;
    Line := AddPart(upLine, Result + 52, QuickHeight + 12, 1, 48);
    Result := Result + 59;
  end
  else
  begin
    Part := AddPart(upTool, Result, QuickHeight + 5, 32, 28);
    Line := AddPart(upLine, Result + 42, QuickHeight + 9, 1, 20);
    Result := Result + 53;
  end;
  Line.Color := UiBorder;
  Part.Icon := 'Ai';
  Part.Color := UiAccent;
  Part.Item := FAiItem;
  Part.Hint := HintOf(FAiItem);
end;

procedure TRibbon.ArrangePage;
const
  RowTops: array[0..1] of Integer = (QuickHeight + 6, QuickHeight + 38);
  MoreWidth = 44;
var
  { Where the first group begins, where this one began, and where it ends so far }
  First, Start, Left, Right: Double;
  Row, I, J: Integer;
  Tools: TStringList;
  Name: string;
  Item: TMenuItem;
  Part: TUiPart;

  { What is below the sign of a large tool }
  function LargeName(AItem: TMenuItem): string;
  begin
    Result := StringReplace(StringReplace(AItem.Caption, '&', '', []), '...', '', []);
    { The keys stand in the hint. }
    if Pos(' (', Result) > 0 then
      Result := Copy(Result, 1, Pos(' (', Result) - 1);
  end;

  function ToolWidth(Index: Integer): Double;
  begin
    if Tools[Index][1] = '!' then
      Result := Max(46, Ceil(WidthOf(LargeName(TMenuItem(Tools.Objects[Index])), 11)) + 14 +
        12 * Ord(TMenuItem(Tools.Objects[Index]).Count > 0))
    else if Tools[Index][1] = '+' then
      Result := 42
    else if Tools.Names[Index] <> '' then
      Result := StrToInt(Tools.ValueFromIndex[Index])
    else
      Result := 30;
  end;

  { How many tools there is room for. Groups are not divided. }
  function CountThatFits: Integer;
  var
    K: Integer;
  begin
    Result := 0;
    Start := First;
    Left := Start;
    Right := Start;
    for K := 0 to Tools.Count - 1 do
      if Tools[K] = '' then
      begin
        if Right + 6 + MoreWidth <= Width then
          Result := K;
        Start := Right + 13;
        Left := Start;
        Right := Start;
      end
      else if Tools[K] = '/' then
        Left := Start
      else
      begin
        Left := Left + ToolWidth(K) + 2;
        Right := Max(Right, Left);
      end;
    if Right <= Width - 6 then
      Result := Tools.Count;
  end;

begin
  Tools := TStringList(FSets.Objects[FSets.IndexOf(FToolSet + '#' + Page)]);
  FTools := Tools;
  First := AddAi;
  FMoreFrom := CountThatFits;
  Start := First;
  Left := Start;
  Right := Start;
  Row := 0;
  for I := 0 to FMoreFrom - 1 do
  begin
    Name := Tools[I];
    Item := TMenuItem(Tools.Objects[I]);
    if Name = '' then
    begin
      Part := AddPart(upLine, Right + 6, RowTops[0] + 6, 1, 48);
      Part.Color := UiBorder;
      Start := Right + 13;
      Left := Start;
      Right := Start;
      Row := 0;
      Continue;
    end;
    if Name = '/' then
    begin
      Left := Start;
      Row := 1;
      Continue;
    end;
    if Name[1] = '!' then
    begin
      Part := AddPart(upCustom, Left, RowTops[0], ToolWidth(I), 60, LargeName(Item));
      Part.Icon := Copy(Tools[I], 2, MaxInt);
      Part.OnDraw := DrawLarge;
    end
    else if Name[1] = '+' then
    begin
      Part := AddPart(upCustom, Left, RowTops[Row], ToolWidth(I), 28);
      Part.Icon := Copy(Name, 2, MaxInt);
      Part.OnDraw := DrawChoice;
    end
    else if Tools.Names[I] <> '' then
    begin
      Part := AddPart(upDrop, Left, RowTops[Row], ToolWidth(I), 28);
      Part.Data := Item.Name;
      Part.Enabled := Item.Enabled;
      { Something that is not in the list }
      Part.Caption := Item.Hint;
      for J := 0 to Item.Count - 1 do
        if Item[J].Checked then
          Part.Caption := StringReplace(Item[J].Caption, '&', '', []);
    end
    else if FColors.IndexOfName(Name) >= 0 then
    begin
      Part := AddPart(upCustom, Left, RowTops[Row], ToolWidth(I), 28);
      Part.Icon := Name;
      Part.OnDraw := DrawChoice;
    end
    else
    begin
      Part := AddPart(upTool, Left, RowTops[Row], ToolWidth(I), 28);
      Part.Icon := Name;
    end;
    Part.Tag := I;
    Part.Hint := HintOf(Item);
    if Item.Count > 0 then
    begin
      Part.Enabled := Item.Enabled;
      Part.OnClick := ListClick;
    end
    else
      Part.Item := Item;
    Left := Left + Part.Width + 2;
    Right := Max(Right, Left);
  end;
  if FMoreFrom < Tools.Count then
  begin
    AddPart(upLine, Right + 6, RowTops[0] + 6, 1, 48).Color := UiBorder;
    Part := AddPart(upTool, Right + 11, RowTops[0], 28, 60);
    Part.Icon := 'More';
    Part.Hint := '도구 더 보기';
    Part.OnClick := MoreClick;
  end;
end;

{ The tools that there is no room for, as a menu }
procedure TRibbon.MoreClick(Sender: TObject);

  procedure AddCopy(Parent, Source: TMenuItem);
  var
    I: Integer;
    Item: TMenuItem;
  begin
    if Source.Caption = '-' then
    begin
      Parent.Add(NewItem('-', scNone, nil, FListPopup));
      Exit;
    end;
    Item := NewItem(Source.Caption, scNone, nil, FListPopup);
    Item.Enabled := Source.Enabled;
    Item.Checked := Source.Checked;
    Parent.Add(Item);
    if Source.Count = 0 then
    begin
      Item.Tag := PtrInt(Source);
      Item.OnClick := MorePick;
    end;
    for I := 0 to Source.Count - 1 do
      AddCopy(Item, Source[I]);
  end;

var
  I: Integer;
begin
  FListPopup.Items.Clear;
  for I := FMoreFrom + Ord(FTools[FMoreFrom] = '') to FTools.Count - 1 do
    if FTools[I] = '' then
      FListPopup.Items.Add(NewItem('-', scNone, nil, FListPopup))
    else if FTools[I] <> '/' then
      AddCopy(FListPopup.Items, TMenuItem(FTools.Objects[I]));
  FListPopup.PopupAt(Self, Round(TUiPart(Sender).X),
    Round(TUiPart(Sender).Y + TUiPart(Sender).Height + 2));
end;

procedure TRibbon.MorePick(Sender: TObject);
begin
  TMenuItem(Pointer(TMenuItem(Sender).Tag)).Click;
end;

procedure TRibbon.DrawPageTab(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Ink: TColor;
begin
  Ink := UiSecondary;
  if Part.Checked then
  begin
    Ink := UiAccentDark;
    DrawBox(ACanvas, Part.X + 12, QuickHeight - 3, Part.Width - 24, 2, 1, UiAccent);
  end
  else if Part.IsHot then
    DrawBox(ACanvas, Part.X + 2, 7, Part.Width - 4, 28, 6, UiHover);
  DrawLabel(ACanvas, Part.X + 12, 21, Part.Caption, 13, Ink, Part.Checked);
end;

procedure TRibbon.DrawLarge(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Ink: TColor;
  Wide, OldX, OldY, OldScale: Double;
begin
  Ink := UiText;
  if Part.IsChecked then
  begin
    Ink := UiAccentDark;
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 6, UiAccentSoft);
  end
  else if Part.IsPressed then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 6, UiHoverStrong)
  else if Part.IsHot then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 6, UiHover);
  if not Part.IsEnabled then
    Ink := MixColor(UiSurface, Ink, 0.4);
  { A little larger than the others }
  OldX := ACanvas.OffsetX;
  OldY := ACanvas.OffsetY;
  OldScale := ACanvas.Scale;
  ACanvas.OffsetX := OldX + OldScale * (Part.X + Part.Width / 2 - 12);
  ACanvas.OffsetY := OldY + OldScale * (Part.Y + 7);
  ACanvas.Scale := OldScale * 1.2;
  if (Part.Item <> nil) and (Part.Item = FAiItem) and Part.IsEnabled then
    DrawIcon(ACanvas, Part.Icon, 0, 0, UiAccent)
  else
    DrawIcon(ACanvas, Part.Icon, 0, 0, Ink);
  ACanvas.OffsetX := OldX;
  ACanvas.OffsetY := OldY;
  ACanvas.Scale := OldScale;
  Wide := WidthOf(Part.Caption, 11);
  if Part.Item = nil then
  begin
    DrawIcon(ACanvas, 'Down', Part.X + (Part.Width + Wide) / 2 - 5, Part.Y + 40, Ink);
    Wide := Wide + 12;
  end;
  DrawLabel(ACanvas, Part.X + (Part.Width - Wide) / 2, Part.Y + 46, Part.Caption, 11, Ink);
end;

{ A sign with a color below it, or with an arrow for its list }
procedure TRibbon.DrawChoice(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Ink: TColor;
begin
  Ink := UiText;
  if Part.IsPressed then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 6, UiHoverStrong)
  else if Part.IsHot then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 6, UiHover);
  if not Part.IsEnabled then
    Ink := MixColor(UiSurface, Ink, 0.4);
  if FColors.IndexOfName(Part.Icon) >= 0 then
  begin
    DrawIcon(ACanvas, Part.Icon, Part.X + 5, Part.Y + 2, Ink);
    DrawBox(ACanvas, Part.X + 7, Part.Y + 21, 16, 4, 1, TColor(StrToInt(FColors.Values[Part.Icon])),
      UiBorderStrong);
    Exit;
  end;
  DrawIcon(ACanvas, Part.Icon, Part.X + 5, Part.Y + 4, Ink);
  DrawIcon(ACanvas, 'Down', Part.X + 27, Part.Y + 8, Ink);
end;

procedure TRibbon.ListClick(Sender: TObject);
var
  I: Integer;
  Item: TMenuItem;
begin
  FListMenu := TMenuItem(FTools.Objects[TUiPart(Sender).Tag]);
  FListPopup.Items.Clear;
  for I := 0 to FListMenu.Count - 1 do
  begin
    Item := NewItem(FListMenu[I].Caption, scNone, ListPick, FListPopup);
    Item.Tag := I;
    Item.RadioItem := True;
    Item.Checked := FListMenu[I].Checked;
    Item.Enabled := FListMenu[I].Enabled;
    FListPopup.Items.Add(Item);
  end;
  FListPopup.PopupAt(Self, Round(TUiPart(Sender).X),
    Round(TUiPart(Sender).Y + TUiPart(Sender).Height + 2));
end;

procedure TRibbon.ListPick(Sender: TObject);
begin
  FListMenu[TMenuItem(Sender).Tag].Click;
end;

{ TSheetBar }

constructor TSheetBar.Create(AOwner: TComponent);
begin
  FSheets := TStringList.Create;
  FPercent := 100;
  inherited Create(AOwner);
  Height := SheetBarHeight;
end;

destructor TSheetBar.Destroy;
begin
  FSheets.Free;
  inherited Destroy;
end;

procedure TSheetBar.SetText(const Value: string);
begin
  if (FSheets.Count = 0) and (Value = FText) then Exit;
  FSheets.Clear;
  FText := Value;
  Renew;
end;

procedure TSheetBar.SetSheets(Names: TStrings; Active: Integer; const ItemName: string);
begin
  if (Active <> FActive) or not Names.Equals(FSheets) then
    FShownWidth := -1;
  FText := '';
  FItemName := ItemName;
  FSheets.Assign(Names);
  FActive := Active;
  Renew;
end;

procedure TSheetBar.SetPercent(Value: Integer);
begin
  if Value = FPercent then Exit;
  FPercent := Value;
  Renew;
end;

procedure TSheetBar.SetNote(const Value: string);
begin
  if Value = FNote then Exit;
  FNote := Value;
  Renew;
end;

procedure TSheetBar.Arrange;
const
  ArrowsWidth = 50;
var
  Left, Wide, Room, Space: Double;
  I: Integer;
  Part: TUiPart;
  Overflows: Boolean;

  function TabWidth(Index: Integer): Double;
  begin
    Result := Min(220, Ceil(WidthOf(FSheets[Index], 13)) + 24) + 24 * Ord(Index = FActive);
  end;

  { The room that these tabs need }
  function WidthOfTabs(First, Last: Integer): Double;
  var
    K: Integer;
  begin
    Result := 0;
    for K := First to Last do
      Result := Result + TabWidth(K) + 2;
  end;

begin
  Left := 12;
  Room := 100;
  if FNote <> '' then
    Room := Min(Width / 2, Room + Ceil(WidthOf(FNote, 12)) + 16);
  Space := Width - Room - Left;
  Overflows := (FSheets.Count > 0) and (WidthOfTabs(0, FSheets.Count - 1) > Space);
  if Overflows then
  begin
    { Arrows at the left lead to the others. }
    Space := Space - ArrowsWidth;
    FFirst := EnsureRange(FFirst, 0, FSheets.Count - 1);
    if FShownWidth <> Width then
    begin
      FFirst := Min(FFirst, Max(0, FActive));
      while (FFirst < FActive) and (WidthOfTabs(FFirst, FActive) > Space) do
        Inc(FFirst);
    end;
    while (FFirst > 0) and (WidthOfTabs(FFirst - 1, FSheets.Count - 1) <= Space) do
      Dec(FFirst);
    Left := Left + ArrowsWidth;
  end
  else
    FFirst := 0;
  FShownWidth := Width;
  I := FFirst;
  while I < FSheets.Count do
  begin
    Wide := TabWidth(I);
    if (Left + Wide > Width - Room) and (I > FFirst) then Break;
    Part := AddPart(upCustom, Left, 3, Wide, 24, FSheets[I]);
    Part.Tag := I;
    Part.Hint := FSheets[I];
    Part.OnClick := SheetClick;
    Part.OnDblClick := SheetDblClick;
    Part.OnDraw := DrawSheet;
    if I = FActive then
    begin
      Part := AddPart(upIcon, Left + Wide - 23, 4, 22, 22);
      Part.Icon := 'Close';
      Part.Color := MixColor(UiAccentSoft, UiAccentDark, 0.6);
      Part.Hint := FItemName + ' 삭제';
      Part.Tag := I;
      Part.Enabled := FSheets.Count > 1;
      Part.OnClick := SheetDelete;
    end;
    Left := Left + Wide + 2;
    Inc(I);
  end;
  if Overflows then
  begin
    Part := AddPart(upIcon, 8, 4, 22, 22);
    Part.Icon := 'Earlier';
    Part.Color := UiSecondary;
    Part.Hint := '앞쪽 ' + FItemName;
    Part.Enabled := FFirst > 0;
    Part.Tag := -1;
    Part.OnClick := ScrollClick;
    Part := AddPart(upIcon, 32, 4, 22, 22);
    Part.Icon := 'Later';
    Part.Color := UiSecondary;
    Part.Hint := '뒤쪽 ' + FItemName;
    Part.Enabled := I < FSheets.Count;
    Part.Tag := 1;
    Part.OnClick := ScrollClick;
  end;
  if FSheets.Count = 0 then
    AddText(Left, 6, Max(0, Width - Left - 100), FText, 12, UiMuted)
  else
  begin
    Part := AddPart(upIcon, Left, 4, 22, 22);
    Part.Icon := 'Plus';
    Part.Color := UiSecondary;
    Part.Hint := FItemName + ' 추가';
    Part.OnClick := OnAdd;
  end;
  if FNote <> '' then
    AddText(Width - Room + 32, 6, Room - 100, FNote, 12, UiSecondary);
  Part := AddPart(upQuick, Width - 64, 3, 56, 24, IntToStr(FPercent) + '%');
  Part.Size := 12;
  Part.Color := UiSecondary;
  Part.Hint := '원래 크기';
  Part.OnClick := OnZoomReset;
end;

procedure TSheetBar.DrawSheet(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Ink: TColor;
begin
  Ink := UiSecondary;
  if Part.Tag = FActive then
  begin
    Ink := UiAccentDark;
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 6, UiAccentSoft);
  end
  else if Part.IsHot then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 6, UiHover);
  DrawLabel(ACanvas, Part.X + 12, Part.Y + 12, Fit(Part.Caption, Part.Width - 24 -
    24 * Ord(Part.Tag = FActive), 13), 13, Ink);
end;

procedure TSheetBar.SheetClick(Sender: TObject);
begin
  if Assigned(FOnSelect) then
    FOnSelect(Self, TUiPart(Sender).Tag);
end;

procedure TSheetBar.SheetDblClick(Sender: TObject);
begin
  if Assigned(FOnRename) then
    FOnRename(Self, TUiPart(Sender).Tag);
end;

procedure TSheetBar.ScrollClick(Sender: TObject);
begin
  Inc(FFirst, TUiPart(Sender).Tag);
  Renew;
end;

procedure TSheetBar.SheetDelete(Sender: TObject);
begin
  if Assigned(FOnDelete) then
    FOnDelete(Self, TUiPart(Sender).Tag);
end;

end.
