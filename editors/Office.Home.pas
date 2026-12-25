{ The page that a window starts with: new documents, and the files from before }
unit Office.Home;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Vcl.Graphics, Vcl.Controls, Vcl.VectorGraphics, Office.Ui, Office.Editor;

type
  { Takes the place of the editor as long as no document is in front }
  TOfficeHome = class(TOfficeSurface)
  private
    FEditor: TOfficeEditor;
    FNoFiles: TStringList;
    { They belong to the program. }
    FRecent, FStarred: TStrings;
    FAsk: string;
    FFilter: Integer;
    FShowsStarred: Boolean;
    FOnAgent, FOnClear, FOnSettings: TNotifyEvent;
    FHasAgent: Boolean;
    FNewVersion, FTitle: string;
    FOnRemove, FOnStar: TFileEvent;
    function AddRow(const FileName: string; Left, Top, Wide: Double): Boolean;
    procedure DrawNav(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure DrawRow(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure DrawTile(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure EditorChanged(Sender: TObject);
    procedure FilterClick(Sender: TObject);
    procedure NavClick(Sender: TObject);
    procedure OpenClick(Sender: TObject);
    procedure RemoveClick(Sender: TObject);
    procedure RowClick(Sender: TObject);
    procedure StarClick(Sender: TObject);
    procedure SetEditor(Value: TOfficeEditor);
    procedure SetHasAgent(Value: Boolean);
    procedure SetNewVersion(const Value: string);
    procedure SetTitle(const Value: string);
    procedure TileClick(Sender: TObject);
  protected
    procedure Arrange; override;
    procedure DrawFixed(ACanvas: TVectorCanvas); override;
    procedure Loaded; override;
    procedure Notification(AComponent: TComponent; Operation: TOperation); override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { The lists of files. They stay those of the program. }
    procedure SetFiles(Recent, Starred: TStrings);
    { Whether the list is that of the starred files }
    property ShowsStarred: Boolean read FShowsStarred;
    { A newer version of the program, or '' }
    property NewVersion: string read FNewVersion write SetNewVersion;
  published
    property Align;
    property Anchors;
    { Makes and opens the documents. Only what it can open is offered here. }
    property Editor: TOfficeEditor read FEditor write SetEditor;
    property HasAgent: Boolean read FHasAgent write SetHasAgent default False;
    { The name of the program }
    property Title: string read FTitle write SetTitle;
    property OnAgent: TNotifyEvent read FOnAgent write FOnAgent;
    property OnClear: TNotifyEvent read FOnClear write FOnClear;
    { Takes a file out of the list, but leaves it on the disk }
    property OnRemove: TFileEvent read FOnRemove write FOnRemove;
    property OnSettings: TNotifyEvent read FOnSettings write FOnSettings;
    property OnStar: TFileEvent read FOnStar write FOnStar;
  end;

{ The kind of a file for its sign: 'mindmap', 'markdown', 'diagram', 'sheet', 'word',
  'slide', 'hwp', 'pdf', 'epub', 'board', 'image', 'html'
  or 'text' }
function FileKind(const FileName: string): string;
{ On a disk that can be taken out, or on the network }
function IsOnOtherDisk(const FileName: string): Boolean;

implementation

uses
  DateUtils, Math, Office.Drawio.Document, Office.Board.Session, Office.Image.Codec,
  Office.ImageView;

const
  SideWidth = 232;
  RowHeight = 44;
  SizeWidth = 80;
  DateWidth = 130;
  ButtonsWidth = 72;

function IsOnOtherDisk(const FileName: string): Boolean;
begin
  Result := Copy(FileName, 1, 9) = '/Volumes/';
end;

function FileKind(const FileName: string): string;
var
  Extension: string;
begin
  Extension := LowerCase(ExtractFileExt(FileName));
  if Extension = '.xmind' then
    Result := 'mindmap'
  else if (Extension = '.md') or (Extension = '.markdown') then
    Result := 'markdown'
  else if DiagramFormatOf(FileName) in [dfDrawio, dfDio, dfSvg, dfPng] then
    Result := 'diagram'
  else if SameText(ExtractFileExt(FileName), '.xlsx') or
    SameText(ExtractFileExt(FileName), '.xlsm') then
    Result := 'sheet'
  else if SameText(ExtractFileExt(FileName), '.docx') or
    SameText(ExtractFileExt(FileName), '.docm') or
    SameText(ExtractFileExt(FileName), '.odt') then
    Result := 'word'
  else if SameText(ExtractFileExt(FileName), '.pptx') or
    SameText(ExtractFileExt(FileName), '.pptm') then
    Result := 'slide'
  else if (Extension = '.hwp') or (Extension = '.hwpx') then
    Result := 'hwp'
  else if Extension = '.pdf' then
    Result := 'pdf'
  else if (Extension = '.whiteboard') or IsExcalidrawName(FileName) then
    Result := 'board'
  else if ImageFormatOfFile(FileName) <> ifNone then
    Result := 'image'
  else if (Extension = '.html') or (Extension = '.htm') then
    Result := 'html'
  else if Extension = '.epub' then
    Result := 'epub'
  else
    Result := 'text';
end;

function SizeText(Size: Int64): string;
begin
  if Size < 1024 then
    Result := Format('%d B', [Size])
  else if Size < 1024 * 1024 then
    Result := Format('%.0f KB', [Size / 1024])
  else
    Result := Format('%.1f MB', [Size / 1024 / 1024]);
end;

function DateText(Date: TDateTime): string;
begin
  if DateOf(Date) = DateOf(Now) then
    Result := FormatDateTime('"오늘" hh:nn', Date)
  else if DateOf(Date) = DateOf(Now) - 1 then
    Result := FormatDateTime('"어제" hh:nn', Date)
  else
    Result := FormatDateTime('yyyy"." m"." d"."', Date);
end;

{ With ~ for the folder of the user }
function FolderText(const FileName: string): string;
begin
  Result := ExcludeTrailingPathDelimiter(ExtractFilePath(FileName));
  if Pos(GetUserDir, Result + PathDelim) = 1 then
    Result := '~' + PathDelim + Copy(Result, Length(GetUserDir) + 1, MaxInt);
end;

constructor TOfficeHome.Create(AOwner: TComponent);
const
  Asks: array[0..5] of string = ('오늘은 무엇을 만들까요?', '어떤 문서를 열까요?',
    '무슨 작업을 하고 있나요?', '오늘 어디서부터 시작할까요?', '새로운 걸 만들어 볼까요?',
    '다음은 무엇을 할까요?');
begin
  { Another one each day }
  FAsk := Asks[DayOfTheYear(Now) mod Length(Asks)];
  FTitle := 'Arti Office';
  FNoFiles := TStringList.Create;
  FRecent := FNoFiles;
  FStarred := FNoFiles;
  inherited Create(AOwner);
end;

destructor TOfficeHome.Destroy;
begin
  Editor := nil;
  inherited Destroy;
  FNoFiles.Free;
end;

procedure TOfficeHome.Loaded;
begin
  inherited Loaded;
  { The events are there now. }
  Renew;
end;

procedure TOfficeHome.Notification(AComponent: TComponent; Operation: TOperation);
begin
  inherited Notification(AComponent, Operation);
  if (Operation = opRemove) and (AComponent = FEditor) then
    FEditor := nil;
end;

procedure TOfficeHome.SetEditor(Value: TOfficeEditor);
begin
  if Value = FEditor then Exit;
  if FEditor <> nil then
    FEditor.Unlisten(EditorChanged);
  FEditor := Value;
  if Value = nil then Exit;
  Value.FreeNotification(Self);
  Value.Listen(EditorChanged);
  EditorChanged(Value);
end;

procedure TOfficeHome.EditorChanged(Sender: TObject);
begin
  { In the IDE, both stay where they can be reached. }
  if csDesigning in ComponentState then Exit;
  Visible := not FEditor.Active;
  FEditor.Visible := FEditor.Active;
  if Visible then
    Renew;
end;

procedure TOfficeHome.SetTitle(const Value: string);
begin
  FTitle := Value;
  Renew;
end;

procedure TOfficeHome.SetFiles(Recent, Starred: TStrings);
begin
  FRecent := Recent;
  if Recent = nil then
    FRecent := FNoFiles;
  FStarred := Starred;
  if Starred = nil then
    FStarred := FNoFiles;
  Renew;
end;

procedure TOfficeHome.Arrange;
const
  Kinds: array[0..13] of string = ('', 'word', 'sheet', 'slide', 'pdf', 'hwp', 'epub', 'mindmap',
    'markdown', 'diagram', 'board', 'image', 'html',
    'text');
  KindNames: array[0..13] of string = ('전체', '워드', '스프레드시트', '프레젠테이션', 'PDF', '한글',
    'EPUB', '마인드맵', 'Markdown', '다이어그램', '화이트보드', '이미지',
    'HTML', '텍스트');
var
  Files: TStrings;
  Left, Top, Wide, Room, Step: Double;
  Count, I, InRow, Tiles: Integer;
  Part: TUiPart;

  procedure Nav(Index: Integer; const Icon, Caption: string; Count: Integer);
  begin
    Part := AddPart(upCustom, 12, 72 + 36 * Index, SideWidth - 24, 34, Caption);
    Part.Icon := Icon;
    Part.Tag := Index;
    Part.Data := IntToStr(Count);
    Part.Checked := FShowsStarred = (Index = 1);
    Part.Fixed := True;
    Part.OnClick := NavClick;
    Part.OnDraw := DrawNav;
  end;

  function Has(const Kind: string): Boolean;
  begin
    Result := (FEditor = nil) or (FEditor.FindFormat(Kind) <> nil);
  end;

  procedure Tile(const Kind, Caption: string);
  var
    Step: Double;
    Index: Integer;
  begin
    if not Has(Kind) then Exit;
    Index := Tiles;
    Inc(Tiles);
    Step := Min(156, (Wide + 8) / InRow);
    Part := AddPart(upCustom, Left + (Index mod InRow) * Step, Top + (Index div InRow) * 48,
      Step - 8, 40, Caption);
    Part.Data := Kind;
    Part.OnClick := TileClick;
    Part.OnDraw := DrawTile;
  end;

begin
  Nav(0, 'Clock', '최근', FRecent.Count);
  Nav(1, 'Star', '즐겨찾기', FStarred.Count);
  { These two open windows. }
  if FHasAgent then
  begin
    Nav(2, 'Ai', '에이전트', 0);
    Part.Data := '';
    Part.Checked := False;
    Part.OnClick := FOnAgent;
  end;
  if Assigned(FOnSettings) then
  begin
    Nav(0, 'HtmlSliders', '설정', 0);
    Part.Y := Height - 46;
    Part.Data := '';
    if FNewVersion <> '' then
      Part.Data := '새 버전 ' + FNewVersion;
    Part.Checked := False;
    Part.OnClick := FOnSettings;
  end;

  Left := SideWidth + 32;
  Wide := Width - Left - 32;
  Top := 28;
  AddText(Left, Top, Wide, FAsk, 22, UiText, True);
  Top := Top + 48;
  AddText(Left, Top, Wide, '새로 만들기', 12, UiSecondary, True);
  Part := AddPart(upFilled, Left + Wide - 112, Top - 10, 112, 32, '파일 열기');
  Part.Icon := 'Folder';
  Part.Bold := True;
  Part.OnClick := OpenClick;
  Top := Top + 28;
  { In two rows when a name would have no room in one }
  Tiles := 0;
  InRow := 11;
  if (Wide + 8) / InRow < 128 then
    InRow := 6;
  Tile('word', '워드');
  Tile('sheet', '스프레드시트');
  Tile('slide', '프레젠테이션');
  Tile('hwp', '한글');
  Tile('mindmap', '마인드맵');
  Tile('markdown', 'Markdown');
  Tile('html', 'HTML');
  Tile('diagram', '다이어그램');
  Tile('board', '화이트보드');
  Tile('pdf', 'PDF');
  Tile('epub', '전자책');
  Top := Top + 40 + 32 + 48 * (Max(0, Tiles - 1) div InRow);

  Files := FRecent;
  if FShowsStarred then
    Files := FStarred;
  if FShowsStarred then
    AddText(Left, Top, 200, '즐겨찾기', 14, UiText, True)
  else
    AddText(Left, Top, 200, '최근 사용', 14, UiText, True);
  Room := WidthOf('즐겨찾기', 14, True) + 10;
  AddText(Left + Room, Top + 1, 200, Format('파일 %d개', [Files.Count]), 12, UiSecondary);
  if not FShowsStarred and (Files.Count > 0) then
  begin
    Room := Ceil(WidthOf('목록 모두 지우기', 12)) + 20;
    Part := AddPart(upQuick, Left + Wide - Room, Top - 3, Room, 28, '목록 모두 지우기');
    Part.Size := 12;
    Part.Color := UiSecondary;
    Part.OnClick := FOnClear;
  end;
  Top := Top + 32;
  Room := Left;
  for I := 0 to High(Kinds) do
  begin
    if (I > 0) and not Has(Kinds[I]) then Continue;
    Step := Ceil(WidthOf(KindNames[I], 12)) + 26;
    if Room + Step > Left + Wide then
    begin
      Room := Left;
      Top := Top + 34;
    end;
    Part := AddPart(upPill, Room, Top, Step, 28, KindNames[I]);
    Part.Size := 12;
    Part.Tag := I;
    Part.Checked := FFilter = I;
    Part.OnClick := FilterClick;
    Room := Room + Part.Width + 6;
  end;
  Top := Top + 40;

  Count := 0;
  for I := 0 to Files.Count - 1 do
    if (FFilter = 0) or (FileKind(Files[I]) = Kinds[FFilter]) then
      Inc(Count);
  Room := 36 + RowHeight * Count;
  if Count = 0 then
    Room := 120;
  AddPart(upFrame, Left, Top, Wide, Room);
  if Count = 0 then
  begin
    if FFilter > 0 then
      Part := AddText(Left, Top + 50, Wide, '이 유형의 파일이 없습니다.', 13, UiSecondary)
    else if FShowsStarred then
      Part := AddText(Left, Top + 50, Wide,
        '즐겨찾기가 없습니다. 최근 목록에서 별표를 누르면 여기에 모입니다.', 13, UiSecondary)
    else
    begin
      Part := AddText(Left, Top + 38, Wide, '최근 파일이 없습니다', 14, UiText, True);
      Part.Center := True;
      Part := AddText(Left, Top + 62, Wide, '위에서 새로 만들거나 이 컴퓨터의 파일을 여세요.', 13,
        UiSecondary);
    end;
    Part.Center := True;
    ContentHeight := Top + Room + 32;
    Exit;
  end;
  Room := Wide - SizeWidth - DateWidth - ButtonsWidth - 16;
  AddText(Left + 16, Top + 9, 100, '이름', 12, UiSecondary);
  AddText(Left + 16 + Room * 0.55, Top + 9, 100, '위치', 12, UiSecondary);
  AddText(Left + 16 + Room, Top + 9, 100, '수정한 날짜', 12, UiSecondary);
  AddText(Left + 16 + Room + DateWidth, Top + 9, SizeWidth, '크기', 12, UiSecondary);
  Top := Top + 36;
  for I := 0 to Files.Count - 1 do
    if ((FFilter = 0) or (FileKind(Files[I]) = Kinds[FFilter])) and
      AddRow(Files[I], Left, Top, Wide) then
      Top := Top + RowHeight;
  ContentHeight := Top + 32;
end;

function TOfficeHome.AddRow(const FileName: string; Left, Top, Wide: Double): Boolean;
var
  Part: TUiPart;
  Found: TSearchRec;
  Room: Double;
  Ink: TColor;
begin
  Result := True;
  Part := AddPart(upCustom, Left, Top, Wide, RowHeight, ExtractFileName(FileName));
  Part.Data := FileName;
  Part.Hint := FileName;
  Part.OnClick := RowClick;
  Part.OnDraw := DrawRow;
  Room := Wide - SizeWidth - DateWidth - ButtonsWidth - 16;
  AddText(Left + 16 + Room * 0.55, Top + 13, Room * 0.45 - 12, FolderText(FileName), 12,
    UiSecondary);
  { The Mac asks the user before a program may look at another disk. A list that nobody has touched
    is no reason to ask. }
  if IsOnOtherDisk(FileName) then
    AddText(Left + 16 + Room, Top + 13, DateWidth, '다른 디스크', 12, UiSecondary)
  else if FindFirst(FileName, faAnyFile, Found) = 0 then
  begin
    AddText(Left + 16 + Room, Top + 13, DateWidth, DateText(Found.TimeStamp), 12, UiSecondary);
    AddText(Left + 16 + Room + DateWidth, Top + 13, SizeWidth, SizeText(Found.Size), 12,
      UiSecondary);
    FindClose(Found);
  end
  else
    AddText(Left + 16 + Room, Top + 13, DateWidth, '찾을 수 없음', 12, UiSecondary);
  Ink := UiTertiary;
  if FStarred.IndexOf(FileName) >= 0 then
    Ink := UiAccent;
  Part := AddPart(upIcon, Left + Wide - ButtonsWidth, Top + 8, 28, 28);
  Part.Icon := 'Star';
  Part.Color := Ink;
  Part.Hint := '즐겨찾기에 추가';
  if Ink = UiAccent then
    Part.Hint := '즐겨찾기에서 제거';
  Part.Data := FileName;
  Part.OnClick := StarClick;
  Part := AddPart(upIcon, Left + Wide - ButtonsWidth + 32, Top + 8, 28, 28);
  Part.Icon := 'Close';
  Part.Color := UiTertiary;
  Part.Hint := '목록에서 제거';
  Part.Data := FileName;
  Part.OnClick := RemoveClick;
end;

{ The column at the side stays where it is. }
procedure TOfficeHome.DrawFixed(ACanvas: TVectorCanvas);
begin
  DrawBox(ACanvas, 0, 0, SideWidth, Height, 0, UiSubtle);
  DrawBox(ACanvas, SideWidth - 1, 0, 1, Height, 0, UiBorder);
  DrawAppMark(ACanvas, 20, 22, 28);
  DrawLabel(ACanvas, 58, 36, FTitle, 17, UiText, True);
end;

procedure TOfficeHome.SetHasAgent(Value: Boolean);
begin
  if Value = FHasAgent then Exit;
  FHasAgent := Value;
  Renew;
end;

procedure TOfficeHome.SetNewVersion(const Value: string);
begin
  if Value = FNewVersion then Exit;
  FNewVersion := Value;
  Renew;
end;

procedure TOfficeHome.DrawNav(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Ink: TColor;
  Middle: Double;
begin
  Middle := Part.Y + Part.Height / 2;
  Ink := UiText;
  if Part.Checked then
  begin
    Ink := UiAccentDark;
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 8, UiAccentSoft);
  end
  else if Part.IsHot then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 8, UiHoverStrong);
  DrawIcon(ACanvas, Part.Icon, Part.X + 10, Middle - 10, Ink);
  DrawLabel(ACanvas, Part.X + 40, Middle, Part.Caption, 14, Ink, Part.Checked);
  DrawLabel(ACanvas, Part.X + Part.Width - 12 - WidthOf(Part.Data, 12), Middle, Part.Data, 12,
    UiSecondary);
end;

procedure TOfficeHome.DrawTile(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Fill: TColor;
begin
  Fill := UiSurface;
  if Part.IsHot then
    Fill := UiHover;
  DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 8, Fill, UiBorder);
  DrawFileIcon(ACanvas, Part.Data, Part.X + 12, Part.Y + 10, 20);
  DrawLabel(ACanvas, Part.X + 40, Part.Y + 20, Part.Caption, 13, UiText);
end;

procedure TOfficeHome.DrawRow(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Room: Double;
begin
  Room := (Part.Width - SizeWidth - DateWidth - ButtonsWidth - 16) * 0.55;
  if Part.IsHot then
    DrawBox(ACanvas, Part.X + 1, Part.Y + 1, Part.Width - 2, Part.Height - 2, 6, UiHover);
  DrawBox(ACanvas, Part.X + 1, Part.Y, Part.Width - 2, 1, 0, UiBorderSubtle);
  DrawFileIcon(ACanvas, FileKind(Part.Data), Part.X + 14, Part.Y + 10, 24);
  DrawLabel(ACanvas, Part.X + 48, Part.Y + RowHeight / 2, Fit(Part.Caption, Room - 44, 14), 14,
    UiText);
end;

procedure TOfficeHome.NavClick(Sender: TObject);
begin
  FShowsStarred := TUiPart(Sender).Tag = 1;
  Scroll := 0;
  Renew;
end;

procedure TOfficeHome.FilterClick(Sender: TObject);
begin
  FFilter := TUiPart(Sender).Tag;
  Renew;
end;

procedure TOfficeHome.RowClick(Sender: TObject);
begin
  if FEditor <> nil then
    FEditor.OpenFile(TUiPart(Sender).Data);
end;

procedure TOfficeHome.TileClick(Sender: TObject);
begin
  if FEditor <> nil then
    FEditor.NewDocument(TUiPart(Sender).Data);
end;

procedure TOfficeHome.OpenClick(Sender: TObject);
begin
  if FEditor <> nil then
    FEditor.OpenItem.Click;
end;

procedure TOfficeHome.StarClick(Sender: TObject);
begin
  if Assigned(FOnStar) then
    FOnStar(Self, TUiPart(Sender).Data);
end;

procedure TOfficeHome.RemoveClick(Sender: TObject);
begin
  if Assigned(FOnRemove) then
    FOnRemove(Self, TUiPart(Sender).Data);
end;

end.
