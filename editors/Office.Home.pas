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
  DateUtils, Math, StrUtils, Office.Drawio.Document, Office.Board.Session, Office.Image.Codec,
  Office.ImageView;

const
  SideWidth = 232;
  RowHeight = 44;
  SizeWidth = 80;
  DateWidth = 130;
  ButtonsWidth = 84;
  { The lists do not get wider than this. }
  MostWide = 1120;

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
  TakesTab := True;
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
  Count, I, InRow, Tiles, Shown: Integer;
  InList: array[0..13] of Boolean;
  Part: TUiPart;

  procedure Nav(Index: Integer; const Icon, Caption: string; Count: Integer);
  begin
    Part := AddPart(upCustom, 12, 72 + 36 * Index, SideWidth - 24, 32, Caption);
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
    Step := (Wide + 8) / InRow;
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

  { On a wide window the page stays as wide as one can read it, in the middle. }
  Wide := Min(MostWide, Width - SideWidth - 64);
  Left := SideWidth + Max(32, Floor((Width - SideWidth - Wide) / 2));
  Top := 32;
  AddText(Left, Top, Wide - 128, FAsk, 22, UiText, True);
  Part := AddPart(upFilled, Left + Wide - 112, Top - 2, 112, 32, '파일 열기');
  Part.Icon := 'Folder';
  Part.Bold := True;
  Part.OnClick := OpenClick;
  Top := Top + 56;
  AddText(Left, Top, Wide, '새로 만들기', 13, UiText, True);
  Top := Top + 28;
  { As many in a row as there is room for, and the rows about as long as each other }
  Shown := 0;
  for I := 0 to High(Kinds) do
    if (Kinds[I] <> '') and (Kinds[I] <> 'image') and (Kinds[I] <> 'text') and Has(Kinds[I]) then
      Inc(Shown);
  Tiles := 0;
  InRow := EnsureRange(Trunc((Wide + 8) / 136), 1, Max(1, Shown));
  InRow := Max(1, Ceil(Shown / Ceil(Max(1, Shown) / InRow)));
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
    Part := AddText(Left, Top, 200, '즐겨찾기', 13, UiText, True)
  else
    Part := AddText(Left, Top, 200, '최근 사용', 13, UiText, True);
  Room := WidthOf(Part.Caption, 13, True) + 8;
  if Files.Count > 0 then
    AddText(Left + Room, Top, 200, Format('%d개', [Files.Count]), 12, UiSecondary);
  if not FShowsStarred and (Files.Count > 0) then
  begin
    Room := Ceil(WidthOf('목록 모두 지우기', 12)) + 20;
    Part := AddPart(upQuick, Left + Wide - Room, Top - 5, Room, 28, '목록 모두 지우기');
    Part.Size := 12;
    Part.Color := UiSecondary;
    Part.OnClick := FOnClear;
  end;
  Top := Top + 32;
  { Only the kinds that are in the list. With a single one there is nothing to choose. }
  Shown := 0;
  FillChar(InList, SizeOf(InList), 0);
  for I := 0 to Files.Count - 1 do
  begin
    Count := IndexStr(FileKind(Files[I]), Kinds);
    if (Count < 0) or InList[Count] then Continue;
    InList[Count] := True;
    Inc(Shown);
  end;
  if (FFilter > 0) and ((Shown < 2) or not InList[FFilter]) then
    FFilter := 0;
  InList[0] := True;
  if Shown > 1 then
  begin
    Room := Left;
    for I := 0 to High(Kinds) do
    begin
      if not InList[I] then Continue;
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
  end;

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
    if FShowsStarred then
      Part := AddText(Left, Top + 50, Wide,
        '즐겨찾기가 없습니다. 최근 목록에서 별표를 누르면 여기에 모입니다.', 13, UiSecondary)
    else
    begin
      Part := AddText(Left, Top + 38, Wide, '최근 파일이 없습니다', 13, UiText, True);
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
  Step := WidthOf('크기', 12);
  AddText(Left + 16 + Room + DateWidth + SizeWidth - Step, Top + 9, Step + 2, '크기', 12,
    UiSecondary);
  Top := Top + 36;
  for I := 0 to Files.Count - 1 do
    if ((FFilter = 0) or (FileKind(Files[I]) = Kinds[FFilter])) and
      AddRow(Files[I], Left, Top, Wide) then
      Top := Top + RowHeight;
  ContentHeight := Top + 32;
end;

function TOfficeHome.AddRow(const FileName: string; Left, Top, Wide: Double): Boolean;
var
  Part, Row: TUiPart;
  Found: TSearchRec;
  Room: Double;
  Size: string;
begin
  Result := True;
  Part := AddPart(upCustom, Left, Top, Wide, RowHeight, ExtractFileName(FileName));
  Part.Data := FileName;
  Part.Hint := FileName;
  Part.OnClick := RowClick;
  Part.OnDraw := DrawRow;
  Row := Part;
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
    { Numbers end below each other. }
    Size := SizeText(Found.Size);
    AddText(Left + 16 + Room + DateWidth + SizeWidth - WidthOf(Size, 12), Top + 13,
      WidthOf(Size, 12) + 2, Size, 12, UiSecondary);
    FindClose(Found);
  end
  else
    AddText(Left + 16 + Room, Top + 13, DateWidth, '찾을 수 없음', 12, UiSecondary);
  Part := AddPart(upIcon, Left + Wide - ButtonsWidth + 4, Top + 8, 28, 28);
  Part.Icon := 'Star';
  Part.Color := UiSecondary;
  Part.Hint := '즐겨찾기에 추가';
  Part.Host := Row;
  if FStarred.IndexOf(FileName) >= 0 then
  begin
    Part.Icon := 'StarOn';
    Part.Color := UiAccent;
    Part.Hint := '즐겨찾기에서 제거';
    Part.Checked := True;
  end;
  Part.Data := FileName;
  Part.OnClick := StarClick;
  Part := AddPart(upIcon, Left + Wide - ButtonsWidth + 34, Top + 8, 28, 28);
  Part.Icon := 'Close';
  Part.Host := Row;
  Part.Color := UiSecondary;
  Part.Hint := '목록에서 제거';
  Part.Data := FileName;
  Part.OnClick := RemoveClick;
end;

{ The column at the side stays where it is. }
procedure TOfficeHome.DrawFixed(ACanvas: TVectorCanvas);
begin
  DrawBox(ACanvas, 0, 0, SideWidth, Height, 0, UiSubtle);
  DrawBox(ACanvas, SideWidth - 1, 0, 1, Height, 0, UiBorder);
  DrawAppMark(ACanvas, 20, 32, 24);
  DrawLabel(ACanvas, 52, 44, FTitle, 13, UiText, True);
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
  else if Part.IsPressed then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 8, UiBorder)
  else if Part.IsHot then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 8, UiHoverStrong);
  DrawIcon(ACanvas, Part.Icon, Part.X + 10, Middle - 10, Ink);
  DrawLabel(ACanvas, Part.X + 40, Middle, Part.Caption, 13, Ink, Part.Checked);
  DrawLabel(ACanvas, Part.X + Part.Width - 12 - WidthOf(Part.Data, 12), Middle, Part.Data, 12,
    UiSecondary);
end;

procedure TOfficeHome.DrawTile(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Fill: TColor;
begin
  Fill := UiSurface;
  if Part.IsPressed then
    Fill := UiHoverStrong
  else if Part.IsHot then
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
  if Part.IsPressed then
    DrawBox(ACanvas, Part.X + 1, Part.Y + 1, Part.Width - 2, Part.Height - 2, 6, UiHoverStrong)
  else if Part.IsUnder then
    DrawBox(ACanvas, Part.X + 1, Part.Y + 1, Part.Width - 2, Part.Height - 2, 6, UiHover);
  DrawBox(ACanvas, Part.X + 1, Part.Y, Part.Width - 2, 1, 0, UiBorderSubtle);
  DrawFileIcon(ACanvas, FileKind(Part.Data), Part.X + 14, Part.Y + 10, 24);
  DrawLabel(ACanvas, Part.X + 48, Part.Y + RowHeight / 2, Fit(Part.Caption, Room - 44, 13), 13,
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
