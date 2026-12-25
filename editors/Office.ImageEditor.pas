{ What the window has for a picture: its menus, the panel of each tool at the right, the dialog that
  asks how to save, and the windows for many photos at once }
unit Office.ImageEditor;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Types, Vcl.Graphics, Vcl.Controls, Vcl.Dialogs, Vcl.ExtCtrls, Vcl.Forms,
  Vcl.Menus, Vcl.StdCtrls, Vcl.VectorGraphics, Office.Json, Office.Ui, Office.Image.Bitmap,
  Office.Image.Codec, Office.Image.Notes, Office.Image.Photos, Office.ImageView, Office.Editor,
  Office.Chrome, Office.Panels, Office.Fields;

type
  TImagePanel = class(TFieldPanel)
  private
    FView: TImageView;
    { What the values below were set for }
    FKey: string;
    FDegrees: Double;
    { Brightness, contrast, saturation, temperature, hue, gamma, sharpen, blur }
    FLook: array[0..7] of Double;
    { -1 until the user asks to see it }
    FTolerance: Integer;
    FNewWidth, FNewHeight: Integer;
    FIsLocked: Boolean;
    FRatio: Integer;
    FFileName: string;
    FOnMany: TIndexEvent;
    procedure BuildFaces;
    procedure BuildNote(Kind: TImageTool);
    procedure TryLook;
  protected
    procedure Build; override;
    procedure Pressed(const Name: string; Tag: Integer); override;
    procedure Picked(const Name: string; Index: Integer); override;
    procedure Slid(const Name: string; Value: Double; IsDone: Boolean); override;
    procedure ColorPicked(const Name, Color: string); override;
    procedure Typed(const Name, Text: string); override;
  public
    procedure ShowView(AView: TImageView; const FileName: string);
    { One of the windows for many photos: 0 to cover faces, 1 to put together, 2 to convert }
    property OnMany: TIndexEvent read FOnMany write FOnMany;
  end;

  { How to write a file. It says how large that comes out. }
  TSavePanel = class(TFieldPanel)
  private
    FView: TImageView;
    FChoice: TImageSaveChoice;
    FHasLimit: Boolean;
    FLimit: string;
    { KB or MB }
    FUnit: Integer;
    FThread: TPhotoThread;
    FMaking: TImageSaveChoice;
    FMadeKey, FMakingKey, FProblem: string;
    FMade: TFittedImage;
    FWait: Integer;
    FTimer: TTimer;
    procedure Make;
    procedure Tick(Sender: TObject);
    procedure LimitChange(Sender: TObject);
    procedure Take;
  protected
    procedure Build; override;
    procedure Pressed(const Name: string; Tag: Integer); override;
    procedure Picked(const Name: string; Index: Integer); override;
    procedure Slid(const Name: string; Value: Double; IsDone: Boolean); override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    { False while no size is typed }
    function GetChoice(out Choice: TImageSaveChoice): Boolean;
    procedure Finish;
  end;

  TImageSaveForm = class(TForm)
  private
    FPanel: TSavePanel;
    procedure FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
  public
    constructor CreateFor(View: TImageView; const Choice: TImageSaveChoice);
    property Panel: TSavePanel read FPanel;
  end;

  TPhotoWindow = class;

  { The photos of a window for many of them, by name or as cards }
  TPhotoNames = class(TOfficeSurface)
  private
    FWindow: TPhotoWindow;
    procedure DrawPhoto(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure PhotoClick(Sender: TObject);
    procedure RemoveClick(Sender: TObject);
  protected
    procedure Arrange; override;
  end;

  { Title, buttons and how far it is }
  TPhotoHead = class(TOfficeSurface)
  private
    FWindow: TPhotoWindow;
    procedure AddClick(Sender: TObject);
  protected
    procedure Arrange; override;
  end;

  TPhotoPanel = class(TFieldPanel)
  private
    FWindow: TPhotoWindow;
  protected
    procedure Build; override;
    procedure Pressed(const Name: string; Tag: Integer); override;
    procedure Picked(const Name: string; Index: Integer); override;
    procedure Slid(const Name: string; Value: Double; IsDone: Boolean); override;
    procedure ColorPicked(const Name, Color: string); override;
    procedure Typed(const Name, Text: string); override;
  end;

  TPhotoTask = (ptFaces, ptStitch, ptConvert);

  { Many photos at once. The originals are never written to. }
  TPhotoWindow = class(TForm)
  private
    FTask: TPhotoTask;
    FHead: TPhotoHead;
    FNames: TPhotoNames;
    FPanel: TPhotoPanel;
    FStage: TImageView;
    FPreview: TOfficeSurface;
    FList: TPhotoList;
    FTimer: TTimer;
    FSelected: Integer;
    { The file that is on the stage }
    FStaged: string;
    FJob: TPhotoJob;
    FLimit: string;
    FUnit: Integer;
    FHasLimit, FHasOutcome, FIsStaging, FStitchFailed, FWasStitching: Boolean;
    FPlan: TStitchPlan;
    function StateText(Photo: TPhoto): string;
    function CanClose: Boolean;
    procedure FormCloseQuery(Sender: TObject; var CanClose: Boolean);
    procedure FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure LimitChange(Sender: TObject);
    procedure Refresh;
    procedure SaveAll;
    procedure ShowSelected;
    procedure StageChange(Sender: TObject);
    procedure Tick(Sender: TObject);
  public
    constructor CreateTask(Task: TPhotoTask; Colors: TColorDialog; const FileName: string);
    destructor Destroy; override;
    procedure AddFiles(const Names: array of string);
    procedure Select(Index: Integer);
    { Until all that was begun is done, for tests }
    procedure Finish;
    property Head: TPhotoHead read FHead;
    property List: TPhotoList read FList;
    property Names: TPhotoNames read FNames;
    property Panel: TPhotoPanel read FPanel;
    property Stage: TImageView read FStage;
  end;


  { A picture }
  TImagePage = class(TDocumentPage)
  private
    FView: TImageView;
    FChoice: TImageSaveChoice;
    procedure PictureProblem(const Text: string);
  protected
    procedure MakeView; override;
    procedure Silence; override;
    function GetControl: TWinControl; override;
    function GetModified: Boolean; override;
    procedure DoLoad(const AFileName, Password: string); override;
    procedure DoSave(const AFileName: string); override;
  public
    class function Kind: string; override;
    class function Reads(const AFileName: string): Boolean; override;
    class function ProblemOf(E: Exception): string; override;
    procedure SetUpDialog(Dialog: TSaveDialog; const Name: string); override;
    function CanAutoSave: Boolean; override;
    procedure EndEdit; override;
    function IsTyping: Boolean; override;
    procedure FocusEditor; override;
    function CanUndo: Boolean; override;
    function CanRedo: Boolean; override;
    procedure Undo; override;
    procedure Redo; override;
    function Percent: Integer; override;
    procedure ZoomBy(Factor: Double); override;
    function CanFit: Boolean; override;
    procedure ZoomToFit; override;
    property View: TImageView read FView;
    { How the next saving writes the picture }
    property Choice: TImageSaveChoice read FChoice write FChoice;
  end;

  { The menu "이미지". It works on the picture in front. }
  TImageCommands = class(TOfficeCommands)
  private
    FItems: TStringList;
    FMenu: TMenuItem;
    FNeighbours: TStringList;
    { The folder that they are from }
    FNeighbourFolder: string;
    FPage: TDocumentPage;
    FPanel: TImagePanel;
    function Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
      Tag: Integer = 0; ShortCut: TShortCut = 0): TMenuItem;
    function GetItem(const Name: string): TMenuItem;
    function GetView: TImageView;
    procedure CopyClick(Sender: TObject);
    procedure FirstFrameClick(Sender: TObject);
    procedure ManyPick(Sender: TObject; Index: Integer);
    procedure PanelClose(Sender: TObject);
    procedure PasteClick(Sender: TObject);
    procedure QuickClick(Sender: TObject);
    procedure StepClick(Sender: TObject);
    procedure ToolClick(Sender: TObject);
    procedure ViewStep(Sender: TObject; Direction: Integer);
  public
    constructor CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem;
      Colors: TColorDialog);
    destructor Destroy; override;
    constructor CreateIn(AEditor: TOfficeEditor); override;
    class function PageClass: TDocumentPageClass; override;
    class function NewName: string; override;
    class function NewCaption: string; override;
    class function Masks: string; override;
    class function Prints: Boolean; override;
    procedure NewDocument; override;
    function AskFile(APage: TDocumentPage; AskName: Boolean; var Name: string): Boolean; override;
    procedure ShowBar(Bar: TSheetBar); override;
    function StatusText: string; override;
    procedure AddTools(Ribbon: TRibbon; ViewMenu, ZoomIn, ZoomOut, ZoomFit: TMenuItem);
    { Asks how to save the picture. False when the user cancels. }
    function AskSave(View: TImageView; var Choice: TImageSaveChoice): Boolean;
    { Asks before the clear parts of a picture become white }
    function AskFlatten(View: TImageView; const Choice: TImageSaveChoice): Boolean;
    { The picture before the one in front or after it in the folder, or '' }
    function Neighbour(Direction: Integer): string;
    { "3 / 12", or '' }
    function PlaceText: string;
    procedure OpenMany(Task: TPhotoTask);
    procedure PasteNew;
    { A new document with this picture, which no file holds yet }
    procedure NewPicture(const Picture: TBitmapData);
    procedure Print; override;
    procedure ShowPage(APage: TDocumentPage); override;
    property Items[const Name: string]: TMenuItem read GetItem; default;
    property Panel: TImagePanel read FPanel;
    property View: TImageView read GetView;
  end;

  { Pictures as a component. See TOfficeEditor. }
  TOfficeImage = class(TOfficeEditor)
  private
    FTools: TImageCommands;
    function GetView: TImageView;
  public
    constructor Create(AOwner: TComponent); override;
    { The menus, tools and panels }
    property Tools: TImageCommands read FTools;
    { The document in front, or nil }
    property View: TImageView read GetView;
  end;

{ "1.2 MB" }
function FileSizeText(Bytes: Int64): string;
function SizeText(Width, Height: Integer): string;

var
  { The windows while they are open }
  ImageSaveForm: TImageSaveForm;
  PhotoWindow: TPhotoWindow;

implementation

uses
  Math, StrUtils, System.UITypes, Vcl.Clipbrd, Vcl.Printers, Office.FolderDialog, Office.Pasteboard,
  Office.Xmind.Picture, Office.Slide.Canvas, Office.Slide.Picture, Office.FieldUndo;

const
  FormatLabels: array[0..2] of string = ('PNG (투명 유지)', 'JPEG (작은 파일)',
    'WebP (투명 유지)');
  SaveFormats: array[0..2] of TImageFormat = (ifPng, ifJpeg, ifWebp);
  LongestSide = 16384;
  ToolNames: array[TImageTool] of string = ('보기', '자르기', '회전', '크기', '보정', '배경 제거',
    '지우기', '글자', '화살표', '사각형', '번호', '펜', '형광펜', '모자이크', '얼굴 가리기',
    '여러 장', '정보');
  ToolKeys: array[TImageTool] of string = ('Look', 'Crop', 'Turn', 'Resize', 'Adjust', 'Cutout',
    'Erase', 'Text', 'Arrow', 'Box', 'Number', 'Pen', 'Marker', 'Mosaic', 'Faces', 'Many', 'Info');
  RatioNames: array[0..8] of string = ('자유롭게', '원본 비율', '1:1', '4:3', '3:4', '3:2', '2:3',
    '16:9', '9:16');
  LookNames: array[0..7] of string = ('밝기', '대비', '채도', '색온도', '색조', '감마', '선명하게',
    '흐리게');
  LookLow: array[0..7] of Double = (-100, -100, -100, -100, -180, 0.2, 0, 0);
  LookHigh: array[0..7] of Double = (100, 100, 100, 100, 180, 3, 5, 50);
  LookSteps: array[0..7] of Double = (1, 1, 1, 1, 1, 0.05, 0.1, 1);
  PhotoTitles: array[TPhotoTask] of string = ('여러 장의 얼굴 가리기', '이어붙이기',
    '크기와 형식 바꾸기');

function FileSizeText(Bytes: Int64): string;
begin
  if Bytes >= 1024 * 1024 then
    Result := PlainNumber(Bytes / (1024 * 1024), 1) + ' MB'
  else
    Result := PlainNumber(Bytes / 1024, 1) + ' KB';
end;

function SizeText(Width, Height: Integer): string;
begin
  Result := Format('%d × %d', [Width, Height]);
end;

{ In bytes, or 0 while what is typed is no size. The smaller kilobyte of 1000 bytes is enough
  wherever a file is handed in. }
function LimitOf(const Text: string; InMegabytes: Boolean): Integer;
var
  Value: Double;
  Code: Integer;
begin
  Val(StringReplace(Trim(Text), ',', '.', [rfReplaceAll]), Value, Code);
  if Code <> 0 then Exit(0);
  Value := Value * 1000;
  if InMegabytes then
    Value := Value * 1000;
  if (Value < 1) or (Value > MaxInt) then Exit(0);
  Result := Trunc(Value);
end;

{ A copy for the screen, on white }
function PictureOf(const Data: TBitmapData): TBitmap;
var
  X, Y, C, Alpha: Integer;
  P, Q: PByte;
begin
  Result := TBitmap.Create;
  Result.PixelFormat := pf32bit;
  Result.SetSize(Data.Width, Data.Height);
  for Y := 0 to Data.Height - 1 do
  begin
    P := Data.Row(Y);
    Q := Result.ScanLine[Y];
    for X := 1 to Data.Width do
    begin
      Alpha := P[3];
      for C := 0 to 2 do
        Q[C] := (P[2 - C] * Alpha + 255 * (255 - Alpha) + 127) div 255;
      Q[3] := 255;
      Inc(P, 4);
      Inc(Q, 4);
    end;
  end;
end;

{ How faces are covered. The panel for one photo has it and the window for many. }

procedure AddCovers(Panel: TFieldPanel; const Cover: TFaceCover);
const
  Kinds: array[0..2] of string = ('모자이크', '흐리게', '스티커');
  Stickers: array[0..6] of string = ('섞어서', '웃는 얼굴', '활짝 웃는 얼굴', '곰', '고양이', '토끼',
    '꽃');
var
  I: Integer;
begin
  Panel.AddLabel('가리는 방법');
  for I := 0 to 2 do
    Panel.AddButton(I, 3, 'cover', Kinds[I], I).Checked := Ord(Cover.Kind) = I;
  Panel.EndRow;
  if Cover.Kind = ckSticker then
    Panel.AddList('sticker', '스티커', Listed(Stickers), IfThen(Cover.IsMixed, 0,
      Ord(Cover.Sticker) + 1));
end;

procedure SetCoverKind(var Cover: TFaceCover; Kind: Integer);
begin
  if (Kind = Ord(ckSticker)) and (Cover.Kind <> ckSticker) then
    Cover.IsMixed := True;
  Cover.Kind := TCoverKind(Kind);
end;

procedure SetSticker(var Cover: TFaceCover; Index: Integer);
begin
  Cover.IsMixed := Index = 0;
  if Index > 0 then
    Cover.Sticker := TSticker(Index - 1);
end;

procedure AddMarks(Panel: TFieldPanel; const Marks: TFaceMarks);
var
  Mark: TFaceMark;
  Covered, Unsure: Integer;
begin
  Covered := CoveredCount(Marks);
  Unsure := 0;
  for Mark in Marks do
    Inc(Unsure, Ord(not Mark.IsSure));
  if Marks = nil then
    Panel.AddHint('얼굴을 찾지 못했습니다. 가릴 곳이 있으면 끌어서 표시하세요.')
  else
  begin
    Panel.AddHint(Format('가림 %d곳, 그대로 %d곳', [Covered, Length(Marks) - Covered]));
    if Unsure > 0 then
      Panel.AddHint(Format('점선 %d곳은 얼굴이 아닐 수 있습니다.', [Unsure]));
    Panel.AddHint('가리지 않을 얼굴은 누르세요. 빠진 얼굴은 끌어서 표시하세요.');
    Panel.AddButton(0, 2, 'all', '모두 가리기').Enabled := Covered < Length(Marks);
    Panel.AddButton(1, 2, 'none', '모두 빼기').Enabled := Covered > 0;
    Panel.EndRow;
  end;
  Panel.AddHint('놓친 얼굴이 있을 수 있습니다. 저장하기 전에 확인하세요.');
end;

{ The limit for the size of a file, and the camera data. The field is added in Column 0. }
procedure AddLimit(Panel: TFieldPanel; HasLimit, IsLossy: Boolean; const Limit: string;
  UnitIndex: Integer; Change: TNotifyEvent);
begin
  Panel.AddCheck('fit', '용량 맞추기', HasLimit, IfThen(IsLossy,
    '이 용량을 넘지 않게 품질을 낮추고, 그래도 넘으면 이미지 크기를 줄입니다.',
    '이 용량을 넘으면 이미지 크기를 줄입니다. JPEG을 고르면 덜 줄어듭니다.'));
  if not HasLimit then Exit;
  Panel.AddEdit(0, 'limit', '최대 용량', Limit);
  Panel.EditOf('limit').OnChange := Change;
  Panel.AddSpace(22);
  Panel.AddButton(2, 4, 'unit', 'KB', 0).Checked := UnitIndex = 0;
  Panel.AddButton(3, 4, 'unit', 'MB', 1).Checked := UnitIndex = 1;
  Panel.EndRow;
end;

procedure AddDetails(Panel: TFieldPanel; Keeps: Boolean);
begin
  Panel.AddCheck('details', '사진 정보 빼고 저장', not Keeps,
    '촬영 위치, 날짜, 기기 이름이 파일에 남지 않습니다.');
end;

{ TImagePanel }

procedure TImagePanel.ShowView(AView: TImageView; const FileName: string);
var
  Key: string;
  Tool: TImageTool;
  I: Integer;
begin
  FView := AView;
  FFileName := FileName;
  if AView = nil then
  begin
    FKey := '';
    Visible := False;
    Exit;
  end;
  Key := Format('%p %d %d', [Pointer(AView), Ord(AView.Tool), AView.PictureNumber]);
  if Key <> FKey then
  begin
    { What was set was for another picture, or another state of it. }
    FKey := Key;
    FDegrees := 0;
    for I := 0 to High(FLook) do
      FLook[I] := 0;
    FLook[5] := 1;
    FTolerance := -1;
    FNewWidth := AView.PictureWidth;
    FNewHeight := AView.PictureHeight;
    FIsLocked := True;
  end;
  if AView.CropRatio = 0 then
    FRatio := 0;
  Tool := itLook;
  if not AView.NoteTool(Tool) then
    Tool := AView.Tool;
  Title := ToolNames[Tool];
  Visible := Tool <> itLook;
  if Visible then
    Renew;
end;

procedure TImagePanel.BuildFaces;
begin
  AddCovers(Self, FView.Cover);
  if FView.KnowsFaces then
    AddMarks(Self, FView.Faces)
  else
    AddHint('얼굴을 찾는 중…');
  AddHint('얼굴은 이 PC 안에서만 찾습니다. 사진을 밖으로 보내지 않습니다.');
  if FView.KnowsFaces then
  begin
    AddButton(0, 2, 'cancel', '취소');
    AddButton(1, 2, 'cover.apply', '적용', 0, True).Enabled := CoveredCount(FView.Faces) > 0;
    EndRow;
  end;
  AddButton(0, 1, 'many', '여러 장 한꺼번에…', 0);
  EndRow;
end;

procedure TImagePanel.BuildNote(Kind: TImageTool);
var
  Note: TImageNote;
  Style: TNoteStyle;
  IsOne: Boolean;
  Longest: Integer;
begin
  Style := FView.NoteStyle;
  IsOne := FView.SelectedNote(Note);
  Longest := Max(FView.PictureWidth, FView.PictureHeight);
  if IsOne then
    AddHint('끌어서 옮길 수 있습니다. 글자는 두 번 누르면 다시 쓸 수 있습니다.')
  else if Kind = itText then
    AddHint('이미지에서 글자를 넣을 곳을 누르세요.')
  else if Kind = itNumber then
    AddHint('누르는 곳마다 다음 번호가 붙습니다. 번호를 누르면 값을 바꿀 수 있습니다.')
  else if Kind in [itPen, itMarker] then
    AddHint('이미지 위에서 끌어 그리세요. Shift를 누르면 곧은 선이 됩니다. 그린 선은 사진에 바로 ' +
      '들어가고, 실행 취소로 지웁니다.')
  else
    AddHint('이미지 위에서 끌어 그리세요. Shift를 누르면 반듯해집니다.');
  AddColors('color', '색', Style.Color);
  if IsOne and (Note.Kind = nkNumber) then
  begin
    AddEdit(0, 'number', '번호', IntToStr(Note.Value));
    AddSpace(64);
  end;
  if Kind = itText then
    AddColors('plate', '글자 배경', Style.Plate, True);
  if Kind in [itText, itNumber] then
    AddSlide('size', '글자 크기', Style.Size, 8, Max(Style.Size, RoundAway(Longest / 4)), 1, 'px')
  else
    AddSlide('width', '선 굵기', Style.Width, 1, Max(Max(2, Style.Width), RoundAway(Longest /
      IfThen(Kind = itMarker, 10, 40))), 1, 'px');
  if Kind = itText then
    AddCheck('bold', '굵게', Style.Bold);
  if IsOne then
  begin
    AddButton(0, 1, 'delete', '삭제').Icon := 'Trash';
    EndRow;
  end;
end;

procedure TImagePanel.Build;
const
  OneClicks: array[0..3] of string = ('자동 보정', '흑백', '세피아', '색 반전');
  Percents: array[0..3] of string = ('25%', '50%', '75%', '200%');
  FormatNames: array[TImageFormat] of string = ('', 'PNG', 'JPEG', 'WebP', 'GIF', 'BMP');
var
  I, Longest: Integer;
  Kind: TImageTool;
  IsChanged: Boolean;

  procedure Applying(Changed: Boolean);
  begin
    AddButton(0, 2, 'reset', '초기화').Enabled := Changed;
    AddButton(1, 2, 'apply', '적용', 0, True).Enabled := Changed;
    EndRow;
  end;

  procedure Brush;
  begin
    AddSlide('brush', '붓 크기', FView.BrushWidth, 4, Max(FView.BrushWidth, RoundAway(Longest / 8)),
      1, 'px');
  end;

begin
  if FView = nil then Exit;
  Longest := Max(FView.PictureWidth, FView.PictureHeight);
  if FView.NoteTool(Kind) then
  begin
    BuildNote(Kind);
    Exit;
  end;
  case FView.Tool of
    itCrop:
      begin
        AddList('ratio', '비율', Listed(RatioNames), FRatio);
        AddFact('이미지 크기', SizeText(Round(FView.CropBox.Width), Round(FView.CropBox.Height)));
        AddSpace(8);
        AddButton(0, 2, 'cancel', '취소');
        AddButton(1, 2, 'crop', '자르기', 0, True);
        EndRow;
      end;
    itTurn:
      begin
        AddButton(0, 4, 'turn', '', 0).Icon := 'RotateLeft';
        Parts[PartCount - 1].Hint := '왼쪽으로 90도 회전';
        AddButton(1, 4, 'turn', '', 1).Icon := 'RotateRight';
        Parts[PartCount - 1].Hint := '오른쪽으로 90도 회전';
        AddButton(2, 4, 'turn', '', 2).Icon := 'FlipAcross';
        Parts[PartCount - 1].Hint := '좌우 뒤집기';
        AddButton(3, 4, 'turn', '', 3).Icon := 'FlipDown';
        Parts[PartCount - 1].Hint := '상하 뒤집기';
        EndRow;
        AddSlide('degrees', '수평 맞추기', FDegrees, -45, 45, 0.5, '°');
        Applying(FDegrees <> 0);
      end;
    itResize:
      begin
        AddEdit(0, 'width', '너비', IntToStr(FNewWidth));
        AddEdit(1, 'height', '높이', IntToStr(FNewHeight));
        AddSpace(64);
        AddCheck('locked', '비율 유지', FIsLocked);
        for I := 0 to 3 do
          AddButton(I, 4, 'percent', Percents[I], I);
        EndRow;
        AddButton(0, 2, 'cancel', '취소');
        AddButton(1, 2, 'resize', '적용', 0, True).Enabled := (FNewWidth <> FView.PictureWidth) or
          (FNewHeight <> FView.PictureHeight);
        EndRow;
      end;
    itAdjust:
      begin
        for I := 0 to 3 do
        begin
          AddButton(I mod 2, 2, 'filter', OneClicks[I], I);
          if Odd(I) then
            AddSpace(36);
        end;
        AddSpace(8);
        IsChanged := False;
        for I := 0 to High(FLook) do
        begin
          AddSlide('look' + IntToStr(I), LookNames[I], FLook[I], LookLow[I], LookHigh[I],
            LookSteps[I]);
          IsChanged := IsChanged or not SameValue(FLook[I], IfThen(I = 5, 1.0, 0.0), 1e-6);
        end;
        Applying(IsChanged);
      end;
    itCutout:
      begin
        AddHint('한 가지 색에 가까운 배경을 투명하게 만듭니다.');
        AddSlide('tolerance', '허용 범위', IfThen(FTolerance < 0, 30, FTolerance), 0, 100, 1);
        if FTolerance < 0 then
        begin
          AddButton(0, 1, 'preview', '미리보기', 0, True);
          EndRow;
        end
        else
          Applying(True);
      end;
    itErase:
      begin
        AddHint('잡티, 전선, 얼룩처럼 작은 것을 빠짐없이 문지르면 주변 무늬로 채웁니다. 일부만 ' +
          '문지르면 남은 부분이 이어질 수 있습니다.');
        Brush;
      end;
    itMosaic:
      begin
        AddHint('가릴 곳을 끌어서 고르세요. 사진에만 적용되고, 덧그린 글자와 도형은 가리지 않습니다.');
        AddList('how', '가리는 방법', Listed(['네모로 고르기', '붓으로 문지르기']),
          Ord(FView.MosaicBrush));
        AddSlide('block', '칸 크기', FView.BlockSize, 4, Max(200, FView.BlockSize), 1, 'px');
        if FView.MosaicBrush then
          Brush;
      end;
    itFaces: BuildFaces;
    itMany:
      begin
        AddHint('사진 여러 장을 한꺼번에 다룹니다. 원본은 바뀌지 않습니다.');
        for I := 0 to 2 do
        begin
          AddButton(0, 1, 'many', PhotoTitles[TPhotoTask(I)], I);
          AddSpace(36);
        end;
      end;
    itInfo:
      begin
        AddHint(FFileName);
        AddFact('이미지 크기', SizeText(FView.PictureWidth, FView.PictureHeight));
        AddFact('파일 형식', FormatNames[FView.Session.Source.Format]);
        if FView.SizeBytes > 0 then
          AddFact('파일 크기', FileSizeText(FView.SizeBytes));
        AddSpace(8);
        if FFileName <> '' then
        begin
          AddButton(0, 1, 'folder', '폴더에서 보기');
          EndRow;
        end;
      end;
  end;
end;

procedure TImagePanel.TryLook;
var
  List: TJson;

  function Step(const Name: string): TJson;
  begin
    Result := List.Add(TJson.CreateObject);
    Result.Put('op', Name);
  end;

  procedure One(const Name, Key: string; Index: Integer);
  begin
    if FLook[Index] <> 0 then
      Step(Name).Put(Key, FLook[Index]);
  end;

var
  Each: TJson;
begin
  List := TJson.CreateArray;
  if (FLook[0] <> 0) or (FLook[1] <> 0) then
  begin
    Each := Step('brightnessContrast');
    Each.Put('brightness', FLook[0]);
    Each.Put('contrast', FLook[1]);
  end;
  One('temperature', 'amount', 3);
  if (FLook[4] <> 0) or (FLook[2] <> 0) then
  begin
    Each := Step('hueSaturation');
    Each.Put('hue', FLook[4]);
    Each.Put('saturation', FLook[2]);
  end;
  if not SameValue(FLook[5], 1.0, 1e-6) then
    Step('gamma').Put('value', FLook[5]);
  One('blur', 'radius', 7);
  One('sharpen', 'amount', 6);
  FView.TryOut(List);
end;

procedure TImagePanel.Slid(const Name: string; Value: Double; IsDone: Boolean);
var
  Style: TNoteStyle;
begin
  if Name = 'degrees' then
  begin
    FDegrees := Value;
    if Value = 0 then
      FView.TryOut(nil)
    else
      FView.TryOut(TJson.Parse('[{"op":"straighten","degrees":' + PlainNumber(Value, 1) + '}]'));
  end
  else if Copy(Name, 1, 4) = 'look' then
  begin
    FLook[StrToInt(Copy(Name, 5, 1))] := Round(Value * 100) / 100;
    TryLook;
  end
  else if Name = 'tolerance' then
  begin
    FTolerance := Round(Value);
    FView.TryOut(TJson.Parse(Format('[{"op":"removeBackground","tolerance":%d}]', [FTolerance])));
  end
  else if Name = 'brush' then
    FView.BrushWidth := Round(Value)
  else if Name = 'block' then
    FView.BlockSize := Round(Value)
  else
  begin
    Style := FView.NoteStyle;
    if Name = 'size' then
      Style.Size := Round(Value)
    else
      Style.Width := Round(Value);
    FView.SetStyle(Style, IsDone);
  end;
end;

procedure TImagePanel.Pressed(const Name: string; Tag: Integer);
const
  Turns: array[0..3] of string = ('"rotate","degrees":-90', '"rotate","degrees":90',
    '"flip","axis":"horizontal"', '"flip","axis":"vertical"');
  Filters: array[0..3] of string = ('autoLevels', 'grayscale', 'sepia', 'invert');
  Factors: array[0..3] of Double = (0.25, 0.5, 0.75, 2);
var
  Style: TNoteStyle;
  Cover: TFaceCover;
  I: Integer;
begin
  if Name = 'cancel' then
  begin
    FView.DropTrial;
    FView.Tool := itLook;
  end
  else if Name = 'crop' then
    FView.CropNow
  else if Name = 'turn' then
    FView.Apply('[{"op":' + Turns[Tag] + '}]')
  else if Name = 'filter' then
    FView.Apply('[{"op":"' + Filters[Tag] + '"}]')
  else if Name = 'reset' then
  begin
    FDegrees := 0;
    FTolerance := -1;
    for I := 0 to High(FLook) do
      FLook[I] := IfThen(I = 5, 1.0, 0.0);
    FView.TryOut(nil);
  end
  else if Name = 'apply' then
    FView.ApplyTrial
  else if Name = 'preview' then
    Slid('tolerance', 30, True)
  else if Name = 'locked' then
    FIsLocked := not FIsLocked
  else if Name = 'percent' then
  begin
    FNewWidth := EnsureRange(RoundAway(FView.PictureWidth * Factors[Tag]), 1, LongestSide);
    FNewHeight := EnsureRange(RoundAway(FView.PictureHeight * Factors[Tag]), 1, LongestSide);
  end
  else if Name = 'resize' then
    FView.Apply(Format('[{"op":"resize","width":%d,"height":%d}]', [FNewWidth, FNewHeight]))
  else if Name = 'bold' then
  begin
    Style := FView.NoteStyle;
    Style.Bold := not Style.Bold;
    FView.SetStyle(Style);
  end
  else if Name = 'delete' then
    FView.DeleteSelected
  else if Name = 'cover' then
  begin
    Cover := FView.Cover;
    SetCoverKind(Cover, Tag);
    FView.Cover := Cover;
  end
  else if Name = 'cover.apply' then
    FView.CoverFaces
  else if Name = 'all' then
    FView.CoverAll(True)
  else if Name = 'none' then
    FView.CoverAll(False)
  else if (Name = 'many') and Assigned(FOnMany) then
    FOnMany(Self, Tag)
  else if Name = 'folder' then
    ShowInFolder(FFileName);
end;

procedure TImagePanel.Picked(const Name: string; Index: Integer);
var
  Cover: TFaceCover;
  At: Integer;
begin
  if Name = 'ratio' then
  begin
    { 0 sets it back when the view is shown again. }
    if Index = 1 then
      FView.CropRatio := FView.PictureWidth / FView.PictureHeight
    else if Index = 0 then
      FView.CropRatio := 0
    else
    begin
      At := Pos(':', RatioNames[Index]);
      FView.CropRatio := StrToInt(Copy(RatioNames[Index], 1, At - 1)) /
        StrToInt(Copy(RatioNames[Index], At + 1, 2));
    end;
    FRatio := Index;
  end
  else if Name = 'how' then
    FView.MosaicBrush := Index = 1
  else if Name = 'sticker' then
  begin
    Cover := FView.Cover;
    SetSticker(Cover, Index);
    FView.Cover := Cover;
  end;
end;

procedure TImagePanel.ColorPicked(const Name, Color: string);
var
  Style: TNoteStyle;
begin
  Style := FView.NoteStyle;
  if Name = 'plate' then
    Style.Plate := Color
  else
    Style.Color := Color;
  FView.SetStyle(Style);
end;

procedure TImagePanel.Typed(const Name, Text: string);
var
  Number: Integer;
begin
  Number := StrToIntDef(Trim(Text), 0);
  if Number < 1 then Exit;
  if Name = 'number' then
    FView.SetNumber(Number)
  else
  begin
    Number := Min(Number, LongestSide);
    if Name = 'width' then
    begin
      FNewWidth := Number;
      if FIsLocked then
        FNewHeight := EnsureRange(RoundAway(Number * FView.PictureHeight / FView.PictureWidth), 1,
          LongestSide);
    end
    else
    begin
      FNewHeight := Number;
      if FIsLocked then
        FNewWidth := EnsureRange(RoundAway(Number * FView.PictureWidth / FView.PictureHeight), 1,
          LongestSide);
    end;
  end;
end;

{ TSavePanel }

constructor TSavePanel.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  IsPlain := True;
  FTimer := TTimer.Create(Self);
  FTimer.Interval := 50;
  FTimer.OnTimer := Tick;
end;

destructor TSavePanel.Destroy;
begin
  FTimer.Enabled := False;
  FThread.Free;
  inherited Destroy;
end;

function KeyOf(const Choice: TImageSaveChoice): string;
begin
  Result := Format('%d %d %d %d', [Ord(Choice.Format), Choice.Quality, Choice.MostBytes,
    Ord(Choice.KeepsMetadata)]);
end;

function TSavePanel.GetChoice(out Choice: TImageSaveChoice): Boolean;
begin
  Choice := FChoice;
  Choice.MostBytes := 0;
  if FHasLimit then
    Choice.MostBytes := LimitOf(FLimit, FUnit = 1);
  Result := not FHasLimit or (Choice.MostBytes > 0);
end;

procedure TSavePanel.Build;
var
  I, Index: Integer;
  Choice: TImageSaveChoice;
  IsWhole, IsMade: Boolean;
  Size: string;
begin
  Index := 0;
  for I := 0 to High(SaveFormats) do
    if SaveFormats[I] = FChoice.Format then
      Index := I;
  AddTitle('다른 이름으로 저장');
  AddList('format', '파일 형식', Listed(FormatLabels), Index);
  if (FChoice.Format = ifJpeg) and not FHasLimit then
    AddSlide('quality', '품질', FChoice.Quality, 10, 100, 1);
  AddLimit(Self, FHasLimit, FChoice.Format = ifJpeg, FLimit, FUnit, LimitChange);
  AddDetails(Self, FChoice.KeepsMetadata);
  AddSpace(6);
  IsWhole := GetChoice(Choice);
  IsMade := IsWhole and (FMadeKey = KeyOf(Choice));
  Size := '';
  if IsMade and (FProblem <> '') then
    Size := FProblem
  else if IsMade then
    Size := FileSizeText(Length(FMade.Data))
  else if IsWhole then
    Size := '계산하는 중…';
  if IsMade and (FProblem <> '') then
    AddHint(Size)
  else
  begin
    AddFact('파일 크기', Size);
    Size := '';
    if IsMade then
      Size := SizeText(FMade.Width, FMade.Height);
    AddFact('이미지 크기', Size);
  end;
  AddSpace(12);
  AddButton(2, 4, 'cancel', '취소');
  AddButton(3, 4, 'save', '저장', 0, True).Enabled := IsWhole and not (IsMade and
    (FProblem <> ''));
  EndRow;
end;

procedure TSavePanel.Pressed(const Name: string; Tag: Integer);
begin
  if Name = 'fit' then
    FHasLimit := not FHasLimit
  else if Name = 'unit' then
    FUnit := Tag
  else if Name = 'details' then
    FChoice.KeepsMetadata := not FChoice.KeepsMetadata
  else if Name = 'cancel' then
    TForm(Owner).ModalResult := mrCancel
  else if Name = 'save' then
    TForm(Owner).ModalResult := mrOk;
end;

procedure TSavePanel.Picked(const Name: string; Index: Integer);
begin
  FChoice.Format := SaveFormats[Index];
end;

procedure TSavePanel.Slid(const Name: string; Value: Double; IsDone: Boolean);
begin
  FChoice.Quality := Round(Value);
end;

procedure TSavePanel.LimitChange(Sender: TObject);
begin
  if FLimit = TEdit(Sender).Text then Exit;
  FLimit := TEdit(Sender).Text;
  FWait := 0;
  Renew;
end;

{ Runs beside the window. Nothing else uses the picture for so long. }
procedure TSavePanel.Make;
begin
  FMade := FView.Encoded(FMaking);
end;

procedure TSavePanel.Take;
begin
  FThread.WaitFor;
  FProblem := '';
  if FThread.Problem <> nil then
    FProblem := ImageProblem(FThread.Problem);
  FreeAndNil(FThread);
  FMadeKey := FMakingKey;
  Renew;
end;

procedure TSavePanel.Tick(Sender: TObject);
var
  Choice: TImageSaveChoice;
begin
  if FThread <> nil then
  begin
    if FThread.Finished then
      Take;
    Exit;
  end;
  if not GetChoice(Choice) or (KeyOf(Choice) = FMadeKey) then Exit;
  { Waits for a pause in typing or dragging }
  if KeyOf(Choice) <> FMakingKey then
  begin
    FMakingKey := KeyOf(Choice);
    FMaking := Choice;
    FWait := 0;
    Exit;
  end;
  Inc(FWait);
  if FWait < 4 then Exit;
  FThread := TPhotoThread.Create(Make);
end;

procedure TSavePanel.Finish;
begin
  FTimer.Enabled := False;
  if FThread <> nil then
    Take;
end;

{ TImageSaveForm }

constructor TImageSaveForm.CreateFor(View: TImageView; const Choice: TImageSaveChoice);
begin
  CreateNew(Application);
  Caption := '다른 이름으로 저장';
  BorderStyle := bsDialog;
  Position := poMainFormCenter;
  KeyPreview := True;
  OnKeyDown := FormKeyDown;
  ClientWidth := 420;
  ClientHeight := 560;
  FPanel := TSavePanel.Create(Self);
  FPanel.FView := View;
  FPanel.FChoice := Choice;
  FPanel.FHasLimit := Choice.MostBytes > 0;
  FPanel.FLimit := '500';
  if Choice.MostBytes > 0 then
    FPanel.FLimit := PlainNumber(Choice.MostBytes / 1000, 3);
  FPanel.Parent := Self;
  FPanel.Align := alClient;
  FPanel.Renew;
end;

procedure TImageSaveForm.FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = vkEscape then
    ModalResult := mrCancel
  else if Key = vkReturn then
    FPanel.ClickPart(FPanel.FindPart('저장'))
  else
    Exit;
  Key := 0;
end;

{ TPhotoHead }

procedure TPhotoHead.Arrange;
var
  Part: TUiPart;
  Text: string;
  I, Left: Integer;
begin
  if FWindow = nil then Exit;
  AddText(20, 15, 300, PhotoTitles[FWindow.FTask], 16, UiText, True);
  for I := 0 to 1 do
  begin
    Part := AddPart(upOutline, 260 + I * 104, 11, 96, 30, IfThen(I = 0, '사진 더하기', '폴더 더하기'));
    Part.Tag := I;
    Part.OnClick := AddClick;
    Part.Enabled := not FWindow.FList.IsSaving and not FWindow.FList.IsStitching;
  end;
  Left := 0;
  for I := 0 to FWindow.FList.Count - 1 do
    Inc(Left, Ord(FWindow.FList[I].State in [psWaiting, psReading]));
  if Left > 0 then
  begin
    Text := '사진을 읽는 중: %d장 중 %d장';
    if FWindow.FTask = ptFaces then
      Text := '얼굴을 찾는 중: %d장 중 %d장';
    AddText(480, 18, Width - 500, Format(Text, [FWindow.FList.Count, FWindow.FList.Count - Left]),
      12, UiSecondary);
  end;
  AddPart(upLine, 0, Height - 1, Width, 1).Color := UiBorder;
end;

procedure TPhotoHead.AddClick(Sender: TObject);
var
  Dialog: TOpenDialog;
  Folder: string;
  Found: TStringList;
  Names: TStringArray;
  I: Integer;
begin
  Names := nil;
  if TUiPart(Sender).Tag = 0 then
  begin
    Dialog := TOpenDialog.Create(nil);
    try
      Dialog.Title := '사진 고르기';
      Dialog.Filter := '이미지|*.png;*.jpg;*.jpeg;*.jfif;*.webp;*.gif;*.bmp';
      Dialog.Options := Dialog.Options + [ofAllowMultiSelect];
      if not Dialog.Execute then Exit;
      SetLength(Names, Dialog.Files.Count);
      for I := 0 to High(Names) do
        Names[I] := Dialog.Files[I];
    finally
      Dialog.Free;
    end;
  end
  else
  begin
    Folder := AskFolder('폴더 고르기', '');
    if Folder = '' then Exit;
    Found := TStringList.Create;
    try
      PicturesIn(Folder, Found);
      SetLength(Names, Found.Count);
      for I := 0 to High(Names) do
        Names[I] := IncludeTrailingPathDelimiter(Folder) + Found[I];
    finally
      Found.Free;
    end;
  end;
  FWindow.AddFiles(Names);
end;

{ TPhotoNames }

procedure TPhotoNames.Arrange;
const
  CardWide = 184;
  CardHigh = 176;
var
  I, Columns: Integer;
  Part: TUiPart;
begin
  if FWindow = nil then Exit;
  Columns := Max(1, (Width - 16) div CardWide);
  for I := 0 to FWindow.FList.Count - 1 do
  begin
    if FWindow.FTask = ptConvert then
      Part := AddPart(upCustom, 12 + I mod Columns * CardWide, 12 + I div Columns * CardHigh,
        CardWide - 8, CardHigh - 8)
    else
      Part := AddPart(upCustom, 8, 8 + I * 60, Width - 16, 56);
    Part.Tag := I;
    Part.Checked := (I = FWindow.FSelected) and (FWindow.FTask <> ptConvert);
    Part.Hint := FWindow.FList[I].FileName;
    Part.OnClick := PhotoClick;
    Part.OnDraw := DrawPhoto;
    if (FWindow.FTask = ptConvert) and not FWindow.FList.IsSaving then
    begin
      Part := AddPart(upIcon, Part.X + Part.Width - 28, Part.Y + 4, 24, 24);
      Part.Icon := 'Close';
      Part.Tag := I;
      Part.Hint := '목록에서 빼기';
      Part.OnClick := RemoveClick;
    end;
  end;
  if FWindow.FTask = ptConvert then
  begin
    ContentHeight := 12 + (FWindow.FList.Count + Columns - 1) div Columns * CardHigh + 8;
    if FWindow.FList.Count = 0 then
      AddText(40, Height / 2 - 12, Width - 80,
        '사진이나 폴더를 더하면 크기와 형식을 한꺼번에 바꿉니다', 15, UiSecondary);
  end
  else
    ContentHeight := FWindow.FList.Count * 60 + 16;
end;

procedure TPhotoNames.DrawPhoto(ACanvas: TVectorCanvas; Part: TUiPart);
var
  Photo: TPhoto;
  Room, X, Y, Wide, Tall, Scale: Double;
  Name: string;
begin
  if Part.Tag >= FWindow.FList.Count then Exit;
  Photo := FWindow.FList[Part.Tag];
  if Part.IsChecked then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 8, UiAccentSoft, UiAccent)
  else if Part.IsHot then
    DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 8, UiHover);
  { The small picture in the middle of a square }
  Room := 44;
  X := Part.X + 6;
  Y := Part.Y + 6;
  if FWindow.FTask = ptConvert then
  begin
    Room := 116;
    X := Part.X + (Part.Width - Room) / 2;
  end;
  if Photo.Thumb.Width > 0 then
  begin
    if Photo.Shown = nil then
      Photo.Shown := PictureOf(Photo.Thumb);
    Scale := Room / Max(Photo.Thumb.Width, Photo.Thumb.Height);
    if Scale > 1 then
      Scale := 1;
    Wide := Max(1.0, Photo.Thumb.Width * Scale);
    Tall := Max(1.0, Photo.Thumb.Height * Scale);
    ACanvas.DrawGraphic(X + (Room - Wide) / 2, Y + (Room - Tall) / 2, Wide, Tall,
      TBitmap(Photo.Shown));
  end
  else
    DrawBox(ACanvas, X, Y, Room, Room, 4, UiHoverStrong);
  Name := ExtractFileName(Photo.FileName);
  if FWindow.FTask = ptConvert then
  begin
    DrawLabel(ACanvas, Part.X + 8, Part.Y + 134, Fit(Name, Part.Width - 16, 12), 12, UiText);
    DrawLabel(ACanvas, Part.X + 8, Part.Y + 152, Fit(FWindow.StateText(Photo), Part.Width - 16,
      11), 11, UiSecondary);
  end
  else
  begin
    DrawLabel(ACanvas, Part.X + 58, Part.Y + 19, Fit(Name, Part.Width - 66, 12), 12, UiText);
    DrawLabel(ACanvas, Part.X + 58, Part.Y + 37, Fit(FWindow.StateText(Photo), Part.Width - 66,
      11), 11, UiSecondary);
  end;
end;

procedure TPhotoNames.PhotoClick(Sender: TObject);
begin
  FWindow.Select(TUiPart(Sender).Tag);
end;

procedure TPhotoNames.RemoveClick(Sender: TObject);
begin
  FWindow.FHasOutcome := False;
  FWindow.FList.Remove(TUiPart(Sender).Tag);
  FWindow.Refresh;
end;

{ The photos put together, from small copies }

type
  TStitchPreview = class(TOfficeSurface)
  protected
    procedure DrawBack(ACanvas: TVectorCanvas); override;
  end;

procedure TStitchPreview.DrawBack(ACanvas: TVectorCanvas);
var
  Window: TPhotoWindow;
  Widths, Heights: array of Integer;
  Photos: array of TPhoto;
  Places: TStitchPlaces;
  I, W, H: Integer;
  Scale, X, Y: Double;
begin
  Window := TPhotoWindow(Owner);
  DrawBox(ACanvas, 0, 0, Width, Height, 0, UiCanvas);
  for I := 0 to Window.FList.Count - 1 do
    if Window.FList[I].State = psReady then
    begin
      SetLength(Photos, Length(Photos) + 1);
      Photos[High(Photos)] := Window.FList[I];
      SetLength(Widths, Length(Photos));
      Widths[High(Photos)] := Window.FList[I].Width;
      SetLength(Heights, Length(Photos));
      Heights[High(Photos)] := Window.FList[I].Height;
    end;
  if Photos = nil then
  begin
    X := (Width - WidthOf('사진을 두 장 이상 더하면 하나로 이어붙입니다', 15)) / 2;
    DrawLabel(ACanvas, X, Height / 2, '사진을 두 장 이상 더하면 하나로 이어붙입니다', 15, UiSecondary);
    Exit;
  end;
  Places := StitchLayout(Widths, Heights, Window.FPlan, W, H);
  Scale := Min(Max(1.0, Width - 48.0) / W, Max(1.0, Height - 84.0) / H);
  if Scale > 1 then
    Scale := 1;
  X := (Width - W * Scale) / 2;
  Y := (Height - 36 - H * Scale) / 2;
  DrawBox(ACanvas, X, Y, W * Scale, H * Scale, 0, MapColor(Window.FPlan.GapColor, clWhite));
  for I := 0 to High(Places) do
  begin
    if Photos[I].Shown = nil then
      Photos[I].Shown := PictureOf(Photos[I].Thumb);
    ACanvas.DrawGraphic(X + Places[I].X * Scale, Y + Places[I].Y * Scale, Places[I].Width * Scale,
      Places[I].Height * Scale, TBitmap(Photos[I].Shown));
  end;
  DrawLabel(ACanvas, (Width - WidthOf(SizeText(W, H), 12)) / 2, Height - 24, SizeText(W, H), 12,
    UiSecondary);
end;

{ TPhotoPanel }

procedure TPhotoPanel.Build;
var
  Photo: TPhoto;
  I, Index: Integer;
  IsBusy, IsReading: Boolean;
begin
  if (FWindow = nil) or (FWindow.FList = nil) then Exit;
  Photo := nil;
  if (FWindow.FSelected >= 0) and (FWindow.FSelected < FWindow.FList.Count) then
    Photo := FWindow.FList[FWindow.FSelected];
  IsBusy := FWindow.FList.IsSaving or FWindow.FList.IsStitching;
  IsReading := FWindow.FList.IsBusy and not IsBusy;
  case FWindow.FTask of
    ptFaces:
      begin
        AddCovers(Self, FWindow.FStage.Cover);
        if (Photo <> nil) and (Photo.State = psReady) then
          AddMarks(Self, Photo.Marks);
        if Photo = nil then
          AddHint('얼굴은 이 PC 안에서만 찾습니다. 사진을 밖으로 보내지 않습니다.')
        else
        begin
          AddButton(0, 1, 'remove', '목록에서 빼기').Enabled := not IsBusy;
          EndRow;
        end;
        AddDetails(Self, FWindow.FJob.KeepsMetadata);
      end;
    ptStitch:
      begin
        if Photo <> nil then
        begin
          AddButton(0, 2, 'move', '앞으로', -1).Enabled := not IsBusy and (FWindow.FSelected > 0);
          AddButton(1, 2, 'move', '뒤로', 1).Enabled := not IsBusy and
            (FWindow.FSelected < FWindow.FList.Count - 1);
          AddSpace(36);
          AddButton(0, 1, 'remove', '목록에서 빼기').Enabled := not IsBusy;
          EndRow;
        end;
        AddList('direction', '방향', Listed(['위아래로', '좌우로']), Ord(not FWindow.FPlan.Down));
        AddSlide('gap', '간격', FWindow.FPlan.Gap, 0, 200, 1, 'px');
        if FWindow.FPlan.Gap > 0 then
          AddColors('gapColor', '간격 색', FWindow.FPlan.GapColor);
        AddHint('새 이미지로 열립니다. 저장할 때 파일 이름을 정합니다.');
        if FWindow.FStitchFailed then
          AddHint('이미지를 고치지 못했습니다.');
        AddButton(0, 1, 'stitch', IfThen(IsBusy, '처리 중…', '이어붙이기'), 0, True).Enabled :=
          not IsBusy and not IsReading and (FWindow.FList.ReadyCount >= 2);
        EndRow;
        Exit;
      end;
    ptConvert:
      begin
        Index := 0;
        if FWindow.FJob.Size = pzPercent then
          Index := 1
        else if FWindow.FJob.Size = pzKeep then
          Index := 2;
        AddList('newSize', '이미지 크기', Listed(['긴 변 맞추기', '비율로 줄이기', '그대로']), Index);
        if Index = 0 then
        begin
          AddEdit(0, 'longest', '긴 변(픽셀)', IntToStr(FWindow.FJob.SizeValue));
          AddSpace(60);
          AddHint('이보다 작은 사진은 키우지 않습니다.');
        end
        else if Index = 1 then
          AddSlide('percent', '비율로 줄이기', FWindow.FJob.SizeValue, 5, 100, 1, '%');
        Index := 0;
        for I := 0 to High(SaveFormats) do
          if SaveFormats[I] = FWindow.FJob.Format then
            Index := I + 1;
        AddList('newFormat', '파일 형식', Listed(['원래 형식', FormatLabels[0], FormatLabels[1],
          FormatLabels[2]]), Index);
        if (FWindow.FJob.Format = ifJpeg) and not FWindow.FHasLimit then
          AddSlide('quality', '품질', FWindow.FJob.Quality, 10, 100, 1);
        AddLimit(Self, FWindow.FHasLimit, FWindow.FJob.Format in [ifNone, ifJpeg], FWindow.FLimit,
          FWindow.FUnit, FWindow.LimitChange);
        AddDetails(Self, FWindow.FJob.KeepsMetadata);
      end;
  end;
  AddHint('새 폴더를 만들어 저장합니다. 원본은 바뀌지 않습니다.');
  if FWindow.FHasOutcome then
  begin
    AddHint(Format('%d장을 저장했습니다.', [FWindow.FList.Saved]));
    if FWindow.FList.Failed.Count > 0 then
      AddHint('저장하지 못함: ' + StringReplace(Trim(FWindow.FList.Failed.Text), LineEnding, ', ',
        [rfReplaceAll]));
    if FWindow.FList.Saved > 0 then
    begin
      AddButton(0, 1, 'folder', '폴더 열기');
      AddSpace(36);
    end;
  end;
  if FWindow.FList.IsSaving then
    AddButton(0, 1, 'saveAll', Format('%d장 중 %d장 저장', [FWindow.FList.ReadyCount,
      FWindow.FList.Done]), 0, True).Enabled := False
  else
    AddButton(0, 1, 'saveAll', '모두 저장', 0, True).Enabled := not IsReading and
      (FWindow.FList.ReadyCount > 0) and (not FWindow.FHasLimit or (LimitOf(FWindow.FLimit,
      FWindow.FUnit = 1) > 0));
  EndRow;
end;

procedure TPhotoPanel.Pressed(const Name: string; Tag: Integer);
var
  Cover: TFaceCover;
  At: Integer;
begin
  if Name = 'saveAll' then
  begin
    FWindow.SaveAll;
    Exit;
  end;
  if Name = 'folder' then
  begin
    ShowInFolder(FWindow.FList.Folder);
    Exit;
  end;
  FWindow.FHasOutcome := False;
  At := FWindow.FSelected;
  if Name = 'cover' then
  begin
    Cover := FWindow.FStage.Cover;
    SetCoverKind(Cover, Tag);
    FWindow.FStage.Cover := Cover;
  end
  else if Name = 'all' then
    FWindow.FStage.CoverAll(True)
  else if Name = 'none' then
    FWindow.FStage.CoverAll(False)
  else if Name = 'remove' then
  begin
    FWindow.FList.Remove(At);
    FWindow.Select(Min(At, FWindow.FList.Count - 1));
  end
  else if Name = 'move' then
  begin
    FWindow.FList.Move(At, At + Tag);
    FWindow.Select(At + Tag);
  end
  else if Name = 'details' then
    FWindow.FJob.KeepsMetadata := not FWindow.FJob.KeepsMetadata
  else if Name = 'fit' then
    FWindow.FHasLimit := not FWindow.FHasLimit
  else if Name = 'unit' then
    FWindow.FUnit := Tag
  else if Name = 'stitch' then
  begin
    FWindow.FStitchFailed := False;
    FWindow.FWasStitching := True;
    FWindow.FList.StartStitching(FWindow.FPlan);
  end;
end;

procedure TPhotoPanel.Picked(const Name: string; Index: Integer);
const
  FirstValues: array[0..2] of Integer = (1920, 50, 0);
  Sizes: array[0..2] of TPhotoSize = (pzLongest, pzPercent, pzKeep);
var
  Cover: TFaceCover;
begin
  FWindow.FHasOutcome := False;
  if Name = 'sticker' then
  begin
    Cover := FWindow.FStage.Cover;
    SetSticker(Cover, Index);
    FWindow.FStage.Cover := Cover;
  end
  else if Name = 'direction' then
    FWindow.FPlan.Down := Index = 0
  else if Name = 'newSize' then
  begin
    FWindow.FJob.Size := Sizes[Index];
    FWindow.FJob.SizeValue := FirstValues[Index];
  end
  else if Name = 'newFormat' then
  begin
    FWindow.FJob.Format := ifNone;
    if Index > 0 then
      FWindow.FJob.Format := SaveFormats[Index - 1];
  end;
  FWindow.Refresh;
end;

procedure TPhotoPanel.Slid(const Name: string; Value: Double; IsDone: Boolean);
begin
  FWindow.FHasOutcome := False;
  if Name = 'gap' then
    FWindow.FPlan.Gap := Round(Value)
  else if Name = 'percent' then
    FWindow.FJob.SizeValue := Round(Value)
  else
    FWindow.FJob.Quality := Round(Value);
  if FWindow.FPreview <> nil then
    FWindow.FPreview.Invalidate;
  FWindow.FNames.Invalidate;
end;

procedure TPhotoPanel.ColorPicked(const Name, Color: string);
begin
  FWindow.FPlan.GapColor := Color;
  FWindow.FPreview.Invalidate;
end;

procedure TPhotoPanel.Typed(const Name, Text: string);
const
  { What a JPEG can store on one side }
  MostSide = 65535;
begin
  if (Name <> 'longest') or (StrToIntDef(Trim(Text), 0) < 1) then Exit;
  FWindow.FHasOutcome := False;
  FWindow.FJob.SizeValue := Min(StrToInt(Trim(Text)), MostSide);
  FWindow.FNames.Invalidate;
end;

{ TPhotoWindow }

constructor TPhotoWindow.CreateTask(Task: TPhotoTask; Colors: TColorDialog; const FileName: string);
begin
  CreateNew(Application);
  FTask := Task;
  FSelected := -1;
  FList := TPhotoList.Create(Task = ptFaces, IfThen(Task = ptStitch, 640, 192));
  FJob := PhotoJob;
  FJob.Covers := Task = ptFaces;
  if Task = ptConvert then
  begin
    FJob.Size := pzLongest;
    FJob.SizeValue := 1920;
  end;
  { Photos whose faces are covered should not tell where they were taken either. }
  FJob.KeepsMetadata := Task <> ptFaces;
  FLimit := '500';
  FPlan.Down := True;
  FPlan.Gap := 0;
  FPlan.GapColor := '#ffffff';
  Caption := PhotoTitles[Task];
  Position := poMainFormCenter;
  ClientWidth := 1040;
  ClientHeight := 700;
  Color := UiCanvas;
  KeyPreview := True;
  OnKeyDown := FormKeyDown;
  OnCloseQuery := FormCloseQuery;
  FHead := TPhotoHead.Create(Self);
  FHead.Height := 53;
  FHead.Align := alTop;
  FPanel := TPhotoPanel.Create(Self);
  FPanel.IsPlain := True;
  FPanel.Width := 300;
  FPanel.Align := alRight;
  FPanel.ColorDialog := Colors;
  FNames := TPhotoNames.Create(Self);
  FNames.Width := 230;
  FNames.Align := alLeft;
  if Task = ptConvert then
    FNames.Align := alClient;
  if Task = ptFaces then
  begin
    FStage := TImageView.Create(Self);
    FStage.Align := alClient;
    FStage.OnTool := StageChange;
  end;
  if Task = ptStitch then
  begin
    FPreview := TStitchPreview.Create(Self);
    FPreview.Align := alClient;
  end;
  FHead.FWindow := Self;
  FPanel.FWindow := Self;
  FNames.FWindow := Self;
  FHead.Parent := Self;
  FPanel.Parent := Self;
  FNames.Parent := Self;
  if FStage <> nil then
    FStage.Parent := Self;
  if FPreview <> nil then
    FPreview.Parent := Self;
  FTimer := TTimer.Create(Self);
  FTimer.Interval := 60;
  FTimer.OnTimer := Tick;
  if FileName <> '' then
    AddFiles([FileName])
  else
    Refresh;
end;

destructor TPhotoWindow.Destroy;
begin
  FTimer.Enabled := False;
  FList.StopSaving;
  if FStage <> nil then
    FStage.OnTool := nil;
  inherited Destroy;
  FList.Free;
end;

procedure TPhotoWindow.AddFiles(const Names: array of string);
begin
  if FList.Add(Names) = 0 then Exit;
  FHasOutcome := False;
  if FSelected < 0 then
    FSelected := 0;
  Refresh;
end;

procedure TPhotoWindow.Refresh;
begin
  FHead.Renew;
  FNames.Renew;
  FPanel.Renew;
  if FPreview <> nil then
    FPreview.Invalidate;
end;

procedure TPhotoWindow.Select(Index: Integer);
begin
  FSelected := Index;
  ShowSelected;
  Refresh;
end;

{ The photo in full. It is read again each time, as a hundred of them would not fit in memory. }
procedure TPhotoWindow.ShowSelected;
var
  Photo: TPhoto;
begin
  if FStage = nil then Exit;
  Photo := nil;
  if (FSelected >= 0) and (FSelected < FList.Count) then
    Photo := FList[FSelected];
  if (Photo = nil) or not (Photo.State in [psReady, psMoving]) then
  begin
    FStage.Visible := False;
    FStaged := '';
    Exit;
  end;
  if FStaged = Photo.FileName then Exit;
  FIsStaging := True;
  try
    try
      FStage.LoadFromFile(Photo.FileName);
      if Photo.State = psReady then
        FStage.MarkFaces(Photo.Marks);
      FStage.Visible := True;
      FStaged := Photo.FileName;
      Photo.Seen := True;
    except
      on E: Exception do
      begin
        Photo.State := psUnreadable;
        FStage.Visible := False;
      end;
    end;
  finally
    FIsStaging := False;
  end;
end;

procedure TPhotoWindow.StageChange(Sender: TObject);
begin
  if FIsStaging or (FStaged = '') or (FSelected < 0) or (FList[FSelected].FileName <> FStaged) then
    Exit;
  FHasOutcome := False;
  if FStage.Tool = itFaces then
    FList.SetMarks(FSelected, FStage.Faces);
  FPanel.Renew;
  FNames.Invalidate;
end;

function TPhotoWindow.StateText(Photo: TPhoto): string;
var
  W, H: Integer;
  Mark: TFaceMark;
  IsUnsure: Boolean;
begin
  case Photo.State of
    psWaiting: Exit('기다리는 중');
    psReading: Exit(IfThen(FTask = ptFaces, '얼굴을 찾는 중…', '읽는 중…'));
    psUnreadable: Exit('열 수 없음');
    psMoving: Exit('움직이는 이미지라 뺌');
  end;
  Result := SizeText(Photo.Width, Photo.Height);
  if FTask = ptConvert then
  begin
    SizeAfter(Photo.Width, Photo.Height, FJob, W, H);
    if (W <> Photo.Width) or (H <> Photo.Height) then
      Result := Result + ' → ' + SizeText(W, H);
  end
  else if FTask = ptFaces then
  begin
    IsUnsure := False;
    for Mark in Photo.Marks do
      IsUnsure := IsUnsure or not Mark.IsSure;
    Result := '얼굴 없음';
    if Photo.Marks <> nil then
      Result := Format('얼굴 %d곳', [Length(Photo.Marks)]) + IfThen(IsUnsure, ', 확인 필요', '');
    if not Photo.Seen then
      Result := Result + ' · 아직 안 봄';
  end;
end;

procedure TPhotoWindow.LimitChange(Sender: TObject);
begin
  if FLimit = TEdit(Sender).Text then Exit;
  FLimit := TEdit(Sender).Text;
  FHasOutcome := False;
  FPanel.Renew;
end;

procedure TPhotoWindow.SaveAll;
var
  Parent: string;
  I, Unseen: Integer;
begin
  Unseen := 0;
  if FTask = ptFaces then
    for I := 0 to FList.Count - 1 do
      Inc(Unseen, Ord((FList[I].State = psReady) and not FList[I].Seen));
  if (Unseen > 0) and (MessageDlg(Format('아직 보지 않은 사진이 %d장 있습니다. 놓친 얼굴이 있을 수 ' +
    '있습니다. 그대로 저장할까요?', [Unseen]), mtConfirmation, [mbYes, mbNo], 0) <> mrYes) then
    Exit;
  Parent := AskFolder('저장할 곳 고르기', '여기에 저장');
  if Parent = '' then Exit;
  FHasOutcome := False;
  FJob.MostBytes := 0;
  if (FTask = ptConvert) and FHasLimit then
    FJob.MostBytes := LimitOf(FLimit, FUnit = 1);
  if FStage <> nil then
    FJob.Cover := FStage.Cover;
  try
    FList.StartSaving(Parent, IfThen(FTask = ptFaces, '얼굴 가린 사진', '바꾼 사진'), FJob);
  except
    on E: Exception do
      MessageDlg('저장하지 못했습니다: ' + E.Message, mtError, [mbOK], 0);
  end;
end;

procedure TPhotoWindow.Tick(Sender: TObject);
var
  WasSaving: Boolean;
begin
  WasSaving := FList.IsSaving;
  if not FList.Step then Exit;
  if WasSaving and not FList.IsSaving then
    FHasOutcome := True;
  if FWasStitching and not FList.IsStitching then
  begin
    FWasStitching := False;
    FStitchFailed := FList.Result.Px = nil;
    if not FStitchFailed then
      ModalResult := mrOk;
  end;
  ShowSelected;
  Refresh;
end;

procedure TPhotoWindow.Finish;
begin
  while FList.IsBusy do
  begin
    Tick(nil);
    Sleep(2);
  end;
end;

function TPhotoWindow.CanClose: Boolean;
begin
  Result := True;
  if (FTask = ptFaces) and (FList.IsSaving or (FList.ReadyCount > 0) and not FHasOutcome) then
    Result := MessageDlg('닫으면 표시한 내용이 사라집니다. 닫을까요?', mtConfirmation, [mbYes, mbNo],
      0) = mrYes;
end;

procedure TPhotoWindow.FormCloseQuery(Sender: TObject; var CanClose: Boolean);
begin
  if ModalResult <> mrOk then
    CanClose := Self.CanClose;
end;

procedure TPhotoWindow.FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = vkEscape then
    Close
  else if (Key in [vkUp, vkDown]) and (FTask <> ptConvert) and (FPanel.EditOf('limit') = nil) then
    Select(EnsureRange(FSelected + IfThen(Key = vkUp, -1, 1), Min(0, FList.Count - 1),
      FList.Count - 1))
  else
    Exit;
  Key := 0;
end;

{ TImagePage }

procedure TImagePage.MakeView;
begin
  FView := TImageView.Create(Self);
  FView.Parent := Self;
  FView.Align := alClient;
  FView.OutsideColor := UiCanvas;
  FView.OnChange := StateChanged;
  FView.OnSelect := StateChanged;
  FView.OnTool := StateChanged;
  FView.OnZoom := ViewZoom;
  FView.OnProblem := PictureProblem;
end;

procedure TImagePage.Silence;
begin
  FView.OnChange := nil;
  FView.OnSelect := nil;
  FView.OnTool := nil;
  FView.OnZoom := nil;
  FView.OnProblem := nil;
end;

function TImagePage.GetControl: TWinControl;
begin
  Result := FView;
end;

function TImagePage.GetModified: Boolean;
begin
  Result := FView.Modified;
end;

procedure TImagePage.DoLoad(const AFileName, Password: string);
begin
  FView.LoadFromFile(AFileName);
end;

procedure TImagePage.DoSave(const AFileName: string);
begin
  FView.SaveToFile(AFileName, FChoice);
end;

class function TImagePage.Kind: string;
begin
  Result := 'image';
end;

class function TImagePage.Reads(const AFileName: string): Boolean;
begin
  Result := ImageFormatOfFile(AFileName) <> ifNone;
end;

class function TImagePage.ProblemOf(E: Exception): string;
begin
  Result := '';
  if E is EImageError then
    Result := ImageProblem(E);
end;

procedure TImagePage.SetUpDialog(Dialog: TSaveDialog; const Name: string);
begin
  case FChoice.Format of
    ifJpeg: Dialog.Filter := 'JPEG|*.jpg;*.jpeg';
    ifWebp: Dialog.Filter := 'WebP|*.webp';
  else
    Dialog.Filter := 'PNG|*.png';
  end;
  Dialog.DefaultExt := Copy(ExtensionOf(FChoice.Format), 2, 4);
end;

procedure TImagePage.EndEdit;
begin
  FView.EndEdit;
end;

function TImagePage.IsTyping: Boolean;
begin
  Result := FView.IsTyping;
end;

procedure TImagePage.FocusEditor;
begin
  if FView.CanFocus and not FView.IsTyping then
    FView.SetFocus;
end;

function TImagePage.CanUndo: Boolean;
begin
  Result := FView.CanUndo;
end;

function TImagePage.CanRedo: Boolean;
begin
  Result := FView.CanRedo;
end;

procedure TImagePage.Undo;
begin
  FView.Undo;
end;

procedure TImagePage.Redo;
begin
  FView.Redo;
end;

function TImagePage.Percent: Integer;
begin
  Result := Round(FView.Scale * 100);
end;

procedure TImagePage.ZoomBy(Factor: Double);
begin
  if Factor = 0 then
    FView.Scale := 1
  else
    FView.Scale := FView.Scale * Factor;
end;

function TImagePage.CanFit: Boolean;
begin
  Result := True;
end;

procedure TImagePage.ZoomToFit;
begin
  FView.ZoomToFit;
end;

procedure TImagePage.PictureProblem(const Text: string);
begin
  MessageDlg(Text, mtError, [mbOK], 0);
end;

{ Each saving asks how to write it. }
function TImagePage.CanAutoSave: Boolean;
begin
  Result := False;
end;

{ TImageCommands }

constructor TImageCommands.CreateIn(AEditor: TOfficeEditor);
begin
  CreateFor(AEditor, AEditor.MenuBar, AEditor.ViewMenu, AEditor.ColorDialog);
  AddTools(AEditor.Ribbon, AEditor.ViewMenu, AEditor.ZoomInItem, AEditor.ZoomOutItem,
    AEditor.ZoomFitItem);
  FPanel.Parent := AEditor.Stage;
  Host := AEditor;
end;

class function TImageCommands.PageClass: TDocumentPageClass;
begin
  Result := TImagePage;
end;

class function TImageCommands.NewName: string;
begin
  Result := '제목 없는 이미지';
end;

class function TImageCommands.NewCaption: string;
begin
  Result := '클립보드의 이미지로 새로 만들기';
end;

class function TImageCommands.Masks: string;
begin
  Result := '*.png;*.jpg;*.jpeg;*.jfif;*.webp;*.gif;*.bmp';
end;

class function TImageCommands.Prints: Boolean;
begin
  Result := True;
end;

procedure TImageCommands.ShowBar(Bar: TSheetBar);
begin
  Bar.SetText(Trim(PlaceText + '   ' + SizeText(View.PictureWidth, View.PictureHeight)));
end;

function TImageCommands.StatusText: string;
begin
  Result := '';
  if View.IsWatched then
    Result := '움직이는 이미지는 보기만 할 수 있습니다. 메뉴의 이미지에서 첫 장면을 고칠 수 있습니다.'
  else if (View.Session <> nil) and View.Session.Source.IsDeep then
    Result := '고쳐서 저장하면 일반 색(채널당 8비트)으로 바뀝니다.';
end;

procedure TImageCommands.NewDocument;
begin
  PasteNew;
end;

{ A picture that no file holds yet }
procedure TImageCommands.NewPicture(const Picture: TBitmapData);
var
  Fresh: TDocumentPage;
begin
  Fresh := Host.NewPage(TImagePage);
  if Fresh = nil then Exit;
  TImagePage(Fresh).View.LoadFromBitmap(Picture);
  Fresh.FocusEditor;
end;

{ Asks for the kind of file, and for its name when it needs one }
function TImageCommands.AskFile(APage: TDocumentPage; AskName: Boolean; var Name: string): Boolean;
var
  Picture: TImageView;
  Choice: TImageSaveChoice;
  Own: TImageFormat;
  Dialog: TSaveDialog;
begin
  Result := False;
  Picture := TImagePage(APage).View;
  Picture.Settle;
  Choice := Picture.UsualChoice;
  Own := ImageFormatOfFile(Name);
  { The other frames of a moving picture would be lost. }
  if Picture.Session.Source.IsAnimated and not Picture.IsSavedHere then
    Own := ifNone;
  if CanWriteImage(Own) then
    Choice.Format := Own;
  if AskName or not CanWriteImage(Own) then
  begin
    if not AskSave(Picture, Choice) then Exit;
    TImagePage(APage).Choice := Choice;
    Dialog := Host.SaveDialog;
    APage.SetUpDialog(Dialog, Name);
    Dialog.FilterIndex := 1;
    Dialog.FileName := APage.Title;
    if Name <> '' then
      Dialog.FileName := ChangeFileExt(Name, '');
    if not Dialog.Execute then Exit;
    Name := Dialog.FileName;
    if ImageFormatOfFile(Name) <> Choice.Format then
    begin
      Name := Name + ExtensionOf(Choice.Format);
      if FileExists(Name) and not Host.Asks(Format('"%s" 파일이 이미 있습니다. 바꿀까요?',
        [ExtractFileName(Name)]), '바꾸기') then Exit;
    end;
  end;
  if not AskFlatten(Picture, Choice) then Exit;
  TImagePage(APage).Choice := Choice;
  Result := True;
end;

constructor TImageCommands.CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem;
  Colors: TColorDialog);
const
  Quick: array[0..7] of string = ('왼쪽으로 90도 회전', '오른쪽으로 90도 회전', '좌우 뒤집기',
    '상하 뒤집기', '자동 보정', '흑백', '세피아', '색 반전');
var
  Tool: TImageTool;
  I: Integer;
begin
  inherited Create(AOwner);
  FItems := TStringList.Create;
  FNeighbours := TStringList.Create;
  FMenu := TMenuItem.Create(Self);
  FMenu.Caption := '이미지';
  FMenu.Visible := False;
  Menu.Items.Insert(Menu.Items.IndexOf(Before), FMenu);
  Add(FMenu, 'Copy', '이미지 복사', CopyClick, 0, scCtrl + Ord('C'));
  Add(FMenu, 'Paste', '붙여넣어 새 이미지로 열기', PasteClick, 0, scCtrl + Ord('V'));
  FMenu.Add(NewItem('-', scNone, nil, Self));
  for Tool := itCrop to High(TImageTool) do
  begin
    if Tool in [itAdjust, itText, itMosaic, itMany] then
      FMenu.Add(NewItem('-', scNone, nil, Self));
    Add(FMenu, ToolKeys[Tool], ToolNames[Tool], ToolClick, Ord(Tool));
  end;
  FMenu.Add(NewItem('-', scNone, nil, Self));
  for I := 0 to High(Quick) do
    Add(FMenu, 'Quick' + IntToStr(I), Quick[I], QuickClick, I);
  Add(FMenu, 'FirstFrame', '첫 장면 고치기', FirstFrameClick);
  FPanel := TImagePanel.Create(Self);
  FPanel.Visible := False;
  FPanel.Align := alRight;
  FPanel.ColorDialog := Colors;
  FPanel.OnClose := PanelClose;
  FPanel.OnMany := ManyPick;
end;

destructor TImageCommands.Destroy;
begin
  FItems.Free;
  FNeighbours.Free;
  inherited Destroy;
end;

function TImageCommands.Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
  Tag: Integer; ShortCut: TShortCut): TMenuItem;
begin
  Result := NewItem(Caption, scNone, Click, Self);
  Result.Name := 'Im' + Name;
  Result.Tag := Tag;
  FItems.AddObject(Format('%s=%d', [Name, ShortCut]), Result);
  Menu.Add(Result);
end;

function TImageCommands.GetItem(const Name: string): TMenuItem;
begin
  Result := TMenuItem(FItems.Objects[FItems.IndexOfName(Name)]);
end;

function TImageCommands.GetView: TImageView;
begin
  Result := nil;
  if FPage <> nil then
    Result := TImagePage(FPage).View;
end;

procedure TImageCommands.AddTools(Ribbon: TRibbon; ViewMenu, ZoomIn, ZoomOut, ZoomFit: TMenuItem);
var
  Tool: TImageTool;
begin
  Add(ViewMenu, 'Previous', '이전 이미지', StepClick, -1);
  Add(ViewMenu, 'Next', '다음 이미지', StepClick, 1);
  Ribbon.BeginTools('image');
  for Tool := itCrop to High(TImageTool) do
  begin
    if Tool in [itAdjust, itText, itMosaic, itMany] then
      Ribbon.AddGap;
    Ribbon.AddTool('Image' + ToolKeys[Tool], Items[ToolKeys[Tool]]);
  end;
  Ribbon.AddGap;
  Ribbon.AddTool('ImageCopy', Items['Copy']);
  Ribbon.AddTool('ImagePaste', Items['Paste']);
  Ribbon.AddGap;
  Ribbon.AddTool('Left', Items['Previous']);
  Ribbon.AddTool('Right', Items['Next']);
  Ribbon.AddTool('ZoomOut', ZoomOut);
  Ribbon.AddTool('ZoomIn', ZoomIn);
  Ribbon.AddTool('Fit', ZoomFit);
end;

procedure TImageCommands.ShowPage(APage: TDocumentPage);
var
  I: Integer;
  Item: TMenuItem;
  CanEdit: Boolean;
  Kind: TImageTool;
begin
  if (APage <> nil) and not (APage is TImagePage) then
    APage := nil;
  FPage := APage;
  FMenu.Visible := APage <> nil;
  Items['Previous'].Visible := APage <> nil;
  Items['Next'].Visible := APage <> nil;
  CanEdit := (View <> nil) and not View.IsWatched;
  for I := 0 to FItems.Count - 1 do
  begin
    Item := TMenuItem(FItems.Objects[I]);
    if APage <> nil then
      Item.ShortCut := StrToInt(FItems.ValueFromIndex[I])
    else
      Item.ShortCut := scNone;
    Item.Enabled := CanEdit;
  end;
  Items['Copy'].Enabled := View <> nil;
  Items['Paste'].Enabled := True;
  Items['Info'].Enabled := View <> nil;
  Items['FirstFrame'].Visible := (View <> nil) and View.IsWatched;
  Items['FirstFrame'].Enabled := True;
  for Kind := itCrop to High(TImageTool) do
    Items[ToolKeys[Kind]].Checked := (View <> nil) and (View.Tool = Kind);
  if APage <> nil then
  begin
    { The keys of the text that is typed are for the text. }
    if View.IsTyping then
    begin
      Items['Copy'].ShortCut := scNone;
      Items['Paste'].ShortCut := scNone;
    end;
    View.OnStep := ViewStep;
    if ExtractFileDir(APage.FileName) <> FNeighbourFolder then
    begin
      FNeighbourFolder := ExtractFileDir(APage.FileName);
      FNeighbours.Clear;
      if APage.FileName <> '' then
        PicturesIn(FNeighbourFolder, FNeighbours);
    end;
    FPanel.ShowView(View, APage.FileName);
  end
  else
    FPanel.ShowView(nil, '');
  Items['Previous'].Enabled := Neighbour(-1) <> '';
  Items['Next'].Enabled := Neighbour(1) <> '';
end;

function TImageCommands.Neighbour(Direction: Integer): string;
var
  At: Integer;
begin
  Result := '';
  if (FPage = nil) or (FPage.FileName = '') then Exit;
  At := FNeighbours.IndexOf(ExtractFileName(FPage.FileName));
  if At < 0 then Exit;
  At := At + Direction;
  if (At >= 0) and (At < FNeighbours.Count) then
    Result := IncludeTrailingPathDelimiter(FNeighbourFolder) + FNeighbours[At];
end;

function TImageCommands.PlaceText: string;
var
  At: Integer;
begin
  Result := '';
  if (FPage = nil) or (FPage.FileName = '') or (FNeighbours.Count < 2) then Exit;
  At := FNeighbours.IndexOf(ExtractFileName(FPage.FileName));
  if At >= 0 then
    Result := Format('%d / %d', [At + 1, FNeighbours.Count]);
end;

procedure TImageCommands.ViewStep(Sender: TObject; Direction: Integer);
var
  Name: string;
begin
  Name := Neighbour(Direction);
  if Name <> '' then
    Host.ReplaceFile(FPage, Name);
end;

procedure TImageCommands.StepClick(Sender: TObject);
begin
  ViewStep(Sender, TMenuItem(Sender).Tag);
end;

procedure TImageCommands.CopyClick(Sender: TObject);
begin
  if View <> nil then
    View.CopyToClipboard;
end;

procedure TImageCommands.PasteClick(Sender: TObject);
begin
  PasteNew;
end;

procedure TImageCommands.PasteNew;
var
  Source: TImageSource;
begin
  if not HasClipboardPicture then
    MessageDlg('클립보드에 이미지가 없습니다. 먼저 화면을 캡처하거나 이미지를 복사하세요.',
      mtInformation, [mbOK], 0)
  else
    try
      NewPicture(DecodeImage(ClipboardPicture, Source));
    except
      on E: EImageError do
        MessageDlg(ImageProblem(E), mtError, [mbOK], 0);
    end;
end;

procedure TImageCommands.ToolClick(Sender: TObject);
var
  Tool: TImageTool;
begin
  if View = nil then Exit;
  Tool := TImageTool(TMenuItem(Sender).Tag);
  if View.Tool = Tool then
    Tool := itLook;
  View.Tool := Tool;
  if View.CanFocus then
    View.SetFocus;
end;

procedure TImageCommands.QuickClick(Sender: TObject);
const
  Commands: array[0..7] of string = ('"rotate","degrees":-90', '"rotate","degrees":90',
    '"flip","axis":"horizontal"', '"flip","axis":"vertical"', '"autoLevels"', '"grayscale"',
    '"sepia"', '"invert"');
begin
  if View = nil then Exit;
  View.Settle;
  View.Apply('[{"op":' + Commands[TMenuItem(Sender).Tag] + '}]');
end;

procedure TImageCommands.FirstFrameClick(Sender: TObject);
begin
  if View <> nil then
    View.EditFirstFrame;
end;

procedure TImageCommands.PanelClose(Sender: TObject);
begin
  if View = nil then Exit;
  View.Settle;
  View.Tool := itLook;
  View.Escape;
end;

procedure TImageCommands.ManyPick(Sender: TObject; Index: Integer);
begin
  OpenMany(TPhotoTask(Index));
end;

procedure TImageCommands.OpenMany(Task: TPhotoTask);
var
  Name: string;
  Made: TBitmapData;
begin
  Name := '';
  { What is not in the file yet would be missing. }
  if (FPage <> nil) and not FPage.Modified then
    Name := FPage.FileName;
  Made := Default(TBitmapData);
  PhotoWindow := TPhotoWindow.CreateTask(Task, FPanel.ColorDialog, Name);
  try
    PhotoWindow.ShowModal;
    if Task = ptStitch then
      Made := PhotoWindow.List.Result;
  finally
    FreeAndNil(PhotoWindow);
  end;
  if Made.Px <> nil then
    NewPicture(Made);
end;

function TImageCommands.AskSave(View: TImageView; var Choice: TImageSaveChoice): Boolean;
begin
  View.Settle;
  ImageSaveForm := TImageSaveForm.CreateFor(View, Choice);
  try
    Result := ImageSaveForm.ShowModal = mrOk;
    ImageSaveForm.Panel.Finish;
    if Result then
      Result := ImageSaveForm.Panel.GetChoice(Choice);
  finally
    FreeAndNil(ImageSaveForm);
  end;
end;

function TImageCommands.AskFlatten(View: TImageView; const Choice: TImageSaveChoice): Boolean;
begin
  Result := (Choice.Format <> ifJpeg) or View.IsOpaque or
    (MessageDlg('투명한 부분이 흰색으로 바뀝니다. JPEG로 저장할까요?'#10#10 +
    '투명한 부분을 남기려면 PNG나 WebP로 저장하세요.', mtConfirmation, [mbYes, mbNo], 0) = mrYes);
end;

{ On one sheet, which lies as the picture does. A point is never larger than on the screen. }
procedure TImageCommands.Print;
const
  { In parts of the paper: 28.35 points of the shorter side of A4 }
  Edge = 28.35 / 595.28;
var
  Wide, Tall, Dot, Scale, Room: Double;
  Left, Top: Integer;
begin
  if View = nil then Exit;
  View.Settle;
  Printer.Title := ChangeFileExt(FPage.Title, '');
  Printer.ShowDialog := True;
  if View.PictureWidth > View.PictureHeight then
    Printer.Orientation := poLandscape
  else
    Printer.Orientation := poPortrait;
  Printer.BeginDoc;
  try
    Room := Min(Printer.PageWidth, Printer.PageHeight) * Edge;
    { A 96th of an inch, as the longer side of A4 has 11.69 of them }
    Dot := Max(Printer.PageWidth, Printer.PageHeight) / 11.69 / 96;
    Scale := Min((Printer.PageWidth - 2 * Room) / View.PictureWidth, (Printer.PageHeight - 2 *
      Room) / View.PictureHeight);
    if Scale > Dot then
      Scale := Dot;
    Wide := View.PictureWidth * Scale;
    Tall := View.PictureHeight * Scale;
    Left := Round((Printer.PageWidth - Wide) / 2);
    Top := Round((Printer.PageHeight - Tall) / 2);
    View.DrawTo(Printer.Canvas, Rect(Left, Top, Left + Round(Wide), Top + Round(Tall)));
    Printer.EndDoc;
  except
    if Printer.Printing then
      Printer.Abort;
    raise;
  end;
end;

{ TOfficeImage }

constructor TOfficeImage.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FTools := TImageCommands(AddFormat(TImageCommands));
end;

function TOfficeImage.GetView: TImageView;
begin
  Result := FTools.View;
end;

end.
