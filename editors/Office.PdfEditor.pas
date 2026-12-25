{ What the window has for a PDF file: its menus and tools, the row for searching, and the panels
  with the pages, the outline and the notes }
unit Office.PdfEditor;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Types, Vcl.Graphics, Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.Menus,
  Vcl.VectorGraphics, Office.Ui, Office.Pdf.Objects, Office.Pdf.Raster, Office.Pdf.Document,
  Office.Pdf.Notes, Office.Pdf.Edit, Office.Pdf.Text, Office.Pdf.Convert, Office.PdfView,
  Office.Editor, Office.Chrome, Office.Panels;

type
  { The bookmarks that are in the file }
  TPdfOutline = class(THeadingPanel)
  private
    FView: TPdfView;
    FPlaces: array of TPdfPlace;
    FLinks: array of string;
  protected
    function ListHeadings: Boolean; override;
    procedure GoToHeading(Place: Integer); override;
  public
    procedure ShowView(AView: TPdfView);
  end;

  { All notes of the file }
  TPdfNoteList = class(THeadingPanel)
  private
    FView: TPdfView;
    FNotes: TPdfNotes;
    { Reading them takes a while in a large file. }
    FReadOf: TPdfDocument;
    FReadAt: string;
  protected
    function Heading: string; override;
    function EmptyText: string; override;
    function ListHeadings: Boolean; override;
    procedure GoToHeading(Place: Integer); override;
  public
    procedure ShowView(AView: TPdfView);
  end;

  TPdfFindBar = class(TFindBar)
  protected
    function Search(const Text: string; Backward: Boolean): Boolean; override;
    function SelectedText: string; override;
    function ReplaceEvery(const Text, Replacement: string): Integer; override;
    procedure ReplaceFound(const Text, Replacement: string); override;
  public
    procedure Close; override;
  end;

  { A place to sign with the mouse }
  TSignPad = class(TOfficeSurface)
  private
    FStrokes: array of TPdfPoints;
    FIsDown: Boolean;
  protected
    procedure Arrange; override;
    procedure DrawBack(ACanvas: TVectorCanvas); override;
    procedure MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure MouseMove(Shift: TShiftState; X, Y: Integer); override;
    procedure MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
  public
    { Moves the lines into a box from 0 to 1. Aspect is how wide it is for its height. False when
      nothing was drawn. }
    function Take(out Strokes: TArray<TPdfPoints>; out Aspect: Double): Boolean;
  end;

  TSignForm = class(TForm)
  private
    FPad: TSignPad;
    procedure ButtonClick(Sender: TObject);
    procedure FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
  public
    constructor CreatePad;
    property Pad: TSignPad read FPad;
  end;


  { A PDF file }
  TPdfPage = class(TDocumentPage)
  private
    FView: TPdfView;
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
    class function NeedsPassword(E: Exception): Boolean; override;
    function LossesIn(const AFileName: string): string; override;
    function LossQuestion(const AFileName, Losses: string): string; override;
    procedure AgreeToLosses(const AFileName: string); override;
    procedure EndEdit; override;
    function IsTyping: Boolean; override;
    procedure FocusEditor; override;
    function CanUndo: Boolean; override;
    function CanRedo: Boolean; override;
    procedure Undo; override;
    procedure Redo; override;
    function Percent: Integer; override;
    procedure ZoomBy(Factor: Double); override;
    property View: TPdfView read FView;
  end;

  { The menus "주석", "본문", "쪽", "양식" and "PDF 도구". They work on the document in front. }
  TPdfCommands = class(TOfficeCommands)
  private
    FBodyMenu, FConvertMenu, FFieldMenu, FFontMenu, FFormMenu, FNoteMenu, FPageMenu, FShapeMenu,
      FSignMenu, FSizeMenu, FStrokeMenu, FTextSizeMenu, FToolMenu: TMenuItem;
    FFindBar: TPdfFindBar;
    FItems: TStringList;
    FNoteList: TPdfNoteList;
    FOutline: TPdfOutline;
    FPage: TDocumentPage;
    FPalette: TColorPalette;
    FPopup, FFieldPopup, FThumbPopup: TPopupMenu;
    FRibbon: TRibbon;
    FShowsNotes, FShowsOutline, FShowsThumbs: Boolean;
    FThumbs: TPdfThumbs;
    { For the marks that cover text, and for all other lines }
    FMarkColor, FLineColor: TRgba;
    { The list that was clicked }
    FField: TPdfField;
    { What was signed last }
    FHasSign: Boolean;
    FSignLines: TArray<TPdfPoints>;
    FSignAspect: Double;
    FSignPicture: TBytes;
    FOnShow: TNotifyEvent;
    function Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
      Tag: Integer = 0; ShortCut: TShortCut = 0): TMenuItem;
    procedure BelowTool(Item: TMenuItem; out X, Y: Integer);
    procedure FocusView;
    function GetDocument: TPdfDocument;
    function GetItem(const Name: string): TMenuItem;
    function GetView: TPdfView;
    { The pages that commands work on: the chosen ones, or the one in front }
    function Chosen: TIntegers;
    procedure GiveColor;
    { Takes a tool, or puts it away when it is taken already }
    procedure ToolOf(Tool: TPdfTool);
    procedure MergeFiles;
    procedure SplitFile;
    procedure PanelShown;
    procedure SetLook(const Look: TPdfTextLook);
    procedure ShowPanels;
    procedure ShowStatus(const Text: string);
    procedure ShowTools;
    { Asks for the password as often as it is needed. Nil when the user gives up. }
    function OpenOther(const FileName: string): TPdfDocument;
    { Puts a picture on a page of its own }
    procedure AddPicturePage(const FileName: string; At: Integer);
    function AskFile(const Filter: string; out FileName: string): Boolean;
    function AskSave(const Filter, Extension, Name: string; out FileName: string): Boolean;
    procedure WriteFile(const FileName: string; const Data: TBytes);
    procedure ClipClick(Sender: TObject);
    procedure ColorClick(Sender: TObject);
    procedure ColorPick(Sender: TObject; Index: Integer);
    procedure ConvertClick(Sender: TObject);
    procedure FieldClick(Sender: TObject);
    procedure FieldDeleteClick(Sender: TObject);
    procedure FieldPick(Sender: TObject);
    procedure FindClick(Sender: TObject);
    procedure FormClick(Sender: TObject);
    procedure FontClick(Sender: TObject);
    procedure MarkClick(Sender: TObject);
    procedure NoteClick(Sender: TObject);
    procedure PageClick(Sender: TObject);
    procedure PanelClick(Sender: TObject);
    procedure PictureClick(Sender: TObject);
    procedure RedactClick(Sender: TObject);
    procedure SignClick(Sender: TObject);
    procedure SizeClick(Sender: TObject);
    procedure StampClick(Sender: TObject);
    procedure StrokeClick(Sender: TObject);
    procedure ThumbsChanged(Sender: TObject);
    procedure ToolClick(Sender: TObject);
    procedure ToolsClick(Sender: TObject);
    procedure ViewField(Sender: TObject; const Field: TPdfField; Widget, X, Y: Integer);
    procedure ViewNote(Sender: TObject; const Note: TPdfNote);
    procedure ViewRect(Sender: TObject; Page: Integer; const Rect: TPdfRect);
    procedure ViewRefuse(Sender: TObject; const Text: string);
    procedure ViewTool(Sender: TObject);
    procedure ZoomClick(Sender: TObject);
  public
    constructor CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem);
    destructor Destroy; override;
    constructor CreateIn(AEditor: TOfficeEditor); override;
    class function PageClass: TDocumentPageClass; override;
    class function NewName: string; override;
    class function NewCaption: string; override;
    class function Masks: string; override;
    class function Prints: Boolean; override;
    procedure ShowBar(Bar: TSheetBar); override;
    function Space: TRect; override;
    procedure AddTools(Ribbon: TRibbon; EditMenu, ViewMenu, ZoomIn, ZoomOut,
      ZoomReset: TMenuItem);
    { The document in front, or nil when it is of another kind }
    procedure ShowPage(APage: TDocumentPage); override;
    function CountText: string;
    procedure Print; override;
    { Whether a panel stands at the left }
    function HasPanel: Boolean;
    property Document: TPdfDocument read GetDocument;
    property FieldPopup: TPopupMenu read FFieldPopup;
    property FindBar: TPdfFindBar read FFindBar;
    property Items[const Name: string]: TMenuItem read GetItem; default;
    property NoteList: TPdfNoteList read FNoteList;
    property Outline: TPdfOutline read FOutline;
    property Palette: TColorPalette read FPalette;
    property Thumbs: TPdfThumbs read FThumbs;
    property View: TPdfView read GetView;
    { A panel was opened or closed }
    property OnShow: TNotifyEvent read FOnShow write FOnShow;
  end;

  { PDF files as a component. See TOfficeEditor. }
  TOfficePdf = class(TOfficeEditor)
  private
    FTools: TPdfCommands;
    function GetView: TPdfView;
  public
    constructor Create(AOwner: TComponent); override;
    { The menus, tools and panels }
    property Tools: TPdfCommands read FTools;
    { The document in front, or nil }
    property View: TPdfView read GetView;
  end;

{ The parts of a file for "2" (two pages each) or "1-3; 4-" (what each of them has) }
function PartsOfText(const Text: string; Count: Integer): TArray<TIntegers>;

var
  { The dialog while it is open }
  SignForm: TSignForm;

implementation

uses
  Math, System.UITypes, Vcl.Backend, Vcl.Printers, Office.ZipArchive, Office.Pdf.Content,
  Office.Pdf.Paint, Office.Xmind.Types, Office.PdfPrint, Office.Prompt;

const
  { As the original has them: those for marking, and then the others }
  PaletteRgbs: array[0..18] of LongWord = ($FFDE59, $7CB342, $00ACC1, $2B66FF, $7E57C2, $D81B60,
    $FB8C00, $DB382E, $E53935, $FDD835, $000000, $808080, $FFFFFF, $22A75A, $C00000, $002060,
    $7030A0, $92D050, $FFC000);
  FontNames: array[0..11] of string = ('Helvetica', 'Times New Roman', 'Courier New', 'Arial',
    'Apple SD Gothic Neo', 'AppleMyungjo', '맑은 고딕', '나눔고딕', '나눔명조', '함초롬바탕', '함초롬돋움', '바탕');
  TextSizes: array[0..11] of Integer = (8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 32, 48);
  Strokes: array[0..5] of Double = (0.5, 1, 2, 3, 5, 8);
  PaperNames: array[0..6] of string = ('A4', 'A3', 'A5', 'B4 (JIS)', 'B5 (JIS)', 'Letter', 'Legal');
  { In tenths of a millimeter }
  Papers: array[0..6, 0..1] of Integer = ((2100, 2970), (2970, 4200), (1480, 2100), (2570, 3640),
    (1820, 2570), (2159, 2794), (2159, 3556));
  PdfFilter = 'PDF 문서|*.pdf';
  PictureFilter = '그림|*.png;*.jpg;*.jpeg';
  StampPlaces = '왼쪽 위|가운데 위|오른쪽 위|왼쪽 아래|가운데 아래|오른쪽 아래';

function ColorOfRgb(Rgb: LongWord): TRgba;
begin
  Result := RgbaBytes(Rgb shr 16 and $FF, Rgb shr 8 and $FF, Rgb and $FF, 255);
end;

function PartsOfText(const Text: string; Count: Integer): TArray<TIntegers>;
var
  Step, I, K: Integer;
  Pieces: TStringArray;
begin
  Result := nil;
  if TryStrToInt(Trim(Text), Step) then
  begin
    if Step < 1 then
      raise Exception.Create('한 파일에 넣을 쪽 수를 1 이상으로 적어 주세요.');
    SetLength(Result, (Count + Step - 1) div Step);
    for I := 0 to High(Result) do
    begin
      SetLength(Result[I], Min(Step, Count - I * Step));
      for K := 0 to High(Result[I]) do
        Result[I][K] := I * Step + K;
    end;
    Exit;
  end;
  Pieces := Text.Split([';']);
  for I := 0 to High(Pieces) do
    if Trim(Pieces[I]) <> '' then
    begin
      SetLength(Result, Length(Result) + 1);
      Result[High(Result)] := PagesOfText(Pieces[I], Count);
    end;
end;

function ReadBytes(const FileName: string): TBytes;
var
  Stream: TBytesStream;
begin
  Stream := TBytesStream.Create;
  try
    Stream.LoadFromFile(FileName);
    Result := Copy(Stream.Bytes, 0, Stream.Size);
  finally
    Stream.Free;
  end;
end;

{ TPdfOutline }

procedure TPdfOutline.ShowView(AView: TPdfView);
begin
  FView := AView;
  if Visible then
    Renew;
end;

function TPdfOutline.ListHeadings: Boolean;
var
  Root: TPdfOutlineItem;

  procedure List(Item: TPdfOutlineItem; Level: Integer);
  var
    I: Integer;
  begin
    for I := 0 to Item.Count - 1 do
    begin
      SetLength(FPlaces, Length(FPlaces) + 1);
      FPlaces[High(FPlaces)] := Item[I].Place;
      SetLength(FLinks, Length(FPlaces));
      FLinks[High(FLinks)] := Item[I].Uri;
      AddLine(Item[I].Title, Level, High(FPlaces));
      List(Item[I], Min(Level + 1, 8));
    end;
  end;

begin
  Result := FView <> nil;
  if not Result then Exit;
  FPlaces := nil;
  FLinks := nil;
  Root := FView.Document.ReadOutline;
  try
    List(Root, 1);
  finally
    Root.Free;
  end;
end;

procedure TPdfOutline.GoToHeading(Place: Integer);
begin
  if Place > High(FPlaces) then Exit;
  if FPlaces[Place].Page >= 0 then
    FView.GoTo_(FPlaces[Place])
  else if (FLinks[Place] <> '') and Assigned(FView.OnLink) then
    FView.OnLink(FView, FLinks[Place]);
  if FView.CanFocus then
    FView.SetFocus;
end;

{ TPdfNoteList }

procedure TPdfNoteList.ShowView(AView: TPdfView);
begin
  FView := AView;
  if AView = nil then
    FReadOf := nil;
  if Visible then
    Renew;
end;

function TPdfNoteList.Heading: string;
begin
  Result := '메모와 주석';
end;

function TPdfNoteList.EmptyText: string;
begin
  Result := '주석이 없습니다';
end;

function TPdfNoteList.ListHeadings: Boolean;
const
  Kinds: array[0..12] of string = ('Text', '메모', 'Highlight', '형광펜', 'Underline', '밑줄',
    'StrikeOut', '취소선', 'Squiggly', '물결 밑줄', 'FreeText', '글상자', '');
var
  Page, I, K: Integer;
  Notes: TPdfNotes;
  At, Name: string;
begin
  Result := FView <> nil;
  if not Result then Exit;
  At := '';
  for Page := 0 to FView.PageCount - 1 do
    At := At + IntToStr(FView.Document.PageStamp(Page)) + ' ';
  if (FReadOf <> FView.Document) or (FReadAt <> At) then
  begin
    FReadOf := FView.Document;
    FReadAt := At;
    FNotes := nil;
    for Page := 0 to FView.PageCount - 1 do
    begin
      Notes := ReadNotes(FView.Document, Page);
      for I := 0 to High(Notes) do
      begin
        SetLength(FNotes, Length(FNotes) + 1);
        FNotes[High(FNotes)] := Notes[I];
        FNotes[High(FNotes)].Page := Page;
      end;
    end;
  end;
  for I := 0 to High(FNotes) do
  begin
    Name := '도형';
    if FNotes[I].Kind = 'Ink' then
      Name := '펜'
    else if FNotes[I].Kind = 'Stamp' then
      Name := '도장';
    for K := 0 to 5 do
      if Kinds[2 * K] = FNotes[I].Kind then
        Name := Kinds[2 * K + 1];
    if Trim(FNotes[I].Text) <> '' then
      Name := StringReplace(Trim(FNotes[I].Text), #10, ' ', [rfReplaceAll]);
    AddLine(Format('%d쪽  %s', [FNotes[I].Page + 1, Name]), 1 + Ord(FNotes[I].ReplyTo > 0), I);
  end;
end;

procedure TPdfNoteList.GoToHeading(Place: Integer);
begin
  if Place > High(FNotes) then Exit;
  FView.ShowNote(FNotes[Place].Page, FNotes[Place].Num);
  if FView.CanFocus then
    FView.SetFocus;
end;

{ TPdfFindBar }

function TPdfFindBar.SelectedText: string;
begin
  Result := TPdfView(View).SelectedText;
end;

function TPdfFindBar.Search(const Text: string; Backward: Boolean): Boolean;
begin
  Result := TPdfView(View).FindNext(Text, Backward, MatchCase, False);
end;

function TPdfFindBar.ReplaceEvery(const Text, Replacement: string): Integer;
begin
  Result := TPdfView(View).ReplaceAll(Text, Replacement, MatchCase, False);
end;

procedure TPdfFindBar.ReplaceFound(const Text, Replacement: string);
var
  Selected: string;
begin
  Selected := TPdfView(View).SelectedText;
  if (Selected = '') or (Selected <> Text) and
    (MatchCase or not UnicodeSameText(UTF8Decode(Selected), UTF8Decode(Text))) then Exit;
  TPdfView(View).ReplaceSelected(Replacement);
end;

procedure TPdfFindBar.Close;
begin
  if View <> nil then
    TPdfView(View).ShowFinds('', False, False);
  inherited Close;
end;

{ TSignPad }

procedure TSignPad.Arrange;
var
  Part: TUiPart;
  Form: TSignForm;
begin
  Form := TSignForm(Owner);
  AddText(20, 18, Width - 40, '서명 그리기', 17, UiText, True);
  if FStrokes = nil then
    AddText(36, Height / 2 - 12, Width - 60, '여기에 마우스로 서명하세요', 13, UiMuted);
  Part := AddPart(upFilled, Width - 20 - 72, Height - 52, 72, 32, '확인');
  Part.Tag := mrOk;
  Part.OnClick := Form.ButtonClick;
  Part := AddPart(upOutline, Width - 20 - 72 - 80, Height - 52, 72, 32, '취소');
  Part.Tag := mrCancel;
  Part.OnClick := Form.ButtonClick;
  Part := AddPart(upOutline, 20, Height - 52, 96, 32, '다시 그리기');
  Part.Tag := mrRetry;
  Part.OnClick := Form.ButtonClick;
end;

procedure TSignPad.DrawBack(ACanvas: TVectorCanvas);
var
  I, K: Integer;
  Line: string;
begin
  inherited DrawBack(ACanvas);
  DrawBox(ACanvas, 20, 56, Width - 40, Height - 124, 8, UiSubtle, UiBorderStrong);
  DrawLines(ACanvas, Format('M44 %dH%d', [Height - 108, Width - 44]), UiBorderStrong, 1);
  for I := 0 to High(FStrokes) do
  begin
    Line := '';
    for K := 0 to High(FStrokes[I]) do
      Line := Line + Format('%s%d %d', [Copy('ML', 1 + Ord(K > 0), 1), Round(FStrokes[I][K].X),
        Round(FStrokes[I][K].Y)]);
    if Length(FStrokes[I]) = 1 then
      Line := Line + 'h1';
    DrawLines(ACanvas, Line, UiText, 2.4);
  end;
end;

procedure TSignPad.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
begin
  if (Button = mbLeft) and PtInRect(Rect(20, 56, Width - 20, Height - 68), Point(X, Y)) then
  begin
    FIsDown := True;
    SetLength(FStrokes, Length(FStrokes) + 1);
    SetLength(FStrokes[High(FStrokes)], 1);
    FStrokes[High(FStrokes)][0].X := X;
    FStrokes[High(FStrokes)][0].Y := Y;
    Renew;
    Exit;
  end;
  inherited MouseDown(Button, Shift, X, Y);
end;

procedure TSignPad.MouseMove(Shift: TShiftState; X, Y: Integer);
var
  Last: Integer;
begin
  if not FIsDown then
  begin
    inherited MouseMove(Shift, X, Y);
    Exit;
  end;
  Last := High(FStrokes);
  SetLength(FStrokes[Last], Length(FStrokes[Last]) + 1);
  FStrokes[Last][High(FStrokes[Last])].X := EnsureRange(X, 22, Width - 22);
  FStrokes[Last][High(FStrokes[Last])].Y := EnsureRange(Y, 58, Height - 70);
  Invalidate;
end;

procedure TSignPad.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
begin
  if FIsDown then
    FIsDown := False
  else
    inherited MouseUp(Button, Shift, X, Y);
end;

function TSignPad.Take(out Strokes: TArray<TPdfPoints>; out Aspect: Double): Boolean;
var
  I, K: Integer;
  X1, Y1, X2, Y2: Double;
begin
  Strokes := nil;
  Aspect := 1;
  X1 := MaxDouble;
  Y1 := MaxDouble;
  X2 := -MaxDouble;
  Y2 := -MaxDouble;
  for I := 0 to High(FStrokes) do
    for K := 0 to High(FStrokes[I]) do
    begin
      X1 := Min(X1, FStrokes[I][K].X);
      Y1 := Min(Y1, FStrokes[I][K].Y);
      X2 := Max(X2, FStrokes[I][K].X);
      Y2 := Max(Y2, FStrokes[I][K].Y);
    end;
  { A click that was not meant is no signature. }
  Result := (FStrokes <> nil) and (Max(X2 - X1, Y2 - Y1) > 8);
  if not Result then Exit;
  X2 := Max(X2, X1 + 4);
  Y2 := Max(Y2, Y1 + 4);
  Aspect := (X2 - X1) / (Y2 - Y1);
  SetLength(Strokes, Length(FStrokes));
  for I := 0 to High(FStrokes) do
  begin
    SetLength(Strokes[I], Length(FStrokes[I]));
    for K := 0 to High(FStrokes[I]) do
    begin
      Strokes[I][K].X := (FStrokes[I][K].X - X1) / (X2 - X1);
      { Up is larger in the file. }
      Strokes[I][K].Y := (Y2 - FStrokes[I][K].Y) / (Y2 - Y1);
    end;
  end;
end;

{ TSignForm }

constructor TSignForm.CreatePad;
begin
  CreateNew(Application);
  Caption := '서명';
  BorderStyle := bsDialog;
  Position := poMainFormCenter;
  ClientWidth := 520;
  ClientHeight := 320;
  KeyPreview := True;
  OnKeyDown := FormKeyDown;
  FPad := TSignPad.Create(Self);
  FPad.Parent := Self;
  FPad.Align := alClient;
  FPad.Renew;
end;

procedure TSignForm.ButtonClick(Sender: TObject);
begin
  if TUiPart(Sender).Tag = mrRetry then
  begin
    FPad.FStrokes := nil;
    FPad.Renew;
  end
  else
    ModalResult := TUiPart(Sender).Tag;
end;

procedure TSignForm.FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = vkReturn then
    ModalResult := mrOk
  else if Key = vkEscape then
    ModalResult := mrCancel
  else
    Exit;
  Key := 0;
end;

{ TPdfPage }

procedure TPdfPage.MakeView;
begin
  FView := TPdfView.Create(Self);
  FView.Parent := Self;
  FView.Align := alClient;
  FView.OnChange := StateChanged;
  FView.OnZoom := ViewZoom;
  FView.OnLink := ViewLink;
end;

procedure TPdfPage.Silence;
begin
  FView.OnChange := nil;
  FView.OnZoom := nil;
  FView.OnTool := nil;
end;

function TPdfPage.GetControl: TWinControl;
begin
  Result := FView;
end;

function TPdfPage.GetModified: Boolean;
begin
  { Signing and the like are changes, and also what is being typed. }
  Result := FView.Document.Modified or FView.IsEditing and FView.EditMemo.Modified;
end;

procedure TPdfPage.DoLoad(const AFileName, Password: string);
begin
  FView.LoadFromFile(AFileName, Password);
end;

procedure TPdfPage.DoSave(const AFileName: string);
begin
  FView.SaveToFile(AFileName);
end;

class function TPdfPage.Kind: string;
begin
  Result := 'pdf';
end;

class function TPdfPage.Reads(const AFileName: string): Boolean;
begin
  Result := SameText(ExtractFileExt(AFileName), '.pdf');
end;

class function TPdfPage.ProblemOf(E: Exception): string;
begin
  Result := PdfProblem(E);
end;

procedure TPdfPage.SetUpDialog(Dialog: TSaveDialog; const Name: string);
begin
  Dialog.Filter := 'PDF 문서|*.pdf';
  Dialog.DefaultExt := 'pdf';
end;

procedure TPdfPage.EndEdit;
begin
  FView.CommitEdit;
end;

function TPdfPage.IsTyping: Boolean;
begin
  Result := FView.IsEditing;
end;

procedure TPdfPage.FocusEditor;
begin
  if FView.CanFocus and not FView.IsEditing then
    FView.SetFocus;
end;

function TPdfPage.CanUndo: Boolean;
begin
  Result := FView.Document.CanUndo;
end;

function TPdfPage.CanRedo: Boolean;
begin
  Result := FView.Document.CanRedo;
end;

procedure TPdfPage.Undo;
begin
  FView.Undo;
end;

procedure TPdfPage.Redo;
begin
  FView.Redo;
end;

function TPdfPage.Percent: Integer;
begin
  Result := Round(FView.Scale * 100);
end;

procedure TPdfPage.ZoomBy(Factor: Double);
begin
  if Factor = 0 then
    FView.Scale := 1
  else
    FView.Zoom(Factor);
end;

class function TPdfPage.NeedsPassword(E: Exception): Boolean;
begin
  Result := E is EPdfPassword;
end;

function TPdfPage.LossesIn(const AFileName: string): string;
begin
  Result := '';
  { The user is told each time that what is marked is still there. }
  if FView.RedactionCount > 0 then
    Result := '- 아직 적용하지 않은 마스킹(표시한 곳의 내용이 그대로 남습니다)';
  if FView.Document.IsSigned and FView.Document.Modified and (Pos('signature', Agreed) = 0) then
    Result := Result + Copy(#10, 1, Ord(Result <> '')) +
      '- 인증서 서명의 효력(고친 뒤에는 서명이 맞지 않습니다)';
end;

function TPdfPage.LossQuestion(const AFileName, Losses: string): string;
begin
  Result := Format('"%s" 파일로 저장하기 전에 확인하세요.'#10#10'%s'#10#10'그래도 저장할까요?',
    [ExtractFileName(AFileName), Losses]);
end;

procedure TPdfPage.AgreeToLosses(const AFileName: string);
begin
  Agreed := Agreed + ' signature';
end;

{ TPdfCommands }

constructor TPdfCommands.CreateIn(AEditor: TOfficeEditor);
begin
  CreateFor(AEditor, AEditor.MenuBar, AEditor.ViewMenu);
  AddTools(AEditor.Ribbon, AEditor.EditMenu, AEditor.ViewMenu, AEditor.ZoomInItem,
    AEditor.ZoomOutItem, AEditor.ZoomResetItem);
  OnShow := AEditor.PartChanged;
  FThumbs.Parent := AEditor.Stage;
  FOutline.Parent := AEditor.Stage;
  FNoteList.Parent := AEditor.Stage;
  FFindBar.Parent := AEditor.Stage;
  { These lie over the document. }
  FPalette.Parent := AEditor;
  Host := AEditor;
end;

class function TPdfCommands.PageClass: TDocumentPageClass;
begin
  Result := TPdfPage;
end;

class function TPdfCommands.NewName: string;
begin
  Result := 'PDF';
end;

class function TPdfCommands.NewCaption: string;
begin
  Result := '새 PDF';
end;

class function TPdfCommands.Masks: string;
begin
  Result := '*.pdf';
end;

class function TPdfCommands.Prints: Boolean;
begin
  Result := True;
end;

procedure TPdfCommands.ShowBar(Bar: TSheetBar);
begin
  Bar.SetText(CountText);
end;

{ The pages reach to the edges, but not a panel at the left. }
function TPdfCommands.Space: TRect;
begin
  Result := Rect(0, 0, 0, 0);
  if HasPanel then
    Result := Rect(12, 10, 0, 0);
end;

constructor TPdfCommands.CreateFor(AOwner: TComponent; Menu: TMainMenu; Before: TMenuItem);
var
  I: Integer;

  function NewMenu(const Caption: string): TMenuItem;
  begin
    Result := TMenuItem.Create(Self);
    Result.Caption := Caption;
    Result.Visible := False;
    Menu.Items.Insert(Menu.Items.IndexOf(Before), Result);
  end;

  procedure Line(Parent: TMenuItem);
  begin
    Parent.Add(NewItem('-', scNone, nil, Self));
  end;

  procedure Repeated(Popup: TPopupMenu; const First: string);
  begin
    Add(Popup.Items, 'Popup' + First, Items[First].Caption, Items[First].OnClick,
      Items[First].Tag);
  end;

begin
  inherited Create(AOwner);
  FItems := TStringList.Create;
  FMarkColor := ColorOfRgb($FFDE59);
  FLineColor := ColorOfRgb($E53935);
  FShowsThumbs := True;
  FNoteMenu := NewMenu('주석');
  FBodyMenu := NewMenu('본문');
  FPageMenu := NewMenu('쪽');
  FFormMenu := NewMenu('양식');
  FToolMenu := NewMenu('PDF 도구');

  Add(FNoteMenu, 'Select', '선택', ToolClick, Ord(ptSelect));
  Line(FNoteMenu);
  Add(FNoteMenu, 'Highlight', '형광펜', MarkClick, Ord(pmHighlight));
  Add(FNoteMenu, 'Underline', '밑줄', MarkClick, Ord(pmUnderline));
  Add(FNoteMenu, 'Squiggly', '물결 밑줄', MarkClick, Ord(pmSquiggly));
  Add(FNoteMenu, 'Strike', '취소선', MarkClick, Ord(pmStrike));
  Line(FNoteMenu);
  Add(FNoteMenu, 'Note', '메모', ToolClick, Ord(ptNote));
  Add(FNoteMenu, 'TextBox', '글상자', ToolClick, Ord(ptTextBox));
  Add(FNoteMenu, 'Ink', '펜', ToolClick, Ord(ptInk));
  FShapeMenu := Add(FNoteMenu, 'Shapes', '도형', nil);
  Add(FShapeMenu, 'Box', '사각형', ToolClick, Ord(ptBox));
  Add(FShapeMenu, 'Ellipse', '타원', ToolClick, Ord(ptEllipse));
  Add(FShapeMenu, 'Line', '직선', ToolClick, Ord(ptLine));
  Add(FShapeMenu, 'Arrow', '화살표', ToolClick, Ord(ptArrow));
  Add(FNoteMenu, 'Eraser', '펜 지우개', ToolClick, Ord(ptErase));
  Line(FNoteMenu);
  Add(FNoteMenu, 'Color', '색상...', ColorClick);
  FStrokeMenu := Add(FNoteMenu, 'Stroke', '선 굵기', nil);
  for I := 0 to High(Strokes) do
    Add(FStrokeMenu, 'Stroke' + IntToStr(I), Format('%g pt', [Strokes[I]]), StrokeClick,
      I).RadioItem := True;
  Add(FNoteMenu, 'NoteEdit', '메모 내용...', NoteClick, 0);
  Add(FNoteMenu, 'NoteReply', '답글...', NoteClick, 1);
  Add(FNoteMenu, 'NoteDelete', '선택한 것 지우기', NoteClick, 2);
  Line(FNoteMenu);
  FSignMenu := Add(FNoteMenu, 'Sign', '서명 추가', nil);
  Add(FSignMenu, 'SignDraw', '서명 그리기...', SignClick, 0);
  Add(FSignMenu, 'SignPicture', '서명 그림 고르기...', SignClick, 1);
  Add(FSignMenu, 'SignAgain', '지난 서명 다시 넣기', SignClick, 2);
  Add(FNoteMenu, 'Flatten', '주석을 본문에 합치기', NoteClick, 3);
  Line(FNoteMenu);
  Add(FNoteMenu, 'Redact', '영역 마스킹', RedactClick, 0);
  Add(FNoteMenu, 'RedactClear', '표시 지우기', RedactClick, 1);
  Add(FNoteMenu, 'RedactApply', '마스킹 적용...', RedactClick, 2);

  Add(FBodyMenu, 'EditText', '텍스트 편집', ToolClick, Ord(ptEditText));
  Add(FBodyMenu, 'InsertText', '텍스트 넣기', ToolClick, Ord(ptInsertText));
  FFontMenu := Add(FBodyMenu, 'Font', '넣을 글꼴', nil);
  for I := 0 to High(FontNames) do
    if (I <= 2) or (Screen.Fonts.IndexOf(FontNames[I]) >= 0) then
      Add(FFontMenu, 'Font' + IntToStr(I), FontNames[I], FontClick, I).RadioItem := True;
  FTextSizeMenu := Add(FBodyMenu, 'TextSize', '넣을 글자 크기', nil);
  for I := 0 to High(TextSizes) do
    Add(FTextSizeMenu, 'TextSize' + IntToStr(I), IntToStr(TextSizes[I]), FontClick,
      100 + TextSizes[I]).RadioItem := True;
  Add(FBodyMenu, 'Bold', '굵게', FontClick, 50);
  Add(FBodyMenu, 'Italic', '기울임', FontClick, 51);
  Line(FBodyMenu);
  Add(FBodyMenu, 'PictureInsert', '이미지 삽입...', PictureClick, 0);
  Add(FBodyMenu, 'PictureEdit', '이미지 편집', ToolClick, Ord(ptPicture));
  Add(FBodyMenu, 'PictureReplace', '이미지 바꾸기...', PictureClick, 1);
  Add(FBodyMenu, 'PictureSave', '이미지 저장...', PictureClick, 2);
  Line(FBodyMenu);
  Add(FBodyMenu, 'Link', '링크', ToolClick, Ord(ptLink));
  Add(FBodyMenu, 'Bookmark', '책갈피 넣기...', StampClick, 4);
  Line(FBodyMenu);
  Add(FBodyMenu, 'Watermark', '워터마크...', StampClick, 0);
  Add(FBodyMenu, 'HeadFoot', '머리글과 바닥글...', StampClick, 1);
  Add(FBodyMenu, 'Bates', 'Bates 번호...', StampClick, 2);
  Add(FBodyMenu, 'StampsRemove', '워터마크와 머리글 지우기', StampClick, 3);

  Add(FPageMenu, 'TurnLeft', '왼쪽으로 회전', PageClick, 0);
  Add(FPageMenu, 'TurnRight', '오른쪽으로 회전', PageClick, 1);
  Add(FPageMenu, 'TurnOver', '180° 회전', PageClick, 2);
  Add(FPageMenu, 'TurnAll', '모두 오른쪽으로 회전', PageClick, 3);
  Line(FPageMenu);
  Add(FPageMenu, 'PageDelete', '페이지 삭제', PageClick, 4);
  Add(FPageMenu, 'PageCopy', '페이지 복제', PageClick, 5);
  Add(FPageMenu, 'PageBlank', '빈 페이지 삽입', PageClick, 6);
  Add(FPageMenu, 'PageImport', '페이지 가져오기...', PageClick, 7);
  Add(FPageMenu, 'PageReplace', '페이지 교체...', PageClick, 8);
  Add(FPageMenu, 'PageExtract', '페이지 추출...', PageClick, 9);
  Add(FPageMenu, 'PageMove', '페이지 옮기기...', PageClick, 10);
  Add(FPageMenu, 'PageReverse', '역순 정렬', PageClick, 11);
  Line(FPageMenu);
  Add(FPageMenu, 'Crop', '페이지 자르기', ToolClick, Ord(ptCrop));
  Add(FPageMenu, 'Uncrop', '자르기 되돌리기', PageClick, 12);
  FSizeMenu := Add(FPageMenu, 'PageSize', '페이지 크기', nil);
  for I := 0 to High(PaperNames) do
    Add(FSizeMenu, 'Paper' + IntToStr(I), Format('%s (%g × %g mm)', [PaperNames[I],
      Papers[I, 0] / 10, Papers[I, 1] / 10]), SizeClick, I);

  Add(FFormMenu, 'FormFill', '양식 채우기', FormClick, 0);
  Add(FFormMenu, 'FieldBefore', '이전 필드', FormClick, 1);
  Add(FFormMenu, 'FieldNext', '다음 필드', FormClick, 2);
  Add(FFormMenu, 'FormText', '텍스트 추가', ToolClick, Ord(ptTextBox));
  Add(FFormMenu, 'FormCheck', '체크 표시', ToolClick, Ord(ptCheck));
  Add(FFormMenu, 'FormCross', 'X 표시', ToolClick, Ord(ptCross));
  Line(FFormMenu);
  FFieldMenu := Add(FFormMenu, 'FieldNew', '필드 만들기', nil);
  Add(FFieldMenu, 'FieldText', '텍스트 필드', FieldClick, Ord(fkText));
  Add(FFieldMenu, 'FieldCheck', '체크 상자', FieldClick, Ord(fkCheck));
  Add(FFieldMenu, 'FieldRadio', '라디오 단추', FieldClick, Ord(fkRadio));
  Add(FFieldMenu, 'FieldCombo', '드롭다운...', FieldClick, Ord(fkCombo));
  Add(FFieldMenu, 'FieldList', '목록...', FieldClick, Ord(fkList));
  Add(FFieldMenu, 'FieldSign', '서명 필드', FieldClick, Ord(fkSignature));
  Add(FFormMenu, 'FieldDelete', '필드 삭제', FieldDeleteClick);

  FConvertMenu := Add(FToolMenu, 'Convert', 'PDF 변환', nil);
  Add(FConvertMenu, 'ToWord', '워드(.docx)로...', ConvertClick, 0);
  Add(FConvertMenu, 'ToMarkdown', '마크다운(.md)으로...', ConvertClick, 1);
  Add(FConvertMenu, 'ToEpub', '전자책(.epub)으로...', ConvertClick, 2);
  Add(FConvertMenu, 'ToText', '텍스트(.txt)로...', ConvertClick, 3);
  Add(FConvertMenu, 'ToPng', '이미지(.png)로...', ConvertClick, 4);
  Add(FConvertMenu, 'ToJpeg', '이미지(.jpg)로...', ConvertClick, 5);
  Line(FToolMenu);
  Add(FToolMenu, 'Merge', 'PDF 병합...', ToolsClick, 0);
  Add(FToolMenu, 'Split', 'PDF 분할...', ToolsClick, 1);
  Add(FToolMenu, 'Reduce', '파일 크기 줄이기...', ToolsClick, 2);
  Line(FToolMenu);
  Add(FToolMenu, 'Protect', '보호...', ToolsClick, 3);
  Add(FToolMenu, 'Properties', '문서 속성...', ToolsClick, 4);

  FPopup := TPopupMenu.Create(Self);
  Add(FPopup.Items, 'Copy', '복사', ClipClick, 0);
  Add(FPopup.Items, 'SelectAll', '모두 선택', ClipClick, 1);
  Line(FPopup.Items);
  Repeated(FPopup, 'Highlight');
  Repeated(FPopup, 'Underline');
  Repeated(FPopup, 'Strike');
  Add(FPopup.Items, 'RedactText', '선택한 글자 마스킹', RedactClick, 3);
  Line(FPopup.Items);
  Repeated(FPopup, 'NoteEdit');
  Repeated(FPopup, 'NoteReply');
  Repeated(FPopup, 'NoteDelete');
  Repeated(FPopup, 'PictureReplace');
  Repeated(FPopup, 'PictureSave');
  Repeated(FPopup, 'FieldDelete');
  FThumbPopup := TPopupMenu.Create(Self);
  Repeated(FThumbPopup, 'TurnLeft');
  Repeated(FThumbPopup, 'TurnRight');
  Line(FThumbPopup.Items);
  Repeated(FThumbPopup, 'PageDelete');
  Repeated(FThumbPopup, 'PageCopy');
  Repeated(FThumbPopup, 'PageBlank');
  Repeated(FThumbPopup, 'PageImport');
  Repeated(FThumbPopup, 'PageExtract');
  Repeated(FThumbPopup, 'PageMove');
  FFieldPopup := TPopupMenu.Create(Self);

  FFindBar := TPdfFindBar.Create(Self);
  FFindBar.Visible := False;
  FFindBar.Align := alTop;
  FOutline := TPdfOutline.Create(Self);
  FOutline.Visible := False;
  FOutline.Align := alLeft;
  FNoteList := TPdfNoteList.Create(Self);
  FNoteList.Visible := False;
  FNoteList.Align := alLeft;
  FThumbs := TPdfThumbs.Create(Self);
  FThumbs.Visible := False;
  FThumbs.Align := alLeft;
  FThumbs.Width := 168;
  FThumbs.PopupMenu := FThumbPopup;
  FThumbs.OnChange := ThumbsChanged;
  FPalette := TColorPalette.Create(Self);
  FPalette.OnPick := ColorPick;
end;

destructor TPdfCommands.Destroy;
begin
  FItems.Free;
  inherited Destroy;
end;

function TPdfCommands.Add(Menu: TMenuItem; const Name, Caption: string; Click: TNotifyEvent;
  Tag: Integer; ShortCut: TShortCut): TMenuItem;
begin
  Result := NewItem(Caption, scNone, Click, Self);
  Result.Name := 'Pd' + Name;
  Result.Tag := Tag;
  { Other kinds of documents have some of the same keys. Only one of them has them at a time. }
  FItems.AddObject(Format('%s=%d', [Name, ShortCut]), Result);
  Menu.Add(Result);
end;

function TPdfCommands.GetItem(const Name: string): TMenuItem;
begin
  Result := TMenuItem(FItems.Objects[FItems.IndexOfName(Name)]);
end;

function TPdfCommands.GetView: TPdfView;
begin
  Result := nil;
  if FPage <> nil then
    Result := TPdfPage(FPage).View;
end;

function TPdfCommands.GetDocument: TPdfDocument;
begin
  Result := nil;
  if View <> nil then
    Result := View.Document;
end;

procedure TPdfCommands.AddTools(Ribbon: TRibbon; EditMenu, ViewMenu, ZoomIn, ZoomOut,
  ZoomReset: TMenuItem);
begin
  FRibbon := Ribbon;
  EditMenu.Add(NewItem('-', scNone, nil, Self));
  Add(EditMenu, 'Find', '찾기와 바꾸기...', FindClick, 0, scCtrl + Ord('F'));
  ViewMenu.Add(NewItem('-', scNone, nil, Self));
  Add(ViewMenu, 'Thumbs', '페이지 목록', PanelClick, 0);
  Add(ViewMenu, 'Outline', '책갈피', PanelClick, 1);
  Add(ViewMenu, 'NoteList', '메모와 주석', PanelClick, 2);
  Add(ViewMenu, 'PageWidth', '너비 맞춤', ZoomClick, 0);
  Add(ViewMenu, 'PageWhole', '페이지 맞춤', ZoomClick, 1);
  Add(ViewMenu, 'GoTo', '쪽으로 가기...', ZoomClick, 2, scCtrl + Ord('G'));
  Ribbon.BeginTools('pdf');
  Ribbon.BeginPage('홈');
  Ribbon.AddLarge('Cursor', Items['Select']);
  Ribbon.AddLarge('Highlight', Items['Highlight']);
  Ribbon.AddGap;
  Ribbon.AddTool('Underline', Items['Underline']);
  Ribbon.AddTool('Squiggly', Items['Squiggly']);
  Ribbon.AddTool('Strike', Items['Strike']);
  Ribbon.AddRow;
  Ribbon.AddTool('Note', Items['Note']);
  Ribbon.AddTool('Pen', Items['Ink']);
  Ribbon.AddTool('MarkColor', Items['Color']);
  Ribbon.AddGap;
  Ribbon.AddLarge('EditText', Items['EditText']);
  Ribbon.AddLarge('TextBox', Items['InsertText']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Search', Items['Find']);
  Ribbon.AddLarge('Convert', FConvertMenu);
  Ribbon.AddLarge('Properties', Items['Properties']);
  Ribbon.AddGap;
  Ribbon.AddLarge('ZoomOut', ZoomOut);
  Ribbon.AddLarge('ZoomIn', ZoomIn);
  Ribbon.AddLarge('PageWidth', Items['PageWidth']);
  Ribbon.BeginPage('주석');
  Ribbon.AddLarge('Cursor', Items['Select']);
  Ribbon.AddLarge('Highlight', Items['Highlight']);
  Ribbon.AddGap;
  Ribbon.AddTool('Underline', Items['Underline']);
  Ribbon.AddRow;
  Ribbon.AddTool('Squiggly', Items['Squiggly']);
  Ribbon.AddTool('Strike', Items['Strike']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Note', Items['Note']);
  Ribbon.AddLarge('TextBox', Items['TextBox']);
  Ribbon.AddLarge('Pen', Items['Ink']);
  Ribbon.AddLarge('Eraser', Items['Eraser']);
  Ribbon.AddLarge('Shapes', FShapeMenu);
  Ribbon.AddGap;
  Ribbon.AddTool('MarkColor', Items['Color']);
  Ribbon.AddRow;
  Ribbon.AddChoice('LineWeight', FStrokeMenu);
  Ribbon.AddGap;
  Ribbon.AddLarge('Sign', FSignMenu);
  Ribbon.AddGap;
  Ribbon.AddLarge('Redact', Items['Redact']);
  Ribbon.AddGap;
  Ribbon.AddTool('Close', Items['RedactClear']);
  Ribbon.AddRow;
  Ribbon.AddTool('Check', Items['RedactApply']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Lock', Items['Protect']);
  Ribbon.BeginPage('편집');
  Ribbon.AddLarge('EditText', Items['EditText']);
  Ribbon.AddLarge('TextBox', Items['InsertText']);
  Ribbon.AddGap;
  Ribbon.AddList('None', FFontMenu, 142);
  Ribbon.AddList('None', FTextSizeMenu, 58);
  Ribbon.AddRow;
  Ribbon.AddTool('Bold', Items['Bold']);
  Ribbon.AddTool('Italic', Items['Italic']);
  Ribbon.AddTool('TextColor', Items['Color']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Picture', Items['PictureInsert']);
  Ribbon.AddLarge('Crop', Items['PictureEdit']);
  Ribbon.AddGap;
  Ribbon.AddTool('Replace', Items['PictureReplace']);
  Ribbon.AddRow;
  Ribbon.AddTool('Save', Items['PictureSave']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Link', Items['Link']);
  Ribbon.AddLarge('Label', Items['Bookmark']);
  Ribbon.AddLarge('Watermark', Items['Watermark']);
  Ribbon.AddLarge('Header', Items['HeadFoot']);
  Ribbon.AddLarge('PageNumber', Items['Bates']);
  Ribbon.BeginPage('쪽');
  Ribbon.AddLarge('TurnLeft', Items['TurnLeft']);
  Ribbon.AddLarge('Turn', Items['TurnRight']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Trash', Items['PageDelete']);
  Ribbon.AddLarge('Copy', Items['PageCopy']);
  Ribbon.AddLarge('AddPage', Items['PageBlank']);
  Ribbon.AddLarge('Folder', Items['PageImport']);
  Ribbon.AddLarge('Replace', Items['PageReplace']);
  Ribbon.AddLarge('Convert', Items['PageExtract']);
  Ribbon.AddLarge('SortDown', Items['PageReverse']);
  Ribbon.AddGap;
  Ribbon.AddLarge('Crop', Items['Crop']);
  Ribbon.AddLarge('PageSize', FSizeMenu);
  Ribbon.AddGap;
  Ribbon.AddLarge('Merge', Items['Merge']);
  Ribbon.AddLarge('SplitCells', Items['Split']);
  Ribbon.AddLarge('Smaller', Items['Reduce']);
  Ribbon.BeginPage('양식');
  Ribbon.AddLarge('Tasks', Items['FormFill']);
  Ribbon.AddLarge('Earlier', Items['FieldBefore']);
  Ribbon.AddLarge('Later', Items['FieldNext']);
  Ribbon.AddGap;
  Ribbon.AddLarge('TextBox', Items['FormText']);
  Ribbon.AddLarge('Check', Items['FormCheck']);
  Ribbon.AddLarge('Close', Items['FormCross']);
  Ribbon.AddGap;
  Ribbon.AddLarge('CellFormat', FFieldMenu);
  Ribbon.AddLarge('Trash', Items['FieldDelete']);
  Ribbon.BeginPage('보기');
  Ribbon.AddLarge('Slides', Items['Thumbs']);
  Ribbon.AddLarge('Outline', Items['Outline']);
  Ribbon.AddLarge('Note', Items['NoteList']);
  Ribbon.AddGap;
  Ribbon.AddLarge('ZoomOut', ZoomOut);
  Ribbon.AddLarge('ZoomIn', ZoomIn);
  Ribbon.AddLarge('Fit', ZoomReset);
  Ribbon.AddLarge('PageWidth', Items['PageWidth']);
  Ribbon.AddLarge('PageSize', Items['PageWhole']);
end;

procedure TPdfCommands.FocusView;
begin
  if (View <> nil) and View.CanFocus then
    View.SetFocus;
end;

procedure TPdfCommands.ShowStatus(const Text: string);
begin
  FRibbon.Status := Text;
end;

procedure TPdfCommands.ShowPage(APage: TDocumentPage);
var
  I: Integer;
  Item: TMenuItem;
begin
  if (APage <> nil) and not (APage is TPdfPage) then
    APage := nil;
  FPage := APage;
  FNoteMenu.Visible := APage <> nil;
  FBodyMenu.Visible := APage <> nil;
  FPageMenu.Visible := APage <> nil;
  FFormMenu.Visible := APage <> nil;
  FToolMenu.Visible := APage <> nil;
  Items['Find'].Visible := APage <> nil;
  Items['Thumbs'].Visible := APage <> nil;
  Items['Outline'].Visible := APage <> nil;
  Items['NoteList'].Visible := APage <> nil;
  Items['PageWidth'].Visible := APage <> nil;
  Items['PageWhole'].Visible := APage <> nil;
  Items['GoTo'].Visible := APage <> nil;
  FPalette.Close;
  if FFindBar.Visible and (FFindBar.View <> View) then
    if View = nil then
    begin
      { Its document may be gone already. }
      FFindBar.View := nil;
      FFindBar.Close;
    end
    else
      FFindBar.View := View;
  ShowPanels;
  for I := 0 to FItems.Count - 1 do
  begin
    Item := TMenuItem(FItems.Objects[I]);
    if APage <> nil then
      Item.ShortCut := StrToInt(FItems.ValueFromIndex[I])
    else
      Item.ShortCut := scNone;
    Item.Enabled := APage <> nil;
  end;
  if View = nil then Exit;
  View.PopupMenu := FPopup;
  View.OnField := ViewField;
  View.OnNote := ViewNote;
  View.OnRect := ViewRect;
  View.OnRefuse := ViewRefuse;
  View.OnTool := ViewTool;
  ShowTools;
end;

procedure TPdfCommands.ShowPanels;
begin
  FThumbs.Visible := FShowsThumbs and (View <> nil);
  FOutline.Visible := FShowsOutline and (View <> nil);
  FNoteList.Visible := FShowsNotes and (View <> nil);
  if FThumbs.View <> View then
    FThumbs.ShowView(View)
  else if View <> nil then
    FThumbs.Renew;
  FOutline.ShowView(View);
  FNoteList.ShowView(View);
  Items['Thumbs'].Checked := FShowsThumbs;
  Items['Outline'].Checked := FShowsOutline;
  Items['NoteList'].Checked := FShowsNotes;
end;

function TPdfCommands.HasPanel: Boolean;
begin
  Result := (View <> nil) and (FShowsOutline or FShowsNotes);
end;

{ What can be done with what is selected, and which tool is taken }
procedure TPdfCommands.ShowTools;
const
  Tools: array[0..19] of string = ('Select', 'Note', 'TextBox', 'Ink', 'Box', 'Ellipse', 'Line',
    'Arrow', 'Eraser', 'EditText', 'InsertText', 'PictureEdit', 'Link', 'Crop', 'FormText',
    'FormCheck', 'FormCross', 'Highlight', 'Underline', 'Strike');
var
  I, Page, Num: Integer;
  Note: TPdfNote;
  Picture: TPdfPlaced;
  HasNote, HasPicture, HasFields: Boolean;
  Look: TPdfTextLook;

  procedure Enable(const Name: string; Value: Boolean);
  begin
    Items[Name].Enabled := Value;
    if FItems.IndexOfName('Popup' + Name) >= 0 then
      Items['Popup' + Name].Visible := Value;
  end;

begin
  for I := 0 to High(Tools) - 3 do
    Items[Tools[I]].Checked := Ord(View.Tool) = Items[Tools[I]].Tag;
  Items['Highlight'].Checked := View.Tool = ptHighlight;
  Items['Underline'].Checked := View.Tool = ptUnderline;
  Items['Squiggly'].Checked := View.Tool = ptSquiggly;
  Items['Strike'].Checked := View.Tool = ptStrike;
  Items['Redact'].Checked := View.Tool = ptRedact;
  Items['FormFill'].Checked := View.ShowsFields;
  HasNote := View.SelectedNote(Note);
  HasPicture := View.SelectedPicture(Picture);
  Enable('NoteEdit', HasNote);
  Enable('NoteReply', HasNote and (Note.ReplyTo = 0));
  Enable('NoteDelete', HasNote or HasPicture);
  Enable('PictureReplace', HasPicture);
  Enable('PictureSave', HasPicture and not Picture.IsInline);
  Items['Copy'].Enabled := View.HasSelection;
  Items['RedactText'].Enabled := View.HasSelection;
  Items['RedactClear'].Enabled := View.RedactionCount > 0;
  Items['RedactApply'].Enabled := View.RedactionCount > 0;
  Items['SignAgain'].Enabled := FHasSign;
  Items['PageDelete'].Enabled := View.PageCount > 1;
  Items['PageReverse'].Enabled := View.PageCount > 1;
  Items['Split'].Enabled := View.PageCount > 1;
  HasFields := View.Fields <> nil;
  Items['FormFill'].Enabled := HasFields;
  Items['FieldBefore'].Enabled := HasFields;
  Items['FieldNext'].Enabled := HasFields;
  Enable('FieldDelete', HasFields and View.FieldUnder(Page, Num));
  for I := 0 to High(Strokes) do
    Items['Stroke' + IntToStr(I)].Checked := Abs(View.StrokeWidth - Strokes[I]) < 0.01;
  Look := View.TextLook;
  if HasNote and (Note.Kind = 'FreeText') then
    Look := LookOfTextBox(Document.Pdf.Load(Note.Num));
  FFontMenu.Hint := Look.Family;
  for I := 0 to FFontMenu.Count - 1 do
    FFontMenu[I].Checked := SameText(FFontMenu[I].Caption, Look.Family);
  FTextSizeMenu.Hint := Format('%g', [Look.Size]);
  for I := 0 to FTextSizeMenu.Count - 1 do
    FTextSizeMenu[I].Checked := Abs(FTextSizeMenu[I].Tag - 100 - Look.Size) < 0.01;
  Items['Bold'].Checked := Look.IsBold;
  Items['Italic'].Checked := Look.IsItalic;
  GiveColor;
  FRibbon.SetColor('MarkColor', TColor(View.Color and $FFFFFF));
  FRibbon.SetColor('TextColor', TColor(Look.Color and $FFFFFF));
  if View.ReadOnly or not Document.MayChange then
    for I := 0 to FItems.Count - 1 do
      if Pos(';' + FItems.Names[I] + ';', ';Copy;SelectAll;Find;Thumbs;Outline;NoteList;' +
        'PageWidth;PageWhole;GoTo;Properties;Convert;ToPng;ToJpeg;') = 0 then
        TMenuItem(FItems.Objects[I]).Enabled := False;
end;

{ Marks over text are light, and lines are not. Each keeps its own color. }
procedure TPdfCommands.GiveColor;
begin
  if View.Tool in [ptSelect, ptHighlight] then
    View.Color := FMarkColor
  else
    View.Color := FLineColor;
end;

function TPdfCommands.Chosen: TIntegers;
begin
  if FThumbs.Visible then
    Result := FThumbs.Selected
  else
  begin
    SetLength(Result, 1);
    Result[0] := View.CurrentPage;
  end;
end;

function TPdfCommands.CountText: string;
var
  Count: Integer;
begin
  Result := Format('%d/%d쪽', [View.CurrentPage + 1, View.PageCount]);
  Count := Length(Chosen);
  if Count > 1 then
    Result := Result + Format(' · %d쪽 선택', [Count]);
  if View.RedactionCount > 0 then
    Result := Result + Format(' · 마스킹할 곳 %d개(아직 적용 안 함)', [View.RedactionCount]);
end;

{ Files }

function TPdfCommands.AskFile(const Filter: string; out FileName: string): Boolean;
var
  Dialog: TOpenDialog;
begin
  Dialog := TOpenDialog.Create(nil);
  try
    Dialog.Filter := Filter;
    Result := Dialog.Execute;
    FileName := Dialog.FileName;
  finally
    Dialog.Free;
  end;
end;

function TPdfCommands.AskSave(const Filter, Extension, Name: string;
  out FileName: string): Boolean;
var
  Dialog: TSaveDialog;
begin
  Dialog := TSaveDialog.Create(nil);
  try
    Dialog.Filter := Filter;
    Dialog.DefaultExt := Extension;
    Dialog.FileName := Name;
    Dialog.Options := Dialog.Options + [ofOverwritePrompt];
    Result := Dialog.Execute;
    FileName := Dialog.FileName;
  finally
    Dialog.Free;
  end;
end;

procedure TPdfCommands.WriteFile(const FileName: string; const Data: TBytes);
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(FileName, fmCreate);
  try
    if Data <> nil then
      Stream.WriteBuffer(Data[0], Length(Data));
  finally
    Stream.Free;
  end;
end;

function TPdfCommands.OpenOther(const FileName: string): TPdfDocument;
var
  Data: TBytes;
  Password: string;
begin
  Data := ReadBytes(FileName);
  Password := '';
  while True do
    try
      Exit(TPdfDocument.Create(Data, Password));
    except
      on EPdfPassword do
        if not AskPassword('암호', Format('"%s" 파일의 암호를 적습니다', [ExtractFileName(FileName)]),
          Password) then Exit(nil);
    end;
end;

procedure TPdfCommands.AddPicturePage(const FileName: string; At: Integer);
var
  Num, Wide, High_: Integer;
  W, H, Size: Double;
begin
  Num := AddPictureObject(Document.Pdf, ReadBytes(FileName), Wide, High_);
  W := 595.28;
  H := 841.89;
  if Wide > High_ then
  begin
    W := 841.89;
    H := 595.28;
  end;
  Document.InsertBlank(At, W, H);
  Size := Min(W / Wide, H / High_);
  InsertPicture(Document, At, PdfRect((W - Wide * Size) / 2, (H - High_ * Size) / 2,
    (W + Wide * Size) / 2, (H + High_ * Size) / 2), Num);
end;

{ For the owner of a file that only its password opens }
function RandomPassword: string;
var
  Id: TGuid;
begin
  CreateGUID(Id);
  Result := GUIDToString(Id);
end;

function IsPdfName(const FileName: string): Boolean;
begin
  Result := SameText(ExtractFileExt(FileName), '.pdf');
end;

{ Commands }

procedure TPdfCommands.ClipClick(Sender: TObject);
begin
  if View = nil then Exit;
  if TMenuItem(Sender).Tag = 0 then
    View.CopyToClipboard
  else
    View.SelectAll;
  FocusView;
end;

procedure TPdfCommands.ToolOf(Tool: TPdfTool);
begin
  if View.Tool = Tool then
    Tool := ptSelect;
  View.Tool := Tool;
end;

procedure TPdfCommands.ToolClick(Sender: TObject);
begin
  if View = nil then Exit;
  ToolOf(TPdfTool(TMenuItem(Sender).Tag));
  FocusView;
  case View.Tool of
    ptEditText: ShowStatus('고칠 문단을 누르세요.');
    ptInsertText: ShowStatus('글자를 넣을 곳을 누르세요.');
    ptPicture: ShowStatus('고칠 이미지를 누르세요.');
    ptLink: ShowStatus('링크를 걸 곳을 끌어서 표시하세요.');
    ptCrop: ShowStatus('남길 곳을 끌어서 표시하세요.');
    ptNote: ShowStatus('메모를 붙일 곳을 누르세요.');
  end;
end;

procedure TPdfCommands.ViewTool(Sender: TObject);
begin
  if View = nil then Exit;
  ShowTools;
  FRibbon.Renew;
end;

procedure TPdfCommands.MarkClick(Sender: TObject);
const
  Tools: array[TPdfMark] of TPdfTool = (ptHighlight, ptUnderline, ptStrike, ptSquiggly);
var
  Kind: TPdfMark;
begin
  if View = nil then Exit;
  Kind := TPdfMark(TMenuItem(Sender).Tag);
  if View.Tool = Tools[Kind] then
    View.Tool := ptSelect
  else
  begin
    if Kind = pmHighlight then
      View.Color := FMarkColor
    else
      View.Color := FLineColor;
    View.Mark(Kind);
  end;
  FocusView;
end;

procedure TPdfCommands.StrokeClick(Sender: TObject);
begin
  if View = nil then Exit;
  View.StrokeWidth := Strokes[TMenuItem(Sender).Tag];
  ShowTools;
  FocusView;
end;

procedure TPdfCommands.BelowTool(Item: TMenuItem; out X, Y: Integer);
var
  Part: TUiPart;
begin
  Part := FRibbon.FindPart(HintOf(Item));
  X := 12;
  Y := FRibbon.Top + FRibbon.Height + 2;
  if Part <> nil then
  begin
    X := Round(Part.X);
    Y := FRibbon.Top + Round(Part.Y + Part.Height) + 2;
  end;
end;

procedure TPdfCommands.ColorClick(Sender: TObject);
var
  Rgbs: TPaletteColors;
  I, X, Y: Integer;
begin
  if View = nil then Exit;
  SetLength(Rgbs, Length(PaletteRgbs));
  for I := 0 to High(Rgbs) do
    Rgbs[I] := PaletteRgbs[I];
  BelowTool(TMenuItem(Sender), X, Y);
  FPalette.Open(Rgbs, 'Color', '기본 색', X, Y);
end;

procedure TPdfCommands.ColorPick(Sender: TObject; Index: Integer);
var
  Color: TRgba;
  Note: TPdfNote;
  Look: TPdfTextLook;
  IsMark: Boolean;
begin
  FPalette.Close;
  if View = nil then Exit;
  { The page for editing has the color of the letters there. }
  if (FRibbon.Page = '편집') or (View.Tool in [ptInsertText, ptTextBox]) then
  begin
    Look := View.TextLook;
    Look.Color := RgbaBytes(0, 0, 0, 255);
    if Index >= 0 then
      Look.Color := ColorOfRgb(PaletteRgbs[Index]);
    SetLook(Look);
    Exit;
  end;
  IsMark := View.Tool in [ptSelect, ptHighlight];
  if View.SelectedNote(Note) then
    IsMark := Note.Kind = 'Highlight';
  Color := ColorOfRgb($E53935);
  if IsMark then
    Color := ColorOfRgb($FFDE59);
  if Index >= 0 then
    Color := ColorOfRgb(PaletteRgbs[Index]);
  if IsMark then
    FMarkColor := Color
  else
    FLineColor := Color;
  if View.HasObject then
    View.SetSelectedColor(Color);
  ShowTools;
  FRibbon.Renew;
  FocusView;
end;

{ For what is typed next, and for a box of text that is selected }
procedure TPdfCommands.SetLook(const Look: TPdfTextLook);
var
  Note: TPdfNote;
begin
  View.TextLook := Look;
  if View.SelectedNote(Note) and (Note.Kind = 'FreeText') and View.BeginStep('글자 모양') then
    try
      SetTextBox(Document, Note.Page, Note.Num, Note.Text, Look);
      View.EndStep;
    except
      on E: Exception do View.DropStep(E);
    end;
  ShowTools;
  FRibbon.Renew;
  FocusView;
end;

procedure TPdfCommands.FontClick(Sender: TObject);
var
  Look: TPdfTextLook;
  Note: TPdfNote;
  Tag: Integer;
begin
  if View = nil then Exit;
  Look := View.TextLook;
  if View.SelectedNote(Note) and (Note.Kind = 'FreeText') then
    Look := LookOfTextBox(Document.Pdf.Load(Note.Num));
  Tag := TMenuItem(Sender).Tag;
  if Tag >= 100 then
    Look.Size := Tag - 100
  else if Tag = 50 then
    Look.IsBold := not Look.IsBold
  else if Tag = 51 then
    Look.IsItalic := not Look.IsItalic
  else
    Look.Family := FontNames[Tag];
  SetLook(Look);
end;

procedure TPdfCommands.NoteClick(Sender: TObject);
var
  Note: TPdfNote;
  Text: string;
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0:
      if View.SelectedNote(Note) then
        ViewNote(View, Note);
    1:
      if View.SelectedNote(Note) then
      begin
        Text := '';
        if not AskLines('답글', '', Text) or (Trim(Text) = '') or not View.BeginStep('답글') then
          Exit;
        try
          AddReply(Document, Note.Page, Note.Num, Trim(Text));
          View.EndStep;
        except
          on E: Exception do View.DropStep(E);
        end;
      end;
    2: View.DeleteSelected;
    3:
      begin
        if not View.BeginStep('주석 합치기') then Exit;
        try
          FlattenPages(Document, AllPages(View.PageCount));
          View.EndStep;
          ShowStatus('주석을 본문에 합쳤습니다.');
        except
          on E: Exception do View.DropStep(E);
        end;
      end;
  end;
  FocusView;
end;

procedure TPdfCommands.ViewNote(Sender: TObject; const Note: TPdfNote);
var
  Text: string;
begin
  Text := Note.Text;
  if not AskLines('메모', Trim(Note.Author + '  ' + ReadableDate(Note.Date)), Text) then Exit;
  Text := TrimRight(Text);
  if (Text = Note.Text) or not View.BeginStep('메모') then Exit;
  try
    SetNoteText(Document, Note.Page, Note.Num, Text);
    View.EndStep;
  except
    on E: Exception do View.DropStep(E);
  end;
end;

procedure TPdfCommands.ViewRect(Sender: TObject; Page: Integer; const Rect: TPdfRect);
var
  Text: string;
  Tool: TPdfTool;
  ToPage, Num, I: Integer;
  W, H, X1, Y1, X2, Y2: Double;
  List: TIntegers;
  M: TPdfMatrix;
begin
  if View = nil then Exit;
  Tool := View.Tool;
  Text := '';
  case Tool of
    ptNote: if not AskLines('메모', '', Text) or (Trim(Text) = '') then Exit;
    ptLink:
      if not AskText('링크', '웹 주소, 메일 주소(mailto:), 또는 쪽 번호를 적습니다', 'https://', Text) or
        (Trim(Text) = '') then Exit;
  end;
  Text := Trim(Text);
  ToPage := StrToIntDef(Text, 0) - 1;
  if (Tool = ptLink) and (ToPage < 0) then
  begin
    if (Pos(':', Text) = 0) and (Pos('.', Text) > 0) then
      Text := 'https://' + Text;
    if not IsWebLink(Text) then
    begin
      ViewRefuse(View, '웹 주소나 메일 주소, 쪽 번호만 넣을 수 있습니다.');
      Exit;
    end;
  end;
  if (Tool = ptLink) and (ToPage >= View.PageCount) then
  begin
    ViewRefuse(View, Format('이 문서는 %d쪽까지 있습니다.', [View.PageCount]));
    Exit;
  end;
  Num := 0;
  if not View.BeginStep('주석') then Exit;
  try
    case Tool of
      ptNote: Num := AddNote(Document, Page, Rect.X1, Rect.Y2, Text, FMarkColor);
      ptLink:
        if ToPage >= 0 then
          AddLink(Document, Page, Rect, '', ToPage)
        else
          AddLink(Document, Page, Rect, Text, -1);
      ptCrop:
        begin
          { As the page is shown, in points from its upper left corner }
          M := PageMatrix(Document[Page], 1, W, H);
          M.Apply(Rect.X1, Rect.Y1, X1, Y1);
          M.Apply(Rect.X2, Rect.Y2, X2, Y2);
          List := Chosen;
          for I := 0 to High(List) do
            if List[I] = Page then
              Num := 1;
          if Num = 0 then
          begin
            SetLength(List, 1);
            List[0] := Page;
          end;
          Num := 0;
          Document.CropPages(List, Min(X1, X2), Min(Y1, Y2), Abs(X2 - X1), Abs(Y2 - Y1));
        end;
    end;
    View.EndStep;
  except
    on E: Exception do View.DropStep(E);
  end;
  View.Tool := ptSelect;
  if Num > 0 then
    View.ShowNote(Page, Num);
end;

procedure TPdfCommands.ViewRefuse(Sender: TObject; const Text: string);
begin
  MessageDlg(Text, mtInformation, [mbOK], 0);
end;

procedure TPdfCommands.RedactClick(Sender: TObject);
var
  Count: Integer;
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0:
      { Selected text is taken at once. }
      if View.HasSelection then
        View.RedactSelection
      else
      begin
        ToolOf(ptRedact);
        if View.Tool = ptRedact then
          ShowStatus('가릴 곳을 끌어서 표시한 다음 마스킹 적용을 누르세요.');
      end;
    1: View.ClearRedactions;
    2:
      begin
        Count := View.RedactionCount;
        if (Count = 0) or (Backend.MessageBox(Application.Title, Format('표시한 %d곳의 글자와 그림을 문서에서 지웁니다.'#10#10 +
          '저장하면 되살릴 수 없습니다. 적용할까요?', [Count]), mtConfirmation,
          ['지우기', '취소'], 1, 1) <> 0) then
          Exit;
        View.ApplyRedactions;
        View.Tool := ptSelect;
        if View.RedactionCount = 0 then
          ShowStatus('마스킹을 적용했습니다. 저장하면 파일에서도 지워집니다.');
      end;
    3: View.RedactSelection;
  end;
  FocusView;
end;

procedure TPdfCommands.SignClick(Sender: TObject);
var
  Lines: TArray<TPdfPoints>;
  Aspect: Double;
  Name: string;
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0:
      begin
        SignForm := TSignForm.CreatePad;
        try
          if (SignForm.ShowModal <> mrOk) or not SignForm.Pad.Take(Lines, Aspect) then Exit;
        finally
          FreeAndNil(SignForm);
        end;
        FSignLines := Lines;
        FSignAspect := Aspect;
        FSignPicture := nil;
      end;
    1:
      begin
        if not AskFile(PictureFilter, Name) then Exit;
        try
          FSignPicture := ReadBytes(Name);
        except
          on E: Exception do
          begin
            ViewRefuse(View, E.Message);
            Exit;
          end;
        end;
      end;
  end;
  FHasSign := True;
  { The view of another document does not know it yet. }
  if FSignPicture <> nil then
    View.SetSignPicture(FSignPicture)
  else
  begin
    View.SetSignPicture(nil);
    View.SetSign(FSignLines, FSignAspect);
  end;
  ShowTools;
  if View.Tool = ptSign then
    ShowStatus('서명을 넣을 곳을 누르세요.');
  FocusView;
end;

procedure TPdfCommands.PictureClick(Sender: TObject);
var
  Name, Extension: string;
  Num, Wide, Tall, Page: Integer;
  W, H, Size: Double;
  Picture: TPdfPlaced;
  Data: TBytes;
  A, B, X1, Y1, X2, Y2: Double;
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0:
      begin
        if not AskFile(PictureFilter, Name) or not View.BeginStep('이미지 삽입') then Exit;
        Page := View.CurrentPage;
        try
          Num := AddPictureObject(Document.Pdf, ReadBytes(Name), Wide, Tall);
          Document.PageSize(Page, W, H);
          { In the middle, and no wider than half of the page }
          Size := Min(Min(W / 2 / Wide, H / 2 / Tall), 0.75);
          A := (W - Wide * Size) / 2;
          B := (H - Tall * Size) / 2;
          with PageMatrix(Document[Page], 1, W, H).Inverse do
          begin
            Apply(A, B, X1, Y1);
            Apply(A + Wide * Size, B + Tall * Size, X2, Y2);
          end;
          InsertPicture(Document, Page, PdfRect(Min(X1, X2), Min(Y1, Y2), Max(X1, X2),
            Max(Y1, Y2)), Num);
          View.EndStep;
          View.Tool := ptPicture;
        except
          on E: Exception do View.DropStep(E);
        end;
      end;
    1:
      begin
        if not View.SelectedPicture(Picture) or not AskFile(PictureFilter, Name) or
          not View.BeginStep('이미지 바꾸기') then Exit;
        try
          { The same place, as the document may not have changed since }
          View.SelectedPicture(Picture);
          Num := AddPictureObject(Document.Pdf, ReadBytes(Name), Wide, Tall);
          ReplacePicture(Document, View.SelectedPage, Picture, Num);
          View.EndStep;
        except
          on E: Exception do View.DropStep(E);
        end;
      end;
  else
    if not View.SelectedPicture(Picture) or Picture.IsInline then Exit;
    try
      Data := PictureFile(Picture.Stream, Extension, Wide, Tall);
      if Data = nil then
        raise Exception.Create('이 이미지는 따로 저장할 수 없는 형식입니다.');
      Extension := StringReplace(Extension, '.', '', []);
      if AskSave(Format('그림|*.%s', [Extension]), Extension, '이미지', Name) then
        WriteFile(Name, Data);
    except
      on E: Exception do ViewRefuse(View, E.Message);
    end;
  end;
  FocusView;
end;

procedure TPdfCommands.StampClick(Sender: TObject);
const
  Places: array[0..5] of TPdfStampPlace = (spHeadLeft, spHeadMiddle, spHeadRight, spFootLeft,
    spFootMiddle, spFootRight);
var
  Values: TStringArray;
  HeadFoot: TPdfHeadFoot;
  Root: TPdfOutlineItem;
  Text: string;
  I: Integer;

  function Number(Index: Integer; Least, Most: Double): Double;
  begin
    if not TryStrToFloat(Trim(StringReplace(Values[Index], '%', '', [])), Result) or
      (Result < Least) or (Result > Most) then
      raise Exception.CreateFmt('숫자를 %g에서 %g 사이로 적어 주세요.', [Least, Most]);
  end;

begin
  if View = nil then Exit;
  Values := nil;
  Text := '';
  case TMenuItem(Sender).Tag of
    0:
      begin
        Values := TStringArray.Create('대외비', '35', '18', '1');
        if not AskValues('워터마크', '모든 쪽에 넣습니다. 글자를 비우면 넣었던 워터마크를 지웁니다.', ['text:글자', 'text:각도(°)',
          'text:진하기(%)', 'list:위치|본문 뒤|본문 앞'], Values) then Exit;
      end;
    1:
      begin
        Values := TStringArray.Create('', '', '', '', '{n} / {total}', '', '1', '9');
        if not AskValues('머리글과 바닥글', '{n}은 쪽 번호로, {total}은 전체 쪽 수로 바뀝니다.', ['text:왼쪽 위', 'text:가운데 위',
          'text:오른쪽 위', 'text:왼쪽 아래', 'text:가운데 아래', 'text:오른쪽 아래', 'text:시작 번호', 'text:글자 크기'], Values)
          then Exit;
      end;
    2:
      begin
        Values := TStringArray.Create('', '', '1', '6', '5');
        if not AskValues('Bates 번호', '모든 쪽에 이어지는 번호를 넣습니다.', ['text:앞에 붙일 글자', 'text:뒤에 붙일 글자',
          'text:시작 번호', 'text:자릿수', 'list:위치|' + StampPlaces], Values) then Exit;
      end;
    4:
      if not AskText('책갈피', '지금 보는 쪽에 이름을 붙입니다', '', Text) or (Trim(Text) = '') then Exit;
  end;
  if not View.BeginStep('워터마크와 머리글') then Exit;
  try
    case TMenuItem(Sender).Tag of
      0: SetWatermark(Document, AllPages(View.PageCount), Trim(Values[0]), Number(1, -360, 360),
          Number(2, 1, 100) / 100, 0.11, ColorOfRgb($D0342C), Values[3] = '1');
      1:
        begin
          HeadFoot := Default(TPdfHeadFoot);
          for I := 0 to 5 do
            HeadFoot.Texts[Places[I]] := Trim(Values[I]);
          HeadFoot.StartAt := Round(Number(6, 0, 1E6));
          HeadFoot.Look := TextLook('Helvetica', Number(7, 4, 72), ColorOfRgb($666666));
          SetHeadFoot(Document, AllPages(View.PageCount), HeadFoot);
        end;
      2: SetBates(Document, AllPages(View.PageCount), Values[0], Values[1], Round(Number(2, 0,
          2E9)), Round(Number(3, 1, 12)), Places[StrToInt(Values[4])],
          TextLook('Helvetica', 9, ColorOfRgb(0)));
      3: RemoveStamps(Document, AllPages(View.PageCount));
    else
      Root := Document.ReadOutline;
      try
        Root.Add(Trim(Text), View.CurrentPage);
        Document.WriteOutline(Root);
      finally
        Root.Free;
      end;
      FShowsOutline := True;
    end;
    View.EndStep;
  except
    on E: Exception do View.DropStep(E);
  end;
  if TMenuItem(Sender).Tag = 4 then
    PanelShown;
  FocusView;
end;

procedure TPdfCommands.PageClick(Sender: TObject);
var
  List, Range: TIntegers;
  Tag, At, I: Integer;
  Name, Text: string;
  Other: TPdfDocument;
  W, H: Double;
  Data: TBytes;
begin
  if View = nil then Exit;
  Tag := TMenuItem(Sender).Tag;
  List := Chosen;
  if List = nil then Exit;
  At := List[High(List)] + 1;
  Text := '';
  Name := '';
  case Tag of
    4: if Length(List) >= View.PageCount then
      begin
        ViewRefuse(View, '모든 쪽을 지울 수는 없습니다.');
        Exit;
      end;
    7:
      if not AskFile('PDF와 그림|*.pdf;*.png;*.jpg;*.jpeg', Name) then Exit;
    8:
      if not AskFile(PdfFilter, Name) then Exit;
    9:
      begin
        Text := TextOfPages(List);
        if not AskText('페이지 추출', '새 파일에 담을 쪽을 적습니다. 예: 1-3, 5', '', Text) then Exit;
        try
          Data := Document.Extract(PagesOfText(Text, View.PageCount));
          if not AskSave(PdfFilter, 'pdf', ChangeFileExt(FPage.Title, '') + ' ' +
            StringReplace(Text, ' ', '', [rfReplaceAll]), Name) then Exit;
          WriteFile(Name, Data);
          ShowStatus('추출했습니다: ' + ExtractFileName(Name));
        except
          on E: Exception do ViewRefuse(View, E.Message);
        end;
        Exit;
      end;
    10:
      begin
        if not AskText('페이지 옮기기', Format('%s쪽을 몇 쪽 앞으로 옮길지 적습니다. 맨 뒤는 %d', [TextOfPages(List),
          View.PageCount + 1]), '', Text) then Exit;
        At := StrToIntDef(Trim(Text), 0) - 1;
        if (At < 0) or (At > View.PageCount) then
        begin
          ViewRefuse(View, '그런 쪽은 없습니다.');
          Exit;
        end;
      end;
  end;
  Other := nil;
  if not View.BeginStep(StringReplace(TMenuItem(Sender).Caption, '...', '', [])) then Exit;
  try
    try
      if (Tag in [7, 8]) and IsPdfName(Name) then
      begin
        Other := OpenOther(Name);
        if Other = nil then
        begin
          View.EndStep;
          Exit;
        end;
        Text := '';
        if (Other.PageCount > 1) and not AskText(StringReplace(TMenuItem(Sender).Caption, '...',
          '', []), Format('%d쪽 가운데 넣을 쪽. 비워 두면 모두 넣습니다', [Other.PageCount]), '1-3, 5', Text) then
        begin
          View.EndStep;
          Exit;
        end;
        Range := AllPages(Other.PageCount);
        if Trim(Text) <> '' then
          Range := PagesOfText(Text, Other.PageCount);
      end;
      case Tag of
        0: Document.RotatePages(List, -90);
        1: Document.RotatePages(List, 90);
        2: Document.RotatePages(List, 180);
        3: Document.RotatePages(AllPages(View.PageCount), 90);
        4: Document.DeletePages(List);
        5: Document.CopyPages(List, At);
        6:
          begin
            Document.PageSize(At - 1, W, H);
            Document.InsertBlank(At, W, H);
          end;
        7:
          if Other = nil then
            AddPicturePage(Name, At)
          else
            Document.InsertFrom(Other, Range, At);
        8:
          begin
            Document.InsertFrom(Other, Range, At);
            Document.DeletePages(List);
          end;
        10: Document.MovePages(List, At);
        11: Document.ReversePages;
        12: Document.UncropPages(List);
      end;
      View.EndStep;
      if Tag in [5..7] then
      begin
        View.CurrentPage := At;
        FThumbs.Select(At);
      end;
      if Tag in [4, 8] then
      begin
        I := Min(List[0], View.PageCount - 1);
        View.CurrentPage := I;
        FThumbs.Select(I);
      end;
    except
      on E: Exception do View.DropStep(E);
    end;
  finally
    Other.Free;
  end;
  FocusView;
end;

procedure TPdfCommands.SizeClick(Sender: TObject);
var
  W, H, OldW, OldH: Double;
  List, One: TIntegers;
  I, Tag: Integer;
begin
  if View = nil then Exit;
  Tag := TMenuItem(Sender).Tag;
  List := Chosen;
  if not View.BeginStep('페이지 크기') then Exit;
  try
    SetLength(One, 1);
    for I := 0 to High(List) do
    begin
      { A page on its side stays so. }
      Document.PageSize(List[I], OldW, OldH);
      W := Papers[Tag, 0] / 254 * 72;
      H := Papers[Tag, 1] / 254 * 72;
      One[0] := List[I];
      if OldW > OldH then
        Document.ResizePages(One, H, W)
      else
        Document.ResizePages(One, W, H);
    end;
    View.EndStep;
  except
    on E: Exception do View.DropStep(E);
  end;
  FocusView;
end;

{ Forms }

procedure TPdfCommands.FormClick(Sender: TObject);
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0: View.ShowsFields := not View.ShowsFields;
    1: View.GoToField(-1);
    2: View.GoToField(1);
  end;
  ShowTools;
  FRibbon.Renew;
  if TMenuItem(Sender).Tag = 0 then
    FocusView;
end;

procedure TPdfCommands.FieldClick(Sender: TObject);
var
  Text: string;
  Kind: TPdfFieldKind;
  Lines: TStringList;
  Options: TStringArray;
begin
  if View = nil then Exit;
  Kind := TPdfFieldKind(TMenuItem(Sender).Tag);
  Options := nil;
  if Kind in [fkCombo, fkList] then
  begin
    Text := '';
    if not AskLines('고를 항목', '한 줄에 하나씩 적습니다', Text) or (Trim(Text) = '') then Exit;
    Lines := TStringList.Create;
    try
      Lines.Text := Trim(Text);
      Options := Lines.ToStringArray;
    finally
      Lines.Free;
    end;
  end;
  View.PlaceField(Kind, Options);
  ShowStatus('필드를 넣을 곳을 끌어서 표시하세요. Esc를 누르면 그만둡니다.');
  FocusView;
end;

procedure TPdfCommands.FieldDeleteClick(Sender: TObject);
var
  Page, Num: Integer;
begin
  if (View = nil) or not View.FieldUnder(Page, Num) or not View.BeginStep('필드 삭제') then Exit;
  try
    DeleteWidget(Document, Page, Num);
    View.EndStep;
  except
    on E: Exception do View.DropStep(E);
  end;
  FocusView;
end;

procedure TPdfCommands.ViewField(Sender: TObject; const Field: TPdfField; Widget, X, Y: Integer);
var
  I: Integer;
  Item: TMenuItem;
begin
  FField := Field;
  FFieldPopup.Items.Clear;
  for I := 0 to High(Field.Options) do
  begin
    Item := NewItem(StringReplace(Field.Options[I], '&', '&&', [rfReplaceAll]), scNone, FieldPick,
      FFieldPopup);
    Item.Tag := I;
    Item.RadioItem := True;
    Item.Checked := (Field.Value = Field.Options[I]) or (I <= High(Field.OptionValues)) and
      (Field.Value = Field.OptionValues[I]);
    FFieldPopup.Items.Add(Item);
  end;
  if Field.IsOpenList then
  begin
    Item := NewItem('직접 입력...', scNone, FieldPick, FFieldPopup);
    Item.Tag := -1;
    FFieldPopup.Items.Add(Item);
  end;
  if FFieldPopup.Items.Count > 0 then
    FFieldPopup.PopupAt(View, X, Y);
end;

procedure TPdfCommands.FieldPick(Sender: TObject);
var
  Text: string;
  Tag: Integer;
begin
  if View = nil then Exit;
  Tag := TMenuItem(Sender).Tag;
  Text := FField.Value;
  if Tag >= 0 then
  begin
    Text := FField.Options[Tag];
    if Tag <= High(FField.OptionValues) then
      Text := FField.OptionValues[Tag];
  end
  else if not AskText('직접 입력', '', '', Text) then
    Exit;
  if not View.BeginStep('양식 채우기') then Exit;
  try
    SetField(Document, FField, Text);
    View.EndStep;
  except
    on E: Exception do View.DropStep(E);
  end;
  FocusView;
end;

{ Other files from this one }

procedure TPdfCommands.ConvertClick(Sender: TObject);
const
  Filters: array[0..5] of string = ('워드 문서|*.docx', '마크다운|*.md', '전자책|*.epub', '텍스트|*.txt',
    'PNG 그림|*.png', 'JPEG 그림|*.jpg');
  Extensions: array[0..5] of string = ('docx', 'md', 'epub', 'txt', 'png', 'jpg');
var
  Tag, I: Integer;
  Name, Text, Folder, Base: string;
  Pages: TIntegers;
  Contents: TPdfContents;
  Files: TNamedBytesArray;
  Texts: TPdfPageText;
begin
  if View = nil then Exit;
  View.CommitEdit;
  Tag := TMenuItem(Sender).Tag;
  Base := ChangeFileExt(FPage.Title, '');
  Pages := AllPages(View.PageCount);
  try
    if (Tag >= 4) and (View.PageCount > 1) then
    begin
      Text := TextOfPages(Chosen);
      if not AskText('이미지로 저장', '저장할 쪽을 적습니다. 비워 두면 모두 저장합니다', '1-3, 5', Text) then Exit;
      if Trim(Text) <> '' then
        Pages := PagesOfText(Text, View.PageCount);
    end;
    if not AskSave(Filters[Tag], Extensions[Tag], Base, Name) then Exit;
    Contents := nil;
    try
      if Tag <= 2 then
        Contents := TPdfContents.Create(Document, Pages);
      case Tag of
        0: WriteFile(Name, PdfToWord(Contents, Document));
        1:
          begin
            Folder := ChangeFileExt(ExtractFileName(Name), '') + '_images';
            Text := PdfToMarkdown(Contents, Folder, Files);
            WriteFile(Name, BytesOf(Text));
            if Files <> nil then
              ForceDirectories(ExtractFilePath(Name) + Folder);
            for I := 0 to High(Files) do
              WriteFile(ExtractFilePath(Name) + Files[I].Name, Files[I].Data);
          end;
        2: WriteFile(Name, PdfToEpub(Contents, Document, Base));
        3:
          begin
            Text := '';
            for I := 0 to View.PageCount - 1 do
            begin
              Texts := TPdfPageText.Create(Document.Store, Document[I]);
              try
                Text := Text + Texts.TextOf(0, High(Texts.Letters)) + #10;
              finally
                Texts.Free;
              end;
            end;
            WriteFile(Name, BytesOf(Text));
          end;
      else
        for I := 0 to High(Pages) do
        begin
          Text := Name;
          if Length(Pages) > 1 then
            Text := Format('%s-%.*d%s', [ChangeFileExt(Name, ''),
              Length(IntToStr(View.PageCount)), Pages[I] + 1, ExtractFileExt(Name)]);
          WriteFile(Text, PageToPicture(Document, Pages[I], 150, Tag = 5));
        end;
      end;
    finally
      Contents.Free;
    end;
    { What came out is shown, to be looked over. }
    if Tag <= 3 then
      Host.OpenOther(Name);
    ShowStatus('변환했습니다: ' + ExtractFileName(Name));
  except
    on E: Exception do ViewRefuse(View, '변환하지 못했습니다. ' + E.Message);
  end;
end;

function SizeText(Size: Int64): string;
begin
  if Size < 1024 * 1024 then
    Result := Format('%.0f KB', [Size / 1024])
  else
    Result := Format('%.1f MB', [Size / 1024 / 1024]);
end;

procedure TPdfCommands.MergeFiles;
var
  Dialog: TOpenDialog;
  Other: TPdfDocument;
  I, Count: Integer;
begin
  Dialog := TOpenDialog.Create(nil);
  try
    Dialog.Filter := 'PDF와 그림|*.pdf;*.png;*.jpg;*.jpeg';
    Dialog.Options := Dialog.Options + [ofAllowMultiSelect];
    Dialog.Title := '이 문서 뒤에 붙일 파일';
    if not Dialog.Execute or not View.BeginStep('PDF 병합') then Exit;
    Count := View.PageCount;
    try
      for I := 0 to Dialog.Files.Count - 1 do
        if IsPdfName(Dialog.Files[I]) then
        begin
          Other := OpenOther(Dialog.Files[I]);
          if Other = nil then Continue;
          try
            Document.InsertFrom(Other, nil, Document.PageCount);
          finally
            Other.Free;
          end;
        end
        else
          AddPicturePage(Dialog.Files[I], Document.PageCount);
      View.EndStep;
      ShowStatus(Format('%d쪽을 뒤에 붙였습니다.', [View.PageCount - Count]));
    except
      on E: Exception do View.DropStep(E);
    end;
  finally
    Dialog.Free;
  end;
end;

procedure TPdfCommands.SplitFile;
var
  Text, Name: string;
  Parts: TArray<TIntegers>;
  I: Integer;
begin
  Text := '1';
  if not AskText('PDF 분할', '몇 쪽씩 나눌지, 또는 파일마다 담을 쪽을 적습니다. 예: 1-3; 4-', '', Text) then Exit;
  Parts := PartsOfText(Text, View.PageCount);
  if (Parts = nil) or not AskSave(PdfFilter, 'pdf', ChangeFileExt(FPage.Title, ''), Name) then
    Exit;
  for I := 0 to High(Parts) do
    WriteFile(Format('%s-%.*d.pdf', [ChangeFileExt(Name, ''), Length(IntToStr(Length(Parts))),
      I + 1]), Document.Extract(Parts[I]));
  ShowStatus(Format('파일 %d개로 나누었습니다.', [Length(Parts)]));
end;

procedure TPdfCommands.ToolsClick(Sender: TObject);
var
  Values: TStringArray;
  Info: TPdfInfo;
  Name: string;
  Data, Old: TBytes;
  W, H: Double;
begin
  if View = nil then Exit;
  View.CommitEdit;
  try
    case TMenuItem(Sender).Tag of
      0: MergeFiles;
      1: SplitFile;
      2:
        begin
          if not AskSave(PdfFilter, 'pdf', ChangeFileExt(FPage.Title, '') + ' 작게', Name) then Exit;
          Old := Document.Save;
          Data := Reduced(Document);
          { Pictures that are small already may come out larger. }
          if Length(Data) > Length(Old) then
            Data := Old;
          WriteFile(Name, Data);
          ShowStatus(Format('%s에서 %s로 줄였습니다: %s', [SizeText(Length(Old)),
            SizeText(Length(Data)), ExtractFileName(Name)]));
        end;
      3:
        begin
          Values := TStringArray.Create('', '', '');
          if not AskValues('보호', '열기 암호를 비우면 암호를 없앱니다. 저장할 때 적용됩니다.', ['secret:열기 암호',
            'secret:한 번 더', 'check:편집 막기'], Values) then Exit;
          if Values[0] <> Values[1] then
            raise Exception.Create('두 암호가 서로 다릅니다.');
          if not View.BeginStep('보호') then Exit;
          try
            if (Values[2] = '1') and (Values[0] <> '') then
              { Only looking at it and printing it. The other password is one that nobody knows. }
              Document.SetPasswords(Values[0], RandomPassword, -3904 or 4 or 2048)
            else
              Document.SetPasswords(Values[0], Values[0]);
            View.EndStep;
          except
            on E: Exception do View.DropStep(E);
          end;
          if Values[0] = '' then
            ShowStatus('저장하면 암호가 없어집니다.')
          else
            ShowStatus('저장하면 암호가 걸립니다.');
        end;
    else
      Info := Document.Info;
      Document.PageSize(View.CurrentPage, W, H);
      Values := TStringArray.Create(Info.Title, Info.Author, Info.Subject, Info.Keywords);
      Name := Format('%d쪽, 이 쪽은 %.0f × %.0f mm.', [View.PageCount, W / 72 * 25.4, H / 72 * 25.4]);
      if Info.Producer <> '' then
        Name := Name + ' 만든 프로그램: ' + Info.Producer + '.';
      if Info.Created <> '' then
        Name := Name + ' 만든 날: ' + ReadableDate(Info.Created) + '.';
      if Document.IsEncrypted then
        Name := Name + ' 암호로 보호됨.';
      if not AskValues('문서 속성', Name, ['text:제목', 'text:만든 이', 'text:주제', 'text:키워드'], Values) or
        (Values[0] = Info.Title) and (Values[1] = Info.Author) and (Values[2] = Info.Subject) and
        (Values[3] = Info.Keywords) or not View.BeginStep('문서 속성') then Exit;
      try
        Info.Title := Values[0];
        Info.Author := Values[1];
        Info.Subject := Values[2];
        Info.Keywords := Values[3];
        Document.SetInfo(Info);
        View.EndStep;
      except
        on E: Exception do View.DropStep(E);
      end;
    end;
  except
    on E: Exception do ViewRefuse(View, E.Message);
  end;
  FocusView;
end;

{ Looking at it }

procedure TPdfCommands.FindClick(Sender: TObject);
begin
  if View <> nil then
    FFindBar.Open(View);
end;

procedure TPdfCommands.PanelClick(Sender: TObject);
begin
  case TMenuItem(Sender).Tag of
    0: FShowsThumbs := not FShowsThumbs;
    1:
      begin
        FShowsOutline := not FShowsOutline;
        FShowsNotes := False;
      end;
  else
    FShowsNotes := not FShowsNotes;
    FShowsOutline := False;
  end;
  PanelShown;
end;

procedure TPdfCommands.PanelShown;
begin
  ShowPanels;
  if Assigned(FOnShow) then
    FOnShow(Self);
end;

procedure TPdfCommands.ZoomClick(Sender: TObject);
var
  Text: string;
  Place: Integer;
begin
  if View = nil then Exit;
  case TMenuItem(Sender).Tag of
    0: View.ZoomToWidth;
    1: View.ZoomToPage;
  else
    Text := '';
    if AskText('쪽으로 가기', Format('1부터 %d까지', [View.PageCount]), '', Text) and
      TryStrToInt(Trim(Text), Place) then
      View.CurrentPage := EnsureRange(Place, 1, View.PageCount) - 1;
  end;
  FocusView;
end;

procedure TPdfCommands.ThumbsChanged(Sender: TObject);
begin
  if Assigned(FOnShow) then
    FOnShow(Self);
end;

procedure TPdfCommands.Print;
begin
  if View = nil then Exit;
  View.CommitEdit;
  PrintView(View, ChangeFileExt(FPage.Title, ''));
end;

{ TOfficePdf }

constructor TOfficePdf.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FTools := TPdfCommands(AddFormat(TPdfCommands));
end;

function TOfficePdf.GetView: TPdfView;
begin
  Result := FTools.View;
end;

end.
