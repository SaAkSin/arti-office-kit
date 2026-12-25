{ An editor for all documents of the office at once: what the window of Arti Office is made of }
unit Office.Desk;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Vcl.CodeEditor, Office.MindMapView, Office.MarkdownView, Office.DiagramView,
  Office.BoardView, Office.ImageView, Office.HtmlView, Office.SheetView, Office.WordView,
  Office.HwpView, Office.PdfView, Office.EpubView, Office.SlideView, Office.Editor,
  Office.MindMapEditor, Office.MarkdownEditor, Office.DiagramEditor, Office.BoardEditor,
  Office.ImageEditor, Office.HtmlEditor, Office.SheetEditor, Office.WordEditor, Office.HwpEditor,
  Office.PdfEditor, Office.EpubEditor, Office.SlideEditor, Office.TextEditor;

type
  { Opens each file with the editor for its format, one tab for each document }
  TOfficeDesk = class(TOfficeEditor)
  private
    FMindMap: TMindMapCommands;
    FMarkdown: TMarkdownCommands;
    FDiagram: TDiagramCommands;
    FBoard: TBoardCommands;
    FImage: TImageCommands;
    FHtml: THtmlCommands;
    FSheet: TSheetCommands;
    FWord: TWordCommands;
    FHwp: THwpCommands;
    FPdf: TPdfCommands;
    FEpub: TEpubCommands;
    FSlide: TSlideCommands;
    function GetMap: TMindMapView;
  protected
    function OpenHint: string; override;
  public
    constructor Create(AOwner: TComponent); override;
    { The menus, tools and panels for each format }
    property MindMap: TMindMapCommands read FMindMap;
    property Markdown: TMarkdownCommands read FMarkdown;
    property Diagram: TDiagramCommands read FDiagram;
    property Board: TBoardCommands read FBoard;
    property Image: TImageCommands read FImage;
    property Html: THtmlCommands read FHtml;
    property Sheet: TSheetCommands read FSheet;
    property Word: TWordCommands read FWord;
    property Hwp: THwpCommands read FHwp;
    property Pdf: TPdfCommands read FPdf;
    property Epub: TEpubCommands read FEpub;
    property Slide: TSlideCommands read FSlide;
    { The mind map in front, or nil }
    property Map: TMindMapView read GetMap;
  published
    property OneDocument default False;
  end;

  { What a document is edited in, for each format. All but one of them are nil. }
  TOfficePages = class helper for TDocumentPage
  private
    function GetMap: TMindMapView;
    function GetMarkdown: TOfficeMarkdownView;
    function GetDiagram: TOfficeDiagramView;
    function GetBoard: TBoardView;
    function GetPicture: TImageView;
    function GetHtml: THtmlView;
    function GetSheet: TSheetView;
    function GetWord: TWordView;
    function GetHwp: THwpView;
    function GetPdf: TPdfView;
    function GetEpub: TEpubView;
    function GetSlides: TSlideView;
    function GetImageChoice: TImageSaveChoice;
    function GetShowsSource: Boolean;
    function GetStrip: TSlideStrip;
    function GetTextEditor: TCodeEditor;
    procedure SetImageChoice(const Value: TImageSaveChoice);
    procedure SetShowsSource(Value: Boolean);
  public
    property Map: TMindMapView read GetMap;
    property Markdown: TOfficeMarkdownView read GetMarkdown;
    property Diagram: TOfficeDiagramView read GetDiagram;
    property Board: TBoardView read GetBoard;
    property Picture: TImageView read GetPicture;
    property Html: THtmlView read GetHtml;
    property Sheet: TSheetView read GetSheet;
    property Word: TWordView read GetWord;
    property Hwp: THwpView read GetHwp;
    property Pdf: TPdfView read GetPdf;
    property Epub: TEpubView read GetEpub;
    property Slides: TSlideView read GetSlides;
    { The row of all slides }
    property Strip: TSlideStrip read GetStrip;
    { How the next saving writes a picture }
    property ImageChoice: TImageSaveChoice read GetImageChoice write SetImageChoice;
    { The page of a Markdown document is hidden, and its source is there instead. }
    property ShowsSource: Boolean read GetShowsSource write SetShowsSource;
    { A text, or the source of a Markdown document }
    property TextEditor: TCodeEditor read GetTextEditor;
  end;

{ The format of a file, see TDocumentPage.Kind. All that is not known is 'text'. }
function KindOfFile(const FileName: string): string;
{ Whether there is an editor for the file }
function CanOpen(const FileName: string): Boolean;
{ Why a file was not opened, for the user }
function OpenProblem(E: Exception): string;

implementation

uses
  Office.ZipGate, Office.Drawio.Xml;

const
  { The first one that reads a file gets it. }
  Formats: array[0..12] of TOfficeCommandsClass = (
    TMindMapCommands, TMarkdownCommands, TDiagramCommands, TBoardCommands, TImageCommands,
    THtmlCommands, TSheetCommands, TWordCommands, THwpCommands, TPdfCommands, TEpubCommands,
    TSlideCommands, TTextCommands);

function KindOfFile(const FileName: string): string;
var
  Each: TOfficeCommandsClass;
begin
  for Each in Formats do
    if Each.PageClass.Reads(FileName) then
      Exit(Each.PageClass.Kind);
  Result := 'text';
end;

function CanOpen(const FileName: string): Boolean;
var
  Each: TOfficeCommandsClass;
begin
  Result := False;
  for Each in Formats do
    if Each.PageClass.Reads(FileName) then
      Exit(True);
end;

function OpenProblem(E: Exception): string;
var
  Each: TOfficeCommandsClass;
begin
  for Each in Formats do
  begin
    Result := Each.PageClass.ProblemOf(E);
    if Result <> '' then Exit;
  end;
  if (E is EZipError) or (E is EXmlError) then
    Result := '파일이 손상되었거나 이 형식의 파일이 아닙니다.'
  else
    Result := E.Message;
end;

{ TOfficeDesk }

constructor TOfficeDesk.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  OneDocument := False;
  FMindMap := AddFormat(TMindMapCommands) as TMindMapCommands;
  FMarkdown := AddFormat(TMarkdownCommands) as TMarkdownCommands;
  FDiagram := AddFormat(TDiagramCommands) as TDiagramCommands;
  FBoard := AddFormat(TBoardCommands) as TBoardCommands;
  FImage := AddFormat(TImageCommands) as TImageCommands;
  FHtml := AddFormat(THtmlCommands) as THtmlCommands;
  FSheet := AddFormat(TSheetCommands) as TSheetCommands;
  FWord := AddFormat(TWordCommands) as TWordCommands;
  FHwp := AddFormat(THwpCommands) as THwpCommands;
  FPdf := AddFormat(TPdfCommands) as TPdfCommands;
  FEpub := AddFormat(TEpubCommands) as TEpubCommands;
  FSlide := AddFormat(TSlideCommands) as TSlideCommands;
  AddFormat(TTextCommands);
  SortNewItems(['word', 'sheet', 'slide', 'hwp', 'pdf', 'epub', 'mindmap', 'markdown', 'diagram',
    'board', 'html', 'image']);
end;

function TOfficeDesk.OpenHint: string;
begin
  Result := '지금은 워드(.docx, .odt), 스프레드시트(.xlsx), 프레젠테이션(.pptx), 한글(.hwp, .hwpx), ' +
    'PDF, EPUB, 마인드맵(.xmind), 다이어그램(.drawio), 화이트보드(.whiteboard), ' +
    '이미지, HTML, 마크다운과 텍스트 문서를 엽니다.';
end;

function TOfficeDesk.GetMap: TMindMapView;
begin
  Result := nil;
  if Page <> nil then
    Result := Page.Map;
end;

{ TOfficePages }

function TOfficePages.GetMap: TMindMapView;
begin
  Result := nil;
  if TObject(Self) is TMindMapPage then
    Result := TMindMapPage(TObject(Self)).View;
end;

function TOfficePages.GetMarkdown: TOfficeMarkdownView;
begin
  Result := nil;
  if TObject(Self) is TMarkdownPage then
    Result := TMarkdownPage(TObject(Self)).View;
end;

function TOfficePages.GetDiagram: TOfficeDiagramView;
begin
  Result := nil;
  if TObject(Self) is TDiagramPage then
    Result := TDiagramPage(TObject(Self)).View;
end;

function TOfficePages.GetBoard: TBoardView;
begin
  Result := nil;
  if TObject(Self) is TBoardPage then
    Result := TBoardPage(TObject(Self)).View;
end;

function TOfficePages.GetPicture: TImageView;
begin
  Result := nil;
  if TObject(Self) is TImagePage then
    Result := TImagePage(TObject(Self)).View;
end;

function TOfficePages.GetHtml: THtmlView;
begin
  Result := nil;
  if TObject(Self) is THtmlPage then
    Result := THtmlPage(TObject(Self)).View;
end;

function TOfficePages.GetSheet: TSheetView;
begin
  Result := nil;
  if TObject(Self) is TSheetPage then
    Result := TSheetPage(TObject(Self)).View;
end;

function TOfficePages.GetWord: TWordView;
begin
  Result := nil;
  if TObject(Self) is TWordPage then
    Result := TWordPage(TObject(Self)).View;
end;

function TOfficePages.GetHwp: THwpView;
begin
  Result := nil;
  if TObject(Self) is THwpPage then
    Result := THwpPage(TObject(Self)).View;
end;

function TOfficePages.GetPdf: TPdfView;
begin
  Result := nil;
  if TObject(Self) is TPdfPage then
    Result := TPdfPage(TObject(Self)).View;
end;

function TOfficePages.GetEpub: TEpubView;
begin
  Result := nil;
  if TObject(Self) is TEpubPage then
    Result := TEpubPage(TObject(Self)).View;
end;

function TOfficePages.GetSlides: TSlideView;
begin
  Result := nil;
  if TObject(Self) is TSlidePage then
    Result := TSlidePage(TObject(Self)).View;
end;

function TOfficePages.GetStrip: TSlideStrip;
begin
  Result := nil;
  if TObject(Self) is TSlidePage then
    Result := TSlidePage(TObject(Self)).Strip;
end;

function TOfficePages.GetImageChoice: TImageSaveChoice;
begin
  Result := (Self as TImagePage).Choice;
end;

procedure TOfficePages.SetImageChoice(const Value: TImageSaveChoice);
begin
  (Self as TImagePage).Choice := Value;
end;

function TOfficePages.GetShowsSource: Boolean;
begin
  Result := (TObject(Self) is TMarkdownPage) and TMarkdownPage(TObject(Self)).ShowsSource;
end;

procedure TOfficePages.SetShowsSource(Value: Boolean);
begin
  (Self as TMarkdownPage).ShowsSource := Value;
end;

function TOfficePages.GetTextEditor: TCodeEditor;
begin
  Result := nil;
  if TObject(Self) is TTextPage then
    Result := TTextPage(TObject(Self)).Editor
  else if TObject(Self) is TMarkdownPage then
    Result := TMarkdownPage(TObject(Self)).SourceEditor;
end;

end.
