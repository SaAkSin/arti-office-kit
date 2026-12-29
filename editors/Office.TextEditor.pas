{ The editor for plain texts, and what the source of a Markdown document has in common with it }
unit Office.TextEditor;

{$mode delphi}{$H+}

interface

uses
  Types, Classes, SysUtils, Vcl.Controls, Vcl.CodeEditor, Vcl.Dialogs, Vcl.VectorGraphics,
  Office.Ui, Office.Editor;

type
  { The white ground with round corners that a text lies on }
  TTextCard = class(TOfficeSurface)
  private
    FEditor: TCodeEditor;
  protected
    procedure AdjustClientRect(var Rect: TRect); override;
    procedure DrawBack(ACanvas: TVectorCanvas); override;
  public
    constructor Create(AOwner: TComponent); override;
    property Editor: TCodeEditor read FEditor;
  end;

  TTextPage = class(TDocumentPage)
  private
    FCard: TTextCard;
    function GetEditor: TCodeEditor;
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
    procedure SetUpDialog(Dialog: TSaveDialog; const Name: string); override;
    function PlainName(const Name: string): string; override;
    function CanUndo: Boolean; override;
    function CanRedo: Boolean; override;
    procedure Undo; override;
    procedure Redo; override;
    property Editor: TCodeEditor read GetEditor;
  end;

  { A plain text has no menus of its own. }
  TTextCommands = class(TOfficeCommands)
  public
    constructor CreateIn(AEditor: TOfficeEditor); override;
    class function PageClass: TDocumentPageClass; override;
    class function Masks: string; override;
    procedure ShowPage(APage: TDocumentPage); override;
    function ToolSet: string; override;
    function Space: TRect; override;
  end;

  { Plain texts as a component. See TOfficeEditor. }
  TOfficeText = class(TOfficeEditor)
  private
    function GetEditor: TCodeEditor;
  protected
    procedure Loaded; override;
  public
    constructor Create(AOwner: TComponent); override;
    { The text in front, or nil }
    property Editor: TCodeEditor read GetEditor;
  end;

{ The same dialog for Markdown and all other texts }
procedure SetUpTextDialog(Dialog: TSaveDialog; const Name: string);
{ The extension stays where the dialog does not add it. }
function PlainTextName(const Name: string): string;

implementation

const
  TextExtensions: array[0..11] of string = ('.md', '.markdown', '.txt', '.json', '.csv',
    '.tsv', '.html', '.htm', '.xml', '.yml', '.yaml', '.log');

procedure SetUpTextDialog(Dialog: TSaveDialog; const Name: string);
begin
  Dialog.Filter := '마크다운|*.md|텍스트|*.txt|모든 파일|*.*';
  Dialog.DefaultExt := 'md';
  if SameText(ExtractFileExt(Name), '.txt') then
    Dialog.FilterIndex := 2
  else if (Name <> '') and not SameText(ExtractFileExt(Name), '.md') then
    Dialog.FilterIndex := 3;
end;

function PlainTextName(const Name: string): string;
begin
  Result := Name;
  if SameText(ExtractFileExt(Name), '.txt') or SameText(ExtractFileExt(Name), '.md') then
    Result := ChangeFileExt(Name, '');
end;

{ TTextCard }

constructor TTextCard.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FEditor := TCodeEditor.Create(Self);
  FEditor.Parent := Self;
  FEditor.Align := alClient;
  FEditor.RightMargin := 0;
end;

procedure TTextCard.AdjustClientRect(var Rect: TRect);
begin
  inherited AdjustClientRect(Rect);
  InflateRect(Rect, -1, -1);
end;

procedure TTextCard.DrawBack(ACanvas: TVectorCanvas);
begin
  { The numbers of the lines stand at the edge, so that it has no round corners. }
  DrawBox(ACanvas, 0, 0, Width, Height, 0, UiSurface, UiBorder);
end;

{ TTextPage }

procedure TTextPage.MakeView;
begin
  FCard := TTextCard.Create(Self);
  FCard.Parent := Self;
  FCard.Align := alClient;
  Editor.OnChange := StateChanged;
end;

procedure TTextPage.Silence;
begin
  Editor.OnChange := nil;
end;

function TTextPage.GetEditor: TCodeEditor;
begin
  Result := FCard.Editor;
end;

function TTextPage.GetControl: TWinControl;
begin
  Result := Editor;
end;

function TTextPage.GetModified: Boolean;
begin
  Result := Editor.Modified;
end;

procedure TTextPage.DoLoad(const AFileName, Password: string);
begin
  Editor.LoadFromFile(AFileName);
end;

procedure TTextPage.DoSave(const AFileName: string);
begin
  Editor.SaveToFile(AFileName);
end;

class function TTextPage.Kind: string;
begin
  Result := 'text';
end;

class function TTextPage.Reads(const AFileName: string): Boolean;
var
  Known: string;
begin
  Result := False;
  for Known in TextExtensions do
    if SameText(ExtractFileExt(AFileName), Known) then Exit(True);
end;

procedure TTextPage.SetUpDialog(Dialog: TSaveDialog; const Name: string);
begin
  SetUpTextDialog(Dialog, Name);
end;

function TTextPage.PlainName(const Name: string): string;
begin
  Result := PlainTextName(Name);
end;

function TTextPage.CanUndo: Boolean;
begin
  Result := Editor.CanUndo;
end;

function TTextPage.CanRedo: Boolean;
begin
  Result := Editor.CanRedo;
end;

procedure TTextPage.Undo;
begin
  Editor.Undo;
end;

procedure TTextPage.Redo;
begin
  Editor.Redo;
end;

{ TTextCommands }

constructor TTextCommands.CreateIn(AEditor: TOfficeEditor);
begin
  inherited CreateIn(AEditor);
  AEditor.Ribbon.BeginTools('text');
end;

class function TTextCommands.PageClass: TDocumentPageClass;
begin
  Result := TTextPage;
end;

class function TTextCommands.Masks: string;
begin
  Result := '*.txt;*.json;*.csv;*.tsv;*.xml;*.yml;*.yaml;*.log';
end;

procedure TTextCommands.ShowPage(APage: TDocumentPage);
begin
end;

{ The only tool is the helper. Without it there is no row for tools. }
function TTextCommands.ToolSet: string;
begin
  Result := '';
  if (Host.Ribbon.AiItem <> nil) and Host.Ribbon.AiItem.Visible then
    Result := 'text';
end;

{ The text takes the whole window. }
function TTextCommands.Space: TRect;
begin
  Result := Rect(0, 0, 0, 0);
end;

{ TOfficeText }

constructor TOfficeText.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  AddFormat(TTextCommands);
end;

procedure TOfficeText.Loaded;
begin
  inherited Loaded;
  { In a program with several formats, new texts are Markdown, so that there is no item for it. }
  if not (csDesigning in ComponentState) and OneDocument and (PageCount = 0) then
  begin
    NewDocument;
    TakeKeys;
  end;
end;

function TOfficeText.GetEditor: TCodeEditor;
begin
  Result := nil;
  if Page <> nil then
    Result := TTextPage(Page).Editor;
end;

end.
