{ Tests of the editors as components, each on a form of its own as the IDE makes it, without a
  screen. Build with VCL_HEADLESS defined; see run.sh. }
program EditorTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Vcl.Backend, Vcl.Backend.Headless, Vcl.Controls, Vcl.Forms, Vcl.Menus,
  Office.Ui, Office.Ai.Programs, Office.Editor, Office.TextEditor, Office.MindMapEditor,
  Office.MarkdownEditor, Office.DiagramEditor, Office.BoardEditor, Office.ImageEditor,
  Office.HtmlEditor, Office.SheetEditor, Office.WordEditor, Office.HwpEditor, Office.PdfEditor,
  Office.EpubEditor, Office.SlideEditor, Office.Desk, Office.Tabs, Office.Home, Office.Assistant;

type
  { What the IDE makes of a form in its designer }
  TDesigned = class(TComponent)
  public
    procedure Design;
  end;

  TEditorClass = class of TOfficeEditor;

var
  Checks, Failures: Integer;
  Folder: string;

procedure TDesigned.Design;
begin
  SetDesigning(True);
end;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Checks);
  if Condition then Exit;
  Inc(Failures);
  WriteLn('FAILED ', What);
end;

function Screenless: THeadlessBackend;
begin
  Result := Backend as THeadlessBackend;
end;

procedure WriteText(const Name, Text: string);
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(Folder + Name, fmCreate);
  try
    if Text <> '' then
      Stream.WriteBuffer(Text[1], Length(Text));
  finally
    Stream.Free;
  end;
end;

{ A form with these components, as from the file of a form }
function MakeForm(const Components: string; Designs: Boolean = False): TForm;
var
  Text: TStringStream;
  Binary: TMemoryStream;
begin
  Result := TForm.CreateNew(nil);
  if Designs then
    TDesigned(Result).Design;
  Text := TStringStream.Create('object Form: TForm'#10'ClientWidth = 1000'#10 +
    'ClientHeight = 700'#10 + Components + #10'end'#10);
  Binary := TMemoryStream.Create;
  try
    ObjectTextToBinary(Text, Binary);
    Binary.Position := 0;
    Binary.ReadComponent(Result);
  finally
    Text.Free;
    Binary.Free;
  end;
  if not Designs then
    Result.Show;
end;

function EditorOn(Form: TForm): TOfficeEditor;
begin
  Result := Form.FindComponent('Editor') as TOfficeEditor;
end;

procedure TestEach;
const
  Classes: array[0..12] of TEditorClass = (TOfficeText, TOfficeMindMap, TOfficeMarkdown,
    TOfficeDiagram, TOfficeBoard, TOfficeImage, TOfficeHtml, TOfficeSheet, TOfficeWord, TOfficeHwp,
    TOfficePdf, TOfficeEpub, TOfficeSlides);
var
  Each: TEditorClass;
  Form: TForm;
  Editor: TOfficeEditor;
  Name: string;
begin
  for Each in Classes do
  begin
    Name := Each.ClassName;
    Form := MakeForm(Format('object Editor: %s'#10'Align = alClient'#10'end', [Name]));
    Editor := EditorOn(Form);
    Check(Form.Menu = Editor.MenuBar, Name + ' brings its menus');
    Check(not Editor.CloseItem.Visible, Name + ' has one document');
    { A picture comes from the clipboard or from a file. }
    if Each <> TOfficeImage then
    begin
      Check((Editor.PageCount = 1) and Editor.Active, Name + ' starts with a document');
      Check((Editor.Page <> nil) and not Editor.Page.Modified, Name + ' starts with an empty one');
      Check(Editor.Ribbon.Visible and Editor.Stage.Visible, Name + ' shows its tools');
      Check(Editor.SaveItem.Enabled and not Editor.UndoItem.Enabled, Name + ' can be saved');
      Check(Editor.Page.Control.Visible, Name + ' has a control');
      Check((Form.ActiveControl = Editor.Page.Control) or
        Editor.Page.Control.ContainsControl(Form.ActiveControl), Name + ' takes the keys');
    end;
    Check(not Editor.CanOpen('a.unknown'), Name + ' does not open everything');
    Form.Free;

    Form := MakeForm(Format('object Editor: %s'#10'Align = alClient'#10'end', [Name]), True);
    Editor := EditorOn(Form);
    Check((Form.Menu = nil) and (Editor.PageCount = 0), Name + ' waits in the designer');
    Form.Free;
  end;
end;

procedure TestSheet;
var
  Form: TForm;
  Sheet: TOfficeSheet;
  First: TDocumentPage;
begin
  Form := MakeForm('object Editor: TOfficeSheet'#10'Align = alClient'#10'end');
  Sheet := EditorOn(Form) as TOfficeSheet;
  Check(Sheet.View <> nil, 'the cells');
  Sheet.View.BeginEdit('12');
  Sheet.View.EndEdit;
  Check(Sheet.Page.Modified and Sheet.UndoItem.Enabled, 'a number in a cell');
  Screenless.FileAnswer := Folder + 'one.xlsx';
  Sheet.SaveItem.Click;
  Check(FileExists(Folder + 'one.xlsx') and not Sheet.Page.Modified, 'saved');

  { The next document takes its place. }
  Sheet.View.BeginEdit('13');
  Sheet.View.EndEdit;
  First := Sheet.Page;
  Screenless.MessageResult := 1;
  Sheet.NewDocument;
  Check(Sheet.Page = First, 'the user wants to keep the document');
  Screenless.MessageResult := 2;
  Sheet.NewDocument;
  Check((Sheet.PageCount = 1) and (Sheet.Page.FileName = ''), 'another one in its place');
  Screenless.MessageResult := 0;
  Check(Sheet.OpenFile(Folder + 'one.xlsx') and (Sheet.PageCount = 1), 'and the file again');
  Check(Sheet.MayCloseAll, 'nothing to ask');

  Screenless.Messages.Clear;
  WriteText('a.md', '# A');
  Check(not Sheet.OpenFile(Folder + 'a.md'), 'a text is no workbook');
  Check((Screenless.Messages.Count = 1) and (Pos('.xlsx', Screenless.Messages[0]) > 0) and
    (Pos('.docx', Screenless.Messages[0]) = 0), 'and the user hears what is');
  Check(Sheet.Page.FileName = Folder + 'one.xlsx', 'the workbook is still there');
  WriteText('broken.xlsx', 'nothing');
  Check(not Sheet.OpenFile(Folder + 'broken.xlsx') and (Sheet.PageCount = 1) and
    (Sheet.Page.FileName = Folder + 'one.xlsx'), 'also after a file that is broken');
  Form.Free;
end;

{ Two formats of all, with tabs and a start page }
procedure TestSome;
var
  Form: TForm;
  Editor: TOfficeEditor;
  Tabs: TOfficeTabs;
  Home: TOfficeHome;
begin
  Form := TForm.CreateNew(nil);
  Form.SetBounds(0, 0, 1000, 700);
  Tabs := TOfficeTabs.Create(Form);
  Tabs.Parent := Form;
  Tabs.Align := alTop;
  Editor := TOfficeEditor.Create(Form);
  Editor.Parent := Form;
  Editor.Align := alClient;
  Editor.OneDocument := False;
  Editor.AddFormat(TMarkdownCommands);
  Editor.AddFormat(TSheetCommands);
  Home := TOfficeHome.Create(Form);
  Home.Parent := Form;
  Home.Align := alClient;
  Home.Title := 'Two';
  Home.Editor := Editor;
  Tabs.Editor := Editor;
  Form.Menu := Editor.MenuBar;
  Form.Show;
  Check(Home.Visible and not Editor.Visible, 'the start page is in front');
  Check((Home.FindPart('Markdown') <> nil) and (Home.FindPart('스프레드시트') <> nil),
    'with the two formats');
  Check((Home.FindPart('워드') = nil) and (Home.FindPart('PDF') = nil), 'and no others');
  Check(Home.FindPart('설정') = nil, 'nothing for an event that nobody hears');
  Home.FindPart('Markdown').OnClick(Home.FindPart('Markdown'));
  Check(not Home.Visible and Editor.Visible and (Editor.Page is TMarkdownPage), 'a new text');
  Editor.NewItems['sheet'].Click;
  Check((Editor.PageCount = 2) and (Editor.Page is TSheetPage), 'and a workbook next to it');
  Check(Tabs.FindPart(Editor.Page.Title) <> nil, 'each with a tab');
  Check(Editor.CloseItem.Visible, 'that can be closed');
  Editor.Active := False;
  Check(Home.Visible, 'back to the start page');
  Editor.Active := True;
  Editor.CloseItem.Click;
  Editor.CloseItem.Click;
  Check(Home.Visible and (Editor.PageCount = 0), 'which is also there after the last document');
  FreeAndNil(Editor);
  Check((Home.Editor = nil) and (Tabs.Editor = nil), 'they know that the editor is gone');
  Form.Free;
end;

procedure TestAssistant;
const
  Both = 'object Editor: TOfficeDesk'#10'Align = alClient'#10'end'#10 +
    'object Assistant: TOfficeAssistant'#10'Editor = Editor'#10'end';
var
  Form: TForm;
  Desk: TOfficeDesk;
  Assistant: TOfficeAssistant;
  Count: Integer;
begin
  Form := MakeForm(Both);
  Desk := EditorOn(Form) as TOfficeDesk;
  Assistant := Form.FindComponent('Assistant') as TOfficeAssistant;
  Check((Assistant.Hub = nil) and not Assistant['Panel'].Parent.Visible,
    'no helper without a folder');
  Desk.NewDocument('markdown');
  Check(Desk.Page <> nil, 'documents all the same');
  Assistant.Folder := Folder + 'helper';
  Check((Assistant.Hub <> nil) and Assistant['Panel'].Parent.Visible and
    Assistant['Panel'].Enabled, 'and with one');
  Check(not Assistant['Agent'].Visible and not Assistant['Settings'].Visible,
    'without what the program does not have');
  Assistant['Panel'].Click;
  Check(Assistant.Panel.Visible and (Assistant.Panel.Parent = Desk.Stage), 'its panel');
  Form.ActiveControl := Assistant.Panel.Input;
  Desk.UpdateCommands;
  Check(Desk.UndoItem.Enabled, 'its field undoes its own text');
  Assistant['Panel'].Click;
  Check((Form.ActiveControl = Desk.Page.Control) and not Desk.UndoItem.Enabled and
    not Desk.RedoItem.Enabled, 'and the document has the keys after it');
  Assistant['Panel'].Click;
  Count := Desk.MenuBar.Items.Count;
  FreeAndNil(Assistant);
  Check((Desk.MenuBar.Items.Count = Count - 1) and (Desk.Ribbon.AiItem = nil),
    'it takes along what it brought');
  Desk.NewDocument('text');
  Form.Free;

  { The editor goes first. }
  Form := MakeForm(Both);
  Assistant := Form.FindComponent('Assistant') as TOfficeAssistant;
  Assistant.Folder := Folder + 'helper';
  EditorOn(Form).NewDocument('markdown');
  Assistant['Panel'].Click;
  EditorOn(Form).Free;
  Check(Assistant.Editor = nil, 'the helper stays without an editor');
  Form.Free;
end;

procedure RemoveAll(const Path: string);
var
  Found: TSearchRec;
begin
  if FindFirst(Path + '*', faAnyFile, Found) = 0 then
    repeat
      if (Found.Name = '.') or (Found.Name = '..') then Continue;
      if Found.Attr and faDirectory = 0 then
        DeleteFile(Path + Found.Name)
      else
        RemoveAll(Path + Found.Name + '/');
    until FindNext(Found) <> 0;
  FindClose(Found);
  RemoveDir(ExcludeTrailingPathDelimiter(Path));
end;

begin
  Folder := IncludeTrailingPathDelimiter(GetTempDir(False)) +
    Format('arti-editor-tests-%d/', [GetProcessID]);
  ForceDirectories(Folder);
  { No program of the user is started. }
  ProgramFolders := Folder + 'programs';
  RegisterClasses([TOfficeText, TOfficeMindMap, TOfficeMarkdown, TOfficeDiagram, TOfficeBoard,
    TOfficeImage, TOfficeHtml, TOfficeSheet, TOfficeWord, TOfficeHwp, TOfficePdf, TOfficeEpub,
    TOfficeSlides, TOfficeDesk, TOfficeTabs, TOfficeHome, TOfficeAssistant]);
  try
    Application.Initialize;
    TestEach;
    TestSheet;
    TestSome;
    TestAssistant;
  finally
    RemoveAll(Folder);
  end;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
