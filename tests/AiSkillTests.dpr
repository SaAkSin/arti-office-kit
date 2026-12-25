{ Tests of what a model can do in each kind of document. No model is asked: the tests call the
  tools themselves. Build with VCL_HEADLESS defined; see run.sh. }
program AiSkillTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Vcl.Backend, Vcl.Backend.Headless, Vcl.Forms, Vcl.Controls, TimerPump,
  Office.Json, Office.Ai.Types, Office.Ai.Loop, Office.Ai.Editor, Office.Ai.MindMaps,
  Office.Ai.Diagrams, Office.Ai.Markdown, Office.Ai.Sheets, Office.Ai.Words, Office.Ai.Hwps,
  Office.Ai.Slides, Office.Ai.Epubs, Office.Ai.Boards, Office.Ai.Images, Office.Ai.Htmls,
  Office.Ai.Pdfs, Office.MindMapView, Office.DiagramView, Office.MarkdownView, Office.SheetView,
  Office.WordView, Office.HwpView, Office.SlideView, Office.EpubView, Office.BoardView,
  Office.ImageView, Office.HtmlView, Office.PdfView, Office.Image.Bitmap, Office.Pdf.Document,
  Office.Pdf.Notes, Office.Board.Model;

type
  TOpened = class
  public
    Language: string;
    Chapters, Pages: Integer;
    procedure Translate(Sender: TObject; const ALanguage: string; const List: TAiNumbers);
    procedure ReadPages(Sender: TObject; const List: TIntegers);
    function Reading(Page: Integer): string;
  end;

var
  Checks, Failures: Integer;
  Form: TForm;
  Folder: string;
  Opened: TOpened;

procedure TOpened.Translate(Sender: TObject; const ALanguage: string; const List: TAiNumbers);
begin
  Language := ALanguage;
  Chapters := Length(List);
end;

procedure TOpened.ReadPages(Sender: TObject; const List: TIntegers);
begin
  Pages := Length(List) + 1;
end;

function TOpened.Reading(Page: Integer): string;
begin
  Result := '';
end;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Checks);
  if Condition then Exit;
  Inc(Failures);
  WriteLn('FAILED ', What);
end;

procedure Has(const Part, Text, What: string);
begin
  Check((Part = '') or (Pos(Part, Text) > 0), Format('%s: no "%s" in "%s"', [What, Part, Copy(Text, 1, 1500)]));
end;

procedure HasNot(const Part, Text, What: string);
begin
  Check(Pos(Part, Text) = 0, Format('%s: "%s" in "%s"', [What, Part, Copy(Text, 1, 1500)]));
end;

function Use(Skill: TAiSkill; const Tool, Input: string): TAiToolAnswer;
var
  Call: TAiCall;
begin
  Call := TAiCall.Create('1', Tool, TJson.Parse(Input));
  try
    Result := Skill.Run(Call);
  finally
    Call.Free;
  end;
end;

{ A tool that must have changed the document }
procedure Change(Skill: TAiSkill; const Tool, Input: string);
var
  Answer: TAiToolAnswer;
begin
  Answer := Use(Skill, Tool, Input);
  Check(Answer.HasChanged and not Answer.IsError, Tool + ' ' + Copy(Input, 1, 120) + ': ' +
    Copy(Answer.Output, 1, 600));
end;

procedure Refused(Skill: TAiSkill; const Tool, Input, Why: string);
var
  Answer: TAiToolAnswer;
begin
  Answer := Use(Skill, Tool, Input);
  Check(not Answer.HasChanged and Answer.IsError, Tool + ' is refused: ' + Copy(Input, 1, 120));
  Has(Why, Answer.Output, 'why it is refused');
end;

{ The schemas and the prompt can be sent, and a tool that is not there does no harm. }
procedure CheckSkill(Skill: TAiEditorSkill; const Name: string);
var
  I: Integer;
  Schema: TJson;
begin
  Check(Length(Skill.Prompt) > 400, Name + ' has rules');
  for I := 0 to Skill.Tools.Count - 1 do
  begin
    Schema := TJson.Parse(Skill.Tools[I].Schema.ToText);
    Check((Schema.Kind = jkObject) and (Schema.Find('type') <> nil) and
      (Schema.Find('properties') <> nil), Name + ': ' + Skill.Tools[I].Name + ' has a schema');
    Schema.Free;
  end;
  Refused(Skill, 'no_such_tool', '{}', 'no tool');
  Check(not Skill.CanTakeBack, Name + ' has nothing to take back');
end;

{ What the model gets to know, but not what is selected in a workbook }
function Shot(Skill: TAiEditorSkill): string;
begin
  Result := Skill.Context;
  if Skill is TSheetSkill then
    Delete(Result, 1, Pos('<first_rows>', Result));
end;

{ Several calls of one request go back at once. }
procedure CheckTakeBack(Skill: TAiEditorSkill; const Name, Tool: string;
  const Inputs: array of string);
var
  Before: string;
  Input: string;
begin
  Before := Shot(Skill);
  Skill.BeginChanges;
  for Input in Inputs do
    Change(Skill, Tool, Input);
  Skill.EndChanges;
  Check(Shot(Skill) <> Before, Name + ' is another one');
  Check(Skill.CanTakeBack, Name + ' can go back');
  if Skill.CanTakeBack then
    Skill.TakeBack;
  Check(Shot(Skill) = Before, Name + ' is as it was');
  if Shot(Skill) <> Before then
    WriteLn(Before, #10'---'#10, Shot(Skill));
  Check(not Skill.CanTakeBack, Name + ' goes back once');
end;

procedure Place(View: TControl);
begin
  View.Parent := Form;
  View.Align := alClient;
end;

{ Mind maps }

procedure TestMindMap;
var
  View: TMindMapView;
  Skill: TMindMapSkill;
  Answer: TAiToolAnswer;
  First: string;
begin
  View := TMindMapView.Create(Form);
  Place(View);
  View.NewMap('시트 1', '중심 주제');
  Skill := TMindMapSkill.Create(View);
  CheckSkill(Skill, 'a map');
  Change(Skill, 'write_map', '{"outline":"# 여행\n\n- 제주\n  - 항공권 [급함]\n    > 두 장\n' +
    '  - 숙소"}');
  Answer := Use(Skill, 'read_map', '{}');
  Has('제주', Answer.Output, 'the outline');
  Has('항공권', Answer.Output, 'the outline');
  Has('급함', Answer.Output, 'the outline');
  First := Copy(Answer.Output, Pos('제주', Answer.Output), 200);
  First := Copy(First, Pos('{#', First) + 2, 100);
  First := Copy(First, 1, Pos('}', First) - 1);
  CheckTakeBack(Skill, 'the map', 'edit_map', [
    '{"edits":[{"op":"add","parentId":"' + First + '","title":"준비물","ref":"r"},' +
      '{"op":"add","parentId":"r","title":"우산"}]}',
    '{"edits":[{"op":"set_title","id":"' + First + '","title":"부산"},{"op":"set_format","id":"' +
      First + '","bold":true,"fill":"#ff0000"}]}',
    '{"edits":[{"op":"set_note","id":"' + First + '","note":"메모"}]}']);
  Refused(Skill, 'edit_map', '{"edits":[{"op":"set_title","id":"nope","title":"a"}]}', 'nope');
  Refused(Skill, 'edit_map', '{"edits":[]}', 'edits');
  CheckTakeBack(Skill, 'the sheets', 'write_map', ['{"outline":"# 하나\n\n- 가\n  - 나\n\n' +
    '# 둘\n\n- 다"}']);
  Skill.Free;
  View.Free;
end;

procedure TestDiagram;
var
  View: TOfficeDiagramView;
  Skill: TDiagramSkill;
  Answer: TAiToolAnswer;
begin
  View := TOfficeDiagramView.Create(Form);
  Place(View);
  View.NewDiagram('페이지 1');
  Skill := TDiagramSkill.Create(View);
  CheckSkill(Skill, 'a diagram');
  Change(Skill, 'apply_diagram_ops', '{"ops":[{"op":"add_shape","id":"a","label":"시작",' +
    '"x":40,"y":40,"shape":"rounded"},{"op":"add_shape","id":"b","label":"끝","x":40,"y":200},' +
    '{"op":"add_edge","source":"a","target":"b","label":"다음"}]}');
  Answer := Use(Skill, 'read_diagram', '{}');
  Has('시작', Answer.Output, 'the table');
  Has('다음', Answer.Output, 'the table');
  CheckTakeBack(Skill, 'the diagram', 'apply_diagram_ops', [
    '{"ops":[{"op":"update","id":"a","label":"처음","style":"fillColor=#ff0000;","x":100}]}',
    '{"ops":[{"op":"delete","ids":["b"]}]}']);
  Refused(Skill, 'apply_diagram_ops', '{"ops":[{"op":"update","id":"a","label":"x"},' +
    '{"op":"add_edge","source":"a","target":"zz"}]}', 'zz');
  Has('시작', Skill.Context, 'all or nothing');
  Skill.Free;
  View.Free;
end;

procedure WriteText(const Name, Text: string);
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(Name, fmCreate);
  try
    if Text <> '' then
      Stream.WriteBuffer(Text[1], Length(Text));
  finally
    Stream.Free;
  end;
end;

function ReadBytes(const Name: string): string;
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(Name, fmOpenRead);
  try
    SetLength(Result, Stream.Size);
    if Result <> '' then
      Stream.ReadBuffer(Result[1], Length(Result));
  finally
    Stream.Free;
  end;
end;

procedure TestMarkdown;
const
  Source = '---'#10'title: 글'#10'---'#10#10'# 제목'#10#10'첫  문단 *강조*.'#10#10#10 +
    '* 하나'#10'* 둘'#10#10'{{이름}} 끝.'#10;
var
  View: TOfficeMarkdownView;
  Skill: TMarkdownSkill;
  Answer: TAiToolAnswer;
  Name: string;
begin
  Name := Folder + 'a.md';
  WriteText(Name, Source);
  View := TOfficeMarkdownView.Create(Form);
  Place(View);
  View.LoadFromFile(Name);
  Skill := TMarkdownSkill.Create(View);
  CheckSkill(Skill, 'Markdown');
  Answer := Use(Skill, 'read_blocks', '{"startIndex":0,"endIndex":3}');
  Has('첫  문단 *강조*', Answer.Output, 'a block as it is');
  Change(Skill, 'apply_ops', '{"ops":[{"op":"replace_text","find":"첫  문단","replace":' +
    '"둘째 문단"},{"op":"insert","after":1,"markdown":"새 문단"}]}');
  View.SaveToFile(Name);
  Has('둘째 문단 *강조*.', ReadBytes(Name), 'the change');
  Has(#10#10'새 문단'#10#10, ReadBytes(Name), 'the new one');
  Has('* 하나'#10'* 둘'#10, ReadBytes(Name), 'what nobody has changed');
  View.Editor.Undo;
  View.SaveToFile(Name);
  Check(ReadBytes(Name) = Source, 'one step back: ' + ReadBytes(Name));
  CheckTakeBack(Skill, 'the text', 'apply_ops', [
    '{"ops":[{"op":"delete","first":1}]}',
    '{"ops":[{"op":"move","first":1,"after":-1}]}',
    '{"ops":[{"op":"set_frontmatter","text":"title: 다른 글"}]}']);
  Refused(Skill, 'apply_ops', '{"ops":[{"op":"replace_text","find":"없음","replace":"x"}]}', '');
  Skill.Free;
  View.Free;
end;

procedure TestSheet;
var
  View: TSheetView;
  Skill: TSheetSkill;
  Answer: TAiToolAnswer;
begin
  View := TSheetView.Create(Form);
  Place(View);
  View.NewBook;
  Skill := TSheetSkill.Create(View);
  CheckSkill(Skill, 'a workbook');
  Change(Skill, 'apply_operations', '{"operations":[{"op":"set_cells","range":"A1","values":' +
    '[["품목","수량"],["사과",3],["배",4],["합계","=SUM(B2:B3)"],["''007",null]]},' +
    '{"op":"set_format","range":"A1:B1","bold":true,"fill":"#ddeeff"}]}');
  Answer := Use(Skill, 'read_range', '{"range":"A1:B5"}');
  Has('7', Answer.Output, 'the sum');
  Has('007', Answer.Output, 'text stays text');
  Answer := Use(Skill, 'read_range', '{"range":"A1:B5","formulas":true}');
  Has('=SUM(B2:B3)', Answer.Output, 'the formula');
  Answer := Use(Skill, 'find_cells', '{"text":"사과"}');
  Has('A2', Answer.Output, 'where it is');
  CheckTakeBack(Skill, 'the workbook', 'apply_operations', [
    '{"operations":[{"op":"insert_rows","at":2,"count":2},{"op":"set_cells","range":"A2",' +
      '"values":[["감",1],["귤",2]]}]}',
    '{"operations":[{"op":"sort","range":"A1:B5","column":"B","descending":true,"heading":true}]}',
    '{"operations":[{"op":"add_sheet","name":"둘째"}]}']);
  Refused(Skill, 'apply_operations', '{"operations":[{"op":"set_cells","range":"1A",' +
    '"values":[["x"]]}]}', '1A');
  Skill.Free;
  View.Free;
end;

{ Documents of paragraphs, which have the same tools }
procedure TestTexts(Skill: TAiEditorSkill; const Name: string);
var
  Answer: TAiToolAnswer;
begin
  CheckSkill(Skill, Name);
  Change(Skill, 'apply_ops', '{"ops":[{"op":"insert","after":-1,"markdown":"# 보고\n\n첫 문단 ' +
    '**굵게** 끝.\n\n- 하나\n- 둘\n\n| 가 | 나 |\n| --- | --- |\n| 1 | 2 |\n\n마지막."}]}');
  Answer := Use(Skill, 'read_paragraphs', '{"first":0}');
  Has('[0]', Answer.Output, Name + ' has numbers');
  Has('보고', Answer.Output, Name + ' has the heading');
  Has('첫 문단 굵게 끝.', Answer.Output, Name + ' has no signs');
  Has('마지막.', Answer.Output, Name + ' has the end');
  Answer := Use(Skill, 'find_text', '{"text":"굵게"}');
  Has('[1]', Answer.Output, Name + ': where it is');
  CheckTakeBack(Skill, Name, 'apply_ops', [
    '{"ops":[{"op":"replace_text","find":"첫 문단","replace":"처음 문단"},{"op":"set_text",' +
      '"first":0,"text":"결과"}]}',
    '{"ops":[{"op":"format_text","first":1,"find":"굵게","color":"#ff0000","size":15},' +
      '{"op":"format_paragraphs","first":1,"align":"center"}]}',
    '{"ops":[{"op":"insert","before":1,"markdown":"새 문단"},{"op":"delete","first":2}]}',
    '{"ops":[{"op":"insert","after":0,"markdown":"둘\n\n셋"},{"op":"set_style","first":1,' +
      '"style":"heading2"}]}']);
  { Numbers are those from before the call. }
  Change(Skill, 'apply_ops', '{"ops":[{"op":"insert","after":0,"markdown":"끼운 문단"},' +
    '{"op":"replace_text","first":1,"find":"굵게","replace":"굵은 글"}]}');
  Answer := Use(Skill, 'read_paragraphs', '{"first":0,"last":2}');
  Has('[1] 끼운 문단', Answer.Output, Name + ': the new one');
  Has('첫 문단 굵은 글 끝.', Answer.Output, Name + ': the old number');
  Refused(Skill, 'apply_ops', '{"ops":[{"op":"set_text","first":900,"text":"x"}]}', '900');
end;

procedure TestWord;
var
  View: TWordView;
  Skill: TWordSkill;
  Before: string;
begin
  View := TWordView.Create(Form);
  Place(View);
  View.NewDocument;
  Skill := TWordSkill.Create(View);
  TestTexts(Skill, 'a Word document');
  View.SaveToFile(Folder + 'a.docx');
  View.LoadFromFile(Folder + 'a.docx');
  View.SaveToFile(Folder + 'a.docx');
  Before := ReadBytes(Folder + 'a.docx');
  Skill.BeginChanges;
  Change(Skill, 'apply_ops', '{"ops":[{"op":"set_text","first":0,"text":"다른 제목"}]}');
  Skill.EndChanges;
  Skill.TakeBack;
  View.SaveToFile(Folder + 'b.docx');
  Check(ReadBytes(Folder + 'b.docx') = Before, 'the Word file has the same bytes');
  Check(not HasHiddenParts(View.Document.Package), 'nothing is hidden');
  Skill.Free;
  View.Free;
end;

procedure TestHwp;
var
  View: THwpView;
  Skill: THwpSkill;
  Before: string;
  Kind: string;
begin
  View := THwpView.Create(Form);
  Place(View);
  View.NewDocument;
  Skill := THwpSkill.Create(View);
  TestTexts(Skill, 'a Hangul document');
  for Kind in TStringArray.Create('hwpx', 'hwp') do
  begin
    View.SaveToFile(Folder + 'a.' + Kind);
    View.LoadFromFile(Folder + 'a.' + Kind);
    View.SaveToFile(Folder + 'a.' + Kind);
    Before := ReadBytes(Folder + 'a.' + Kind);
    Skill.BeginChanges;
    Change(Skill, 'apply_ops', '{"ops":[{"op":"set_text","first":0,"text":"다른 제목"},' +
      '{"op":"format_text","first":1,"bold":true}]}');
    Change(Skill, 'apply_ops', '{"ops":[{"op":"insert","after":0,"markdown":"새 문단"}]}');
    Skill.EndChanges;
    Check(Skill.CanTakeBack, 'the Hangul file can go back');
    if Skill.CanTakeBack then
      Skill.TakeBack;
    View.SaveToFile(Folder + 'b.' + Kind);
    Check(ReadBytes(Folder + 'b.' + Kind) = Before, 'the ' + Kind + ' file has the same bytes');
  end;
  Check(not HasHiddenMemos(View.Document), 'nothing is hidden');
  Skill.Free;
  View.Free;
end;

procedure TestSlides;
var
  View: TSlideView;
  Skill: TSlideSkill;
  Answer: TAiToolAnswer;
  Id: string;
begin
  View := TSlideView.Create(Form);
  Place(View);
  View.NewDocument;
  Skill := TSlideSkill.Create(View);
  CheckSkill(Skill, 'a presentation');
  Change(Skill, 'apply_ops', '{"ops":[{"op":"add_slide","title":"분기 실적","body":' +
    '["매출이 늘었다","비용은 같다"]}]}');
  Answer := Use(Skill, 'read_slides', '{"first":1,"last":9}');
  Has('분기 실적', Answer.Output, 'the title');
  Has('매출이 늘었다\n비용은 같다', Answer.Output, 'the points');
  Answer := Use(Skill, 'apply_ops', '{"ops":[{"op":"add_shape","shape":"roundRect","x":100,' +
    '"y":300,"width":200,"height":80,"text":"상자","fill":"#4338ca"}]}');
  Id := Copy(Answer.Output, Pos('id ', Answer.Output) + 3, 6);
  Id := IntToStr(StrToIntDef(Trim(Id), 0));
  if Id = '0' then
    Id := IntToStr(View.Document[View.Document.Current].Items.Count);
  Has('| shape roundRect | 100, 300, 200 x 80 | fill #4338CA', Skill.Context, 'the shape');
  CheckTakeBack(Skill, 'the presentation', 'apply_ops', [
    '{"ops":[{"op":"add_table","x":50,"y":50,"width":400,"height":100,"rows":[["가","나"],' +
      '["1","2"]]}]}',
    '{"ops":[{"op":"replace_text","find":"매출","replace":"수입"},{"op":"set_background",' +
      '"color":"#ffeedd"}]}',
    '{"ops":[{"op":"duplicate_slide"},{"op":"move_slide","slide":1,"to":2}]}',
    '{"ops":[{"op":"delete_slide","slide":1}]}']);
  Change(Skill, 'apply_ops', '{"ops":[{"op":"add_table","x":50,"y":50,"width":400,' +
    '"height":100,"rows":[["가","나"],["1","2"]]}]}');
  Has('row 2: | 1 | 2', Skill.Context, 'the table');
  Refused(Skill, 'apply_ops', '{"ops":[{"op":"set_text","id":"9999","text":"x"}]}', '9999');
  Refused(Skill, 'read_slides', '{"first":40}', '40');
  Skill.Free;
  View.Free;
end;

procedure TestEpub;
var
  View: TEpubView;
  Skill: TEpubSkill;
  Answer: TAiToolAnswer;
begin
  View := TEpubView.Create(Form);
  Place(View);
  View.NewDocument;
  Skill := TEpubSkill.Create(View);
  Skill.OnTranslate := Opened.Translate;
  CheckSkill(Skill, 'a book');
  Answer := Use(Skill, 'read_book', '{}');
  Has('1. ', Answer.Output, 'the chapters');
  Change(Skill, 'edit_blocks', '{"ops":[{"op":"replace","chapter":1,"block":1,"text":"첫 ' +
    '<b>장</b>"},{"op":"insert_after","chapter":1,"block":1,"text":"둘째"},' +
    '{"op":"insert_after","chapter":1,"block":1,"text":"셋째 &amp; 끝"}]}');
  Answer := Use(Skill, 'read_chapter', '{"chapter":1}');
  Has('1 h1| 첫 <b>장</b>'#10'2 h1| 둘째'#10'3 h1| 셋째 &amp; 끝', Answer.Output, 'the blocks');
  Answer := Use(Skill, 'find_text', '{"query":"셋째"}');
  Has('chapter 1, block 3', Answer.Output, 'where it is');
  Skill.BeginChanges;
  Change(Skill, 'edit_blocks', '{"ops":[{"op":"delete","chapter":1,"block":2}]}');
  Change(Skill, 'edit_blocks', '{"ops":[{"op":"replace","chapter":1,"block":1,"text":"x"}]}');
  Skill.EndChanges;
  Check(Skill.CanTakeBack, 'the book can go back');
  if Skill.CanTakeBack then
    Skill.TakeBack;
  Check(Use(Skill, 'read_chapter', '{"chapter":1}').Output =
    Use(Skill, 'read_chapter', '{"chapter":1,"from":1}').Output, 'the same twice');
  Has('1 h1| 첫 <b>장</b>'#10'2 h1| 둘째'#10, Use(Skill, 'read_chapter', '{"chapter":1}').Output,
    'the book is as it was');
  Refused(Skill, 'edit_blocks', '{"ops":[{"op":"replace","chapter":1,"block":1,"text":"y"},' +
    '{"op":"replace","chapter":1,"block":2,"text":"a <x9/>"}]}', '2:');
  Has('첫 <b>장</b>', Use(Skill, 'read_chapter', '{"chapter":1}').Output, 'all or nothing');
  Answer := Use(Skill, 'start_book_translation', '{"lang":"en","chapters":[1]}');
  Check((Opened.Language = 'en') and (Opened.Chapters = 1) and not Answer.HasChanged,
    'the window opens');
  Skill.Free;
  View.Free;
end;

procedure TestBoard;
var
  View: TBoardView;
  Skill: TBoardSkill;
  Answer: TAiToolAnswer;
begin
  View := TBoardView.Create(Form);
  Place(View);
  View.NewBoard;
  Skill := TBoardSkill.Create(View);
  CheckSkill(Skill, 'a board');
  Has('(empty)', Skill.Context, 'an empty board');
  Check(Length(Skill.Pictures) = 0, 'no picture of nothing');
  Change(Skill, 'edit_board', '{"ops":[{"op":"add","id":"a","kind":"sticky","text":"생각",' +
    '"x":0,"y":0},{"op":"add","id":"b","kind":"shape","shape":"diamond","text":"결정",' +
    '"near":{"targetId":"a","side":"right"}},{"op":"add","kind":"connector","from":"a",' +
    '"to":"b","text":"그래서"}]}');
  Has('a | sticky | 0,0', Skill.Context, 'the note');
  Has('shape=diamond "결정"', Skill.Context, 'the shape');
  Has('a -> b "그래서"', Skill.Context, 'the connector');
  Check(Length(Skill.Pictures) = 1, 'a picture of the page');
  CheckTakeBack(Skill, 'the board', 'edit_board', [
    '{"ops":[{"op":"update","id":"a","text":"다른 생각","color":"#CCF0D2"}]}',
    '{"ops":[{"op":"add","kind":"table","props":{"rows":2,"cols":2,"data":[["가","나"],' +
      '["1","2"]]}},{"op":"delete","id":"b"}]}']);
  Refused(Skill, 'edit_board', '{"ops":[{"op":"update","id":"zz","text":"x"}]}', 'zz');
  CheckTakeBack(Skill, 'the layout', 'apply_template', ['{"template":{"schemaVersion":1,' +
    '"target":"current_page","pages":[{"key":"p","blocks":[{"type":"stack","key":"s",' +
    '"direction":"vertical","children":[{"type":"title","key":"t","text":"제목"},' +
    '{"type":"sticky","key":"n","text":"메모"}]}]}]}}']);
  Answer := Use(Skill, 'read_board', '{"page":"1"}');
  Has('생각', Answer.Output, 'by the number of the page');
  Refused(Skill, 'read_board', '{"page":"없음"}', '없음');
  Skill.Free;
  View.Free;
end;

procedure TestImage;
var
  View: TImageView;
  Skill: TImageSkill;
  Picture: TBitmapData;
  X, Y: Integer;
  P: PByte;
  Images: TAiImages;
begin
  Picture := NewBitmap(2400, 1200);
  Picture.Own;
  for Y := 0 to 1199 do
  begin
    P := Picture.Row(Y);
    for X := 0 to 2399 do
    begin
      P[X * 4] := X div 10;
      P[X * 4 + 1] := Y div 5;
      P[X * 4 + 2] := 128;
      P[X * 4 + 3] := 255;
    end;
  end;
  View := TImageView.Create(Form);
  Place(View);
  View.LoadFromBitmap(Picture);
  Skill := TImageSkill.Create(View);
  CheckSkill(Skill, 'a picture');
  Images := Skill.Pictures;
  Check((Length(Images) = 1) and (Images[0].Mime = 'image/jpeg') and
    (Length(Images[0].Base64) > 1000), 'the model sees it');
  Has('real size: 2400 x 1200', Skill.Context, 'its size');
  Has('size: 1516 x 758', Skill.Context, 'the size of the copy');
  Skill.BeginChanges;
  Change(Skill, 'edit_image', '{"commands":[{"op":"crop","region":{"x":0,"y":0,"width":758,' +
    '"height":758}},{"op":"text","at":{"x":10,"y":10},"text":"안녕","color":"#ff0000"},' +
    '{"op":"highlight","region":{"x":100,"y":100,"width":200,"height":30}},' +
    '{"op":"mosaic","region":{"x":300,"y":300,"width":100,"height":100}}]}');
  Has('real size: 1200 x 1200', Skill.Context, 'the part');
  Has('text "안녕"', Skill.Context, 'the note');
  Change(Skill, 'edit_image', '{"commands":[{"op":"grayscale"},{"op":"brightnessContrast",' +
    '"brightness":10,"region":{"x":0,"y":0,"width":50,"height":50}},{"op":"rotate",' +
    '"degrees":90}]}');
  Skill.EndChanges;
  Check(Skill.CanTakeBack, 'the picture can go back');
  if Skill.CanTakeBack then
    Skill.TakeBack;
  Has('real size: 2400 x 1200', Skill.Context, 'the picture is as it was');
  Images := Skill.Pictures;
  Refused(Skill, 'edit_image', '{"commands":[{"op":"crop","region":{"x":5000,"y":0,"width":5,' +
    '"height":5}}]}', 'commands[0]');
  View.Apply('[{"op":"crop","x":0,"y":0,"width":100,"height":100}]');
  Refused(Skill, 'edit_image', '{"commands":[{"op":"sepia"}]}', 'another shape');
  Skill.Free;
  View.Free;
end;

procedure TestHtml;
const
  Source = '<!doctype html>'#10'<html><head><style>'#10'p { color: red }'#10'</style></head>' +
    #10'<body>'#10'<h1 id="t">제목</h1>'#10'<p class="a b">글 하나</p>'#10'<p>글 둘</p>'#10 +
    '</body></html>'#10;
var
  View: THtmlView;
  Skill: THtmlSkill;
  Answer: TAiToolAnswer;
  Outline: string;

  function SidOf(const Part: string): string;
  var
    At: Integer;
  begin
    At := Pos(Part, Outline);
    while (At > 0) and (Copy(Outline, At, 4) <> 'sid=') do
      Dec(At);
    Result := Copy(Outline, At + 4, 8);
    Result := Copy(Result, 1, Pos(' ', Result) - 1);
  end;

begin
  WriteText(Folder + 'a.html', Source);
  View := THtmlView.Create(Form);
  Place(View);
  View.LoadFromFile(Folder + 'a.html');
  Skill := THtmlSkill.Create(View);
  CheckSkill(Skill, 'a page');
  Outline := Use(Skill, 'get_outline', '{}').Output;
  Has('h1#t "제목"', Outline, 'the outline');
  Has('p.a.b "글 하나"', Outline, 'the outline');
  Answer := Use(Skill, 'read_source', '{"first":3,"last":3}');
  Has('3| p { color: red }', Answer.Output, 'the source');
  CheckTakeBack(Skill, 'the page', 'apply_ops', [
    '{"ops":[{"op":"str_replace","old":"color: red","new":"color: blue"},{"op":"set_text",' +
      '"sid":' + SidOf('h1#t') + ',"text":"A < B"}]}',
    '{"ops":[{"op":"insert_html","sid":' + SidOf('h1#t') + ',"position":"after","html":' +
      '"<p>새 글</p>"},{"op":"remove","sid":' + SidOf('p.a.b') + '}]}']);
  Check(View.Text = Source, 'the source is as it was');
  Change(Skill, 'apply_ops', '{"ops":[{"op":"set_text","sid":' + SidOf('h1#t') +
    ',"text":"A < B"},{"op":"set_style","sid":' + SidOf('p.a.b') +
    ',"styles":{"color":"green"}},{"op":"set_attr","sid":' + SidOf('p.a.b') +
    ',"name":"title","value":"말"}]}');
  Has('>A &lt; B</h1>', View.Text, 'text is not HTML');
  Has('color: green', View.Text, 'the style');
  Has('title="말"', View.Text, 'the attribute');
  Refused(Skill, 'apply_ops', '{"ops":[{"op":"str_replace","old":"<p","new":"<b"}]}', '2 times');
  Refused(Skill, 'write_page', '{"html":"<p>x</p>"}', 'whole document');
  Change(Skill, 'write_page', '{"html":"<!doctype html><html><body><h1>새 쪽</h1></body></html>"}');
  Has('새 쪽', Skill.Context, 'the new page');
  Check(ShownHtml('<img src="data:image/png;base64,' + StringOfChar('A', 500) + '">') =
    '<img src="data:image/png;base64,[data left out]">', 'no data of pictures');
  Check(HasHiddenHtml('<p data-gx-redact="이름">x</p>') and not HasHiddenHtml(Source), 'marks');
  Skill.Free;
  View.Free;
end;

procedure TestPdf;
var
  View: TPdfView;
  Skill: TPdfSkill;
  Answer: TAiToolAnswer;
begin
  View := TPdfView.Create(Form);
  Place(View);
  View.NewDocument;
  Skill := TPdfSkill.Create(View);
  Skill.OnReadPages := Opened.ReadPages;
  Skill.OnReading := Opened.Reading;
  CheckSkill(Skill, 'a PDF file');
  Change(Skill, 'apply_ops', '{"ops":[{"op":"insert_text","page":1,"x":72,"y":72,"text":' +
    '"Hello wide world","size":14},{"op":"insert_text","page":1,"x":72,"y":200,"text":' +
    '"Second paragraph here"}]}');
  Answer := Use(Skill, 'read_pages', '{"first":1}');
  Has('[Page 1]'#10'Hello wide world', Answer.Output, 'the text');
  Answer := Use(Skill, 'find_text', '{"query":"WIDE"}');
  Has('page 1: ', Answer.Output, 'where it is');
  Change(Skill, 'apply_ops', '{"ops":[{"op":"mark_text","page":1,"text":"wide world","comment":' +
    '"확인"},{"op":"add_note","page":1,"near":"Second","text":"메모"}]}');
  Answer := Use(Skill, 'read_notes', '{}');
  Has('on: wide world', Answer.Output, 'what is marked');
  Has('메모', Answer.Output, 'the note');
  Skill.BeginChanges;
  Change(Skill, 'apply_ops', '{"ops":[{"op":"replace_text","page":1,"find":"wide","replace":' +
    '"small"},{"op":"rewrite_block","page":1,"find":"Second","text":"Another one"}]}');
  Answer := Use(Skill, 'read_pages', '{"first":1}');
  Has('Hello small world', Answer.Output, 'other words');
  Has('Another one', Answer.Output, 'another paragraph');
  Change(Skill, 'apply_ops', '{"ops":[{"op":"insert_blank","before":2},{"op":"rotate_pages",' +
    '"pages":[2],"angle":90},{"op":"set_info","title":"책"}]}');
  Has('2 pages', Skill.Context, 'one more page');
  Skill.EndChanges;
  Check(Skill.CanTakeBack, 'the PDF file can go back');
  if Skill.CanTakeBack then
    Skill.TakeBack;
  Has('has 1 pages', Skill.Context, 'the pages are as they were');
  Answer := Use(Skill, 'read_pages', '{"first":1}');
  Has('Hello wide world', Answer.Output, 'the text is as it was');
  Refused(Skill, 'apply_ops', '{"ops":[{"op":"mark_text","page":1,"text":"nowhere"}]}',
    'nowhere');
  Refused(Skill, 'apply_ops', '{"ops":[{"op":"delete_pages","pages":[1]}]}', 'one page');
  Use(Skill, 'read_scanned_pages', '{"pages":[1]}');
  Check(Opened.Pages = 2, 'the window opens');
  Skill.Free;
  View.Free;
end;

begin
  Application.Initialize;
  Folder := IncludeTrailingPathDelimiter(GetTempDir) + 'arti-office-skills-' +
    IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(Folder);
  Opened := TOpened.Create;
  Form := TForm.CreateNew(nil);
  Form.SetBounds(0, 0, 1000, 700);
  Form.Show;
  TestMindMap;
  TestDiagram;
  TestMarkdown;
  TestSheet;
  TestWord;
  TestHwp;
  TestSlides;
  TestEpub;
  TestBoard;
  TestImage;
  TestHtml;
  TestPdf;
  Form.Free;
  Opened.Free;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
