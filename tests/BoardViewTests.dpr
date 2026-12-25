{ Tests of the page of the whiteboard editor, without a screen: the mouse, the keys, words, pages and
  files. Build with VCL_HEADLESS defined; see run.sh. }
program BoardViewTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Types, System.UITypes, Vcl.Backend, Vcl.Backend.Headless, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Clipbrd, Office.Json, Office.Board.Model, Office.Board.Shapes,
  Office.Board.Session, Office.Board.Templates, Office.BoardView;

var
  Checks, Failures: Integer;
  Form: TForm;
  View: TBoardView;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Checks);
  if Condition then Exit;
  Inc(Failures);
  WriteLn('FAILED ', What);
end;

procedure CheckText(const Expected, Actual, What: string);
begin
  Check(Expected = Actual, Format('%s: expected "%s", got "%s"', [What, Expected, Actual]));
end;

function Widget: THeadlessWidget;
begin
  Result := View.Widget as THeadlessWidget;
end;

function Place(const Id: string): string;
var
  Item: TJson;
begin
  Item := View.Session.Find(Id);
  if Item = nil then Exit('gone');
  Result := Format('%g,%g %gx%g', [NumberOf(Item, 'x'), NumberOf(Item, 'y'),
    NumberOf(Item, 'width'), NumberOf(Item, 'height')]);
end;

function Words(const Id: string): string;
begin
  Result := RichToPlain(View.Session.Find(Id).Find('props').Find('text'));
end;

function CountOf(const Kind: string): Integer;
var
  I: Integer;
  List: TJson;
begin
  Result := 0;
  List := View.Session.Doc.Find('objects');
  for I := 0 to List.Count - 1 do
    if (TextIn(List[I], 'kind') = Kind) and
      (TextIn(List[I], 'pageId') = View.Session.PageId) then
      Inc(Result);
end;

procedure Start;
begin
  View.NewBoard;
  View.SetFocus;
  View.Scale := 1;
  View.Tool := btSelect;
end;

function At(X, Y: Double): TPoint;
begin
  Result := View.ToView(BoardPoint(X, Y));
end;

procedure Drag(X1, Y1, X2, Y2: Double; Shift: TShiftState = []);
var
  P, Q: TPoint;
begin
  P := At(X1, Y1);
  Q := At(X2, Y2);
  Widget.Host.MouseDown(mbLeft, [ssLeft] + Shift, P.X, P.Y);
  Widget.Host.MouseMove([ssLeft] + Shift, (P.X + Q.X) div 2, (P.Y + Q.Y) div 2);
  Widget.Host.MouseMove([ssLeft] + Shift, Q.X, Q.Y);
  Widget.Host.MouseUp(mbLeft, Shift, Q.X, Q.Y);
end;

procedure Click(X, Y: Double; Shift: TShiftState = []);
var
  P: TPoint;
begin
  P := At(X, Y);
  Widget.Host.MouseMove(Shift, P.X, P.Y);
  Widget.Host.MouseDown(mbLeft, [ssLeft] + Shift, P.X, P.Y);
  Widget.Host.MouseUp(mbLeft, Shift, P.X, P.Y);
end;

procedure Press(Key: Word; Shift: TShiftState = []);
begin
  Widget.UserKey(Key, Shift);
end;

function Put(const Kind: string; X, Y, W, H: Double): string;
var
  Step: TJson;
begin
  Step := TJson.CreateObject;
  Step.Put('kind', Kind);
  Step.Put('x', X);
  Step.Put('y', Y);
  Step.Put('width', W);
  Step.Put('height', H);
  Result := View.Session.Add(Step);
end;

procedure TestNotes;
var
  Id: string;
begin
  Start;
  Check(not View.Session.IsModified and (View.Session.PageCount = 1), 'a new board');
  View.Tool := btSticky;
  Click(100, 100);
  Id := View.Session.Selection.CommaText;
  Check(CountOf('sticky') = 1, 'a note where the mouse was');
  Check(View.Editing, 'the user can write at once');
  View.Memo.Text := '첫 메모';
  View.Memo.Modified := True;
  View.EndEdit;
  CheckText('첫 메모', Words(Id), 'the words are in it');
  Check(View.Tool = btSelect, 'the tool is put down');
  Check(View.Session.IsModified, 'the board has changed');
  View.Undo;
  View.Undo;
  Check(CountOf('sticky') = 0, 'both steps can be taken back');
  View.Redo;
  Check(CountOf('sticky') = 1, 'and done again');
end;

procedure TestMouse;
var
  A, B, Line, Old: string;
  Item: TJson;
begin
  Start;
  A := Put('shape', 0, 0, 100, 60);
  B := Put('shape', 300, 0, 100, 60);
  Click(700, 500);
  Check(View.Session.Selection.Count = 0, 'nothing is selected');
  Click(50, 30);
  CheckText(A, View.Session.Selection.CommaText, 'a click selects');
  Click(350, 30, [ssShift]);
  Check(View.Session.Selection.Count = 2, 'another one with Shift');
  Click(700, 500);
  Drag(-20, -20, 420, 90);
  Check(View.Session.Selection.Count = 2, 'a rectangle selects both');
  Click(700, 500);
  Drag(50, 30, 57, 231);
  CheckText('7,201 100x60', Place(A), 'moved');
  View.Undo;
  CheckText('0,0 100x60', Place(A), 'one step');
  Click(50, 30);
  Drag(100, 60, 151, 97);
  CheckText('0,0 151x97', Place(A), 'larger at the corner');
  View.Undo;
  View.Tool := btConnector;
  Drag(100, 30, 300, 30);
  Check(CountOf('connector') = 1, 'a connector');
  Line := View.Session.Selection.CommaText;
  Item := View.Session.Find(Line).Find('props');
  CheckText(A, TextIn(Item.Find('start'), 'objectId'), 'from the first');
  CheckText(B, TextIn(Item.Find('end'), 'objectId'), 'to the second');
  View.Session.Select([B]);
  Press(vkRight);
  Press(vkDown, [ssShift]);
  Old := Place(B);
  Check(Old <> '300,0 100x60', 'the arrow keys move');
  Press(vkDelete);
  CheckText('gone', Place(B), 'deleted');
  View.Undo;
  CheckText(Old, Place(B), 'and back');
  { What is locked stays. }
  View.Session.Select([A]);
  View.Session.ToggleLock;
  Drag(50, 30, 90, 80);
  CheckText('0,0 100x60', Place(A), 'locked');
  View.Session.Select([A]);
  View.Session.DeleteSelected;
  CheckText('0,0 100x60', Place(A), 'and not deleted');
end;

procedure TestPens;
var
  Id: string;
begin
  Start;
  View.Tool := btPen;
  Drag(10, 10, 200, 120);
  Check(CountOf('stroke') = 1, 'a stroke');
  Check(View.Tool = btPen, 'the pen stays in the hand');
  View.Tool := btHighlighter;
  Drag(10, 200, 200, 200);
  Check(CountOf('stroke') = 2, 'one of the highlighter');
  View.Tool := btEraser;
  Drag(100, 150, 100, 260);
  Check(CountOf('stroke') = 1, 'which is erased');
  View.Undo;
  Check(CountOf('stroke') = 2, 'and back');
  View.Tool := btShape;
  View.Shape := 'diamond';
  Click(300, 100);
  Id := View.Session.Selection.CommaText;
  CheckText('202,42 196x116', Place(Id), 'a shape around the place of the click');
  CheckText('diamond', View.StyleOf('shape'), 'of the kind that was chosen');
  Press(vkEscape);
  Press(vkEscape);
  Check(View.Session.Selection.Count = 0, 'Escape lets go');
end;

procedure TestStyles;
var
  A, B, T: string;
begin
  Start;
  A := Put('shape', 0, 0, 100, 60);
  B := Put('shape', 300, 0, 100, 60);
  View.Session.Select([A, B]);
  View.SetStyle('fill', '#FF0000');
  CheckText('#FF0000', View.StyleOf('fill'), 'both have the color');
  View.Session.Select([A]);
  View.SetStyle('fill', '#00FF00');
  View.Session.Select([A, B]);
  CheckText('', View.StyleOf('fill'), 'two colors are none');
  View.EditText(A);
  View.Memo.Text := '굵은 글';
  View.Memo.Modified := True;
  View.EndEdit;
  View.Session.Select([A]);
  View.ToggleMark('bold');
  Check(View.HasMark('bold'), 'bold');
  View.ToggleMark('bold');
  Check(not View.HasMark('bold'), 'and not');
  T := View.AddNote(500, 300, False);
  View.Memo.Text := 'abc';
  View.Memo.Modified := True;
  View.EndEdit;
  View.Session.Select([T]);
  View.SetStyle('fontSize', '48');
  CheckText('48', View.StyleOf('fontSize'), 'larger letters');
  Check(NumberOf(View.Session.Find(T), 'height') >= 48, 'the box grows with them');
end;

procedure TestTables;
var
  Id: string;
  Patch: TJson;
begin
  Start;
  View.AddTable;
  Id := View.Session.Selection.CommaText;
  Check(CountOf('table') = 1, 'a table');
  View.EditText(Id, 1, 1);
  View.Memo.Text := '칸';
  View.Memo.Modified := True;
  View.EndEdit;
  Check(Pos('칸', SearchTextOf(View.Session.Find(Id))) > 0, 'words in a cell');
  Patch := TJson.CreateObject;
  Patch.Put('rows', 5);
  View.Session.ChangeTable(Id, Patch);
  Check(View.Session.Find(Id).Find('props').Find('rowIds').Count = 5, 'more rows');
  Check(Length(View.Session.Search('칸')) = 1, 'it is found');
end;

procedure TestPages;
var
  First: string;
  I: Integer;
begin
  Start;
  First := View.Session.PageId;
  Put('sticky', 0, 0, 100, 100);
  View.Session.AddPage('a4_portrait');
  Check((View.Session.PageCount = 2) and (View.Session.PageIndex = 1), 'a second page');
  CheckText('a4_portrait', TextIn(View.Session.Page, 'format'), 'of paper');
  View.Session.PageId := First;
  View.Session.DuplicatePage;
  Check((View.Session.PageCount = 3) and (CountOf('sticky') = 1), 'a copy with its note');
  View.Session.RenamePage('이름');
  CheckText('이름', View.Session.PageTitle(View.Session.PageIndex), 'its name');
  View.Session.DeletePage;
  Check(View.Session.PageCount = 2, 'deleted');
  View.Undo;
  Check(View.Session.PageCount = 3, 'and back');
  for I := 0 to High(BoardTemplates) do
  begin
    View.Session.ApplyTemplate(BuiltinTemplate(BoardTemplates[I].Id, True));
    Check(View.Session.HasObjects, BoardTemplates[I].Title);
  end;
  Check(View.Session.PageCount = 3 + Length(BoardTemplates), 'a page for each template');
  View.Session.SetGrid('line');
  CheckText('line', View.Session.Grid, 'lines');
end;

procedure TestClipboard;
var
  Id: string;
begin
  Start;
  Id := Put('shape', 0, 0, 100, 60);
  View.CopyToClipboard;
  View.PasteFromClipboard;
  Check(CountOf('shape') = 2, 'a copy');
  Check(View.Session.Selection.CommaText <> Id, 'which is selected');
  View.CutToClipboard;
  Check(CountOf('shape') = 1, 'cut');
  Clipboard.AsText := '밖에서 온 글';
  View.PasteFromClipboard;
  Check(CountOf('sticky') + CountOf('text') = 1, 'a text becomes an object');
  View.Session.SelectAll;
  View.Session.Duplicate;
  View.Session.Group;
  Check(TextIn(View.Session.Find(View.Session.Selection[0]), 'groupId') <> '', 'a group');
  View.Session.Ungroup;
  Check(TextIn(View.Session.Find(View.Session.Selection[0]), 'groupId') = '', 'and none');
end;

procedure TestFiles;
var
  Name: string;
  Before, After: TBytesStream;
  Svg: string;
begin
  Start;
  View.Session.ApplyTemplate(BuiltinTemplate(BoardTemplates[0].Id, False));
  Name := IncludeTrailingPathDelimiter(GetTempDir(False)) + Format('board-%d.whiteboard',
    [GetProcessID]);
  View.SaveToFile(Name);
  Check(not View.Session.IsModified, 'saved');
  Before := TBytesStream.Create;
  After := TBytesStream.Create;
  try
    Before.LoadFromFile(Name);
    View.LoadFromFile(Name);
    Check(View.Session.HasObjects and not View.Session.IsModified, 'opened');
    View.SaveToFile(Name);
    After.LoadFromFile(Name);
    Check((Before.Size = After.Size) and CompareMem(Before.Memory, After.Memory, Before.Size),
      'saving without a change writes the same bytes');
  finally
    Before.Free;
    After.Free;
  end;
  Svg := View.ToSvg;
  Check(Pos('<svg', Svg) > 0, 'as SVG');
  Check(Length(View.ToPng(0)) > 100, 'as PNG');
  Check(Length(View.SelectionToPng) > 100, 'also without a selection');
  DeleteFile(Name);
  try
    View.LoadFromBytes('a.whiteboard', TBytes.Create(1, 2, 3));
    Check(False, 'no board');
  except
    on EBoardError do
      Check(View.Session.HasObjects, 'the old board stays');
  end;
end;

procedure TestView;
var
  Was: TBoardPoint;
  P: TPoint;
begin
  Start;
  Put('shape', 5000, 4000, 100, 60);
  View.ZoomToFit;
  P := At(5050, 4030);
  Check(PtInRect(View.ClientRect, P), 'what is there is seen');
  Was := View.ToBoard(200, 150);
  View.Zoom(2, 200, 150);
  Check((Abs(View.ToBoard(200, 150).X - Was.X) < 0.01) and
    (Abs(View.ToBoard(200, 150).Y - Was.Y) < 0.01), 'the place under the mouse stays');
  View.ShowsMap := not View.ShowsMap;
  Check(Length(View.ToPng(0)) > 100, 'nothing of it is in the picture');
end;

begin
  Application.Initialize;
  Form := TForm.CreateNew(nil);
  Form.SetBounds(0, 0, 1000, 700);
  View := TBoardView.Create(Form);
  View.Parent := Form;
  View.Align := alClient;
  Form.Show;
  TestNotes;
  TestMouse;
  TestPens;
  TestStyles;
  TestTables;
  TestPages;
  TestClipboard;
  TestFiles;
  TestView;
  Form.Free;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
