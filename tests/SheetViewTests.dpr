{ Tests of the page of the spreadsheet editor, without a screen: typing, the mouse, the keys, the
  clipboard, and files. Build with VCL_HEADLESS defined; see run.sh. }
program SheetViewTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Types, System.UITypes, Vcl.Backend, Vcl.Backend.Headless, Vcl.Graphics,
  Vcl.Controls, Vcl.StdCtrls, Vcl.Forms, Vcl.Clipbrd, Vcl.VectorGraphics, Office.Sheet.Refs,
  Office.Sheet.Styles, Office.Sheet.Model, Office.Sheet.Document, Office.Sheet.Picture,
  Office.SheetView;

type
  TProblems = class
    Text: string;
    Changes, Edits: Integer;
    procedure Problem(Sender: TObject; const Message: string);
    procedure Changed(Sender: TObject);
    procedure Edited(Sender: TObject);
  end;

var
  Checks, Failures: Integer;
  Form: TForm;
  View: TSheetView;
  Problems: TProblems;

procedure TProblems.Problem(Sender: TObject; const Message: string);
begin
  Text := Message;
end;

procedure TProblems.Changed(Sender: TObject);
begin
  Inc(Changes);
end;

procedure TProblems.Edited(Sender: TObject);
begin
  Inc(Edits);
end;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Checks);
  if Condition then
    Exit;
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

{ What a cell shows, and what is typed in it }
function Shown(const Name: string): string;
var
  Row, Column: Integer;
begin
  ParseCell(Name, Row, Column);
  Result := View.Document.ShownText(View.SheetIndex, Row, Column);
end;

function Typed(const Name: string): string;
var
  Row, Column: Integer;
begin
  ParseCell(Name, Row, Column);
  Result := View.Document.EditText(View.SheetIndex, Row, Column);
end;

procedure Put(const Name, Text: string);
var
  Row, Column: Integer;
begin
  ParseCell(Name, Row, Column);
  View.Document.SetText(View.SheetIndex, Row, Column, Text);
end;

function Active: string;
begin
  Result := CellName(View.Picture.Row, View.Picture.Column);
end;

function Selected: string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(View.Picture.Areas) do
    Result := Trim(Result + ' ' + AreaName(View.Picture.Areas[I]));
end;

procedure Start;
begin
  View.NewBook;
  View.Scale := 1;
  View.SetFocus;
  Problems.Text := '';
end;

procedure Press(Key: Word; Shift: TShiftState = []);
begin
  if View.Editing then
    (View.Memo.Widget as THeadlessWidget).Host.KeyDown(Key, Shift)
  else
    Widget.Host.KeyDown(Key, Shift);
end;

procedure Enter(const Text: string);
begin
  if View.Editing then
    View.Memo.SelText := Text
  else
    Widget.Host.TextInput(Text);
end;

{ The middle of a cell on the control }
function Middle(const Name: string): TPoint;
var
  Row, Column: Integer;
  R: TRect;
begin
  ParseCell(Name, Row, Column);
  R := View.Picture.CellRect(Row, Column);
  Result := Point((R.Left + R.Right) div 2, (R.Top + R.Bottom) div 2);
end;

procedure Drag(P, Q: TPoint; Shift: TShiftState = []; Button: TMouseButton = mbLeft);
begin
  Widget.Host.MouseDown(Button, [ssLeft] + Shift, P.X, P.Y);
  Widget.Host.MouseMove([ssLeft] + Shift, (P.X + Q.X) div 2, (P.Y + Q.Y) div 2);
  Widget.Host.MouseMove([ssLeft] + Shift, Q.X, Q.Y);
  Widget.Host.MouseUp(Button, Shift, Q.X, Q.Y);
end;

procedure Click(const Name: string; Shift: TShiftState = []);
begin
  Drag(Middle(Name), Middle(Name), Shift);
end;

function Drawn: string;
var
  Canvas: TSvgCanvas;
begin
  Canvas := TSvgCanvas.Create(View.Width, View.Height);
  try
    View.Draw(Canvas);
    Result := Canvas.Content;
  finally
    Canvas.Free;
  end;
end;

procedure TestTyping;
begin
  Start;
  CheckText('A1', Active, 'a new book begins at the first cell');
  Enter('1');
  Check(View.Editing, 'typing opens the cell');
  Enter('2');
  CheckText('12', View.EditorText, 'the letters come after each other');
  Press(vkReturn);
  CheckText('A2', Active, 'Return goes down');
  CheckText('12', Shown('A1'), 'the number is in the cell');
  Enter('30');
  Press(vkTab);
  CheckText('B2', Active, 'Tab goes right');
  Enter('=A1+A2');
  CheckText('2', IntToStr(Length(View.Picture.Frames)), 'the cells that a formula reads get frames');
  Press(vkReturn, [ssShift]);
  CheckText('B1', Active, 'Return with Shift goes up');
  CheckText('42', Shown('B2'), 'the formula is worked out');
  Enter('x');
  Press(vkEscape);
  CheckText('', Shown('B1'), 'Escape takes the text back');
  Check(not View.Editing, 'Escape ends typing');
  Check(View.Focused, 'the sheet has the keyboard again');
  Enter('7');
  Press(vkRight);
  CheckText('C1', Active, 'an arrow leaves a cell that was typed into');
  View.SelectCell(1, 1);
  Press(vkF2);
  CheckText('=A1+A2', View.EditorText, 'F2 shows the formula');
  Press(vkLeft);
  Check(View.Editing, 'an arrow moves the caret after F2');
  Press(vkEscape);
  Press(vkBack);
  CheckText('', View.EditorText, 'Backspace begins with an empty cell');
  Press(vkEscape);
  Press(vkDelete);
  CheckText('', Typed('B2'), 'Delete empties the cell');
  View.Undo;
  CheckText('=A1+A2', Typed('B2'), 'undo');
  View.Redo;
  CheckText('', Typed('B2'), 'redo');

  { A text that cannot be taken }
  View.SelectCell(4, 0);
  Enter('=SUM(');
  Enter('1,,(');
  Press(vkReturn);
  Check(View.Editing, 'a broken formula stays in the editor');
  Check(Problems.Text <> '', 'and there is a reason');
  Press(vkEscape);

  { The same text in several cells }
  View.SelectArea(CellArea(5, 0, 6, 1));
  Enter('x');
  Press(vkReturn, [ssCtrl]);
  CheckText('x', Typed('B7'), 'Return with Control fills the selection');
  CheckText('A6:B7', Selected, 'and leaves it');

  { An input method }
  View.SelectCell(8, 0);
  Widget.Host.TextComposition('하');
  Check(not View.Editing, 'a syllable that is not finished does not open the cell');
  Check(Pos('하', Drawn) > 0, 'but is seen');
  Enter('한');
  CheckText('한', View.EditorText, 'the finished one does');
  Enter('글');
  Press(vkReturn);
  CheckText('한글', Typed('A9'), 'a Korean word');
end;

procedure TestReferences;
begin
  Start;
  Put('A1', '1');
  Put('A2', '2');
  View.SelectCell(3, 2);
  Enter('=');
  Click('A1');
  CheckText('=A1', View.EditorText, 'a click puts a cell into the formula');
  Click('A2');
  CheckText('=A2', View.EditorText, 'the next click takes another one instead');
  Enter('+SUM(');
  Drag(Middle('A1'), Middle('A2'));
  CheckText('=A2+SUM(A1:A2', View.EditorText, 'dragging puts an area into the formula');
  Enter(')');
  Press(vkReturn);
  CheckText('5', Shown('C4'), 'the result');
  View.SelectCell(3, 2);
  Press(vkF2);
  Click('A1');
  CheckText('A1', Active, 'a click behind a finished formula goes to the cell');
  CheckText('=A2+SUM(A1:A2)', Typed('C4'), 'and leaves the formula');
end;

procedure TestSelecting;
var
  R: TRect;
begin
  Start;
  Click('B2');
  CheckText('B2', Selected, 'a click');
  Drag(Middle('B2'), Middle('D5'));
  CheckText('B2:D5', Selected, 'dragging');
  CheckText('B2', Active, 'the active cell is where it began');
  Click('E7', [ssShift]);
  CheckText('B2:E7', Selected, 'Shift goes on from there');
  Click('G3', [ssMeta]);
  CheckText('B2:E7 G3', Selected, 'Command adds a cell');
  Press(vkRight);
  CheckText('H3', Selected, 'an arrow ends that');
  Press(vkDown, [ssShift]);
  Press(vkLeft, [ssShift]);
  CheckText('G3:H4', Selected, 'Shift with arrows');
  Press(vkRight, [ssShift]);
  Press(vkRight, [ssShift]);
  CheckText('H3:I4', Selected, 'and back over the active cell');
  Drag(Point(Middle('C1').X, 10), Point(Middle('D1').X, 10));
  CheckText('C1:D1048576', Selected, 'whole columns');
  Check(View.IsColumn and not View.IsRow, 'which are known as such');
  Drag(Point(10, Middle('A3').Y), Point(10, Middle('A4').Y));
  CheckText('A3:XFD4', Selected, 'whole rows');
  Click('B2');
  Press(vkReturn);
  Click('B2');
  Drag(Middle('B2'), Middle('C3'));
  Press(vkTab);
  CheckText('C2', Active, 'Tab goes through the selection');
  Press(vkTab);
  CheckText('B3', Active, 'row by row');
  Press(vkReturn);
  CheckText('C2', Active, 'Return goes column by column');
  CheckText('B2:C3', Selected, 'the selection stays');
  Check(View.GoToName('d10:f12'), 'a name');
  CheckText('D10:F12', Selected, 'goes to the area');
  Check(not View.GoToName('nothing here'), 'which is no name');
  Press(Ord('A'), [ssMeta]);
  CheckText('A1:XFD1048576', Selected, 'everything');
  { To the ends of the filled cells }
  Put('B2', '1');
  Put('B3', '2');
  Put('B6', '3');
  Click('B2');
  Press(vkDown, [ssMeta]);
  CheckText('B3', Active, 'to the end of the block');
  Press(vkDown, [ssMeta]);
  CheckText('B6', Active, 'to the next block');
  Press(vkUp, [ssMeta, ssShift]);
  CheckText('B3:B6', Selected, 'selecting on the way');
  Press(vkHome, [ssMeta]);
  CheckText('A1', Active, 'to the first cell');
  Press(vkEnd, [ssMeta]);
  CheckText('B6', Active, 'to the last cell');
  Press(vkDown, [ssMeta]);
  CheckText('B1048576', Active, 'to the last row');
  Check(View.Picture.ScrollY > 1000000, 'which is brought into view');
  R := View.Picture.CellRect(MaxSheetRows - 1, 1);
  Check((R.Top > 0) and (R.Bottom <= View.Height), 'entirely');
  Check(Pos('1048576', Drawn) > 0, 'with its number');
end;

procedure TestMouse;
var
  P: TPoint;
  R: TRect;
  Wide: Double;
begin
  Start;
  Put('A1', '1');
  Put('A2', '2');
  View.SelectArea(CellArea(0, 0, 1, 0));
  R := View.Picture.HandleRect;
  P := Point((R.Left + R.Right) div 2, (R.Top + R.Bottom) div 2);
  Drag(P, Middle('A5'));
  CheckText('5', Shown('A5'), 'the small square goes on with a series');
  CheckText('A1:A5', Selected, 'and selects it');
  Put('B1', '=A1*2');
  View.SelectCell(0, 1);
  R := View.Picture.HandleRect;
  P := Point((R.Left + R.Right) div 2, (R.Top + R.Bottom) div 2);
  Widget.Host.MouseDown(mbLeft, [ssLeft], P.X, P.Y);
  Widget.Host.MouseUp(mbLeft, [], P.X, P.Y);
  Widget.Host.MouseDown(mbLeft, [ssLeft, ssDouble], P.X, P.Y);
  Widget.Host.MouseUp(mbLeft, [], P.X, P.Y);
  CheckText('10', Shown('B5'), 'a double click on it goes down beside the cells');

  Wide := View.Sheet.ColumnWidth(2);
  P := Point(View.Picture.EdgeX(3), 10);
  Drag(P, Point(P.X + 40, 10));
  Check(View.Sheet.ColumnWidth(2) > Wide + 4, 'an edge makes a column wider');
  P := Point(10, View.Picture.EdgeY(4));
  Drag(P, Point(10, P.Y + 30));
  Check(View.Sheet.RowHeight(3) > 35, 'and a row higher');
  View.Undo;
  Check(View.Sheet.RowHeight(3) < 35, 'which can be undone');
  Put('D1', 'a text that is much longer than the column');
  P := Point(View.Picture.EdgeX(4), 10);
  Widget.Host.MouseDown(mbLeft, [ssLeft], P.X, P.Y);
  Widget.Host.MouseUp(mbLeft, [], P.X, P.Y);
  Widget.Host.MouseDown(mbLeft, [ssLeft, ssDouble], P.X, P.Y);
  Widget.Host.MouseUp(mbLeft, [], P.X, P.Y);
  Check(View.Sheet.ColumnWidth(3) > 25, 'a double click fits the column');
  P := Middle('B2');
  Widget.Host.MouseDown(mbLeft, [ssLeft], P.X, P.Y);
  Widget.Host.MouseUp(mbLeft, [], P.X, P.Y);
  Widget.Host.MouseDown(mbLeft, [ssLeft, ssDouble], P.X, P.Y);
  Widget.Host.MouseUp(mbLeft, [], P.X, P.Y);
  CheckText('=A2*2', View.EditorText, 'a double click opens a cell');
  Click('A1');
  Check(not View.Editing, 'a click on another one closes it');
  View.SelectArea(CellArea(0, 0, 3, 3));
  Drag(Middle('B2'), Middle('B2'), [], mbRight);
  CheckText('A1:D4', Selected, 'the right button keeps the selection');
  Drag(Middle('F6'), Middle('F6'), [], mbRight);
  CheckText('F6', Selected, 'or takes the cell');
end;

procedure TestClipboard;
begin
  Start;
  Put('A1', '1');
  Put('B1', '=A1+1');
  View.SelectArea(CellArea(0, 0, 0, 1));
  Press(Ord('C'), [ssMeta]);
  CheckText('1'#9'2', StringReplace(Trim(Clipboard.AsText), #13, '', [rfReplaceAll]),
    'the clipboard has what is shown');
  CheckText('1', IntToStr(Length(View.Picture.Frames)), 'a frame around it');
  Click('A3');
  Press(Ord('V'), [ssMeta]);
  CheckText('=A3+1', Typed('B3'), 'formulas come along');
  CheckText('A3:B3', Selected, 'what came is selected');
  Click('A5');
  Press(Ord('V'), [ssMeta]);
  CheckText('=A5+1', Typed('B5'), 'and again');
  View.SelectCell(6, 0);
  View.PasteFromClipboard(pkValues);
  CheckText('2', Typed('B7'), 'values only');
  View.SelectArea(CellArea(0, 0, 0, 1));
  Press(Ord('X'), [ssMeta]);
  Click('D1');
  Press(Ord('V'), [ssMeta]);
  CheckText('', Typed('A1'), 'cut cells leave their place');
  CheckText('=D1+1', Typed('E1'), 'and their references follow');
  Put('F1', '=SUM(D1:E1)+$E$1+E3');
  View.AddSheet;
  View.SheetIndex := 0;
  View.SelectCell(0, 4);
  Press(Ord('X'), [ssMeta]);
  View.SheetIndex := 1;
  View.SelectCell(4, 0);
  Press(Ord('V'), [ssMeta]);
  CheckText('=Sheet1!D1+1', Typed('A5'), 'also on another sheet');
  View.SheetIndex := 0;
  CheckText('=SUM(D1:E1)+Sheet2!$A$5+E3', Typed('F1'), 'and the formulas that read it');
  CheckText('0', IntToStr(Length(View.Picture.Frames)), 'the frame is gone');
  Clipboard.AsText := 'x'#9'y'#10'"a'#10'b"'#9'5';
  Click('A10');
  Press(Ord('V'), [ssMeta]);
  CheckText('y', Typed('B10'), 'a text from elsewhere');
  CheckText('a'#10'b', Typed('A11'), 'with a cell of two lines');
  { A change in between: what was cut is only copied }
  View.SelectArea(CellArea(9, 0, 9, 1));
  Press(Ord('X'), [ssMeta]);
  View.SelectCell(0, 0);
  View.InsertLines(saRow);
  View.SelectCell(20, 0);
  Press(Ord('V'), [ssMeta]);
  CheckText('x', Typed('A21'), 'pasted after a change');
  CheckText('x', Typed('A11'), 'and still there');
end;

procedure TestCommands;
var
  Change: TStyleChange;
  Sums: TSheetSums;
  Row: Integer;
begin
  Start;
  for Row := 1 to 4 do
  begin
    Put('A' + IntToStr(Row + 1), Chr(Ord('d') - Row + 1));
    Put('B' + IntToStr(Row + 1), IntToStr(Row * 10));
  end;
  Put('A1', 'Name');
  Put('B1', 'Count');
  Click('B6');
  View.InsertFunction('SUM');
  CheckText('=SUM(B2:B5)', View.EditorText, 'the sum of the numbers above');
  Press(vkReturn);
  CheckText('100', Shown('B6'), 'its result');
  View.SelectArea(CellArea(1, 1, 4, 1));
  Sums := View.Sums;
  Check((Sums.Filled = 4) and (Sums.Numbers = 4) and (Sums.Sum = 100), 'the sum of the selection');
  View.Undo;
  Click('A2');
  CheckText('A1:B5', AreaName(View.Region), 'the filled cells around');
  View.Sort(False);
  CheckText('Name', Typed('A1'), 'sorting keeps the heading');
  CheckText('a', Typed('A2'), 'and sorts the rest');
  CheckText('40', Typed('B2'), 'whole rows');
  View.Undo;

  View.SelectArea(CellArea(0, 0, 0, 1));
  Change.Clear;
  Change.Fields := [sfBold];
  Change.Bold := True;
  View.SetStyle(Change);
  Check(View.Look.Bold, 'bold letters');
  View.ToggleMerge(True);
  Check(View.IsMerged, 'merged cells');
  CheckText('A1:B1', Selected, 'are selected whole');
  Press(vkDown);
  Press(vkUp);
  CheckText('A1:B1', Selected, 'also when the keys go there');
  View.ToggleMerge(True);
  Check(not View.IsMerged, 'and separate again');
  Problems.Text := '';
  View.SelectArea(CellArea(0, 0, 0, 1));
  View.ToggleMerge(True);
  View.SelectCell(2, 1);
  View.Freeze;
  CheckText('2 1', Format('%d %d', [View.Sheet.State.FrozenRows, View.Sheet.State.FrozenColumns]),
    'rows and columns that stay');
  View.SelectCell(200, 20);
  Check(View.Picture.CellRect(0, 0).Top = SheetHeaderHeight, 'they are seen after scrolling');
  Check(View.Picture.ScrollY > 0, 'while the others move');
  Check(Pos('ame', Drawn) > 0, 'and are drawn');
  Check((Pos('>201<', Drawn) > 0) and (Pos('>1<', Drawn) > 0), 'with their numbers');
  Check(Pos('>50<', Drawn) = 0, 'but without those of the rows between');
  View.Freeze;
  CheckText('0', IntToStr(View.Sheet.State.FrozenRows), 'and not any more');

  View.SelectArea(CellArea(1, 0, 2, 0));
  View.InsertLines(saRow);
  CheckText('d', Typed('A4'), 'two new rows');
  View.DeleteLines(saRow);
  CheckText('d', Typed('A2'), 'and gone');
  View.HideLines(saRow, True);
  View.SelectCell(0, 0);
  Press(vkDown);
  CheckText('A4', Active, 'hidden rows are skipped');
  View.SelectArea(CellArea(0, 0, 3, 0));
  View.HideLines(saRow, False);
  Check(not View.Sheet.RowIsHidden(1), 'and come back');
  View.SelectArea(CellArea(1, 1, 3, 1));
  View.FillDown;
  CheckText('10', Typed('B4'), 'filled with the first row');

  View.SelectCell(0, 0);
  Check(View.Find('c'), 'found');
  CheckText('A3', Active, 'in its cell');
  Check(not View.Find('nowhere'), 'not found');
  View.SelectCell(0, 0);
  CheckText('1', IntToStr(View.ReplaceAll('Name', 'Title')), 'replaced');
  CheckText('Title', Typed('A1'), 'the new text');
end;

procedure TestSheets;
var
  Index: Integer;
begin
  Start;
  Put('A1', '5');
  View.SelectCell(3, 3);
  View.AddSheet;
  CheckText('1', IntToStr(View.SheetIndex), 'a new sheet is shown');
  CheckText('A1', Active, 'from its first cell');
  View.RenameSheet('자료');
  CheckText('자료', View.Sheet.State.Name, 'its name');
  Put('A1', '=Sheet1!A1*2');
  CheckText('10', Shown('A1'), 'which reads the other sheet');
  Problems.Text := '';
  View.RenameSheet('a/b');
  Check(Problems.Text <> '', 'a name that cannot be used');
  View.SheetIndex := 0;
  CheckText('D4', Active, 'the other sheet is where it was left');
  View.MoveSheet(1);
  CheckText('1', IntToStr(View.SheetIndex), 'moved to the right');
  CheckText('자료', View.Document[0].State.Name, 'behind the other one');
  View.HideSheet;
  CheckText('0', IntToStr(View.SheetIndex), 'a hidden sheet is not shown');
  Problems.Text := '';
  View.HideSheet;
  Check(Problems.Text <> '', 'the last one cannot be hidden');
  View.ShowSheet(1);
  CheckText('1', IntToStr(View.SheetIndex), 'shown again');
  View.SheetIndex := 0;
  View.DeleteSheet;
  CheckText('1', IntToStr(View.Document.SheetCount), 'one is left');
  View.Undo;
  CheckText('2', IntToStr(View.Document.SheetCount), 'and it comes back');
  for Index := 1 to 12 do
    View.Undo;
  CheckText('1', IntToStr(View.Document.SheetCount), 'back to the beginning');
  Check(Drawn <> '', 'which can be drawn');
end;

procedure TestFiles;
var
  Name: string;
  Failed: Boolean;
  Data: TStringList;
begin
  Start;
  Name := GetTempDir + 'arti-office-sheet-' + IntToStr(GetProcessID) + '.xlsx';
  Put('B2', '한글');
  View.SelectCell(4, 4);
  Enter('=1+1');
  View.SaveToFile(Name);
  Check(not View.Editing, 'saving takes what is being typed');
  Check(not View.Document.Modified, 'and the book is not changed any more');
  View.NewBook;
  CheckText('', Typed('B2'), 'an empty book');
  View.LoadFromFile(Name);
  CheckText('한글', Typed('B2'), 'the text of the file');
  CheckText('2', Shown('E5'), 'the formula of the file');
  Data := TStringList.Create;
  try
    Data.Text := 'no book';
    Data.SaveToFile(Name);
  finally
    Data.Free;
  end;
  Failed := False;
  try
    View.LoadFromFile(Name);
  except
    Failed := True;
  end;
  Check(Failed, 'something else is refused');
  CheckText('한글', Typed('B2'), 'and the book stays');
  DeleteFile(Name);
  Check(not FileExists(Name + '.part'), 'nothing else is left');
  View.SelectCell(0, 0);
  Enter('=SUM(1,,(');
  Failed := False;
  try
    View.SaveToFile(Name);
  except
    Failed := True;
  end;
  Check(Failed and View.Editing and not FileExists(Name), 'a broken formula stops saving');
  Press(vkEscape);
end;

procedure TestZoom;
begin
  Start;
  View.Scale := 2;
  Check(View.Picture.CellRect(0, 0).Bottom - View.Picture.CellRect(0, 0).Top > 38, 'twice as high');
  Click('C3');
  CheckText('C3', Active, 'the mouse finds the cells');
  View.Scale := 100;
  Check(View.Scale = 4, 'not larger than that');
  View.Scale := 0.01;
  Check(View.Scale = 0.25, 'not smaller than that');
  Check(Drawn <> '', 'drawn small');
  View.Scale := 1;
end;

begin
  Application.Initialize;
  Form := TForm.CreateNew(nil);
  Problems := TProblems.Create;
  try
    Form.SetBounds(0, 0, 900, 600);
    View := TSheetView.Create(Form);
    View.Parent := Form;
    View.SetBounds(0, 0, 900, 600);
    View.OnProblem := Problems.Problem;
    View.OnChange := Problems.Changed;
    View.OnEditText := Problems.Edited;
    Form.Show;
    TestTyping;
    TestReferences;
    TestSelecting;
    TestMouse;
    TestClipboard;
    TestCommands;
    TestSheets;
    TestFiles;
    TestZoom;
    Check((Problems.Changes > 0) and (Problems.Edits > 0), 'the events');
  finally
    Form.Free;
    Problems.Free;
  end;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
