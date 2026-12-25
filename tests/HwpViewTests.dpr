{ Tests of the pages of the HWP editor, without a screen: typing, the mouse, the keys, tables,
  pictures, notes, headers, the clipboard and files. Build with VCL_HEADLESS defined; see run.sh.
  The parameter is the folder of the repository. With a second one, the pages are written there
  as pictures. }
program HwpViewTests;

{$mode delphi}{$H+}

uses
  {$ifdef UNIX} cwstring, {$endif}
  Classes, SysUtils, Types, System.UITypes, Vcl.Backend, Vcl.Backend.Headless, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Clipbrd, Vcl.VectorGraphics, Office.Hwp.Types,
  Office.Hwp.Document, Office.Hwp.Edit, Office.Hwp.Places, Office.HwpView;

const
  Fixtures = 'apps/hwp/tests/fixtures/';

type
  TEvents = class
    Changes, Zooms: Integer;
    Link: string;
    Opened: THwpObject;
    procedure Changed(Sender: TObject);
    procedure Zoomed(Sender: TObject);
    procedure Linked(Sender: TObject; const Address: string);
    procedure ObjectOpened(Sender: TObject; Control: THwpObject);
  end;

var
  Checks, Failures: Integer;
  Form: TForm;
  View: THwpView;
  Events: TEvents;
  Root, OutFolder: string;

procedure TEvents.Changed(Sender: TObject);
begin
  Inc(Changes);
end;

procedure TEvents.Zoomed(Sender: TObject);
begin
  Inc(Zooms);
end;

procedure TEvents.Linked(Sender: TObject; const Address: string);
begin
  Link := Address;
end;

procedure TEvents.ObjectOpened(Sender: TObject; Control: THwpObject);
begin
  Opened := Control;
end;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Checks);
  if Condition then Exit;
  Inc(Failures);
  if Failures < 40 then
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

procedure Press(Key: Word; Shift: TShiftState = []);
begin
  Widget.Host.KeyDown(Key, Shift);
end;

procedure Enter(const Text: string);
begin
  Widget.Host.TextInput(Text);
end;

function Body: THwpList;
begin
  Result := View.Document.Sections[0].List;
end;

function Edit: THwpEditor;
begin
  Result := View.Editor;
end;

function Text(Para: Integer): string;
begin
  Result := Body[Para].PlainText;
end;

{ The number of the paragraph and the letters before the caret }
function Caret: string;
begin
  Result := Format('%d:%d', [Edit.Caret.Para.List.IndexOf(Edit.Caret.Para),
    Length(UTF8Decode(Edit.Caret.Para.PlainText(0, Edit.Caret.Index)))]);
end;

{ The place behind some letters }
function Place(Para: THwpPara; Letters: Integer): THwpPlace;
begin
  Result := HwpPlace(Para, Edit.StartOf(Para));
  while Letters > 0 do
  begin
    Result := Edit.NextPlace(Result, True);
    Dec(Letters);
  end;
end;

procedure Select(Para, From, Till: Integer);
begin
  Edit.Select(Place(Body[Para], From), Place(Body[Para], Till));
end;

procedure Start;
begin
  View.NewDocument;
  View.Scale := 1;
  View.SetFocus;
  Clipboard.AsText := '';
end;

function PointOf(const At: THwpPlace): TPoint;
var
  R: TRect;
begin
  R := View.CaretRect(At);
  Result := Point(R.Left, (R.Top + R.Bottom) div 2);
end;

procedure Drag(P, Q: TPoint; Shift: TShiftState = []; Button: TMouseButton = mbLeft);
begin
  Widget.Host.MouseDown(Button, [ssLeft] + Shift, P.X, P.Y);
  Widget.Host.MouseMove([ssLeft] + Shift, (P.X + Q.X) div 2, (P.Y + Q.Y) div 2);
  Widget.Host.MouseMove([ssLeft] + Shift, Q.X, Q.Y);
  Widget.Host.MouseUp(Button, Shift, Q.X, Q.Y);
end;

procedure Click(P: TPoint; Shift: TShiftState = []);
begin
  { So that it is not the second click of the one before }
  Widget.Host.MouseDown(mbRight, [ssRight], 5000, 5000);
  Widget.Host.MouseUp(mbRight, [], 5000, 5000);
  Sleep(1);
  Drag(P, P, Shift);
end;

function Drawn: string;
var
  Canvas: TSvgCanvas;
begin
  Canvas := TSvgCanvas.Create(View.Width, View.Height);
  try
    View.Draw(Canvas, nil, View.Width, View.Height);
    Result := Canvas.Content;
  finally
    Canvas.Free;
  end;
end;

procedure Keep(const Name: string);
var
  List: TStringList;
begin
  if OutFolder = '' then Exit;
  List := TStringList.Create;
  try
    List.Text := Drawn;
    List.SaveToFile(OutFolder + '/' + Name + '.svg');
  finally
    List.Free;
  end;
end;

procedure TestTyping;
var
  Box: TRect;
  I: Integer;
begin
  Start;
  Check(View.PageCount = 1, 'an empty page');
  Check(not Edit.Modified, 'a new document');
  Enter('가나다');
  Enter(' 라마바');
  CheckText('가나다 라마바', Text(0), 'typed');
  CheckText('0:7', Caret, 'behind what was typed');
  Press(vkReturn);
  Enter('둘째 줄');
  CheckText('둘째 줄', Text(1), 'the second paragraph');
  Press(vkBack);
  CheckText('둘째 ', Text(1), 'one letter less');
  Press(vkBack, [ssAlt]);
  CheckText('', Text(1), 'one word less');
  Press(vkBack);
  Check(Body.Count = 1, 'the paragraph is gone');
  CheckText('0:7', Caret, 'at the end of the one before');
  Press(Ord('Z'), [ssMeta]);
  Check(Body.Count = 2, 'it is back');
  while Edit.CanUndo do
    Press(Ord('Z'), [ssMeta]);
  CheckText('', Text(0), 'all is taken back');
  Check(not Edit.Modified, 'as it was');
  Press(Ord('Z'), [ssMeta, ssShift]);
  Check(Text(0) <> '', 'and there again');
  { Letters that are being put together }
  Start;
  Enter('한');
  Box := View.CaretRect(Edit.Caret);
  Widget.Host.TextComposition('그');
  Check(View.CaretRect(Edit.Caret).Left > Box.Left, 'the caret is behind them');
  CheckText('한', Text(0), 'they are not in the text');
  Check(Pos('그', Drawn) > 0, 'but they are drawn');
  Enter('글');
  CheckText('한글', Text(0), 'then they are');
  { Long text goes on in more lines and pages }
  for I := 1 to 80 do
  begin
    Enter('한글 문서의 줄은 쪽의 너비에 맞추어 나뉘고, 쪽은 종이의 높이에 맞추어 나뉩니다. ');
    if I mod 8 = 0 then
      Press(vkReturn);
  end;
  for I := 1 to 40 do
    Press(vkReturn);
  Check(View.PageCount > 1, 'more than one page');
  Check(View.CurrentPage = View.PageCount - 1, 'the caret is on the last one');
  Check(View.ScrollY > 0, 'and can be seen');
  Press(vkUp, [ssMeta]);
  CheckText('0:0', Caret, 'back to the start');
  Check(View.ScrollY < 200, 'and to the top');
  Press(vkDown);
  Check((Edit.Caret.Para = Body[0]) and (Edit.Caret.Index > 20), 'a line down');
  Press(vkUp);
  CheckText('0:0', Caret, 'and up');
  Press(vkEnd);
  Check(Edit.Caret.Index > 30, 'the end of the line');
  Press(vkHome, [ssShift]);
  Check(Edit.HasSelection, 'selected to its start');
  Press(vkReturn, [ssMeta]);
  Check(Body[1].Breaks and 4 <> 0, 'a new page');
  Check(View.CurrentPage = 1, 'the caret is on it');
end;

procedure TestLooks;
var
  Before: Integer;
begin
  Start;
  Enter('굵은 글자와 보통 글자');
  Select(0, 0, 2);
  Press(Ord('B'), [ssMeta]);
  Check(View.Document.Look(Body[0].LookAt(Edit.StartOf(Body[0]))).Bold, 'bold');
  Check(not View.Document.Look(Body[0].LookAt(Length(Body[0].Text) - 1)).Bold, 'and not');
  Press(Ord('B'), [ssMeta]);
  Check(not Edit.CaretLook.Bold, 'no longer bold');
  Edit.FormatText(hlFont, 0, '함초롬돋움');
  Edit.FormatText(hlSize, 2000);
  Check(Edit.CaretLook.Height = 2000, 'larger');
  CheckText('함초롬돋움', View.Document.FontName(0, Edit.CaretLook.Fonts[0]),
    'the font');
  Press(vkEnd);
  Edit.FormatText(hlItalic, 1);
  Enter('!');
  Check(View.Document.Look(Body[0].LookAt(Length(Body[0].Text) - 1)).Italic,
    'the next letter has the look that was chosen');
  Before := Length(View.Document.ParaLooks);
  Edit.FormatParas(hpAlign, Ord(haCenter));
  Check(Edit.CaretParaLook.Align = haCenter, 'in the middle');
  Edit.FormatParas(hpAlign, Ord(haJustify));
  Edit.FormatParas(hpAlign, Ord(haCenter));
  Check(Length(View.Document.ParaLooks) <= Before + 2, 'the same looks are used again');
  Edit.SetList(hhBullet);
  Check(Edit.CaretParaLook.Head = hhBullet, 'a list');
  Check(Pos('●', Drawn) > 0, 'its sign is drawn');
  Press(vkReturn);
  Check(Edit.CaretParaLook.Head = hhBullet, 'it goes on');
  Press(vkReturn);
  Check(Edit.CaretParaLook.Head = hhNone, 'and ends');
  Edit.SetList(hhNumber);
  Enter('하나');
  Press(vkReturn);
  Enter('둘');
  Check(Pos('2.', Drawn) > 0, 'numbers count');
  Press(vkHome);
  Press(vkTab);
  Check(Edit.CaretParaLook.Level = 1, 'a level deeper');
  Press(vkTab, [ssShift]);
  Check(Edit.CaretParaLook.Level = 0, 'and back');
  Keep('looks');
end;

procedure TestMouse;
var
  P: TPoint;
  Found: THwpPlace;
  I, Wrong: Integer;
begin
  Start;
  Enter('마우스로 고르는 글, second word'#10'둘째 문단');
  Click(PointOf(Place(Body[0], 5)));
  CheckText('0:5', Caret, 'a click');
  Drag(PointOf(Place(Body[0], 1)), PointOf(Place(Body[1], 2)));
  CheckText('우스로 고르는 글, second word'#10'둘째', Edit.SelectedText, 'pulled over text');
  Check(Pos('c9f2', LowerCase(Drawn)) > 0, 'the selection is drawn');
  Click(PointOf(Place(Body[0], 13)));
  P := PointOf(Place(Body[0], 13));
  Drag(P, P);
  CheckText('second', Edit.SelectedText, 'two clicks');
  Drag(P, P);
  CheckText('마우스로 고르는 글, second word', Edit.SelectedText, 'three clicks');
  Click(PointOf(Place(Body[0], 2)));
  Click(PointOf(Place(Body[0], 6)), [ssShift]);
  CheckText('스로 고', Edit.SelectedText, 'with the shift key');
  { Every place is found again where its caret stands. }
  Wrong := 0;
  Found := Place(Body[0], 0);
  for I := 0 to 24 do
  begin
    P := PointOf(Found);
    if not SamePlace(View.PlaceAt(P.X, P.Y), Found) then
      Inc(Wrong);
    Found := Edit.NextPlace(Found, True);
  end;
  Check(Wrong = 0, Format('%d places are not found again', [Wrong]));
  View.Zoom(2);
  Check(Abs(View.Scale - 2) < 0.01, 'larger');
  Check(Events.Zooms > 0, 'the event');
  Click(PointOf(Place(Body[0], 3)));
  CheckText('0:3', Caret, 'a click on a larger page');
  View.ZoomToWidth;
  Check(View.Scale < 2, 'as wide as the window');
end;

procedure TestClipboard;
begin
  Start;
  Enter('복사할 글');
  Select(0, 0, 3);
  Edit.FormatText(hlBold, 1);
  Press(Ord('C'), [ssMeta]);
  CheckText('복사할', Clipboard.AsText, 'the text of it');
  Press(vkEnd);
  Press(Ord('V'), [ssMeta]);
  CheckText('복사할 글복사할', Text(0), 'pasted');
  Check(Edit.CaretLook.Bold, 'with its look');
  Press(Ord('V'), [ssMeta, ssShift]);
  Press(Ord('A'), [ssMeta]);
  Press(Ord('X'), [ssMeta]);
  CheckText('', Text(0), 'cut out');
  { A table goes to another document with all it has. }
  Edit.InsertTable(2, 2);
  Enter('칸');
  Edit.SetCellColor($00FF00);
  Press(vkEscape);
  Press(Ord('C'), [ssMeta]);
  View.LoadFromFile(Root + '/' + Fixtures + 'caption-footnote-flow.hwpx');
  Edit.Select(HwpPlace(Body[0], 0), HwpPlace(Body[0], 0));
  Press(Ord('V'), [ssMeta]);
  Check(Edit.Caret.Para.ControlAt(Edit.Caret.Index - 8) is THwpTable, 'a table came');
  with THwpTable(Edit.Caret.Para.ControlAt(Edit.Caret.Index - 8)) do
  begin
    CheckText('칸', Cells[0].List[0].PlainText, 'its text');
    Check(View.Document.BorderFill(Cells[0].BorderFill).Fill.Color = $00FF00, 'its color');
  end;
  Clipboard.AsText := 'one'#13#10'two';
  Start;
  Clipboard.AsText := 'one'#13#10'two';
  Press(Ord('V'), [ssMeta]);
  Check(Body.Count = 2, 'text from elsewhere');
end;

function TableHere: THwpTable;
begin
  Result := Edit.SelectedCells.Table;
end;

procedure TestTables;
var
  Table: THwpTable;
  R: TRect;
  Below: TPoint;
  Width: Integer;
begin
  Start;
  Enter('표 앞');
  Press(vkReturn);
  Edit.InsertTable(3, 3);
  Table := TableHere;
  Check((Table <> nil) and (Length(Table.Cells) = 9), 'a table');
  Below := PointOf(HwpPlace(Table.Cells[6].List[0], 0));
  Inc(Below.Y, 60);
  Click(Below);
  Check(Edit.Caret.Index = Length(Edit.Caret.Para.Text), 'a click below the table is behind it');
  R := View.CaretRect(HwpPlace(Table.Cells[0].List[0], 0));
  Edit.InsertShape(hdEllipse, False, 8504, 5669);
  Check(Edit.SelectedObject.Attr shr 21 and 7 = 3, 'an ellipse lies over the text');
  Check(View.CaretRect(HwpPlace(Table.Cells[0].List[0], 0)).Left = R.Left,
    'and moves no table to the side');
  Edit.InsertEquation('a over b', 1000, 2000, 50);
  Check(Length(Edit.Caret.Para.Controls) = 3, 'a formula leaves the ellipse that is selected');
  Edit.Undo;
  Edit.Undo;
  Table := Body[1].Controls[0] as THwpTable;
  Click(PointOf(HwpPlace(Table.Cells[0].List[0], 0)));
  Enter('가');
  Press(vkTab);
  Enter('나');
  Check(Edit.Caret.Para.List = Table.Cells[1].List, 'the next cell');
  Press(vkDown);
  Check(Edit.Caret.Para.List = Table.Cells[4].List, 'the cell below');
  Press(vkUp);
  Press(vkUp);
  CheckText('0:3', Caret, 'above the table');
  Press(vkDown);
  Check(Edit.Caret.Para.List.Owner = Table, 'and into it again');
  Click(PointOf(HwpPlace(Table.Cells[8].List[0], 0)));
  Check(Edit.Caret.Para.List = Table.Cells[8].List, 'a click into a cell');
  Press(vkTab);
  Check(Table.RowCount = 4, 'a new row behind the last cell');
  Drag(PointOf(HwpPlace(Table.Cells[0].List[0], 0)), PointOf(HwpPlace(Table.Cells[4].List[0], 0)));
  Check(Edit.CellsSelected, 'cells are selected');
  CheckText('가'#9'나'#10#9, Edit.SelectedText, 'their text');
  Keep('cells');
  Edit.MergeCells;
  Table := TableHere;
  Check((Length(Table.Cells) = 9) and (Table.Cells[0].ColSpan = 2) and
    (Table.Cells[0].RowSpan = 2), 'merged');
  Check(Table.Cells[0].List.Count = 2, 'with all of the text');
  Edit.SplitCells(2, 2);
  Table := TableHere;
  Check((Length(Table.Cells) = 12) and (Table.ColCount = 3), 'and split');
  Press(Ord('Z'), [ssMeta]);
  Press(Ord('Z'), [ssMeta]);
  Table := TableHere;
  Check(Length(Table.Cells) = 12, 'taken back');
  { The edge between two columns }
  View.CaretRect(Edit.Caret);
  R := View.CaretRect(HwpPlace(Table.Cells[1].List[0], 0));
  Width := Table.Cells[0].Width;
  R.Left := R.Left - Round(Table.CellMargin(Table.Cells[1], 0) / 75);
  Drag(Point(R.Left, R.Top + 4), Point(R.Left + 30, R.Top + 4));
  Table := THwpTable(Body[1].Controls[0]);
  Check(Abs(Table.Cells[0].Width - Width - 30 * 75) < 150, Format('a column that was pulled: %d '
    + 'and %d', [Width, Table.Cells[0].Width]));
  Edit.Select(HwpPlace(Table.Cells[0].List[0], 0), HwpPlace(Table.Cells[0].List[0], 0));
  Edit.InsertColumn(True);
  Check(TableHere.ColCount = 4, 'one more column');
  Edit.DeleteColumns;
  Check(TableHere.ColCount = 3, 'and one less');
  Edit.InsertRow(False);
  Check(TableHere.RowCount = 5, 'one more row');
  Press(vkEscape);
  Check(Edit.SelectedObject is THwpTable, 'the table itself');
  Press(vkDelete);
  Check(Length(Body[1].Controls) = 0, 'gone');
end;

procedure TestPictures;
var
  Shape: THwpShape;
  P: TPoint;
  R: TRect;
  Width: Integer;
  Equation: THwpEquation;
begin
  Start;
  Enter('그림');
  View.InsertPictureFile(Root + '/apps/shell/build/icon.png');
  Check((Length(Body[0].Controls) > 0) and (Body[0].Controls[High(Body[0].Controls)] is THwpShape),
    'a picture');
  Shape := THwpShape(Body[0].Controls[High(Body[0].Controls)]);
  Check((Shape.Width > 1000) and (Shape.Width <= Edit.RoomOf(Body[0])), 'as wide as it fits');
  Drawn;
  R := View.CaretRect(HwpPlace(Body[0], Body[0].PlaceOf(Shape)));
  P := Point(R.Left + 40, R.Bottom - 40);
  Click(P);
  Check(Edit.SelectedObject = Shape, 'a click selects it');
  Keep('picture');
  Width := Shape.Width;
  P := Point(R.Left + Round(Shape.Width / 75), R.Bottom);
  P.Y := R.Bottom + 1;
  Edit.ResizeObject(Shape, Shape.Width div 2, Shape.Height div 2);
  Shape := THwpShape(Body[0].Controls[High(Body[0].Controls)]);
  Check(Abs(Shape.Width - Width div 2) < 3, 'half as large');
  Edit.SelectObject(Shape);
  Edit.SetWrap(Shape, 1);
  Check(not Shape.IsLetter, 'it stands freely');
  Edit.MoveObject(Shape, 5000, 2000);
  Check((Shape.OffsetX = 5000) and (Shape.OffsetY = 2000), 'and somewhere else');
  Press(vkDelete);
  CheckText('그림', Text(0), 'and is gone');
  { A box with text }
  Edit.InsertShape(hdRect, True, 15000, 5000);
  Enter('상자 안');
  Check(Edit.Caret.Para.List.Owner is THwpShape, 'in the box');
  Check(Pos('상자', Drawn) > 0, 'its text is drawn');
  Press(vkEscape);
  Press(vkEscape);
  Check(Edit.Caret.Para = Body[0], 'out of the box');
  View.SetEquation(nil, '1 over 2 + sqrt x');
  Check(Body[0].Controls[High(Body[0].Controls)] is THwpEquation, 'a formula');
  Equation := THwpEquation(Body[0].Controls[High(Body[0].Controls)]);
  Check((Equation.Width > 2000) and (Equation.Height > 1000), 'as large as it is');
  R := View.CaretRect(HwpPlace(Body[0], Body[0].PlaceOf(Equation)));
  P := Point(R.Left + 12, (R.Top + R.Bottom) div 2);
  Click(P);
  Drag(P, P);
  Check(Events.Opened = Equation, 'two clicks open it');
  View.SetEquation(Equation, 'a');
  Check(Equation.Width < 2000, 'another one');
end;

procedure TestHeaders;
var
  Text: THwpText;
  P: TPoint;
begin
  Start;
  Enter('본문');
  View.EditHeader(True);
  Check(View.InHeader, 'in the header');
  Enter('머리말의 글');
  Edit.InsertPageNumber;
  Check(Pos('머리말의', Drawn) > 0, 'it is drawn');
  Keep('header');
  View.CloseHeader;
  Check(not View.InHeader, 'back in the text');
  Check(Edit.Caret.Para = Body[0], 'on the same page');
  View.EditHeader(True);
  Text := THwpText(Edit.Caret.Para.List.Owner);
  CheckText('머리말의 글', Text.List[0].PlainText, 'the same header again');
  View.CloseHeader;
  Edit.SetPageNumbers(5);
  Check(Edit.PageNumberPlace = 5, 'numbers of the pages');
  Check(Pos('- 1 -', StringReplace(Drawn, '&#160;', ' ', [rfReplaceAll])) > 0, 'are drawn');
  Edit.SetPageNumbers(0);
  Check(Edit.PageNumberPlace = 0, 'and taken away');
  Press(vkEnd);
  Edit.InsertNote(False);
  Enter('각주의 글');
  Check(Edit.Caret.Para.List.Owner is THwpText, 'in the note');
  Check(not View.InHeader, 'which is no header');
  Drawn;
  P := PointOf(Edit.Caret);
  Click(PointOf(Place(Body[0], 1)));
  Check(Edit.Caret.Para = Body[0], 'a click into the text');
  Check(P.Y > 0, 'the note is on the page');
end;

procedure TestLinks;
begin
  Start;
  Edit.InsertLink('https://example.com/a;b', '여기');
  Enter(' 뒤');
  CheckText('여기 뒤', Text(0), 'the text of the link');
  CheckText('https://example.com/a;b', Edit.LinkAt(Place(Body[0], 1)), 'its address');
  Click(PointOf(Place(Body[0], 1)), [ssMeta]);
  CheckText('https://example.com/a;b', Events.Link, 'it was clicked');
  Edit.Select(Place(Body[0], 1), Place(Body[0], 1));
  Edit.RemoveLink;
  CheckText('여기 뒤', Text(0), 'only the text');
  CheckText('', Edit.LinkAt(Place(Body[0], 1)), 'no link');
end;

procedure TestSearch;
var
  First, Last: THwpPlace;
begin
  Start;
  Enter('가나 다가나'#10'Ab ab');
  Check(Edit.FindText('가나', HwpPlace(Body[0], Edit.StartOf(Body[0]) + 1), True, False, First,
    Last), 'found');
  Check(First.Index = Edit.StartOf(Body[0]) + 4, 'the second one');
  Check(Edit.FindText('가나', Last, True, False, First, Last), 'from the start again');
  Check(First.Index = Edit.StartOf(Body[0]), 'the first one');
  Check(Edit.FindText('AB', First, False, True, First, Last), 'backwards');
  Check((First.Para = Body[1]) and (First.Index = 3), 'the last one');
  Check(Edit.ReplaceAll('ab', 'x', True) = 1, 'with capitals as they are');
  CheckText('Ab x', Text(1), 'replaced');
  Press(Ord('Z'), [ssMeta]);
  Check(Edit.ReplaceAll('ab', 'x', False) = 2, 'and with any');
end;

procedure TestFiles;
const
  Names: array[0..1] of string = ('.hwp', '.hwpx');
var
  Name, Extension: string;
  Table: THwpTable;
begin
  for Extension in Names do
  begin
    Start;
    Enter('저장한 글'#9'탭 뒤');
    Press(vkReturn);
    Edit.InsertTable(2, 2);
    Enter('칸');
    Check(Edit.Modified, 'changed');
    Name := GetTempDir + 'arti-hwp-view' + Extension;
    View.SaveToFile(Name);
    Check(not Edit.Modified, 'not changed after it was saved');
    View.LoadFromFile(Name);
    Check(View.Document.IsXml = (Extension = '.hwpx'), 'the form of the file');
    CheckText('저장한 글'#9'탭 뒤', Text(0), 'read again');
    Check((Length(Body[1].Controls) = 1) and (Body[1].Controls[0] is THwpTable), 'the table');
    Table := THwpTable(Body[1].Controls[0]);
    CheckText('칸', Table.Cells[0].List[0].PlainText, 'and its text');
    DeleteFile(Name);
  end;
  View.ReadOnly := True;
  Edit.Select(HwpPlace(Body[0], 99), HwpPlace(Body[0], 99));
  Enter('x');
  Press(vkBack);
  CheckText('저장한 글'#9'탭 뒤', Text(0), 'only to be read');
  View.ReadOnly := False;
  try
    View.LoadFromBytes(TEncoding.ASCII.GetBytes('HWP Document File V3.00 and so on'));
    Check(False, 'an old file');
  except
    on E: EHwpFile do
      Check(Pos('3.0', E.Message) > 0, 'what is said about an old file');
  end;
  CheckText('저장한 글'#9'탭 뒤', Text(0), 'the document before stays');
end;

{ Anything can happen at any place, and it is always drawn. All of it can be taken back. }
procedure TestMany(const Name: string);
const
  Keys: array[0..13] of Word = (vkLeft, vkRight, vkUp, vkDown, vkHome, vkEnd, vkPrior, vkNext,
    vkReturn, vkBack, vkDelete, vkTab, vkEscape, Ord('Z'));
var
  Step, Count: Integer;
  Shift: TShiftState;
  P: TPoint;

  function Letters: Integer;
  var
    Para: THwpPara;
  begin
    Result := 0;
    for Para in Edit.AllParas do
      Inc(Result, Length(Para.Text) + 1);
  end;

begin
  View.LoadFromFile(Root + '/' + Fixtures + Name);
  View.Scale := 1;
  Count := Letters;
  RandSeed := 11;
  Step := 0;
  try
    for Step := 1 to 300 do
    begin
      Shift := [];
      if Random(3) = 0 then
        Include(Shift, ssShift);
      if Random(6) = 0 then
        Include(Shift, ssMeta);
      case Random(8) of
        0..3: Press(Keys[Random(Length(Keys))], Shift);
        4: Enter('새 word');
        5: Drag(Point(Random(View.Width), Random(View.Height)), Point(Random(View.Width),
          Random(View.Height)), Shift - [ssMeta]);
        6:
          begin
            P := Point(Random(View.Width), Random(View.Height));
            Click(P);
            Drag(P, P);
          end;
        7:
          begin
            View.CopyToClipboard;
            if Random(2) = 0 then
              View.PasteFromClipboard;
            View.ScrollY := Random(3000);
          end;
      end;
      if Step mod 5 = 0 then
        Drawn;
    end;
    while Edit.CanUndo do
      Edit.Undo;
    Check((Letters = Count) or Edit.Modified, Name + ': as it was');
  except
    on E: Exception do
    begin
      Check(False, Format('%s, step %d: %s', [Name, Step, E.Message]));
      DumpExceptionBackTrace(Output);
    end;
  end;
end;

begin
  Application.Initialize;
  Root := ExcludeTrailingPathDelimiter(ExpandFileName(ParamStr(1)));
  OutFolder := ParamStr(2);
  Form := TForm.CreateNew(nil);
  Events := TEvents.Create;
  try
    Form.SetBounds(0, 0, 900, 700);
    View := THwpView.Create(Form);
    View.Parent := Form;
    View.SetBounds(0, 0, 900, 700);
    View.OnChange := Events.Changed;
    View.OnZoom := Events.Zoomed;
    View.OnLink := Events.Linked;
    View.OnOpenObject := Events.ObjectOpened;
    Form.Show;
    TestTyping;
    TestLooks;
    TestMouse;
    TestClipboard;
    TestTables;
    TestPictures;
    TestHeaders;
    TestLinks;
    TestSearch;
    TestFiles;
    TestMany('body-wide-para-float-two-columns.hwpx');
    TestMany('caption-footnote-flow-ieum17.hwp');
    TestMany('format-copy-table.hwp');
    TestMany('header-footer-paper-tables.hwpx');
    TestMany('nested-form.hwp');
    TestMany('page-number-pages.hwpx');
    TestMany('textbox-table.hwp');
    TestMany('title-table-zone-fill.hwpx');
    Check(Events.Changes > 0, 'the events');
  finally
    Form.Free;
    Events.Free;
  end;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
