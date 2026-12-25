{ Tests of the page of the diagram editor, without a screen: labels, the mouse, the keys, and
  files. Build with VCL_HEADLESS defined; see run.sh. }
program DiagramViewTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Types, System.UITypes, Vcl.Backend, Vcl.Backend.Headless, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Clipbrd, Office.Drawio.Style, Office.Drawio.Document,
  Office.Drawio.Layout, Office.Drawio.Text, Office.Drawio.Picture, Office.DiagramView;

const
  Rect = 'rounded=0;whiteSpace=wrap;html=1;';

var
  Checks, Failures: Integer;
  Form: TForm;
  View: TOfficeDiagramView;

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

function Cell(const Id: string): TDiagramCell;
begin
  Result := View.Document.Page.Find(Id);
end;

function BoxText(const Id: string): string;
begin
  if Cell(Id) = nil then Exit('gone');
  with Cell(Id) do
    Result := Format('%g,%g %gx%g', [X, Y, Width, Height]);
end;

function PointText(const P: TDiagramPoint): string;
begin
  Result := Format('%g,%g', [P.X, P.Y]);
end;

function Selection: string;
var
  Id: string;
begin
  Result := '';
  for Id in View.Document.Selection do
    Result := Result + Id + ' ';
  Result := Trim(Result);
end;

{ An empty page whose corner is at 100, 100 of the control, at the real size }
procedure Start;
begin
  View.NewDiagram('Page-1');
  View.SetFocus;
  View.Scale := 1;
end;

procedure Drag(X1, Y1, X2, Y2: Double; Shift: TShiftState = []);
var
  P, Q: TPoint;
begin
  P := View.ToView(X1, Y1);
  Q := View.ToView(X2, Y2);
  Widget.Host.MouseDown(mbLeft, [ssLeft] + Shift, P.X, P.Y);
  Widget.Host.MouseMove([ssLeft] + Shift, (P.X + Q.X) div 2, (P.Y + Q.Y) div 2);
  Widget.Host.MouseMove([ssLeft] + Shift, Q.X, Q.Y);
  Widget.Host.MouseUp(mbLeft, Shift, Q.X, Q.Y);
end;

procedure Click(X, Y: Double; Shift: TShiftState = []);
var
  P: TPoint;
begin
  P := View.ToView(X, Y);
  Widget.Host.MouseDown(mbLeft, [ssLeft] + Shift, P.X, P.Y);
  Widget.Host.MouseUp(mbLeft, Shift, P.X, P.Y);
end;

function Shape(X, Y, W, H: Double; const Value: string = ''; const Parent: string = '1';
  const Style: string = Rect): string;
begin
  Result := View.Document.AddVertex(Parent, Value, Style, X, Y, W, H);
end;

{ Labels }

function TokensOf(const Value: string; Html: Boolean = True): string;
var
  Letters: TLetters;
  Token: TLabelToken;
begin
  Result := '';
  Letters := Default(TLetters);
  Letters.Size := 12;
  Letters.Align := 'c';
  for Token in ReadLabel(Value, Html, Letters) do
  begin
    case Token.Kind of
      tkWord: Result := Result + Token.Text;
      tkSpace: Result := Result + '_';
      tkBreak: Result := Result + '/';
      tkGap: Result := Result + '^';
      tkRule: Result := Result + '-';
    end;
    if (Token.Kind = tkWord) and (fsBold in Token.Letters.Style) then
      Result := Result + '*';
    if (Token.Kind = tkWord) and (Token.Letters.Color <> '') then
      Result := Result + Token.Letters.Color;
    if (Token.Kind = tkWord) and (Token.Letters.Size <> 12) then
      Result := Result + '@' + FloatToStr(Token.Letters.Size);
  end;
end;

procedure TestLabels;
var
  Text: TDiagramLabel;
  I, Lines: Integer;
  Id: string;
begin
  CheckText('a_b*/c', TokensOf('a <b>b</b><br>c'), 'words, bold and a break');
  CheckText('a/b/c', TokensOf('a<div>b</div><div>c</div>'), 'blocks');
  CheckText('a&b_<c>', TokensOf('  a&amp;b '#10' &lt;c&gt;'), 'entities and spaces');
  CheckText('a#ff0000b#ff0000@18', TokensOf('<font color="#ff0000">a<font size="4">b</font></font>'),
    'colors and sizes');
  CheckText('a*@20b', TokensOf('<span style="font-size: 20px; font-weight: bold">a</span>b'), 'styles');
  CheckText('a/^b/-c', TokensOf('<p>a</p><p style="margin-top:4px">b</p><hr>c'), 'gaps and rules');
  CheckText('<b>x</b>_y', TokensOf('<b>x</b> y', False), 'no tags without HTML');
  CheckText('한글', TokensOf('한글'), 'Hangul');
  CheckText('x*', TokensOf('<b>x'), 'a tag that is not closed');
  CheckText('a<_b', TokensOf('a< b'), 'a sign that begins no tag');

  Start;
  Id := Shape(0, 0, 100, 40, 'one two three four five six');
  Text := View.Picture.Find(Id).Text;
  Lines := 1;
  for I := 1 to High(Text.Pieces) do
    if Text.Pieces[I].Y > Text.Pieces[I - 1].Y then
      Inc(Lines);
  Check(Lines > 1, 'a label is wrapped');
  Check(Abs(Text.Box.X + Text.Box.Width / 2 - 50) < 0.01, 'and stands in the middle');
  Check(Text.Box.Width <= 97, 'within the shape');
  Id := Shape(0, 100, 100, 40, 'left', '1', Rect + 'align=left;verticalAlign=top;');
  Text := View.Picture.Find(Id).Text;
  Check((Text.Box.X = 2) and (Text.Box.Y = 107), 'at the left and the top');
  Id := Shape(200, 0, 40, 100, 'up', '1', Rect + 'horizontal=0;');
  Text := View.Picture.Find(Id).Text;
  Check(Text.Upwards and (Text.Box.Height > Text.Box.Width - 20), 'a label that goes up');
  Id := Shape(300, 0, 40, 40, 'below', '1',
    'shape=umlActor;verticalLabelPosition=bottom;verticalAlign=top;html=1;');
  Check(View.Picture.Find(Id).Text.Box.Y > 40, 'a label below its shape');
end;

procedure TestColors;
begin
  Check(DiagramColor('#f00') = RGB(255, 0, 0), 'a short color');
  Check(DiagramColor('#102030') = RGB(16, 32, 48), 'a color');
  Check(DiagramColor('rgb(1, 2, 3)') = RGB(1, 2, 3), 'a color in numbers');
  Check(DiagramColor('orange') = RGB(255, 165, 0), 'a color by name');
  Check(DiagramColor('none') = clNone, 'no color');
end;

{ The mouse }

procedure TestMoving;
var
  A, B, E, G: string;
begin
  Start;
  A := Shape(100, 100, 120, 60);
  Click(130, 120);
  CheckText(A, Selection, 'a click selects');
  Drag(130, 120, 153, 133);
  CheckText('120,110 120x60', BoxText(A), 'dragging, on the grid');
  View.Undo;
  CheckText('100,100 120x60', BoxText(A), 'undone in one step');
  View.Redo;
  CheckText('120,110 120x60', BoxText(A), 'and done again');
  Drag(150, 130, 153, 133, [ssAlt]);
  CheckText('123,113 120x60', BoxText(A), 'without the grid');
  View.Undo;
  Drag(150, 130, 200, 137, [ssShift]);
  Check(Cell(A).Y = 110, 'only to the side');
  View.Undo;
  Click(500, 400);
  CheckText('', Selection, 'a click beside it');

  B := Shape(300, 110, 80, 60);
  Drag(80, 80, 400, 200);
  CheckText(A + ' ' + B, Selection, 'a band around both');
  E := View.Document.AddEdge('1', '', EdgeStyleText, A, B);
  View.Document.SetPoints(E, [DiagramPoint(270, 50)]);
  Drag(330, 130, 330, 230);
  CheckText('120,210 120x60', BoxText(A), 'both are moved');
  CheckText('300,210 80x60', BoxText(B), 'by the same');
  CheckText('270,150', PointText(Cell(E).Points[0]), 'and the line between them');
  Click(330, 230, [ssShift]);
  CheckText(A, Selection, 'Shift takes one out');
  Click(330, 230);
  CheckText(B, Selection, 'a click on one of several');
  Widget.UserKey(vkRight);
  Widget.UserKey(vkDown, [ssShift]);
  CheckText('301,220 80x60', BoxText(B), 'the arrow keys');
  Click(150, 230);
  Click(330, 250, [ssShift]);
  View.Group;
  G := Selection;
  CheckText(G, Cell(A).Parent, 'a group');
  CheckText('0,0 120x60', BoxText(A), 'with places of its own');
  Click(500, 500);
  Click(150, 230);
  CheckText(G, Selection, 'a click takes the group');
  Click(150, 230);
  CheckText(A, Selection, 'and another one what is in it');
  Click(340, 250);
  CheckText(B, Selection, 'then also the one beside it');
  View.Select([G]);
  View.Ungroup;
  Check(Cell(G) = nil, 'the group is gone');
  CheckText('120,210 120x60', BoxText(A), 'the shape is where it was');
end;

procedure TestResizing;
var
  A: string;
begin
  Start;
  A := Shape(100, 100, 120, 60);
  View.Select([A]);
  Drag(220, 160, 243, 188);
  CheckText('100,100 140x90', BoxText(A), 'the corner');
  View.Undo;
  Drag(100, 130, 80, 130);
  CheckText('80,100 140x60', BoxText(A), 'the left side');
  View.Undo;
  Drag(220, 160, 340, 170, [ssShift]);
  CheckText('100,100 240x120', BoxText(A), 'in its shape');
  View.Undo;
  Drag(220, 130, 60, 130);
  CheckText('100,100 1x60', BoxText(A), 'never less than nothing');
  View.Undo;
  View.Turn(90);
  CheckText('90', StyleValue(Cell(A).Style, 'rotation'), 'turned');
  { It stands upright now, from 130, 70 to 190, 190. Its right side is at the bottom. }
  Drag(160, 190, 160, 230);
  CheckText('80,120 160x60', BoxText(A), 'a turned shape: the other side stays');
  View.Document.SetStyle(A, Cell(A).Style + 'locked=1;');
  Drag(160, 150, 200, 150);
  CheckText('80,120 160x60', BoxText(A), 'a locked one');
  View.DeleteSelected;
  Check(Cell(A) <> nil, 'stays');
end;

procedure TestConnecting;
var
  A, B, C, E: string;
  P: TPoint;
begin
  Start;
  A := Shape(100, 100, 100, 60);
  B := Shape(300, 100, 100, 60);
  P := View.ToView(150, 130);
  Widget.Host.MouseMove([], P.X, P.Y);
  Drag(218, 130, 350, 130);
  E := Selection;
  Check((E <> '') and (Cell(E) <> nil) and (Cell(E).Kind = ckEdge), 'a line from the arrow');
  CheckText(A, Cell(E).Source, 'its start');
  CheckText(B, Cell(E).Target, 'its end');
  Drag(300, 130, 350, 260);
  CheckText('', Cell(E).Target, 'the end is taken off');
  CheckText('350,260', PointText(Cell(E).TargetPoint), 'and lies in the open');
  Drag(350, 260, 350, 130);
  CheckText(B, Cell(E).Target, 'and is put on again');
  { The middle of the line }
  Drag(250, 130, 250, 60);
  Check(Length(Cell(E).Points) = 1, 'a point more');
  CheckText('250,60', PointText(Cell(E).Points[0]), 'where it was dropped');
  View.Undo;

  View.Select([]);
  P := View.ToView(350, 130);
  Widget.Host.MouseMove([], P.X, P.Y);
  Click(350, 178);
  C := Selection;
  Check((C <> B) and (Cell(C) <> nil), 'a click on an arrow adds a shape');
  CheckText('300,220 100x60', BoxText(C), 'below the first');
  Check(View.Document.Page.Count = 7, 'with a line');

  View.Select([B]);
  Widget.UserKey(vkDelete);
  Check(Cell(B) = nil, 'deleted');
  CheckText('300,130', PointText(Cell(E).TargetPoint), 'the line ends where it was');
  View.Undo;
  CheckText(B, Selection, 'the selection comes back');
  View.DeleteSelected(True);
  Check(Cell(E) = nil, 'deleted with its lines');
  View.Undo;
  View.Select([A, C]);
  Check(View.ConnectSelected, 'two shapes are connected');
  CheckText(A, View.Selected.Source, 'in their order');
end;

procedure TestContainers;
var
  A, L: string;
begin
  Start;
  L := Shape(200, 200, 300, 200, 'Lane', '1', 'swimlane;whiteSpace=wrap;html=1;');
  A := Shape(20, 20, 100, 60);
  Drag(50, 50, 300, 300);
  CheckText(L, Cell(A).Parent, 'dropped into a lane');
  CheckText('70,70 100x60', BoxText(A), 'counted from its corner');
  Drag(300, 300, 50, 50);
  CheckText('1', Cell(A).Parent, 'and out of it');
  CheckText('20,20 100x60', BoxText(A), 'where it was');
  View.Undo;
  Click(209, 209);
  Check(Cell(L).Collapsed, 'folded');
  Check(View.Picture.Find(A) = nil, 'what is in it is hidden');
  Check(Cell(L).Height < 60, 'and it is small');
  Click(209, 209);
  Check(not Cell(L).Collapsed, 'opened');
  CheckText('200,200 300x200', BoxText(L), 'with its old size');
end;

procedure TestLabelEditing;
var
  A: string;
  P: TPoint;
begin
  Start;
  A := Shape(100, 100, 120, 60, 'Old <b>one</b>');
  View.Select([A]);
  Widget.UserKey(vkF2);
  Check(View.Editing, 'typing a label');
  CheckText('Old one', View.Memo.Text, 'without tags');
  View.EndEdit;
  CheckText('Old <b>one</b>', Cell(A).Value, 'nothing changed');
  View.EditLabel;
  View.Memo.Text := 'New & more';
  View.EndEdit;
  CheckText('New &amp; more', Cell(A).Value, 'a new label');
  View.EditLabel;
  View.Memo.Text := 'x';
  View.EndEdit(False);
  CheckText('New &amp; more', Cell(A).Value, 'given up');
  P := View.ToView(400, 300);
  Widget.Host.MouseDown(mbLeft, [ssLeft], P.X, P.Y);
  Widget.Host.MouseUp(mbLeft, [], P.X, P.Y);
  Widget.Host.MouseDown(mbLeft, [ssLeft, ssDouble], P.X, P.Y);
  Widget.Host.MouseUp(mbLeft, [], P.X, P.Y);
  Check(View.Editing, 'two clicks on the page');
  View.Memo.Text := 'Text';
  View.EndEdit;
  CheckText('Text', View.Selected.Value, 'add a text');
end;

procedure TestCommands;
var
  A, B: string;
  Count: Integer;
begin
  Start;
  A := Shape(0, 0, 100, 60);
  B := Shape(150, 30, 60, 40);
  Shape(400, 90, 80, 80);
  View.SelectAll;
  View.AlignSelected(dsMiddle);
  CheckText('0,55 100x60', BoxText(A), 'aligned');
  CheckText('150,65 60x40', BoxText(B), 'aligned by the middle');
  View.Distribute(False);
  CheckText('220,65 60x40', BoxText(B), 'the same room between them');
  View.Select([A, B]);
  View.SetStyle('fillColor', '#ff0000');
  CheckText('#ff0000', View.StyleOf('fillColor'), 'a color');
  View.SelectAll;
  CheckText('', View.StyleOf('fillColor'), 'that not all have');
  View.ToggleFont(1);
  Check(View.HasFont(1), 'bold');
  View.ToggleFont(1);
  Check(not View.HasFont(1), 'and not');
  View.Select([A]);
  View.Reorder(True);
  CheckText(A, View.Picture[2].Place.Cell.Id, 'to the front');
  View.Reorder(False);
  CheckText(A, View.Picture[0].Place.Cell.Id, 'to the back');
  Count := View.Picture.Count;
  View.Duplicate;
  Check(View.Picture.Count = Count + 1, 'a copy');
  CheckText('10,65 100x60', BoxText(Selection), 'a little beside it');
  Widget.UserKey(Ord('C'), [ssMeta]);
  Widget.UserKey(Ord('V'), [ssMeta]);
  CheckText('20,75 100x60', BoxText(Selection), 'pasted');
  View.CutToClipboard;
  Check(View.Picture.Count = Count + 1, 'cut out');
  Clipboard.AsText := 'plain <text>';
  View.PasteFromClipboard;
  CheckText('plain &lt;text&gt;', View.Selected.Value, 'a text becomes a shape');
  Check(View.Document.CanUndo, 'can be undone');
  View.Select([A]);
  Widget.UserKey(vkTab);
  CheckText(B, Selection, 'the next shape');
  Widget.UserKey(vkTab, [ssShift]);
  CheckText(A, Selection, 'and back');
  Widget.UserKey(vkEscape);
  CheckText('', Selection, 'Escape');
end;

procedure TestPages;
begin
  Start;
  Shape(0, 0, 100, 60);
  View.AddPage('Two');
  Check((View.Document.PageCount = 2) and (View.PageIndex = 1), 'a second page');
  Check(View.Picture.Count = 0, 'which is empty');
  View.PageIndex := 0;
  Check(View.Picture.Count = 1, 'the first one');
  View.DuplicatePage('Copy');
  Check((View.Document.PageCount = 3) and (View.Picture.Count = 1), 'a copy of it');
  View.RenamePage('Third');
  CheckText('Third', View.Document.Page.Name, 'with another name');
  View.DeletePage;
  Check(View.Document.PageCount = 2, 'deleted');
  View.Undo;
  Check(View.Document.PageCount = 3, 'and back');
end;

procedure TestFiles;
const
  Names: array[0..2] of string = ('test.drawio', 'test.drawio.svg', 'test.drawio.png');
var
  Name, FileName, A: string;
  I: Integer;
begin
  for Name in Names do
  begin
    Start;
    A := Shape(0, 0, 100, 60, 'Label');
    Check(View.Document.Modified, 'changed');
    FileName := GetTempDir + 'arti-' + IntToStr(GetProcessID) + Name;
    View.SaveToFile(FileName);
    Check(not View.Document.Modified, Name + ': saved');
    View.NewDiagram('x');
    View.LoadFromFile(FileName);
    CheckText('0,0 100x60', BoxText(A), Name + ': read again');
    CheckText('Label', Cell(A).Value, Name + ': with its label');
    SysUtils.DeleteFile(FileName);
  end;
  Start;
  A := Shape(0, 0, 100, 60);
  try
    View.LoadFromBytes('bad.drawio', [1, 2, 3]);
    Check(False, 'a broken file');
  except
    on EDiagramFile do
      Check(Cell(A) <> nil, 'the diagram stays');
  end;
  for I := 1 to 30 do
    Shape(I * 40, I * 10, 100, 60, 'Label');
  View.ZoomToFit;
  Check((View.Scale < 1) and (View.ToView(1300, 360).X < View.ClientWidth), 'all of it is seen');
  View.Zoom(2, 100, 100);
  Check(View.ToSvg <> '', 'a picture');
end;

{ What is drawn, as a list }
function Painted: string;
var
  Context: TRecordingContext;
begin
  Context := TRecordingContext.Create;
  try
    Widget.Host.Paint(Context);
    Result := Context.Log.Text;
  finally
    Context.Free;
  end;
end;

procedure TestPainting;
var
  Id: string;
begin
  { Every kind of thing that is painted over the page }
  Start;
  View.OutsideColor := clSilver;
  Shape(200, 200, 300, 200, 'Lane', '1', 'swimlane;html=1;');
  Shape(20, 40, 80, 60, 'Inside', View.Document.Page[2].Id);
  Id := Shape(0, 0, 100, 60, 'x', '1', 'shape=image;image=data:image/png,QUJD;');
  View.Document.AddEdge('1', 'line', EdgeStyleText, Id, View.Document.Page[2].Id);
  View.SelectAll;
  Check(Pos('Inside', Painted) > 0, 'a shape in a lane is painted');
  View.Select([Id]);
  Check(Pos('Lane', Painted) > 0, 'with one shape selected');
  View.Select([View.Document.Page[View.Document.Page.Count - 1].Id]);
  Check(View.IsEdgeSelected and (Pos('line', Painted) > 0), 'with a line selected');
end;

begin
  Application.Initialize;
  Form := TForm.CreateNew(nil);
  try
    Form.SetBounds(0, 0, 900, 700);
    View := TOfficeDiagramView.Create(Form);
    View.Parent := Form;
    View.Align := alClient;
    Form.Show;
    TestLabels;
    TestColors;
    TestMoving;
    TestResizing;
    TestConnecting;
    TestContainers;
    TestLabelEditing;
    TestCommands;
    TestPages;
    TestFiles;
    TestPainting;
  finally
    Form.Free;
  end;
  WriteLn('DiagramViewTests: ', Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
