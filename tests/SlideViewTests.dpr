{ Tests of the view for slides, without a screen: the mouse, the keys, typing, tables, the row of
  slides and files. Build with VCL_HEADLESS defined; see run.sh. }
program SlideViewTests;

{$mode delphi}{$H+}

uses
  {$ifdef unix}cwstring, {$endif}Classes, SysUtils, Types, Math, System.UITypes, Vcl.Backend,
  Vcl.Backend.Headless, Vcl.Graphics, Vcl.Controls, Vcl.Forms, Vcl.Clipbrd, Vcl.VectorGraphics,
  Office.Slide.Theme, Office.Slide.Reader, Office.Slide.Text, Office.Slide.Scene,
  Office.Slide.Nodes, Office.Slide.Document, Office.Slide.Caret, Office.SlideView;

type
  TEvents = class
    Changes, Zooms, Inserts: Integer;
    Link: string;
    procedure Changed(Sender: TObject);
    procedure Zoomed(Sender: TObject);
    procedure Inserted(Sender: TObject);
    procedure Linked(Sender: TObject; const Address: string);
  end;

var
  Checks, Failures: Integer;
  Form: TForm;
  View: TSlideView;
  Strip: TSlideStrip;
  Events: TEvents;
  Rough: TRoughMetrics;

procedure TEvents.Changed(Sender: TObject);
begin
  Inc(Changes);
  if Strip <> nil then
    Strip.SlidesChanged;
end;

procedure TEvents.Zoomed(Sender: TObject);
begin
  Inc(Zooms);
end;

procedure TEvents.Inserted(Sender: TObject);
begin
  Inc(Inserts);
end;

procedure TEvents.Linked(Sender: TObject; const Address: string);
begin
  Link := Address;
end;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Checks);
  if Condition then Exit;
  Inc(Failures);
  if Failures < 60 then
    WriteLn('FAILED ', What);
end;

procedure CheckText(const Expected, Actual, What: string);
begin
  Check(Expected = Actual, Format('%s: expected "%s", got "%s"', [What, Expected, Actual]));
end;

procedure CheckNear(Expected, Actual: Double; const What: string; Room: Double = 1.5);
begin
  Check(Abs(Expected - Actual) <= Room, Format('%s: expected %.2f, got %.2f', [What, Expected,
    Actual]));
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

procedure Drag(P, Q: TPoint; Shift: TShiftState = []; Button: TMouseButton = mbLeft);
begin
  Widget.Host.MouseDown(Button, [ssLeft] + Shift, P.X, P.Y);
  Widget.Host.MouseMove([ssLeft] + Shift, (P.X + Q.X) div 2, (P.Y + Q.Y) div 2);
  Widget.Host.MouseMove([ssLeft] + Shift, Q.X, Q.Y);
  Widget.Host.MouseUp(Button, Shift, Q.X, Q.Y);
end;

procedure Click(P: TPoint; Shift: TShiftState = []; Button: TMouseButton = mbLeft);
begin
  Widget.Host.MouseDown(Button, [ssLeft] + Shift, P.X, P.Y);
  Widget.Host.MouseUp(Button, Shift, P.X, P.Y);
end;

function Document: TSlideDocument;
begin
  Result := View.Document;
end;

function Items: TSlideItems;
begin
  Result := Document[Document.Current].Items;
end;

function Last: TSlideItem;
begin
  Result := Items[Items.Count - 1];
end;

{ A place of the slide on the control. In pixels at 96 to the inch. }
function At(X, Y: Double): TPoint;
begin
  Result := Point(Round((View.ClientWidth - EmuToPixels(Document.Width) * View.Scale) / 2 +
    X * View.Scale), Round((View.ClientHeight - EmuToPixels(Document.Height) * View.Scale) / 2 +
    Y * View.Scale));
end;

function Middle(Item: TSlideItem): TPoint;
var
  R: TRect;
begin
  View.ItemRect(Item.Path, R);
  Result := Point((R.Left + R.Right) div 2, (R.Top + R.Bottom) div 2);
end;

function Text(Item: TSlideItem): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Item.Body.Paragraphs) do
  begin
    if I > 0 then
      Result := Result + '|';
    Result := Result + TextOfParagraph(Item.Body.Paragraphs[I]);
  end;
end;

function Frame(Item: TSlideItem): string;
begin
  Result := Format('%.0f %.0f %.0f %.0f', [EmuToPixels(Item.X), EmuToPixels(Item.Y),
    EmuToPixels(Item.Width), EmuToPixels(Item.Height)]);
end;

function Caret: string;
begin
  if not Document.HasCaret then Exit('none');
  Result := Format('%d:%d', [Document.Caret.Para, Document.Caret.Offset]);
  if Document.Caret.Row >= 0 then
    Result := Format('%d,%d ', [Document.Caret.Row, Document.Caret.Cell]) + Result;
end;

{ An empty slide }
procedure Start;
var
  Layouts: TSlideLayouts;
  I: Integer;
begin
  View.NewDocument;
  Layouts := Document.Layouts;
  for I := 0 to High(Layouts) do
    if Layouts[I].Name = 'Blank' then
    begin
      Document.SetLayout(Layouts[I]);
      Break;
    end;
  Document.SelectAll;
  if Document.Selected <> nil then
    Document.DeleteSelected;
  Clipboard.AsText := '';
  View.SetFocus;
  { So that the next click is not the second one of two }
  Sleep(460);
end;

function AddBox(X, Y, W, H: Double; const Preset: string = 'rect'): TSlideItem;
begin
  Document.AddShape(Preset, X * EmuPerPixel, Y * EmuPerPixel, W * EmuPerPixel, H * EmuPerPixel);
  Result := Last;
end;

procedure DrawAll;
var
  Bitmap: TBitmap;
  Drawing: TVectorCanvas;
begin
  Bitmap := TBitmap.Create;
  try
    Bitmap.SetSize(View.ClientWidth, View.ClientHeight);
    Drawing := TVectorCanvas.Create(Bitmap.Canvas);
    try
      View.Draw(Drawing, Bitmap.Canvas, View.ClientWidth, View.ClientHeight);
    finally
      Drawing.Free;
    end;
  finally
    Bitmap.Free;
  end;
end;

procedure TestPlaceholders;
var
  Title: TSlideItem;
  Node: TSceneNode;
begin
  View.NewDocument;
  View.SetFocus;
  Check(Document.SlideCount = 1, 'a new document has a slide');
  Document.AddSlide(Document.Layouts[1]);
  Check(Items.Count > 0, 'a title slide has places for text');
  if Items.Count = 0 then Exit;
  Title := Items[0];
  Node := View.Scene.Find(Title.Path);
  Check(Node.HasText and (Length(Node.Text.Lines) > 0), 'an empty title shows a hint');
  CheckText('', Text(Title), 'the hint is not in the document');
  CheckText('제목을 추가하려면 클릭', HolderHint('ctrTitle'), 'hint of a title');
  CheckText('', HolderHint('dt'), 'no hint for a date');
  DrawAll;
  Click(Middle(Title));
  CheckText('0:0', Caret, 'one click goes into an empty title');
  Enter('안녕');
  Widget.Host.TextInput('!');
  CheckText('안녕!', Text(Items[0]), 'typed');
  Press(vkEscape);
  Check(not Document.HasCaret and (Length(Document.Selected) = 1), 'escape selects the item');
  Press(vkEscape);
  Check(Document.Selected = nil, 'escape again selects nothing');
  Sleep(460);
  Click(Middle(Items[0]));
  Check(not Document.HasCaret and (Length(Document.Selected) = 1),
    'one click only selects a title with text');
end;

procedure TestMouse;
var
  Item: TSlideItem;
  P: TPoint;
begin
  Start;
  AddBox(100, 100, 200, 100);
  AddBox(400, 300, 100, 100, 'ellipse');
  Click(At(700, 600));
  Check(Document.Selected = nil, 'a click beside of everything');
  Click(At(200, 150));
  Check(Document.IsSelected(Items[0].Path), 'a click selects');
  Click(At(450, 350), [ssShift]);
  Check(Length(Document.Selected) = 2, 'shift adds');
  Click(At(450, 350), [ssShift]);
  Check(Length(Document.Selected) = 1, 'and takes away');
  Click(At(700, 600));
  Drag(At(50, 50), At(350, 250));
  Check((Length(Document.Selected) = 1) and Document.IsSelected(Items[0].Path), 'a band');
  Drag(At(50, 50), At(600, 500));
  Check(Length(Document.Selected) = 2, 'a larger band');

  Click(At(700, 600));
  Drag(At(200, 150), At(243, 187), [ssMeta]);
  { The command key adds to what is selected, so it is not for moving at first. }
  Click(At(700, 600));
  Document.Undo;
  Start;
  Item := AddBox(100, 100, 200, 100);
  P := At(200, 150);
  Drag(P, Point(P.X + Round(43 * View.Scale), P.Y + Round(37 * View.Scale)));
  CheckNear(143, EmuToPixels(Last.X), 'moved to the right');
  CheckNear(137, EmuToPixels(Last.Y), 'moved down');
  Document.Undo;
  CheckText('100 100 200 100', Frame(Last), 'one step to undo a move');
  P := At(200, 150);
  Drag(P, Point(P.X + Round(80 * View.Scale), P.Y + 6), [ssShift]);
  CheckText('100', Format('%.0f', [EmuToPixels(Last.Y)]), 'shift keeps it level');
  Start;
  AddBox(100, 100, 200, 100);
  P := At(200, 150);
  Drag(P, Point(P.X + Round(97 * View.Scale), P.Y));
  { Its right edge is near 400, and nothing is there, so it does not snap. }
  CheckNear(197, EmuToPixels(Last.X), 'free of edges');
  Start;
  AddBox(100, 100, 200, 100);
  P := At(200, 150);
  Drag(P, Point(P.X - Round(98 * View.Scale), P.Y));
  CheckText('0', Format('%.0f', [EmuToPixels(Last.X)]), 'snaps to the edge of the slide');
  P := At(100, 150);
  Drag(P, Point(P.X + 60, P.Y + 50), [ssAlt]);
  Check(Items.Count = 2, 'alt makes a copy');
  Check(Item <> nil, 'an item');
end;

procedure TestHandles;
var
  P: TPoint;
  Item: TSlideItem;
  Points: Double;
begin
  Start;
  AddBox(100, 100, 200, 100);
  P := View.HandlePoint(4);
  Drag(P, Point(P.X + Round(53 * View.Scale), P.Y + Round(27 * View.Scale)));
  CheckNear(253, EmuToPixels(Last.Width), 'wider');
  CheckNear(127, EmuToPixels(Last.Height), 'higher');
  CheckNear(100, EmuToPixels(Last.X), 'the other corner stays');
  P := View.HandlePoint(7);
  Drag(P, Point(P.X + Round(41 * View.Scale), P.Y + 30));
  CheckNear(141, EmuToPixels(Last.X), 'the left edge');
  CheckNear(212, EmuToPixels(Last.Width), 'the right one stays');
  CheckNear(127, EmuToPixels(Last.Height), 'the height stays');
  Start;
  AddBox(100, 100, 200, 100);
  P := View.HandlePoint(4);
  Drag(P, Point(P.X + Round(100 * View.Scale), P.Y), [ssShift]);
  CheckNear(2, Last.Width / Last.Height, 'shift keeps the shape', 0.01);
  Start;
  AddBox(300, 300, 200, 100);
  P := View.HandlePoint(8);
  Check(P.Y < View.HandlePoint(1).Y, 'the handle for turning is above');
  Drag(P, At(600, 350));
  CheckNear(90, Last.Rotation, 'turned to the right', 0.01);
  CheckText('300 300 200 100', Frame(Last), 'the frame stays when it turns');
  { Now the first handle is at the upper right. }
  Check(View.HandlePoint(0).X > View.HandlePoint(6).X, 'the handles turn too');
  P := View.HandlePoint(4);
  Drag(P, Point(P.X - Round(30 * View.Scale), P.Y + Round(50 * View.Scale)));
  CheckNear(250, EmuToPixels(Last.Width), 'the size of an item that is turned');
  CheckNear(130, EmuToPixels(Last.Height), 'along its own sides');
  Start;
  AddBox(200, 200, 200, 100, 'roundRect');
  Item := Last;
  Points := 0;
  if Length(Item.Adjusts) > 0 then
    Points := Item.Adjusts[0].Value;
  P := At(200 + 100 * 0.16667, 200);
  Drag(P, At(240, 200));
  Check(Length(Last.Adjusts) = 1, 'the corner has a value of its own');
  if Length(Last.Adjusts) = 1 then
    CheckNear(40000, Last.Adjusts[0].Value, 'as far as the mouse went', 900);
  CheckText('200 200 200 100', Frame(Last), 'and nothing else');
  Document.Undo;
  Check((Length(Last.Adjusts) = 0) or (Last.Adjusts[0].Value = Points), 'one step');
  { A drag that is given up }
  P := At(300, 250);
  Widget.Host.MouseDown(mbLeft, [ssLeft], P.X, P.Y);
  Widget.Host.MouseMove([ssLeft], P.X + 50, P.Y + 50);
  Check(EmuToPixels(Last.X) > 210, 'the item follows the mouse');
  Press(vkEscape);
  CheckText('200 200 200 100', Frame(Last), 'escape puts it back');
  Widget.Host.MouseUp(mbLeft, [], P.X + 50, P.Y + 50);
  CheckText('200 200 200 100', Frame(Last), 'also after the button is up');
  { A command of a menu in the middle of it }
  Widget.Host.MouseDown(mbLeft, [ssLeft], P.X, P.Y);
  Widget.Host.MouseMove([ssLeft], P.X + 50, P.Y + 50);
  Document.Undo;
  Widget.Host.MouseMove([ssLeft], P.X + 60, P.Y + 50);
  Widget.Host.MouseUp(mbLeft, [], P.X + 60, P.Y + 50);
  Check(Items.Count = 0, 'an undo while something is pulled');
  Document.Redo;
  CheckText('200 200 200 100', Frame(Last), 'and back');
end;

procedure TestInsert;
var
  P: TPoint;
begin
  Start;
  Events.Inserts := 0;
  View.InsertKind := 'star5';
  Drag(At(100, 100), At(300, 250));
  CheckText('star5', Last.Preset, 'a star');
  CheckNear(200, EmuToPixels(Last.Width), 'as wide as it was drawn');
  CheckNear(150, EmuToPixels(Last.Height), 'and as high');
  Check((View.InsertKind = '') and (Events.Inserts = 1), 'only one');
  View.InsertKind := 'rect';
  Click(At(500, 100));
  CheckNear(144, EmuToPixels(Last.Width), 'a click makes one of the usual size');
  View.InsertKind := 'line';
  Drag(At(500, 500), At(400, 400));
  Check(Last.FlipH and Last.FlipV, 'a line to the upper left');
  CheckNear(100, EmuToPixels(Last.Width), 'the size of a line');
  P := View.HandlePoint(1);
  Drag(P, At(700, 420));
  Check(not Last.FlipH and Last.FlipV, 'its end can be pulled to the other side');
  CheckNear(500, EmuToPixels(Last.X), 'its start stays');
  CheckNear(200, EmuToPixels(Last.Width), 'the new size');
  View.InsertKind := 'text';
  Click(At(100, 500));
  Check(Document.HasCaret, 'a text box waits for text');
  Enter('글상자');
  CheckText('글상자', Text(Last), 'text of a new box');
  View.InsertKind := 'rect';
  Press(vkEscape);
  Press(vkEscape);
  Press(vkEscape);
  CheckText('', View.InsertKind, 'escape gives it up');
  View.InsertTable(3, 4);
  Check((Last.Kind = ikTable) and (Length(Last.Rows) = 3) and (Length(Last.ColumnWidths) = 4),
    'a table');
  DrawAll;
end;

procedure TestText;
var
  R, Q: TRect;
  P: TTextPlace;
begin
  Start;
  AddBox(200, 200, 300, 200);
  Enter('hello wide world');
  CheckText('hello wide world', Text(Last), 'typing into a selected shape');
  CheckText('0:16', Caret, 'the caret is behind it');
  Press(vkLeft);
  CheckText('0:15', Caret, 'left');
  Press(vkLeft, [ssAlt]);
  CheckText('0:11', Caret, 'left by a word');
  Press(vkRight, [ssAlt, ssShift]);
  CheckText('world', Document.SelectedText, 'a word with shift');
  View.CopyToClipboard;
  CheckText('world', Clipboard.AsText, 'copied');
  Press(vkLeft);
  CheckText('0:11', Caret, 'left goes to the start of what is selected');
  Press(vkReturn);
  CheckText('hello wide |world', Text(Last), 'return');
  Press(vkBack);
  CheckText('hello wide world', Text(Last), 'back');
  Press(vkHome);
  CheckText('0:0', Caret, 'home');
  Press(vkEnd);
  CheckText('0:16', Caret, 'end');
  Press(vkReturn, [ssShift]);
  Enter('second');
  Press(vkUp);
  Check(Document.Caret.Offset < 17, 'up');
  Press(vkDown);
  Check(Document.Caret.Offset > 17, 'down again');
  Press(vkDown);
  CheckText('0:23', Caret, 'down from the last line goes to the end');
  P := Document.Caret;
  P.Offset := 6;
  R := View.CaretRect(P);
  Check((R.Bottom > R.Top + 8) and (R.Right - R.Left <= 3), 'a caret');
  Q := View.CaretRect(TextPlace(P.Item, 0, 10));
  Check(Q.Left > R.Left, 'further to the right');
  Sleep(500);
  Drag(Point(R.Left, (R.Top + R.Bottom) div 2), Point(Q.Left, (Q.Top + Q.Bottom) div 2));
  CheckText('wide', Document.SelectedText, 'selected with the mouse');
  DrawAll;
  Sleep(500);
  Click(Point(R.Left + 8, (R.Top + R.Bottom) div 2));
  Click(Point(R.Left + 8, (R.Top + R.Bottom) div 2));
  CheckText('wide', Document.SelectedText, 'two clicks select a word');
  Click(Point(R.Left + 8, (R.Top + R.Bottom) div 2));
  CheckText('hello wide world'#10'second', Document.SelectedText, 'three select the paragraph');
  { Hangul that is being put together }
  Press(vkEnd, [ssMeta]);
  Press(vkDown, [ssMeta]);
  View.InsertKind := '';
  Widget.Host.TextComposition('하');
  Check(Pos('하', Text(Last)) = 0, 'not in the document yet');
  Check(View.Scene.Find(Last.Path).Text.Lines <> nil, 'it is shown');
  DrawAll;
  Widget.Host.TextComposition('');
  Enter('한');
  Check(Pos('second한', Text(Last)) > 0, 'now it is');
  Press(vkEscape);
  Press(vkReturn);
  Check(Document.HasCaret, 'return goes into the text');
  Press(Ord('A'), [ssMeta]);
  Enter('x');
  CheckText('x', Text(Last), 'everything replaced');
  { A paste of several lines }
  Clipboard.AsText := 'a'#13#10'b';
  View.PasteFromClipboard;
  CheckText('xa|b', Text(Last), 'lines are paragraphs');
end;

procedure TestSelectionStays;
var
  Top, Left: Double;
  Quads, Again: TTextQuads;
  I: Integer;

  function Text: TTextLayout;
  begin
    Result := View.Scene.Find(Last.Path).Text;
  end;

  function Selected: TTextQuads;
  begin
    Result := QuadsBetween(Text, View.Metrics, 0, 0, 1, 3);
  end;

begin
  { Showing what is selected, and looking for a place with the mouse, leaves the lines alone. }
  Start;
  AddBox(200, 200, 300, 100);
  Enter('first'#10'second');
  Top := Text.Lines[1].Top;
  Left := Text.Lines[1].Left;
  Quads := Selected;
  Document.SelectAll;
  for I := 1 to 3 do
  begin
    Click(Point(250, 230 + I * 5));
    DrawAll;
    Document.SelectAll;
    DrawAll;
  end;
  Check((Text.Lines[1].Top = Top) and (Text.Lines[1].Left = Left), 'the lines stay');
  Again := Selected;
  Check((Length(Quads) > 1) and (Quads[0][1] = Again[0][1]) and (Quads[0][5] = Again[0][5]),
    'the color is behind the letters');
  Check(Abs(Quads[0][1] - Text.Insets.Top - Text.Lines[0].Top) < 0.01, 'at the top of the line');
end;

procedure TestMirrored;
var
  Item: TSlideItem;
  P: TPoint;
  R: TRect;
begin
  { Letters are not mirrored, and a click finds the same place. }
  Start;
  AddBox(200, 200, 300, 100);
  Enter('mirrored');
  Press(vkEscape);
  Item := Last;
  Document.SetFrame(Item.Path, Item.X, Item.Y, Item.Width, Item.Height, 30, True, False);
  R := View.CaretRect(TextPlace(Last.Path, 0, 3));
  Document.SetCaret(TextPlace(Last.Path, 0, 0));
  P := Point((R.Left + R.Right) div 2, (R.Top + R.Bottom) div 2);
  Click(P);
  CheckText('0:3', Caret, 'a click in text that is turned');
  DrawAll;
end;

procedure TestKeys;
begin
  Start;
  AddBox(100, 100, 100, 100);
  AddBox(300, 100, 100, 100);
  Press(vkRight);
  CheckNear(309.6, EmuToPixels(Last.X), 'an arrow', 0.1);
  Press(vkDown);
  Press(vkDown);
  CheckNear(119.2, EmuToPixels(Last.Y), 'more arrows', 0.1);
  Document.Undo;
  CheckText('300 100 100 100', Frame(Last), 'they are one step');
  Press(vkTab);
  Check(Document.IsSelected(Items[0].Path), 'tab goes to the next one');
  Press(vkTab, [ssShift]);
  Check(Document.IsSelected(Items[1].Path), 'and back');
  Press(Ord('C'), [ssMeta]);
  Press(Ord('V'), [ssMeta]);
  Check(Items.Count = 3, 'copied');
  Press(vkDelete);
  Check(Items.Count = 2, 'deleted');
  Press(Ord('A'), [ssMeta]);
  Press(Ord('G'), [ssMeta]);
  Check((Items.Count = 1) and (Last.Kind = ikGroup), 'grouped');
  Click(At(700, 600));
  Click(At(150, 150));
  Check((Length(Document.Selected) = 1) and (Length(Document.Selected[0]) =
    Length(Last.Path)), 'the group first');
  Sleep(10);
  Click(At(150, 150));
  Check((Length(Document.Selected) = 1) and (Length(Document.Selected[0]) >
    Length(Last.Path)), 'then what is in it');
  Press(vkRight);
  Check(Document.SelectedItem <> nil, 'moved inside of the group');
  DrawAll;
  Press(vkEscape);
  Press(Ord('A'), [ssMeta]);
  Press(Ord('G'), [ssMeta, ssShift]);
  Check(Items.Count = 2, 'ungrouped');
  Press(Ord('Z'), [ssMeta]);
  Check(Items.Count = 1, 'undone');
end;

procedure TestTable;
var
  P: TPoint;
  R: TRect;
  Wide: Double;
begin
  Start;
  View.InsertTable(3, 4);
  View.ItemRect(Last.Path, R);
  P := Point(R.Left + (R.Right - R.Left) div 8, R.Top + (R.Bottom - R.Top) div 6);
  Click(At(1200, 700));
  Click(P);
  Check(not Document.HasCaret, 'a click selects the table');
  Sleep(500);
  Click(P);
  CheckText('0,0 0:0', Caret, 'the next one goes into the cell');
  Enter('one');
  Press(vkTab);
  CheckText('0,1 0:0', Caret, 'tab goes to the next cell');
  Enter('two');
  CheckText('two', TextOfParagraph(Last.Rows[0][1].Body.Paragraphs[0]), 'text in a cell');
  Sleep(500);
  Drag(P, Point(P.X + (R.Right - R.Left) div 4, P.Y + (R.Bottom - R.Top) div 3));
  Check(Document.HasTextSelection, 'several cells');
  DrawAll;
  Press(vkEscape);
  Wide := Last.ColumnWidths[0];
  P := Point(R.Left + (R.Right - R.Left) div 4, R.Top + 30);
  Drag(P, Point(P.X + 40, P.Y));
  CheckNear(EmuToPixels(Wide) + 40 / View.Scale, EmuToPixels(Last.ColumnWidths[0]),
    'a wider column', 2);
  Wide := Last.Width;
  P := View.HandlePoint(3);
  Drag(P, Point(P.X - 60, P.Y));
  CheckNear(EmuToPixels(Wide) - 60 / View.Scale, EmuToPixels(Last.Width), 'a table can be pulled',
    2);
end;

procedure TestZoom;
var
  R: TRect;
begin
  Start;
  AddBox(100, 100, 100, 100);
  Check(View.Fits, 'it fits at first');
  Events.Zooms := 0;
  View.Zoom(2);
  Check(not View.Fits and (Events.Zooms = 1), 'zoomed');
  View.Scale := 3;
  View.ItemRect(Last.Path, R);
  CheckNear(300, R.Right - R.Left, 'three times as large');
  View.ScrollX := 0;
  View.ScrollY := 0;
  View.ItemRect(Last.Path, R);
  CheckNear(328, R.Left, 'at the left edge');
  View.ScrollX := 100000;
  Check(View.ScrollX < 100000, 'no further than the slide');
  DrawAll;
  View.ZoomToFit;
  Check(View.Fits and (View.ScrollX = 0), 'and back');
end;

procedure TestStrip;
var
  Names: string;
  Layouts: TSlideLayouts;
  R: TRect;
  Bitmap: TBitmap;
  Drawing: TVectorCanvas;
  Key: Word;

  function Order: string;
  var
    I: Integer;
  begin
    Result := '';
    for I := 0 to Document.SlideCount - 1 do
      Result := Result + ' ' + ChangeFileExt(ExtractFileName(Document[I].PartName), '');
  end;

begin
  View.NewDocument;
  Strip.Clear;
  Layouts := Document.Layouts;
  Document.AddSlide(Layouts[1]);
  Document.AddSlide(Layouts[1]);
  Document.AddSlide(Layouts[2]);
  Check((Document.SlideCount = 4) and (Document.Current = 3), 'four slides');
  Names := Order;
  R := Strip.RectOf(1);
  Check(Strip.SlideAt((R.Top + R.Bottom) div 2) = 1, 'the slide at a place');
  with Strip.Widget as THeadlessWidget do
  begin
    Host.MouseDown(mbLeft, [ssLeft], 50, (R.Top + R.Bottom) div 2);
    Check(Document.Current = 1, 'a click shows a slide');
    R := Strip.RectOf(3);
    Host.MouseMove([ssLeft], 50, R.Bottom - 2);
    Host.MouseUp(mbLeft, [], 50, R.Bottom - 2);
    Check((Order <> Names) and (Document.Current = 3), 'pulled to the end');
    Document.Undo;
    CheckText(Names, Order, 'and undone');
    Key := vkHome;
    Host.KeyDown(Key, []);
    Check(Document.Current = 0, 'the first one');
    Key := vkDown;
    Host.KeyDown(Key, []);
    Check(Document.Current = 1, 'the next one');
  end;
  Document.SetSlideHidden(True);
  Bitmap := TBitmap.Create;
  try
    Bitmap.SetSize(180, 640);
    Drawing := TVectorCanvas.Create(Bitmap.Canvas);
    try
      Strip.Draw(Drawing, Bitmap.Canvas);
    finally
      Drawing.Free;
    end;
  finally
    Bitmap.Free;
  end;
  Click(At(1270, 5));
  Document.ClearSelection;
  Press(vkNext);
  Check(Document.Current = 2, 'page down');
end;

procedure TestFiles;
var
  Name: string;
  Bytes: TBytes;
begin
  Start;
  AddBox(100, 100, 200, 100);
  Enter('저장');
  Name := GetTempDir + 'slide-view-test.pptx';
  Check(Document.Modified, 'changed');
  View.SaveToFile(Name);
  Check(not Document.Modified, 'saved');
  View.NewDocument;
  View.LoadFromFile(Name);
  CheckText('저장', Text(Last), 'opened again');
  Check(not Document.Modified, 'nothing changed');
  View.ReadOnly := True;
  Click(Middle(Last));
  Press(vkDelete);
  Enter('x');
  CheckText('저장', Text(Last), 'nothing changes when it is only for reading');
  View.ReadOnly := False;
  DeleteFile(Name);
  Bytes := nil;
  SetLength(Bytes, 20);
  try
    View.LoadFromBytes(Bytes);
    Check(False, 'a file that is none');
  except
    on Exception do
      CheckText('저장', Text(Last), 'the old one stays');
  end;
  { A layout can be shared by a link }
  Check(Events.Link = '', 'no link');
end;

begin
  Application.Initialize;
  Rough := TRoughMetrics.Create;
  Events := TEvents.Create;
  Form := TForm.CreateNew(nil);
  Form.SetBounds(0, 0, 1200, 720);
  View := TSlideView.Create(Form);
  View.Parent := Form;
  View.SetBounds(200, 0, 1000, 640);
  View.OnChange := Events.Changed;
  View.OnZoom := Events.Zoomed;
  View.OnInserted := Events.Inserted;
  View.OnLink := Events.Linked;
  View.Metrics := Rough;
  Strip := TSlideStrip.Create(Form);
  Strip.Parent := Form;
  Strip.SetBounds(0, 0, 180, 640);
  Strip.View := View;
  Form.Show;
  TestPlaceholders;
  TestMouse;
  TestHandles;
  TestInsert;
  TestText;
  TestSelectionStays;
  TestMirrored;
  TestKeys;
  TestTable;
  TestZoom;
  TestStrip;
  TestFiles;
  Form.Free;
  Events.Free;
  Rough.Free;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
