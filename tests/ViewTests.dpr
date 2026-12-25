{ Tests of the mind map component and of its picture, without a screen. Build with
  VCL_HEADLESS defined; see run.sh. }
program ViewTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Types, System.UITypes, Vcl.Backend, Vcl.Backend.Headless,
  Vcl.Graphics, Vcl.Controls, Vcl.Forms, Vcl.StdCtrls, Office.Json, Office.ZipArchive,
  Office.Xmind.Types, Office.Xmind.Document, Office.Xmind.Picture, Office.MindMapView;

type
  TWatcher = class
    Changes, Rejects: Integer;
    Link: string;
    procedure Changed(Sender: TObject);
    procedure Rejected(Sender: TObject);
    procedure Linked(Sender: TObject; const ALink: string);
  end;

var
  Checks, Failures: Integer;
  Form: TForm;
  Map: TMindMapView;
  Watcher: TWatcher;

procedure TWatcher.Changed(Sender: TObject);
begin
  Inc(Changes);
end;

procedure TWatcher.Rejected(Sender: TObject);
begin
  Inc(Rejects);
end;

procedure TWatcher.Linked(Sender: TObject; const ALink: string);
begin
  Link := ALink;
end;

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
  Result := Map.Widget as THeadlessWidget;
end;

function Memo: THeadlessWidget;
begin
  Result := (Map.Controls[0] as TWinControl).Widget as THeadlessWidget;
end;

{ The topics with their depth, such as "Root(A(B)C)" }
function Shape(Node: TMapNode = nil): string;
var
  I: Integer;
begin
  if Node = nil then
    Node := Map.Picture.Root;
  Result := Node.Title;
  if Node.HiddenCount > 0 then
    Result := Result + '+' + IntToStr(Node.HiddenCount);
  if Node.Children.Count = 0 then Exit;
  Result := Result + '(';
  for I := 0 to Node.Children.Count - 1 do
  begin
    if I > 0 then
      Result := Result + ' ';
    Result := Result + Shape(TMapNode(Node.Children[I]));
  end;
  Result := Result + ')';
end;

function Named(const Title: string): TMapNode;
var
  I: Integer;
begin
  for I := 0 to Map.Picture.NodeCount - 1 do
    if Map.Picture.Nodes[I].Title = Title then Exit(Map.Picture.Nodes[I]);
  raise Exception.Create('No topic ' + Title);
end;

{ A point of the control: a share of the width and of the height of a topic }
function PointOf(const Title: string; ShareX: Double = 0.5; ShareY: Double = 0.5): TPoint;
var
  Node: TMapNode;
  X, Y: Double;
begin
  Node := Named(Title);
  { The map always lies so that its middle is in the middle after ZoomToFit. }
  X := (Map.Picture.Bounds.Left + Map.Picture.Bounds.Right) / 2;
  Y := (Map.Picture.Bounds.Top + Map.Picture.Bounds.Bottom) / 2;
  Result.X := Round(Map.ClientWidth / 2 + (Node.X + Node.Width * ShareX - X) * Map.Scale);
  Result.Y := Round(Map.ClientHeight / 2 + (Node.Y + Node.Height * ShareY - Y) * Map.Scale);
end;

procedure Click(const P: TPoint; Shift: TShiftState = []);
begin
  Widget.Host.MouseDown(mbLeft, Shift + [ssLeft], P.X, P.Y);
  Widget.Host.MouseUp(mbLeft, Shift, P.X, P.Y);
end;

procedure Drag(const A, B: TPoint);
begin
  Widget.Host.MouseDown(mbLeft, [ssLeft], A.X, A.Y);
  Widget.Host.MouseMove([ssLeft], A.X + 8, A.Y + 2);
  Widget.Host.MouseMove([ssLeft], B.X, B.Y);
  Widget.Host.MouseUp(mbLeft, [], B.X, B.Y);
end;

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

procedure Load(const Outline: string);
begin
  Map.LoadFromOutline(Outline, 'Untitled');
end;

const
  Sample = '# Map'#10'- Root'#10'  - A'#10'    - A1'#10'    - A2'#10'  - B'#10'  - C'#10;

procedure TestKeys;
begin
  Map.NewMap('Map 1', 'Root');
  Watcher.Changes := 0;
  Check(not Map.Modified, 'a new map is not modified');
  Map.SetFocus;
  Widget.UserKey(vkTab);
  Check(Map.Editing, 'Tab edits the new topic');
  Check(Memo.Visible, 'the memo is visible');
  CheckText('New topic', Memo.Text, 'the text in the memo');
  Memo.UserType('A');
  Memo.UserKey(vkReturn);
  Check(not Map.Editing, 'Return ends the edit');
  CheckText('Root(A)', Shape, 'a topic below');
  Check(Map.Modified and (Watcher.Changes > 0), 'the change is announced');
  Widget.UserKey(vkReturn);
  Memo.UserType('B');
  Memo.UserKey(vkTab);
  Memo.UserType('B1');
  Memo.UserKey(vkReturn);
  CheckText('Root(A B(B1))', Shape, 'a topic after and one below');
  Widget.UserKey(vkF2);
  Memo.UserType('X');
  Memo.UserKey(vkEscape);
  CheckText('Root(A B(B1))', Shape, 'Escape keeps the old title');
  { B stands on the left side of the map. }
  Widget.UserKey(vkRight);
  CheckText('B', Map.Selected.Title, 'right goes to the parent');
  Widget.UserKey(vkRight);
  Widget.UserKey(vkRight);
  CheckText('A', Map.Selected.Title, 'and on to the other side');
  Widget.UserKey(vkHome);
  CheckText('Root', Map.Selected.Title, 'Home goes to the central topic');
  Widget.UserKey(vkDelete);
  CheckText('Root(A B(B1))', Shape, 'the central topic stays');
  Map.SelectedId := Named('B').Id;
  Widget.UserKey(vkDelete);
  CheckText('Root(A)', Shape, 'Delete takes the branch');
  CheckText('A', Map.Selected.Title, 'the one before is selected');
  Map.Undo;
  CheckText('Root(A B(B1))', Shape, 'undone');
  Map.Redo;
  CheckText('Root(A)', Shape, 'done again');
end;

procedure TestMouse;
begin
  Load(Sample);
  Click(PointOf('A1'));
  CheckText('A1', Map.Selected.Title, 'a click selects');
  with PointOf('A1') do
    Widget.Host.MouseDown(mbLeft, [ssLeft, ssDouble], X, Y);
  Check(Map.Editing, 'two clicks edit the title');
  Map.EndEdit(False);
  { Below the lower quarter of C }
  Drag(PointOf('A1'), PointOf('C', 0.5, 0.95));
  CheckText('Root(A(A2) B C A1)', Shape, 'dropped after C');
  Map.ZoomToFit;
  Drag(PointOf('A1'), PointOf('A', 0.5, 0.05));
  CheckText('Root(A1 A(A2) B C)', Shape, 'dropped before A');
  Map.ZoomToFit;
  Drag(PointOf('A1'), PointOf('B', 0.5, 0.95));
  CheckText('Root(A(A2) B A1 C)', Shape, 'moved down among the same topics');
  Map.ZoomToFit;
  Drag(PointOf('B'), PointOf('A2'));
  CheckText('Root(A(A2(B)) A1 C)', Shape, 'dropped into A2');
  Map.ZoomToFit;
  Drag(PointOf('A'), PointOf('B'));
  CheckText('Root(A(A2(B)) A1 C)', Shape, 'not into its own branch');
  Map.SelectedId := Named('A').Id;
  Check(Map.ToggleFold, 'folds');
  CheckText('Root(A+2 A1 C)', Shape, 'a folded branch');
  Map.Undo;
  CheckText('Root(A(A2(B)) A1 C)', Shape, 'open again');

  Load(Sample);
  Click(PointOf('A1'));
  Map.Connect;
  Check(Map.Connecting, 'waits for the other topic');
  Click(PointOf('C'));
  Check(not Map.Connecting, 'connected');
  Check(Map.Picture.View.Find('relationships').Count = 1, 'a line between topics');
  Check(Map.DeleteSelected, 'the new line is selected');
  Check(Map.Picture.View.Find('relationships').Count = 0, 'the line is gone');

  Click(Point(2, 2));
  Check(Map.Selected = nil, 'a click on the ground selects nothing');
  Widget.UserKey(vkDown);
  Check(Map.Selected = Map.Picture.Root, 'an arrow starts at the central topic');

  Load('- Root'#10'  - A <https://example.com/>'#10);
  Click(PointOf('A'), [ssMeta]);
  CheckText('https://example.com/', Watcher.Link, 'a click with Command opens the link');
end;

procedure TestScale;
var
  P, Q: TPoint;
  Before: Double;
begin
  Load(Sample);
  Before := Map.Scale;
  P := PointOf('B');
  Map.Zoom(2, P.X, P.Y);
  Check(Abs(Map.Scale - Before * 2) < 0.001, 'twice as large');
  Click(P);
  CheckText('B', Map.Selected.Title, 'the place under the mouse stays');
  Widget.Host.MouseWheel([], 120, 10, 10);
  Q := Point(P.X, P.Y + 10);
  Map.SelectedId := '';
  Click(Q);
  CheckText('B', Map.Selected.Title, 'the wheel moves the map');
  Widget.Host.MouseWheel([ssMeta], -1200, 10, 10);
  Check(Map.Scale < Before * 2, 'the wheel with Command changes the scale');
  Map.Scale := 100;
  Check(Map.Scale = 4, 'not larger than four times');
  Map.MakeVisible(Named('A2'));
  Map.ZoomToFit;
  Check(Map.Scale <= 1, 'fits');
end;

procedure TestParts;
var
  Layout: TMapLayout;
  I, J: Integer;
  A, B: TMapNode;
  Apart: Boolean;
begin
  Load(Sample);
  Map.SelectedId := Named('A').Id;
  Check(Map.AddSummary('Sum'), 'a summary');
  Check(Map.AddBoundary('Around'), 'a boundary');
  Check(Map.HasBoundary, 'A has a boundary');
  Check(Map.SetTopicStyle('svg:fill', '#ff0000'), 'a color');
  CheckText('#ff0000', Named('A').Fill, 'the color is shown');
  Map.SelectedId := Named('Sum').Id;
  Check(not Map.AddSibling, 'nothing stands beside a summary');
  for Layout := Low(TMapLayout) to High(TMapLayout) do
  begin
    Check(Map.Editor.SetLayout(Layout) or (Layout = mlRight), MapLayoutNames[Layout]);
    Check(Map.Picture.Layout = Layout, MapLayoutNames[Layout] + ' is shown');
    Apart := True;
    for I := 0 to Map.Picture.NodeCount - 1 do
      for J := 0 to I - 1 do
      begin
        A := Map.Picture.Nodes[I];
        B := Map.Picture.Nodes[J];
        if (A.X < B.X + B.Width) and (B.X < A.X + A.Width) and (A.Y < B.Y + B.Height) and
          (B.Y < A.Y + A.Height) then
          Apart := False;
      end;
    Check(Apart, MapLayoutNames[Layout] + ': no topic lies on another');
    Check(Pos('Around', Painted) > 0, MapLayoutNames[Layout] + ' is painted');
  end;
  Map.SelectedId := Named('A').Id;
  Check(Map.DeleteBoundaries and not Map.HasBoundary, 'the boundary is gone');
end;

procedure TestSheets;
begin
  Load(Sample);
  Map.AddSheet('Map 2', 'Other');
  CheckText('Other', Shape, 'the new sheet is shown');
  Map.AddChild;
  Map.EndEdit;
  Map.SheetIndex := 0;
  CheckText('Root(A(A1 A2) B C)', Shape, 'the first sheet');
  Map.DeleteSheet;
  CheckText('Other(New topic)', Shape, 'the other one is left');
  Check(not Map.CanUndo, 'nothing to undo after a sheet is deleted');
  Map.DeleteSheet;
  Check(Map.Document.SheetCount = 1, 'the last sheet stays');
end;

procedure TestFiles;
var
  Name, Svg: string;
  Failed: Boolean;
begin
  Name := GetTempDir(False) + 'arti-office-view-test.xmind';
  Load(Sample);
  Map.SelectedId := Named('C').Id;
  Map.AddChild;
  { The title that is being typed is saved too. }
  Memo.UserType('한글 제목');
  Map.SaveToFile(Name);
  Check(not Map.Modified, 'saved');
  Map.NewMap('Map 1', 'Root');
  Map.LoadFromFile(Name);
  CheckText('Root(A(A1 A2) B C(한글 제목))', Shape, 'read again');
  Check(not FileExists(Name + '.part'), 'nothing is left over');
  DeleteFile(Name);
  Failed := False;
  try
    Map.LoadFromBytes(BytesOfText('no map'));
  except
    on E: EMindMapFile do
      Failed := E.Status = xsUnreadable;
  end;
  Check(Failed, 'what is no map is not opened');
  CheckText('Root(A(A1 A2) B C(한글 제목))', Shape, 'the map before stays');
  Check(Pos('한글 제목', Map.ToOutline) > 0, 'the outline');
  Svg := Map.ToSvg('sans-serif');
  Check((Pos('<svg', Svg) > 0) and (Pos('한글 제목', Svg) > 0), 'the picture');
end;

procedure TestPicture;
var
  Words: string;
  I: Integer;
begin
  Words := '';
  for I := 1 to 40 do
    Words := Words + 'word' + IntToStr(I) + ' ';
  Load('- Root'#10'  - ' + Words + #10'  - ' + StringOfChar('x', 300) + #10'  - B'#10);
  Check(Length(TMapNode(Map.Picture.Root.Children[0]).Lines) > 2, 'a long title breaks');
  Check(TMapNode(Map.Picture.Root.Children[0]).Width < 440, 'and stays narrow');
  Check(TMapNode(Map.Picture.Root.Children[1]).Width < 440, 'so does a long word');
  Check(Length(TMapNode(Map.Picture.Root.Children[1]).Lines) > 2, 'which is cut');
end;

begin
  Application.Initialize;
  Watcher := TWatcher.Create;
  Form := TForm.CreateNew(nil);
  try
    Form.SetBounds(0, 0, 900, 700);
    Map := TMindMapView.Create(Form);
    Map.Parent := Form;
    Map.Align := alClient;
    Map.OnChange := Watcher.Changed;
    Map.OnReject := Watcher.Rejected;
    Map.OnLink := Watcher.Linked;
    Form.Show;
    TestKeys;
    TestMouse;
    TestScale;
    TestParts;
    TestSheets;
    TestFiles;
    TestPicture;
  finally
    Form.Free;
    Watcher.Free;
  end;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
