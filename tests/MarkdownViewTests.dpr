{ Tests of the page of the Markdown editor, without a screen: where the text stands, the mouse,
  the keys and what an input method does. Build with VCL_HEADLESS defined; see run.sh. }
program MarkdownViewTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Types, System.UITypes, Vcl.Backend, Vcl.Backend.Headless, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Clipbrd, Office.Markdown.Types, Office.Markdown.Edit,
  Office.MarkdownView;

type
  TWatcher = class
    Link: string;
    procedure Linked(Sender: TObject; const ALink: string);
  end;

var
  Checks, Failures: Integer;
  Form: TForm;
  View: TOfficeMarkdownView;
  Watcher: TWatcher;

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
  Result := View.Widget as THeadlessWidget;
end;

procedure Load(const Text: string);
begin
  View.Load(Text);
  View.SetFocus;
end;

function Place: string;
begin
  Result := Format('%d:%d', [View.Editor.Caret.Leaf, View.Editor.Caret.Offset]);
end;

procedure Click(X, Y: Integer; Shift: TShiftState = []);
begin
  Widget.Host.MouseDown(mbLeft, [ssLeft] + Shift, X, Y);
  Widget.Host.MouseUp(mbLeft, Shift, X, Y);
end;

{ The middle of the line at a place }
function At(Leaf, Offset: Integer): TPoint;
var
  R: TRect;
begin
  R := View.CaretRect(MdPlace(Leaf, Offset));
  Result := Point(R.Left, (R.Top + R.Bottom) div 2);
end;

procedure TestMouse;
var
  P, Q: TPoint;
begin
  Load('# Title'#10#10'Some words [here](https://example.com).'#10#10'- [ ] task'#10);
  P := At(1, 5);
  Click(P.X, P.Y);
  CheckText('1:5', Place, 'a click puts the caret there');
  Sleep(1);
  Click(P.X, P.Y);
  CheckText('words', View.Editor.SelectedText, 'two clicks select a word');
  Click(P.X, P.Y);
  CheckText('Some words here.', View.Editor.SelectedText,
    'three all of the text');
  P := At(0, 1);
  Q := At(1, 4);
  Widget.Host.MouseDown(mbLeft, [ssLeft], P.X, P.Y);
  Widget.Host.MouseMove([ssLeft], Q.X, Q.Y);
  Widget.Host.MouseUp(mbLeft, [], Q.X, Q.Y);
  CheckText('0:1', Format('%d:%d', [View.Editor.Anchor.Leaf, View.Editor.Anchor.Offset]), 'dragging');
  CheckText('1:4', Place, 'selects over blocks');
  P := At(1, 12);
  Click(P.X + 2, P.Y, [ssCtrl]);
  CheckText('https://example.com', Watcher.Link, 'Command opens a link');
  P := At(2, 0);
  Click(P.X - 14, P.Y);
  Check(View.Editor.Leaves[2].Parent.Checked, 'the box of a task');
  { Another place than before, so that this is one click }
  Click(P.X + 60, View.ClientHeight - 5);
  CheckText('3:0', Place, 'below the text there is a new line');
end;

procedure TestKeys;
var
  I: Integer;
  Text: string;
begin
  Load('abc'#10#10'x'#10#10'abcdef'#10);
  View.Editor.MoveTo(MdPlace(0, 3));
  Widget.UserKey(vkDown);
  CheckText('1:1', Place, 'down, to a shorter line');
  Widget.UserKey(vkDown);
  CheckText('2:3', Place, 'and where it was in a longer one');
  Widget.UserKey(vkUp);
  Widget.UserKey(vkUp);
  CheckText('0:3', Place, 'and up again');
  Widget.UserKey(vkUp);
  CheckText('0:0', Place, 'above the first line is the start');
  Widget.UserKey(vkEnd);
  CheckText('0:3', Place, 'the end of the line');
  Widget.UserKey(vkRight);
  CheckText('1:0', Place, 'on to the next block');
  Widget.UserKey(vkLeft, [ssShift]);
  Check(View.Editor.HasSelection, 'selecting with Shift');

  Text := '';
  for I := 1 to 60 do
    Text := Text + 'word' + IntToStr(I) + ' ';
  Load(Text);
  Widget.UserKey(vkDown);
  Check((View.Editor.Caret.Leaf = 0) and (View.Editor.Caret.Offset > 40), 'the second line');
  I := View.Editor.Caret.Offset;
  Widget.UserKey(vkEnd);
  Widget.UserKey(vkHome);
  Check(View.Editor.Caret.Offset = I, 'its end belongs to it');
  Load('| a | b |'#10'| - | - |'#10'| c | d |'#10);
  View.Editor.MoveTo(MdPlace(1, 0));
  Widget.UserKey(vkDown);
  CheckText('3:0', Place, 'down in a column');
  Widget.UserKey(vkUp);
  CheckText('1:0', Place, 'and up');
  View.Editor.MoveTo(MdPlace(3, 0));
  Widget.UserKey(vkDown);
  CheckText('4:0', Place, 'and out of the table');
end;

{ As the input method of the Mac does it for Hangul }
procedure TestComposing;
var
  Before, Behind: TRect;
begin
  Load('가다'#10);
  View.Editor.MoveTo(MdPlace(0, 3));
  Before := View.CaretRect(View.Editor.Caret);
  Widget.Host.TextComposition('ㄴ');
  Widget.Host.TextComposition('나');
  Behind := View.CaretRect(View.Editor.Caret);
  Check(Behind.Left > Before.Left, 'the caret is behind what is being put together');
  CheckText('가다'#10, View.Editor.Save, 'which is not in the document yet');
  Widget.Host.TextComposition('');
  Widget.Host.TextInput('나');
  CheckText('가나다'#10, View.Editor.Save, 'and then it is');
  Load('```'#10'ab'#10'```'#10);
  View.Editor.MoveTo(MdPlace(0, 1));
  Widget.Host.TextComposition('하');
  Check(View.CaretRect(View.Editor.Caret).Left > 0, 'also in code');
  Widget.Host.TextComposition('');
end;

procedure TestClipboard;
begin
  Load('one **two**'#10#10'- three'#10);
  View.Editor.SelectAll;
  Widget.UserKey(Ord('C'), [ssCtrl]);
  CheckText('one **two**'#10#10'- three', Clipboard.AsText, 'the clipboard has Markdown');
  Widget.UserKey(Ord('X'), [ssCtrl]);
  CheckText('', Trim(View.Editor.Save), 'cut');
  Clipboard.AsText := '# From elsewhere'#10#10'text';
  Widget.UserKey(Ord('V'), [ssCtrl]);
  CheckText('# From elsewhere'#10#10'text', Trim(View.Editor.Save), 'Markdown keeps its meaning');
  View.Editor.SelectAll;
  Widget.UserKey(Ord('V'), [ssCtrl, ssShift]);
  Check(Pos('\# From', View.Editor.Save) = 1, 'unless it is only text');
end;

procedure TestPage;
var
  I: Integer;
  Text: string;
  Old: Double;
begin
  Text := '';
  for I := 1 to 300 do
    Text := Text + Format('## Part %d'#10#10'Some text in it.'#10#10, [I]);
  Load(Text);
  View.CaretRect(MdPlace(0, 0));
  Check(View.ContentHeight > 10000, 'a long document');
  Old := View.ContentHeight;
  View.ScrollToLeaf(400);
  Check(Abs(View.CaretRect(MdPlace(400, 0)).Top - 20) < 20, 'a block at the top');
  View.Editor.MoveTo(MdPlace(401, 0));
  Widget.UserKey(vkReturn);
  View.CaretRect(MdPlace(0, 0));
  Check((View.ContentHeight > Old) and (View.ContentHeight < Old + 60), 'a line more');
  View.Editor.Undo;
  View.CaretRect(MdPlace(0, 0));
  Check(Abs(View.ContentHeight - Old) < 0.01, 'and as before');
  View.Scale := 2;
  Check(View.CaretRect(MdPlace(401, 0)).Height > 30, 'larger');
  View.Scale := 1;
  Widget.UserKey(vkEnd, [ssCtrl]);
  Check(View.CaretRect(View.Editor.Caret).Bottom <= View.ClientHeight, 'the caret is seen');
  Load('![x](missing.png) ![y](https://example.com/a.png)'#10);
  Check(View.CaretRect(MdPlace(0, 3)).Left > 0, 'pictures that are not there');
end;

begin
  Application.Initialize;
  Watcher := TWatcher.Create;
  Form := TForm.CreateNew(nil);
  try
    Form.SetBounds(0, 0, 900, 700);
    View := TOfficeMarkdownView.Create(Form);
    View.Parent := Form;
    View.Align := alClient;
    View.OnLink := Watcher.Linked;
    Form.Show;
    TestMouse;
    TestKeys;
    TestComposing;
    TestClipboard;
    TestPage;
  finally
    Form.Free;
    Watcher.Free;
  end;
  WriteLn('MarkdownViewTests: ', Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
