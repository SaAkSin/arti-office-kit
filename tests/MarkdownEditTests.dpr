{ The tests of what the Markdown editor does to a document. They look at the file that is saved.
  Run with run.sh. }
program MarkdownEditTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Office.Markdown.Types, Office.Markdown.Writer, Office.Markdown.Edit;

var
  Checks, Failures: Integer;
  Editor: TMdEditor;

procedure Check(const What, Wanted, Got: string);
begin
  Inc(Checks);
  if Wanted = Got then
    Exit;
  Inc(Failures);
  WriteLn('FAILED ', What);
  WriteLn('  wanted ', StringReplace(Wanted, #10, '\n', [rfReplaceAll]));
  WriteLn('  got    ', StringReplace(Got, #10, '\n', [rfReplaceAll]));
end;

{ Loads a text and puts the caret behind a word, or selects the word }
procedure Open(const Text: string; const Word: string = ''; Selected: Boolean = False);
begin
  Editor.Load(Text);
  if Word = '' then
    Exit;
  if not Editor.Find(Word, True) then
    raise Exception.Create('Not found: ' + Word);
  if not Selected then
    Editor.MoveTo(Editor.Caret);
end;

{ Compares the file, and what it is after undoing everything }
procedure Saved(const What, Wanted: string);
var
  Now: string;
begin
  Now := Editor.Save;
  Check(What, Wanted, Now);
  while Editor.CanUndo do
    Editor.Undo;
  Check(What + ', undone', BoolToStr(False, True), BoolToStr(Editor.Modified, True));
  while Editor.CanRedo do
    Editor.Redo;
  Check(What + ', done again', Now, Editor.Save);
end;

{ As a person types it }
procedure TypeText(const Text: string);
var
  I, Size: Integer;
begin
  I := 1;
  while I <= Length(Text) do
  begin
    Size := 1;
    while (I + Size <= Length(Text)) and (Ord(Text[I + Size]) and $C0 = $80) do
      Inc(Size);
    if Text[I] = #10 then
      Editor.Split
    else
      Editor.InsertText(Copy(Text, I, Size));
    Inc(I, Size);
  end;
end;

procedure TestTyping;
begin
  Open('');
  TypeText('# 제목'#10'글 **굵게** 끝'#10'- 하나'#10'둘'#10#10'다음');
  Saved('typing Markdown', '# 제목'#10#10'글 **굵게** 끝'#10#10'- 하나'#10'- 둘'#10#10'다음'#10);
  Open('');
  TypeText('1. a'#10'b');
  Editor.Indent;
  Saved('a list in a list', '1. a'#10'   1. b'#10);
  Open('');
  TypeText('[ ] a'#10'b');
  Editor.ToggleTask(1);
  Saved('tasks', '- [ ] a'#10'- [x] b'#10);
  Open('');
  TypeText('> a'#10#10'b');
  Saved('a quote ends with an empty line', '> a'#10#10'b'#10);
  Open('');
  TypeText('```js'#10'if (a)'#10'  b'#10'c');
  Saved('code keeps its indentation', '```js'#10'if (a)'#10'  b'#10'  c'#10'```'#10);
  Open('');
  TypeText('---');
  TypeText('a');
  Saved('a rule', '---'#10#10'a'#10);
  Open('');
  TypeText('a *b* `c` ~~d~~ ==e== [[f]] $x$');
  Saved('signs', 'a *b* `c` ~~d~~ ==e== [[f]] $x$'#10);
  Open('');
  TypeText('2 * 3 * 4');
  Check('a sign between spaces is text', '2 * 3 * 4', Editor.Plain(0));
  Open('');
  TypeText('- ');
  Editor.Undo;
  Check('the first undo brings the sign back', '- ', Editor.Plain(0));
  Open('');
  TypeText('abc');
  Editor.Undo;
  Check('typing is one step', '', Editor.Plain(0));
end;

procedure TestKeys;
begin
  Open('# ab'#10'c', 'a');
  Editor.Split;
  Saved('Enter in a heading', '# a'#10#10'# b'#10#10'c');
  Open('# ab'#10'c', 'ab');
  TypeText(#10'x');
  Saved('Enter behind a heading', '# ab'#10#10'x'#10#10'c');
  Open('a'#10#10'b'#10, 'a');
  Editor.DeleteForward;
  Saved('Delete joins', 'ab'#10);
  Open('- a'#10'- b'#10, 'a');
  Editor.MoveTo(MdPlace(1, 0));
  Editor.DeleteBackward;
  Saved('Backspace takes an item out', '- a'#10#10'b'#10);
  Open('- a'#10'  - b'#10'- c'#10, 'b');
  Editor.Outdent;
  Saved('Shift+Tab', '- a'#10'- b'#10'- c'#10);
  Open('한글', '한글');
  Editor.DeleteBackward;
  Check('Backspace deletes a whole character', '한', Editor.Plain(0));
  Open('a'#$F0#$9F#$91#$A9#$E2#$80#$8D#$F0#$9F#$92#$BB, 'a');
  Editor.DeleteForward;
  Check('and joined signs together', 'a', Editor.Plain(0));
  Open('one two', 'two');
  Editor.DeleteBackward(True);
  Check('a word', 'one ', Editor.Plain(0));
  Open('a  '#10'b'#10, 'a');
  Editor.InsertBreak;
  Check('Shift+Enter', 'a' + ThingSign + ThingSign + 'b', Editor.Plain(0));
  Open('- a'#10#10'text'#10, 'a');
  Editor.Select(MdPlace(0, 0), MdPlace(1, 2));
  Editor.DeleteSelection;
  Saved('deleting over blocks', '- xt'#10);
end;

procedure TestLooks;
begin
  Open('one two three', 'two', True);
  Editor.ToggleMark(mmBold);
  Saved('bold', 'one **two** three');
  Editor.ToggleMark(mmBold);
  Check('and back', 'one two three', Editor.Save);
  Open('one two', 'two', True);
  Editor.SetLink('https://example.com');
  Check('the link', 'https://example.com', Editor.CurrentLink);
  Saved('a link', 'one [two](https://example.com)');
  Editor.SetLink('');
  Check('no link', 'one two', Editor.Save);
  Open('a'#10#10'b'#10#10'c'#10);
  Editor.SelectAll;
  Editor.ToggleList(nkNumbers);
  Saved('a list', '1. a'#10'2. b'#10'3. c'#10);
  Editor.ToggleList(nkBullets);
  Check('another list', '- a'#10'- b'#10'- c'#10, Editor.Save);
  Editor.ToggleList(nkBullets);
  Check('no list', 'a'#10#10'b'#10#10'c'#10, Editor.Save);
  Editor.ToggleQuote;
  Check('a quote', '> a'#10'>'#10'> b'#10'>'#10'> c'#10, Editor.Save);
  Editor.ToggleQuote;
  Editor.ToggleCode;
  Check('code', '```'#10'a'#10'b'#10'c'#10'```'#10, Editor.Save);
  Open('a'#10#10'b'#10, 'b');
  Editor.SetHeading(2);
  Check('the level', '2', IntToStr(Editor.HeadingLevel));
  Editor.MoveBlock(False);
  Saved('a heading moved up', '## b'#10#10'a'#10);
end;

procedure TestTables;
const
  Table = '| a | b |'#10'| --- | --- |'#10'| c | d |'#10;
begin
  Open(Table, 'd');
  Editor.Indent;
  Editor.InsertText('e|f');
  Saved('Tab in the last cell', '| a | b |'#10'| --- | --- |'#10'| c | d |'#10'| e\|f | |'#10);
  Open(Table, 'a');
  Editor.AddColumn(True);
  Editor.AlignColumn(maRight);
  Saved('a column', '| a | | b |'#10'| --- | ---: | --- |'#10'| c | | d |'#10);
  Open(Table, 'a');
  Editor.DeleteRow;
  Saved('without the first row', '| c | d |'#10'| --- | --- |'#10);
  Open(Table, 'b');
  Editor.DeleteColumn;
  Editor.DeleteColumn;
  Check('without its columns the table goes', '', Trim(Editor.Save));
  Open('a'#10#10 + Table + #10'z'#10);
  Editor.SelectAll;
  Editor.DeleteSelection;
  Saved('deleting over a table', '');
end;

procedure TestClipboard;
var
  Text: string;
begin
  Open('- a **b**'#10'- c'#10);
  Editor.SelectAll;
  Text := Editor.SelectedText;
  Editor.Select(Editor.LastPlace, Editor.LastPlace);
  TypeText(#10#10);
  Editor.Paste(Text);
  Check('copied blocks keep their looks', '- a **b**'#10'- c'#10#10'- a **b**'#10'- c'#10,
    Editor.Save);
  Open('a b', 'a');
  Editor.Paste('x'#13#10#13#10'y');
  Saved('lines become paragraphs', 'a'#10#10'x'#10#10'y'#10#10' b');
  Open('a', 'a');
  Editor.PasteMarkdown('# t'#10#10'- u'#10);
  Check('pasted Markdown', 'a'#10#10'# t'#10#10'- u', Trim(Editor.Save));
  Open('Ab ab **a**b'#10#10'`ab`');
  Check('replaced', '4', IntToStr(Editor.ReplaceAll('ab', 'x', False)));
  Saved('replacing', 'x x **x**'#10#10'`x`');
  Check('nothing found', 'False', BoolToStr(Editor.Find('zz', False), True));
end;

procedure TestRest;
var
  Words, Characters: Integer;
begin
  Open('---'#10'title: a'#10'---'#10#10'# t'#10);
  Check('properties', 'title: a', Editor.PropertiesText);
  Editor.SetPropertiesText('title: b');
  Saved('changed properties', '---'#10'title: b'#10'---'#10#10'# t'#10);
  Open('a'#10#10'*  b'#10, 'a');
  Editor.InsertText('x');
  Editor.ReplaceDocument('*  c'#10);
  Editor.InsertText('d');
  Saved('another document', '* dc'#10);
  Editor.Undo;
  Editor.Undo;
  Check('and back', 'ax'#10#10'*  b'#10, Editor.Save);
  Open('a[^1]'#10#10'[^1]: b'#10, 'a');
  Editor.InsertFootnote;
  Editor.InsertText('c');
  Saved('a note', 'a[^2][^1]'#10#10'[^1]: b'#10#10'[^2]: c'#10);
  Open('# a b'#10#10'다섯 글자'#10'c');
  Editor.CountWords(Words, Characters);
  Check('words', '5', IntToStr(Words));
  Check('headings', 'a b', Editor.Headings[0].Text);
  { What the original drops or changes }
  Open('<div>'#10'x'#10'</div>'#10#10'a <kbd>b</kbd>'#10);
  Editor.Select(Editor.LastPlace, Editor.LastPlace);
  Editor.InsertText('c');
  Saved('unknown tags stay', '<div>'#10'x'#10'</div>'#10#10'a <kbd>b</kbd>c'#10);
  Open('- a'#10'- [ ] b'#10, 'a');
  Editor.InsertText('x');
  Check('a list with some tasks stays one list', '2', IntToStr(Editor.LeafCount));
end;

begin
  Editor := TMdEditor.Create;
  try
    TestTyping;
    TestKeys;
    TestLooks;
    TestTables;
    TestClipboard;
    TestRest;
  finally
    Editor.Free;
  end;
  WriteLn('MarkdownEditTests: ', Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
