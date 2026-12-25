{ What a model can do with a web page }
unit Office.Ai.Htmls;

interface

uses
  SysUtils, Classes, Math, StrUtils, Office.Json, Office.Ai.Types, Office.Ai.Loop,
  Office.Ai.Editor, Office.Html.Map, Office.Html.Edit, Office.HtmlView;

type
  THtmlSkill = class(TAiEditorSkill)
  private
    FView: THtmlView;
    { The page as it was when edits began, and what they put into it }
    FText: string;
    FPatches: THtmlPatches;
    function ElementArg(Op: TJson; const Key: string = 'sid'): THtmlElement;
    function TextOfArg(Op: TJson; const Key: string): string;
    procedure AddPatch(const Patch: THtmlPatch);
    procedure ReplaceText(Op: TJson);
    procedure DoOp(Op: TJson);
    procedure Edit(Input: TJson; var Answer: TAiToolAnswer);
    procedure WritePage(Input: TJson; var Answer: TAiToolAnswer);
    procedure ReadSource(Input: TJson; var Answer: TAiToolAnswer);
    function Outline(Root, Depth, Limit: Integer): string;
  protected
    procedure DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer); override;
    procedure UndoStep; override;
    function Mark: string; override;
  public
    constructor Create(View: THtmlView);
    function Prompt: string; override;
    function Context: string; override;
  end;

{ The page has marks for parts that no model may read. }
function HasHiddenHtml(const Text: string): Boolean;
{ Without the data of pictures that are in the text itself }
function ShownHtml(const Text: string): string;

implementation

const
  OpLimit = 60;
  PageLines = 400;
  PageBytes = 40000;
  DataMark = '[data left out]';

function HasHiddenHtml(const Text: string): Boolean;
begin
  Result := (Pos('data-gx-redact', LowerCase(Text)) > 0) or (Pos('gx:redact:', Text) > 0);
end;

function ShownHtml(const Text: string): string;
var
  First, Last, From: Integer;
begin
  Result := '';
  From := 1;
  repeat
    First := PosEx(';base64,', Text, From);
    if First = 0 then
      Break;
    First := First + Length(';base64,');
    Last := First;
    while (Last <= Length(Text)) and (Text[Last] in ['A'..'Z', 'a'..'z', '0'..'9', '+', '/',
      '=', '%']) do
      Inc(Last);
    Result := Result + Copy(Text, From, First - From);
    if Last - First > 200 then
      Result := Result + DataMark
    else
      Result := Result + Copy(Text, First, Last - First);
    From := Last;
  until False;
  Result := Result + Copy(Text, From, MaxInt);
end;

function Occurrences(const What, Text: string): Integer;
var
  At: Integer;
begin
  Result := 0;
  At := Pos(What, Text);
  while At > 0 do
  begin
    Inc(Result);
    At := PosEx(What, Text, At + Length(What));
  end;
end;

constructor THtmlSkill.Create(View: THtmlView);
begin
  inherited Create;
  FView := View;
  AddTool('get_outline', 'The elements of the page, one for each line: its lines in the ' +
    'source, its number (sid), its tag with id and class, and the beginning of its text.',
    Fields(['from_sid int only what is in this element', 'depth int how deep to go']));
  AddTool('read_source', 'Read a part of the source with the numbers of the lines, by lines or ' +
    'by sid. Long parts come in pieces.', Fields(['first int line, from 1', 'last int',
      'sid int']));
  AddTool('apply_ops', 'Change the source with a list of ops, all or nothing, as one step. ' +
    'Every op refers to the page as it was before the call. str_replace {old, new, sid?, ' +
    'replace_all?}: old must be there exactly once, or once in the element. replace_element ' +
    '{sid, html}. set_inner_html {sid, html}. set_text {sid, text}: written as text, not as ' +
    'HTML. insert_html {sid, position, html}. remove {sid}. move {sid, position: ' +
    'before|after, ref_sid}. set_attr {sid, name, value or null}. set_style {sid, styles: ' +
    '{property: value or null}}.',
    Fields([ListField('*ops', ['*op str_replace|replace_element|set_inner_html|set_text|' +
      'insert_html|remove|move|set_attr|set_style', 'sid int', 'ref_sid int', 'old text',
      'new text', 'replace_all bool', 'html text', 'text text',
      'position before|after|prepend|append', 'name text', 'value text?',
      'styles json {"type":"object","additionalProperties":{"type":["string","null"]}}'],
      OpLimit)]));
  AddTool('write_page', 'Write the whole page: a new one into an empty document, or a full ' +
    'redesign that the user asked for. The document from <!doctype html> to </html>. Edits go ' +
    'through apply_ops.', Fields(['*html text']));
end;

function THtmlSkill.Prompt: string;
begin
  Result := 'You are the assistant inside Arti Office HTML, an editor for web pages in one ' +
    'file. The user sees the page and its source next to it. You change the source with ' +
    'tools.'#10#10 +
    '- Each request carries an outline of the page. Read the source before you change it, and ' +
    'never guess text you have not read.'#10 + DataRule + #10 +
    '- Name elements by sid. Use str_replace for scattered text, for rules in <style> and for ' +
    'scripts. Put changes that belong together into one call.'#10 +
    '- Never touch markup, indents and the order of attributes the user did not ask about. ' +
    'Keep the classes, variables and fonts of the page, and add rules to its <style> instead ' +
    'of inline styles.'#10 +
    '- Add no scripts or files from the network unless the user asks. "' + DataMark + '" ' +
    'stands for the data of a picture: never write it or base64 data yourself. Change how a ' +
    'picture looks with set_style or set_attr and leave its src alone.'#10#10 +
    'When you write or restyle a page:'#10 +
    '- Design it: a clear beginning, a deliberate order of sizes, one accent color, the same ' +
    'radius, spacing and shadows everywhere, and white space that groups things. Colors, fonts ' +
    'and sizes are variables in :root. Text must contrast with what is behind it.'#10 +
    '- Let the layouts of sections differ. It has to work on a phone: grid and flex with min() ' +
    'and clamp(), no fixed width of the page, pictures with max-width: 100%.'#10 +
    '- Real tables as <table>, charts as inline <svg> with real data. Never invent facts or ' +
    'numbers.'#10 +
    '- What is meant for paper gets @page { size: A4 portrait; margin: 15mm }, block after ' +
    'block without absolute places, headings with break-after: avoid, and break-inside: avoid ' +
    'on cards and rows.'#10 +
    '- Ask first only when it is unclear what the page is for.'#10 + EditRule + #10 + TalkRule;
end;

function LineOf(const Text: string; Place: Integer): Integer;
var
  I: Integer;
begin
  Result := 1;
  for I := 1 to Min(Place, Length(Text)) do
    if Text[I] = #10 then
      Inc(Result);
end;

function THtmlSkill.Outline(Root, Depth, Limit: Integer): string;
var
  Text: string;
  Map: THtmlMap;
  Line, At: Integer;
  Count: Integer;

  { Elements come in the order of the source, so that the lines are counted once. }
  function NextLine(Place: Integer): Integer;
  begin
    while At < Place do
    begin
      Inc(At);
      if Text[At] = #10 then
        Inc(Line);
    end;
    Result := Line;
  end;

var
  I, J, Base, First: Integer;
  Item: THtmlElement;
  Shown, Value, Row: string;
begin
  Text := FView.Text;
  Map := FView.Map;
  Result := '';
  Line := 1;
  At := 0;
  Count := 0;
  Base := 0;
  if Root > 0 then
    Base := Map.Find(Root).Depth;
  for I := 0 to Map.Count - 1 do
  begin
    Item := Map[I];
    if (Root > 0) and (Item.Sid <> Root) and not Map.IsInside(Item.Sid, Root) then
      Continue;
    if (Depth > 0) and (Item.Depth - Base > Depth) then
      Continue;
    if Count = Limit then
      Exit(Result + '(cut: use get_outline with from_sid or depth, or read_source)');
    Inc(Count);
    First := NextLine(Item.Range.First);
    Row := Format('%sL%d-%d sid=%d %s', [StringOfChar(' ', Min(20, Item.Depth - Base)), First,
      First + Occurrences(#10, SpanText(Text, Item.Range)), Item.Sid, Item.Tag]);
    Value := ElementAttr(Text, Item, 'id');
    if Value <> '' then
      Row := Row + '#' + ShortLine(Value, 40);
    Value := ElementAttr(Text, Item, 'class');
    if Value <> '' then
      Row := Row + '.' + ShortLine(StringReplace(Value, ' ', '.', [rfReplaceAll]), 60);
    Shown := '';
    for J := 0 to High(Item.Texts) do
      Shown := Shown + Copy(SpanText(Text, Item.Texts[J]), 1, 400);
    if (Trim(Shown) <> '') and (Item.Tag <> 'script') and (Item.Tag <> 'style') then
      Row := Row + ' "' + ShortLine(ShownHtml(Shown), 60) + '"';
    Result := Result + Row + #10;
  end;
end;

function THtmlSkill.Context: string;
var
  Lines: string;
  Item: THtmlElement;
begin
  FView.Flush;
  if Trim(FView.Text) = '' then
    Exit('The document is empty. Write a page with write_page.');
  Lines := TrimRight(Outline(0, 0, 250));
  Result := Format('The page has %d lines.'#10, [LineOf(FView.Text, Length(FView.Text))]) +
    Quoted('outline', Lines);
  Item := FView.Map.Find(FView.Selected);
  if (FView.Selected > 0) and (Item <> nil) then
    Result := Result + Format(#10'The user has selected sid %d:'#10, [Item.Sid]) +
      Quoted('selection', CutText(ShownHtml(SpanText(FView.Text, Item.Range)), 3000));
end;

function THtmlSkill.Mark: string;
begin
  FView.Flush;
  Result := HashText(FView.Text);
end;

procedure THtmlSkill.UndoStep;
begin
  FView.Undo;
end;

function THtmlSkill.ElementArg(Op: TJson; const Key: string): THtmlElement;
begin
  Result := FView.Map.Find(NeedInt(Op, Key));
  if Result = nil then
    raise EAiTool.CreateFmt('there is no element with %s %d', [Key, NeedInt(Op, Key)]);
end;

{ Text that may be empty but must be there, and must not have what stands for data }
function THtmlSkill.TextOfArg(Op: TJson; const Key: string): string;
begin
  if not HasArg(Op, Key) then
    raise EAiTool.Create(Key + ' is missing');
  Result := StringReplace(TextArg(Op, Key), #13#10, #10, [rfReplaceAll]);
  if Pos(DataMark, Result) > 0 then
    raise EAiTool.Create('"' + DataMark + '" only stands for data and cannot be written; change ' +
      'a smaller part, or use set_attr and set_style');
end;

procedure THtmlSkill.AddPatch(const Patch: THtmlPatch);
begin
  SetLength(FPatches, Length(FPatches) + 1);
  FPatches[High(FPatches)] := Patch;
end;

procedure THtmlSkill.ReplaceText(Op: TJson);
var
  Old, New, Part: string;
  Shift, At, Count: Integer;
  Item: THtmlElement;
begin
  Old := TextOfArg(Op, 'old');
  New := TextOfArg(Op, 'new');
  if Old = '' then
    raise EAiTool.Create('old is empty');
  Shift := 0;
  Part := FText;
  if HasArg(Op, 'sid') and not IsNullArg(Op, 'sid') then
  begin
    Item := ElementArg(Op);
    Shift := Item.Range.First;
    Part := SpanText(FText, Item.Range);
  end;
  Count := Occurrences(Old, Part);
  if Count = 0 then
    raise EAiTool.Create('old was not found; read the source again');
  if (Count > 1) and not BoolArg(Op, 'replace_all') then
    raise EAiTool.CreateFmt('old is there %d times; take more around it, name a sid, or set ' +
      'replace_all', [Count]);
  At := Pos(Old, Part);
  while At > 0 do
  begin
    AddPatch(HtmlPatch(Shift + At - 1, Shift + At - 1 + Length(Old), New));
    At := PosEx(Old, Part, At + Length(Old));
  end;
end;

procedure THtmlSkill.DoOp(Op: TJson);
const
  Places: array[THtmlPosition] of string = ('before', 'after', 'prepend', 'append');
var
  Name, Place: string;
  Ops: THtmlOps;
  One: THtmlOp;
  Found: THtmlPatches;
  Position, Each: THtmlPosition;
  Settings: THtmlSettings;
  Styles: TJson;
  Item: THtmlElement;
  I: Integer;
begin
  Name := NeedText(Op, 'op');
  if Name = 'str_replace' then
  begin
    ReplaceText(Op);
    Exit;
  end;
  Item := ElementArg(Op);
  One := Default(THtmlOp);
  if Name = 'replace_element' then
  begin
    AddPatch(HtmlPatch(Item.Range.First, Item.Range.Last, TextOfArg(Op, 'html')));
    Exit;
  end
  else if Name = 'set_inner_html' then
    One := OpInner(Item.Sid, TextOfArg(Op, 'html'))
  else if Name = 'set_text' then
    One := OpInner(Item.Sid, EscapeHtml(TextOfArg(Op, 'text')))
  else if Name = 'remove' then
    One := OpRemoveElement(Item.Sid)
  else if Name = 'set_attr' then
  begin
    if IsNullArg(Op, 'value') then
      One := OpNoAttr(Item.Sid, NeedText(Op, 'name'))
    else
      One := OpAttr(Item.Sid, NeedText(Op, 'name'), TextOfArg(Op, 'value'));
  end
  else if Name = 'set_style' then
  begin
    Styles := Member(Op, 'styles');
    if (Styles = nil) or (Styles.Kind <> jkObject) or (Styles.Count = 0) then
      raise EAiTool.Create('styles must be an object with at least one property');
    Settings := nil;
    for I := 0 to Styles.Count - 1 do
      if IsText(Styles[I]) and (Styles[I].AsString <> '') then
        AddSetting(Settings, Styles.Keys[I], Styles[I].AsString)
      else
        AddNoSetting(Settings, Styles.Keys[I]);
    One := OpStyle(Item.Sid, Settings);
  end
  else if (Name = 'insert_html') or (Name = 'move') then
  begin
    Place := TextArg(Op, 'position', 'after');
    Position := hpAfter;
    for Each := Low(Each) to High(Each) do
      if Places[Each] = Place then
        Position := Each;
    if Places[Position] <> Place then
      raise EAiTool.Create('position must be before, after, prepend or append');
    if Name = 'insert_html' then
      One := OpInsertHtml(Item.Sid, Position, TextOfArg(Op, 'html'))
    else
      One := OpMove(Item.Sid, Position, ElementArg(Op, 'ref_sid').Sid);
  end
  else
    raise EAiTool.CreateFmt('unknown op "%s"', [Name]);
  Ops := nil;
  AddOp(Ops, One);
  case CompileOps(FText, FView.Map, Ops, Found) of
    hbNone: ;
    hbNoChange: Exit;
    hbVoid: raise EAiTool.CreateFmt('<%s> cannot hold anything', [Item.Tag]);
    hbNoSuchElement: raise EAiTool.Create('there is no such element');
  else
    raise EAiTool.Create('this cannot be done with this element');
  end;
  for I := 0 to High(Found) do
    AddPatch(Found[I]);
end;

{ One step: only what lies between the first and the last difference is replaced. }
procedure THtmlSkill.Edit(Input: TJson; var Answer: TAiToolAnswer);
var
  Ops: TJson;
  I, Failed: Integer;
  Problems, Text: string;
  Sorted: THtmlPatches;
begin
  Ops := Member(Input, 'ops');
  if not IsList(Ops) or (Ops.Count = 0) or (Ops.Count > OpLimit) then
    raise EAiTool.CreateFmt('ops must be a list of 1 to %d entries', [OpLimit]);
  FView.Flush;
  FText := FView.Text;
  FPatches := nil;
  Failed := 0;
  Problems := '';
  for I := 0 to Ops.Count - 1 do
    try
      DoOp(Ops[I]);
    except
      on E: EAiTool do
      begin
        Inc(Failed);
        Problems := Problems + Format(#10'ops[%d]: %s', [I, E.Message]);
      end;
    end;
  Sorted := SortPatches(FPatches);
  if (Failed = 0) and not ArePatchesValid(Sorted, Length(FText)) then
  begin
    Failed := 1;
    Problems := #10'two of the ops change the same part; join them into one';
  end;
  Answer.Summary := Format('HTML 편집 %d건', [Ops.Count]);
  if Failed > 0 then
  begin
    Answer.Output := 'Refused, and nothing was changed. Send the whole list again with these ' +
      'corrected:' + Problems;
    Answer.IsError := True;
    Answer.Summary := 'HTML 편집 거절됨';
    Exit;
  end;
  Text := ApplyPatches(FText, Sorted);
  if Text = FText then
  begin
    Answer.Output := 'Nothing has changed: the page is like this already.';
    Exit;
  end;
  FView.ReplaceRange(0, Length(FText), Text);
  Answer.HasChanged := FView.Text <> FText;
  if Answer.HasChanged then
    Stepped;
  Answer.Output := 'Done. Elements that stay keep their sid; new ones have new sids. The page ' +
    'now:'#10 + Quoted('outline', TrimRight(Outline(0, 0, 120)));
end;

procedure THtmlSkill.WritePage(Input: TJson; var Answer: TAiToolAnswer);
var
  Html, Before: string;
begin
  Html := Trim(TextOfArg(Input, 'html'));
  if (Pos('<html', LowerCase(Html)) = 0) or (Pos('</html>', LowerCase(Html)) = 0) then
    raise EAiTool.Create('html must be a whole document from <!doctype html> to </html>');
  FView.Flush;
  Before := FView.Text;
  FView.ReplacePage(Html + #10);
  Answer.HasChanged := FView.Text <> Before;
  if Answer.HasChanged then
    Stepped;
  Answer.Output := 'Done. The page now:'#10 + Quoted('outline', TrimRight(Outline(0, 0, 120)));
  Answer.Summary := '페이지 쓰기';
end;

procedure THtmlSkill.ReadSource(Input: TJson; var Answer: TAiToolAnswer);
var
  Lines: TStringArray;
  First, Last, I: Integer;
  Text: string;
  Item: THtmlElement;
begin
  FView.Flush;
  First := IntArg(Input, 'first', 1);
  Last := IntArg(Input, 'last', First + PageLines - 1);
  if HasArg(Input, 'sid') and not IsNullArg(Input, 'sid') then
  begin
    Item := ElementArg(Input);
    I := LineOf(FView.Text, Item.Range.First);
    First := Max(First, I);
    Last := LineOf(FView.Text, Item.Range.Last);
  end;
  { No data has an end of a line in it, so the numbers stay. }
  Lines := ShownHtml(FView.Text).Split([#10]);
  First := Max(1, First);
  Last := Min(Last, Length(Lines));
  if First > Last then
    raise EAiTool.CreateFmt('there are only %d lines', [Length(Lines)]);
  Text := '';
  for I := First to Last do
  begin
    Text := Text + Format('%d| %s'#10, [I, Lines[I - 1]]);
    if ((I - First + 1 >= PageLines) or (Length(Text) > PageBytes)) and (I < Last) then
    begin
      Answer.Output := Format('A part: go on with first = %d, last = %d.'#10, [I + 1, Last]);
      Last := I;
      Break;
    end;
  end;
  Answer.Output := Answer.Output + Quoted('source', TrimRight(Text));
  Answer.Summary := Format('소스 읽기 (%d~%d줄)', [First, Last]);
end;

procedure THtmlSkill.DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer);
var
  Root: Integer;
begin
  if Name = 'get_outline' then
  begin
    FView.Flush;
    Root := 0;
    if HasArg(Input, 'from_sid') and not IsNullArg(Input, 'from_sid') then
      Root := ElementArg(Input, 'from_sid').Sid;
    Answer.Output := Quoted('outline', TrimRight(Outline(Root, IntArg(Input, 'depth', 0), 600)));
    Answer.Summary := '페이지 구조 읽기';
  end
  else if Name = 'read_source' then
    ReadSource(Input, Answer)
  else if Name = 'apply_ops' then
    Edit(Input, Answer)
  else if Name = 'write_page' then
    WritePage(Input, Answer)
  else
    raise EAiTool.CreateFmt('there is no tool "%s"', [Name]);
end;

end.
