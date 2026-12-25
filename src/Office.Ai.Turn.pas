{ The turn of a model that has no tools of its own: what it is told, and how its answer is read.

  Claude Code, Codex and the connection with ChatGPT answer with one object that has "text" and "toolCalls".
  The program runs the tools itself and tells the results with the next turn. From
  claude-code-cli.ts and codex-app-server.ts of packages/ai-provider. }
unit Office.Ai.Turn;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Json, Office.Ai.Types;

const
  StructuredOutputTool = 'StructuredOutput';
  MaxTurnImages = 100;

  NoToolsInstructions =
    'You are the language-model backend embedded in an office application. You have no tools of ' +
    'your own: you cannot read or change files, run commands, browse the web or call any tool, ' +
    'and you must not try.';
  PlainInstructions = NoToolsInstructions + ' Answer the request directly.';

  StructuredInstructions =
    'You are the language-model backend embedded in an office application. You cannot read or ' +
    'change files, run commands or browse the web yourself, and you must not try. ' +
    'The caller supplies the conversation so far and the list of application tools. Give your ' +
    'whole answer by calling StructuredOutput exactly once; write nothing outside that call. ' +
    'Write the "text" property first and put the user-visible prose there. ' +
    'Put the application tool calls you request in "toolCalls"; each "inputJson" must be a ' +
    'JSON-encoded object matching that tool''s inputSchema; use only the listed tool names; ' +
    'return an empty "toolCalls" array when no tool is needed. ' +
    'Never write a tool call into "text": a call written as text is never run. ' +
    'The application tools are not tools of yours: do not call them directly, request them in ' +
    '"toolCalls" of the StructuredOutput call. ' +
    'The application runs the requested tools itself and reports their results in the next turn.';

type
  { The answer does not have the form that was asked for. }
  EAiStructure = class(Exception);

  { Reads the "text" of an answer while its JSON still comes }
  TTurnTextScanner = class
  private
    FPending: string;
    FState: (ssOpening, ssText, ssComplete, ssOff);
    function TakeOpening(var Raw: string): Boolean;
  public
    { More of the JSON. Returns the piece of the text that it completes }
    function Push(const Chunk: string): string;
    function Started: Boolean;
    { The quote at the end was read. }
    function Complete: Boolean;
  end;

{ The form of the answer. WithIds adds a name for each call, as Codex has it. }
function TurnSchema(Tools: TAiTools; WithIds: Boolean = False): TJson;
{ The tools as a list with name, description and inputSchema }
function ToolList(Tools: TAiTools): TJson;
{ The parts of the one message with everything: texts and pictures, as Claude takes them }
function TurnContent(Request: TAiRequest): TJson;
{ The same for a plain request: the conversation as texts, with the pictures }
function PlainContent(Request: TAiRequest): TJson;
{ Reads an answer. Adds the calls and returns the text. Raises EAiStructure }
function ReadTurn(const Raw: string; Tools: TAiTools; Calls: TAiCalls;
  const IdPrefix: string): string;
function ParseAll(const Text: string): TJson;

implementation

const
  AfterToolResults =
    'These are the results of the tool calls requested in the event before this one. The ' +
    'application has already run those calls exactly once: do not request them again. ' +
    'Continue from the results: request only the further calls that are still needed, or finish ' +
    'with an empty "toolCalls" array.';

function ParseAll(const Text: string): TJson;
begin
  try
    Result := TJson.Parse(Text);
  except
    on EJsonError do Result := nil;
  end;
end;

function TurnSchema(Tools: TAiTools; WithIds: Boolean): TJson;
var
  Properties, Calls, Item, Fields, Names, Required: TJson;
  I: Integer;

  function OfKind(const Kind: string): TJson;
  begin
    Result := TJson.CreateObject;
    Result.Put('type', Kind);
  end;

begin
  Result := OfKind('object');
  Properties := TJson.CreateObject;
  Result.Put('properties', Properties);
  Properties.Put('text', OfKind('string'));
  Calls := OfKind('array');
  Properties.Put('toolCalls', Calls);
  if (Tools = nil) or (Tools.Count = 0) then
    Calls.Put('maxItems', 0);
  Item := OfKind('object');
  Calls.Put('items', Item);
  Fields := TJson.CreateObject;
  Item.Put('properties', Fields);
  Required := TJson.CreateArray;
  if WithIds then
  begin
    Fields.Put('id', OfKind('string'));
    Required.Add(TJson.CreateString('id'));
  end;
  Fields.Put('name', OfKind('string'));
  if (Tools <> nil) and (Tools.Count > 0) then
  begin
    Names := TJson.CreateArray;
    for I := 0 to Tools.Count - 1 do
      Names.Add(TJson.CreateString(Tools[I].Name));
    Fields.Find('name').Put('enum', Names);
  end;
  Fields.Put('inputJson', OfKind('string'));
  Required.Add(TJson.CreateString('name'));
  Required.Add(TJson.CreateString('inputJson'));
  Item.Put('required', Required);
  Item.Put('additionalProperties', False);
  Required := TJson.CreateArray;
  Required.Add(TJson.CreateString('text'));
  Required.Add(TJson.CreateString('toolCalls'));
  Result.Put('required', Required);
  Result.Put('additionalProperties', False);
end;

function ToolList(Tools: TAiTools): TJson;
var
  Tool: TJson;
  I: Integer;
begin
  Result := TJson.CreateArray;
  if Tools = nil then Exit;
  for I := 0 to Tools.Count - 1 do
  begin
    Tool := TJson.CreateObject;
    Tool.Put('name', Tools[I].Name);
    Tool.Put('description', Tools[I].Description);
    Tool.Put('inputSchema', Tools[I].Schema.Clone);
    Result.Add(Tool);
  end;
end;

function TextBlock(const Text: string): TJson;
begin
  Result := TJson.CreateObject;
  Result.Put('type', 'text');
  Result.Put('text', Text);
end;

function TakeText(Value: TJson): string;
begin
  Result := Value.ToText;
  Value.Free;
end;

function TurnContent(Request: TAiRequest): TJson;
var
  Message: TAiMessage;
  Event, List, Item, Source: TJson;
  I, J, ToOmit, Omitted, Number: Integer;
begin
  Result := TJson.CreateArray;
  Result.Add(TextBlock('<app_tools>'#10 + TakeText(ToolList(Request.Tools)) + #10'</app_tools>'#10 +
    '<response_schema>'#10 + TakeText(TurnSchema(Request.Tools)) + #10'</response_schema>'#10 +
    'The content blocks after this one are the conversation so far, in order: one JSON object per ' +
    'event, and the images attached to a user event right after it.'#10 +
    'Answer the conversation with one StructuredOutput call whose input matches response_schema, ' +
    '"text" first, and nothing outside it.'#10 +
    Format('Keep this one-turn response within roughly %d output tokens.', [Request.MaxTokens])));
  { The oldest pictures are left out first. }
  ToOmit := -MaxTurnImages;
  for I := 0 to Request.Messages.Count - 1 do
    Inc(ToOmit, Length(Request.Messages[I].Images));
  Number := 0;
  for I := 0 to Request.Messages.Count - 1 do
  begin
    Message := Request.Messages[I];
    Event := TJson.CreateObject;
    case Message.Role of
      arUser:
        begin
          Event.Put('role', 'user');
          Event.Put('text', Message.Text);
          Omitted := 0;
          if ToOmit > 0 then
          begin
            Omitted := Length(Message.Images);
            if Omitted > ToOmit then
              Omitted := ToOmit;
            Dec(ToOmit, Omitted);
          end;
          if Omitted < Length(Message.Images) then
          begin
            List := TJson.CreateArray;
            for J := Omitted to High(Message.Images) do
            begin
              Inc(Number);
              List.Add(TJson.CreateString('image-' + IntToStr(Number)));
            end;
            Event.Put('attachedImages', List);
          end;
          if Omitted > 0 then
            Event.Put('omittedImages', Omitted);
          Result.Add(TextBlock(TakeText(Event)));
          for J := Omitted to High(Message.Images) do
          begin
            Item := TJson.CreateObject;
            Item.Put('type', 'image');
            Source := TJson.CreateObject;
            Source.Put('type', 'base64');
            Source.Put('media_type', Message.Images[J].Mime);
            Source.Put('data', Message.Images[J].Base64);
            Item.Put('source', Source);
            Result.Add(Item);
          end;
        end;
      arAssistant:
        begin
          Event.Put('role', 'assistant');
          Event.Put('text', Message.Text);
          if Message.Calls.Count > 0 then
          begin
            List := TJson.CreateArray;
            for J := 0 to Message.Calls.Count - 1 do
            begin
              Item := TJson.CreateObject;
              Item.Put('id', Message.Calls[J].Id);
              Item.Put('name', Message.Calls[J].Name);
              Item.Put('input', Message.Calls[J].Input.Clone);
              List.Add(Item);
            end;
            Event.Put('toolCalls', List);
          end;
          Result.Add(TextBlock(TakeText(Event)));
        end;
      arTool:
        begin
          Event.Put('role', 'tool');
          List := TJson.CreateArray;
          for J := 0 to High(Message.Results) do
          begin
            Item := TJson.CreateObject;
            Item.Put('id', Message.Results[J].Id);
            Item.Put('name', Message.Results[J].Name);
            Item.Put('output', Message.Results[J].Output);
            if Message.Results[J].IsError then
              Item.Put('isError', True);
            List.Add(Item);
          end;
          Event.Put('results', List);
          { The same on each one, so that a longer conversation begins as the shorter one did }
          Event.Put('note', AfterToolResults);
          Result.Add(TextBlock(TakeText(Event)));
        end;
    end;
  end;
end;

function PlainContent(Request: TAiRequest): TJson;
var
  Item, Source: TJson;
  I, J: Integer;
begin
  Result := TJson.CreateArray;
  for I := 0 to Request.Messages.Count - 1 do
    with Request.Messages[I] do
    begin
      for J := 0 to High(Images) do
      begin
        Item := TJson.CreateObject;
        Item.Put('type', 'image');
        Source := TJson.CreateObject;
        Source.Put('type', 'base64');
        Source.Put('media_type', Images[J].Mime);
        Source.Put('data', Images[J].Base64);
        Item.Put('source', Source);
        Result.Add(Item);
      end;
      if Role = arAssistant then
        Result.Add(TextBlock('Your answer before: ' + Text))
      else if Text <> '' then
        Result.Add(TextBlock(Text));
    end;
end;

function StripFence(const Raw: string): string;
var
  I: Integer;
begin
  Result := Trim(Raw);
  if Copy(Result, 1, 3) = '```' then
  begin
    I := 4;
    while (I <= Length(Result)) and (Result[I] in ['a'..'z', 'A'..'Z']) do
      Inc(I);
    Result := Trim(Copy(Result, I, MaxInt));
  end;
  if Copy(Result, Length(Result) - 2, 3) = '```' then
    Result := Trim(Copy(Result, 1, Length(Result) - 3));
end;

function ReadTurn(const Raw: string; Tools: TAiTools; Calls: TAiCalls;
  const IdPrefix: string): string;
var
  Text, Input, Name, Problem: string;
  Answer, List, Item, Given: TJson;
  Call: TAiCall;
  I: Integer;
begin
  Text := StripFence(Raw);
  Answer := ParseAll(Text);
  if Answer = nil then
  begin
    { No object at all is an answer in plain words. }
    if (Pos('{', Text) = 0) and (Text <> '') then Exit(Text);
    Answer := FindJsonObject(Text);
    if Answer = nil then
      raise EAiStructure.Create('the answer is not valid JSON');
  end;
  try
    if not IsText(Member(Answer, 'text')) then
      raise EAiStructure.Create('the "text" field is missing or not a string');
    Result := TextOf(Member(Answer, 'text'));
    List := Member(Answer, 'toolCalls');
    if List = nil then Exit;
    if not IsList(List) then
      raise EAiStructure.Create('the "toolCalls" field is not an array');
    for I := 0 to List.Count - 1 do
    begin
      Item := List[I];
      Name := TextOf(Member(Item, 'name'));
      if Name = '' then
        raise EAiStructure.Create('a tool call has no name');
      Call := TAiCall.Create(NewAiId(IdPrefix), CutText(Name, 200));
      Calls.Add(Call);
      if I >= MaxTurnCalls then
      begin
        Call.InputError := Format('one reply runs at most %d tool calls. The first %0:d were run; ' +
          'this one and the %d after it were not. Send what is still missing in your next reply, ' +
          'and use the tools that take many places in one call where there are such.',
          [MaxTurnCalls, List.Count - MaxTurnCalls - 1]);
        Break;
      end;
      if (Tools = nil) or (Tools.Find(Name) = nil) then
      begin
        if (Tools = nil) or (Tools.Count = 0) then
          Text := '(none are available)'
        else
          Text := Tools.Names;
        Call.InputError := Format('"%s" is not a tool of this application and was not run. Use only ' +
          'these tools: %s', [Call.Name, Text]);
        Continue;
      end;
      Given := Member(Item, 'inputJson');
      if Given = nil then
        Given := Member(Item, 'input');
      if Given = nil then
        Input := ''
      else if IsText(Given) then
        Input := Given.AsString
      else
        Input := Given.ToText;
      if Length(Input) > MaxToolJson then
        raise EAiFailure.Create(afOther, 'Tool call arguments are too long. Ask for the output in ' +
          'several smaller parts.');
      Call.Input.Free;
      Call.Input := nil;
      Call.Input := ParseToolInput(Input, Problem);
      Call.InputError := Problem;
    end;
  finally
    Answer.Free;
  end;
end;

{ TTurnTextScanner }

function TTurnTextScanner.Started: Boolean;
begin
  Result := FState in [ssText, ssComplete];
end;

function TTurnTextScanner.Complete: Boolean;
begin
  Result := FState = ssComplete;
end;

{ Cuts the beginning { "text": " away. It can have a fence of Markdown before it. }
function TTurnTextScanner.TakeOpening(var Raw: string): Boolean;
var
  I: Integer;

  procedure Skip;
  begin
    while (I <= Length(Raw)) and (Raw[I] in [' ', #9, #10, #13]) do
      Inc(I);
  end;

  function Take(const Text: string): Boolean;
  begin
    Result := Copy(Raw, I, Length(Text)) = Text;
    if Result then
      Inc(I, Length(Text));
    Skip;
  end;

begin
  I := 1;
  Skip;
  if Take('```') then
  begin
    while (I <= Length(Raw)) and (Raw[I] in ['a'..'z', 'A'..'Z']) do
      Inc(I);
    Skip;
  end;
  if not Take('{') or not Take('"text"') or not Take(':') then Exit(False);
  Result := (I <= Length(Raw)) and (Raw[I] = '"');
  if Result then
    Raw := Copy(Raw, I + 1, MaxInt);
end;

function TTurnTextScanner.Push(const Chunk: string): string;
var
  Raw: string;
  I, Code, Low: Integer;
begin
  Result := '';
  if FState in [ssComplete, ssOff] then Exit;
  Raw := FPending + Chunk;
  if FState = ssOpening then
  begin
    if not TakeOpening(Raw) then
    begin
      FPending := Raw;
      if Length(Raw) > 256 then
      begin
        FState := ssOff;
        FPending := '';
      end;
      Exit;
    end;
    FState := ssText;
  end;
  I := 1;
  while I <= Length(Raw) do
  begin
    if Raw[I] = '"' then
    begin
      FState := ssComplete;
      FPending := '';
      Exit;
    end;
    if Raw[I] <> '\' then
    begin
      Result := Result + Raw[I];
      Inc(I);
      Continue;
    end;
    if I = Length(Raw) then Break;
    case Raw[I + 1] of
      'n': Result := Result + #10;
      't': Result := Result + #9;
      'r': Result := Result + #13;
      'b': Result := Result + #8;
      'f': Result := Result + #12;
      'u':
        begin
          if I + 5 > Length(Raw) then Break;
          Code := StrToIntDef('$' + Copy(Raw, I + 2, 4), -1);
          if Code < 0 then
            Result := Result + 'u'
          else if (Code >= $D800) and (Code <= $DBFF) then
          begin
            { The other half can still be on its way. }
            if (I + 11 > Length(Raw)) and
              (Copy('\u', 1, Length(Raw) - I - 5) = Copy(Raw, I + 6, 2)) then Break;
            Low := -1;
            if Copy(Raw, I + 6, 2) = '\u' then
              Low := StrToIntDef('$' + Copy(Raw, I + 8, 4), -1);
            if (Low >= $DC00) and (Low <= $DFFF) then
            begin
              Result := Result + Utf8Char($10000 + (Code - $D800) shl 10 + Low - $DC00);
              Inc(I, 12);
            end
            else
            begin
              Result := Result + Utf8Char($FFFD);
              Inc(I, 6);
            end;
            Continue;
          end
          else
          begin
            Result := Result + Utf8Char(Code);
            Inc(I, 6);
            Continue;
          end;
        end;
    else
      Result := Result + Raw[I + 1];
    end;
    Inc(I, 2);
  end;
  FPending := Copy(Raw, I, MaxInt);
end;

end.
