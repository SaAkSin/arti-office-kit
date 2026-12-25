{ The tests of the Markdown engine. The golden cases hold what the original editor reads and saves:
  see golden-markdown.ts. Run with run.sh. }
program MarkdownTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Office.Json, Office.Markdown.Types, Office.Markdown.Style,
  Office.Markdown.Inline, Office.Markdown.Blocks, Office.Markdown.Writer;

var
  Checks, Failures: Integer;
  ShownFailures: Integer = 12;

procedure Check(const What, Wanted, Got: string);
var
  At: Integer;
begin
  Inc(Checks);
  if Wanted = Got then
    Exit;
  Inc(Failures);
  if Failures > ShownFailures then
    Exit;
  At := 1;
  while (At <= Length(Wanted)) and (At <= Length(Got)) and (Wanted[At] = Got[At]) do
    Inc(At);
  WriteLn('FAILED ', What, ' at ', At);
  WriteLn('  wanted ', QuoteJson(Copy(Wanted, At - 60, 140)));
  WriteLn('  got    ', QuoteJson(Copy(Got, At - 60, 140)));
end;

{ The first text of a block that is not code }
function FirstText(Node: TMdNode): TMdNode;
var
  I: Integer;
begin
  if Node.Kind in SpanKinds then
    Exit(Node);
  Result := nil;
  for I := 0 to Node.Count - 1 do
    if Result = nil then
      Result := FirstText(Node[I]);
end;

{ As the original does it, a word at the start takes the look of what follows. }
procedure TypeAtStart(Node: TMdNode; const Text: string);
var
  First: TMdSpan;
  Spans: TMdSpans;
  I: Integer;
begin
  First := TextSpan(Text);
  Spans := nil;
  if Length(Node.Spans) > 0 then
  begin
    First.IsLink := Node.Spans[0].IsLink;
    First.Link := Node.Spans[0].Link;
    First.LinkTitle := Node.Spans[0].LinkTitle;
    if Node.Spans[0].Kind = skText then
      First.Marks := Node.Spans[0].Marks - [mmHighlight, mmRedact, mmWiki];
  end;
  AddSpan(Spans, First);
  for I := 0 to High(Node.Spans) do
    AddSpan(Spans, Node.Spans[I]);
  Node.Spans := Merged(Spans);
end;

procedure RunGolden(const FileName: string);
var
  Lines: TStringList;
  I, J: Integer;
  Test: TJson;
  Kind, Source, Got, Wanted: string;
  MdFile: TMdFile;
  Node: TMdNode;
begin
  Lines := TStringList.Create;
  MdFile := TMdFile.Create;
  try
    Lines.LoadFromFile(FileName);
    for I := 0 to Lines.Count - 1 do
    begin
      if Lines[I] = '' then
        Continue;
      Test := TJson.Parse(Lines[I]);
      try
        Kind := Test.Find('op').AsString;
        if IsRecord(Test.Find('in')) then
          Source := Test.Find('in').Find('source').AsString
        else
          Source := Test.Find('in').AsString;
        MdFile.Load(Source);
        Got := '';
        if Kind = 'read' then
        begin
          Wanted := '';
          for J := 0 to Test.Find('out').Count - 1 do
            Wanted := Wanted + Test.Find('out')[J].AsString + #10;
          for J := 0 to MdFile.Root.Count - 1 do
            Got := Got + Describe(MdFile.Root[J]) + #10;
          Check('file that is saved unchanged', Source, MdFile.Save);
        end
        else
        begin
          Wanted := Test.Find('out').AsString;
          if Kind = 'write' then
            Got := WriteNode(MdFile.Root)
          else
          begin
            J := Trunc(Test.Find('in').Find('index').AsNumber);
            if J < MdFile.Root.Count then
              if Kind = 'delete' then
                MdFile.Root.Delete(J)
              else
              begin
                Node := FirstText(MdFile.Root[J]);
                if Node <> nil then
                  TypeAtStart(Node, '새 ');
              end;
            Got := MdFile.Save;
          end;
        end;
        Check(Kind + ' ' + IntToStr(I + 1), Wanted, Got);
      finally
        Test.Free;
      end;
    end;
  finally
    MdFile.Free;
    Lines.Free;
  end;
end;

begin
  if ParamCount > 1 then
    ShownFailures := StrToInt(ParamStr(2));
  RunGolden(ParamStr(1));
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
