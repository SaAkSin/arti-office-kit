{ The tests of the office package. Golden cases hold what the original engine answers: see
  golden.ts. Run with run.sh. }
program OfficeTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, DateUtils, base64, Office.Numbers, Office.Json, Office.ZipGate,
  Office.ZipArchive, Office.Xmind.Types, Office.Xmind.View, Office.Xmind.Theme,
  Office.Xmind.Document, Office.Xmind.Outline, Office.Xmind.Edit;

var
  Checks, Failures, Ids: Integer;

procedure CountedId(out Bytes: TGUID);
var
  Raw: array[0..15] of Byte absolute Bytes;
begin
  Inc(Ids);
  FillChar(Bytes, SizeOf(Bytes), 0);
  Raw[0] := Ids and $FF;
  Raw[1] := (Ids shr 8) and $FF;
end;

procedure Check(const What, Wanted, Got: string);
var
  At: Integer;
begin
  Inc(Checks);
  if Wanted = Got then Exit;
  Inc(Failures);
  if Failures > 12 then Exit;
  At := 1;
  while (At <= Length(Wanted)) and (At <= Length(Got)) and (Wanted[At] = Got[At]) do
    Inc(At);
  WriteLn('FAILED ', What, ' at ', At);
  WriteLn('  wanted ', Copy(Wanted, At - 80, 160));
  WriteLn('  got    ', Copy(Got, At - 80, 160));
end;

function TextJson(const Value: string): string;
begin
  Result := QuoteJson(Value);
end;

function Bytes64(const Text: string): TBytes;
begin
  Result := BytesOfText(DecodeStringBase64(Text));
end;

function Text64(const Data: TBytes): string;
begin
  Result := EncodeStringBase64(TextOfBytes(Data));
end;

function BoolText(Value: Boolean): string;
begin
  if Value then Result := 'true' else Result := 'false';
end;

function DoView(Input: TJson): string;
var
  I: Integer;
  View: TJson;
begin
  Result := '[';
  for I := 0 to Input.Count - 1 do
  begin
    if I > 0 then
      Result := Result + ',';
    View := SheetToView(Input[I], I);
    Result := Result + View.ToText;
    View.Free;
  end;
  Result := Result + ']';
end;

function DoOutline(Input: TJson): string;
var
  Options: TOutlineOptions;
begin
  Options := PlainOutline;
  Options.Ids := (Input.Find('ids') <> nil) and Input.Find('ids').AsBoolean;
  if Input.Find('foldBelowLevel') <> nil then
    Options.FoldBelow := Trunc(Input.Find('foldBelowLevel').AsNumber);
  if Input.Find('foldAboveTopics') <> nil then
    Options.FoldAboveTopics := Trunc(Input.Find('foldAboveTopics').AsNumber);
  Options.Branch := TextOf(Input.Find('branch'));
  Result := TextJson(SheetsToOutline(Input.Find('sheets'), Options));
end;

function DoParse(Input: TJson): string;
var
  Sheets: TJson;
begin
  if Length(Input.AsString) > 20000 then
    Sheets := OutlineToSheets(Input.AsString, 'U')
  else
    Sheets := OutlineToSheets(Input.AsString, 'Untitled');
  Result := Sheets.ToText;
  Sheets.Free;
end;

function ColorText(const Color: string): string;
begin
  if Color = '' then Result := 'null' else Result := TextJson(Color);
end;

function ColorsText(const Colors: TThemeColors): string;
begin
  Result := '{"fill":' + ColorText(Colors.Fill) + ',"text":' + ColorText(Colors.Text) +
    ',"border":' + ColorText(Colors.Border) + '}';
end;

function DoTheme(Input: TJson): string;
var
  Sheet: TJson;
  Look: TThemeLook;
  I: Integer;
begin
  Sheet := TJson.CreateObject;
  WriteSheetTheme(Sheet, Input.AsString);
  if RecognizeTheme(Sheet.Find('theme')) <> Input.AsString then
    WriteLn('not recognized: ', Input.AsString);
  Result := '{"theme":' + Sheet.Find('theme').ToText + ',"branches":[';
  Sheet.Free;
  Look := ThemeLook(Input.AsString);
  for I := 0 to 3 do
  begin
    if I > 0 then
      Result := Result + ',';
    with Look.Branches[I] do
      Result := Result + '{"color":' + ColorText(Color) + ',"main":' + ColorsText(Main) +
        ',"sub":' + ColorsText(Sub) + ',"label":{"fill":' + ColorText(TagColors.Fill) +
        ',"text":' + ColorText(TagColors.Text) + '}}';
  end;
  Result := Result + '],"central":' + ColorsText(Look.CentralColors) + ',"text":' +
    ColorText(Look.Text) + ',"ground":' + ColorText(Look.Ground) + ',"strongText":' +
    ColorText(Look.StrongText) + ',"deepSizes":[';
  for I := 0 to 2 do
  begin
    if I > 0 then
      Result := Result + ',';
    Result := Result + DoubleToJsonText(Look.DeepSizes[I]);
  end;
  Result := Result + '],"sizes":[' + DoubleToJsonText(Look.Central.FontSize) + ',' +
    DoubleToJsonText(Look.Main.FontSize) + ',' + DoubleToJsonText(Look.Sub.FontSize) + ']}';
end;

function DoLines(Input: TJson): string;
var
  Sheet: TJson;
  Text: string;

  procedure Note(Changed: Boolean);
  var
    Settings: TLineSettings;
  begin
    if Text <> '' then
      Text := Text + ',';
    Settings := SheetLineSettings(Sheet);
    Text := Text + '{"changed":' + BoolText(Changed) + ',"sheet":' + Sheet.ToText +
      ',"known":' + ColorText(RecognizeTheme(Sheet.Find('theme'))) + ',"settings":{"tapered":' +
      BoolText(Settings.Tapered) + ',"rainbow":' + BoolText(Settings.Rainbow) +
      ',"rainbowColors":' + ColorText(Settings.Colors) + '}}';
  end;

begin
  Text := '';
  Sheet := Input.Find('sheet').Clone;
  Note(WriteSheetTapered(Sheet, True));
  Note(WriteSheetRainbow(Sheet, False));
  Note(WriteSheetRainbow(Sheet, True, TextOf(Input.Find('previous'))));
  Note(WriteSheetTapered(Sheet, False));
  Sheet.Free;
  Result := '[' + Text + ']';
end;

function DoOpen(Input: TJson): string;
const
  Names: array[TXmindStatus] of string = ('ok', 'legacy-format', 'encrypted', 'unreadable',
    'rejected');
var
  Document: TXmindDocument;
  Detail: string;
  Status: TXmindStatus;
  Data, Saved: TBytes;
  Archive: TZipArchive;
  I: Integer;
begin
  Data := Bytes64(Input.AsString);
  Status := TXmindDocument.Open(Data, Document, Detail);
  if Status <> xsOk then
  begin
    if Status <> xsRejected then
      Detail := '';
    Exit('{"status":' + TextJson(Names[Status]) + ',"detail":' + TextJson(Detail) + '}');
  end;
  Result := '{"status":"ok","same":' + BoolText(TextOfBytes(Document.Save) = TextOfBytes(Data)) +
    ',"parts":[';
  Document[0].Put('title', 'Edited');
  Document.AddSheet('New', 'Centre');
  Document.AddEntry('resources/new.png', TBytes.Create(1, 2, 3));
  Saved := Document.Save(nil, EncodeDateTime(2026, 12, 24, 10, 20, 30, 0));
  Check('no change after saving', 'false', BoolText(Document.Changed));
  Document.Free;
  CheckZip(Saved, DefaultZipLimits);
  Archive := TZipArchive.Create(Saved);
  for I := 0 to Archive.Count - 1 do
  begin
    if I > 0 then
      Result := Result + ',';
    Result := Result + '[' + TextJson(Archive.Parts[I].Name) + ',' +
      IntToStr(Archive.Parts[I].Method) + ',' + TextJson(Text64(Archive.Read(I))) + ']';
  end;
  Archive.Free;
  Result := Result + ']}';
end;

function DoEdit(Input: TJson): string;
var
  Document: TXmindDocument;
  Editor: TMapEditor;
  Edit, List, View: TJson;
  Name, Id, Text, Target, Before, Unused: string;
  At: Integer;
  Good: Boolean;
  Layout: TMapLayout;
begin
  Edit := Input.Find('edit');
  Name := Edit.Find('name').AsString;
  Id := Edit.Find('id').AsString;
  Text := TextOf(Edit.Find('text'));
  Target := TextOf(Edit.Find('target'));
  At := -1;
  if Edit.Find('at') <> nil then
    At := Trunc(Edit.Find('at').AsNumber);
  List := TJson.CreateArray;
  List.Add(Input.Find('sheet').Clone);
  Document := TXmindDocument.CreateWith(List);
  Editor := TMapEditor.Create(Document);
  Ids := 0;
  Before := Document[0].ToText;
  Good := False;
  if Name = 'child' then
    Good := Editor.AddChild(Id, Text, At) <> ''
  else if Name = 'delete' then
    Good := Editor.Delete(Id)
  else if Name = 'move' then
    Good := Editor.Move(Id, Target, At)
  else if Name = 'rename' then
    Good := Editor.Rename(Id, Text)
  else if Name = 'fold' then
    Good := Editor.SetFolded(Id, Text <> '')
  else if Name = 'note' then
    Good := Editor.SetNote(Id, Text)
  else if Name = 'link' then
    Good := Editor.SetLink(Id, Text)
  else if Name = 'labels' then
  begin
    if Text = '' then
      Good := Editor.SetLabels(Id, [])
    else
      Good := Editor.SetLabels(Id, Text.Split(['|']));
  end
  else if Name = 'bold' then
    Good := Editor.SetStyle(Id, 'fo:font-weight', Text)
  else if Name = 'layout' then
  begin
    for Layout := Low(TMapLayout) to High(TMapLayout) do
      if MapLayoutNames[Layout] = Text then
        Good := Editor.SetLayout(Layout);
  end
  else if Name = 'relate' then
    Good := Editor.AddRelationship(Id, Target, Text) <> ''
  else if Name = 'bracket' then
    Good := Editor.AddSummary(Id, 0, At, Text) <> ''
  else if Name = 'frame' then
    Good := Editor.AddBoundary(Id, 0, At, Text) <> '';
  Result := 'null';
  if Good then
    Result := Document[0].ToText;
  { Undo gives back every byte, and redo the edit. }
  if Editor.Undo(Unused) then
  begin
    Check('undo of ' + Name, Before, Document[0].ToText);
    Check('unchanged after undo', 'false', BoolText(Document.Changed));
    Editor.Redo(Unused);
    Check('redo of ' + Name, Result, Document[0].ToText);
  end;
  View := SheetToView(Document[0], 0);
  View.Free;
  Editor.Free;
  Document.Free;
end;

{ What is told about a failed case }
function TextOfEdit(Input: TJson): string;
begin
  Result := '';
  if Member(Input, 'edit') <> nil then
    Result := Member(Input, 'edit').ToText;
end;

procedure RunGolden(const FileName: string);
var
  Source: TextFile;
  Line, Op, Got: string;
  Item, Input: TJson;
  Number: Integer;
begin
  AssignFile(Source, FileName);
  Reset(Source);
  Number := 0;
  while not Eof(Source) do
  begin
    ReadLn(Source, Line);
    Inc(Number);
    Item := TJson.Parse(Line);
    Op := Item.Find('op').AsString;
    Input := Item.Find('in');
    Ids := 0;
    if Op = 'view' then
      Got := DoView(Input)
    else if Op = 'outline' then
      Got := DoOutline(Input)
    else if Op = 'parse' then
      Got := DoParse(Input)
    else if Op = 'html' then
      Got := TextJson(HtmlToPlainText(Input.AsString))
    else if Op = 'theme' then
      Got := DoTheme(Input)
    else if Op = 'lines' then
      Got := DoLines(Input)
    else if Op = 'structure' then
      Got := TextJson(ContentProblem(Input))
    else if Op = 'number' then
      Got := DoubleToJsonText(JsonTextToDouble(Input.AsString))
    else if Op = 'edit' then
      Got := DoEdit(Input)
    else if Op = 'open' then
      Got := DoOpen(Input);
    Check(Format('line %d (%s) %s', [Number, Op, Copy(TextOfEdit(Input), 1, 200)]), Item.Find('out').ToText, Got);
    Item.Free;
  end;
  CloseFile(Source);
end;

begin
  XmindRandom := CountedId;
  if ParamCount > 0 then
    RunGolden(ParamStr(1))
  else
    RunGolden(ExtractFilePath(ParamStr(0)) + 'golden.jsonl');
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
