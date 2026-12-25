{ What a model can do with a Word document }
unit Office.Ai.Words;

interface

uses
  SysUtils, Classes, Math, Office.Json, Office.Ai.Loop, Office.Ai.Editor, Office.Ai.Texts,
  Office.Drawio.Xml, Office.Word.Types, Office.Word.Styles, Office.Word.Package,
  Office.Word.Document, Office.Word.Tables, Office.WordView;

type
  TWordSkill = class(TAiTextSkill)
  private
    FView: TWordView;
    FBodyStyle: string;
    function Doc: TWordDocument;
    procedure Letters(const Change: TWordPropChange);
  protected
    function ParaCount: Integer; override;
    function ParaText(Para: Integer): string; override;
    function ParaNote(Para: Integer): string; override;
    function ParaLevel(Para: Integer): Integer; override;
    function BoxOf(Para: Integer): Pointer; override;
    function NextIn(Para: Integer): Integer; override;
    function TableSpan(Para: Integer; out First, Last: Integer): Boolean; override;
    function StartOf(Para: Integer): Integer; override;
    function EndOf(Para: Integer): Integer; override;
    function UnitsOf(const Text: string): Integer; override;
    function FindIn(Para: Integer; const Text: string; From: Integer; out First,
      Behind: Integer): Boolean; override;
    procedure SelectRange(Para1, Place1, Para2, Place2: Integer); override;
    procedure TypeText(const Text: string); override;
    procedure RemoveText; override;
    procedure Split; override;
    procedure MakeLink(const Address, Text: string); override;
    procedure PageBreak; override;
    procedure SetLevel(Level: Integer); override;
    procedure SetNamedStyle(const Name: string); override;
    function StyleNames: string; override;
    procedure SetListKind(Kind, Depth: Integer); override;
    procedure FormatLetters(Edit: TJson); override;
    procedure FormatLines(Edit: TJson); override;
    procedure KeepBody(Para: Integer); override;
    procedure ApplyBody; override;
    function InsertGrid(Rows, Cols: Integer; var Cur: Integer; out Cell: Integer): Boolean;
      override;
    procedure TableAction(const Action: string; Op: TJson); override;
    function Selected(out First, Last: Integer): Boolean; override;
    function SelectedText: string; override;
    procedure BeginStep; override;
    procedure EndStep; override;
    procedure GoToBody; override;
    procedure UndoStep; override;
    function Mark: string; override;
  public
    constructor Create(View: TWordView);
    function Prompt: string; override;
    function Context: string; override;
  end;

{ The file marks texts that the user has hidden from a model. For presentations, too }
function HasHiddenParts(Package: TWordPackage): Boolean;

implementation

const
  { The names of the marks in the files of the original }
  HiddenNames: array[0..1] of string = ('genoffice/redaction',
    '9F1B2C3D-4E5F-4A6B-8C7D-9E0F1A2B3C4D');

function HasHiddenParts(Package: TWordPackage): Boolean;
var
  I, J: Integer;
  Text: string;
begin
  for I := 0 to High(Package.Parts) do
  begin
    if Package.Parts[I].Removed or not SameText(ExtractFileExt(Package.Parts[I].Name), '.xml')
    then
      Continue;
    if Package.Parts[I].Root <> nil then
      Text := WriteNodes(Package.Parts[I].Nodes) + Package.Parts[I].Root.Write
    else
      Text := StringOf(Package.Read(Package.Parts[I].Name));
    for J := 0 to High(HiddenNames) do
      if Pos(HiddenNames[J], Text) > 0 then
        Exit(True);
  end;
  Result := False;
end;

constructor TWordSkill.Create(View: TWordView);
begin
  inherited Create;
  FView := View;
end;

function TWordSkill.Doc: TWordDocument;
begin
  Result := FView.Document;
end;

function TWordSkill.Prompt: string;
begin
  Result := 'You are the writing assistant inside Arti Office Docs, an editor for Word ' +
    'documents. You read and edit the open document with tools.'#10#10 + TextRules;
end;

function TWordSkill.Context: string;
begin
  Result := inherited Context;
  if Doc.Track then
    Result := Result + #10'Changes are tracked: what you delete stays visible as deleted.';
  Result := Result + #10'Styles of the document: ' + StyleNames + '.';
end;

function TWordSkill.Mark: string;
begin
  Result := IntToStr(Doc.Version);
end;

procedure TWordSkill.UndoStep;
begin
  Doc.Undo;
end;

procedure TWordSkill.BeginStep;
begin
  Doc.BeginEdit;
end;

procedure TWordSkill.EndStep;
begin
  Doc.EndEdit;
end;

procedure TWordSkill.GoToBody;
begin
  if Doc.Story <> Doc.Body then
  begin
    FView.CloseHeader;
    if Doc.Story <> Doc.Body then
      Doc.Enter(Doc.Body);
  end;
end;

function TWordSkill.ParaCount: Integer;
begin
  Result := Doc.Body.Count;
end;

function TWordSkill.ParaText(Para: Integer): string;
begin
  Result := StringReplace(Doc.Body.Text(Para), ObjectSign, ThingText, [rfReplaceAll]);
  Result := StringReplace(Result, #11, #10, [rfReplaceAll]);
end;

function TWordSkill.ParaLevel(Para: Integer): Integer;
begin
  Result := Doc.Styles.HeadingOf(ChildOf(Doc.Body.Paras[Para].Node, 'w:pPr'));
end;

function TWordSkill.ParaNote(Para: Integer): string;
var
  Cell: TWordCell;
  NumId: string;
  Level: Integer;
  PPr: TXmlNode;
  Style: TWordStyle;
begin
  Result := '';
  Cell := Doc.Body.CellOf(Para);
  if Cell <> nil then
    Result := Format('table r%dc%d', [Cell.Row + 1, Cell.Col + 1]);
  PPr := ChildOf(Doc.Body.Paras[Para].Node, 'w:pPr');
  Style := Doc.Styles.ParaStyle(PPr);
  if ParaLevel(Para) > 0 then
    Result := Trim(Result + ' heading ' + IntToStr(ParaLevel(Para)))
  else
  begin
    if (Style <> nil) and (Style <> Doc.Styles.DefaultStyle(wsParagraph)) then
      Result := Trim(Result + ' style ' + Style.Name);
    Doc.Styles.ListOf(PPr, Style, NumId, Level);
    if (NumId <> '') and (NumId <> '0') then
      Result := Trim(Result + ' list level ' + IntToStr(Level));
  end;
end;

function TWordSkill.BoxOf(Para: Integer): Pointer;
begin
  Result := Doc.Body.CellOf(Para);
end;

function TWordSkill.NextIn(Para: Integer): Integer;
begin
  Result := -1;
  if (Para + 1 < ParaCount) and (Doc.Body.Paras[Para].Host = Doc.Body.Paras[Para + 1].Host) and
    (BoxOf(Para) = BoxOf(Para + 1)) then
    Result := Para + 1;
end;

function TWordSkill.TableSpan(Para: Integer; out First, Last: Integer): Boolean;
var
  Table: TWordTable;
  Cell: TWordCell;

  function IsInside(Index: Integer): Boolean;
  begin
    Cell := Doc.Body.CellOf(Index);
    while (Cell <> nil) and (Cell.Table <> Table) do
      Cell := Cell.Table.Outer;
    Result := Cell <> nil;
  end;

begin
  First := Para;
  Last := Para;
  Cell := Doc.Body.CellOf(Para);
  Result := Cell <> nil;
  if not Result then
    Exit;
  Table := Cell.Table;
  while (First > 0) and IsInside(First - 1) do
    Dec(First);
  while (Last + 1 < ParaCount) and IsInside(Last + 1) do
    Inc(Last);
end;

function TWordSkill.StartOf(Para: Integer): Integer;
begin
  Result := 0;
end;

function TWordSkill.EndOf(Para: Integer): Integer;
begin
  Result := Length(Doc.Body.Text(Para));
end;

function TWordSkill.UnitsOf(const Text: string): Integer;
begin
  Result := Length(Text);
end;

function TWordSkill.FindIn(Para: Integer; const Text: string; From: Integer; out First,
  Behind: Integer): Boolean;
begin
  First := Pos(Text, Doc.Body.Text(Para), From + 1) - 1;
  Behind := First + Length(Text);
  Result := First >= 0;
end;

procedure TWordSkill.SelectRange(Para1, Place1, Para2, Place2: Integer);
begin
  Doc.Select(Doc.Place(Para1, Place1), Doc.Place(Para2, Place2));
end;

procedure TWordSkill.TypeText(const Text: string);
begin
  Doc.InsertText(Text);
end;

procedure TWordSkill.RemoveText;
begin
  Doc.DeleteSelection;
end;

procedure TWordSkill.Split;
begin
  Doc.SplitParagraph;
end;

procedure TWordSkill.MakeLink(const Address, Text: string);
begin
  Doc.InsertLink(Address, Text);
end;

procedure TWordSkill.PageBreak;
begin
  Doc.FormatParas([SwitchProp('w:pageBreakBefore', True)]);
end;

procedure TWordSkill.SetLevel(Level: Integer);
var
  Id: string;
  Style: TWordStyle;
begin
  if Level = 0 then
  begin
    Style := Doc.Styles.DefaultStyle(wsParagraph);
    Id := '';
    if Style <> nil then
      Id := Style.Id;
  end
  else if Level < 0 then
    Id := Doc.EnsureStyle('Title')
  else
    Id := Doc.EnsureStyle('Heading' + IntToStr(Level));
  if (Id = '') and (Level <> 0) then
    raise EAiTool.Create('the document has no such style');
  Doc.SetStyle(Id);
end;

procedure TWordSkill.SetNamedStyle(const Name: string);
var
  Style: TWordStyle;
begin
  Style := Doc.Styles.FindByName(Name, wsParagraph);
  if Style = nil then
    raise EAiTool.CreateFmt('there is no style "%s". There are: %s', [Name, StyleNames]);
  Doc.SetStyle(Style.Id);
end;

function TWordSkill.StyleNames: string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to Doc.Styles.Count - 1 do
    if (Doc.Styles[I].Kind = wsParagraph) and (Length(Result) < 1500) then
    begin
      if Result <> '' then
        Result := Result + ', ';
      Result := Result + ShortLine(Doc.Styles[I].Name, 40);
    end;
end;

procedure TWordSkill.SetListKind(Kind, Depth: Integer);
const
  Kinds: array[0..2] of TWordListKind = (wlNone, wlBullet, wlNumber);
begin
  Doc.SetList(Kinds[Kind]);
  if (Kind > 0) and (Depth > 0) then
    Doc.ChangeLevel(Min(Depth, 8));
end;

procedure TWordSkill.Letters(const Change: TWordPropChange);
begin
  Doc.FormatText([Change]);
end;

procedure TWordSkill.FormatLetters(Edit: TJson);
var
  Size, Name: string;
begin
  if SwitchArg(Edit, 'bold') >= 0 then
    Letters(SwitchProp('w:b', SwitchArg(Edit, 'bold') = 1));
  if SwitchArg(Edit, 'italic') >= 0 then
    Letters(SwitchProp('w:i', SwitchArg(Edit, 'italic') = 1));
  if SwitchArg(Edit, 'strike') >= 0 then
    Letters(SwitchProp('w:strike', SwitchArg(Edit, 'strike') = 1));
  if SwitchArg(Edit, 'underline') = 1 then
    Letters(SetProp('w:u', ['w:val', 'single']))
  else if SwitchArg(Edit, 'underline') = 0 then
    Letters(SetProp('w:u', ['w:val', 'none']));
  if HasArg(Edit, 'size') then
  begin
    Size := IntToStr(EnsureRange(Round(NumberArg(Edit, 'size', 10) * 2), 2, 3276));
    Letters(SetProp('w:sz', ['w:val', Size]));
    Letters(SetProp('w:szCs', ['w:val', Size]));
  end;
  Name := TextArg(Edit, 'font');
  if Name <> '' then
    Letters(SetProp('w:rFonts', ['w:ascii', Name, 'w:eastAsia', Name, 'w:hAnsi', Name,
      'w:cs', Name]));
  if HasArg(Edit, 'color') then
    Letters(SetProp('w:color', ['w:val', ColorArg(Edit, 'color')]));
  if HasArg(Edit, 'highlight') then
    if IsNullArg(Edit, 'highlight') then
      Letters(DropProp('w:shd'))
    else
      Letters(SetProp('w:shd', ['w:val', 'clear', 'w:color', 'auto', 'w:fill',
        ColorArg(Edit, 'highlight')]));
end;

procedure TWordSkill.FormatLines(Edit: TJson);
var
  Align: string;
  Points: Double;

  function Twips(const Key: string): string;
  begin
    Result := IntToStr(EnsureRange(Round(NumberArg(Edit, Key, 0) * 20), -31680, 31680));
  end;

begin
  if HasArg(Edit, 'align') then
  begin
    Align := TextArg(Edit, 'align');
    if Align = 'justify' then
      Align := 'both';
    Doc.FormatParas([SetProp('w:jc', ['w:val', Align])]);
  end;
  if HasArg(Edit, 'line_spacing') then
    Doc.FormatParas([MergeProp('w:spacing', ['w:line',
      IntToStr(EnsureRange(Round(NumberArg(Edit, 'line_spacing', 100) * 2.4), 24, 2400)),
      'w:lineRule', 'auto'])]);
  if HasArg(Edit, 'space_before') then
    Doc.FormatParas([MergeProp('w:spacing', ['w:before', Twips('space_before'),
      'w:beforeLines', '', 'w:beforeAutospacing', ''])]);
  if HasArg(Edit, 'space_after') then
    Doc.FormatParas([MergeProp('w:spacing', ['w:after', Twips('space_after'),
      'w:afterLines', '', 'w:afterAutospacing', ''])]);
  if HasArg(Edit, 'indent_left') then
    Doc.FormatParas([MergeProp('w:ind', ['w:left', Twips('indent_left'), 'w:leftChars', '',
      'w:start', '', 'w:startChars', ''])]);
  if HasArg(Edit, 'first_line') then
  begin
    Points := NumberArg(Edit, 'first_line', 0);
    if Points < 0 then
      Doc.FormatParas([MergeProp('w:ind', ['w:hanging', IntToStr(Round(-Points * 20)),
        'w:hangingChars', '', 'w:firstLine', '', 'w:firstLineChars', ''])])
    else
      Doc.FormatParas([MergeProp('w:ind', ['w:firstLine', Twips('first_line'),
        'w:firstLineChars', '', 'w:hanging', '', 'w:hangingChars', ''])]);
  end;
end;

procedure TWordSkill.KeepBody(Para: Integer);
var
  Style: TWordStyle;
begin
  FBodyStyle := '';
  { The text behind a heading or in a list is not a pattern for other text. }
  if (ParaLevel(Para) = 0) and (Pos('list', ParaNote(Para)) = 0) then
    Style := Doc.Styles.ParaStyle(ChildOf(Doc.Body.Paras[Para].Node, 'w:pPr'))
  else
    Style := Doc.Styles.DefaultStyle(wsParagraph);
  if Style <> nil then
    FBodyStyle := Style.Id;
end;

procedure TWordSkill.ApplyBody;
begin
  if Doc.ListKind <> wlNone then
    Doc.SetList(wlNone);
  Doc.SetStyle(FBodyStyle);
  Doc.ClearFormat;
end;

function TWordSkill.InsertGrid(Rows, Cols: Integer; var Cur: Integer;
  out Cell: Integer): Boolean;
var
  Count: Integer;
begin
  Count := ParaCount;
  InsertWordTable(Doc, Rows, Cols);
  Cell := Cur;
  Inc(Cur, ParaCount - Count);
  Result := True;
end;

procedure TWordSkill.TableAction(const Action: string; Op: TJson);
begin
  if Action = 'add_row_above' then
    InsertTableRow(Doc, False)
  else if Action = 'add_row_below' then
    InsertTableRow(Doc, True)
  else if Action = 'add_column_left' then
    InsertTableColumn(Doc, False)
  else if Action = 'add_column_right' then
    InsertTableColumn(Doc, True)
  else if Action = 'delete_row' then
    DeleteTableRows(Doc)
  else if Action = 'delete_column' then
    DeleteTableColumns(Doc)
  else if Action = 'delete_table' then
    DeleteWordTable(Doc)
  else if Action = 'merge_cells' then
    MergeTableCells(Doc)
  else if Action = 'cell_color' then
    FormatCells(Doc, [SetProp('w:shd', ['w:val', 'clear', 'w:color', 'auto', 'w:fill',
      ColorArg(Op, 'color')])])
  else
    raise EAiTool.CreateFmt('unknown action "%s"', [Action]);
end;

function TWordSkill.Selected(out First, Last: Integer): Boolean;
begin
  First := Doc.SelectionStart.Para;
  Last := Doc.SelectionEnd.Para;
  Result := Doc.HasSelection;
end;

function TWordSkill.SelectedText: string;
begin
  Result := StringReplace(Doc.SelectedText, ObjectSign, ThingText, [rfReplaceAll]);
end;

end.
