{ What a model can do with a Hangul document }
unit Office.Ai.Hwps;

interface

uses
  SysUtils, Classes, Math, Office.Json, Office.Ai.Loop, Office.Ai.Editor, Office.Ai.Texts,
  Office.Hwp.Types, Office.Hwp.Document, Office.Hwp.Edit, Office.HwpView;

type
  THwpSkill = class(TAiTextSkill)
  private
    FView: THwpView;
    FParas: THwpParas;
    FVersion: Int64;
    { Something was changed since the paragraphs were counted. }
    FIsStale: Boolean;
    FBodyStyle, FBodyPara, FBodyLook: Integer;
    function Editor: THwpEditor;
    function Paras: THwpParas;
    function TableOf(Para: THwpPara; out Cell: THwpCell): THwpTable;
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
    constructor Create(View: THwpView);
    function Prompt: string; override;
    function Context: string; override;
  end;

{ A memo in the document says that a text is hidden from a model. }
function HasHiddenMemos(Document: THwpDocument): Boolean;

implementation

const
  { A length of a paragraph is twice as large as on paper: hundredths of a point }
  PointUnits = 200;
  { What the memos of the original begin with, in its languages }
  HiddenMemos: array[0..21] of string = ('隐藏敏感信息', 'Hide sensitive info', '機密情報を隠す',
    '민감정보 가리기', 'Masquer les informations sensibles', 'Sensible Daten ausblenden',
    'Ocultar información sensible', 'ซ่อนข้อมูลอ่อนไหว', 'Sembunyikan informasi sensitif',
    'Скрыть конфиденциальные данные', 'إخفاء المعلومات الحساسة', 'Ocultar informações sensíveis',
    'Nascondi informazioni sensibili', 'Ukryj dane wrażliwe', 'Skrýt citlivé údaje',
    'Gevoelige gegevens verbergen', 'Sembunyikan maklumat sensitif', 'הסתרת מידע רגיש',
    'संवेदनशील जानकारी छिपाएँ', '隱藏敏感資訊', 'Ẩn thông tin nhạy cảm', 'Hassas bilgileri gizle');

function HasHiddenMemos(Document: THwpDocument): Boolean;
var
  I, J: Integer;
  Wide: UnicodeString;
  Bytes: RawByteString;
begin
  for J := 0 to High(HiddenMemos) do
  begin
    Wide := UTF8Decode(HiddenMemos[J]);
    SetLength(Bytes, Length(Wide) * 2);
    Move(Wide[1], Bytes[1], Length(Bytes));
    for I := 0 to High(Document.Sections) do
      if (Pos(RawByteString(HiddenMemos[J]), Document.Sections[I].Raw) > 0) or
        (Pos(Bytes, Document.Sections[I].Raw) > 0) then
        Exit(True);
  end;
  Result := False;
end;

constructor THwpSkill.Create(View: THwpView);
begin
  inherited Create;
  FView := View;
  FIsStale := True;
end;

function THwpSkill.Editor: THwpEditor;
begin
  Result := FView.Editor;
end;

function THwpSkill.Prompt: string;
begin
  Result := 'You are the writing assistant inside Arti Office Hangul, an editor for Korean HWP ' +
    'and HWPX documents. You read and edit the open document with tools.'#10#10 + TextRules +
    #10'- Many of these documents are forms and official papers. Keep their tables, numbering ' +
    'and wording habits, such as 가. 나. 다. or ○ and -, as the document has them.';
end;

function THwpSkill.Context: string;
begin
  FIsStale := True;
  Result := inherited Context + #10'Styles of the document: ' + StyleNames + '.';
end;

function THwpSkill.Mark: string;
begin
  Result := IntToStr(Editor.Version);
end;

procedure THwpSkill.UndoStep;
begin
  FIsStale := True;
  Editor.Undo;
end;

procedure THwpSkill.BeginStep;
begin
  Editor.BeginEdit;
end;

procedure THwpSkill.EndStep;
begin
  Editor.EndEdit;
  FIsStale := True;
end;

procedure THwpSkill.GoToBody;
begin
  if FView.InHeader then
    FView.CloseHeader;
end;

function THwpSkill.Paras: THwpParas;
begin
  if FIsStale or (FVersion <> Editor.Version) then
  begin
    FParas := Editor.AllParas;
    FVersion := Editor.Version;
    FIsStale := False;
  end;
  Result := FParas;
end;

function THwpSkill.ParaCount: Integer;
begin
  Result := Length(Paras);
end;

function THwpSkill.ParaText(Para: Integer): string;
var
  P: THwpPara;
  I, Size: Integer;
  Control: THwpControl;
  Text: UnicodeString;
begin
  P := Paras[Para];
  Text := '';
  I := 0;
  while I < Length(P.Text) do
  begin
    Size := P.UnitsAt(I);
    Control := P.ControlAt(I);
    if Control <> nil then
    begin
      if (Control is THwpObject) or (Control is THwpText) then
        Text := Text + ThingText;
    end
    else if Size = 1 then
      case P.Text[I + 1] of
        #9: Text := Text + ' ';
        #10: Text := Text + #10;
        #0..#8, #11..#29: ;
        #30: Text := Text + '-';
        #31: Text := Text + ' ';
      else
        Text := Text + P.Text[I + 1];
      end
    else if P.Text[I + 1] = #9 then
      Text := Text + #9;
    Inc(I, Max(Size, 1));
  end;
  Result := UTF8Encode(Text);
end;

function THwpSkill.TableOf(Para: THwpPara; out Cell: THwpCell): THwpTable;
begin
  Result := nil;
  Cell := nil;
  if (Para.List <> nil) and (Para.List.Owner is THwpTable) then
  begin
    Result := THwpTable(Para.List.Owner);
    Cell := Result.CellOf(Para.List);
    if Cell = nil then
      Result := nil;
  end;
end;

function THwpSkill.ParaLevel(Para: Integer): Integer;
var
  P: THwpPara;
  Look: THwpParaLook;
  Name: string;
begin
  Result := 0;
  P := Paras[Para];
  Look := Editor.Document.ParaLook(P.Look);
  if Look.Head = hhOutline then
    Result := Look.Level + 1
  else if (P.Style >= 0) and (P.Style < Length(Editor.Document.Styles)) then
  begin
    Name := Editor.Document.Styles[P.Style].Name;
    if (Pos('제목 ', Name) = 1) or (Pos('개요 ', Name) = 1) then
      Result := StrToIntDef(Trim(Copy(Name, Length('제목 ') + 1, 3)), 0);
  end;
  if (P.Text = '') or not (Result in [1..9]) then
    Result := 0;
end;

function THwpSkill.ParaNote(Para: Integer): string;
var
  P: THwpPara;
  Cell: THwpCell;
  Head: THwpHead;
begin
  Result := '';
  P := Paras[Para];
  if TableOf(P, Cell) <> nil then
    Result := Format('table r%dc%d', [Cell.Row + 1, Cell.Col + 1])
  else if (P.List <> nil) and (P.List.Owner is THwpText) then
    if THwpText(P.List.Owner).IsNote then
      Result := 'note'
    else
      Result := 'header or footer';
  if ParaLevel(Para) > 0 then
    Result := Trim(Result + ' heading ' + IntToStr(ParaLevel(Para)))
  else
  begin
    if (P.Style > 0) and (P.Style < Length(Editor.Document.Styles)) and
      (Editor.Document.Styles[P.Style].Name <> '본문') then
      Result := Trim(Result + ' style ' + Editor.Document.Styles[P.Style].Name);
    Head := Editor.Document.ParaLook(P.Look).Head;
    if Head in [hhNumber, hhBullet] then
      Result := Trim(Result + ' list level ' +
        IntToStr(Editor.Document.ParaLook(P.Look).Level));
  end;
end;

function THwpSkill.BoxOf(Para: Integer): Pointer;
begin
  Result := Paras[Para].List;
end;

function THwpSkill.NextIn(Para: Integer): Integer;
var
  I, At: Integer;
  List: THwpList;
begin
  Result := -1;
  List := Paras[Para].List;
  At := List.IndexOf(Paras[Para]);
  if At + 1 >= List.Count then
    Exit;
  for I := Para + 1 to High(FParas) do
    if FParas[I] = List[At + 1] then
      Exit(I);
end;

function THwpSkill.TableSpan(Para: Integer; out First, Last: Integer): Boolean;
var
  Table: THwpTable;
  Cell: THwpCell;

  function IsInside(P: THwpPara): Boolean;
  var
    Owner: THwpControl;
    Cell: THwpCell;
    Next: THwpPara;
    I: Integer;
  begin
    Result := TableOf(P, Cell) = Table;
    if Result or (P.List = nil) then
      Exit;
    { A table in a table: the paragraph that its host is }
    Owner := P.List.Owner;
    if Owner = nil then
      Exit;
    Next := nil;
    for I := 0 to High(FParas) do
      if FParas[I].PlaceOf(Owner) >= 0 then
      begin
        Next := FParas[I];
        Break;
      end;
    Result := (Next <> nil) and IsInside(Next);
  end;

begin
  First := Para;
  Last := Para;
  Table := TableOf(Paras[Para], Cell);
  Result := Table <> nil;
  if not Result then
    Exit;
  while (First > 0) and IsInside(FParas[First - 1]) do
    Dec(First);
  while (Last < High(FParas)) and IsInside(FParas[Last + 1]) do
    Inc(Last);
end;

function THwpSkill.StartOf(Para: Integer): Integer;
begin
  Result := Editor.StartOf(Paras[Para]);
end;

function THwpSkill.EndOf(Para: Integer): Integer;
begin
  Result := Length(Paras[Para].Text);
end;

function THwpSkill.UnitsOf(const Text: string): Integer;
var
  Wide: UnicodeString;
  I: Integer;
begin
  Wide := UTF8Decode(Text);
  Result := Length(Wide);
  { A tab is a control with eight units. }
  for I := 1 to Length(Wide) do
    if Wide[I] = #9 then
      Inc(Result, 7);
end;

function THwpSkill.FindIn(Para: Integer; const Text: string; From: Integer; out First,
  Behind: Integer): Boolean;
var
  Wide: UnicodeString;
begin
  Wide := UTF8Decode(Text);
  First := Pos(Wide, Paras[Para].Text, From + 1) - 1;
  Behind := First + Length(Wide);
  Result := First >= 0;
end;

procedure THwpSkill.SelectRange(Para1, Place1, Para2, Place2: Integer);
begin
  Editor.Select(HwpPlace(Paras[Para1], Place1), HwpPlace(Paras[Para2], Place2));
end;

procedure THwpSkill.TypeText(const Text: string);
begin
  Editor.InsertText(Text);
  FIsStale := True;
end;

procedure THwpSkill.RemoveText;
begin
  Editor.DeleteSelection;
  FIsStale := True;
end;

procedure THwpSkill.Split;
begin
  Editor.SplitParagraph;
  FIsStale := True;
end;

procedure THwpSkill.MakeLink(const Address, Text: string);
begin
  Editor.SetLink(Address);
  FIsStale := True;
end;

procedure THwpSkill.PageBreak;
begin
  Editor.InsertBreak('page');
  FIsStale := True;
end;

procedure THwpSkill.SetLevel(Level: Integer);
const
  Sizes: array[-1..6] of Integer = (2000, 0, 1600, 1400, 1300, 1200, 1100, 1000);
var
  Index: Integer;
begin
  Index := -1;
  if Level = 0 then
  begin
    ApplyBody;
    Exit;
  end;
  { The styles for headings put numbers before the text, so they are only used where the
    document does so already. }
  if (Level > 0) and (Editor.Headings <> nil) then
  begin
    Index := Editor.Document.StyleIndex('개요 ' + IntToStr(Level));
    if Index < 0 then
      Index := Editor.Document.StyleIndex('제목 ' + IntToStr(Level));
  end;
  if Index >= 0 then
    Editor.SetStyle(Index)
  else
  begin
    Editor.FormatText(hlSize, Sizes[Min(Level, 6)]);
    Editor.FormatText(hlBold, 1);
    if Level < 0 then
      Editor.FormatParas(hpAlign, Ord(haCenter));
  end;
  FIsStale := True;
end;

procedure THwpSkill.SetNamedStyle(const Name: string);
var
  Index: Integer;
begin
  Index := Editor.Document.StyleIndex(Name);
  if Index < 0 then
    raise EAiTool.CreateFmt('there is no style "%s". There are: %s', [Name, StyleNames]);
  Editor.SetStyle(Index);
  FIsStale := True;
end;

function THwpSkill.StyleNames: string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Editor.Document.Styles) do
    if (Editor.Document.Styles[I].Kind and 1 = 0) and (Length(Result) < 1500) then
    begin
      if Result <> '' then
        Result := Result + ', ';
      Result := Result + ShortLine(Editor.Document.Styles[I].Name, 40);
    end;
end;

procedure THwpSkill.SetListKind(Kind, Depth: Integer);
const
  Kinds: array[0..2] of THwpHead = (hhNone, hhBullet, hhNumber);
begin
  if Kind = 1 then
    Editor.SetList(hhBullet, '•')
  else
    Editor.SetList(Kinds[Kind]);
  if (Kind > 0) and (Depth > 0) then
    Editor.FormatParas(hpLevel, Min(Depth, 6));
  if Kind > 0 then
    Editor.FormatParas(hpLeft, 2000 * (Depth + 1));
  FIsStale := True;
end;

{ The numbers of colors in the file have red at their end. }
function HwpColorOf(const Hex: string): Int64;
begin
  Result := StrToInt('$' + Copy(Hex, 5, 2) + Copy(Hex, 3, 2) + Copy(Hex, 1, 2));
end;

procedure THwpSkill.FormatLetters(Edit: TJson);
begin
  if SwitchArg(Edit, 'bold') >= 0 then
    Editor.FormatText(hlBold, SwitchArg(Edit, 'bold'));
  if SwitchArg(Edit, 'italic') >= 0 then
    Editor.FormatText(hlItalic, SwitchArg(Edit, 'italic'));
  if SwitchArg(Edit, 'underline') >= 0 then
    Editor.FormatText(hlUnderline, SwitchArg(Edit, 'underline'));
  if SwitchArg(Edit, 'strike') >= 0 then
    Editor.FormatText(hlStrike, SwitchArg(Edit, 'strike'));
  if HasArg(Edit, 'size') then
    Editor.FormatText(hlSize, EnsureRange(Round(NumberArg(Edit, 'size', 10) * 100), 100, 409600));
  if TextArg(Edit, 'font') <> '' then
    Editor.FormatText(hlFont, 0, TextArg(Edit, 'font'));
  if HasArg(Edit, 'color') then
    Editor.FormatText(hlColor, HwpColorOf(ColorArg(Edit, 'color')));
  if HasArg(Edit, 'highlight') then
    if IsNullArg(Edit, 'highlight') then
      Editor.FormatText(hlShade, NoHwpColor)
    else
      Editor.FormatText(hlShade, HwpColorOf(ColorArg(Edit, 'highlight')));
  FIsStale := True;
end;

procedure THwpSkill.FormatLines(Edit: TJson);
var
  Align: string;

  procedure Take(const Key: string; Kind: THwpParaKind);
  begin
    if HasArg(Edit, Key) then
      Editor.FormatParas(Kind, EnsureRange(Round(NumberArg(Edit, Key, 0) * PointUnits),
        -200000, 200000));
  end;

begin
  if HasArg(Edit, 'align') then
  begin
    Align := TextArg(Edit, 'align');
    if Align = 'left' then
      Editor.FormatParas(hpAlign, Ord(haLeft))
    else if Align = 'center' then
      Editor.FormatParas(hpAlign, Ord(haCenter))
    else if Align = 'right' then
      Editor.FormatParas(hpAlign, Ord(haRight))
    else
      Editor.FormatParas(hpAlign, Ord(haJustify));
  end;
  if HasArg(Edit, 'line_spacing') then
    Editor.FormatParas(hpSpacing, EnsureRange(Round(NumberArg(Edit, 'line_spacing', 160)), 10,
      500));
  Take('space_before', hpBefore);
  Take('space_after', hpAfter);
  Take('indent_left', hpLeft);
  Take('first_line', hpIndent);
  FIsStale := True;
end;

procedure THwpSkill.KeepBody(Para: Integer);
var
  P, Each: THwpPara;
  I: Integer;
  Doc: THwpDocument;

  function IsBody(Index: Integer): Boolean;
  begin
    Result := (FParas[Index].List = P.List) and (ParaLevel(Index) = 0) and
      (Doc.ParaLook(FParas[Index].Look).Head = hhNone) and (FParas[Index].Text <> '') and
      (FParas[Index].Controls = nil);
  end;

begin
  Doc := Editor.Document;
  P := Paras[Para];
  Each := nil;
  { The text before it is a better pattern than a heading or a list. }
  for I := Para downto Max(0, Para - 40) do
    if IsBody(I) then
    begin
      Each := FParas[I];
      Break;
    end;
  if Each <> nil then
  begin
    FBodyStyle := Each.Style;
    FBodyPara := Each.Look;
    FBodyLook := 0;
    if Each.Runs <> nil then
      FBodyLook := Each.Runs[High(Each.Runs)].Look;
  end
  else if Doc.Styles <> nil then
  begin
    FBodyStyle := 0;
    FBodyPara := Doc.Styles[0].ParaLook;
    FBodyLook := Doc.Styles[0].Look;
  end;
end;

procedure THwpSkill.ApplyBody;
var
  First, Last, I, J: Integer;
  P: THwpPara;
begin
  if (Editor.Document.Styles = nil) or (FBodyStyle > High(Editor.Document.Styles)) then
    Exit;
  Selected(First, Last);
  if First < 0 then
    Exit;
  Editor.BeginEdit;
  try
    for I := First to Last do
    begin
      P := FParas[I];
      if P.List <> FParas[First].List then
        Continue;
      Editor.Cover(P);
      P.Style := FBodyStyle;
      P.Look := FBodyPara;
      for J := 0 to High(P.Runs) do
        P.Runs[J].Look := FBodyLook;
      P.TouchText;
      P.Touch;
    end;
  finally
    Editor.EndEdit;
  end;
  FIsStale := True;
end;

function THwpSkill.InsertGrid(Rows, Cols: Integer; var Cur: Integer;
  out Cell: Integer): Boolean;
begin
  Editor.InsertTable(Rows, Cols);
  FIsStale := True;
  Cell := Cur + 1;
  Result := False;
end;

procedure THwpSkill.TableAction(const Action: string; Op: TJson);
begin
  if Action = 'add_row_above' then
    Editor.InsertRow(False)
  else if Action = 'add_row_below' then
    Editor.InsertRow(True)
  else if Action = 'add_column_left' then
    Editor.InsertColumn(False)
  else if Action = 'add_column_right' then
    Editor.InsertColumn(True)
  else if Action = 'delete_row' then
    Editor.DeleteRows
  else if Action = 'delete_column' then
    Editor.DeleteColumns
  else if Action = 'delete_table' then
    Editor.DeleteTable
  else if Action = 'merge_cells' then
    Editor.MergeCells
  else if Action = 'cell_color' then
    Editor.SetCellColor(HwpColorOf(ColorArg(Op, 'color')))
  else
    raise EAiTool.CreateFmt('unknown action "%s"', [Action]);
  FIsStale := True;
end;

function THwpSkill.Selected(out First, Last: Integer): Boolean;
var
  I, A, B: Integer;
begin
  Paras;
  A := -1;
  B := -1;
  for I := 0 to High(FParas) do
  begin
    if FParas[I] = Editor.Anchor.Para then
      A := I;
    if FParas[I] = Editor.Caret.Para then
      B := I;
  end;
  First := Min(A, B);
  Last := Max(A, B);
  Result := Editor.HasSelection and (First >= 0);
end;

function THwpSkill.SelectedText: string;
begin
  Result := Editor.SelectedText;
end;

end.
