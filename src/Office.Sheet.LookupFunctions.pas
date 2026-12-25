{ The functions of formulas that look things up, that speak of places, and that give whole
  arrays. Using this unit is enough for formulas to know them. }
unit Office.Sheet.LookupFunctions;

{$mode delphi}{$H+}

interface

implementation

uses
  SysUtils, Math, Office.Sheet.Types, Office.Sheet.Refs, Office.Sheet.Formula,
  Office.Sheet.Evaluate, Office.Sheet.Functions, Office.Sheet.AreaFunctions;

type
  { One row or column to look through }
  TLine = record
    Values: TFormulaResult;
    Down: Boolean;
    { Nothing is behind the last used cell }
    Count: Integer;
  end;

function LineOf(E: TEvaluator; const Values: TFormulaResult; Down: Boolean): TLine;
var
  Height, Width: Integer;
  Used: TCellArea;
begin
  Result.Values := Values;
  Result.Down := Down;
  MeasureResult(Values, Height, Width);
  Result.Count := Width;
  if Down then
    Result.Count := Height;
  if Values.Kind <> rkArea then
    Exit;
  Used := E.Source.UsedArea(Values.Sheet);
  if Down then
    Result.Count := Max(0, Min(Result.Count, Used.LastRow - Values.Area.Row + 1))
  else
    Result.Count := Max(0, Min(Result.Count, Used.LastColumn - Values.Area.Column + 1));
end;

function LineItem(E: TEvaluator; const Line: TLine; Index: Integer): TSheetValue;
begin
  if Line.Down then
    Result := ValueAt(E, Line.Values, Index, 0)
  else
    Result := ValueAt(E, Line.Values, 0, Index);
end;

{ The place of the same value, from 0, or -1. ? and * have their meaning. }
function FindSame(E: TEvaluator; const Wanted: TSheetValue; const Line: TLine; Loose: Boolean;
  Backward: Boolean = False): Integer;
var
  I, At: Integer;
  Pattern: UnicodeString;
  Item: TSheetValue;
begin
  Loose := Loose and (Wanted.Kind = vkText) and HasPattern(Wanted.Text);
  if Loose then
    Pattern := UTF8Decode(FoldText(Wanted.Text));
  for I := 0 to Line.Count - 1 do
  begin
    At := I;
    if Backward then
      At := Line.Count - 1 - I;
    Item := LineItem(E, Line, At);
    if Item.Kind <> Wanted.Kind then
      Continue;
    if Loose then
    begin
      if MatchPattern(Pattern, UTF8Decode(FoldText(Item.Text)), 1, 1, True) then
        Exit(At);
    end
    else if CompareValues(Item, Wanted) = 0 then
      Exit(At);
  end;
  Result := -1;
end;

{ The last value that is not larger, in a line that rises. The line is halved as Excel does
  it, and cells of another kind are passed over. }
function FindRising(E: TEvaluator; const Wanted: TSheetValue; const Line: TLine): Integer;
var
  Low, High, Middle, Probe: Integer;
begin
  Result := -1;
  Low := 0;
  High := Line.Count - 1;
  while Low <= High do
  begin
    Middle := (Low + High) div 2;
    Probe := Middle;
    while (Probe <= High) and (LineItem(E, Line, Probe).Kind <> Wanted.Kind) do
      Inc(Probe);
    if Probe > High then
      High := Middle - 1
    else if CompareValues(LineItem(E, Line, Probe), Wanted) <= 0 then
    begin
      Result := Probe;
      Low := Probe + 1;
    end
    else
      High := Middle - 1;
  end;
end;

{ The last value that is not smaller, in a line that falls }
function FindFalling(E: TEvaluator; const Wanted: TSheetValue; const Line: TLine): Integer;
var
  I, Order: Integer;
  Item: TSheetValue;
begin
  Result := -1;
  for I := 0 to Line.Count - 1 do
  begin
    Item := LineItem(E, Line, I);
    if Item.Kind <> Wanted.Kind then
      Continue;
    Order := CompareValues(Item, Wanted);
    if Order < 0 then
      Exit;
    Result := I;
    if Order = 0 then
      Exit;
  end;
end;

function FindInLine(E: TEvaluator; Wanted: TSheetValue; const Line: TLine; Mode: Integer):
  Integer;
begin
  if Wanted.Kind = vkEmpty then
    Wanted := NumberValue(0);
  if Mode = 0 then
    Result := FindSame(E, Wanted, Line, True)
  else if Mode > 0 then
    Result := FindRising(E, Wanted, Line)
  else
    Result := FindFalling(E, Wanted, Line);
end;

{ For XLOOKUP and XMATCH. Mode is 0 for the same value, -1 and 1 for the next smaller or
  larger one, and 2 for a pattern. }
function FindAny(E: TEvaluator; Wanted: TSheetValue; const Line: TLine; Mode,
  Direction: Integer): Integer;
var
  I, At: Integer;
  Item, Nearest: TSheetValue;
begin
  if Wanted.Kind = vkEmpty then
    Wanted := NumberValue(0);
  Result := FindSame(E, Wanted, Line, Mode = 2, Direction < 0);
  if (Result >= 0) or (Abs(Mode) <> 1) then
    Exit;
  Nearest := EmptyValue;
  for I := 0 to Line.Count - 1 do
  begin
    At := I;
    if Direction < 0 then
      At := Line.Count - 1 - I;
    Item := LineItem(E, Line, At);
    if (Item.Kind = Wanted.Kind) and (CompareValues(Item, Wanted) = Mode) and
      ((Result < 0) or (CompareValues(Item, Nearest) = -Mode)) then
    begin
      Result := At;
      Nearest := Item;
    end;
  end;
end;

{ A part of an area or array }
function PartOf(const Value: TFormulaResult; Row, Column, Height, Width: Integer):
  TFormulaResult;
var
  I, J: Integer;
begin
  if Value.Kind = rkArea then
  begin
    Result := Value;
    Result.Area := CellArea(Value.Area.Row + Row, Value.Area.Column + Column, Value.Area.Row +
      Row + Height - 1, Value.Area.Column + Column + Width - 1);
    Exit;
  end;
  if (Height = 1) and (Width = 1) then
  begin
    if Value.Kind = rkArray then
      Exit(Plain(ItemOf(Value, Row, Column)));
    Exit(Plain(Value.Value));
  end;
  Result := NewArray(Height, Width);
  for I := 0 to Height - 1 do
    for J := 0 to Width - 1 do
      Result.Items[I * Width + J] := ItemOf(Value, Row + I, Column + J);
end;

{ VLOOKUP, and HLOOKUP with Variant 1 }
function FVLookup(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Wanted, Table: TFormulaResult;
  Index: Double;
  Near, Down: Boolean;
  Error, Item: TSheetValue;
  Height, Width, At, I: Integer;
  Line: TLine;
begin
  Down := E.Variant = 0;
  Wanted := E.Reduce(E.Eval(N[0]));
  Table := E.Whole(N[1]);
  if not (Table.Kind in [rkArea, rkArray]) then
    Exit(PlainError(ErrNA));
  if not NumberOf(E, N, 2, 1, Index, Result) then
    Exit;
  Near := True;
  if N.Count > 3 then
  begin
    Near := False;
    if (N[3].Kind <> nkMissing) and not ToLogical(E.One(N[3]), Near, Error) then
      Exit(Plain(Error));
  end;
  MeasureResult(Table, Height, Width);
  if Index < 1 then
    Exit(PlainError(ErrValue));
  if (Down and (Index >= Width + 1)) or (not Down and (Index >= Height + 1)) then
    Exit(PlainError(ErrRef));
  if Down then
    Line := LineOf(E, PartOf(Table, 0, 0, Height, 1), True)
  else
    Line := LineOf(E, PartOf(Table, 0, 0, 1, Width), False);
  Result := NewArray(1, 1);
  if Wanted.Kind = rkArray then
    Result := NewArray(Wanted.Rows, Wanted.Columns);
  for I := 0 to High(Result.Items) do
  begin
    Item := Wanted.Value;
    if Wanted.Kind = rkArray then
      Item := Wanted.Items[I];
    if Item.Kind <> vkError then
    begin
      At := FindInLine(E, Item, Line, Ord(Near));
      if At < 0 then
        Item := Fail(ErrNA)
      else if Down then
        Item := ValueAt(E, Table, At, Trunc(Index) - 1)
      else
        Item := ValueAt(E, Table, Trunc(Index) - 1, At);
    end;
    Result.Items[I] := Item;
  end;
  if Wanted.Kind <> rkArray then
    Result := Plain(Result.Items[0]);
end;

{ MATCH, and XMATCH with Variant 1 }
function FMatch(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Wanted, Values: TFormulaResult;
  Mode, Direction: Double;
  Height, Width, At, I: Integer;
  Item: TSheetValue;
  Line: TLine;
  Newer: Boolean;
begin
  Newer := E.Variant = 1;
  Wanted := E.Reduce(E.Eval(N[0]));
  Values := E.Whole(N[1]);
  if not (Values.Kind in [rkArea, rkArray]) then
    Exit(PlainError(ErrNA));
  if not NumberOf(E, N, 2, Ord(not Newer), Mode, Result) or
    not NumberOf(E, N, 3, 1, Direction, Result) then
    Exit;
  MeasureResult(Values, Height, Width);
  if (Height > 1) and (Width > 1) then
    Exit(PlainError(ErrNA));
  Line := LineOf(E, Values, Width = 1);
  Result := NewArray(1, 1);
  if Wanted.Kind = rkArray then
    Result := NewArray(Wanted.Rows, Wanted.Columns);
  for I := 0 to High(Result.Items) do
  begin
    Item := Wanted.Value;
    if Wanted.Kind = rkArray then
      Item := Wanted.Items[I];
    if Item.Kind <> vkError then
    begin
      if Newer then
        At := FindAny(E, Item, Line, Trunc(Mode), Sign(Direction))
      else
        At := FindInLine(E, Item, Line, Sign(Mode));
      if At < 0 then
        Item := Fail(ErrNA)
      else
        Item := NumberValue(At + 1);
    end;
    Result.Items[I] := Item;
  end;
  if Wanted.Kind <> rkArray then
    Result := Plain(Result.Items[0]);
end;

function FXLookup(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Wanted, Values, Answers: TFormulaResult;
  Mode, Direction: Double;
  Height, Width, AnswerHeight, AnswerWidth, At, I: Integer;
  Line, Other: TLine;

  function Missing: TFormulaResult;
  begin
    if (N.Count > 3) and (N[3].Kind <> nkMissing) then
      Result := E.Eval(N[3])
    else
      Result := PlainError(ErrNA);
  end;

begin
  Wanted := E.Reduce(E.Eval(N[0]));
  Values := E.Whole(N[1]);
  Answers := E.Whole(N[2]);
  if not NumberOf(E, N, 4, 0, Mode, Result) or not NumberOf(E, N, 5, 1, Direction, Result) then
    Exit;
  MeasureResult(Values, Height, Width);
  MeasureResult(Answers, AnswerHeight, AnswerWidth);
  if ((Height > 1) and (Width > 1)) or ((Width = 1) and (Height <> AnswerHeight)) or
    ((Width > 1) and (Width <> AnswerWidth)) then
    Exit(PlainError(ErrValue));
  Line := LineOf(E, Values, Width = 1);
  if Wanted.Kind = rkArray then
  begin
    { One answer for each }
    Other := LineOf(E, Answers, Width = 1);
    Result := NewArray(Wanted.Rows, Wanted.Columns);
    for I := 0 to High(Result.Items) do
    begin
      At := FindAny(E, Wanted.Items[I], Line, Trunc(Mode), Sign(Direction));
      if Wanted.Items[I].Kind = vkError then
        Result.Items[I] := Wanted.Items[I]
      else if At >= 0 then
        Result.Items[I] := LineItem(E, Other, At)
      else
        Result.Items[I] := SingleValue(E.Source, Missing, E.Row, E.Column);
    end;
    Exit;
  end;
  if Wanted.Value.Kind = vkError then
    Exit(Wanted);
  At := FindAny(E, Wanted.Value, Line, Trunc(Mode), Sign(Direction));
  if At < 0 then
    Result := Missing
  else if Width = 1 then
    Result := PartOf(Answers, At, 0, 1, AnswerWidth)
  else
    Result := PartOf(Answers, 0, At, AnswerHeight, 1);
end;

function FLookup(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Wanted: TSheetValue;
  Values, Answers: TFormulaResult;
  Height, Width, At: Integer;
  Down: Boolean;
  Other: TLine;
begin
  Wanted := E.One(N[0]);
  if Wanted.Kind = vkError then
    Exit(Plain(Wanted));
  Values := E.Whole(N[1]);
  MeasureResult(Values, Height, Width);
  Down := Height >= Width;
  Answers := Values;
  { Of a table, the first line is looked through and the last one gives the answer }
  if Down then
    Values := PartOf(Answers, 0, 0, Height, 1)
  else
    Values := PartOf(Answers, 0, 0, 1, Width);
  At := FindInLine(E, Wanted, LineOf(E, Values, Down), 1);
  if At < 0 then
    Exit(PlainError(ErrNA));
  if N.Count > 2 then
  begin
    Answers := E.Whole(N[2]);
    MeasureResult(Answers, Height, Width);
    Other := LineOf(E, Answers, Width = 1);
  end
  else if Down then
    Other := LineOf(E, PartOf(Answers, 0, Width - 1, Height, 1), True)
  else
    Other := LineOf(E, PartOf(Answers, Height - 1, 0, 1, Width), False);
  Result := Plain(LineItem(E, Other, At));
end;

function FIndex(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Table: TFormulaResult;
  Row, Column: Double;
  Height, Width, R, C: Integer;
begin
  Table := E.Whole(N[0]);
  if (Table.Kind = rkValue) and (Table.Value.Kind = vkError) then
    Exit(Table);
  if not NumberOf(E, N, 1, 0, Row, Result) or not NumberOf(E, N, 2, 0, Column, Result) then
    Exit;
  MeasureResult(Table, Height, Width);
  { One number counts along a single row }
  if (N.Count = 2) and (Height = 1) and (Width > 1) then
  begin
    Column := Row;
    Row := 1;
  end;
  if (Row < 0) or (Column < 0) then
    Exit(PlainError(ErrValue));
  if (Row >= Height + 1) or (Column >= Width + 1) then
    Exit(PlainError(ErrRef));
  R := Trunc(Row);
  C := Trunc(Column);
  if (R = 0) and (C = 0) then
    Result := Table
  else if R = 0 then
    Result := PartOf(Table, 0, C - 1, Height, 1)
  else if C = 0 then
    Result := PartOf(Table, R - 1, 0, 1, Width)
  else
    Result := PartOf(Table, R - 1, C - 1, 1, 1);
end;

{ A line that starts at From and has so many cells, which can go backwards }
function StretchLine(var First, Last: Integer; Shift, Count: Double; Limit: Integer): Boolean;
begin
  if (Abs(Shift) > Limit) or (Abs(Count) > Limit) or (Int(Count) = 0) then
    Exit(False);
  Inc(First, Trunc(Shift));
  if Count > 0 then
    Last := First + Trunc(Count) - 1
  else
  begin
    Last := First;
    First := Last + Trunc(Count) + 1;
  end;
  Result := (First >= 0) and (Last < Limit);
end;

function FOffset(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Base: TFormulaResult;
  Rows, Columns, Height, Width: Double;
  OldHeight, OldWidth: Integer;
begin
  Base := E.Eval(N[0]);
  if Base.Kind <> rkArea then
    Exit(PlainError(ErrValue));
  MeasureResult(Base, OldHeight, OldWidth);
  if not NumberOf(E, N, 1, 0, Rows, Result) or not NumberOf(E, N, 2, 0, Columns, Result) or
    not NumberOf(E, N, 3, OldHeight, Height, Result) or
    not NumberOf(E, N, 4, OldWidth, Width, Result) then
    Exit;
  if not StretchLine(Base.Area.Row, Base.Area.LastRow, Rows, Height, MaxSheetRows) or
    not StretchLine(Base.Area.Column, Base.Area.LastColumn, Columns, Width,
    MaxSheetColumns) then
    Exit(PlainError(ErrRef));
  Result := Base;
end;

function FIndirect(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Text, Error: TSheetValue;
  Node: TFormulaNode;
  Usual: Boolean;
begin
  Text := E.One(N[0]);
  if Text.Kind = vkError then
    Exit(Plain(Text));
  Usual := True;
  if (N.Count > 1) and not ToLogical(E.One(N[1]), Usual, Error) then
    Exit(Plain(Error));
  if not Usual then
    raise EUnknownFormula.Create('R1C1');
  try
    Node := ParseFormula(ToText(Text));
  except
    on EFormulaError do
      Exit(PlainError(ErrRef));
  end;
  try
    if not (Node.Kind in [nkArea, nkName, nkTable]) then
      Exit(PlainError(ErrRef));
    Result := E.Eval(Node);
    if Result.Kind <> rkArea then
      Result := PlainError(ErrRef);
  finally
    Node.Free;
  end;
end;

{ ROW, and COLUMN with Variant 1. Of an area there is one number for each line. }
function FRow(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Area: TFormulaResult;
  I, First, Last: Integer;
  Rows: Boolean;
begin
  Rows := E.Variant = 0;
  First := E.Column;
  if Rows then
    First := E.Row;
  Last := First;
  if N.Count > 0 then
  begin
    Area := E.Eval(N[0]);
    if Area.Kind <> rkArea then
    begin
      if Area.Value.Kind = vkError then
        Exit(Area);
      Exit(PlainError(ErrValue));
    end;
    First := Area.Area.Column;
    Last := Area.Area.LastColumn;
    if Rows then
    begin
      First := Area.Area.Row;
      Last := Area.Area.LastRow;
    end;
  end;
  if (E.ArrayDepth <= 0) or (First = Last) then
    Exit(PlainNumber(First + 1));
  if Rows then
    Result := NewArray(Last - First + 1, 1)
  else
    Result := NewArray(1, Last - First + 1);
  for I := 0 to High(Result.Items) do
    Result.Items[I] := NumberValue(First + I + 1);
end;

{ ROWS, and COLUMNS with Variant 1 }
function FRows(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Height, Width: Integer;
  Value: TFormulaResult;
  Rows: Boolean;
begin
  Rows := E.Variant = 0;
  Value := E.Whole(N[0]);
  if (Value.Kind = rkValue) and (Value.Value.Kind = vkError) then
    Exit(Value);
  MeasureResult(Value, Height, Width);
  if not Rows then
    Height := Width;
  Result := PlainNumber(Height);
end;

{ ISFORMULA, and FORMULATEXT with Variant 1 }
function FIsFormula(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Area: TFormulaResult;
  Text: string;
  WantsText: Boolean;
begin
  WantsText := E.Variant = 1;
  Area := E.Eval(N[0]);
  if Area.Kind <> rkArea then
    Exit(PlainError(ErrValue));
  Text := E.Source.CellFormula(Area.Sheet, Area.Area.Row, Area.Area.Column);
  if not WantsText then
    Exit(Plain(LogicalValue(Text <> '')));
  if Text = '' then
    Exit(PlainError(ErrNA));
  Result := Plain(TextValue('=' + Text));
end;

function FIsRef(E: TEvaluator; N: TFormulaNode): TFormulaResult;
begin
  Result := Plain(LogicalValue(E.Eval(N[0]).Kind = rkArea));
end;

function FType(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Value: TFormulaResult;
begin
  Value := E.Eval(N[0]);
  if (Value.Kind = rkArray) or ((Value.Kind = rkArea) and not Value.Area.IsCell) then
    Exit(PlainNumber(64));
  case E.Reduce(Value).Value.Kind of
    vkText: Result := PlainNumber(2);
    vkLogical: Result := PlainNumber(4);
    vkError: Result := PlainNumber(16);
  else
    Result := PlainNumber(1);
  end;
end;

{ Arrays }

function FTranspose(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Value: TFormulaResult;
  I, J: Integer;
begin
  Value := E.ToArray(E.Whole(N[0]));
  Result := NewArray(Value.Columns, Value.Rows);
  for I := 0 to Value.Rows - 1 do
    for J := 0 to Value.Columns - 1 do
      Result.Items[J * Value.Rows + I] := Value.Items[I * Value.Columns + J];
end;

function FMMult(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  A, B: TFormulaResult;
  I, J, K: Integer;
  Sum: Double;

  function AllNumbers(const Value: TFormulaResult): Boolean;
  var
    M: Integer;
  begin
    for M := 0 to High(Value.Items) do
      if Value.Items[M].Kind <> vkNumber then
        Exit(False);
    Result := True;
  end;

begin
  A := E.ToArray(E.Whole(N[0]));
  B := E.ToArray(E.Whole(N[1]));
  if (A.Columns <> B.Rows) or not AllNumbers(A) or not AllNumbers(B) then
    Exit(PlainError(ErrValue));
  Result := NewArray(A.Rows, B.Columns);
  for I := 0 to A.Rows - 1 do
    for J := 0 to B.Columns - 1 do
    begin
      Sum := 0;
      for K := 0 to A.Columns - 1 do
        Sum := Sum + A.Items[I * A.Columns + K].Num * B.Items[K * B.Columns + J].Num;
      Result.Items[I * B.Columns + J] := NumberValue(Sum);
    end;
end;

function FSequence(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Rows, Columns, Start, Step: Double;
  I: Integer;
begin
  if not NumberOf(E, N, 0, 1, Rows, Result) or not NumberOf(E, N, 1, 1, Columns, Result) or
    not NumberOf(E, N, 2, 1, Start, Result) or not NumberOf(E, N, 3, 1, Step, Result) then
    Exit;
  if (Rows < 1) or (Columns < 1) or (Rows >= MaxSheetRows + 1) or
    (Columns >= MaxSheetColumns + 1) then
    Exit(PlainError(ErrValue));
  Result := NewArray(Trunc(Rows), Trunc(Columns));
  for I := 0 to High(Result.Items) do
    Result.Items[I] := NumberValue(Start + I * Step);
end;

type
  TOrder = array of Integer;

{ Some rows of an array, or some columns }
function TakeLines(const Value: TFormulaResult; const Chosen: TOrder; Rows: Boolean):
  TFormulaResult;
var
  I, J: Integer;
begin
  if Rows then
    Result := NewArray(Length(Chosen), Value.Columns)
  else
    Result := NewArray(Value.Rows, Length(Chosen));
  for I := 0 to Result.Rows - 1 do
    for J := 0 to Result.Columns - 1 do
      if Rows then
        Result.Items[I * Result.Columns + J] := Value.Items[Chosen[I] * Value.Columns + J]
      else
        Result.Items[I * Result.Columns + J] := Value.Items[I * Value.Columns + Chosen[J]];
end;

procedure Append(var Items: TOrder; Item: Integer);
begin
  SetLength(Items, Length(Items) + 1);
  Items[High(Items)] := Item;
end;

const
  ErrCalc = '#CALC!';

function FFilter(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Value, Wanted: TFormulaResult;
  Chosen: TOrder;
  I: Integer;
  Rows, Answer: Boolean;
  Error: TSheetValue;
begin
  Value := E.ToArray(E.Whole(N[0]));
  Wanted := E.ToArray(E.Whole(N[1]));
  Rows := (Wanted.Columns = 1) and (Wanted.Rows = Value.Rows);
  if not Rows and ((Wanted.Rows <> 1) or (Wanted.Columns <> Value.Columns)) then
    Exit(PlainError(ErrValue));
  Chosen := nil;
  for I := 0 to High(Wanted.Items) do
  begin
    if not ToLogical(Wanted.Items[I], Answer, Error) then
      Exit(Plain(Error));
    if Answer then
      Append(Chosen, I);
  end;
  if Chosen <> nil then
    Result := TakeLines(Value, Chosen, Rows)
  else if N.Count > 2 then
    Result := E.Eval(N[2])
  else
    Result := PlainError(ErrCalc);
end;

{ Whether two rows, or two columns, are not the same }
function LinesDiffer(const Value: TFormulaResult; A, B: Integer; Rows: Boolean): Boolean;
var
  I, Count, Step, Start: Integer;
begin
  Count := Value.Rows;
  Step := Value.Columns;
  Start := 1;
  if Rows then
  begin
    Count := Value.Columns;
    Step := 1;
    Start := Value.Columns;
  end;
  for I := 0 to Count - 1 do
    if CompareValues(Value.Items[A * Start + I * Step], Value.Items[B * Start + I *
      Step]) <> 0 then
      Exit(True);
  Result := False;
end;

function FUnique(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Value: TFormulaResult;
  Chosen, Counts, Single: TOrder;
  ByColumn, Once: Double;
  I, J, Count, Known: Integer;
  Rows: Boolean;
begin
  Value := E.ToArray(E.Whole(N[0]));
  if not NumberOf(E, N, 1, 0, ByColumn, Result) or not NumberOf(E, N, 2, 0, Once, Result) then
    Exit;
  Rows := ByColumn = 0;
  Count := Value.Columns;
  if Rows then
    Count := Value.Rows;
  Chosen := nil;
  Counts := nil;
  Single := nil;
  for I := 0 to Count - 1 do
  begin
    Known := -1;
    for J := 0 to High(Chosen) do
      if not LinesDiffer(Value, Chosen[J], I, Rows) then
      begin
        Known := J;
        Break;
      end;
    if Known >= 0 then
      Inc(Counts[Known])
    else
    begin
      Append(Chosen, I);
      Append(Counts, 1);
    end;
  end;
  if Once <> 0 then
  begin
    for I := 0 to High(Chosen) do
      if Counts[I] = 1 then
        Append(Single, Chosen[I]);
    Chosen := Single;
  end;
  if Chosen = nil then
    Exit(PlainError(ErrCalc));
  Result := TakeLines(Value, Chosen, Rows);
end;

type
  TSortKey = record
    Values: TSheetValues;
    Falling: Boolean;
  end;

{ The order of lines by these keys. Equal lines keep their places, and empty ones go last. }
function OrderOf(const Keys: array of TSortKey; Count: Integer): TOrder;
var
  Order, Work: TOrder;
  I: Integer;

  function Compare(A, B: Integer): Integer;
  var
    K: Integer;
    X, Y: TSheetValue;
  begin
    for K := 0 to High(Keys) do
    begin
      X := Keys[K].Values[A];
      Y := Keys[K].Values[B];
      if (X.Kind = vkEmpty) or (Y.Kind = vkEmpty) then
        Result := Ord(X.Kind = vkEmpty) - Ord(Y.Kind = vkEmpty)
      else
      begin
        Result := CompareValues(X, Y);
        if Keys[K].Falling then
          Result := -Result;
      end;
      if Result <> 0 then
        Exit;
    end;
    Result := 0;
  end;

  procedure Sort(Low, High: Integer);
  var
    Middle, A, B, K: Integer;
  begin
    if Low >= High then
      Exit;
    Middle := (Low + High) div 2;
    Sort(Low, Middle);
    Sort(Middle + 1, High);
    A := Low;
    B := Middle + 1;
    for K := Low to High do
      if (B > High) or ((A <= Middle) and (Compare(Order[A], Order[B]) <= 0)) then
      begin
        Work[K] := Order[A];
        Inc(A);
      end
      else
      begin
        Work[K] := Order[B];
        Inc(B);
      end;
    for K := Low to High do
      Order[K] := Work[K];
  end;

begin
  Order := nil;
  Work := nil;
  SetLength(Order, Count);
  SetLength(Work, Count);
  for I := 0 to Count - 1 do
    Order[I] := I;
  Sort(0, Count - 1);
  Result := Order;
end;

function FSort(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Value: TFormulaResult;
  Index, Order, ByColumn: Double;
  Keys: array[0..0] of TSortKey;
  I, Count, Limit: Integer;
  Rows: Boolean;
begin
  Value := E.ToArray(E.Whole(N[0]));
  if not NumberOf(E, N, 1, 1, Index, Result) or not NumberOf(E, N, 2, 1, Order, Result) or
    not NumberOf(E, N, 3, 0, ByColumn, Result) then
    Exit;
  Rows := ByColumn = 0;
  Count := Value.Rows;
  Limit := Value.Columns;
  if not Rows then
  begin
    Count := Value.Columns;
    Limit := Value.Rows;
  end;
  if (Index < 1) or (Index >= Limit + 1) then
    Exit(PlainError(ErrValue));
  Keys[0].Falling := Order < 0;
  SetLength(Keys[0].Values, Count);
  for I := 0 to Count - 1 do
    if Rows then
      Keys[0].Values[I] := Value.Items[I * Value.Columns + Trunc(Index) - 1]
    else
      Keys[0].Values[I] := Value.Items[(Trunc(Index) - 1) * Value.Columns + I];
  Result := TakeLines(Value, OrderOf(Keys, Count), Rows);
end;

function FSortBy(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Value, Key: TFormulaResult;
  Order: Double;
  Keys: array of TSortKey;
  I, Count: Integer;
  Rows: Boolean;
begin
  Value := E.ToArray(E.Whole(N[0]));
  Keys := nil;
  Rows := True;
  Count := Value.Rows;
  I := 1;
  while I < N.Count do
  begin
    Key := E.ToArray(E.Whole(N[I]));
    if I = 1 then
    begin
      Rows := (Key.Columns = 1) and (Key.Rows = Value.Rows);
      if not Rows then
        Count := Value.Columns;
    end;
    if Length(Key.Items) <> Count then
      Exit(PlainError(ErrValue));
    if not NumberOf(E, N, I + 1, 1, Order, Result) then
      Exit;
    SetLength(Keys, Length(Keys) + 1);
    Keys[High(Keys)].Values := Key.Items;
    Keys[High(Keys)].Falling := Order < 0;
    Inc(I, 2);
  end;
  Result := TakeLines(Value, OrderOf(Keys, Count), Rows);
end;

{ VSTACK, and HSTACK with Variant 1 }
function FStack(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Parts: array of TFormulaResult;
  I, J, K, Height, Width, Row, Column: Integer;
  Down: Boolean;
begin
  Down := E.Variant = 0;
  SetLength(Parts, N.Count);
  Height := 0;
  Width := 0;
  for K := 0 to High(Parts) do
  begin
    Parts[K] := E.ToArray(E.Whole(N[K]));
    if Down then
    begin
      Inc(Height, Parts[K].Rows);
      Width := Max(Width, Parts[K].Columns);
    end
    else
    begin
      Inc(Width, Parts[K].Columns);
      Height := Max(Height, Parts[K].Rows);
    end;
  end;
  Result := NewArray(Height, Width);
  for I := 0 to High(Result.Items) do
    Result.Items[I] := Fail(ErrNA);
  Row := 0;
  Column := 0;
  for K := 0 to High(Parts) do
  begin
    for I := 0 to Parts[K].Rows - 1 do
      for J := 0 to Parts[K].Columns - 1 do
        Result.Items[(Row + I) * Width + Column + J] := Parts[K].Items[I * Parts[K].Columns +
          J];
    if Down then
      Inc(Row, Parts[K].Rows)
    else
      Inc(Column, Parts[K].Columns);
  end;
end;

initialization
  AddFunction('VLOOKUP', 3, 4, FVLookup, 0);
  AddFunction('HLOOKUP', 3, 4, FVLookup, 1);
  AddFunction('LOOKUP', 2, 3, FLookup);
  AddFunction('MATCH', 2, 3, FMatch, 0);
  AddFunction('XMATCH', 2, 4, FMatch, 1);
  AddFunction('XLOOKUP', 3, 6, FXLookup);
  AddFunction('INDEX', 2, 3, FIndex);
  AddFunction('OFFSET', 3, 5, FOffset);
  AddFunction('INDIRECT', 1, 2, FIndirect);
  AddFunction('ROW', 0, 1, FRow, 0);
  AddFunction('COLUMN', 0, 1, FRow, 1);
  AddFunction('ROWS', 1, 1, FRows, 0);
  AddFunction('COLUMNS', 1, 1, FRows, 1);
  AddFunction('ISFORMULA', 1, 1, FIsFormula, 0);
  AddFunction('FORMULATEXT', 1, 1, FIsFormula, 1);
  AddFunction('ISREF', 1, 1, FIsRef);
  AddFunction('TYPE', 1, 1, FType);
  AddFunction('TRANSPOSE', 1, 1, FTranspose);
  AddFunction('MMULT', 2, 2, FMMult);
  AddFunction('SEQUENCE', 1, 4, FSequence);
  AddFunction('FILTER', 2, 3, FFilter);
  AddFunction('UNIQUE', 1, 3, FUnique);
  AddFunction('SORT', 1, 4, FSort);
  AddFunction('SORTBY', 2, AnyCount, FSortBy);
  AddFunction('VSTACK', 1, AnyCount, FStack, 0);
  AddFunction('HSTACK', 1, AnyCount, FStack, 1);
end.
