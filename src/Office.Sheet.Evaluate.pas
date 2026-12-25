{ Works formulas out.

  The rules are those of Excel: texts that look like numbers count in sums that are written
  with +, but not in areas; errors win over everything; one cell of an area is taken where
  one value is asked for. A formula that uses what is not known here raises
  EUnknownFormula, and its cell keeps the value that Excel has left in the file. }
unit Office.Sheet.Evaluate;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Sheet.Types, Office.Sheet.Refs, Office.Sheet.Formula;

type
  EUnknownFormula = class(Exception);

  { What a formula can ask about its workbook. Sheets are known by number. }
  TFormulaSource = class
  public
    Date1904: Boolean;
    { -1 for none }
    function SheetNumber(const Name: string): Integer; virtual; abstract;
    function SheetTitle(Sheet: Integer): string; virtual; abstract;
    function CellValue(Sheet, Row, Column: Integer): TSheetValue; virtual; abstract;
    function CellFormula(Sheet, Row, Column: Integer): string; virtual; abstract;
    { Everything outside of it is empty }
    function UsedArea(Sheet: Integer): TCellArea; virtual; abstract;
    function RowIsHidden(Sheet, Row: Integer): Boolean; virtual; abstract;
    { The formula behind a name, or nil. The source keeps the tree. }
    function NameFormula(const Name: string; Sheet: Integer): TFormulaNode; virtual; abstract;
    { Table1[Sales] as an area }
    function TableArea(const Text: string; Sheet, Row, Column: Integer; out AreaSheet: Integer;
      out Area: TCellArea): Boolean; virtual; abstract;
    function CurrentTime: TDateTime; virtual;
  end;

  TResultKind = (rkValue, rkArray, rkArea, rkMissing);

  TFormulaResult = record
    Kind: TResultKind;
    Value: TSheetValue;
    { For rkArray, row by row }
    Rows, Columns: Integer;
    Items: TSheetValues;
    { For rkArea }
    Sheet: Integer;
    Area: TCellArea;
  end;

type
  TArgs = array of TSheetValue;
  TEvaluator = class;
  { Takes values one by one. Given an array, it is asked for every item. }
  TScalarFunction = function(E: TEvaluator; const A: TArgs): TSheetValue;
  { Takes what is written }
  TGeneralFunction = function(E: TEvaluator; N: TFormulaNode): TFormulaResult;

  TBinding = record
    Name: string;
    Value: TFormulaResult;
  end;

  { Goes through all values of the arguments of a function }
  TValueVisitor = procedure(const Value: TSheetValue; Direct: Boolean) of object;

  TEvaluator = class
  public
    Source: TFormulaSource;
    Sheet, Row, Column: Integer;
    { Above 0, areas are arrays. Otherwise one cell of them is meant. }
    ArrayDepth: Integer;
    Depth: Integer;
    { What AddFunction was given with the function that is running. Working out an argument
      can change it, so handlers read it first. }
    Variant: Integer;
    Bindings: array of TBinding;
    function Eval(N: TFormulaNode): TFormulaResult;
    { One value }
    function One(N: TFormulaNode): TSheetValue;
    { An array or area with all its values }
    function Whole(N: TFormulaNode): TFormulaResult;
    function ToArray(const Value: TFormulaResult): TFormulaResult;
    function Broadcast(Tag: Integer; const Args: array of TFormulaResult): TFormulaResult;
    function Combine(const Sign: string; const A, B: TFormulaResult): TFormulaResult;
    function EvalOperator(N: TFormulaNode): TFormulaResult;
    function EvalCall(N: TFormulaNode): TFormulaResult;
    function EvalName(N: TFormulaNode): TFormulaResult;
    function Reduce(const Value: TFormulaResult): TFormulaResult;
    procedure Visit(const Value: TFormulaResult; Visitor: TValueVisitor);
  end;

{ What Office.Sheet.Functions brings. Handlers are found by name. }
procedure AddFunction(const Name: string; MinArgs, MaxArgs: Integer;
  Handler: TScalarFunction; Variant: Integer = 0); overload;
procedure AddFunction(const Name: string; MinArgs, MaxArgs: Integer;
  Handler: TGeneralFunction; Variant: Integer = 0); overload;

function Plain(const Value: TSheetValue): TFormulaResult;
function PlainNumber(Value: Double): TFormulaResult;
function PlainError(const Name: string): TFormulaResult;
function NewArray(Rows, Columns: Integer): TFormulaResult;
{ An item of an array. One row or column stands for all. }
function ItemOf(const Value: TFormulaResult; Row, Column: Integer): TSheetValue;

{ These return False and leave an error when a value cannot be read that way }
function ToNumber(E: TEvaluator; const Value: TSheetValue; out Number: Double;
  out Error: TSheetValue): Boolean;
function ToLogical(const Value: TSheetValue; out Answer: Boolean;
  out Error: TSheetValue): Boolean;
function ToText(const Value: TSheetValue): string;
{ In small letters, for comparisons }
function FoldText(const Text: string): string;
{ -1, 0 or 1. Numbers come before texts, and texts before TRUE and FALSE. }
function CompareValues(const A, B: TSheetValue): Integer;

{ The value of a formula in this cell. As an array formula it works with whole areas, and
  arrays come back whole. }
function EvaluateFormula(Source: TFormulaSource; Node: TFormulaNode; Sheet, Row,
  Column: Integer; AsArray: Boolean = False): TFormulaResult;
{ The first value }
function SingleValue(Source: TFormulaSource; const Value: TFormulaResult; Row,
  Column: Integer): TSheetValue;
{ Whether the result can change although no cell that the formula names has changed }
function IsVolatile(Node: TFormulaNode): Boolean;
function IsKnownFunction(const Name: string): Boolean;
{ The names of all functions, in the order of the alphabet }
function FunctionNames: TStringArray;

{ Reads a text that a person has typed: a number, a percentage, a date or a time. Pattern is
  the format that shows it that way, or empty. }
function ParseNumberText(const Text: string; Date1904: Boolean; out Value: Double;
  out Pattern: string): Boolean;

implementation

uses
  Math, StrUtils, DateUtils, Office.Sheet.NumberFormat;

function TFormulaSource.CurrentTime: TDateTime;
begin
  Result := Now;
end;

{ Results }

function Plain(const Value: TSheetValue): TFormulaResult;
begin
  Result := Default(TFormulaResult);
  Result.Kind := rkValue;
  Result.Value := Value;
end;

function PlainNumber(Value: Double): TFormulaResult;
begin
  Result := Plain(NumberValue(Value));
end;

function PlainError(const Name: string): TFormulaResult;
begin
  Result := Plain(ErrorValue(Name));
end;

function NewArray(Rows, Columns: Integer): TFormulaResult;
begin
  if Int64(Rows) * Columns > 20000000 then
    raise EUnknownFormula.Create('array');
  Result := Default(TFormulaResult);
  Result.Kind := rkArray;
  Result.Rows := Rows;
  Result.Columns := Columns;
  SetLength(Result.Items, Rows * Columns);
end;

{ Conversions. They return False and leave an error in Error when that is not possible. }

function MonthOfName(const Text: string): Integer;
const
  Names = 'janfebmaraprmayjunjulaugsepoctnovdec';
var
  At: Integer;
begin
  Result := 0;
  if Length(Text) < 3 then
    Exit;
  At := Pos(LowerCase(Copy(Text, 1, 3)), Names);
  if (At > 0) and ((At - 1) mod 3 = 0) then
    Result := (At - 1) div 3 + 1;
end;

function ParseTimeText(const Text: string; out Value: Double; out Pattern: string): Boolean;
var
  Work, Part: string;
  Parts: array[0..2] of Double;
  Count, At, Code: Integer;
  Half: Integer;
begin
  Result := False;
  Work := Trim(Text);
  Half := 0;
  if EndsText('AM', Work) or StartsStr('오전', Work) then
    Half := 1
  else if EndsText('PM', Work) or StartsStr('오후', Work) then
    Half := 2;
  if Half > 0 then
    if StartsStr('오', Work) then
      Work := Trim(Copy(Work, 7, MaxInt))
    else
      Work := Trim(Copy(Work, 1, Length(Work) - 2));
  Count := 0;
  while Work <> '' do
  begin
    At := Pos(':', Work);
    if At = 0 then
      At := Length(Work) + 1;
    Part := Trim(Copy(Work, 1, At - 1));
    if (Count > 2) or (Part = '') or not (Part[1] in ['0'..'9']) or (Pos('e',
      LowerCase(Part)) > 0) then
      Exit;
    Val(Part, Parts[Count], Code);
    if (Code <> 0) or ((Count < 2) and (Frac(Parts[Count]) <> 0)) then
      Exit;
    Inc(Count);
    if (At = Length(Work)) then
      Exit;
    Work := Copy(Work, At + 1, MaxInt);
  end;
  if (Count = 0) or ((Count = 1) and (Half = 0)) then
    Exit;
  while Count < 3 do
  begin
    Parts[Count] := 0;
    Inc(Count);
    if Count = 3 then
      Pattern := 'h:mm';
  end;
  if (Parts[1] >= 60) or (Parts[2] >= 60) then
    Exit;
  if Pattern = '' then
    Pattern := 'h:mm:ss';
  if Half > 0 then
  begin
    if (Parts[0] > 12) then
      Exit;
    if Parts[0] = 12 then
      Parts[0] := 0;
    if Half = 2 then
      Parts[0] := Parts[0] + 12;
    Pattern := Pattern + ' AM/PM';
  end
  else if Parts[0] >= 24 then
    Pattern := '[h]:mm:ss';
  Value := (Parts[0] * 3600 + Parts[1] * 60 + Parts[2]) / 86400;
  Result := True;
end;

function DaysInMonth(Year, Month: Integer): Integer;
begin
  Result := Round(SerialOfDate(Year, Month + 1, 1) - SerialOfDate(Year, Month, 1));
end;

function ParseDateText(const Text: string; Date1904: Boolean; out Value: Double;
  out Pattern: string): Boolean;
var
  Work: string;
  Parts: array[0..2] of string;
  Numbers: array[0..2] of Integer;
  Count, I, Year, Month, Day, Named: Integer;
  Korean: Boolean;
begin
  Result := False;
  Work := Trim(Text);
  Korean := (Pos('월', Work) > 0) or (Pos('년', Work) > 0);
  Work := StringReplace(Work, '년', '-', []);
  Work := StringReplace(Work, '월', '-', []);
  Work := StringReplace(Work, '일', '', []);
  Work := StringReplace(Work, '. ', '-', [rfReplaceAll]);
  Work := StringReplace(Work, '- ', '-', [rfReplaceAll]);
  while (Work <> '') and (Work[Length(Work)] in ['-', '.', ' ']) do
    SetLength(Work, Length(Work) - 1);
  Count := 0;
  Parts[0] := '';
  for I := 1 to Length(Work) do
    if Work[I] in ['-', '/', '.', ' ', ','] then
    begin
      if Parts[Count] = '' then
        Continue;
      Inc(Count);
      if Count > 2 then
        Exit;
      Parts[Count] := '';
    end
    else
      Parts[Count] := Parts[Count] + Work[I];
  Inc(Count);
  if Count < 2 then
    Exit;
  { 1.5 is a number }
  if (Count = 2) and (Pos('.', Work) > 0) then
    Exit;
  Named := -1;
  for I := 0 to Count - 1 do
  begin
    Numbers[I] := StrToIntDef(Parts[I], -1);
    if (Numbers[I] < 0) or not (Parts[I][1] in ['0'..'9']) then
    begin
      Numbers[I] := MonthOfName(Parts[I]);
      if (Numbers[I] = 0) or (Named >= 0) then
        Exit;
      Named := I;
    end;
  end;
  Year := YearOf(Date);
  Pattern := ShortDateFormat;
  if Named >= 0 then
  begin
    Month := Numbers[Named];
    if Count = 3 then
    begin
      if Named = 0 then
        Day := Numbers[1]
      else if Named = 1 then
        Day := Numbers[0]
      else
        Exit;
      Year := Numbers[2];
      Pattern := 'd-mmm-yy';
    end
    else
    begin
      Day := Numbers[1 - Named];
      Pattern := 'd-mmm';
      if Day > 31 then
      begin
        Year := Day;
        Day := 1;
        Pattern := 'mmm-yy';
      end;
    end;
  end
  else if Count = 3 then
  begin
    { The year comes first in Korea, but 12/24/2026 can only be read one way }
    if (Length(Parts[2]) = 4) and (Length(Parts[0]) <= 2) then
    begin
      Year := Numbers[2];
      Month := Numbers[0];
      Day := Numbers[1];
    end
    else
    begin
      Year := Numbers[0];
      Month := Numbers[1];
      Day := Numbers[2];
    end;
  end
  else if Length(Parts[0]) = 4 then
  begin
    Year := Numbers[0];
    Month := Numbers[1];
    Day := 1;
    Pattern := 'yyyy-mm';
    if Korean then
      Pattern := 'yyyy"년" m"월"';
  end
  else
  begin
    Month := Numbers[0];
    Day := Numbers[1];
    Pattern := 'mm"월" dd"일"';
  end;
  if Year < 30 then
    Inc(Year, 2000)
  else if Year < 100 then
    Inc(Year, 1900);
  if (Month < 1) or (Month > 12) or (Day < 1) or (Year < 1900) or (Year > 9999) or
    (Day > DaysInMonth(Year, Month)) then
    Exit;
  if Korean and (Count = 3) then
    Pattern := 'yyyy"년" m"월" d"일"';
  Value := SerialOfDate(Year, Month, Day, Date1904);
  Result := Value >= 0;
end;

function ParseNumberText(const Text: string; Date1904: Boolean; out Value: Double;
  out Pattern: string): Boolean;
var
  Work, Whole, Sign, Day, Time, Second: string;
  Later: Double;
  I, Code, At, Places: Integer;
  Minus, Percent, Commas, Digit: Boolean;
begin
  Value := 0;
  Pattern := '';
  Work := Trim(Text);
  Result := False;
  if Work = '' then
    Exit;
  Minus := False;
  Percent := False;
  Commas := False;
  Sign := '';
  if (Work[1] = '(') and (Work[Length(Work)] = ')') then
  begin
    Minus := True;
    Work := Trim(Copy(Work, 2, Length(Work) - 2));
  end
  else if (Work[1] in ['+', '-']) then
  begin
    Minus := Work[1] = '-';
    Work := Trim(Copy(Work, 2, MaxInt));
  end;
  for I := 0 to 3 do
  begin
    case I of
      0: Whole := '₩';
      1: Whole := '$';
      2: Whole := '￦';
      3: Whole := '€';
    end;
    if StartsStr(Whole, Work) then
    begin
      Sign := Whole;
      if Sign = '￦' then
        Sign := '₩';
      Work := Trim(Copy(Work, Length(Whole) + 1, MaxInt));
      if not Minus and (Work <> '') and (Work[1] = '-') then
      begin
        Minus := True;
        Work := Copy(Work, 2, MaxInt);
      end;
    end;
  end;
  if (Work <> '') and (Work[Length(Work)] = '%') then
  begin
    Percent := True;
    Work := Trim(Copy(Work, 1, Length(Work) - 1));
  end;
  Digit := False;
  Code := 0;
  Whole := '';
  At := Pos('.', Work);
  for I := 1 to Length(Work) do
    case Work[I] of
      '0'..'9':
        begin
          Digit := True;
          Whole := Whole + Work[I];
        end;
      '.', '+', '-', 'e', 'E':
        Whole := Whole + Work[I];
      ',':
        begin
          { Groups of three }
          Commas := True;
          if (I = 1) or ((At > 0) and (I > At)) or (I + 3 > Length(Work)) or
            ((I + 4 <= Length(Work)) and (Work[I + 4] in ['0'..'9'])) then
            Code := 1;
        end;
    else
      Code := 1;
    end;
  if Digit and (Code = 0) and (Whole[1] in ['0'..'9', '.']) then
  begin
    Val(Whole, Value, Code);
    if (Code = 0) and not IsInfinite(Value) then
    begin
      Places := 0;
      if (At > 0) and (Pos('e', LowerCase(Work)) = 0) then
        Places := Length(Work) - At;
      if Percent then
      begin
        Value := Value / 100;
        Pattern := '0%';
        if Places > 0 then
          Pattern := '0.00%';
      end
      else if (Sign <> '') or Commas then
      begin
        Pattern := '#,##0';
        if Places > 0 then
          Pattern := '#,##0.00';
        if Sign <> '' then
          Pattern := '"' + Sign + '"' + Pattern;
      end
      else if Pos('e', LowerCase(Work)) > 0 then
        Pattern := '0.00E+00';
      if Minus then
        Value := -Value;
      Exit(True);
    end;
  end;
  Value := 0;
  if Minus or Percent or (Sign <> '') then
    Exit;
  Work := Trim(Text);
  Time := '';
  if ParseTimeText(Work, Value, Time) then
  begin
    Pattern := Time;
    Exit(True);
  end;
  if ParseDateText(Work, Date1904, Value, Day) then
  begin
    Pattern := Day;
    Exit(True);
  end;
  { A date with a time behind it }
  for I := Length(Work) downto 2 do
    if Work[I] = ' ' then
    begin
      Second := Trim(Copy(Work, I + 1, MaxInt));
      Time := '';
      if ParseDateText(Copy(Work, 1, I - 1), Date1904, Value, Day) and
        ParseTimeText(Second, Later, Time) then
      begin
        Value := Value + Later;
        Pattern := ShortDateFormat + ' h:mm';
        Exit(True);
      end;
    end;
  Value := 0;
  Pattern := '';
end;

function ToNumber(E: TEvaluator; const Value: TSheetValue; out Number: Double;
  out Error: TSheetValue): Boolean;
var
  Pattern: string;
begin
  Result := True;
  Number := Value.Num;
  case Value.Kind of
    vkError:
      begin
        Error := Value;
        Result := False;
      end;
    vkText:
      if not ParseNumberText(Value.Text, E.Source.Date1904, Number, Pattern) then
      begin
        Error := ErrorValue(ErrValue);
        Result := False;
      end;
  end;
end;

function ToText(const Value: TSheetValue): string;
begin
  case Value.Kind of
    vkNumber: Result := LongText(Value.Num);
    vkLogical: Result := IfThen(Value.Num <> 0, 'TRUE', 'FALSE');
    vkEmpty: Result := '';
  else
    Result := Value.Text;
  end;
end;

function ToLogical(const Value: TSheetValue; out Answer: Boolean; out Error: TSheetValue):
  Boolean;
begin
  Result := True;
  Answer := Value.Num <> 0;
  case Value.Kind of
    vkError:
      begin
        Error := Value;
        Result := False;
      end;
    vkText:
      if SameText(Value.Text, 'TRUE') then
        Answer := True
      else if SameText(Value.Text, 'FALSE') then
        Answer := False
      else
      begin
        Error := ErrorValue(ErrValue);
        Result := False;
      end;
  end;
end;

function FoldText(const Text: string): string;
var
  I: Integer;
begin
  for I := 1 to Length(Text) do
    if Text[I] >= #128 then
      Exit(UTF8Encode(SheetLowerCase(UTF8Decode(Text))));
  Result := LowerCase(Text);
end;

{ -1, 0 or 1. Numbers come before texts, and texts before TRUE and FALSE. }
function CompareValues(const A, B: TSheetValue): Integer;

  function Rank(const V: TSheetValue): Integer;
  begin
    case V.Kind of
      vkText: Result := 1;
      vkLogical: Result := 2;
      vkError: Result := 3;
    else
      Result := 0;
    end;
  end;

var
  X, Y: TSheetValue;
begin
  X := A;
  Y := B;
  { An empty cell is 0, an empty text or FALSE, as the other side is }
  if (X.Kind = vkEmpty) and (Y.Kind in [vkText, vkLogical]) then
    X.Kind := Y.Kind;
  if (Y.Kind = vkEmpty) and (X.Kind in [vkText, vkLogical]) then
    Y.Kind := X.Kind;
  if Rank(X) <> Rank(Y) then
    Exit(Sign(Rank(X) - Rank(Y)));
  if X.Kind = vkText then
    Result := Sign(CompareStr(FoldText(X.Text), FoldText(Y.Text)))
  else if X.Kind = vkError then
    Result := Sign(CompareStr(X.Text, Y.Text))
  else if X.Num = Y.Num then
    Result := 0
  else if Abs(X.Num - Y.Num) <= Abs(X.Num) * 5E-16 then
    Result := 0
  else
    Result := Sign(X.Num - Y.Num);
end;

{ TEvaluator }

function Operate(E: TEvaluator; const Sign: string; const A, B: TSheetValue): TSheetValue;
var
  X, Y, Sum: Double;
  Order: Integer;
begin
  if A.Kind = vkError then
    Exit(A);
  if B.Kind = vkError then
    Exit(B);
  if Sign = '&' then
    Exit(TextValue(ToText(A) + ToText(B)));
  if Sign[1] in ['=', '<', '>'] then
  begin
    Order := CompareValues(A, B);
    if Sign = '=' then
      Exit(LogicalValue(Order = 0));
    if Sign = '<>' then
      Exit(LogicalValue(Order <> 0));
    if Sign = '<' then
      Exit(LogicalValue(Order < 0));
    if Sign = '>' then
      Exit(LogicalValue(Order > 0));
    if Sign = '<=' then
      Exit(LogicalValue(Order <= 0));
    Exit(LogicalValue(Order >= 0));
  end;
  if not ToNumber(E, A, X, Result) or not ToNumber(E, B, Y, Result) then
    Exit;
  case Sign[1] of
    '+', '-':
      begin
        if Sign = '-' then
          Y := -Y;
        Sum := X + Y;
        { Excel takes what is left of two nearly equal numbers for nothing }
        if (Sum <> 0) and (Abs(Sum) < Abs(X) * 2E-15) then
          Sum := 0;
        Result := NumberValue(Sum);
      end;
    '*': Result := NumberValue(X * Y);
    '/':
      if Y = 0 then
        Result := ErrorValue(ErrDiv)
      else
        Result := NumberValue(X / Y);
  else
    if (X = 0) and (Y = 0) then
      Result := ErrorValue(ErrNum)
    else if (X = 0) and (Y < 0) then
      Result := ErrorValue(ErrDiv)
    else if (X < 0) and (Frac(Y) <> 0) then
      Result := ErrorValue(ErrNum)
    else
      Result := NumberValue(Power(X, Y));
  end;
end;

function TEvaluator.ToArray(const Value: TFormulaResult): TFormulaResult;
var
  Used, Area: TCellArea;
  I, J, Height, Width: Integer;
begin
  case Value.Kind of
    rkArray:
      Result := Value;
    rkArea:
      begin
        Area := Value.Area;
        Height := Area.LastRow - Area.Row + 1;
        Width := Area.LastColumn - Area.Column + 1;
        { Whole columns end with the last cell that has something }
        Used := Source.UsedArea(Value.Sheet);
        if Height > 100000 then
          Height := Max(1, Min(Height, Used.LastRow - Area.Row + 1));
        if Width > 5000 then
          Width := Max(1, Min(Width, Used.LastColumn - Area.Column + 1));
        Result := NewArray(Height, Width);
        for I := 0 to Height - 1 do
          for J := 0 to Width - 1 do
            Result.Items[I * Width + J] := Source.CellValue(Value.Sheet, Area.Row + I,
              Area.Column + J);
      end;
  else
    Result := NewArray(1, 1);
    Result.Items[0] := Value.Value;
  end;
end;

{ One value of an area, or the area as an array, as the place of the formula asks for }
function TEvaluator.Reduce(const Value: TFormulaResult): TFormulaResult;
begin
  Result := Value;
  if Value.Kind = rkArea then
    if (ArrayDepth > 0) and not Value.Area.IsCell then
      Result := ToArray(Value)
    else
      Result := Plain(SingleValue(Source, Value, Row, Column));
end;

function ItemOf(const Value: TFormulaResult; Row, Column: Integer): TSheetValue;
begin
  if Value.Kind <> rkArray then
    Exit(Value.Value);
  if Value.Rows = 1 then
    Row := 0;
  if Value.Columns = 1 then
    Column := 0;
  if (Row >= Value.Rows) or (Column >= Value.Columns) then
    Exit(ErrorValue(ErrNA));
  Result := Value.Items[Row * Value.Columns + Column];
end;

function TEvaluator.Combine(const Sign: string; const A, B: TFormulaResult): TFormulaResult;
var
  X, Y: TFormulaResult;
  I, J: Integer;
begin
  X := Reduce(A);
  Y := Reduce(B);
  if (X.Kind <> rkArray) and (Y.Kind <> rkArray) then
    Exit(Plain(Operate(Self, Sign, X.Value, Y.Value)));
  Result := NewArray(Max(Max(X.Rows, Y.Rows), 1), Max(Max(X.Columns, Y.Columns), 1));
  for I := 0 to Result.Rows - 1 do
    for J := 0 to Result.Columns - 1 do
      Result.Items[I * Result.Columns + J] := Operate(Self, Sign, ItemOf(X, I, J),
        ItemOf(Y, I, J));
end;

function TEvaluator.EvalOperator(N: TFormulaNode): TFormulaResult;
var
  A, B: TFormulaResult;
begin
  A := Eval(N[0]);
  B := Eval(N[1]);
  if N.Text = ':' then
  begin
    if (A.Kind <> rkArea) or (B.Kind <> rkArea) or (A.Sheet <> B.Sheet) then
      raise EUnknownFormula.Create(':');
    Result := A;
    Result.Area := CellArea(Min(A.Area.Row, B.Area.Row), Min(A.Area.Column, B.Area.Column),
      Max(A.Area.LastRow, B.Area.LastRow), Max(A.Area.LastColumn, B.Area.LastColumn));
    Exit;
  end;
  Result := Combine(N.Text, A, B);
end;

function TEvaluator.EvalName(N: TFormulaNode): TFormulaResult;
var
  I, At: Integer;
  Tree: TFormulaNode;
begin
  if N.Sheet = '' then
    for I := High(Bindings) downto 0 do
      if SameText(Bindings[I].Name, N.Text) then
        Exit(Bindings[I].Value);
  At := Sheet;
  if N.Sheet <> '' then
  begin
    At := Source.SheetNumber(N.Sheet);
    if At < 0 then
      raise EUnknownFormula.Create(N.Sheet);
  end;
  Tree := Source.NameFormula(N.Text, At);
  if Tree = nil then
    Exit(PlainError(ErrName));
  Result := Eval(Tree);
end;

function TEvaluator.Eval(N: TFormulaNode): TFormulaResult;
var
  I: Integer;
begin
  Inc(Depth);
  if Depth > 400 then
    raise EUnknownFormula.Create('depth');
  case N.Kind of
    nkValue:
      Result := Plain(N.Value);
    nkMissing:
      begin
        Result := Plain(EmptyValue);
        Result.Kind := rkMissing;
      end;
    nkArea:
      begin
        Result := Default(TFormulaResult);
        Result.Kind := rkArea;
        Result.Area := N.Area;
        Result.Sheet := Sheet;
        if N.Sheet <> '' then
        begin
          Result.Sheet := Source.SheetNumber(N.Sheet);
          { [1]Sheet1 is in another file }
          if Result.Sheet < 0 then
            if Pos('[', N.Sheet) > 0 then
              raise EUnknownFormula.Create(N.Sheet)
            else
              Result := PlainError(ErrRef);
        end;
      end;
    nkName:
      Result := EvalName(N);
    nkTable:
      begin
        Result := Default(TFormulaResult);
        Result.Kind := rkArea;
        if not Source.TableArea(N.Text, Sheet, Row, Column, Result.Sheet, Result.Area) then
          raise EUnknownFormula.Create(N.Text);
      end;
    nkCall:
      Result := EvalCall(N);
    nkOperator:
      Result := EvalOperator(N);
    nkSign:
      if N.Text = '-' then
        Result := Combine('-', Plain(NumberValue(0)), Eval(N[0]))
      else if N.Text = '@' then
      begin
        Inc(ArrayDepth, -1000);
        Result := Reduce(Eval(N[0]));
        Inc(ArrayDepth, 1000);
      end
      else
        Result := Eval(N[0]);
    nkPercent:
      Result := Combine('/', Eval(N[0]), Plain(NumberValue(100)));
  else
    Result := NewArray(N.Count div N.Columns, N.Columns);
    for I := 0 to N.Count - 1 do
      Result.Items[I] := N[I].Value;
  end;
  Dec(Depth);
end;

function TEvaluator.One(N: TFormulaNode): TSheetValue;
var
  Value: TFormulaResult;
begin
  Value := Eval(N);
  Result := SingleValue(Source, Value, Row, Column);
end;

function TEvaluator.Whole(N: TFormulaNode): TFormulaResult;
begin
  Inc(ArrayDepth);
  Result := Eval(N);
  Dec(ArrayDepth);
end;

procedure TEvaluator.Visit(const Value: TFormulaResult; Visitor: TValueVisitor);
var
  Used: TCellArea;
  I, J: Integer;
begin
  case Value.Kind of
    rkValue, rkMissing:
      Visitor(Value.Value, True);
    rkArray:
      for I := 0 to High(Value.Items) do
        Visitor(Value.Items[I], False);
    rkArea:
      begin
        Used := Source.UsedArea(Value.Sheet);
        for I := Max(Value.Area.Row, Used.Row) to Min(Value.Area.LastRow, Used.LastRow) do
          for J := Max(Value.Area.Column, Used.Column) to Min(Value.Area.LastColumn,
            Used.LastColumn) do
            Visitor(Source.CellValue(Value.Sheet, I, J), False);
      end;
  end;
end;

type
  TFunctionEntry = record
    Name: string;
    MinArgs, MaxArgs: Integer;
    Scalar: TScalarFunction;
    General: TGeneralFunction;
    Variant: Integer;
  end;

var
  { Sorted by name }
  Entries: array of TFunctionEntry;

function FindEntry(const Name: string): Integer;
var
  Low, High, Middle, Order: Integer;
begin
  Low := 0;
  High := Length(Entries) - 1;
  while Low <= High do
  begin
    Middle := (Low + High) div 2;
    Order := CompareStr(Entries[Middle].Name, Name);
    if Order = 0 then
      Exit(Middle);
    if Order < 0 then
      Low := Middle + 1
    else
      High := Middle - 1;
  end;
  Result := -1;
end;

function TEvaluator.Broadcast(Tag: Integer; const Args: array of TFormulaResult):
  TFormulaResult;
var
  Values: TArgs;
  I, J, K, Height, Width: Integer;
begin
  Height := 1;
  Width := 1;
  SetLength(Values, Length(Args));
  K := 0;
  for I := 0 to High(Args) do
  begin
    Values[I] := Args[I].Value;
    if Args[I].Kind = rkArray then
    begin
      Inc(K);
      Height := Max(Height, Args[I].Rows);
      Width := Max(Width, Args[I].Columns);
    end;
  end;
  Variant := Entries[Tag].Variant;
  if K = 0 then
    Exit(Plain(Entries[Tag].Scalar(Self, Values)));
  Result := NewArray(Height, Width);
  for I := 0 to Height - 1 do
    for J := 0 to Width - 1 do
    begin
      for K := 0 to High(Args) do
        Values[K] := ItemOf(Args[K], I, J);
      Result.Items[I * Width + J] := Entries[Tag].Scalar(Self, Values);
    end;
end;

function TEvaluator.EvalCall(N: TFormulaNode): TFormulaResult;
var
  Args: array of TFormulaResult;
  I: Integer;
begin
  if N.Tag < 0 then
    N.Tag := FindEntry(N.Text);
  if N.Tag < 0 then
    raise EUnknownFormula.Create(N.Text);
  if (N.Count < Entries[N.Tag].MinArgs) or (N.Count > Entries[N.Tag].MaxArgs) then
    raise EUnknownFormula.Create(N.Text);
  if @Entries[N.Tag].General <> nil then
  begin
    Variant := Entries[N.Tag].Variant;
    Exit(Entries[N.Tag].General(Self, N));
  end;
  SetLength(Args, N.Count);
  for I := 0 to N.Count - 1 do
    Args[I] := Reduce(Eval(N[I]));
  Result := Broadcast(N.Tag, Args);
end;

function SingleValue(Source: TFormulaSource; const Value: TFormulaResult; Row,
  Column: Integer): TSheetValue;
begin
  case Value.Kind of
    rkArray:
      if Length(Value.Items) = 0 then
        Result := ErrorValue(ErrValue)
      else
        Result := Value.Items[0];
    rkArea:
      if Value.Area.IsCell then
        Result := Source.CellValue(Value.Sheet, Value.Area.Row, Value.Area.Column)
      else if (Value.Area.Column = Value.Area.LastColumn) and (Row >= Value.Area.Row) and
        (Row <= Value.Area.LastRow) then
        Result := Source.CellValue(Value.Sheet, Row, Value.Area.Column)
      else if (Value.Area.Row = Value.Area.LastRow) and (Column >= Value.Area.Column) and
        (Column <= Value.Area.LastColumn) then
        Result := Source.CellValue(Value.Sheet, Value.Area.Row, Column)
      else
        Result := ErrorValue(ErrValue);
  else
    Result := Value.Value;
  end;
end;

function EvaluateFormula(Source: TFormulaSource; Node: TFormulaNode; Sheet, Row,
  Column: Integer; AsArray: Boolean): TFormulaResult;
var
  E: TEvaluator;
begin
  E := TEvaluator.Create;
  try
    E.Source := Source;
    E.Sheet := Sheet;
    E.Row := Row;
    E.Column := Column;
    E.ArrayDepth := Ord(AsArray);
    Result := E.Eval(Node);
    if AsArray and (Result.Kind = rkArea) then
      Result := E.ToArray(Result);
  finally
    E.Free;
  end;
end;

function IsVolatile(Node: TFormulaNode): Boolean;
const
  Names: array[0..7] of string = ('NOW', 'TODAY', 'RAND', 'RANDBETWEEN', 'OFFSET', 'INDIRECT',
    'RANDARRAY', 'CELL');
var
  I: Integer;
begin
  if Node.Kind = nkCall then
    for I := 0 to High(Names) do
      if Node.Text = Names[I] then
        Exit(True);
  for I := 0 to Node.Count - 1 do
    if IsVolatile(Node[I]) then
      Exit(True);
  Result := False;
end;

function IsKnownFunction(const Name: string): Boolean;
begin
  Result := FindEntry(UpperCase(Name)) >= 0;
end;

function FunctionNames: TStringArray;
var
  I: Integer;
begin
  Result := nil;
  SetLength(Result, Length(Entries));
  for I := 0 to High(Entries) do
    Result[I] := Entries[I].Name;
end;

procedure Add(const Name: string; MinArgs, MaxArgs: Integer; Scalar: TScalarFunction;
  General: TGeneralFunction; Variant: Integer);
var
  At: Integer;
begin
  At := Length(Entries);
  SetLength(Entries, At + 1);
  while (At > 0) and (CompareStr(Entries[At - 1].Name, Name) > 0) do
  begin
    Entries[At] := Entries[At - 1];
    Dec(At);
  end;
  Entries[At].Name := Name;
  Entries[At].MinArgs := MinArgs;
  Entries[At].MaxArgs := MaxArgs;
  Entries[At].Scalar := Scalar;
  Entries[At].General := General;
  Entries[At].Variant := Variant;
end;

procedure AddFunction(const Name: string; MinArgs, MaxArgs: Integer;
  Handler: TScalarFunction; Variant: Integer);
begin
  Add(Name, MinArgs, MaxArgs, Handler, nil, Variant);
end;

procedure AddFunction(const Name: string; MinArgs, MaxArgs: Integer;
  Handler: TGeneralFunction; Variant: Integer);
begin
  Add(Name, MinArgs, MaxArgs, nil, Handler, Variant);
end;

end.
