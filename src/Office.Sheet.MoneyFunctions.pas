{ The functions of formulas about money and working days. Using this unit is enough for
  formulas to know them. }
unit Office.Sheet.MoneyFunctions;

{$mode delphi}{$H+}

interface

implementation

uses
  SysUtils, Math, Office.Sheet.Types, Office.Sheet.Formula, Office.Sheet.Evaluate,
  Office.Sheet.Functions, Office.Sheet.AreaFunctions;

{ Working days }

{ Seven letters from Monday on, 1 for a day off }
function ReadWeekend(E: TEvaluator; N: TFormulaNode; Index: Integer; out Week: string): Boolean;
var
  Value: TSheetValue;
  Mode, I: Integer;
begin
  Week := '0000011';
  Result := True;
  if (Index < 0) or (Index >= N.Count) or (N[Index].Kind = nkMissing) then
    Exit;
  Value := E.One(N[Index]);
  if Value.Kind = vkText then
  begin
    Week := Value.Text;
    Result := (Length(Week) = 7) and (Week <> '1111111');
    for I := 1 to Length(Week) do
      Result := Result and (Week[I] in ['0', '1']);
    Exit;
  end;
  Mode := Trunc(EnsureRange(Value.Num, 0, 100));
  Week := '0000000';
  { 1 is Saturday and Sunday, 11 is Sunday alone }
  if Mode in [1..7] then
  begin
    Week[(Mode + 4) mod 7 + 1] := '1';
    Week[(Mode + 5) mod 7 + 1] := '1';
  end
  else if Mode in [11..17] then
    Week[(Mode - 5) mod 7 + 1] := '1'
  else
    Result := False;
end;

function IsWorkday(E: TEvaluator; Day: Double; const Week: string; const Holidays: TDoubles):
  Boolean;
var
  Low, High, Middle: Integer;
begin
  if Week[(WeekdayOfSerial(Day, E.Source.Date1904) + 5) mod 7 + 1] = '1' then
    Exit(False);
  Low := 0;
  High := Length(Holidays) - 1;
  while Low <= High do
  begin
    Middle := (Low + High) div 2;
    if Int(Holidays[Middle]) = Day then
      Exit(False);
    if Holidays[Middle] < Day then
      Low := Middle + 1
    else
      High := Middle - 1;
  end;
  Result := True;
end;

{ Two numbers, days off and holidays. The .INTL functions have days off as an argument. }
function ReadDays(E: TEvaluator; N: TFormulaNode; out First, Second: Double; out Week: string;
  out Holidays: TDoubles; out Error: TFormulaResult): Boolean;
var
  WeekIndex, HolidayIndex: Integer;
begin
  WeekIndex := -1;
  HolidayIndex := 2;
  if E.Variant = 1 then
  begin
    WeekIndex := 2;
    HolidayIndex := 3;
  end;
  Holidays := nil;
  Result := NumberOf(E, N, 0, 0, First, Error) and NumberOf(E, N, 1, 0, Second, Error);
  if Result and (HolidayIndex < N.Count) then
    Result := CollectNumbers(E, N, HolidayIndex, HolidayIndex, Holidays, Error);
  if not Result then
    Exit;
  SortDoubles(Holidays);
  if (Max(Abs(First), Abs(Second)) > 3E6) or (First < 0) then
  begin
    Error := PlainError(ErrNum);
    Exit(False);
  end;
  Result := ReadWeekend(E, N, WeekIndex, Week);
  if not Result then
    Error := PlainError(ErrValue);
end;

function FNetworkDays(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  First, Last, Day: Double;
  Holidays: TDoubles;
  Week: string;
  Count: Integer;
begin
  if not ReadDays(E, N, First, Last, Week, Holidays, Result) then
    Exit;
  if Last < 0 then
    Exit(PlainError(ErrNum));
  Count := 0;
  Day := Int(Min(First, Last));
  while Day <= Int(Max(First, Last)) do
  begin
    if IsWorkday(E, Day, Week, Holidays) then
      Inc(Count);
    Day := Day + 1;
  end;
  if Last < First then
    Count := -Count;
  Result := PlainNumber(Count);
end;

function FWorkday(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Day, Count: Double;
  Holidays: TDoubles;
  Week: string;
  Left: Integer;
begin
  if not ReadDays(E, N, Day, Count, Week, Holidays, Result) then
    Exit;
  Day := Int(Day);
  Left := Trunc(Abs(Count));
  while Left > 0 do
  begin
    Day := Day + Sign(Count);
    if (Day < 0) or (Day > 2958465) then
      Exit(PlainError(ErrNum));
    if IsWorkday(E, Day, Week, Holidays) then
      Dec(Left);
  end;
  Result := PlainNumber(Day);
end;

{ Payments }

function Payment(Rate, Count, Present, Future, AtStart: Double): Double;
var
  Growth: Double;
begin
  if Rate = 0 then
    Exit(-(Present + Future) / Count);
  Growth := Power(1 + Rate, Count);
  Result := -Rate * (Present * Growth + Future) / ((1 + Rate * AtStart) * (Growth - 1));
end;

function FutureOf(Rate, Count, Pay, Present, AtStart: Double): Double;
var
  Growth: Double;
begin
  if Rate = 0 then
    Exit(-(Present + Pay * Count));
  Growth := Power(1 + Rate, Count);
  Result := -(Present * Growth + Pay * (1 + Rate * AtStart) * (Growth - 1) / Rate);
end;

{ Reads the arguments, with zeros for those that are left out }
function ReadMoney(E: TEvaluator; const A: TArgs; Count: Integer; out X: TDoubles;
  out Error: TSheetValue): Boolean;
var
  I, Given: Integer;
begin
  Result := Numbers(E, A, X, Error);
  Given := Length(X);
  SetLength(X, Max(Count, Given));
  for I := Given to High(X) do
    X[I] := 0;
end;

function FPmt(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
begin
  if not ReadMoney(E, A, 5, X, Result) then
    Exit;
  if (X[1] = 0) or (X[0] <= -1) then
    Exit(Fail(ErrNum));
  Result := NumberValue(Payment(X[0], X[1], X[2], X[3], Ord(X[4] <> 0)));
end;

function FFv(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
begin
  if not ReadMoney(E, A, 5, X, Result) then
    Exit;
  if X[0] <= -1 then
    Exit(Fail(ErrNum));
  Result := NumberValue(FutureOf(X[0], X[1], X[2], X[3], Ord(X[4] <> 0)));
end;

function FPv(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  Growth: Double;
begin
  if not ReadMoney(E, A, 5, X, Result) then
    Exit;
  if X[0] <= -1 then
    Exit(Fail(ErrNum));
  if X[0] = 0 then
    Exit(NumberValue(-(X[3] + X[2] * X[1])));
  Growth := Power(1 + X[0], X[1]);
  Result := NumberValue(-(X[3] + X[2] * (1 + X[0] * Ord(X[4] <> 0)) * (Growth - 1) / X[0]) /
    Growth);
end;

function FNper(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  Pay, Top, Bottom: Double;
begin
  if not ReadMoney(E, A, 5, X, Result) then
    Exit;
  if X[0] <= -1 then
    Exit(Fail(ErrNum));
  if X[0] = 0 then
  begin
    if X[1] = 0 then
      Exit(Fail(ErrNum));
    Exit(NumberValue(-(X[2] + X[3]) / X[1]));
  end;
  Pay := X[1] * (1 + X[0] * Ord(X[4] <> 0)) / X[0];
  Top := Pay - X[3];
  Bottom := Pay + X[2];
  if (Bottom = 0) or (Top / Bottom <= 0) then
    Exit(Fail(ErrNum));
  Result := NumberValue(Ln(Top / Bottom) / Ln(1 + X[0]));
end;

function FRate(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  Rate, Next, Slope: Double;
  I: Integer;

  function Balance(R: Double): Double;
  begin
    Result := FutureOf(R, X[0], X[1], X[2], Ord(X[4] <> 0)) - X[3];
  end;

begin
  if not ReadMoney(E, A, 6, X, Result) then
    Exit;
  Rate := 0.1;
  if (Length(A) > 5) and (A[5].Kind <> vkEmpty) then
    Rate := X[5];
  if (X[0] <= 0) or (Rate <= -1) then
    Exit(Fail(ErrNum));
  for I := 1 to 200 do
  begin
    Slope := (Balance(Rate + 1E-7) - Balance(Rate - 1E-7)) / 2E-7;
    if (Slope = 0) or IsNan(Slope) or IsInfinite(Slope) then
      Break;
    Next := Rate - Balance(Rate) / Slope;
    if Next <= -1 then
      Next := (Rate - 1) / 2;
    if Abs(Next - Rate) < 1E-13 then
      Exit(NumberValue(Next));
    Rate := Next;
  end;
  if Abs(Balance(Rate)) < 1E-6 then
    Exit(NumberValue(Rate));
  Result := Fail(ErrNum);
end;

{ What one payment has of interest or capital. X has rate, period, count, present value,
  future value and type. }
function PartOfPayment(const X: TDoubles; Capital: Boolean): TSheetValue;
var
  Pay, Interest, Start: Double;
begin
  Start := Ord(X[5] <> 0);
  if (X[1] < 1) or (X[1] >= X[2] + 1) or (X[0] <= -1) then
    Exit(Fail(ErrNum));
  Pay := Payment(X[0], X[2], X[3], X[4], Start);
  if Start = 0 then
    Interest := FutureOf(X[0], X[1] - 1, Pay, X[3], Start) * X[0]
  else if X[1] = 1 then
    Interest := 0
  else
    Interest := (FutureOf(X[0], X[1] - 2, Pay, X[3], Start) - Pay) * X[0];
  if Capital then
    Result := NumberValue(Pay - Interest)
  else
    Result := NumberValue(Interest);
end;

{ IPMT, and PPMT with Variant 1 }
function FIpmt(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
begin
  if ReadMoney(E, A, 6, X, Result) then
    Result := PartOfPayment(X, E.Variant = 1);
end;

{ CUMIPMT, and CUMPRINC with Variant 1 }
function FCumIpmt(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X, Y: TDoubles;
  I: Integer;
  Sum: Double;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if (X[0] <= 0) or (X[1] <= 0) or (X[2] <= 0) or (X[3] < 1) or (X[4] < X[3]) or
    (X[4] > X[1]) or (X[1] > 100000) then
    Exit(Fail(ErrNum));
  Y := TDoubles.Create(X[0], 0, X[1], X[2], 0, X[5]);
  Sum := 0;
  for I := Trunc(X[3]) to Trunc(X[4]) do
  begin
    Y[1] := I;
    Sum := Sum + PartOfPayment(Y, E.Variant = 1).Num;
  end;
  Result := NumberValue(Sum);
end;

{ Rows of payments }

function FNpv(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Rate, Sum: Double;
  X: TDoubles;
  I: Integer;
begin
  if not NumberOf(E, N, 0, 0, Rate, Result) or
    not CollectNumbers(E, N, 1, N.Count - 1, X, Result) then
    Exit;
  if Rate = -1 then
    Exit(PlainError(ErrDiv));
  Sum := 0;
  for I := 0 to High(X) do
    Sum := Sum + X[I] / Power(1 + Rate, I + 1);
  Result := PlainNumber(Sum);
end;

{ The rate at which a row of payments is worth nothing. Times are in periods. }
function ReturnRate(const Values, Times: TDoubles; Guess: Double): TSheetValue;
var
  I: Integer;
  Low, High, Middle, AtLow, Rate, Next, Slope: Double;
  Plus, Minus: Boolean;

  function Worth(R: Double): Double;
  var
    J: Integer;
  begin
    Result := 0;
    for J := 0 to Length(Values) - 1 do
      Result := Result + Values[J] / Power(1 + R, Times[J]);
  end;

begin
  Plus := False;
  Minus := False;
  for I := 0 to Length(Values) - 1 do
  begin
    Plus := Plus or (Values[I] > 0);
    Minus := Minus or (Values[I] < 0);
  end;
  if not Plus or not Minus or (Guess <= -1) then
    Exit(Fail(ErrNum));
  Rate := Guess;
  for I := 1 to 100 do
  begin
    Slope := (Worth(Rate + 1E-6) - Worth(Rate - 1E-6)) / 2E-6;
    if Slope = 0 then
      Break;
    Next := Rate - Worth(Rate) / Slope;
    if (Next <= -0.999) or (Next > 1E6) then
      Break;
    if Abs(Next - Rate) < 1E-13 then
      Exit(NumberValue(Next));
    Rate := Next;
  end;
  { When the steps jump away, halving finds it }
  Low := -0.99;
  High := 10;
  AtLow := Worth(Low);
  if Sign(AtLow) = Sign(Worth(High)) then
    Exit(Fail(ErrNum));
  for I := 1 to 200 do
  begin
    Middle := (Low + High) / 2;
    if Sign(Worth(Middle)) = Sign(AtLow) then
      Low := Middle
    else
      High := Middle;
  end;
  Result := NumberValue(Low);
end;

function FIrr(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  X, Times: TDoubles;
  Guess: Double;
  I: Integer;
begin
  if not NumberOf(E, N, 1, 0.1, Guess, Result) or not CollectNumbers(E, N, 0, 0, X, Result) then
    Exit;
  Times := nil;
  SetLength(Times, Length(X));
  for I := 0 to High(Times) do
    Times[I] := I;
  Result := Plain(ReturnRate(X, Times, Guess));
end;

{ Values and the years since the first date }
function ReadDatedPayments(E: TEvaluator; N: TFormulaNode; First: Integer; out Values,
  Times: TDoubles; out Error: TFormulaResult): Boolean;
var
  I: Integer;
  Start: Double;
begin
  Result := CollectPairs(E, N, First, First + 1, Values, Times, Error);
  if not Result then
    Exit;
  if Length(Values) = 0 then
  begin
    Error := PlainError(ErrNA);
    Exit(False);
  end;
  Start := Int(Times[0]);
  for I := 0 to High(Times) do
    Times[I] := (Int(Times[I]) - Start) / 365;
end;

function FXIrr(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Values, Times: TDoubles;
  Guess: Double;
begin
  if NumberOf(E, N, 2, 0.1, Guess, Result) and
    ReadDatedPayments(E, N, 0, Values, Times, Result) then
    Result := Plain(ReturnRate(Values, Times, Guess));
end;

function FXNpv(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Values, Times: TDoubles;
  Rate, Sum: Double;
  I: Integer;
begin
  if not NumberOf(E, N, 0, 0, Rate, Result) or
    not ReadDatedPayments(E, N, 1, Values, Times, Result) then
    Exit;
  if Rate <= -1 then
    Exit(PlainError(ErrNum));
  Sum := 0;
  for I := 0 to High(Values) do
    Sum := Sum + Values[I] / Power(1 + Rate, Times[I]);
  Result := PlainNumber(Sum);
end;

function FMirr(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  X: TDoubles;
  Pay, Gain, Plus, Minus: Double;
  I: Integer;
begin
  if not NumberOf(E, N, 1, 0, Pay, Result) or not NumberOf(E, N, 2, 0, Gain, Result) or
    not CollectNumbers(E, N, 0, 0, X, Result) then
    Exit;
  Plus := 0;
  Minus := 0;
  for I := 0 to High(X) do
    if X[I] > 0 then
      Plus := Plus + X[I] * Power(1 + Gain, High(X) - I)
    else
      Minus := Minus + X[I] / Power(1 + Pay, I);
  if (Plus = 0) or (Minus = 0) then
    Exit(PlainError(ErrDiv));
  Result := PlainNumber(Power(-Plus / Minus, 1 / High(X)) - 1);
end;

{ Losses of value }

function FSln(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if X[2] = 0 then
    Exit(Fail(ErrDiv));
  Result := NumberValue((X[0] - X[1]) / X[2]);
end;

function FSyd(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if (X[2] <= 0) or (X[3] < 1) or (X[3] > X[2]) then
    Exit(Fail(ErrNum));
  Result := NumberValue((X[0] - X[1]) * (X[2] - X[3] + 1) * 2 / (X[2] * (X[2] + 1)));
end;

function FDb(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  Months, Rate, Loss, Total: Double;
  I: Integer;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  Months := 12;
  if Length(X) > 4 then
    Months := Int(X[4]);
  if (X[0] < 0) or (X[1] < 0) or (X[2] <= 0) or (X[3] < 1) or (X[3] > X[2] + 1) or
    (Months < 1) or (Months > 12) or (X[2] > 100000) then
    Exit(Fail(ErrNum));
  if X[0] = 0 then
    Exit(NumberValue(0));
  Rate := Int((1 - Power(X[1] / X[0], 1 / X[2])) * 1000 + 0.5) / 1000;
  { The first year can have fewer months, and the last one has the others }
  Loss := X[0] * Rate * Months / 12;
  Total := Loss;
  for I := 2 to Trunc(X[3]) do
  begin
    Loss := (X[0] - Total) * Rate;
    if I = Trunc(X[2]) + 1 then
      Loss := Loss * (12 - Months) / 12;
    Total := Total + Loss;
  end;
  Result := NumberValue(Loss);
end;

function FDdb(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  Factor, Left, Loss: Double;
  I: Integer;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  Factor := 2;
  if Length(X) > 4 then
    Factor := X[4];
  if (X[0] < 0) or (X[1] < 0) or (X[2] <= 0) or (X[3] < 1) or (X[3] > X[2]) or
    (Factor <= 0) or (X[2] > 100000) then
    Exit(Fail(ErrNum));
  Left := X[0];
  Loss := 0;
  for I := 1 to Trunc(X[3]) do
  begin
    Loss := Max(0, Min(Left * Min(Factor / X[2], 1), Left - X[1]));
    Left := Left - Loss;
  end;
  Result := NumberValue(Loss);
end;

{ EFFECT, and NOMINAL with Variant 1 }
function FEffect(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  Count: Double;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  Count := Int(X[1]);
  if (X[0] <= 0) or (Count < 1) then
    Exit(Fail(ErrNum));
  if E.Variant = 1 then
    Result := NumberValue(Count * (Power(1 + X[0], 1 / Count) - 1))
  else
    Result := NumberValue(Power(1 + X[0] / Count, Count) - 1);
end;

initialization
  AddFunction('NETWORKDAYS', 2, 3, FNetworkDays, 0);
  AddFunction('NETWORKDAYS.INTL', 2, 4, FNetworkDays, 1);
  AddFunction('WORKDAY', 2, 3, FWorkday, 0);
  AddFunction('WORKDAY.INTL', 2, 4, FWorkday, 1);
  AddFunction('PMT', 3, 5, FPmt);
  AddFunction('FV', 3, 5, FFv);
  AddFunction('PV', 3, 5, FPv);
  AddFunction('NPER', 3, 5, FNper);
  AddFunction('RATE', 3, 6, FRate);
  AddFunction('IPMT', 4, 6, FIpmt, 0);
  AddFunction('PPMT', 4, 6, FIpmt, 1);
  AddFunction('CUMIPMT', 6, 6, FCumIpmt, 0);
  AddFunction('CUMPRINC', 6, 6, FCumIpmt, 1);
  AddFunction('NPV', 2, AnyCount, FNpv);
  AddFunction('IRR', 1, 2, FIrr);
  AddFunction('XIRR', 2, 3, FXIrr);
  AddFunction('XNPV', 3, 3, FXNpv);
  AddFunction('MIRR', 3, 3, FMirr);
  AddFunction('SLN', 3, 3, FSln);
  AddFunction('SYD', 4, 4, FSyd);
  AddFunction('DB', 4, 5, FDb);
  AddFunction('DDB', 4, 5, FDdb);
  AddFunction('EFFECT', 2, 2, FEffect, 0);
  AddFunction('NOMINAL', 2, 2, FEffect, 1);
end.
