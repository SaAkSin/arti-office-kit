{ The functions of formulas that go through many cells: sums, statistics, conditions,
  choices and joined texts. Using this unit is enough for formulas to know them. }
unit Office.Sheet.AreaFunctions;

{$mode delphi}{$H+}

interface

uses
  Office.Sheet.Types, Office.Sheet.Formula, Office.Sheet.Evaluate, Office.Sheet.Functions;

{ The height and width of a result. A single value is one cell. }
procedure MeasureResult(const Value: TFormulaResult; out Height, Width: Integer);
{ A value of an area or array, counted from its corner }
function ValueAt(E: TEvaluator; const Value: TFormulaResult; Row, Column: Integer):
  TSheetValue;
{ The numbers of these arguments. Fails with the first error among them. }
function CollectNumbers(E: TEvaluator; N: TFormulaNode; First, Last: Integer;
  out X: TDoubles; out Error: TFormulaResult; All: Boolean = False): Boolean;
{ Two rows of numbers. Pairs where one is no number are left out. }
function CollectPairs(E: TEvaluator; N: TFormulaNode; First, Second: Integer; out X,
  Y: TDoubles; out Error: TFormulaResult): Boolean;
procedure SortDoubles(var X: TDoubles);
function SumOf(const X: TDoubles): Double;

implementation

uses
  SysUtils, Math, Office.Sheet.Refs;

procedure MeasureResult(const Value: TFormulaResult; out Height, Width: Integer);
begin
  Height := 1;
  Width := 1;
  case Value.Kind of
    rkArea:
      begin
        Height := Value.Area.LastRow - Value.Area.Row + 1;
        Width := Value.Area.LastColumn - Value.Area.Column + 1;
      end;
    rkArray:
      begin
        Height := Value.Rows;
        Width := Value.Columns;
      end;
  end;
end;

function ValueAt(E: TEvaluator; const Value: TFormulaResult; Row, Column: Integer):
  TSheetValue;
begin
  case Value.Kind of
    rkArea:
      Result := E.Source.CellValue(Value.Sheet, Value.Area.Row + Row, Value.Area.Column +
        Column);
    rkArray:
      Result := ItemOf(Value, Row, Column);
  else
    Result := Value.Value;
  end;
end;

{ Choices. Only what is chosen is worked out. }

{ Arguments that are left out count as nothing }
function Filled(const Value: TFormulaResult): TFormulaResult;
begin
  Result := Value;
  if Value.Kind = rkMissing then
    Result := PlainNumber(0);
end;

function FIf(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Answer: Boolean;
  Question, Yes, No: TFormulaResult;
  Error, Item: TSheetValue;
  I, J: Integer;
begin
  Question := E.Reduce(E.Eval(N[0]));
  No := Plain(LogicalValue(False));
  if Question.Kind <> rkArray then
  begin
    if not ToLogical(Question.Value, Answer, Error) then
      Exit(Plain(Error));
    if Answer then
      Exit(Filled(E.Eval(N[1])));
    if N.Count > 2 then
      No := Filled(E.Eval(N[2]));
    Exit(No);
  end;
  Yes := E.Reduce(Filled(E.Eval(N[1])));
  if N.Count > 2 then
    No := E.Reduce(Filled(E.Eval(N[2])));
  Result := NewArray(Max(Question.Rows, Max(Yes.Rows, No.Rows)), Max(Question.Columns,
    Max(Yes.Columns, No.Columns)));
  for I := 0 to Result.Rows - 1 do
    for J := 0 to Result.Columns - 1 do
    begin
      if not ToLogical(ItemOf(Question, I, J), Answer, Error) then
        Item := Error
      else if Answer then
        Item := ItemOf(Yes, I, J)
      else
        Item := ItemOf(No, I, J);
      Result.Items[I * Result.Columns + J] := Item;
    end;
end;

{ IFERROR, and IFNA with Variant 1 }
function FIfError(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  OnlyNA: Boolean;
  Other: TFormulaResult;
  I, J: Integer;

  function Bad(const Value: TSheetValue): Boolean;
  begin
    Result := (Value.Kind = vkError) and (not OnlyNA or (Value.Text = ErrNA));
  end;

begin
  OnlyNA := E.Variant = 1;
  Result := E.Reduce(E.Eval(N[0]));
  if Result.Kind <> rkArray then
  begin
    if Bad(Result.Value) then
      Result := Filled(E.Eval(N[1]));
    Exit;
  end;
  Other := E.Reduce(Filled(E.Eval(N[1])));
  { The items can belong to another array }
  SetLength(Result.Items, Length(Result.Items));
  for I := 0 to Result.Rows - 1 do
    for J := 0 to Result.Columns - 1 do
      if Bad(Result.Items[I * Result.Columns + J]) then
        Result.Items[I * Result.Columns + J] := ItemOf(Other, I, J);
end;

function FIfs(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  I: Integer;
  Answer: Boolean;
  Error: TSheetValue;
begin
  I := 0;
  while I + 1 < N.Count do
  begin
    if not ToLogical(E.One(N[I]), Answer, Error) then
      Exit(Plain(Error));
    if Answer then
      Exit(Filled(E.Eval(N[I + 1])));
    Inc(I, 2);
  end;
  Result := PlainError(ErrNA);
end;

function FSwitch(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  I: Integer;
  Value, Other: TSheetValue;
begin
  Value := E.One(N[0]);
  if Value.Kind = vkError then
    Exit(Plain(Value));
  I := 1;
  while I + 1 < N.Count do
  begin
    Other := E.One(N[I]);
    if Other.Kind = vkError then
      Exit(Plain(Other));
    if CompareValues(Value, Other) = 0 then
      Exit(Filled(E.Eval(N[I + 1])));
    Inc(I, 2);
  end;
  if I < N.Count then
    Exit(Filled(E.Eval(N[I])));
  Result := PlainError(ErrNA);
end;

function FChoose(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  X: Double;
begin
  if not NumberOf(E, N, 0, 0, X, Result) then
    Exit;
  if (X < 1) or (X >= N.Count) then
    Exit(PlainError(ErrValue));
  Result := Filled(E.Eval(N[Trunc(X)]));
end;

function FLet(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  I, Old: Integer;
  Value: TFormulaResult;
begin
  if not Odd(N.Count) then
    raise EUnknownFormula.Create('LET');
  Old := Length(E.Bindings);
  try
    I := 0;
    while I + 1 < N.Count do
    begin
      if N[I].Kind <> nkName then
        raise EUnknownFormula.Create('LET');
      Value := Filled(E.Eval(N[I + 1]));
      SetLength(E.Bindings, Length(E.Bindings) + 1);
      E.Bindings[High(E.Bindings)].Name := N[I].Text;
      E.Bindings[High(E.Bindings)].Value := Value;
      Inc(I, 2);
    end;
    Result := E.Eval(N[I]);
  finally
    SetLength(E.Bindings, Old);
  end;
end;

{ Sums and what is like them }

type
  { Takes the values of areas and arguments }
  TCollector = class
    E: TEvaluator;
    Items: TDoubles;
    Count: Integer;
    { How many values there are of any kind }
    Filled: Integer;
    { TRUE and texts in areas count too, as in AVERAGEA }
    All: Boolean;
    { For COUNT and COUNTA, which take errors as they are }
    Forgiving: Boolean;
    HasError: Boolean;
    Error: TSheetValue;
    procedure Put(Value: Double);
    procedure Refuse(const Value: TSheetValue);
    procedure Take(const Value: TSheetValue; Direct: Boolean);
    procedure TakeArguments(N: TFormulaNode; First, Last: Integer);
  end;

procedure TCollector.Put(Value: Double);
begin
  if Count = Length(Items) then
    SetLength(Items, Count * 2 + 16);
  Items[Count] := Value;
  Inc(Count);
end;

procedure TCollector.Refuse(const Value: TSheetValue);
begin
  if HasError or Forgiving then
    Exit;
  HasError := True;
  Error := Value;
end;

procedure TCollector.Take(const Value: TSheetValue; Direct: Boolean);
var
  X: Double;
  Problem: TSheetValue;
begin
  if Value.Kind <> vkEmpty then
    Inc(Filled);
  case Value.Kind of
    vkNumber:
      Put(Value.Num);
    vkLogical:
      if Direct or All then
        Put(Value.Num);
    vkError:
      Refuse(Value);
    vkText:
      if Direct then
      begin
        if ToNumber(E, Value, X, Problem) then
          Put(X)
        else
          Refuse(Problem);
      end
      else if All then
        Put(0);
  end;
end;

procedure TCollector.TakeArguments(N: TFormulaNode; First, Last: Integer);
var
  I: Integer;
begin
  for I := First to Last do
    if N[I].Kind = nkMissing then
      Take(NumberValue(0), True)
    else
      E.Visit(E.Whole(N[I]), Take);
  SetLength(Items, Count);
end;

function CollectNumbers(E: TEvaluator; N: TFormulaNode; First, Last: Integer;
  out X: TDoubles; out Error: TFormulaResult; All: Boolean): Boolean;
var
  C: TCollector;
begin
  C := TCollector.Create;
  try
    C.E := E;
    C.All := All;
    C.TakeArguments(N, First, Last);
    X := C.Items;
    Result := not C.HasError;
    if not Result then
      Error := Plain(C.Error);
  finally
    C.Free;
  end;
end;

type
  TStatistic = (stSum, stSumSq, stProduct, stAverage, stCount, stMax, stMin, stMedian, stMode,
    stVarS, stVarP, stDevS, stDevP, stGeoMean, stHarMean, stAveDev, stDevSq, stSkew, stSkewP,
    stKurt);

procedure SortDoubles(var X: TDoubles);

  procedure Sort(Low, High: Integer);
  var
    I, J: Integer;
    Middle, T: Double;
  begin
    while Low < High do
    begin
      I := Low;
      J := High;
      Middle := X[(Low + High) div 2];
      repeat
        while X[I] < Middle do
          Inc(I);
        while X[J] > Middle do
          Dec(J);
        if I <= J then
        begin
          T := X[I];
          X[I] := X[J];
          X[J] := T;
          Inc(I);
          Dec(J);
        end;
      until I > J;
      { The smaller half first keeps the stack flat }
      if J - Low < High - I then
      begin
        Sort(Low, J);
        Low := I;
      end
      else
      begin
        Sort(I, High);
        High := J;
      end;
    end;
  end;

begin
  Sort(0, High(X));
end;

function SumOf(const X: TDoubles): Double;
var
  I: Integer;
  Lost, Y, T: Double;
begin
  { What is lost in the last digits is added too }
  Result := 0;
  Lost := 0;
  for I := 0 to High(X) do
  begin
    Y := X[I] - Lost;
    T := Result + Y;
    Lost := (T - Result) - Y;
    Result := T;
  end;
end;

{ Of the most frequent numbers, the one that comes first }
function MostFrequent(const X: TDoubles): TSheetValue;
var
  Sorted, Best: TDoubles;
  I, Run, Longest: Integer;
begin
  Sorted := Copy(X);
  SortDoubles(Sorted);
  Longest := 1;
  Run := 0;
  Best := nil;
  for I := 0 to High(Sorted) do
  begin
    if (I > 0) and (Sorted[I] = Sorted[I - 1]) then
      Inc(Run)
    else
      Run := 1;
    if Run > Longest then
    begin
      Longest := Run;
      Best := nil;
    end;
    if (Run = Longest) and (Run > 1) then
    begin
      SetLength(Best, Length(Best) + 1);
      Best[High(Best)] := Sorted[I];
    end;
  end;
  for I := 0 to High(X) do
    for Run := 0 to High(Best) do
      if X[I] = Best[Run] then
        Exit(NumberValue(X[I]));
  Result := Fail(ErrNA);
end;

{ The numbers in X are changed }
function Statistic(What: TStatistic; X: TDoubles): TSheetValue;
var
  I: Integer;
  N, Mean, R, S, D: Double;
begin
  N := Length(X);
  case What of
    stSum:
      Exit(NumberValue(SumOf(X)));
    stCount:
      Exit(NumberValue(N));
    stProduct, stMax, stMin:
      begin
        if N = 0 then
          Exit(NumberValue(0));
        R := X[0];
        for I := 1 to High(X) do
          case What of
            stProduct: R := R * X[I];
            stMax: R := Max(R, X[I]);
          else
            R := Min(R, X[I]);
          end;
        Exit(NumberValue(R));
      end;
    stSumSq:
      begin
        X := Copy(X);
        for I := 0 to High(X) do
          X[I] := X[I] * X[I];
        Exit(NumberValue(SumOf(X)));
      end;
    stMedian:
      begin
        if N = 0 then
          Exit(Fail(ErrNum));
        SortDoubles(X);
        I := Length(X) div 2;
        if Odd(Length(X)) then
          Exit(NumberValue(X[I]));
        Exit(NumberValue((X[I - 1] + X[I]) / 2));
      end;
    stMode:
      Exit(MostFrequent(X));
  end;
  if N = 0 then
    if What in [stAverage, stVarS, stVarP, stDevS, stDevP] then
      Exit(Fail(ErrDiv))
    else
      Exit(Fail(ErrNum));
  Mean := SumOf(X) / N;
  R := 0;
  case What of
    stAverage:
      Exit(NumberValue(Mean));
    stGeoMean, stHarMean:
      begin
        for I := 0 to High(X) do
        begin
          if X[I] <= 0 then
            Exit(Fail(ErrNum));
          if What = stGeoMean then
            R := R + Ln(X[I])
          else
            R := R + 1 / X[I];
        end;
        if What = stGeoMean then
          Exit(NumberValue(Exp(R / N)));
        Exit(NumberValue(N / R));
      end;
    stAveDev:
      begin
        for I := 0 to High(X) do
          R := R + Abs(X[I] - Mean);
        Exit(NumberValue(R / N));
      end;
  end;
  for I := 0 to High(X) do
    R := R + Sqr(X[I] - Mean);
  case What of
    stDevSq:
      Exit(NumberValue(R));
    stVarP:
      Exit(NumberValue(R / N));
    stDevP:
      Exit(NumberValue(Sqrt(R / N)));
  end;
  if N < 2 then
    Exit(Fail(ErrDiv));
  if What = stVarS then
    Exit(NumberValue(R / (N - 1)));
  if What = stDevS then
    Exit(NumberValue(Sqrt(R / (N - 1))));
  S := Sqrt(R / (N - 1));
  if What = stSkewP then
    S := Sqrt(R / N);
  if (N < 3) or (S = 0) or ((What = stKurt) and (N < 4)) then
    Exit(Fail(ErrDiv));
  D := 0;
  for I := 0 to High(X) do
    D := D + IntPower((X[I] - Mean) / S, 3 + Ord(What = stKurt));
  case What of
    stSkew: R := N / ((N - 1) * (N - 2)) * D;
    stSkewP: R := D / N;
  else
    R := N * (N + 1) / ((N - 1) * (N - 2) * (N - 3)) * D - 3 * Sqr(N - 1) / ((N - 2) *
      (N - 3));
  end;
  Result := NumberValue(R);
end;

const
  { Added to the Variant of functions that count TRUE and texts too }
  CountsAll = 100;

function FStatistic(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  X: TDoubles;
  What: Integer;
begin
  What := E.Variant;
  if CollectNumbers(E, N, 0, N.Count - 1, X, Result, What >= CountsAll) then
    Result := Plain(Statistic(TStatistic(What mod CountsAll), X));
end;

{ COUNT, and COUNTA with Variant 1 }
function FCount(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  C: TCollector;
  All: Boolean;
begin
  All := E.Variant = 1;
  C := TCollector.Create;
  try
    C.E := E;
    C.Forgiving := True;
    C.TakeArguments(N, 0, N.Count - 1);
    if All then
      Result := PlainNumber(C.Filled)
    else
      Result := PlainNumber(C.Count);
  finally
    C.Free;
  end;
end;

type
  TFilledCounter = class
    Count: Int64;
    procedure Take(const Value: TSheetValue; Direct: Boolean);
  end;

procedure TFilledCounter.Take(const Value: TSheetValue; Direct: Boolean);
begin
  { A formula that gives "" leaves its cell blank }
  if (Value.Kind <> vkEmpty) and not ((Value.Kind = vkText) and (Value.Text = '')) then
    Inc(Count);
end;

function FCountBlank(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Area: TFormulaResult;
  Counter: TFilledCounter;
  Height, Width: Integer;
begin
  Area := E.Eval(N[0]);
  if Area.Kind <> rkArea then
    Exit(PlainError(ErrValue));
  Counter := TFilledCounter.Create;
  try
    E.Visit(Area, Counter.Take);
    MeasureResult(Area, Height, Width);
    Result := PlainNumber(Int64(Height) * Width - Counter.Count);
  finally
    Counter.Free;
  end;
end;

type
  TAnswerCounter = class
    Count, Trues: Integer;
    HasError: Boolean;
    Error: TSheetValue;
    procedure Take(const Value: TSheetValue; Direct: Boolean);
  end;

procedure TAnswerCounter.Take(const Value: TSheetValue; Direct: Boolean);
var
  Answer: Boolean;
  Problem: TSheetValue;
begin
  if (Value.Kind = vkEmpty) or ((Value.Kind = vkText) and not Direct) then
    Exit;
  if ToLogical(Value, Answer, Problem) then
  begin
    Inc(Count);
    Inc(Trues, Ord(Answer));
  end
  else if not HasError then
  begin
    HasError := True;
    Error := Problem;
  end;
end;

{ AND, OR, XOR }
function FAnd(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  C: TAnswerCounter;
  I, What: Integer;
begin
  What := E.Variant;
  C := TAnswerCounter.Create;
  try
    for I := 0 to N.Count - 1 do
      E.Visit(E.Whole(N[I]), C.Take);
    if C.HasError then
      Exit(Plain(C.Error));
    if C.Count = 0 then
      Exit(PlainError(ErrValue));
    case What of
      0: Result := Plain(LogicalValue(C.Trues = C.Count));
      1: Result := Plain(LogicalValue(C.Trues > 0));
    else
      Result := Plain(LogicalValue(Odd(C.Trues)));
    end;
  finally
    C.Free;
  end;
end;

type
  TRanking = (raLarge, raSmall, raPercentile, raPercentileExc, raQuartile, raQuartileExc);

{ What is at a place among numbers in their order }
function AtPlace(What: TRanking; const X: TDoubles; K: Double): TSheetValue;
var
  I, Count: Integer;
  At: Double;
begin
  Count := Length(X);
  if What in [raLarge, raSmall] then
  begin
    I := Ceil(EnsureRange(K, -1, Count + 1) - 1E-9);
    if (I < 1) or (I > Count) then
      Exit(Fail(ErrNum));
    if What = raLarge then
      Exit(NumberValue(X[Count - I]));
    Exit(NumberValue(X[I - 1]));
  end;
  if What in [raQuartile, raQuartileExc] then
    K := Int(K) / 4;
  if (K < 0) or (K > 1) then
    Exit(Fail(ErrNum));
  At := K * (Count - 1);
  if What in [raPercentileExc, raQuartileExc] then
  begin
    At := K * (Count + 1) - 1;
    if (At < -1E-12) or (At > Count - 1 + 1E-12) then
      Exit(Fail(ErrNum));
    At := EnsureRange(At, 0, Count - 1);
  end;
  I := Floor(At + 1E-12);
  if I >= Count - 1 then
    Exit(NumberValue(X[Count - 1]));
  Result := NumberValue(X[I] + (At - I) * (X[I + 1] - X[I]));
end;

{ LARGE, SMALL, PERCENTILE and QUARTILE. Several places give several numbers. }
function FRanked(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  What: TRanking;
  X: TDoubles;
  Places: TFormulaResult;
  K: Double;
  I: Integer;
  Error: TSheetValue;
begin
  What := TRanking(E.Variant);
  if not CollectNumbers(E, N, 0, 0, X, Result) then
    Exit;
  if Length(X) = 0 then
    Exit(PlainError(ErrNum));
  SortDoubles(X);
  Places := E.Reduce(E.Eval(N[1]));
  if Places.Kind <> rkArray then
  begin
    if not ToNumber(E, Places.Value, K, Error) then
      Exit(Plain(Error));
    Exit(Plain(AtPlace(What, X, K)));
  end;
  Result := NewArray(Places.Rows, Places.Columns);
  for I := 0 to High(Result.Items) do
    if ToNumber(E, Places.Items[I], K, Error) then
      Result.Items[I] := AtPlace(What, X, K)
    else
      Result.Items[I] := Error;
end;

{ RANK, and RANK.AVG with Variant 1 }
function FRank(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  X: TDoubles;
  Value, Rising: Double;
  I, Before, Same: Integer;
  Average: Boolean;
begin
  Average := E.Variant = 1;
  if not NumberOf(E, N, 0, 0, Value, Result) or not NumberOf(E, N, 2, 0, Rising, Result) or
    not CollectNumbers(E, N, 1, 1, X, Result) then
    Exit;
  Before := 0;
  Same := 0;
  for I := 0 to High(X) do
    if X[I] = Value then
      Inc(Same)
    else if (X[I] < Value) = (Rising <> 0) then
      Inc(Before);
  if Same = 0 then
    Exit(PlainError(ErrNA));
  if Average then
    Result := PlainNumber(Before + (Same + 1) / 2)
  else
    Result := PlainNumber(Before + 1);
end;

function FTrimMean(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  X: TDoubles;
  Share: Double;
  Drop: Integer;
begin
  if not NumberOf(E, N, 1, 0, Share, Result) or not CollectNumbers(E, N, 0, 0, X, Result) then
    Exit;
  if (Share < 0) or (Share >= 1) or (Length(X) = 0) then
    Exit(PlainError(ErrNum));
  SortDoubles(X);
  Drop := Trunc(Length(X) * Share / 2);
  Result := Plain(Statistic(stAverage, Copy(X, Drop, Length(X) - 2 * Drop)));
end;

function CollectPairs(E: TEvaluator; N: TFormulaNode; First, Second: Integer; out X,
  Y: TDoubles; out Error: TFormulaResult): Boolean;
var
  A, B: TFormulaResult;
  I, Count: Integer;
begin
  X := nil;
  Y := nil;
  A := E.ToArray(E.Whole(N[First]));
  B := E.ToArray(E.Whole(N[Second]));
  if Length(A.Items) <> Length(B.Items) then
  begin
    Error := PlainError(ErrNA);
    Exit(False);
  end;
  SetLength(X, Length(A.Items));
  SetLength(Y, Length(A.Items));
  Count := 0;
  for I := 0 to High(A.Items) do
  begin
    if (A.Items[I].Kind = vkError) or (B.Items[I].Kind = vkError) then
    begin
      Error := Plain(A.Items[I]);
      if A.Items[I].Kind <> vkError then
        Error := Plain(B.Items[I]);
      Exit(False);
    end;
    if (A.Items[I].Kind = vkNumber) and (B.Items[I].Kind = vkNumber) then
    begin
      X[Count] := A.Items[I].Num;
      Y[Count] := B.Items[I].Num;
      Inc(Count);
    end;
  end;
  SetLength(X, Count);
  SetLength(Y, Count);
  Result := True;
end;

type
  TPairStatistic = (psCorrel, psRsq, psCovarP, psCovarS, psSlope, psIntercept, psForecast,
    psSquaresMinus, psSquaresPlus, psDifferences);

function FPairs(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  What: TPairStatistic;
  X, Y: TDoubles;
  I, Count, First: Integer;
  MeanX, MeanY, XX, YY, XY, At: Double;
begin
  What := TPairStatistic(E.Variant);
  First := Ord(What = psForecast);
  { The known results come before what they belong to }
  if not CollectPairs(E, N, First, First + 1, Y, X, Result) then
    Exit;
  Count := Length(X);
  if What >= psSquaresMinus then
  begin
    for I := 0 to Count - 1 do
      case What of
        psSquaresMinus: X[I] := Sqr(Y[I]) - Sqr(X[I]);
        psSquaresPlus: X[I] := Sqr(Y[I]) + Sqr(X[I]);
      else
        X[I] := Sqr(Y[I] - X[I]);
      end;
    Exit(PlainNumber(SumOf(X)));
  end;
  if Count = 0 then
    Exit(PlainError(ErrDiv));
  MeanX := SumOf(X) / Count;
  MeanY := SumOf(Y) / Count;
  XX := 0;
  YY := 0;
  XY := 0;
  for I := 0 to Count - 1 do
  begin
    XX := XX + Sqr(X[I] - MeanX);
    YY := YY + Sqr(Y[I] - MeanY);
    XY := XY + (X[I] - MeanX) * (Y[I] - MeanY);
  end;
  case What of
    psCovarP:
      Exit(PlainNumber(XY / Count));
    psCovarS:
      begin
        if Count < 2 then
          Exit(PlainError(ErrDiv));
        Exit(PlainNumber(XY / (Count - 1)));
      end;
    psCorrel, psRsq:
      begin
        if (XX = 0) or (YY = 0) then
          Exit(PlainError(ErrDiv));
        XY := XY / Sqrt(XX * YY);
        if What = psRsq then
          XY := XY * XY;
        Exit(PlainNumber(XY));
      end;
  end;
  if XX = 0 then
    Exit(PlainError(ErrDiv));
  case What of
    psSlope: Result := PlainNumber(XY / XX);
    psIntercept: Result := PlainNumber(MeanY - XY / XX * MeanX);
  else
    if NumberOf(E, N, 0, 0, At, Result) then
      Result := PlainNumber(MeanY + XY / XX * (At - MeanX));
  end;
end;

function FSumProduct(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Parts: array of TFormulaResult;
  X: TDoubles;
  I, J: Integer;
begin
  SetLength(Parts, N.Count);
  for I := 0 to N.Count - 1 do
  begin
    Parts[I] := E.ToArray(E.Whole(N[I]));
    if (Parts[I].Rows <> Parts[0].Rows) or (Parts[I].Columns <> Parts[0].Columns) then
      Exit(PlainError(ErrValue));
  end;
  SetLength(X, Length(Parts[0].Items));
  for J := 0 to High(X) do
  begin
    X[J] := 1;
    for I := 0 to High(Parts) do
      case Parts[I].Items[J].Kind of
        vkError: Exit(Plain(Parts[I].Items[J]));
        vkNumber: X[J] := X[J] * Parts[I].Items[J].Num;
      else
        X[J] := 0;
      end;
  end;
  Result := PlainNumber(SumOf(X));
end;

{ GCD, and LCM with Variant 1 }
function FDivisor(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  X: TDoubles;
  I: Integer;
  R, A, B, T: Double;
  Least: Boolean;
begin
  Least := E.Variant = 1;
  if not CollectNumbers(E, N, 0, N.Count - 1, X, Result) then
    Exit;
  R := Ord(Least);
  for I := 0 to High(X) do
  begin
    A := R;
    B := Int(X[I]);
    if (B < 0) or (B > 9E15) then
      Exit(PlainError(ErrNum));
    if Least and (B = 0) then
      Exit(PlainNumber(0));
    while B <> 0 do
    begin
      T := A - B * Int(A / B);
      A := B;
      B := T;
    end;
    if Least then
      R := R / A * Int(X[I])
    else
      R := A;
  end;
  Result := PlainNumber(R);
end;

{ Conditions such as ">5", "ap*" and TRUE }

type
  TConditionSign = (csEqual, csOther, csLess, csLessEqual, csMore, csMoreEqual);

  TCondition = record
    Sign: TConditionSign;
    Value: TSheetValue;
    { For texts with ? and * }
    Loose: Boolean;
    Pattern: UnicodeString;
  end;

function ReadCondition(E: TEvaluator; const Given: TSheetValue): TCondition;
const
  { Longer ones first }
  Signs: array[0..5] of string = ('<>', '<=', '>=', '=', '<', '>');
  Meanings: array[0..5] of TConditionSign = (csOther, csLessEqual, csMoreEqual, csEqual,
    csLess, csMore);
var
  Text, Known: string;
  X: Double;
  I: Integer;
  Signed: Boolean;
begin
  Result.Sign := csEqual;
  Result.Value := Given;
  Result.Loose := False;
  Result.Pattern := '';
  if Given.Kind = vkEmpty then
    Result.Value := NumberValue(0);
  if Given.Kind <> vkText then
    Exit;
  Text := Given.Text;
  Signed := False;
  for I := 0 to High(Signs) do
    if Copy(Text, 1, Length(Signs[I])) = Signs[I] then
    begin
      Result.Sign := Meanings[I];
      Delete(Text, 1, Length(Signs[I]));
      Signed := True;
      Break;
    end;
  if Signed and (Text = '') then
    { "=" asks for empty cells, and "<>" for all others }
    Result.Value := EmptyValue
  else if ParseNumberText(Text, E.Source.Date1904, X, Known) then
    Result.Value := NumberValue(X)
  else if SameText(Text, 'TRUE') or SameText(Text, 'FALSE') then
    Result.Value := LogicalValue(SameText(Text, 'TRUE'))
  else if IsErrorName(UpperCase(Text)) then
    Result.Value := ErrorValue(UpperCase(Text))
  else
  begin
    Result.Value := TextValue(Text);
    Result.Loose := (Result.Sign in [csEqual, csOther]) and HasPattern(Text);
    if Result.Loose then
      Result.Pattern := UTF8Decode(FoldText(Text));
  end;
end;

function Meets(E: TEvaluator; const Condition: TCondition; const Value: TSheetValue): Boolean;
var
  Order: Integer;
  X: Double;
  Known: string;
begin
  if Condition.Value.Kind = vkEmpty then
    Result := Value.Kind = vkEmpty
  else if Condition.Loose then
    Result := (Value.Kind = vkText) and MatchPattern(Condition.Pattern,
      UTF8Decode(FoldText(Value.Text)), 1, 1, True)
  else if Value.Kind = Condition.Value.Kind then
  begin
    if Value.Kind = vkError then
      Order := Ord(Value.Text <> Condition.Value.Text)
    else
      Order := CompareValues(Value, Condition.Value);
    case Condition.Sign of
      csLess: Exit(Order < 0);
      csLessEqual: Exit(Order <= 0);
      csMore: Exit(Order > 0);
      csMoreEqual: Exit(Order >= 0);
    end;
    Result := Order = 0;
  end
  else if not (Condition.Sign in [csEqual, csOther]) then
    { Another kind is neither smaller nor larger }
    Exit(False)
  else if (Value.Kind = vkText) and (Condition.Value.Kind = vkNumber) then
    Result := ParseNumberText(Value.Text, E.Source.Date1904, X, Known) and
      (X = Condition.Value.Num)
  else
    Result := (Value.Kind = vkEmpty) and (Condition.Value.Kind = vkText) and
      (Condition.Value.Text = '');
  if Condition.Sign = csOther then
    Result := not Result;
end;

type
  TConditions = record
    Areas: array of TFormulaResult;
    Tests: array of TCondition;
    Height, Width: Integer;
  end;

{ The number that belongs to one set of conditions }
function Conditional(E: TEvaluator; const C: TConditions; const Sum: TFormulaResult;
  What: TStatistic): TSheetValue;
var
  I, J, K, Count: Integer;
  X: TDoubles;
  Value: TSheetValue;
  Good: Boolean;
begin
  Count := 0;
  X := nil;
  for I := 0 to C.Height - 1 do
    for J := 0 to C.Width - 1 do
    begin
      Good := True;
      for K := 0 to High(C.Tests) do
        if not Meets(E, C.Tests[K], ValueAt(E, C.Areas[K], I, J)) then
        begin
          Good := False;
          Break;
        end;
      if not Good then
        Continue;
      if What <> stCount then
      begin
        Value := ValueAt(E, Sum, I, J);
        if Value.Kind = vkError then
          Exit(Value);
        if Value.Kind <> vkNumber then
          Continue;
        if Count = Length(X) then
          SetLength(X, Count * 2 + 16);
        X[Count] := Value.Num;
      end;
      Inc(Count);
    end;
  if What = stCount then
    Exit(NumberValue(Count));
  SetLength(X, Count);
  Result := Statistic(What, X);
end;

{ SUMIFS and its family. Target is the argument to add up, or -1 to count. Pairs of an area
  and a condition start at First. }
function ByConditions(E: TEvaluator; N: TFormulaNode; Target, First, Last: Integer;
  What: TStatistic): TFormulaResult;
var
  C: TConditions;
  Wanted: array of TFormulaResult;
  Sum: TFormulaResult;
  I, K, Height, Width, Rows, Columns, UsedHeight, Whole: Integer;
  Many: Boolean;
  Blank: Boolean;
begin
  if not Odd(Last - First) then
    raise EUnknownFormula.Create('conditions');
  SetLength(C.Areas, (Last - First + 1) div 2);
  SetLength(C.Tests, Length(C.Areas));
  SetLength(Wanted, Length(C.Areas));
  Rows := 1;
  Columns := 1;
  Many := False;
  UsedHeight := 0;
  Blank := True;
  for K := 0 to High(C.Areas) do
  begin
    C.Areas[K] := E.Eval(N[First + K * 2]);
    if not (C.Areas[K].Kind in [rkArea, rkArray]) then
      Exit(PlainError(ErrValue));
    MeasureResult(C.Areas[K], Height, Width);
    if K = 0 then
    begin
      C.Height := Height;
      C.Width := Width;
    end
    else if (Height <> C.Height) or (Width <> C.Width) then
      Exit(PlainError(ErrValue));
    if C.Areas[K].Kind = rkArea then
      UsedHeight := Max(UsedHeight, E.Source.UsedArea(C.Areas[K].Sheet).LastRow -
        C.Areas[K].Area.Row + 1)
    else
      UsedHeight := Height;
    { A condition can be an area too, and then there are as many results }
    Wanted[K] := E.Reduce(E.Eval(N[First + K * 2 + 1]));
    if Wanted[K].Kind = rkArray then
    begin
      Many := True;
      Rows := Max(Rows, Wanted[K].Rows);
      Columns := Max(Columns, Wanted[K].Columns);
    end;
  end;
  if Target >= 0 then
    Sum := E.Eval(N[Target])
  else
    Sum := C.Areas[0];
  if not (Sum.Kind in [rkArea, rkArray]) then
    Exit(PlainError(ErrValue));
  { Nothing lies behind the last used row, so all cells there are alike }
  Whole := C.Height;
  C.Height := Min(Whole, Max(0, UsedHeight));
  Result := NewArray(Rows, Columns);
  for I := 0 to High(Result.Items) do
  begin
    Blank := What = stCount;
    for K := 0 to High(C.Tests) do
    begin
      C.Tests[K] := ReadCondition(E, ItemOf(Wanted[K], I div Columns, I mod Columns));
      Blank := Blank and Meets(E, C.Tests[K], EmptyValue);
    end;
    Result.Items[I] := Conditional(E, C, Sum, What);
    if Blank then
      Result.Items[I].Num := Result.Items[I].Num + Int64(Whole - C.Height) * C.Width;
  end;
  if not Many then
    Result := Plain(Result.Items[0]);
end;

{ SUMIF and AVERAGEIF }
function FSumIf(E: TEvaluator; N: TFormulaNode): TFormulaResult;
begin
  if N.Count > 2 then
    Result := ByConditions(E, N, 2, 0, 1, TStatistic(E.Variant))
  else
    Result := ByConditions(E, N, 0, 0, 1, TStatistic(E.Variant));
end;

function FSumIfs(E: TEvaluator; N: TFormulaNode): TFormulaResult;
begin
  Result := ByConditions(E, N, 0, 1, N.Count - 1, TStatistic(E.Variant));
end;

function FCountIfs(E: TEvaluator; N: TFormulaNode): TFormulaResult;
begin
  Result := ByConditions(E, N, -1, 0, N.Count - 1, stCount);
end;

{ SUBTOTAL leaves out other SUBTOTALs, and rows that are hidden }
function PartTotal(E: TEvaluator; N: TFormulaNode; What, First: Integer; SkipHidden,
  SkipErrors: Boolean): TFormulaResult;
const
  Kinds: array[1..13] of TStatistic = (stAverage, stCount, stCount, stMax, stMin, stProduct,
    stDevS, stDevP, stSum, stVarS, stVarP, stMedian, stMode);
var
  C: TCollector;
  Value: TFormulaResult;
  Item: TSheetValue;
  Used: TCellArea;
  I, Row, Column: Integer;
  Formula: string;
begin
  if (What < 1) or (What > 13) then
    raise EUnknownFormula.Create('AGGREGATE');
  C := TCollector.Create;
  try
    C.E := E;
    C.Forgiving := What in [2, 3];
    for I := First to N.Count - 1 do
    begin
      Value := E.Eval(N[I]);
      if Value.Kind <> rkArea then
        Exit(PlainError(ErrValue));
      Used := E.Source.UsedArea(Value.Sheet);
      for Row := Max(Used.Row, Value.Area.Row) to Min(Used.LastRow, Value.Area.LastRow) do
      begin
        if SkipHidden and E.Source.RowIsHidden(Value.Sheet, Row) then
          Continue;
        for Column := Max(Used.Column, Value.Area.Column) to Min(Used.LastColumn,
          Value.Area.LastColumn) do
        begin
          Item := E.Source.CellValue(Value.Sheet, Row, Column);
          if (Item.Kind = vkEmpty) or (SkipErrors and (Item.Kind = vkError)) then
            Continue;
          Formula := E.Source.CellFormula(Value.Sheet, Row, Column);
          if Formula <> '' then
          begin
            Formula := UpperCase(Formula);
            if (Pos('SUBTOTAL(', Formula) > 0) or (Pos('AGGREGATE(', Formula) > 0) then
              Continue;
          end;
          C.Take(Item, False);
        end;
      end;
    end;
    SetLength(C.Items, C.Count);
    if C.HasError then
      Exit(Plain(C.Error));
    if What = 3 then
      Exit(PlainNumber(C.Filled));
    Result := Plain(Statistic(Kinds[What], C.Items));
  finally
    C.Free;
  end;
end;

function FSubtotal(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  What: Double;
begin
  if not NumberOf(E, N, 0, 0, What, Result) then
    Exit;
  if not (((What >= 1) and (What < 12)) or ((What >= 101) and (What < 112))) then
    Exit(PlainError(ErrValue));
  Result := PartTotal(E, N, Trunc(What) mod 100, 1, True, False);
end;

function FAggregate(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  What, Mode: Double;
begin
  if not NumberOf(E, N, 0, 0, What, Result) or not NumberOf(E, N, 1, 0, Mode, Result) then
    Exit;
  if (Mode < 0) or (Mode >= 8) then
    Exit(PlainError(ErrValue));
  if (What < 1) or (What >= 14) then
    raise EUnknownFormula.Create('AGGREGATE');
  Result := PartTotal(E, N, Trunc(What), 2, Trunc(Mode) in [1, 3, 5, 7],
    Trunc(Mode) in [2, 3, 6, 7]);
end;

{ Joined texts }

type
  TJoiner = class
    Text, Mark: string;
    SkipEmpty, Started, HasError: Boolean;
    Error: TSheetValue;
    procedure Take(const Value: TSheetValue; Direct: Boolean);
  end;

procedure TJoiner.Take(const Value: TSheetValue; Direct: Boolean);
begin
  if HasError then
    Exit;
  if Value.Kind = vkError then
  begin
    Error := Value;
    HasError := True;
    Exit;
  end;
  if SkipEmpty and (ToText(Value) = '') then
    Exit;
  if Started then
    Text := Text + Mark;
  Started := True;
  Text := Text + ToText(Value);
end;

function Join(E: TEvaluator; N: TFormulaNode; First: Integer; const Mark: string;
  SkipEmpty: Boolean): TFormulaResult;
var
  Joiner: TJoiner;
  Value: TFormulaResult;
  I, J: Integer;
begin
  Joiner := TJoiner.Create;
  try
    Joiner.Mark := Mark;
    Joiner.SkipEmpty := SkipEmpty;
    for I := First to N.Count - 1 do
    begin
      Value := E.Whole(N[I]);
      if (Value.Kind = rkArea) and not SkipEmpty then
      begin
        { Empty cells leave their marks }
        Value := E.ToArray(Value);
        for J := 0 to High(Value.Items) do
          Joiner.Take(Value.Items[J], False);
      end
      else
        E.Visit(Value, Joiner.Take);
    end;
    if Joiner.HasError then
      Exit(Plain(Joiner.Error));
    Result := Plain(TextValue(Joiner.Text));
  finally
    Joiner.Free;
  end;
end;

function FConcat(E: TEvaluator; N: TFormulaNode): TFormulaResult;
begin
  Result := Join(E, N, 0, '', True);
end;

function FTextJoin(E: TEvaluator; N: TFormulaNode): TFormulaResult;
var
  Mark, Error: TSheetValue;
  Skip: Boolean;
begin
  Mark := E.One(N[0]);
  if Mark.Kind = vkError then
    Exit(Plain(Mark));
  Skip := True;
  if (N[1].Kind <> nkMissing) and not ToLogical(E.One(N[1]), Skip, Error) then
    Exit(Plain(Error));
  Result := Join(E, N, 2, ToText(Mark), Skip);
end;

procedure AddStatistic(const Name: string; What: TStatistic; All: Integer = 0);
begin
  AddFunction(Name, 1, AnyCount, FStatistic, Ord(What) + All);
end;

procedure AddPairs(const Name: string; What: TPairStatistic);
begin
  AddFunction(Name, 2 + Ord(What = psForecast), 2 + Ord(What = psForecast), FPairs, Ord(What));
end;

procedure AddRanking(const Name: string; What: TRanking);
begin
  AddFunction(Name, 2, 2, FRanked, Ord(What));
end;

initialization
  AddFunction('IF', 2, 3, FIf);
  AddFunction('IFERROR', 2, 2, FIfError, 0);
  AddFunction('IFNA', 2, 2, FIfError, 1);
  AddFunction('IFS', 2, AnyCount, FIfs);
  AddFunction('SWITCH', 3, AnyCount, FSwitch);
  AddFunction('CHOOSE', 2, AnyCount, FChoose);
  AddFunction('LET', 3, AnyCount, FLet);
  AddFunction('AND', 1, AnyCount, FAnd, 0);
  AddFunction('OR', 1, AnyCount, FAnd, 1);
  AddFunction('XOR', 1, AnyCount, FAnd, 2);

  AddStatistic('SUM', stSum);
  AddStatistic('SUMSQ', stSumSq);
  AddStatistic('PRODUCT', stProduct);
  AddStatistic('AVERAGE', stAverage);
  AddStatistic('AVERAGEA', stAverage, CountsAll);
  AddStatistic('MAX', stMax);
  AddStatistic('MAXA', stMax, CountsAll);
  AddStatistic('MIN', stMin);
  AddStatistic('MINA', stMin, CountsAll);
  AddStatistic('MEDIAN', stMedian);
  AddStatistic('MODE', stMode);
  AddStatistic('MODE.SNGL', stMode);
  AddStatistic('VAR', stVarS);
  AddStatistic('VAR.S', stVarS);
  AddStatistic('VARA', stVarS, CountsAll);
  AddStatistic('VARP', stVarP);
  AddStatistic('VAR.P', stVarP);
  AddStatistic('VARPA', stVarP, CountsAll);
  AddStatistic('STDEV', stDevS);
  AddStatistic('STDEV.S', stDevS);
  AddStatistic('STDEVA', stDevS, CountsAll);
  AddStatistic('STDEVP', stDevP);
  AddStatistic('STDEV.P', stDevP);
  AddStatistic('STDEVPA', stDevP, CountsAll);
  AddStatistic('GEOMEAN', stGeoMean);
  AddStatistic('HARMEAN', stHarMean);
  AddStatistic('AVEDEV', stAveDev);
  AddStatistic('DEVSQ', stDevSq);
  AddStatistic('SKEW', stSkew);
  AddStatistic('SKEW.P', stSkewP);
  AddStatistic('KURT', stKurt);
  AddFunction('COUNT', 1, AnyCount, FCount, 0);
  AddFunction('COUNTA', 1, AnyCount, FCount, 1);
  AddFunction('COUNTBLANK', 1, 1, FCountBlank);
  AddRanking('LARGE', raLarge);
  AddRanking('SMALL', raSmall);
  AddRanking('PERCENTILE', raPercentile);
  AddRanking('PERCENTILE.INC', raPercentile);
  AddRanking('PERCENTILE.EXC', raPercentileExc);
  AddRanking('QUARTILE', raQuartile);
  AddRanking('QUARTILE.INC', raQuartile);
  AddRanking('QUARTILE.EXC', raQuartileExc);
  AddFunction('RANK', 2, 3, FRank, 0);
  AddFunction('RANK.EQ', 2, 3, FRank, 0);
  AddFunction('RANK.AVG', 2, 3, FRank, 1);
  AddFunction('TRIMMEAN', 2, 2, FTrimMean);
  AddPairs('CORREL', psCorrel);
  AddPairs('PEARSON', psCorrel);
  AddPairs('RSQ', psRsq);
  AddPairs('COVAR', psCovarP);
  AddPairs('COVARIANCE.P', psCovarP);
  AddPairs('COVARIANCE.S', psCovarS);
  AddPairs('SLOPE', psSlope);
  AddPairs('INTERCEPT', psIntercept);
  AddPairs('FORECAST', psForecast);
  AddPairs('FORECAST.LINEAR', psForecast);
  AddPairs('SUMX2MY2', psSquaresMinus);
  AddPairs('SUMX2PY2', psSquaresPlus);
  AddPairs('SUMXMY2', psDifferences);
  AddFunction('SUMPRODUCT', 1, AnyCount, FSumProduct);
  AddFunction('GCD', 1, AnyCount, FDivisor, 0);
  AddFunction('LCM', 1, AnyCount, FDivisor, 1);

  AddFunction('COUNTIF', 2, 2, FCountIfs);
  AddFunction('COUNTIFS', 2, AnyCount, FCountIfs);
  AddFunction('SUMIF', 2, 3, FSumIf, Ord(stSum));
  AddFunction('AVERAGEIF', 2, 3, FSumIf, Ord(stAverage));
  AddFunction('SUMIFS', 3, AnyCount, FSumIfs, Ord(stSum));
  AddFunction('AVERAGEIFS', 3, AnyCount, FSumIfs, Ord(stAverage));
  AddFunction('MAXIFS', 3, AnyCount, FSumIfs, Ord(stMax));
  AddFunction('MINIFS', 3, AnyCount, FSumIfs, Ord(stMin));
  AddFunction('SUBTOTAL', 2, AnyCount, FSubtotal);
  AddFunction('AGGREGATE', 3, AnyCount, FAggregate);

  AddFunction('CONCAT', 1, AnyCount, FConcat);
  AddFunction('TEXTJOIN', 3, AnyCount, FTextJoin);
end.
