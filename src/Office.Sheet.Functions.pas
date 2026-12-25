{ The functions of formulas that take single values: numbers, texts, dates and questions.
  Using this unit is enough for formulas to know them. What several units of functions need
  is here too. }
unit Office.Sheet.Functions;

{$mode delphi}{$H+}

interface

uses
  Office.Sheet.Types, Office.Sheet.Formula, Office.Sheet.Evaluate;

type
  TDoubles = array of Double;

const
  { As many arguments as Excel takes }
  AnyCount = 255;

{ Reads all arguments as numbers }
function Numbers(E: TEvaluator; const A: TArgs; out X: TDoubles; out Error: TSheetValue):
  Boolean;
function Fail(const Name: string): TSheetValue;
{ The first error among the arguments }
function FirstError(const A: TArgs; out Error: TSheetValue): Boolean;
{ Whether the text from At on has the pattern from P on. ? is one letter, * any number, and ~
  takes the meaning from the next letter. Whole asks for the end of the text too. }
function MatchPattern(const Pattern, Text: UnicodeString; P, At: Integer; Whole: Boolean):
  Boolean;
function HasPattern(const Text: string): Boolean;
{ One number that an argument gives, or Default when it is left out }
function NumberOf(E: TEvaluator; N: TFormulaNode; Index: Integer; Default: Double;
  out Value: Double; out Error: TFormulaResult): Boolean;
{ The part of the bell curve below Z, and the other way round }
function NormalShare(Z: Double): Double;
function NormalAt(Share: Double): Double;

implementation

uses
  SysUtils, Math, StrUtils, DateUtils, Office.Sheet.Refs, Office.Sheet.NumberFormat;

function Numbers(E: TEvaluator; const A: TArgs; out X: TDoubles; out Error: TSheetValue):
  Boolean;
var
  I: Integer;
begin
  SetLength(X, Length(A));
  for I := 0 to High(A) do
    if not ToNumber(E, A[I], X[I], Error) then
      Exit(False);
  Result := True;
end;

function Fail(const Name: string): TSheetValue;
begin
  Result := ErrorValue(Name);
end;

function FirstError(const A: TArgs; out Error: TSheetValue): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(A) do
    if A[I].Kind = vkError then
    begin
      Error := A[I];
      Exit(True);
    end;
  Result := False;
end;

function NumberOf(E: TEvaluator; N: TFormulaNode; Index: Integer; Default: Double;
  out Value: Double; out Error: TFormulaResult): Boolean;
var
  Problem: TSheetValue;
begin
  Value := Default;
  if (Index >= N.Count) or (N[Index].Kind = nkMissing) then
    Exit(True);
  Result := ToNumber(E, E.One(N[Index]), Value, Problem);
  if not Result then
    Error := Plain(Problem);
end;

{ Numbers }

{ Without what is behind the point, and without surprises from 2.9999999999999996 }
function Cut(Value: Double): Double;
var
  Near: Double;
begin
  Near := Int(Value + Sign(Value) * 0.5);
  if Abs(Value - Near) < Abs(Near) * 1E-15 then
    Result := Near
  else
    Result := Int(Value);
end;

{ Halves go away from zero, as in Excel }
function RoundTo(Value: Double; Places: Integer): Double;
var
  Scale: Double;
  Code: Integer;
begin
  if (Value = 0) or (Places > 300) then
    Exit(Value);
  if Places < -300 then
    Exit(0);
  Scale := IntPower(10, Abs(Places));
  if Places < 0 then
    Exit(Int(Abs(Value) / Scale + 0.5) * Scale * Sign(Value));
  if Abs(Value) * Scale > 1E16 then
    Exit(Value);
  Val(FixedText(Value, Min(Places, 100)), Result, Code);
end;

function LnGamma(X: Double): Double;
const
  C: array[0..8] of Double = (0.99999999999980993, 676.5203681218851, -1259.1392167224028,
    771.32342877765313, -176.61502916214059, 12.507343278686905, -0.13857109526572012,
    9.9843695780195716E-6, 1.5056327351493116E-7);
var
  Sum, T: Double;
  I: Integer;
begin
  if X < 0.5 then
    Exit(Ln(Pi / Abs(Sin(Pi * X))) - LnGamma(1 - X));
  X := X - 1;
  Sum := C[0];
  for I := 1 to 8 do
    Sum := Sum + C[I] / (X + I);
  T := X + 7.5;
  Result := 0.5 * Ln(2 * Pi) + (X + 0.5) * Ln(T) - T + Ln(Sum);
end;

{ The share of the lower part of the gamma function, or of the upper one }
function GammaShare(A, X: Double; Upper: Boolean = False): Double;
var
  Sum, Term, B, C, D, H, N: Double;
  I: Integer;
begin
  if X <= 0 then
    Exit(Ord(Upper));
  if X < A + 1 then
  begin
    Sum := 1 / A;
    Term := Sum;
    N := A;
    for I := 1 to 1000 do
    begin
      N := N + 1;
      Term := Term * X / N;
      Sum := Sum + Term;
      if Abs(Term) < Abs(Sum) * 1E-17 then
        Break;
    end;
    Result := Sum * Exp(-X + A * Ln(X) - LnGamma(A));
    if Upper then
      Result := 1 - Result;
    Exit;
  end;
  B := X + 1 - A;
  C := 1E300;
  D := 1 / B;
  H := D;
  for I := 1 to 1000 do
  begin
    N := -I * (I - A);
    B := B + 2;
    D := N * D + B;
    if Abs(D) < 1E-300 then
      D := 1E-300;
    C := B + N / C;
    if Abs(C) < 1E-300 then
      C := 1E-300;
    D := 1 / D;
    H := H * D * C;
    if Abs(D * C - 1) < 1E-16 then
      Break;
  end;
  Result := Exp(-X + A * Ln(X) - LnGamma(A)) * H;
  if not Upper then
    Result := 1 - Result;
end;

function NormalShare(Z: Double): Double;
begin
  Result := 0.5 * GammaShare(0.5, Z * Z / 2, True);
  if Z > 0 then
    Result := 1 - Result;
end;

function NormalAt(Share: Double): Double;
var
  Low, High: Double;
  I: Integer;
begin
  Low := -40;
  High := 40;
  Result := 0;
  for I := 1 to 200 do
  begin
    Result := (Low + High) / 2;
    if NormalShare(Result) < Share then
      Low := Result
    else
      High := Result;
    if High - Low < 1E-15 then
      Break;
  end;
end;

type
  TOneNumber = (onAbs, onSign, onSqrt, onSqrtPi, onExp, onLn, onLog10, onInt, onEven, onOdd,
    onFact, onFactDouble, onRadians, onDegrees, onSin, onCos, onTan, onCot, onSec, onCsc,
    onAsin, onAcos, onAtan, onSinh, onCosh, onTanh, onAsinh, onAcosh, onAtanh, onGammaLn,
    onNormS, onNormSInv);

function OneNumber(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X, R, Step: Double;
  Good: Boolean;
begin
  if not ToNumber(E, A[0], X, Result) then
    Exit;
  Good := True;
  case TOneNumber(E.Variant) of
    onSqrt, onSqrtPi: Good := X >= 0;
    onLn, onLog10, onGammaLn: Good := X > 0;
    onExp, onSinh, onCosh: Good := X < 709.7;
    onFact: Good := (X >= 0) and (X < 171);
    onFactDouble: Good := (X >= -1) and (X < 301);
    onAsin, onAcos: Good := Abs(X) <= 1;
    onAcosh: Good := X >= 1;
    onAtanh: Good := Abs(X) < 1;
    onNormSInv: Good := (X > 0) and (X < 1);
    onCot, onCsc:
      if X = 0 then
        Exit(Fail(ErrDiv));
  end;
  if not Good then
    Exit(Fail(ErrNum));
  R := 0;
  case TOneNumber(E.Variant) of
    onAbs: R := Abs(X);
    onSign: R := Sign(X);
    onSqrt: R := Sqrt(X);
    onSqrtPi: R := Sqrt(X * Pi);
    onExp: R := Exp(X);
    onLn: R := Ln(X);
    onLog10: R := Log10(X);
    onInt:
      begin
        R := Cut(X);
        if (X < 0) and (R > X) then
          R := R - 1;
      end;
    onEven: R := Sign(X) * 2 * Ceil64(Abs(X) / 2 - 1E-12);
    onOdd:
      begin
        R := 2 * Ceil64(Max(0, Abs(X) - 1) / 2 - 1E-12) + 1;
        if X < 0 then
          R := -R;
      end;
    onFact, onFactDouble:
      begin
        Step := 1;
        if TOneNumber(E.Variant) = onFactDouble then
          Step := 2;
        X := Int(X);
        R := 1;
        while X > 1 do
        begin
          R := R * X;
          X := X - Step;
        end;
      end;
    onRadians: R := X * Pi / 180;
    onDegrees: R := X * 180 / Pi;
    onSin: R := Sin(X);
    onCos: R := Cos(X);
    onTan: R := Sin(X) / Cos(X);
    onCot: R := Cos(X) / Sin(X);
    onSec: R := 1 / Cos(X);
    onCsc: R := 1 / Sin(X);
    onAsin: R := ArcSin(X);
    onAcos: R := ArcCos(X);
    onAtan: R := ArcTan(X);
    onSinh: R := (Exp(X) - Exp(-X)) / 2;
    onCosh: R := (Exp(X) + Exp(-X)) / 2;
    onTanh:
      if Abs(X) > 300 then
        R := Sign(X)
      else
        R := Tanh(X);
    onAsinh: R := Sign(X) * Ln(Abs(X) + Sqrt(X * X + 1));
    onAcosh: R := Ln(X + Sqrt(X * X - 1));
    onAtanh: R := 0.5 * Ln((1 + X) / (1 - X));
    onGammaLn: R := LnGamma(X);
    onNormS: R := NormalShare(X);
    onNormSInv: R := NormalAt(X);
  end;
  Result := NumberValue(R);
end;

function FPi(E: TEvaluator; const A: TArgs): TSheetValue;
begin
  Result := NumberValue(Pi);
end;

function FRand(E: TEvaluator; const A: TArgs): TSheetValue;
begin
  Result := NumberValue(Random);
end;

function FRandBetween(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  X[0] := Ceil64(X[0]);
  X[1] := Floor64(X[1]);
  if X[1] < X[0] then
    Exit(Fail(ErrNum));
  Result := NumberValue(X[0] + Int(Random * (X[1] - X[0] + 1)));
end;

function FLog(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  Base: Double;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  Base := 10;
  if Length(X) > 1 then
    Base := X[1];
  if (X[0] <= 0) or (Base <= 0) then
    Exit(Fail(ErrNum));
  if Base = 1 then
    Exit(Fail(ErrDiv));
  if Base = 10 then
    Exit(NumberValue(Log10(X[0])));
  if Base = 2 then
    Exit(NumberValue(Log2(X[0])));
  Result := NumberValue(Ln(X[0]) / Ln(Base));
end;

function FPower(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X, Y: TFormulaResult;
begin
  X := Plain(A[0]);
  Y := Plain(A[1]);
  Result := E.Combine('^', X, Y).Value;
end;

function FMod(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  R: Double;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if X[1] = 0 then
    Exit(Fail(ErrDiv));
  if Abs(X[0] / X[1]) > 1E15 then
    Exit(Fail(ErrNum));
  R := X[0] - X[1] * Floor64(X[0] / X[1]);
  if Abs(R) < Abs(X[0]) * 1E-15 then
    R := 0;
  Result := NumberValue(R);
end;

function FQuotient(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if X[1] = 0 then
    Exit(Fail(ErrDiv));
  Result := NumberValue(Cut(X[0] / X[1]));
end;

{ ROUND, and with Variant 1 and -1 the ones that go up and down }
function FRound(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  Places: Integer;
  Scale, Near, R: Double;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  Places := 0;
  if Length(X) > 1 then
    Places := Trunc(EnsureRange(X[1], -400, 400));
  if E.Variant = 0 then
    Exit(NumberValue(RoundTo(X[0], Places)));
  if Places > 15 then
    Exit(NumberValue(X[0]));
  if Places < -300 then
    Exit(NumberValue(0));
  Scale := IntPower(10, Abs(Places));
  if Places >= 0 then
    Near := Abs(X[0]) * Scale
  else
    Near := Abs(X[0]) / Scale;
  R := Cut(Near);
  if (E.Variant > 0) and (Near - R > Near * 1E-15) then
    R := R + 1;
  if Places >= 0 then
    R := R / Scale
  else
    R := R * Scale;
  Result := NumberValue(Sign(X[0]) * R);
end;

{ The next multiple above or below }
function Multiple(Value, Step: Double; Up: Boolean): Double;
var
  Count: Double;
begin
  Count := Value / Step;
  if Abs(Count) > 9E15 then
    Exit(Value);
  if Abs(Count - Round(Count)) < 1E-10 then
    Count := Round(Count)
  else if Up then
    Count := Ceil64(Count)
  else
    Count := Floor64(Count);
  Result := RoundTo(Count * Step, 12);
end;

function FMRound(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if (X[0] = 0) or (X[1] = 0) then
    Exit(NumberValue(0));
  if Sign(X[0]) <> Sign(X[1]) then
    Exit(Fail(ErrNum));
  Result := NumberValue(RoundTo(Int(X[0] / X[1] + 0.5 + 1E-12) * X[1], 12));
end;

{ CEILING with Variant 1, FLOOR with 0 }
function FCeiling(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if X[0] = 0 then
    Exit(NumberValue(0));
  if X[1] = 0 then
    if E.Variant = 1 then
      Exit(NumberValue(0))
    else
      Exit(Fail(ErrDiv));
  if (X[0] > 0) and (X[1] < 0) then
    Exit(Fail(ErrNum));
  Result := NumberValue(Multiple(X[0], X[1], E.Variant = 1));
end;

function FCeilingMath(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  Step: Double;
  Up: Boolean;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  Step := 1;
  if (Length(X) > 1) and (A[1].Kind <> vkEmpty) then
    Step := Abs(X[1]);
  if Step = 0 then
    Exit(NumberValue(0));
  Up := E.Variant = 1;
  { The mode turns the direction round for numbers below zero }
  if (X[0] < 0) and (Length(X) > 2) and (X[2] <> 0) then
    Up := not Up;
  Result := NumberValue(Multiple(X[0], Step, Up));
end;

{ COMBIN, and PERMUT with Variant 1 }
function FCombin(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  I: Integer;
  R: Double;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  X[0] := Int(X[0]);
  X[1] := Int(X[1]);
  if (X[0] < 0) or (X[1] < 0) or (X[1] > X[0]) then
    Exit(Fail(ErrNum));
  R := 1;
  if E.Variant = 1 then
  begin
    I := 0;
    while (I < X[1]) and not IsInfinite(R) do
    begin
      R := R * (X[0] - I);
      Inc(I);
    end;
    Exit(NumberValue(R));
  end;
  X[1] := Min(X[1], X[0] - X[1]);
  I := 1;
  while (I <= X[1]) and not IsInfinite(R) do
  begin
    R := R * (X[0] - X[1] + I) / I;
    Inc(I);
  end;
  if R < 1E15 then
    R := Int(R + 0.5);
  Result := NumberValue(R);
end;

function FAtan2(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if (X[0] = 0) and (X[1] = 0) then
    Exit(Fail(ErrDiv));
  Result := NumberValue(ArcTan2(X[1], X[0]));
end;

{ And, or, either }
function FBits(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  P, Q: Int64;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if (Min(X[0], X[1]) < 0) or (Max(X[0], X[1]) >= 281474976710656.0) then
    Exit(Fail(ErrNum));
  P := Trunc(X[0]);
  Q := Trunc(X[1]);
  case E.Variant of
    0: P := P and Q;
    1: P := P or Q;
  else
    P := P xor Q;
  end;
  Result := NumberValue(P);
end;

const
  BaseDigits = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ';

function FBase(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  Value: Int64;
  Text: string;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if (X[0] < 0) or (X[0] > 9E15) or (X[1] < 2) or (X[1] >= 37) then
    Exit(Fail(ErrNum));
  Value := Trunc(X[0]);
  Text := '';
  repeat
    Text := Copy(BaseDigits, Value mod Trunc(X[1]) + 1, 1) + Text;
    Value := Value div Trunc(X[1]);
  until Value = 0;
  if Length(X) > 2 then
    while Length(Text) < Min(255, X[2]) do
      Text := '0' + Text;
  Result := TextValue(Text);
end;

function FDecimal(E: TEvaluator; const A: TArgs): TSheetValue;
var
  Radix, R: Double;
  I, Digit: Integer;
  Text: string;
begin
  if FirstError(A, Result) or not ToNumber(E, A[1], Radix, Result) then
    Exit;
  Text := UpperCase(ToText(A[0]));
  R := 0;
  for I := 1 to Length(Text) do
  begin
    Digit := Pos(Text[I], BaseDigits) - 1;
    if (Digit < 0) or (Digit >= Radix) then
      Exit(Fail(ErrNum));
    R := R * Trunc(Radix) + Digit;
  end;
  Result := NumberValue(R);
end;

function FNormDist(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  Z: Double;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if X[2] <= 0 then
    Exit(Fail(ErrNum));
  Z := (X[0] - X[1]) / X[2];
  if X[3] <> 0 then
    Result := NumberValue(NormalShare(Z))
  else
    Result := NumberValue(Exp(-Z * Z / 2) / (X[2] * Sqrt(2 * Pi)));
end;

function FNormSDist(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if X[1] <> 0 then
    Result := NumberValue(NormalShare(X[0]))
  else
    Result := NumberValue(Exp(-X[0] * X[0] / 2) / Sqrt(2 * Pi));
end;

function FNormInv(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if (X[0] <= 0) or (X[0] >= 1) or (X[2] <= 0) then
    Exit(Fail(ErrNum));
  Result := NumberValue(X[1] + X[2] * NormalAt(X[0]));
end;

function FStandardize(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if X[2] <= 0 then
    Exit(Fail(ErrNum));
  Result := NumberValue((X[0] - X[1]) / X[2]);
end;

{ Texts. Excel counts the letters of UTF-16. }

const
  LongestText = 32767;

function Wide(const Value: TSheetValue): UnicodeString;
begin
  Result := UTF8Decode(ToText(Value));
end;

function WideResult(const Text: UnicodeString): TSheetValue;
begin
  if Length(Text) > LongestText then
    Exit(Fail(ErrValue));
  Result := TextValue(UTF8Encode(Text));
end;

function FLen(E: TEvaluator; const A: TArgs): TSheetValue;
begin
  if not FirstError(A, Result) then
    Result := NumberValue(Length(Wide(A[0])));
end;

{ LEFT, and RIGHT with Variant 1 }
function FLeft(E: TEvaluator; const A: TArgs): TSheetValue;
var
  Count: Double;
  Text: UnicodeString;
begin
  if FirstError(A, Result) then
    Exit;
  Count := 1;
  if (Length(A) > 1) and not ToNumber(E, A[1], Count, Result) then
    Exit;
  if Count < 0 then
    Exit(Fail(ErrValue));
  Text := Wide(A[0]);
  Count := Min(Int(Count), Length(Text));
  if E.Variant = 1 then
    Result := WideResult(Copy(Text, Length(Text) - Trunc(Count) + 1, MaxInt))
  else
    Result := WideResult(Copy(Text, 1, Trunc(Count)));
end;

function FMid(E: TEvaluator; const A: TArgs): TSheetValue;
var
  From, Count: Double;
begin
  if FirstError(A, Result) or not ToNumber(E, A[1], From, Result) or
    not ToNumber(E, A[2], Count, Result) then
    Exit;
  if (From < 1) or (Count < 0) then
    Exit(Fail(ErrValue));
  Result := WideResult(Copy(Wide(A[0]), Trunc(Min(From, 1E6)), Trunc(Min(Count, 1E6))));
end;

function IsLetter(C: WideChar): Boolean;
begin
  Result := (SheetUpperCase(C) <> SheetLowerCase(C)) or ((Ord(C) >= $AC00) and
    (Ord(C) <= $D7A3));
end;

{ LOWER, UPPER, PROPER }
function FCase(E: TEvaluator; const A: TArgs): TSheetValue;
var
  Text: UnicodeString;
  I: Integer;
begin
  if FirstError(A, Result) then
    Exit;
  Text := SheetLowerCase(Wide(A[0]));
  if E.Variant = 1 then
    Text := SheetUpperCase(Wide(A[0]))
  else if E.Variant = 2 then
    for I := 1 to Length(Text) do
      if (I = 1) or not IsLetter(Text[I - 1]) then
        Text[I] := SheetUpperCase(UnicodeString(Text[I]))[1];
  Result := WideResult(Text);
end;

function FTrim(E: TEvaluator; const A: TArgs): TSheetValue;
var
  Text: string;
begin
  if FirstError(A, Result) then
    Exit;
  Text := ToText(A[0]);
  while Pos('  ', Text) > 0 do
    Text := StringReplace(Text, '  ', ' ', [rfReplaceAll]);
  if StartsStr(' ', Text) then
    Delete(Text, 1, 1);
  if EndsStr(' ', Text) then
    SetLength(Text, Length(Text) - 1);
  Result := TextValue(Text);
end;

function FClean(E: TEvaluator; const A: TArgs): TSheetValue;
var
  Text, Output: string;
  I: Integer;
begin
  if FirstError(A, Result) then
    Exit;
  Text := ToText(A[0]);
  Output := '';
  for I := 1 to Length(Text) do
    if Text[I] >= ' ' then
      Output := Output + Text[I];
  Result := TextValue(Output);
end;

function HasPattern(const Text: string): Boolean;
begin
  Result := (Pos('*', Text) > 0) or (Pos('?', Text) > 0) or (Pos('~', Text) > 0);
end;

function MatchPattern(const Pattern, Text: UnicodeString; P, At: Integer; Whole: Boolean):
  Boolean;
var
  I: Integer;
begin
  while P <= Length(Pattern) do
  begin
    if Pattern[P] = '*' then
    begin
      while (P <= Length(Pattern)) and (Pattern[P] = '*') do
        Inc(P);
      if P > Length(Pattern) then
        Exit(True);
      for I := At to Length(Text) + 1 do
        if MatchPattern(Pattern, Text, P, I, Whole) then
          Exit(True);
      Exit(False);
    end;
    if At > Length(Text) then
      Exit(False);
    if Pattern[P] <> '?' then
    begin
      if (Pattern[P] = '~') and (P < Length(Pattern)) then
        Inc(P);
      if Pattern[P] <> Text[At] then
        Exit(False);
    end;
    Inc(P);
    Inc(At);
  end;
  Result := not Whole or (At > Length(Text));
end;

{ SEARCH, and FIND with Variant 1 }
function FSearch(E: TEvaluator; const A: TArgs): TSheetValue;
var
  From: Double;
  Part, Text: UnicodeString;
  I: Integer;
begin
  if FirstError(A, Result) then
    Exit;
  From := 1;
  if (Length(A) > 2) and not ToNumber(E, A[2], From, Result) then
    Exit;
  Part := Wide(A[0]);
  Text := Wide(A[1]);
  if (From < 1) or (From >= Length(Text) + 2) then
    Exit(Fail(ErrValue));
  if Part = '' then
    Exit(NumberValue(Int(From)));
  if E.Variant = 1 then
  begin
    I := Pos(Part, Copy(Text, Trunc(From), MaxInt));
    if I > 0 then
      Exit(NumberValue(I + Trunc(From) - 1));
    Exit(Fail(ErrValue));
  end;
  Part := SheetLowerCase(Part);
  Text := SheetLowerCase(Text);
  for I := Trunc(From) to Length(Text) do
    if MatchPattern(Part, Text, 1, I, False) then
      Exit(NumberValue(I));
  Result := Fail(ErrValue);
end;

function FSubstitute(E: TEvaluator; const A: TArgs): TSheetValue;
var
  Which: Double;
  Text, Old, New: string;
  At, Count: Integer;
begin
  if FirstError(A, Result) then
    Exit;
  Text := ToText(A[0]);
  Old := ToText(A[1]);
  New := ToText(A[2]);
  if Old = '' then
    Exit(TextValue(Text));
  if Length(A) < 4 then
    Exit(TextValue(StringReplace(Text, Old, New, [rfReplaceAll])));
  if not ToNumber(E, A[3], Which, Result) then
    Exit;
  if Which < 1 then
    Exit(Fail(ErrValue));
  At := Pos(Old, Text);
  Count := 1;
  while (At > 0) and (Count < Int(Which)) do
  begin
    At := Pos(Old, Text, At + Length(Old));
    Inc(Count);
  end;
  if At > 0 then
    Text := Copy(Text, 1, At - 1) + New + Copy(Text, At + Length(Old), MaxInt);
  Result := TextValue(Text);
end;

function FReplace(E: TEvaluator; const A: TArgs): TSheetValue;
var
  From, Count: Double;
  Text: UnicodeString;
  At: Integer;
begin
  if FirstError(A, Result) or not ToNumber(E, A[1], From, Result) or
    not ToNumber(E, A[2], Count, Result) then
    Exit;
  if (From < 1) or (Count < 0) then
    Exit(Fail(ErrValue));
  Text := Wide(A[0]);
  At := Trunc(Min(From, Length(Text) + 1));
  Result := WideResult(Copy(Text, 1, At - 1) + Wide(A[3]) + Copy(Text, At +
    Trunc(Min(Count, 1E6)), MaxInt));
end;

function FRept(E: TEvaluator; const A: TArgs): TSheetValue;
var
  Count: Double;
begin
  if FirstError(A, Result) or not ToNumber(E, A[1], Count, Result) then
    Exit;
  if (Count < 0) or (Length(Wide(A[0])) * Int(Count) > LongestText) then
    Exit(Fail(ErrValue));
  if A[0].Text = '' then
    if A[0].Kind = vkText then
      Exit(TextValue(''));
  Result := TextValue(DupeString(ToText(A[0]), Trunc(Min(Count, LongestText))));
end;

{ UNICHAR, and CHAR with Variant 1 }
function FChar(E: TEvaluator; const A: TArgs): TSheetValue;
var
  Value: Double;
  Code: LongWord;
begin
  if not ToNumber(E, A[0], Value, Result) then
    Exit;
  if (Value < 1) or (Value >= $110000) or ((Value >= $D800) and (Value < $E000)) or
    ((E.Variant = 1) and (Value >= 256)) then
    Exit(Fail(ErrValue));
  Code := Trunc(Value);
  if Code < $10000 then
    Result := WideResult(WideChar(Code))
  else
    Result := WideResult(UnicodeString(WideChar($D800 + (Code - $10000) shr 10)) +
      WideChar($DC00 + (Code - $10000) and $3FF));
end;

function FCode(E: TEvaluator; const A: TArgs): TSheetValue;
var
  Text: UnicodeString;
  Code: LongWord;
begin
  if FirstError(A, Result) then
    Exit;
  Text := Wide(A[0]);
  if Text = '' then
    Exit(Fail(ErrValue));
  Code := Ord(Text[1]);
  if (Code >= $D800) and (Code < $DC00) and (Length(Text) > 1) then
    Code := $10000 + (Code - $D800) shl 10 + Ord(Text[2]) - $DC00;
  Result := NumberValue(Code);
end;

function FExact(E: TEvaluator; const A: TArgs): TSheetValue;
begin
  if not FirstError(A, Result) then
    Result := LogicalValue(ToText(A[0]) = ToText(A[1]));
end;

function FValue(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: Double;
begin
  if A[0].Kind = vkLogical then
    Exit(Fail(ErrValue));
  if ToNumber(E, A[0], X, Result) then
    Result := NumberValue(X);
end;

function FNumberValue(E: TEvaluator; const A: TArgs): TSheetValue;
var
  Text, Point, Group: string;
  Percent, Code: Integer;
  X: Double;
begin
  if FirstError(A, Result) then
    Exit;
  Point := '.';
  Group := ',';
  if Length(A) > 1 then
    Point := Copy(ToText(A[1]), 1, 1);
  if Length(A) > 2 then
    Group := Copy(ToText(A[2]), 1, 1);
  Text := StringReplace(ToText(A[0]), ' ', '', [rfReplaceAll]);
  if Text = '' then
    Exit(NumberValue(0));
  Text := StringReplace(Text, Group, '', [rfReplaceAll]);
  Text := StringReplace(Text, Point, '.', []);
  Percent := 0;
  while EndsStr('%', Text) do
  begin
    Inc(Percent);
    SetLength(Text, Length(Text) - 1);
  end;
  if (Text = '') or not (Text[1] in ['0'..'9', '-', '+', '.']) then
    Exit(Fail(ErrValue));
  Val(Text, X, Code);
  if Code <> 0 then
    Exit(Fail(ErrValue));
  Result := NumberValue(X / IntPower(100, Percent));
end;

function FText(E: TEvaluator; const A: TArgs): TSheetValue;
var
  Pattern, Known: string;
  Value: TSheetValue;
  X: Double;
begin
  if FirstError(A, Result) then
    Exit;
  Pattern := ToText(A[1]);
  if Pattern = '' then
    Exit(TextValue(''));
  Value := A[0];
  if Value.Kind = vkEmpty then
    Value := NumberValue(0)
  else if (Value.Kind = vkText) and ParseNumberText(Value.Text, E.Source.Date1904, X, Known) then
    Value := NumberValue(X);
  Result := TextValue(FormatSheetValue(Value, Pattern, E.Source.Date1904).Text);
end;

function FFixed(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X, Places: Double;
  NoGroups: Boolean;
  Pattern: string;
begin
  if not ToNumber(E, A[0], X, Result) then
    Exit;
  Places := 2;
  if (Length(A) > 1) and not ToNumber(E, A[1], Places, Result) then
    Exit;
  NoGroups := False;
  if (Length(A) > 2) and not ToLogical(A[2], NoGroups, Result) then
    Exit;
  Places := EnsureRange(Int(Places), -127, 100);
  Pattern := '#,##0';
  if NoGroups then
    Pattern := '0';
  if Places >= 1 then
    Pattern := Pattern + '.' + StringOfChar('0', Trunc(Places));
  Result := TextValue(FormatSheetValue(NumberValue(RoundTo(X, Trunc(Places))), Pattern,
    False).Text);
end;

function FT(E: TEvaluator; const A: TArgs): TSheetValue;
begin
  if A[0].Kind in [vkText, vkError] then
    Result := A[0]
  else
    Result := TextValue('');
end;

function FN(E: TEvaluator; const A: TArgs): TSheetValue;
begin
  case A[0].Kind of
    vkError: Result := A[0];
    vkText: Result := NumberValue(0);
  else
    Result := NumberValue(A[0].Num);
  end;
end;

{ TEXTBEFORE, and TEXTAFTER with Variant 1 }
function FTextBeside(E: TEvaluator; const A: TArgs): TSheetValue;
var
  Text, Mark, Search: string;
  Which, Mode: Double;
  Found, Count: Integer;
  Places: array of Integer;
begin
  if FirstError(A, Result) then
    Exit;
  Text := ToText(A[0]);
  Mark := ToText(A[1]);
  Which := 1;
  Mode := 0;
  if (Length(A) > 2) and (A[2].Kind <> vkEmpty) and not ToNumber(E, A[2], Which, Result) then
    Exit;
  if (Length(A) > 3) and not ToNumber(E, A[3], Mode, Result) then
    Exit;
  if Int(Which) = 0 then
    Exit(Fail(ErrValue));
  if Mark = '' then
  begin
    if (E.Variant = 0) = (Which > 0) then
      Text := '';
    Exit(TextValue(Text));
  end;
  Search := Text;
  if Mode = 1 then
  begin
    Search := FoldText(Text);
    Mark := FoldText(Mark);
  end;
  Places := nil;
  Found := Pos(Mark, Search);
  while Found > 0 do
  begin
    SetLength(Places, Length(Places) + 1);
    Places[High(Places)] := Found;
    Found := Pos(Mark, Search, Found + Length(Mark));
  end;
  Count := Trunc(Which);
  if Count < 0 then
    Count := Length(Places) + Count + 1;
  if (Count < 1) or (Count > Length(Places)) then
  begin
    if Length(A) > 5 then
      Exit(A[5]);
    Exit(Fail(ErrNA));
  end;
  if E.Variant = 0 then
    Result := TextValue(Copy(Text, 1, Places[Count - 1] - 1))
  else
    Result := TextValue(Copy(Text, Places[Count - 1] + Length(Mark), MaxInt));
end;

function FConcatenate(E: TEvaluator; const A: TArgs): TSheetValue;
var
  I: Integer;
  Text: string;
begin
  if FirstError(A, Result) then
    Exit;
  Text := '';
  for I := 0 to High(A) do
    Text := Text + ToText(A[I]);
  Result := TextValue(Text);
end;

{ Dates }

const
  { The day after the 31st of December 9999 }
  EndOfTime = 2958466;

function FDate(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  R: Double;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if (Abs(X[0]) > 10000) or (Abs(X[1]) > 100000) or (Abs(X[2]) > 1E7) then
    Exit(Fail(ErrNum));
  if X[0] < 1900 then
    X[0] := X[0] + 1900;
  R := SerialOfDate(Floor(X[0]), Floor(X[1]), Floor(X[2]), E.Source.Date1904);
  if (R < 0) or (R >= EndOfTime) then
    Exit(Fail(ErrNum));
  Result := NumberValue(R);
end;

{ YEAR, MONTH, DAY, HOUR, MINUTE, SECOND }
function FDatePart(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: Double;
  Year, Month, Day, Seconds: Integer;
begin
  if not ToNumber(E, A[0], X, Result) then
    Exit;
  if (X < 0) or (X >= EndOfTime) then
    Exit(Fail(ErrNum));
  Seconds := Trunc(Frac(X) * 86400 + 0.5) mod 86400;
  DateOfSerial(X, E.Source.Date1904, Year, Month, Day);
  case E.Variant of
    0: Result := NumberValue(Year);
    1: Result := NumberValue(Month);
    2: Result := NumberValue(Day);
    3: Result := NumberValue(Seconds div 3600);
    4: Result := NumberValue(Seconds div 60 mod 60);
  else
    Result := NumberValue(Seconds mod 60);
  end;
end;

{ TODAY, and NOW with Variant 1 }
function FNow(E: TEvaluator; const A: TArgs): TSheetValue;
var
  Moment: TDateTime;
  Serial: Double;
begin
  Moment := E.Source.CurrentTime;
  Serial := SerialOfDate(YearOf(Moment), MonthOf(Moment), DayOf(Moment), E.Source.Date1904);
  if E.Variant = 1 then
    Serial := Serial + Frac(Moment);
  Result := NumberValue(Serial);
end;

function FTime(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  R: Double;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  R := (Int(X[0]) * 3600 + Int(X[1]) * 60 + Int(X[2])) / 86400;
  if R < 0 then
    Exit(Fail(ErrNum));
  Result := NumberValue(Frac(R));
end;

{ DATEVALUE, and TIMEVALUE with Variant 1 }
function FDateValue(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: Double;
  Pattern: string;
begin
  if FirstError(A, Result) then
    Exit;
  if (A[0].Kind <> vkText) or not ParseNumberText(A[0].Text, E.Source.Date1904, X, Pattern) or
    not IsDatePattern(Pattern) then
    Exit(Fail(ErrValue));
  if E.Variant = 1 then
    Result := NumberValue(Frac(X))
  else
    Result := NumberValue(Int(X));
end;

function FWeekday(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  Day, Mode: Integer;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if (X[0] < 0) or (X[0] >= EndOfTime) then
    Exit(Fail(ErrNum));
  Day := WeekdayOfSerial(X[0], E.Source.Date1904);
  Mode := 1;
  if Length(X) > 1 then
    Mode := Trunc(X[1]);
  case Mode of
    1, 17: ;
    2: Day := (Day + 5) mod 7 + 1;
    3: Day := (Day + 5) mod 7;
    { 11 starts on Monday, 12 on Tuesday, and so on }
    11..16: Day := (Day + 16 - Mode) mod 7 + 1;
  else
    Exit(Fail(ErrNum));
  end;
  Result := NumberValue(Day);
end;

function IsoWeek(Serial: Double; Date1904: Boolean): Integer;
var
  Thursday: Double;
  Year, Month, Day: Integer;
begin
  Thursday := Int(Serial) - (WeekdayOfSerial(Serial, Date1904) + 5) mod 7 + 3;
  DateOfSerial(Thursday, Date1904, Year, Month, Day);
  Result := Trunc(Thursday - SerialOfDate(Year, 1, 1, Date1904)) div 7 + 1;
end;

function FWeekNum(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  Year, Month, Day, Mode, Start: Integer;
  January: Double;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if (X[0] < 0) or (X[0] >= EndOfTime) then
    Exit(Fail(ErrNum));
  Mode := E.Variant;
  if Length(X) > 1 then
    Mode := Trunc(X[1]);
  case Mode of
    1, 17: Start := 1;
    2, 11: Start := 2;
    12..16: Start := Mode - 9;
    21: Exit(NumberValue(IsoWeek(X[0], E.Source.Date1904)));
  else
    Exit(Fail(ErrNum));
  end;
  DateOfSerial(X[0], E.Source.Date1904, Year, Month, Day);
  January := SerialOfDate(Year, 1, 1, E.Source.Date1904);
  Result := NumberValue((Trunc(X[0]) - Trunc(January) + (WeekdayOfSerial(January,
    E.Source.Date1904) - Start + 7) mod 7) div 7 + 1);
end;

function LastDayOf(Year, Month: Integer): Integer;
begin
  Result := DaysInAMonth(Year, Month);
end;

{ EDATE, and EOMONTH with Variant 1 }
function FEDate(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  Year, Month, Day: Integer;
  R: Double;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  if (X[0] < 0) or (X[0] >= EndOfTime) or (Abs(X[1]) > 120000) then
    Exit(Fail(ErrNum));
  DateOfSerial(X[0], E.Source.Date1904, Year, Month, Day);
  Month := Year * 12 + Month - 1 + Trunc(X[1]);
  if (Month < 1900 * 12) or (Month >= 10000 * 12) then
    Exit(Fail(ErrNum));
  Year := Month div 12;
  Month := Month mod 12 + 1;
  if (E.Variant = 1) or (Day > LastDayOf(Year, Month)) then
    Day := LastDayOf(Year, Month);
  R := SerialOfDate(Year, Month, Day, E.Source.Date1904);
  if R < 0 then
    Exit(Fail(ErrNum));
  Result := NumberValue(R);
end;

function FDays(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
begin
  if Numbers(E, A, X, Result) then
    Result := NumberValue(Int(X[0]) - Int(X[1]));
end;

{ With months of 30 days }
function Days360(E: TEvaluator; First, Last: Double; European: Boolean): Double;
var
  Y1, M1, D1, Y2, M2, D2: Integer;
begin
  DateOfSerial(First, E.Source.Date1904, Y1, M1, D1);
  DateOfSerial(Last, E.Source.Date1904, Y2, M2, D2);
  if not European and (M1 = 2) and (D1 = LastDayOf(Y1, 2)) then
    D1 := 30;
  if (D2 = 31) and (European or (D1 >= 30)) then
    D2 := 30;
  D1 := Min(D1, 30);
  Result := (Y2 - Y1) * 360 + (M2 - M1) * 30 + D2 - D1;
end;

function FDays360(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
begin
  if Numbers(E, A, X, Result) then
    Result := NumberValue(Days360(E, X[0], X[1], (Length(X) > 2) and (X[2] <> 0)));
end;

{ How long the years between two dates are, on average }
function YearLength(E: TEvaluator; First, Last: Double): Double;
var
  Y1, M1, D1, Y2, M2, D2, Year: Integer;
  Leap: Boolean;
begin
  DateOfSerial(First, E.Source.Date1904, Y1, M1, D1);
  DateOfSerial(Last, E.Source.Date1904, Y2, M2, D2);
  if (Y1 = Y2) or ((Y2 = Y1 + 1) and ((M1 > M2) or ((M1 = M2) and (D1 >= D2)))) then
  begin
    if Y1 = Y2 then
      Leap := IsLeapYear(Y1)
    else
      Leap := (IsLeapYear(Y1) and (M1 <= 2)) or (IsLeapYear(Y2) and ((M2 > 2) or ((M2 = 2) and
        (D2 = 29))));
    Exit(365 + Ord(Leap));
  end;
  Result := 0;
  for Year := Y1 to Y2 do
    Result := Result + 365 + Ord(IsLeapYear(Year));
  Result := Result / (Y2 - Y1 + 1);
end;

function FYearFrac(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: TDoubles;
  Mode: Integer;
  First, Last: Double;
begin
  if not Numbers(E, A, X, Result) then
    Exit;
  First := Int(Min(X[0], X[1]));
  Last := Int(Max(X[0], X[1]));
  if (First < 0) or (Last >= EndOfTime) then
    Exit(Fail(ErrNum));
  Mode := 0;
  if Length(X) > 2 then
    Mode := Trunc(X[2]);
  case Mode of
    0: Result := NumberValue(Days360(E, First, Last, False) / 360);
    1: Result := NumberValue((Last - First) / YearLength(E, First, Last));
    2: Result := NumberValue((Last - First) / 360);
    3: Result := NumberValue((Last - First) / 365);
    4: Result := NumberValue(Days360(E, First, Last, True) / 360);
  else
    Result := Fail(ErrNum);
  end;
end;

function FDateDif(E: TEvaluator; const A: TArgs): TSheetValue;
var
  First, Last: Double;
  Measure: string;
  Y1, M1, D1, Y2, M2, D2, Months: Integer;
begin
  if FirstError(A, Result) or not ToNumber(E, A[0], First, Result) or
    not ToNumber(E, A[1], Last, Result) then
    Exit;
  First := Int(First);
  Last := Int(Last);
  if (First > Last) or (First < 0) or (Last >= EndOfTime) then
    Exit(Fail(ErrNum));
  Measure := UpperCase(ToText(A[2]));
  DateOfSerial(First, E.Source.Date1904, Y1, M1, D1);
  DateOfSerial(Last, E.Source.Date1904, Y2, M2, D2);
  Months := (Y2 - Y1) * 12 + M2 - M1 - Ord(D2 < D1);
  if Measure = 'D' then
    Result := NumberValue(Last - First)
  else if Measure = 'M' then
    Result := NumberValue(Months)
  else if Measure = 'Y' then
    Result := NumberValue(Months div 12)
  else if Measure = 'YM' then
    Result := NumberValue(Months mod 12)
  else if Measure = 'MD' then
  begin
    if D2 < D1 then
      { The days of the month before are between them }
      D2 := D2 + LastDayOf(Y2 - Ord(M2 = 1), (M2 + 10) mod 12 + 1);
    Result := NumberValue(D2 - D1);
  end
  else if Measure = 'YD' then
  begin
    if (M2 < M1) or ((M2 = M1) and (D2 < D1)) then
      Dec(Y2);
    Result := NumberValue(Last - SerialOfDate(Y2, M1, D1, E.Source.Date1904));
  end
  else
    Result := Fail(ErrNum);
end;

{ Questions about values }

type
  TQuestion = (quNumber, quText, quNonText, quLogical, quBlank, quError, quErr, quNA);

function FIs(E: TEvaluator; const A: TArgs): TSheetValue;
var
  Kind: TValueKind;
  Answer: Boolean;
begin
  Kind := A[0].Kind;
  case TQuestion(E.Variant) of
    quNumber: Answer := Kind = vkNumber;
    quText: Answer := Kind = vkText;
    quNonText: Answer := Kind <> vkText;
    quLogical: Answer := Kind = vkLogical;
    quBlank: Answer := Kind = vkEmpty;
    quError: Answer := Kind = vkError;
    quErr: Answer := (Kind = vkError) and (A[0].Text <> ErrNA);
  else
    Answer := (Kind = vkError) and (A[0].Text = ErrNA);
  end;
  Result := LogicalValue(Answer);
end;

{ ISEVEN, and ISODD with Variant 1 }
function FIsEven(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: Double;
begin
  if ToNumber(E, A[0], X, Result) then
    Result := LogicalValue((Frac(Int(Abs(X)) / 2) = 0) = (E.Variant = 0));
end;

function FNot(E: TEvaluator; const A: TArgs): TSheetValue;
var
  X: Boolean;
begin
  if ToLogical(A[0], X, Result) then
    Result := LogicalValue(not X);
end;

function FConstant(E: TEvaluator; const A: TArgs): TSheetValue;
begin
  if E.Variant = 2 then
    Result := Fail(ErrNA)
  else
    Result := LogicalValue(E.Variant = 1);
end;

function FErrorType(E: TEvaluator; const A: TArgs): TSheetValue;
const
  Names: array[1..7] of string = (ErrNull, ErrDiv, ErrValue, ErrRef, ErrName, ErrNum, ErrNA);
var
  I: Integer;
begin
  if A[0].Kind = vkError then
    for I := 1 to 7 do
      if Names[I] = A[0].Text then
        Exit(NumberValue(I));
  Result := Fail(ErrNA);
end;

function FAddress(E: TEvaluator; const A: TArgs): TSheetValue;
var
  Row, Column, Mode: Double;
  Text, RowMark, ColumnMark: string;
begin
  if FirstError(A, Result) or not ToNumber(E, A[0], Row, Result) or
    not ToNumber(E, A[1], Column, Result) then
    Exit;
  Mode := 1;
  if (Length(A) > 2) and (A[2].Kind <> vkEmpty) and not ToNumber(E, A[2], Mode, Result) then
    Exit;
  if (Row < 1) or (Column < 1) or (Row >= MaxSheetRows + 1) or
    (Column >= MaxSheetColumns + 1) then
    Exit(Fail(ErrValue));
  if (Length(A) > 3) and (A[3].Kind in [vkLogical, vkNumber]) and (A[3].Num = 0) then
    raise EUnknownFormula.Create('R1C1');
  RowMark := '';
  ColumnMark := '';
  if Trunc(Mode) in [1, 2] then
    RowMark := '$';
  if Trunc(Mode) in [1, 3] then
    ColumnMark := '$';
  Text := ColumnMark + ColumnName(Trunc(Column) - 1) + RowMark + IntToStr(Trunc(Row));
  if (Length(A) > 4) and (A[4].Kind <> vkEmpty) then
    Text := SheetQualifier(ToText(A[4])) + '!' + Text;
  Result := TextValue(Text);
end;

function FHyperlink(E: TEvaluator; const A: TArgs): TSheetValue;
begin
  Result := A[High(A)];
end;

procedure AddOneNumber(const Name: string; What: TOneNumber);
begin
  AddFunction(Name, 1, 1, OneNumber, Ord(What));
end;

procedure AddQuestion(const Name: string; What: TQuestion);
begin
  AddFunction(Name, 1, 1, FIs, Ord(What));
end;

initialization
  AddOneNumber('ABS', onAbs);
  AddOneNumber('SIGN', onSign);
  AddOneNumber('SQRT', onSqrt);
  AddOneNumber('SQRTPI', onSqrtPi);
  AddOneNumber('EXP', onExp);
  AddOneNumber('LN', onLn);
  AddOneNumber('LOG10', onLog10);
  AddOneNumber('INT', onInt);
  AddOneNumber('EVEN', onEven);
  AddOneNumber('ODD', onOdd);
  AddOneNumber('FACT', onFact);
  AddOneNumber('FACTDOUBLE', onFactDouble);
  AddOneNumber('RADIANS', onRadians);
  AddOneNumber('DEGREES', onDegrees);
  AddOneNumber('SIN', onSin);
  AddOneNumber('COS', onCos);
  AddOneNumber('TAN', onTan);
  AddOneNumber('COT', onCot);
  AddOneNumber('SEC', onSec);
  AddOneNumber('CSC', onCsc);
  AddOneNumber('ASIN', onAsin);
  AddOneNumber('ACOS', onAcos);
  AddOneNumber('ATAN', onAtan);
  AddOneNumber('SINH', onSinh);
  AddOneNumber('COSH', onCosh);
  AddOneNumber('TANH', onTanh);
  AddOneNumber('ASINH', onAsinh);
  AddOneNumber('ACOSH', onAcosh);
  AddOneNumber('ATANH', onAtanh);
  AddOneNumber('GAMMALN', onGammaLn);
  AddOneNumber('GAMMALN.PRECISE', onGammaLn);
  AddOneNumber('NORMSDIST', onNormS);
  AddOneNumber('NORMSINV', onNormSInv);
  AddOneNumber('NORM.S.INV', onNormSInv);
  AddFunction('ATAN2', 2, 2, FAtan2);
  AddFunction('LOG', 1, 2, FLog);
  AddFunction('PI', 0, 0, FPi);
  AddFunction('RAND', 0, 0, FRand);
  AddFunction('RANDBETWEEN', 2, 2, FRandBetween);
  AddFunction('POWER', 2, 2, FPower);
  AddFunction('MOD', 2, 2, FMod);
  AddFunction('QUOTIENT', 2, 2, FQuotient);
  AddFunction('ROUND', 1, 2, FRound, 0);
  AddFunction('ROUNDUP', 2, 2, FRound, 1);
  AddFunction('ROUNDDOWN', 2, 2, FRound, -1);
  AddFunction('TRUNC', 1, 2, FRound, -1);
  AddFunction('MROUND', 2, 2, FMRound);
  AddFunction('CEILING', 2, 2, FCeiling, 1);
  AddFunction('FLOOR', 2, 2, FCeiling, 0);
  AddFunction('CEILING.MATH', 1, 3, FCeilingMath, 1);
  AddFunction('CEILING.PRECISE', 1, 2, FCeilingMath, 1);
  AddFunction('ISO.CEILING', 1, 2, FCeilingMath, 1);
  AddFunction('FLOOR.MATH', 1, 3, FCeilingMath, 0);
  AddFunction('FLOOR.PRECISE', 1, 2, FCeilingMath, 0);
  AddFunction('COMBIN', 2, 2, FCombin, 0);
  AddFunction('PERMUT', 2, 2, FCombin, 1);
  AddFunction('BITAND', 2, 2, FBits, 0);
  AddFunction('BITOR', 2, 2, FBits, 1);
  AddFunction('BITXOR', 2, 2, FBits, 2);
  AddFunction('BASE', 2, 3, FBase);
  AddFunction('DECIMAL', 2, 2, FDecimal);
  AddFunction('NORMDIST', 4, 4, FNormDist);
  AddFunction('NORM.DIST', 4, 4, FNormDist);
  AddFunction('NORMINV', 3, 3, FNormInv);
  AddFunction('NORM.INV', 3, 3, FNormInv);
  AddFunction('NORM.S.DIST', 2, 2, FNormSDist);
  AddFunction('STANDARDIZE', 3, 3, FStandardize);

  AddFunction('LEN', 1, 1, FLen);
  AddFunction('LEFT', 1, 2, FLeft, 0);
  AddFunction('RIGHT', 1, 2, FLeft, 1);
  AddFunction('MID', 3, 3, FMid);
  AddFunction('LOWER', 1, 1, FCase, 0);
  AddFunction('UPPER', 1, 1, FCase, 1);
  AddFunction('PROPER', 1, 1, FCase, 2);
  AddFunction('TRIM', 1, 1, FTrim);
  AddFunction('CLEAN', 1, 1, FClean);
  AddFunction('SEARCH', 2, 3, FSearch, 0);
  AddFunction('FIND', 2, 3, FSearch, 1);
  AddFunction('SUBSTITUTE', 3, 4, FSubstitute);
  AddFunction('REPLACE', 4, 4, FReplace);
  AddFunction('REPT', 2, 2, FRept);
  AddFunction('UNICHAR', 1, 1, FChar, 0);
  AddFunction('CHAR', 1, 1, FChar, 1);
  AddFunction('CODE', 1, 1, FCode);
  AddFunction('UNICODE', 1, 1, FCode);
  AddFunction('EXACT', 2, 2, FExact);
  AddFunction('VALUE', 1, 1, FValue);
  AddFunction('NUMBERVALUE', 1, 3, FNumberValue);
  AddFunction('TEXT', 2, 2, FText);
  AddFunction('FIXED', 1, 3, FFixed);
  AddFunction('T', 1, 1, FT);
  AddFunction('N', 1, 1, FN);
  AddFunction('TEXTBEFORE', 2, 6, FTextBeside, 0);
  AddFunction('TEXTAFTER', 2, 6, FTextBeside, 1);
  AddFunction('CONCATENATE', 1, AnyCount, FConcatenate);

  AddFunction('DATE', 3, 3, FDate);
  AddFunction('YEAR', 1, 1, FDatePart, 0);
  AddFunction('MONTH', 1, 1, FDatePart, 1);
  AddFunction('DAY', 1, 1, FDatePart, 2);
  AddFunction('HOUR', 1, 1, FDatePart, 3);
  AddFunction('MINUTE', 1, 1, FDatePart, 4);
  AddFunction('SECOND', 1, 1, FDatePart, 5);
  AddFunction('TODAY', 0, 0, FNow, 0);
  AddFunction('NOW', 0, 0, FNow, 1);
  AddFunction('TIME', 3, 3, FTime);
  AddFunction('DATEVALUE', 1, 1, FDateValue, 0);
  AddFunction('TIMEVALUE', 1, 1, FDateValue, 1);
  AddFunction('WEEKDAY', 1, 2, FWeekday);
  AddFunction('WEEKNUM', 1, 2, FWeekNum, 1);
  AddFunction('ISOWEEKNUM', 1, 1, FWeekNum, 21);
  AddFunction('EDATE', 2, 2, FEDate, 0);
  AddFunction('EOMONTH', 2, 2, FEDate, 1);
  AddFunction('DAYS', 2, 2, FDays);
  AddFunction('DAYS360', 2, 3, FDays360);
  AddFunction('YEARFRAC', 2, 3, FYearFrac);
  AddFunction('DATEDIF', 3, 3, FDateDif);

  AddQuestion('ISNUMBER', quNumber);
  AddQuestion('ISTEXT', quText);
  AddQuestion('ISNONTEXT', quNonText);
  AddQuestion('ISLOGICAL', quLogical);
  AddQuestion('ISBLANK', quBlank);
  AddQuestion('ISERROR', quError);
  AddQuestion('ISERR', quErr);
  AddQuestion('ISNA', quNA);
  AddFunction('ISEVEN', 1, 1, FIsEven, 0);
  AddFunction('ISODD', 1, 1, FIsEven, 1);
  AddFunction('NOT', 1, 1, FNot);
  AddFunction('FALSE', 0, 0, FConstant, 0);
  AddFunction('TRUE', 0, 0, FConstant, 1);
  AddFunction('NA', 0, 0, FConstant, 2);
  AddFunction('ERROR.TYPE', 1, 1, FErrorType);
  AddFunction('ADDRESS', 2, 5, FAddress);
  AddFunction('HYPERLINK', 1, 2, FHyperlink);
end.
