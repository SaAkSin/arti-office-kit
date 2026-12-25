{ Numbers the way JSON files of the original engine hold them.

  A document that nobody changed has to be written back to the letter, and the original
  reads and writes numbers with the JSON of JavaScript: text becomes the nearest Double,
  and a Double becomes the shortest text that reads as the same one. Val and Str of Free
  Pascal differ from that in the last digit, and differ between processors, so both ways
  are worked out with whole numbers here. }
unit Office.Numbers;

{$mode delphi}{$H+}

interface

{ Text is a number of the JSON grammar. Numbers that are too large become infinite. }
function JsonTextToDouble(const Text: string): Double;
{ As String(Value) in JavaScript. Infinite values and NaN become "null", as in JSON. }
function DoubleToJsonText(Value: Double): string;

implementation

uses
  SysUtils;

type
  { A whole number without a sign, the lowest 32 bits first }
  TBig = record
    Count: Integer;
    Words: array of LongWord;
  end;

procedure BigSet(out A: TBig; Value: QWord);
begin
  A.Words := nil;
  SetLength(A.Words, 2);
  A.Words[0] := LongWord(Value and $FFFFFFFF);
  A.Words[1] := LongWord(Value shr 32);
  A.Count := 2;
  while (A.Count > 0) and (A.Words[A.Count - 1] = 0) do
    Dec(A.Count);
end;

procedure BigCopy(out A: TBig; const B: TBig);
begin
  A.Count := B.Count;
  A.Words := Copy(B.Words, 0, B.Count);
end;

procedure BigPush(var A: TBig; Value: LongWord);
begin
  if A.Count = Length(A.Words) then
    SetLength(A.Words, A.Count * 2 + 4);
  A.Words[A.Count] := Value;
  Inc(A.Count);
end;

{ A := A * Factor + Add }
procedure BigMul(var A: TBig; Factor: LongWord; Add: LongWord = 0);
var
  I: Integer;
  Carry: QWord;
begin
  Carry := Add;
  for I := 0 to A.Count - 1 do
  begin
    Carry := Carry + QWord(A.Words[I]) * Factor;
    A.Words[I] := LongWord(Carry and $FFFFFFFF);
    Carry := Carry shr 32;
  end;
  if Carry <> 0 then
    BigPush(A, LongWord(Carry));
end;

procedure BigPower10(var A: TBig; Power: Integer);
begin
  while Power >= 9 do
  begin
    BigMul(A, 1000000000);
    Dec(Power, 9);
  end;
  while Power > 0 do
  begin
    BigMul(A, 10);
    Dec(Power);
  end;
end;

procedure BigShl(var A: TBig; Bits: Integer);
var
  Whole, I: Integer;
begin
  if (A.Count = 0) or (Bits <= 0) then Exit;
  if Bits mod 32 > 0 then
    BigMul(A, LongWord(1) shl (Bits mod 32));
  Whole := Bits div 32;
  if Whole = 0 then Exit;
  if A.Count + Whole > Length(A.Words) then
    SetLength(A.Words, A.Count + Whole);
  for I := A.Count - 1 downto 0 do
    A.Words[I + Whole] := A.Words[I];
  for I := 0 to Whole - 1 do
    A.Words[I] := 0;
  Inc(A.Count, Whole);
end;

function BigCompare(const A, B: TBig): Integer;
var
  I: Integer;
begin
  if A.Count <> B.Count then
  begin
    if A.Count > B.Count then Exit(1) else Exit(-1);
  end;
  for I := A.Count - 1 downto 0 do
    if A.Words[I] <> B.Words[I] then
    begin
      if A.Words[I] > B.Words[I] then Exit(1) else Exit(-1);
    end;
  Result := 0;
end;

procedure BigAdd(var A: TBig; const B: TBig);
var
  I: Integer;
  Carry: QWord;
begin
  while A.Count < B.Count do
    BigPush(A, 0);
  Carry := 0;
  for I := 0 to A.Count - 1 do
  begin
    Carry := Carry + A.Words[I];
    if I < B.Count then
      Carry := Carry + B.Words[I];
    A.Words[I] := LongWord(Carry and $FFFFFFFF);
    Carry := Carry shr 32;
  end;
  if Carry <> 0 then
    BigPush(A, LongWord(Carry));
end;

{ B must not be larger than A. }
procedure BigSub(var A: TBig; const B: TBig);
var
  I: Integer;
  Part, Borrow: Int64;
begin
  Borrow := 0;
  for I := 0 to A.Count - 1 do
  begin
    Part := Int64(A.Words[I]) - Borrow;
    if I < B.Count then
      Part := Part - B.Words[I];
    Borrow := 0;
    if Part < 0 then
    begin
      Part := Part + $100000000;
      Borrow := 1;
    end;
    A.Words[I] := LongWord(Part);
  end;
  while (A.Count > 0) and (A.Words[A.Count - 1] = 0) do
    Dec(A.Count);
end;

function BigBits(const A: TBig): Integer;
var
  Top: LongWord;
begin
  if A.Count = 0 then Exit(0);
  Result := (A.Count - 1) * 32;
  Top := A.Words[A.Count - 1];
  while Top <> 0 do
  begin
    Inc(Result);
    Top := Top shr 1;
  end;
end;

function BitsToDouble(Bits: QWord): Double;
begin
  Move(Bits, Result, SizeOf(Result));
end;

const
  SignBit = QWord($8000000000000000);
  Infinite = QWord($7FF0000000000000);
  Hidden = QWord(1) shl 52;

function JsonTextToDouble(const Text: string): Double;
var
  I, Digits, Exponent, Written, Power, Limit: Integer;
  Negative, NegativeExponent, Fraction, Dropped: Boolean;
  Top, Bottom, Half: TBig;
  Quotient, Bits: QWord;
  Order: Integer;
begin
  I := 1;
  Negative := (Text <> '') and (Text[1] = '-');
  if Negative then Inc(I);
  BigSet(Top, 0);
  Digits := 0;
  Exponent := 0;
  Fraction := False;
  Dropped := False;
  while I <= Length(Text) do
  begin
    case Text[I] of
      '.':
        Fraction := True;
      '0'..'9':
        begin
          { No Double lies between numbers that only differ after 800 digits, except by
            whether anything follows at all. }
          if Digits < 800 then
          begin
            BigMul(Top, 10, Ord(Text[I]) - Ord('0'));
            if Top.Count > 0 then Inc(Digits);
            if Fraction then Dec(Exponent);
          end
          else
          begin
            if Text[I] <> '0' then Dropped := True;
            if not Fraction then Inc(Exponent);
          end;
        end;
    else
      Break;
    end;
    Inc(I);
  end;
  if (I <= Length(Text)) and (Text[I] in ['e', 'E']) then
  begin
    Inc(I);
    NegativeExponent := (I <= Length(Text)) and (Text[I] = '-');
    if (I <= Length(Text)) and (Text[I] in ['-', '+']) then Inc(I);
    Written := 0;
    while (I <= Length(Text)) and (Text[I] in ['0'..'9']) do
    begin
      if Written < 100000000 then
        Written := Written * 10 + Ord(Text[I]) - Ord('0');
      Inc(I);
    end;
    if NegativeExponent then Written := -Written;
    Exponent := Exponent + Written;
  end;

  Bits := 0;
  if Top.Count > 0 then
    if Digits + Exponent > 310 then
      Bits := Infinite
    else if Digits + Exponent > -330 then
    begin
      if Dropped then
      begin
        BigMul(Top, 10, 1);
        Dec(Exponent);
      end;
      BigSet(Bottom, 1);
      if Exponent >= 0 then
        BigPower10(Top, Exponent)
      else
        BigPower10(Bottom, -Exponent);
      { The value is Top / Bottom * 2^Power, with a quotient of 53 bits. }
      Power := BigBits(Top) - BigBits(Bottom) - 53;
      if Power < -1074 then Power := -1074;
      if Power < 0 then BigShl(Top, -Power) else BigShl(Bottom, Power);
      BigCopy(Half, Bottom);
      BigShl(Half, 53);
      if (BigCompare(Top, Half) >= 0) then
      begin
        Inc(Power);
        BigShl(Bottom, 1);
      end
      else if Power > -1074 then
      begin
        BigCopy(Half, Bottom);
        BigShl(Half, 52);
        if BigCompare(Top, Half) < 0 then
        begin
          Dec(Power);
          BigShl(Top, 1);
        end;
      end;
      Quotient := 0;
      for Limit := 53 downto 0 do
      begin
        BigCopy(Half, Bottom);
        BigShl(Half, Limit);
        if BigCompare(Top, Half) >= 0 then
        begin
          BigSub(Top, Half);
          Quotient := Quotient or (QWord(1) shl Limit);
        end;
      end;
      { Rounds to the nearest, and to the even one in the middle }
      BigShl(Top, 1);
      Order := BigCompare(Top, Bottom);
      if (Order > 0) or ((Order = 0) and Odd(Quotient)) then
        Inc(Quotient);
      if Quotient = Hidden shl 1 then
      begin
        Quotient := Hidden;
        Inc(Power);
      end;
      if Quotient < Hidden then
        Bits := Quotient
      else if Power > 971 then
        Bits := Infinite
      else
        Bits := (QWord(Power + 1075) shl 52) or (Quotient and (Hidden - 1));
    end;
  if Negative then
    Bits := Bits or SignBit;
  Result := BitsToDouble(Bits);
end;

{ The shortest digits that read as the same number, and the place of the point: the value
  is 0.DIGITS * 10^Point. }
procedure ShortestDigits(Fraction: QWord; Power: Integer; Narrow: Boolean;
  out Digits: string; out Point: Integer);
var
  R, S, Above, Below, Sum: TBig;
  Even, Low, High: Boolean;
  Digit, Order: Integer;

  function OverTheTop: Boolean;
  var
    C: Integer;
  begin
    BigCopy(Sum, R);
    BigAdd(Sum, Above);
    C := BigCompare(Sum, S);
    Result := (C > 0) or (Even and (C = 0));
  end;

begin
  Even := not Odd(Fraction);
  { The value is R / S. Half the way to the neighbors is Above / S and Below / S. }
  BigSet(R, Fraction);
  BigSet(S, 1);
  BigSet(Above, 1);
  BigSet(Below, 1);
  if Power >= 0 then
  begin
    BigShl(R, Power + 1);
    BigShl(S, 1);
    BigShl(Above, Power);
    BigShl(Below, Power);
  end
  else
  begin
    BigShl(R, 1);
    BigShl(S, 1 - Power);
  end;
  if Narrow then
  begin
    { The neighbor below is only half as far away at a power of two. }
    BigShl(R, 1);
    BigShl(S, 1);
    BigShl(Above, 1);
  end;
  Point := 0;
  while OverTheTop do
  begin
    BigMul(S, 10);
    Inc(Point);
  end;
  repeat
    BigCopy(Sum, R);
    BigAdd(Sum, Above);
    BigMul(Sum, 10);
    Order := BigCompare(Sum, S);
    if (Order > 0) or (Even and (Order = 0)) then Break;
    BigMul(R, 10);
    BigMul(Above, 10);
    BigMul(Below, 10);
    Dec(Point);
  until False;
  Digits := '';
  repeat
    BigMul(R, 10);
    BigMul(Above, 10);
    BigMul(Below, 10);
    Digit := 0;
    while BigCompare(R, S) >= 0 do
    begin
      BigSub(R, S);
      Inc(Digit);
    end;
    Order := BigCompare(R, Below);
    Low := (Order < 0) or (Even and (Order = 0));
    High := OverTheTop;
    if Low or High then
    begin
      if Low and High then
      begin
        BigShl(R, 1);
        { Halfway goes to the even digit. }
        Order := BigCompare(R, S);
        High := (Order > 0) or ((Order = 0) and Odd(Digit));
      end;
      if High then Inc(Digit);
    end;
    Digits := Digits + Chr(Ord('0') + Digit);
  until Low or High;
end;

function DoubleToJsonText(Value: Double): string;
var
  Bits, Fraction: QWord;
  Exponent, Point: Integer;
  Digits: string;
begin
  Move(Value, Bits, SizeOf(Bits));
  if (Bits and Infinite) = Infinite then Exit('null');
  if (Bits and not SignBit) = 0 then Exit('0');
  Fraction := Bits and (Hidden - 1);
  Exponent := (Bits shr 52) and $7FF;
  if Exponent = 0 then
    ShortestDigits(Fraction, -1074, False, Digits, Point)
  else
    ShortestDigits(Fraction or Hidden, Exponent - 1075, (Fraction = 0) and (Exponent > 1),
      Digits, Point);
  if (Point > 0) and (Point <= 21) then
  begin
    if Length(Digits) <= Point then
      Result := Digits + StringOfChar('0', Point - Length(Digits))
    else
      Result := Copy(Digits, 1, Point) + '.' + Copy(Digits, Point + 1, MaxInt);
  end
  else if (Point > -6) and (Point <= 0) then
    Result := '0.' + StringOfChar('0', -Point) + Digits
  else
  begin
    Result := Digits[1];
    if Length(Digits) > 1 then
      Result := Result + '.' + Copy(Digits, 2, MaxInt);
    if Point > 0 then
      Result := Result + 'e+' + IntToStr(Point - 1)
    else
      Result := Result + 'e-' + IntToStr(1 - Point);
  end;
  if (Bits and SignBit) <> 0 then
    Result := '-' + Result;
end;

end.
