{ Number formats: what a value looks like under a pattern such as #,##0.00 or yyyy-mm-dd.

  The original engine shows cells with the numfmt library. The results here are the same as
  those of the library for the patterns of the tests, with Korean names of days and months. }
unit Office.Sheet.NumberFormat;

{$mode delphi}{$H+}

interface

uses
  Office.Sheet.Types;

const
  GeneralFormat = 'General';
  { What Korean Excel shows for the short date of the system }
  ShortDateFormat = 'yyyy-mm-dd';

type
  TFormattedValue = record
    Text: string;
    { [Red] and so on }
    HasColor: Boolean;
    Color: LongWord;
    { "* " fills the cell from this letter of the text on. 0 for none. }
    FillAt: Integer;
    FillWith: string;
  end;

function FormatSheetValue(const Value: TSheetValue; const Pattern: string;
  Date1904: Boolean = False): TFormattedValue;
{ The number as it is shown without a format: as much as 11 letters hold }
function GeneralText(Value: Double): string;
{ The number as it is typed and as & writes it: with all of its 15 digits }
function LongText(Value: Double): string;
{ Whether the pattern shows a date or a time }
function IsDatePattern(const Pattern: string): Boolean;
function IsPercentPattern(const Pattern: string): Boolean;
function IsTextPattern(const Pattern: string): Boolean;
{ One more or one less digit behind the point }
function WithDecimals(const Pattern: string; Change: Integer): string;
{ The value as Digits.Digits with this many places, rounded as Excel does }
function FixedText(Value: Double; Places: Integer): string;

implementation

uses
  SysUtils, Math, Office.Numbers;

type
  TFormatToken = record
    { 0 # ? digits, "." point, "," thousands, "/" fraction, "%" percent, "E" exponent, "t"
      text as it is, "_" a blank, "*" fill, "@" the text, "G" General, "y m d a b e g h n s"
      parts of a date, "A" AM/PM, "f" parts of a second, "[" elapsed time }
    Kind: Char;
    Text: string;
    { For elapsed time: h, n or s }
    Part: Char;
  end;
  TFormatTokens = array of TFormatToken;

  TFormatSection = record
    Tokens: TFormatTokens;
    HasCondition: Boolean;
    Condition: string;
    Limit: Double;
    HasColor: Boolean;
    Color: LongWord;
    IsDate, IsText, IsGeneral: Boolean;
  end;
  TFormatSections = array of TFormatSection;

const
  ColorNames: array[0..7] of string = ('BLACK', 'WHITE', 'RED', 'GREEN', 'BLUE', 'YELLOW',
    'MAGENTA', 'CYAN');
  ColorValues: array[0..7] of LongWord = ($000000, $FFFFFF, $FF0000, $00FF00, $0000FF,
    $FFFF00, $FF00FF, $00FFFF);
  KoreanDays: array[1..7] of string = ('일', '월', '화', '수', '목', '금', '토');
  EnglishDays: array[1..7] of string = ('Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday',
    'Friday', 'Saturday');
  EnglishMonths: array[1..12] of string = ('January', 'February', 'March', 'April', 'May',
    'June', 'July', 'August', 'September', 'October', 'November', 'December');

{ The digits of the number without a point, and where the point is behind the first digit.
  Excel keeps no more than 15 digits. }
procedure DigitsOf(Value: Double; out Digits: string; out Point: Integer);
var
  Text: string;
  At, Mark: Integer;
begin
  Text := DoubleToJsonText(Abs(Value));
  Point := 0;
  At := Pos('e', Text);
  if At > 0 then
  begin
    Point := StrToInt(StringReplace(Copy(Text, At + 1, MaxInt), '+', '', []));
    Text := Copy(Text, 1, At - 1);
  end;
  Mark := Pos('.', Text);
  if Mark = 0 then
    Inc(Point, Length(Text))
  else
  begin
    Inc(Point, Mark - 1);
    Delete(Text, Mark, 1);
  end;
  At := 1;
  while (At < Length(Text)) and (Text[At] = '0') do
  begin
    Inc(At);
    Dec(Point);
  end;
  Digits := Copy(Text, At, MaxInt);
  if Digits = '0' then
    Point := 1;
end;

{ Keeps Count digits, and one more in front where rounding needs it }
procedure RoundDigits(var Digits: string; var Point: Integer; Count: Integer);
var
  At: Integer;
  Up: Boolean;
begin
  if Count >= Length(Digits) then
    Exit;
  if Count < 0 then
  begin
    Digits := '0';
    Point := 1;
    Exit;
  end;
  Up := Digits[Count + 1] >= '5';
  Digits := Copy(Digits, 1, Count);
  if Up then
  begin
    At := Count;
    while (At > 0) and (Digits[At] = '9') do
    begin
      Digits[At] := '0';
      Dec(At);
    end;
    if At > 0 then
      Digits[At] := Succ(Digits[At])
    else
    begin
      Digits := '1' + Digits;
      Inc(Point);
    end;
  end;
  if Digits = '' then
  begin
    Digits := '0';
    Point := 1;
  end;
end;

{ The digits in front of the point and behind it. Whole is empty below 1. }
procedure SplitRounded(Value: Double; Places: Integer; out Whole, Part: string);
var
  Digits: string;
  Point: Integer;
begin
  DigitsOf(Value, Digits, Point);
  RoundDigits(Digits, Point, 15);
  RoundDigits(Digits, Point, Point + Places);
  if Point <= 0 then
  begin
    Whole := '';
    Part := StringOfChar('0', -Point) + Digits;
  end
  else
  begin
    while Length(Digits) < Point do
      Digits := Digits + '0';
    Whole := Copy(Digits, 1, Point);
    Part := Copy(Digits, Point + 1, MaxInt);
  end;
  while (Whole <> '') and (Whole[1] = '0') do
    Delete(Whole, 1, 1);
  Part := Copy(Part, 1, Places);
  while Length(Part) < Places do
    Part := Part + '0';
end;

function FixedText(Value: Double; Places: Integer): string;
var
  Whole, Part: string;
begin
  SplitRounded(Value, Max(Places, 0), Whole, Part);
  if Whole = '' then
    Whole := '0';
  Result := Whole;
  if Places > 0 then
    Result := Result + '.' + Part;
  if (Value < 0) and (StringReplace(StringReplace(Result, '0', '', [rfReplaceAll]), '.', '',
    []) <> '') then
    Result := '-' + Result;
end;

function TrimZeros(const Digits: string): string;
begin
  Result := Digits;
  while (Result <> '') and (Result[Length(Result)] = '0') do
    SetLength(Result, Length(Result) - 1);
end;

function GeneralText(Value: Double): string;
var
  Digits, Whole, Part: string;
  Point, Exponent, Places: Integer;
begin
  if Value = 0 then
    Exit('0');
  DigitsOf(Value, Digits, Point);
  Exponent := Point - 1;
  if (Exponent >= 11) or (Exponent < -9) or ((Exponent < -4) and
    (Length(Digits) - Point > 9)) then
  begin
    RoundDigits(Digits, Point, 6);
    Exponent := Point - 1;
    Digits := TrimZeros(Digits);
    Result := Digits[1];
    if Length(Digits) > 1 then
      Result := Result + '.' + Copy(Digits, 2, MaxInt);
    if Exponent < 0 then
      Result := Result + 'E-' + Format('%.2d', [-Exponent])
    else
      Result := Result + 'E+' + Format('%.2d', [Exponent]);
  end
  else
  begin
    { Eleven letters with the point }
    Places := 9;
    if Point > 0 then
      Places := Max(0, 10 - Point);
    SplitRounded(Value, Places, Whole, Part);
    if Whole = '' then
      Whole := '0';
    Part := TrimZeros(Part);
    Result := Whole;
    if Part <> '' then
      Result := Result + '.' + Part;
  end;
  if Value < 0 then
    Result := '-' + Result;
end;

function LongText(Value: Double): string;
var
  Digits: string;
  Point: Integer;
begin
  if Value = 0 then
    Exit('0');
  DigitsOf(Value, Digits, Point);
  RoundDigits(Digits, Point, 15);
  Digits := TrimZeros(Digits);
  if (Point > 21) or (Point < -8) then
  begin
    Result := Digits[1];
    if Length(Digits) > 1 then
      Result := Result + '.' + Copy(Digits, 2, MaxInt);
    if Point < 1 then
      Result := Result + 'E-' + Format('%.2d', [1 - Point])
    else
      Result := Result + 'E+' + Format('%.2d', [Point - 1]);
  end
  else if Point <= 0 then
    Result := '0.' + StringOfChar('0', -Point) + Digits
  else if Point >= Length(Digits) then
    Result := Digits + StringOfChar('0', Point - Length(Digits))
  else
    Result := Copy(Digits, 1, Point) + '.' + Copy(Digits, Point + 1, MaxInt);
  if Value < 0 then
    Result := '-' + Result;
end;

{ Reading a pattern }

function LowerCaseOf(C: Char): Char;
begin
  Result := C;
  if C in ['A'..'Z'] then
    Result := Chr(Ord(C) + 32);
end;

procedure AddToken(var Tokens: TFormatTokens; Kind: Char; const Text: string;
  Part: Char = #0);
begin
  if (Kind = 't') and (Length(Tokens) > 0) and (Tokens[High(Tokens)].Kind = 't') then
  begin
    Tokens[High(Tokens)].Text := Tokens[High(Tokens)].Text + Text;
    Exit;
  end;
  SetLength(Tokens, Length(Tokens) + 1);
  Tokens[High(Tokens)].Kind := Kind;
  Tokens[High(Tokens)].Text := Text;
  Tokens[High(Tokens)].Part := Part;
end;

{ How many bytes the letter has }
function LetterSize(C: Char): Integer;
begin
  if C < #$80 then
    Result := 1
  else if C >= #$F0 then
    Result := 4
  else if C >= #$E0 then
    Result := 3
  else
    Result := 2;
end;

procedure ReadBrackets(const Inner: string; var Section: TFormatSection);
var
  I, Code, Size: Integer;
  Upper, Text: string;
  Limit: Double;
begin
  Upper := UpperCase(Inner);
  for I := 0 to High(ColorNames) do
    if Upper = ColorNames[I] then
    begin
      Section.HasColor := True;
      Section.Color := ColorValues[I];
      Exit;
    end;
  if Copy(Upper, 1, 5) = 'COLOR' then
    Exit;
  if (Inner <> '') and (Inner[1] in ['<', '>', '=']) then
  begin
    Size := 1;
    if (Length(Inner) > 1) and (Inner[2] in ['=', '>']) then
      Size := 2;
    Val(Trim(Copy(Inner, Size + 1, MaxInt)), Limit, Code);
    if Code = 0 then
    begin
      Section.HasCondition := True;
      Section.Condition := Copy(Inner, 1, Size);
      Section.Limit := Limit;
    end;
    Exit;
  end;
  { [$₩-412]: the sign of a currency, and a language }
  if (Inner <> '') and (Inner[1] = '$') then
  begin
    Text := Copy(Inner, 2, MaxInt);
    I := Length(Text);
    while (I > 0) and (Text[I] <> '-') do
      Dec(I);
    if I > 0 then
      Text := Copy(Text, 1, I - 1);
    if Text <> '' then
      AddToken(Section.Tokens, 't', Text);
    Exit;
  end;
  if (Inner <> '') and (Upper = StringOfChar(Upper[1], Length(Upper))) then
    case Upper[1] of
      'H': AddToken(Section.Tokens, '[', Inner, 'h');
      'M': AddToken(Section.Tokens, '[', Inner, 'n');
      'S': AddToken(Section.Tokens, '[', Inner, 's');
    end;
end;

function ReadSections(const Pattern: string): TFormatSections;
var
  At, Run, Stop, I, J: Integer;
  C, Low: Char;
  Section: TFormatSection;
  Previous, Next: Char;

  procedure Finish;
  begin
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := Section;
    Section := Default(TFormatSection);
  end;

begin
  Result := nil;
  Section := Default(TFormatSection);
  At := 1;
  while At <= Length(Pattern) do
  begin
    C := Pattern[At];
    Low := LowerCaseOf(C);
    Run := 1;
    while (At + Run <= Length(Pattern)) and (LowerCaseOf(Pattern[At + Run]) = Low) do
      Inc(Run);
    if C = ';' then
    begin
      Finish;
      Inc(At);
      Continue;
    end;
    if C = '"' then
    begin
      Stop := At + 1;
      while (Stop <= Length(Pattern)) and (Pattern[Stop] <> '"') do
        Inc(Stop);
      if Stop > At + 1 then
        AddToken(Section.Tokens, 't', Copy(Pattern, At + 1, Stop - At - 1));
      At := Stop + 1;
      Continue;
    end;
    if C in ['\', '_', '*'] then
    begin
      if At < Length(Pattern) then
      begin
        I := LetterSize(Pattern[At + 1]);
        if C = '\' then
          AddToken(Section.Tokens, 't', Copy(Pattern, At + 1, I))
        else if C = '_' then
          AddToken(Section.Tokens, '_', ' ')
        else
          AddToken(Section.Tokens, '*', Copy(Pattern, At + 1, I));
        Inc(At, I);
      end;
      Inc(At);
      Continue;
    end;
    if C = '[' then
    begin
      Stop := At + 1;
      while (Stop <= Length(Pattern)) and (Pattern[Stop] <> ']') do
        Inc(Stop);
      ReadBrackets(Copy(Pattern, At + 1, Stop - At - 1), Section);
      At := Stop + 1;
      Continue;
    end;
    if SameText(Copy(Pattern, At, 7), 'General') then
    begin
      AddToken(Section.Tokens, 'G', '');
      Inc(At, 7);
      Continue;
    end;
    if SameText(Copy(Pattern, At, 5), 'AM/PM') then
    begin
      AddToken(Section.Tokens, 'A', 'AM/PM');
      Inc(At, 5);
      Continue;
    end;
    if SameText(Copy(Pattern, At, 3), 'A/P') then
    begin
      AddToken(Section.Tokens, 'A', 'A/P');
      Inc(At, 3);
      Continue;
    end;
    if (Low = 'e') and (At < Length(Pattern)) and (Pattern[At + 1] in ['+', '-']) then
    begin
      AddToken(Section.Tokens, 'E', Pattern[At + 1]);
      Inc(At, 2);
      Continue;
    end;
    case Low of
      '0', '#', '?', ',', '.', '/', '%', '@':
        begin
          AddToken(Section.Tokens, C, '');
          Inc(At);
        end;
      'y', 'd', 'h', 's', 'g', 'e', 'b', 'a':
        begin
          if (Low = 'b') and (At < Length(Pattern)) and (Pattern[At + 1] in ['1', '2']) then
          begin
            { b1 and b2 choose a calendar }
            Inc(At, 2);
            Continue;
          end;
          AddToken(Section.Tokens, Low, StringOfChar(Low, Run));
          Inc(At, Run);
        end;
      'm':
        begin
          AddToken(Section.Tokens, 'm', StringOfChar('m', Run));
          Inc(At, Run);
        end;
    else
      I := LetterSize(C);
      AddToken(Section.Tokens, 't', Copy(Pattern, At, I));
      Inc(At, I);
    end;
  end;
  Finish;
  for I := 0 to High(Result) do
    with Result[I] do
    begin
      IsGeneral := False;
      for J := 0 to High(Tokens) do
        case Tokens[J].Kind of
          'y', 'm', 'd', 'h', 's', 'g', 'e', 'b', 'a', 'A', '[':
            IsDate := True;
          '@':
            IsText := True;
          'G':
            IsGeneral := True;
        end;
      if not IsDate then
        Continue;
      { m is a minute behind hours and in front of seconds }
      for J := 0 to High(Tokens) do
      begin
        if (Tokens[J].Kind <> 'm') or (Length(Tokens[J].Text) > 2) then
          Continue;
        Previous := #0;
        Stop := J - 1;
        while Stop >= 0 do
        begin
          if Tokens[Stop].Kind in ['y', 'm', 'd', 'h', 's', 'n', '['] then
          begin
            Previous := Tokens[Stop].Kind;
            if Previous = '[' then
              Previous := Tokens[Stop].Part;
            Break;
          end;
          Dec(Stop);
        end;
        Next := #0;
        Stop := J + 1;
        while Stop <= High(Tokens) do
        begin
          if Tokens[Stop].Kind in ['y', 'm', 'd', 'h', 's', '['] then
          begin
            Next := Tokens[Stop].Kind;
            if Next = '[' then
              Next := Tokens[Stop].Part;
            Break;
          end;
          Inc(Stop);
        end;
        if (Previous = 'h') or (Next = 's') then
          Tokens[J].Kind := 'n';
      end;
      { .000 behind seconds are parts of a second }
      J := 0;
      while J <= High(Tokens) do
      begin
        if (Tokens[J].Kind = '.') and (J < High(Tokens)) and (Tokens[J + 1].Kind = '0') then
        begin
          Stop := J + 1;
          while (Stop <= High(Tokens)) and (Tokens[Stop].Kind = '0') do
          begin
            Tokens[Stop].Kind := 'x';
            Inc(Stop);
          end;
          Tokens[J].Kind := 'f';
          Tokens[J].Text := StringOfChar('0', Stop - J - 1);
          J := Stop;
        end
        else
        begin
          if Tokens[J].Kind in ['0', '#', '?', ',', '.', '/', '%'] then
          begin
            Tokens[J].Text := Tokens[J].Kind;
            Tokens[J].Kind := 't';
          end;
          Inc(J);
        end;
      end;
    end;
end;

{ Dates }

function TwoDigits(Value: Integer): string;
begin
  Result := IntToStr(Value);
  if Length(Result) < 2 then
    Result := '0' + Result;
end;

function DateText(const Section: TFormatSection; Value: Double; Date1904: Boolean): string;
var
  I, Year, Month, Day, Places, Size: Integer;
  J, Hour, Minute, Second: Int64;
  Half: Boolean;
  Seconds, Scale, Days, Rest: Double;
  Text: string;
begin
  Result := '';
  if (Value < 0) or (Value >= 2958466) then
    Exit('######');
  { The smallest part that is shown decides what is rounded }
  Places := 0;
  Half := False;
  for I := 0 to High(Section.Tokens) do
  begin
    if Section.Tokens[I].Kind = 'f' then
      Places := Max(Places, Length(Section.Tokens[I].Text));
    Half := Half or (Section.Tokens[I].Kind = 'A');
  end;
  Scale := IntPower(10, Min(Places, 3));
  Days := Floor(Value);
  Seconds := (Value - Days) * 86400;
  Seconds := Floor(Seconds * Scale + 0.5 + 1E-6) / Scale;
  if Places = 0 then
    Seconds := Floor(Seconds + 1E-6);
  if Seconds >= 86400 then
  begin
    Seconds := Seconds - 86400;
    Days := Days + 1;
  end;
  DateOfSerial(Days, Date1904, Year, Month, Day);
  Second := Floor(Seconds + 1E-9);
  Rest := Seconds - Second;
  Hour := Second div 3600;
  Minute := Second div 60 mod 60;
  Second := Second mod 60;
  for I := 0 to High(Section.Tokens) do
  begin
    Text := Section.Tokens[I].Text;
    Size := Length(Text);
    case Section.Tokens[I].Kind of
      't', '_':
        Result := Result + Text;
      'y':
        if Size <= 2 then
          Result := Result + TwoDigits(Year mod 100)
        else
          Result := Result + Format('%.4d', [Year]);
      'e':
        Result := Result + IntToStr(Year);
      'b':
        if Size <= 2 then
          Result := Result + TwoDigits((Year + 543) mod 100)
        else
          Result := Result + IntToStr(Year + 543);
      'g':
        Result := Result + '';
      'm':
        case Size of
          1: Result := Result + IntToStr(Month);
          2: Result := Result + TwoDigits(Month);
          3: Result := Result + Copy(EnglishMonths[Month], 1, 3);
          5: Result := Result + EnglishMonths[Month][1];
        else
          Result := Result + EnglishMonths[Month];
        end;
      'd':
        case Size of
          1: Result := Result + IntToStr(Day);
          2: Result := Result + TwoDigits(Day);
          3: Result := Result + Copy(EnglishDays[WeekdayOfSerial(Days, Date1904)], 1, 3);
        else
          Result := Result + EnglishDays[WeekdayOfSerial(Days, Date1904)];
        end;
      'a':
        begin
          Result := Result + KoreanDays[WeekdayOfSerial(Days, Date1904)];
          if Size >= 4 then
            Result := Result + '요일';
        end;
      'h':
        begin
          J := Hour;
          if Half then
          begin
            J := J mod 12;
            if J = 0 then
              J := 12;
          end;
          if Size = 1 then
            Result := Result + IntToStr(J)
          else
            Result := Result + TwoDigits(J);
        end;
      'n':
        if Size = 1 then
          Result := Result + IntToStr(Minute)
        else
          Result := Result + TwoDigits(Minute);
      's':
        if Size = 1 then
          Result := Result + IntToStr(Second)
        else
          Result := Result + TwoDigits(Second);
      'f':
        Result := Result + Copy(FixedText(Rest, Size), 2, MaxInt);
      'A':
        if Text = 'A/P' then
        begin
          if Hour < 12 then
            Result := Result + 'A'
          else
            Result := Result + 'P';
        end
        else if Hour < 12 then
          Result := Result + '오전'
        else
          Result := Result + '오후';
      '[':
        begin
          case Section.Tokens[I].Part of
            'h': J := Trunc(Days * 24) + Hour;
            'n': J := Trunc(Days * 1440) + Hour * 60 + Minute;
          else
            J := Trunc(Days * 86400) + Hour * 3600 + Minute * 60 + Second;
          end;
          Text := IntToStr(J);
          while Length(Text) < Size do
            Text := '0' + Text;
          Result := Result + Text;
        end;
    end;
  end;
end;

{ Numbers }

{ The nearest fraction with a denominator of no more than so many digits }
procedure NearestFraction(Value: Double; Limit: Integer; out Top, Bottom: Int64);
var
  H0, H1, K0, K1, H2, K2, Whole, T: Int64;
  X, Rest: Double;
begin
  { There is no fraction to find in numbers as large as this }
  if Value >= 1E15 then
  begin
    Top := Floor64(Min(Value, 9E17));
    Bottom := 1;
    Exit;
  end;
  X := Value;
  H0 := 0;
  H1 := 1;
  K0 := 1;
  K1 := 0;
  repeat
    Whole := Floor64(X + 1E-10);
    H2 := Whole * H1 + H0;
    K2 := Whole * K1 + K0;
    if K2 > Limit then
    begin
      { A smaller step can still be nearer }
      T := (Limit - K0) div Max(K1, 1);
      if (T > 0) and (Abs(Value - (T * H1 + H0) / (T * K1 + K0)) < Abs(Value - H1 / K1)) then
      begin
        H1 := T * H1 + H0;
        K1 := T * K1 + K0;
      end;
      Break;
    end;
    H0 := H1;
    H1 := H2;
    K0 := K1;
    K1 := K2;
    Rest := X - Whole;
    if Rest < 1E-9 then
      Break;
    X := 1 / Rest;
  until False;
  Top := H1;
  Bottom := K1;
end;

type
  { Where the digits of a pattern stand }
  TDigitPlaces = array of Integer;

{ Puts digits into places from the right. Digits without a place stand at the first one. }
function PlaceDigits(const Tokens: TFormatTokens; const Places: TDigitPlaces;
  const Digits: string; Thousands: Boolean; var Texts: array of string): Boolean;
var
  I, At, Count: Integer;
  Text, Digit: string;
begin
  Result := False;
  At := Length(Digits);
  Count := 0;
  for I := High(Places) downto 0 do
  begin
    Text := '';
    if At > 0 then
    begin
      Digit := Digits[At];
      Dec(At);
    end
    else
      case Tokens[Places[I]].Kind of
        '0': Digit := '0';
        '?': Digit := ' ';
      else
        Digit := '';
      end;
    if Digit <> '' then
    begin
      Result := True;
      if Thousands and (Count > 0) and (Count mod 3 = 0) and (Digit <> ' ') then
        Text := ',';
      Text := Digit + Text;
      Inc(Count);
    end;
    if I = 0 then
      while At > 0 do
      begin
        if Thousands and (Count > 0) and (Count mod 3 = 0) then
          Text := ',' + Text;
        Text := Digits[At] + Text;
        Inc(Count);
        Dec(At);
      end;
    Texts[Places[I]] := Text;
  end;
end;

function FractionText(const Tokens: TFormatTokens; Value: Double): string;
var
  I, Slash, First, Last, Whole, Size, TopSize: Integer;
  Top, Bottom, WholePart: Int64;
  Fixed, Text: string;
  HasWhole: Boolean;
  Texts: array of string;
  Places: TDigitPlaces;
begin
  Slash := 0;
  while Tokens[Slash].Kind <> '/' do
    Inc(Slash);
  First := Slash;
  while (First > 0) and (Tokens[First - 1].Kind in ['0', '#', '?']) do
    Dec(First);
  Last := Slash;
  while (Last < High(Tokens)) and ((Tokens[Last + 1].Kind in ['0', '#', '?']) or
    ((Tokens[Last + 1].Kind = 't') and (Tokens[Last + 1].Text <> '') and
    (Tokens[Last + 1].Text[1] in ['1'..'9']))) do
    Inc(Last);
  Fixed := '';
  for I := Slash + 1 to Last do
    if Tokens[I].Kind = 't' then
      Fixed := Fixed + Tokens[I].Text
    else if (Fixed <> '') and (Tokens[I].Kind = '0') then
      Fixed := Fixed + '0';
  Whole := -1;
  for I := 0 to First - 1 do
    if Tokens[I].Kind in ['0', '#', '?'] then
      Whole := I;
  HasWhole := Whole >= 0;
  Value := Abs(Value);
  WholePart := 0;
  if HasWhole then
  begin
    WholePart := Floor64(Min(Value, 9E17) + 1E-10);
    Value := Max(0, Value - WholePart);
  end;
  Size := Last - Slash;
  if StrToIntDef(Trim(Fixed), 0) > 0 then
  begin
    Bottom := StrToInt(Trim(Fixed));
    Top := Floor64(Min(Value * Bottom, 9E17) + 0.5);
  end
  else
    NearestFraction(Value, Round(IntPower(10, Min(Size, 9))) - 1, Top, Bottom);
  if HasWhole and (Top = Bottom) then
  begin
    Inc(WholePart);
    Top := 0;
  end;
  SetLength(Texts, Length(Tokens));
  for I := 0 to High(Tokens) do
    if Tokens[I].Kind in ['t', '_'] then
      Texts[I] := Tokens[I].Text;
  if HasWhole then
  begin
    Places := nil;
    for I := 0 to Whole do
      if Tokens[I].Kind in ['0', '#', '?'] then
      begin
        SetLength(Places, Length(Places) + 1);
        Places[High(Places)] := I;
      end;
    Text := '';
    if (WholePart > 0) or (Top = 0) then
      Text := IntToStr(WholePart);
    PlaceDigits(Tokens, Places, Text, False, Texts);
  end;
  TopSize := Slash - First;
  if (Top = 0) and HasWhole then
  begin
    { Nothing is left for the fraction, but its place stays }
    for I := First to Last do
      Texts[I] := ' ';
    if Whole >= 0 then
      for I := Whole + 1 to First - 1 do
        Texts[I] := StringOfChar(' ', Length(Texts[I]));
  end
  else
  begin
    Text := IntToStr(Top);
    while Length(Text) < TopSize do
      Text := ' ' + Text;
    if Tokens[First].Kind = '#' then
      Text := TrimLeft(Text);
    for I := First to Last do
      Texts[I] := '';
    Texts[First] := Text;
    Texts[Slash] := '/';
    Text := IntToStr(Bottom);
    if Tokens[Last].Kind = '?' then
      while Length(Text) < Size do
        Text := Text + ' ';
    Texts[Slash + 1] := Text;
  end;
  Result := '';
  for I := 0 to High(Texts) do
    Result := Result + Texts[I];
end;

function NumberText(const Section: TFormatSection; Value: Double): string;
var
  Tokens: TFormatTokens;
  Texts: array of string;
  I, Point, Exponent, Scale, Percent, LastDigit, Power, Step: Integer;
  Before, After, Behind: TDigitPlaces;
  Thousands, HasFraction: Boolean;
  Whole, Part, Digits: string;
  Position: Integer;

  procedure Put(var Places: TDigitPlaces; Index: Integer);
  begin
    SetLength(Places, Length(Places) + 1);
    Places[High(Places)] := Index;
  end;

begin
  Tokens := Section.Tokens;
  Value := Abs(Value);
  Point := -1;
  Exponent := -1;
  Percent := 0;
  HasFraction := False;
  LastDigit := -1;
  for I := 0 to High(Tokens) do
    case Tokens[I].Kind of
      '.': if Point < 0 then Point := I;
      'E': if Exponent < 0 then Exponent := I;
      '%': Inc(Percent);
      '/': HasFraction := True;
    end;
  if HasFraction then
    Exit(FractionText(Tokens, Value));
  Before := nil;
  After := nil;
  Behind := nil;
  for I := 0 to High(Tokens) do
    if Tokens[I].Kind in ['0', '#', '?'] then
      if (Exponent >= 0) and (I > Exponent) then
        Put(Behind, I)
      else
      begin
        LastDigit := I;
        if (Point >= 0) and (I > Point) then
          Put(After, I)
        else
          Put(Before, I);
      end;
  { A comma between digits groups thousands, and one behind them divides by a thousand }
  Thousands := False;
  Scale := 0;
  for I := 0 to High(Tokens) do
    if Tokens[I].Kind = ',' then
      if (Length(Before) > 0) and (I > Before[0]) and (I < Before[High(Before)]) then
        Thousands := True
      else if (LastDigit >= 0) and (I > LastDigit) then
        Inc(Scale)
      else if (Length(Before) > 0) and (I > Before[High(Before)]) then
        Inc(Scale);
  SetLength(Texts, Length(Tokens));
  for I := 0 to High(Tokens) do
    case Tokens[I].Kind of
      't', '_': Texts[I] := Tokens[I].Text;
      '%': Texts[I] := '%';
      '.': Texts[I] := '.';
    else
      Texts[I] := '';
    end;
  for I := 1 to Percent do
    Value := Value * 100;
  for I := 1 to Scale do
    Value := Value / 1000;
  Power := 0;
  if (Exponent >= 0) and (Value <> 0) then
  begin
    DigitsOf(Value, Digits, Position);
    Step := Max(Length(Before), 1);
    Power := Position - 1;
    if Step > 1 then
      Power := Floor(Power / Step) * Step;
    { Rounding can make one more digit }
    RoundDigits(Digits, Position, Position - Power + Length(After));
    if Step > 1 then
      Power := Floor((Position - 1) / Step) * Step
    else
      Power := Position - 1;
    Value := Value / IntPower(10, Power);
  end;
  SplitRounded(Value, Length(After), Whole, Part);
  PlaceDigits(Tokens, Before, Whole, Thousands, Texts);
  { Behind the point only 0 shows a zero that stands for nothing }
  Position := Length(Part);
  for I := High(After) downto 0 do
  begin
    if (Position = I + 1) and (Part[Position] = '0') and (Tokens[After[I]].Kind <> '0') then
    begin
      Dec(Position);
      if Tokens[After[I]].Kind = '?' then
        Texts[After[I]] := ' ';
      Continue;
    end;
    Texts[After[I]] := Part[I + 1];
  end;
  if Exponent >= 0 then
  begin
    PlaceDigits(Tokens, Behind, IntToStr(Abs(Power)), False, Texts);
    if Power < 0 then
      Texts[Exponent] := 'E-'
    else if Tokens[Exponent].Text = '+' then
      Texts[Exponent] := 'E+'
    else
      Texts[Exponent] := 'E';
  end;
  Result := '';
  for I := 0 to High(Texts) do
    Result := Result + Texts[I];
end;

function Holds(const Section: TFormatSection; Value: Double): Boolean;
begin
  if Section.Condition = '<' then
    Result := Value < Section.Limit
  else if Section.Condition = '<=' then
    Result := Value <= Section.Limit
  else if Section.Condition = '>' then
    Result := Value > Section.Limit
  else if Section.Condition = '>=' then
    Result := Value >= Section.Limit
  else if Section.Condition = '<>' then
    Result := Value <> Section.Limit
  else
    Result := Value = Section.Limit;
end;

var
  { Patterns come again for cell after cell }
  CachedPattern: array[0..15] of string;
  CachedSections: array[0..15] of TFormatSections;
  NextCached: Integer = 0;

function SectionsOf(const Pattern: string): TFormatSections;
var
  I: Integer;
begin
  for I := 0 to High(CachedPattern) do
    if (CachedSections[I] <> nil) and (CachedPattern[I] = Pattern) then
      Exit(CachedSections[I]);
  Result := ReadSections(Pattern);
  CachedPattern[NextCached] := Pattern;
  CachedSections[NextCached] := Result;
  NextCached := (NextCached + 1) mod Length(CachedPattern);
end;

{ Finds the fill, and puts the text of a value where the pattern has a place for it }
procedure Finish(const Section: TFormatSection; var Output: TFormattedValue);
var
  I, At: Integer;
begin
  Output.HasColor := Section.HasColor;
  Output.Color := Section.Color;
  { Only what comes in front of the digits matters for the place }
  At := 1;
  for I := 0 to High(Section.Tokens) do
    if Section.Tokens[I].Kind = '*' then
    begin
      Output.FillAt := At;
      Output.FillWith := Section.Tokens[I].Text;
      Break;
    end
    else if Section.Tokens[I].Kind in ['t', '_'] then
      Inc(At, Length(Section.Tokens[I].Text))
    else
      Break;
end;

function FormatSheetValue(const Value: TSheetValue; const Pattern: string;
  Date1904: Boolean): TFormattedValue;
var
  Sections: TFormatSections;
  I, Count, Chosen: Integer;
  Number: Double;
  Minus: Boolean;
begin
  Result := Default(TFormattedValue);
  case Value.Kind of
    vkEmpty:
      Exit;
    vkError:
      begin
        Result.Text := Value.Text;
        Exit;
      end;
    vkLogical:
      begin
        Result.Text := 'FALSE';
        if Value.Num <> 0 then
          Result.Text := 'TRUE';
        Exit;
      end;
  end;
  if (Pattern = '') or SameText(Pattern, 'General') then
  begin
    if Value.Kind = vkText then
      Result.Text := Value.Text
    else
      Result.Text := GeneralText(Value.Num);
    Exit;
  end;
  Sections := SectionsOf(Pattern);
  Count := Length(Sections);
  if Value.Kind = vkText then
  begin
    { The fourth section is for text, or the last one that has an @ }
    Chosen := -1;
    if Count >= 4 then
      Chosen := 3
    else if Sections[Count - 1].IsText then
      Chosen := Count - 1;
    if Chosen < 0 then
    begin
      Result.Text := Value.Text;
      Exit;
    end;
    for I := 0 to High(Sections[Chosen].Tokens) do
      case Sections[Chosen].Tokens[I].Kind of
        '@': Result.Text := Result.Text + Value.Text;
        't', '_': Result.Text := Result.Text + Sections[Chosen].Tokens[I].Text;
      end;
    Finish(Sections[Chosen], Result);
    Exit;
  end;
  Number := Value.Num;
  if (Count > 3) or ((Count > 1) and Sections[Count - 1].IsText and
    not Sections[Count - 1].HasCondition) then
    Count := Min(Count, Max(1, Count - 1));
  Minus := Number < 0;
  Chosen := 0;
  if Sections[0].HasCondition or ((Count > 1) and Sections[1].HasCondition) then
  begin
    if Sections[0].HasCondition and Holds(Sections[0], Number) then
      Chosen := 0
    else if not Sections[0].HasCondition and (Number > 0) then
      Chosen := 0
    else if (Count > 1) and (not Sections[1].HasCondition or Holds(Sections[1], Number)) then
      Chosen := 1
    else
      Chosen := Count - 1;
    if (Chosen = 0) and not Sections[0].HasCondition then
      Minus := False;
    if Sections[Chosen].HasCondition and (Sections[Chosen].Condition[1] = '<') and
      (Sections[Chosen].Limit <= 0) then
      Minus := False;
  end
  else if (Number < 0) and (Count > 1) then
  begin
    Chosen := 1;
    Minus := False;
  end
  else if (Number = 0) and (Count > 2) then
    Chosen := 2;
  if Sections[Chosen].IsDate then
    Result.Text := DateText(Sections[Chosen], Number, Date1904)
  else if Sections[Chosen].IsText then
  begin
    for I := 0 to High(Sections[Chosen].Tokens) do
      case Sections[Chosen].Tokens[I].Kind of
        '@': Result.Text := Result.Text + GeneralText(Number);
        't', '_': Result.Text := Result.Text + Sections[Chosen].Tokens[I].Text;
      end;
  end
  else
  begin
    if Sections[Chosen].IsGeneral then
    begin
      for I := 0 to High(Sections[Chosen].Tokens) do
        case Sections[Chosen].Tokens[I].Kind of
          'G': Result.Text := Result.Text + GeneralText(Abs(Number));
          't', '_': Result.Text := Result.Text + Sections[Chosen].Tokens[I].Text;
          '%': Result.Text := Result.Text + '%';
        end;
    end
    else
      Result.Text := NumberText(Sections[Chosen], Number);
    if Minus then
    begin
      { A number that rounds to nothing has no sign }
      Minus := False;
      for I := 1 to Length(Result.Text) do
        Minus := Minus or (Result.Text[I] in ['1'..'9']);
      if Minus then
        Result.Text := '-' + Result.Text;
    end;
  end;
  Finish(Sections[Chosen], Result);
end;

function IsDatePattern(const Pattern: string): Boolean;
begin
  if (Pattern = '') or SameText(Pattern, 'General') then
    Exit(False);
  Result := SectionsOf(Pattern)[0].IsDate;
end;

function IsPercentPattern(const Pattern: string): Boolean;
var
  Tokens: TFormatTokens;
  I: Integer;
begin
  Result := False;
  if Pos('%', Pattern) = 0 then
    Exit;
  Tokens := SectionsOf(Pattern)[0].Tokens;
  for I := 0 to High(Tokens) do
    Result := Result or (Tokens[I].Kind = '%');
end;

function IsTextPattern(const Pattern: string): Boolean;
begin
  Result := Trim(Pattern) = '@';
end;

function WithDecimals(const Pattern: string; Change: Integer): string;
var
  At, LastDigit, Point: Integer;
  InText, InBrackets: Boolean;

  { Works on one section and leaves the position behind it }
  procedure Section(var From: Integer);
  begin
    LastDigit := 0;
    Point := 0;
    InText := False;
    InBrackets := False;
    At := From;
    while At <= Length(Result) do
    begin
      if InText then
        InText := Result[At] <> '"'
      else if InBrackets then
        InBrackets := Result[At] <> ']'
      else
        case Result[At] of
          '"': InText := True;
          '[': InBrackets := True;
          '\', '_', '*': Inc(At);
          ';': Break;
          'E', 'e', '/': if LastDigit > 0 then Break;
          '.': Point := At;
          '0', '#', '?': LastDigit := At;
        end;
      Inc(At);
    end;
    if LastDigit > 0 then
      if Change > 0 then
      begin
        if Point = 0 then
        begin
          Insert('.0', Result, LastDigit + 1);
          Inc(At, 2);
        end
        else
        begin
          Insert('0', Result, LastDigit + 1);
          Inc(At);
        end;
      end
      else if (Point > 0) and (LastDigit > Point) then
        if LastDigit = Point + 1 then
        begin
          Delete(Result, Point, 2);
          Dec(At, 2);
        end
        else
        begin
          Delete(Result, LastDigit, 1);
          Dec(At);
        end;
    while (At <= Length(Result)) and (Result[At] <> ';') do
      Inc(At);
    From := At + 1;
  end;

var
  From: Integer;
begin
  Result := Pattern;
  if (Pattern = '') or SameText(Pattern, 'General') then
  begin
    if Change > 0 then
      Exit('0.0');
    Exit('0');
  end;
  if IsDatePattern(Pattern) then
    Exit;
  From := 1;
  while From <= Length(Result) do
    Section(From);
end;

end.
