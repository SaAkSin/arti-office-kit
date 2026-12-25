{ The values of cells. }
unit Office.Sheet.Types;

{$mode delphi}{$H+}

interface

type
  TValueKind = (vkEmpty, vkNumber, vkText, vkLogical, vkError);

  TSheetValue = record
    Kind: TValueKind;
    { 0 or 1 for vkLogical }
    Num: Double;
    { The name of the error for vkError }
    Text: string;
  end;
  TSheetValues = array of TSheetValue;

const
  ErrNull = '#NULL!';
  ErrDiv = '#DIV/0!';
  ErrValue = '#VALUE!';
  ErrRef = '#REF!';
  ErrName = '#NAME?';
  ErrNum = '#NUM!';
  ErrNA = '#N/A';

{ Letters of all languages. What the system has for this knows only those of its own language,
  and none but the English ones in a program that is started from the Finder. }
function SheetLowerCase(const Text: UnicodeString): UnicodeString;
function SheetUpperCase(const Text: UnicodeString): UnicodeString;

function EmptyValue: TSheetValue;
function NumberValue(Value: Double): TSheetValue;
function TextValue(const Value: string): TSheetValue;
function LogicalValue(Value: Boolean): TSheetValue;
function ErrorValue(const Name: string): TSheetValue;
function SameValue(const A, B: TSheetValue): Boolean;
function IsErrorName(const Text: string): Boolean;

{ Dates are days from the end of 1899, with the 29th of February 1900 that never was }
function SerialOfDate(Year, Month, Day: Integer; Date1904: Boolean = False): Double;
procedure DateOfSerial(Serial: Double; Date1904: Boolean; out Year, Month, Day: Integer);
{ 1 for Sunday }
function WeekdayOfSerial(Serial: Double; Date1904: Boolean): Integer;

implementation

uses
  Character, SysUtils, Math;

function SheetLowerCase(const Text: UnicodeString): UnicodeString;
begin
  Result := TCharacter.ToLower(Text);
end;

function SheetUpperCase(const Text: UnicodeString): UnicodeString;
begin
  Result := TCharacter.ToUpper(Text);
end;

function EmptyValue: TSheetValue;
begin
  Result.Kind := vkEmpty;
  Result.Num := 0;
  Result.Text := '';
end;

function NumberValue(Value: Double): TSheetValue;
begin
  if IsNan(Value) or IsInfinite(Value) then
    Exit(ErrorValue(ErrNum));
  Result.Kind := vkNumber;
  { There is no -0 in a sheet }
  Result.Num := Value + 0.0;
  if Value = 0 then
    Result.Num := 0;
  Result.Text := '';
end;

function TextValue(const Value: string): TSheetValue;
begin
  Result.Kind := vkText;
  Result.Num := 0;
  Result.Text := Value;
end;

function LogicalValue(Value: Boolean): TSheetValue;
begin
  Result.Kind := vkLogical;
  Result.Num := Ord(Value);
  Result.Text := '';
end;

function ErrorValue(const Name: string): TSheetValue;
begin
  Result.Kind := vkError;
  Result.Num := 0;
  Result.Text := Name;
end;

function SameValue(const A, B: TSheetValue): Boolean;
begin
  Result := (A.Kind = B.Kind) and (A.Num = B.Num) and (A.Text = B.Text);
end;

function IsErrorName(const Text: string): Boolean;
begin
  Result := (Text = ErrNull) or (Text = ErrDiv) or (Text = ErrValue) or (Text = ErrRef) or
    (Text = ErrName) or (Text = ErrNum) or (Text = ErrNA) or (Text = '#SPILL!') or
    (Text = '#CALC!') or (Text = '#GETTING_DATA');
end;

{ Days from the 1st of January 1970 in the calendar of today }
function DaysOfDate(Year, Month, Day: Integer): Int64;
var
  Era, YearOfEra, DayOfYear: Int64;
begin
  if Month <= 2 then
    Dec(Year);
  Era := Floor(Year / 400);
  YearOfEra := Year - Era * 400;
  DayOfYear := (153 * ((Month + 9) mod 12) + 2) div 5 + Day - 1;
  Result := Era * 146097 + YearOfEra * 365 + YearOfEra div 4 - YearOfEra div 100 + DayOfYear -
    719468;
end;

function SerialOfDate(Year, Month, Day: Integer; Date1904: Boolean): Double;
var
  Months: Integer;
begin
  { Months and days may be outside of the year, as DATE allows }
  Months := Year * 12 + Month - 1;
  Year := Floor(Months / 12);
  Month := Months - Year * 12 + 1;
  Result := DaysOfDate(Year, Month, 1) + Day - 1 + 25569;
  if Date1904 then
    Result := Result - 1462
  else if Result < 61 then
    Result := Result - 1;
end;

procedure DateOfSerial(Serial: Double; Date1904: Boolean; out Year, Month, Day: Integer);
var
  Days, Era, DayOfEra, YearOfEra, DayOfYear, Shifted: Int64;
begin
  Days := Floor(Serial);
  if Date1904 then
    Inc(Days, 1462)
  else
  begin
    if Days = 60 then
    begin
      Year := 1900;
      Month := 2;
      Day := 29;
      Exit;
    end;
    if Days = 0 then
    begin
      Year := 1900;
      Month := 1;
      Day := 0;
      Exit;
    end;
    if Days < 60 then
      Inc(Days);
  end;
  Days := Days - 25569 + 719468;
  Era := Floor(Days / 146097);
  DayOfEra := Days - Era * 146097;
  YearOfEra := (DayOfEra - DayOfEra div 1460 + DayOfEra div 36524 - DayOfEra div 146096) div 365;
  DayOfYear := DayOfEra - (365 * YearOfEra + YearOfEra div 4 - YearOfEra div 100);
  Shifted := (5 * DayOfYear + 2) div 153;
  Day := DayOfYear - (153 * Shifted + 2) div 5 + 1;
  if Shifted < 10 then
    Month := Shifted + 3
  else
    Month := Shifted - 9;
  Year := YearOfEra + Era * 400;
  if Month <= 2 then
    Inc(Year);
end;

function WeekdayOfSerial(Serial: Double; Date1904: Boolean): Integer;
var
  Days: Int64;
begin
  Days := Floor(Serial);
  if Date1904 then
    Inc(Days, 1462);
  Result := ((Days - 1) mod 7 + 7) mod 7 + 1;
end;

end.
