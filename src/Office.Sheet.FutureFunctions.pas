{ How files write functions that came after Excel 2007.

  A file holds _xlfn.XLOOKUP where people see XLOOKUP, and Excel shows #NAME? without that
  mark. The lists are those of future-functions.ts of the original engine. }
unit Office.Sheet.FutureFunctions;

{$mode delphi}{$H+}

interface

{ As people see it }
function FormulaFromFile(const Formula: string): string;
{ As files hold it }
function FormulaToFile(const Formula: string): string;
{ Whether the result can take more than one cell }
function SpillsFormula(const Formula: string): Boolean;

implementation

uses
  SysUtils;

const
  SheetFunctions: array[0..1] of string = (
    'FILTER', 'SORT');
  NewFunctions: array[0..163] of string = (
    'AGGREGATE', 'BETA.DIST', 'BETA.INV', 'BINOM.DIST', 'BINOM.INV', 'CEILING.PRECISE',
    'CHISQ.DIST', 'CHISQ.DIST.RT', 'CHISQ.INV', 'CHISQ.INV.RT', 'CHISQ.TEST',
    'CONFIDENCE.NORM', 'CONFIDENCE.T', 'COVARIANCE.P', 'COVARIANCE.S', 'ERF.PRECISE',
    'ERFC.PRECISE', 'EXPON.DIST', 'F.DIST', 'F.DIST.RT', 'F.INV', 'F.INV.RT', 'F.TEST',
    'FLOOR.PRECISE', 'GAMMA.DIST', 'GAMMA.INV', 'GAMMALN.PRECISE', 'HYPGEOM.DIST',
    'LOGNORM.DIST', 'LOGNORM.INV', 'MODE.MULT', 'MODE.SNGL', 'NEGBINOM.DIST',
    'NETWORKDAYS.INTL', 'NORM.DIST', 'NORM.INV', 'NORM.S.DIST', 'NORM.S.INV',
    'PERCENTILE.EXC', 'PERCENTILE.INC', 'PERCENTRANK.EXC', 'PERCENTRANK.INC',
    'POISSON.DIST', 'QUARTILE.EXC', 'QUARTILE.INC', 'RANK.AVG', 'RANK.EQ', 'STDEV.P',
    'STDEV.S', 'T.DIST', 'T.DIST.2T', 'T.DIST.RT', 'T.INV', 'T.INV.2T', 'T.TEST', 'VAR.P',
    'VAR.S', 'WEIBULL.DIST', 'WORKDAY.INTL', 'Z.TEST', 'ACOT', 'ACOTH', 'ARABIC', 'BASE',
    'BINOM.DIST.RANGE', 'BITAND', 'BITLSHIFT', 'BITOR', 'BITRSHIFT', 'BITXOR',
    'CEILING.MATH', 'COMBINA', 'COT', 'COTH', 'CSC', 'CSCH', 'DAYS', 'DECIMAL', 'ENCODEURL',
    'FILTERXML', 'FLOOR.MATH', 'FORMULATEXT', 'GAMMA', 'GAUSS', 'IFNA', 'IMCOSH', 'IMCOT',
    'IMCSC', 'IMCSCH', 'IMSEC', 'IMSECH', 'IMSINH', 'IMTAN', 'ISFORMULA', 'ISO.CEILING',
    'ISOWEEKNUM', 'MUNIT', 'NUMBERVALUE', 'PDURATION', 'PERMUTATIONA', 'PHI', 'RRI', 'SEC',
    'SECH', 'SHEET', 'SHEETS', 'SKEW.P', 'UNICHAR', 'UNICODE', 'WEBSERVICE', 'XOR',
    'CONCAT', 'FORECAST.ETS', 'FORECAST.ETS.CONFINT', 'FORECAST.ETS.SEASONALITY',
    'FORECAST.ETS.STAT', 'FORECAST.LINEAR', 'IFS', 'MAXIFS', 'MINIFS', 'SWITCH', 'TEXTJOIN',
    'BYCOL', 'BYROW', 'CHOOSECOLS', 'CHOOSEROWS', 'DROP', 'EXPAND', 'GROUPBY', 'HSTACK',
    'IMAGE', 'ISOMITTED', 'LAMBDA', 'LET', 'MAKEARRAY', 'MAP', 'PERCENTOF', 'PIVOTBY',
    'RANDARRAY', 'REDUCE', 'REGEXEXTRACT', 'REGEXREPLACE', 'REGEXTEST', 'SCAN', 'SEQUENCE',
    'SORTBY', 'STOCKHISTORY', 'TAKE', 'TEXTAFTER', 'TEXTBEFORE', 'TEXTSPLIT', 'TOCOL',
    'TOROW', 'TRIMRANGE', 'UNIQUE', 'VSTACK', 'WRAPCOLS', 'WRAPROWS', 'XLOOKUP', 'XMATCH',
    'ARRAYTOTEXT', 'VALUETOTEXT', 'SINGLE', 'ANCHORARRAY');
  SpillFunctions: array[0..26] of string = (
    'BYCOL', 'BYROW', 'CHOOSECOLS', 'CHOOSEROWS', 'DROP', 'EXPAND', 'FILTER', 'GROUPBY',
    'HSTACK', 'MAKEARRAY', 'MAP', 'PIVOTBY', 'RANDARRAY', 'REGEXEXTRACT', 'SCAN',
    'SEQUENCE', 'SORT', 'SORTBY', 'TAKE', 'TEXTSPLIT', 'TOCOL', 'TOROW', 'TRIMRANGE',
    'UNIQUE', 'VSTACK', 'WRAPCOLS', 'WRAPROWS');

type
  TCallName = record
    Start, Finish: Integer;
  end;

function IsIn(const Name: string; const List: array of string): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(List) do
    if List[I] = Name then
      Exit(True);
  Result := False;
end;

function IsNameLetter(C: Char): Boolean;
begin
  Result := C in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.', '\', '$', #128..#255];
end;

{ Behind the quote that ends the text, or behind the bracket that closes this one }
function BehindQuoted(const Formula: string; At: Integer): Integer;
var
  Quote: Char;
  Depth: Integer;
begin
  Quote := Formula[At];
  if Quote = '[' then
  begin
    Depth := 0;
    repeat
      if Formula[At] = '[' then
        Inc(Depth)
      else if Formula[At] = ']' then
        Dec(Depth);
      Inc(At);
    until (Depth = 0) or (At > Length(Formula));
    Exit(At);
  end;
  repeat
    Inc(At);
    if (At <= Length(Formula)) and (Formula[At] = Quote) then
    begin
      if (At < Length(Formula)) and (Formula[At + 1] = Quote) then
        Inc(At)
      else
        Exit(At + 1);
    end;
  until At > Length(Formula);
  Result := At;
end;

{ The next word outside of quotes and brackets. IsCall when a bracket opens behind it. }
function NextWord(const Formula: string; At: Integer; out Word: TCallName;
  out IsCall: Boolean): Boolean;
var
  After: Integer;
begin
  while At <= Length(Formula) do
  begin
    if Formula[At] in ['"', '''', '['] then
      At := BehindQuoted(Formula, At)
    else if IsNameLetter(Formula[At]) then
    begin
      Word.Start := At;
      while (At <= Length(Formula)) and IsNameLetter(Formula[At]) do
        Inc(At);
      Word.Finish := At;
      After := At;
      while (After <= Length(Formula)) and (Formula[After] in [' ', #9, #10, #13]) do
        Inc(After);
      IsCall := (After <= Length(Formula)) and (Formula[After] = '(');
      Exit(True);
    end
    else
      Inc(At);
  end;
  Result := False;
end;

function PlainName(const Name: string): string;
begin
  Result := UpperCase(Name);
  if Copy(Result, 1, 6) = '_XLFN.' then
    Delete(Result, 1, 6);
  if Copy(Result, 1, 6) = '_XLWS.' then
    Delete(Result, 1, 6);
end;

function FormulaFromFile(const Formula: string): string;
var
  Word: TCallName;
  At, Mark: Integer;
  IsCall: Boolean;
  Name, Upper: string;
begin
  if Pos('_xl', Formula) = 0 then
    Exit(Formula);
  Result := '';
  At := 1;
  while NextWord(Formula, At, Word, IsCall) do
  begin
    Result := Result + Copy(Formula, At, Word.Start - At);
    Name := Copy(Formula, Word.Start, Word.Finish - Word.Start);
    repeat
      Upper := UpperCase(Copy(Name, 1, 6));
      Mark := 0;
      if (Upper = '_XLFN.') or (Upper = '_XLWS.') or (Upper = '_XLPM.') then
        Mark := 6;
      Delete(Name, 1, Mark);
    until Mark = 0;
    Result := Result + Name;
    At := Word.Finish;
  end;
  Result := Result + Copy(Formula, At, MaxInt);
end;

{ LET and LAMBDA give names to values, and files mark these names too }
function WithMarkedParameters(const Formula: string): string;
var
  Word, Inner: TCallName;
  At, Open, Close, Depth, ArgStart, Index, Step, I: Integer;
  IsCall: Boolean;
  Name, Argument, Body: string;
  Names: array of string;
  Commas: array of Integer;
begin
  Result := Formula;
  At := 1;
  while NextWord(Result, At, Word, IsCall) do
  begin
    At := Word.Finish;
    Name := PlainName(Copy(Result, Word.Start, Word.Finish - Word.Start));
    if not IsCall or ((Name <> 'LET') and (Name <> 'LAMBDA')) then
      Continue;
    Open := Pos('(', Result, Word.Finish);
    Depth := 0;
    Commas := nil;
    Close := Open;
    while Close <= Length(Result) do
    begin
      if Result[Close] in ['"', '''', '['] then
      begin
        Close := BehindQuoted(Result, Close);
        Continue;
      end;
      if Result[Close] in ['(', '{'] then
        Inc(Depth)
      else if Result[Close] in [')', '}'] then
        Dec(Depth)
      else if (Result[Close] = ',') and (Depth = 1) then
      begin
        SetLength(Commas, Length(Commas) + 1);
        Commas[High(Commas)] := Close;
      end;
      if Depth = 0 then
        Break;
      Inc(Close);
    end;
    if (Close > Length(Result)) or (Commas = nil) then
      Continue;
    Step := 1;
    if Name = 'LET' then
      Step := 2;
    Names := nil;
    Index := 0;
    while Index <= High(Commas) do
    begin
      ArgStart := Open + 1;
      if Index > 0 then
        ArgStart := Commas[Index - 1] + 1;
      Argument := Trim(Copy(Result, ArgStart, Commas[Index] - ArgStart));
      if UpperCase(Copy(Argument, 1, 6)) = '_XLPM.' then
        Delete(Argument, 1, 6);
      if (Argument <> '') and not (Argument[1] in ['0'..'9', '$', '\', '.']) then
      begin
        I := 1;
        while (I <= Length(Argument)) and IsNameLetter(Argument[I]) do
          Inc(I);
        if I > Length(Argument) then
        begin
          SetLength(Names, Length(Names) + 1);
          Names[High(Names)] := LowerCase(Argument);
        end;
      end;
      Inc(Index, Step);
    end;
    Body := '';
    ArgStart := Open + 1;
    while NextWord(Result, ArgStart, Inner, IsCall) and (Inner.Start < Close) do
    begin
      Body := Body + Copy(Result, ArgStart, Inner.Start - ArgStart);
      Argument := Copy(Result, Inner.Start, Inner.Finish - Inner.Start);
      if IsIn(LowerCase(Argument), Names) and ((Inner.Finish > Length(Result)) or
        (Result[Inner.Finish] <> '!')) and not (Result[Inner.Start - 1] in ['!', '''']) then
        Argument := '_xlpm.' + Argument;
      Body := Body + Argument;
      ArgStart := Inner.Finish;
    end;
    Body := Body + Copy(Result, ArgStart, Close - ArgStart);
    Result := Copy(Result, 1, Open) + Body + Copy(Result, Close, MaxInt);
    At := Open + 1;
  end;
end;

function FormulaToFile(const Formula: string): string;
var
  Word: TCallName;
  At: Integer;
  IsCall: Boolean;
  Name, Plain: string;
begin
  Result := '';
  At := 1;
  while NextWord(Formula, At, Word, IsCall) do
  begin
    Result := Result + Copy(Formula, At, Word.Start - At);
    Name := Copy(Formula, Word.Start, Word.Finish - Word.Start);
    Plain := PlainName(Name);
    if IsCall and (UpperCase(Name) = Plain) then
      if IsIn(Plain, SheetFunctions) then
        Name := '_xlfn._xlws.' + Plain
      else if IsIn(Plain, NewFunctions) then
        Name := '_xlfn.' + Plain;
    Result := Result + Name;
    At := Word.Finish;
  end;
  Result := WithMarkedParameters(Result + Copy(Formula, At, MaxInt));
end;

function SpillsFormula(const Formula: string): Boolean;
var
  Word: TCallName;
  At: Integer;
  IsCall: Boolean;
begin
  At := 1;
  while NextWord(Formula, At, Word, IsCall) do
  begin
    if IsCall and IsIn(PlainName(Copy(Formula, Word.Start, Word.Finish - Word.Start)),
      SpillFunctions) then
      Exit(True);
    At := Word.Finish;
  end;
  Result := False;
end;

end.
