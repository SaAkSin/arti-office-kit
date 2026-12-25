{ Addresses of cells, and what happens to them in formulas when rows and columns move.

  The rules are those of xlsx-structure.ts of the original engine: $ does not hold a
  reference when lines are inserted, text in quotes is never touched, and references that
  name a sheet only move with that sheet. One rule differs. Where every cell of a reference
  is removed, the original refuses to save; here the reference becomes #REF!, as in Excel. }
unit Office.Sheet.Refs;

{$mode delphi}{$H+}

interface

const
  MaxSheetRows = 1048576;
  MaxSheetColumns = 16384;

type
  TSheetAxis = (saRow, saColumn);

  { Rows and columns count from 0, and the ends belong to the area }
  TCellArea = record
    Row, Column, LastRow, LastColumn: Integer;
    function Contains(ARow, AColumn: Integer): Boolean;
    function Overlaps(const Other: TCellArea): Boolean;
    function IsCell: Boolean;
  end;
  TCellAreas = array of TCellArea;

  { Lines that are put in (Count > 0) or taken out (Count < 0) from Index on }
  TLineShift = record
    Axis: TSheetAxis;
    Index, Count: Integer;
  end;

function CellArea(Row, Column, LastRow, LastColumn: Integer): TCellArea;
{ The same with the corners in order }
function AreaBetween(Row1, Column1, Row2, Column2: Integer): TCellArea;
function SameArea(const A, B: TCellArea): Boolean;
function LineShift(Axis: TSheetAxis; Index, Count: Integer): TLineShift;

{ A, Z, AA }
function ColumnName(Column: Integer): string;
{ -1 when this is no name of a column }
function ColumnOfName(const Name: string): Integer;
function CellName(Row, Column: Integer): string;
{ A1:B2, or A1 for one cell }
function AreaName(const Area: TCellArea): string;
{ Accepts $ }
function ParseCell(const Text: string; out Row, Column: Integer): Boolean;
{ A1, A1:B2, A:B and 1:2 }
function ParseArea(const Text: string; out Area: TCellArea): Boolean;
{ A list with blanks between }
function ParseAreas(const Text: string): TCellAreas;

{ False when the place is taken out }
function MovePosition(var Position: Integer; const Shift: TLineShift): Boolean;
function MoveSpan(var First, Last: Integer; const Shift: TLineShift): Boolean;
function MoveArea(var Area: TCellArea; const Shift: TLineShift): Boolean;

{ The references to the sheet follow the lines. OnSheet: the formula is on that sheet, so
  references that name no sheet are meant too. }
function ShiftFormula(const Formula, SheetName: string; const Shift: TLineShift;
  OnSheet: Boolean): string;
{ What a formula becomes when it is copied to another cell }
function MoveFormula(const Formula: string; Rows, Columns: Integer): string; overload;
{ The same. Fits is False when a reference left the sheet and became #REF!. }
function MoveFormula(const Formula: string; Rows, Columns: Integer; out Fits: Boolean): string;
  overload;
{ What a formula becomes when the cells of an area move, by so many rows and columns, to a sheet
  that may be another one. The formula itself was on the sheet Home, and is on NewHome now. }
function FollowCells(const Formula, Home, NewHome, FromSheet, ToSheet: string;
  const Area: TCellArea; Rows, Columns: Integer): string;
function RenameSheetInFormula(const Formula, OldName, NewName: string): string;
{ Everything on the sheet becomes #REF!, as when the sheet is deleted }
function DropSheetInFormula(const Formula, SheetName: string): string;
function FormulaNamesSheet(const Formula, SheetName: string): Boolean;
{ Quotes the name where a formula needs it }
function SheetQualifier(const Name: string): string;
{ 'It''s' -> It's }
function UnquoteSheet(const Name: string): string;
function SameSheetName(const A, B: string): Boolean;
{ An empty text when the name can be used }
function SheetNameProblem(const Name: string): string;

implementation

uses
  Office.Sheet.Types, SysUtils;

{ TCellArea }

function TCellArea.Contains(ARow, AColumn: Integer): Boolean;
begin
  Result := (ARow >= Row) and (ARow <= LastRow) and (AColumn >= Column) and
    (AColumn <= LastColumn);
end;

function TCellArea.Overlaps(const Other: TCellArea): Boolean;
begin
  Result := (Row <= Other.LastRow) and (Other.Row <= LastRow) and
    (Column <= Other.LastColumn) and (Other.Column <= LastColumn);
end;

function TCellArea.IsCell: Boolean;
begin
  Result := (Row = LastRow) and (Column = LastColumn);
end;

function CellArea(Row, Column, LastRow, LastColumn: Integer): TCellArea;
begin
  Result.Row := Row;
  Result.Column := Column;
  Result.LastRow := LastRow;
  Result.LastColumn := LastColumn;
end;

function AreaBetween(Row1, Column1, Row2, Column2: Integer): TCellArea;
begin
  Result := CellArea(Row1, Column1, Row2, Column2);
  if Row2 < Row1 then
  begin
    Result.Row := Row2;
    Result.LastRow := Row1;
  end;
  if Column2 < Column1 then
  begin
    Result.Column := Column2;
    Result.LastColumn := Column1;
  end;
end;

function SameArea(const A, B: TCellArea): Boolean;
begin
  Result := (A.Row = B.Row) and (A.Column = B.Column) and (A.LastRow = B.LastRow) and
    (A.LastColumn = B.LastColumn);
end;

function LineShift(Axis: TSheetAxis; Index, Count: Integer): TLineShift;
begin
  Result.Axis := Axis;
  Result.Index := Index;
  Result.Count := Count;
end;

{ Names }

function ColumnName(Column: Integer): string;
begin
  Result := '';
  Inc(Column);
  while Column > 0 do
  begin
    Dec(Column);
    Result := Chr(Ord('A') + Column mod 26) + Result;
    Column := Column div 26;
  end;
end;

function ColumnOfName(const Name: string): Integer;
var
  I: Integer;
begin
  Result := 0;
  if (Name = '') or (Length(Name) > 3) then
    Exit(-1);
  for I := 1 to Length(Name) do
    if UpCase(Name[I]) in ['A'..'Z'] then
      Result := Result * 26 + Ord(UpCase(Name[I])) - Ord('A') + 1
    else
      Exit(-1);
  Dec(Result);
end;

function CellName(Row, Column: Integer): string;
begin
  Result := ColumnName(Column) + IntToStr(Row + 1);
end;

function AreaName(const Area: TCellArea): string;
begin
  Result := CellName(Area.Row, Area.Column);
  if not Area.IsCell then
    Result := Result + ':' + CellName(Area.LastRow, Area.LastColumn);
end;

type
  { Half of a reference: $A$1, $A or $1 }
  TRefPart = record
    { -1 when it is not there }
    Row, Column: Integer;
    RowFixed, ColumnFixed: Boolean;
  end;

  TToken = record
    { The letter in front of it is not part of it }
    Start, Finish: Integer;
    { As written, quotes included and without the ! }
    Sheet: string;
    Parts: array[0..1] of TRefPart;
    Count: Integer;
  end;

function IsNameLetter(C: Char): Boolean;
begin
  Result := C in ['A'..'Z', 'a'..'z', '0'..'9', '_', #128..#255];
end;

{ Reads $A$1, $A or $1 at this place }
function ReadPart(const Text: string; var At: Integer; out Part: TRefPart): Boolean;
var
  Dollar: Boolean;
  Count, Value: Integer;
begin
  Part.Row := -1;
  Part.Column := -1;
  Part.RowFixed := False;
  Part.ColumnFixed := False;
  Dollar := (At <= Length(Text)) and (Text[At] = '$');
  if Dollar then
    Inc(At);
  Count := 0;
  Value := 0;
  while (At <= Length(Text)) and (Text[At] in ['A'..'Z']) do
  begin
    Inc(Count);
    if Count > 3 then
      Exit(False);
    Value := Value * 26 + Ord(Text[At]) - Ord('A') + 1;
    Inc(At);
  end;
  if Count > 0 then
  begin
    Part.Column := Value - 1;
    Part.ColumnFixed := Dollar;
    if (At > Length(Text)) or not (Text[At] in ['$', '0'..'9']) then
      Exit(True);
    Dollar := Text[At] = '$';
    if Dollar then
      Inc(At);
  end;
  Count := 0;
  Value := 0;
  while (At <= Length(Text)) and (Text[At] in ['0'..'9']) do
  begin
    Inc(Count);
    if Count > 9 then
      Exit(False);
    Value := Value * 10 + Ord(Text[At]) - Ord('0');
    Inc(At);
  end;
  Result := Count > 0;
  Part.Row := Value - 1;
  Part.RowFixed := Dollar;
end;

{ Whether a reference can end here }
function CanEnd(const Text: string; At: Integer): Boolean;
begin
  Result := (At > Length(Text)) or not (IsNameLetter(Text[At]) or (Text[At] = '('));
end;

{ Reads a reference with its sheet. It starts exactly at this place. }
function ReadToken(const Text: string; At: Integer; out Token: TToken): Boolean;
var
  Next, AfterFirst: Integer;
  First, Second: TRefPart;
begin
  Result := False;
  Token.Start := At;
  Token.Sheet := '';
  Next := At;
  if At > Length(Text) then
    Exit;
  if Text[At] = '''' then
  begin
    Inc(Next);
    while Next <= Length(Text) do
    begin
      if Text[Next] = '''' then
      begin
        if (Next < Length(Text)) and (Text[Next + 1] = '''') then
          Inc(Next)
        else
          Break;
      end;
      Inc(Next);
    end;
    if (Next >= Length(Text)) or (Text[Next + 1] <> '!') or (Next = At + 1) then
      Exit;
    Token.Sheet := Copy(Text, At, Next - At + 1);
    At := Next + 2;
  end
  else if IsNameLetter(Text[At]) and not (Text[At] in ['0'..'9']) then
  begin
    while (Next <= Length(Text)) and (IsNameLetter(Text[Next]) or (Text[Next] = '.')) do
      Inc(Next);
    if (Next <= Length(Text)) and (Text[Next] = '!') then
    begin
      Token.Sheet := Copy(Text, At, Next - At);
      At := Next + 1;
    end;
  end;
  if not ReadPart(Text, At, First) then
    Exit;
  AfterFirst := At;
  Token.Parts[0] := First;
  if (At <= Length(Text)) and (Text[At] = ':') then
  begin
    Inc(At);
    if ReadPart(Text, At, Second) and ((First.Row >= 0) = (Second.Row >= 0)) and
      ((First.Column >= 0) = (Second.Column >= 0)) and CanEnd(Text, At) then
    begin
      Token.Parts[1] := Second;
      Token.Count := 2;
      Token.Finish := At;
      Exit(True);
    end;
  end;
  { A column or a row alone is no reference }
  Token.Count := 1;
  Token.Finish := AfterFirst;
  Result := (First.Row >= 0) and (First.Column >= 0) and CanEnd(Text, AfterFirst);
end;

{ The next reference from At on, outside of quotes and of the brackets of tables }
function NextToken(const Text: string; At: Integer; out Token: TToken): Boolean;
var
  Depth: Integer;
begin
  while At <= Length(Text) do
  begin
    if Text[At] = '"' then
    begin
      repeat
        Inc(At);
      until (At > Length(Text)) or (Text[At] = '"');
      Inc(At);
      Continue;
    end;
    { Table1[Q1] names a column. [1]Sheet1!A1 is another file, and has no name before it. }
    if (Text[At] = '[') and (At > 1) and IsNameLetter(Text[At - 1]) then
    begin
      Depth := 0;
      repeat
        if Text[At] = '[' then
          Inc(Depth)
        else if Text[At] = ']' then
          Dec(Depth);
        Inc(At);
      until (At > Length(Text)) or (Depth = 0);
      Continue;
    end;
    if ((At = 1) or not (IsNameLetter(Text[At - 1]) or
      (Text[At - 1] in ['.', '$', '''', '!', ':']))) and ReadToken(Text, At, Token) then
      Exit(True);
    { The rest of a sheet in quotes is not a place to look }
    if (Text[At] = '''') then
    begin
      repeat
        Inc(At);
      until (At > Length(Text)) or (Text[At] = '''');
    end;
    Inc(At);
  end;
  Result := False;
end;

function PartText(const Part: TRefPart): string;
begin
  Result := '';
  if Part.Column >= 0 then
  begin
    if Part.ColumnFixed then
      Result := '$';
    Result := Result + ColumnName(Part.Column);
  end;
  if Part.Row >= 0 then
  begin
    if Part.RowFixed then
      Result := Result + '$';
    Result := Result + IntToStr(Part.Row + 1);
  end;
end;

function TokenText(const Token: TToken): string;
begin
  Result := PartText(Token.Parts[0]);
  if Token.Count = 2 then
    Result := Result + ':' + PartText(Token.Parts[1]);
  if Token.Sheet <> '' then
    Result := Token.Sheet + '!' + Result;
end;

function BrokenText(const Token: TToken): string;
begin
  Result := '#REF!';
  if Token.Sheet <> '' then
    Result := Token.Sheet + '!' + Result;
end;

function ParseCell(const Text: string; out Row, Column: Integer): Boolean;
var
  At: Integer;
  Part: TRefPart;
begin
  At := 1;
  Result := ReadPart(UpperCase(Text), At, Part) and (At > Length(Text)) and (Part.Row >= 0) and
    (Part.Column >= 0) and (Part.Row < MaxSheetRows) and (Part.Column < MaxSheetColumns);
  Row := Part.Row;
  Column := Part.Column;
end;

function ParseArea(const Text: string; out Area: TCellArea): Boolean;
var
  At: Integer;
  Upper: string;
  First, Second: TRefPart;
begin
  Upper := UpperCase(Trim(Text));
  At := 1;
  Area := CellArea(0, 0, 0, 0);
  if not ReadPart(Upper, At, First) then
    Exit(False);
  Second := First;
  if (At <= Length(Upper)) and (Upper[At] = ':') then
  begin
    Inc(At);
    if not ReadPart(Upper, At, Second) then
      Exit(False);
  end
  else if (First.Row < 0) or (First.Column < 0) then
    Exit(False);
  if (At <= Length(Upper)) or ((First.Row < 0) <> (Second.Row < 0)) or
    ((First.Column < 0) <> (Second.Column < 0)) then
    Exit(False);
  if First.Row < 0 then
  begin
    First.Row := 0;
    Second.Row := MaxSheetRows - 1;
  end;
  if First.Column < 0 then
  begin
    First.Column := 0;
    Second.Column := MaxSheetColumns - 1;
  end;
  Area := AreaBetween(First.Row, First.Column, Second.Row, Second.Column);
  Result := (Area.LastRow < MaxSheetRows) and (Area.LastColumn < MaxSheetColumns);
end;

function ParseAreas(const Text: string): TCellAreas;
var
  At, Start: Integer;
  Area: TCellArea;
begin
  Result := nil;
  Start := 1;
  for At := 1 to Length(Text) + 1 do
    if (At > Length(Text)) or (Text[At] in [' ', #9, #10, #13]) then
    begin
      if ParseArea(Copy(Text, Start, At - Start), Area) then
      begin
        SetLength(Result, Length(Result) + 1);
        Result[High(Result)] := Area;
      end;
      Start := At + 1;
    end;
end;

{ Moving }

function MovePosition(var Position: Integer; const Shift: TLineShift): Boolean;
begin
  Result := True;
  if Position < Shift.Index then
    Exit;
  if (Shift.Count < 0) and (Position < Shift.Index - Shift.Count) then
    Exit(False);
  Inc(Position, Shift.Count);
end;

function MoveSpan(var First, Last: Integer; const Shift: TLineShift): Boolean;
var
  LastGone: Integer;
begin
  Result := True;
  if Shift.Count >= 0 then
  begin
    MovePosition(First, Shift);
    MovePosition(Last, Shift);
    Exit;
  end;
  LastGone := Shift.Index - Shift.Count - 1;
  if (First >= Shift.Index) and (Last <= LastGone) then
    Exit(False);
  if First > LastGone then
    Inc(First, Shift.Count)
  else if First >= Shift.Index then
    First := Shift.Index;
  if Last > LastGone then
    Inc(Last, Shift.Count)
  else if Last >= Shift.Index then
    Last := Shift.Index - 1;
  Result := Last >= First;
end;

function MoveArea(var Area: TCellArea; const Shift: TLineShift): Boolean;
begin
  if Shift.Axis = saRow then
    Result := MoveSpan(Area.Row, Area.LastRow, Shift)
  else
    Result := MoveSpan(Area.Column, Area.LastColumn, Shift);
end;

function MoveToken(var Token: TToken; const Shift: TLineShift): Boolean;
var
  Limit: Integer;
begin
  Result := True;
  if Shift.Axis = saRow then
  begin
    if Token.Parts[0].Row < 0 then
      Exit;
    Limit := MaxSheetRows;
    if Token.Count = 1 then
      Result := MovePosition(Token.Parts[0].Row, Shift)
    else
    begin
      Result := MoveSpan(Token.Parts[0].Row, Token.Parts[1].Row, Shift);
      { What reaches to the last row still does }
      if Token.Parts[1].Row >= Limit then
        Token.Parts[1].Row := Limit - 1;
    end;
    Result := Result and (Token.Parts[0].Row < Limit);
  end
  else
  begin
    if Token.Parts[0].Column < 0 then
      Exit;
    Limit := MaxSheetColumns;
    if Token.Count = 1 then
      Result := MovePosition(Token.Parts[0].Column, Shift)
    else
    begin
      Result := MoveSpan(Token.Parts[0].Column, Token.Parts[1].Column, Shift);
      if Token.Parts[1].Column >= Limit then
        Token.Parts[1].Column := Limit - 1;
    end;
    Result := Result and (Token.Parts[0].Column < Limit);
  end;
end;

function ShiftFormula(const Formula, SheetName: string; const Shift: TLineShift;
  OnSheet: Boolean): string;
var
  Token: TToken;
  At: Integer;
  Output: string;
begin
  Output := '';
  At := 1;
  while NextToken(Formula, At, Token) do
  begin
    Output := Output + Copy(Formula, At, Token.Start - At);
    if ((Token.Sheet = '') and not OnSheet) or
      ((Token.Sheet <> '') and not SameSheetName(UnquoteSheet(Token.Sheet), SheetName)) then
      Output := Output + Copy(Formula, Token.Start, Token.Finish - Token.Start)
    else if MoveToken(Token, Shift) then
      Output := Output + TokenText(Token)
    else
      Output := Output + BrokenText(Token);
    At := Token.Finish;
  end;
  if At = 1 then
    Exit(Formula);
  Result := Output + Copy(Formula, At, MaxInt);
end;

function MoveFormula(const Formula: string; Rows, Columns: Integer; out Fits: Boolean): string;
var
  Token: TToken;
  At, I: Integer;
  Good: Boolean;
begin
  Fits := True;
  if (Rows = 0) and (Columns = 0) then
    Exit(Formula);
  Result := '';
  At := 1;
  while NextToken(Formula, At, Token) do
  begin
    Good := True;
    for I := 0 to Token.Count - 1 do
      with Token.Parts[I] do
      begin
        if (Row >= 0) and not RowFixed then
        begin
          Inc(Row, Rows);
          Good := Good and (Row >= 0) and (Row < MaxSheetRows);
        end;
        if (Column >= 0) and not ColumnFixed then
        begin
          Inc(Column, Columns);
          Good := Good and (Column >= 0) and (Column < MaxSheetColumns);
        end;
      end;
    Result := Result + Copy(Formula, At, Token.Start - At);
    if Good then
      Result := Result + TokenText(Token)
    else
    begin
      Result := Result + BrokenText(Token);
      Fits := False;
    end;
    At := Token.Finish;
  end;
  Result := Result + Copy(Formula, At, MaxInt);
end;

function MoveFormula(const Formula: string; Rows, Columns: Integer): string;
var
  Fits: Boolean;
begin
  Result := MoveFormula(Formula, Rows, Columns, Fits);
end;

function FollowCells(const Formula, Home, NewHome, FromSheet, ToSheet: string;
  const Area: TCellArea; Rows, Columns: Integer): string;
var
  Token: TToken;
  At, I: Integer;
  Sheet: string;
  Moves: Boolean;
begin
  Result := '';
  At := 1;
  while NextToken(Formula, At, Token) do
  begin
    Result := Result + Copy(Formula, At, Token.Start - At);
    Sheet := Home;
    if Token.Sheet <> '' then
      Sheet := UnquoteSheet(Token.Sheet);
    { An area follows when all of it moves. Whole rows and columns stay. }
    Moves := SameSheetName(Sheet, FromSheet);
    for I := 0 to Token.Count - 1 do
      Moves := Moves and Area.Contains(Token.Parts[I].Row, Token.Parts[I].Column);
    if Moves then
    begin
      for I := 0 to Token.Count - 1 do
      begin
        Inc(Token.Parts[I].Row, Rows);
        Inc(Token.Parts[I].Column, Columns);
      end;
      if not SameSheetName(ToSheet, Sheet) then
        Token.Sheet := SheetQualifier(ToSheet);
      if SameSheetName(ToSheet, NewHome) and not SameSheetName(ToSheet, FromSheet) then
        Token.Sheet := '';
      Sheet := ToSheet;
    end;
    { What is on the sheet that the formula leaves has to be named now }
    if (Token.Sheet = '') and not SameSheetName(Sheet, NewHome) then
      Token.Sheet := SheetQualifier(Sheet);
    Result := Result + TokenText(Token);
    At := Token.Finish;
  end;
  Result := Result + Copy(Formula, At, MaxInt);
end;

function RenameSheetInFormula(const Formula, OldName, NewName: string): string;
var
  Token: TToken;
  At: Integer;
begin
  Result := '';
  At := 1;
  while NextToken(Formula, At, Token) do
  begin
    Result := Result + Copy(Formula, At, Token.Start - At);
    if (Token.Sheet <> '') and SameSheetName(UnquoteSheet(Token.Sheet), OldName) then
      Token.Sheet := SheetQualifier(NewName);
    Result := Result + TokenText(Token);
    At := Token.Finish;
  end;
  Result := Result + Copy(Formula, At, MaxInt);
end;

function DropSheetInFormula(const Formula, SheetName: string): string;
var
  Token: TToken;
  At: Integer;
begin
  Result := '';
  At := 1;
  while NextToken(Formula, At, Token) do
  begin
    Result := Result + Copy(Formula, At, Token.Start - At);
    if (Token.Sheet <> '') and SameSheetName(UnquoteSheet(Token.Sheet), SheetName) then
      Result := Result + '#REF!'
    else
      Result := Result + TokenText(Token);
    At := Token.Finish;
  end;
  Result := Result + Copy(Formula, At, MaxInt);
end;

function FormulaNamesSheet(const Formula, SheetName: string): Boolean;
var
  Token: TToken;
  At: Integer;
begin
  At := 1;
  while NextToken(Formula, At, Token) do
  begin
    if (Token.Sheet <> '') and SameSheetName(UnquoteSheet(Token.Sheet), SheetName) then
      Exit(True);
    At := Token.Finish;
  end;
  Result := False;
end;

{ Sheets }

function UnquoteSheet(const Name: string): string;
begin
  Result := Name;
  if (Length(Name) >= 2) and (Name[1] = '''') then
    Result := StringReplace(Copy(Name, 2, Length(Name) - 2), '''''', '''', [rfReplaceAll]);
end;

function SameSheetName(const A, B: string): Boolean;
begin
  Result := A = B;
  if not Result and (Length(A) = Length(B)) then
    Result := SameText(A, B) or
      (SheetLowerCase(UTF8Decode(A)) = SheetLowerCase(UTF8Decode(B)));
end;

function SheetQualifier(const Name: string): string;
var
  I, Letters: Integer;
  Plain: Boolean;
  Upper: string;
begin
  Plain := (Name <> '') and (Name[1] in ['A'..'Z', 'a'..'z', '_']);
  for I := 1 to Length(Name) do
    Plain := Plain and (Name[I] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.']);
  if Plain then
  begin
    Upper := UpperCase(Name);
    { AB12 is a cell }
    Letters := 0;
    while (Letters < Length(Upper)) and (Upper[Letters + 1] in ['A'..'Z']) do
      Inc(Letters);
    I := Letters;
    while (I < Length(Upper)) and (Upper[I + 1] in ['0'..'9']) do
      Inc(I);
    if (I = Length(Upper)) and (I > Letters) and (Letters <= 3) then
      Plain := False;
    if (Upper = 'TRUE') or (Upper = 'FALSE') then
      Plain := False;
    { R1C1 is a cell too, in the other way to write them }
    if Upper[1] = 'R' then
    begin
      I := 2;
      while (I <= Length(Upper)) and (Upper[I] in ['0'..'9']) do
        Inc(I);
      if (I <= Length(Upper)) and (Upper[I] = 'C') then
      begin
        Inc(I);
        while (I <= Length(Upper)) and (Upper[I] in ['0'..'9']) do
          Inc(I);
        if I > Length(Upper) then
          Plain := False;
      end;
    end;
  end;
  if Plain then
    Result := Name
  else
    Result := '''' + StringReplace(Name, '''', '''''', [rfReplaceAll]) + '''';
end;

function SheetNameProblem(const Name: string): string;
var
  I: Integer;
begin
  Result := '';
  if (Name = '') or (Length(UTF8Decode(Name)) > 31) then
    Exit('시트 이름은 1자에서 31자까지 쓸 수 있습니다.');
  for I := 1 to Length(Name) do
    if Name[I] in ['\', '/', '?', '*', '[', ']', ':'] then
      Exit('시트 이름에 \ / ? * [ ] : 는 쓸 수 없습니다.');
  if (Name[1] = '''') or (Name[Length(Name)] = '''') then
    Exit('시트 이름의 처음과 끝에 작은따옴표를 쓸 수 없습니다.');
end;

end.
