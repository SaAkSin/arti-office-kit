{ Reads formulas into trees.

  A tree holds the references as they are written: A1 is row 0 and column 0 wherever the
  formula stands. What a reference points at, and what names and tables mean, is up to the
  one who works the formula out. }
unit Office.Sheet.Formula;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Sheet.Types, Office.Sheet.Refs;

type
  EFormulaError = class(Exception);

  TNodeKind = (nkValue, nkMissing, nkArea, nkName, nkTable, nkCall, nkOperator, nkSign,
    nkPercent, nkArray);

  TFormulaNode = class
  private
    FItems: array of TFormulaNode;
    function GetCount: Integer;
    function GetItem(Index: Integer): TFormulaNode;
  public
    Kind: TNodeKind;
    Value: TSheetValue;
    { The operator, the sign, the name of a function in capitals, a name, or the text of a
      reference into a table }
    Text: string;
    { The sheet of an area or name, without quotes. Empty for the sheet of the formula. }
    Sheet: string;
    Area: TCellArea;
    { The number of columns of an array }
    Columns: Integer;
    { The number of the function, for the one who works it out. -1 for unknown. }
    Tag: Integer;
    destructor Destroy; override;
    procedure Add(Node: TFormulaNode);
    property Count: Integer read GetCount;
    property Items[Index: Integer]: TFormulaNode read GetItem; default;
  end;

{ Text has no = in front. Raises EFormulaError. The caller frees the tree. }
function ParseFormula(const Text: string): TFormulaNode;

implementation

destructor TFormulaNode.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(FItems) do
    FItems[I].Free;
  inherited;
end;

function TFormulaNode.GetCount: Integer;
begin
  Result := Length(FItems);
end;

function TFormulaNode.GetItem(Index: Integer): TFormulaNode;
begin
  Result := FItems[Index];
end;

procedure TFormulaNode.Add(Node: TFormulaNode);
begin
  SetLength(FItems, Length(FItems) + 1);
  FItems[High(FItems)] := Node;
end;

const
  { Deep enough for people, and shallow enough for the stack }
  MaxDepth = 256;
  NameLetters = ['A'..'Z', 'a'..'z', '0'..'9', '_', '.', '\', '?', #128..#255];

type
  TFormulaParser = class
  private
    FText: string;
    FAt, FDepth: Integer;
    procedure Fail;
    procedure SkipBlanks;
    function Peek: Char;
    function ParseLevel(Level: Integer): TFormulaNode;
    function ParseSigned: TFormulaNode;
    function ParsePower: TFormulaNode;
    function ParsePostfix: TFormulaNode;
    function ParsePrimary: TFormulaNode;
    function ParseWord: TFormulaNode;
    function ParseCall(const Name: string): TFormulaNode;
    function ParseArray: TFormulaNode;
    function TryArea(const Sheet: string; out Node: TFormulaNode): Boolean;
    function NewNode(Kind: TNodeKind): TFormulaNode;
  end;

procedure TFormulaParser.Fail;
begin
  raise EFormulaError.CreateFmt('%d번째 글자에서 수식을 읽을 수 없습니다.', [FAt]);
end;

procedure TFormulaParser.SkipBlanks;
begin
  while (FAt <= Length(FText)) and (FText[FAt] in [' ', #9, #10, #13]) do
    Inc(FAt);
end;

function TFormulaParser.Peek: Char;
begin
  Result := #0;
  if FAt <= Length(FText) then
    Result := FText[FAt];
end;

function TFormulaParser.NewNode(Kind: TNodeKind): TFormulaNode;
begin
  Result := TFormulaNode.Create;
  Result.Kind := Kind;
  Result.Tag := -1;
end;

{ Comparisons, &, + and -, * and /, from the loosest to the tightest }
function TFormulaParser.ParseLevel(Level: Integer): TFormulaNode;
var
  Sign: string;
  Node: TFormulaNode;
begin
  if Level = 4 then
    Exit(ParsePower);
  if Level = 0 then
  begin
    Inc(FDepth);
    if FDepth > MaxDepth then
      Fail;
  end;
  Result := ParseLevel(Level + 1);
  try
    repeat
      SkipBlanks;
      Sign := '';
      case Level of
        0:
          if Peek in ['=', '<', '>'] then
          begin
            Sign := Peek;
            if (Sign <> '=') and (FAt < Length(FText)) and ((FText[FAt + 1] = '=') or
              ((Sign = '<') and (FText[FAt + 1] = '>'))) then
              Sign := Sign + FText[FAt + 1];
          end;
        1: if Peek = '&' then Sign := '&';
        2: if Peek in ['+', '-'] then Sign := Peek;
        3: if Peek in ['*', '/'] then Sign := Peek;
      end;
      if Sign = '' then
        Break;
      Inc(FAt, Length(Sign));
      Node := NewNode(nkOperator);
      Node.Text := Sign;
      Node.Add(Result);
      Result := Node;
      Node.Add(ParseLevel(Level + 1));
    until False;
  except
    Result.Free;
    raise;
  end;
  if Level = 0 then
    Dec(FDepth);
end;

function TFormulaParser.ParsePower: TFormulaNode;
var
  Node: TFormulaNode;
begin
  Result := ParseSigned;
  try
    SkipBlanks;
    while Peek = '^' do
    begin
      Inc(FAt);
      Node := NewNode(nkOperator);
      Node.Text := '^';
      Node.Add(Result);
      Result := Node;
      Node.Add(ParseSigned);
      SkipBlanks;
    end;
  except
    Result.Free;
    raise;
  end;
end;

{ -2^2 is 4 in Excel: the sign holds tighter than the power }
function TFormulaParser.ParseSigned: TFormulaNode;
var
  Sign: Char;
begin
  SkipBlanks;
  Sign := Peek;
  if not (Sign in ['+', '-', '@']) then
    Exit(ParsePostfix);
  Inc(FAt);
  Inc(FDepth);
  if FDepth > MaxDepth then
    Fail;
  Result := NewNode(nkSign);
  Result.Text := Sign;
  try
    Result.Add(ParseSigned);
  except
    Result.Free;
    raise;
  end;
  Dec(FDepth);
end;

function TFormulaParser.ParsePostfix: TFormulaNode;
var
  Node: TFormulaNode;
begin
  Result := ParsePrimary;
  try
    repeat
      SkipBlanks;
      if Peek = '%' then
      begin
        Inc(FAt);
        Node := NewNode(nkPercent);
        Node.Add(Result);
        Result := Node;
      end
      else if (Peek = ':') then
      begin
        { INDEX(...):A5 and other areas between two results }
        Inc(FAt);
        Node := NewNode(nkOperator);
        Node.Text := ':';
        Node.Add(Result);
        Result := Node;
        Node.Add(ParsePrimary);
      end
      else
        Break;
    until False;
  except
    Result.Free;
    raise;
  end;
end;

function TFormulaParser.ParsePrimary: TFormulaNode;
var
  Start, Code: Integer;
  Text: string;
  Quoted: string;
begin
  SkipBlanks;
  case Peek of
    '0'..'9', '.':
      begin
        { 1:3 are rows }
        if TryArea('', Result) then
          Exit;
        Start := FAt;
        while Peek in ['0'..'9'] do
          Inc(FAt);
        if Peek = '.' then
        begin
          Inc(FAt);
          while Peek in ['0'..'9'] do
            Inc(FAt);
        end;
        if (Peek in ['e', 'E']) and (FAt < Length(FText)) and
          ((FText[FAt + 1] in ['0'..'9']) or ((FText[FAt + 1] in ['+', '-']) and
          (FAt + 1 < Length(FText)) and (FText[FAt + 2] in ['0'..'9']))) then
        begin
          Inc(FAt, 2);
          while Peek in ['0'..'9'] do
            Inc(FAt);
        end;
        Result := NewNode(nkValue);
        Result.Value := NumberValue(0);
        Val(Copy(FText, Start, FAt - Start), Result.Value.Num, Code);
        if Code <> 0 then
        begin
          Result.Free;
          Fail;
        end;
      end;
    '"':
      begin
        Text := '';
        Inc(FAt);
        repeat
          if FAt > Length(FText) then
            Fail;
          if FText[FAt] = '"' then
          begin
            Inc(FAt);
            if Peek <> '"' then
              Break;
          end;
          Text := Text + FText[FAt];
          Inc(FAt);
        until False;
        Result := NewNode(nkValue);
        Result.Value := TextValue(Text);
      end;
    '(':
      begin
        Inc(FAt);
        Result := ParseLevel(0);
        SkipBlanks;
        if Peek <> ')' then
        begin
          { A list of areas in brackets is not known here }
          Result.Free;
          Fail;
        end;
        Inc(FAt);
      end;
    '{':
      Result := ParseArray;
    '#':
      begin
        Start := FAt;
        Inc(FAt);
        while Peek in ['A'..'Z', '0'..'9', '/', '_'] do
          Inc(FAt);
        if Peek in ['!', '?'] then
          Inc(FAt);
        Text := Copy(FText, Start, FAt - Start);
        if not IsErrorName(Text) then
          Fail;
        Result := NewNode(nkValue);
        Result.Value := ErrorValue(Text);
      end;
    '''':
      begin
        Start := FAt;
        Inc(FAt);
        while FAt <= Length(FText) do
        begin
          if FText[FAt] = '''' then
          begin
            if (FAt < Length(FText)) and (FText[FAt + 1] = '''') then
              Inc(FAt)
            else
              Break;
          end;
          Inc(FAt);
        end;
        Inc(FAt);
        Quoted := UnquoteSheet(Copy(FText, Start, FAt - Start));
        if Peek <> '!' then
          Fail;
        Inc(FAt);
        if TryArea(Quoted, Result) then
          Exit;
        Result := ParseWord;
        Result.Sheet := Quoted;
      end;
    '[':
      begin
        { [1]Sheet1!A1 is in another file, and [@Name] in the table around the cell }
        Start := FAt;
        Code := 0;
        repeat
          if Peek = '[' then
            Inc(Code)
          else if Peek = ']' then
            Dec(Code);
          Inc(FAt);
        until (Code = 0) or (FAt > Length(FText));
        if Code > 0 then
          Fail;
        if Peek in NameLetters then
          Fail;
        Result := NewNode(nkTable);
        Result.Text := Copy(FText, Start, FAt - Start);
      end;
  else
    if (Peek = '$') or (Peek in NameLetters) then
      Result := ParseWord
    else
    begin
      Result := nil;
      Fail;
    end;
  end;
end;

{ A1, $A$1:B2, A:A or 1:1 at this place }
function TFormulaParser.TryArea(const Sheet: string; out Node: TFormulaNode): Boolean;
var
  Stop, Colon: Integer;
  First: string;
  Area: TCellArea;

  function PartEnd(From: Integer): Integer;
  begin
    Result := From;
    while (Result <= Length(FText)) and (FText[Result] in ['A'..'Z', 'a'..'z', '0'..'9',
      '$']) do
      Inc(Result);
  end;

  function Ends(At: Integer): Boolean;
  begin
    Result := (At > Length(FText)) or not (FText[At] in NameLetters + ['(', '!', '[']);
  end;

begin
  Result := False;
  Node := nil;
  Stop := PartEnd(FAt);
  if Stop = FAt then
    Exit;
  Colon := Stop;
  if (Colon <= Length(FText)) and (FText[Colon] = ':') then
  begin
    Stop := PartEnd(Colon + 1);
    First := Copy(FText, FAt, Stop - FAt);
    if (Stop > Colon + 1) and Ends(Stop) and ParseArea(First, Area) then
    begin
      Node := NewNode(nkArea);
      Node.Area := Area;
      Node.Sheet := Sheet;
      FAt := Stop;
      Exit(True);
    end;
    Stop := Colon;
  end;
  if Ends(Stop) and ParseArea(Copy(FText, FAt, Stop - FAt), Area) then
  begin
    Node := NewNode(nkArea);
    Node.Area := Area;
    Node.Sheet := Sheet;
    FAt := Stop;
    Result := True;
  end;
end;

{ A function, a reference, a name, a table, TRUE or FALSE }
function TFormulaParser.ParseWord: TFormulaNode;
var
  Start, Depth: Integer;
  Name, Upper: string;
begin
  if TryArea('', Result) then
    Exit;
  Start := FAt;
  while Peek in NameLetters do
    Inc(FAt);
  if FAt = Start then
    Fail;
  Name := Copy(FText, Start, FAt - Start);
  Upper := UpperCase(Name);
  case Peek of
    '(':
      begin
        if Copy(Upper, 1, 6) = '_XLFN.' then
          Delete(Upper, 1, 6);
        if Copy(Upper, 1, 6) = '_XLWS.' then
          Delete(Upper, 1, 6);
        Inc(FAt);
        Exit(ParseCall(Upper));
      end;
    '!':
      begin
        Inc(FAt);
        { A sheet that is gone }
        if Peek = '#' then
          Exit(ParsePrimary);
        if TryArea(Name, Result) then
          Exit;
        Result := ParseWord;
        Result.Sheet := Name;
        Exit;
      end;
    '[':
      begin
        Depth := 0;
        repeat
          if Peek = '[' then
            Inc(Depth)
          else if Peek = ']' then
            Dec(Depth);
          Inc(FAt);
        until (Depth = 0) or (FAt > Length(FText));
        if Depth > 0 then
          Fail;
        Result := NewNode(nkTable);
        Result.Text := Copy(FText, Start, FAt - Start);
        Exit;
      end;
  end;
  if (Upper = 'TRUE') or (Upper = 'FALSE') then
  begin
    Result := NewNode(nkValue);
    Result.Value := LogicalValue(Upper = 'TRUE');
    Exit;
  end;
  if Copy(Upper, 1, 6) = '_XLPM.' then
    Delete(Name, 1, 6);
  Result := NewNode(nkName);
  Result.Text := Name;
end;

function TFormulaParser.ParseCall(const Name: string): TFormulaNode;
begin
  Result := NewNode(nkCall);
  Result.Text := Name;
  try
    SkipBlanks;
    if Peek = ')' then
    begin
      Inc(FAt);
      Exit;
    end;
    repeat
      SkipBlanks;
      if Peek in [',', ')'] then
        Result.Add(NewNode(nkMissing))
      else
        Result.Add(ParseLevel(0));
      SkipBlanks;
      if Peek = ')' then
        Break;
      if Peek <> ',' then
        Fail;
      Inc(FAt);
    until False;
    Inc(FAt);
  except
    Result.Free;
    raise;
  end;
end;

function TFormulaParser.ParseArray: TFormulaNode;
var
  Node: TFormulaNode;
  Minus: Boolean;
  Column: Integer;
begin
  Result := NewNode(nkArray);
  try
    Column := 0;
    repeat
      Inc(FAt);
      SkipBlanks;
      Minus := Peek = '-';
      if Peek in ['-', '+'] then
        Inc(FAt);
      Node := ParsePrimary;
      Result.Add(Node);
      if Node.Kind <> nkValue then
        Fail;
      if Minus then
        Node.Value.Num := -Node.Value.Num;
      Inc(Column);
      SkipBlanks;
      case Peek of
        ',': ;
        ';', '}':
          begin
            if Result.Columns = 0 then
              Result.Columns := Column
            else if Result.Columns <> Column then
              Fail;
            Column := 0;
          end;
      else
        Fail;
      end;
    until Peek = '}';
    Inc(FAt);
  except
    Result.Free;
    raise;
  end;
end;

function ParseFormula(const Text: string): TFormulaNode;
var
  Parser: TFormulaParser;
begin
  Parser := TFormulaParser.Create;
  try
    Parser.FText := Text;
    Parser.FAt := 1;
    Result := Parser.ParseLevel(0);
    Parser.SkipBlanks;
    if Parser.FAt <= Length(Text) then
    begin
      Result.Free;
      Parser.Fail;
    end;
  finally
    Parser.Free;
  end;
end;

end.
