{ A JSON tree that keeps everything a document file has in it.

  Reading and writing follow the JSON of JavaScript, which wrote the files: keys keep their
  order, a key that is a whole number comes before the others, a repeated key keeps its last
  value, and a tree that was not changed is written as the original engine writes it.

  Strings are UTF-8. Half of a surrogate pair, which JSON can hold as \ud800, is kept as
  three bytes and is written as such an escape again. }
unit Office.Json;

{$mode delphi}{$H+}

interface

uses
  SysUtils;

type
  EJsonError = class(Exception);

  TJsonKind = (jkNull, jkBoolean, jkNumber, jkString, jkArray, jkObject);

  { A value. Arrays and objects own the values in them. }
  TJson = class
  private
    FKind: TJsonKind;
    FBool: Boolean;
    FNumber: Double;
    FText: string;
    FCount: Integer;
    FKeys: array of string;
    FItems: array of TJson;
    function GetItem(Index: Integer): TJson;
    function GetKey(Index: Integer): string;
    procedure InsertAt(Index: Integer; const Key: string; Value: TJson);
    procedure RemoveAt(Index: Integer);
    procedure WriteTo(var Buffer: string; var Used: Integer; Depth: Integer);
  public
    constructor CreateNull;
    constructor CreateBoolean(Value: Boolean);
    constructor CreateNumber(Value: Double);
    constructor CreateString(const Value: string);
    constructor CreateArray;
    constructor CreateObject;
    destructor Destroy; override;
    { Raises EJsonError. Text must be UTF-8 without a mark at its beginning. }
    class function Parse(const Text: string): TJson;
    function Clone: TJson;
    { One line, without spaces }
    function ToText: string;

    { Objects. Find returns nil when there is no such key. }
    function Find(const Key: string): TJson;
    function IndexOfKey(const Key: string): Integer;
    { Takes the value over. A key that is there already keeps its place. }
    procedure Put(const Key: string; Value: TJson); overload;
    procedure Put(const Key, Value: string); overload;
    procedure Put(const Key: string; Value: Double); overload;
    procedure Put(const Key: string; Value: Boolean); overload;
    procedure Remove(const Key: string);

    { Arrays }
    function Add(Value: TJson): TJson;
    procedure Insert(Index: Integer; Value: TJson);
    function IndexOf(Value: TJson): Integer;
    procedure Delete(Index: Integer);
    { Takes a value out without freeing it. Also works for objects. }
    function Extract(Index: Integer): TJson;

    property Kind: TJsonKind read FKind;
    property Count: Integer read FCount;
    property Items[Index: Integer]: TJson read GetItem; default;
    property Keys[Index: Integer]: string read GetKey;
    property AsBoolean: Boolean read FBool;
    property AsNumber: Double read FNumber;
    property AsString: string read FText;
  end;

{ These take nil for a value that is not there. }
function IsRecord(Value: TJson): Boolean;
function IsList(Value: TJson): Boolean;
function IsText(Value: TJson): Boolean;
function IsNumber(Value: TJson): Boolean;
{ The text under a key, or Default when it is no text }
function TextOf(Value: TJson; const Default: string = ''): string;
{ Value[Key], or nil when Value is no object }
function Member(Value: TJson; const Key: string): TJson;
function SameJson(A, B: TJson): Boolean;

{ Whether the bytes are UTF-8 as a strict decoder accepts it }
function IsStrictUtf8(const Text: string): Boolean;
{ One character. Halves of surrogate pairs become three bytes. }
function Utf8Char(Code: LongWord): string;
{ A text with quotes and escapes, as JSON.stringify writes it }
function QuoteJson(const Text: string): string;
{ Two texts as one, with a character that was cut in half between them made whole }
function JoinText(const First, Second: string): string;

const
  { Far more than any document has, and little enough for the stack }
  MaxJsonDepth = 4000;

implementation

uses
  Office.Numbers;

function IsRecord(Value: TJson): Boolean;
begin
  Result := (Value <> nil) and (Value.Kind = jkObject);
end;

function IsList(Value: TJson): Boolean;
begin
  Result := (Value <> nil) and (Value.Kind = jkArray);
end;

function IsText(Value: TJson): Boolean;
begin
  Result := (Value <> nil) and (Value.Kind = jkString);
end;

function IsNumber(Value: TJson): Boolean;
begin
  Result := (Value <> nil) and (Value.Kind = jkNumber);
end;

function TextOf(Value: TJson; const Default: string): string;
begin
  if IsText(Value) then
    Result := Value.AsString
  else
    Result := Default;
end;

function Member(Value: TJson; const Key: string): TJson;
begin
  if IsRecord(Value) then
    Result := Value.Find(Key)
  else
    Result := nil;
end;

function SameJson(A, B: TJson): Boolean;
begin
  if (A = nil) or (B = nil) then Exit(A = B);
  Result := A.ToText = B.ToText;
end;

function Utf8Char(Code: LongWord): string;
begin
  if Code < $80 then
    Result := Chr(Code)
  else if Code < $800 then
    Result := Chr($C0 or (Code shr 6)) + Chr($80 or (Code and $3F))
  else if Code < $10000 then
    Result := Chr($E0 or (Code shr 12)) + Chr($80 or ((Code shr 6) and $3F)) +
      Chr($80 or (Code and $3F))
  else
    Result := Chr($F0 or (Code shr 18)) + Chr($80 or ((Code shr 12) and $3F)) +
      Chr($80 or ((Code shr 6) and $3F)) + Chr($80 or (Code and $3F));
end;

function IsStrictUtf8(const Text: string): Boolean;
var
  I, Follow: Integer;
  B, Low, High: Byte;
begin
  I := 1;
  while I <= Length(Text) do
  begin
    B := Ord(Text[I]);
    Inc(I);
    if B < $80 then Continue;
    Low := $80;
    High := $BF;
    case B of
      $C2..$DF: Follow := 1;
      $E0: begin Follow := 2; Low := $A0; end;
      $ED: begin Follow := 2; High := $9F; end;
      $E1..$EC, $EE, $EF: Follow := 2;
      $F0: begin Follow := 3; Low := $90; end;
      $F1..$F3: Follow := 3;
      $F4: begin Follow := 3; High := $8F; end;
    else
      Exit(False);
    end;
    while Follow > 0 do
    begin
      if I > Length(Text) then Exit(False);
      B := Ord(Text[I]);
      if (B < Low) or (B > High) then Exit(False);
      Low := $80;
      High := $BF;
      Inc(I);
      Dec(Follow);
    end;
  end;
  Result := True;
end;

{ What an array index is to JavaScript, or -1 }
function KeyNumber(const Key: string): Int64;
var
  I: Integer;
begin
  Result := -1;
  if (Key = '') or (Length(Key) > 10) then Exit;
  if (Key[1] = '0') and (Length(Key) > 1) then Exit;
  for I := 1 to Length(Key) do
    if not (Key[I] in ['0'..'9']) then Exit;
  Result := StrToInt64(Key);
  if Result >= $FFFFFFFF then
    Result := -1;
end;

{ TJson }

constructor TJson.CreateNull;
begin
  FKind := jkNull;
end;

constructor TJson.CreateBoolean(Value: Boolean);
begin
  FKind := jkBoolean;
  FBool := Value;
end;

constructor TJson.CreateNumber(Value: Double);
begin
  FKind := jkNumber;
  FNumber := Value;
end;

constructor TJson.CreateString(const Value: string);
begin
  FKind := jkString;
  FText := Value;
end;

constructor TJson.CreateArray;
begin
  FKind := jkArray;
end;

constructor TJson.CreateObject;
begin
  FKind := jkObject;
end;

destructor TJson.Destroy;
var
  I: Integer;
begin
  for I := 0 to FCount - 1 do
    FItems[I].Free;
  inherited Destroy;
end;

function TJson.GetItem(Index: Integer): TJson;
begin
  if (Index < 0) or (Index >= FCount) then
    raise EJsonError.CreateFmt('There is no item %d.', [Index]);
  Result := FItems[Index];
end;

function TJson.GetKey(Index: Integer): string;
begin
  if (FKind <> jkObject) or (Index < 0) or (Index >= FCount) then
    raise EJsonError.CreateFmt('There is no key %d.', [Index]);
  Result := FKeys[Index];
end;

procedure TJson.InsertAt(Index: Integer; const Key: string; Value: TJson);
var
  I: Integer;
begin
  if (Index < 0) or (Index > FCount) then
    raise EJsonError.CreateFmt('There is no place %d.', [Index]);
  if FCount = Length(FItems) then
  begin
    SetLength(FItems, FCount * 2 + 4);
    if FKind = jkObject then
      SetLength(FKeys, Length(FItems));
  end;
  for I := FCount downto Index + 1 do
  begin
    FItems[I] := FItems[I - 1];
    if FKind = jkObject then
      FKeys[I] := FKeys[I - 1];
  end;
  FItems[Index] := Value;
  if FKind = jkObject then
    FKeys[Index] := Key;
  Inc(FCount);
end;

procedure TJson.RemoveAt(Index: Integer);
var
  I: Integer;
begin
  for I := Index to FCount - 2 do
  begin
    FItems[I] := FItems[I + 1];
    if FKind = jkObject then
      FKeys[I] := FKeys[I + 1];
  end;
  Dec(FCount);
  FItems[FCount] := nil;
  if FKind = jkObject then
    FKeys[FCount] := '';
end;

function TJson.IndexOfKey(const Key: string): Integer;
begin
  if FKind = jkObject then
    for Result := 0 to FCount - 1 do
      if FKeys[Result] = Key then Exit;
  Result := -1;
end;

function TJson.Find(const Key: string): TJson;
var
  Index: Integer;
begin
  Index := IndexOfKey(Key);
  if Index < 0 then
    Result := nil
  else
    Result := FItems[Index];
end;

procedure TJson.Put(const Key: string; Value: TJson);
var
  Index: Integer;
  Number: Int64;
begin
  if FKind <> jkObject then
    raise EJsonError.Create('Only an object has keys.');
  Index := IndexOfKey(Key);
  if Index >= 0 then
  begin
    if FItems[Index] <> Value then
      FItems[Index].Free;
    FItems[Index] := Value;
    Exit;
  end;
  Index := FCount;
  Number := KeyNumber(Key);
  if Number >= 0 then
  begin
    Index := 0;
    while (Index < FCount) and (KeyNumber(FKeys[Index]) >= 0) and
      (KeyNumber(FKeys[Index]) < Number) do
      Inc(Index);
  end;
  InsertAt(Index, Key, Value);
end;

procedure TJson.Put(const Key, Value: string);
begin
  Put(Key, TJson.CreateString(Value));
end;

procedure TJson.Put(const Key: string; Value: Double);
begin
  Put(Key, TJson.CreateNumber(Value));
end;

procedure TJson.Put(const Key: string; Value: Boolean);
begin
  Put(Key, TJson.CreateBoolean(Value));
end;

procedure TJson.Remove(const Key: string);
var
  Index: Integer;
begin
  Index := IndexOfKey(Key);
  if Index >= 0 then
    Delete(Index);
end;

function TJson.Add(Value: TJson): TJson;
begin
  Insert(FCount, Value);
  Result := Value;
end;

procedure TJson.Insert(Index: Integer; Value: TJson);
begin
  if FKind <> jkArray then
    raise EJsonError.Create('Only an array has places.');
  InsertAt(Index, '', Value);
end;

function TJson.IndexOf(Value: TJson): Integer;
begin
  for Result := 0 to FCount - 1 do
    if FItems[Result] = Value then Exit;
  Result := -1;
end;

procedure TJson.Delete(Index: Integer);
begin
  Extract(Index).Free;
end;

function TJson.Extract(Index: Integer): TJson;
begin
  Result := GetItem(Index);
  RemoveAt(Index);
end;

function TJson.Clone: TJson;
var
  I: Integer;
begin
  Result := TJson.CreateNull;
  Result.FKind := FKind;
  Result.FBool := FBool;
  Result.FNumber := FNumber;
  Result.FText := FText;
  if FCount = 0 then Exit;
  SetLength(Result.FItems, FCount);
  if FKind = jkObject then
    Result.FKeys := Copy(FKeys, 0, FCount);
  for I := 0 to FCount - 1 do
  begin
    Result.FItems[I] := FItems[I].Clone;
    Result.FCount := I + 1;
  end;
end;

{ Writing }

procedure Append(var Buffer: string; var Used: Integer; const Part: string);
begin
  if Part = '' then Exit;
  if Used + Length(Part) > Length(Buffer) then
    SetLength(Buffer, (Used + Length(Part)) * 2 + 64);
  Move(Part[1], Buffer[Used + 1], Length(Part));
  Inc(Used, Length(Part));
end;

procedure AppendQuoted(var Buffer: string; var Used: Integer; const Text: string);
var
  I, Start: Integer;
  Escape: string;
  Skip: Integer;
begin
  Append(Buffer, Used, '"');
  Start := 1;
  I := 1;
  while I <= Length(Text) do
  begin
    Escape := '';
    Skip := 1;
    case Text[I] of
      '"': Escape := '\"';
      '\': Escape := '\\';
      #8: Escape := '\b';
      #9: Escape := '\t';
      #10: Escape := '\n';
      #12: Escape := '\f';
      #13: Escape := '\r';
      #0..#7, #11, #14..#31: Escape := '\u' + LowerCase(IntToHex(Ord(Text[I]), 4));
      #$ED:
        if (I + 2 <= Length(Text)) and (Ord(Text[I + 1]) >= $A0) then
        begin
          Escape := '\u' + LowerCase(IntToHex($D000 or ((Ord(Text[I + 1]) and $3F) shl 6) or
            (Ord(Text[I + 2]) and $3F), 4));
          Skip := 3;
        end;
    end;
    if Escape <> '' then
    begin
      Append(Buffer, Used, Copy(Text, Start, I - Start));
      Append(Buffer, Used, Escape);
      Start := I + Skip;
    end;
    Inc(I, Skip);
  end;
  Append(Buffer, Used, Copy(Text, Start, MaxInt));
  Append(Buffer, Used, '"');
end;

function QuoteJson(const Text: string): string;
var
  Used: Integer;
begin
  Result := '';
  Used := 0;
  AppendQuoted(Result, Used, Text);
  SetLength(Result, Used);
end;

function JoinText(const First, Second: string): string;
var
  At: Integer;
  High, Low: LongWord;
begin
  At := Length(First) - 2;
  if (At >= 1) and (First[At] = #$ED) and (First[At + 1] >= #$A0) and (First[At + 1] < #$B0) and
    (Length(Second) >= 3) and (Second[1] = #$ED) and (Second[2] >= #$B0) then
  begin
    High := ((Ord(First[At + 1]) and $F) shl 6) or (Ord(First[At + 2]) and $3F);
    Low := ((Ord(Second[2]) and $F) shl 6) or (Ord(Second[3]) and $3F);
    Exit(Copy(First, 1, At - 1) + Utf8Char($10000 + (High shl 10) + Low) +
      Copy(Second, 4, MaxInt));
  end;
  Result := First + Second;
end;

procedure TJson.WriteTo(var Buffer: string; var Used: Integer; Depth: Integer);
var
  I: Integer;
begin
  if Depth > MaxJsonDepth then
    raise EJsonError.Create('The values are nested too deeply.');
  case FKind of
    jkNull:
      Append(Buffer, Used, 'null');
    jkBoolean:
      if FBool then
        Append(Buffer, Used, 'true')
      else
        Append(Buffer, Used, 'false');
    jkNumber:
      Append(Buffer, Used, DoubleToJsonText(FNumber));
    jkString:
      AppendQuoted(Buffer, Used, FText);
    jkArray:
      begin
        Append(Buffer, Used, '[');
        for I := 0 to FCount - 1 do
        begin
          if I > 0 then Append(Buffer, Used, ',');
          FItems[I].WriteTo(Buffer, Used, Depth + 1);
        end;
        Append(Buffer, Used, ']');
      end;
    jkObject:
      begin
        Append(Buffer, Used, '{');
        for I := 0 to FCount - 1 do
        begin
          if I > 0 then Append(Buffer, Used, ',');
          AppendQuoted(Buffer, Used, FKeys[I]);
          Append(Buffer, Used, ':');
          FItems[I].WriteTo(Buffer, Used, Depth + 1);
        end;
        Append(Buffer, Used, '}');
      end;
  end;
end;

function TJson.ToText: string;
var
  Used: Integer;
begin
  Result := '';
  Used := 0;
  WriteTo(Result, Used, 0);
  SetLength(Result, Used);
end;

{ Reading }

type
  TJsonReader = class
  private
    FText: string;
    FPos: Integer;
    procedure Fail(const What: string);
    procedure SkipSpace;
    procedure Expect(const Word: string);
    function ReadHex: LongWord;
    function ReadText: string;
    function ReadNumber: Double;
    function ReadValue(Depth: Integer): TJson;
  end;

procedure TJsonReader.Fail(const What: string);
begin
  raise EJsonError.CreateFmt('%s at position %d', [What, FPos - 1]);
end;

procedure TJsonReader.SkipSpace;
begin
  while (FPos <= Length(FText)) and (FText[FPos] in [' ', #9, #10, #13]) do
    Inc(FPos);
end;

procedure TJsonReader.Expect(const Word: string);
begin
  if Copy(FText, FPos, Length(Word)) <> Word then
    Fail('Unexpected text');
  Inc(FPos, Length(Word));
end;

function TJsonReader.ReadHex: LongWord;
var
  I: Integer;
begin
  Result := 0;
  for I := 1 to 4 do
  begin
    if FPos > Length(FText) then Fail('Unfinished escape');
    case FText[FPos] of
      '0'..'9': Result := Result * 16 + LongWord(Ord(FText[FPos]) - Ord('0'));
      'a'..'f': Result := Result * 16 + LongWord(Ord(FText[FPos]) - Ord('a') + 10);
      'A'..'F': Result := Result * 16 + LongWord(Ord(FText[FPos]) - Ord('A') + 10);
    else
      Fail('Bad escape');
    end;
    Inc(FPos);
  end;
end;

function TJsonReader.ReadText: string;
var
  Start, Used, Back: Integer;
  Code, Low: LongWord;
begin
  Inc(FPos);
  Result := '';
  Used := 0;
  Start := FPos;
  repeat
    if FPos > Length(FText) then Fail('Unfinished text');
    case FText[FPos] of
      '"': Break;
      #0..#31: Fail('Bad control character in a text');
      '\':
        begin
          Append(Result, Used, Copy(FText, Start, FPos - Start));
          Inc(FPos);
          if FPos > Length(FText) then Fail('Unfinished text');
          Inc(FPos);
          case FText[FPos - 1] of
            '"', '\', '/': Append(Result, Used, FText[FPos - 1]);
            'b': Append(Result, Used, #8);
            'f': Append(Result, Used, #12);
            'n': Append(Result, Used, #10);
            'r': Append(Result, Used, #13);
            't': Append(Result, Used, #9);
            'u':
              begin
                Code := ReadHex;
                if (Code >= $D800) and (Code <= $DBFF) and (Copy(FText, FPos, 2) = '\u') then
                begin
                  Back := FPos;
                  Inc(FPos, 2);
                  Low := ReadHex;
                  if (Low >= $DC00) and (Low <= $DFFF) then
                    Code := $10000 + ((Code - $D800) shl 10) + (Low - $DC00)
                  else
                    FPos := Back;
                end;
                Append(Result, Used, Utf8Char(Code));
              end;
          else
            Fail('Bad escape');
          end;
          Start := FPos;
        end;
    else
      Inc(FPos);
    end;
  until False;
  Append(Result, Used, Copy(FText, Start, FPos - Start));
  Inc(FPos);
  SetLength(Result, Used);
end;

function TJsonReader.ReadNumber: Double;
var
  Start: Integer;

  procedure Digits;
  begin
    if (FPos > Length(FText)) or not (FText[FPos] in ['0'..'9']) then
      Fail('Bad number');
    while (FPos <= Length(FText)) and (FText[FPos] in ['0'..'9']) do
      Inc(FPos);
  end;

begin
  Start := FPos;
  if FText[FPos] = '-' then Inc(FPos);
  if (FPos <= Length(FText)) and (FText[FPos] = '0') then
    Inc(FPos)
  else
    Digits;
  if (FPos <= Length(FText)) and (FText[FPos] = '.') then
  begin
    Inc(FPos);
    Digits;
  end;
  if (FPos <= Length(FText)) and (FText[FPos] in ['e', 'E']) then
  begin
    Inc(FPos);
    if (FPos <= Length(FText)) and (FText[FPos] in ['+', '-']) then Inc(FPos);
    Digits;
  end;
  Result := JsonTextToDouble(Copy(FText, Start, FPos - Start));
end;

function TJsonReader.ReadValue(Depth: Integer): TJson;
var
  Key: string;
begin
  if Depth > MaxJsonDepth then Fail('The values are nested too deeply');
  SkipSpace;
  if FPos > Length(FText) then Fail('Unexpected end');
  Result := nil;
  case FText[FPos] of
    '"': Result := TJson.CreateString(ReadText);
    '-', '0'..'9': Result := TJson.CreateNumber(ReadNumber);
    't':
      begin
        Expect('true');
        Result := TJson.CreateBoolean(True);
      end;
    'f':
      begin
        Expect('false');
        Result := TJson.CreateBoolean(False);
      end;
    'n':
      begin
        Expect('null');
        Result := TJson.CreateNull;
      end;
    '[':
      begin
        Inc(FPos);
        Result := TJson.CreateArray;
        try
          SkipSpace;
          if (FPos <= Length(FText)) and (FText[FPos] = ']') then
            Inc(FPos)
          else
            repeat
              Result.Add(ReadValue(Depth + 1));
              SkipSpace;
              if FPos > Length(FText) then Fail('Unfinished array');
              Inc(FPos);
              if FText[FPos - 1] = ']' then Break;
              if FText[FPos - 1] <> ',' then Fail('Unexpected character');
            until False;
        except
          Result.Free;
          raise;
        end;
      end;
    '{':
      begin
        Inc(FPos);
        Result := TJson.CreateObject;
        try
          SkipSpace;
          if (FPos <= Length(FText)) and (FText[FPos] = '}') then
            Inc(FPos)
          else
            repeat
              SkipSpace;
              if (FPos > Length(FText)) or (FText[FPos] <> '"') then Fail('A key is missing');
              Key := ReadText;
              SkipSpace;
              Expect(':');
              Result.Put(Key, ReadValue(Depth + 1));
              SkipSpace;
              if FPos > Length(FText) then Fail('Unfinished object');
              Inc(FPos);
              if FText[FPos - 1] = '}' then Break;
              if FText[FPos - 1] <> ',' then Fail('Unexpected character');
            until False;
        except
          Result.Free;
          raise;
        end;
      end;
  else
    Fail('Unexpected character');
  end;
end;

class function TJson.Parse(const Text: string): TJson;
var
  Reader: TJsonReader;
begin
  Reader := TJsonReader.Create;
  try
    Reader.FText := Text;
    Reader.FPos := 1;
    Result := Reader.ReadValue(0);
    try
      Reader.SkipSpace;
      if Reader.FPos <= Length(Text) then
        Reader.Fail('Unexpected text after the value');
    except
      Result.Free;
      raise;
    end;
  finally
    Reader.Free;
  end;
end;

end.
