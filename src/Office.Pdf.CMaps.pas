{ How the bytes of a text become numbers of characters: the maps that PDF files bring along, those
  they only name, and those that say which letters the characters are. }
unit Office.Pdf.CMaps;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.Pdf.Objects;

type
  { Codes that follow each other and lead to numbers that do too }
  TCodeRun = record
    First, Last: LongWord;
    { Of codes with this many bytes, or 0 for all }
    Size: Integer;
    Value: LongWord;
  end;
  TCodeRuns = array of TCodeRun;

  { Which bytes belong together }
  TCodeRules = (crOne, crTwo, crSpaces, crEuc, crShiftJis, crEucJp, crEucTw, crGb18030, crUtf16);

  TPdfCMap = class
  private
    FRuns: TCodeRuns;
    FCount: Integer;
    FIsSorted: Boolean;
    FSpaces: array of record
      First, Last: LongWord;
      Size: Integer;
    end;
    { Codes for more than one letter, or for letters }
    FTexts: TFPHashList;
    FTextRows: TStringList;
    FNext: TPdfCMap;
    procedure AddRun(First, Last: LongWord; Size: Integer; Value: LongWord);
    procedure SortRuns;
    procedure AddText(Code: LongWord; const Text: string);
    procedure Parse(const Data: TBytes; Depth: Integer);
  public
    Rules: TCodeRules;
    IsVertical: Boolean;
    { Every code is the number itself. }
    IsIdentity: Boolean;
    { The one of a file: a name or a stream. Nil when it is not known. }
    class function OfObject(Obj: TPdfObj): TPdfCMap;
    class function OfName(const Name: string): TPdfCMap;
    { For the letters of a font }
    class function OfUnicodeMap(Stream: TPdfObj): TPdfCMap;
    { From the bytes of such a map }
    class function OfBytes(const Data: TBytes): TPdfCMap;
    destructor Destroy; override;
    { The next code. Pos goes behind it, and Size has how many bytes it has. }
    function Next(const Text: string; var Pos: Integer; out Size: Integer): LongWord;
    { 0 when there is none }
    function CidOf(Code: LongWord; Size: Integer): Integer;
    { In UTF-8, or nothing }
    function TextOf(Code: LongWord; Size: Integer = 0): string;
    function IsEmpty: Boolean;
    { Which code a letter has, for the letters of a font. Below 0 when there is none. }
    function CodeOfText(const Text: string): Int64;
  end;

{ The character of a glyph of a collection such as Korea1, or 0 }
function UnicodeOfCid(const Collection: string; Cid: Integer): LongWord;
function CidOfUnicode(const Collection: string; Code: LongWord): Integer;

implementation

uses
  Math, Office.Pdf.Tables, Office.Pdf.Names;

type
  TTable = class
    Name: string;
    From, Size: Integer;
    Runs: TCodeRuns;
    IsRead: Boolean;
  end;

var
  TableBytes: TBytes;
  TableList: TFPObjectList;

function ReadNumber(const Data: TBytes; var At: Integer): LongWord;
var
  Shift: Integer;
begin
  Result := 0;
  Shift := 0;
  while At < Length(Data) do
  begin
    Result := Result or LongWord(Data[At] and 127) shl Shift;
    Inc(Shift, 7);
    Inc(At);
    if Data[At - 1] < 128 then Break;
  end;
end;

{ The runs of a table that comes with the program, or nil }
function TableRuns(const Name: string): TCodeRuns;
var
  I, At, N, Step: Integer;
  T: TTable;
  Code, Value: LongWord;
begin
  Result := nil;
  if TableList = nil then
  begin
    TableList := TFPObjectList.Create(True);
    TableBytes := PdfCodeTables;
    At := 0;
    while At < Length(TableBytes) do
    begin
      T := TTable.Create;
      SetString(T.Name, PAnsiChar(@TableBytes[At + 1]), TableBytes[At]);
      At := At + 1 + TableBytes[At];
      T.Size := ReadNumber(TableBytes, At);
      T.From := At;
      At := At + T.Size;
      TableList.Add(T);
    end;
  end;
  for I := 0 to TableList.Count - 1 do
  begin
    T := TTable(TableList[I]);
    if T.Name <> Name then Continue;
    if not T.IsRead then
    begin
      At := T.From;
      SetLength(T.Runs, ReadNumber(TableBytes, At));
      Code := 0;
      Value := 0;
      for N := 0 to High(T.Runs) do
      begin
        Code := Code + ReadNumber(TableBytes, At);
        Step := ReadNumber(TableBytes, At);
        if Odd(Step) then
          Value := LongWord(Int64(Value) - (Step + 1) div 2)
        else
          Value := Value + LongWord(Step) div 2;
        Step := ReadNumber(TableBytes, At);
        T.Runs[N].First := Code;
        T.Runs[N].Last := Code + LongWord(Step);
        T.Runs[N].Value := Value;
        Code := Code + LongWord(Step) + 1;
        Value := Value + LongWord(Step) + 1;
      end;
      T.IsRead := True;
    end;
    Exit(T.Runs);
  end;
end;

function FindRun(const Runs: TCodeRuns; Count: Integer; Code: LongWord): Integer;
var
  Low, High_, Mid: Integer;
begin
  Low := 0;
  High_ := Count - 1;
  while Low <= High_ do
  begin
    Mid := (Low + High_) div 2;
    if Code < Runs[Mid].First then
      High_ := Mid - 1
    else if Code > Runs[Mid].Last then
      Low := Mid + 1
    else
      Exit(Mid);
  end;
  Result := -1;
end;

function UnicodeOfCid(const Collection: string; Cid: Integer): LongWord;
var
  Runs: TCodeRuns;
  I: Integer;
begin
  Result := 0;
  Runs := TableRuns('U:' + Collection);
  I := FindRun(Runs, Length(Runs), Cid);
  if I >= 0 then
    Result := Runs[I].Value + LongWord(Cid) - Runs[I].First;
end;

function Utf16Table(const Collection: string): string;
begin
  if Collection = 'Korea1' then
    Result := 'UniKS-UTF16'
  else if Collection = 'GB1' then
    Result := 'UniGB-UTF16'
  else if Collection = 'Japan1' then
    Result := 'UniJIS-UTF16'
  else if Collection = 'CNS1' then
    Result := 'UniCNS-UTF16'
  else
    Result := '';
end;

function CidOfUnicode(const Collection: string; Code: LongWord): Integer;
var
  Runs: TCodeRuns;
  I: Integer;
begin
  Result := 0;
  Runs := TableRuns(Utf16Table(Collection));
  if Code > $FFFF then
    Code := ($D7C0 + Code shr 10) shl 16 or ($DC00 + Code and $3FF);
  I := FindRun(Runs, Length(Runs), Code);
  if I >= 0 then
    Result := Runs[I].Value + Code - Runs[I].First;
end;

{ TPdfCMap }

destructor TPdfCMap.Destroy;
begin
  FTexts.Free;
  FTextRows.Free;
  FNext.Free;
  inherited;
end;

class function TPdfCMap.OfName(const Name: string): TPdfCMap;
var
  Base, Table: string;
  Runs, More: TCodeRuns;
  IsVertical: Boolean;

  function StartsWith(const S: string): Boolean;
  begin
    Result := Copy(Name, 1, Length(S)) = S;
  end;

begin
  Result := nil;
  if (Name = '') or not (Name[Length(Name)] in ['H', 'V']) then Exit;
  IsVertical := Name[Length(Name)] = 'V';
  Base := Copy(Name, 1, Length(Name) - 2);
  if Base = 'Identity' then
  begin
    Result := TPdfCMap.Create;
    Result.IsIdentity := True;
    Result.Rules := crTwo;
    Result.IsVertical := IsVertical;
    Exit;
  end;
  Table := Base;
  if (Name = 'H') or (Name = 'V') then
    Table := 'H'
  else if (Name = 'EUC-H') or (Name = 'EUC-V') then
    Table := 'EUC'
  else if StartsWith('UniKS-UCS2') then
    Table := 'UniKS-UTF16'
  else if StartsWith('UniGB-UCS2') then
    Table := 'UniGB-UTF16'
  else if StartsWith('UniCNS-UCS2') then
    Table := 'UniCNS-UTF16'
  else if StartsWith('UniJIS-UCS2-HW') then
    Table := 'UniJIS-UCS2-HW'
  else if StartsWith('UniJIS') then
    Table := 'UniJIS-UTF16'
  else if Name = 'GBT-H' then
    Table := 'GB';
  Runs := TableRuns(Table);
  if Runs = nil then Exit;
  Result := TPdfCMap.Create;
  Result.FRuns := Runs;
  Result.FCount := Length(Runs);
  Result.FIsSorted := True;
  Result.IsVertical := IsVertical;
  if IsVertical then
  begin
    More := TableRuns(Table + '-V');
    if More <> nil then
    begin
      { Upright forms come first, and all others are as in flat lines. }
      Result.FNext := TPdfCMap.Create;
      Result.FNext.FRuns := Runs;
      Result.FNext.FCount := Length(Runs);
      Result.FNext.FIsSorted := True;
      Result.FRuns := More;
      Result.FCount := Length(More);
    end;
  end;
  if (Table = 'H') or (Table = 'KSC') or (Table = 'GB') then
    Result.Rules := crTwo
  else if Pos('UTF16', Table) > 0 then
    Result.Rules := crUtf16
  else if Pos('UCS2', Table) > 0 then
    Result.Rules := crTwo
  else if Pos('RKSJ', Table) > 0 then
    Result.Rules := crShiftJis
  else if Table = 'EUC' then
    Result.Rules := crEucJp
  else if Table = 'CNS-EUC' then
    Result.Rules := crEucTw
  else if Table = 'GBK2K' then
    Result.Rules := crGb18030
  else
    Result.Rules := crEuc;
end;

class function TPdfCMap.OfObject(Obj: TPdfObj): TPdfCMap;
begin
  Result := nil;
  if Obj.Kind = pkName then
    Result := OfName(Obj.Str)
  else if Obj.Kind = pkStream then
  begin
    Result := TPdfCMap.Create;
    Result.Rules := crSpaces;
    Result.Parse(Obj.Owner.Decode(Obj), 0);
    if Obj.Get('WMode').AsInt = 1 then
      Result.IsVertical := True;
    if Obj.Has('UseCMap') and (Result.FNext = nil) then
      Result.FNext := OfObject(Obj.Get('UseCMap'));
    Result.SortRuns;
    { Some files say that such a map is the usual one, with nothing in it. }
    if (Result.FCount = 0) and (Result.FNext = nil) then
      Result.IsIdentity := True;
    if Result.FSpaces = nil then
      if Result.FNext <> nil then
        Result.Rules := Result.FNext.Rules
      else
        Result.Rules := crTwo;
  end;
end;

class function TPdfCMap.OfUnicodeMap(Stream: TPdfObj): TPdfCMap;
begin
  Result := nil;
  if Stream.Kind <> pkStream then Exit;
  Result := OfBytes(Stream.Owner.Decode(Stream));
  if Result.IsEmpty then
    FreeAndNil(Result);
end;

class function TPdfCMap.OfBytes(const Data: TBytes): TPdfCMap;
begin
  Result := TPdfCMap.Create;
  Result.Rules := crSpaces;
  Result.Parse(Data, 0);
  Result.SortRuns;
end;

procedure TPdfCMap.AddRun(First, Last: LongWord; Size: Integer; Value: LongWord);
begin
  if Last < First then Exit;
  if FCount = Length(FRuns) then
    SetLength(FRuns, FCount * 2 + 32);
  FRuns[FCount].First := First;
  FRuns[FCount].Last := Last;
  FRuns[FCount].Size := Size;
  FRuns[FCount].Value := Value;
  Inc(FCount);
  FIsSorted := False;
end;

procedure TPdfCMap.SortRuns;
var
  Other: TCodeRuns;

  { Later runs stay behind earlier ones with the same start. }
  procedure Sort(L, R: Integer);
  var
    Mid, I, J, K: Integer;
  begin
    if R - L < 2 then Exit;
    Mid := (L + R) div 2;
    Sort(L, Mid);
    Sort(Mid, R);
    I := L;
    J := Mid;
    for K := L to R - 1 do
      if (J >= R) or (I < Mid) and (FRuns[I].First <= FRuns[J].First) then
      begin
        Other[K] := FRuns[I];
        Inc(I);
      end
      else
      begin
        Other[K] := FRuns[J];
        Inc(J);
      end;
    for K := L to R - 1 do
      FRuns[K] := Other[K];
  end;

begin
  if FIsSorted then Exit;
  SetLength(FRuns, FCount);
  SetLength(Other, FCount);
  Sort(0, FCount);
  FIsSorted := True;
end;

procedure TPdfCMap.AddText(Code: LongWord; const Text: string);
var
  Key: string;
  I: Integer;
begin
  if FTexts = nil then
  begin
    FTexts := TFPHashList.Create;
    FTextRows := TStringList.Create;
  end;
  Key := IntToHex(Code, 1);
  I := FTexts.FindIndexOf(Key);
  if I >= 0 then
    FTextRows[PtrInt(FTexts[I]) - 1] := Text
  else
    FTexts.Add(Key, Pointer(PtrInt(FTextRows.Add(Text)) + 1));
end;

function NumberOf(const Bytes: string): LongWord;
var
  I: Integer;
begin
  Result := 0;
  for I := 1 to Length(Bytes) do
    Result := Result shl 8 or Ord(Bytes[I]);
end;

{ UTF-8 for two bytes a letter }
function TextOfWide(const Bytes: string): string;
var
  I: Integer;
  C, D: LongWord;
begin
  Result := '';
  if Length(Bytes) = 1 then Exit(Utf8Of(Ord(Bytes[1])));
  I := 1;
  while I < Length(Bytes) do
  begin
    C := Ord(Bytes[I]) shl 8 or Ord(Bytes[I + 1]);
    Inc(I, 2);
    if (C >= $D800) and (C < $DC00) and (I < Length(Bytes)) then
    begin
      D := Ord(Bytes[I]) shl 8 or Ord(Bytes[I + 1]);
      if (D >= $DC00) and (D < $E000) then
      begin
        C := $10000 + (C - $D800) shl 10 + D - $DC00;
        Inc(I, 2);
      end;
    end;
    if (C <> 0) and not ((C >= $D800) and (C < $E000)) then
      Result := Result + Utf8Of(C);
  end;
end;

procedure TPdfCMap.Parse(const Data: TBytes; Depth: Integer);
type
  TMode = (moNone, moSpace, moCidRange, moCidChar, moBfRange, moBfChar);
var
  Files: TPdfFile;
  Lexer: TPdfLexer;
  Obj, A, B: TPdfObj;
  Word, LastName, S: string;
  Mode: TMode;
  First, Last, C: LongWord;
  I, Guard: Integer;
  Wide: string;
begin
  A := nil;
  B := nil;
  LastName := '';
  Mode := moNone;
  Files := TPdfFile.CreateEmpty;
  Lexer := TPdfLexer.Create(Files, Data);
  try
    Lexer.WithRefs := False;
    Guard := 0;
    repeat
      Obj := Lexer.Read(Word);
      if Obj = nil then
      begin
        if Word = '' then
        begin
          Inc(Guard);
          if (Lexer.Pos >= Length(Data)) or (Guard > 1000) then Break;
          Continue;
        end;
        A := nil;
        B := nil;
        if Word = 'begincodespacerange' then
          Mode := moSpace
        else if Word = 'begincidrange' then
          Mode := moCidRange
        else if Word = 'begincidchar' then
          Mode := moCidChar
        else if Word = 'beginbfrange' then
          Mode := moBfRange
        else if Word = 'beginbfchar' then
          Mode := moBfChar
        else if Copy(Word, 1, 3) = 'end' then
          Mode := moNone
        else if (Word = 'usecmap') and (Depth < 3) and (FNext = nil) then
          FNext := OfName(LastName);
        Continue;
      end;
      if Obj.Kind = pkName then
        LastName := Obj.Str
      else if (LastName = 'WMode') and (Obj.Kind = pkInt) then
      begin
        IsVertical := Obj.Int = 1;
        LastName := '';
      end;
      if Mode = moNone then Continue;
      if A = nil then
      begin
        A := Obj;
        Continue;
      end;
      if A.Kind <> pkString then
      begin
        A := Obj;
        Continue;
      end;
      First := NumberOf(A.Str);
      if (Mode in [moSpace, moCidRange, moBfRange]) and (B = nil) then
      begin
        if (Mode = moSpace) and (Obj.Kind = pkString) then
        begin
          SetLength(FSpaces, Length(FSpaces) + 1);
          FSpaces[High(FSpaces)].First := First;
          FSpaces[High(FSpaces)].Last := NumberOf(Obj.Str);
          FSpaces[High(FSpaces)].Size := Length(A.Str);
          A := nil;
        end
        else
          B := Obj;
        Continue;
      end;
      case Mode of
        moCidRange:
          if (B.Kind = pkString) and Obj.IsNum then
            AddRun(First, NumberOf(B.Str), Length(A.Str), LongWord(Obj.AsInt));
        moCidChar:
          if Obj.IsNum then
            AddRun(First, First, Length(A.Str), LongWord(Obj.AsInt));
        moBfChar:
          if Obj.Kind = pkString then
            AddText(First, TextOfWide(Obj.Str))
          else if Obj.Kind = pkName then
            AddText(First, TextOfGlyphName(Obj.Str));
        moBfRange:
          if B.Kind = pkString then
          begin
            Last := NumberOf(B.Str);
            if (Last >= First) and (Last - First < 70000) then
              if Obj.Kind = pkArray then
              begin
                for I := 0 to Min(Obj.Count - 1, Integer(Last - First)) do
                  if Obj[I].Kind = pkString then
                    AddText(First + LongWord(I), TextOfWide(Obj[I].Str));
              end
              else if Obj.Kind = pkString then
              begin
                S := TextOfWide(Obj.Str);
                I := 1;
                C := 0;
                if S <> '' then
                  C := NextCode(S, I);
                if (S <> '') and (I > Length(S)) and (Last > First) then
                  { A single letter that goes on }
                  AddRun(First, Last, 0, C)
                else
                begin
                  Wide := Obj.Str;
                  for C := First to Last do
                  begin
                    AddText(C, TextOfWide(Wide));
                    if Wide <> '' then
                      Wide[Length(Wide)] := AnsiChar(Byte(Ord(Wide[Length(Wide)]) + 1));
                  end;
                end;
              end;
          end;
      end;
      A := nil;
      B := nil;
    until False;
  finally
    Lexer.Free;
    Files.Free;
  end;
end;

function TPdfCMap.Next(const Text: string; var Pos: Integer; out Size: Integer): LongWord;
var
  B, C, N, I, Most: Integer;
  Code: LongWord;

  { Whether the bytes up to here are all within those of a space }
  function Within(const Code, First, Last: LongWord; Size: Integer): Boolean;
  var
    K, V: Integer;
  begin
    for K := 0 to Size - 1 do
    begin
      V := (Code shr (8 * K)) and 255;
      if (V < Integer((First shr (8 * K)) and 255)) or
        (V > Integer((Last shr (8 * K)) and 255)) then Exit(False);
    end;
    Result := True;
  end;

begin
  B := Ord(Text[Pos]);
  C := 0;
  if Pos < Length(Text) then
    C := Ord(Text[Pos + 1]);
  Size := 1;
  case Rules of
    crTwo: Size := 2;
    crEuc:
      if (B > $80) and (B < $FF) then
        Size := 2;
    crEucJp:
      if (B = $8E) or (B >= $A0) and (B < $FF) then
        Size := 2;
    crEucTw:
      if B = $8E then
        Size := 4
      else if (B >= $A1) and (B < $FF) then
        Size := 2;
    crShiftJis:
      if (B >= $81) and (B <= $9F) or (B >= $E0) and (B <= $FC) then
        Size := 2;
    crGb18030:
      if (B >= $81) and (B < $FF) then
        if (C >= $30) and (C <= $39) then
          Size := 4
        else
          Size := 2;
    crUtf16:
      begin
        Size := 2;
        if (B >= $D8) and (B < $DC) then
          Size := 4;
      end;
    crSpaces:
      begin
        Code := 0;
        Most := 0;
        for I := 0 to High(FSpaces) do
          Most := Max(Most, FSpaces[I].Size);
        if Most = 0 then
          Most := 2;
        Size := 0;
        for N := 1 to Min(Most, Length(Text) - Pos + 1) do
        begin
          Code := Code shl 8 or Ord(Text[Pos + N - 1]);
          for I := 0 to High(FSpaces) do
            if (FSpaces[I].Size = N) and Within(Code, FSpaces[I].First, FSpaces[I].Last, N) then
            begin
              Size := N;
              Break;
            end;
          if Size > 0 then Break;
        end;
        if Size = 0 then
        begin
          { A code that is nowhere counts as long as the shortest one. }
          Size := Most;
          for I := 0 to High(FSpaces) do
            Size := Min(Size, FSpaces[I].Size);
        end;
      end;
  end;
  Size := Min(Max(Size, 1), Length(Text) - Pos + 1);
  Result := 0;
  for I := 0 to Size - 1 do
    Result := Result shl 8 or Ord(Text[Pos + I]);
  Inc(Pos, Size);
end;

function TPdfCMap.CidOf(Code: LongWord; Size: Integer): Integer;
var
  I: Integer;
begin
  if IsIdentity then Exit(Code and $FFFF);
  Result := 0;
  I := FindRun(FRuns, FCount, Code);
  if (I >= 0) and ((FRuns[I].Size = 0) or (FRuns[I].Size = Size)) then
    Result := FRuns[I].Value + Code - FRuns[I].First
  else
  begin
    { The same number with another count of bytes }
    if I >= 0 then
      for I := 0 to FCount - 1 do
        if (FRuns[I].Size = Size) and (Code >= FRuns[I].First) and (Code <= FRuns[I].Last) then
          Exit(FRuns[I].Value + Code - FRuns[I].First);
    if FNext <> nil then
      Result := FNext.CidOf(Code, Size);
  end;
end;

function TPdfCMap.TextOf(Code: LongWord; Size: Integer): string;
var
  I: Integer;
begin
  Result := '';
  if FTexts <> nil then
  begin
    I := FTexts.FindIndexOf(IntToHex(Code, 1));
    if I >= 0 then Exit(FTextRows[PtrInt(FTexts[I]) - 1]);
  end;
  I := FindRun(FRuns, FCount, Code);
  if I >= 0 then
    Result := Utf8Of(FRuns[I].Value + Code - FRuns[I].First);
end;

function TPdfCMap.IsEmpty: Boolean;
begin
  Result := (FCount = 0) and (FTexts = nil);
end;

function TPdfCMap.CodeOfText(const Text: string): Int64;
var
  I, At: Integer;
  C: LongWord;
begin
  Result := -1;
  if Text = '' then Exit;
  if FTexts <> nil then
    for I := 0 to FTexts.Count - 1 do
      if FTextRows[PtrInt(FTexts[I]) - 1] = Text then
        Exit(StrToInt64('$' + FTexts.NameOfIndex(I)));
  At := 1;
  C := NextCode(Text, At);
  if At <= Length(Text) then Exit;
  for I := 0 to FCount - 1 do
    if (C >= FRuns[I].Value) and (C - FRuns[I].Value <= FRuns[I].Last - FRuns[I].First) then
      Exit(FRuns[I].First + C - FRuns[I].Value);
end;

initialization

finalization
  TableList.Free;
end.
