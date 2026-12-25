{ The records that the streams of .hwp files consist of, from record.rs, byte_reader.rs and
  crypto.rs of rhwp. A record has a tag and a level, and those with a higher level that follow it
  belong to it. }
unit Office.Hwp.Records;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Hwp.Types;

type
  THwpRecord = record
    Tag, Level: Integer;
    { All from 1. Start is the header, and Finish is the first byte behind. }
    Start, DataStart, Finish: Integer;
    function Size: Integer;
  end;
  THwpRecords = array of THwpRecord;

  { Reads what is there. Behind the end everything is 0. }
  THwpCursor = record
    Data: RawByteString;
    { From 1 }
    At, Finish: Integer;
    class function Over(const AData: RawByteString): THwpCursor; static;
    class function Of_(const AData: RawByteString; const Part: THwpRecord): THwpCursor; static;
    function Left: Integer;
    function U8: Byte;
    function I8: ShortInt;
    function U16: Word;
    function I16: SmallInt;
    function U32: LongWord;
    function I32: LongInt;
    function F64: Double;
    { A count of units and the units }
    function Words: string;
    function Bytes(Count: Integer): RawByteString;
    function Rest: RawByteString;
    procedure Skip(Count: Integer);
  end;

  { Puts bytes one after another }
  THwpBytes = record
  private
    FData: RawByteString;
    FSize: Integer;
    procedure Put(const Value; Count: Integer);
  public
    procedure Clear;
    procedure U8(Value: Integer);
    procedure U16(Value: Integer);
    procedure U32(Value: Int64);
    procedure F64(Value: Double);
    procedure Words(const Text: string);
    procedure Raw(const Data: RawByteString);
    procedure Record_(Tag, Level: Integer; const Data: RawByteString);
    { Copies records, each with so many levels more }
    procedure Records(const Data: RawByteString; Start, Size, MoreLevels: Integer);
    function Text: RawByteString;
    property Size: Integer read FSize;
  end;

const
  tagDocumentProperties = $10;
  tagIdMappings = $11;
  tagBinData = $12;
  tagFaceName = $13;
  tagBorderFill = $14;
  tagCharShape = $15;
  tagTabDef = $16;
  tagNumbering = $17;
  tagBullet = $18;
  tagParaShape = $19;
  tagStyle = $1A;
  tagDistribution = $1C;
  tagParaHeader = $42;
  tagParaText = $43;
  tagParaCharShape = $44;
  tagParaLines = $45;
  tagParaRanges = $46;
  tagControl = $47;
  tagList = $48;
  tagPageDef = $49;
  tagNoteLook = $4A;
  tagPageBorder = $4B;
  tagShape = $4C;
  tagTable = $4D;
  tagLine = $4E;
  tagRect = $4F;
  tagEllipse = $50;
  tagArc = $51;
  tagPolygon = $52;
  tagCurve = $53;
  tagOle = $54;
  tagPicture = $55;
  tagContainer = $56;
  tagControlData = $57;
  tagEquation = $58;
  tagTextArt = $5A;
  tagForm = $5B;
  tagChart = $5F;

{ Stops at the first record that does not fit. }
function ParseRecords(const Data: RawByteString; Start: Integer = 1;
  Finish: Integer = MaxInt): THwpRecords;
{ The first record behind the one at Index that does not belong to it }
function RecordsEnd(const Items: THwpRecords; Index: Integer; Limit: Integer = MaxInt): Integer;

function BytesToRaw(const Data: TBytes): RawByteString;
function RawToBytes(const Data: RawByteString): TBytes;
{ Raises EHwpFile when the data is broken }
function UnpackStream(const Data: TBytes): RawByteString;
function PackStream(const Data: RawByteString): TBytes;
{ The text of a file that was made only to be given out. Its key is in the file. }
function OpenDistributed(const Data: TBytes; Packed_: Boolean): RawByteString;

implementation

uses
  Math, Office.ZipGate;

const
  MaxStream = 512 * 1024 * 1024;

function THwpRecord.Size: Integer;
begin
  Result := Finish - DataStart;
end;

function ParseRecords(const Data: RawByteString; Start, Finish: Integer): THwpRecords;
var
  Count, Size: Integer;
  Head: LongWord;
begin
  Finish := Min(Finish, Length(Data) + 1);
  SetLength(Result, Max(16, (Finish - Start) div 40));
  Count := 0;
  while Start + 4 <= Finish do
  begin
    if Count = Length(Result) then
      SetLength(Result, Count * 2);
    Head := LEtoN(PLongWord(@Data[Start])^);
    Result[Count].Tag := Head and $3FF;
    Result[Count].Level := Head shr 10 and $3FF;
    Result[Count].Start := Start;
    Size := Head shr 20;
    Inc(Start, 4);
    if Size = $FFF then
    begin
      if Start + 4 > Finish then Break;
      Head := LEtoN(PLongWord(@Data[Start])^);
      if Head > MaxInt then Break;
      Size := Head;
      Inc(Start, 4);
    end;
    if Size > Finish - Start then Break;
    Result[Count].DataStart := Start;
    Inc(Start, Size);
    Result[Count].Finish := Start;
    Inc(Count);
  end;
  SetLength(Result, Count);
end;

function RecordsEnd(const Items: THwpRecords; Index, Limit: Integer): Integer;
begin
  Limit := Min(Limit, Length(Items));
  Result := Index + 1;
  while (Result < Limit) and (Items[Result].Level > Items[Index].Level) do
    Inc(Result);
end;

{ THwpCursor }

class function THwpCursor.Over(const AData: RawByteString): THwpCursor;
begin
  Result.Data := AData;
  Result.At := 1;
  Result.Finish := Length(AData) + 1;
end;

class function THwpCursor.Of_(const AData: RawByteString; const Part: THwpRecord): THwpCursor;
begin
  Result.Data := AData;
  Result.At := Part.DataStart;
  Result.Finish := Part.Finish;
end;

function THwpCursor.Left: Integer;
begin
  Result := Finish - At;
end;

procedure THwpCursor.Skip(Count: Integer);
begin
  At := Min(Finish, At + Count);
end;

function THwpCursor.U8: Byte;
begin
  Result := 0;
  if At >= Finish then Exit;
  Result := Ord(Data[At]);
  Inc(At);
end;

function THwpCursor.I8: ShortInt;
begin
  Result := ShortInt(U8);
end;

function THwpCursor.U16: Word;
begin
  Result := 0;
  if At + 2 > Finish then
    At := Finish
  else
  begin
    Result := LEtoN(PWord(@Data[At])^);
    Inc(At, 2);
  end;
end;

function THwpCursor.I16: SmallInt;
begin
  Result := SmallInt(U16);
end;

function THwpCursor.U32: LongWord;
begin
  Result := 0;
  if At + 4 > Finish then
    At := Finish
  else
  begin
    Result := LEtoN(PLongWord(@Data[At])^);
    Inc(At, 4);
  end;
end;

function THwpCursor.I32: LongInt;
begin
  Result := LongInt(U32);
end;

function THwpCursor.F64: Double;
begin
  Result := 0;
  if At + 8 > Finish then
    At := Finish
  else
  begin
    Move(Data[At], Result, 8);
    Inc(At, 8);
    if IsNan(Result) or IsInfinite(Result) then
      Result := 0;
  end;
end;

function THwpCursor.Words: string;
var
  Count, I: Integer;
  Units: UnicodeString;
begin
  Count := Min(U16, Left div 2);
  SetLength(Units, Count);
  for I := 1 to Count do
    Units[I] := WideChar(U16);
  Result := UTF8Encode(Units);
end;

function THwpCursor.Bytes(Count: Integer): RawByteString;
begin
  Count := Max(0, Min(Count, Left));
  Result := Copy(Data, At, Count);
  Inc(At, Count);
end;

function THwpCursor.Rest: RawByteString;
begin
  Result := Bytes(MaxInt);
end;

{ THwpBytes }

procedure THwpBytes.Clear;
begin
  FData := '';
  FSize := 0;
end;

procedure THwpBytes.Put(const Value; Count: Integer);
begin
  if Count <= 0 then Exit;
  if FSize + Count > Length(FData) then
    SetLength(FData, Max(64, (FSize + Count) * 2));
  Move(Value, FData[FSize + 1], Count);
  Inc(FSize, Count);
end;

procedure THwpBytes.U8(Value: Integer);
var
  Each: Byte;
begin
  Each := Value and $FF;
  Put(Each, 1);
end;

procedure THwpBytes.U16(Value: Integer);
var
  Each: Word;
begin
  Each := NtoLE(Word(Value and $FFFF));
  Put(Each, 2);
end;

procedure THwpBytes.U32(Value: Int64);
var
  Each: LongWord;
begin
  Each := NtoLE(LongWord(Value and $FFFFFFFF));
  Put(Each, 4);
end;

procedure THwpBytes.F64(Value: Double);
begin
  Put(Value, 8);
end;

procedure THwpBytes.Words(const Text: string);
var
  Units: UnicodeString;
begin
  Units := UTF8Decode(Text);
  U16(Length(Units));
  if Units <> '' then
    Put(Units[1], Length(Units) * 2);
end;

procedure THwpBytes.Raw(const Data: RawByteString);
begin
  if Data <> '' then
    Put(Data[1], Length(Data));
end;

procedure THwpBytes.Record_(Tag, Level: Integer; const Data: RawByteString);
begin
  if Length(Data) < $FFF then
    U32(Tag or Level shl 10 or Int64(Length(Data)) shl 20)
  else
  begin
    U32(Tag or Level shl 10 or Int64($FFF) shl 20);
    U32(Length(Data));
  end;
  Raw(Data);
end;

procedure THwpBytes.Records(const Data: RawByteString; Start, Size, MoreLevels: Integer);
var
  Each: THwpRecord;
  Head: LongWord;
begin
  if Size <= 0 then Exit;
  if MoreLevels = 0 then
  begin
    Put(Data[Start], Size);
    Exit;
  end;
  for Each in ParseRecords(Data, Start, Start + Size) do
  begin
    Head := LEtoN(PLongWord(@Data[Each.Start])^);
    U32(Head and not LongWord($FFC00) or LongWord((Each.Level + MoreLevels) and $3FF) shl 10);
    if Each.Finish - Each.Start > 4 then
      Put(Data[Each.Start + 4], Each.Finish - Each.Start - 4);
  end;
end;

function THwpBytes.Text: RawByteString;
begin
  Result := Copy(FData, 1, FSize);
end;

{ Streams }

function BytesToRaw(const Data: TBytes): RawByteString;
begin
  SetLength(Result, Length(Data));
  if Data <> nil then
    Move(Data[0], Result[1], Length(Data));
end;

function RawToBytes(const Data: RawByteString): TBytes;
begin
  SetLength(Result, Length(Data));
  if Data <> '' then
    Move(Data[1], Result[0], Length(Data));
end;

function UnpackStream(const Data: TBytes): RawByteString;
var
  Output: TBytes;
  Seen: Int64;
  Crc: LongWord;
begin
  Result := '';
  if Data = nil then Exit;
  { Hangul itself writes a few bytes behind the end of the packed data, which counts as corrupt
    here. What was unpacked until then is all there is. }
  case InflateRaw(@Data[0], Length(Data), MaxStream, True, Output, Seen, Crc) of
    irTooLarge: raise EHwpFile.Create('문서 안의 자료가 너무 큽니다.');
    irCorrupt:
      if Seen = 0 then
        raise EHwpFile.Create('문서의 압축을 풀 수 없습니다. 파일이 손상되었습니다.');
  end;
  SetLength(Output, Min(Seen, Length(Output)));
  Result := BytesToRaw(Output);
end;

function PackStream(const Data: RawByteString): TBytes;
begin
  Result := DeflateRaw(RawToBytes(Data));
end;

{ AES }

type
  TBlock = array[0..15] of Byte;

var
  Box, Unbox: array[Byte] of Byte;

function Twice(Value: Byte): Byte; inline;
begin
  Result := Byte(Value shl 1) xor (Ord(Value and $80 <> 0) * $1B);
end;

function Times(A, B: Byte): Byte;
begin
  Result := 0;
  while B <> 0 do
  begin
    if B and 1 <> 0 then
      Result := Result xor A;
    A := Twice(A);
    B := B shr 1;
  end;
end;

procedure MakeBoxes;
var
  P, Q, X: Byte;
begin
  if Box[0] <> 0 then Exit;
  P := 1;
  Q := 1;
  repeat
    P := P xor Twice(P);
    Q := Q xor Byte(Q shl 1);
    Q := Q xor Byte(Q shl 2);
    Q := Q xor Byte(Q shl 4);
    if Q and $80 <> 0 then
      Q := Q xor 9;
    X := Q xor RolByte(Q, 1) xor RolByte(Q, 2) xor RolByte(Q, 3) xor RolByte(Q, 4) xor $63;
    Box[P] := X;
    Unbox[X] := P;
  until P = 1;
  Box[0] := $63;
  Unbox[$63] := 0;
end;

{ AES with 128 bits, each block for itself }
procedure Decrypt(var Data: TBytes; const Key: TBlock);
var
  Keys: array[0..10] of TBlock;
  State, Other: TBlock;
  I, J, Round, At: Integer;
  Turn: Byte;
  By9, By11, By13, By14: array[Byte] of Byte;
begin
  MakeBoxes;
  for I := 0 to 255 do
  begin
    By9[I] := Times(I, 9);
    By11[I] := Times(I, 11);
    By13[I] := Times(I, 13);
    By14[I] := Times(I, 14);
  end;
  Keys[0] := Key;
  Turn := 1;
  for Round := 1 to 10 do
  begin
    for I := 0 to 3 do
      Keys[Round][I] := Keys[Round - 1][I] xor Box[Keys[Round - 1][12 + (I + 1) and 3]];
    Keys[Round][0] := Keys[Round][0] xor Turn;
    for I := 4 to 15 do
      Keys[Round][I] := Keys[Round - 1][I] xor Keys[Round][I - 4];
    Turn := Twice(Turn);
  end;
  At := 0;
  while At + 16 <= Length(Data) do
  begin
    Move(Data[At], State, 16);
    for I := 0 to 15 do
      State[I] := State[I] xor Keys[10][I];
    for Round := 9 downto 0 do
    begin
      for I := 0 to 3 do
        for J := 0 to 3 do
          Other[((J + I) and 3) * 4 + I] := Unbox[State[J * 4 + I]];
      for I := 0 to 15 do
        Other[I] := Other[I] xor Keys[Round][I];
      if Round = 0 then
        State := Other
      else
        for J := 0 to 3 do
          for I := 0 to 3 do
            State[J * 4 + I] := By14[Other[J * 4 + I]] xor By11[Other[J * 4 + (I + 1) and 3]] xor
              By13[Other[J * 4 + (I + 2) and 3]] xor By9[Other[J * 4 + (I + 3) and 3]];
    end;
    Move(State, Data[At], 16);
    Inc(At, 16);
  end;
end;

function OpenDistributed(const Data: TBytes; Packed_: Boolean): RawByteString;
var
  Parts: THwpRecords;
  Raw: RawByteString;
  Block: array[0..255] of Byte;
  Seed: LongWord;
  Key: TBlock;
  Value: Byte;
  I, Run: Integer;
  Body: TBytes;

  function Random: Integer;
  begin
    {$push}{$Q-}{$R-}
    Seed := LongWord(QWord(Seed) * 214013 + 2531011);
    {$pop}
    Result := (Seed shr 16) and $7FFF;
  end;

begin
  Raw := BytesToRaw(Copy(Data, 0, 300));
  Parts := ParseRecords(Raw);
  if (Length(Parts) = 0) or (Parts[0].Tag <> tagDistribution) or (Parts[0].Size < 256) then
    raise EHwpFile.Create('배포용 문서의 내용을 읽을 수 없습니다.');
  Move(Raw[Parts[0].DataStart], Block, 256);
  Seed := LEtoN(PLongWord(@Block)^);
  Run := 0;
  Value := 0;
  for I := 0 to 255 do
  begin
    if Run = 0 then
    begin
      Value := Random and $FF;
      Run := Random and 15 + 1;
    end;
    if I >= 4 then
      Block[I] := Block[I] xor Value;
    Dec(Run);
  end;
  Move(Block[4 + Block[0] and 15], Key, 16);
  Body := Copy(Data, Parts[0].Finish - 1, MaxInt);
  Decrypt(Body, Key);
  if Packed_ then
    Result := UnpackStream(Body)
  else
    Result := BytesToRaw(Body);
end;

end.
