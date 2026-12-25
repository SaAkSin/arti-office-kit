{ Pictures of black and white in the format JBIG2, which scanners make. The segments of a stream in
  a PDF file, and those that several streams share, are put together to one page. }
unit Office.Pdf.Jbig;

{$mode delphi}{$H+}

interface

uses
  SysUtils;

{ One bit for each point, in rows of whole bytes. 1 is black. Nil when nothing can be read. }
function JbigDecode(const Data, Globals: TBytes; Width, Height: Integer): TBytes;

type
  { Decodes bits that were packed by how likely they are. JPEG 2000 has the same kind. }
  TArithDecoder = record
  private
    Data: TBytes;
    Pos, Last: Integer;
    C, A: LongWord;
    CT: Integer;
    procedure ByteIn;
  public
    procedure Start(const AData: TBytes; From, Till: Integer);
    { Context has the state in its upper bits and the likelier bit in the lowest one. }
    function Bit(var Context: Byte): Integer;
  end;

implementation

uses
  Math, Office.Pdf.Fax;

{$R-}{$Q-}

type
  EJbig = class(Exception);

const
  Qe: array[0..46] of Word = ($5601, $3401, $1801, $0AC1, $0521, $0221, $5601, $5401, $4801,
    $3801, $3001, $2401, $1C01, $1601, $5601, $5401, $5101, $4801, $3801, $3401, $3001, $2801,
    $2401, $2201, $1C01, $1801, $1601, $1401, $1201, $1101, $0AC1, $09C1, $08A1, $0521, $0441,
    $02A1, $0221, $0141, $0111, $0085, $0049, $0025, $0015, $0009, $0005, $0001, $5601);
  NextMps: array[0..46] of Byte = (1, 2, 3, 4, 5, 38, 7, 8, 9, 10, 11, 12, 13, 29, 15, 16, 17,
    18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40,
    41, 42, 43, 44, 45, 45, 46);
  NextLps: array[0..46] of Byte = (1, 6, 9, 12, 29, 33, 6, 14, 14, 14, 17, 18, 20, 21, 14, 14,
    15, 16, 17, 18, 19, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
    37, 38, 39, 40, 41, 42, 43, 46);
  Switches: set of Byte = [0, 6, 14];

procedure TArithDecoder.ByteIn;
var
  Next: Integer;
begin
  if (Pos < Last) and (Data[Pos] = $FF) then
  begin
    Next := $FF;
    if Pos + 1 < Last then
      Next := Data[Pos + 1];
    if Next > $8F then
    begin
      C := C + $FF00;
      CT := 8;
    end
    else
    begin
      Inc(Pos);
      C := C + LongWord(Next) shl 9;
      CT := 7;
    end;
  end
  else
  begin
    Inc(Pos);
    if Pos < Last then
      C := C + LongWord(Data[Pos]) shl 8
    else
      C := C + $FF00;
    CT := 8;
  end;
end;

procedure TArithDecoder.Start(const AData: TBytes; From, Till: Integer);
begin
  Data := AData;
  Pos := From;
  Last := Min(Till, Length(AData));
  C := $FF shl 16;
  if Pos < Last then
    C := LongWord(Data[Pos]) shl 16;
  ByteIn;
  C := C shl 7;
  Dec(CT, 7);
  A := $8000;
end;

function TArithDecoder.Bit(var Context: Byte): Integer;
var
  State, Likely: Integer;
  Q: LongWord;
begin
  State := Context shr 1;
  Likely := Context and 1;
  Q := Qe[State];
  A := A - Q;
  if (C shr 16) < Q then
  begin
    if A < Q then
    begin
      Result := Likely;
      State := NextMps[State];
    end
    else
    begin
      Result := 1 - Likely;
      if State in Switches then
        Likely := 1 - Likely;
      State := NextLps[State];
    end;
    A := Q;
  end
  else
  begin
    C := C - Q shl 16;
    if A and $8000 <> 0 then Exit(Likely);
    if A < Q then
    begin
      Result := 1 - Likely;
      if State in Switches then
        Likely := 1 - Likely;
      State := NextLps[State];
    end
    else
    begin
      Result := Likely;
      State := NextMps[State];
    end;
  end;
  Context := State shl 1 or Likely;
  repeat
    if CT = 0 then
      ByteIn;
    A := A shl 1;
    C := C shl 1;
    Dec(CT);
  until A and $8000 <> 0;
end;

type
  { One byte for each point. Rows are small enough for that. }
  TBits = class
    W, H: Integer;
    P: TBytes;
    constructor Create(AW, AH: Integer);
    function At(X, Y: Integer): Integer; inline;
    procedure Draw(Other: TBits; X, Y, Operator_: Integer);
  end;
  TBitsList = array of TBits;

  TContexts = array of Byte;

  { Whole numbers, with contexts of their own for each use }
  TIntContexts = array[0..511] of Byte;

  TPoint8 = record
    X, Y: ShortInt;
  end;
  TPoints = array of TPoint8;

  THuffLine = record
    Low: Int64;
    Size, Range: Integer;
    Code: LongWord;
    IsLower, IsOut: Boolean;
  end;
  THuffTable = array of THuffLine;

  TBitReader = class
    Data: TBytes;
    Pos, Last, Bit: Integer;
    function Read(Count: Integer): LongWord;
    procedure Align;
    { False for the sign that there is no number }
    function Number(const Table: THuffTable; out Value: Int64): Boolean;
  end;

  TSegment = class
    Number: LongWord;
    Kind: Integer;
    Refs: array of LongWord;
    From, Till: Integer;
    Data: TBytes;
    Symbols: TBitsList;
    Table: THuffTable;
    Picture: TBits;
  end;

  TJbig = class
  private
    FAll: array of TBits;
    FSegments: array of TSegment;
    FPage: TBits;
    FData: TBytes;
    FPos: Integer;
    function NewBits(W, H: Integer): TBits;
    function U8: Integer;
    function U16: Integer;
    function U32: LongWord;
    function S8: ShortInt;
    function Find(Number: LongWord): TSegment;
    procedure ReadSegments(const Data: TBytes);
    procedure Run(Segment: TSegment);
    procedure ReadRegion(out W, H, X, Y, Operator_: Integer);
    function Generic(var Coder: TArithDecoder; var Contexts: TContexts; W, H, Template: Integer;
      Typical: Boolean; const Places: TPoints; Skip: TBits): TBits;
    function Refine(var Coder: TArithDecoder; var Contexts: TContexts; W, H, Template: Integer;
      Base: TBits; DX, DY: Integer; Typical: Boolean; const Places: TPoints): TBits;
    procedure GenericRegion(Segment: TSegment);
    procedure RefineRegion(Segment: TSegment);
    procedure SymbolDictionary(Segment: TSegment);
    procedure TextRegion(Segment: TSegment);
    procedure PatternDictionary(Segment: TSegment);
    procedure HalftoneRegion(Segment: TSegment);
    procedure Finish(Segment: TSegment; Bits: TBits; X, Y, Operator_: Integer);
  public
    destructor Destroy; override;
  end;

  { What a region of letters is told }
  TTextSetup = record
    W, H, Instances, Strips, LogStrips, SymbolBits, Corner, Operator_, Default_, Offset: Integer;
    Huffman, Refines, Transposed: Boolean;
    Template: Integer;
    Places: TPoints;
    Symbols: TBitsList;
    Codes: THuffTable;
    TableFS, TableDS, TableDT, TableRDW, TableRDH, TableRDX, TableRDY, TableRSize: THuffTable;
  end;

  TTextCoder = record
    IADT, IAFS, IADS, IAIT, IARI, IARDW, IARDH, IARDX, IARDY: TIntContexts;
    IAID: TContexts;
  end;

constructor TBits.Create(AW, AH: Integer);
begin
  inherited Create;
  if (AW < 0) or (AH < 0) or (Int64(AW) * AH > 400000000) then
    raise EJbig.Create('size');
  W := AW;
  H := AH;
  SetLength(P, W * H);
end;

function TBits.At(X, Y: Integer): Integer;
begin
  if (X < 0) or (Y < 0) or (X >= W) or (Y >= H) then Exit(0);
  Result := P[Y * W + X];
end;

procedure TBits.Draw(Other: TBits; X, Y, Operator_: Integer);
var
  I, J: Integer;
  D, S: PByte;
begin
  for J := Max(0, -Y) to Min(Other.H, H - Y) - 1 do
  begin
    I := Max(0, -X);
    if I >= Min(Other.W, W - X) then Exit;
    S := @Other.P[J * Other.W + I];
    D := @P[(Y + J) * W + X + I];
    for I := I to Min(Other.W, W - X) - 1 do
    begin
      case Operator_ of
        0: D^ := D^ or S^;
        1: D^ := D^ and S^;
        2: D^ := D^ xor S^;
        3: D^ := 1 xor D^ xor S^;
      else
        D^ := S^;
      end;
      Inc(D);
      Inc(S);
    end;
  end;
end;

{ Numbers }

function ReadInt(var Coder: TArithDecoder; var Contexts: TIntContexts; out Value: Integer): Boolean;
var
  Prev: Integer;

  function Next: Integer;
  begin
    Result := Coder.Bit(Contexts[Prev]);
    if Prev < 256 then
      Prev := Prev shl 1 or Result
    else
      Prev := ((Prev shl 1 or Result) and 511) or 256;
  end;

  function Bits(Count: Integer): Integer;
  begin
    Result := 0;
    while Count > 0 do
    begin
      Result := Result shl 1 or Next;
      Dec(Count);
    end;
  end;

var
  Sign: Integer;
begin
  Prev := 1;
  Sign := Next;
  if Next = 0 then
    Value := Bits(2)
  else if Next = 0 then
    Value := Bits(4) + 4
  else if Next = 0 then
    Value := Bits(6) + 20
  else if Next = 0 then
    Value := Bits(8) + 84
  else if Next = 0 then
    Value := Bits(12) + 340
  else
    Value := Bits(32) + 4436;
  Result := (Sign = 0) or (Value <> 0);
  if Sign <> 0 then
    Value := -Value;
end;

function ReadId(var Coder: TArithDecoder; var Contexts: TContexts; Size: Integer): Integer;
var
  I, Prev: Integer;
begin
  Prev := 1;
  for I := 1 to Size do
    Prev := Prev shl 1 or Coder.Bit(Contexts[Prev]);
  Result := Prev - 1 shl Size;
end;

function TBitReader.Read(Count: Integer): LongWord;
begin
  Result := 0;
  while Count > 0 do
  begin
    if Pos >= Last then
      raise EJbig.Create('end');
    Result := Result shl 1 or (Data[Pos] shr (7 - Bit)) and 1;
    Inc(Bit);
    if Bit = 8 then
    begin
      Bit := 0;
      Inc(Pos);
    end;
    Dec(Count);
  end;
end;

procedure TBitReader.Align;
begin
  if Bit > 0 then
  begin
    Bit := 0;
    Inc(Pos);
  end;
end;

function TBitReader.Number(const Table: THuffTable; out Value: Int64): Boolean;
var
  Code: LongWord;
  Size, I: Integer;
begin
  Code := 0;
  Size := 0;
  Value := 0;
  while Size < 32 do
  begin
    Code := Code shl 1 or Read(1);
    Inc(Size);
    for I := 0 to High(Table) do
      if (Table[I].Size = Size) and (Table[I].Code = Code) then
      begin
        if Table[I].IsOut then Exit(False);
        if Table[I].IsLower then
          Value := Table[I].Low - Read(Table[I].Range)
        else
          Value := Table[I].Low + Read(Table[I].Range);
        Exit(True);
      end;
  end;
  raise EJbig.Create('code');
end;

procedure GiveCodes(var Table: THuffTable);
var
  Counts: array[0..64] of Integer;
  Size, I: Integer;
  Code: LongWord;
begin
  FillChar(Counts, SizeOf(Counts), 0);
  for I := 0 to High(Table) do
    if Table[I].Size in [1..32] then
      Inc(Counts[Table[I].Size]);
  Code := 0;
  for Size := 1 to 32 do
  begin
    Code := (Code + LongWord(Counts[Size - 1])) shl 1;
    Counts[0] := 0;
    for I := 0 to High(Table) do
      if Table[I].Size = Size then
      begin
        Table[I].Code := Code;
        Inc(Code);
      end;
    Dec(Code, Counts[Size]);
  end;
end;

{ The tables that the standard has. Every line is the lowest number, the size of the code and
  that of the rest. L is the line below all others, H the one above, and O that for no number. }
function StandardTable(Index: Integer): THuffTable;
const
  Texts: array[1..15] of string = (
    '0 1 4;16 2 8;272 3 16;H65808 3 32',
    '0 1 0;1 2 0;2 3 0;3 4 3;11 5 6;H75 6 32;O 6 0',
    '-256 8 8;0 1 0;1 2 0;2 3 0;3 4 3;11 5 6;L-257 8 32;H75 7 32;O 6 0',
    '1 1 0;2 2 0;3 3 0;4 4 3;12 5 6;H76 5 32',
    '-255 7 8;1 1 0;2 2 0;3 3 0;4 4 3;12 5 6;L-256 7 32;H76 6 32',
    '-2048 5 10;-1024 4 9;-512 4 8;-256 4 7;-128 5 6;-64 5 5;-32 4 5;0 2 7;128 3 7;256 3 8;' +
    '512 4 9;1024 4 10;L-2049 6 32;H2048 6 32',
    '-1024 4 9;-512 3 8;-256 4 7;-128 5 6;-64 5 5;-32 4 5;0 4 5;32 5 5;64 5 6;128 4 7;256 3 8;' +
    '512 3 9;1024 3 10;L-1025 5 32;H2048 5 32',
    '-15 8 3;-7 9 1;-5 8 1;-3 9 0;-2 7 0;-1 4 0;0 2 1;2 5 0;3 6 0;4 3 4;20 6 1;22 4 4;38 4 5;' +
    '70 5 6;134 5 7;262 6 7;390 7 8;646 6 10;L-16 9 32;H1670 9 32;O 2 0',
    '-31 8 4;-15 9 2;-11 8 2;-7 9 1;-5 7 1;-3 4 1;-1 3 1;1 3 1;3 5 1;5 6 1;7 3 5;39 6 2;43 4 5;' +
    '75 4 6;139 5 7;267 5 8;523 6 8;779 7 9;1291 6 11;L-32 9 32;H3339 9 32;O 2 0',
    '-21 7 4;-5 8 0;-4 7 0;-3 5 0;-2 2 2;2 5 0;3 6 0;4 7 0;5 8 0;6 2 6;70 5 5;102 6 5;134 6 6;' +
    '198 6 7;326 6 8;582 6 9;1094 6 10;2118 7 11;L-22 8 32;H4166 8 32;O 2 0',
    '1 1 0;2 2 1;4 4 0;5 4 1;7 5 1;9 5 2;13 6 2;17 7 2;21 7 3;29 7 4;45 7 5;77 7 6;H141 7 32',
    '1 1 0;2 2 0;3 3 1;5 5 0;6 5 1;8 6 1;10 7 0;11 7 1;13 7 2;17 7 3;25 7 4;41 8 5;H73 8 32',
    '1 1 0;2 3 0;3 4 0;4 5 0;5 4 1;7 3 3;15 6 1;17 6 2;21 6 3;29 6 4;45 6 5;77 7 6;H141 7 32',
    '-2 3 0;-1 3 0;0 1 0;1 3 0;2 3 0',
    '-24 7 4;-8 6 2;-4 5 1;-2 4 0;-1 3 0;0 1 0;1 3 0;2 4 0;3 5 1;5 6 2;9 7 4;L-25 7 32;' +
    'H25 7 32');
var
  Text, Part: string;
  I, N, P: Integer;
  Line: THuffLine;
begin
  if (Index < 1) or (Index > 15) then
    raise EJbig.Create('table');
  Result := nil;
  Text := Texts[Index] + ';';
  while Text <> '' do
  begin
    I := Pos(';', Text);
    Part := Copy(Text, 1, I - 1);
    Delete(Text, 1, I);
    Line := Default(THuffLine);
    case Part[1] of
      'L': Line.IsLower := True;
      'O': Line.IsOut := True;
    end;
    if Part[1] in ['L', 'H', 'O'] then
      Delete(Part, 1, 1);
    Part := Trim(Part);
    if Line.IsOut then
      Part := '0 ' + Part;
    P := Pos(' ', Part);
    Line.Low := StrToInt(Copy(Part, 1, P - 1));
    Delete(Part, 1, P);
    P := Pos(' ', Part);
    Line.Size := StrToInt(Copy(Part, 1, P - 1));
    Line.Range := StrToInt(Copy(Part, P + 1, MaxInt));
    N := Length(Result);
    SetLength(Result, N + 1);
    Result[N] := Line;
  end;
  GiveCodes(Result);
end;

{ TJbig }

destructor TJbig.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(FAll) do
    FAll[I].Free;
  for I := 0 to High(FSegments) do
    FSegments[I].Free;
  inherited Destroy;
end;

function TJbig.NewBits(W, H: Integer): TBits;
begin
  Result := TBits.Create(W, H);
  SetLength(FAll, Length(FAll) + 1);
  FAll[High(FAll)] := Result;
end;

function TJbig.U8: Integer;
begin
  if FPos >= Length(FData) then
    raise EJbig.Create('end');
  Result := FData[FPos];
  Inc(FPos);
end;

function TJbig.U16: Integer;
begin
  Result := U8 shl 8;
  Result := Result or U8;
end;

function TJbig.U32: LongWord;
begin
  Result := LongWord(U16) shl 16;
  Result := Result or LongWord(U16);
end;

function TJbig.S8: ShortInt;
begin
  Result := ShortInt(U8);
end;

function TJbig.Find(Number: LongWord): TSegment;
var
  I: Integer;
begin
  for I := High(FSegments) downto 0 do
    if FSegments[I].Number = Number then Exit(FSegments[I]);
  Result := nil;
end;

procedure TJbig.ReadSegments(const Data: TBytes);
var
  Segment: TSegment;
  Flags, Count, I: Integer;
  Size: LongWord;
begin
  FData := Data;
  FPos := 0;
  while FPos + 11 <= Length(Data) do
  begin
    Segment := TSegment.Create;
    SetLength(FSegments, Length(FSegments) + 1);
    FSegments[High(FSegments)] := Segment;
    Segment.Number := U32;
    Flags := U8;
    Segment.Kind := Flags and 63;
    Count := U8;
    if Count shr 5 = 7 then
    begin
      Dec(FPos);
      Count := U32 and $1FFFFFFF;
      Inc(FPos, (Count + 8) div 8);
    end
    else
      Count := Count shr 5;
    if Count > 100000 then
      raise EJbig.Create('count');
    SetLength(Segment.Refs, Count);
    for I := 0 to Count - 1 do
      if Segment.Number <= 256 then
        Segment.Refs[I] := U8
      else if Segment.Number <= 65536 then
        Segment.Refs[I] := U16
      else
        Segment.Refs[I] := U32;
    if Flags and 64 <> 0 then
      U32
    else
      U8;
    Size := U32;
    Segment.Data := Data;
    Segment.From := FPos;
    if (Size = $FFFFFFFF) or (Int64(Size) + FPos > Length(Data)) then
      Segment.Till := Length(Data)
    else
      Segment.Till := FPos + Int64(Size);
    Run(Segment);
    FData := Data;
    FPos := Segment.Till;
  end;
end;

procedure TJbig.Run(Segment: TSegment);
var
  Flags, Prefix, Range, I: Integer;
  Reader: TBitReader;
  Low, High_, At: Int64;
  Line: THuffLine;
  Page: TBits;

  procedure Add;
  begin
    SetLength(Segment.Table, Length(Segment.Table) + 1);
    Segment.Table[High(Segment.Table)] := Line;
  end;

begin
  case Segment.Kind of
    0: SymbolDictionary(Segment);
    4, 6, 7: TextRegion(Segment);
    16: PatternDictionary(Segment);
    20, 22, 23: HalftoneRegion(Segment);
    36, 38, 39: GenericRegion(Segment);
    40, 42, 43: RefineRegion(Segment);
    48:
      begin
        { The size of the page is known, but it may begin black. }
        I := U32;
        Low := U32;
        U32;
        U32;
        Flags := U8;
        if (FPage = nil) or (I > FPage.W) or (Low <> $FFFFFFFF) and (Low > FPage.H) then
        begin
          if Low = $FFFFFFFF then
            Low := FPage.H;
          Page := NewBits(I, Low);
          FPage := Page;
        end;
        if Flags and 4 <> 0 then
          FillChar(FPage.P[0], Length(FPage.P), 1);
      end;
    53:
      begin
        Flags := U8;
        Low := LongInt(U32);
        High_ := LongInt(U32);
        Prefix := (Flags shr 1) and 7 + 1;
        Range := (Flags shr 4) and 7 + 1;
        Reader := TBitReader.Create;
        try
          Reader.Data := FData;
          Reader.Pos := FPos;
          Reader.Last := Segment.Till;
          At := Low;
          while At < High_ do
          begin
            Line := Default(THuffLine);
            Line.Size := Reader.Read(Prefix);
            Line.Range := Reader.Read(Range);
            Line.Low := At;
            Add;
            At := At + Int64(1) shl Line.Range;
          end;
          Line := Default(THuffLine);
          Line.IsLower := True;
          Line.Size := Reader.Read(Prefix);
          Line.Range := 32;
          Line.Low := Low - 1;
          Add;
          Line := Default(THuffLine);
          Line.Size := Reader.Read(Prefix);
          Line.Range := 32;
          Line.Low := High_;
          Add;
          if Flags and 1 <> 0 then
          begin
            Line := Default(THuffLine);
            Line.IsOut := True;
            Line.Size := Reader.Read(Prefix);
            Add;
          end;
        finally
          Reader.Free;
        end;
        GiveCodes(Segment.Table);
      end;
  end;
end;

procedure TJbig.ReadRegion(out W, H, X, Y, Operator_: Integer);
begin
  W := U32;
  H := U32;
  X := U32;
  Y := U32;
  Operator_ := U8 and 7;
end;

procedure TJbig.Finish(Segment: TSegment; Bits: TBits; X, Y, Operator_: Integer);
begin
  { Regions of the first kind of each are only for others to use. }
  if Segment.Kind in [4, 20, 36, 40] then
    Segment.Picture := Bits
  else if FPage <> nil then
    FPage.Draw(Bits, X, Y, Operator_);
end;

function TJbig.Generic(var Coder: TArithDecoder; var Contexts: TContexts; W, H,
  Template: Integer; Typical: Boolean; const Places: TPoints; Skip: TBits): TBits;
const
  { The points that tell the context, from the highest bit. 100 stands for those that the file
    places. }
  Near0: array[0..15, 0..1] of ShortInt = ((100, 3), (-1, -2), (0, -2), (1, -2), (100, 2),
    (100, 1), (-2, -1), (-1, -1), (0, -1), (1, -1), (2, -1), (100, 0), (-4, 0), (-3, 0), (-2, 0),
    (-1, 0));
  Near1: array[0..12, 0..1] of ShortInt = ((-1, -2), (0, -2), (1, -2), (2, -2), (-2, -1),
    (-1, -1), (0, -1), (1, -1), (2, -1), (100, 0), (-3, 0), (-2, 0), (-1, 0));
  Near2: array[0..9, 0..1] of ShortInt = ((-1, -2), (0, -2), (1, -2), (-2, -1), (-1, -1),
    (0, -1), (1, -1), (100, 0), (-2, 0), (-1, 0));
  Near3: array[0..9, 0..1] of ShortInt = ((-3, -1), (-2, -1), (-1, -1), (0, -1), (1, -1),
    (100, 0), (-4, 0), (-3, 0), (-2, 0), (-1, 0));
  Flat: array[0..3] of Integer = ($9B25, $0795, $00E5, $0195);
var
  Near: TPoints;
  X, Y, I, Context, Same, N: Integer;
  Offsets: array[0..15] of Integer;
  Dest: PByte;
  Low, High_: Integer;

  procedure Add(DX, DY: Integer);
  begin
    if DX = 100 then
      Near[N] := Places[DY]
    else
    begin
      Near[N].X := DX;
      Near[N].Y := DY;
    end;
    Inc(N);
  end;

begin
  Result := NewBits(W, H);
  SetLength(Near, 16);
  N := 0;
  case Template of
    0: for I := 0 to High(Near0) do Add(Near0[I, 0], Near0[I, 1]);
    1: for I := 0 to High(Near1) do Add(Near1[I, 0], Near1[I, 1]);
    2: for I := 0 to High(Near2) do Add(Near2[I, 0], Near2[I, 1]);
  else
    for I := 0 to High(Near3) do Add(Near3[I, 0], Near3[I, 1]);
  end;
  Low := 0;
  High_ := 0;
  for I := 0 to N - 1 do
  begin
    Offsets[I] := Near[I].Y * W + Near[I].X;
    Low := Min(Low, Near[I].X);
    High_ := Max(High_, Near[I].X);
  end;
  Same := 0;
  for Y := 0 to H - 1 do
  begin
    if Typical then
    begin
      Same := Same xor Coder.Bit(Contexts[Flat[Template]]);
      if Same <> 0 then
      begin
        if Y > 0 then
          Move(Result.P[(Y - 1) * W], Result.P[Y * W], W);
        Continue;
      end;
    end;
    for X := 0 to W - 1 do
    begin
      if (Skip <> nil) and (Skip.At(X, Y) <> 0) then Continue;
      Dest := @Result.P[Y * W + X];
      Context := 0;
      if (X + Low >= 0) and (X + High_ < W) and (Y >= 2) and (Template < 4) then
      begin
        for I := 0 to N - 1 do
          if Y + Near[I].Y >= 0 then
            Context := Context shl 1 or Dest[Offsets[I]]
          else
            Context := Context shl 1;
      end
      else
        for I := 0 to N - 1 do
          Context := Context shl 1 or Result.At(X + Near[I].X, Y + Near[I].Y);
      Dest^ := Coder.Bit(Contexts[Context]);
    end;
  end;
end;

function TJbig.Refine(var Coder: TArithDecoder; var Contexts: TContexts; W, H,
  Template: Integer; Base: TBits; DX, DY: Integer; Typical: Boolean;
  const Places: TPoints): TBits;
var
  X, Y, Context, Same, I, J, V: Integer;
  All: Boolean;

  procedure Add(Bit: Integer);
  begin
    Context := Context shl 1 or Bit;
  end;

begin
  Result := NewBits(W, H);
  Same := 0;
  for Y := 0 to H - 1 do
  begin
    if Typical then
      if Template = 0 then
        Same := Same xor Coder.Bit(Contexts[$100])
      else
        Same := Same xor Coder.Bit(Contexts[$080]);
    for X := 0 to W - 1 do
    begin
      if Same <> 0 then
      begin
        V := Base.At(X - DX, Y - DY);
        All := True;
        for J := -1 to 1 do
          for I := -1 to 1 do
            if Base.At(X - DX + I, Y - DY + J) <> V then
              All := False;
        if All then
        begin
          Result.P[Y * W + X] := V;
          Continue;
        end;
      end;
      Context := 0;
      if Template = 0 then
      begin
        Add(Result.At(X + Places[0].X, Y + Places[0].Y));
        Add(Result.At(X, Y - 1));
        Add(Result.At(X + 1, Y - 1));
        Add(Result.At(X - 1, Y));
        Add(Base.At(X - DX + Places[1].X, Y - DY + Places[1].Y));
        Add(Base.At(X - DX, Y - DY - 1));
        Add(Base.At(X - DX + 1, Y - DY - 1));
        Add(Base.At(X - DX - 1, Y - DY));
        Add(Base.At(X - DX, Y - DY));
        Add(Base.At(X - DX + 1, Y - DY));
        Add(Base.At(X - DX - 1, Y - DY + 1));
        Add(Base.At(X - DX, Y - DY + 1));
        Add(Base.At(X - DX + 1, Y - DY + 1));
      end
      else
      begin
        Add(Result.At(X - 1, Y - 1));
        Add(Result.At(X, Y - 1));
        Add(Result.At(X + 1, Y - 1));
        Add(Result.At(X - 1, Y));
        Add(Base.At(X - DX, Y - DY - 1));
        Add(Base.At(X - DX - 1, Y - DY));
        Add(Base.At(X - DX, Y - DY));
        Add(Base.At(X - DX + 1, Y - DY));
        Add(Base.At(X - DX, Y - DY + 1));
        Add(Base.At(X - DX + 1, Y - DY + 1));
      end;
      Result.P[Y * W + X] := Coder.Bit(Contexts[Context]);
    end;
  end;
end;

function FaxBits(Owner: TJbig; const Data: TBytes; From, W, H: Integer; out End_: Integer): TBits;
var
  Setup: TFaxSetup;
  Rows: TBytes;
  X, Y: Integer;
begin
  Setup := Default(TFaxSetup);
  Setup.K := -1;
  Setup.Columns := W;
  Setup.Rows := H;
  Setup.BlackIsOne := True;
  Rows := FaxDecodeAt(Data, From, Setup, End_);
  Result := Owner.NewBits(W, H);
  for Y := 0 to H - 1 do
    for X := 0 to W - 1 do
      Result.P[Y * W + X] := (Rows[Y * ((W + 7) div 8) + X shr 3] shr (7 - X and 7)) and 1;
end;

procedure TJbig.GenericRegion(Segment: TSegment);
var
  W, H, X, Y, Operator_, Flags, Template, I, End_: Integer;
  Places: TPoints;
  Coder: TArithDecoder;
  Contexts: TContexts;
begin
  ReadRegion(W, H, X, Y, Operator_);
  Flags := U8;
  if Flags and 1 <> 0 then
  begin
    Finish(Segment, FaxBits(Self, FData, FPos, W, H, End_), X, Y, Operator_);
    Exit;
  end;
  Template := (Flags shr 1) and 3;
  if Template = 0 then
    SetLength(Places, 4)
  else
    SetLength(Places, 1);
  for I := 0 to High(Places) do
  begin
    Places[I].X := S8;
    Places[I].Y := S8;
  end;
  SetLength(Contexts, 65536);
  Coder.Start(FData, FPos, Segment.Till);
  Finish(Segment, Generic(Coder, Contexts, W, H, Template, Flags and 8 <> 0, Places, nil), X, Y,
    Operator_);
end;

procedure TJbig.RefineRegion(Segment: TSegment);
var
  W, H, X, Y, Operator_, Flags, I: Integer;
  Places: TPoints;
  Coder: TArithDecoder;
  Contexts: TContexts;
  Base: TBits;
  Other: TSegment;
begin
  ReadRegion(W, H, X, Y, Operator_);
  Flags := U8;
  Places := nil;
  if Flags and 1 = 0 then
  begin
    SetLength(Places, 2);
    for I := 0 to 1 do
    begin
      Places[I].X := S8;
      Places[I].Y := S8;
    end;
  end;
  Base := nil;
  for I := 0 to High(Segment.Refs) do
  begin
    Other := Find(Segment.Refs[I]);
    if (Other <> nil) and (Other.Picture <> nil) then
      Base := Other.Picture;
  end;
  if Base = nil then
  begin
    { What the page has there }
    Base := NewBits(W, H);
    if FPage <> nil then
      Base.Draw(FPage, -X, -Y, 4);
  end;
  SetLength(Contexts, 8192);
  Coder.Start(FData, FPos, Segment.Till);
  Finish(Segment, Refine(Coder, Contexts, W, H, Flags and 1, Base, 0, 0, Flags and 2 <> 0,
    Places), X, Y, Operator_);
end;

function LogOf(Value: Integer): Integer;
begin
  Result := 0;
  while Int64(1) shl Result < Value do
    Inc(Result);
end;

{ The letters of a region, by either kind of codes }
function ReadLetters(Owner: TJbig; const Setup: TTextSetup; var Coder: TArithDecoder;
  var Text: TTextCoder; var RefineContexts: TContexts; Reader: TBitReader): TBits;
var
  StripT, FirstS, S, T, Count, Id, W, H, X, Y, V, RDW, RDH, RDX, RDY, Size: Integer;
  Big: Int64;
  Symbol: TBits;
  IsFirst: Boolean;
  Inner: TArithDecoder;

  procedure Need(Good: Boolean);
  begin
    if not Good then
      raise EJbig.Create('number');
  end;

  function Next(const Table: THuffTable; var Contexts: TIntContexts; out Value: Integer): Boolean;
  begin
    if Setup.Huffman then
    begin
      Result := Reader.Number(Table, Big);
      Value := Big;
    end
    else
      Result := ReadInt(Coder, Contexts, Value);
  end;

begin
  Result := Owner.NewBits(Setup.W, Setup.H);
  if Setup.Default_ <> 0 then
    FillChar(Result.P[0], Length(Result.P), 1);
  Need(Next(Setup.TableDT, Text.IADT, StripT));
  StripT := -StripT * Setup.Strips;
  FirstS := 0;
  Count := 0;
  while Count < Setup.Instances do
  begin
    Need(Next(Setup.TableDT, Text.IADT, V));
    Inc(StripT, V * Setup.Strips);
    IsFirst := True;
    S := 0;
    while True do
    begin
      if IsFirst then
      begin
        Need(Next(Setup.TableFS, Text.IAFS, V));
        Inc(FirstS, V);
        S := FirstS;
        IsFirst := False;
      end
      else
      begin
        if not Next(Setup.TableDS, Text.IADS, V) then Break;
        Inc(S, V + Setup.Offset);
      end;
      T := 0;
      if Setup.Strips > 1 then
        if Setup.Huffman then
          T := Reader.Read(Setup.LogStrips)
        else
          Need(ReadInt(Coder, Text.IAIT, T));
      Inc(T, StripT);
      if Setup.Huffman then
      begin
        Need(Reader.Number(Setup.Codes, Big));
        Id := Big;
      end
      else
        Id := ReadId(Coder, Text.IAID, Setup.SymbolBits);
      if (Id < 0) or (Id > High(Setup.Symbols)) then
        raise EJbig.Create('symbol');
      Symbol := Setup.Symbols[Id];
      V := 0;
      if Setup.Refines then
        if Setup.Huffman then
          V := Reader.Read(1)
        else
          Need(ReadInt(Coder, Text.IARI, V));
      if V <> 0 then
      begin
        Need(Next(Setup.TableRDW, Text.IARDW, RDW));
        Need(Next(Setup.TableRDH, Text.IARDH, RDH));
        Need(Next(Setup.TableRDX, Text.IARDX, RDX));
        Need(Next(Setup.TableRDY, Text.IARDY, RDY));
        if Setup.Huffman then
        begin
          Need(Reader.Number(Setup.TableRSize, Big));
          Size := Big;
          Reader.Align;
          Inner.Start(Reader.Data, Reader.Pos, Reader.Last);
          Symbol := Owner.Refine(Inner, RefineContexts, Symbol.W + RDW, Symbol.H + RDH,
            Setup.Template, Symbol, Floor(RDW / 2) + RDX, Floor(RDH / 2) + RDY, False,
            Setup.Places);
          Inc(Reader.Pos, Size);
        end
        else
          Symbol := Owner.Refine(Coder, RefineContexts, Symbol.W + RDW, Symbol.H + RDH,
            Setup.Template, Symbol, Floor(RDW / 2) + RDX, Floor(RDH / 2) + RDY, False,
            Setup.Places);
      end;
      W := Symbol.W;
      H := Symbol.H;
      { The corners are bottom left, top left, bottom right and top right. }
      if not Setup.Transposed and (Setup.Corner >= 2) then
        Inc(S, W - 1)
      else if Setup.Transposed and not Odd(Setup.Corner) then
        Inc(S, H - 1);
      if Setup.Transposed then
      begin
        X := T;
        Y := S;
      end
      else
      begin
        X := S;
        Y := T;
      end;
      if Setup.Corner >= 2 then
        Dec(X, W - 1);
      if not Odd(Setup.Corner) then
        Dec(Y, H - 1);
      Result.Draw(Symbol, X, Y, Setup.Operator_);
      if not Setup.Transposed and (Setup.Corner < 2) then
        Inc(S, W - 1)
      else if Setup.Transposed and Odd(Setup.Corner) then
        Inc(S, H - 1);
      Inc(Count);
      if Count > Setup.Instances then Break;
    end;
  end;
end;

procedure TJbig.TextRegion(Segment: TSegment);
var
  Setup: TTextSetup;
  X, Y, RegionOp, Flags, HuffFlags, I, J, Run, Code, TableAt: Integer;
  Coder: TArithDecoder;
  Text: ^TTextCoder;
  Contexts: TContexts;
  Reader: TBitReader;
  Other: TSegment;
  Lines: THuffTable;
  Value: Int64;
  Bits: TBits;

  function OwnTable: THuffTable;
  var
    K, N: Integer;
  begin
    N := 0;
    for K := 0 to High(Segment.Refs) do
    begin
      Other := Find(Segment.Refs[K]);
      if (Other <> nil) and (Other.Kind = 53) then
      begin
        if N = TableAt then
        begin
          Inc(TableAt);
          Exit(Other.Table);
        end;
        Inc(N);
      end;
    end;
    raise EJbig.Create('table');
  end;

  function Choose(Which: Integer; const Standard: array of Integer): THuffTable;
  begin
    if Which <= High(Standard) then
      Result := StandardTable(Standard[Which])
    else
      Result := OwnTable;
  end;

begin
  Setup := Default(TTextSetup);
  ReadRegion(Setup.W, Setup.H, X, Y, RegionOp);
  Flags := U16;
  Setup.Huffman := Flags and 1 <> 0;
  Setup.Refines := Flags and 2 <> 0;
  Setup.LogStrips := (Flags shr 2) and 3;
  Setup.Strips := 1 shl Setup.LogStrips;
  Setup.Corner := (Flags shr 4) and 3;
  Setup.Transposed := Flags and 64 <> 0;
  Setup.Operator_ := (Flags shr 7) and 3;
  Setup.Default_ := (Flags shr 9) and 1;
  Setup.Offset := (Flags shr 10) and 31;
  if Setup.Offset > 15 then
    Dec(Setup.Offset, 32);
  Setup.Template := (Flags shr 15) and 1;
  HuffFlags := 0;
  if Setup.Huffman then
    HuffFlags := U16;
  if Setup.Refines and (Setup.Template = 0) then
  begin
    SetLength(Setup.Places, 2);
    for I := 0 to 1 do
    begin
      Setup.Places[I].X := S8;
      Setup.Places[I].Y := S8;
    end;
  end;
  Setup.Instances := U32;
  for I := 0 to High(Segment.Refs) do
  begin
    Other := Find(Segment.Refs[I]);
    if (Other <> nil) and (Other.Kind = 0) then
    begin
      J := Length(Setup.Symbols);
      SetLength(Setup.Symbols, J + Length(Other.Symbols));
      for J := J to High(Setup.Symbols) do
        Setup.Symbols[J] := Other.Symbols[J - Length(Setup.Symbols) + Length(Other.Symbols)];
    end;
  end;
  Setup.SymbolBits := LogOf(Length(Setup.Symbols));
  SetLength(Contexts, 8192);
  New(Text);
  Reader := TBitReader.Create;
  try
    FillChar(Text^, SizeOf(Text^) - SizeOf(Text^.IAID), 0);
    Pointer(Text^.IAID) := nil;
    SetLength(Text^.IAID, 2 shl Setup.SymbolBits);
    Reader.Data := FData;
    Reader.Pos := FPos;
    Reader.Last := Segment.Till;
    if Setup.Huffman then
    begin
      TableAt := 0;
      Setup.TableFS := Choose(HuffFlags and 3, [6, 7]);
      Setup.TableDS := Choose((HuffFlags shr 2) and 3, [8, 9, 10]);
      Setup.TableDT := Choose((HuffFlags shr 4) and 3, [11, 12, 13]);
      Setup.TableRDW := Choose((HuffFlags shr 6) and 3, [14, 15]);
      Setup.TableRDH := Choose((HuffFlags shr 8) and 3, [14, 15]);
      Setup.TableRDX := Choose((HuffFlags shr 10) and 3, [14, 15]);
      Setup.TableRDY := Choose((HuffFlags shr 12) and 3, [14, 15]);
      Setup.TableRSize := Choose((HuffFlags shr 14) and 1, [1]);
      { The sizes of the codes of the letters are packed themselves. }
      SetLength(Lines, 35);
      for I := 0 to 34 do
      begin
        Lines[I] := Default(THuffLine);
        Lines[I].Low := I;
        Lines[I].Size := Reader.Read(4);
      end;
      GiveCodes(Lines);
      SetLength(Setup.Codes, Length(Setup.Symbols));
      I := 0;
      while I < Length(Setup.Codes) do
      begin
        Reader.Number(Lines, Value);
        Code := Value;
        Run := 1;
        J := 0;
        case Code of
          32:
            begin
              Run := Reader.Read(2) + 3;
              if I > 0 then
                J := Setup.Codes[I - 1].Size;
            end;
          33: Run := Reader.Read(3) + 3;
          34: Run := Reader.Read(7) + 11;
        else
          J := Code;
        end;
        while (Run > 0) and (I < Length(Setup.Codes)) do
        begin
          Setup.Codes[I] := Default(THuffLine);
          Setup.Codes[I].Low := I;
          Setup.Codes[I].Size := J;
          Inc(I);
          Dec(Run);
        end;
      end;
      GiveCodes(Setup.Codes);
      Reader.Align;
    end
    else
      Coder.Start(FData, FPos, Segment.Till);
    Bits := ReadLetters(Self, Setup, Coder, Text^, Contexts, Reader);
    Finish(Segment, Bits, X, Y, RegionOp);
  finally
    Reader.Free;
    Dispose(Text);
  end;
end;

procedure TJbig.SymbolDictionary(Segment: TSegment);
var
  Flags, Template, RefineTemplate, Exported, NewCount, I, J, Decoded, HeightClass, V, SymWidth,
    TotalWidth, First, Instances, Bits, Id, RDX, RDY, Size, End_, Run, X, Y, TableAt: Integer;
  Huffman, Refines, Flag: Boolean;
  Places, RefinePlaces: TPoints;
  Symbols: TBitsList;
  Widths: array of Integer;
  Contexts, RefineContexts: TContexts;
  IADH, IADW, IAAI, IAEX: TIntContexts;
  Coder: TArithDecoder;
  Text: ^TTextCoder;
  Setup: TTextSetup;
  Reader: TBitReader;
  TableDH, TableDW, TableSize, TableAgg: THuffTable;
  Other: TSegment;
  All, Bitmap: TBits;
  Value: Int64;

  function OwnTable: THuffTable;
  var
    K, N: Integer;
  begin
    N := 0;
    for K := 0 to High(Segment.Refs) do
    begin
      Other := Find(Segment.Refs[K]);
      if (Other <> nil) and (Other.Kind = 53) then
      begin
        if N = TableAt then
        begin
          Inc(TableAt);
          Exit(Other.Table);
        end;
        Inc(N);
      end;
    end;
    raise EJbig.Create('table');
  end;

  function Next(const Table: THuffTable; var Ints: TIntContexts; out Number: Integer): Boolean;
  begin
    if Huffman then
    begin
      Result := Reader.Number(Table, Value);
      Number := Value;
    end
    else
      Result := ReadInt(Coder, Ints, Number);
  end;

begin
  Flags := U16;
  Huffman := Flags and 1 <> 0;
  Refines := Flags and 2 <> 0;
  Template := (Flags shr 10) and 3;
  RefineTemplate := (Flags shr 12) and 1;
  if not Huffman then
  begin
    if Template = 0 then
      SetLength(Places, 4)
    else
      SetLength(Places, 1);
    for I := 0 to High(Places) do
    begin
      Places[I].X := S8;
      Places[I].Y := S8;
    end;
  end;
  if Refines and (RefineTemplate = 0) then
  begin
    SetLength(RefinePlaces, 2);
    for I := 0 to 1 do
    begin
      RefinePlaces[I].X := S8;
      RefinePlaces[I].Y := S8;
    end;
  end;
  Exported := U32;
  NewCount := U32;
  Symbols := nil;
  for I := 0 to High(Segment.Refs) do
  begin
    Other := Find(Segment.Refs[I]);
    if (Other <> nil) and (Other.Kind = 0) then
      for J := 0 to High(Other.Symbols) do
      begin
        SetLength(Symbols, Length(Symbols) + 1);
        Symbols[High(Symbols)] := Other.Symbols[J];
      end;
  end;
  First := Length(Symbols);
  if (NewCount < 0) or (NewCount > 1000000) then
    raise EJbig.Create('count');
  SetLength(Symbols, First + NewCount);
  SetLength(Widths, NewCount);
  SetLength(Contexts, 65536);
  SetLength(RefineContexts, 8192);
  FillChar(IADH, SizeOf(IADH), 0);
  FillChar(IADW, SizeOf(IADW), 0);
  FillChar(IAAI, SizeOf(IAAI), 0);
  FillChar(IAEX, SizeOf(IAEX), 0);
  Bits := LogOf(Length(Symbols));
  if Huffman then
    Bits := Max(Bits, 1);
  New(Text);
  Reader := TBitReader.Create;
  try
    FillChar(Text^, SizeOf(Text^) - SizeOf(Text^.IAID), 0);
    Pointer(Text^.IAID) := nil;
    SetLength(Text^.IAID, 2 shl Bits);
    Reader.Data := FData;
    Reader.Pos := FPos;
    Reader.Last := Segment.Till;
    if Huffman then
    begin
      TableAt := 0;
      case (Flags shr 2) and 3 of
        0: TableDH := StandardTable(4);
        1: TableDH := StandardTable(5);
      else
        TableDH := OwnTable;
      end;
      case (Flags shr 4) and 3 of
        0: TableDW := StandardTable(2);
        1: TableDW := StandardTable(3);
      else
        TableDW := OwnTable;
      end;
      if Flags and 64 = 0 then
        TableSize := StandardTable(1)
      else
        TableSize := OwnTable;
      if Flags and 128 = 0 then
        TableAgg := StandardTable(1)
      else
        TableAgg := OwnTable;
    end
    else
      Coder.Start(FData, FPos, Segment.Till);
    Decoded := 0;
    HeightClass := 0;
    while Decoded < NewCount do
    begin
      if not Next(TableDH, IADH, V) then
        raise EJbig.Create('height');
      Inc(HeightClass, V);
      SymWidth := 0;
      TotalWidth := 0;
      J := Decoded;
      while Next(TableDW, IADW, V) do
      begin
        if Decoded >= NewCount then
          raise EJbig.Create('width');
        Inc(SymWidth, V);
        Inc(TotalWidth, SymWidth);
        if not Huffman or Refines then
        begin
          if not Refines then
            Bitmap := Generic(Coder, Contexts, SymWidth, HeightClass, Template, False, Places, nil)
          else
          begin
            Next(TableAgg, IAAI, Instances);
            if Instances <> 1 then
            begin
              Setup := Default(TTextSetup);
              Setup.W := SymWidth;
              Setup.H := HeightClass;
              Setup.Instances := Instances;
              Setup.Strips := 1;
              Setup.SymbolBits := Bits;
              Setup.Corner := 1;
              Setup.Huffman := Huffman;
              Setup.Refines := True;
              Setup.Template := RefineTemplate;
              Setup.Places := RefinePlaces;
              Setup.Symbols := Copy(Symbols, 0, First + Decoded);
              if Huffman then
              begin
                Setup.TableFS := StandardTable(6);
                Setup.TableDS := StandardTable(8);
                Setup.TableDT := StandardTable(11);
                Setup.TableRDW := StandardTable(15);
                Setup.TableRDH := StandardTable(15);
                Setup.TableRDX := StandardTable(15);
                Setup.TableRDY := StandardTable(15);
                Setup.TableRSize := StandardTable(1);
                SetLength(Setup.Codes, First + Decoded);
                for I := 0 to High(Setup.Codes) do
                begin
                  Setup.Codes[I] := Default(THuffLine);
                  Setup.Codes[I].Low := I;
                  Setup.Codes[I].Size := Bits;
                  Setup.Codes[I].Code := I;
                end;
              end;
              Bitmap := ReadLetters(Self, Setup, Coder, Text^, RefineContexts, Reader);
            end
            else
            begin
              if Huffman then
              begin
                Id := Reader.Read(Bits);
                Reader.Number(StandardTable(15), Value);
                RDX := Value;
                Reader.Number(StandardTable(15), Value);
                RDY := Value;
                Reader.Number(StandardTable(1), Value);
                Size := Value;
                Reader.Align;
                Coder.Start(FData, Reader.Pos, Segment.Till);
              end
              else
              begin
                Id := ReadId(Coder, Text^.IAID, Bits);
                ReadInt(Coder, Text^.IARDX, RDX);
                ReadInt(Coder, Text^.IARDY, RDY);
                Size := 0;
              end;
              if Id >= First + Decoded then
                raise EJbig.Create('symbol');
              Bitmap := Refine(Coder, RefineContexts, SymWidth, HeightClass, RefineTemplate,
                Symbols[Id], RDX, RDY, False, RefinePlaces);
              Inc(Reader.Pos, Size);
            end;
          end;
          Symbols[First + Decoded] := Bitmap;
        end
        else
          Widths[Decoded] := SymWidth;
        Inc(Decoded);
      end;
      if Huffman and not Refines then
      begin
        { All letters of one height are one picture. }
        Reader.Number(TableSize, Value);
        Reader.Align;
        if Value = 0 then
        begin
          All := NewBits(TotalWidth, HeightClass);
          for Y := 0 to HeightClass - 1 do
          begin
            for X := 0 to TotalWidth - 1 do
              All.P[Y * TotalWidth + X] := Reader.Read(1);
            Reader.Align;
          end;
        end
        else
        begin
          All := FaxBits(Self, FData, Reader.Pos, TotalWidth, HeightClass, End_);
          Inc(Reader.Pos, Value);
        end;
        X := 0;
        for J := J to Decoded - 1 do
        begin
          Symbols[First + J] := NewBits(Widths[J], HeightClass);
          Symbols[First + J].Draw(All, -X, 0, 4);
          Inc(X, Widths[J]);
        end;
      end;
    end;
    { Which of all letters others may use }
    I := 0;
    Flag := False;
    if Huffman then
      TableAgg := StandardTable(1);
    while I < Length(Symbols) do
    begin
      if not Next(TableAgg, IAEX, Run) or (Run < 0) or (I + Run > Length(Symbols)) then Break;
      if Flag then
        for J := I to I + Run - 1 do
        begin
          SetLength(Segment.Symbols, Length(Segment.Symbols) + 1);
          Segment.Symbols[High(Segment.Symbols)] := Symbols[J];
        end;
      Inc(I, Run);
      Flag := not Flag;
    end;
    if Length(Segment.Symbols) > Exported then
      SetLength(Segment.Symbols, Max(Exported, 0));
  finally
    Reader.Free;
    Dispose(Text);
  end;
end;

procedure TJbig.PatternDictionary(Segment: TSegment);
var
  Flags, W, H, Last, I, End_, Template: Integer;
  Places: TPoints;
  Coder: TArithDecoder;
  Contexts: TContexts;
  All: TBits;
begin
  Flags := U8;
  W := U8;
  H := U8;
  Last := U32;
  if (Last < 0) or (Last > 65535) then
    raise EJbig.Create('count');
  Template := (Flags shr 1) and 3;
  if Flags and 1 <> 0 then
    All := FaxBits(Self, FData, FPos, (Last + 1) * W, H, End_)
  else
  begin
    SetLength(Places, 4);
    Places[0].X := -W;
    Places[0].Y := 0;
    Places[1].X := -3;
    Places[1].Y := -1;
    Places[2].X := 2;
    Places[2].Y := -2;
    Places[3].X := -2;
    Places[3].Y := -2;
    SetLength(Contexts, 65536);
    Coder.Start(FData, FPos, Segment.Till);
    All := Generic(Coder, Contexts, (Last + 1) * W, H, Template, False, Places, nil);
  end;
  SetLength(Segment.Symbols, Last + 1);
  for I := 0 to Last do
  begin
    Segment.Symbols[I] := NewBits(W, H);
    Segment.Symbols[I].Draw(All, -I * W, 0, 4);
  end;
end;

procedure TJbig.HalftoneRegion(Segment: TSegment);
var
  W, H, X, Y, RegionOp, Flags, Template, Operator_, GridW, GridH, GridX, GridY, StepX, StepY,
    Bits, I, M, N, End_, PX, PY: Integer;
  Other: TSegment;
  Patterns: TBitsList;
  Page, Skip, Plane, Last: TBits;
  Gray: array of Integer;
  Places: TPoints;
  Coder: TArithDecoder;
  Contexts: TContexts;
begin
  ReadRegion(W, H, X, Y, RegionOp);
  Flags := U8;
  Template := (Flags shr 1) and 3;
  Operator_ := (Flags shr 4) and 7;
  GridW := U32;
  GridH := U32;
  GridX := LongInt(U32);
  GridY := LongInt(U32);
  StepX := U16;
  StepY := U16;
  Patterns := nil;
  for I := 0 to High(Segment.Refs) do
  begin
    Other := Find(Segment.Refs[I]);
    if (Other <> nil) and (Other.Kind = 16) then
      Patterns := Other.Symbols;
  end;
  if Patterns = nil then Exit;
  Page := NewBits(W, H);
  if Flags and 128 <> 0 then
    FillChar(Page.P[0], Length(Page.P), 1);
  Skip := nil;
  if Flags and 8 <> 0 then
  begin
    Skip := NewBits(GridW, GridH);
    for M := 0 to GridH - 1 do
      for N := 0 to GridW - 1 do
      begin
        PX := SarLongint(GridX + M * StepY + N * StepX, 8);
        PY := SarLongint(GridY + M * StepX - N * StepY, 8);
        if (PX + Patterns[0].W <= 0) or (PX >= W) or (PY + Patterns[0].H <= 0) or (PY >= H) then
          Skip.P[M * GridW + N] := 1;
      end;
  end;
  Bits := LogOf(Length(Patterns));
  SetLength(Places, 4);
  Places[0].X := 3;
  if Template > 1 then
    Places[0].X := 2;
  Places[0].Y := -1;
  Places[1].X := -3;
  Places[1].Y := -1;
  Places[2].X := 2;
  Places[2].Y := -2;
  Places[3].X := -2;
  Places[3].Y := -2;
  SetLength(Contexts, 65536);
  if Flags and 1 = 0 then
    Coder.Start(FData, FPos, Segment.Till);
  if Int64(GridW) * GridH > 100000000 then
    raise EJbig.Create('size');
  SetLength(Gray, GridW * GridH);
  Last := nil;
  for I := Bits - 1 downto 0 do
  begin
    if Flags and 1 <> 0 then
    begin
      Plane := FaxBits(Self, FData, FPos, GridW, GridH, End_);
      FPos := End_;
    end
    else
      Plane := Generic(Coder, Contexts, GridW, GridH, Template, False, Places, Skip);
    { Each plane tells what differs from the one before. }
    if Last <> nil then
      Plane.Draw(Last, 0, 0, 2);
    for M := 0 to High(Gray) do
      Gray[M] := Gray[M] or Plane.P[M] shl I;
    Last := Plane;
  end;
  for M := 0 to GridH - 1 do
    for N := 0 to GridW - 1 do
      Page.Draw(Patterns[Min(Gray[M * GridW + N], High(Patterns))],
        SarLongint(GridX + M * StepY + N * StepX, 8),
        SarLongint(GridY + M * StepX - N * StepY, 8), Operator_);
  Finish(Segment, Page, X, Y, RegionOp);
end;

function JbigDecode(const Data, Globals: TBytes; Width, Height: Integer): TBytes;
var
  Jbig: TJbig;
  X, Y, Row: Integer;
  Good: Boolean;
begin
  Result := nil;
  Jbig := TJbig.Create;
  try
    Good := True;
    try
      Jbig.FPage := Jbig.NewBits(Width, Height);
      if Globals <> nil then
        Jbig.ReadSegments(Globals);
      Jbig.ReadSegments(Data);
    except
      { What was read until then is shown. }
      on E: Exception do
        Good := False;
    end;
    if not Good and (Jbig.FPage = nil) then Exit;
    Row := (Width + 7) div 8;
    SetLength(Result, Row * Height);
    for Y := 0 to Min(Height, Jbig.FPage.H) - 1 do
      for X := 0 to Min(Width, Jbig.FPage.W) - 1 do
        if Jbig.FPage.P[Y * Jbig.FPage.W + X] <> 0 then
          Result[Y * Row + X shr 3] := Result[Y * Row + X shr 3] or $80 shr (X and 7);
  finally
    Jbig.Free;
  end;
end;

end.
