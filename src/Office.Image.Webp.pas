{ Reading WebP files, with and without loss, and writing them without loss. It follows the crate
  image-webp 0.2.5, which the image engine uses (MIT or Apache-2.0), and the descriptions of the
  format in RFC 6386 and RFC 9649. }
unit Office.Image.Webp;

{$mode delphi}{$H+}

interface

uses
  SysUtils;

type
  EWebp = class(Exception);

  TWebpFile = record
    Width, Height: Integer;
    { Red, green, blue and alpha for each point }
    Pixels: TBytes;
    IsAnimated: Boolean;
    Icc, Exif: TBytes;
  end;

function DecodeWebp(const Data: TBytes): TWebpFile;
{ Pixels has red, green, blue and alpha for each point. No side may be longer than 16384. }
function EncodeWebp(const Pixels: TBytes; Width, Height: Integer; HasAlpha: Boolean; const Icc,
  Exif: TBytes): TBytes;

implementation

uses
  Math, Office.Image.WebpTables;

{ The places in the files are checked by hand. }
{$R-}{$Q-}

type
  TLongWords = array of LongWord;

procedure Broken(const What: string);
begin
  raise EWebp.Create('the WebP file is damaged: ' + What);
end;

{ Files without loss }

const
  CodeLengthOrder: array[0..18] of Byte = (17, 18, 0, 1, 2, 3, 4, 5, 16, 6, 7, 8, 9, 10, 11, 12,
    13, 14, 15);
  { The places near a point, as X and Y }
  Nearby: array[0..239] of ShortInt = (
    0, 1, 1, 0, 1, 1, -1, 1, 0, 2, 2, 0, 1, 2, -1, 2, 2, 1, -2, 1, 2, 2, -2, 2, 0, 3, 3, 0, 1, 3,
    -1, 3, 3, 1, -3, 1, 2, 3, -2, 3, 3, 2, -3, 2, 0, 4, 4, 0, 1, 4, -1, 4, 4, 1, -4, 1, 3, 3, -3,
    3, 2, 4, -2, 4, 4, 2, -4, 2, 0, 5, 3, 4, -3, 4, 4, 3, -4, 3, 5, 0, 1, 5, -1, 5, 5, 1, -5, 1, 2,
    5, -2, 5, 5, 2, -5, 2, 4, 4, -4, 4, 3, 5, -3, 5, 5, 3, -5, 3, 0, 6, 6, 0, 1, 6, -1, 6, 6, 1,
    -6, 1, 2, 6, -2, 6, 6, 2, -6, 2, 4, 5, -4, 5, 5, 4, -5, 4, 3, 6, -3, 6, 6, 3, -6, 3, 0, 7, 7,
    0, 1, 7, -1, 7, 5, 5, -5, 5, 7, 1, -7, 1, 4, 6, -4, 6, 6, 4, -6, 4, 2, 7, -2, 7, 7, 2, -7, 2,
    3, 7, -3, 7, 7, 3, -7, 3, 5, 6, -5, 6, 6, 5, -6, 5, 8, 0, 4, 7, -4, 7, 7, 4, -7, 4, 8, 1, 8, 2,
    6, 6, -6, 6, 8, 3, 5, 7, -5, 7, 7, 5, -7, 5, 8, 4, 6, 7, -6, 7, 7, 6, -7, 6, 8, 5, 7, 7, -7, 7,
    8, 6, 8, 7);
  FastBits = 9;

type
  { The codes of one alphabet }
  TPrefixCode = record
    { For the next 9 bits: the symbol and the length of its code. Zero when it is longer. }
    Fast: array of Word;
    { The one symbol that needs no bits, or -1 }
    Only: Integer;
    Count: array[0..15] of Word;
    Symbols: array of Word;
  end;
  PPrefixCode = ^TPrefixCode;
  TCodeGroup = array[0..4] of TPrefixCode;

  TTransform = record
    Kind, Bits: Integer;
    Data: TLongWords;
  end;

  TLosslessReader = class
  private
    FData: PByte;
    FSize, FAt: Integer;
    FBuffer: QWord;
    FBits: Integer;
    procedure Fill; inline;
    function Bits(Count: Integer): LongWord;
    function Symbol(const Code: TPrefixCode): Integer; inline;
    function SlowSymbol(const Code: TPrefixCode): Integer;
    function ReadCode(Size: Integer): TPrefixCode;
    function Distance(Prefix: Integer): Integer; inline;
    function ReadStream(Width, Height: Integer; IsMain: Boolean): TLongWords;
  public
    constructor Create(Data: PByte; Size: Integer);
    { The points, whose sizes come from outside in the file of the opaqueness }
    function Read(Width, Height: Integer; HasHeader: Boolean): TLongWords;
  end;

function Shrunk(Size, Bits: Integer): Integer; inline;
begin
  Result := (Size + (1 shl Bits) - 1) shr Bits;
end;

{ False when the lengths do not make up a full set of codes }
function MakeCode(const Lengths: array of Byte; out Code: TPrefixCode): Boolean;
var
  I, J, Len, Left, Used, Step, Mirrored: Integer;
  Next, Offsets: array[0..16] of Integer;
  Value: Integer;
begin
  FillChar(Code.Count, SizeOf(Code.Count), 0);
  Code.Only := -1;
  Code.Fast := nil;
  Code.Symbols := nil;
  Used := 0;
  for I := 0 to High(Lengths) do
    if Lengths[I] > 0 then
    begin
      Inc(Code.Count[Lengths[I]]);
      Inc(Used);
      Value := I;
    end;
  if Used = 0 then Exit(False);
  if Used = 1 then
  begin
    Code.Only := Value;
    Exit(True);
  end;
  Left := 1;
  for I := 1 to 15 do
  begin
    Left := Left * 2 - Code.Count[I];
    if Left < 0 then Exit(False);
  end;
  if Left > 0 then Exit(False);
  Offsets[1] := 0;
  Next[1] := 0;
  for I := 1 to 15 do
  begin
    Offsets[I + 1] := Offsets[I] + Code.Count[I];
    Next[I + 1] := (Next[I] + Code.Count[I]) * 2;
  end;
  SetLength(Code.Symbols, Used);
  SetLength(Code.Fast, 1 shl FastBits);
  for I := 0 to High(Lengths) do
  begin
    Len := Lengths[I];
    if Len = 0 then Continue;
    Code.Symbols[Offsets[Len]] := I;
    Inc(Offsets[Len]);
    if Len <= FastBits then
    begin
      Mirrored := 0;
      for J := 0 to Len - 1 do
        if Next[Len] and (1 shl J) <> 0 then
          Mirrored := Mirrored or 1 shl (Len - 1 - J);
      Step := 1 shl Len;
      J := Mirrored;
      while J < 1 shl FastBits do
      begin
        Code.Fast[J] := I shl 4 or Len;
        Inc(J, Step);
      end;
    end;
    Inc(Next[Len]);
  end;
  Result := True;
end;

constructor TLosslessReader.Create(Data: PByte; Size: Integer);
begin
  inherited Create;
  FData := Data;
  FSize := Size;
end;

{ At least 32 bits, unless the file ends. What comes after its end is zero, but only for a while. }
procedure TLosslessReader.Fill;
begin
  while FBits <= 56 do
  begin
    if FAt < FSize then
      FBuffer := FBuffer or QWord(FData[FAt]) shl FBits
    else if FAt > FSize + 8 then
      Broken('it ends too early');
    Inc(FAt);
    Inc(FBits, 8);
  end;
end;

function TLosslessReader.Bits(Count: Integer): LongWord;
begin
  if FBits < Count then
    Fill;
  Result := FBuffer and (QWord(1) shl Count - 1);
  FBuffer := FBuffer shr Count;
  Dec(FBits, Count);
end;

function TLosslessReader.SlowSymbol(const Code: TPrefixCode): Integer;
var
  Len, Value, First, Index, N: Integer;
begin
  Value := 0;
  First := 0;
  Index := 0;
  for Len := 1 to 15 do
  begin
    Value := Value or (Integer(FBuffer shr (Len - 1)) and 1);
    N := Code.Count[Len];
    if Value - N < First then
    begin
      FBuffer := FBuffer shr Len;
      Dec(FBits, Len);
      Exit(Code.Symbols[Index + Value - First]);
    end;
    Inc(Index, N);
    First := (First + N) shl 1;
    Value := Value shl 1;
  end;
  Broken('a code is wrong');
  Result := 0;
end;

function TLosslessReader.Symbol(const Code: TPrefixCode): Integer;
var
  Entry: Integer;
begin
  if Code.Only >= 0 then Exit(Code.Only);
  if FBits < 15 then
    Fill;
  Entry := Code.Fast[FBuffer and (1 shl FastBits - 1)];
  if Entry = 0 then Exit(SlowSymbol(Code));
  FBuffer := FBuffer shr (Entry and 15);
  Dec(FBits, Entry and 15);
  Result := Entry shr 4;
end;

function TLosslessReader.ReadCode(Size: Integer): TPrefixCode;
var
  Lengths: array of Byte;
  First: array[0..18] of Byte;
  Table: TPrefixCode;
  I, N, Most, Previous, Len, Times: Integer;
begin
  if Bits(1) = 1 then
  begin
    N := Bits(1) + 1;
    if Bits(1) = 1 then
      I := Bits(8)
    else
      I := Bits(1);
    if I >= Size then Broken('a symbol is too large');
    SetLength(Lengths, Size);
    Lengths[I] := 1;
    if N = 2 then
    begin
      N := Bits(8);
      if N >= Size then Broken('a symbol is too large');
      Lengths[N] := 1;
    end;
    MakeCode(Lengths, Result);
    Exit;
  end;
  FillChar(First, SizeOf(First), 0);
  for I := 0 to Bits(4) + 3 do
    First[CodeLengthOrder[I]] := Bits(3);
  if not MakeCode(First, Table) then Broken('the codes do not fit');
  Most := Size;
  if Bits(1) = 1 then
  begin
    N := 2 + 2 * Bits(3);
    Most := 2 + Bits(N);
    if Most > Size then Broken('there are too many codes');
  end;
  SetLength(Lengths, Size);
  Previous := 8;
  I := 0;
  while (I < Size) and (Most > 0) do
  begin
    Dec(Most);
    Len := Symbol(Table);
    if Len < 16 then
    begin
      Lengths[I] := Len;
      Inc(I);
      if Len <> 0 then
        Previous := Len;
      Continue;
    end;
    case Len of
      16: Times := Bits(2) + 3;
      17: Times := Bits(3) + 3;
    else
      Times := Bits(7) + 11;
    end;
    if I + Times > Size then Broken('there are too many codes');
    if Len = 16 then
      Len := Previous
    else
      Len := 0;
    while Times > 0 do
    begin
      Lengths[I] := Len;
      Inc(I);
      Dec(Times);
    end;
  end;
  if not MakeCode(Lengths, Result) then Broken('the codes do not fit');
end;

function TLosslessReader.Distance(Prefix: Integer): Integer;
var
  Extra: Integer;
begin
  if Prefix < 4 then Exit(Prefix + 1);
  Extra := (Prefix - 2) shr 1;
  Result := (2 + Prefix and 1) shl Extra + Integer(Bits(Extra)) + 1;
end;

function TLosslessReader.ReadStream(Width, Height: Integer; IsMain: Boolean): TLongWords;
const
  AlphabetSizes: array[0..4] of Integer = (280, 256, 256, 256, 40);
var
  CacheBits, MetaBits, MetaWidth, Groups, I, J, Size, Total, At, Next, X, Y, Code, Len, Back: Integer;
  Cache, Meta: TLongWords;
  Codes: array of TCodeGroup;
  Group: ^TCodeGroup;
  Color: LongWord;

  procedure Remember(C: LongWord); inline;
  begin
    { As alpha, red, green and blue }
    Cache[LongWord($1E35A7BD * (C and $FF00FF00 or (C and $FF) shl 16 or C shr 16 and $FF)) shr
      (32 - CacheBits)] := C;
  end;

begin
  CacheBits := 0;
  if Bits(1) = 1 then
  begin
    CacheBits := Bits(4);
    if (CacheBits < 1) or (CacheBits > 11) then Broken('the color cache is wrong');
    SetLength(Cache, 1 shl CacheBits);
  end;
  MetaBits := 0;
  MetaWidth := 1;
  Groups := 1;
  if IsMain and (Bits(1) = 1) then
  begin
    MetaBits := Bits(3) + 2;
    MetaWidth := Shrunk(Width, MetaBits);
    Meta := ReadStream(MetaWidth, Shrunk(Height, MetaBits), False);
    for I := 0 to High(Meta) do
    begin
      { Red and green }
      Meta[I] := (Meta[I] and $FF) shl 8 or Meta[I] shr 8 and $FF;
      Groups := Max(Groups, Meta[I] + 1);
    end;
  end;
  SetLength(Codes, Groups);
  for I := 0 to Groups - 1 do
    for J := 0 to 4 do
    begin
      Size := AlphabetSizes[J];
      if (J = 0) and (CacheBits > 0) then
        Inc(Size, 1 shl CacheBits);
      Codes[I][J] := ReadCode(Size);
    end;
  Total := Width * Height;
  SetLength(Result, Total);
  At := 0;
  Next := 0;
  Group := @Codes[0];
  while At < Total do
  begin
    if At >= Next then
      if MetaBits = 0 then
        Next := Total
      else
      begin
        X := At mod Width;
        Y := At div Width;
        Next := Min(X or (1 shl MetaBits - 1), Width - 1) + Y * Width + 1;
        Group := @Codes[Meta[(Y shr MetaBits) * MetaWidth + X shr MetaBits]];
      end;
    Code := Symbol(Group^[0]);
    if Code < 256 then
    begin
      Color := Symbol(Group^[1]) or Code shl 8;
      Color := Color or LongWord(Symbol(Group^[2])) shl 16;
      Color := Color or LongWord(Symbol(Group^[3])) shl 24;
      Result[At] := Color;
      if CacheBits > 0 then
        Remember(Color);
      Inc(At);
    end
    else if Code < 280 then
    begin
      Len := Distance(Code - 256);
      Back := Distance(Symbol(Group^[4]));
      if Back > 120 then
        Dec(Back, 120)
      else
        Back := Max(Nearby[Back * 2 - 2] + Nearby[Back * 2 - 1] * Width, 1);
      if (Back > At) or (Len > Total - At) then Broken('a part is copied from nowhere');
      for I := At to At + Len - 1 do
      begin
        Result[I] := Result[I - Back];
        if CacheBits > 0 then
          Remember(Result[I]);
      end;
      Inc(At, Len);
    end
    else
    begin
      if Code - 280 > High(Cache) then Broken('a color was never kept');
      Color := Cache[Code - 280];
      Result[At] := Color;
      Inc(At);
    end;
  end;
end;

function Sum(A, B: LongWord): LongWord; inline;
begin
  Result := ((A and $FF00FF) + (B and $FF00FF)) and $FF00FF or ((A and $FF00FF00) +
    (B and $FF00FF00)) and $FF00FF00;
end;

function Average(A, B: LongWord): LongWord; inline;
begin
  Result := (A and B) + ((A xor B) and $FEFEFEFE) shr 1;
end;

{ Whichever of the point to the left and the one above is nearer to what a slope would give }
function Nearer(L, T, C: LongWord): LongWord;
var
  I, A, B: Integer;
begin
  A := 0;
  B := 0;
  for I := 0 to 3 do
  begin
    Inc(A, Abs(Integer(T shr (8 * I) and $FF) - Integer(C shr (8 * I) and $FF)));
    Inc(B, Abs(Integer(L shr (8 * I) and $FF) - Integer(C shr (8 * I) and $FF)));
  end;
  if A < B then
    Result := L
  else
    Result := T;
end;

function Slope(L, T, C: LongWord): LongWord;
var
  I: Integer;
begin
  Result := 0;
  for I := 0 to 3 do
    Result := Result or LongWord(EnsureRange(Integer(L shr (8 * I) and $FF) +
      Integer(T shr (8 * I) and $FF) - Integer(C shr (8 * I) and $FF), 0, 255)) shl (8 * I);
end;

function HalfSlope(L, T, C: LongWord): LongWord;
var
  I, A: Integer;
begin
  Result := 0;
  for I := 0 to 3 do
  begin
    A := (Integer(L shr (8 * I) and $FF) + Integer(T shr (8 * I) and $FF)) div 2;
    Result := Result or LongWord(EnsureRange(A + (A - Integer(C shr (8 * I) and $FF)) div 2, 0,
      255)) shl (8 * I);
  end;
end;

procedure UndoPredictor(var P: TLongWords; Width, Height: Integer; const T: TTransform);
var
  X, Y, Last, Across: Integer;
  Cur, Up: PLongWord;
  Mode: Integer;
  Guess, L: LongWord;
begin
  P[0] := Sum(P[0], $FF000000);
  for X := 1 to Width - 1 do
    P[X] := Sum(P[X], P[X - 1]);
  Across := Shrunk(Width, T.Bits);
  for Y := 1 to Height - 1 do
  begin
    Cur := @P[Y * Width];
    Up := Cur - Width;
    L := Sum(Cur^, Up^);
    Cur^ := L;
    X := 1;
    while X < Width do
    begin
      Mode := T.Data[(Y shr T.Bits) * Across + X shr T.Bits] shr 8 and $FF;
      Last := Min((X shr T.Bits + 1) shl T.Bits, Width) - 1;
      for X := X to Last do
      begin
        case Mode of
          0: Guess := $FF000000;
          1: Guess := L;
          2: Guess := Up[X];
          3: Guess := Up[X + 1];
          4: Guess := Up[X - 1];
          5: Guess := Average(Average(L, Up[X + 1]), Up[X]);
          6: Guess := Average(L, Up[X - 1]);
          7: Guess := Average(L, Up[X]);
          8: Guess := Average(Up[X - 1], Up[X]);
          9: Guess := Average(Up[X], Up[X + 1]);
          10: Guess := Average(Average(L, Up[X - 1]), Average(Up[X], Up[X + 1]));
          11: Guess := Nearer(L, Up[X], Up[X - 1]);
          12: Guess := Slope(L, Up[X], Up[X - 1]);
          13: Guess := HalfSlope(L, Up[X], Up[X - 1]);
        else
          Guess := 0;
        end;
        L := Sum(Cur[X], Guess);
        Cur[X] := L;
      end;
      X := Last + 1;
    end;
  end;
end;

procedure UndoColors(var P: TLongWords; Width, Height: Integer; const T: TTransform);
var
  X, Y, Across, R, G, B: Integer;
  C, M: LongWord;
begin
  Across := Shrunk(Width, T.Bits);
  for Y := 0 to Height - 1 do
    for X := 0 to Width - 1 do
    begin
      M := T.Data[(Y shr T.Bits) * Across + X shr T.Bits];
      C := P[Y * Width + X];
      G := ShortInt(C shr 8);
      R := Integer(C and $FF) + SarLongint(ShortInt(M shr 16) * G, 5);
      B := Integer(C shr 16 and $FF) + SarLongint(ShortInt(M shr 8) * G, 5) +
        SarLongint(ShortInt(M) * ShortInt(R), 5);
      P[Y * Width + X] := C and $FF00FF00 or LongWord(R and $FF) or LongWord(B and $FF) shl 16;
    end;
end;

function TLosslessReader.Read(Width, Height: Integer; HasHeader: Boolean): TLongWords;
var
  List: array of TTransform;
  Seen, Kind, Full, Packed_, I, X, Y, Index: Integer;
  T: ^TTransform;
  Plain: TLongWords;
begin
  if HasHeader then
    if (Bits(8) <> $2F) or (Bits(14) + 1 <> LongWord(Width)) or
      (Bits(14) + 1 <> LongWord(Height)) or (Bits(4) shr 1 <> 0) then
      Broken('its start is wrong');
  Full := Width;
  Seen := 0;
  while Bits(1) = 1 do
  begin
    Kind := Bits(2);
    if Seen and (1 shl Kind) <> 0 then Broken('a step comes twice');
    Seen := Seen or 1 shl Kind;
    SetLength(List, Length(List) + 1);
    T := @List[High(List)];
    T.Kind := Kind;
    case Kind of
      0, 1:
        begin
          T.Bits := Bits(3) + 2;
          T.Data := ReadStream(Shrunk(Width, T.Bits), Shrunk(Height, T.Bits), False);
        end;
      3:
        begin
          I := Bits(8) + 1;
          T.Data := ReadStream(I, 1, False);
          for X := 1 to I - 1 do
            T.Data[X] := Sum(T.Data[X], T.Data[X - 1]);
          if I <= 2 then
            T.Bits := 3
          else if I <= 4 then
            T.Bits := 2
          else if I <= 16 then
            T.Bits := 1
          else
            T.Bits := 0;
          { Places after the last color are clear. }
          SetLength(T.Data, 256);
          Width := Shrunk(Width, T.Bits);
        end;
    end;
  end;
  Result := ReadStream(Width, Height, True);
  for I := High(List) downto 0 do
    case List[I].Kind of
      0: UndoPredictor(Result, Width, Height, List[I]);
      1: UndoColors(Result, Width, Height, List[I]);
      2:
        for X := 0 to High(Result) do
        begin
          Y := Result[X] shr 8 and $FF;
          Result[X] := Sum(Result[X], LongWord(Y or Y shl 16));
        end;
      3:
        begin
          Packed_ := List[I].Bits;
          SetLength(Plain, Full * Height);
          for Y := 0 to Height - 1 do
            for X := 0 to Full - 1 do
            begin
              Index := Result[Y * Width + X shr Packed_] shr 8 and $FF;
              if Packed_ > 0 then
                Index := Index shr ((X and (1 shl Packed_ - 1)) * (8 shr Packed_)) and
                  (1 shl (8 shr Packed_) - 1);
              Plain[Y * Full + X] := List[I].Data[Index];
            end;
          Result := Plain;
          Plain := nil;
          Width := Full;
        end;
    end;
end;

{ Files with loss }

type
  TBoolReader = record
    Data, Stop: PByte;
    Value: QWord;
    Range, Bits, Missing: Integer;
    procedure Start(From: PByte; Size: Integer);
    procedure Load;
    function Bool(Chance: Integer): Boolean; inline;
    function Number(Count: Integer): Integer;
    function Signed(Count: Integer): Integer;
  end;
  PBoolReader = ^TBoolReader;

  TBlockValues = array[0..15] of Integer;
  PBlockValues = ^TBlockValues;

  TMacroBlock = record
    Modes: array[0..15] of Byte;
    Luma, Chroma, Segment: Byte;
    IsSkipped, HasValues: Boolean;
  end;

  TNeighbor = record
    Modes: array[0..3] of Byte;
    Full: array[0..8] of Byte;
  end;

  TSegment = record
    IsDelta: Boolean;
    Quantizer, Filter: Integer;
    { The steps: for the first value and the others }
    Y, Y2, UV: array[0..1] of Integer;
  end;

  TLossyReader = class
  private
    FHead: TBoolReader;
    FParts: array[0..7] of TBoolReader;
    FPartCount: Integer;
    FAcross, FDown: Integer;
    FHasSegments, FHasMap, FIsSimple, FHasDeltas: Boolean;
    FSegments: array[0..3] of TSegment;
    FMapChances: array[0..2] of Integer;
    FLevel, FSharpness, FRefDelta, FModeDelta, FSkipChance: Integer;
    FTokens: array[0..1055] of Byte;
    FTop: array of TNeighbor;
    FLeft: TNeighbor;
    FBlocks: array of TMacroBlock;
    FValues: array[0..24] of TBlockValues;
    { The planes have a row above and a column to the left. }
    FY, FU, FV: TBytes;
    procedure ReadHeader(Data: PByte; Size: Integer);
    procedure ReadModes(X: Integer; out Block: TMacroBlock);
    function ReadValues(var Part: TBoolReader; var Block: TBlockValues; Kind, Near: Integer;
      const Steps: array of Integer): Boolean;
    procedure ReadBlock(var Part: TBoolReader; X: Integer; var Block: TMacroBlock);
    procedure Predict(X, Y: Integer; const Block: TMacroBlock);
    procedure Smooth(X, Y: Integer; const Block: TMacroBlock);
  public
    Width, Height: Integer;
    procedure Read(Data: PByte; Size: Integer);
    procedure Paint(Dest: PByte);
  end;

procedure TBoolReader.Start(From: PByte; Size: Integer);
begin
  Data := From;
  Stop := From + Max(Size, 0);
  Value := 0;
  Range := 255;
  Bits := -8;
  Missing := 0;
  Load;
end;

procedure TBoolReader.Load;
begin
  while Bits <= 40 do
  begin
    Value := Value shl 8;
    if Data < Stop then
    begin
      Value := Value or Data^;
      Inc(Data);
    end
    else
    begin
      Inc(Missing);
      if Missing > 16 then Broken('it ends too early');
    end;
    Inc(Bits, 8);
  end;
end;

function TBoolReader.Bool(Chance: Integer): Boolean;
var
  Split: Integer;
  Big: QWord;
begin
  if Bits < 0 then
    Load;
  Split := 1 + ((Range - 1) * Chance) shr 8;
  Big := QWord(Split) shl Bits;
  Result := Value >= Big;
  if Result then
  begin
    Dec(Range, Split);
    Dec(Value, Big);
  end
  else
    Range := Split;
  while Range < 128 do
  begin
    Range := Range shl 1;
    Dec(Bits);
  end;
end;

function TBoolReader.Number(Count: Integer): Integer;
begin
  Result := 0;
  while Count > 0 do
  begin
    Result := Result shl 1 or Ord(Bool(128));
    Dec(Count);
  end;
end;

function TBoolReader.Signed(Count: Integer): Integer;
begin
  Result := 0;
  if not Bool(128) then Exit;
  Result := Number(Count);
  if Bool(128) then
    Result := -Result;
end;

const
  { The ways to guess the points }
  ByMean = 0;
  FromAbove = 1;
  FromLeft = 2;
  BySlope = 3;
  ByParts = 4;
  PartMean = 0;
  PartSlope = 1;
  PartAbove = 2;
  PartLeft = 3;

procedure TLossyReader.ReadHeader(Data: PByte; Size: Integer);
var
  Tag, First, I, N, Base, Rest: Integer;
  YAc, YDc, Y2Dc, Y2Ac, UvDc, UvAc: Integer;
  IsWhole: Boolean;
  At: PByte;

  function Dc(Index: Integer): Integer;
  begin
    Result := DcSteps[EnsureRange(Index, 0, 127)];
  end;

  function Ac(Index: Integer): Integer;
  begin
    Result := AcSteps[EnsureRange(Index, 0, 127)];
  end;

begin
  if Size < 10 then Broken('it ends too early');
  Tag := Data[0] or Data[1] shl 8 or Data[2] shl 16;
  if Tag and 1 <> 0 then Broken('it does not start with a whole picture');
  if (Data[3] <> $9D) or (Data[4] <> 1) or (Data[5] <> $2A) then Broken('its start is wrong');
  Width := (Data[6] or Data[7] shl 8) and $3FFF;
  Height := (Data[8] or Data[9] shl 8) and $3FFF;
  if (Width = 0) or (Height = 0) then Broken('it has no points');
  FAcross := (Width + 15) div 16;
  FDown := (Height + 15) div 16;
  First := Tag shr 5;
  if First > Size - 10 then Broken('it ends too early');
  FHead.Start(Data + 10, First);
  if FHead.Number(1) <> 0 then Broken('its colors are not known');
  FHead.Number(1);
  FHasSegments := FHead.Bool(128);
  if FHasSegments then
  begin
    FHasMap := FHead.Bool(128);
    if FHead.Bool(128) then
    begin
      IsWhole := FHead.Bool(128);
      for I := 0 to 3 do
      begin
        FSegments[I].IsDelta := not IsWhole;
        FSegments[I].Quantizer := FHead.Signed(7);
      end;
      for I := 0 to 3 do
        FSegments[I].Filter := FHead.Signed(6);
    end;
    if FHasMap then
      for I := 0 to 2 do
        if FHead.Bool(128) then
          FMapChances[I] := FHead.Number(8)
        else
          FMapChances[I] := 255;
  end;
  FIsSimple := FHead.Bool(128);
  FLevel := FHead.Number(6);
  FSharpness := FHead.Number(3);
  FHasDeltas := FHead.Bool(128);
  if FHasDeltas and FHead.Bool(128) then
  begin
    { Only the first of each four counts for whole pictures. }
    FRefDelta := FHead.Signed(6);
    for I := 1 to 3 do
      FHead.Signed(6);
    FModeDelta := FHead.Signed(6);
    for I := 1 to 3 do
      FHead.Signed(6);
  end;
  FPartCount := 1 shl FHead.Number(2);
  At := Data + 10 + First;
  Rest := Size - 10 - First - 3 * (FPartCount - 1);
  if Rest < 0 then Broken('it ends too early');
  for I := 0 to FPartCount - 1 do
  begin
    N := Rest;
    if I < FPartCount - 1 then
      N := Min(N, At[I * 3] or At[I * 3 + 1] shl 8 or At[I * 3 + 2] shl 16);
    FParts[I].Start(Data + Size - Rest, N);
    Dec(Rest, N);
  end;
  YAc := FHead.Number(7);
  YDc := FHead.Signed(4);
  Y2Dc := FHead.Signed(4);
  Y2Ac := FHead.Signed(4);
  UvDc := FHead.Signed(4);
  UvAc := FHead.Signed(4);
  for I := 0 to 3 do
  begin
    Base := YAc;
    if FHasSegments then
      if FSegments[I].IsDelta then
        Inc(Base, FSegments[I].Quantizer)
      else
        Base := FSegments[I].Quantizer;
    FSegments[I].Y[0] := Dc(Base + YDc);
    FSegments[I].Y[1] := Ac(Base);
    FSegments[I].Y2[0] := Dc(Base + Y2Dc) * 2;
    FSegments[I].Y2[1] := Max(Ac(Base + Y2Ac) * 155 div 100, 8);
    FSegments[I].UV[0] := Min(Dc(Base + UvDc), 132);
    FSegments[I].UV[1] := Ac(Base + UvAc);
  end;
  FHead.Number(1);
  for I := 0 to High(FTokens) do
  begin
    FTokens[I] := TokenChances[I];
    if FHead.Bool(UpdateChances[I]) then
      FTokens[I] := FHead.Number(8);
  end;
  FSkipChance := -1;
  if FHead.Bool(128) then
    FSkipChance := FHead.Number(8);
end;

procedure TLossyReader.ReadModes(X: Integer; out Block: TMacroBlock);
var
  I, Mode, Down, Across: Integer;
  P: PByte;
const
  { What the other ways count as beside a block of parts }
  AsPart: array[0..3] of Byte = (PartMean, PartAbove, PartLeft, PartSlope);
begin
  FillChar(Block, SizeOf(Block), 0);
  if FHasSegments and FHasMap then
    if FHead.Bool(FMapChances[0]) then
      Block.Segment := 2 + Ord(FHead.Bool(FMapChances[2]))
    else
      Block.Segment := Ord(FHead.Bool(FMapChances[1]));
  Block.IsSkipped := (FSkipChance >= 0) and FHead.Bool(FSkipChance);
  if not FHead.Bool(145) then
    Block.Luma := ByParts
  else if not FHead.Bool(156) then
    Block.Luma := Ord(FHead.Bool(163))
  else
    Block.Luma := 2 + Ord(FHead.Bool(128));
  if Block.Luma = ByParts then
    for Down := 0 to 3 do
      for Across := 0 to 3 do
      begin
        P := @ModeChances[(FTop[X].Modes[Across] * 10 + FLeft.Modes[Down]) * 9];
        if not FHead.Bool(P[0]) then
          Mode := PartMean
        else if not FHead.Bool(P[1]) then
          Mode := PartSlope
        else if not FHead.Bool(P[2]) then
          Mode := PartAbove
        else if not FHead.Bool(P[3]) then
          if not FHead.Bool(P[4]) then
            Mode := PartLeft
          else if not FHead.Bool(P[5]) then
            Mode := 5
          else
            Mode := 6
        else if not FHead.Bool(P[6]) then
          Mode := 4
        else if not FHead.Bool(P[7]) then
          Mode := 7
        else
          Mode := 8 + Ord(FHead.Bool(P[8]));
        Block.Modes[Down * 4 + Across] := Mode;
        FTop[X].Modes[Across] := Mode;
        FLeft.Modes[Down] := Mode;
      end
  else
    for I := 0 to 3 do
    begin
      FTop[X].Modes[I] := AsPart[Block.Luma];
      FLeft.Modes[I] := AsPart[Block.Luma];
    end;
  if not FHead.Bool(142) then
    Block.Chroma := ByMean
  else if not FHead.Bool(114) then
    Block.Chroma := FromAbove
  else
    Block.Chroma := 2 + Ord(FHead.Bool(183));
end;

function TLossyReader.ReadValues(var Part: TBoolReader; var Block: TBlockValues; Kind, Near: Integer;
  const Steps: array of Integer): Boolean;
const
  Bands: array[0..15] of Byte = (0, 1, 2, 3, 6, 4, 5, 6, 6, 6, 6, 6, 6, 6, 6, 7);
  ZigZag: array[0..15] of Byte = (0, 1, 4, 8, 5, 2, 3, 6, 9, 12, 13, 10, 7, 11, 14, 15);
  Extra: array[0..5, 0..11] of Byte = (
    (159, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0),
    (165, 145, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0),
    (173, 148, 140, 0, 0, 0, 0, 0, 0, 0, 0, 0),
    (176, 155, 140, 135, 0, 0, 0, 0, 0, 0, 0, 0),
    (180, 157, 141, 134, 130, 0, 0, 0, 0, 0, 0, 0),
    (254, 254, 243, 230, 196, 177, 153, 140, 133, 130, 129, 0));
  Bases: array[0..5] of Integer = (5, 7, 11, 19, 35, 67);
var
  I, J, Value, Group: Integer;
  P, All: PByte;
  AfterZero: Boolean;
begin
  Result := False;
  AfterZero := False;
  All := @FTokens[Kind * 264];
  for I := Ord(Kind = 0) to 15 do
  begin
    P := All + Bands[I] * 33 + Near * 11;
    if not AfterZero and not Part.Bool(P[0]) then Exit;
    Result := True;
    if not Part.Bool(P[1]) then
    begin
      AfterZero := True;
      Near := 0;
      Continue;
    end;
    AfterZero := False;
    if not Part.Bool(P[2]) then
      Value := 1
    else
    begin
      if not Part.Bool(P[3]) then
        if not Part.Bool(P[4]) then
          Value := 2
        else
          Value := 3 + Ord(Part.Bool(P[5]))
      else
      begin
        if not Part.Bool(P[6]) then
          Group := Ord(Part.Bool(P[7]))
        else if not Part.Bool(P[8]) then
          Group := 2 + Ord(Part.Bool(P[9]))
        else
          Group := 4 + Ord(Part.Bool(P[10]));
        Value := 0;
        J := 0;
        while Extra[Group, J] <> 0 do
        begin
          Value := Value * 2 + Ord(Part.Bool(Extra[Group, J]));
          Inc(J);
        end;
        Inc(Value, Bases[Group]);
      end;
    end;
    Near := Min(Value, 2);
    if Part.Bool(128) then
      Value := -Value;
    Block[ZigZag[I]] := Value * Steps[Ord(I > 0)];
  end;
end;

procedure SpreadMeans(var B: TBlockValues);
var
  I, A1, B1, C1, D1: Integer;
begin
  for I := 0 to 3 do
  begin
    A1 := B[I] + B[12 + I];
    B1 := B[4 + I] + B[8 + I];
    C1 := B[4 + I] - B[8 + I];
    D1 := B[I] - B[12 + I];
    B[I] := A1 + B1;
    B[4 + I] := C1 + D1;
    B[8 + I] := A1 - B1;
    B[12 + I] := D1 - C1;
  end;
  for I := 0 to 3 do
  begin
    A1 := B[I * 4] + B[I * 4 + 3];
    B1 := B[I * 4 + 1] + B[I * 4 + 2];
    C1 := B[I * 4 + 1] - B[I * 4 + 2];
    D1 := B[I * 4] - B[I * 4 + 3];
    B[I * 4] := SarLongint(A1 + B1 + 3, 3);
    B[I * 4 + 1] := SarLongint(C1 + D1 + 3, 3);
    B[I * 4 + 2] := SarLongint(A1 - B1 + 3, 3);
    B[I * 4 + 3] := SarLongint(D1 - C1 + 3, 3);
  end;
end;

procedure Waves(var B: TBlockValues);

  function Small(V: Integer): Integer; inline;
  begin
    Result := SarInt64(Int64(V) * 35468, 16);
  end;

  function Large(V: Integer): Integer; inline;
  begin
    Result := V + SarInt64(Int64(V) * 20091, 16);
  end;

var
  I, A1, B1, C1, D1: Integer;
begin
  for I := 0 to 3 do
  begin
    A1 := B[I] + B[8 + I];
    B1 := B[I] - B[8 + I];
    C1 := Small(B[4 + I]) - Large(B[12 + I]);
    D1 := Large(B[4 + I]) + Small(B[12 + I]);
    B[I] := A1 + D1;
    B[4 + I] := B1 + C1;
    B[12 + I] := A1 - D1;
    B[8 + I] := B1 - C1;
  end;
  for I := 0 to 3 do
  begin
    A1 := B[4 * I] + B[4 * I + 2];
    B1 := B[4 * I] - B[4 * I + 2];
    C1 := Small(B[4 * I + 1]) - Large(B[4 * I + 3]);
    D1 := Large(B[4 * I + 1]) + Small(B[4 * I + 3]);
    B[4 * I] := SarLongint(A1 + D1 + 4, 3);
    B[4 * I + 3] := SarLongint(A1 - D1 + 4, 3);
    B[4 * I + 1] := SarLongint(B1 + C1 + 4, 3);
    B[4 * I + 2] := SarLongint(B1 - C1 + 4, 3);
  end;
end;

procedure TLossyReader.ReadBlock(var Part: TBoolReader; X: Integer; var Block: TMacroBlock);
var
  I, J, Down, Across, Kind, Plane: Integer;
  Means: TBlockValues;
  Has: Boolean;
  S: ^TSegment;
begin
  FillChar(FValues, SizeOf(FValues), 0);
  S := @FSegments[Block.Segment];
  Kind := 3;
  if Block.Luma <> ByParts then
  begin
    FillChar(Means, SizeOf(Means), 0);
    Has := ReadValues(Part, Means, 1, FTop[X].Full[0] + FLeft.Full[0], S.Y2);
    FTop[X].Full[0] := Ord(Has);
    FLeft.Full[0] := Ord(Has);
    SpreadMeans(Means);
    for I := 0 to 15 do
      FValues[I][0] := Means[I];
    Kind := 0;
  end;
  for Down := 0 to 3 do
    for Across := 0 to 3 do
    begin
      I := Down * 4 + Across;
      Has := ReadValues(Part, FValues[I], Kind, FTop[X].Full[Across + 1] + FLeft.Full[Down + 1],
        S.Y);
      if Has or (FValues[I][0] <> 0) then
      begin
        Block.HasValues := True;
        Waves(FValues[I]);
      end;
      FTop[X].Full[Across + 1] := Ord(Has);
      FLeft.Full[Down + 1] := Ord(Has);
    end;
  for Plane := 0 to 1 do
    for Down := 0 to 1 do
      for Across := 0 to 1 do
      begin
        I := 16 + Plane * 4 + Down * 2 + Across;
        J := 5 + Plane * 2;
        Has := ReadValues(Part, FValues[I], 2, FTop[X].Full[Across + J] + FLeft.Full[Down + J],
          S.UV);
        if Has or (FValues[I][0] <> 0) then
        begin
          Block.HasValues := True;
          Waves(FValues[I]);
        end;
        FTop[X].Full[Across + J] := Ord(Has);
        FLeft.Full[Down + J] := Ord(Has);
      end;
end;

function ToByte(V: Integer): Byte; inline;
begin
  if V < 0 then
    Result := 0
  else if V > 255 then
    Result := 255
  else
    Result := V;
end;

procedure AddValues(P: PByte; Stride: Integer; const B: TBlockValues);
var
  X, Y: Integer;
begin
  for Y := 0 to 3 do
  begin
    for X := 0 to 3 do
      P[X] := ToByte(P[X] + B[Y * 4 + X]);
    Inc(P, Stride);
  end;
end;

procedure GuessBlock(P: PByte; Stride, Size, Mode: Integer; HasAbove, HasLeft: Boolean);
var
  X, Y, Sum, Shift: Integer;
  Above: PByte;
begin
  Above := P - Stride;
  case Mode of
    ByMean:
      begin
        Sum := 0;
        Shift := 2 + Ord(Size = 16);
        if HasLeft then
        begin
          for Y := 0 to Size - 1 do
            Inc(Sum, P[Y * Stride - 1]);
          Inc(Shift);
        end;
        if HasAbove then
        begin
          for X := 0 to Size - 1 do
            Inc(Sum, Above[X]);
          Inc(Shift);
        end;
        if HasLeft or HasAbove then
          Sum := (Sum + 1 shl (Shift - 1)) shr Shift
        else
          Sum := 128;
        for Y := 0 to Size - 1 do
          FillChar(P[Y * Stride], Size, Sum);
      end;
    FromAbove:
      for Y := 0 to Size - 1 do
        Move(Above^, P[Y * Stride], Size);
    FromLeft:
      for Y := 0 to Size - 1 do
        FillChar(P[Y * Stride], Size, P[Y * Stride - 1]);
    BySlope:
      for Y := 0 to Size - 1 do
      begin
        Sum := P[Y * Stride - 1] - Above[-1];
        for X := 0 to Size - 1 do
          P[Y * Stride + X] := ToByte(Sum + Above[X]);
      end;
  end;
end;

{ Four by four points. Right has the four points after those above. }
procedure GuessPart(P: PByte; Stride, Mode: Integer; Right: PByte);
var
  { From the lower left over the corner to the upper right }
  E: array[0..12] of Integer;
  I, X, Y, Sum: Integer;

  function Two(A: Integer): Byte; inline;
  begin
    Result := (E[A] + E[A + 1] + 1) shr 1;
  end;

  function Three(A: Integer): Byte; inline;
  begin
    Result := (E[A] + 2 * E[A + 1] + E[A + 2] + 2) shr 2;
  end;

  procedure Put(X, Y: Integer; V: Byte); inline;
  begin
    P[Y * Stride + X] := V;
  end;

begin
  for I := 0 to 3 do
  begin
    E[I] := P[(3 - I) * Stride - 1];
    E[5 + I] := P[I - Stride];
    E[9 + I] := Right[I];
  end;
  E[4] := P[-Stride - 1];
  case Mode of
    PartMean:
      begin
        Sum := 4;
        for I := 0 to 3 do
          Inc(Sum, E[I] + E[5 + I]);
        for Y := 0 to 3 do
          FillChar(P[Y * Stride], 4, Sum shr 3);
      end;
    PartSlope:
      for Y := 0 to 3 do
        for X := 0 to 3 do
          Put(X, Y, ToByte(E[3 - Y] + E[5 + X] - E[4]));
    PartAbove:
      for Y := 0 to 3 do
        for X := 0 to 3 do
          Put(X, Y, Three(4 + X));
    PartLeft:
      for Y := 0 to 3 do
      begin
        if Y = 3 then
          Sum := (E[1] + 3 * E[0] + 2) shr 2
        else
          Sum := Three(2 - Y);
        FillChar(P[Y * Stride], 4, Sum);
      end;
    4:
      for Y := 0 to 3 do
        for X := 0 to 3 do
          if X + Y = 6 then
            Put(X, Y, (E[11] + 3 * E[12] + 2) shr 2)
          else
            Put(X, Y, Three(5 + X + Y));
    5:
      for Y := 0 to 3 do
        for X := 0 to 3 do
          Put(X, Y, Three(3 - Y + X));
    6:
      begin
        Put(0, 3, Three(1));
        Put(0, 2, Three(2));
        Put(1, 3, Three(3));
        Put(0, 1, Three(3));
        Put(1, 2, Two(4));
        Put(0, 0, Two(4));
        Put(2, 3, Three(4));
        Put(1, 1, Three(4));
        Put(2, 2, Two(5));
        Put(1, 0, Two(5));
        Put(3, 3, Three(5));
        Put(2, 1, Three(5));
        Put(3, 2, Two(6));
        Put(2, 0, Two(6));
        Put(3, 1, Three(6));
        Put(3, 0, Two(7));
      end;
    7:
      begin
        Put(0, 0, Two(5));
        Put(0, 1, Three(5));
        Put(0, 2, Two(6));
        Put(1, 0, Two(6));
        Put(1, 1, Three(6));
        Put(0, 3, Three(6));
        Put(1, 2, Two(7));
        Put(2, 0, Two(7));
        Put(1, 3, Three(7));
        Put(2, 1, Three(7));
        Put(2, 2, Two(8));
        Put(3, 0, Two(8));
        Put(2, 3, Three(8));
        Put(3, 1, Three(8));
        Put(3, 2, Three(9));
        Put(3, 3, Three(10));
      end;
    8:
      begin
        Put(0, 3, Two(0));
        Put(1, 3, Three(0));
        Put(0, 2, Two(1));
        Put(2, 3, Two(1));
        Put(1, 2, Three(1));
        Put(3, 3, Three(1));
        Put(2, 2, Two(2));
        Put(0, 1, Two(2));
        Put(3, 2, Three(2));
        Put(1, 1, Three(2));
        Put(2, 1, Two(3));
        Put(0, 0, Two(3));
        Put(3, 1, Three(3));
        Put(1, 0, Three(3));
        Put(2, 0, Three(4));
        Put(3, 0, Three(5));
      end;
  else
    begin
      Put(0, 0, Two(2));
      Put(1, 0, Three(1));
      Put(2, 0, Two(1));
      Put(0, 1, Two(1));
      Put(3, 0, Three(0));
      Put(1, 1, Three(0));
      Put(2, 1, Two(0));
      Put(0, 2, Two(0));
      Sum := (E[1] + 3 * E[0] + 2) shr 2;
      Put(3, 1, Sum);
      Put(1, 2, Sum);
      Put(2, 2, E[0]);
      Put(3, 2, E[0]);
      FillChar(P[3 * Stride], 4, E[0]);
    end;
  end;
end;

procedure TLossyReader.Predict(X, Y: Integer; const Block: TMacroBlock);
var
  Stride, I, Down, Across, Plane: Integer;
  P, Above: PByte;
  Right: array[0..3] of Byte;
begin
  Stride := FAcross * 16 + 1;
  P := @FY[(Y * 16 + 1) * Stride + X * 16 + 1];
  if Block.Luma = ByParts then
  begin
    { The points above to the right are those above the whole block, in each of its rows. }
    Above := P - Stride;
    if Y = 0 then
      FillChar(Right, 4, 127)
    else if X = FAcross - 1 then
      FillChar(Right, 4, Above[15])
    else
      Move(Above[16], Right, 4);
    for Down := 0 to 3 do
      for Across := 0 to 3 do
      begin
        I := Down * 4 + Across;
        if Across = 3 then
          GuessPart(P + Down * 4 * Stride + 12, Stride, Block.Modes[I], @Right)
        else
          GuessPart(P + Down * 4 * Stride + Across * 4, Stride, Block.Modes[I],
            P + (Down * 4 - 1) * Stride + Across * 4 + 4);
        AddValues(P + Down * 4 * Stride + Across * 4, Stride, FValues[I]);
      end;
  end
  else
  begin
    GuessBlock(P, Stride, 16, Block.Luma, Y > 0, X > 0);
    for I := 0 to 15 do
      AddValues(P + (I div 4) * 4 * Stride + (I mod 4) * 4, Stride, FValues[I]);
  end;
  Stride := FAcross * 8 + 1;
  for Plane := 0 to 1 do
  begin
    I := (Y * 8 + 1) * Stride + X * 8 + 1;
    if Plane = 0 then
      P := @FU[I]
    else
      P := @FV[I];
    GuessBlock(P, Stride, 8, Block.Chroma, Y > 0, X > 0);
    for I := 0 to 3 do
      AddValues(P + (I div 2) * 4 * Stride + (I mod 2) * 4, Stride, FValues[16 + Plane * 4 + I]);
  end;
end;

{ Softening the edges between the blocks. Step leads across the edge. }

function Signed(V: Integer): Integer; inline;
begin
  if V < -128 then
    Result := -128
  else if V > 127 then
    Result := 127
  else
    Result := V;
end;

function MoveMiddle(P: PByte; Step: Integer; WithOuter: Boolean): Integer;
var
  P0, Q0, A, B: Integer;
begin
  P0 := P[-Step] - 128;
  Q0 := P[0] - 128;
  A := 3 * (Q0 - P0);
  if WithOuter then
    Inc(A, Signed(P[-2 * Step] - P[Step]));
  A := Signed(A);
  B := SarLongint(Signed(A + 3), 3);
  Result := SarLongint(Signed(A + 4), 3);
  P[0] := Signed(Q0 - Result) + 128;
  P[-Step] := Signed(P0 + B) + 128;
end;

procedure SoftenSimple(P: PByte; Step, Along, Count, Limit: Integer);
begin
  while Count > 0 do
  begin
    if Abs(P[-Step] - P[0]) * 2 + Abs(P[-2 * Step] - P[Step]) div 2 <= Limit then
      MoveMiddle(P, Step, True);
    Inc(P, Along);
    Dec(Count);
  end;
end;

procedure Soften(P: PByte; Step, Along, Count, Edge, Inner, Sharp: Integer; IsOuter: Boolean);
var
  IsSharp: Boolean;
  A, W, P1, P2, Q1, Q2, P0, Q0: Integer;
begin
  while Count > 0 do
  begin
    if (Abs(P[-Step] - P[0]) * 2 + Abs(P[-2 * Step] - P[Step]) div 2 <= Edge) and
      (Abs(P[-4 * Step] - P[-3 * Step]) <= Inner) and (Abs(P[-3 * Step] - P[-2 * Step]) <= Inner)
      and (Abs(P[-2 * Step] - P[-Step]) <= Inner) and (Abs(P[3 * Step] - P[2 * Step]) <= Inner) and
      (Abs(P[2 * Step] - P[Step]) <= Inner) and (Abs(P[Step] - P[0]) <= Inner) then
    begin
      IsSharp := (Abs(P[-2 * Step] - P[-Step]) > Sharp) or (Abs(P[Step] - P[0]) > Sharp);
      if not IsOuter then
      begin
        A := SarLongint(MoveMiddle(P, Step, IsSharp) + 1, 1);
        if not IsSharp then
        begin
          P[Step] := Signed(P[Step] - 128 - A) + 128;
          P[-2 * Step] := Signed(P[-2 * Step] - 128 + A) + 128;
        end;
      end
      else if IsSharp then
        MoveMiddle(P, Step, True)
      else
      begin
        P2 := P[-3 * Step] - 128;
        P1 := P[-2 * Step] - 128;
        P0 := P[-Step] - 128;
        Q0 := P[0] - 128;
        Q1 := P[Step] - 128;
        Q2 := P[2 * Step] - 128;
        W := Signed(Signed(P1 - Q1) + 3 * (Q0 - P0));
        A := Signed(SarLongint(27 * W + 63, 7));
        P[0] := Signed(Q0 - A) + 128;
        P[-Step] := Signed(P0 + A) + 128;
        A := Signed(SarLongint(18 * W + 63, 7));
        P[Step] := Signed(Q1 - A) + 128;
        P[-2 * Step] := Signed(P1 + A) + 128;
        A := Signed(SarLongint(9 * W + 63, 7));
        P[2 * Step] := Signed(Q2 - A) + 128;
        P[-3 * Step] := Signed(P2 + A) + 128;
      end;
    end;
    Inc(P, Along);
    Dec(Count);
  end;
end;

procedure TLossyReader.Smooth(X, Y: Integer; const Block: TMacroBlock);
var
  Level, Inner, Sharp, Outer, Between, LumaStride, Stride, I: Integer;
  HasInside: Boolean;
  P, U, V: PByte;
begin
  if FLevel = 0 then Exit;
  Level := FLevel;
  if FHasSegments then
    if FSegments[Block.Segment].IsDelta then
      Inc(Level, FSegments[Block.Segment].Filter)
    else
      Level := FSegments[Block.Segment].Filter;
  Level := EnsureRange(Level, 0, 63);
  if FHasDeltas then
  begin
    Inc(Level, FRefDelta);
    if Block.Luma = ByParts then
      Inc(Level, FModeDelta);
  end;
  Level := EnsureRange(Level, 0, 63);
  if Level = 0 then Exit;
  Inner := Level;
  if FSharpness > 0 then
  begin
    Inner := Inner shr (1 + Ord(FSharpness > 4));
    Inner := Min(Inner, 9 - FSharpness);
  end;
  Inner := Max(Inner, 1);
  Sharp := Ord(Level >= 15) + Ord(Level >= 40);
  Outer := (Level + 2) * 2 + Inner;
  Between := Level * 2 + Inner;
  HasInside := (Block.Luma = ByParts) or not Block.IsSkipped and Block.HasValues;
  LumaStride := FAcross * 16 + 1;
  P := @FY[(Y * 16 + 1) * LumaStride + X * 16 + 1];
  if FIsSimple then
  begin
    if X > 0 then
      SoftenSimple(P, 1, LumaStride, 16, Outer);
    if HasInside then
      for I := 1 to 3 do
        SoftenSimple(P + I * 4, 1, LumaStride, 16, Between);
    if Y > 0 then
      SoftenSimple(P, LumaStride, 1, 16, Outer);
    if HasInside then
      for I := 1 to 3 do
        SoftenSimple(P + I * 4 * LumaStride, LumaStride, 1, 16, Between);
    Exit;
  end;
  Stride := FAcross * 8 + 1;
  U := @FU[(Y * 8 + 1) * Stride + X * 8 + 1];
  V := @FV[(Y * 8 + 1) * Stride + X * 8 + 1];
  if X > 0 then
  begin
    Soften(P, 1, LumaStride, 16, Outer, Inner, Sharp, True);
    Soften(U, 1, Stride, 8, Outer, Inner, Sharp, True);
    Soften(V, 1, Stride, 8, Outer, Inner, Sharp, True);
  end;
  if HasInside then
  begin
    for I := 1 to 3 do
      Soften(P + I * 4, 1, LumaStride, 16, Between, Inner, Sharp, False);
    Soften(U + 4, 1, Stride, 8, Between, Inner, Sharp, False);
    Soften(V + 4, 1, Stride, 8, Between, Inner, Sharp, False);
  end;
  if Y > 0 then
  begin
    Soften(P, LumaStride, 1, 16, Outer, Inner, Sharp, True);
    Soften(U, Stride, 1, 8, Outer, Inner, Sharp, True);
    Soften(V, Stride, 1, 8, Outer, Inner, Sharp, True);
  end;
  if HasInside then
  begin
    for I := 1 to 3 do
      Soften(P + I * 4 * LumaStride, LumaStride, 1, 16, Between, Inner, Sharp, False);
    Soften(U + 4 * Stride, Stride, 1, 8, Between, Inner, Sharp, False);
    Soften(V + 4 * Stride, Stride, 1, 8, Between, Inner, Sharp, False);
  end;
end;

procedure TLossyReader.Read(Data: PByte; Size: Integer);
var
  X, Y, I: Integer;
  Block: ^TMacroBlock;

  { 127 above, 129 to the left }
  procedure Prepare(var Plane: TBytes; W, H: Integer);
  var
    Row: Integer;
  begin
    SetLength(Plane, (W + 1) * (H + 1));
    FillChar(Plane[0], W + 1, 127);
    for Row := 1 to H do
      Plane[Row * (W + 1)] := 129;
  end;

begin
  ReadHeader(Data, Size);
  Prepare(FY, FAcross * 16, FDown * 16);
  Prepare(FU, FAcross * 8, FDown * 8);
  Prepare(FV, FAcross * 8, FDown * 8);
  SetLength(FTop, FAcross);
  SetLength(FBlocks, FAcross * FDown);
  for Y := 0 to FDown - 1 do
  begin
    FillChar(FLeft, SizeOf(FLeft), 0);
    for X := 0 to FAcross - 1 do
    begin
      Block := @FBlocks[Y * FAcross + X];
      ReadModes(X, Block^);
      if Block.IsSkipped then
      begin
        for I := Ord(Block.Luma = ByParts) to 8 do
        begin
          FLeft.Full[I] := 0;
          FTop[X].Full[I] := 0;
        end;
        FillChar(FValues, SizeOf(FValues), 0);
      end
      else
        ReadBlock(FParts[Y mod FPartCount], X, Block^);
      Predict(X, Y, Block^);
    end;
  end;
  { The guesses are made from points that are not softened. }
  for Y := 0 to FDown - 1 do
    for X := 0 to FAcross - 1 do
      Smooth(X, Y, FBlocks[Y * FAcross + X]);
end;

{ The colors have half as many points on each side. Each point takes 9, 3, 3 and 1 parts of the four
  colors around it. }
procedure TLossyReader.Paint(Dest: PByte);
var
  X, Y, Near, Far, NearX, FarX, Stride, Last, Bottom, L, U, V: Integer;

  function Mixed(const Plane: TBytes): Integer; inline;
  begin
    Result := (9 * Plane[Near + NearX] + 3 * Plane[Near + FarX] + 3 * Plane[Far + NearX] +
      Plane[Far + FarX] + 8) shr 4;
  end;

begin
  Stride := FAcross * 8 + 1;
  Last := (Width + 1) div 2 - 1;
  Bottom := (Height + 1) div 2 - 1;
  for Y := 0 to Height - 1 do
  begin
    Near := Y div 2;
    Far := EnsureRange(Near - 1 + 2 * (Y and 1), 0, Bottom);
    Near := (Near + 1) * Stride + 1;
    Far := (Far + 1) * Stride + 1;
    for X := 0 to Width - 1 do
    begin
      NearX := X shr 1;
      FarX := NearX - 1 + 2 * (X and 1);
      if FarX < 0 then
        FarX := 0
      else if FarX > Last then
        FarX := Last;
      U := Mixed(FU);
      V := Mixed(FV);
      L := (FY[(Y + 1) * (FAcross * 16 + 1) + X + 1] * 19077) shr 8;
      Dest[0] := ToByte(SarLongint(L + (V * 26149) shr 8 - 14234, 6));
      Dest[1] := ToByte(SarLongint(L - (U * 6419) shr 8 - (V * 13320) shr 8 + 8708, 6));
      Dest[2] := ToByte(SarLongint(L + (U * 33050) shr 8 - 17685, 6));
      Dest[3] := 255;
      Inc(Dest, 4);
    end;
  end;
end;

{ The file around them }

type
  TChunk = record
    Name: string;
    From, Size: Integer;
  end;

function Little(const Data: TBytes; At, Count: Integer): LongWord;
begin
  Result := 0;
  while Count > 0 do
  begin
    Dec(Count);
    Result := Result shl 8 or Data[At + Count];
  end;
end;

function NextChunk(const Data: TBytes; var At: Integer; Stop: Integer; out Chunk: TChunk): Boolean;
var
  Size: LongWord;
begin
  Result := False;
  if At + 8 > Stop then Exit;
  SetString(Chunk.Name, PAnsiChar(@Data[At]), 4);
  Size := Little(Data, At + 4, 4);
  Chunk.From := At + 8;
  Chunk.Size := Min(Int64(Size), Stop - Chunk.From);
  At := Chunk.From + Chunk.Size + Chunk.Size and 1;
  Result := True;
end;

{ Adds what the file says about the opaqueness. Its points can be differences to those before. }
procedure ReadOpaqueness(const Data: TBytes; const Chunk: TChunk; W, H: Integer; Dest: PByte);
var
  Info, X, Y, Way, I, L, T, C: Integer;
  Values: TBytes;
  Points: TLongWords;
  Reader: TLosslessReader;
begin
  if Chunk.Size < 1 then Broken('the opaqueness is missing');
  Info := Data[Chunk.From];
  SetLength(Values, W * H);
  if Info and 3 = 0 then
  begin
    if Chunk.Size - 1 < W * H then Broken('it ends too early');
    Move(Data[Chunk.From + 1], Values[0], W * H);
  end
  else if Info and 3 = 1 then
  begin
    Reader := TLosslessReader.Create(@Data[Chunk.From + 1], Chunk.Size - 1);
    try
      Points := Reader.Read(W, H, False);
    finally
      Reader.Free;
    end;
    for I := 0 to W * H - 1 do
      Values[I] := Points[I] shr 8;
  end
  else
    Broken('the opaqueness is packed in an unknown way');
  Way := Info shr 2 and 3;
  if Way > 0 then
    for Y := 0 to H - 1 do
      for X := 0 to W - 1 do
      begin
        I := Y * W + X;
        if I = 0 then Continue;
        if X = 0 then
          L := Values[I - W]
        else if (Way = 1) or (Y = 0) then
          L := Values[I - 1]
        else if Way = 2 then
          L := Values[I - W]
        else
        begin
          L := Values[I - 1];
          T := Values[I - W];
          C := Values[I - W - 1];
          L := ToByte(L + T - C);
        end;
        Values[I] := Values[I] + L;
      end;
  for I := 0 to W * H - 1 do
    Dest[I * 4 + 3] := Values[I];
end;

{ The picture in the parts from At up to Stop }
procedure ReadPicture(const Data: TBytes; At, Stop, W, H: Integer; HasAlpha: Boolean;
  out Pixels: TBytes);
var
  Chunk, Alpha: TChunk;
  Lossy: TLossyReader;
  Lossless: TLosslessReader;
  Points: TLongWords;
  I: Integer;
begin
  Alpha.Size := -1;
  while NextChunk(Data, At, Stop, Chunk) do
    if Chunk.Name = 'ALPH' then
      Alpha := Chunk
    else if Chunk.Name = 'VP8L' then
    begin
      Lossless := TLosslessReader.Create(@Data[Chunk.From], Chunk.Size);
      try
        Points := Lossless.Read(W, H, True);
      finally
        Lossless.Free;
      end;
      SetLength(Pixels, W * H * 4);
      Move(Points[0], Pixels[0], Length(Pixels));
      if not HasAlpha then
        for I := 0 to W * H - 1 do
          Pixels[I * 4 + 3] := 255;
      Exit;
    end
    else if Chunk.Name = 'VP8 ' then
    begin
      Lossy := TLossyReader.Create;
      try
        Lossy.Read(@Data[Chunk.From], Chunk.Size);
        if (Lossy.Width <> W) or (Lossy.Height <> H) then Broken('its sizes differ');
        SetLength(Pixels, W * H * 4);
        Lossy.Paint(@Pixels[0]);
      finally
        Lossy.Free;
      end;
      if HasAlpha and (Alpha.Size >= 0) then
        ReadOpaqueness(Data, Alpha, W, H, @Pixels[0]);
      Exit;
    end;
  Broken('there is no picture in it');
end;

function DecodeWebp(const Data: TBytes): TWebpFile;
var
  At, First, Flags, X, Y, W, H, Row: Integer;
  Chunk: TChunk;
  Head: LongWord;
  Frame: TBytes;
begin
  Result.IsAnimated := False;
  Result.Icc := nil;
  Result.Exif := nil;
  Result.Pixels := nil;
  Result.Width := 0;
  Result.Height := 0;
  At := 12;
  if (Length(Data) < 30) or not NextChunk(Data, At, Length(Data), Chunk) or (Chunk.Size < 10) and
    (Chunk.Name <> 'VP8L') then
    Broken('it ends too early');
  if Chunk.Name = 'VP8 ' then
  begin
    Result.Width := Little(Data, Chunk.From + 6, 2) and $3FFF;
    Result.Height := Little(Data, Chunk.From + 8, 2) and $3FFF;
    if (Result.Width = 0) or (Result.Height = 0) then Broken('it has no points');
    ReadPicture(Data, 12, Length(Data), Result.Width, Result.Height, False, Result.Pixels);
    Exit;
  end;
  if Chunk.Name = 'VP8L' then
  begin
    Head := Little(Data, Chunk.From + 1, 4);
    Result.Width := Head and $3FFF + 1;
    Result.Height := Head shr 14 and $3FFF + 1;
    ReadPicture(Data, 12, Length(Data), Result.Width, Result.Height, Head shr 28 and 1 = 1,
      Result.Pixels);
    Exit;
  end;
  if Chunk.Name <> 'VP8X' then Broken('its start is wrong');
  Flags := Data[Chunk.From];
  Result.Width := Little(Data, Chunk.From + 4, 3) + 1;
  Result.Height := Little(Data, Chunk.From + 7, 3) + 1;
  Result.IsAnimated := Flags and 2 <> 0;
  First := At;
  while NextChunk(Data, At, Length(Data), Chunk) do
    if (Chunk.Name = 'ICCP') and (Result.Icc = nil) then
      Result.Icc := Copy(Data, Chunk.From, Chunk.Size)
    else if (Chunk.Name = 'EXIF') and (Result.Exif = nil) then
      Result.Exif := Copy(Data, Chunk.From, Chunk.Size);
  if not Result.IsAnimated then
  begin
    if Int64(Result.Width) * Result.Height > 16384 * 16384 then Broken('it is too large');
    ReadPicture(Data, First, Length(Data), Result.Width, Result.Height, Flags and 16 <> 0,
      Result.Pixels);
    Exit;
  end;
  { Only the first picture, in its place on a clear ground }
  At := First;
  repeat
    if not NextChunk(Data, At, Length(Data), Chunk) then Broken('there is no picture in it');
  until (Chunk.Name = 'ANMF') and (Chunk.Size > 24);
  X := Little(Data, Chunk.From, 3) * 2;
  Y := Little(Data, Chunk.From + 3, 3) * 2;
  W := Little(Data, Chunk.From + 6, 3) + 1;
  H := Little(Data, Chunk.From + 9, 3) + 1;
  if (W > 16384) or (H > 16384) or (X + W > Result.Width) or (Y + H > Result.Height) or
    (Int64(Result.Width) * Result.Height > 16384 * 16384) then
    Broken('a picture lies outside');
  ReadPicture(Data, Chunk.From + 16, Chunk.From + Chunk.Size, W, H, True, Frame);
  if (W = Result.Width) and (H = Result.Height) then
  begin
    Result.Pixels := Frame;
    Exit;
  end;
  SetLength(Result.Pixels, Result.Width * Result.Height * 4);
  for Row := 0 to H - 1 do
    Move(Frame[Row * W * 4], Result.Pixels[((Y + Row) * Result.Width + X) * 4], W * 4);
end;

{ Writing }

type
  TWebpWriter = record
    Data: TBytes;
    Size: Integer;
    Buffer: QWord;
    Bits: Integer;
    procedure Put(Value: LongWord; Count: Integer); inline;
    procedure Finish;
  end;

  TCodes = record
    Lengths: TBytes;
    Codes: array of Word;
  end;
  TCounts = array of LongWord;

procedure TWebpWriter.Put(Value: LongWord; Count: Integer);
begin
  Buffer := Buffer or QWord(Value) shl Bits;
  Inc(Bits, Count);
  if Bits >= 32 then
  begin
    if Size + 4 > Length(Data) then
      SetLength(Data, Length(Data) * 2 + 1024);
    PLongWord(@Data[Size])^ := LongWord(Buffer);
    Inc(Size, 4);
    Buffer := Buffer shr 32;
    Dec(Bits, 32);
  end;
end;

procedure TWebpWriter.Finish;
begin
  SetLength(Data, Size + 4);
  while Bits > 0 do
  begin
    Data[Size] := Buffer;
    Buffer := Buffer shr 8;
    Dec(Bits, 8);
    Inc(Size);
  end;
  SetLength(Data, Size);
end;

{ False when fewer than two values occur, for which no codes are needed }
function BuildCodes(const Counts: TCounts; Limit: Integer; out Made: TCodes): Boolean;
var
  Weights: array of LongWord;
  Parents, Order: array of Integer;
  PerLength: array[0..32] of Integer;
  N, Used, I, J, K, A, B, NextLeaf, NextNode, Nodes, Depth, Total, Len, Code, V: Integer;

  function Take: Integer;
  begin
    if (NextLeaf < Used) and ((NextNode >= Nodes) or
      (Weights[Order[NextLeaf]] <= Weights[NextNode])) then
    begin
      Result := Order[NextLeaf];
      Inc(NextLeaf);
    end
    else
    begin
      Result := NextNode;
      Inc(NextNode);
    end;
  end;

  procedure Sort(L, R: Integer);
  var
    I, J, T: Integer;
    Pivot: LongWord;
  begin
    while L < R do
    begin
      I := L;
      J := R;
      Pivot := Weights[Order[(L + R) div 2]];
      repeat
        while Weights[Order[I]] < Pivot do Inc(I);
        while Weights[Order[J]] > Pivot do Dec(J);
        if I <= J then
        begin
          T := Order[I];
          Order[I] := Order[J];
          Order[J] := T;
          Inc(I);
          Dec(J);
        end;
      until I > J;
      Sort(L, J);
      L := I;
    end;
  end;

begin
  N := Length(Counts);
  Made.Lengths := nil;
  Made.Codes := nil;
  SetLength(Made.Lengths, N);
  SetLength(Made.Codes, N);
  SetLength(Weights, 2 * N);
  SetLength(Parents, 2 * N);
  SetLength(Order, N);
  Used := 0;
  for I := 0 to N - 1 do
  begin
    Weights[I] := Counts[I];
    if Counts[I] > 0 then
    begin
      Order[Used] := I;
      Inc(Used);
    end;
  end;
  if Used < 2 then Exit(False);
  Sort(0, Used - 1);
  NextLeaf := 0;
  NextNode := N;
  Nodes := N;
  for I := 1 to Used - 1 do
  begin
    A := Take;
    B := Take;
    Weights[Nodes] := Weights[A] + Weights[B];
    Parents[A] := Nodes;
    Parents[B] := Nodes;
    Inc(Nodes);
  end;
  FillChar(PerLength, SizeOf(PerLength), 0);
  for I := 0 to Used - 1 do
  begin
    Depth := 0;
    J := Order[I];
    while J <> Nodes - 1 do
    begin
      J := Parents[J];
      Inc(Depth);
    end;
    Inc(PerLength[Min(Depth, Limit)]);
  end;
  Total := 0;
  for I := 1 to Limit do
    Inc(Total, PerLength[I] shl (Limit - I));
  while Total > 1 shl Limit do
  begin
    I := Limit - 1;
    while PerLength[I] = 0 do Dec(I);
    Dec(PerLength[I]);
    Dec(PerLength[Limit]);
    Inc(PerLength[I + 1], 2);
    Dec(Total);
  end;
  { The rarest values get the longest codes. }
  Len := Limit;
  for I := 0 to Used - 1 do
  begin
    while PerLength[Len] = 0 do Dec(Len);
    Made.Lengths[Order[I]] := Len;
    Dec(PerLength[Len]);
  end;
  Code := 0;
  for Len := 1 to Limit do
  begin
    for I := 0 to N - 1 do
      if Made.Lengths[I] = Len then
      begin
        V := 0;
        for K := 0 to Len - 1 do
          if Code and (1 shl K) <> 0 then
            V := V or 1 shl (Len - 1 - K);
        Made.Codes[I] := V;
        Inc(Code);
      end;
    Code := Code shl 1;
  end;
  Result := True;
end;

procedure PutSingle(var W: TWebpWriter; Symbol: Integer);
begin
  W.Put(1, 2);
  if Symbol <= 1 then
  begin
    W.Put(0, 1);
    W.Put(Symbol, 1);
  end
  else
  begin
    W.Put(1, 1);
    W.Put(Symbol, 8);
  end;
end;

procedure PutCodes(var W: TWebpWriter; const Counts: TCounts; out Made: TCodes);
var
  I: Integer;
  LengthCounts: TCounts;
  LengthCodes: TCodes;
  HasMany: Boolean;
begin
  if not BuildCodes(Counts, 15, Made) then
  begin
    I := 0;
    while (I < High(Counts)) and (Counts[I] = 0) do Inc(I);
    if Counts[I] = 0 then
      I := 0;
    PutSingle(W, I);
    Exit;
  end;
  SetLength(LengthCounts, 16);
  for I := 0 to High(Made.Lengths) do
    Inc(LengthCounts[Made.Lengths[I]]);
  HasMany := BuildCodes(LengthCounts, 7, LengthCodes);
  W.Put(0, 1);
  W.Put(15, 4);
  for I in CodeLengthOrder do
    if (I > 15) or (LengthCounts[I] = 0) then
      W.Put(0, 3)
    else if HasMany then
      W.Put(LengthCodes.Lengths[I], 3)
    else
      W.Put(1, 3);
  W.Put(0, 1);
  if HasMany then
    for I := 0 to High(Made.Lengths) do
      W.Put(LengthCodes.Codes[Made.Lengths[I]], LengthCodes.Lengths[Made.Lengths[I]]);
end;

{ Every point is taken as its difference to the points before, and equal ones as one run. }
function PackPoints(const Pixels: TBytes; Width, Height: Integer; HasAlpha: Boolean): TBytes;
var
  W: TWebpWriter;
  P: TLongWords;
  Counts: array[0..3] of TCounts;
  Codes: array[0..3] of TCodes;
  I, J, X, Y, Run, Symbol, Extra, Pass: Integer;
  C: LongWord;

  { The length of a run as a symbol and more bits }
  procedure SplitRun(Run: Integer; out Symbol, Extra: Integer);
  var
    High_: Integer;
  begin
    Extra := 0;
    if Run <= 4 then
      Symbol := 255 + Run
    else
    begin
      High_ := BsrDWord(Run - 1);
      Extra := High_ - 1;
      Symbol := 256 + 2 * High_ + ((Run - 1) shr (High_ - 1)) and 1;
    end;
  end;

begin
  FillChar(W, SizeOf(W), 0);
  W.Put($2F, 8);
  W.Put(Width - 1, 14);
  W.Put(Height - 1, 14);
  W.Put(Ord(HasAlpha), 1);
  W.Put(0, 3);
  { Take green from red and blue, then the point above }
  W.Put(5, 3);
  W.Put($39, 6);
  W.Put(0, 1);
  PutSingle(W, 2);
  for I := 1 to 4 do
    PutSingle(W, 0);
  W.Put(0, 3);
  SetLength(P, Width * Height);
  Move(Pixels[0], P[0], Length(P) * 4);
  for I := 0 to High(P) do
  begin
    C := P[I];
    if not HasAlpha then
      C := C or $FF000000;
    J := 256 - Integer(C shr 8 and $FF);
    P[I] := Sum(C, LongWord(J and $FF) or LongWord(J and $FF) shl 16);
  end;
  for Y := Height - 1 downto 1 do
    for X := 0 to Width - 1 do
    begin
      I := Y * Width + X;
      { The difference of each byte }
      P[I] := Sum(Sum(P[I], not P[I - Width]), $01010101);
    end;
  for X := Width - 1 downto 1 do
    P[X] := Sum(Sum(P[X], not P[X - 1]), $01010101);
  P[0] := Sum(P[0], $01000000);
  SetLength(Counts[0], 280);
  for I := 1 to 3 do
    SetLength(Counts[I], 256);
  for Pass := 0 to 1 do
  begin
    I := 0;
    while I <= High(P) do
    begin
      C := P[I];
      if Pass = 0 then
      begin
        Inc(Counts[0][C shr 8 and $FF]);
        Inc(Counts[1][C and $FF]);
        Inc(Counts[2][C shr 16 and $FF]);
        Inc(Counts[3][C shr 24]);
      end
      else
      begin
        W.Put(Codes[0].Codes[C shr 8 and $FF], Codes[0].Lengths[C shr 8 and $FF]);
        W.Put(Codes[1].Codes[C and $FF], Codes[1].Lengths[C and $FF]);
        W.Put(Codes[2].Codes[C shr 16 and $FF], Codes[2].Lengths[C shr 16 and $FF]);
        if HasAlpha then
          W.Put(Codes[3].Codes[C shr 24], Codes[3].Lengths[C shr 24]);
      end;
      Inc(I);
      Run := 0;
      while (Run < 4096) and (I <= High(P)) and (P[I] = C) do
      begin
        Inc(Run);
        Inc(I);
      end;
      if Run = 0 then Continue;
      SplitRun(Run, Symbol, Extra);
      if Pass = 0 then
        Inc(Counts[0][Symbol])
      else
      begin
        W.Put(Codes[0].Codes[Symbol], Codes[0].Lengths[Symbol]);
        W.Put((Run - 1) and (1 shl Extra - 1), Extra);
      end;
    end;
    if Pass = 0 then
    begin
      for J := 0 to 2 do
        PutCodes(W, Counts[J], Codes[J]);
      if HasAlpha then
        PutCodes(W, Counts[3], Codes[3])
      else
        PutSingle(W, 0);
      { Runs always go on from the point before. }
      PutSingle(W, 1);
    end;
  end;
  W.Finish;
  Result := W.Data;
end;

function EncodeWebp(const Pixels: TBytes; Width, Height: Integer; HasAlpha: Boolean; const Icc,
  Exif: TBytes): TBytes;
var
  Picture, Head: TBytes;
  At: Integer;

  procedure PutNumber(Value: LongWord; Count: Integer);
  begin
    while Count > 0 do
    begin
      Result[At] := Value;
      Value := Value shr 8;
      Inc(At);
      Dec(Count);
    end;
  end;

  procedure PutName(const Name: string);
  begin
    Move(Name[1], Result[At], 4);
    Inc(At, 4);
  end;

  procedure PutChunk(const Name: string; const Data: TBytes);
  begin
    PutName(Name);
    PutNumber(Length(Data), 4);
    if Data <> nil then
      Move(Data[0], Result[At], Length(Data));
    Inc(At, Length(Data) + Length(Data) and 1);
  end;

  function SizeOfChunk(const Data: TBytes): Integer;
  begin
    Result := 0;
    if Data <> nil then
      Result := 8 + Length(Data) + Length(Data) and 1;
  end;

begin
  if (Width < 1) or (Height < 1) or (Width > 16384) or (Height > 16384) then
    raise EWebp.Create('no side of a WebP picture can be longer than 16384');
  Picture := PackPoints(Pixels, Width, Height, HasAlpha);
  Head := nil;
  if (Icc <> nil) or (Exif <> nil) then
  begin
    SetLength(Head, 10);
    Head[0] := Ord(Exif <> nil) shl 3 or Ord(HasAlpha) shl 4 or Ord(Icc <> nil) shl 5;
    Head[4] := (Width - 1) and $FF;
    Head[5] := (Width - 1) shr 8;
    Head[7] := (Height - 1) and $FF;
    Head[8] := (Height - 1) shr 8;
  end;
  Result := nil;
  SetLength(Result, 12 + SizeOfChunk(Head) + SizeOfChunk(Icc) + SizeOfChunk(Picture) +
    SizeOfChunk(Exif));
  At := 0;
  PutName('RIFF');
  PutNumber(Length(Result) - 8, 4);
  PutName('WEBP');
  if Head <> nil then
    PutChunk('VP8X', Head);
  if Icc <> nil then
    PutChunk('ICCP', Icc);
  PutChunk('VP8L', Picture);
  if Exif <> nil then
    PutChunk('EXIF', Exif);
end;

end.
