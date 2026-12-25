{ How the streams of a PDF file are packed, but for the kinds that only pictures have }
unit Office.Pdf.Filters;

{$mode delphi}{$H+}

interface

uses
  SysUtils;

{ What can be unpacked of data that is broken comes back. }
function ZlibUnpack(const Data: TBytes): TBytes;
function ZlibPack(const Data: TBytes): TBytes;
function LzwDecode(const Data: TBytes; Early: Integer): TBytes;
function Ascii85Decode(const Data: TBytes): TBytes;
function AsciiHexDecode(const Data: TBytes): TBytes;
function RunLengthDecode(const Data: TBytes): TBytes;
function UndoPredictor(const Data: TBytes; Predictor, Colors, Bits, Columns: Integer): TBytes;

const
  { No stream of a file may become larger than this. }
  MaxUnpacked = 512 * 1024 * 1024;

implementation

uses
  Math, ZBase, ZInflate, Office.ZipGate;

{$R-}{$Q-}

function Unpack(const Data: TBytes; From: Integer; HasHeader: Boolean): TBytes;
var
  Stream: z_stream;
  Status, Bits: Integer;
  Got: Int64;
begin
  Result := nil;
  if From >= Length(Data) then Exit;
  FillChar(Stream, SizeOf(Stream), 0);
  Bits := MAX_WBITS;
  if not HasHeader then
    Bits := -Bits;
  if inflateInit2(Stream, Bits) <> Z_OK then Exit;
  Stream.next_in := @Data[From];
  Stream.avail_in := Length(Data) - From;
  Got := 0;
  SetLength(Result, Max(Length(Data) * 4, 4096));
  repeat
    if Got = Length(Result) then
    begin
      if Got >= MaxUnpacked then Break;
      SetLength(Result, Min(Got * 2, MaxUnpacked));
    end;
    Stream.next_out := @Result[Got];
    Stream.avail_out := Length(Result) - Got;
    Status := inflate(Stream, Z_SYNC_FLUSH);
    Got := Length(Result) - Stream.avail_out;
  until (Status <> Z_OK) or (Stream.avail_in = 0) and (Stream.avail_out > 0);
  inflateEnd(Stream);
  SetLength(Result, Got);
end;

function ZlibUnpack(const Data: TBytes): TBytes;
var
  From: Integer;
begin
  { Some files have breaks of lines before the data. }
  From := 0;
  while (From < Length(Data)) and (Data[From] in [10, 13]) do
    Inc(From);
  Result := Unpack(Data, From, True);
  if Result = nil then
    Result := Unpack(Data, From + 2, False);
  if Result = nil then
    Result := Unpack(Data, From, False);
end;

function ZlibPack(const Data: TBytes): TBytes;
var
  Inner: TBytes;
  A, B: LongWord;
  I, N: Integer;
begin
  Inner := DeflateRaw(Data);
  N := Length(Inner);
  SetLength(Result, N + 6);
  Result[0] := $78;
  Result[1] := $9C;
  if N > 0 then
    Move(Inner[0], Result[2], N);
  A := 1;
  B := 0;
  for I := 0 to High(Data) do
  begin
    A := A + Data[I];
    if A >= 65521 then
      Dec(A, 65521);
    B := B + A;
    if B >= 65521 then
      Dec(B, 65521);
  end;
  Result[N + 2] := B shr 8;
  Result[N + 3] := B and $FF;
  Result[N + 4] := A shr 8;
  Result[N + 5] := A and $FF;
end;

function LzwDecode(const Data: TBytes; Early: Integer): TBytes;
var
  Before: array[0..4096] of Integer;
  Last: array[0..4096] of Byte;
  Sizes: array[0..4096] of Integer;
  Next, Width, Code, Old, Held, Bits, P, N, I, K: Integer;
begin
  Result := nil;
  SetLength(Result, Length(Data) * 4 + 256);
  N := 0;
  for I := 0 to 255 do
  begin
    Before[I] := -1;
    Last[I] := I;
    Sizes[I] := 1;
  end;
  Next := 258;
  Width := 9;
  Old := -1;
  Held := 0;
  Bits := 0;
  P := 0;
  while True do
  begin
    while Bits < Width do
    begin
      if P >= Length(Data) then Break;
      Held := ((Held and $FFFFF) shl 8) or Data[P];
      Inc(P);
      Inc(Bits, 8);
    end;
    if Bits < Width then Break;
    Code := (Held shr (Bits - Width)) and ((1 shl Width) - 1);
    Dec(Bits, Width);
    if Code = 257 then Break;
    if Code = 256 then
    begin
      Next := 258;
      Width := 9;
      Old := -1;
      Continue;
    end;
    if (Code > Next) or (Code = Next) and (Old < 0) then Break;
    if (Old >= 0) and (Next < 4096) then
    begin
      Before[Next] := Old;
      Sizes[Next] := Sizes[Old] + 1;
      { The first byte of the text, which is that of the old one when the code is new }
      K := Code;
      if Code = Next then
        K := Old;
      while Before[K] >= 0 do
        K := Before[K];
      Last[Next] := Last[K];
      Inc(Next);
    end;
    if Code >= Next then Break;
    while N + Sizes[Code] > Length(Result) do
      SetLength(Result, Length(Result) * 2);
    K := Code;
    I := N + Sizes[Code] - 1;
    while K >= 0 do
    begin
      Result[I] := Last[K];
      Dec(I);
      K := Before[K];
    end;
    Inc(N, Sizes[Code]);
    if N > MaxUnpacked then Break;
    Old := Code;
    if Next + Early >= 2048 then
      Width := 12
    else if Next + Early >= 1024 then
      Width := 11
    else if Next + Early >= 512 then
      Width := 10
    else
      Width := 9;
  end;
  SetLength(Result, N);
end;

function Ascii85Decode(const Data: TBytes): TBytes;
var
  I, N, K, J: Integer;
  Sum: QWord;
begin
  SetLength(Result, Length(Data) * 4 + 8);
  N := 0;
  K := 0;
  Sum := 0;
  I := 0;
  if (Length(Data) > 1) and (Data[0] = Ord('<')) and (Data[1] = Ord('~')) then
    I := 2;
  while I < Length(Data) do
  begin
    case Data[I] of
      Ord('~'): Break;
      Ord('z'):
        if K = 0 then
        begin
          for J := 0 to 3 do
            Result[N + J] := 0;
          Inc(N, 4);
        end;
      Ord('!')..Ord('u'):
        begin
          Sum := Sum * 85 + Data[I] - 33;
          Inc(K);
          if K = 5 then
          begin
            for J := 0 to 3 do
              Result[N + J] := (Sum shr (24 - 8 * J)) and $FF;
            Inc(N, 4);
            K := 0;
            Sum := 0;
          end;
        end;
    end;
    Inc(I);
  end;
  if K > 1 then
  begin
    for J := K to 4 do
      Sum := Sum * 85 + 84;
    for J := 0 to K - 2 do
      Result[N + J] := (Sum shr (24 - 8 * J)) and $FF;
    Inc(N, K - 1);
  end;
  SetLength(Result, N);
end;

function AsciiHexDecode(const Data: TBytes): TBytes;
var
  I, N, V, First: Integer;
begin
  SetLength(Result, Length(Data) div 2 + 1);
  N := 0;
  First := -1;
  for I := 0 to High(Data) do
  begin
    case Data[I] of
      48..57: V := Data[I] - 48;
      65..70: V := Data[I] - 55;
      97..102: V := Data[I] - 87;
      Ord('>'): Break;
    else
      Continue;
    end;
    if First < 0 then
      First := V
    else
    begin
      Result[N] := First shl 4 or V;
      Inc(N);
      First := -1;
    end;
  end;
  if First >= 0 then
  begin
    Result[N] := First shl 4;
    Inc(N);
  end;
  SetLength(Result, N);
end;

function RunLengthDecode(const Data: TBytes): TBytes;
var
  I, N, Count: Integer;
begin
  Result := nil;
  SetLength(Result, Length(Data) * 4 + 128);
  I := 0;
  N := 0;
  while (I < Length(Data)) and (Data[I] <> 128) do
  begin
    if N + 128 > Length(Result) then
      SetLength(Result, Length(Result) * 2);
    if Data[I] < 128 then
    begin
      Count := Min(Data[I] + 1, Length(Data) - I - 1);
      if Count > 0 then
        Move(Data[I + 1], Result[N], Count);
      Inc(I, Count + 1);
    end
    else
    begin
      if I + 1 >= Length(Data) then Break;
      Count := 257 - Data[I];
      FillChar(Result[N], Count, Data[I + 1]);
      Inc(I, 2);
    end;
    Inc(N, Count);
  end;
  SetLength(Result, N);
end;

function UndoPredictor(const Data: TBytes; Predictor, Colors, Bits, Columns: Integer): TBytes;
var
  Step, Row, Rows, R, I, Kind, Src, Dst, A, B, C, P, PA, PB, PC, Take: Integer;
  Value, Mask, J, Bit: Integer;
  Left: array of Integer;
begin
  if (Colors < 1) or (Bits < 1) or (Columns < 1) or (Colors > 64) or (Bits > 16) then
    Exit(Data);
  Step := Max(1, Colors * Bits div 8);
  Row := (Int64(Colors) * Bits * Columns + 7) div 8;
  Result := nil;
  if Predictor = 2 then
  begin
    Result := System.Copy(Data, 0, Length(Data));
    Rows := Length(Data) div Row;
    for R := 0 to Rows - 1 do
      if Bits = 8 then
        for I := R * Row + Step to R * Row + Row - 1 do
          Result[I] := Result[I] + Result[I - Step]
      else if Bits = 16 then
      begin
        I := R * Row + Step;
        while I + 1 < R * Row + Row do
        begin
          Value := (Result[I] shl 8 + Result[I + 1] + Result[I - Step] shl 8 +
            Result[I - Step + 1]) and $FFFF;
          Result[I] := Value shr 8;
          Result[I + 1] := Value and $FF;
          Inc(I, 2);
        end;
      end
      else
      begin
        Left := nil;
        SetLength(Left, Colors);
        Mask := (1 shl Bits) - 1;
        for J := 0 to Columns * Colors - 1 do
        begin
          Bit := J * Bits;
          I := R * Row + Bit div 8;
          Bit := 8 - Bits - Bit mod 8;
          Value := (((Result[I] shr Bit) and Mask) + Left[J mod Colors]) and Mask;
          Left[J mod Colors] := Value;
          Result[I] := Result[I] and not (Mask shl Bit) or Value shl Bit;
        end;
      end;
    Exit;
  end;
  Rows := (Length(Data) + Row) div (Row + 1);
  SetLength(Result, Rows * Row);
  for R := 0 to Rows - 1 do
  begin
    Src := R * (Row + 1);
    Dst := R * Row;
    Kind := Data[Src];
    Inc(Src);
    Take := Min(Row, Length(Data) - Src);
    for I := 0 to Take - 1 do
    begin
      A := 0;
      B := 0;
      C := 0;
      if I >= Step then
        A := Result[Dst + I - Step];
      if R > 0 then
      begin
        B := Result[Dst + I - Row];
        if I >= Step then
          C := Result[Dst + I - Row - Step];
      end;
      case Kind of
        1: B := A;
        2: ;
        3: B := (A + B) div 2;
        4:
          begin
            P := A + B - C;
            PA := Abs(P - A);
            PB := Abs(P - B);
            PC := Abs(P - C);
            if (PA <= PB) and (PA <= PC) then
              B := A
            else if PB > PC then
              B := C;
          end;
      else
        B := 0;
      end;
      Result[Dst + I] := Data[Src + I] + B;
    end;
  end;
end;

end.
