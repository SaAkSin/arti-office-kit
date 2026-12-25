{ Pictures of black and white as fax machines send them: groups 3 and 4 }
unit Office.Pdf.Fax;

{$mode delphi}{$H+}

interface

uses
  SysUtils;

type
  TFaxSetup = record
    { Below 0 for group 4, 0 for lines on their own, above 0 for a mix of both }
    K: Integer;
    Columns, Rows: Integer;
    AlignsBytes, BlackIsOne, EndsLines: Boolean;
  end;

{ One bit for each point, in rows of whole bytes. 0 is black when BlackIsOne is not set. }
function FaxDecode(const Data: TBytes; const Setup: TFaxSetup): TBytes;
{ The same from a place in the data. End_ is behind the last byte that was used. }
function FaxDecodeAt(const Data: TBytes; From: Integer; const Setup: TFaxSetup;
  out End_: Integer): TBytes;

implementation

uses
  Math;

{$R-}{$Q-}

const
  { The codes for 0 to 63 points and then those for 64, 128 and so on }
  WhiteCodes = '00110101 000111 0111 1000 1011 1100 1110 1111 10011 10100 00111 01000 001000 ' +
    '000011 110100 110101 101010 101011 0100111 0001100 0001000 0010111 0000011 0000100 ' +
    '0101000 0101011 0010011 0100100 0011000 00000010 00000011 00011010 00011011 00010010 ' +
    '00010011 00010100 00010101 00010110 00010111 00101000 00101001 00101010 00101011 ' +
    '00101100 00101101 00000100 00000101 00001010 00001011 01010010 01010011 01010100 ' +
    '01010101 00100100 00100101 01011000 01011001 01011010 01011011 01001010 01001011 ' +
    '00110010 00110011 00110100 ' +
    '11011 10010 010111 0110111 00110110 00110111 01100100 01100101 01101000 01100111 ' +
    '011001100 011001101 011010010 011010011 011010100 011010101 011010110 011010111 ' +
    '011011000 011011001 011011010 011011011 010011000 010011001 010011010 011000 010011011 ';
  BlackCodes = '0000110111 010 11 10 011 0011 0010 00011 000101 000100 0000100 0000101 ' +
    '0000111 00000100 00000111 000011000 0000010111 0000011000 0000001000 00001100111 ' +
    '00001101000 00001101100 00000110111 00000101000 00000010111 00000011000 000011001010 ' +
    '000011001011 000011001100 000011001101 000001101000 000001101001 000001101010 ' +
    '000001101011 000011010010 000011010011 000011010100 000011010101 000011010110 ' +
    '000011010111 000001101100 000001101101 000011011010 000011011011 000001010100 ' +
    '000001010101 000001010110 000001010111 000001100100 000001100101 000001010010 ' +
    '000001010011 000000100100 000000110111 000000111000 000000100111 000000101000 ' +
    '000001011000 000001011001 000000101011 000000101100 000001011010 000001100110 ' +
    '000001100111 ' +
    '0000001111 000011001000 000011001001 000001011011 000000110011 000000110100 ' +
    '000000110101 0000001101100 0000001101101 0000001001010 0000001001011 0000001001100 ' +
    '0000001001101 0000001110010 0000001110011 0000001110100 0000001110101 0000001110110 ' +
    '0000001110111 0000001010010 0000001010011 0000001010100 0000001010101 0000001011010 ' +
    '0000001011011 0000001100100 0000001100101 ';
  MoreCodes = '00000001000 00000001100 00000001101 000000010010 000000010011 000000010100 ' +
    '000000010101 000000010110 000000010111 000000011100 000000011101 000000011110 ' +
    '000000011111 ';

type
  TCode = record
    Run: SmallInt;
    Size: Byte;
  end;
  { By the next 13 bits }
  TCodes = array[0..8191] of TCode;

var
  Codes: array[Boolean] of TCodes;
  HasCodes: Boolean = False;

procedure MakeCodes;

  procedure Add(var Table: TCodes; const List: string; First: Boolean);
  var
    I, N, Bits, Size, Run, J: Integer;
  begin
    N := 0;
    Bits := 0;
    Size := 0;
    for I := 1 to Length(List) do
      if List[I] = ' ' then
      begin
        if Size = 0 then Continue;
        if not First then
          Run := 1792 + 64 * N
        else if N < 64 then
          Run := N
        else
          Run := (N - 63) * 64;
        for J := 0 to (1 shl (13 - Size)) - 1 do
        begin
          Table[Bits shl (13 - Size) + J].Run := Run;
          Table[Bits shl (13 - Size) + J].Size := Size;
        end;
        Inc(N);
        Bits := 0;
        Size := 0;
      end
      else
      begin
        Bits := Bits * 2 + Ord(List[I]) - 48;
        Inc(Size);
      end;
  end;

begin
  if HasCodes then Exit;
  Add(Codes[False], WhiteCodes, True);
  Add(Codes[False], MoreCodes, False);
  Add(Codes[True], BlackCodes, True);
  Add(Codes[True], MoreCodes, False);
  HasCodes := True;
end;

function FaxDecode(const Data: TBytes; const Setup: TFaxSetup): TBytes;
var
  End_: Integer;
begin
  Result := FaxDecodeAt(Data, 0, Setup, End_);
end;

function FaxDecodeAt(const Data: TBytes; From: Integer; const Setup: TFaxSetup;
  out End_: Integer): TBytes;
var
  Bit: Int64;
  Total: Int64;
  { Where the color changes, in the line before and in this one }
  Before, Now: array of Integer;
  BeforeCount, NowCount, Row, RowSize, Rows, Columns, B1, A0, Run, First, I, Next: Integer;
  IsBlack, IsFlat, Good: Boolean;

  function Peek(Count: Integer): Integer;
  var
    P, K: Integer;
    Held: LongWord;
  begin
    P := Bit shr 3;
    Held := 0;
    for K := 0 to 3 do
    begin
      Held := Held shl 8;
      if P + K < Length(Data) then
        Held := Held or Data[P + K];
    end;
    Result := (Held shl (Bit and 7)) shr (32 - Count);
  end;

  { A run of one color, or -1 }
  function ReadRun(Black: Boolean): Integer;
  var
    Code: TCode;
  begin
    Result := 0;
    repeat
      Code := Codes[Black][Peek(13)];
      if (Code.Size = 0) or (Bit >= Total) then Exit(-1);
      Inc(Bit, Code.Size);
      Inc(Result, Code.Run);
    until Code.Run < 64;
  end;

  procedure Change(At: Integer);
  begin
    Now[NowCount] := Min(At, Columns);
    Inc(NowCount);
  end;

  { The first change in the line before that is right of A0 and to the other color }
  procedure FindB1;
  begin
    B1 := Ord(IsBlack);
    while (B1 < BeforeCount) and (Before[B1] <= A0) and ((A0 >= 0) or (Before[B1] < 0)) do
      Inc(B1, 2);
  end;

  function BeforeAt(Index: Integer): Integer;
  begin
    if Index < BeforeCount then
      Result := Before[Index]
    else
      Result := Columns;
  end;

  function ReadFlat: Boolean;
  begin
    A0 := 0;
    IsBlack := False;
    while A0 < Columns do
    begin
      Run := ReadRun(IsBlack);
      if Run < 0 then Exit(False);
      Inc(A0, Run);
      Change(A0);
      IsBlack := not IsBlack;
    end;
    Result := True;
  end;

  function ReadAgainst: Boolean;
  var
    V: Integer;
  begin
    A0 := -1;
    IsBlack := False;
    while A0 < Columns do
    begin
      if Bit >= Total then Exit(False);
      FindB1;
      V := Peek(7);
      if V >= 64 then
      begin
        Inc(Bit);
        A0 := BeforeAt(B1);
      end
      else if V >= 48 then
      begin
        Inc(Bit, 3);
        A0 := BeforeAt(B1) + 1;
      end
      else if V >= 32 then
      begin
        Inc(Bit, 3);
        A0 := BeforeAt(B1) - 1;
      end
      else if V >= 16 then
      begin
        { Two runs, whatever the line before has }
        Inc(Bit, 3);
        A0 := Max(A0, 0);
        First := ReadRun(IsBlack);
        if First < 0 then Exit(False);
        Next := ReadRun(not IsBlack);
        if Next < 0 then Exit(False);
        Change(A0 + First);
        A0 := A0 + First + Next;
        Change(A0);
        if NowCount > Columns + 2 then Exit(False);
        Continue;
      end
      else if V >= 8 then
      begin
        { The line before has a run here that this one has not. }
        Inc(Bit, 4);
        A0 := BeforeAt(B1 + 1);
        Continue;
      end
      else if V >= 6 then
      begin
        Inc(Bit, 6);
        A0 := BeforeAt(B1) + 2;
      end
      else if V >= 4 then
      begin
        Inc(Bit, 6);
        A0 := BeforeAt(B1) - 2;
      end
      else if V = 3 then
      begin
        Inc(Bit, 7);
        A0 := BeforeAt(B1) + 3;
      end
      else if V = 2 then
      begin
        Inc(Bit, 7);
        A0 := BeforeAt(B1) - 3;
      end
      else
        Exit(False);
      Change(A0);
      if NowCount > Columns + 2 then Exit(False);
      IsBlack := not IsBlack;
    end;
    Result := True;
  end;

  { Passes over the sign for the end of a line. True when it was there. }
  function PassEnd: Boolean;
  var
    Mark: Int64;
  begin
    Mark := Bit;
    { Zeros may stand before it. }
    while (Bit < Total) and (Peek(12) = 0) do
      Inc(Bit);
    Result := (Bit < Total) and (Peek(12) = 1);
    if Result then
      Inc(Bit, 12)
    else
      Bit := Mark;
  end;

  procedure Paint(X1, X2: Integer);
  var
    X: Integer;
  begin
    X := X1;
    while (X < X2) and (X and 7 <> 0) do
    begin
      Result[Row * RowSize + X shr 3] := Result[Row * RowSize + X shr 3] or $80 shr (X and 7);
      Inc(X);
    end;
    while X + 8 <= X2 do
    begin
      Result[Row * RowSize + X shr 3] := $FF;
      Inc(X, 8);
    end;
    while X < X2 do
    begin
      Result[Row * RowSize + X shr 3] := Result[Row * RowSize + X shr 3] or $80 shr (X and 7);
      Inc(X);
    end;
  end;

begin
  MakeCodes;
  Columns := EnsureRange(Setup.Columns, 1, 65536);
  RowSize := (Columns + 7) div 8;
  Rows := Setup.Rows;
  Result := nil;
  SetLength(Result, RowSize * Max(Rows, 64));
  SetLength(Before, Columns + 8);
  SetLength(Now, Columns + 8);
  BeforeCount := 0;
  Total := Int64(Length(Data)) * 8;
  Bit := Int64(From) * 8;
  Row := 0;
  while (Rows <= 0) or (Row < Rows) do
  begin
    if Bit >= Total then Break;
    if Setup.AlignsBytes and (Setup.K < 0) then
      Bit := (Bit + 7) and not 7;
    NowCount := 0;
    if Setup.K < 0 then
    begin
      { The end of the page is two ends of lines. }
      if Peek(24) = $1001 then
      begin
        Inc(Bit, 24);
        Break;
      end;
      Good := ReadAgainst;
      if not Good and (NowCount = 0) then Break;
    end
    else
    begin
      if PassEnd then
      begin
        { More of them after another end the page. }
        if (Peek(12) = 1) and (Setup.K = 0) then Break;
        if (Setup.K > 0) and (Peek(13) and $FFF = 1) then Break;
      end
      else if Setup.AlignsBytes then
        Bit := (Bit + 7) and not 7;
      if Bit >= Total then Break;
      IsFlat := True;
      if Setup.K > 0 then
      begin
        IsFlat := Peek(1) = 1;
        Inc(Bit);
      end;
      if IsFlat then
        Good := ReadFlat
      else
        Good := ReadAgainst;
      if not Good then
        { The next line begins after its sign. }
        while (Bit < Total) and (Peek(12) <> 1) do
          Inc(Bit);
    end;
    if (Row + 1) * RowSize > Length(Result) then
      SetLength(Result, Length(Result) * 2);
    I := 0;
    while I < NowCount do
    begin
      if I + 1 < NowCount then
        Paint(Max(Now[I], 0), Now[I + 1])
      else
        Paint(Max(Now[I], 0), Columns);
      Inc(I, 2);
    end;
    Before := Copy(Now, 0, Length(Now));
    BeforeCount := NowCount;
    Inc(Row);
    if not Good and (Setup.K < 0) then Break;
  end;
  if Rows <= 0 then
    Rows := Row;
  SetLength(Result, Rows * RowSize);
  if not Setup.BlackIsOne then
    for I := 0 to High(Result) do
      Result[I] := not Result[I];
  End_ := Min((Bit + 7) div 8, Length(Data));
end;

end.
