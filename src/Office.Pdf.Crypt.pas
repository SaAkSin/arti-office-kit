{ The encryption of PDF files with a password: RC4 and AES, revisions 2 to 6 }
unit Office.Pdf.Crypt;

{$mode delphi}{$H+}

interface

uses
  SysUtils;

type
  TPdfCryptMethod = (cmNone, cmRc4, cmAes128, cmAes256);

  TPdfCryptSetup = record
    V, R, Bits: Integer;
    { What a reader may do, as bits }
    P: LongInt;
    O, U, OE, UE, Perms, Id: string;
    Streams, Strings: TPdfCryptMethod;
    HidesMetadata: Boolean;
  end;

  TPdfCrypt = class
  private
    FKey: string;
    FIsOwner: Boolean;
    function KeyFor(Num, Gen: Integer; Method: TPdfCryptMethod): string;
    function OldKey(const Password: string): string;
    function OldUser(const Key: string): string;
    function OpenNew(const Password: string): Boolean;
    function OpenOld(const Password: string): Boolean;
    function Crypt(const Data: string; Num, Gen: Integer; Method: TPdfCryptMethod;
      Encrypts: Boolean): string;
  public
    Setup: TPdfCryptSetup;
    constructor Create(const ASetup: TPdfCryptSetup);
    { A new one with AES of 256 bits. An empty password for the owner is that of the user. }
    constructor CreateNew(const UserPassword, OwnerPassword: string; Permissions: LongInt);
    { False when it is not the password of the user or of the owner }
    function Open(const Password: string): Boolean;
    function DecryptString(const Data: string; Num, Gen: Integer): string;
    function EncryptString(const Data: string; Num, Gen: Integer): string;
    function DecryptStream(const Data: TBytes; Num, Gen: Integer): TBytes;
    function EncryptStream(const Data: TBytes; Num, Gen: Integer): TBytes;
    { The password was the one that may change everything. }
    property IsOwner: Boolean read FIsOwner;
  end;

{ Bits is 256, 384 or 512. }
function Sha2(const Data: string; Bits: Integer): string;
function Md5Of(const Data: string): string;
{ Keys of 16 or 32 bytes. Pads tells whether the last block has bytes that say how many of them
  are not of the text. }
function AesCbcEncrypt(const Data, Key, Start: string; Pads: Boolean): string;
function AesCbcDecrypt(const Data, Key, Start: string; Pads: Boolean): string;
function BytesToText(const Data: TBytes): string;
function TextToBytes(const Text: string): TBytes;
function RandomText(Count: Integer): string;

implementation

uses
  Math, md5;

{$R-}{$Q-}

const
  Padding: array[0..31] of Byte = ($28, $BF, $4E, $5E, $4E, $75, $8A, $41, $64, $00, $4E, $56,
    $FF, $FA, $01, $08, $2E, $2E, $00, $B6, $D0, $68, $3E, $80, $2F, $0C, $A9, $FE, $64, $53,
    $69, $7A);

function BytesToText(const Data: TBytes): string;
begin
  SetLength(Result, Length(Data));
  if Data <> nil then
    Move(Data[0], Result[1], Length(Data));
end;

function TextToBytes(const Text: string): TBytes;
begin
  SetLength(Result, Length(Text));
  if Text <> '' then
    Move(Text[1], Result[0], Length(Text));
end;

function RandomText(Count: Integer): string;
var
  G: TGUID;
  Part: string;
begin
  Result := '';
  while Length(Result) < Count do
  begin
    CreateGUID(G);
    SetLength(Part, SizeOf(G));
    Move(G, Part[1], SizeOf(G));
    { Not all bits of these are free. }
    Result := Result + Md5Of(Part);
  end;
  SetLength(Result, Count);
end;

function Md5Of(const Data: string): string;
var
  Digest: TMD5Digest;
begin
  Digest := MD5Buffer(PAnsiChar(Data)^, Length(Data));
  SetLength(Result, 16);
  Move(Digest, Result[1], 16);
end;

{ SHA-2. The numbers are the first bits of the roots of the first primes. }

var
  Round64: array[0..79] of QWord;
  Start512, Start384: array[0..7] of QWord;
  HasRounds: Boolean = False;

{ The first 64 bits behind the point of a root of a whole number, with whole numbers alone }
function RootBits(Prime, Degree: Integer): QWord;
var
  Digits: array[0..7] of LongWord;

  { Whether the number of Digits, with 32 bits before the point and 64 behind it, is at most the
    root }
  function Fits(High_: LongWord; Low: QWord): Boolean;
  var
    A, B, C: array[0..12] of LongWord;
    N, K, I, J: Integer;
    Carry: QWord;
  begin
    FillChar(A, SizeOf(A), 0);
    A[0] := LongWord(Low);
    A[1] := LongWord(Low shr 32);
    A[2] := High_;
    B := A;
    N := 3;
    for K := 2 to Degree do
    begin
      FillChar(C, SizeOf(C), 0);
      for I := 0 to N - 1 do
      begin
        Carry := 0;
        for J := 0 to 2 do
        begin
          Carry := Carry + C[I + J] + QWord(B[I]) * A[J];
          C[I + J] := LongWord(Carry);
          Carry := Carry shr 32;
        end;
        C[I + 3] := C[I + 3] + LongWord(Carry);
      end;
      B := C;
      Inc(N, 3);
    end;
    { The whole part stands at 2 * Degree. }
    Result := (B[2 * Degree] < LongWord(Prime)) and (B[2 * Degree + 1] = 0);
  end;

var
  Whole: LongWord;
  I: Integer;
begin
  FillChar(Digits, SizeOf(Digits), 0);
  Whole := 1;
  while Fits(Whole + 1, 0) do
    Inc(Whole);
  Result := 0;
  for I := 63 downto 0 do
    if Fits(Whole, Result or QWord(1) shl I) then
      Result := Result or QWord(1) shl I;
end;

procedure MakeRounds;
var
  Prime, N, D: Integer;
  IsPrime: Boolean;
begin
  if HasRounds then Exit;
  Prime := 2;
  N := 0;
  while N < 80 do
  begin
    IsPrime := True;
    for D := 2 to Trunc(Sqrt(Prime)) do
      if Prime mod D = 0 then
        IsPrime := False;
    if IsPrime then
    begin
      Round64[N] := RootBits(Prime, 3);
      if N < 8 then
        Start512[N] := RootBits(Prime, 2)
      else if N < 16 then
        Start384[N - 8] := RootBits(Prime, 2);
      Inc(N);
    end;
    Inc(Prime);
  end;
  HasRounds := True;
end;

function Sha256(const Data: string): string;
var
  H: array[0..7] of LongWord;
  W: array[0..63] of LongWord;
  Text: string;
  A, B, C, D, E, F, G, X, T1, T2: LongWord;
  I, P, Size: Integer;
begin
  for I := 0 to 7 do
    H[I] := Start512[I] shr 32;
  Size := (Length(Data) + 9 + 63) div 64 * 64;
  SetLength(Text, Size);
  FillChar(Text[1], Size, 0);
  if Data <> '' then
    Move(Data[1], Text[1], Length(Data));
  Byte(Text[Length(Data) + 1]) := $80;
  PQWord(@Text[Size - 7])^ := NtoBE(QWord(Length(Data)) * 8);
  P := 1;
  while P < Size do
  begin
    for I := 0 to 15 do
      W[I] := BEtoN(PLongWord(@Text[P + I * 4])^);
    for I := 16 to 63 do
      W[I] := W[I - 16] + W[I - 7] + (RorDWord(W[I - 15], 7) xor RorDWord(W[I - 15], 18) xor
        (W[I - 15] shr 3)) + (RorDWord(W[I - 2], 17) xor RorDWord(W[I - 2], 19) xor
        (W[I - 2] shr 10));
    A := H[0]; B := H[1]; C := H[2]; D := H[3]; E := H[4]; F := H[5]; G := H[6]; X := H[7];
    for I := 0 to 63 do
    begin
      T1 := X + (RorDWord(E, 6) xor RorDWord(E, 11) xor RorDWord(E, 25)) +
        ((E and F) xor (not E and G)) + LongWord(Round64[I] shr 32) + W[I];
      T2 := (RorDWord(A, 2) xor RorDWord(A, 13) xor RorDWord(A, 22)) +
        ((A and B) xor (A and C) xor (B and C));
      X := G; G := F; F := E; E := D + T1; D := C; C := B; B := A; A := T1 + T2;
    end;
    H[0] := H[0] + A; H[1] := H[1] + B; H[2] := H[2] + C; H[3] := H[3] + D;
    H[4] := H[4] + E; H[5] := H[5] + F; H[6] := H[6] + G; H[7] := H[7] + X;
    Inc(P, 64);
  end;
  SetLength(Result, 32);
  for I := 0 to 7 do
    PLongWord(@Result[1 + I * 4])^ := NtoBE(H[I]);
end;

function Sha2(const Data: string; Bits: Integer): string;
var
  H: array[0..7] of QWord;
  W: array[0..79] of QWord;
  Text: string;
  A, B, C, D, E, F, G, X, T1, T2: QWord;
  I, P, Size: Integer;
begin
  MakeRounds;
  if Bits = 256 then Exit(Sha256(Data));
  if Bits = 384 then
    Move(Start384, H, SizeOf(H))
  else
    Move(Start512, H, SizeOf(H));
  Size := (Length(Data) + 17 + 127) div 128 * 128;
  SetLength(Text, Size);
  FillChar(Text[1], Size, 0);
  if Data <> '' then
    Move(Data[1], Text[1], Length(Data));
  Byte(Text[Length(Data) + 1]) := $80;
  PQWord(@Text[Size - 7])^ := NtoBE(QWord(Length(Data)) * 8);
  P := 1;
  while P < Size do
  begin
    for I := 0 to 15 do
      W[I] := BEtoN(PQWord(@Text[P + I * 8])^);
    for I := 16 to 79 do
      W[I] := W[I - 16] + W[I - 7] + (RorQWord(W[I - 15], 1) xor RorQWord(W[I - 15], 8) xor
        (W[I - 15] shr 7)) + (RorQWord(W[I - 2], 19) xor RorQWord(W[I - 2], 61) xor
        (W[I - 2] shr 6));
    A := H[0]; B := H[1]; C := H[2]; D := H[3]; E := H[4]; F := H[5]; G := H[6]; X := H[7];
    for I := 0 to 79 do
    begin
      T1 := X + (RorQWord(E, 14) xor RorQWord(E, 18) xor RorQWord(E, 41)) +
        ((E and F) xor (not E and G)) + Round64[I] + W[I];
      T2 := (RorQWord(A, 28) xor RorQWord(A, 34) xor RorQWord(A, 39)) +
        ((A and B) xor (A and C) xor (B and C));
      X := G; G := F; F := E; E := D + T1; D := C; C := B; B := A; A := T1 + T2;
    end;
    H[0] := H[0] + A; H[1] := H[1] + B; H[2] := H[2] + C; H[3] := H[3] + D;
    H[4] := H[4] + E; H[5] := H[5] + F; H[6] := H[6] + G; H[7] := H[7] + X;
    Inc(P, 128);
  end;
  SetLength(Result, 64);
  for I := 0 to 7 do
    PQWord(@Result[1 + I * 8])^ := NtoBE(H[I]);
  SetLength(Result, Bits div 8);
end;

{ RC4 }

function Rc4(const Data, Key: string): string;
var
  S: array[0..255] of Byte;
  I, J, K: Integer;
  T: Byte;
begin
  Result := Data;
  UniqueString(Result);
  if Key = '' then Exit;
  for I := 0 to 255 do
    S[I] := I;
  J := 0;
  for I := 0 to 255 do
  begin
    J := (J + S[I] + Ord(Key[1 + I mod Length(Key)])) and $FF;
    T := S[I];
    S[I] := S[J];
    S[J] := T;
  end;
  I := 0;
  J := 0;
  for K := 1 to Length(Result) do
  begin
    I := (I + 1) and $FF;
    J := (J + S[I]) and $FF;
    T := S[I];
    S[I] := S[J];
    S[J] := T;
    Byte(Result[K]) := Ord(Result[K]) xor S[(S[I] + S[J]) and $FF];
  end;
end;

{ AES }

type
  TAesBlock = array[0..15] of Byte;
  TAesKeys = record
    Rounds: Integer;
    Bytes: array[0..239] of Byte;
  end;

var
  Box, Back: array[Byte] of Byte;
  Times: array[0..3, Byte] of Byte;
  HasBox: Boolean = False;

function XTime(B: Byte): Byte; inline;
begin
  Result := B shl 1;
  if B and $80 <> 0 then
    Result := Result xor $1B;
end;

function Product(A, B: Byte): Byte;
begin
  Result := 0;
  while B <> 0 do
  begin
    if B and 1 <> 0 then
      Result := Result xor A;
    A := XTime(A);
    B := B shr 1;
  end;
end;

procedure MakeBox;
var
  P, Q, X: Byte;
  I: Integer;
begin
  if HasBox then Exit;
  P := 1;
  Q := 1;
  repeat
    P := P xor XTime(P);
    Q := Q xor (Q shl 1);
    Q := Q xor (Q shl 2);
    Q := Q xor (Q shl 4);
    if Q and $80 <> 0 then
      Q := Q xor $09;
    X := Q xor RolByte(Q, 1) xor RolByte(Q, 2) xor RolByte(Q, 3) xor RolByte(Q, 4) xor $63;
    Box[P] := X;
    Back[X] := P;
  until P = 1;
  Box[0] := $63;
  Back[$63] := 0;
  for I := 0 to 255 do
  begin
    Times[0, I] := Product(I, 14);
    Times[1, I] := Product(I, 11);
    Times[2, I] := Product(I, 13);
    Times[3, I] := Product(I, 9);
  end;
  HasBox := True;
end;

procedure MakeKeys(const Key: string; out Keys: TAesKeys);
var
  Words, Size, I, J: Integer;
  T: array[0..3] of Byte;
  X, R: Byte;
begin
  MakeBox;
  Words := Length(Key) div 4;
  Keys.Rounds := Words + 6;
  Size := (Keys.Rounds + 1) * 4;
  Move(Key[1], Keys.Bytes[0], Length(Key));
  R := 1;
  for I := Words to Size - 1 do
  begin
    Move(Keys.Bytes[(I - 1) * 4], T, 4);
    if I mod Words = 0 then
    begin
      X := T[0];
      T[0] := Box[T[1]] xor R;
      T[1] := Box[T[2]];
      T[2] := Box[T[3]];
      T[3] := Box[X];
      R := XTime(R);
    end
    else if (Words > 6) and (I mod Words = 4) then
      for J := 0 to 3 do
        T[J] := Box[T[J]];
    for J := 0 to 3 do
      Keys.Bytes[I * 4 + J] := Keys.Bytes[(I - Words) * 4 + J] xor T[J];
  end;
end;

procedure EncryptBlock(var B: TAesBlock; const Keys: TAesKeys);
var
  R, I: Integer;
  T: TAesBlock;
  A0, A1, A2, A3, All: Byte;
begin
  for I := 0 to 15 do
    B[I] := B[I] xor Keys.Bytes[I];
  for R := 1 to Keys.Rounds do
  begin
    for I := 0 to 15 do
      T[I] := Box[B[(I + (I and 3) * 4) and 15]];
    if R < Keys.Rounds then
      for I := 0 to 3 do
      begin
        A0 := T[I * 4]; A1 := T[I * 4 + 1]; A2 := T[I * 4 + 2]; A3 := T[I * 4 + 3];
        All := A0 xor A1 xor A2 xor A3;
        T[I * 4] := A0 xor All xor XTime(A0 xor A1);
        T[I * 4 + 1] := A1 xor All xor XTime(A1 xor A2);
        T[I * 4 + 2] := A2 xor All xor XTime(A2 xor A3);
        T[I * 4 + 3] := A3 xor All xor XTime(A3 xor A0);
      end;
    for I := 0 to 15 do
      B[I] := T[I] xor Keys.Bytes[R * 16 + I];
  end;
end;

procedure DecryptBlock(var B: TAesBlock; const Keys: TAesKeys);
var
  R, I: Integer;
  T: TAesBlock;
  A0, A1, A2, A3: Byte;
begin
  for I := 0 to 15 do
    B[I] := B[I] xor Keys.Bytes[Keys.Rounds * 16 + I];
  for R := Keys.Rounds - 1 downto 0 do
  begin
    for I := 0 to 15 do
      T[(I + (I and 3) * 4) and 15] := Back[B[I]];
    for I := 0 to 15 do
      T[I] := T[I] xor Keys.Bytes[R * 16 + I];
    if R > 0 then
      for I := 0 to 3 do
      begin
        A0 := T[I * 4]; A1 := T[I * 4 + 1]; A2 := T[I * 4 + 2]; A3 := T[I * 4 + 3];
        T[I * 4] := Times[0, A0] xor Times[1, A1] xor Times[2, A2] xor Times[3, A3];
        T[I * 4 + 1] := Times[3, A0] xor Times[0, A1] xor Times[1, A2] xor Times[2, A3];
        T[I * 4 + 2] := Times[2, A0] xor Times[3, A1] xor Times[0, A2] xor Times[1, A3];
        T[I * 4 + 3] := Times[1, A0] xor Times[2, A1] xor Times[3, A2] xor Times[0, A3];
      end;
    B := T;
  end;
end;

function AesCbcEncrypt(const Data, Key, Start: string; Pads: Boolean): string;
var
  Keys: TAesKeys;
  Last, B: TAesBlock;
  I, P, Pad: Integer;
begin
  MakeKeys(Key, Keys);
  Result := Data;
  if Pads then
  begin
    Pad := 16 - Length(Data) mod 16;
    Result := Result + StringOfChar(Chr(Pad), Pad);
  end;
  UniqueString(Result);
  Move(Start[1], Last, 16);
  P := 1;
  while P + 15 <= Length(Result) do
  begin
    Move(Result[P], B, 16);
    for I := 0 to 15 do
      B[I] := B[I] xor Last[I];
    EncryptBlock(B, Keys);
    Last := B;
    Move(B, Result[P], 16);
    Inc(P, 16);
  end;
end;

function AesCbcDecrypt(const Data, Key, Start: string; Pads: Boolean): string;
var
  Keys: TAesKeys;
  Last, Next, B: TAesBlock;
  I, P: Integer;
begin
  MakeKeys(Key, Keys);
  Result := Copy(Data, 1, Length(Data) div 16 * 16);
  UniqueString(Result);
  Move(Start[1], Last, 16);
  P := 1;
  while P + 15 <= Length(Result) do
  begin
    Move(Result[P], B, 16);
    Next := B;
    DecryptBlock(B, Keys);
    for I := 0 to 15 do
      B[I] := B[I] xor Last[I];
    Last := Next;
    Move(B, Result[P], 16);
    Inc(P, 16);
  end;
  if Pads and (Result <> '') and (Ord(Result[Length(Result)]) in [1..16]) then
    SetLength(Result, Length(Result) - Ord(Result[Length(Result)]));
end;

{ TPdfCrypt }

constructor TPdfCrypt.Create(const ASetup: TPdfCryptSetup);
begin
  inherited Create;
  Setup := ASetup;
end;

function Padded(const Password: string): string;
var
  I: Integer;
begin
  Result := Copy(Password, 1, 32);
  I := 0;
  while Length(Result) < 32 do
  begin
    Result := Result + Chr(Padding[I]);
    Inc(I);
  end;
end;

{ The key for revisions 2 to 4 }
function TPdfCrypt.OldKey(const Password: string): string;
var
  Data: string;
  I, Size: Integer;
begin
  Data := Padded(Password) + Copy(Setup.O, 1, 32);
  for I := 0 to 3 do
    Data := Data + Chr((LongWord(Setup.P) shr (8 * I)) and $FF);
  Data := Data + Setup.Id;
  if (Setup.R >= 4) and not Setup.HidesMetadata then
    for I := 0 to 3 do
      Data := Data + Chr(Padding[12]);
  Size := 5;
  if Setup.R >= 3 then
    Size := EnsureRange(Setup.Bits div 8, 5, 16);
  Result := Md5Of(Data);
  if Setup.R >= 3 then
    for I := 1 to 50 do
      Result := Md5Of(Copy(Result, 1, Size));
  SetLength(Result, Size);
end;

function Mixed(const Key: string; Value: Byte): string;
var
  I: Integer;
begin
  SetLength(Result, Length(Key));
  for I := 1 to Length(Key) do
    Byte(Result[I]) := Ord(Key[I]) xor Value;
end;

function TPdfCrypt.OldUser(const Key: string): string;
var
  I: Integer;
begin
  if Setup.R < 3 then Exit(Rc4(Padded(''), Key));
  Result := Md5Of(Padded('') + Setup.Id);
  for I := 0 to 19 do
    Result := Rc4(Result, Mixed(Key, I));
end;

function TPdfCrypt.OpenOld(const Password: string): Boolean;

  function Try_(const User: string): Boolean;
  var
    Key: string;
    Size: Integer;
  begin
    Key := OldKey(User);
    Size := 32;
    if Setup.R >= 3 then
      Size := 16;
    Result := Copy(OldUser(Key), 1, Size) = Copy(Setup.U, 1, Size);
    if Result then
      FKey := Key;
  end;

var
  Key, User: string;
  I, Size: Integer;
begin
  { The password of the owner hides the one of the user. }
  Size := 5;
  if Setup.R >= 3 then
    Size := EnsureRange(Setup.Bits div 8, 5, 16);
  Key := Md5Of(Padded(Password));
  if Setup.R >= 3 then
    for I := 1 to 50 do
      Key := Md5Of(Copy(Key, 1, 16));
  SetLength(Key, Size);
  User := Copy(Setup.O, 1, 32);
  if Setup.R < 3 then
    User := Rc4(User, Key)
  else
    for I := 19 downto 0 do
      User := Rc4(User, Mixed(Key, I));
  if Try_(User) then
  begin
    FIsOwner := True;
    Exit(True);
  end;
  Result := Try_(Password);
end;

{ The hash of revision 6, and the plain one of revision 5 }
function NewHash(const Password, Salt, User: string; Revision: Integer): string;
var
  K, K1, E: string;
  I, J, Sum: Integer;
begin
  K := Sha2(Password + Salt + User, 256);
  if Revision < 6 then Exit(K);
  I := 0;
  repeat
    K1 := '';
    for J := 1 to 64 do
      K1 := K1 + Password + K + User;
    E := AesCbcEncrypt(K1, Copy(K, 1, 16), Copy(K, 17, 16), False);
    Sum := 0;
    for J := 1 to 16 do
      Sum := Sum + Ord(E[J]);
    K := Sha2(E, 256 + 128 * (Sum mod 3));
    Inc(I);
  until (I >= 64) and (Ord(E[Length(E)]) <= I - 32);
  Result := Copy(K, 1, 32);
end;

function TPdfCrypt.OpenNew(const Password: string): Boolean;
var
  Text, Key, Zero: string;
begin
  Text := Copy(Password, 1, 127);
  Zero := StringOfChar(#0, 16);
  if (Length(Setup.O) < 48) or (Length(Setup.U) < 48) or (Length(Setup.UE) < 32) or
    (Length(Setup.OE) < 32) then Exit(False);
  if NewHash(Text, Copy(Setup.O, 33, 8), Copy(Setup.U, 1, 48), Setup.R) =
    Copy(Setup.O, 1, 32) then
  begin
    Key := NewHash(Text, Copy(Setup.O, 41, 8), Copy(Setup.U, 1, 48), Setup.R);
    FKey := AesCbcDecrypt(Copy(Setup.OE, 1, 32), Key, Zero, False);
    FIsOwner := True;
    Exit(True);
  end;
  Result := NewHash(Text, Copy(Setup.U, 33, 8), '', Setup.R) = Copy(Setup.U, 1, 32);
  if not Result then Exit;
  Key := NewHash(Text, Copy(Setup.U, 41, 8), '', Setup.R);
  FKey := AesCbcDecrypt(Copy(Setup.UE, 1, 32), Key, Zero, False);
end;

function TPdfCrypt.Open(const Password: string): Boolean;
begin
  FIsOwner := False;
  if Setup.R >= 5 then
    Result := OpenNew(Password)
  else
    Result := OpenOld(Password);
end;

constructor TPdfCrypt.CreateNew(const UserPassword, OwnerPassword: string; Permissions: LongInt);
var
  User, Owner, Zero, Salt, Perms: string;
  Size, I: Integer;
begin
  inherited Create;
  User := Copy(UserPassword, 1, 127);
  Owner := Copy(OwnerPassword, 1, 127);
  if Owner = '' then
    Owner := User;
  Zero := StringOfChar(#0, 16);
  Setup := Default(TPdfCryptSetup);
  Setup.V := 5;
  Setup.R := 6;
  Setup.Bits := 256;
  Setup.P := Permissions;
  Setup.Streams := cmAes256;
  Setup.Strings := cmAes256;
  Setup.HidesMetadata := True;
  FKey := RandomText(32);
  FIsOwner := True;
  Salt := RandomText(16);
  Setup.U := NewHash(User, Copy(Salt, 1, 8), '', 6) + Salt;
  Setup.UE := AesCbcEncrypt(FKey, NewHash(User, Copy(Salt, 9, 8), '', 6), Zero, False);
  Salt := RandomText(16);
  Setup.O := NewHash(Owner, Copy(Salt, 1, 8), Setup.U, 6) + Salt;
  Setup.OE := AesCbcEncrypt(FKey, NewHash(Owner, Copy(Salt, 9, 8), Setup.U, 6), Zero, False);
  SetLength(Perms, 16);
  for I := 0 to 3 do
  begin
    Byte(Perms[1 + I]) := (LongWord(Permissions) shr (8 * I)) and $FF;
    Byte(Perms[5 + I]) := $FF;
  end;
  Perms[9] := 'T';
  Perms[10] := 'a';
  Perms[11] := 'd';
  Perms[12] := 'b';
  Size := 4;
  Salt := RandomText(Size);
  Move(Salt[1], Perms[13], Size);
  { One block for itself is the same as one with a start of zeros. }
  Setup.Perms := AesCbcEncrypt(Perms, FKey, Zero, False);
end;

function TPdfCrypt.KeyFor(Num, Gen: Integer; Method: TPdfCryptMethod): string;
begin
  if Method = cmAes256 then Exit(FKey);
  Result := FKey + Chr(Num and $FF) + Chr((Num shr 8) and $FF) + Chr((Num shr 16) and $FF) +
    Chr(Gen and $FF) + Chr((Gen shr 8) and $FF);
  if Method = cmAes128 then
    Result := Result + 'sAlT';
  Result := Copy(Md5Of(Result), 1, Min(Length(FKey) + 5, 16));
end;

function TPdfCrypt.Crypt(const Data: string; Num, Gen: Integer; Method: TPdfCryptMethod;
  Encrypts: Boolean): string;
var
  Key, Start: string;
begin
  if Method = cmNone then Exit(Data);
  Key := KeyFor(Num, Gen, Method);
  if Method = cmRc4 then Exit(Rc4(Data, Key));
  if Length(Key) < 16 then Exit(Data);
  if Encrypts then
  begin
    Start := RandomText(16);
    Result := Start + AesCbcEncrypt(Data, Key, Start, True);
  end
  else if Length(Data) < 32 then
    Result := ''
  else
    Result := AesCbcDecrypt(Copy(Data, 17, MaxInt), Key, Copy(Data, 1, 16), True);
end;

function TPdfCrypt.DecryptString(const Data: string; Num, Gen: Integer): string;
begin
  Result := Crypt(Data, Num, Gen, Setup.Strings, False);
end;

function TPdfCrypt.EncryptString(const Data: string; Num, Gen: Integer): string;
begin
  Result := Crypt(Data, Num, Gen, Setup.Strings, True);
end;

function TPdfCrypt.DecryptStream(const Data: TBytes; Num, Gen: Integer): TBytes;
begin
  Result := TextToBytes(Crypt(BytesToText(Data), Num, Gen, Setup.Streams, False));
end;

function TPdfCrypt.EncryptStream(const Data: TBytes; Num, Gen: Integer): TBytes;
begin
  Result := TextToBytes(Crypt(BytesToText(Data), Num, Gen, Setup.Streams, True));
end;

end.
