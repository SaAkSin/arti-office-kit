{ The functions and the color spaces of PDF files }
unit Office.Pdf.Colors;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.Pdf.Objects, Office.Pdf.Raster;

const
  { More inks than this are not known in any file. }
  MaxInks = 32;

type
  TInks = array[0..MaxInks - 1] of Double;

  TPdfFunction = class
  private
    FKind: Integer;
    FDomain, FRange: TPdfNumbers;
    { For samples }
    FSizes: array of Integer;
    FEncode, FDecode: TPdfNumbers;
    FSamples: array of Double;
    { For powers between two colors }
    FC0, FC1: TPdfNumbers;
    FPower: Double;
    { For parts behind each other }
    FParts: array of TPdfFunction;
    FBounds: TPdfNumbers;
    { For programs }
    FCode: array of record
      Op: Integer;
      Value: Double;
    end;
    procedure ReadSamples(Obj: TPdfObj);
    procedure ReadProgram(const Text: string);
    procedure RunSamples(const Input: TInks; var Output: TInks);
    procedure RunProgram(const Input: TInks; var Output: TInks);
  public
    Inputs, Outputs: Integer;
    { Nil when it is none. An array of functions becomes one with several results. }
    class function OfObject(Obj: TPdfObj; Depth: Integer = 0): TPdfFunction;
    destructor Destroy; override;
    procedure Run(const Input: TInks; out Output: TInks);
  end;

  { What a profile says about three colors of light: how strong each is, and where they lie }
  TPdfProfile = class
  private
    FCurves: array[0..2, 0..255] of Double;
    FToScreen: array[0..2, 0..2] of Double;
  public
    { Nil when it is another kind of profile, or the one of screens }
    class function OfBytes(const Data: TBytes): TPdfProfile;
    function Color(const Inks: TInks): TRgba;
  end;

  TSpaceKind = (skGray, skRgb, skCmyk, skLab, skCalRgb, skIndexed, skTint, skPattern);

  TPdfColorSpace = class
  private
    FBase: TPdfColorSpace;
    FTint: TPdfFunction;
    FProfile: TPdfProfile;
    FTable: TBytes;
    FHigh: Integer;
    FIsNone: Boolean;
    FRange: array[0..3] of Double;
    FLast: TInks;
    FLastColor: TRgba;
    FHasLast: Boolean;
    function Make(const Inks: TInks): TRgba;
  public
    Kind: TSpaceKind;
    Count: Integer;
    destructor Destroy; override;
    { An opaque color }
    function Color(const Inks: TInks): TRgba;
    { What applies before a color is chosen }
    procedure Start(out Inks: TInks);
    { Where the values of a picture begin and end }
    procedure Span(Index, Bits: Integer; out Low, High_: Double);
    { Of a pattern without colors of its own, or of a table }
    property Base: TPdfColorSpace read FBase;
  end;

{ Never nil. Resources has the names, and may be nil. }
function LoadColorSpace(Obj, Resources: TPdfObj; Depth: Integer = 0): TPdfColorSpace;
function CmykColor(C, M, Y, K: Double): TRgba;

implementation

uses
  Math;

{$R-}{$Q-}

{ TPdfFunction }

class function TPdfFunction.OfObject(Obj: TPdfObj; Depth: Integer): TPdfFunction;
var
  I: Integer;
  Part, List: TPdfObj;
  Data: TBytes;
  S: string;
begin
  Result := nil;
  if Depth > 8 then Exit;
  if Obj.Kind = pkArray then
  begin
    { One for each result }
    Result := TPdfFunction.Create;
    Result.FKind := -1;
    for I := 0 to Min(Obj.Count, MaxInks) - 1 do
    begin
      SetLength(Result.FParts, I + 1);
      Result.FParts[I] := OfObject(Obj[I], Depth + 1);
      if Result.FParts[I] = nil then
      begin
        FreeAndNil(Result);
        Exit;
      end;
      Result.Inputs := Result.FParts[I].Inputs;
    end;
    Result.Outputs := Length(Result.FParts);
    Exit;
  end;
  if not Obj.IsDict and (Obj.Kind <> pkStream) then Exit;
  Result := TPdfFunction.Create;
  try
    Result.FKind := Obj.Get('FunctionType').AsInt(-2);
    Result.FDomain := Obj.Get('Domain').Numbers;
    Result.FRange := Obj.Get('Range').Numbers;
    Result.Inputs := Min(Length(Result.FDomain) div 2, MaxInks);
    Result.Outputs := Min(Length(Result.FRange) div 2, MaxInks);
    case Result.FKind of
      0: Result.ReadSamples(Obj);
      2:
        begin
          Result.FC0 := Obj.Get('C0').Numbers;
          Result.FC1 := Obj.Get('C1').Numbers;
          if Result.FC0 = nil then
            Result.FC0 := TPdfNumbers.Create(0);
          if Result.FC1 = nil then
            Result.FC1 := TPdfNumbers.Create(1);
          Result.FPower := Obj.Get('N').Num(1);
          Result.Outputs := Min(Min(Length(Result.FC0), Length(Result.FC1)), MaxInks);
        end;
      3:
        begin
          List := Obj.Get('Functions');
          Result.FBounds := Obj.Get('Bounds').Numbers;
          Result.FEncode := Obj.Get('Encode').Numbers;
          for I := 0 to List.Count - 1 do
          begin
            Part := List[I];
            SetLength(Result.FParts, I + 1);
            Result.FParts[I] := OfObject(Part, Depth + 1);
            if Result.FParts[I] = nil then
              raise Exception.Create('A part of the function is missing.');
            Result.Outputs := Result.FParts[I].Outputs;
          end;
          if (Length(Result.FParts) = 0) or
            (Length(Result.FBounds) < Length(Result.FParts) - 1) or
            (Length(Result.FEncode) < 2 * Length(Result.FParts)) or (Result.Inputs = 0) then
            raise Exception.Create('The function is not complete.');
        end;
      4:
        begin
          Data := Obj.Owner.Decode(Obj);
          SetString(S, PAnsiChar(Pointer(Data)), Length(Data));
          Result.ReadProgram(S);
        end;
    else
      raise Exception.Create('The function is not known.');
    end;
  except
    on E: Exception do
      FreeAndNil(Result);
  end;
end;

destructor TPdfFunction.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(FParts) do
    FParts[I].Free;
  inherited;
end;

procedure TPdfFunction.ReadSamples(Obj: TPdfObj);
var
  Data: TBytes;
  Bits, I, K, Total, Pos: Integer;
  V: Int64;
  List: TPdfObj;
begin
  List := Obj.Get('Size');
  Total := Outputs;
  if (List.Count < Inputs) or (Inputs = 0) or (Outputs = 0) then
    raise Exception.Create('The function is not complete.');
  SetLength(FSizes, Inputs);
  for I := 0 to Inputs - 1 do
  begin
    FSizes[I] := Max(List[I].AsInt, 1);
    if Int64(Total) * FSizes[I] > 16 * 1024 * 1024 then
      raise Exception.Create('The function is too large.');
    Total := Total * FSizes[I];
  end;
  Bits := Obj.Get('BitsPerSample').AsInt(8);
  if not (Bits in [1, 2, 4, 8, 12, 16, 24, 32]) then
    raise Exception.Create('The function is not known.');
  FEncode := Obj.Get('Encode').Numbers;
  if Length(FEncode) < 2 * Inputs then
  begin
    SetLength(FEncode, 2 * Inputs);
    for I := 0 to Inputs - 1 do
    begin
      FEncode[2 * I] := 0;
      FEncode[2 * I + 1] := FSizes[I] - 1;
    end;
  end;
  FDecode := Obj.Get('Decode').Numbers;
  if Length(FDecode) < 2 * Outputs then
    FDecode := FRange;
  Data := Obj.Owner.Decode(Obj);
  SetLength(FSamples, Total);
  Pos := 0;
  for I := 0 to Total - 1 do
  begin
    V := 0;
    if Bits >= 8 then
    begin
      if Bits = 12 then
      begin
        for K := 0 to 11 do
        begin
          V := V shl 1;
          if Pos shr 3 < Length(Data) then
            V := V or (Data[Pos shr 3] shr (7 - Pos and 7)) and 1;
          Inc(Pos);
        end;
      end
      else
        for K := 1 to Bits div 8 do
        begin
          V := V shl 8;
          if Pos shr 3 < Length(Data) then
            V := V or Data[Pos shr 3];
          Inc(Pos, 8);
        end;
    end
    else
    begin
      if Pos shr 3 < Length(Data) then
        V := (Data[Pos shr 3] shr (8 - Bits - Pos and 7)) and (1 shl Bits - 1);
      Inc(Pos, Bits);
    end;
    K := I mod Outputs;
    FSamples[I] := FDecode[2 * K] + V * (FDecode[2 * K + 1] - FDecode[2 * K]) /
      (Int64(1) shl Bits - 1);
  end;
end;

procedure TPdfFunction.RunSamples(const Input: TInks; var Output: TInks);
var
  I, K, Corner, At, Step: Integer;
  Low: array[0..MaxInks - 1] of Integer;
  Part: array[0..MaxInks - 1] of Double;
  X, W, Width: Double;
begin
  for I := 0 to Inputs - 1 do
  begin
    Width := FDomain[2 * I + 1] - FDomain[2 * I];
    X := FEncode[2 * I];
    if Width <> 0 then
      X := X + (Input[I] - FDomain[2 * I]) * (FEncode[2 * I + 1] - FEncode[2 * I]) / Width;
    X := EnsureRange(X, 0, FSizes[I] - 1);
    Low[I] := Min(Trunc(X), Max(FSizes[I] - 2, 0));
    Part[I] := X - Low[I];
  end;
  for K := 0 to Outputs - 1 do
    Output[K] := 0;
  for Corner := 0 to 1 shl Min(Inputs, 8) - 1 do
  begin
    W := 1;
    At := 0;
    Step := 1;
    for I := 0 to Inputs - 1 do
    begin
      if (Corner shr I) and 1 <> 0 then
      begin
        W := W * Part[I];
        At := At + Min(Low[I] + 1, FSizes[I] - 1) * Step;
      end
      else
      begin
        W := W * (1 - Part[I]);
        At := At + Low[I] * Step;
      end;
      Step := Step * FSizes[I];
      if W = 0 then Break;
    end;
    if W = 0 then Continue;
    for K := 0 to Outputs - 1 do
      Output[K] := Output[K] + W * FSamples[At * Outputs + K];
  end;
end;

const
  opPush = 0;
  opJump = 1;
  opJumpUnless = 2;
  Words: array[3..42] of string = ('abs', 'add', 'atan', 'ceiling', 'cos', 'cvi', 'cvr', 'div',
    'exp', 'floor', 'idiv', 'ln', 'log', 'mod', 'mul', 'neg', 'round', 'sin', 'sqrt', 'sub',
    'truncate', 'and', 'bitshift', 'eq', 'false', 'ge', 'gt', 'le', 'lt', 'ne', 'not', 'or',
    'true', 'xor', 'copy', 'dup', 'exch', 'index', 'pop', 'roll');

procedure TPdfFunction.ReadProgram(const Text: string);
var
  At: Integer;

  function NextWord: string;
  var
    First: Integer;
  begin
    while (At <= Length(Text)) and ((Text[At] <= ' ') or (Text[At] = '%')) do
      if Text[At] = '%' then
        while (At <= Length(Text)) and not (Text[At] in [#10, #13]) do
          Inc(At)
      else
        Inc(At);
    First := At;
    if At <= Length(Text) then
      Inc(At);
    if (First <= Length(Text)) and not (Text[First] in ['{', '}']) then
      while (At <= Length(Text)) and (Text[At] > ' ') and not (Text[At] in ['{', '}', '%']) do
        Inc(At);
    Result := Copy(Text, First, At - First);
  end;

  function Emit(Op: Integer; Value: Double): Integer;
  begin
    Result := Length(FCode);
    if Result > 100000 then
      raise Exception.Create('The function is too long.');
    SetLength(FCode, Result + 1);
    FCode[Result].Op := Op;
    FCode[Result].Value := Value;
  end;

  procedure Block(Depth: Integer);
  var
    W: string;
    I, Code, First, Second: Integer;
    V: Double;
  begin
    if Depth > 32 then
      raise Exception.Create('The function is too deep.');
    repeat
      W := NextWord;
      if (W = '}') or (W = '') then Exit;
      if W = '{' then
      begin
        { A block goes with the word behind it. }
        First := Emit(opJumpUnless, 0);
        Block(Depth + 1);
        W := NextWord;
        if W = '{' then
        begin
          Second := Emit(opJump, 0);
          FCode[First].Value := Length(FCode);
          Block(Depth + 1);
          FCode[Second].Value := Length(FCode);
          NextWord;
        end
        else
          FCode[First].Value := Length(FCode);
        Continue;
      end;
      Val(W, V, Code);
      if Code = 0 then
      begin
        Emit(opPush, V);
        Continue;
      end;
      Code := -1;
      for I := Low(Words) to High(Words) do
        if Words[I] = W then
          Code := I;
      if Code < 0 then
        raise Exception.Create('The function has a word that is not known.');
      Emit(Code, 0);
    until False;
  end;

begin
  At := 1;
  if NextWord <> '{' then
    raise Exception.Create('The function has no program.');
  Block(0);
end;

procedure TPdfFunction.RunProgram(const Input: TInks; var Output: TInks);
var
  S: array[0..127] of Double;
  N, P, I, K, Op, Count: Integer;
  A, B: Double;
  Moved: array[0..127] of Double;

  function Whole(V: Double): Int64;
  begin
    if Abs(V) > 1E15 then
      Result := 0
    else
      Result := Trunc(V);
  end;

begin
  N := 0;
  for I := 0 to Inputs - 1 do
  begin
    S[N] := Input[I];
    Inc(N);
  end;
  P := 0;
  while P < Length(FCode) do
  begin
    Op := FCode[P].Op;
    if N > 110 then Break;
    case Op of
      opPush:
        begin
          S[N] := FCode[P].Value;
          Inc(N);
        end;
      opJump:
        begin
          P := Round(FCode[P].Value);
          Continue;
        end;
      opJumpUnless:
        begin
          if N = 0 then Break;
          Dec(N);
          if S[N] = 0 then
          begin
            P := Round(FCode[P].Value);
            Continue;
          end;
        end;
      27, 35:
        begin
          { false and true }
          S[N] := Ord(Op = 35);
          Inc(N);
        end;
      { With one value }
      3, 6, 7, 8, 9, 12, 14, 15, 18, 19, 20, 21, 23, 33:
        begin
          if N < 1 then Break;
          A := S[N - 1];
          case Op of
            3: A := Abs(A);
            6: A := Ceil(A);
            7: A := Cos(DegToRad(A));
            8, 23: A := Whole(A);
            12: A := Floor(A);
            14: if A > 0 then A := Ln(A) else A := 0;
            15: if A > 0 then A := Log10(A) else A := 0;
            18: A := -A;
            19: A := Floor(A + 0.5);
            20: A := Sin(DegToRad(A));
            21: A := Sqrt(Max(A, 0));
            33:
              if (A = 0) or (A = 1) then
                A := 1 - A
              else
                A := not Whole(A);
          end;
          S[N - 1] := A;
        end;
      37:
        begin
          { copy }
          if N < 1 then Break;
          Dec(N);
          Count := Whole(S[N]);
          if (Count < 0) or (Count > N) or (N + Count > 110) then Break;
          for I := 0 to Count - 1 do
            S[N + I] := S[N - Count + I];
          Inc(N, Count);
        end;
      38:
        begin
          if N < 1 then Break;
          S[N] := S[N - 1];
          Inc(N);
        end;
      40:
        begin
          { index }
          if N < 1 then Break;
          Count := Whole(S[N - 1]);
          if (Count < 0) or (Count > N - 2) then Break;
          S[N - 1] := S[N - 2 - Count];
        end;
      41:
        begin
          if N < 1 then Break;
          Dec(N);
        end;
      42:
        begin
          { roll }
          if N < 2 then Break;
          Dec(N, 2);
          Count := Whole(S[N]);
          K := Whole(S[N + 1]);
          if (Count < 0) or (Count > N) then Break;
          if Count = 0 then
          begin
            Inc(P);
            Continue;
          end;
          K := ((K mod Count) + Count) mod Count;
          for I := 0 to Count - 1 do
            Moved[(I + K) mod Count] := S[N - Count + I];
          for I := 0 to Count - 1 do
            S[N - Count + I] := Moved[I];
        end;
      39:
        begin
          if N < 2 then Break;
          A := S[N - 1];
          S[N - 1] := S[N - 2];
          S[N - 2] := A;
        end;
    else
      { With two values }
      if N < 2 then Break;
      Dec(N);
      A := S[N - 1];
      B := S[N];
      case Op of
        4: A := A + B;
        5:
          begin
            A := RadToDeg(ArcTan2(A, B));
            if A < 0 then
              A := A + 360;
          end;
        10: if B <> 0 then A := A / B else A := 0;
        11:
          if (A > 0) or (A = 0) and (B > 0) then
            A := Power(A, B)
          else if (A < 0) and (Frac(B) = 0) then
            A := IntPower(A, Trunc(B))
          else
            A := 0;
        13: if Whole(B) <> 0 then A := Whole(A) div Whole(B) else A := 0;
        16: if Whole(B) <> 0 then A := Whole(A) mod Whole(B) else A := 0;
        17: A := A * B;
        22: A := A - B;
        24: A := Whole(A) and Whole(B);
        25:
          if B >= 0 then
            A := Whole(A) shl Min(Whole(B), 31)
          else
            A := Whole(A) shr Min(-Whole(B), 31);
        26: A := Ord(A = B);
        28: A := Ord(A >= B);
        29: A := Ord(A > B);
        30: A := Ord(A <= B);
        31: A := Ord(A < B);
        32: A := Ord(A <> B);
        34: A := Whole(A) or Whole(B);
        36: A := Whole(A) xor Whole(B);
      end;
      S[N - 1] := A;
    end;
    Inc(P);
  end;
  for I := 0 to Outputs - 1 do
    if N - Outputs + I >= 0 then
      Output[I] := S[N - Outputs + I]
    else
      Output[I] := 0;
end;

procedure TPdfFunction.Run(const Input: TInks; out Output: TInks);
var
  I: Integer;
  X, Low, High_, T: Double;
  V, One: TInks;
begin
  FillChar(Output, SizeOf(Output), 0);
  if FKind = -1 then
  begin
    for I := 0 to High(FParts) do
    begin
      FParts[I].Run(Input, One);
      Output[I] := One[0];
    end;
    Exit;
  end;
  V := Input;
  for I := 0 to Inputs - 1 do
    V[I] := EnsureRange(V[I], FDomain[2 * I], Max(FDomain[2 * I + 1], FDomain[2 * I]));
  case FKind of
    0: RunSamples(V, Output);
    2:
      begin
        X := V[0];
        if FPower = 1 then
          T := X
        else if X > 0 then
          T := Power(X, FPower)
        else if FPower = 0 then
          T := 1
        else
          T := 0;
        for I := 0 to Outputs - 1 do
          Output[I] := FC0[I] + T * (FC1[I] - FC0[I]);
      end;
    3:
      begin
        X := V[0];
        I := 0;
        while (I < High(FParts)) and (X >= FBounds[I]) do
          Inc(I);
        if I = 0 then
          Low := FDomain[0]
        else
          Low := FBounds[I - 1];
        if I = High(FParts) then
          High_ := FDomain[1]
        else
          High_ := FBounds[I];
        if High_ > Low then
          V[0] := FEncode[2 * I] + (X - Low) * (FEncode[2 * I + 1] - FEncode[2 * I]) /
            (High_ - Low)
        else
          V[0] := FEncode[2 * I];
        FParts[I].Run(V, Output);
      end;
    4: RunProgram(V, Output);
  end;
  for I := 0 to Min(Length(FRange) div 2, Outputs) - 1 do
    Output[I] := EnsureRange(Output[I], FRange[2 * I], Max(FRange[2 * I + 1], FRange[2 * I]));
end;

{ Inks for printing. Five steps for each of the four, as PDFium shows them, and straight lines
  between. }
const
  InkTable: array[0..27] of string = (
    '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');

var
  InkBytes: array[0..1874] of Byte;
  HasInks: Boolean;

procedure ReadInks;
var
  I, K, V, Bits, Count, N: Integer;
begin
  Bits := 0;
  Count := 0;
  N := 0;
  for I := 0 to High(InkTable) do
    for K := 1 to Length(InkTable[I]) do
    begin
      case InkTable[I][K] of
        'A'..'Z': V := Ord(InkTable[I][K]) - 65;
        'a'..'z': V := Ord(InkTable[I][K]) - 71;
        '0'..'9': V := Ord(InkTable[I][K]) + 4;
        '+': V := 62;
      else
        V := 63;
      end;
      Bits := (Bits shl 6 or V) and $FFFFFF;
      Inc(Count, 6);
      if Count >= 8 then
      begin
        Dec(Count, 8);
        if N < Length(InkBytes) then
          InkBytes[N] := Byte(Bits shr Count);
        Inc(N);
      end;
    end;
  HasInks := True;
end;

function CmykColor(C, M, Y, K: Double): TRgba;
const
  Steps: array[0..3] of Integer = (375, 75, 15, 3);
var
  V: array[0..3] of Double;
  Low, Corner, I, At: Integer;
  Part, Sum: array[0..3] of Double;
  W: Double;
  Base: Integer;
begin
  if not HasInks then
    ReadInks;
  V[0] := C;
  V[1] := M;
  V[2] := Y;
  V[3] := K;
  Base := 0;
  for I := 0 to 3 do
  begin
    V[I] := EnsureRange(V[I], 0, 1) * 4;
    Low := Min(Trunc(V[I]), 3);
    Part[I] := V[I] - Low;
    Base := Base + Low * Steps[I];
    Sum[I] := 0;
  end;
  for Corner := 0 to 15 do
  begin
    W := 1;
    At := Base;
    for I := 0 to 3 do
      if (Corner shr I) and 1 <> 0 then
      begin
        W := W * Part[I];
        At := At + Steps[I];
      end
      else
        W := W * (1 - Part[I]);
    if W = 0 then Continue;
    for I := 0 to 2 do
      Sum[I] := Sum[I] + W * InkBytes[At + I];
  end;
  Result := RgbaBytes(Round(Sum[0]), Round(Sum[1]), Round(Sum[2]), 255);
end;

{ TPdfProfile }

class function TPdfProfile.OfBytes(const Data: TBytes): TPdfProfile;
const
  { From the white of paper to the lights of screens }
  Screen: array[0..2, 0..2] of Double = ((3.1338561, -1.6168667, -0.4906146),
    (-0.9787684, 1.9161415, 0.0334540), (0.0719453, -0.2289914, 1.4052427));
  Colorants: array[0..2] of LongWord = ($7258595A, $6758595A, $6258595A);
  Tones: array[0..2] of LongWord = ($72545243, $67545243, $62545243);
var
  I, K, J, At, Count: Integer;
  Lights: array[0..2, 0..2] of Double;
  Inks: TInks;
  C: TRgba;
  Differs: Boolean;

  function U32(P: Integer): LongWord;
  begin
    Result := 0;
    if (P >= 0) and (P + 3 < Length(Data)) then
      Result := LongWord(Data[P]) shl 24 or LongWord(Data[P + 1]) shl 16 or
        LongWord(Data[P + 2]) shl 8 or Data[P + 3];
  end;

  function U16(P: Integer): Integer;
  begin
    Result := 0;
    if (P >= 0) and (P + 1 < Length(Data)) then
      Result := Data[P] shl 8 or Data[P + 1];
  end;

  function Fixed(P: Integer): Double;
  begin
    Result := LongInt(U32(P)) / 65536;
  end;

  function TagAt(Tag: LongWord): Integer;
  var
    N: Integer;
  begin
    for N := 0 to Min(U32(128), 100) - 1 do
      if U32(132 + 12 * N) = Tag then Exit(U32(136 + 12 * N));
    Result := 0;
  end;

  function Tone(X: Double): Double;
  var
    P: array[0..6] of Double;
    N, Kind: Integer;
    V: Double;
  begin
    Result := X;
    if U32(At) = $63757276 then
    begin
      { A table, or one power }
      Count := U32(At + 8);
      if Count = 0 then Exit;
      if Count = 1 then Exit(Power(X, U16(At + 12) / 256));
      V := X * (Count - 1);
      N := Min(Trunc(V), Count - 2);
      Exit((U16(At + 12 + 2 * N) + (V - N) * (U16(At + 14 + 2 * N) - U16(At + 12 + 2 * N))) /
        65535);
    end;
    if U32(At) <> $70617261 then Exit;
    Kind := U16(At + 8);
    FillChar(P, SizeOf(P), 0);
    for N := 0 to 6 do
      P[N] := Fixed(At + 12 + 4 * N);
    case Kind of
      0: Result := Power(X, P[0]);
      1: if X >= -P[2] / P[1] then Result := Power(P[1] * X + P[2], P[0]) else Result := 0;
      2:
        if X >= -P[2] / P[1] then
          Result := Power(P[1] * X + P[2], P[0]) + P[3]
        else
          Result := P[3];
      3: if X >= P[4] then Result := Power(P[1] * X + P[2], P[0]) else Result := P[3] * X;
      4:
        if X >= P[4] then
          Result := Power(P[1] * X + P[2], P[0]) + P[5]
        else
          Result := P[3] * X + P[6];
    end;
  end;

begin
  Result := nil;
  { Three colors of light that lead to places in XYZ }
  if (Length(Data) < 132) or (U32(16) <> $52474220) or (U32(20) <> $58595A20) then Exit;
  for I := 0 to 2 do
  begin
    At := TagAt(Colorants[I]);
    if At = 0 then Exit;
    for K := 0 to 2 do
      Lights[K, I] := Fixed(At + 8 + 4 * K);
    if TagAt(Tones[I]) = 0 then Exit;
  end;
  Result := TPdfProfile.Create;
  try
    for I := 0 to 2 do
    begin
      At := TagAt(Tones[I]);
      for K := 0 to 255 do
        Result.FCurves[I, K] := Tone(K / 255);
      for K := 0 to 2 do
      begin
        Result.FToScreen[I, K] := 0;
        for J := 0 to 2 do
          Result.FToScreen[I, K] := Result.FToScreen[I, K] + Screen[I, J] * Lights[J, K];
      end;
    end;
    { Most profiles are the one of screens. }
    Differs := False;
    FillChar(Inks, SizeOf(Inks), 0);
    for I := 0 to 26 do
    begin
      Inks[0] := I mod 3 / 2;
      Inks[1] := I div 3 mod 3 / 2;
      Inks[2] := I div 9 / 2;
      C := Result.Color(Inks);
      for K := 0 to 2 do
        if Abs(Integer(C shr (8 * K) and $FF) - Inks[K] * 255) > 4 then
          Differs := True;
    end;
    if not Differs then
      FreeAndNil(Result);
  except
    on E: Exception do
      FreeAndNil(Result);
  end;
end;

function TPdfProfile.Color(const Inks: TInks): TRgba;
var
  I, K, N: Integer;
  V: Double;
  Light, Sum: array[0..2] of Double;
begin
  for I := 0 to 2 do
  begin
    V := EnsureRange(Inks[I], 0, 1) * 255;
    N := Min(Trunc(V), 254);
    Light[I] := FCurves[I, N] + (V - N) * (FCurves[I, N + 1] - FCurves[I, N]);
  end;
  for I := 0 to 2 do
  begin
    V := 0;
    for K := 0 to 2 do
      V := V + FToScreen[I, K] * Light[K];
    if V <= 0.0031308 then
      Sum[I] := 12.92 * Max(V, 0)
    else
      Sum[I] := 1.055 * Power(V, 1 / 2.4) - 0.055;
  end;
  Result := Rgba(Sum[0], Sum[1], Sum[2]);
end;

{ TPdfColorSpace }

destructor TPdfColorSpace.Destroy;
begin
  FBase.Free;
  FTint.Free;
  FProfile.Free;
  inherited;
end;

procedure TPdfColorSpace.Start(out Inks: TInks);
var
  I: Integer;
begin
  FillChar(Inks, SizeOf(Inks), 0);
  case Kind of
    skCmyk: Inks[3] := 1;
    skTint:
      for I := 0 to MaxInks - 1 do
        Inks[I] := 1;
  end;
end;

procedure TPdfColorSpace.Span(Index, Bits: Integer; out Low, High_: Double);
begin
  Low := 0;
  High_ := 1;
  case Kind of
    skIndexed: High_ := 1 shl Bits - 1;
    skLab:
      if Index = 0 then
        High_ := 100
      else
      begin
        Low := FRange[2 * Index - 2];
        High_ := FRange[2 * Index - 1];
      end;
  end;
end;

function TPdfColorSpace.Color(const Inks: TInks): TRgba;
var
  I: Integer;
  IsSame: Boolean;
begin
  if FHasLast then
  begin
    IsSame := True;
    for I := 0 to Count - 1 do
      if Inks[I] <> FLast[I] then
      begin
        IsSame := False;
        Break;
      end;
    if IsSame then Exit(FLastColor);
  end;
  Result := Make(Inks);
  FLast := Inks;
  FLastColor := Result;
  FHasLast := True;
end;

function FromXyz(X, Y, Z: Double): TRgba;

  function Curve(V: Double): Double;
  begin
    if V <= 0.0031308 then
      Result := 12.92 * Max(V, 0)
    else
      Result := 1.055 * Power(V, 1 / 2.4) - 0.055;
  end;

begin
  { From the white of paper to the one of screens }
  Result := Rgba(Curve(3.1338561 * X - 1.6168667 * Y - 0.4906146 * Z),
    Curve(-0.9787684 * X + 1.9161415 * Y + 0.0334540 * Z),
    Curve(0.0719453 * X - 0.2289914 * Y + 1.4052427 * Z));
end;

function TPdfColorSpace.Make(const Inks: TInks): TRgba;
var
  I, N: Integer;
  V, W: TInks;
  L, M, K: Double;

  function Back(T: Double): Double;
  begin
    if T >= 6 / 29 then
      Result := T * T * T
    else
      Result := 108 / 841 * (T - 4 / 29);
  end;

begin
  case Kind of
    skGray: Result := Rgba(Inks[0], Inks[0], Inks[0]);
    skCalRgb: Result := FProfile.Color(Inks);
    skRgb: Result := Rgba(Inks[0], Inks[1], Inks[2]);
    skCmyk: Result := CmykColor(Inks[0], Inks[1], Inks[2], Inks[3]);
    skLab:
      begin
        M := (EnsureRange(Inks[0], 0, 100) + 16) / 116;
        L := M + EnsureRange(Inks[1], FRange[0], FRange[1]) / 500;
        K := M - EnsureRange(Inks[2], FRange[2], FRange[3]) / 200;
        { All whites are shown as the one of paper. }
        Result := FromXyz(0.9642 * Back(L), Back(M), 0.8249 * Back(K));
      end;
    skIndexed:
      begin
        N := EnsureRange(Round(Inks[0]), 0, FHigh);
        FillChar(V, SizeOf(V), 0);
        for I := 0 to FBase.Count - 1 do
          if N * FBase.Count + I < Length(FTable) then
          begin
            FBase.Span(I, 8, L, M);
            V[I] := L + FTable[N * FBase.Count + I] * (M - L) / 255;
          end;
        Result := FBase.Color(V);
      end;
    skTint:
      begin
        if FIsNone then Exit(0);
        V := Inks;
        if FTint <> nil then
          FTint.Run(V, W)
        else
        begin
          FillChar(W, SizeOf(W), 0);
          for I := 0 to FBase.Count - 1 do
            W[I] := 1 - Inks[0];
          if FBase.Kind = skCmyk then
          begin
            FillChar(W, SizeOf(W), 0);
            W[3] := Inks[0];
          end;
        end;
        Result := FBase.Color(W);
      end;
  else
    if FBase <> nil then
      Result := FBase.Color(Inks)
    else
      Result := $FF000000;
  end;
end;

function Simple(Kind: TSpaceKind; Count: Integer): TPdfColorSpace;
begin
  Result := TPdfColorSpace.Create;
  Result.Kind := Kind;
  Result.Count := Count;
end;

function LoadColorSpace(Obj, Resources: TPdfObj; Depth: Integer): TPdfColorSpace;
var
  Name: string;
  Info, Named: TPdfObj;
  N, I: Integer;
  S: string;
begin
  Result := nil;
  if Depth > 8 then Exit(Simple(skGray, 1));
  Name := '';
  if Obj.Kind = pkName then
  begin
    Name := Obj.Str;
    if (Name = 'DeviceGray') or (Name = 'G') or (Name = 'CalGray') then Exit(Simple(skGray, 1));
    if (Name = 'DeviceRGB') or (Name = 'RGB') or (Name = 'CalRGB') then Exit(Simple(skRgb, 3));
    if (Name = 'DeviceCMYK') or (Name = 'CMYK') or (Name = 'CalCMYK') then
      Exit(Simple(skCmyk, 4));
    if Name = 'Pattern' then Exit(Simple(skPattern, 0));
    if Resources <> nil then
    begin
      Named := Resources.Get('ColorSpace').Get(Name);
      if not Named.IsNull then Exit(LoadColorSpace(Named, Resources, Depth + 1));
    end;
    Exit(Simple(skGray, 1));
  end;
  if (Obj.Kind <> pkArray) or (Obj.Count = 0) then Exit(Simple(skGray, 1));
  Name := Obj[0].Str;
  Info := Obj.At(1);
  if (Name = 'ICCBased') then
  begin
    N := Info.Get('N').AsInt;
    if (N <> 3) and not Info.Get('Alternate').IsNull then
    begin
      Result := LoadColorSpace(Info.Get('Alternate'), Resources, Depth + 1);
      if (Result.Count = N) and (Result.Kind in [skGray, skRgb, skCmyk, skLab]) then Exit;
      Result.Free;
    end;
    case N of
      3:
        begin
          Result := Simple(skRgb, 3);
          if Info.Kind = pkStream then
            Result.FProfile := TPdfProfile.OfBytes(Info.Owner.Decode(Info));
          if Result.FProfile <> nil then
            Result.Kind := skCalRgb;
        end;
      4: Result := Simple(skCmyk, 4);
    else
      Result := Simple(skGray, 1);
    end;
  end
  else if Name = 'Lab' then
  begin
    Result := Simple(skLab, 3);
    Result.FRange[0] := -100;
    Result.FRange[1] := 100;
    Result.FRange[2] := -100;
    Result.FRange[3] := 100;
    if Info.Get('Range').Count = 4 then
      for I := 0 to 3 do
        Result.FRange[I] := Info.Get('Range')[I].Num;
  end
  else if (Name = 'Indexed') or (Name = 'I') then
  begin
    Result := Simple(skIndexed, 1);
    Result.FBase := LoadColorSpace(Info, Resources, Depth + 1);
    Result.FHigh := EnsureRange(Obj.At(2).AsInt, 0, 255);
    if Obj.At(3).Kind = pkStream then
      Result.FTable := Obj.Owner.Decode(Obj.At(3))
    else
    begin
      S := Obj.At(3).Str;
      SetLength(Result.FTable, Length(S));
      if S <> '' then
        Move(S[1], Result.FTable[0], Length(S));
    end;
  end
  else if (Name = 'Separation') or (Name = 'DeviceN') then
  begin
    Result := Simple(skTint, 1);
    if Name = 'DeviceN' then
      Result.Count := EnsureRange(Info.Count, 1, MaxInks)
    else
      Result.FIsNone := Info.Str = 'None';
    Result.FBase := LoadColorSpace(Obj.At(2), Resources, Depth + 1);
    Result.FTint := TPdfFunction.OfObject(Obj.At(3));
    if (Result.FTint <> nil) and (Result.FTint.Outputs < Result.FBase.Count) then
      FreeAndNil(Result.FTint);
  end
  else if Name = 'Pattern' then
  begin
    Result := Simple(skPattern, 0);
    if Obj.Count > 1 then
    begin
      Result.FBase := LoadColorSpace(Info, Resources, Depth + 1);
      Result.Count := Result.FBase.Count;
    end;
  end
  else
    Result := LoadColorSpace(Obj[0], Resources, Depth + 1);
end;

end.
