{ Pictures in the format JPEG 2000 }
unit Office.Pdf.Jpx;

{$mode delphi}{$H+}

interface

uses
  SysUtils;

type
  TJpxPicture = record
    Width, Height, Components: Integer;
    { Eight bits for each component, point by point }
    Data: TBytes;
    { Of the file: 16 for sRGB, 17 for gray, 18 for YCC, 12 for CMYK, or 0 }
    ColorSpace: Integer;
    { The component that says how opaque the points are, or -1 }
    Alpha: Integer;
  end;

function JpxDecode(const Data: TBytes; out Picture: TJpxPicture): Boolean;

implementation

uses
  Math, Office.Pdf.Jbig;

{$R-}{$Q-}

type
  EJpx = class(Exception);

  TTagNode = record
    Value, Low: Integer;
    Known: Boolean;
  end;

  { Numbers of a grid, where every four share what they have in common }
  TTagTree = class
    Levels: array of record
      W, H, First: Integer;
    end;
    Nodes: array of TTagNode;
    constructor Create(W, H: Integer);
  end;

  TCodeBlock = class
    X0, Y0, X1, Y1: Integer;
    { Where it is in the precinct }
    CX, CY: Integer;
    Included: Boolean;
    ZeroPlanes, LBlock, Passes: Integer;
    Data: TBytes;
    Size: Integer;
    { The lengths and the passes of parts that were coded for themselves }
    Parts: array of record
      Size, Passes: Integer;
    end;
  end;

  TPrecinct = class
    Blocks: array of TCodeBlock;
    W, H: Integer;
    Inclusion, Zero: TTagTree;
    destructor Destroy; override;
  end;

  TBand = class
    { 0 is LL, 1 HL, 2 LH and 3 HH. }
    Kind: Integer;
    X0, Y0, X1, Y1: Integer;
    Precincts: array of TPrecinct;
    Exponent, Mantissa: Integer;
    Values: array of Single;
    destructor Destroy; override;
  end;

  TResolution = class
    X0, Y0, X1, Y1: Integer;
    { The size of a precinct as a power of two }
    PX, PY: Integer;
    Wide, High_: Integer;
    Bands: array of TBand;
    destructor Destroy; override;
  end;

  TCoding = record
    Levels, BlockW, BlockH, Style, Transform: Integer;
    HasPrecincts: Boolean;
    Precincts: array[0..32] of Byte;
  end;

  TQuantum = record
    Style, Guard: Integer;
    Steps: array[0..96] of record
      Exponent, Mantissa: Integer;
    end;
  end;

  TComponent_ = record
    Bits, DX, DY: Integer;
    Signed: Boolean;
    Coding: TCoding;
    Quantum: TQuantum;
  end;

  TTileComponent = class
    X0, Y0, X1, Y1: Integer;
    Resolutions: array of TResolution;
    Values: array of Single;
    destructor Destroy; override;
  end;

  TTile = class
    X0, Y0, X1, Y1: Integer;
    Data: TBytes;
    Size: Integer;
    HasSetup: Boolean;
    Order, Layers, Mix: Integer;
    Sop, Eph: Boolean;
    Components: array of TComponent_;
    Parts: array of TTileComponent;
    destructor Destroy; override;
  end;

  TDecoder = class
  private
    FData: TBytes;
    FPos, FLast: Integer;
    { Of the whole picture }
    X1, Y1, X0, Y0, TW, TH, TX0, TY0: Integer;
    Components: array of TComponent_;
    Order, Layers, Mix: Integer;
    Sop, Eph: Boolean;
    Tiles: array of TTile;
    TilesWide, TilesHigh: Integer;
    Planes: array of array of Integer;
    function U8: Integer;
    function U16: Integer;
    function U32: Integer;
    procedure ReadCoding(var Coding: TCoding; HasPrecincts: Boolean);
    procedure ReadQuantum(var Quantum: TQuantum; Till: Integer);
    procedure ReadHeader;
    procedure Build(Tile: TTile);
    procedure ReadPackets(Tile: TTile);
    procedure DecodeBlock(Band: TBand; Block: TCodeBlock; const C: TComponent_);
    procedure Wavelet(Part: TTileComponent; const C: TComponent_);
    procedure Finish(Tile: TTile);
  public
    destructor Destroy; override;
    procedure Run(const AData: TBytes; From, Till: Integer);
  end;

function CeilDiv(A, B: Integer): Integer; inline;
begin
  Result := (Int64(A) + B - 1) div B;
end;

function CeilShift(A, Bits: Integer): Integer; inline;
begin
  Result := (Int64(A) + (Int64(1) shl Bits) - 1) shr Bits;
end;

constructor TTagTree.Create(W, H: Integer);
var
  N, I: Integer;
begin
  inherited Create;
  N := 0;
  repeat
    SetLength(Levels, Length(Levels) + 1);
    Levels[High(Levels)].W := W;
    Levels[High(Levels)].H := H;
    Levels[High(Levels)].First := N;
    Inc(N, W * H);
    if W * H <= 1 then Break;
    W := (W + 1) div 2;
    H := (H + 1) div 2;
  until False;
  SetLength(Nodes, N);
  for I := 0 to N - 1 do
    Nodes[I] := Default(TTagNode);
end;

destructor TPrecinct.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(Blocks) do
    Blocks[I].Free;
  Inclusion.Free;
  Zero.Free;
  inherited Destroy;
end;

destructor TBand.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(Precincts) do
    Precincts[I].Free;
  inherited Destroy;
end;

destructor TResolution.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(Bands) do
    Bands[I].Free;
  inherited Destroy;
end;

destructor TTileComponent.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(Resolutions) do
    Resolutions[I].Free;
  inherited Destroy;
end;

destructor TTile.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(Parts) do
    Parts[I].Free;
  inherited Destroy;
end;

destructor TDecoder.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(Tiles) do
    Tiles[I].Free;
  inherited Destroy;
end;

function TDecoder.U8: Integer;
begin
  if FPos >= FLast then
    raise EJpx.Create('end');
  Result := FData[FPos];
  Inc(FPos);
end;

function TDecoder.U16: Integer;
begin
  Result := U8 shl 8;
  Result := Result or U8;
end;

function TDecoder.U32: Integer;
begin
  Result := U16 shl 16;
  Result := Result or U16;
end;

procedure TDecoder.ReadCoding(var Coding: TCoding; HasPrecincts: Boolean);
var
  I: Integer;
begin
  Coding.Levels := U8;
  Coding.BlockW := U8 and 15 + 2;
  Coding.BlockH := U8 and 15 + 2;
  Coding.Style := U8;
  Coding.Transform := U8;
  if Coding.Levels > 32 then
    raise EJpx.Create('levels');
  Coding.HasPrecincts := HasPrecincts;
  for I := 0 to 32 do
    Coding.Precincts[I] := $FF;
  if HasPrecincts then
    for I := 0 to Coding.Levels do
      Coding.Precincts[I] := U8;
end;

procedure TDecoder.ReadQuantum(var Quantum: TQuantum; Till: Integer);
var
  I, V: Integer;
begin
  V := U8;
  Quantum.Style := V and 31;
  Quantum.Guard := V shr 5;
  I := 0;
  while (FPos < Till) and (I <= 96) do
  begin
    if Quantum.Style = 0 then
    begin
      Quantum.Steps[I].Exponent := U8 shr 3;
      Quantum.Steps[I].Mantissa := 0;
    end
    else
    begin
      V := U16;
      Quantum.Steps[I].Exponent := V shr 11;
      Quantum.Steps[I].Mantissa := V and 2047;
    end;
    Inc(I);
  end;
  if Quantum.Style = 1 then
    { The others follow from the first one. }
    for I := 1 to 96 do
    begin
      Quantum.Steps[I].Exponent := Max(0, Quantum.Steps[0].Exponent - (I - 1) div 3);
      Quantum.Steps[I].Mantissa := Quantum.Steps[0].Mantissa;
    end;
end;

procedure TDecoder.ReadHeader;
var
  Marker, Size, Till, I, N, Index, V, PartEnd, PartStart: Integer;
  Tile: TTile;

  procedure Coding(ATile: TTile);
  var
    K: Integer;
    Style: Integer;
    One: TCoding;
  begin
    Style := U8;
    if ATile = nil then
    begin
      Order := U8;
      Layers := U16;
      Mix := U8;
      Sop := Style and 2 <> 0;
      Eph := Style and 4 <> 0;
    end
    else
    begin
      ATile.Order := U8;
      ATile.Layers := U16;
      ATile.Mix := U8;
      ATile.Sop := Style and 2 <> 0;
      ATile.Eph := Style and 4 <> 0;
    end;
    ReadCoding(One, Style and 1 <> 0);
    if ATile = nil then
      for K := 0 to High(Components) do
        Components[K].Coding := One
    else
      for K := 0 to High(ATile.Components) do
        ATile.Components[K].Coding := One;
  end;

  function WhichComponent: Integer;
  begin
    if Length(Components) < 257 then
      Result := U8
    else
      Result := U16;
    if Result > High(Components) then
      raise EJpx.Create('component');
  end;

  procedure Read(ATile: TTile);
  var
    K, Which: Integer;
    One: TQuantum;
  begin
    case Marker of
      $FF52: Coding(ATile);
      $FF53:
        begin
          Which := WhichComponent;
          K := U8;
          if ATile = nil then
            ReadCoding(Components[Which].Coding, K and 1 <> 0)
          else
            ReadCoding(ATile.Components[Which].Coding, K and 1 <> 0);
        end;
      $FF5C:
        begin
          One := Default(TQuantum);
          ReadQuantum(One, Till);
          if ATile = nil then
            for K := 0 to High(Components) do
              Components[K].Quantum := One
          else
            for K := 0 to High(ATile.Components) do
              ATile.Components[K].Quantum := One;
        end;
      $FF5D:
        begin
          Which := WhichComponent;
          One := Default(TQuantum);
          ReadQuantum(One, Till);
          if ATile = nil then
            Components[Which].Quantum := One
          else
            ATile.Components[Which].Quantum := One;
        end;
    end;
  end;

begin
  Tile := nil;
  PartEnd := 0;
  if U16 <> $FF4F then
    raise EJpx.Create('start');
  while FPos + 2 <= FLast do
  begin
    PartStart := FPos;
    Marker := U16;
    if Marker = $FFD9 then Break;
    if Marker = $FF93 then
    begin
      { The packets of a part of a tile }
      if Tile = nil then
        raise EJpx.Create('tile');
      if (PartEnd <= FPos) or (PartEnd > FLast) then
        PartEnd := FLast;
      N := PartEnd - FPos;
      if Tile.Size + N > Length(Tile.Data) then
        SetLength(Tile.Data, (Tile.Size + N) * 2);
      if N > 0 then
        Move(FData[FPos], Tile.Data[Tile.Size], N);
      Inc(Tile.Size, N);
      FPos := PartEnd;
      Tile := nil;
      Continue;
    end;
    Size := U16;
    Till := FPos + Size - 2;
    if Till > FLast then Break;
    case Marker of
      $FF51:
        begin
          U16;
          X1 := U32;
          Y1 := U32;
          X0 := U32;
          Y0 := U32;
          TW := U32;
          TH := U32;
          TX0 := U32;
          TY0 := U32;
          N := U16;
          if (N < 1) or (N > 64) or (TW <= 0) or (TH <= 0) or (X1 <= X0) or (Y1 <= Y0) or
            (Int64(X1 - X0) * (Y1 - Y0) > 200000000) then
            raise EJpx.Create('size');
          SetLength(Components, N);
          for I := 0 to N - 1 do
          begin
            V := U8;
            Components[I].Signed := V and 128 <> 0;
            Components[I].Bits := V and 127 + 1;
            Components[I].DX := Max(U8, 1);
            Components[I].DY := Max(U8, 1);
          end;
          TilesWide := CeilDiv(X1 - TX0, TW);
          TilesHigh := CeilDiv(Y1 - TY0, TH);
          if Int64(TilesWide) * TilesHigh > 65535 then
            raise EJpx.Create('tiles');
          SetLength(Tiles, TilesWide * TilesHigh);
        end;
      $FF90:
        begin
          Index := U16;
          V := U32;
          U8;
          U8;
          if Index > High(Tiles) then
            raise EJpx.Create('tile');
          PartEnd := 0;
          if V > 0 then
            PartEnd := PartStart + V;
          Tile := Tiles[Index];
          if Tile = nil then
          begin
            Tile := TTile.Create;
            Tiles[Index] := Tile;
            Tile.X0 := Max(TX0 + (Index mod TilesWide) * TW, X0);
            Tile.Y0 := Max(TY0 + (Index div TilesWide) * TH, Y0);
            Tile.X1 := Min(TX0 + (Index mod TilesWide + 1) * TW, X1);
            Tile.Y1 := Min(TY0 + (Index div TilesWide + 1) * TH, Y1);
            Tile.Components := Copy(Components, 0, Length(Components));
            Tile.Order := Order;
            Tile.Layers := Layers;
            Tile.Mix := Mix;
            Tile.Sop := Sop;
            Tile.Eph := Eph;
          end;
        end;
    else
      Read(Tile);
    end;
    FPos := Till;
  end;
end;

procedure TDecoder.Build(Tile: TTile);
var
  I, R, B, N, P, Levels, PX, PY, BX, BY, PCol, PRow, X, Y, Bands: Integer;
  Part: TTileComponent;
  Res: TResolution;
  Band: TBand;
  Precinct: TPrecinct;
  Block: TCodeBlock;
  PX0, PY0, PX1, PY1, CX0, CY0, CX1, CY1, Index, XB, YB: Integer;
begin
  SetLength(Tile.Parts, Length(Tile.Components));
  for I := 0 to High(Tile.Components) do
    with Tile.Components[I] do
    begin
      Part := TTileComponent.Create;
      Tile.Parts[I] := Part;
      Part.X0 := CeilDiv(Tile.X0, DX);
      Part.Y0 := CeilDiv(Tile.Y0, DY);
      Part.X1 := CeilDiv(Tile.X1, DX);
      Part.Y1 := CeilDiv(Tile.Y1, DY);
      Levels := Coding.Levels;
      SetLength(Part.Resolutions, Levels + 1);
      for R := 0 to Levels do
      begin
        Res := TResolution.Create;
        Part.Resolutions[R] := Res;
        N := Levels - R;
        Res.X0 := CeilShift(Part.X0, N);
        Res.Y0 := CeilShift(Part.Y0, N);
        Res.X1 := CeilShift(Part.X1, N);
        Res.Y1 := CeilShift(Part.Y1, N);
        PX := Coding.Precincts[R] and 15;
        PY := Coding.Precincts[R] shr 4;
        Res.PX := PX;
        Res.PY := PY;
        if Res.X1 > Res.X0 then
          Res.Wide := CeilShift(Res.X1, PX) - Res.X0 shr PX;
        if Res.Y1 > Res.Y0 then
          Res.High_ := CeilShift(Res.Y1, PY) - Res.Y0 shr PY;
        Bands := 1;
        if R > 0 then
          Bands := 3;
        SetLength(Res.Bands, Bands);
        for B := 0 to Bands - 1 do
        begin
          Band := TBand.Create;
          Res.Bands[B] := Band;
          BX := PX;
          BY := PY;
          if R = 0 then
          begin
            Band.Kind := 0;
            Band.X0 := Res.X0;
            Band.Y0 := Res.Y0;
            Band.X1 := Res.X1;
            Band.Y1 := Res.Y1;
            Index := 0;
          end
          else
          begin
            Band.Kind := B + 1;
            XB := Band.Kind and 1;
            YB := Band.Kind shr 1;
            N := Levels - R + 1;
            Band.X0 := CeilShift(Part.X0 - XB shl (N - 1), N);
            Band.Y0 := CeilShift(Part.Y0 - YB shl (N - 1), N);
            Band.X1 := CeilShift(Part.X1 - XB shl (N - 1), N);
            Band.Y1 := CeilShift(Part.Y1 - YB shl (N - 1), N);
            Index := 3 * (R - 1) + B + 1;
            Dec(BX);
            Dec(BY);
          end;
          Band.Exponent := Quantum.Steps[Index].Exponent;
          Band.Mantissa := Quantum.Steps[Index].Mantissa;
          if (Band.X1 > Band.X0) and (Band.Y1 > Band.Y0) then
            SetLength(Band.Values, (Band.X1 - Band.X0) * (Band.Y1 - Band.Y0));
          SetLength(Band.Precincts, Res.Wide * Res.High_);
          for P := 0 to High(Band.Precincts) do
          begin
            Precinct := TPrecinct.Create;
            Band.Precincts[P] := Precinct;
            PCol := P mod Res.Wide;
            PRow := P div Res.Wide;
            if (BX < 0) or (BY < 0) then
              raise EJpx.Create('precinct');
            PX0 := (Res.X0 shr PX + PCol) shl BX;
            PY0 := (Res.Y0 shr PY + PRow) shl BY;
            PX1 := Min(PX0 + 1 shl BX, Band.X1);
            PY1 := Min(PY0 + 1 shl BY, Band.Y1);
            PX0 := Max(PX0, Band.X0);
            PY0 := Max(PY0, Band.Y0);
            if (PX1 <= PX0) or (PY1 <= PY0) then Continue;
            XB := Min(Coding.BlockW, BX);
            YB := Min(Coding.BlockH, BY);
            CX0 := PX0 shr XB;
            CY0 := PY0 shr YB;
            CX1 := CeilShift(PX1, XB);
            CY1 := CeilShift(PY1, YB);
            Precinct.W := CX1 - CX0;
            Precinct.H := CY1 - CY0;
            SetLength(Precinct.Blocks, Precinct.W * Precinct.H);
            for Y := CY0 to CY1 - 1 do
              for X := CX0 to CX1 - 1 do
              begin
                Block := TCodeBlock.Create;
                Precinct.Blocks[(Y - CY0) * Precinct.W + X - CX0] := Block;
                Block.X0 := Max(X shl XB, PX0);
                Block.Y0 := Max(Y shl YB, PY0);
                Block.X1 := Min((X + 1) shl XB, PX1);
                Block.Y1 := Min((Y + 1) shl YB, PY1);
                Block.CX := X - CX0;
                Block.CY := Y - CY0;
                Block.LBlock := 3;
              end;
            Precinct.Inclusion := TTagTree.Create(Precinct.W, Precinct.H);
            Precinct.Zero := TTagTree.Create(Precinct.W, Precinct.H);
          end;
        end;
      end;
    end;
end;

procedure TDecoder.ReadPackets(Tile: TTile);
var
  Pos, Held, Bits: Integer;

  function Bit: Integer;
  var
    Last: Integer;
  begin
    if Bits = 0 then
    begin
      if Pos >= Tile.Size then
        raise EJpx.Create('end');
      Last := Held;
      Held := Tile.Data[Pos];
      Inc(Pos);
      Bits := 8;
      { A byte after one of all ones has a bit that says nothing. }
      if Last = $FF then
        Bits := 7;
    end;
    Dec(Bits);
    Result := (Held shr Bits) and 1;
  end;

  function Number(Count: Integer): Integer;
  begin
    Result := 0;
    while Count > 0 do
    begin
      Result := Result shl 1 or Bit;
      Dec(Count);
    end;
  end;

  { Whether the number at a place is below the limit }
  function Below(Tree: TTagTree; X, Y, Limit: Integer): Boolean;
  var
    L, Low, N: Integer;
  begin
    Low := 0;
    Result := False;
    for L := High(Tree.Levels) downto 0 do
    begin
      N := Tree.Levels[L].First + (Y shr L) * Tree.Levels[L].W + X shr L;
      if Tree.Nodes[N].Low < Low then
        Tree.Nodes[N].Low := Low;
      while (Tree.Nodes[N].Low < Limit) and not Tree.Nodes[N].Known do
        if Bit = 1 then
        begin
          Tree.Nodes[N].Known := True;
          Tree.Nodes[N].Value := Tree.Nodes[N].Low;
        end
        else
          Inc(Tree.Nodes[N].Low);
      Low := Tree.Nodes[N].Low;
      Result := Tree.Nodes[N].Known and (Tree.Nodes[N].Value < Limit);
      if not Result then Exit;
    end;
  end;

  procedure Packet(Layer: Integer; Res: TResolution; Index: Integer; const C: TComponent_);
  type
    TPending = record
      Block: TCodeBlock;
      Size, Passes: Integer;
    end;
  var
    Pending: array of TPending;
    B, K, Passes, Size, Take, Z, Now: Integer;
    Precinct: TPrecinct;
    Block: TCodeBlock;
    Fresh: Boolean;
  begin
    if Pos >= Tile.Size then
      raise EJpx.Create('end');
    if (Pos + 6 <= Tile.Size) and (Tile.Data[Pos] = $FF) and (Tile.Data[Pos + 1] = $91) then
      Inc(Pos, 6);
    Bits := 0;
    Held := 0;
    Pending := nil;
    if Bit = 1 then
      for B := 0 to High(Res.Bands) do
      begin
        Precinct := Res.Bands[B].Precincts[Index];
        for K := 0 to High(Precinct.Blocks) do
        begin
          Block := Precinct.Blocks[K];
          Fresh := not Block.Included;
          if Fresh then
          begin
            if not Below(Precinct.Inclusion, Block.CX, Block.CY, Layer + 1) then Continue;
            Block.Included := True;
            Z := 1;
            while not Below(Precinct.Zero, Block.CX, Block.CY, Z) do
              Inc(Z);
            Block.ZeroPlanes := Z - 1;
          end
          else if Bit = 0 then
            Continue;
          if Bit = 0 then
            Passes := 1
          else if Bit = 0 then
            Passes := 2
          else
          begin
            Passes := Number(2);
            if Passes < 3 then
              Inc(Passes, 3)
            else
            begin
              Passes := Number(5);
              if Passes < 31 then
                Inc(Passes, 6)
              else
                Passes := Number(7) + 37;
            end;
          end;
          while Bit = 1 do
            Inc(Block.LBlock);
          { Some kinds end the data after certain passes. }
          Now := Block.Passes;
          while Passes > 0 do
          begin
            Take := Passes;
            if C.Coding.Style and 4 <> 0 then
              Take := 1
            else if C.Coding.Style and 1 <> 0 then
              if Now < 10 then
                Take := Min(Passes, 10 - Now)
              else if (Now - 10) mod 3 = 0 then
                Take := Min(Passes, 2)
              else if (Now - 10) mod 3 = 1 then
                Take := 1
              else
                Take := 1;
            Size := Number(Block.LBlock + Trunc(Log2(Take) + 1E-9));
            SetLength(Pending, Length(Pending) + 1);
            Pending[High(Pending)].Block := Block;
            Pending[High(Pending)].Size := Size;
            Pending[High(Pending)].Passes := Take;
            Inc(Now, Take);
            Dec(Passes, Take);
          end;
          Block.Passes := Now;
        end;
      end;
    { The header ends with a whole byte. }
    if (Held = $FF) and (Bits = 0) then
      Inc(Pos);
    if (Pos + 2 <= Tile.Size) and (Tile.Data[Pos] = $FF) and (Tile.Data[Pos + 1] = $92) then
      Inc(Pos, 2);
    for K := 0 to High(Pending) do
    begin
      Block := Pending[K].Block;
      Size := Min(Pending[K].Size, Tile.Size - Pos);
      if Size < 0 then Break;
      if Block.Size + Size > Length(Block.Data) then
        SetLength(Block.Data, (Block.Size + Size) * 2);
      if Size > 0 then
        Move(Tile.Data[Pos], Block.Data[Block.Size], Size);
      Inc(Block.Size, Size);
      SetLength(Block.Parts, Length(Block.Parts) + 1);
      Block.Parts[High(Block.Parts)].Size := Size;
      Block.Parts[High(Block.Parts)].Passes := Pending[K].Passes;
      Inc(Pos, Size);
    end;
  end;

  procedure All(Layer, R, I: Integer);
  var
    P: Integer;
  begin
    if R > High(Tile.Parts[I].Resolutions) then Exit;
    for P := 0 to Tile.Parts[I].Resolutions[R].Wide * Tile.Parts[I].Resolutions[R].High_ - 1 do
      Packet(Layer, Tile.Parts[I].Resolutions[R], P, Tile.Components[I]);
  end;

  { The precincts whose corner is at a place of the picture }
  procedure At(X, Y, R, I: Integer);
  var
    Res: TResolution;
    N, L, P: Integer;
    DX, DY: Int64;
  begin
    if R > High(Tile.Parts[I].Resolutions) then Exit;
    Res := Tile.Parts[I].Resolutions[R];
    if Res.Wide * Res.High_ = 0 then Exit;
    N := High(Tile.Parts[I].Resolutions) - R;
    DX := Int64(Tile.Components[I].DX) shl (Res.PX + N);
    DY := Int64(Tile.Components[I].DY) shl (Res.PY + N);
    if not ((Y mod DY = 0) or (Y = Tile.Y0) and ((Int64(Res.Y0) shl N) mod
      (Int64(1) shl (Res.PY + N)) <> 0)) then Exit;
    if not ((X mod DX = 0) or (X = Tile.X0) and ((Int64(Res.X0) shl N) mod
      (Int64(1) shl (Res.PX + N)) <> 0)) then Exit;
    P := CeilShift(CeilDiv(X, Tile.Components[I].DX), N) shr Res.PX - Res.X0 shr Res.PX +
      Res.Wide * (CeilShift(CeilDiv(Y, Tile.Components[I].DY), N) shr Res.PY -
      Res.Y0 shr Res.PY);
    if (P < 0) or (P >= Res.Wide * Res.High_) then Exit;
    for L := 0 to Tile.Layers - 1 do
      Packet(L, Res, P, Tile.Components[I]);
  end;

var
  L, R, I, X, Y, MaxR, StepX, StepY: Integer;

  { The smallest step from one precinct to another }
  procedure Steps(Only: Integer);
  var
    J, K, N: Integer;
  begin
    StepX := 1 shl 30;
    StepY := 1 shl 30;
    for J := 0 to High(Tile.Parts) do
      if (Only < 0) or (J = Only) then
        for K := 0 to High(Tile.Parts[J].Resolutions) do
        begin
          N := High(Tile.Parts[J].Resolutions) - K;
          StepX := Min(StepX, Int64(Tile.Components[J].DX) shl
            Min(Tile.Parts[J].Resolutions[K].PX + N, 28));
          StepY := Min(StepY, Int64(Tile.Components[J].DY) shl
            Min(Tile.Parts[J].Resolutions[K].PY + N, 28));
        end;
  end;

begin
  Pos := 0;
  Held := 0;
  Bits := 0;
  MaxR := 0;
  for I := 0 to High(Tile.Parts) do
    MaxR := Max(MaxR, High(Tile.Parts[I].Resolutions));
  case Tile.Order of
    0:
      for L := 0 to Tile.Layers - 1 do
        for R := 0 to MaxR do
          for I := 0 to High(Tile.Parts) do
            All(L, R, I);
    1:
      for R := 0 to MaxR do
        for L := 0 to Tile.Layers - 1 do
          for I := 0 to High(Tile.Parts) do
            All(L, R, I);
    2:
      begin
        Steps(-1);
        for R := 0 to MaxR do
        begin
          Y := Tile.Y0;
          while Y < Tile.Y1 do
          begin
            X := Tile.X0;
            while X < Tile.X1 do
            begin
              for I := 0 to High(Tile.Parts) do
                At(X, Y, R, I);
              X := X div StepX * StepX + StepX;
            end;
            Y := Y div StepY * StepY + StepY;
          end;
        end;
      end;
    3:
      begin
        Steps(-1);
        Y := Tile.Y0;
        while Y < Tile.Y1 do
        begin
          X := Tile.X0;
          while X < Tile.X1 do
          begin
            for I := 0 to High(Tile.Parts) do
              for R := 0 to MaxR do
                At(X, Y, R, I);
            X := X div StepX * StepX + StepX;
          end;
          Y := Y div StepY * StepY + StepY;
        end;
      end;
  else
    for I := 0 to High(Tile.Parts) do
    begin
      Steps(I);
      Y := Tile.Y0;
      while Y < Tile.Y1 do
      begin
        X := Tile.X0;
        while X < Tile.X1 do
        begin
          for R := 0 to MaxR do
            At(X, Y, R, I);
          X := X div StepX * StepX + StepX;
        end;
        Y := Y div StepY * StepY + StepY;
      end;
    end;
  end;
end;

const
  { States of points in the passes }
  psSet = 1;
  psNegative = 2;
  psVisited = 4;
  psRefined = 8;

procedure TDecoder.DecodeBlock(Band: TBand; Block: TCodeBlock; const C: TComponent_);
var
  W, H, Stride, X, Y, Y2, P, Plane, Pass, Part, I, From, Left, Context, Bit, Planes,
    BandW: Integer;
  State: array of Byte;
  Value: array of LongWord;
  Contexts: array[0..18] of Byte;
  Coder: TArithDecoder;
  { Data without the coder, for some kinds }
  IsRaw: Boolean;
  RawPos, RawBit, RawHeld: Integer;
  Half, Step, V: Double;

  procedure Reset;
  var
    K: Integer;
  begin
    for K := 0 to 18 do
      Contexts[K] := 0;
    Contexts[0] := 4 shl 1;
    Contexts[17] := 3 shl 1;
    Contexts[18] := 46 shl 1;
  end;

  function RawNext: Integer;
  var
    Before: Integer;
  begin
    if RawBit = 0 then
    begin
      Before := RawHeld;
      RawHeld := $FF;
      if RawPos < From then
        RawHeld := Block.Data[RawPos];
      Inc(RawPos);
      RawBit := 8;
      if Before = $FF then
        RawBit := 7;
    end;
    Dec(RawBit);
    Result := (RawHeld shr RawBit) and 1;
  end;

  function ZeroContext(At: Integer): Integer;
  var
    Hor, Ver, Dia, T: Integer;
  begin
    Hor := State[At - 1] and 1 + State[At + 1] and 1;
    Ver := State[At - Stride] and 1 + State[At + Stride] and 1;
    Dia := State[At - Stride - 1] and 1 + State[At - Stride + 1] and 1 +
      State[At + Stride - 1] and 1 + State[At + Stride + 1] and 1;
    if Band.Kind = 1 then
    begin
      T := Hor;
      Hor := Ver;
      Ver := T;
    end;
    if Band.Kind = 3 then
    begin
      T := Hor + Ver;
      if Dia >= 3 then Exit(8);
      if Dia = 2 then Exit(6 + Min(T, 1));
      if Dia = 1 then Exit(3 + Min(T, 2));
      Exit(Min(T, 2));
    end;
    if Hor = 2 then Exit(8);
    if Hor = 1 then
    begin
      if Ver >= 1 then Exit(7);
      if Dia >= 1 then Exit(6);
      Exit(5);
    end;
    if Ver = 2 then Exit(4);
    if Ver = 1 then Exit(3);
    Result := Min(Dia, 2);
  end;

  function SignOf(At: Integer): Integer; inline;
  begin
    Result := State[At] and 1;
    if State[At] and psNegative <> 0 then
      Result := -Result;
  end;

  procedure ReadSign(At: Integer);
  var
    Hor, Ver, Flip, Kind: Integer;
  begin
    if IsRaw then
      Bit := RawNext
    else
    begin
      Hor := EnsureRange(SignOf(At - 1) + SignOf(At + 1), -1, 1);
      Ver := EnsureRange(SignOf(At - Stride) + SignOf(At + Stride), -1, 1);
      Flip := 0;
      if (Hor < 0) or (Hor = 0) and (Ver < 0) then
      begin
        Flip := 1;
        Hor := -Hor;
        Ver := -Ver;
      end;
      if Hor = 1 then
        Kind := 12 + Ver
      else
        Kind := 9 + Ver;
      { 9 is none, 10 is one above, and 11, 12 and 13 are to the side. }
      Bit := Coder.Bit(Contexts[Kind]) xor Flip;
    end;
    State[At] := State[At] or psSet;
    if Bit <> 0 then
      State[At] := State[At] or psNegative;
    Value[At] := Value[At] or LongWord(1) shl Plane;
  end;

  function HasNear(At: Integer): Boolean; inline;
  begin
    Result := (State[At - 1] or State[At + 1] or State[At - Stride] or State[At + Stride] or
      State[At - Stride - 1] or State[At - Stride + 1] or State[At + Stride - 1] or
      State[At + Stride + 1]) and 1 <> 0;
  end;

  procedure Start;
  var
    Size: Integer;
  begin
    { The data goes on over several parts unless each pass has its own. }
    Size := 0;
    Left := 0;
    while Part <= High(Block.Parts) do
    begin
      Inc(Size, Block.Parts[Part].Size);
      Inc(Left, Block.Parts[Part].Passes);
      Inc(Part);
      if C.Coding.Style and 4 <> 0 then Break;
      if (C.Coding.Style and 1 <> 0) and (Pass + Left >= 10) and
        ((Pass + Left - 10) mod 3 <> 1) then Break;
    end;
    IsRaw := (C.Coding.Style and 1 <> 0) and (Pass >= 10) and ((Pass - 10) mod 3 <> 2);
    if IsRaw then
    begin
      RawPos := From;
      RawBit := 0;
      RawHeld := 0;
    end
    else
      Coder.Start(Block.Data, From, From + Size);
    Inc(From, Size);
  end;

begin
  W := Block.X1 - Block.X0;
  H := Block.Y1 - Block.Y0;
  if (Block.Passes = 0) or (W <= 0) or (H <= 0) then Exit;
  Stride := W + 2;
  SetLength(State, Stride * (H + 2));
  SetLength(Value, Stride * (H + 2));
  Planes := C.Quantum.Guard + Band.Exponent - 1;
  Plane := Planes - 1 - Block.ZeroPlanes;
  if Plane > 30 then Exit;
  Reset;
  Part := 0;
  From := 0;
  Left := 0;
  { The first pass is a cleaning one. }
  for Pass := 0 to Block.Passes - 1 do
  begin
    if Plane < 0 then Break;
    if Left = 0 then
      Start;
    Dec(Left);
    case Pass mod 3 of
      1:
        begin
          Y := 0;
          while Y < H do
          begin
            for X := 0 to W - 1 do
              for Y2 := Y to Min(Y + 4, H) - 1 do
              begin
                P := (Y2 + 1) * Stride + X + 1;
                if (State[P] and psSet = 0) and HasNear(P) then
                begin
                  if IsRaw then
                    Bit := RawNext
                  else
                    Bit := Coder.Bit(Contexts[ZeroContext(P)]);
                  if Bit <> 0 then
                    ReadSign(P);
                  State[P] := State[P] or psVisited;
                end;
              end;
            Inc(Y, 4);
          end;
        end;
      2:
        begin
          Y := 0;
          while Y < H do
          begin
            for X := 0 to W - 1 do
              for Y2 := Y to Min(Y + 4, H) - 1 do
              begin
                P := (Y2 + 1) * Stride + X + 1;
                if State[P] and (psSet or psVisited) = psSet then
                begin
                  if IsRaw then
                    Bit := RawNext
                  else
                  begin
                    if State[P] and psRefined <> 0 then
                      Context := 16
                    else if HasNear(P) then
                      Context := 15
                    else
                      Context := 14;
                    Bit := Coder.Bit(Contexts[Context]);
                  end;
                  if Bit <> 0 then
                    Value[P] := Value[P] or LongWord(1) shl Plane;
                  State[P] := State[P] or psRefined;
                end;
              end;
            Inc(Y, 4);
          end;
        end;
    else
      Y := 0;
      while Y < H do
      begin
        for X := 0 to W - 1 do
        begin
          I := Y;
          P := (Y + 1) * Stride + X + 1;
          if (Y + 4 <= H) and ((State[P] or State[P + Stride] or State[P + 2 * Stride] or
            State[P + 3 * Stride]) and (psSet or psVisited) = 0) then
            if not HasNear(P) and not HasNear(P + Stride) and not HasNear(P + 2 * Stride) and
              not HasNear(P + 3 * Stride) then
            begin
              if Coder.Bit(Contexts[17]) = 0 then Continue;
              I := Coder.Bit(Contexts[18]) shl 1;
              I := I or Coder.Bit(Contexts[18]);
              Inc(P, I * Stride);
              Inc(I, Y);
              ReadSign(P);
              Inc(I);
            end;
          for Y2 := I to Min(Y + 4, H) - 1 do
          begin
            P := (Y2 + 1) * Stride + X + 1;
            if State[P] and (psSet or psVisited) = 0 then
              if Coder.Bit(Contexts[ZeroContext(P)]) <> 0 then
                ReadSign(P);
          end;
        end;
        Inc(Y, 4);
      end;
      if C.Coding.Style and 32 <> 0 then
        for I := 1 to 4 do
          Coder.Bit(Contexts[18]);
      for I := 0 to High(State) do
        State[I] := State[I] and not psVisited;
      Dec(Plane);
    end;
    if C.Coding.Style and 2 <> 0 then
      Reset;
  end;
  { Points between what is known and the next number are taken in the middle. }
  Half := 0;
  Step := 1;
  if C.Coding.Transform = 0 then
  begin
    X := C.Bits;
    if Band.Kind = 3 then
      Inc(X, 2)
    else if Band.Kind > 0 then
      Inc(X);
    Step := Power(2, X - Band.Exponent) * (1 + Band.Mantissa / 2048);
    Half := 0.5 * Power(2, Max(Plane + 1, 0));
  end
  else if Plane >= 0 then
    Half := 0.5 * Power(2, Plane + 1);
  BandW := Band.X1 - Band.X0;
  for Y := 0 to H - 1 do
    for X := 0 to W - 1 do
    begin
      P := (Y + 1) * Stride + X + 1;
      if Value[P] = 0 then Continue;
      V := (Value[P] + Half) * Step;
      if State[P] and psNegative <> 0 then
        V := -V;
      Band.Values[(Block.Y0 - Band.Y0 + Y) * BandW + Block.X0 - Band.X0 + X] := V;
    end;
end;

type
  TSingles = array of Single;

{ Puts the low and the high half of a row together. They are in turn already. }
procedure Lift(var A: TSingles; From, Count: Integer; Exact: Boolean; Start: Integer);
const
  Alpha = -1.586134342059924;
  Beta = -0.052980118572961;
  Gamma = 0.882911075530934;
  Delta = 0.443506852043971;
  Scale = 1.230174104914001;
var
  I, First: Integer;

  procedure Extend;
  var
    K, J: Integer;
  begin
    for K := 1 to 4 do
    begin
      J := K;
      if Count > 1 then
      begin
        J := K mod (2 * Count - 2);
        if J >= Count then
          J := 2 * Count - 2 - J;
        A[From - K] := A[From + J];
        J := (Count - 1 + K) mod (2 * Count - 2);
        if J >= Count then
          J := 2 * Count - 2 - J;
        A[From + Count - 1 + K] := A[From + J];
      end;
    end;
  end;

  procedure Step(Odd_, Before, After: Integer; Factor: Single);
  var
    K: Integer;
  begin
    K := -Before;
    { The places count from the start of the picture. }
    if (K + Start) and 1 <> Odd_ then
      Inc(K);
    while K < Count + After do
    begin
      A[From + K] := A[From + K] - Factor * (A[From + K - 1] + A[From + K + 1]);
      Inc(K, 2);
    end;
  end;

begin
  if Count = 1 then
  begin
    if Start and 1 <> 0 then
      A[From] := A[From] / 2;
    Exit;
  end;
  Extend;
  if Exact then
  begin
    I := -1;
    if (I + Start) and 1 <> 0 then
      Inc(I);
    while I < Count + 1 do
    begin
      A[From + I] := A[From + I] - Floor((A[From + I - 1] + A[From + I + 1] + 2) / 4);
      Inc(I, 2);
    end;
    I := 0;
    if (I + Start) and 1 = 0 then
      Inc(I);
    while I < Count do
    begin
      A[From + I] := A[From + I] + Floor((A[From + I - 1] + A[From + I + 1]) / 2);
      Inc(I, 2);
    end;
    Exit;
  end;
  First := -4;
  for I := First to Count + 3 do
    if (I + Start) and 1 = 0 then
      A[From + I] := A[From + I] * Scale
    else
      A[From + I] := A[From + I] / Scale;
  Step(0, 3, 3, Delta);
  Step(1, 2, 2, Gamma);
  Step(0, 1, 1, Beta);
  Step(1, 0, 0, Alpha);
end;

procedure TDecoder.Wavelet(Part: TTileComponent; const C: TComponent_);
var
  Now, Next, Line: TSingles;
  R, W, H, X, Y, B, BW, BX, BY, X0_, Y0_, K: Integer;
  Res: TResolution;
  Band: TBand;
begin
  Res := Part.Resolutions[0];
  Now := TSingles(Res.Bands[0].Values);
  for R := 1 to High(Part.Resolutions) do
  begin
    Res := Part.Resolutions[R];
    W := Res.X1 - Res.X0;
    H := Res.Y1 - Res.Y0;
    Next := nil;
    if (W <= 0) or (H <= 0) then
    begin
      Now := nil;
      Continue;
    end;
    SetLength(Next, W * H);
    X0_ := Res.X0;
    Y0_ := Res.Y0;
    { The halves take turns, the low one at the even places of the picture. }
    BW := Part.Resolutions[R - 1].X1 - Part.Resolutions[R - 1].X0;
    for Y := 0 to Part.Resolutions[R - 1].Y1 - Part.Resolutions[R - 1].Y0 - 1 do
      for X := 0 to BW - 1 do
        Next[(2 * (Part.Resolutions[R - 1].Y0 + Y) - Y0_) * W +
          2 * (Part.Resolutions[R - 1].X0 + X) - X0_] := Now[Y * BW + X];
    for B := 0 to 2 do
    begin
      Band := Res.Bands[B];
      BW := Band.X1 - Band.X0;
      BX := Band.Kind and 1;
      BY := Band.Kind shr 1;
      for Y := 0 to Band.Y1 - Band.Y0 - 1 do
        for X := 0 to BW - 1 do
          Next[(2 * (Band.Y0 + Y) + BY - Y0_) * W + 2 * (Band.X0 + X) + BX - X0_] :=
            Band.Values[Y * BW + X];
      SetLength(Band.Values, 0);
    end;
    SetLength(Line, 0);
    SetLength(Line, Max(W, H) + 10);
    for Y := 0 to H - 1 do
    begin
      Move(Next[Y * W], Line[5], W * SizeOf(Single));
      Lift(Line, 5, W, C.Coding.Transform = 1, X0_);
      Move(Line[5], Next[Y * W], W * SizeOf(Single));
    end;
    for X := 0 to W - 1 do
    begin
      K := X;
      for Y := 0 to H - 1 do
      begin
        Line[5 + Y] := Next[K];
        Inc(K, W);
      end;
      Lift(Line, 5, H, C.Coding.Transform = 1, Y0_);
      K := X;
      for Y := 0 to H - 1 do
      begin
        Next[K] := Line[5 + Y];
        Inc(K, W);
      end;
    end;
    Now := Next;
  end;
  SetLength(Part.Values, Length(Now));
  if Now <> nil then
    Move(Now[0], Part.Values[0], Length(Now) * SizeOf(Single));
end;

procedure TDecoder.Finish(Tile: TTile);
var
  I, R, B, P, K, X, Y, W, PW, PX, PY: Integer;
  Part: TTileComponent;
  A, Second, Third, Red, Green, Blue: Double;
  V: Double;
begin
  Build(Tile);
  try
    ReadPackets(Tile);
  except
    { What came until then is shown. }
    on EJpx do ;
  end;
  for I := 0 to High(Tile.Parts) do
  begin
    Part := Tile.Parts[I];
    for R := 0 to High(Part.Resolutions) do
      for B := 0 to High(Part.Resolutions[R].Bands) do
        with Part.Resolutions[R].Bands[B] do
          for P := 0 to High(Precincts) do
            for K := 0 to High(Precincts[P].Blocks) do
              DecodeBlock(Part.Resolutions[R].Bands[B], Precincts[P].Blocks[K],
                Tile.Components[I]);
    Wavelet(Part, Tile.Components[I]);
  end;
  if (Tile.Mix <> 0) and (Length(Tile.Parts) >= 3) and
    (Length(Tile.Parts[0].Values) = Length(Tile.Parts[1].Values)) and
    (Length(Tile.Parts[0].Values) = Length(Tile.Parts[2].Values)) then
    for K := 0 to High(Tile.Parts[0].Values) do
    begin
      A := Tile.Parts[0].Values[K];
      Second := Tile.Parts[1].Values[K];
      Third := Tile.Parts[2].Values[K];
      if Tile.Components[0].Coding.Transform = 1 then
      begin
        Green := A - Floor((Second + Third) / 4);
        Red := Third + Green;
        Blue := Second + Green;
      end
      else
      begin
        Red := A + 1.402 * Third;
        Green := A - 0.344136 * Second - 0.714136 * Third;
        Blue := A + 1.772 * Second;
      end;
      Tile.Parts[0].Values[K] := Red;
      Tile.Parts[1].Values[K] := Green;
      Tile.Parts[2].Values[K] := Blue;
    end;
  for I := 0 to High(Tile.Parts) do
  begin
    Part := Tile.Parts[I];
    W := Part.X1 - Part.X0;
    PX := CeilDiv(X0, Components[I].DX);
    PY := CeilDiv(Y0, Components[I].DY);
    PW := CeilDiv(X1, Components[I].DX) - PX;
    for Y := 0 to Part.Y1 - Part.Y0 - 1 do
      for X := 0 to W - 1 do
      begin
        V := Part.Values[Y * W + X];
        if not Components[I].Signed then
          V := V + Int64(1) shl (Components[I].Bits - 1);
        Planes[I][(Part.Y0 - PY + Y) * PW + Part.X0 - PX + X] :=
          Round(EnsureRange(V, -1E9, 1E9));
      end;
  end;
end;

procedure TDecoder.Run(const AData: TBytes; From, Till: Integer);
var
  I: Integer;
begin
  FData := AData;
  FPos := From;
  FLast := Till;
  try
    ReadHeader;
  except
    on EJpx do
      if Components = nil then raise;
  end;
  SetLength(Planes, Length(Components));
  for I := 0 to High(Components) do
    SetLength(Planes[I], (CeilDiv(X1, Components[I].DX) - CeilDiv(X0, Components[I].DX)) *
      (CeilDiv(Y1, Components[I].DY) - CeilDiv(Y0, Components[I].DY)));
  for I := 0 to High(Tiles) do
    if Tiles[I] <> nil then
    begin
      Finish(Tiles[I]);
      FreeAndNil(Tiles[I]);
    end;
end;

function JpxDecode(const Data: TBytes; out Picture: TJpxPicture): Boolean;
var
  Decoder: TDecoder;
  From, Till, I, X, Y, C, N, W, H, PW, Colors, Columns, V, Bits: Integer;
  Palette: array of array of Integer;
  { For each channel the component and the column of the palette, or -1 }
  Map: array of record
    Component, Column: Integer;
  end;

  function Big(At, Count: Integer): Int64;
  begin
    Result := 0;
    while Count > 0 do
    begin
      if At >= Length(Data) then Exit;
      Result := Result shl 8 or Data[At];
      Inc(At);
      Dec(Count);
    end;
  end;

  procedure Boxes(At, End_: Integer);
  var
    Size, Head, K, J: Int64;
    Kind: LongWord;
    P: Integer;
  begin
    while At + 8 <= End_ do
    begin
      Size := Big(At, 4);
      Kind := Big(At + 4, 4);
      Head := 8;
      if Size = 1 then
      begin
        Size := Big(At + 8, 8);
        Head := 16;
      end
      else if Size = 0 then
        Size := End_ - At;
      if (Size < Head) or (At + Size > End_) then
        Size := End_ - At;
      case Kind of
        $6A703268: Boxes(At + Head, At + Size);
        $6A703263:
          begin
            From := At + Head;
            Till := At + Size;
          end;
        $636F6C72:
          if (Data[At + Head] = 1) and (Picture.ColorSpace = 0) then
            Picture.ColorSpace := Big(At + Head + 3, 4);
        $70636C72:
          begin
            Colors := Big(At + Head, 2);
            Columns := Data[At + Head + 2];
            P := At + Head + 3 + Columns;
            SetLength(Palette, Colors, Columns);
            for K := 0 to Colors - 1 do
              for J := 0 to Columns - 1 do
              begin
                Bits := Data[At + Head + 3 + J] and 127 + 1;
                V := Big(P, (Bits + 7) div 8);
                Inc(P, (Bits + 7) div 8);
                if Bits > 8 then
                  V := V shr (Bits - 8)
                else if Bits < 8 then
                  V := V * 255 div (1 shl Bits - 1);
                Palette[K][J] := V;
              end;
          end;
        $636D6170:
          begin
            SetLength(Map, (Size - Head) div 4);
            for K := 0 to High(Map) do
            begin
              Map[K].Component := Big(At + Head + K * 4, 2);
              Map[K].Column := -1;
              if Data[At + Head + K * 4 + 2] = 1 then
                Map[K].Column := Data[At + Head + K * 4 + 3];
            end;
          end;
        $63646566:
          for K := 0 to Big(At + Head, 2) - 1 do
            if Big(At + Head + 2 + K * 6 + 2, 2) in [1, 2] then
              Picture.Alpha := Big(At + Head + 2 + K * 6, 2);
      end;
      Inc(At, Size);
    end;
  end;

begin
  Picture := Default(TJpxPicture);
  Picture.Alpha := -1;
  Result := False;
  if Length(Data) < 12 then Exit;
  From := 0;
  Till := Length(Data);
  Palette := nil;
  Map := nil;
  if not ((Data[0] = $FF) and (Data[1] = $4F)) then
    Boxes(0, Length(Data));
  Decoder := TDecoder.Create;
  try
    try
      Decoder.Run(Data, From, Till);
      W := Decoder.X1 - Decoder.X0;
      H := Decoder.Y1 - Decoder.Y0;
      if (Map = nil) or (Palette = nil) then
      begin
        SetLength(Map, 0);
        SetLength(Map, Length(Decoder.Components));
        for I := 0 to High(Map) do
        begin
          Map[I].Component := I;
          Map[I].Column := -1;
        end;
      end;
      N := Length(Map);
      Picture.Width := W;
      Picture.Height := H;
      Picture.Components := N;
      SetLength(Picture.Data, W * H * N);
      for I := 0 to N - 1 do
      begin
        C := Min(Map[I].Component, High(Decoder.Components));
        with Decoder.Components[C] do
        begin
          PW := CeilDiv(Decoder.X1, DX) - CeilDiv(Decoder.X0, DX);
          for Y := 0 to H - 1 do
            for X := 0 to W - 1 do
            begin
              V := Decoder.Planes[C][Min((Y div DY) * PW + Min(X div DX, PW - 1),
                High(Decoder.Planes[C]))];
              if Map[I].Column >= 0 then
                V := Palette[EnsureRange(V, 0, High(Palette))][Min(Map[I].Column, Columns - 1)]
              else
              begin
                if Signed then
                  V := V + 1 shl (Bits - 1);
                V := EnsureRange(V, 0, Int64(1) shl Bits - 1);
                if Bits > 8 then
                  V := V shr (Bits - 8)
                else if Bits < 8 then
                  V := V * 255 div (1 shl Bits - 1);
              end;
              Picture.Data[(Y * W + X) * N + I] := V;
            end;
        end;
      end;
      Result := True;
    except
      on E: Exception do
        Result := False;
    end;
  finally
    Decoder.Free;
  end;
end;

end.
