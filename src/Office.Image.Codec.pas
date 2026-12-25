{ Reading and writing picture files, with their color profile and camera data, and files that stay
  within a number of bytes. From codec.rs, exif.rs and fit.rs of packages/image-engine. It reads PNG,
  JPEG, WebP, GIF and BMP and writes PNG, JPEG and WebP. }
unit Office.Image.Codec;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Image.Bitmap;

type
  TImageFormat = (ifNone, ifPng, ifJpeg, ifWebp, ifGif, ifBmp);

  { What the file has besides its points }
  TImageSource = record
    Format: TImageFormat;
    { More than one picture. Only the first one is edited, so saving over the file loses the rest. }
    IsAnimated: Boolean;
    { More than 8 bits for each color. Saving writes 8. }
    IsDeep: Boolean;
    Icc: TBytes;
    { Upright, because the points already are, and without small copies of the photo }
    Exif: TBytes;
  end;

  TFittedImage = record
    Data: TBytes;
    Width, Height: Integer;
  end;

const
  FormatNames: array[TImageFormat] of string = ('', 'png', 'jpeg', 'webp', 'gif', 'bmp');

var
  { A file whose picture takes more bytes than this is not read. }
  MostPixelBytes: Int64 = 1 shl 30;

function FormatOf(const Data: TBytes): TImageFormat;
{ From '.jpg' and the like, or ifNone }
function ImageFormatOfFile(const FileName: string): TImageFormat;
{ Raises EImageError }
function DecodeImage(const Data: TBytes; out Source: TImageSource): TBitmapData;
{ Quality goes from 1 to 100 and only counts for JPEG. The profile always goes along, because it
  says what the colors mean. }
function EncodeImage(const B: TBitmapData; Format: TImageFormat; Quality: Integer;
  const Source: TImageSource; KeepsMetadata: Boolean): TBytes;
{ At most MaxBytes. A JPEG loses quality first, down to where it would show. After that, and for the
  other formats, the picture gets smaller. }
function EncodeWithin(const B: TBitmapData; Format: TImageFormat; MaxBytes: Integer;
  const Source: TImageSource; KeepsMetadata: Boolean): TFittedImage;
{ Blanks every small copy of the photo in the camera data. It shows the picture as it was taken, and
  would bring back a face that was just covered. }
procedure DropThumbnails(var Exif: TBytes);

implementation

uses
  Math, StrUtils, zlib, Office.Pdf.Raster, Office.Pdf.Images, Office.Pdf.Filters, Office.Image.Webp;

{$R-}{$Q-}

procedure Damaged(const What: string);
begin
  raise EImageError.Create(ieDamaged, What);
end;

function Big(const Data: TBytes; At, Count: Integer): LongWord;
begin
  Result := 0;
  while Count > 0 do
  begin
    if (At < 0) or (At > High(Data)) then Damaged('the file ends too early');
    Result := Result shl 8 or Data[At];
    Inc(At);
    Dec(Count);
  end;
end;

function Little(const Data: TBytes; At, Count: Integer): LongWord;
begin
  Result := 0;
  while Count > 0 do
  begin
    Dec(Count);
    if (At < 0) or (At + Count > High(Data)) then Damaged('the file ends too early');
    Result := Result shl 8 or Data[At + Count];
  end;
end;

function HasText(const Data: TBytes; At: Integer; const Text: string): Boolean;
begin
  Result := (At >= 0) and (At + Length(Text) <= Length(Data)) and
    CompareMem(@Data[At], PChar(Text), Length(Text));
end;

function FormatOf(const Data: TBytes): TImageFormat;
begin
  if HasText(Data, 0, #137'PNG'#13#10#26#10) then
    Result := ifPng
  else if HasText(Data, 0, #255#216#255) then
    Result := ifJpeg
  else if HasText(Data, 0, 'RIFF') and HasText(Data, 8, 'WEBP') then
    Result := ifWebp
  else if HasText(Data, 0, 'GIF87a') or HasText(Data, 0, 'GIF89a') then
    Result := ifGif
  else if HasText(Data, 0, 'BM') then
    Result := ifBmp
  else
    Result := ifNone;
end;

{ Camera data }

type
  TTiff = record
    IsBig: Boolean;
    function Read(const Data: TBytes; At: Int64; Count: Integer; out Value: Int64): Boolean;
  end;

function TTiff.Read(const Data: TBytes; At: Int64; Count: Integer; out Value: Int64): Boolean;
begin
  Value := 0;
  Result := (At >= 0) and (At + Count <= Length(Data));
  if Result then
    if IsBig then
      Value := Big(Data, At, Count)
    else
      Value := Little(Data, At, Count);
end;

function StartTiff(const Exif: TBytes; out Tiff: TTiff; out First: Int64): Boolean;
begin
  First := 0;
  Tiff.IsBig := HasText(Exif, 0, 'MM');
  Result := (Tiff.IsBig or HasText(Exif, 0, 'II')) and Tiff.Read(Exif, 4, 4, First);
end;

{ The second directory describes the small copy. }
procedure BlankSecond(var Exif: TBytes);
var
  Tiff: TTiff;
  First, Entries, Link, Second, From, Size: Int64;

  function ValueOf(Tag: Integer; out Value: Int64): Boolean;
  var
    I: Integer;
    Found: Int64;
  begin
    for I := 0 to Entries - 1 do
      if Tiff.Read(Exif, Second + 2 + I * 12, 2, Found) and (Found = Tag) then
        Exit(Tiff.Read(Exif, Second + 2 + I * 12 + 8, 4, Value));
    Result := False;
  end;

  procedure Blank(StartTag, SizeTag: Integer);
  begin
    if ValueOf(StartTag, From) and ValueOf(SizeTag, Size) then
      if From < Length(Exif) then
        FillChar(Exif[From], Min(Size, Length(Exif) - From), 0);
  end;

begin
  if not StartTiff(Exif, Tiff, First) or not Tiff.Read(Exif, First, 2, Entries) then Exit;
  Link := First + 2 + Entries * 12;
  if not Tiff.Read(Exif, Link, 4, Second) then Exit;
  FillChar(Exif[Link], 4, 0);
  if (Second = 0) or not Tiff.Read(Exif, Second, 2, Entries) then Exit;
  Blank($201, $202);
  Blank($111, $117);
end;

{ Makers keep more of them in places of their own, always as whole JPEG files. }
procedure BlankJpegs(var Exif: TBytes);
var
  At, First, Depth: Integer;
begin
  At := 0;
  while At + 2 < Length(Exif) do
  begin
    if (Exif[At] <> $FF) or (Exif[At + 1] <> $D8) or (Exif[At + 2] <> $FF) then
    begin
      Inc(At);
      Continue;
    end;
    First := At;
    Depth := 0;
    while At < Length(Exif) do
    begin
      if (At + 1 < Length(Exif)) and (Exif[At] = $FF) and (Exif[At + 1] in [$D8, $D9]) then
      begin
        if Exif[At + 1] = $D8 then
          Inc(Depth)
        else
          Dec(Depth);
        Inc(At, 2);
        if Depth = 0 then Break;
      end
      else
        Inc(At);
    end;
    FillChar(Exif[First], At - First, 0);
  end;
end;

procedure DropThumbnails(var Exif: TBytes);
begin
  SetLength(Exif, Length(Exif));
  BlankSecond(Exif);
  BlankJpegs(Exif);
end;

{ How the camera was held, from 1 to 8. The data says 1 from then on. }
function TakeOrientation(var Exif: TBytes): Integer;
var
  Tiff: TTiff;
  First, Entries, Tag, Value: Int64;
  I: Integer;
begin
  Result := 1;
  SetLength(Exif, Length(Exif));
  if not StartTiff(Exif, Tiff, First) or not Tiff.Read(Exif, First, 2, Entries) then Exit;
  for I := 0 to Entries - 1 do
  begin
    if not Tiff.Read(Exif, First + 2 + I * 12, 2, Tag) then Exit;
    if (Tag <> $112) or not Tiff.Read(Exif, First + 2 + I * 12 + 8, 2, Value) then Continue;
    if (Value < 1) or (Value > 8) then Exit;
    Result := Value;
    Exif[First + 2 + I * 12 + 8] := Ord(not Tiff.IsBig);
    Exif[First + 2 + I * 12 + 9] := Ord(Tiff.IsBig);
    Exit;
  end;
end;

procedure MakeUpright(var B: TBitmapData; Orientation: Integer);
begin
  case Orientation of
    3: B := QuarterTurns(B, 2);
    4: FlipVertical(B);
    5, 6: B := QuarterTurns(B, 1);
    7, 8: B := QuarterTurns(B, 3);
  end;
  if Orientation in [2, 5, 7] then
    FlipHorizontal(B);
end;

{ PNG }

procedure CheckSize(Width, Height: Int64);
begin
  if (Width < 1) or (Height < 1) then Damaged('the picture has no points');
  if Width * Height > MostPixelBytes div 4 then
    raise EImageError.Create(ieOutOfMemory, 'the picture is too large');
end;

function Inflated(const Data: TBytes; Size: Int64): TBytes;
var
  Got: uLongf;
  Status: Integer;
begin
  if Size > MaxInt then
    raise EImageError.Create(ieOutOfMemory, 'not enough memory for a picture of this size');
  Result := nil;
  SetLength(Result, Size);
  Got := Size;
  Status := uncompress(PBytef(Result), @Got, PBytef(Data), Length(Data));
  { Some files have more than they need. }
  if (Data = nil) or (Got <> Size) or (Status <> Z_OK) and (Status <> Z_BUF_ERROR) then
    Damaged('the points of the picture are damaged');
end;

procedure UndoFilter(Way: Integer; Line, Above: PByte; Size, Step: Integer);
var
  I, A, B, C, P, PA, PB, PC: Integer;
begin
  case Way of
    0: ;
    1:
      for I := Step to Size - 1 do
        Line[I] := Line[I] + Line[I - Step];
    2:
      for I := 0 to Size - 1 do
        Line[I] := Line[I] + Above[I];
    3:
      begin
        for I := 0 to Min(Step, Size) - 1 do
          Line[I] := Line[I] + Above[I] shr 1;
        for I := Step to Size - 1 do
          Line[I] := Line[I] + (Line[I - Step] + Above[I]) shr 1;
      end;
    4:
      begin
        for I := 0 to Min(Step, Size) - 1 do
          Line[I] := Line[I] + Above[I];
        for I := Step to Size - 1 do
        begin
          A := Line[I - Step];
          B := Above[I];
          C := Above[I - Step];
          P := A + B - C;
          PA := Abs(P - A);
          PB := Abs(P - B);
          PC := Abs(P - C);
          if (PA <= PB) and (PA <= PC) then
            Line[I] := Line[I] + A
          else if PB <= PC then
            Line[I] := Line[I] + B
          else
            Line[I] := Line[I] + C;
        end;
      end;
  else
    Damaged('the points of the picture are damaged');
  end;
end;

function ReadPng(const Data: TBytes; var Source: TImageSource): TBitmapData;
type
  TPass = record
    X, Y, StepX, StepY: Integer;
  end;
const
  Whole: TPass = (X: 0; Y: 0; StepX: 1; StepY: 1);
  Laced: array[1..7] of TPass = ((X: 0; Y: 0; StepX: 8; StepY: 8), (X: 4; Y: 0; StepX: 8; StepY: 8),
    (X: 0; Y: 4; StepX: 4; StepY: 8), (X: 2; Y: 0; StepX: 4; StepY: 4),
    (X: 0; Y: 2; StepX: 2; StepY: 4), (X: 1; Y: 0; StepX: 2; StepY: 2),
    (X: 0; Y: 1; StepX: 1; StepY: 2));
  ChannelCounts: array[0..6] of Integer = (1, 0, 3, 1, 2, 0, 4);
var
  At, Size, W, H, Bits, Kind, Channels, I, Used, From: Integer;
  Points, Lines, Profile, Palette, Alphas, Blank: TBytes;
  Clear: array[0..2] of Integer;
  HasClear, IsLaced: Boolean;
  Total: Int64;

  function RowSize(Width: Int64): Int64;
  begin
    Result := (Width * Channels * Bits + 7) div 8;
  end;

  function Along(const Pass: TPass): Integer;
  begin
    Result := (W - Pass.X + Pass.StepX - 1) div Pass.StepX;
  end;

  function Down(const Pass: TPass): Integer;
  begin
    Result := (H - Pass.Y + Pass.StepY - 1) div Pass.StepY;
  end;

  procedure PutRow(Line, P: PByte; Count, Step: Integer);
  var
    X, C, V, Most: Integer;
    Raw: array[0..3] of Integer;
  begin
    Most := 1 shl Min(Bits, 8) - 1;
    for X := 0 to Count - 1 do
    begin
      for C := 0 to Channels - 1 do
        case Bits of
          16: Raw[C] := Line[(X * Channels + C) * 2] shl 8 or Line[(X * Channels + C) * 2 + 1];
          8: Raw[C] := Line[X * Channels + C];
        else
          Raw[C] := Line[X * Bits shr 3] shr (8 - Bits - X * Bits and 7) and Most;
        end;
      P[3] := 255;
      if Kind = 3 then
      begin
        V := Raw[0];
        if V * 3 + 2 > High(Palette) then Damaged('a color of the picture is missing');
        P[0] := Palette[V * 3];
        P[1] := Palette[V * 3 + 1];
        P[2] := Palette[V * 3 + 2];
        if V <= High(Alphas) then
          P[3] := Alphas[V];
      end
      else
      begin
        if HasClear and (Raw[0] = Clear[0]) and ((Channels < 3) or (Raw[1] = Clear[1]) and
          (Raw[2] = Clear[2])) then
          P[3] := 0;
        if Bits = 16 then
          for C := 0 to Channels - 1 do
            Raw[C] := (Raw[C] + 128) div 257
        else if Bits < 8 then
          Raw[0] := Raw[0] * 255 div Most;
        P[0] := Raw[0];
        if Channels >= 3 then
        begin
          P[1] := Raw[1];
          P[2] := Raw[2];
        end
        else
        begin
          P[1] := Raw[0];
          P[2] := Raw[0];
        end;
        if not Odd(Channels) then
          P[3] := Raw[Channels - 1];
      end;
      Inc(P, Step * 4);
    end;
  end;

  procedure ReadPass(const Pass: TPass);
  var
    Y, Size: Integer;
    Line, Above: PByte;
  begin
    if (Along(Pass) = 0) or (Down(Pass) = 0) then Exit;
    Size := RowSize(Along(Pass));
    Above := @Blank[0];
    for Y := 0 to Down(Pass) - 1 do
    begin
      Line := @Lines[From];
      UndoFilter(Line^, Line + 1, Above, Size, Max(Channels * Bits div 8, 1));
      Inc(Line);
      PutRow(Line, Result.Row(Pass.Y + Y * Pass.StepY) + Pass.X * 4, Along(Pass), Pass.StepX);
      Above := Line;
      Inc(From, Size + 1);
    end;
  end;

begin
  if (Big(Data, 8, 4) <> 13) or not HasText(Data, 12, 'IHDR') then Damaged('its start is wrong');
  CheckSize(Big(Data, 16, 4), Big(Data, 20, 4));
  W := Big(Data, 16, 4);
  H := Big(Data, 20, 4);
  Bits := Big(Data, 24, 1);
  Kind := Big(Data, 25, 1);
  IsLaced := Big(Data, 28, 1) = 1;
  if (Kind > 6) or not (Bits in [1, 2, 4, 8, 16]) or (ChannelCounts[Kind] = 0) or
    (Kind in [2, 4, 6]) and (Bits < 8) or (Kind = 3) and (Bits = 16) then
    Damaged('its colors are not known');
  Channels := ChannelCounts[Kind];
  Source.IsDeep := Bits = 16;
  HasClear := False;
  SetLength(Points, Length(Data));
  Used := 0;
  At := 33;
  while At + 12 <= Length(Data) do
  begin
    Size := Big(Data, At, 4);
    if (Size < 0) or (Size > Length(Data) - At - 12) then
    begin
      { A file that was cut off may still have all points. }
      Size := Length(Data) - At - 8;
      if not HasText(Data, At + 4, 'IDAT') then Break;
    end;
    if HasText(Data, At + 4, 'IDAT') then
    begin
      Move(Data[At + 8], Points[Used], Size);
      Inc(Used, Size);
    end
    else if HasText(Data, At + 4, 'PLTE') then
      Palette := Copy(Data, At + 8, Size)
    else if HasText(Data, At + 4, 'tRNS') then
    begin
      Alphas := Copy(Data, At + 8, Size);
      if (Kind in [0, 2]) and (Size >= Channels * 2) then
      begin
        HasClear := True;
        for I := 0 to Channels - 1 do
          Clear[I] := Big(Alphas, I * 2, 2);
      end;
    end
    else if HasText(Data, At + 4, 'acTL') then
      Source.IsAnimated := True
    else if HasText(Data, At + 4, 'eXIf') then
      Source.Exif := Copy(Data, At + 8, Size)
    else if HasText(Data, At + 4, 'iCCP') then
    begin
      I := 0;
      while (I < Size) and (Data[At + 8 + I] <> 0) do
        Inc(I);
      Profile := nil;
      if I + 2 < Size then
        Profile := ZlibUnpack(Copy(Data, At + 8 + I + 2, Size - I - 2));
      if Profile <> nil then
        Source.Icc := Profile;
    end
    else if HasText(Data, At + 4, 'IEND') then
      Break;
    Inc(At, Size + 12);
  end;
  SetLength(Points, Used);
  if IsLaced then
  begin
    Total := 0;
    for I := 1 to 7 do
      if Along(Laced[I]) > 0 then
        Inc(Total, (RowSize(Along(Laced[I])) + 1) * Down(Laced[I]));
  end
  else
    Total := (RowSize(W) + 1) * H;
  Lines := Inflated(Points, Total);
  Points := nil;
  SetLength(Blank, RowSize(W));
  Result := NewBitmap(W, H);
  From := 0;
  if IsLaced then
    for I := 1 to 7 do
      ReadPass(Laced[I])
  else
    ReadPass(Whole);
end;

function WritePng(const B: TBitmapData; HasAlpha: Boolean; const Icc, Exif: TBytes): TBytes;
var
  Lines, Packed_, Head: TBytes;
  Tries: array[0..4] of TBytes;
  Row, Above, Swap: TBytes;
  Channels, Size, Used, X, Y, I, Way, Best, A, U, C, P, PA, PB, PC, V: Integer;
  Sum, Least: Int64;
  S: PByte;
  Got: uLongf;

  procedure Put(Value: LongWord; At: Integer);
  begin
    Result[At] := Value shr 24;
    Result[At + 1] := Value shr 16;
    Result[At + 2] := Value shr 8;
    Result[At + 3] := Value;
  end;

  procedure PutChunk(const Name: string; const Data: TBytes);
  var
    At: Integer;
  begin
    At := Length(Result);
    SetLength(Result, At + 12 + Length(Data));
    Put(Length(Data), At);
    Move(Name[1], Result[At + 4], 4);
    if Data <> nil then
      Move(Data[0], Result[At + 8], Length(Data));
    Put(crc32(0, @Result[At + 4], Length(Data) + 4), At + 8 + Length(Data));
  end;

begin
  Channels := 3 + Ord(HasAlpha);
  Size := B.Width * Channels;
  if Int64(Size + 1) * B.Height > MaxInt then
    raise EImageError.Create(ieOutOfMemory, 'not enough memory for a picture of this size');
  SetLength(Lines, (Size + 1) * B.Height);
  SetLength(Row, Size);
  SetLength(Above, Size);
  for I := 0 to 4 do
    SetLength(Tries[I], Size);
  Used := 0;
  for Y := 0 to B.Height - 1 do
  begin
    S := B.Row(Y);
    if HasAlpha then
      Move(S^, Row[0], Size)
    else
      for X := 0 to B.Width - 1 do
      begin
        Row[X * 3] := S[0];
        Row[X * 3 + 1] := S[1];
        Row[X * 3 + 2] := S[2];
        Inc(S, 4);
      end;
    { Of the five ways to write a row, the one with the smallest numbers packs best. }
    for I := 0 to Size - 1 do
    begin
      V := Row[I];
      A := 0;
      C := 0;
      U := Above[I];
      if I >= Channels then
      begin
        A := Row[I - Channels];
        C := Above[I - Channels];
      end;
      Tries[0][I] := V;
      Tries[1][I] := V - A;
      Tries[2][I] := V - U;
      Tries[3][I] := V - (A + U) shr 1;
      P := A + U - C;
      PA := Abs(P - A);
      PB := Abs(P - U);
      PC := Abs(P - C);
      if (PA <= PB) and (PA <= PC) then
        Tries[4][I] := V - A
      else if PB <= PC then
        Tries[4][I] := V - U
      else
        Tries[4][I] := V - C;
    end;
    Best := 0;
    Least := High(Int64);
    for Way := 0 to 4 do
    begin
      Sum := 0;
      for I := 0 to Size - 1 do
        Inc(Sum, Abs(ShortInt(Tries[Way][I])));
      if Sum < Least then
      begin
        Least := Sum;
        Best := Way;
      end;
    end;
    Lines[Used] := Best;
    Move(Tries[Best][0], Lines[Used + 1], Size);
    Inc(Used, Size + 1);
    Swap := Above;
    Above := Row;
    Row := Swap;
  end;
  Got := compressBound(Length(Lines));
  SetLength(Packed_, Got);
  if compress2(@Packed_[0], @Got, @Lines[0], Length(Lines), 6) <> Z_OK then
    raise EImageError.Create(ieEncodeFailed, 'the points cannot be packed');
  SetLength(Packed_, Got);
  Lines := nil;
  Result := nil;
  SetLength(Result, 8);
  Put($89504E47, 0);
  Put($0D0A1A0A, 4);
  SetLength(Head, 13);
  for I := 0 to 3 do
  begin
    Head[I] := B.Width shr (24 - 8 * I);
    Head[4 + I] := B.Height shr (24 - 8 * I);
  end;
  Head[8] := 8;
  Head[9] := 2 + 4 * Ord(HasAlpha);
  PutChunk('IHDR', Head);
  if Icc <> nil then
    { The name of the profile, a zero and how it is packed }
    PutChunk('iCCP', Concat(TBytes.Create(Ord('i'), Ord('c'), Ord('c'), 0, 0), ZlibPack(Icc)));
  if Exif <> nil then
    PutChunk('eXIf', Exif);
  PutChunk('IDAT', Packed_);
  PutChunk('IEND', nil);
end;

{ JPEG }

const
  ExifMark = 'Exif'#0#0;
  IccMark = 'ICC_PROFILE'#0;

function ReadJpeg(const Data: TBytes; var Source: TImageSource): TBitmapData;
var
  At, Size, W, H, Channels, I, K, Total: Integer;
  Points, Part, Plain: TBytes;
  Parts: array of TBytes;
  HasAdobe: Boolean;
  P, S: PByte;
begin
  At := 2;
  HasAdobe := False;
  { The library below reads camera data too, and takes gigabytes when its lengths are wrong. So it
    gets to see a remark there. }
  Plain := Copy(Data);
  while (At + 4 <= Length(Data)) and (Data[At] = $FF) do
  begin
    if Data[At + 1] = $FF then
    begin
      Inc(At);
      Continue;
    end;
    if Data[At + 1] in [$D9, $DA] then Break;
    Size := Big(Data, At + 2, 2);
    if Data[At + 1] = $E1 then
      Plain[At + 1] := $FE;
    if (Data[At + 1] = $E1) and HasText(Data, At + 4, ExifMark) and (Source.Exif = nil) then
      Source.Exif := Copy(Data, At + 10, Size - 8)
    else if (Data[At + 1] = $E2) and HasText(Data, At + 4, IccMark) and (Size > 16) then
    begin
      { A long profile lies in several places with numbers from 1. }
      I := Data[At + 16];
      if I > 0 then
      begin
        if I > Length(Parts) then
          SetLength(Parts, I);
        Parts[I - 1] := Copy(Data, At + 18, Size - 16);
      end;
    end
    else if (Data[At + 1] = $EE) and HasText(Data, At + 4, 'Adobe') then
      HasAdobe := True;
    Inc(At, Size + 2);
  end;
  Total := 0;
  for Part in Parts do
    Inc(Total, Length(Part));
  SetLength(Source.Icc, Total);
  Total := 0;
  for Part in Parts do
    if Part <> nil then
    begin
      Move(Part[0], Source.Icc[Total], Length(Part));
      Inc(Total, Length(Part));
    end;
  if not JpegSize(Data, W, H, Channels) then Damaged('its start is wrong');
  CheckSize(W, H);
  Points := DecodeJpeg(Plain, -1, 1, W, H, Channels);
  if (Points = nil) or not (Channels in [1, 3, 4]) then
    Damaged('the points of the picture are damaged');
  Result := NewBitmap(W, H);
  P := Result.Row(0);
  S := @Points[0];
  for I := 1 to W * H do
  begin
    case Channels of
      1:
        begin
          P[0] := S[0];
          P[1] := S[0];
          P[2] := S[0];
        end;
      3:
        begin
          P[0] := S[0];
          P[1] := S[1];
          P[2] := S[2];
        end;
    else
      { Inks. Adobe writes how much paper is left instead. }
      for K := 0 to 2 do
        if HasAdobe then
          P[K] := (S[K] * S[3] + 127) div 255
        else
          P[K] := ((255 - S[K]) * (255 - S[3]) + 127) div 255;
    end;
    P[3] := 255;
    Inc(P, 4);
    Inc(S, Channels);
  end;
end;

function WriteJpeg(const B: TBitmapData; Quality: Integer; const Icc, Exif: TBytes): TBytes;
var
  Plain, Extra: TBytes;
  At, Count, I, First, Size: Integer;

  procedure PutPart(Mark: Integer; const Name: string; const Data: TBytes; From, Size: Integer);
  var
    Start: Integer;
  begin
    Start := Length(Extra);
    SetLength(Extra, Start + 4 + Length(Name) + Size);
    Extra[Start] := $FF;
    Extra[Start + 1] := Mark;
    Extra[Start + 2] := (Length(Name) + Size + 2) shr 8;
    Extra[Start + 3] := (Length(Name) + Size + 2) and $FF;
    Move(Name[1], Extra[Start + 4], Length(Name));
    Move(Data[From], Extra[Start + 4 + Length(Name)], Size);
  end;

begin
  if (B.Width > 65535) or (B.Height > 65535) then
    raise EImageError.Create(ieEncodeFailed, 'no side of a JPEG picture can be longer than 65535');
  Plain := EncodeJpeg(PRgba(B.Px), B.Width, B.Height, EnsureRange(Quality, 1, 100), True);
  Extra := nil;
  { One place holds no more than 64 KB. }
  if (Exif <> nil) and (Length(Exif) <= 65535 - 8) then
    PutPart($E1, ExifMark, Exif, 0, Length(Exif));
  Count := (Length(Icc) + 65518) div 65519;
  if Count <= 255 then
    for I := 0 to Count - 1 do
      PutPart($E2, IccMark + Chr(I + 1) + Chr(Count), Icc, I * 65519,
        Min(65519, Length(Icc) - I * 65519));
  if Extra = nil then Exit(Plain);
  { After the start and the part that names the format }
  First := 2;
  if Plain[3] = $E0 then
    First := 4 + Plain[4] shl 8 + Plain[5];
  Size := Length(Plain);
  SetLength(Result, Size + Length(Extra));
  At := First;
  Move(Plain[0], Result[0], First);
  Move(Extra[0], Result[At], Length(Extra));
  Inc(At, Length(Extra));
  Move(Plain[First], Result[At], Size - First);
end;

{ GIF }

{ The next blocks as one. At is after them then. }
function ReadBlocks(const Data: TBytes; var At: Integer): TBytes;
var
  Size, Used: Integer;
begin
  SetLength(Result, Length(Data) - Min(At, Length(Data)));
  Used := 0;
  while (At < Length(Data)) and (Data[At] > 0) do
  begin
    Size := Min(Data[At], Length(Data) - At - 1);
    if Size > 0 then
      Move(Data[At + 1], Result[Used], Size);
    Inc(Used, Size);
    Inc(At, Size + 1);
  end;
  Inc(At);
  SetLength(Result, Used);
end;

procedure SkipBlocks(const Data: TBytes; var At: Integer);
begin
  while (At < Length(Data)) and (Data[At] > 0) do
    Inc(At, Data[At] + 1);
  Inc(At);
end;

{ The numbers of the colors. The bytes start with the lowest bit. }
function UnpackGif(const Data: TBytes; FirstBits, Count: Integer): TBytes;
var
  Before: array[0..4095] of Word;
  Last: array[0..4095] of Byte;
  Stack: array[0..4096] of Byte;
  At, Used, Bits, Buffer, Held, Clear, Next, Code, Old, C, N, First: Integer;
begin
  Result := nil;
  SetLength(Result, Count);
  if not (FirstBits in [1..8]) then Damaged('the points of the picture are damaged');
  Clear := 1 shl FirstBits;
  for C := 0 to Clear - 1 do
    Last[C] := C;
  Bits := FirstBits + 1;
  Next := Clear + 2;
  Old := -1;
  First := 0;
  Buffer := 0;
  Held := 0;
  At := 0;
  Used := 0;
  while Used < Count do
  begin
    while Held < Bits do
    begin
      { What is missing stays as it is. }
      if At > High(Data) then Exit;
      Buffer := Buffer or Data[At] shl Held;
      Inc(At);
      Inc(Held, 8);
    end;
    Code := Buffer and (1 shl Bits - 1);
    Buffer := Buffer shr Bits;
    Dec(Held, Bits);
    if Code = Clear then
    begin
      Bits := FirstBits + 1;
      Next := Clear + 2;
      Old := -1;
      Continue;
    end;
    if Code = Clear + 1 then Exit;
    if (Code > Next) or (Old < 0) and (Code >= Clear) or (Code = Next) and (Old < 0) then
      Damaged('the points of the picture are damaged');
    N := 0;
    C := Code;
    if Code = Next then
    begin
      Stack[0] := First;
      N := 1;
      C := Old;
    end;
    while C >= Clear do
    begin
      Stack[N] := Last[C];
      Inc(N);
      C := Before[C];
    end;
    First := C;
    Stack[N] := C;
    if (Old >= 0) and (Next < 4096) then
    begin
      Before[Next] := Old;
      Last[Next] := First;
      Inc(Next);
      if (Next = 1 shl Bits) and (Bits < 12) then
        Inc(Bits);
    end;
    while (N >= 0) and (Used < Count) do
    begin
      Result[Used] := Stack[N];
      Inc(Used);
      Dec(N);
    end;
    Old := Code;
  end;
end;

function ReadGif(const Data: TBytes; var Source: TImageSource): TBitmapData;
var
  At, W, H, Flags, Clear, Frames, Colors, FirstBits, X0, Y0, FW, FH, X, Y, Row, V, Pass: Integer;
  Shared, Palette, Points: TBytes;
  P: PByte;
const
  Starts: array[0..3] of Integer = (0, 4, 2, 1);
  Steps: array[0..3] of Integer = (8, 8, 4, 2);
begin
  W := Little(Data, 6, 2);
  H := Little(Data, 8, 2);
  CheckSize(W, H);
  Result := NewBitmap(W, H);
  Flags := Big(Data, 10, 1);
  At := 13;
  if Flags and $80 <> 0 then
  begin
    Colors := 2 shl (Flags and 7);
    Shared := Copy(Data, At, Colors * 3);
    Inc(At, Colors * 3);
  end;
  Clear := -1;
  Frames := 0;
  while (At < Length(Data)) and (Data[At] <> $3B) do
    if Data[At] = $21 then
    begin
      if (Frames = 0) and (Big(Data, At + 1, 1) = $F9) then
      begin
        Clear := -1;
        if Big(Data, At + 3, 1) and 1 = 1 then
          Clear := Big(Data, At + 6, 1);
      end;
      Inc(At, 2);
      SkipBlocks(Data, At);
    end
    else if Data[At] = $2C then
    begin
      Inc(Frames);
      if Frames > 1 then
      begin
        Source.IsAnimated := True;
        Exit;
      end;
      X0 := Little(Data, At + 1, 2);
      Y0 := Little(Data, At + 3, 2);
      FW := Little(Data, At + 5, 2);
      FH := Little(Data, At + 7, 2);
      Flags := Big(Data, At + 9, 1);
      Inc(At, 10);
      Palette := Shared;
      if Flags and $80 <> 0 then
      begin
        Colors := 2 shl (Flags and 7);
        Palette := Copy(Data, At, Colors * 3);
        Inc(At, Colors * 3);
      end;
      FirstBits := Big(Data, At, 1);
      Inc(At);
      CheckSize(FW, FH);
      Points := UnpackGif(ReadBlocks(Data, At), FirstBits, FW * FH);
      Row := 0;
      Pass := 0;
      for Y := 0 to FH - 1 do
      begin
        if Flags and $40 <> 0 then
        begin
          if Y > 0 then
            Inc(Row, Steps[Pass]);
          while (Row >= FH) and (Pass < 3) do
          begin
            Inc(Pass);
            Row := Starts[Pass];
          end;
        end
        else
          Row := Y;
        if (Row >= FH) or (Y0 + Row >= H) then Continue;
        P := Result.Row(Y0 + Row) + X0 * 4;
        for X := 0 to Min(FW, W - X0) - 1 do
        begin
          V := Points[Y * FW + X];
          if (V <> Clear) and (V * 3 + 2 <= High(Palette)) then
          begin
            P[0] := Palette[V * 3];
            P[1] := Palette[V * 3 + 1];
            P[2] := Palette[V * 3 + 2];
            P[3] := 255;
          end;
          Inc(P, 4);
        end;
      end;
    end
    else
      Break;
  if Frames = 0 then Damaged('there is no picture in it');
end;

{ BMP }

function ReadBmp(const Data: TBytes): TBitmapData;
var
  Head, W, H, Bits, Packing, From, Colors, ColorSize, ColorsAt, RowSize, X, Y, V, I, Count: Integer;
  IsDown: Boolean;
  Masks: array[0..3] of LongWord;
  Value: LongWord;
  P: PByte;

  { The part of a value under a mask, from 0 to 255 }
  function Part(Value, Mask: LongWord): Byte;
  var
    Low, Most: LongWord;
  begin
    if Mask = 0 then Exit(0);
    Low := BsfDWord(Mask);
    Most := Mask shr Low;
    Result := (QWord((Value and Mask) shr Low) * 255 + Most div 2) div Most;
  end;

  procedure PutColor(X, Y, Index: Integer);
  begin
    if (X >= W) or (Y >= H) or (Index >= Colors) then Exit;
    P := Result.Row(Y) + X * 4;
    P[0] := Data[ColorsAt + Index * ColorSize + 2];
    P[1] := Data[ColorsAt + Index * ColorSize + 1];
    P[2] := Data[ColorsAt + Index * ColorSize];
    P[3] := 255;
  end;

  function RowOf(Y: Integer): Integer;
  begin
    if IsDown then
      Result := Y
    else
      Result := H - 1 - Y;
  end;

  { Runs of the same color }
  procedure ReadRuns;
  var
    At, X, Y, N, I, Second: Integer;

    function Index(I: Integer): Integer;
    begin
      if Bits = 8 then
        Result := Big(Data, At + I, 1)
      else if Odd(I) then
        Result := Big(Data, At + I div 2, 1) and 15
      else
        Result := Big(Data, At + I div 2, 1) shr 4;
    end;

  begin
    if From < 14 then Damaged('its start is wrong');
    { The runs may leave points out. Those are black. }
    FillDWord(Result.Px[0], W * H, NtoBE(LongWord($FF)));
    At := From;
    X := 0;
    Y := 0;
    while (At + 1 < Length(Data)) and (Y < H) do
    begin
      N := Data[At];
      Second := Data[At + 1];
      Inc(At, 2);
      if N > 0 then
      begin
        for I := 0 to N - 1 do
          if Bits = 8 then
            PutColor(X + I, RowOf(Y), Second)
          else if Odd(I) then
            PutColor(X + I, RowOf(Y), Second and 15)
          else
            PutColor(X + I, RowOf(Y), Second shr 4);
        Inc(X, N);
      end
      else
        case Second of
          0:
            begin
              X := 0;
              Inc(Y);
            end;
          1: Exit;
          2:
            begin
              Inc(X, Big(Data, At, 1));
              Inc(Y, Big(Data, At + 1, 1));
              Inc(At, 2);
            end;
        else
          for I := 0 to Second - 1 do
            PutColor(X + I, RowOf(Y), Index(I));
          Inc(X, Second);
          if Bits = 8 then
            I := Second
          else
            I := (Second + 1) div 2;
          Inc(At, I + I and 1);
        end;
    end;
  end;

begin
  From := Little(Data, 10, 4);
  Head := Little(Data, 14, 4);
  if (Head <> 12) and (Head < 40) then Damaged('its start is wrong');
  Packing := 0;
  Colors := 0;
  ColorSize := 4;
  IsDown := False;
  if Head = 12 then
  begin
    W := Little(Data, 18, 2);
    H := Little(Data, 20, 2);
    Bits := Little(Data, 24, 2);
    ColorSize := 3;
  end
  else
  begin
    W := Integer(Little(Data, 18, 4));
    H := Integer(Little(Data, 22, 4));
    IsDown := H < 0;
    H := Abs(H);
    Bits := Little(Data, 28, 2);
    Packing := Little(Data, 30, 4);
    Colors := Little(Data, 46, 4);
  end;
  CheckSize(W, H);
  if not (Bits in [1, 4, 8, 16, 24, 32]) or not (Packing in [0, 1, 2, 3, 6]) or
    (Packing = 1) and (Bits <> 8) or (Packing = 2) and (Bits <> 4) or
    (Packing in [3, 6]) and not (Bits in [16, 32]) then
    raise EImageError.Create(ieUnsupportedFormat, 'this kind of BMP file cannot be read');
  FillChar(Masks, SizeOf(Masks), 0);
  if Bits = 16 then
  begin
    Masks[0] := $7C00;
    Masks[1] := $3E0;
    Masks[2] := $1F;
  end
  else
  begin
    Masks[0] := $FF0000;
    Masks[1] := $FF00;
    Masks[2] := $FF;
  end;
  if Packing in [3, 6] then
    for I := 0 to 2 + Ord((Packing = 6) or (Head >= 56)) do
      Masks[I] := Little(Data, 54 + I * 4, 4);
  Result := NewBitmap(W, H);
  ColorsAt := 14 + Head;
  if Bits <= 8 then
  begin
    if (Colors <= 0) or (Colors > 1 shl Bits) then
      Colors := 1 shl Bits;
    Colors := Max(Min(Colors, (Length(Data) - ColorsAt) div ColorSize), 0);
  end;
  if Packing in [1, 2] then
  begin
    ReadRuns;
    Exit;
  end;
  RowSize := (W * Int64(Bits) + 31) div 32 * 4;
  Count := Bits div 8;
  if (From < 14) or (From + (Int64(H) - 1) * RowSize + (W * Int64(Bits) + 7) div 8 >
    Length(Data)) then
    Damaged('the file ends too early');
  for Y := 0 to H - 1 do
  begin
    I := From + Y * RowSize;
    if Bits <= 8 then
    begin
      for X := 0 to W - 1 do
      begin
        V := Data[I + X * Bits shr 3] shr (8 - Bits - X * Bits and 7) and (1 shl Bits - 1);
        PutColor(X, RowOf(Y), V);
      end;
      Continue;
    end;
    P := Result.Row(RowOf(Y));
    for X := 0 to W - 1 do
    begin
      if Bits = 24 then
      begin
        P[0] := Data[I + 2];
        P[1] := Data[I + 1];
        P[2] := Data[I];
        P[3] := 255;
      end
      else
      begin
        Value := Little(Data, I, Count);
        P[0] := Part(Value, Masks[0]);
        P[1] := Part(Value, Masks[1]);
        P[2] := Part(Value, Masks[2]);
        if Masks[3] = 0 then
          P[3] := 255
        else
          P[3] := Part(Value, Masks[3]);
      end;
      Inc(I, Count);
      Inc(P, 4);
    end;
  end;
end;

function ImageFormatOfFile(const FileName: string): TImageFormat;
var
  Extension: string;
begin
  Extension := LowerCase(ExtractFileExt(FileName));
  Result := ifNone;
  if EndsText('.drawio.png', FileName) or EndsText('.excalidraw.png', FileName) then Exit;
  if Extension = '.png' then
    Result := ifPng
  else if (Extension = '.jpg') or (Extension = '.jpeg') or (Extension = '.jfif') then
    Result := ifJpeg
  else if Extension = '.webp' then
    Result := ifWebp
  else if Extension = '.gif' then
    Result := ifGif
  else if Extension = '.bmp' then
    Result := ifBmp;
end;

{ All of them }

function DecodeImage(const Data: TBytes; out Source: TImageSource): TBitmapData;
var
  Web: TWebpFile;
begin
  Source.Format := FormatOf(Data);
  Source.IsAnimated := False;
  Source.IsDeep := False;
  Source.Icc := nil;
  Source.Exif := nil;
  try
    case Source.Format of
      ifPng: Result := ReadPng(Data, Source);
      ifJpeg: Result := ReadJpeg(Data, Source);
      ifGif: Result := ReadGif(Data, Source);
      ifBmp: Result := ReadBmp(Data);
      ifWebp:
        begin
          Web := DecodeWebp(Data);
          CheckSize(Web.Width, Web.Height);
          Result := BitmapFrom(Web.Width, Web.Height, Web.Pixels);
          Source.IsAnimated := Web.IsAnimated;
          Source.Icc := Web.Icc;
          Source.Exif := Web.Exif;
          if HasText(Source.Exif, 0, ExifMark) then
            Source.Exif := Copy(Source.Exif, 6);
        end;
    else
      raise EImageError.Create(ieUnsupportedFormat, 'not a PNG, JPEG, WebP, GIF or BMP file');
    end;
  except
    on E: EWebp do
      raise EImageError.Create(ieDamaged, E.Message);
    on E: EOutOfMemory do
      raise EImageError.Create(ieOutOfMemory, 'not enough memory for a picture of this size');
  end;
  if Source.Exif <> nil then
  begin
    MakeUpright(Result, TakeOrientation(Source.Exif));
    DropThumbnails(Source.Exif);
  end;
end;

function EncodeImage(const B: TBitmapData; Format: TImageFormat; Quality: Integer;
  const Source: TImageSource; KeepsMetadata: Boolean): TBytes;
var
  Exif: TBytes;
  IsOpaque: Boolean;
  White: TBitmapData;
  P, Stop: PByte;
  C: Integer;
begin
  Exif := nil;
  if KeepsMetadata then
    Exif := Source.Exif;
  IsOpaque := B.IsOpaque;
  case Format of
    ifPng: Result := WritePng(B, not IsOpaque, Source.Icc, Exif);
    ifWebp:
      try
        Result := EncodeWebp(B.Px, B.Width, B.Height, not IsOpaque, Source.Icc, Exif);
      except
        on E: EWebp do
          raise EImageError.Create(ieEncodeFailed, E.Message);
      end;
    ifJpeg:
      begin
        White := B;
        if not IsOpaque then
        begin
          { JPEG has no opaqueness: what is clear becomes white. }
          White.Own;
          P := White.Row(0);
          Stop := P + Length(White.Px);
          while P < Stop do
          begin
            if P[3] < 255 then
            begin
              for C := 0 to 2 do
                P[C] := (P[C] * P[3] + 255 * (255 - P[3]) + 127) div 255;
              P[3] := 255;
            end;
            Inc(P, 4);
          end;
        end;
        Result := WriteJpeg(White, Quality, Source.Icc, Exif);
      end;
  else
    raise EImageError.Create(ieUnsupportedFormat, 'pictures are saved as PNG, JPEG or WebP');
  end;
end;

function EncodeWithin(const B: TBitmapData; Format: TImageFormat; MaxBytes: Integer;
  const Source: TImageSource; KeepsMetadata: Boolean): TFittedImage;
const
  { What a JPEG gets when there is room for it }
  Best = 92;
  { Below this its blocks show. A smaller picture looks better than a rougher one. }
  Lowest = 70;
var
  Fixed, Low, W, H: Integer;
  Scale: Double;
  Small: TBitmapData;
  Large, Rough: TBytes;

  procedure CannotFit;
  begin
    raise EImageError.Create(ieCannotFit, SysUtils.Format(
      'the picture cannot be made as small as %d bytes', [MaxBytes]));
  end;

  function Encode(Quality: Integer): TBytes;
  begin
    Result := EncodeImage(Small, Format, Quality, Source, KeepsMetadata);
  end;

  { The best file that fits, between a rough one that does and a good one that does not }
  function Between(Fitting: TBytes; TooBig: Integer): TBytes;
  var
    Low, High, Quality: Integer;
    Share: Double;
    Data: TBytes;
  begin
    Low := Lowest;
    High := Best;
    while (High - Low > 1) and (Length(Fitting) < MaxBytes * 0.95) do
    begin
      { Sizes grow about evenly with the quality on a logarithmic scale. }
      Share := (Ln(MaxBytes) - Ln(Length(Fitting))) / (Ln(TooBig) - Ln(Length(Fitting)));
      Quality := EnsureRange(Low + Trunc((High - Low) * Share), Low + 1, High - 1);
      Data := Encode(Quality);
      if Length(Data) <= MaxBytes then
      begin
        Low := Quality;
        Fitting := Data;
      end
      else
      begin
        High := Quality;
        TooBig := Length(Data);
      end;
    end;
    Result := Fitting;
  end;

begin
  Small := NewBitmap(1, 1);
  { The profile and the camera data take the same room at any size. }
  Fixed := Length(Encode(Lowest));
  if Fixed > MaxBytes then
    CannotFit;
  Scale := 1;
  Small := B;
  repeat
    Result.Width := Small.Width;
    Result.Height := Small.Height;
    Large := Encode(Best);
    Result.Data := Large;
    if Length(Large) <= MaxBytes then Exit;
    Low := Length(Large);
    if Format = ifJpeg then
    begin
      Rough := Encode(Lowest);
      Low := Length(Rough);
      if Low <= MaxBytes then
      begin
        Result.Data := Between(Rough, Length(Large));
        Exit;
      end;
    end;
    { A little under the limit, because smaller pictures have more in each point }
    Scale := Scale * Sqrt((MaxBytes - Fixed) / (Low - Fixed)) * 0.97;
    W := Max(RoundAway(B.Width * Scale), 1);
    H := Max(RoundAway(B.Height * Scale), 1);
    if Max(W, H) < 32 then
      CannotFit;
    Small := Resized(B, W, H);
  until False;
end;

end.
