{ The pictures of PDF files: from their filters and color spaces to points, and those in the size
  in which they are drawn. }
unit Office.Pdf.Images;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Office.Pdf.Objects, Office.Pdf.Raster, Office.Pdf.Colors;

type
  TPdfPicture = class
  public
    Width, Height: Integer;
    { Either one byte for each point, which are gray or say how much is covered, or colors }
    Gray: TBytes;
    Colors: TRgbaArray;
    { It only says where the color of the page goes. }
    IsStencil: Boolean;
    { The file asks for even changes between its points. }
    IsSmooth: Boolean;
    { How opaque the points are, in a size of its own. Nil when all of them are. }
    Mask: TPdfPicture;
    destructor Destroy; override;
    { The point as an opaque color }
    function Point(X, Y: Integer): TRgba;
  end;

  { A picture in a rectangle of points, or any other place }
  TPicturePaint = class(TPdfPaint)
  private
    FLeft, FTop, FWidth, FHeight: Integer;
    FPixels: TRgbaArray;
    FIsTurned: Boolean;
    FMatrix, FBack: TPdfMatrix;
  public
    { M leads from the square of the size 1 to the points of the surface. Area has the points that
      can be seen. Color is for stencils. }
    constructor Create(Picture: TPdfPicture; const M: TPdfMatrix; const Area: TPdfClip;
      Color: TRgba);
    { The place that is painted }
    function Place: TPdfPath;
    procedure Row(X, Y, Count: Integer; Dest: PRgba); override;
  end;

{ Nil when it cannot be read. Reduce is how many times smaller it may be read, for pictures that
  are only shown small. }
function LoadPicture(Stream, Resources: TPdfObj; Reduce: Integer = 1): TPdfPicture;
{ The points of a JPEG file with 1, 3 or 4 components. Transform is -1 when the file says itself
  whether the colors are light and two differences. }
function DecodeJpeg(const Data: TBytes; Transform, Reduce: Integer; out Width, Height,
  Components: Integer): TBytes;
{ The size of a JPEG file without its points }
function JpegSize(const Data: TBytes; out Width, Height, Components: Integer): Boolean;
{ From points without colors that are multiplied. IsFine keeps the colors of every point, not only
  of every second one. }
function EncodeJpeg(const Pixels: TRgbaArray; Width, Height, Quality: Integer): TBytes; overload;
function EncodeJpeg(Pixels: PRgba; Width, Height, Quality: Integer; IsFine: Boolean): TBytes;
  overload;

{ Smaller or larger, with the whole area of each point. Channels is 1 or 4. The part of the result
  from X1 and Y1 up to X2 and Y2 is made. }
function Resample(Source: PByte; Channels, W, H, NewW, NewH, X1, Y1, X2, Y2: Integer;
  IsSmooth: Boolean = False): TBytes;

implementation

uses
  Math, jdmarker, jmorecfg, jpeglib, jerror, jdapimin, jdapistd, jcapimin, jcapistd, jcparam, jdeferr,
  Office.Pdf.Fax, Office.Pdf.Jbig, Office.Pdf.Jpx;

{$R-}{$Q-}

{ JPEG }

type
  TMemorySource = record
    Pub: jpeg_source_mgr;
    Data: PByte;
    Size: Integer;
  end;
  PMemorySource = ^TMemorySource;

  TMemoryDest = record
    Pub: jpeg_destination_mgr;
    Stream: TMemoryStream;
    Buffer: array[0..16383] of Byte;
  end;
  PMemoryDest = ^TMemoryDest;

const
  EndMark: array[0..1] of JOCTET = ($FF, JPEG_EOI);

procedure FailJpeg(cinfo: j_common_ptr);
begin
  raise Exception.Create('The JPEG picture is broken.');
end;

procedure KeepQuiet(cinfo: j_common_ptr; msg_level: int);
begin
end;

procedure SayNothing(cinfo: j_common_ptr);
begin
end;

procedure FormatNothing(cinfo: j_common_ptr; var buffer: string);
begin
  buffer := '';
end;

procedure ResetNothing(cinfo: j_common_ptr);
begin
end;

procedure SetErrors(var Err: jpeg_error_mgr);
begin
  FillChar(Err, SizeOf(Err), 0);
  jpeg_std_error(Err);
  Err.error_exit := @FailJpeg;
  Err.emit_message := @KeepQuiet;
  Err.output_message := @SayNothing;
  Err.format_message := @FormatNothing;
  Err.reset_error_mgr := @ResetNothing;
end;

procedure StartSource(cinfo: j_decompress_ptr);
begin
end;

{ At the end of the data all that is missing stays gray. }
function FillSource(cinfo: j_decompress_ptr): boolean;
begin
  cinfo^.src^.next_input_byte := @EndMark;
  cinfo^.src^.bytes_in_buffer := 2;
  Result := True;
end;

procedure SkipSource(cinfo: j_decompress_ptr; num_bytes: long);
begin
  if num_bytes <= 0 then Exit;
  if num_bytes >= long(cinfo^.src^.bytes_in_buffer) then
    FillSource(cinfo)
  else
  begin
    Inc(cinfo^.src^.next_input_byte, num_bytes);
    Dec(cinfo^.src^.bytes_in_buffer, num_bytes);
  end;
end;

procedure EndSource(cinfo: j_decompress_ptr);
begin
end;

procedure SetSource(var Info: jpeg_decompress_struct; var Source: TMemorySource;
  const Data: TBytes);
begin
  FillChar(Source, SizeOf(Source), 0);
  Source.Pub.init_source := @StartSource;
  Source.Pub.fill_input_buffer := @FillSource;
  Source.Pub.skip_input_data := @SkipSource;
  Source.Pub.resync_to_restart := @jpeg_resync_to_restart;
  Source.Pub.term_source := @EndSource;
  Source.Pub.next_input_byte := JOCTETPTR(@Data[0]);
  Source.Pub.bytes_in_buffer := Length(Data);
  Info.src := @Source.Pub;
end;

function JpegSize(const Data: TBytes; out Width, Height, Components: Integer): Boolean;
var
  At, Mark, Size: Integer;
begin
  Result := False;
  Width := 0;
  Height := 0;
  Components := 0;
  At := 2;
  while At + 9 < Length(Data) do
  begin
    if Data[At] <> $FF then
    begin
      Inc(At);
      Continue;
    end;
    Mark := Data[At + 1];
    if (Mark = $FF) or (Mark = 0) or (Mark in [$D0..$D8]) or (Mark = 1) then
    begin
      Inc(At, 1 + Ord(Mark <> $FF));
      Continue;
    end;
    if (Mark in [$C0..$CF]) and not (Mark in [$C4, $C8, $CC]) then
    begin
      Height := Data[At + 5] shl 8 or Data[At + 6];
      Width := Data[At + 7] shl 8 or Data[At + 8];
      Components := Data[At + 9];
      Exit(True);
    end;
    Size := Data[At + 2] shl 8 or Data[At + 3];
    Inc(At, 2 + Size);
  end;
end;

function DecodeJpeg(const Data: TBytes; Transform, Reduce: Integer; out Width, Height,
  Components: Integer): TBytes;
var
  Info: jpeg_decompress_struct;
  Err: jpeg_error_mgr;
  Source: TMemorySource;
  Rows: array[0..0] of JSAMPROW;
  RowSize, First: Integer;
  Bytes: TBytes;
begin
  Result := nil;
  Width := 0;
  Height := 0;
  Components := 0;
  { Some files have other bytes in front. }
  First := 0;
  while (First + 3 < Length(Data)) and not ((Data[First] = $FF) and (Data[First + 1] = $D8)) do
    Inc(First);
  if First + 4 >= Length(Data) then Exit;
  Bytes := Data;
  if First > 0 then
    Bytes := Copy(Data, First, Length(Data) - First);
  FillChar(Info, SizeOf(Info), 0);
  SetErrors(Err);
  Info.err := @Err;
  jpeg_create_decompress(@Info);
  try
    try
      SetSource(Info, Source, Bytes);
      if jpeg_read_header(@Info, True) <> JPEG_HEADER_OK then Exit;
      if (Info.num_components = 3) then
      begin
        if (Transform >= 0) and not Info.saw_Adobe_marker then
          if Transform = 0 then
            Info.jpeg_color_space := JCS_RGB
          else
            Info.jpeg_color_space := JCS_YCbCr;
        Info.out_color_space := JCS_RGB;
      end
      else if Info.num_components = 4 then
      begin
        if (Transform >= 0) and not Info.saw_Adobe_marker then
          if Transform = 0 then
            Info.jpeg_color_space := JCS_CMYK
          else
            Info.jpeg_color_space := JCS_YCCK;
        Info.out_color_space := JCS_CMYK;
      end;
      Info.scale_num := 1;
      Info.scale_denom := 1;
      if Reduce >= 8 then
        Info.scale_denom := 8
      else if Reduce >= 4 then
        Info.scale_denom := 4
      else if Reduce >= 2 then
        Info.scale_denom := 2;
      jpeg_start_decompress(@Info);
      Width := Info.output_width;
      Height := Info.output_height;
      Components := Info.output_components;
      if Int64(Width) * Height * Components > MaxInt div 2 then
      begin
        Width := 0;
        Exit;
      end;
      RowSize := Width * Components;
      SetLength(Result, RowSize * Height);
      while Info.output_scanline < Info.output_height do
      begin
        Rows[0] := JSAMPROW(@Result[Integer(Info.output_scanline) * RowSize]);
        jpeg_read_scanlines(@Info, @Rows, 1);
      end;
    except
      { What came before the broken place stays. }
      on E: Exception do ;
    end;
  finally
    jpeg_destroy_decompress(@Info);
  end;
end;

procedure StartDest(cinfo: j_compress_ptr);
var
  D: PMemoryDest;
begin
  D := PMemoryDest(cinfo^.dest);
  D.Pub.next_output_byte := @D.Buffer;
  D.Pub.free_in_buffer := SizeOf(D.Buffer);
end;

function FlushDest(cinfo: j_compress_ptr): boolean;
var
  D: PMemoryDest;
begin
  D := PMemoryDest(cinfo^.dest);
  D.Stream.WriteBuffer(D.Buffer, SizeOf(D.Buffer));
  StartDest(cinfo);
  Result := True;
end;

procedure EndDest(cinfo: j_compress_ptr);
var
  D: PMemoryDest;
begin
  D := PMemoryDest(cinfo^.dest);
  D.Stream.WriteBuffer(D.Buffer, SizeOf(D.Buffer) - Integer(D.Pub.free_in_buffer));
end;

function EncodeJpeg(const Pixels: TRgbaArray; Width, Height, Quality: Integer): TBytes;
begin
  Result := EncodeJpeg(PRgba(Pixels), Width, Height, Quality, False);
end;

function EncodeJpeg(Pixels: PRgba; Width, Height, Quality: Integer; IsFine: Boolean): TBytes;
var
  Info: jpeg_compress_struct;
  Err: jpeg_error_mgr;
  Dest: TMemoryDest;
  Row: TBytes;
  Rows: array[0..0] of JSAMPROW;
  X, Y: Integer;
  C: TRgba;
begin
  Result := nil;
  FillChar(Info, SizeOf(Info), 0);
  SetErrors(Err);
  Info.err := @Err;
  Dest.Stream := TMemoryStream.Create;
  jpeg_create_compress(@Info);
  try
    Dest.Pub.init_destination := @StartDest;
    Dest.Pub.empty_output_buffer := @FlushDest;
    Dest.Pub.term_destination := @EndDest;
    Info.dest := @Dest.Pub;
    Info.image_width := Width;
    Info.image_height := Height;
    Info.input_components := 3;
    Info.in_color_space := JCS_RGB;
    jpeg_set_defaults(@Info);
    jpeg_set_quality(@Info, Quality, True);
    if IsFine then
    begin
      Info.comp_info^[0].h_samp_factor := 1;
      Info.comp_info^[0].v_samp_factor := 1;
    end;
    jpeg_start_compress(@Info, True);
    SetLength(Row, Width * 3);
    Rows[0] := JSAMPROW(@Row[0]);
    for Y := 0 to Height - 1 do
    begin
      for X := 0 to Width - 1 do
      begin
        C := Pixels^;
        Inc(Pixels);
        Row[3 * X] := C and $FF;
        Row[3 * X + 1] := (C shr 8) and $FF;
        Row[3 * X + 2] := (C shr 16) and $FF;
      end;
      jpeg_write_scanlines(@Info, @Rows, 1);
    end;
    jpeg_finish_compress(@Info);
    SetLength(Result, Dest.Stream.Size);
    Move(Dest.Stream.Memory^, Result[0], Length(Result));
  finally
    jpeg_destroy_compress(@Info);
    Dest.Stream.Free;
  end;
end;

{ TPdfPicture }

destructor TPdfPicture.Destroy;
begin
  Mask.Free;
  inherited;
end;

function TPdfPicture.Point(X, Y: Integer): TRgba;
begin
  if Gray <> nil then
    Result := $FF000000 or LongWord(Gray[Y * Width + X]) * $010101
  else
    Result := Colors[Y * Width + X];
end;

{ One bit for each point as bytes }
procedure SpreadBits(const Data: TBytes; Width, Height: Integer; Zero, One: Byte;
  var Dest: TBytes);
var
  X, Y, RowSize, At: Integer;
  B: Byte;
  P: PByte;
begin
  RowSize := (Width + 7) div 8;
  SetLength(Dest, Width * Height);
  for Y := 0 to Height - 1 do
  begin
    P := @Dest[Y * Width];
    At := Y * RowSize;
    B := 0;
    for X := 0 to Width - 1 do
    begin
      if X and 7 = 0 then
      begin
        { What is missing stays as if it were 0. }
        if At < Length(Data) then
          B := Data[At]
        else
          B := 0;
        Inc(At);
      end;
      if B and $80 <> 0 then
        P^ := One
      else
        P^ := Zero;
      B := Byte(B shl 1);
      Inc(P);
    end;
  end;
end;

function LoadOne(Stream, Resources: TPdfObj; Reduce, Depth: Integer): TPdfPicture;
var
  Files: TPdfFile;
  Data, Globals: TBytes;
  Filter: string;
  Parms, Dec, Key: TPdfObj;
  W, H, Bits, N, X, Y, I, V, At, BitAt, RowSize, JW, JH, JN, Shift: Integer;
  Space: TPdfColorSpace;
  Setup: TFaxSetup;
  Jpx: TJpxPicture;
  Low, High_: array[0..MaxInks - 1] of Double;
  Inks: TInks;
  Table: array[0..255] of TRgba;
  Values: array[0..MaxInks - 1] of Integer;
  Ranges: array[0..2 * MaxInks - 1] of Integer;
  HasKey, IsSame, IsGray, IsPlain, IsKeyed: Boolean;
  C: TRgba;
  P: PByte;
  D: PRgba;
  Before: Int64;
  Code: Int64;

  function DecodeOf(Index: Integer; Default_: Double): Double;
  begin
    if Dec.Count > Index then
      Result := Dec[Index].Num(Default_)
    else
      Result := Default_;
  end;

begin
  Result := nil;
  if Stream.Kind <> pkStream then Exit;
  Files := Stream.Owner;
  W := Stream.Get('Width', 'W').AsInt;
  H := Stream.Get('Height', 'H').AsInt;
  Bits := Stream.Get('BitsPerComponent', 'BPC').AsInt(8);
  Dec := Stream.Get('Decode', 'D');
  Data := Files.Decode(Stream, Filter, Parms);
  Space := nil;
  Result := TPdfPicture.Create;
  try
    Result.IsStencil := Stream.Get('ImageMask', 'IM').AsBool;
    Result.IsSmooth := Stream.Get('Interpolate', 'I').AsBool;
    if Result.IsStencil then
      Bits := 1;
    if (Filter <> 'JPXDecode') and ((W <= 0) or (H <= 0) or (Int64(W) * H > 400000000)) then
    begin
      FreeAndNil(Result);
      Exit;
    end;
    if not Stream.Get('ColorSpace', 'CS').IsNull then
      Space := LoadColorSpace(Stream.Get('ColorSpace', 'CS'), Resources);
    N := 1;
    if Space <> nil then
      N := Max(Space.Count, 1);
    if (Filter = 'CCITTFaxDecode') or (Filter = 'CCF') then
    begin
      Setup.K := Parms.Get('K').AsInt;
      Setup.Columns := Parms.Get('Columns').AsInt(1728);
      Setup.Rows := Parms.Get('Rows').AsInt;
      if Setup.Rows <= 0 then
        Setup.Rows := H;
      Setup.AlignsBytes := Parms.Get('EncodedByteAlign').AsBool;
      Setup.BlackIsOne := Parms.Get('BlackIs1').AsBool;
      Setup.EndsLines := Parms.Get('EndOfLine').AsBool;
      Data := FaxDecode(Data, Setup);
      { The rows of the data may be longer than those of the picture. }
      X := (Setup.Columns + 7) div 8;
      Y := (W + 7) div 8;
      if X > Y then
        for I := 1 to Min(H, Length(Data) div X) - 1 do
          Move(Data[I * X], Data[I * Y], Y);
      Bits := 1;
      { What is not there is white. }
      I := Length(Data);
      if I < Y * H then
      begin
        SetLength(Data, Y * H);
        if not Setup.BlackIsOne then
          FillChar(Data[I], Y * H - I, $FF);
      end;
    end
    else if Filter = 'JBIG2Decode' then
    begin
      Globals := nil;
      if Parms.Get('JBIG2Globals').Kind = pkStream then
        Globals := Files.Decode(Parms.Get('JBIG2Globals'));
      Data := JbigDecode(Data, Globals, W, H);
      for I := 0 to High(Data) do
        Data[I] := not Data[I];
      Bits := 1;
    end
    else if (Filter = 'DCTDecode') or (Filter = 'DCT') then
    begin
      Data := DecodeJpeg(Data, Parms.Get('ColorTransform').AsInt(-1), Reduce, JW, JH, JN);
      if JW = 0 then
      begin
        FreeAndNil(Result);
        Exit;
      end;
      W := JW;
      H := JH;
      Bits := 8;
      if (Space = nil) or (Space.Count <> JN) then
      begin
        FreeAndNil(Space);
        N := JN;
        case JN of
          1: Space := LoadColorSpace(Files.NewName('DeviceGray'), nil);
          4: Space := LoadColorSpace(Files.NewName('DeviceCMYK'), nil);
        else
          Space := LoadColorSpace(Files.NewName('DeviceRGB'), nil);
        end;
      end;
    end
    else if Filter = 'JPXDecode' then
    begin
      if not JpxDecode(Data, Jpx) then
      begin
        FreeAndNil(Result);
        Exit;
      end;
      W := Jpx.Width;
      H := Jpx.Height;
      Bits := 8;
      JN := Jpx.Components;
      if (Jpx.Alpha >= 0) and (Jpx.Alpha = JN - 1) and (JN > 1) then
        System.Dec(JN);
      if (Space = nil) or (Space.Count > Jpx.Components) then
      begin
        FreeAndNil(Space);
        if JN >= 4 then
          Space := LoadColorSpace(Files.NewName('DeviceCMYK'), nil)
        else if JN = 3 then
          Space := LoadColorSpace(Files.NewName('DeviceRGB'), nil)
        else
          Space := LoadColorSpace(Files.NewName('DeviceGray'), nil);
      end;
      N := Space.Count;
      if (Jpx.Alpha >= 0) and (Stream.Get('SMaskInData').AsInt > 0) then
      begin
        Result.Mask := TPdfPicture.Create;
        Result.Mask.Width := W;
        Result.Mask.Height := H;
        SetLength(Result.Mask.Gray, W * H);
        for I := 0 to W * H - 1 do
          Result.Mask.Gray[I] := Jpx.Data[I * Jpx.Components + Jpx.Alpha];
      end;
      if N <> Jpx.Components then
      begin
        { Only the components with colors }
        for I := 0 to W * H - 1 do
          for X := 0 to N - 1 do
            Jpx.Data[I * N + X] := Jpx.Data[I * Jpx.Components + X];
      end;
      Data := Jpx.Data;
    end;
    Result.Width := W;
    Result.Height := H;
    if Result.IsStencil then
    begin
      { 0 is what gets the color, when it is not turned round. }
      if DecodeOf(0, 0) >= 1 then
        SpreadBits(Data, W, H, 0, 255, Result.Gray)
      else
      begin
        I := Length(Data);
        X := (W + 7) div 8 * H;
        if (I < X) then
        begin
          SetLength(Data, X);
          FillChar(Data[I], X - I, $FF);
        end;
        SpreadBits(Data, W, H, 255, 0, Result.Gray);
      end;
      Exit;
    end;
    if Space = nil then
      Space := LoadColorSpace(Files.NewName('DeviceGray'), nil);
    if not (Bits in [1, 2, 4, 8, 16]) then
      Bits := 8;
    IsPlain := True;
    for I := 0 to N - 1 do
    begin
      Space.Span(I, Bits, Low[I], High_[I]);
      if Dec.Count >= 2 * N then
      begin
        if (Abs(DecodeOf(2 * I, Low[I]) - Low[I]) > 1E-4) or
          (Abs(DecodeOf(2 * I + 1, High_[I]) - High_[I]) > 1E-4) then
          IsPlain := False;
        Low[I] := DecodeOf(2 * I, Low[I]);
        High_[I] := DecodeOf(2 * I + 1, High_[I]);
      end;
    end;
    Key := Stream.Get('Mask');
    HasKey := (Key.Kind = pkArray) and (Key.Count >= 2 * N) and (Stream.Get('SMask').Kind <>
      pkStream);
    if HasKey then
    begin
      for I := 0 to 2 * N - 1 do
        Ranges[I] := Key[I].AsInt;
      FreeAndNil(Result.Mask);
      Result.Mask := TPdfPicture.Create;
      Result.Mask.Width := W;
      Result.Mask.Height := H;
      SetLength(Result.Mask.Gray, W * H);
      FillChar(Result.Mask.Gray[0], W * H, 255);
    end;
    RowSize := (Int64(W) * N * Bits + 7) div 8;
    I := Length(Data);
    if I < Int64(RowSize) * H then
    begin
      { Rows that are missing are not black but nothing. }
      SetLength(Data, Int64(RowSize) * H);
      FillChar(Data[I], Length(Data) - I, 0);
    end;
    FillChar(Inks, SizeOf(Inks), 0);
    if (N = 1) and (Bits <= 8) then
    begin
      IsGray := True;
      for V := 0 to 1 shl Bits - 1 do
      begin
        Inks[0] := Low[0] + V * (High_[0] - Low[0]) / (1 shl Bits - 1);
        Table[V] := Space.Color(Inks) or $FF000000;
        C := Table[V] and $FFFFFF;
        if C <> (C and $FF) * $010101 then
          IsGray := False;
      end;
      if IsGray then
      begin
        if (Bits = 1) and not HasKey then
        begin
          SpreadBits(Data, W, H, Table[0] and $FF, Table[1] and $FF, Result.Gray);
          Exit;
        end;
        if (Bits = 8) and not HasKey then
        begin
          IsSame := True;
          for V := 0 to 255 do
            if Integer(Table[V] and $FF) <> V then
              IsSame := False;
          if not IsSame then
            for I := 0 to High(Data) do
              Data[I] := Table[Data[I]] and $FF;
          Result.Gray := Data;
          Exit;
        end;
        SetLength(Result.Gray, W * H);
      end
      else
        SetLength(Result.Colors, W * H);
      for Y := 0 to H - 1 do
      begin
        At := Y * RowSize;
        Shift := 8 - Bits;
        for X := 0 to W - 1 do
        begin
          V := (Data[At] shr Shift) and (1 shl Bits - 1);
          System.Dec(Shift, Bits);
          if Shift < 0 then
          begin
            Shift := 8 - Bits;
            Inc(At);
          end;
          if HasKey and (V >= Ranges[0]) and (V <= Ranges[1]) then
            Result.Mask.Gray[Y * W + X] := 0;
          if IsGray then
            Result.Gray[Y * W + X] := Table[V] and $FF
          else
            Result.Colors[Y * W + X] := Table[V];
        end;
      end;
      Exit;
    end;
    SetLength(Result.Colors, W * H);
    if (N = 3) and (Bits = 8) and IsPlain and (Space.Kind = skRgb) and
      not HasKey then
    begin
      P := @Data[0];
      D := @Result.Colors[0];
      for I := 0 to W * H - 1 do
      begin
        D^ := $FF000000 or LongWord(P[0]) or LongWord(P[1]) shl 8 or LongWord(P[2]) shl 16;
        Inc(P, 3);
        Inc(D);
      end;
      Exit;
    end;
    C := 0;
    Before := -1;
    for Y := 0 to H - 1 do
    begin
      BitAt := 0;
      At := Y * RowSize;
      for X := 0 to W - 1 do
      begin
        Code := 0;
        for I := 0 to N - 1 do
        begin
          if Bits = 8 then
          begin
            V := Data[At];
            Inc(At);
          end
          else if Bits = 16 then
          begin
            V := Data[At] shl 8 or Data[At + 1];
            Inc(At, 2);
          end
          else
          begin
            V := (Data[At + BitAt shr 3] shr (8 - Bits - BitAt and 7)) and (1 shl Bits - 1);
            Inc(BitAt, Bits);
          end;
          Values[I] := V;
          Code := Code * 65599 + V;
        end;
        if HasKey then
        begin
          IsKeyed := True;
          for I := 0 to N - 1 do
            if (Values[I] < Ranges[2 * I]) or (Values[I] > Ranges[2 * I + 1]) then
              IsKeyed := False;
          if IsKeyed then
            Result.Mask.Gray[Y * W + X] := 0;
        end;
        { The same color as before is common. }
        if (Code <> Before) or (N > 4) then
        begin
          for I := 0 to N - 1 do
            Inks[I] := Low[I] + Values[I] * (High_[I] - Low[I]) / (1 shl Bits - 1);
          C := Space.Color(Inks) or $FF000000;
          Before := Code;
        end;
        Result.Colors[Y * W + X] := C;
      end;
    end;
  finally
    Space.Free;
  end;
end;

function LoadPicture(Stream, Resources: TPdfObj; Reduce: Integer): TPdfPicture;
var
  Mask: TPdfObj;
  I: Integer;
begin
  Result := LoadOne(Stream, Resources, Reduce, 0);
  if (Result = nil) or Result.IsStencil then Exit;
  Mask := Stream.Get('SMask');
  if Mask.Kind = pkStream then
  begin
    FreeAndNil(Result.Mask);
    Result.Mask := LoadOne(Mask, Resources, Reduce, 1);
    { Its colors say how much of the picture is seen. }
    if (Result.Mask <> nil) and (Result.Mask.Gray = nil) then
      FreeAndNil(Result.Mask);
  end
  else if Stream.Get('Mask').Kind = pkStream then
  begin
    Mask := Stream.Get('Mask');
    FreeAndNil(Result.Mask);
    Result.Mask := LoadOne(Mask, Resources, Reduce, 1);
    if (Result.Mask <> nil) and not Result.Mask.IsStencil then
      if Result.Mask.Gray <> nil then
      begin
        for I := 0 to High(Result.Mask.Gray) do
          Result.Mask.Gray[I] := 255 - Result.Mask.Gray[I];
      end
      else
        FreeAndNil(Result.Mask);
  end;
end;

type
  TPart = record
    First, Count, Weights: Integer;
  end;
  TParts = record
    Parts: array of TPart;
    Weights: array of Integer;
  end;

{ Which old points a new one is made of, with weights that make 65536 together }
function PartsOf(Old, New, From, Till: Integer; IsSmooth: Boolean): TParts;
var
  I, K, First, Last, N, Sum, Best: Integer;
  Scale, A, B, W: Double;
begin
  SetLength(Result.Parts, Till - From);
  Result.Weights := nil;
  N := 0;
  Scale := Old / New;
  for I := From to Till - 1 do
  begin
    if Scale <= 1 then
    begin
      { Between the middles of two }
      A := (I + 0.5) * Scale - 0.5;
      First := Floor(A);
      W := A - First;
      Last := First + 1;
      if First < 0 then
      begin
        First := 0;
        Last := 0;
      end;
      if Last > Old - 1 then
      begin
        Last := Old - 1;
        First := Min(First, Last);
      end;
      if not IsSmooth then
      begin
        First := EnsureRange(Trunc((I + 0.5) * Scale), 0, Old - 1);
        Last := First;
      end;
      if N + 2 > Length(Result.Weights) then
        SetLength(Result.Weights, N * 2 + 64);
      Result.Parts[I - From].First := First;
      Result.Parts[I - From].Count := Last - First + 1;
      Result.Parts[I - From].Weights := N;
      if First = Last then
      begin
        Result.Weights[N] := 65536;
        Inc(N);
      end
      else
      begin
        Result.Weights[N + 1] := Round(W * 65536);
        Result.Weights[N] := 65536 - Result.Weights[N + 1];
        Inc(N, 2);
      end;
      Continue;
    end;
    A := I * Scale;
    B := Min((I + 1) * Scale, Old);
    First := Min(Trunc(A), Old - 1);
    Last := EnsureRange(Ceil(B) - 1, First, Old - 1);
    while N + Last - First + 1 > Length(Result.Weights) do
      SetLength(Result.Weights, Length(Result.Weights) * 2 + 64);
    Result.Parts[I - From].First := First;
    Result.Parts[I - From].Count := Last - First + 1;
    Result.Parts[I - From].Weights := N;
    Sum := 0;
    Best := N;
    for K := First to Last do
    begin
      W := Min(B, K + 1) - Max(A, K);
      Result.Weights[N] := Round(W / (B - A) * 65536);
      Inc(Sum, Result.Weights[N]);
      if Result.Weights[N] > Result.Weights[Best] then
        Best := N;
      Inc(N);
    end;
    Inc(Result.Weights[Best], 65536 - Sum);
  end;
end;

function Resample(Source: PByte; Channels, W, H, NewW, NewH, X1, Y1, X2, Y2: Integer;
  IsSmooth: Boolean): TBytes;
var
  Across, Down: TParts;
  Rows: array of Integer;
  RowOf: array of Integer;
  Wide, X, Y, I, K, C, Weight, V, OldRow, Slot, Slots: Integer;
  P, S: PByte;
  Sums: array of Integer;
  A, B, G, R: Integer;
  Src: PInteger;
begin
  Wide := (X2 - X1) * Channels;
  SetLength(Result, Wide * (Y2 - Y1));
  if (Wide <= 0) or (Y2 <= Y1) then Exit;
  { Pictures of a few points that are drawn much larger keep their squares, as in PDFium. They are
    codes to be read by machines, or colors. }
  if (Int64(NewW) * NewH / 8 < Int64(W) * H) or (Min(W, H) >= 64) then
    IsSmooth := True;
  Across := PartsOf(W, NewW, X1, X2, IsSmooth);
  Down := PartsOf(H, NewH, Y1, Y2, IsSmooth);
  { Rows of the old picture in the new width, as many as one new row needs. Their numbers have
    seven more bits. }
  Slots := 0;
  for Y := 0 to High(Down.Parts) do
    Slots := Max(Slots, Down.Parts[Y].Count);
  Inc(Slots);
  if Slots > 256 then
    Slots := 4;
  SetLength(Rows, Slots * Wide);
  SetLength(RowOf, Slots);
  for I := 0 to Slots - 1 do
    RowOf[I] := -1;
  SetLength(Sums, Wide);
  for Y := 0 to Y2 - Y1 - 1 do
  begin
    FillChar(Sums[0], Wide * SizeOf(Integer), 0);
    for K := 0 to Down.Parts[Y].Count - 1 do
    begin
      Weight := Down.Weights[Down.Parts[Y].Weights + K];
      if Weight = 0 then Continue;
      OldRow := Down.Parts[Y].First + K;
      Slot := OldRow mod Slots;
      if RowOf[Slot] <> OldRow then
      begin
        RowOf[Slot] := OldRow;
        S := Source + PtrInt(OldRow) * W * Channels;
        if Channels = 1 then
          for X := 0 to X2 - X1 - 1 do
          begin
            P := S + Across.Parts[X].First;
            V := 0;
            for I := Across.Parts[X].Weights to Across.Parts[X].Weights +
              Across.Parts[X].Count - 1 do
            begin
              V := V + P^ * Across.Weights[I];
              Inc(P);
            end;
            Rows[Slot * Wide + X] := (V + 256) shr 9;
          end
        else
          for X := 0 to X2 - X1 - 1 do
          begin
            P := S + PtrInt(Across.Parts[X].First) * 4;
            A := 0;
            B := 0;
            G := 0;
            R := 0;
            for I := Across.Parts[X].Weights to Across.Parts[X].Weights +
              Across.Parts[X].Count - 1 do
            begin
              V := Across.Weights[I];
              Inc(R, P[0] * V);
              Inc(G, P[1] * V);
              Inc(B, P[2] * V);
              Inc(A, P[3] * V);
              Inc(P, 4);
            end;
            I := Slot * Wide + X * 4;
            Rows[I] := (R + 256) shr 9;
            Rows[I + 1] := (G + 256) shr 9;
            Rows[I + 2] := (B + 256) shr 9;
            Rows[I + 3] := (A + 256) shr 9;
          end;
      end;
      Src := @Rows[Slot * Wide];
      Weight := (Weight + 1) shr 1;
      for C := 0 to Wide - 1 do
      begin
        Inc(Sums[C], Src^ * Weight shr 2);
        Inc(Src);
      end;
    end;
    P := @Result[Y * Wide];
    for C := 0 to Wide - 1 do
    begin
      V := (Sums[C] + 1 shl 19) shr 20;
      if V > 255 then
        V := 255;
      P^ := V;
      Inc(P);
    end;
  end;
end;

{ TPicturePaint }

constructor TPicturePaint.Create(Picture: TPdfPicture; const M: TPdfMatrix; const Area: TPdfClip;
  Color: TRgba);
var
  X1, Y1, X2, Y2: Double;
  Box: TPdfPath;
  FullW, FullH, NewW, NewH, DX, DY, I, X, Y, W, H, A: Integer;
  AX, AY, BX, BY: Integer;
  Part, Cover: TBytes;
  C: TRgba;
  FlipX, FlipY, Swap: Boolean;

  { The points of a picture for the visible part }
  function Sized(P: TPdfPicture): TBytes;
  begin
    if P.Gray <> nil then
      Result := Resample(@P.Gray[0], 1, P.Width, P.Height, NewW, NewH, AX, AY, BX, BY,
        P.IsSmooth)
    else
      Result := Resample(PByte(@P.Colors[0]), 4, P.Width, P.Height, NewW, NewH, AX, AY, BX, BY,
        P.IsSmooth);
  end;

begin
  inherited Create;
  Box := Default(TPdfPath);
  Box.Rect(0, 0, 1, 1);
  Box.Bounds(M, X1, Y1, X2, Y2);
  X1 := EnsureRange(X1, -1E6, 1E6);
  X2 := EnsureRange(X2, -1E6, 1E6);
  Y1 := EnsureRange(Y1, -1E6, 1E6);
  Y2 := EnsureRange(Y2, -1E6, 1E6);
  FIsTurned := (Abs(M.B) + Abs(M.C) > 0.01) and (Abs(M.A) + Abs(M.D) > 0.01) and
    ((Abs(M.B) > 0.5) or (Abs(M.C) > 0.5)) and ((Abs(M.A) > 0.5) or (Abs(M.D) > 0.5));
  Swap := False;
  FMatrix := M;
  if FIsTurned then
  begin
    { The whole picture, about as large as it is seen }
    FullW := Max(1, Min(Ceil(Sqrt(Sqr(M.A) + Sqr(M.B))), Picture.Width));
    FullH := Max(1, Min(Ceil(Sqrt(Sqr(M.C) + Sqr(M.D))), Picture.Height));
    FlipX := False;
    { The first row of a picture is its upper end, where the square has 1. }
    FlipY := False;
    FLeft := 0;
    FTop := 0;
    FWidth := FullW;
    FHeight := FullH;
    NewW := FullW;
    NewH := FullH;
    AX := 0;
    AY := 0;
    BX := NewW;
    BY := NewH;
    FBack := Matrix(1 / FullW, 0, 0, -1 / FullH, 0, 1).Times(M).Inverse;
  end
  else
  begin
    { Straight pictures fill whole points, so that parts of one picture meet. }
    DX := Floor(X1 + 0.001);
    DY := Floor(Y1 + 0.001);
    FullW := Max(1, Ceil(X2 - 0.001) - DX);
    FullH := Max(1, Ceil(Y2 - 0.001) - DY);
    FLeft := Max(DX, Area.X1);
    FTop := Max(DY, Area.Y1);
    FWidth := Max(0, Min(DX + FullW, Area.X2) - FLeft);
    FHeight := Max(0, Min(DY + FullH, Area.Y2) - FTop);
    if (FWidth = 0) or (FHeight = 0) then Exit;
    Swap := Abs(M.B) + Abs(M.C) > Abs(M.A) + Abs(M.D);
    if Swap then
    begin
      { X goes down, and Y goes across. }
      FlipX := M.B < 0;
      FlipY := M.C > 0;
      NewW := FullH;
      NewH := FullW;
      AX := FTop - DY;
      BX := AX + FHeight;
      AY := FLeft - DX;
      BY := AY + FWidth;
    end
    else
    begin
      FlipX := M.A < 0;
      FlipY := M.D > 0;
      NewW := FullW;
      NewH := FullH;
      AX := FLeft - DX;
      BX := AX + FWidth;
      AY := FTop - DY;
      BY := AY + FHeight;
    end;
    if FlipX then
    begin
      X := AX;
      AX := NewW - BX;
      BX := NewW - X;
    end;
    if FlipY then
    begin
      Y := AY;
      AY := NewH - BY;
      BY := NewH - Y;
    end;
  end;
  Part := Sized(Picture);
  Cover := nil;
  if Picture.Mask <> nil then
    Cover := Sized(Picture.Mask);
  W := BX - AX;
  H := BY - AY;
  SetLength(FPixels, W * H);
  for Y := 0 to H - 1 do
    for X := 0 to W - 1 do
    begin
      I := Y * W + X;
      if Picture.IsStencil then
      begin
        A := Part[I];
        C := RgbaBytes(Div255((Color and $FF) * A), Div255((Color shr 8 and $FF) * A),
          Div255((Color shr 16 and $FF) * A), Div255((Color shr 24) * A));
      end
      else
      begin
        if Picture.Gray <> nil then
          C := $FF000000 or LongWord(Part[I]) * $010101
        else
          C := PRgba(@Part[4 * I])^;
        if Cover <> nil then
        begin
          A := Cover[I];
          if A < 255 then
            C := RgbaBytes(Div255((C and $FF) * A), Div255((C shr 8 and $FF) * A),
              Div255((C shr 16 and $FF) * A), Div255((C shr 24) * A));
        end;
      end;
      if not (FlipX or FlipY or Swap) then
        FPixels[I] := C
      else
      begin
        AX := X;
        AY := Y;
        if FlipX then
          AX := W - 1 - X;
        if FlipY then
          AY := H - 1 - Y;
        if Swap then
          FPixels[AX * H + AY] := C
        else
          FPixels[AY * W + AX] := C;
      end;
    end;
end;

function TPicturePaint.Place: TPdfPath;

  procedure Corner(X, Y: Double; IsFirst: Boolean);
  var
    PX, PY: Double;
  begin
    FMatrix.Apply(X, Y, PX, PY);
    if IsFirst then
      Result.Move(PX, PY)
    else
      Result.Line(PX, PY);
  end;

begin
  Result := Default(TPdfPath);
  if FIsTurned then
  begin
    Corner(0, 0, True);
    Corner(1, 0, False);
    Corner(1, 1, False);
    Corner(0, 1, False);
    Result.Close;
  end
  else if (FWidth > 0) and (FHeight > 0) then
    Result.Rect(FLeft, FTop, FWidth, FHeight);
end;

procedure TPicturePaint.Row(X, Y, Count: Integer; Dest: PRgba);
var
  I, SX, SY, SX2, SY2, K, FX, FY, V: Integer;
  PX, PY: Double;
  A, B, C, D: TRgba;
begin
  if not FIsTurned then
  begin
    Move(FPixels[(Y - FTop) * FWidth + X - FLeft], Dest^, Count * SizeOf(TRgba));
    Exit;
  end;
  for I := 0 to Count - 1 do
  begin
    FBack.Apply(X + I + 0.5, Y + 0.5, PX, PY);
    PX := EnsureRange(PX - 0.5, 0, FWidth - 1);
    PY := EnsureRange(PY - 0.5, 0, FHeight - 1);
    SX := Trunc(PX);
    SY := Trunc(PY);
    FX := Trunc((PX - SX) * 256);
    FY := Trunc((PY - SY) * 256);
    SX2 := Min(SX + 1, FWidth - 1);
    SY2 := Min(SY + 1, FHeight - 1);
    A := FPixels[SY * FWidth + SX];
    B := FPixels[SY * FWidth + SX2];
    C := FPixels[SY2 * FWidth + SX];
    D := FPixels[SY2 * FWidth + SX2];
    if (A = B) and (A = C) and (A = D) then
      Dest^ := A
    else
    begin
      Dest^ := 0;
      for K := 0 to 3 do
      begin
        V := (Integer(A shr (8 * K) and $FF) * (256 - FX) +
          Integer(B shr (8 * K) and $FF) * FX) * (256 - FY) +
          (Integer(C shr (8 * K) and $FF) * (256 - FX) +
          Integer(D shr (8 * K) and $FF) * FX) * FY;
        Dest^ := Dest^ or LongWord((V + 32768) shr 16) shl (8 * K);
      end;
    end;
    Inc(Dest);
  end;
end;

end.
