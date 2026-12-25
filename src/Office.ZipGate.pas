{ The gate against zip bombs, from packages/zip-gate.

  A part may declare any size, so the declared sizes alone prove nothing. Every part is
  inflated piece by piece, and inflating stops one byte past what the part declares: an
  honest part ends at its own size, and a lying one is caught there. The messages are the
  same as those of the original, whose callers look at how they begin. }
unit Office.ZipGate;

{$mode delphi}{$H+}

interface

uses
  SysUtils;

type
  EZipError = class(Exception);

  TZipLimits = record
    MaxParts: Integer;
    MaxPartBytes, MaxTotalBytes: Int64;
  end;

  { What the central directory says about a part }
  TZipPart = record
    { The bytes of the name, whatever they mean }
    Name: RawByteString;
    MadeBy, Flags, Method, Time, Date, InternalAttributes: Word;
    Crc, PackedSize, Size, ExternalAttributes: LongWord;
    Extra, Comment: RawByteString;
    { The first byte of the packed data, from 0 }
    DataStart: Int64;
  end;
  TZipParts = array of TZipPart;

  TInflateResult = (irOk,
    { More than Limit bytes }
    irTooLarge,
    { Broken, unfinished, or followed by other bytes }
    irCorrupt);

const
  { What all engines of documents open files with }
  DefaultZipLimits: TZipLimits = (MaxParts: 10000; MaxPartBytes: 512 * 1024 * 1024;
    MaxTotalBytes: 1536 * 1024 * 1024);

{ The parts in the order of the central directory, folders included. Raises EZipError for
  what no engine here can take: zip64, encryption, and records that do not fit. }
function ScanZip(const Bytes: TBytes; out Comment: RawByteString): TZipParts;
{ Raises EZipError unless every part inflates to no more than it declares and everything is
  within the limits. HWPX files may have a gzip trailer after a picture. }
procedure CheckZip(const Bytes: TBytes; const Limits: TZipLimits;
  AllowHwpxBinDataTrailer: Boolean = False);

{ Inflates raw deflate data and stops after Limit bytes. Nothing is kept unless Keep. }
function InflateRaw(Data: PByte; DataSize, Limit: Int64; Keep: Boolean;
  out Output: TBytes; out Seen: Int64; out Crc: LongWord): TInflateResult;
function DeflateRaw(const Data: TBytes): TBytes;
function Crc32Of(const Data: TBytes): LongWord;

implementation

uses
  Math, ZBase, ZInflate, ZDeflate, crc;

const
  EndSignature = $06054B50;
  CentralSignature = $02014B50;
  LocalSignature = $04034B50;
  Zip64Locator = $07064B50;
  Encrypted = 1;
  GzipTrailer = 8;

function Word16(const Bytes: TBytes; At: Int64): Word; inline;
begin
  Result := Bytes[At] or (Word(Bytes[At + 1]) shl 8);
end;

function Word32(const Bytes: TBytes; At: Int64): LongWord; inline;
begin
  Result := Word16(Bytes, At) or (LongWord(Word16(Bytes, At + 2)) shl 16);
end;

function Slice(const Bytes: TBytes; Start, Count: Int64): RawByteString;
begin
  SetLength(Result, Count);
  if Count > 0 then
    Move(Bytes[Start], Result[1], Count);
end;

{ Every byte of a name as the character with that number, for messages }
function Shown(const Name: RawByteString): string;
var
  I: Integer;
begin
  Result := '';
  for I := 1 to Length(Name) do
    if Ord(Name[I]) < $80 then
      Result := Result + Name[I]
    else
      Result := Result + Chr($C0 or (Ord(Name[I]) shr 6)) + Chr($80 or (Ord(Name[I]) and $3F));
end;

function ScanZip(const Bytes: TBytes; out Comment: RawByteString): TZipParts;
var
  Last, I, EndAt, Position, NameLength, ExtraLength, CommentLength, Start: Int64;
  Count, N: Integer;
  DirectorySize, DirectoryStart: Int64;
begin
  Result := nil;
  Comment := '';
  Last := Length(Bytes) - 22;
  if Last < 0 then
    raise EZipError.Create('zip: end of central directory not found');
  EndAt := -1;
  I := Last;
  while I >= Max(Int64(0), Last - $FFFF) do
  begin
    { The comment of the archive can hold the same signature. Only a record whose comment
      reaches the end of the file, and whose directory fits before it, is the real one. }
    if (Word32(Bytes, I) = EndSignature) and
      (I + 22 + Word16(Bytes, I + 20) = Length(Bytes)) then
    begin
      Count := Word16(Bytes, I + 10);
      DirectorySize := Word32(Bytes, I + 12);
      DirectoryStart := Word32(Bytes, I + 16);
      if (DirectoryStart + DirectorySize <= I) and
        not ((Count > 0) and ((DirectorySize < 46) or
          (Word32(Bytes, DirectoryStart) <> CentralSignature))) and
        not ((Count = 0) and ((DirectoryStart <> I) or (DirectorySize <> 0))) then
      begin
        EndAt := I;
        Break;
      end;
    end;
    Dec(I);
  end;
  if EndAt < 0 then
    raise EZipError.Create('zip: end of central directory not found');
  if (EndAt >= 20) and (Word32(Bytes, EndAt - 20) = Zip64Locator) then
    raise EZipError.Create('zip: zip64 archives are not supported');
  Count := Word16(Bytes, EndAt + 10);
  DirectorySize := Word32(Bytes, EndAt + 12);
  DirectoryStart := Word32(Bytes, EndAt + 16);
  if Count = $FFFF then
    raise EZipError.Create('zip: zip64 archives are not supported');
  Comment := Slice(Bytes, EndAt + 22, Word16(Bytes, EndAt + 20));

  SetLength(Result, Count);
  Position := DirectoryStart;
  for N := 0 to Count - 1 do
  begin
    if (Position + 46 > DirectoryStart + DirectorySize) or
      (Word32(Bytes, Position) <> CentralSignature) then
      raise EZipError.Create('zip: corrupt central directory');
    Result[N].Flags := Word16(Bytes, Position + 8);
    if Result[N].Flags and Encrypted <> 0 then
      raise EZipError.Create('zip: encrypted entries are not supported');
    NameLength := Word16(Bytes, Position + 28);
    ExtraLength := Word16(Bytes, Position + 30);
    CommentLength := Word16(Bytes, Position + 32);
    if Position + 46 + NameLength > DirectoryStart + DirectorySize then
      raise EZipError.Create('zip: corrupt central directory');
    Result[N].MadeBy := Word16(Bytes, Position + 4);
    Result[N].Method := Word16(Bytes, Position + 10);
    Result[N].Time := Word16(Bytes, Position + 12);
    Result[N].Date := Word16(Bytes, Position + 14);
    Result[N].Crc := Word32(Bytes, Position + 16);
    Result[N].PackedSize := Word32(Bytes, Position + 20);
    Result[N].Size := Word32(Bytes, Position + 24);
    Result[N].InternalAttributes := Word16(Bytes, Position + 36);
    Result[N].ExternalAttributes := Word32(Bytes, Position + 38);
    Result[N].DataStart := Word32(Bytes, Position + 42);
    Result[N].Name := Slice(Bytes, Position + 46, NameLength);
    Start := Position + 46 + NameLength;
    { The original does not look at these, so what reaches too far is only left out. }
    if Start + ExtraLength + CommentLength <= DirectoryStart + DirectorySize then
    begin
      Result[N].Extra := Slice(Bytes, Start, ExtraLength);
      Result[N].Comment := Slice(Bytes, Start + ExtraLength, CommentLength);
    end;
    Position := Start + ExtraLength + CommentLength;
  end;

  { The lengths in the local header count: they may differ from those in the directory. }
  for N := 0 to Count - 1 do
  begin
    Start := Result[N].DataStart;
    if (Start + 30 > Length(Bytes)) or (Word32(Bytes, Start) <> LocalSignature) then
      raise EZipError.CreateFmt('zip: corrupt local header for %s', [Shown(Result[N].Name)]);
    Start := Start + 30 + Word16(Bytes, Start + 26) + Word16(Bytes, Start + 28);
    if (Start > Length(Bytes)) or (Result[N].PackedSize > Length(Bytes) - Start) then
      raise EZipError.CreateFmt('zip: entry %s declares %d bytes at %d, outside the %d-byte archive',
        [Shown(Result[N].Name), Int64(Result[N].PackedSize), Start, Int64(Length(Bytes))]);
    Result[N].DataStart := Start;
  end;
end;

function InflateRaw(Data: PByte; DataSize, Limit: Int64; Keep: Boolean;
  out Output: TBytes; out Seen: Int64; out Crc: LongWord): TInflateResult;
const
  PieceSize = 65536;
  { Larger inputs are given in parts, as the counters of the library are smaller. }
  InputSize = 1 shl 24;
var
  Stream: z_stream;
  Piece: array of Byte;
  Code: Integer;
  Rest, Got, Room: Int64;
begin
  Output := nil;
  Seen := 0;
  Crc := crc32(0, nil, 0);
  Result := irCorrupt;
  SetLength(Piece, PieceSize);
  FillChar(Stream, SizeOf(Stream), 0);
  if inflateInit2(Stream, -MAX_WBITS) <> Z_OK then
    raise EZipError.Create('zip: inflating cannot begin');
  try
    Rest := DataSize;
    Stream.next_in := Data;
    repeat
      if (Stream.avail_in = 0) and (Rest > 0) then
      begin
        Stream.avail_in := Min(Rest, Int64(InputSize));
        Dec(Rest, Stream.avail_in);
      end;
      Stream.next_out := @Piece[0];
      Stream.avail_out := PieceSize;
      Code := inflate(Stream, Z_NO_FLUSH);
      Got := PieceSize - Stream.avail_out;
      Seen := Seen + Got;
      if Seen > Limit then Exit(irTooLarge);
      if Got > 0 then
      begin
        Crc := crc32(Crc, @Piece[0], Got);
        if Keep then
        begin
          if Seen > Length(Output) then
          begin
            Room := Min(Limit, Max(Seen, Int64(Length(Output)) * 2));
            SetLength(Output, Room);
          end;
          Move(Piece[0], Output[Seen - Got], Got);
        end;
      end;
      if Code = Z_STREAM_END then
      begin
        if (Stream.avail_in = 0) and (Rest = 0) then
          Result := irOk;
        Break;
      end;
      if (Code <> Z_OK) and (Code <> Z_BUF_ERROR) then Break;
      { Nothing goes in and nothing comes out: the data ends too early. }
      if (Got = 0) and (Stream.avail_in = 0) and (Rest = 0) then Break;
    until False;
  finally
    inflateEnd(Stream);
  end;
  SetLength(Output, Seen * Ord(Keep));
end;

function DeflateRaw(const Data: TBytes): TBytes;
var
  Stream: z_stream;
  Used: Int64;
  Code: Integer;
begin
  Result := nil;
  FillChar(Stream, SizeOf(Stream), 0);
  if deflateInit2(Stream, Z_DEFAULT_COMPRESSION, Z_DEFLATED, -MAX_WBITS, 8,
    Z_DEFAULT_STRATEGY) <> Z_OK then
    raise EZipError.Create('zip: deflating cannot begin');
  try
    Used := 0;
    if Length(Data) > 0 then
      Stream.next_in := @Data[0];
    Stream.avail_in := Length(Data);
    repeat
      SetLength(Result, Used + Max(Int64(1024), Length(Data) div 2));
      Stream.next_out := @Result[Used];
      Stream.avail_out := Length(Result) - Used;
      Code := deflate(Stream, Z_FINISH);
      Used := Length(Result) - Int64(Stream.avail_out);
      if (Code <> Z_OK) and (Code <> Z_STREAM_END) and (Code <> Z_BUF_ERROR) then
        raise EZipError.Create('zip: deflating failed');
    until Code = Z_STREAM_END;
    SetLength(Result, Used);
  finally
    deflateEnd(Stream);
  end;
end;

function Crc32Of(const Data: TBytes): LongWord;
begin
  Result := crc32(0, nil, 0);
  if Length(Data) > 0 then
    Result := crc32(Result, @Data[0], Length(Data));
end;

procedure RefuseUnderDeclared(const Part: TZipPart);
begin
  raise EZipError.CreateFmt('zip rejected: part %s declares %d uncompressed bytes ' +
    'but inflates past that', [Shown(Part.Name), Int64(Part.Size)]);
end;

{ The length of a part whose data is followed by the end of a gzip file, or -1. Some
  programs pack pictures of HWP files that way, and other readers stop before it. Only
  that end is let through, and only when it and the directory agree with the data. }
function SizeBeforeTrailer(const Bytes: TBytes; const Part: TZipPart): Int64;
var
  At, Seen: Int64;
  Output: TBytes;
  Crc: LongWord;
begin
  Result := -1;
  if Part.PackedSize <= GzipTrailer then Exit;
  At := Part.DataStart + Part.PackedSize - GzipTrailer;
  if (Word32(Bytes, At) <> Part.Crc) or (Word32(Bytes, At + 4) <> Part.Size) then Exit;
  if (InflateRaw(@Bytes[Part.DataStart], Part.PackedSize - GzipTrailer, Part.Size, False,
    Output, Seen, Crc) = irOk) and (Seen = Part.Size) and (Crc = Part.Crc) then
    Result := Seen;
end;

function VerifiedSize(const Bytes: TBytes; const Part: TZipPart; AllowTrailer: Boolean): Int64;
var
  Output: TBytes;
  Crc: LongWord;
  Data: PByte;
begin
  if Part.Method = 0 then
  begin
    if Part.PackedSize > Part.Size then
      RefuseUnderDeclared(Part);
    Exit(Part.PackedSize);
  end;
  if Part.Method <> 8 then
    raise EZipError.CreateFmt('zip: unsupported compression method %d for %s',
      [Part.Method, Shown(Part.Name)]);
  Data := nil;
  if Part.PackedSize > 0 then
    Data := @Bytes[Part.DataStart];
  case InflateRaw(Data, Part.PackedSize, Part.Size, False, Output, Result, Crc) of
    irTooLarge:
      RefuseUnderDeclared(Part);
    irCorrupt:
      begin
        Result := -1;
        if AllowTrailer and (System.Copy(Part.Name, 1, 8) = 'BinData/') then
          Result := SizeBeforeTrailer(Bytes, Part);
        if Result < 0 then
          raise EZipError.CreateFmt('zip rejected: part %s cannot be inflated', [Shown(Part.Name)]);
      end;
  end;
end;

procedure CheckZip(const Bytes: TBytes; const Limits: TZipLimits;
  AllowHwpxBinDataTrailer: Boolean);
var
  Parts: TZipParts;
  Comment: RawByteString;
  I, Count: Integer;
  Total: Int64;

  { Folders have no data, and are not counted. }
  function IsFolder(const Part: TZipPart): Boolean;
  begin
    Result := (Part.Name <> '') and (Part.Name[Length(Part.Name)] = '/');
  end;

begin
  Parts := ScanZip(Bytes, Comment);
  Count := 0;
  for I := 0 to High(Parts) do
    if not IsFolder(Parts[I]) then
      Inc(Count);
  if Count > Limits.MaxParts then
    raise EZipError.CreateFmt('zip rejected: %d parts exceeds the %d limit',
      [Count, Limits.MaxParts]);
  Total := 0;
  for I := 0 to High(Parts) do
  begin
    if IsFolder(Parts[I]) then Continue;
    if Parts[I].Size > Limits.MaxPartBytes then
      raise EZipError.CreateFmt('zip rejected: part %s declares %d uncompressed bytes (limit %d)',
        [Shown(Parts[I].Name), Int64(Parts[I].Size), Limits.MaxPartBytes]);
    Total := Total + VerifiedSize(Bytes, Parts[I], AllowHwpxBinDataTrailer);
    if Total > Limits.MaxTotalBytes then
      raise EZipError.CreateFmt('zip rejected: total uncompressed size %d exceeds the %d limit',
        [Total, Limits.MaxTotalBytes]);
  end;
end;

end.
