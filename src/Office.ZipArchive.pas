{ Reading a zip archive, and writing it back with some parts replaced. From archive.ts of
  packages/xmind-engine, without JSZip.

  Parts that are not replaced are copied packed as they are, with their name, their place,
  their date and their attributes. }
unit Office.ZipArchive;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.ZipGate;

type
  TNamedBytes = record
    Name: string;
    Data: TBytes;
  end;
  TNamedBytesArray = array of TNamedBytes;

  TZipArchive = class
  private
    FBytes: TBytes;
    FComment: RawByteString;
    FParts: TZipParts;
    function GetCount: Integer;
    function GetPart(Index: Integer): TZipPart;
  public
    { The bytes should have passed CheckZip. Only the directory is read here. }
    constructor Create(const Bytes: TBytes);
    { The number of the last part with this name, or -1 }
    function IndexOf(const Name: string): Integer;
    function IsFolder(Index: Integer): Boolean;
    { Raises EZipError when the part is broken }
    function Read(Index: Integer): TBytes; overload;
    { Returns False when there is no such file }
    function Read(const Name: string; out Data: TBytes): Boolean; overload;
    { Whether every part comes back under its own name when the archive is written by the
      original engine: no name twice, none that climbs out, all of them in UTF-8 }
    function CarriesEveryEntry: Boolean;
    { The archive with these parts replaced. What it does not have is added at the end. }
    function Rewrite(const Replacements: array of TNamedBytes; NowUtc: TDateTime): TBytes;
      overload;
    { The same without the parts that have one of these names }
    function Rewrite(const Replacements: array of TNamedBytes; const Removed: array of string;
      NowUtc: TDateTime): TBytes; overload;
    { The same with one part at the beginning and not packed, as EPUB files have their type. It is
      added when it is missing. Parts keep their dates. }
    function RewriteBehind(const First: TNamedBytes; const Replacements: array of TNamedBytes;
      NowUtc: TDateTime): TBytes;
    property Count: Integer read GetCount;
    { What it was read from }
    property Bytes: TBytes read FBytes;
    property Parts[Index: Integer]: TZipPart read GetPart;
  end;

{ A new archive with these files in this order }
function BuildZip(const Entries: array of TNamedBytes; NowUtc: TDateTime): TBytes;
function NamedBytes(const Name: string; const Data: TBytes): TNamedBytes; overload;
function NamedBytes(const Name, Text: string): TNamedBytes; overload;

{ The number of parts that the end of the archive declares, or -1 for no zip at all }
function ZipEntryCount(const Bytes: TBytes): Integer;
function BytesOfText(const Text: string): TBytes;
function TextOfBytes(const Bytes: TBytes): string;

implementation

uses
  Math, Office.Json;

function BytesOfText(const Text: string): TBytes;
begin
  Result := nil;
  SetLength(Result, Length(Text));
  if Text <> '' then
    Move(Text[1], Result[0], Length(Text));
end;

function TextOfBytes(const Bytes: TBytes): string;
begin
  SetLength(Result, Length(Bytes));
  if Length(Bytes) > 0 then
    Move(Bytes[0], Result[1], Length(Bytes));
end;

function NamedBytes(const Name: string; const Data: TBytes): TNamedBytes;
begin
  Result.Name := Name;
  Result.Data := Data;
end;

function NamedBytes(const Name, Text: string): TNamedBytes;
begin
  Result.Name := Name;
  Result.Data := BytesOfText(Text);
end;

function ZipEntryCount(const Bytes: TBytes): Integer;
var
  I, Last: Int64;
begin
  Last := Length(Bytes) - 22;
  I := Last;
  while (I >= 0) and (I >= Last - $FFFF) do
  begin
    if (Bytes[I] = $50) and (Bytes[I + 1] = $4B) and (Bytes[I + 2] = 5) and (Bytes[I + 3] = 6) then
      Exit(Bytes[I + 10] or (Bytes[I + 11] shl 8));
    Dec(I);
  end;
  Result := -1;
end;

type
  { Collects the parts of a new archive }
  TZipWriter = class
  private
    FBytes: TBytes;
    FUsed: Int64;
    FDirectory: RawByteString;
    FCount: Integer;
    procedure Put(const Data; Size: Int64);
    procedure PutText(const Text: RawByteString);
  public
    { Data is packed as Part says. }
    procedure Add(const Part: TZipPart; Data: PByte);
    function Finish(const Comment: RawByteString): TBytes;
  end;

procedure TZipWriter.Put(const Data; Size: Int64);
begin
  if Size <= 0 then Exit;
  if FUsed + Size > Length(FBytes) then
    SetLength(FBytes, Max(FUsed + Size, Int64(Length(FBytes)) * 2));
  Move(Data, FBytes[FUsed], Size);
  Inc(FUsed, Size);
end;

procedure TZipWriter.PutText(const Text: RawByteString);
begin
  if Text <> '' then
    Put(Text[1], Length(Text));
end;

function Le16(Value: Word): RawByteString;
begin
  Result := Chr(Value and $FF) + Chr(Value shr 8);
end;

function Le32(Value: LongWord): RawByteString;
begin
  Result := Le16(Value and $FFFF) + Le16(Value shr 16);
end;

const
  Utf8Names = $0800;
  { Bit 3 says that the sizes follow the data. They are in the header here. }
  KeptFlags = Utf8Names or 6;

procedure TZipWriter.Add(const Part: TZipPart; Data: PByte);
var
  Same: RawByteString;
  Start: Int64;
  Needed: Word;
begin
  Start := FUsed;
  if (Start > $FFFFFFFE) or (FCount >= $FFFE) then
    raise EZipError.Create('zip: the archive is too large');
  Needed := 10;
  if (Part.Method = 8) or ((Part.Name <> '') and (Part.Name[Length(Part.Name)] = '/')) then
    Needed := 20;
  Same := Le16(Needed) + Le16(Part.Flags and KeptFlags) + Le16(Part.Method) + Le16(Part.Time) +
    Le16(Part.Date) + Le32(Part.Crc) + Le32(Part.PackedSize) + Le32(Part.Size) +
    Le16(Length(Part.Name)) + Le16(0);
  PutText('PK'#3#4 + Same + Part.Name);
  if Part.PackedSize > 0 then
    Put(Data^, Part.PackedSize);
  FDirectory := FDirectory + 'PK'#1#2 + Le16(Part.MadeBy) + Same + Le16(Length(Part.Comment)) +
    Le16(0) + Le16(Part.InternalAttributes) + Le32(Part.ExternalAttributes) + Le32(Start) +
    Part.Name + Part.Comment;
  Inc(FCount);
end;

function TZipWriter.Finish(const Comment: RawByteString): TBytes;
var
  Start: Int64;
begin
  Start := FUsed;
  if Start + Length(FDirectory) > $FFFFFFFE then
    raise EZipError.Create('zip: the archive is too large');
  PutText(FDirectory);
  PutText('PK'#5#6 + Le32(0) + Le16(FCount) + Le16(FCount) + Le32(Length(FDirectory)) +
    Le32(Start) + Le16(Length(Comment)) + Comment);
  SetLength(FBytes, FUsed);
  Result := FBytes;
end;

procedure SetDate(var Part: TZipPart; NowUtc: TDateTime);
var
  Year, Month, Day, Hour, Minute, Second, Part1000: Word;
begin
  DecodeDate(NowUtc, Year, Month, Day);
  DecodeTime(NowUtc, Hour, Minute, Second, Part1000);
  Part.Date := ((EnsureRange(Year, 1980, 2107) - 1980) shl 9) or (Month shl 5) or Day;
  Part.Time := (Hour shl 11) or (Minute shl 5) or (Second div 2);
end;

function IsAscii(const Text: string): Boolean;
var
  I: Integer;
begin
  for I := 1 to Length(Text) do
    if Ord(Text[I]) >= $80 then Exit(False);
  Result := True;
end;

{ Puts new contents into a part, packed with its method. The result is the packed data. }
function Pack(var Part: TZipPart; const Data: TBytes): TBytes;
begin
  Part.Crc := Crc32Of(Data);
  Part.Size := Length(Data);
  if (Part.Method <> 0) and (Length(Data) > 0) then
  begin
    Part.Method := 8;
    Part.Flags := Part.Flags and Utf8Names;
    Result := DeflateRaw(Data);
  end
  else
  begin
    Part.Method := 0;
    Result := Data;
  end;
  Part.PackedSize := Length(Result);
end;

procedure AddNew(Writer: TZipWriter; const Entry: TNamedBytes; NowUtc: TDateTime);
var
  Part: TZipPart;
  Data: TBytes;
begin
  Part := Default(TZipPart);
  Part.Name := Entry.Name;
  Part.Method := 8;
  { The kind of a file stands at its start for all to read. }
  if Entry.Name = 'mimetype' then
    Part.Method := 0;
  Part.MadeBy := 20;
  if not IsAscii(Entry.Name) then
    Part.Flags := Utf8Names;
  SetDate(Part, NowUtc);
  Data := Pack(Part, Entry.Data);
  Writer.Add(Part, PByte(Data));
end;

function BuildZip(const Entries: array of TNamedBytes; NowUtc: TDateTime): TBytes;
var
  Writer: TZipWriter;
  I: Integer;
begin
  Writer := TZipWriter.Create;
  try
    for I := 0 to High(Entries) do
      AddNew(Writer, Entries[I], NowUtc);
    Result := Writer.Finish('');
  finally
    Writer.Free;
  end;
end;

{ TZipArchive }

constructor TZipArchive.Create(const Bytes: TBytes);
begin
  inherited Create;
  FBytes := Bytes;
  FParts := ScanZip(Bytes, FComment);
end;

function TZipArchive.GetCount: Integer;
begin
  Result := Length(FParts);
end;

function TZipArchive.GetPart(Index: Integer): TZipPart;
begin
  Result := FParts[Index];
end;

function TZipArchive.IndexOf(const Name: string): Integer;
begin
  for Result := High(FParts) downto 0 do
    if FParts[Result].Name = Name then Exit;
  Result := -1;
end;

function TZipArchive.IsFolder(Index: Integer): Boolean;
var
  Name: RawByteString;
begin
  Name := FParts[Index].Name;
  Result := ((Name <> '') and (Name[Length(Name)] = '/')) or
    (FParts[Index].ExternalAttributes and $10 <> 0);
end;

function TZipArchive.Read(Index: Integer): TBytes;
var
  Seen: Int64;
  Crc: LongWord;
  Data: PByte;
begin
  Result := nil;
  if FParts[Index].Method = 0 then
    Exit(Copy(FBytes, FParts[Index].DataStart, FParts[Index].PackedSize));
  if FParts[Index].Method <> 8 then
    raise EZipError.CreateFmt('zip: unsupported compression method %d for %s',
      [FParts[Index].Method, FParts[Index].Name]);
  Data := nil;
  if FParts[Index].PackedSize > 0 then
    Data := @FBytes[FParts[Index].DataStart];
  if (InflateRaw(Data, FParts[Index].PackedSize, FParts[Index].Size, True, Result, Seen,
    Crc) <> irOk) or (Seen <> FParts[Index].Size) then
    raise EZipError.CreateFmt('zip: %s cannot be read', [FParts[Index].Name]);
end;

function TZipArchive.Read(const Name: string; out Data: TBytes): Boolean;
var
  Index: Integer;
begin
  Data := nil;
  Index := IndexOf(Name);
  Result := (Index >= 0) and not IsFolder(Index);
  if Result then
    Data := Read(Index);
end;

{ A name with an empty step, "." or ".." would be cleaned by the original engine. }
function IsPlainName(const Name: string): Boolean;
var
  I, Start: Integer;
  Step: string;
begin
  Result := False;
  Start := 1;
  for I := 1 to Length(Name) + 1 do
    if (I > Length(Name)) or (Name[I] = '/') then
    begin
      Step := Copy(Name, Start, I - Start);
      if (Step = '.') or (Step = '..') then Exit;
      if (Step = '') and (Start > 1) and (I <= Length(Name)) then Exit;
      Start := I + 1;
    end;
  Result := True;
end;

{ Whether the extra fields hold another name for the part than the plain one. The field
  counts only while its checksum is that of the plain name. }
function HasOtherName(const Name, Extra: RawByteString): Boolean;
var
  At, Size: Integer;
begin
  At := 1;
  while At + 3 <= Length(Extra) do
  begin
    Size := Ord(Extra[At + 2]) or (Ord(Extra[At + 3]) shl 8);
    if (Ord(Extra[At]) = $75) and (Ord(Extra[At + 1]) = $70) and (Size >= 5) and
      (Copy(Extra, At + 5, 4) = Le32(Crc32Of(BytesOfText(Name)))) and
      (Copy(Extra, At + 9, Size - 5) <> Name) then
      Exit(True);
    Inc(At, 4 + Size);
  end;
  Result := False;
end;

function TZipArchive.CarriesEveryEntry: Boolean;
var
  I: Integer;
  Name: string;
begin
  Result := False;
  for I := 0 to High(FParts) do
  begin
    Name := FParts[I].Name;
    if IndexOf(Name) <> I then Exit;
    if not IsStrictUtf8(Name) or (Pos(#$EF#$BF#$BD, Name) > 0) then Exit;
    if not IsPlainName(Name) or HasOtherName(Name, FParts[I].Extra) then Exit;
  end;
  Result := True;
end;

function TZipArchive.Rewrite(const Replacements: array of TNamedBytes;
  NowUtc: TDateTime): TBytes;
begin
  Result := Rewrite(Replacements, [], NowUtc);
end;

function TZipArchive.Rewrite(const Replacements: array of TNamedBytes;
  const Removed: array of string; NowUtc: TDateTime): TBytes;
var
  Writer: TZipWriter;
  Part: TZipPart;
  Data: TBytes;
  I, J, Found: Integer;
  Gone: Boolean;
begin
  Writer := TZipWriter.Create;
  try
    for I := 0 to High(FParts) do
    begin
      Part := FParts[I];
      Gone := False;
      for J := 0 to High(Removed) do
        Gone := Gone or (Removed[J] = Part.Name);
      if Gone then
        Continue;
      Found := -1;
      for J := 0 to High(Replacements) do
        if Replacements[J].Name = Part.Name then
          Found := J;
      if Found >= 0 then
      begin
        SetDate(Part, NowUtc);
        Data := Pack(Part, Replacements[Found].Data);
        Writer.Add(Part, PByte(Data));
      end
      else if Part.PackedSize > 0 then
        Writer.Add(Part, @FBytes[Part.DataStart])
      else
        Writer.Add(Part, nil);
    end;
    for J := 0 to High(Replacements) do
      if IndexOf(Replacements[J].Name) < 0 then
        AddNew(Writer, Replacements[J], NowUtc);
    Result := Writer.Finish(FComment);
  finally
    Writer.Free;
  end;
end;

function TZipArchive.RewriteBehind(const First: TNamedBytes;
  const Replacements: array of TNamedBytes; NowUtc: TDateTime): TBytes;
var
  Writer: TZipWriter;
  Part: TZipPart;
  Data: TBytes;
  I, J, Found, Head: Integer;
begin
  Writer := TZipWriter.Create;
  try
    Head := IndexOf(First.Name);
    if Head < 0 then
      AddNew(Writer, First, NowUtc)
    else
    begin
      Part := FParts[Head];
      Data := Read(Head);
      Part.Method := 0;
      Data := Pack(Part, Data);
      Writer.Add(Part, PByte(Data));
    end;
    for I := 0 to High(FParts) do
    begin
      if I = Head then Continue;
      Part := FParts[I];
      Found := -1;
      for J := 0 to High(Replacements) do
        if Replacements[J].Name = Part.Name then
          Found := J;
      if Found >= 0 then
      begin
        Data := Pack(Part, Replacements[Found].Data);
        Writer.Add(Part, PByte(Data));
      end
      else if Part.PackedSize > 0 then
        Writer.Add(Part, @FBytes[Part.DataStart])
      else
        Writer.Add(Part, nil);
    end;
    Result := Writer.Finish(FComment);
  finally
    Writer.Free;
  end;
end;

end.
