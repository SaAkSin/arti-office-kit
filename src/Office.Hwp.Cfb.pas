{ The container of .hwp files: storages and streams in one file, which Microsoft calls a compound
  file. From lib.rs of packages/hwp5-wasm, which leaves this work to a crate.

  A file is read as a whole and written anew. Streams that nobody replaced keep their bytes, and
  storages keep their class and their dates. }
unit Office.Hwp.Cfb;

{$mode delphi}{$H+}

interface

uses
  SysUtils;

type
  ECompoundFile = class(Exception);

  TCompoundFile = class
  private type
    TEntry = record
      Name: UnicodeString;
      { 1 is a storage, 2 a stream, and 5 the root }
      Kind: Byte;
      Left, Right, Child: LongWord;
      ClassId: array[0..15] of Byte;
      State: LongWord;
      Created, Changed: Int64;
      Start: LongWord;
      Size: Int64;
      { The number of the storage that it is in, or -1 }
      Parent: Integer;
      Data: TBytes;
      Removed: Boolean;
    end;
  private
    FEntries: array of TEntry;
    function Find(const Path: string): Integer;
    function FindIn(Parent: Integer; const Name: UnicodeString): Integer;
    procedure Load(const Bytes: TBytes);
  public
    { Raises ECompoundFile for what is no such file, or a broken one }
    constructor Create(const Bytes: TBytes);
    { Without anything in it }
    constructor CreateNew;
    { Paths are as in "BodyText/Section0". }
    function Has(const Path: string): Boolean;
    function Read(const Path: string): TBytes;
    { A stream that is not there is added, and so are the storages that it is in. }
    procedure Write(const Path: string; const Data: TBytes);
    procedure Remove(const Path: string);
    { The names of the streams and storages in a storage. An empty path is the root. }
    function Names(const Path: string): TStringArray;
    { All streams with their paths }
    function Paths: TStringArray;
    function Save: TBytes;
  end;

function IsCompoundFile(const Bytes: TBytes): Boolean;

implementation

uses
  Math;

const
  Signature: array[0..7] of Byte = ($D0, $CF, $11, $E0, $A1, $B1, $1A, $E1);
  FreeSector = $FFFFFFFF;
  EndOfChain = $FFFFFFFE;
  FatSector = $FFFFFFFD;
  DifSector = $FFFFFFFC;
  NoEntry = $FFFFFFFF;
  SmallLimit = 4096;
  MaxEntries = 100000;

function IsCompoundFile(const Bytes: TBytes): Boolean;
begin
  Result := (Length(Bytes) >= 512) and CompareMem(@Bytes[0], @Signature[0], 8);
end;

{ How the names in a storage are ordered: the shorter one first }
function CompareNames(const A, B: UnicodeString): Integer;
begin
  Result := Length(A) - Length(B);
  if Result = 0 then
    Result := UnicodeCompareStr(UnicodeUpperCase(A), UnicodeUpperCase(B));
end;

constructor TCompoundFile.CreateNew;
begin
  inherited Create;
  SetLength(FEntries, 1);
  FEntries[0].Name := 'Root Entry';
  FEntries[0].Kind := 5;
  FEntries[0].Parent := -1;
end;

constructor TCompoundFile.Create(const Bytes: TBytes);
begin
  inherited Create;
  Load(Bytes);
end;

procedure TCompoundFile.Load(const Bytes: TBytes);
var
  Fat, MiniFat: array of LongWord;
  SectorSize, SectorCount: Int64;
  Directory, MiniStream: TBytes;

  procedure Fail(const What: string);
  begin
    raise ECompoundFile.Create(What);
  end;

  function U16(const Data: TBytes; At: Int64): Word;
  begin
    if (At < 0) or (At + 2 > Length(Data)) then
      Fail('compound file ends early');
    Result := Data[At] or Data[At + 1] shl 8;
  end;

  function U32(const Data: TBytes; At: Int64): LongWord;
  begin
    if (At < 0) or (At + 4 > Length(Data)) then
      Fail('compound file ends early');
    Result := LEtoN(PLongWord(@Data[At])^);
  end;

  { The sectors one after another. A chain can not be longer than there are sectors. }
  function Chain(Sector: LongWord; Size: Int64): TBytes;
  var
    Used, Part, From: Int64;
    Steps: Int64;
  begin
    if Size < 0 then
      Size := Int64(SectorCount) * SectorSize
    else if Size > Length(Bytes) then
      Fail('compound file has a stream that is larger than the file');
    SetLength(Result, Size);
    Used := 0;
    Steps := 0;
    while (Used < Size) and (Sector < DifSector) do
    begin
      Inc(Steps);
      if (Steps > SectorCount) or (Sector >= SectorCount) then
        Fail('compound file has a broken chain');
      From := (Int64(Sector) + 1) * SectorSize;
      Part := Min(Min(SectorSize, Size - Used), Length(Bytes) - From);
      if Part <= 0 then
        Fail('compound file ends early');
      Move(Bytes[From], Result[Used], Part);
      Inc(Used, Part);
      if Sector >= Length(Fat) then Break;
      Sector := Fat[Sector];
    end;
    SetLength(Result, Used);
  end;

  function SmallChain(Sector: LongWord; Size: Int64): TBytes;
  var
    Used, Part, From, Steps: Int64;
  begin
    SetLength(Result, Size);
    Used := 0;
    Steps := 0;
    while (Used < Size) and (Sector < DifSector) do
    begin
      Inc(Steps);
      From := Int64(Sector) * 64;
      if (Steps > Length(MiniFat)) or (Sector >= Length(MiniFat)) then
        Fail('compound file has a broken small chain');
      Part := Min(Min(64, Size - Used), Length(MiniStream) - From);
      if Part <= 0 then
        Fail('compound file ends early');
      Move(MiniStream[From], Result[Used], Part);
      Inc(Used, Part);
      Sector := MiniFat[Sector];
    end;
    SetLength(Result, Used);
  end;

  procedure ReadFat;
  var
    Sectors: array of LongWord;
    I, J, Count: Integer;
    Next: LongWord;
    At: Int64;
  begin
    Count := U32(Bytes, 44);
    if Count > SectorCount then
      Fail('compound file has a broken table');
    for I := 0 to 108 do
    begin
      Next := U32(Bytes, 76 + I * 4);
      if (Next < DifSector) and (Length(Sectors) < Count) then
      begin
        SetLength(Sectors, Length(Sectors) + 1);
        Sectors[High(Sectors)] := Next;
      end;
    end;
    Next := U32(Bytes, 68);
    I := 0;
    while (Next < DifSector) and (Length(Sectors) < Count) do
    begin
      Inc(I);
      if (I > SectorCount) or (Next >= SectorCount) then
        Fail('compound file has a broken table');
      At := (Int64(Next) + 1) * SectorSize;
      for J := 0 to SectorSize div 4 - 2 do
        if (Length(Sectors) < Count) and (U32(Bytes, At + J * 4) < DifSector) then
        begin
          SetLength(Sectors, Length(Sectors) + 1);
          Sectors[High(Sectors)] := U32(Bytes, At + J * 4);
        end;
      Next := U32(Bytes, At + SectorSize - 4);
    end;
    SetLength(Fat, Length(Sectors) * (SectorSize div 4));
    for I := 0 to High(Sectors) do
    begin
      if Sectors[I] >= SectorCount then
        Fail('compound file has a broken table');
      At := (Int64(Sectors[I]) + 1) * SectorSize;
      for J := 0 to SectorSize div 4 - 1 do
        { The last sector of a file may be cut off. }
        if At + J * 4 + 4 <= Length(Bytes) then
          Fat[I * (SectorSize div 4) + J] := U32(Bytes, At + J * 4)
        else
          Fat[I * (SectorSize div 4) + J] := FreeSector;
    end;
  end;

  { Gives the entries of a storage their parent. Every entry has one, so there are no circles. }
  procedure Adopt(Index: LongWord; Parent: Integer);
  var
    Waiting: array of LongWord;
    Count: Integer;
  begin
    SetLength(Waiting, 1);
    Waiting[0] := Index;
    Count := 1;
    while Count > 0 do
    begin
      Dec(Count);
      Index := Waiting[Count];
      if (Index = NoEntry) or (Index >= Length(FEntries)) or (FEntries[Index].Parent <> -2) or
        not (FEntries[Index].Kind in [1, 2]) then Continue;
      FEntries[Index].Parent := Parent;
      if Count + 2 > Length(Waiting) then
        SetLength(Waiting, Count * 2 + 8);
      Waiting[Count] := FEntries[Index].Left;
      Waiting[Count + 1] := FEntries[Index].Right;
      Inc(Count, 2);
      if FEntries[Index].Kind = 1 then
        Adopt(FEntries[Index].Child, Index);
    end;
  end;

var
  I, J, Count, Units: Integer;
  At: Int64;
  MiniTable: TBytes;
begin
  if not IsCompoundFile(Bytes) then
    Fail('not a compound file');
  case U16(Bytes, 30) of
    9: SectorSize := 512;
    12: SectorSize := 4096;
  else
    Fail('compound file has an unknown sector size');
  end;
  SectorCount := (Length(Bytes) + SectorSize - 1) div SectorSize - 1;
  ReadFat;
  Directory := Chain(U32(Bytes, 48), -1);
  Count := Length(Directory) div 128;
  if (Count = 0) or (Count > MaxEntries) then
    Fail('compound file has no directory');
  SetLength(FEntries, Count);
  for I := 0 to Count - 1 do
  begin
    At := I * 128;
    Units := Min(U16(Directory, At + 64) div 2 - 1, 31);
    SetLength(FEntries[I].Name, Max(0, Units));
    for J := 0 to Units - 1 do
      FEntries[I].Name[J + 1] := WideChar(U16(Directory, At + J * 2));
    FEntries[I].Kind := Directory[At + 66];
    FEntries[I].Left := U32(Directory, At + 68);
    FEntries[I].Right := U32(Directory, At + 72);
    FEntries[I].Child := U32(Directory, At + 76);
    Move(Directory[At + 80], FEntries[I].ClassId, 16);
    FEntries[I].State := U32(Directory, At + 96);
    Move(Directory[At + 100], FEntries[I].Created, 8);
    Move(Directory[At + 108], FEntries[I].Changed, 8);
    FEntries[I].Start := U32(Directory, At + 116);
    { Files of version 3 may have rubbish in the upper half. }
    FEntries[I].Size := U32(Directory, At + 120);
    FEntries[I].Parent := -2;
  end;
  if FEntries[0].Kind <> 5 then
    Fail('compound file has no root');
  FEntries[0].Parent := -1;
  Adopt(FEntries[0].Child, 0);
  MiniTable := nil;
  if U32(Bytes, 60) < DifSector then
    MiniTable := Chain(U32(Bytes, 60), Min(Int64(U32(Bytes, 64)), SectorCount) * SectorSize);
  SetLength(MiniFat, Length(MiniTable) div 4);
  for I := 0 to High(MiniFat) do
    MiniFat[I] := U32(MiniTable, I * 4);
  if FEntries[0].Start < DifSector then
    MiniStream := Chain(FEntries[0].Start, FEntries[0].Size);
  for I := 1 to Count - 1 do
    if FEntries[I].Parent = -2 then
      FEntries[I].Removed := True
    else if FEntries[I].Kind = 2 then
      if FEntries[I].Size = 0 then
        FEntries[I].Data := nil
      else if FEntries[I].Size < SmallLimit then
        FEntries[I].Data := SmallChain(FEntries[I].Start, FEntries[I].Size)
      else
        FEntries[I].Data := Chain(FEntries[I].Start, FEntries[I].Size);
end;

function TCompoundFile.FindIn(Parent: Integer; const Name: UnicodeString): Integer;
var
  I: Integer;
begin
  for I := 1 to High(FEntries) do
    if not FEntries[I].Removed and (FEntries[I].Parent = Parent) and
      (CompareNames(FEntries[I].Name, Name) = 0) then
      Exit(I);
  Result := -1;
end;

function TCompoundFile.Find(const Path: string): Integer;
var
  Part: string;
begin
  Result := 0;
  if Path = '' then Exit;
  for Part in Path.Split(['/']) do
  begin
    Result := FindIn(Result, UTF8Decode(Part));
    if Result < 0 then Exit;
  end;
end;

function TCompoundFile.Has(const Path: string): Boolean;
begin
  Result := Find(Path) >= 0;
end;

function TCompoundFile.Read(const Path: string): TBytes;
var
  Index: Integer;
begin
  Index := Find(Path);
  if (Index < 0) or (FEntries[Index].Kind <> 2) then
    raise ECompoundFile.CreateFmt('there is no stream %s', [Path]);
  Result := FEntries[Index].Data;
end;

procedure TCompoundFile.Write(const Path: string; const Data: TBytes);
var
  Parts: TStringArray;
  I, Index, Parent: Integer;
begin
  Parts := Path.Split(['/']);
  Parent := 0;
  for I := 0 to High(Parts) do
  begin
    Index := FindIn(Parent, UTF8Decode(Parts[I]));
    if Index < 0 then
    begin
      SetLength(FEntries, Length(FEntries) + 1);
      Index := High(FEntries);
      FEntries[Index] := Default(TEntry);
      FEntries[Index].Name := UTF8Decode(Parts[I]);
      FEntries[Index].Kind := 1 + Ord(I = High(Parts));
      FEntries[Index].Parent := Parent;
    end;
    Parent := Index;
  end;
  FEntries[Parent].Data := Data;
end;

procedure TCompoundFile.Remove(const Path: string);
var
  Index: Integer;
begin
  Index := Find(Path);
  if Index > 0 then
    FEntries[Index].Removed := True;
end;

function TCompoundFile.Names(const Path: string): TStringArray;
var
  I, Parent: Integer;
begin
  Result := nil;
  Parent := Find(Path);
  if Parent < 0 then Exit;
  for I := 1 to High(FEntries) do
    if not FEntries[I].Removed and (FEntries[I].Parent = Parent) then
      Result := Concat(Result, [UTF8Encode(FEntries[I].Name)]);
end;

function TCompoundFile.Paths: TStringArray;

  procedure Collect(const Path: string);
  var
    Name: string;
    Index: Integer;
  begin
    for Name in Names(Path) do
    begin
      if Path = '' then
        Index := Find(Name)
      else
        Index := Find(Path + '/' + Name);
      if FEntries[Index].Kind = 2 then
        Result := Concat(Result, [Trim(Path + '/' + Name).TrimLeft(['/'])])
      else if Path = '' then
        Collect(Name)
      else
        Collect(Path + '/' + Name);
    end;
  end;

begin
  Result := nil;
  Collect('');
end;

function TCompoundFile.Save: TBytes;
var
  { Old numbers of the entries that stay, by their new ones }
  Order: array of Integer;
  Links: array of record Left, Right, Child: LongWord; Red: Boolean; Start: LongWord; end;
  Fat, MiniFat: array of LongWord;
  Small: TBytes;
  Output: TBytes;
  Sectors: Integer;

  procedure Put16(At: Int64; Value: Word);
  begin
    PWord(@Output[At])^ := NtoLE(Value);
  end;

  procedure Put32(At: Int64; Value: LongWord);
  begin
    PLongWord(@Output[At])^ := NtoLE(Value);
  end;

  procedure Collect(Parent: Integer);
  var
    I: Integer;
  begin
    for I := 1 to High(FEntries) do
      if not FEntries[I].Removed and (FEntries[I].Parent = Parent) then
      begin
        SetLength(Order, Length(Order) + 1);
        Order[High(Order)] := I;
        if FEntries[I].Kind = 1 then
          Collect(I);
      end;
  end;

  { A tree in which only the deepest level is red, when it is not full }
  function Tree(const List: array of Integer; First, Last, Level, Deepest: Integer): LongWord;
  var
    Middle: Integer;
  begin
    if First > Last then Exit(NoEntry);
    Middle := (First + Last + 1) div 2;
    Result := List[Middle];
    Links[Result].Red := (Level = Deepest) and (Level > 0);
    Links[Result].Left := Tree(List, First, Middle - 1, Level + 1, Deepest);
    Links[Result].Right := Tree(List, Middle + 1, Last, Level + 1, Deepest);
  end;

  procedure LinkChildren(Index: Integer);
  var
    List: array of Integer;
    I, J, Each, Deepest: Integer;
  begin
    List := nil;
    for I := 1 to High(Order) do
      if FEntries[Order[I]].Parent = Order[Index] then
      begin
        SetLength(List, Length(List) + 1);
        List[High(List)] := I;
      end;
    for I := 1 to High(List) do
    begin
      Each := List[I];
      J := I - 1;
      while (J >= 0) and (CompareNames(FEntries[Order[List[J]]].Name,
        FEntries[Order[Each]].Name) > 0) do
      begin
        List[J + 1] := List[J];
        Dec(J);
      end;
      List[J + 1] := Each;
    end;
    Deepest := 0;
    while (2 shl Deepest) - 1 < Length(List) do
      Inc(Deepest);
    if (2 shl Deepest) - 1 = Length(List) then
      Deepest := -1;
    Links[Index].Child := Tree(List, 0, High(List), 0, Deepest);
  end;

  { Room for so many bytes at the end. The result is the first sector. }
  function Chain(Size: Int64): LongWord;
  var
    I, Count: Integer;
  begin
    Count := (Size + 511) div 512;
    if Count = 0 then Exit(EndOfChain);
    Result := Sectors;
    SetLength(Fat, Sectors + Count);
    for I := 0 to Count - 2 do
      Fat[Sectors + I] := Sectors + I + 1;
    Fat[Sectors + Count - 1] := EndOfChain;
    Inc(Sectors, Count);
  end;

var
  I, J, Units, SmallCount, FatCount, DifCount, FirstDir, FirstMini, FirstSmall, FirstFat,
    FirstDif, Total: Integer;
  At: Int64;
  Data: TBytes;
begin
  SetLength(Order, 1);
  Order[0] := 0;
  Collect(0);
  SetLength(Links, Length(Order));
  for I := 0 to High(Links) do
  begin
    Links[I].Left := NoEntry;
    Links[I].Right := NoEntry;
    Links[I].Child := NoEntry;
  end;
  for I := 0 to High(Order) do
    if FEntries[Order[I]].Kind <> 2 then
      LinkChildren(I);
  Sectors := 0;
  Small := nil;
  SmallCount := 0;
  for I := 0 to High(Order) do
  begin
    Data := FEntries[Order[I]].Data;
    if FEntries[Order[I]].Kind <> 2 then
      Links[I].Start := 0
    else if Data = nil then
      Links[I].Start := EndOfChain
    else if Length(Data) >= SmallLimit then
      Links[I].Start := Chain(Length(Data))
    else
    begin
      Links[I].Start := SmallCount;
      J := (Length(Data) + 63) div 64;
      SetLength(Small, (SmallCount + J) * 64);
      Move(Data[0], Small[SmallCount * 64], Length(Data));
      SetLength(MiniFat, SmallCount + J);
      while J > 1 do
      begin
        MiniFat[SmallCount] := SmallCount + 1;
        Inc(SmallCount);
        Dec(J);
      end;
      MiniFat[SmallCount] := EndOfChain;
      Inc(SmallCount);
    end;
  end;
  FirstSmall := Integer(Chain(Length(Small)));
  FirstMini := Integer(Chain(Length(MiniFat) * 4));
  FirstDir := Integer(Chain(Int64(Length(Order)) * 128));
  { The table also has the sectors that it takes itself. }
  FatCount := 0;
  DifCount := 0;
  repeat
    Total := Sectors + FatCount + DifCount;
    I := (Total + 127) div 128;
    J := (Max(0, I - 109) + 126) div 127;
    if (I = FatCount) and (J = DifCount) then Break;
    FatCount := I;
    DifCount := J;
  until False;
  FirstFat := Sectors;
  FirstDif := Sectors + FatCount;
  SetLength(Fat, FatCount * 128);
  for I := Sectors to High(Fat) do
    if I < FirstDif then
      Fat[I] := FatSector
    else if I < Total then
      Fat[I] := DifSector
    else
      Fat[I] := FreeSector;
  SetLength(Output, (Int64(Total) + 1) * 512);
  Move(Signature, Output[0], 8);
  Put16(24, $3E);
  Put16(26, 3);
  Put16(28, $FFFE);
  Put16(30, 9);
  Put16(32, 6);
  Put32(44, FatCount);
  Put32(48, LongWord(FirstDir));
  Put32(56, SmallLimit);
  Put32(60, LongWord(FirstMini));
  Put32(64, (Length(MiniFat) + 127) div 128);
  if DifCount > 0 then
    Put32(68, FirstDif)
  else
    Put32(68, EndOfChain);
  Put32(72, DifCount);
  for I := 0 to 108 do
    if I < FatCount then
      Put32(76 + I * 4, FirstFat + I)
    else
      Put32(76 + I * 4, FreeSector);
  for I := 0 to DifCount - 1 do
  begin
    At := (Int64(FirstDif) + I + 1) * 512;
    for J := 0 to 126 do
      if 109 + I * 127 + J < FatCount then
        Put32(At + J * 4, FirstFat + 109 + I * 127 + J)
      else
        Put32(At + J * 4, FreeSector);
    if I < DifCount - 1 then
      Put32(At + 508, FirstDif + I + 1)
    else
      Put32(At + 508, EndOfChain);
  end;
  for I := 0 to High(Fat) do
    Put32((Int64(FirstFat) + 1) * 512 + I * 4, Fat[I]);
  if Small <> nil then
    Move(Small[0], Output[(Int64(FirstSmall) + 1) * 512], Length(Small));
  if MiniFat <> nil then
  begin
    At := (Int64(FirstMini) + 1) * 512;
    for I := 0 to (Length(MiniFat) + 127) div 128 * 128 - 1 do
      if I < Length(MiniFat) then
        Put32(At + I * 4, MiniFat[I])
      else
        Put32(At + I * 4, FreeSector);
  end;
  for I := 0 to (Length(Order) + 3) div 4 * 4 - 1 do
  begin
    At := (Int64(FirstDir) + 1) * 512 + I * 128;
    if I > High(Order) then
    begin
      Put32(At + 68, NoEntry);
      Put32(At + 72, NoEntry);
      Put32(At + 76, NoEntry);
      Continue;
    end;
    Units := Min(31, Length(FEntries[Order[I]].Name));
    for J := 1 to Units do
      Put16(At + (J - 1) * 2, Ord(FEntries[Order[I]].Name[J]));
    Put16(At + 64, (Units + 1) * 2);
    Output[At + 66] := FEntries[Order[I]].Kind;
    Output[At + 67] := Ord(not Links[I].Red);
    Put32(At + 68, Links[I].Left);
    Put32(At + 72, Links[I].Right);
    Put32(At + 76, Links[I].Child);
    Move(FEntries[Order[I]].ClassId, Output[At + 80], 16);
    Put32(At + 96, FEntries[Order[I]].State);
    Move(FEntries[Order[I]].Created, Output[At + 100], 8);
    Move(FEntries[Order[I]].Changed, Output[At + 108], 8);
    if I = 0 then
    begin
      Put32(At + 116, LongWord(FirstSmall));
      Put32(At + 120, Length(Small));
    end
    else
    begin
      Put32(At + 116, Links[I].Start);
      Put32(At + 120, Length(FEntries[Order[I]].Data));
      Data := FEntries[Order[I]].Data;
      if Length(Data) >= SmallLimit then
        Move(Data[0], Output[(Int64(Links[I].Start) + 1) * 512], Length(Data));
    end;
  end;
  Result := Output;
end;

end.
