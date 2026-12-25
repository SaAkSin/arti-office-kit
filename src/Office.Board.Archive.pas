{ The file of a whiteboard (.whiteboard): a zip with board.json, the pictures, a small picture of the
  first page, and whatever else was in it. From zip_io.rs of packages/whiteboard-engine.

  A board that was not changed is saved with the very bytes that it had. }
unit Office.Board.Archive;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Office.Json, Office.ZipGate, Office.ZipArchive, Office.Board.Model;

const
  BoardZipLimits: TZipLimits = (MaxParts: 10000; MaxPartBytes: 25 * 1024 * 1024;
    MaxTotalBytes: 100 * 1024 * 1024);

type
  TBoardArchive = class
  private
    FDoc: TJson;
    FNames: TStringList;
    FData: array of TBytes;
    FKept: TNamedBytesArray;
    FThumbnail, FOriginal: TBytes;
    FHasOriginal, FResourcesDirty, FThumbnailDirty: Boolean;
    FFirst: string;
    procedure PutResource(const Id: string; const Data: TBytes);
  public
    { Takes the document over. Raises EBoardError. }
    constructor CreateNew(Doc: TJson);
    constructor Open(const Bytes: TBytes);
    destructor Destroy; override;
    { Takes another version of the same board over }
    procedure SetDocument(Doc: TJson);
    { Puts a picture into the archive and into the document. Raises EBoardError for what is none. }
    function AddImage(const Id: string; const Data: TBytes): TImageHeader;
    { No bytes when there is none }
    function Resource(const Id: string): TBytes;
    { A PNG }
    procedure SetThumbnail(const Png: TBytes);
    function IsChanged: Boolean;
    function Save(NowUtc: TDateTime): TBytes;
    property Doc: TJson read FDoc;
    property Thumbnail: TBytes read FThumbnail;
  end;

implementation

const
  BoardEntry = 'board.json';
  ThumbnailEntry = 'thumbnail.png';

function CanonicalText(Doc: TJson): string;
var
  Made: TJson;
begin
  Made := CanonicalBoard(Doc);
  try
    Result := Made.ToText;
  finally
    Made.Free;
  end;
end;

procedure CheckPath(const Name: string);
var
  Rest, Part: string;
  At: Integer;
begin
  if (Name = '') or (Pos(#0, Name) > 0) or (Name[1] = '/') or (Pos('\', Name) > 0) then
    raise EBoardError.Create('zip_rejected', 'unsafe zip entry path: ''' + Name + '''');
  Rest := Name + '/';
  while Rest <> '' do
  begin
    At := Pos('/', Rest);
    Part := Copy(Rest, 1, At - 1);
    Delete(Rest, 1, At);
    if Part = '..' then
      raise EBoardError.Create('zip_rejected', 'zip path traversal rejected: ''' + Name + '''');
  end;
end;

procedure CheckPng(const Data: TBytes);
var
  Header: TImageHeader;
begin
  if not ReadImageHeader(Data, Header) or (Header.Mime <> 'image/png') then
    raise EBoardError.Create('invalid_schema', 'thumbnail.png must be a PNG image');
end;

constructor TBoardArchive.CreateNew(Doc: TJson);
begin
  inherited Create;
  FNames := TStringList.Create;
  FNames.CaseSensitive := True;
  FDoc := Doc;
  ValidateBoard(Doc);
  FFirst := CanonicalText(Doc);
end;

constructor TBoardArchive.Open(const Bytes: TBytes);
var
  Zip: TZipArchive;
  Entries: TNamedBytesArray;
  Seen: TStringList;
  I, Count, Board: Integer;
  Text, Path, Id: string;
  List: TJson;
  Header: TImageHeader;

  { The entry comes out of the ones that are kept. }
  function Take(const Name: string; out Data: TBytes): Boolean;
  var
    At: Integer;
  begin
    At := Seen.IndexOf(Name);
    Result := (At >= 0) and (Entries[PtrInt(Seen.Objects[At])].Name <> '');
    if not Result then
      Exit;
    At := PtrInt(Seen.Objects[At]);
    Data := Entries[At].Data;
    Entries[At].Name := '';
  end;

var
  Data: TBytes;
begin
  inherited Create;
  FNames := TStringList.Create;
  FNames.CaseSensitive := True;
  if (Length(Bytes) < 4) or (Bytes[0] <> Ord('P')) or (Bytes[1] <> Ord('K')) then
    raise EBoardError.Create('not_zip', 'file does not start with a ZIP signature');
  if ZipEntryCount(Bytes) < 0 then
    raise EBoardError.Create('not_zip', 'invalid zip archive');
  Seen := TStringList.Create;
  Zip := nil;
  try
    Seen.CaseSensitive := True;
    Seen.UseLocale := False;
    Seen.Sorted := True;
    try
      CheckZip(Bytes, BoardZipLimits);
      Zip := TZipArchive.Create(Bytes);
      Count := 0;
      SetLength(Entries, Zip.Count);
      for I := 0 to Zip.Count - 1 do
      begin
        if Zip.IsFolder(I) then
          Continue;
        Path := Zip.Parts[I].Name;
        CheckPath(Path);
        if Seen.IndexOf(Path) >= 0 then
          raise EBoardError.Create('zip_rejected', 'duplicate zip entry ''' + Path + '''');
        Seen.AddObject(Path, TObject(PtrInt(Count)));
        Entries[Count] := NamedBytes(Path, Zip.Read(I));
        Inc(Count);
      end;
    except
      on E: EZipError do
        raise EBoardError.Create('zip_rejected', E.Message);
    end;
    if not Take(BoardEntry, Data) then
      raise EBoardError.Create('missing_board_json', 'archive is missing board.json');
    Text := TextOfBytes(Data);
    if not IsStrictUtf8(Text) then
      raise EBoardError.Create('InvalidUtf8', 'board.json is not valid UTF-8');
    try
      FDoc := TJson.Parse(Text);
    except
      on E: EJsonError do
        raise EBoardError.Create('invalid_json', 'board.json parse error: ' + E.Message);
    end;
    ValidateBoard(FDoc);
    List := FDoc.Find('resources');
    if List <> nil then
      for I := 0 to List.Count - 1 do
      begin
        Id := List.Keys[I];
        Path := TextIn(List[I], 'path');
        CheckPath(Path);
        if not Take(Path, Data) then
          raise EBoardError.Create('invalid_schema', 'resource ''' + Id + ''' file ''' + Path +
            ''' missing from archive');
        if not ReadImageHeader(Data, Header) then
          raise EBoardError.Create('invalid_schema', 'resource ''' + Id +
            ''' is not a valid PNG, JPEG, GIF, or WebP raster image');
        if Header.Mime <> TextIn(List[I], 'mime') then
          raise EBoardError.Create('invalid_schema', 'resource ''' + Id + ''' MIME mismatch');
        PutResource(Id, Data);
      end;
    if Take(ThumbnailEntry, FThumbnail) then
      CheckPng(FThumbnail);
    { The rest goes back in the order of the names. }
    for I := 0 to Seen.Count - 1 do
    begin
      Board := PtrInt(Seen.Objects[I]);
      if Entries[Board].Name <> '' then
        FKept := Concat(FKept, [Entries[Board]]);
    end;
  finally
    Zip.Free;
    Seen.Free;
  end;
  FOriginal := Bytes;
  FHasOriginal := True;
  FFirst := CanonicalText(FDoc);
end;

destructor TBoardArchive.Destroy;
begin
  FDoc.Free;
  FNames.Free;
  inherited;
end;

procedure TBoardArchive.PutResource(const Id: string; const Data: TBytes);
var
  At: Integer;
begin
  At := FNames.IndexOf(Id);
  if At < 0 then
  begin
    At := FNames.Add(Id);
    SetLength(FData, FNames.Count);
  end;
  FData[At] := Data;
end;

procedure TBoardArchive.SetDocument(Doc: TJson);
begin
  if Doc = FDoc then
    Exit;
  try
    ValidateBoard(Doc);
  except
    Doc.Free;
    raise;
  end;
  FDoc.Free;
  FDoc := Doc;
end;

function TBoardArchive.AddImage(const Id: string; const Data: TBytes): TImageHeader;
var
  Resources, Meta: TJson;
begin
  if not ReadImageHeader(Data, Result) then
    raise EBoardError.Create('invalid_schema',
      'image bytes are not a valid PNG, JPEG, GIF, or WebP raster image');
  Meta := TJson.CreateObject;
  Meta.Put('path', 'resources/' + Id + '.' + Result.Extension);
  Meta.Put('mime', Result.Mime);
  Meta.Put('width', Result.Width);
  Meta.Put('height', Result.Height);
  Meta.Put('byteLength', Length(Data));
  Resources := FDoc.Find('resources');
  if Resources = nil then
  begin
    Resources := TJson.CreateObject;
    FDoc.Put('resources', Resources);
  end;
  Resources.Put(Id, Meta);
  PutResource(Id, Data);
  FResourcesDirty := True;
end;

function TBoardArchive.Resource(const Id: string): TBytes;
var
  At: Integer;
begin
  At := FNames.IndexOf(Id);
  if At < 0 then
    Result := nil
  else
    Result := FData[At];
end;

procedure TBoardArchive.SetThumbnail(const Png: TBytes);
begin
  if Length(Png) > 0 then
    CheckPng(Png);
  if (Length(Png) = Length(FThumbnail)) and ((Length(Png) = 0) or
    CompareMem(@Png[0], @FThumbnail[0], Length(Png))) then
    Exit;
  FThumbnail := Png;
  FThumbnailDirty := True;
end;

function TBoardArchive.IsChanged: Boolean;
begin
  Result := not FHasOriginal or FResourcesDirty or FThumbnailDirty or
    (CanonicalText(FDoc) <> FFirst);
end;

function TBoardArchive.Save(NowUtc: TDateTime): TBytes;
var
  Made, List: TJson;
  Entries: TNamedBytesArray;
  I: Integer;
begin
  ValidateBoard(FDoc);
  if not IsChanged then
    Exit(FOriginal);
  Made := CanonicalBoard(FDoc);
  try
    Entries := [NamedBytes(BoardEntry, PrettyJson(Made))];
    List := Made.Find('resources');
    for I := 0 to List.Count - 1 do
    begin
      if FNames.IndexOf(List.Keys[I]) < 0 then
        raise EBoardError.Create('invalid_schema', 'resource ''' + List.Keys[I] +
          ''' bytes missing on save');
      Entries := Concat(Entries, [NamedBytes(TextIn(List[I], 'path'), Resource(List.Keys[I]))]);
    end;
  finally
    Made.Free;
  end;
  if Length(FThumbnail) > 0 then
    Entries := Concat(Entries, [NamedBytes(ThumbnailEntry, FThumbnail)]);
  Result := BuildZip(Concat(Entries, FKept), NowUtc);
end;

end.
