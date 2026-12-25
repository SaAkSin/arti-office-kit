{ A mind map file: opening it, and saving it with nothing lost. From open.ts, document.ts,
  create.ts and sheets.ts of packages/xmind-engine.

  A map that has not changed is saved as the very bytes that were opened. A changed one gets
  a new content.json, and every other part of the archive stays as it was. }
unit Office.Xmind.Document;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Office.Json, Office.ZipArchive;

type
  EXmindError = class(Exception);

  TXmindStatus = (xsOk,
    { Only the older content.xml is there }
    xsLegacyFormat,
    { The manifest says that the contents are encrypted }
    xsEncrypted,
    { No zip, no contents, or contents that cannot be read or written back }
    xsUnreadable,
    { The gate for zip archives has turned it down }
    xsRejected);

  TXmindDocument = class
  private
    FBaseline: TBytes;
    FBaselineText: string;
    FArchive: TZipArchive;
    FSheets: TJson;
    FMarked, FAddedMarked: Boolean;
    FAdded: TNamedBytesArray;
    function GetChanged: Boolean;
    function GetSheet(Index: Integer): TJson;
    function GetSheetCount: Integer;
    function IndexOfAdded(const Name: string): Integer;
    function ManifestWithAdded(out Data: TBytes): Boolean;
  public
    { Reads a file. The document is nil unless the status is xsOk, and Detail then says why
      in English, for a log. Nothing in a file raises an exception. }
    class function Open(const Bytes: TBytes; out Document: TXmindDocument;
      out Detail: string): TXmindStatus;
    { Only for Open: what it is given has passed every check }
    constructor CreateFrom(const Bytes: TBytes; Archive: TZipArchive; Sheets: TJson);
    { A new file with one sheet }
    constructor CreateNew(const SheetTitle, RootTitle: string);
    { A new file with these sheets, a list that the document takes }
    constructor CreateWith(Sheets: TJson);
    destructor Destroy; override;

    { The bytes for the file. They are the new baseline. Thumbnail counts when it is a PNG. }
    function Save(const Thumbnail: TBytes = nil): TBytes; overload;
    function Save(const Thumbnail: TBytes; NowUtc: TDateTime): TBytes; overload;
    { Says that the tree was edited. An edit is found without it too, by comparing. }
    procedure MarkChanged;
    { Puts another tree in the place of a sheet, and owns it }
    procedure ReplaceSheet(Index: Integer; Sheet: TJson);
    { Puts a sheet back from its text, for undo. This does not mark the document: with all
      edits undone it is saved as it was opened. }
    procedure RestoreSheet(Index: Integer; const Text: string);

    { These return the number of the new sheet, and False for what cannot be done. }
    function AddSheet(const Title, RootTitle: string): Integer;
    function RenameSheet(Index: Integer; const Title: string): Boolean;
    function DeleteSheet(Index: Integer): Boolean;

    { The names of the files in the archive, with those added since }
    procedure GetEntryNames(List: TStrings);
    function HasEntry(const Name: string): Boolean;
    function ReadEntry(const Name: string; out Data: TBytes): Boolean;
    { A picture below resources/ that goes into the archive with the next save }
    procedure AddEntry(const Name: string; const Data: TBytes);
    procedure RemoveAddedEntry(const Name: string);

    property Changed: Boolean read GetChanged;
    { The live source tree of a sheet }
    property Sheets[Index: Integer]: TJson read GetSheet; default;
    property SheetCount: Integer read GetSheetCount;
  end;

const
  XmindEngineVersion = '0.1.0';

var
  { What a new file names as its creator }
  XmindCreatorName: string = 'Arti Office';
  XmindCreatorVersion: string = XmindEngineVersion;

function NewTopic(const Title: string): TJson;
{ A sheet with one central topic and the default theme }
function NewSheet(const Title, RootTitle: string): TJson;
{ The time in the world, as the archive keeps it }
function UtcNow: TDateTime;

implementation

uses
  DateUtils, Office.ZipGate, Office.Xmind.Types, Office.Xmind.Theme;

function UtcNow: TDateTime;
begin
  Result := LocalTimeToUniversal(Now);
end;

function NewTopic(const Title: string): TJson;
begin
  Result := TJson.CreateObject;
  Result.Put('id', NewXmindId);
  Result.Put('title', Title);
end;

function NewSheet(const Title, RootTitle: string): TJson;
var
  Root: TJson;
begin
  Result := TJson.CreateObject;
  Result.Put('id', NewXmindId);
  Result.Put('class', 'sheet');
  Root := TJson.CreateObject;
  Root.Put('id', NewXmindId);
  Root.Put('class', 'topic');
  Root.Put('title', RootTitle);
  Result.Put('rootTopic', Root);
  Result.Put('title', Title);
  WriteSheetTheme(Result, DefaultThemeId);
end;

{ JSON in strict UTF-8. A mark at the start goes. }
function ParseStrict(const Bytes: TBytes): TJson;
var
  Text: string;
begin
  Text := TextOfBytes(Bytes);
  if not IsStrictUtf8(Text) then
    raise EJsonError.Create('the text is not UTF-8');
  if Copy(Text, 1, 3) = #$EF#$BB#$BF then
    Delete(Text, 1, 3);
  Result := TJson.Parse(Text);
end;

function MarksEncryption(Archive: TZipArchive): Boolean;
var
  Data: TBytes;
  Manifest, Entries: TJson;
  I: Integer;
begin
  Result := False;
  try
    if not Archive.Read(ManifestEntry, Data) then Exit;
    Manifest := ParseStrict(Data);
    try
      Entries := Member(Manifest, 'file-entries');
      if IsRecord(Entries) then
        for I := 0 to Entries.Count - 1 do
          if Member(Entries[I], 'encryption-data') <> nil then Exit(True);
    finally
      Manifest.Free;
    end;
  except
    { A manifest that cannot be read marks nothing. }
    on EZipError do;
    on EJsonError do;
  end;
end;

class function TXmindDocument.Open(const Bytes: TBytes; out Document: TXmindDocument;
  out Detail: string): TXmindStatus;
var
  Archive: TZipArchive;
  Content: TJson;
  Data: TBytes;
begin
  Document := nil;
  Detail := '';
  if ZipEntryCount(Bytes) < 0 then
  begin
    Detail := 'the file is not a zip archive';
    Exit(xsUnreadable);
  end;
  Archive := nil;
  Content := nil;
  try
    try
      CheckZip(Bytes, DefaultZipLimits);
    except
      on E: EZipError do
      begin
        Detail := E.Message;
        Exit(xsRejected);
      end;
    end;
    Result := xsUnreadable;
    Archive := TZipArchive.Create(Copy(Bytes));
    if (Archive.IndexOf(ContentEntry) < 0) or
      Archive.IsFolder(Archive.IndexOf(ContentEntry)) then
    begin
      if Archive.IndexOf(LegacyContentEntry) >= 0 then
      begin
        Detail := Format('the file has %s but no %s', [LegacyContentEntry, ContentEntry]);
        Exit(xsLegacyFormat);
      end;
      Detail := Format('the archive has no %s', [ContentEntry]);
      Exit;
    end;
    { Before the contents are read: what is encrypted is no JSON. }
    if MarksEncryption(Archive) then
    begin
      Detail := Format('%s marks the content as encrypted', [ManifestEntry]);
      Exit(xsEncrypted);
    end;
    try
      Archive.Read(ContentEntry, Data);
      Content := ParseStrict(Data);
    except
      on E: Exception do
      begin
        Detail := Format('%s cannot be parsed: %s', [ContentEntry, E.Message]);
        Exit;
      end;
    end;
    Detail := ContentProblem(Content);
    if Detail <> '' then
    begin
      Detail := ContentEntry + ': ' + Detail;
      Exit;
    end;
    if not Archive.CarriesEveryEntry then
    begin
      Detail := 'the archive has entries a save could not carry over by name';
      Exit;
    end;
    Document := TXmindDocument.CreateFrom(Copy(Bytes), Archive, Content);
    Archive := nil;
    Content := nil;
    Result := xsOk;
  finally
    Archive.Free;
    Content.Free;
  end;
end;

constructor TXmindDocument.CreateFrom(const Bytes: TBytes; Archive: TZipArchive; Sheets: TJson);
begin
  inherited Create;
  FBaseline := Bytes;
  FArchive := Archive;
  FSheets := Sheets;
  FBaselineText := Sheets.ToText;
end;

constructor TXmindDocument.CreateWith(Sheets: TJson);
var
  Problem: string;
  Metadata, Creator, Manifest, Entries: TJson;
begin
  inherited Create;
  FSheets := Sheets;
  Problem := ContentProblem(Sheets);
  if Problem <> '' then
    raise EXmindError.CreateFmt('xmind: cannot create, %s', [Problem]);
  Metadata := TJson.CreateObject;
  Manifest := TJson.CreateObject;
  try
    Creator := TJson.CreateObject;
    Creator.Put('name', XmindCreatorName);
    Creator.Put('version', XmindCreatorVersion);
    Metadata.Put('creator', Creator);
    Entries := TJson.CreateObject;
    Entries.Put(ContentEntry, TJson.CreateObject);
    Entries.Put(MetadataEntry, TJson.CreateObject);
    Manifest.Put('file-entries', Entries);
    FBaselineText := Sheets.ToText;
    FBaseline := BuildZip([NamedBytes(ContentEntry, FBaselineText),
      NamedBytes(MetadataEntry, Metadata.ToText), NamedBytes(ManifestEntry, Manifest.ToText)],
      UtcNow);
  finally
    Metadata.Free;
    Manifest.Free;
  end;
  FArchive := TZipArchive.Create(FBaseline);
end;

constructor TXmindDocument.CreateNew(const SheetTitle, RootTitle: string);
var
  List: TJson;
begin
  List := TJson.CreateArray;
  List.Add(NewSheet(SheetTitle, RootTitle));
  CreateWith(List);
end;

destructor TXmindDocument.Destroy;
begin
  FArchive.Free;
  FSheets.Free;
  inherited Destroy;
end;

function TXmindDocument.GetChanged: Boolean;
begin
  Result := FMarked or (FSheets.ToText <> FBaselineText);
end;

function TXmindDocument.GetSheet(Index: Integer): TJson;
begin
  if (Index < 0) or (Index >= FSheets.Count) then
    raise EXmindError.CreateFmt('xmind: there is no sheet %d', [Index]);
  Result := FSheets[Index];
end;

function TXmindDocument.GetSheetCount: Integer;
begin
  Result := FSheets.Count;
end;

procedure TXmindDocument.MarkChanged;
begin
  FMarked := True;
  FAddedMarked := False;
end;

procedure TXmindDocument.ReplaceSheet(Index: Integer; Sheet: TJson);
var
  List: TJson;
  Problem: string;
begin
  GetSheet(Index);
  List := TJson.CreateArray;
  try
    List.Add(Sheet);
    Problem := ContentProblem(List);
    if Problem <> '' then
      raise EXmindError.CreateFmt('xmind: %s', [Problem]);
    List.Extract(0);
  finally
    List.Free;
  end;
  FSheets.Delete(Index);
  FSheets.Insert(Index, Sheet);
  MarkChanged;
end;

procedure TXmindDocument.RestoreSheet(Index: Integer; const Text: string);
begin
  GetSheet(Index);
  FSheets.Insert(Index, TJson.Parse(Text));
  FSheets.Delete(Index + 1);
end;

function TXmindDocument.AddSheet(const Title, RootTitle: string): Integer;
begin
  FSheets.Add(NewSheet(Title, RootTitle));
  Result := FSheets.Count - 1;
end;

function TXmindDocument.RenameSheet(Index: Integer; const Title: string): Boolean;
begin
  Result := (Index >= 0) and (Index < FSheets.Count);
  if Result and not (IsText(FSheets[Index].Find('title')) and
    (FSheets[Index].Find('title').AsString = Title)) then
    FSheets[Index].Put('title', Title);
end;

function TXmindDocument.DeleteSheet(Index: Integer): Boolean;
begin
  { The last sheet stays: a file holds at least one. }
  Result := (Index >= 0) and (Index < FSheets.Count) and (FSheets.Count > 1);
  if Result then
    FSheets.Delete(Index);
end;

function TXmindDocument.IndexOfAdded(const Name: string): Integer;
begin
  for Result := 0 to High(FAdded) do
    if FAdded[Result].Name = Name then Exit;
  Result := -1;
end;

procedure TXmindDocument.GetEntryNames(List: TStrings);
var
  I: Integer;
begin
  List.Clear;
  for I := 0 to FArchive.Count - 1 do
    if not FArchive.IsFolder(I) then
      List.Add(FArchive.Parts[I].Name);
  for I := 0 to High(FAdded) do
    List.Add(FAdded[I].Name);
end;

function TXmindDocument.HasEntry(const Name: string): Boolean;
begin
  Result := (IndexOfAdded(Name) >= 0) or (FArchive.IndexOf(Name) >= 0);
end;

function TXmindDocument.ReadEntry(const Name: string; out Data: TBytes): Boolean;
var
  Index: Integer;
begin
  Index := IndexOfAdded(Name);
  if Index >= 0 then
  begin
    Data := Copy(FAdded[Index].Data);
    Exit(True);
  end;
  Result := FArchive.Read(Name, Data);
end;

procedure TXmindDocument.AddEntry(const Name: string; const Data: TBytes);
begin
  if not IsResourceEntry(Name) then
    raise EXmindError.CreateFmt('xmind: %s is not a resources entry', [Name]);
  if HasEntry(Name) then
    raise EXmindError.CreateFmt('xmind: the archive already has %s', [Name]);
  if Length(Data) = 0 then
    raise EXmindError.Create('xmind: an entry cannot be empty');
  if not FMarked then
    FAddedMarked := True;
  FMarked := True;
  SetLength(FAdded, Length(FAdded) + 1);
  FAdded[High(FAdded)] := NamedBytes(Name, Copy(Data));
end;

procedure TXmindDocument.RemoveAddedEntry(const Name: string);
var
  Index, I: Integer;
begin
  Index := IndexOfAdded(Name);
  if Index < 0 then Exit;
  for I := Index to High(FAdded) - 1 do
    FAdded[I] := FAdded[I + 1];
  SetLength(FAdded, High(FAdded));
  { When adding it was all that had changed, nothing has changed any more. }
  if FAddedMarked and (Length(FAdded) = 0) then
  begin
    FAddedMarked := False;
    FMarked := False;
  end;
end;

{ The manifest that lists the added pictures. One of another shape is left alone. }
function TXmindDocument.ManifestWithAdded(out Data: TBytes): Boolean;
var
  Manifest, Entries: TJson;
  I: Integer;
begin
  Result := False;
  if (Length(FAdded) = 0) or not FArchive.Read(ManifestEntry, Data) then Exit;
  try
    Manifest := ParseStrict(Data);
  except
    on EJsonError do Exit;
  end;
  try
    Entries := Member(Manifest, 'file-entries');
    if not IsRecord(Entries) then Exit;
    for I := 0 to High(FAdded) do
      if Entries.Find(FAdded[I].Name) = nil then
        Entries.Put(FAdded[I].Name, TJson.CreateObject);
    Data := BytesOfText(Manifest.ToText);
    Result := True;
  finally
    Manifest.Free;
  end;
end;

function IsPng(const Data: TBytes): Boolean;
const
  Signature: array[0..7] of Byte = ($89, $50, $4E, $47, $0D, $0A, $1A, $0A);
begin
  Result := (Length(Data) > 8) and CompareMem(@Data[0], @Signature[0], 8);
end;

function TXmindDocument.Save(const Thumbnail: TBytes): TBytes;
begin
  Result := Save(Thumbnail, UtcNow);
end;

function TXmindDocument.Save(const Thumbnail: TBytes; NowUtc: TDateTime): TBytes;
var
  Text, Problem: string;
  Parts: TNamedBytesArray;
  Manifest, Saved: TBytes;
  Archive: TZipArchive;
  I: Integer;

  procedure Put(const Part: TNamedBytes);
  begin
    SetLength(Parts, Length(Parts) + 1);
    Parts[High(Parts)] := Part;
  end;

begin
  Text := FSheets.ToText;
  if not FMarked and (Text = FBaselineText) then Exit(Copy(FBaseline));
  Problem := ContentProblem(FSheets);
  if Problem <> '' then
    raise EXmindError.CreateFmt('xmind: cannot save, %s', [Problem]);
  Parts := nil;
  Put(NamedBytes(ContentEntry, Text));
  if IsPng(Thumbnail) then
    Put(NamedBytes(ThumbnailEntry, Thumbnail));
  for I := 0 to High(FAdded) do
    Put(FAdded[I]);
  if ManifestWithAdded(Manifest) then
    Put(NamedBytes(ManifestEntry, Manifest));
  Saved := FArchive.Rewrite(Parts, NowUtc);
  Archive := TZipArchive.Create(Saved);
  FArchive.Free;
  FArchive := Archive;
  FBaseline := Saved;
  FBaselineText := Text;
  FMarked := False;
  FAddedMarked := False;
  FAdded := nil;
  Result := Copy(Saved);
end;

end.
