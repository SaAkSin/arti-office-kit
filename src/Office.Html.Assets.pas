{ The pictures of an HTML document: copies in the folder "assets" beside it, with the list that
  the original keeps of them, and a copy of the document that has its pictures in itself.
  From main/asset-lifecycle.ts and main/single-file-html.ts of apps/html. Pictures that nothing
  uses any more stay in the folder here, so that undoing finds them again. }
unit Office.Html.Assets;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes;

const
  AssetListName = '.genoffice-assets.json';

type
  EHtmlAssets = class(Exception);

  { A name in the text of a page that leads to a picture }
  TPictureName = record
    { What is replaced: the value of the attribute with its quotes, or all of url(...) }
    First, Last: Integer;
    Source: string;
    IsCss: Boolean;
    { Around the name: " or ' or &quot; or nothing }
    Quote: string;
  end;
  TPictureNames = array of TPictureName;

function FindPictures(const Html: string): TPictureNames;
{ The file that a name leads to, inside the folder of the document, or '' }
function PictureFile(const DocumentFile, Source: string): string;
{ Copies a picture into the folder. Returns the name for the page. }
function AddPictureFile(const DocumentFile, FileName: string): string;
function AddPicture(const DocumentFile, Name: string; const Data: TBytes): string;
{ Notes which pictures the document uses, after it was saved }
procedure NotePictures(const DocumentFile, Html: string);
{ The document moves to another folder: takes its pictures along and returns its new text. }
function TakePictures(const FromFile, ToFile, Html: string): string;
{ A copy with the pictures in it. Skipped gets the names of those that were not found. }
function SingleFileHtml(const Html, DocumentFile: string; Skipped: TStrings): string;
{ What to call the copy: page.single }
function SingleFileName(const Name: string): string;

implementation

uses
  Office.Json, Office.Html.Parser, Office.Html.Edit, Office.Html.Serve, Office.Pdf.Crypt,
  Office.Drawio.Xml;

const
  Folder = 'assets';

{ The pictures of a page }

procedure AddName(var Names: TPictureNames; First, Last: Integer; const Source, Quote: string;
  IsCss: Boolean);
begin
  SetLength(Names, Length(Names) + 1);
  Names[High(Names)].First := First;
  Names[High(Names)].Last := Last;
  Names[High(Names)].Source := Source;
  Names[High(Names)].Quote := Quote;
  Names[High(Names)].IsCss := IsCss;
end;

procedure AddTags(Node: THtmlNode; const Html: string; var Names: TPictureNames);
var
  I: Integer;
  Attr: THtmlAttr;
  Quote: string;
  Start: Integer;
begin
  if (Node.Kind = hkElement) and (Node.Tag = tgImg) and Node.HasPlace then
    for Attr in Node.Attrs do
      if (Attr.Name = 'src') and (Attr.Value <> '') then
      begin
        Quote := '';
        if (Attr.Last > Attr.First) and (Html[Attr.Last] in ['"', '''']) then
          Quote := Html[Attr.Last];
        Start := Attr.Last - Length(Attr.Value) - 2 * Length(Quote);
        if Copy(Html, Start + 1 + Length(Quote), Length(Attr.Value)) = Attr.Value then
          AddName(Names, Start, Attr.Last, HtmlDecode(Attr.Value, True), Quote, False);
      end;
  for I := 0 to Node.Count - 1 do
    AddTags(Node[I], Html, Names);
  if Node.Content <> nil then
    AddTags(Node.Content, Html, Names);
end;

procedure AddUrls(const Html: string; var Names: TPictureNames);
const
  Spaces = [' ', #9, #10, #13, #12];
  Quotes: array[0..5] of string = ('"', '''', '&quot;', '&#34;', '&#39;', '&apos;');
var
  Low, Quote, Each: string;
  At, Start, I, Finish: Integer;
begin
  Low := LowerCase(Html);
  At := 1;
  while True do
  begin
    Start := Pos('url(', Low, At);
    if Start = 0 then
      Exit;
    At := Start + 4;
    I := At;
    while (I <= Length(Html)) and (Html[I] in Spaces) do
      Inc(I);
    Quote := '';
    for Each in Quotes do
      if Copy(Low, I, Length(Each)) = Each then
        Quote := Each;
    Inc(I, Length(Quote));
    Finish := I;
    if Quote <> '' then
    begin
      Finish := Pos(Quote, Low, I);
      if (Finish = 0) or (Pos(#10, Copy(Html, I, Finish - I)) > 0) then
        Continue;
    end
    else
      while (Finish <= Length(Html)) and not (Html[Finish] in Spaces + [')', '"', '''']) do
        Inc(Finish);
    if Finish = I then
      Continue;
    At := Finish + Length(Quote);
    while (At <= Length(Html)) and (Html[At] in Spaces) do
      Inc(At);
    if (At > Length(Html)) or (Html[At] <> ')') then
    begin
      At := I;
      Continue;
    end;
    AddName(Names, Start - 1, At, Copy(Html, I, Finish - I), Copy(Html, I - Length(Quote),
      Length(Quote)), True);
  end;
end;

function FindPictures(const Html: string): TPictureNames;
var
  Tree: THtmlTree;
begin
  Result := nil;
  Tree := THtmlTree.Create(Html);
  try
    AddTags(Tree.Root, Html, Result);
  finally
    Tree.Free;
  end;
  AddUrls(Html, Result);
end;

function RenamePictures(const Html: string; const Names: TPictureNames; Map: TStringList): string;
var
  Order: array of Integer;
  I, J, Each, Index, Done: Integer;
  Value: string;
begin
  { In the order of the text }
  SetLength(Order, Length(Names));
  for I := 0 to High(Names) do
  begin
    J := I;
    while (J > 0) and (Names[Order[J - 1]].First > Names[I].First) do
    begin
      Order[J] := Order[J - 1];
      Dec(J);
    end;
    Order[J] := I;
  end;
  Result := '';
  Done := 0;
  for Each in Order do
  begin
    Index := Map.IndexOfName(Names[Each].Source);
    if (Index < 0) or (Names[Each].First < Done) then
      Continue;
    Value := Map.ValueFromIndex[Index];
    if Names[Each].IsCss then
      Value := 'url(' + Names[Each].Quote + Value + Names[Each].Quote + ')'
    else if Names[Each].Quote = '''' then
      Value := '''' + EscapeAttr(Value, '''') + ''''
    else
      Value := '"' + EscapeAttr(Value) + '"';
    Result := Result + Copy(Html, Done + 1, Names[Each].First - Done) + Value;
    Done := Names[Each].Last;
  end;
  Result := Result + Copy(Html, Done + 1, MaxInt);
end;

{ Files }

{ The name without %20 and the like, or '' when it leads out of the folder }
function LocalName(const Source: string): string;
var
  Name: string;
  I: Integer;
begin
  Result := '';
  Name := Trim(Source);
  if (Name = '') or (Pos(#0, Name) > 0) or (Pos('?', Name) > 0) or (Pos('#', Name) > 0) or
    (Name[1] in ['/', '\']) then
    Exit;
  { A scheme, such as http: or data:, or a drive }
  I := 1;
  while (I <= Length(Name)) and (Name[I] in ['a'..'z', 'A'..'Z', '0'..'9', '+', '.', '-']) do
    Inc(I);
  if (I > 1) and (I <= Length(Name)) and (Name[I] = ':') then
    Exit;
  Result := StringReplace(DecodePath(Name), '\', '/', [rfReplaceAll]);
  if (Pos(#0, Result) > 0) or not IsStrictUtf8(Result) then
    Result := '';
end;

function PictureFile(const DocumentFile, Source: string): string;
var
  Home, Name: string;
begin
  Result := '';
  Name := LocalName(Source);
  if (Name = '') or (DocumentFile = '') then
    Exit;
  Home := RealPath(ExtractFilePath(ExpandFileName(DocumentFile)));
  Name := RealPath(IncludeTrailingPathDelimiter(Home) + Name);
  if (Copy(Name, 1, Length(IncludeTrailingPathDelimiter(Home))) =
    IncludeTrailingPathDelimiter(Home)) and FileExists(Name) then
    Result := Name;
end;

function ReadBytes(const FileName: string): TBytes;
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(FileName, fmOpenRead or fmShareDenyNone);
  try
    SetLength(Result, Stream.Size);
    if Result <> nil then
      Stream.ReadBuffer(Result[0], Length(Result));
  finally
    Stream.Free;
  end;
end;

function DigestOf(const Data: TBytes): string;
var
  Text, Digest: string;
  I: Integer;
begin
  SetString(Text, PChar(Pointer(Data)), Length(Data));
  Digest := Sha2(Text, 256);
  Result := '';
  for I := 1 to Length(Digest) do
    Result := Result + LowerCase(IntToHex(Ord(Digest[I]), 2));
end;

function IsSafeName(const Name: string): Boolean;
begin
  Result := (Name <> '') and (Length(UTF8Decode(Name)) <= 180) and (Name <> '.') and
    (Name <> '..') and (Name <> AssetListName) and (Pos('/', Name) = 0) and
    (Pos('\', Name) = 0) and (Pos(#0, Name) = 0);
end;

function CleanName(const FileName: string): string;
var
  Name, Extension: string;
  I: Integer;
  WasBad, IsBad: Boolean;
begin
  Name := ExtractFileName(StringReplace(StringReplace(FileName, '\', '/', [rfReplaceAll]), ':',
    '_', [rfReplaceAll]));
  Extension := ExtractFileExt(Name);
  { A name such as .png has none. }
  if Extension = Name then
    Extension := '';
  SetLength(Name, Length(Name) - Length(Extension));
  if (Length(Extension) < 2) or (Length(Extension) > 11) then
    Extension := '';
  for I := 2 to Length(Extension) do
    if not (Extension[I] in ['a'..'z', 'A'..'Z', '0'..'9']) then
    begin
      Extension := '';
      Break;
    end;
  Result := '';
  WasBad := False;
  for I := 1 to Length(Name) do
  begin
    IsBad := Name[I] in [#0..' ', '/', '\', ':', '*', '?', '"', '<', '>', '|', '#', '%'];
    if not IsBad then
      Result := Result + Name[I]
    else if not WasBad then
      Result := Result + '_';
    WasBad := IsBad;
  end;
  while (Result <> '') and (Result[1] = '.') do
    Delete(Result, 1, 1);
  Result := UTF8Encode(Copy(UTF8Decode(Result), 1, 140 - Length(Extension)));
  while (Result <> '') and (Result[Length(Result)] in ['.', ' ']) do
    SetLength(Result, Length(Result) - 1);
  if Result = '' then
    Result := 'image';
  Result := Result + LowerCase(Extension);
end;

function FolderOf(const DocumentFile: string): string;
begin
  Result := ExtractFilePath(ExpandFileName(DocumentFile)) + Folder;
end;

procedure NeedFolder(const DocumentFile: string);
var
  Name: string;
begin
  Name := FolderOf(DocumentFile);
  if not DirectoryExists(Name) and not CreateDir(Name) then
    raise EHtmlAssets.Create('그림을 둘 assets 폴더를 만들지 못했습니다.');
  { Not through a link to somewhere else }
  if ExtractFilePath(RealPath(Name)) <>
    IncludeTrailingPathDelimiter(RealPath(ExtractFilePath(ExpandFileName(DocumentFile)))) then
    raise EHtmlAssets.Create('assets 폴더가 다른 곳을 가리키는 링크라서 그림을 넣지 않았습니다.');
end;

procedure WriteWhole(const FileName: string; const Data: TBytes);
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(FileName + '.~tmp', fmCreate);
  try
    if Data <> nil then
      Stream.WriteBuffer(Data[0], Length(Data));
  finally
    Stream.Free;
  end;
  if not RenameFile(FileName + '.~tmp', FileName) then
  begin
    SysUtils.DeleteFile(FileName + '.~tmp');
    raise EFCreateError.CreateFmt('Cannot write %s', [FileName]);
  end;
end;

{ The list }

type
  TAssetList = class
  private
    FFile, FKey, FBefore: string;
    FRoot: TJson;
    function ToText: string;
    { The names for the document in "documents" or "pending" }
    procedure SetNames(const Group: string; Names: TStringList);
    procedure GetNames(const Group: string; Names: TStringList);
  public
    constructor Create(const DocumentFile: string);
    destructor Destroy; override;
    function Owns(const Name: string): Boolean;
    procedure AddFile(const Name, Digest: string);
    procedure Save;
  end;

constructor TAssetList.Create(const DocumentFile: string);
var
  Data: TBytes;
  Text: string;
begin
  FFile := IncludeTrailingPathDelimiter(FolderOf(DocumentFile)) + AssetListName;
  FKey := ExtractFileName(DocumentFile);
  if FileExists(FFile) then
  begin
    Data := ReadBytes(FFile);
    SetString(Text, PChar(Pointer(Data)), Length(Data));
    try
      FRoot := TJson.Parse(Text);
    except
      on EJsonError do;
    end;
    if not IsNumber(Member(FRoot, 'version')) or (Member(FRoot, 'version').AsNumber <> 1) or
      not IsList(Member(FRoot, 'files')) then
      raise EHtmlAssets.Create('assets 폴더의 그림 목록을 읽을 수 없습니다.');
  end
  else
  begin
    FRoot := TJson.CreateObject;
    FRoot.Put('version', 1.0);
    FRoot.Put('files', TJson.CreateArray);
  end;
  if not IsRecord(FRoot.Find('documents')) then
    FRoot.Put('documents', TJson.CreateObject);
  if not IsRecord(FRoot.Find('pending')) then
    FRoot.Put('pending', TJson.CreateObject);
  FBefore := FRoot.ToText;
end;

destructor TAssetList.Destroy;
begin
  FRoot.Free;
  inherited;
end;

function TAssetList.Owns(const Name: string): Boolean;
var
  I: Integer;
  Files: TJson;
begin
  Files := FRoot.Find('files');
  for I := 0 to Files.Count - 1 do
    if TextOf(Member(Files[I], 'name')) = Name then
      Exit(True);
  Result := False;
end;

procedure TAssetList.AddFile(const Name, Digest: string);
var
  Files, Each: TJson;
  Names: TStringList;
  I: Integer;
begin
  Files := FRoot.Find('files');
  { Of a file that is gone }
  for I := Files.Count - 1 downto 0 do
    if TextOf(Member(Files[I], 'name')) = Name then
      Files.Delete(I);
  Each := TJson.CreateObject;
  Each.Put('name', Name);
  Each.Put('sha256', Digest);
  I := 0;
  while (I < Files.Count) and (TextOf(Member(Files[I], 'name')) < Name) do
    Inc(I);
  Files.Insert(I, Each);
  Names := TStringList.Create;
  try
    GetNames('pending', Names);
    Names.Add(Name);
    SetNames('pending', Names);
  finally
    Names.Free;
  end;
end;

procedure TAssetList.GetNames(const Group: string; Names: TStringList);
var
  List: TJson;
  I: Integer;
begin
  Names.CaseSensitive := True;
  Names.Sorted := True;
  Names.Duplicates := dupIgnore;
  List := Member(FRoot.Find(Group), FKey);
  if IsList(List) then
    for I := 0 to List.Count - 1 do
      if IsText(List[I]) then
        Names.Add(List[I].AsString);
end;

procedure TAssetList.SetNames(const Group: string; Names: TStringList);
var
  List: TJson;
  I: Integer;
begin
  if Names.Count = 0 then
  begin
    FRoot.Find(Group).Remove(FKey);
    Exit;
  end;
  List := TJson.CreateArray;
  for I := 0 to Names.Count - 1 do
    List.Add(TJson.CreateString(Names[I]));
  FRoot.Find(Group).Put(FKey, List);
end;

function TAssetList.ToText: string;

  procedure Write(Value: TJson; const Indent: string);
  var
    I: Integer;
    Ends: string;
  begin
    if not (Value.Kind in [jkArray, jkObject]) or (Value.Count = 0) then
    begin
      Result := Result + Value.ToText;
      Exit;
    end;
    if Value.Kind = jkArray then
      Ends := '[]'
    else
      Ends := '{}';
    Result := Result + Ends[1];
    for I := 0 to Value.Count - 1 do
    begin
      if I > 0 then
        Result := Result + ',';
      Result := Result + #10 + Indent + '  ';
      if Value.Kind = jkObject then
        Result := Result + QuoteJson(Value.Keys[I]) + ': ';
      Write(Value[I], Indent + '  ');
    end;
    Result := Result + #10 + Indent + Ends[2];
  end;

begin
  Result := '';
  Write(FRoot, '');
  Result := Result + #10;
end;

procedure TAssetList.Save;
begin
  if FRoot.ToText <> FBefore then
    WriteWhole(FFile, BytesOf(ToText));
end;

function AddPicture(const DocumentFile, Name: string; const Data: TBytes): string;
var
  List: TAssetList;
  Clean, Tried, Target: string;
  Number: Integer;
begin
  NeedFolder(DocumentFile);
  Clean := CleanName(Name);
  Tried := Clean;
  Number := 0;
  List := TAssetList.Create(DocumentFile);
  try
    Target := IncludeTrailingPathDelimiter(FolderOf(DocumentFile));
    while FileExists(Target + Tried) or DirectoryExists(Target + Tried) or List.Owns(Tried) do
    begin
      Inc(Number);
      Tried := ChangeFileExt(Clean, '') + '-' + IntToStr(Number) + ExtractFileExt(Clean);
    end;
    WriteWhole(Target + Tried, Data);
    List.AddFile(Tried, DigestOf(Data));
    try
      List.Save;
    except
      SysUtils.DeleteFile(Target + Tried);
      raise;
    end;
  finally
    List.Free;
  end;
  Result := Folder + '/' + Tried;
end;

function AddPictureFile(const DocumentFile, FileName: string): string;
begin
  Result := AddPicture(DocumentFile, ExtractFileName(FileName), ReadBytes(FileName));
end;

{ The name of a file in the folder, or '' }
function OwnName(const Source: string): string;
begin
  Result := LocalName(Source);
  if Copy(Result, 1, 2) = './' then
    Delete(Result, 1, 2);
  if SameText(Copy(Result, 1, Length(Folder) + 1), Folder + '/') and
    IsSafeName(Copy(Result, Length(Folder) + 2, MaxInt)) then
    Delete(Result, 1, Length(Folder) + 1)
  else
    Result := '';
end;

procedure NotePictures(const DocumentFile, Html: string);
var
  List: TAssetList;
  Each: TPictureName;
  Names: TStringList;
begin
  if not FileExists(IncludeTrailingPathDelimiter(FolderOf(DocumentFile)) + AssetListName) then
    Exit;
  Names := TStringList.Create;
  List := TAssetList.Create(DocumentFile);
  try
    List.SetNames('pending', Names);
    Names.CaseSensitive := True;
    Names.Sorted := True;
    Names.Duplicates := dupIgnore;
    for Each in FindPictures(Html) do
      if List.Owns(OwnName(Each.Source)) then
        Names.Add(OwnName(Each.Source));
    List.SetNames('documents', Names);
    List.Save;
  finally
    List.Free;
    Names.Free;
  end;
end;

function TakePictures(const FromFile, ToFile, Html: string): string;
var
  Names: TPictureNames;
  Each: TPictureName;
  Map, Copied: TStringList;
  Source: string;
begin
  Result := Html;
  if (FromFile = '') or (RealPath(ExtractFilePath(ExpandFileName(FromFile))) =
    RealPath(ExtractFilePath(ExpandFileName(ToFile)))) then
    Exit;
  Names := FindPictures(Html);
  Map := TStringList.Create;
  Copied := TStringList.Create;
  try
    Map.CaseSensitive := True;
    Copied.CaseSensitive := True;
    { A name can have = in it. }
    Map.NameValueSeparator := #1;
    Copied.NameValueSeparator := #1;
    for Each in Names do
    begin
      if Map.IndexOfName(Each.Source) >= 0 then
        Continue;
      Source := PictureFile(FromFile, Each.Source);
      if Source = '' then
        Continue;
      if Copied.IndexOfName(Source) < 0 then
        Copied.Add(Source + #1 + AddPictureFile(ToFile, Source));
      Map.Add(Each.Source + #1 + Copied.Values[Source]);
    end;
    if Map.Count > 0 then
      Result := RenamePictures(Html, Names, Map);
  finally
    Map.Free;
    Copied.Free;
  end;
end;

function DataUrl(const FileName: string): string;
var
  Data: TBytes;
  Kind: string;
begin
  Result := '';
  Data := ReadBytes(FileName);
  Kind := SniffAsset(Data);
  if (Kind = '') and SameText(ExtractFileExt(FileName), '.svg') then
    Kind := 'image/svg+xml';
  if Copy(Kind, 1, 6) = 'image/' then
    Result := 'data:' + Kind + ';base64,' + EncodeBase64(Data);
end;

function SingleFileHtml(const Html, DocumentFile: string; Skipped: TStrings): string;
var
  Names: TPictureNames;
  Each: TPictureName;
  Map: TStringList;
  FileName, Data: string;
  I: Integer;
begin
  Result := Html;
  if DocumentFile = '' then
    Exit;
  Names := FindPictures(Html);
  Map := TStringList.Create;
  try
    Map.CaseSensitive := True;
    Map.NameValueSeparator := #1;
    for Each in Names do
    begin
      if (Map.IndexOfName(Each.Source) >= 0) or (Skipped.IndexOf(Each.Source) >= 0) then
        Continue;
      { What a browser finds elsewhere stays. }
      I := 1;
      while (I <= Length(Each.Source)) and
        (Each.Source[I] in ['a'..'z', 'A'..'Z', '0'..'9', '+', '.', '-']) do
        Inc(I);
      if (Copy(Each.Source, 1, 2) = '//') or (I > 1) and (Copy(Each.Source, I, 1) = ':') then
        Continue;
      Data := '';
      FileName := PictureFile(DocumentFile, Each.Source);
      if FileName <> '' then
        Data := DataUrl(FileName);
      if Data = '' then
        Skipped.Add(Each.Source)
      else
        Map.Add(Each.Source + #1 + Data);
    end;
    if Map.Count > 0 then
      Result := RenamePictures(Html, Names, Map);
  finally
    Map.Free;
  end;
end;

function SingleFileName(const Name: string): string;
begin
  Result := Name;
  if SameText(ExtractFileExt(Result), '.single') then
    Result := ChangeFileExt(Result, '');
  Result := Result + '.single';
end;

end.
