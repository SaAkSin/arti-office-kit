{ A book in the EPUB format: opening it, its chapters and contents, changing them and saving. From
  open.ts, package.ts, toc.ts, fonts.ts, paths.ts and save.ts of packages/epub-engine, and for new
  books from write.ts of packages/pdf-structure.

  Whatever is not changed is saved with the very bytes that it had. }
unit Office.Epub.Book;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.ZipArchive, Office.Epub.Xml, Office.Epub.Chapter;

type
  { Broken or too large, no book at all, or one that only opens in the app of its store }
  TEpubRefusal = (erDamaged, erTooLarge, erNotEpub, erDrm);

  EEpubRefused = class(Exception)
    Reason: TEpubRefusal;
  end;

  TEpubItem = record
    Id, Href, Path, MediaType, Properties: string;
  end;

  TEpubSpineItem = record
    Path, MediaType: string;
    IsLinear: Boolean;
    { Every page of it is laid out by hand. It is not edited. }
    IsFixed: Boolean;
  end;

  TEpubTocEntry = record
    Title, Path, Fragment: string;
    { In the order of reading, or -1 }
    Chapter: Integer;
    { From 1 }
    Depth: Integer;
  end;

  TEpubPlace = record
    Chapter, Block, Offset: Integer;
  end;

  { Where a word was found: a block, or -1 for text that is not in one }
  TEpubHit = record
    Chapter, Block, Offset, Length: Integer;
    { What is around it, and where the word begins in that }
    Around: string;
    At: Integer;
  end;
  TEpubHits = array of TEpubHit;

  TEpubBook = class
  private type
    TPiece = record
      Chapter: Integer;
      Before, After: string;
    end;
    TStep = class
      Name: string;
      Pieces: array of TPiece;
      Before, After: TEpubPlace;
      Time: QWord;
      IsTyping: Boolean;
    end;
    TFont = record
      Path: string;
      Key: TBytes;
      Limit: Integer;
    end;
    TLoaded = record
      IsRead: Boolean;
      Text, Saved: string;
      Encoding: TEpubEncoding;
      IsValid: Boolean;
      Tree: TEpubChapter;
      { Goes up with every change }
      Version: Integer;
    end;
  private
    FZip: TZipArchive;
    FNames: TStringList;
    FOpfPath, FTitle, FCreator, FLanguage, FUnique, FVersion, FDirection: string;
    FIsFixed, FIsVertical: Boolean;
    FManifest: array of TEpubItem;
    FSpine: array of TEpubSpineItem;
    FChapters: array of TLoaded;
    FToc: array of TEpubTocEntry;
    FFonts: array of TFont;
    FUndo, FRedo: TObjectList;
    FStep: TStep;
    FDepth: Integer;
    FSavedStep: TObject;
    FCaret: TEpubPlace;
    FOnChange: TNotifyEvent;
    procedure Open(const Bytes: TBytes);
    procedure ReadPackage;
    procedure ReadEncryption(Root: TEpubNode);
    procedure ReadToc;
    procedure ReadDirection;
    function TextOf(const Path: string; out Text: string): Boolean;
    procedure AddToc(const Title, Base, Href: string; Depth: Integer);
    procedure Load(Index: Integer);
    procedure PutText(Index: Integer; const Text: string);
    procedure Go(From, Target: TObjectList; IsBack: Boolean);
    function GetToc(Index: Integer): TEpubTocEntry;
    function GetSpine(Index: Integer): TEpubSpineItem;
    function GetItem(Index: Integer): TEpubItem;
    function GetModified: Boolean;
  public
    { Raises EEpubRefused }
    constructor Create(const Bytes: TBytes);
    destructor Destroy; override;
    { The name of the file as the archive has it, or nothing }
    function FindFile(const Path: string): string;
    { Any file, with fonts made readable }
    function ReadFile(const Path: string; out Data: TBytes): Boolean;
    function MediaTypeOf(const Path: string): string;
    { Chapters in the order of reading }
    function ChapterCount: Integer;
    property Chapters[Index: Integer]: TEpubSpineItem read GetSpine;
    function IndexOfChapter(const Path: string): Integer;
    { The chapter as a tree. It stays until the chapter changes. }
    function Tree(Index: Integer): TEpubChapter;
    function VersionOf(Index: Integer): Integer;
    function SourceOf(Index: Integer): string;
    { Why a chapter cannot be edited, or nothing }
    function WhyLocked(Index: Integer): string;
    { All that changes within is one step for undoing. Caret goes along. }
    procedure BeginStep(const Name: string; IsTyping: Boolean = False);
    procedure EndStep;
    { Puts everything back since BeginStep }
    procedure DropStep;
    procedure Change(Index: Integer; const Ranges: TEpubRanges);
    procedure SetSource(Index: Integer; const Text: string);
    procedure Undo;
    procedure Redo;
    function CanUndo: Boolean;
    function CanRedo: Boolean;
    function UndoName: string;
    function RedoName: string;
    { All bytes of the book as it is now. NowUtc is written into the book. }
    function Save(NowUtc: TDateTime): TBytes;
    procedure Saved;
    { Another book made of the files of this one, with some that are different and a new
      identifier. Fonts that need the identifier are made to fit it. }
    function Republish(const Changed: TNamedBytesArray; const NewIdentifier: string;
      NowUtc: TDateTime): TBytes;
    { All files that the package lists. That of the spine has "ncx-of-spine" as a property. }
    function ItemCount: Integer;
    property Items[Index: Integer]: TEpubItem read GetItem;
    function TocCount: Integer;
    property Toc[Index: Integer]: TEpubTocEntry read GetToc;
    { The whole text in the order of reading }
    function Text: string;
    function Find(const What: string; MatchCase, WholeWords: Boolean;
      Limit: Integer = 500): TEpubHits;
    { How often it was replaced }
    function ReplaceAll(const What, Text: string; MatchCase, WholeWords: Boolean): Integer;
    function ReplaceHit(const Hit: TEpubHit; const Text: string): Boolean;
    { Where the caret is. Undoing sets it. }
    property Caret: TEpubPlace read FCaret write FCaret;
    property Title: string read FTitle;
    property Creator: string read FCreator;
    property Language: string read FLanguage;
    property Version: string read FVersion;
    property Identifier: string read FUnique;
    property PackagePath: string read FOpfPath;
    property IsFixed: Boolean read FIsFixed;
    property IsVertical: Boolean read FIsVertical;
    { ltr, rtl or nothing }
    property Direction: string read FDirection;
    property Modified: Boolean read GetModified;
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
  end;

  { For new books }
  TNewChapter = record
    Title: string;
    { What goes into the body, as XHTML }
    Body: string;
  end;
  TNewHeading = record
    Level, Chapter: Integer;
    Id, Text: string;
  end;
  TNewBook = record
    Title, Creator, Language, Identifier: string;
    Chapters: array of TNewChapter;
    { For the table of contents }
    Headings: array of TNewHeading;
    { With names such as images/1.png }
    Pictures: TNamedBytesArray;
    { A PNG or JPEG file, or nil }
    Cover: TBytes;
  end;

function BuildEpub(const Book: TNewBook; NowUtc: TDateTime): TBytes;
{ An empty one to begin with }
function BlankEpub(const Title, ChapterTitle: string; NowUtc: TDateTime): TBytes;

{ A path within the archive from a link within one of its files. False for links that lead
  elsewhere. }
function ResolveHref(const Base, Href: string; out Path, Fragment: string): Boolean;
function RefusalText(Reason: TEpubRefusal): string;
{ The package document with the time of its last change }
function StampedPackage(const Text, Time: string): string;
{ The time as a package says it }
function EpubStamp(NowUtc: TDateTime): string;
{ A file of the package for its places. Names of characters that XML does not know are read over. }
function ParsePackage(const Text: string): TEpubNode;
function EpubPlace(Chapter, Block, Offset: Integer): TEpubPlace;

implementation

uses
  Math, DateUtils, sha1, Office.ZipGate, Office.Drawio.Xml, Office.Markdown.Inline;

const
  Idpf = 'http://www.idpf.org/2008/embedding';
  Adobe = 'http://ns.adobe.com/pdf/enc#RC';
  Xhtml = 'application/xhtml+xml';
  ContainerPath = 'META-INF/container.xml';

procedure Refuse(Reason: TEpubRefusal; const Detail: string);
var
  E: EEpubRefused;
begin
  E := EEpubRefused.Create(Detail);
  E.Reason := Reason;
  raise E;
end;

function RefusalText(Reason: TEpubRefusal): string;
begin
  case Reason of
    erDamaged: Result := '파일이 손상되어 열 수 없습니다.';
    erTooLarge: Result := '파일이 너무 커서 열 수 없습니다.';
    erDrm: Result := '복사 방지가 걸린 책입니다. 책을 산 서점의 앱에서만 열 수 있습니다.';
  else
    Result := 'EPUB 파일이 아니거나 손상된 파일입니다.';
  end;
end;

function EpubPlace(Chapter, Block, Offset: Integer): TEpubPlace;
begin
  Result.Chapter := Chapter;
  Result.Block := Block;
  Result.Offset := Offset;
end;

function CleanPath(const Path: string): string;
var
  Steps: TStringArray;
  Clean: TStringList;
  I: Integer;
begin
  Steps := Path.Split(['/']);
  Clean := TStringList.Create;
  for I := 0 to High(Steps) do
    if Steps[I] = '..' then
    begin
      if Clean.Count > 0 then
        Clean.Delete(Clean.Count - 1);
    end
    else if (Steps[I] <> '') and (Steps[I] <> '.') then
      Clean.Add(Steps[I]);
  Result := '';
  for I := 0 to Clean.Count - 1 do
  begin
    if I > 0 then
      Result := Result + '/';
    Result := Result + Clean[I];
  end;
  Clean.Free;
end;

function Decoded(const Text: string): string;
begin
  try
    Result := DecodeUri(Text);
  except
    on E: Exception do
      Result := Text;
  end;
end;

function HasScheme(const Href: string): Boolean;
var
  I: Integer;
begin
  Result := (Length(Href) > 1) and (Href[1] in ['/', '\']) and (Href[2] in ['/', '\']);
  if (Href = '') or not (Href[1] in ['a'..'z', 'A'..'Z']) then Exit;
  I := 1;
  while (I <= Length(Href)) and (Href[I] in ['a'..'z', 'A'..'Z', '0'..'9', '+', '.', '-']) do
    Inc(I);
  Result := Result or (I <= Length(Href)) and (Href[I] = ':');
end;

function ResolveHref(const Base, Href: string; out Path, Fragment: string): Boolean;
var
  S: string;
  P: Integer;
begin
  Path := '';
  Fragment := '';
  S := Trim(Href);
  if HasScheme(S) then Exit(False);
  Result := True;
  P := Pos('#', S);
  if P > 0 then
  begin
    Fragment := Decoded(Copy(S, P + 1, MaxInt));
    S := Copy(S, 1, P - 1);
  end;
  P := Pos('?', S);
  if P > 0 then
    S := Copy(S, 1, P - 1);
  if S = '' then
  begin
    Path := CleanPath(Base);
    Exit;
  end;
  S := Decoded(S);
  if S[1] <> '/' then
    S := Copy(Base, 1, LastDelimiter('/', Base)) + S;
  Path := CleanPath(S);
end;

{ TEpubBook }

constructor TEpubBook.Create(const Bytes: TBytes);
begin
  inherited Create;
  FNames := TStringList.Create;
  FUndo := TObjectList.Create(True);
  FRedo := TObjectList.Create(True);
  Open(Bytes);
end;

destructor TEpubBook.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(FChapters) do
    FChapters[I].Tree.Free;
  FStep.Free;
  FUndo.Free;
  FRedo.Free;
  FNames.Free;
  FZip.Free;
  inherited;
end;

function TEpubBook.FindFile(const Path: string): string;
var
  Clean: string;
  I: Integer;
begin
  Clean := CleanPath(Path);
  Result := '';
  { Some programs do not write names in the same letters everywhere. }
  if not FNames.Find(LowerCase(Clean), I) then Exit;
  while (I > 0) and (FNames[I - 1] = LowerCase(Clean)) do
    Dec(I);
  Result := FZip.Parts[PtrInt(FNames.Objects[I])].Name;
  while (I < FNames.Count) and (FNames[I] = LowerCase(Clean)) do
  begin
    if FZip.Parts[PtrInt(FNames.Objects[I])].Name = Clean then Exit(Clean);
    Inc(I);
  end;
end;

function TEpubBook.ReadFile(const Path: string; out Data: TBytes): Boolean;
var
  Name: string;
  I, K: Integer;
begin
  Data := nil;
  Name := FindFile(Path);
  Result := (Name <> '') and FZip.Read(Name, Data);
  if not Result then Exit;
  for I := 0 to High(FFonts) do
    if (FFonts[I].Path = Name) and (FFonts[I].Key <> nil) then
    begin
      Data := Copy(Data);
      for K := 0 to Min(High(Data), FFonts[I].Limit - 1) do
        Data[K] := Data[K] xor FFonts[I].Key[K mod Length(FFonts[I].Key)];
      Exit;
    end;
end;

function TEpubBook.TextOf(const Path: string; out Text: string): Boolean;
var
  Data: TBytes;
  Encoding: TEpubEncoding;
  IsValid: Boolean;
begin
  Text := '';
  Result := ReadFile(Path, Data);
  if Result then
    Text := DecodeChapter(Data, Encoding, IsValid);
end;

function ParseOr(const Text, Path: string): TEpubNode;
begin
  Result := nil;
  try
    Result := ParseEpubXml(Text);
  except
    on E: EEpubXml do
      Refuse(erNotEpub, Path + ' is not well-formed XML: ' + E.Message);
  end;
end;

function FindAll(Root: TEpubNode; const Local: string): TEpubNodes;
var
  I, K: Integer;
  More: TEpubNodes;
begin
  Result := nil;
  if Root.Local = Local then
  begin
    SetLength(Result, 1);
    Result[0] := Root;
  end;
  for I := 0 to High(Root.Items) do
    if Root.Items[I].Kind = nkElement then
    begin
      More := FindAll(Root.Items[I], Local);
      for K := 0 to High(More) do
      begin
        SetLength(Result, Length(Result) + 1);
        Result[High(Result)] := More[K];
      end;
    end;
end;

procedure TEpubBook.Open(const Bytes: TBytes);
var
  I: Integer;
  Text, Fragment: string;
  Root: TEpubNode;
  Files: TEpubNodes;
begin
  try
    CheckZip(Bytes, DefaultZipLimits);
    FZip := TZipArchive.Create(Bytes);
  except
    on E: Exception do
      if Pos('too large', E.Message) + Pos('limit', E.Message) + Pos('too many', E.Message) > 0
        then
        Refuse(erTooLarge, E.Message)
      else
        Refuse(erDamaged, E.Message);
  end;
  for I := 0 to FZip.Count - 1 do
    if not FZip.IsFolder(I) then
      FNames.AddObject(LowerCase(FZip.Parts[I].Name), TObject(PtrInt(I)));
  FNames.CaseSensitive := True;
  FNames.Sorted := True;
  if not TextOf(ContainerPath, Text) then
    Refuse(erNotEpub, 'the archive has no ' + ContainerPath);
  Root := ParseOr(Text, ContainerPath);
  try
    Files := FindAll(Root, 'rootfile');
    Text := '';
    for I := High(Files) downto 0 do
      if (Files[I].Attribute('full-path') <> '') and ((Text = '') or (I = 0) and
        (Files[I].Attribute('media-type') <> '') or
        (Trim(Files[I].Attribute('media-type')) = 'application/oebps-package+xml')) then
        Text := Files[I].Attribute('full-path');
    if not ResolveHref('', Text, FOpfPath, Fragment) or (FOpfPath = '') then
      Refuse(erNotEpub, ContainerPath + ' names no package document');
  finally
    Root.Free;
  end;
  if FindFile(FOpfPath) = '' then
    Refuse(erNotEpub, 'the package document is missing');
  FOpfPath := FindFile(FOpfPath);
  if FindFile('META-INF/rights.xml') <> '' then
    Refuse(erDrm, 'the archive has META-INF/rights.xml');
  if TextOf('META-INF/encryption.xml', Text) then
  begin
    Root := ParseOr(Text, 'META-INF/encryption.xml');
    try
      ReadEncryption(Root);
    finally
      Root.Free;
    end;
  end;
  ReadPackage;
  ReadToc;
  ReadDirection;
  FCaret := EpubPlace(0, 0, 0);
end;

{ Fonts may be hidden in two ways that are known. Anything else that is encrypted is a lock. }
procedure TEpubBook.ReadEncryption(Root: TEpubNode);
var
  Methods, Datas, Refs: TEpubNodes;
  I, K: Integer;
  Method, Path, Fragment: string;

  procedure Check(const Name: string);
  begin
    if (Name <> Idpf) and (Name <> Adobe) then
      Refuse(erDrm, 'encryption algorithm ' + Name);
  end;

begin
  Methods := FindAll(Root, 'EncryptionMethod');
  for I := 0 to High(Methods) do
    Check(Trim(Methods[I].Attribute('Algorithm')));
  Datas := FindAll(Root, 'EncryptedData');
  for I := 0 to High(Datas) do
  begin
    Methods := Datas[I].Children('EncryptionMethod');
    Method := '';
    if Methods <> nil then
      Method := Trim(Methods[0].Attribute('Algorithm'));
    Check(Method);
    Refs := FindAll(Datas[I], 'CipherReference');
    for K := 0 to High(Refs) do
      if ResolveHref('', Refs[K].Attribute('URI'), Path, Fragment) and (FindFile(Path) <> '') then
      begin
        SetLength(FFonts, Length(FFonts) + 1);
        FFonts[High(FFonts)].Path := FindFile(Path);
        FFonts[High(FFonts)].Limit := 1040;
        if Method = Adobe then
          FFonts[High(FFonts)].Limit := 1024;
      end;
  end;
end;

{ The identifier of the book is the key. }
function FontKey(const Identifier: string; IsAdobe: Boolean): TBytes;
var
  S: string;
  I: Integer;
  Digest: TSHA1Digest;
begin
  Result := nil;
  S := '';
  if IsAdobe then
  begin
    S := Trim(Identifier);
    if SameText(Copy(S, 1, 9), 'urn:uuid:') then
      System.Delete(S, 1, 9);
    S := StringReplace(StringReplace(StringReplace(S, '-', '', [rfReplaceAll]), '{', '', []), '}',
      '', []);
    if Length(S) <> 32 then Exit;
    SetLength(Result, 16);
    for I := 0 to 15 do
      Result[I] := StrToIntDef('$' + Copy(S, I * 2 + 1, 2), 0);
    Exit;
  end;
  for I := 1 to Length(Identifier) do
    if not (Identifier[I] in [#9, #10, #13, ' ']) then
      S := S + Identifier[I];
  Digest := SHA1String(S);
  SetLength(Result, 20);
  Move(Digest, Result[0], 20);
end;

procedure TEpubBook.ReadPackage;
var
  Root, Manifest, Spine, Meta: TEpubNode;
  List, Ids: TEpubNodes;
  I, K: Integer;
  Text, Fragment, MainId, Layout: string;
  Item: TEpubItem;

  function One(const Local: string): TEpubNode;
  var
    Found: TEpubNodes;
  begin
    Result := nil;
    Found := Root.Children(Local);
    if Found <> nil then
      Result := Found[0];
  end;

  function Listed(const What, Within: string): Boolean;
  begin
    Result := Pos(' ' + What + ' ', ' ' + CollapseSpace(Within) + ' ') > 0;
  end;

begin
  TextOf(FOpfPath, Text);
  Root := ParseOr(Text, FOpfPath);
  try
    if Root.Local <> 'package' then
      Refuse(erNotEpub, FOpfPath + ' is not a package document');
    Manifest := One('manifest');
    Spine := One('spine');
    if Manifest = nil then
      Refuse(erNotEpub, FOpfPath + ' has no manifest');
    if Spine = nil then
      Refuse(erNotEpub, FOpfPath + ' has no spine');
    FVersion := Trim(Root.Attribute('version'));
    Meta := One('metadata');
    Layout := '';
    if Meta <> nil then
    begin
      MainId := '';
      List := FindAll(Meta, 'meta');
      for I := High(List) downto 0 do
      begin
        if (List[I].Attribute('property') = 'title-type') and (Trim(List[I].Text) = 'main') then
          MainId := StringReplace(Trim(List[I].Attribute('refines')), '#', '', []);
        if (List[I].Attribute('property') = 'rendition:layout') and not List[I].Has('refines')
          then
          Layout := CollapseSpace(List[I].Text);
        if (List[I].Attribute('name') = 'primary-writing-mode') and
          (Pos('vertical-', LowerCase(Trim(List[I].Attribute('content')))) = 1) then
          FIsVertical := True;
      end;
      List := FindAll(Meta, 'title');
      if List <> nil then
        FTitle := Trim(List[0].Text);
      for I := High(List) downto 0 do
        if (MainId <> '') and (List[I].Attribute('id') = MainId) then
          FTitle := Trim(List[I].Text);
      List := FindAll(Meta, 'creator');
      for I := 0 to High(List) do
      begin
        if I > 0 then
          FCreator := FCreator + ', ';
        FCreator := FCreator + Trim(List[I].Text);
      end;
      List := FindAll(Meta, 'language');
      if List <> nil then
        FLanguage := Trim(List[0].Text);
      Ids := FindAll(Meta, 'identifier');
      for I := 0 to High(Ids) do
        if (Ids[I].Attribute('id') <> '') and (Ids[I].Attribute('id') =
          Trim(Root.Attribute('unique-identifier'))) and (FUnique = '') then
          FUnique := Trim(Ids[I].Text);
      for I := 0 to High(FFonts) do
      begin
        FFonts[I].Key := FontKey(FUnique, FFonts[I].Limit = 1024);
        if (FUnique = '') or (FFonts[I].Key = nil) then
          for K := High(Ids) downto 0 do
            if FontKey(Ids[K].Text, FFonts[I].Limit = 1024) <> nil then
              FFonts[I].Key := FontKey(Trim(Ids[K].Text), FFonts[I].Limit = 1024);
      end;
    end;
    FIsFixed := Layout = 'pre-paginated';
    List := Manifest.Children('item');
    for I := 0 to High(List) do
    begin
      if not List[I].Has('href') then Continue;
      Item.Id := List[I].Attribute('id');
      Item.Href := List[I].Attribute('href');
      Item.MediaType := Trim(List[I].Attribute('media-type'));
      Item.Properties := List[I].Attribute('properties');
      if not ResolveHref(FOpfPath, Item.Href, Item.Path, Fragment) then
        Item.Path := ''
      else if FindFile(Item.Path) <> '' then
        Item.Path := FindFile(Item.Path);
      SetLength(FManifest, Length(FManifest) + 1);
      FManifest[High(FManifest)] := Item;
    end;
    List := Spine.Children('itemref');
    for I := 0 to High(List) do
      for K := 0 to High(FManifest) do
        if FManifest[K].Id = Trim(List[I].Attribute('idref')) then
        begin
          if (FManifest[K].Path = '') or (FindFile(FManifest[K].Path) = '') then Break;
          SetLength(FSpine, Length(FSpine) + 1);
          with FSpine[High(FSpine)] do
          begin
            Path := FManifest[K].Path;
            MediaType := FManifest[K].MediaType;
            IsLinear := Trim(List[I].Attribute('linear')) <> 'no';
            Text := List[I].Attribute('properties');
            IsFixed := FIsFixed or Listed('rendition:layout-pre-paginated', Text);
          end;
          Break;
        end;
    if FSpine = nil then
      Refuse(erNotEpub, FOpfPath + ' has no chapter in the archive');
    SetLength(FChapters, Length(FSpine));
    Text := Trim(Spine.Attribute('page-progression-direction'));
    if (Text = 'rtl') or (Text = 'ltr') then
      FDirection := Text;
    { For the table of contents }
    for K := 0 to High(FManifest) do
      if (Spine.Attribute('toc') <> '') and (FManifest[K].Id = Trim(Spine.Attribute('toc'))) then
        FManifest[K].Properties := FManifest[K].Properties + ' ncx-of-spine';
  finally
    Root.Free;
  end;
end;

procedure TEpubBook.AddToc(const Title, Base, Href: string; Depth: Integer);
var
  Entry: TEpubTocEntry;
begin
  Entry := Default(TEpubTocEntry);
  Entry.Title := Title;
  Entry.Depth := Depth;
  Entry.Chapter := -1;
  if (Href <> #0) and ResolveHref(Base, Href, Entry.Path, Entry.Fragment) then
  begin
    if FindFile(Entry.Path) <> '' then
      Entry.Path := FindFile(Entry.Path);
    Entry.Chapter := IndexOfChapter(Entry.Path);
  end;
  if (Entry.Title = '') and (Entry.Path = '') then Exit;
  SetLength(FToc, Length(FToc) + 1);
  FToc[High(FToc)] := Entry;
end;

procedure TEpubBook.ReadToc;
var
  I, K: Integer;
  Text: string;
  Root: TEpubNode;
  Navs: TEpubNodes;

  function Parse(const Text: string): TEpubNode;
  begin
    try
      Result := ParseEpubXml(Text);
    except
      on E: EEpubXml do
        Result := ParseEpubHtml(Text);
    end;
  end;

  function LabelOf(Node: TEpubNode): string;
  var
    Pictures: TEpubNodes;
    J: Integer;
  begin
    Result := CollapseSpace(Node.Text(False));
    if Result = '' then
      Result := Trim(Node.Attribute('title'));
    if Result <> '' then Exit;
    Pictures := FindAll(Node, 'img');
    for J := 0 to High(Pictures) do
      if Result = '' then
        Result := Trim(Pictures[J].Attribute('alt'));
  end;

  procedure ReadList(List: TEpubNode; const Path: string; Depth: Integer);
  var
    Rows, Parts, Below: TEpubNodes;
    J, M: Integer;
    Href: string;
  begin
    Rows := List.Children('li');
    for J := 0 to High(Rows) do
    begin
      Parts := Rows[J].Children;
      for M := 0 to High(Parts) do
        if (Parts[M].Local = 'a') or (Parts[M].Local = 'span') then
        begin
          Href := #0;
          if (Parts[M].Local = 'a') and Parts[M].Has('href') then
            Href := Parts[M].Attribute('href');
          AddToc(LabelOf(Parts[M]), Path, Href, Depth);
          Break;
        end;
      Below := Rows[J].Children('ol');
      if Below <> nil then
        ReadList(Below[0], Path, Depth + 1);
    end;
  end;

  procedure ReadPoints(Node: TEpubNode; const Path: string; Depth: Integer);
  var
    Points, Parts: TEpubNodes;
    J: Integer;
    Title, Href: string;
  begin
    Points := Node.Children('navpoint');
    for J := 0 to High(Points) do
    begin
      Title := '';
      Parts := Points[J].Children('navlabel');
      if (Parts <> nil) and (Parts[0].Children('text') <> nil) then
        Title := CollapseSpace(Parts[0].Children('text')[0].Text(False));
      Href := #0;
      Parts := Points[J].Children('content');
      if (Parts <> nil) and Parts[0].Has('src') then
        Href := Parts[0].Attribute('src');
      AddToc(Title, Path, Href, Depth);
      ReadPoints(Points[J], Path, Depth + 1);
    end;
  end;

  function FirstHeading(Node: TEpubNode): string;
  var
    J: Integer;
  begin
    Result := '';
    if (Node.Kind = nkElement) and (Length(Node.Local) = 2) and (Node.Local[1] = 'h') and
      (Node.Local[2] in ['1'..'6']) then
      Result := CollapseSpace(Node.Text(False));
    for J := 0 to High(Node.Items) do
      if Result = '' then
        Result := FirstHeading(Node.Items[J]);
  end;

  function HasWord(const Word, Text: string): Boolean;
  begin
    Result := Pos(' ' + Word + ' ', ' ' + CollapseSpace(Text) + ' ') > 0;
  end;

  procedure ReadNcx(OnlyNamed: Boolean);
  var
    J: Integer;
    Map: TEpubNode;
  begin
    for J := 0 to High(FManifest) do
      if (FToc = nil) and (HasWord('ncx-of-spine', FManifest[J].Properties) or not OnlyNamed and
        (FManifest[J].MediaType = 'application/x-dtbncx+xml')) and
        TextOf(FManifest[J].Path, Text) then
      begin
        Root := Parse(Text);
        Map := Root.Find('navmap');
        if Map <> nil then
          ReadPoints(Map, FManifest[J].Path, 1);
        Root.Free;
        Exit;
      end;
  end;

begin
  for I := 0 to High(FManifest) do
    if HasWord('nav', FManifest[I].Properties) and TextOf(FManifest[I].Path, Text) then
    begin
      Root := Parse(Text);
      Navs := FindAll(Root, 'nav');
      for K := 0 to High(Navs) do
        if HasWord('toc', Navs[K].Attribute('epub:type')) or HasWord('toc',
          Navs[K].Attribute('type')) then
        begin
          if Navs[K].Find('ol') <> nil then
            ReadList(Navs[K].Find('ol'), FManifest[I].Path, 1);
          Break;
        end;
      Root.Free;
      Break;
    end;
  if FToc = nil then
    ReadNcx(True);
  if FToc = nil then
    ReadNcx(False);
  if FToc <> nil then Exit;
  for I := 0 to High(FSpine) do
  begin
    TextOf(FSpine[I].Path, Text);
    Root := Parse(Text);
    Text := FirstHeading(Root);
    Root.Free;
    if Text = '' then
      Text := Copy(FSpine[I].Path, LastDelimiter('/', FSpine[I].Path) + 1, MaxInt);
    AddToc(Text, '', EncodeUri(FSpine[I].Path), 1);
    FToc[High(FToc)].Path := FSpine[I].Path;
    FToc[High(FToc)].Chapter := I;
  end;
end;

{ Books that are written from the top down say so in their styles. }
procedure TEpubBook.ReadDirection;
var
  I, P: Integer;
  Text: string;
begin
  for I := 0 to High(FManifest) do
  begin
    if FIsVertical then Exit;
    if (FManifest[I].MediaType <> 'text/css') or not TextOf(FManifest[I].Path, Text) then
      Continue;
    Text := LowerCase(Text);
    { Comments do not count. }
    P := Pos('/*', Text);
    while P > 0 do
    begin
      if Pos('*/', Text, P + 2) = 0 then
        SetLength(Text, P - 1)
      else
        System.Delete(Text, P, Pos('*/', Text, P + 2) + 2 - P);
      P := Pos('/*', Text);
    end;
    P := Pos('writing-mode', Text);
    while P > 0 do
    begin
      Inc(P, 12);
      while (P <= Length(Text)) and (Text[P] in [#9, #10, #13, ' ', ':']) do
        Inc(P);
      FIsVertical := FIsVertical or (Copy(Text, P, 9) = 'vertical-');
      P := Pos('writing-mode', Text, P);
    end;
  end;
end;

function TEpubBook.MediaTypeOf(const Path: string): string;
var
  I: Integer;
begin
  for I := 0 to High(FManifest) do
    if FManifest[I].Path = Path then Exit(FManifest[I].MediaType);
  Result := '';
end;

function TEpubBook.ChapterCount: Integer;
begin
  Result := Length(FSpine);
end;

function TEpubBook.GetSpine(Index: Integer): TEpubSpineItem;
begin
  Result := FSpine[Index];
end;

function TEpubBook.IndexOfChapter(const Path: string): Integer;
begin
  for Result := 0 to High(FSpine) do
    if FSpine[Result].Path = Path then Exit;
  Result := -1;
end;

function TEpubBook.ItemCount: Integer;
begin
  Result := Length(FManifest);
end;

function TEpubBook.GetItem(Index: Integer): TEpubItem;
begin
  Result := FManifest[Index];
end;

function TEpubBook.Republish(const Changed: TNamedBytesArray; const NewIdentifier: string;
  NowUtc: TDateTime): TBytes;
var
  All: TNamedBytesArray;
  I, K: Integer;
  Data, Key: TBytes;
begin
  All := Copy(Changed);
  for I := 0 to High(FFonts) do
  begin
    if (FFonts[I].Key = nil) or not ReadFile(FFonts[I].Path, Data) then Continue;
    Key := FontKey(NewIdentifier, FFonts[I].Limit = 1024);
    if Key = nil then Continue;
    for K := 0 to Min(High(Data), FFonts[I].Limit - 1) do
      Data[K] := Data[K] xor Key[K mod Length(Key)];
    SetLength(All, Length(All) + 1);
    All[High(All)] := NamedBytes(FFonts[I].Path, Data);
  end;
  Result := FZip.RewriteBehind(NamedBytes('mimetype', 'application/epub+zip'), All, NowUtc);
end;

function TEpubBook.TocCount: Integer;
begin
  Result := Length(FToc);
end;

function TEpubBook.GetToc(Index: Integer): TEpubTocEntry;
begin
  Result := FToc[Index];
end;

procedure TEpubBook.Load(Index: Integer);
var
  Data: TBytes;
begin
  with FChapters[Index] do
  begin
    if IsRead then Exit;
    ReadFile(FSpine[Index].Path, Data);
    Text := DecodeChapter(Data, Encoding, IsValid);
    Saved := Text;
    IsRead := True;
    Version := 1;
  end;
end;

function TEpubBook.Tree(Index: Integer): TEpubChapter;
begin
  Load(Index);
  if FChapters[Index].Tree = nil then
    FChapters[Index].Tree := TEpubChapter.Create(FChapters[Index].Text);
  Result := FChapters[Index].Tree;
end;

function TEpubBook.VersionOf(Index: Integer): Integer;
begin
  Load(Index);
  Result := FChapters[Index].Version;
end;

function TEpubBook.SourceOf(Index: Integer): string;
begin
  Load(Index);
  Result := FChapters[Index].Text;
end;

function TEpubBook.WhyLocked(Index: Integer): string;
begin
  Result := '';
  if FSpine[Index].IsFixed then
    Exit('쪽 배치가 고정된 책은 볼 수만 있습니다');
  if FSpine[Index].MediaType = 'image/svg+xml' then
    Exit('그림으로 된 장은 볼 수만 있습니다');
  Load(Index);
  if Tree(Index).IsBroken or not FChapters[Index].IsValid then
    Result := '이 장은 형식이 깨져 있어 볼 수만 있습니다';
end;

procedure TEpubBook.PutText(Index: Integer; const Text: string);
begin
  FreeAndNil(FChapters[Index].Tree);
  FChapters[Index].Text := Text;
  Inc(FChapters[Index].Version);
end;

procedure TEpubBook.BeginStep(const Name: string; IsTyping: Boolean);
begin
  Inc(FDepth);
  if FDepth > 1 then Exit;
  FStep := TStep.Create;
  FStep.Name := Name;
  FStep.IsTyping := IsTyping;
  FStep.Before := FCaret;
  FStep.Time := GetTickCount64;
end;

procedure TEpubBook.EndStep;
var
  Last: TStep;
begin
  Dec(FDepth);
  if FDepth > 0 then Exit;
  if FStep.Pieces = nil then
  begin
    FreeAndNil(FStep);
    Exit;
  end;
  FStep.After := FCaret;
  FRedo.Clear;
  Last := nil;
  if FUndo.Count > 0 then
    Last := TStep(FUndo.Last);
  { What is typed in one go is one step. }
  if (Last <> nil) and Last.IsTyping and FStep.IsTyping and (Last <> FSavedStep) and
    (Length(Last.Pieces) = 1) and (Length(FStep.Pieces) = 1) and
    (Last.Pieces[0].Chapter = FStep.Pieces[0].Chapter) and (Last.Name = FStep.Name) and
    (Last.After.Block = FStep.Before.Block) and (Last.After.Offset = FStep.Before.Offset) and
    (FStep.Time - Last.Time < 1500) then
  begin
    Last.Pieces[0].After := FStep.Pieces[0].After;
    Last.After := FStep.After;
    Last.Time := FStep.Time;
    FreeAndNil(FStep);
  end
  else
  begin
    FUndo.Add(FStep);
    FStep := nil;
    if FUndo.Count > 300 then
    begin
      FUndo.Delete(0);
    end;
  end;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TEpubBook.DropStep;
var
  I: Integer;
begin
  Dec(FDepth);
  if FDepth > 0 then Exit;
  for I := High(FStep.Pieces) downto 0 do
    PutText(FStep.Pieces[I].Chapter, FStep.Pieces[I].Before);
  FCaret := FStep.Before;
  FreeAndNil(FStep);
end;

procedure TEpubBook.SetSource(Index: Integer; const Text: string);
var
  I: Integer;
  Problem: string;
begin
  Load(Index);
  if Text = FChapters[Index].Text then Exit;
  Problem := WhyLocked(Index);
  if Problem <> '' then
    raise EEpubEdit.Create(Problem);
  if not IsWellFormed(Text, Problem) then
    raise EEpubEdit.Create('the edit would break the chapter: ' + Problem);
  if FDepth = 0 then
  begin
    BeginStep('편집');
    try
      SetSource(Index, Text);
    finally
      EndStep;
    end;
    Exit;
  end;
  for I := 0 to High(FStep.Pieces) do
    if FStep.Pieces[I].Chapter = Index then
    begin
      FStep.Pieces[I].After := Text;
      PutText(Index, Text);
      Exit;
    end;
  SetLength(FStep.Pieces, Length(FStep.Pieces) + 1);
  FStep.Pieces[High(FStep.Pieces)].Chapter := Index;
  FStep.Pieces[High(FStep.Pieces)].Before := FChapters[Index].Text;
  FStep.Pieces[High(FStep.Pieces)].After := Text;
  PutText(Index, Text);
end;

procedure TEpubBook.Change(Index: Integer; const Ranges: TEpubRanges);
begin
  if Ranges = nil then Exit;
  SetSource(Index, ApplyRanges(SourceOf(Index), Ranges));
end;

procedure TEpubBook.Go(From, Target: TObjectList; IsBack: Boolean);
var
  Step: TStep;
  I: Integer;
begin
  if (From.Count = 0) or (FDepth > 0) then Exit;
  Step := TStep(From.Extract(From.Last));
  for I := 0 to High(Step.Pieces) do
    if IsBack then
      PutText(Step.Pieces[I].Chapter, Step.Pieces[I].Before)
    else
      PutText(Step.Pieces[I].Chapter, Step.Pieces[I].After);
  if IsBack then
    FCaret := Step.Before
  else
    FCaret := Step.After;
  Target.Add(Step);
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TEpubBook.Undo;
begin
  Go(FUndo, FRedo, True);
end;

procedure TEpubBook.Redo;
begin
  Go(FRedo, FUndo, False);
end;

function TEpubBook.CanUndo: Boolean;
begin
  Result := FUndo.Count > 0;
end;

function TEpubBook.CanRedo: Boolean;
begin
  Result := FRedo.Count > 0;
end;

function TEpubBook.UndoName: string;
begin
  Result := '';
  if CanUndo then
    Result := TStep(FUndo.Last).Name;
end;

function TEpubBook.RedoName: string;
begin
  Result := '';
  if CanRedo then
    Result := TStep(FRedo.Last).Name;
end;

function TEpubBook.GetModified: Boolean;
var
  I: Integer;
begin
  for I := 0 to High(FChapters) do
    if FChapters[I].IsRead and (FChapters[I].Text <> FChapters[I].Saved) then Exit(True);
  Result := False;
end;

procedure TEpubBook.Saved;
var
  I: Integer;
begin
  for I := 0 to High(FChapters) do
    FChapters[I].Saved := FChapters[I].Text;
  if FUndo.Count > 0 then
    FSavedStep := FUndo.Last;
end;

{ The pieces that write the time of saving into the package document of EPUB 3 }
function ParsePackage(const Text: string): TEpubNode;
var
  Masked: string;
  P, E, I: Integer;
begin
  { Names such as &nbsp; are filled up, since only places are of interest. }
  Masked := Text;
  P := Pos('&', Masked);
  while P > 0 do
  begin
    E := P + 1;
    while (E <= Length(Masked)) and (Masked[E] in ['a'..'z', 'A'..'Z', '0'..'9']) do
      Inc(E);
    if (E <= Length(Masked)) and (Masked[E] = ';') and (E > P + 1) and
      (EntityText(Copy(Masked, P + 1, E - P - 1), False) = '') then
      for I := P to E do
        Masked[I] := 'x';
    P := Pos('&', Masked, P + 1);
  end;
  Result := ParseEpubXml(Masked);
end;

function StampedPackage(const Text, Time: string): string;
var
  Prefix, Line, Indent, NewLine: string;
  P, I, At: Integer;
  Root, Meta, Item: TEpubNode;
  List: TEpubNodes;
  Ranges: TEpubRanges;

  procedure Add(Start, Finish: Integer; const S: string);
  begin
    SetLength(Ranges, Length(Ranges) + 1);
    Ranges[High(Ranges)].Start := Start;
    Ranges[High(Ranges)].Finish := Finish;
    Ranges[High(Ranges)].Text := S;
  end;

  function IsBlank(From, Till: Integer): Boolean;
  begin
    Result := Trim(Copy(Text, From, Till - From)) = '';
  end;

begin
  Root := ParsePackage(Text);
  try
    List := Root.Children('metadata');
    if List = nil then Exit(Text);
    Meta := List[0];
    Ranges := nil;
    List := Meta.Children('meta');
    for I := 0 to High(List) do
    begin
      Item := List[I];
      if (Trim(Item.Attribute('property')) <> 'dcterms:modified') or Item.Has('refines') then
        Continue;
      if Item.IsSelfClosing then
        Add(Item.Finish - 2, Item.Finish, '>' + Time + '</' + Item.Name + '>')
      else
        Add(Item.StartTagEnd, Item.EndTagStart, Time);
    end;
    if Ranges = nil then
    begin
      Prefix := Copy(Meta.Name, 1, Pos(':', Meta.Name));
      Line := '<' + Prefix + 'meta property="dcterms:modified">' + Time + '</' + Prefix +
        'meta>';
      if Meta.IsSelfClosing then
        Add(Meta.Finish - 2, Meta.Finish, '>' + Line + '</' + Meta.Name + '>')
      else
      begin
        At := Meta.EndTagStart;
        while (At > 1) and (Text[At - 1] <> #10) do
          Dec(At);
        if (At = 1) or not IsBlank(At, Meta.EndTagStart) then
          Add(Meta.EndTagStart, Meta.EndTagStart, Line)
        else
        begin
          { On a line of its own, as far in as the one before }
          NewLine := #10;
          if (At > 2) and (Text[At - 2] = #13) then
            NewLine := #13#10;
          Indent := Copy(Text, At, Meta.EndTagStart - At);
          List := Meta.Children;
          if List <> nil then
          begin
            P := List[High(List)].Start;
            while (P > 1) and (Text[P - 1] <> #10) do
              Dec(P);
            if IsBlank(P, List[High(List)].Start) then
              Indent := Copy(Text, P, List[High(List)].Start - P);
          end;
          Add(At, At, Indent + Line + NewLine);
        end;
      end;
    end;
    Result := ApplyRanges(Text, Ranges);
  finally
    Root.Free;
  end;
end;

function Stamp(NowUtc: TDateTime): string;
begin
  Result := FormatDateTime('yyyy-mm-dd"T"hh":"nn":"ss"Z"', NowUtc);
end;

function EpubStamp(NowUtc: TDateTime): string;
begin
  Result := Stamp(NowUtc);
end;

function TEpubBook.Save(NowUtc: TDateTime): TBytes;
var
  Changed: TNamedBytesArray;
  I: Integer;
  Data: TBytes;
  Text: string;
  Encoding: TEpubEncoding;
  IsValid: Boolean;
begin
  Changed := nil;
  for I := 0 to High(FChapters) do
  begin
    if not FChapters[I].IsRead then Continue;
    ReadFile(FSpine[I].Path, Data);
    if FChapters[I].Text = DecodeChapter(Data, Encoding, IsValid) then Continue;
    SetLength(Changed, Length(Changed) + 1);
    Changed[High(Changed)] := NamedBytes(FSpine[I].Path, EncodeChapter(FChapters[I].Text,
      FChapters[I].Encoding));
  end;
  { Nothing changed: the bytes stay as they are. }
  if Changed = nil then Exit(FZip.Bytes);
  if StrToIntDef(Copy(FVersion, 1, 1), 0) >= 3 then
  begin
    ReadFile(FOpfPath, Data);
    Text := StampedPackage(DecodeChapter(Data, Encoding, IsValid), Stamp(NowUtc));
    SetLength(Changed, Length(Changed) + 1);
    Changed[High(Changed)] := NamedBytes(FOpfPath, EncodeChapter(Text, Encoding));
  end;
  Result := FZip.RewriteBehind(NamedBytes('mimetype', 'application/epub+zip'), Changed, NowUtc);
end;

function TEpubBook.Text: string;
var
  I: Integer;
  S: string;
begin
  Result := '';
  for I := 0 to High(FSpine) do
  begin
    S := ChapterText(SourceOf(I));
    if (S <> '') and (Result <> '') then
      Result := Result + #10#10;
    Result := Result + S;
  end;
end;

{ Small letters where they have the same number of bytes, so that places stay right }
function Folded(const Text: string): string;
var
  I, Size: Integer;
  S: string;
begin
  Result := Text;
  I := 1;
  while I <= Length(Text) do
  begin
    Size := 1;
    if Text[I] in ['A'..'Z'] then
      Result[I] := Chr(Ord(Text[I]) + 32)
    else if Ord(Text[I]) >= $C3 then
    begin
      CodeAt(Text, I, Size);
      { Only scripts that have large letters }
      if Size = 2 then
      begin
        S := UTF8Encode(UnicodeLowerCase(UTF8Decode(Copy(Text, I, 2))));
        if Length(S) = 2 then
          Move(S[1], Result[I], 2);
      end;
    end;
    Inc(I, Max(1, Size));
  end;
end;

function TEpubBook.Find(const What: string; MatchCase, WholeWords: Boolean;
  Limit: Integer): TEpubHits;
var
  I, K, P, A, B, Size: Integer;
  Plain, S, Key: string;
  Chapter: TEpubChapter;
begin
  Result := nil;
  Key := What;
  if not MatchCase then
    Key := Folded(What);
  if Key = '' then Exit;
  for I := 0 to High(FSpine) do
  begin
    Chapter := Tree(I);
    for K := 0 to High(Chapter.Blocks) do
    begin
      Plain := Chapter.PlainText(K, True);
      S := Plain;
      if not MatchCase then
        S := Folded(S);
      P := Pos(Key, S);
      while P > 0 do
      begin
        if not WholeWords or not IsWordCode(CodeBefore(Plain, P)) and
          not IsWordCode(CodeAt(Plain, P + Length(Key), Size)) then
        begin
          if Length(Result) >= Limit then Exit;
          SetLength(Result, Length(Result) + 1);
          with Result[High(Result)] do
          begin
            Chapter := I;
            Block := K;
            Offset := P - 1;
            Length := System.Length(Key);
            A := Max(1, P - 40);
            while (A < P) and (Ord(Plain[A]) and $C0 = $80) do
              Inc(A);
            B := Min(System.Length(Plain) + 1, P + System.Length(Key) + 60);
            while (B <= System.Length(Plain)) and (Ord(Plain[B]) and $C0 = $80) do
              Inc(B);
            Around := StringReplace(StringReplace(Copy(Plain, A, B - A), #10, ' ',
              [rfReplaceAll]), #1, ' ', [rfReplaceAll]);
            At := P - A;
          end;
        end;
        P := Pos(Key, S, P + Length(Key));
      end;
    end;
  end;
end;

{ New letters go behind the first old one, so that they look the same. }
procedure AddReplacement(Chapter: TEpubChapter; const Hit: TEpubHit; const Text: string;
  var Ranges: TEpubRanges);
var
  Size: Integer;

  procedure Add(const More: TEpubRanges);
  var
    I: Integer;
  begin
    for I := 0 to High(More) do
    begin
      SetLength(Ranges, Length(Ranges) + 1);
      Ranges[High(Ranges)] := More[I];
    end;
  end;

begin
  if Text = '' then
  begin
    Add(Chapter.Erase(Hit.Block, Hit.Offset, Hit.Offset + Hit.Length));
    Exit;
  end;
  CodeAt(Chapter.PlainText(Hit.Block, True), Hit.Offset + 1, Size);
  Add(Chapter.Erase(Hit.Block, Hit.Offset, Hit.Offset + Size, True));
  Add(Chapter.TypeText(Hit.Block, Hit.Offset + Size, Text));
  Add(Chapter.Erase(Hit.Block, Hit.Offset + Size, Hit.Offset + Hit.Length, True));
end;

function TEpubBook.ReplaceHit(const Hit: TEpubHit; const Text: string): Boolean;
var
  Ranges: TEpubRanges;
begin
  Result := WhyLocked(Hit.Chapter) = '';
  if not Result then Exit;
  Ranges := nil;
  AddReplacement(Tree(Hit.Chapter), Hit, Text, Ranges);
  BeginStep('바꾸기');
  try
    Change(Hit.Chapter, Ranges);
    FCaret := EpubPlace(Hit.Chapter, Hit.Block, Hit.Offset + Length(Text));
  finally
    EndStep;
  end;
end;

function TEpubBook.ReplaceAll(const What, Text: string; MatchCase, WholeWords: Boolean): Integer;
var
  Hits: TEpubHits;
  Ranges: TEpubRanges;
  I, Till: Integer;
begin
  Result := 0;
  Hits := Find(What, MatchCase, WholeWords, MaxInt);
  if Hits = nil then Exit;
  BeginStep('모두 바꾸기');
  try
    I := 0;
    while I <= High(Hits) do
    begin
      { All places of a chapter at once }
      Till := I;
      Ranges := nil;
      while (Till <= High(Hits)) and (Hits[Till].Chapter = Hits[I].Chapter) do
      begin
        if WhyLocked(Hits[I].Chapter) = '' then
        begin
          AddReplacement(Tree(Hits[I].Chapter), Hits[Till], Text, Ranges);
          Inc(Result);
        end;
        Inc(Till);
      end;
      Change(Hits[I].Chapter, Ranges);
      I := Till;
    end;
  finally
    EndStep;
  end;
end;

{ New books }

const
  StyleCss = 'body { margin: 0 4%; line-height: 1.5; }'#10 +
    'figure { margin: 1em 0; text-align: center; }'#10 +
    'figure img { max-width: 100%; height: auto; }'#10 +
    'figcaption { font-size: 0.9em; }'#10 +
    'table { border-collapse: collapse; margin: 1em 0; }'#10 +
    'th, td { border: 1px solid; padding: 0.2em 0.4em; vertical-align: top; }'#10 +
    'section.cover { text-align: center; }'#10 +
    'section.cover img { max-width: 100%; max-height: 100vh; }'#10;

function Attr(const Text: string): string;
begin
  Result := StringReplace(EscapeXml(Text), '"', '&quot;', [rfReplaceAll]);
end;

function Page(const Title, Language, Body: string): string;
begin
  Result := '<?xml version="1.0" encoding="UTF-8"?>'#10'<!DOCTYPE html>'#10 +
    '<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" lang="' +
    Attr(Language) + '" xml:lang="' + Attr(Language) + '">'#10'<head>'#10'<title>' +
    EscapeXml(Title) + '</title>'#10 +
    '<link rel="stylesheet" type="text/css" href="style.css"/>'#10'</head>'#10'<body>'#10 + Body +
    '</body>'#10'</html>'#10;
end;

function NewIdentifier: string;
var
  Id: TGUID;
begin
  CreateGUID(Id);
  Result := GUIDToString(Id);
  Result := 'urn:uuid:' + LowerCase(Copy(Result, 2, 36));
end;

function BuildEpub(const Book: TNewBook; NowUtc: TDateTime): TBytes;
var
  Files: TNamedBytesArray;
  Manifest, Spine, Nav, Language, Title, Identifier, Name, Kind, Meta: string;
  I, Level, Open: Integer;
  Levels: array of Integer;

  procedure Add(const Name: string; const Data: TBytes);
  begin
    SetLength(Files, Length(Files) + 1);
    Files[High(Files)] := NamedBytes(Name, Data);
  end;

  procedure AddText(const Name, Text: string);
  begin
    Add(Name, BytesOfText(Text));
  end;

  procedure AddItem(const Id, Href, Kind: string; const Properties: string = '');
  begin
    Manifest := Manifest + '<item id="' + Id + '" href="' + Attr(Href) + '" media-type="' + Kind +
      '"';
    if Properties <> '' then
      Manifest := Manifest + ' properties="' + Properties + '"';
    Manifest := Manifest + '/>'#10;
  end;

  function ChapterId(Index: Integer): string;
  begin
    Result := Format('chapter-%.3d', [Index + 1]);
  end;

begin
  Files := nil;
  Title := CollapseSpace(Book.Title);
  if Title = '' then
    Title := '제목 없음';
  Language := Book.Language;
  if Language = '' then
    Language := 'ko';
  Identifier := Book.Identifier;
  if Identifier = '' then
    Identifier := NewIdentifier;
  AddText('mimetype', 'application/epub+zip');
  AddText(ContainerPath, '<?xml version="1.0" encoding="UTF-8"?>'#10'<container version="1.0" ' +
    'xmlns="urn:oasis:names:tc:opendocument:xmlns:container">'#10'<rootfiles>'#10'<rootfile ' +
    'full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/>'#10 +
    '</rootfiles>'#10'</container>'#10);
  Manifest := '';
  Spine := '';
  AddItem('nav', 'nav.xhtml', Xhtml, 'nav');
  AddItem('css', 'style.css', 'text/css');
  Meta := '';
  if Book.Cover <> nil then
  begin
    Name := 'images/cover.png';
    Kind := 'image/png';
    if Book.Cover[0] = $FF then
    begin
      Name := 'images/cover.jpg';
      Kind := 'image/jpeg';
    end;
    AddItem('cover-image', Name, Kind, 'cover-image');
    AddItem('cover', 'cover.xhtml', Xhtml);
    Spine := '<itemref idref="cover"/>'#10;
    Meta := '<meta name="cover" content="cover-image"/>'#10;
    AddText('OEBPS/cover.xhtml', Page(Title, Language, '<section epub:type="cover" ' +
      'class="cover">'#10'<img src="' + Name + '" alt="' + Attr(Title) + '" role="doc-cover"/>' +
      #10'</section>'#10));
    Add('OEBPS/' + Name, Book.Cover);
  end;
  for I := 0 to High(Book.Chapters) do
  begin
    AddItem(ChapterId(I), ChapterId(I) + '.xhtml', Xhtml);
    Spine := Spine + '<itemref idref="' + ChapterId(I) + '"/>'#10;
    Name := Book.Chapters[I].Title;
    if Name = '' then
      Name := Title;
    AddText('OEBPS/' + ChapterId(I) + '.xhtml', Page(Name, Language, Book.Chapters[I].Body));
  end;
  for I := 0 to High(Book.Pictures) do
  begin
    Kind := 'image/png';
    if LowerCase(ExtractFileExt(Book.Pictures[I].Name)) <> '.png' then
      Kind := 'image/jpeg';
    AddItem('img-' + IntToStr(I + 1), Book.Pictures[I].Name, Kind);
    Add('OEBPS/' + Book.Pictures[I].Name, Book.Pictures[I].Data);
  end;
  { The table of contents. A level that is left out goes right below the one before. }
  Nav := '';
  Levels := nil;
  for I := 0 to High(Book.Headings) do
  begin
    Level := Book.Headings[I].Level;
    while (Levels <> nil) and (Levels[High(Levels)] > Level) and (Length(Levels) > 1) do
    begin
      if Levels[High(Levels) - 1] < Level then Break;
      Nav := Nav + '</li>'#10'</ol>'#10;
      SetLength(Levels, High(Levels));
    end;
    if (Levels = nil) or (Levels[High(Levels)] < Level) then
    begin
      Nav := Nav + '<ol>'#10;
      SetLength(Levels, Length(Levels) + 1);
    end
    else
      Nav := Nav + '</li>'#10;
    Levels[High(Levels)] := Level;
    Name := ChapterId(Book.Headings[I].Chapter) + '.xhtml';
    if Book.Headings[I].Id <> '' then
      Name := Name + '#' + Book.Headings[I].Id;
    Nav := Nav + '<li><a href="' + Attr(Name) + '">' + EscapeXml(Book.Headings[I].Text) + '</a>';
  end;
  for Open := 1 to Length(Levels) do
    Nav := Nav + '</li>'#10'</ol>'#10;
  if Nav = '' then
    Nav := '<ol>'#10'<li><a href="chapter-001.xhtml">' + EscapeXml(Title) + '</a></li>'#10 +
      '</ol>'#10;
  AddText('OEBPS/nav.xhtml', Page(Title, Language, '<nav epub:type="toc" id="toc" ' +
    'role="doc-toc">'#10'<h1>' + EscapeXml(Title) + '</h1>'#10 + Nav + '</nav>'#10));
  AddText('OEBPS/style.css', StyleCss);
  if Book.Creator <> '' then
    Meta := '<dc:creator>' + EscapeXml(Book.Creator) + '</dc:creator>'#10 + Meta;
  AddText('OEBPS/content.opf', '<?xml version="1.0" encoding="UTF-8"?>'#10 +
    '<package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="book-id" ' +
    'xml:lang="' + Attr(Language) + '">'#10 +
    '<metadata xmlns:dc="http://purl.org/dc/elements/1.1/">'#10 +
    '<dc:identifier id="book-id">' + EscapeXml(Identifier) + '</dc:identifier>'#10 +
    '<dc:title>' + EscapeXml(Title) + '</dc:title>'#10 +
    '<dc:language>' + EscapeXml(Language) + '</dc:language>'#10 +
    '<meta property="dcterms:modified">' + Stamp(NowUtc) + '</meta>'#10 + Meta +
    '</metadata>'#10'<manifest>'#10 + Manifest + '</manifest>'#10'<spine>'#10 + Spine +
    '</spine>'#10'</package>'#10);
  Result := BuildZip(Files, NowUtc);
end;

function BlankEpub(const Title, ChapterTitle: string; NowUtc: TDateTime): TBytes;
var
  Book: TNewBook;
begin
  Book := Default(TNewBook);
  Book.Title := Title;
  Book.Language := 'ko';
  SetLength(Book.Chapters, 1);
  Book.Chapters[0].Title := ChapterTitle;
  Book.Chapters[0].Body := '<h1 id="h-1">' + EscapeXml(ChapterTitle) + '</h1>'#10'<p></p>'#10;
  SetLength(Book.Headings, 1);
  Book.Headings[0].Level := 1;
  Book.Headings[0].Id := 'h-1';
  Book.Headings[0].Text := ChapterTitle;
  Result := BuildEpub(Book, NowUtc);
end;

end.
