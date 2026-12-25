{ The parts of a Word document, or of a presentation: their XML, the relations between them, and how they go back into
  the file. A part that was not changed goes back with the same bytes, and what was not changed
  inside of a part with the same letters. From index.ts, zip-load.ts, ooxml-normalize.ts and
  resource-cleanup.ts of packages/docx-engine. }
unit Office.Word.Package;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Drawio.Xml, Office.ZipArchive, Office.Word.Types;

type
  TWordPart = record
    Name: string;
    { Of a part that was read as XML. Nodes is everything at the top, with the root. }
    Root: TXmlNode;
    Nodes: TXmlNodes;
    { It is not as it is in the archive. }
    Changed: Boolean;
    { Of a part that is not in the archive, when it is no XML }
    Data: TBytes;
    { It is not part of the file anymore. }
    Removed: Boolean;
  end;
  { The nodes never change once they are here, so a copy of this array is the whole state. }
  TWordParts = array of TWordPart;

  TWordRelation = record
    Id, Kind, Target: string;
    External: Boolean;
  end;
  TWordRelations = array of TWordRelation;

  TWordPackage = class
  private
    FArchive: TZipArchive;
    FBytes: TBytes;
    FPool: TXmlPool;
    FMainName: string;
    FStrict: Boolean;
    function IndexOf(const Name: string): Integer;
    function Loaded(Index: Integer): TWordPart;
    function TextOf(const Data: TBytes): string;
    procedure SetPart(const Part: TWordPart);
    { Changes the elements at the top of a part }
    procedure AddToPart(const Name, Fallback: string; Node: TXmlNode; First: Boolean = False);
  public
    Parts: TWordParts;
    { Raises EWordFile, EZipError or EXmlError. The main part has a root element with this
      name. }
    constructor Create(const Bytes: TBytes; Pool: TXmlPool; const RootName: string = 'w:document';
      const DefaultMain: string = 'word/document.xml');
    destructor Destroy; override;
    { The root of a part, or nil when it is not there }
    function Root(const Name: string): TXmlNode;
    procedure SetRoot(const Name: string; Root: TXmlNode);
    function Has(const Name: string): Boolean;
    { The bytes of a picture or the like. Empty when there is none. }
    function Read(const Name: string): TBytes;
    { The part that a relation of the part From leads to. Empty when there is none, or when it
      leads out of the file. }
    function Target(const From, Id: string): string;
    function Relation(const From, Id: string; out Found: TWordRelation): Boolean;
    { The first part that is related in this way. Kind is the last word of the type. }
    function RelatedPart(const From, Kind: string): string;
    { Returns the id. An address outside of the file is taken as it is. }
    function AddRelation(const From, Kind, Target: string; External: Boolean = False): string;
    { Every relation of a part, in the order of the file }
    function RelationsFrom(const From: string): TWordRelations;
    procedure RemoveRelation(const From, Id: string);
    { Takes out the part with its own relations }
    procedure RemovePart(const Name: string);
    { The name of the new part. The number in Pattern, a %d, is the first one that is free. }
    function AddXmlPart(const Pattern, ContentType: string; Root: TXmlNode): string;
    function AddMedia(const Extension: string; const Data: TBytes): string;
    function Save(NowUtc: TDateTime): TBytes;
    { The part with the text, such as word/document.xml }
    property MainName: string read FMainName;
    property Pool: TXmlPool read FPool;
  end;

const
  RelationBase = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
  ContentBase = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
  WordNamespaces: array[0..11] of string = (
    'xmlns:w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'xmlns:r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'xmlns:wp', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'xmlns:a', 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'xmlns:pic', 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    'xmlns:m', 'http://schemas.openxmlformats.org/officeDocument/2006/math');

function FolderOf(const Name: string): string;

implementation

uses
  Office.ZipGate;

const
  RelationSpace = 'http://schemas.openxmlformats.org/package/2006/relationships';

function FolderOf(const Name: string): string;
begin
  Result := Name;
  while (Result <> '') and (Result[Length(Result)] <> '/') do
    SetLength(Result, Length(Result) - 1);
end;

function RelationsOf(const Name: string): string;
begin
  Result := FolderOf(Name) + '_rels/' + Copy(Name, Length(FolderOf(Name)) + 1, MaxInt) + '.rels';
end;

var
  PlainNumbers: TFormatSettings;

{ The path from the folder of From, without ".." }
function PathFrom(const From, Target: string): string;
var
  Path: string;
  At: Integer;
begin
  if Copy(Target, 1, 1) = '/' then
    Path := Copy(Target, 2, MaxInt)
  else
    Path := FolderOf(From) + Target;
  repeat
    At := Pos('/../', '/' + Path);
    if At = 0 then Break;
    { At is the place in Path right before the dots. }
    Path := FolderOf(Copy(Path, 1, At - 2)) + Copy(Path, At + 3, MaxInt);
  until False;
  Result := StringReplace(Path, '/./', '/', [rfReplaceAll]);
  if Copy(Result, 1, 2) = './' then
    Delete(Result, 1, 2);
end;

constructor TWordPackage.Create(const Bytes: TBytes; Pool: TXmlPool; const RootName,
  DefaultMain: string);
var
  I: Integer;
  Main: TXmlNode;
begin
  inherited Create;
  FPool := Pool;
  FBytes := Bytes;
  { Files with a password are no archives, but an older kind of container. }
  if (Length(Bytes) > 8) and (Bytes[0] = $D0) and (Bytes[1] = $CF) and (Bytes[2] = $11) then
    raise EWordFile.Create('encrypted');
  CheckZip(Bytes, DefaultZipLimits);
  FArchive := TZipArchive.Create(Bytes);
  SetLength(Parts, FArchive.Count);
  for I := 0 to High(Parts) do
    Parts[I].Name := FArchive.Parts[I].Name;
  FMainName := RelatedPart('', 'officeDocument');
  if (FMainName = '') or not Has(FMainName) then
    FMainName := DefaultMain;
  if not Has(FMainName) then
    raise EWordFile.Create('no document');
  FStrict := Pos('http://purl.oclc.org/ooxml/', TextOfBytes(Read(FMainName))) > 0;
  Main := Root(FMainName);
  if (Main = nil) or (Main.Name <> RootName) or
    ((RootName = 'w:document') and (Main.Child('w:body') = nil)) then
    raise EWordFile.Create('no body');
end;

destructor TWordPackage.Destroy;
begin
  FArchive.Free;
  inherited;
end;

function TWordPackage.IndexOf(const Name: string): Integer;
begin
  if Name <> '' then
    for Result := High(Parts) downto 0 do
      if (Parts[Result].Name = Name) and not Parts[Result].Removed then
        Exit;
  { Names are the same whatever their case is. }
  if Name <> '' then
    for Result := High(Parts) downto 0 do
      if SameText(Parts[Result].Name, Name) and not Parts[Result].Removed then
        Exit;
  Result := -1;
end;

function TWordPackage.Has(const Name: string): Boolean;
begin
  Result := IndexOf(Name) >= 0;
end;

function TWordPackage.Read(const Name: string): TBytes;
var
  Index: Integer;
begin
  Result := nil;
  Index := IndexOf(Name);
  if Index < 0 then Exit;
  if Parts[Index].Data <> nil then
    Exit(Parts[Index].Data);
  if Index < FArchive.Count then
    Result := FArchive.Read(Index);
end;

{ The text of a part. The strict kind of the format has other names for the same things. }
function TWordPackage.TextOf(const Data: TBytes): string;
const
  Strict: array[0..19] of string = (
    'http://purl.oclc.org/ooxml/presentationml/main',
    'http://schemas.openxmlformats.org/presentationml/2006/main',
    'http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties',
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties',
    'http://purl.oclc.org/ooxml/officeDocument/extendedProperties',
    'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
    'http://purl.oclc.org/ooxml/wordprocessingml/main',
    'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing',
    'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'http://purl.oclc.org/ooxml/drawingml/main',
    'http://schemas.openxmlformats.org/drawingml/2006/main',
    'http://purl.oclc.org/ooxml/drawingml/picture',
    'http://schemas.openxmlformats.org/drawingml/2006/picture',
    'http://purl.oclc.org/ooxml/drawingml/',
    'http://schemas.openxmlformats.org/drawingml/2006/',
    'http://purl.oclc.org/ooxml/officeDocument/relationships',
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'http://purl.oclc.org/ooxml/officeDocument/',
    'http://schemas.openxmlformats.org/officeDocument/2006/');
var
  I: Integer;
begin
  Result := TextOfBytes(Data);
  if Copy(Result, 1, 3) = #$EF#$BB#$BF then
    Delete(Result, 1, 3);
  if FStrict and (Pos('purl.oclc.org', Result) > 0) then
    for I := 0 to High(Strict) div 2 do
      Result := StringReplace(Result, Strict[I * 2], Strict[I * 2 + 1], [rfReplaceAll]);
end;

{ The strict kind writes lengths with their unit. Here they become plain numbers, in the unit that
  each of them has. True when something inside was changed. }
function WithoutUnits(Node: TXmlNode): Boolean;
const
  Units: array[0..5] of string = ('pt', 'in', 'pc', 'pi', 'cm', 'mm');
  Points: array[0..5] of Double = (1, 72, 12, 12, 72 / 2.54, 72 / 25.4);
var
  I, J: Integer;
  Value, Name: string;
  Number, Factor: Double;
  Item: TXmlNode;
begin
  Result := False;
  if Node.Kind <> xnElement then Exit;
  if Copy(Node.Name, 1, 2) = 'w:' then
    for I := 0 to High(Node.Attributes) do
    begin
      Value := Node.Attributes[I].Value;
      if (Length(Value) < 3) or not (Value[1] in ['-', '0'..'9']) then Continue;
      for J := 0 to High(Units) do
        if (Copy(Value, Length(Value) - 1, 2) = Units[J]) and
          TryStrToFloat(Copy(Value, 1, Length(Value) - 2), Number, PlainNumbers) then
        begin
          Name := Node.Name;
          Factor := 20;
          if (Name = 'w:sz') or (Name = 'w:szCs') or (Name = 'w:kern') or (Name = 'w:position') then
            Factor := 2
          else if Node.Attributes[I].Name = 'w:sz' then
            Factor := 8
          else if (Node.Attributes[I].Name = 'w:space') and (Copy(Name, 1, 5) <> 'w:col') then
            Factor := 1;
          Node.SetAttribute(Node.Attributes[I].Name, IntToStr(Round(Number * Points[J] * Factor)));
          Result := True;
          Break;
        end;
    end;
  if Node.Has('w:conformance') then
    Node.RemoveAttribute('w:conformance');
  if Node.Has('conformance') then
    Node.RemoveAttribute('conformance');
  for Item in Node.Items do
    if WithoutUnits(Item) then
      Node.ItemsChanged := True;
  Result := Node.TagChanged or Node.ItemsChanged;
end;

function TWordPackage.Loaded(Index: Integer): TWordPart;
var
  Text: string;
  Data: TBytes;
begin
  if (Parts[Index].Root = nil) and (Parts[Index].Data = nil) and (Index < FArchive.Count) then
  begin
    Data := FArchive.Read(Index);
    Text := TextOf(Data);
    Parts[Index].Root := FPool.Parse(Text, Parts[Index].Nodes);
    if FStrict and (Parts[Index].Root <> nil) then
      WithoutUnits(Parts[Index].Root);
  end;
  Result := Parts[Index];
end;

function TWordPackage.Root(const Name: string): TXmlNode;
var
  Index: Integer;
begin
  Result := nil;
  Index := IndexOf(Name);
  if Index < 0 then Exit;
  Result := Loaded(Index).Root;
end;

procedure TWordPackage.SetPart(const Part: TWordPart);
var
  Index: Integer;
begin
  Index := IndexOf(Part.Name);
  if Index < 0 then
  begin
    Index := Length(Parts);
    SetLength(Parts, Index + 1);
  end;
  Parts[Index] := Part;
end;

procedure TWordPackage.SetRoot(const Name: string; Root: TXmlNode);
var
  Part: TWordPart;
  I: Integer;
begin
  Part := Loaded(IndexOf(Name));
  Part.Nodes := Copy(Part.Nodes);
  for I := 0 to High(Part.Nodes) do
    if Part.Nodes[I] = Part.Root then
      Part.Nodes[I] := Root;
  Part.Root := Root;
  Part.Changed := True;
  SetPart(Part);
end;

function TWordPackage.Relation(const From, Id: string; out Found: TWordRelation): Boolean;
var
  List, Item: TXmlNode;
begin
  Found := Default(TWordRelation);
  List := Root(RelationsOf(From));
  if List <> nil then
    for Item in List.Items do
      if (Item.Name = 'Relationship') and (Item.Attribute('Id') = Id) then
      begin
        Found.Id := Id;
        Found.Kind := Item.Attribute('Type');
        Found.Target := Item.Attribute('Target');
        Found.External := SameText(Item.Attribute('TargetMode'), 'External');
        Exit(True);
      end;
  Result := False;
end;

function TWordPackage.Target(const From, Id: string): string;
var
  Found: TWordRelation;
begin
  Result := '';
  if Relation(From, Id, Found) and not Found.External then
    Result := PathFrom(From, Found.Target);
end;

function TWordPackage.RelatedPart(const From, Kind: string): string;
var
  List, Item: TXmlNode;
  Text: string;
begin
  Result := '';
  List := Root(RelationsOf(From));
  if List <> nil then
    for Item in List.Items do
      if Item.Name = 'Relationship' then
      begin
        Text := Item.Attribute('Type');
        if Copy(Text, Length(Text) - Length(Kind), MaxInt) = '/' + Kind then
          Exit(PathFrom(From, Item.Attribute('Target')));
      end;
end;

function TWordPackage.RelationsFrom(const From: string): TWordRelations;
var
  List, Item: TXmlNode;
begin
  Result := nil;
  List := Root(RelationsOf(From));
  if List <> nil then
    for Item in List.Items do
      if Item.Name = 'Relationship' then
      begin
        SetLength(Result, Length(Result) + 1);
        Relation(From, Item.Attribute('Id'), Result[High(Result)]);
      end;
end;

procedure TWordPackage.RemoveRelation(const From, Id: string);
var
  List: TXmlNode;
  I: Integer;
begin
  List := Root(RelationsOf(From));
  if List = nil then Exit;
  for I := High(List.Items) downto 0 do
    if (List.Items[I].Name = 'Relationship') and (List.Items[I].Attribute('Id') = Id) then
    begin
      List := FPool.Copy(List);
      RemoveNodes(List.Items, I, 1);
      List.ItemsChanged := True;
      SetRoot(RelationsOf(From), List);
      Exit;
    end;
end;

procedure TWordPackage.RemovePart(const Name: string);
var
  Index, I: Integer;
  Types: TXmlNode;
begin
  Index := IndexOf(Name);
  if Index < 0 then Exit;
  Parts[Index].Removed := True;
  Index := IndexOf(RelationsOf(Name));
  if Index >= 0 then
    Parts[Index].Removed := True;
  Types := Root('[Content_Types].xml');
  if Types <> nil then
    for I := High(Types.Items) downto 0 do
      if (Types.Items[I].Name = 'Override') and
        SameText(Types.Items[I].Attribute('PartName'), '/' + Name) then
      begin
        Types := FPool.Copy(Types);
        RemoveNodes(Types.Items, I, 1);
        Types.ItemsChanged := True;
        SetRoot('[Content_Types].xml', Types);
        Break;
      end;
end;

procedure TWordPackage.AddToPart(const Name, Fallback: string; Node: TXmlNode; First: Boolean);
var
  Old: TXmlNode;
  Part: TWordPart;
  At: Integer;
begin
  Old := Root(Name);
  if Old = nil then
  begin
    Part := Default(TWordPart);
    Part.Name := Name;
    Part.Root := FPool.Parse(Fallback, Part.Nodes);
    SetPart(Part);
    Old := Part.Root;
  end;
  Old := FPool.Copy(Old);
  At := Length(Old.Items);
  if First then
    At := 0;
  InsertNode(Old.Items, At, Node);
  Old.ItemsChanged := True;
  SetRoot(Name, Old);
end;

function TWordPackage.AddRelation(const From, Kind, Target: string; External: Boolean): string;
var
  Node: TXmlNode;
  Number: Integer;
  Found: TWordRelation;
  Path: string;
begin
  Number := 1;
  while Relation(From, 'rId' + IntToStr(Number), Found) do
    Inc(Number);
  Result := 'rId' + IntToStr(Number);
  Path := Target;
  { Parts are named from the folder of the part that uses them. }
  if not External and (FolderOf(From) <> '') and
    (Copy(Target, 1, Length(FolderOf(From))) = FolderOf(From)) then
    Path := Copy(Target, Length(FolderOf(From)) + 1, MaxInt)
  else if not External then
    Path := '/' + Target;
  Node := FPool.NewElement('Relationship', ['Id', Result, 'Type', RelationBase + Kind,
    'Target', Path]);
  if External then
    Node.SetAttribute('TargetMode', 'External');
  AddToPart(RelationsOf(From), '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="' + RelationSpace + '"></Relationships>', Node);
end;

function TWordPackage.AddXmlPart(const Pattern, ContentType: string; Root: TXmlNode): string;
var
  Part: TWordPart;
  Number: Integer;
begin
  Number := 1;
  Result := StringReplace(Pattern, '%d', IntToStr(Number), []);
  while Has(Result) do
  begin
    if Pos('%d', Pattern) = 0 then
      raise EWordFile.Create('part exists');
    Inc(Number);
    Result := StringReplace(Pattern, '%d', IntToStr(Number), []);
  end;
  Part := Default(TWordPart);
  Part.Name := Result;
  Part.Root := Root;
  Part.Changed := True;
  AddNode(Part.Nodes, FPool.NewRaw('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    #10, xnMarkup));
  AddNode(Part.Nodes, Root);
  SetPart(Part);
  AddToPart('[Content_Types].xml', '', FPool.NewElement('Override', ['PartName', '/' + Result,
    'ContentType', ContentType]));
end;

function TWordPackage.AddMedia(const Extension: string; const Data: TBytes): string;
var
  Part: TWordPart;
  Types, Item: TXmlNode;
  Number: Integer;
  Known: Boolean;
  Kind: string;
begin
  Number := 1;
  while Has(FolderOf(FMainName) + 'media/aidocs' + IntToStr(Number) + '.' + Extension) do
    Inc(Number);
  Result := FolderOf(FMainName) + 'media/aidocs' + IntToStr(Number) + '.' + Extension;
  Part := Default(TWordPart);
  Part.Name := Result;
  Part.Data := Data;
  Part.Changed := True;
  SetPart(Part);
  Types := Root('[Content_Types].xml');
  Known := False;
  if Types <> nil then
    for Item in Types.Items do
      if (Item.Name = 'Default') and SameText(Item.Attribute('Extension'), Extension) then
        Known := True;
  if Known then Exit;
  Kind := LowerCase(Extension);
  if Kind = 'jpg' then
    Kind := 'jpeg';
  AddToPart('[Content_Types].xml', '', FPool.NewElement('Default', ['Extension', Extension,
    'ContentType', 'image/' + Kind]), True);
end;

function TWordPackage.Save(NowUtc: TDateTime): TBytes;
var
  Changed: array of TNamedBytes;
  Removed: array of string;
  I, Count: Integer;
begin
  Changed := nil;
  Removed := nil;
  for I := 0 to FArchive.Count - 1 do
    if Parts[I].Removed and not Has(Parts[I].Name) then
    begin
      SetLength(Removed, Length(Removed) + 1);
      Removed[High(Removed)] := Parts[I].Name;
    end;
  SetLength(Changed, Length(Parts));
  Count := 0;
  { The strict kind is written in the common one, all of it. }
  if FStrict then
    for I := 0 to FArchive.Count - 1 do
      if not Parts[I].Changed and
        (SameText(ExtractFileExt(Parts[I].Name), '.xml') or
        SameText(ExtractFileExt(Parts[I].Name), '.rels')) and
        (Pos('purl.oclc.org', TextOfBytes(FArchive.Read(I))) > 0) then
      begin
        Loaded(I);
        Parts[I].Changed := True;
      end;
  for I := 0 to High(Parts) do
    if Parts[I].Changed and not Parts[I].Removed then
    begin
      if Parts[I].Root <> nil then
        Changed[Count] := NamedBytes(Parts[I].Name, WriteNodes(Parts[I].Nodes))
      else
        Changed[Count] := NamedBytes(Parts[I].Name, Parts[I].Data);
      Inc(Count);
    end;
  if (Count = 0) and (Removed = nil) then
    Exit(FBytes);
  SetLength(Changed, Count);
  Result := FArchive.Rewrite(Changed, Removed, NowUtc);
end;

initialization
  PlainNumbers := DefaultFormatSettings;
  PlainNumbers.DecimalSeparator := '.';
end.
