{ The files inside a workbook, and which of them belong together.

  Files that are not changed keep their bytes. Changes are held as texts beside the archive,
  so an edit can be undone by putting an older list of them back. }
unit Office.Sheet.Package;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.ZipArchive, Office.Sheet.Refs;

type
  ESheetPackage = class(Exception);

  TPartText = record
    Name, Text: string;
    Removed: Boolean;
  end;
  TPartTexts = array of TPartText;

  TPartNames = array of string;

  { A sheet as the workbook lists it }
  TSheetEntry = record
    Name, RelationId, Part: string;
    SheetId: Integer;
    { visible, hidden or veryHidden }
    State: string;
    { Charts can have sheets of their own, which have no cells }
    IsWorksheet: Boolean;
  end;
  TSheetEntries = array of TSheetEntry;

  TSheetPackage = class
  private
    FBytes: TBytes;
    FArchive: TZipArchive;
    FChanged: TPartTexts;
    { Texts that were read before }
    FRead: TPartTexts;
    FWorkbookPart: string;
    function FindChanged(const Name: string): Integer;
    procedure AddToTypes(const Part, ContentType: string);
    procedure AddRelation(const Owner, Id, RelationType, Target: string);
    procedure DropPart(const Name: string);
    procedure RenumberNames(const NewIndex: array of Integer);
  public
    constructor Create(const Bytes: TBytes);
    destructor Destroy; override;
    function Has(const Name: string): Boolean;
    function Read(const Name: string): string;
    procedure Write(const Name, Text: string);
    procedure Remove(const Name: string);
    { Changes since the file was opened. The list can be kept and put back. }
    function Snapshot: TPartTexts;
    procedure Restore(const Parts: TPartTexts);
    { Names that start and end like this, in the order of the archive }
    function PartsLike(const Start, Ending: string): TPartNames;
    { What the part points to with relations of this kind, such as 'drawing' }
    function Related(const Part, Kind: string): TPartNames;
    function Sheets: TSheetEntries;
    { Puts in an empty sheet and returns its part }
    function AddSheet(const Name: string; Index: Integer): string;
    { Takes the sheet away with everything that belongs to it alone }
    procedure RemoveSheet(Index: Integer);
    procedure RenameSheet(Index: Integer; const NewName: string);
    procedure MoveSheet(From, Target: Integer);
    procedure HideSheet(Index: Integer; Hidden: Boolean);
    procedure SetActiveSheet(Index: Integer);
    function ActiveSheet: Integer;
    { Makes sure that Excel works everything out when it opens the file }
    procedure AskForCalculation;
    procedure DropCalcChain;
    procedure WriteStyles(const Xml: string);
    { The number that marks formulas which spill, or 0 when the file does not let us }
    function DynamicArrayMark: Integer;
    { The archive with all changes and with these parts on top }
    function Save(const Extra: array of TNamedBytes; NowUtc: TDateTime): TBytes;
    property WorkbookPart: string read FWorkbookPart;
  end;

{ xl/worksheets/sheet1.xml -> xl/worksheets/_rels/sheet1.xml.rels }
function RelationsOf(const Part: string): string;
{ A workbook with one empty sheet }
function EmptyWorkbook(const SheetName: string): TBytes;
function EmptySheetXml: string;

implementation

uses
  StrUtils, Office.Sheet.Xml, Office.Sheet.Styles, Office.Sheet.Structure;

const
  XmlHead = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  MainSpace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  RelationSpace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  PackageSpace = 'http://schemas.openxmlformats.org/package/2006/';
  TypeStart = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
  TypesPart = '[Content_Types].xml';

function RelationsOf(const Part: string): string;
var
  At: Integer;
begin
  At := LastDelimiter('/', Part);
  Result := Copy(Part, 1, At) + '_rels/' + Copy(Part, At + 1, MaxInt) + '.rels';
end;

{ The name of a part that a relation of Owner names }
function TargetPart(const Owner, Target: string): string;
var
  Folder, Rest: string;
begin
  if StartsStr('/', Target) then
    Exit(Copy(Target, 2, MaxInt));
  Folder := Copy(Owner, 1, LastDelimiter('/', Owner));
  Rest := Target;
  while Rest <> '' do
    if StartsStr('../', Rest) then
    begin
      Delete(Rest, 1, 3);
      Folder := Copy(Folder, 1, LastDelimiter('/', Copy(Folder, 1, Length(Folder) - 1)));
    end
    else if StartsStr('./', Rest) then
      Delete(Rest, 1, 2)
    else
      Break;
  Result := Folder + Rest;
end;

function EmptySheetXml: string;
begin
  Result := XmlHead + #10'<worksheet xmlns="' + MainSpace + '" xmlns:r="' + RelationSpace +
    '"><dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews>' +
    '<sheetData/></worksheet>';
end;

function EmptyWorkbook(const SheetName: string): TBytes;
begin
  Result := BuildZip([
    NamedBytes(TypesPart, XmlHead + '<Types xmlns="' + PackageSpace + 'content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.' +
      'relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="' + TypeStart + 'sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="' + TypeStart +
      'worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="' + TypeStart +
      'styles+xml"/></Types>'),
    NamedBytes('_rels/.rels', XmlHead + '<Relationships xmlns="' + PackageSpace +
      'relationships"><Relationship Id="rId1" Type="' + RelationSpace +
      '/officeDocument" Target="xl/workbook.xml"/></Relationships>'),
    NamedBytes('xl/workbook.xml', XmlHead + '<workbook xmlns="' + MainSpace + '" xmlns:r="' +
      RelationSpace + '"><bookViews><workbookView/></bookViews><sheets><sheet name="' +
      EscapeXmlAttribute(SheetName) + '" sheetId="1" r:id="rId1"/></sheets></workbook>'),
    NamedBytes('xl/_rels/workbook.xml.rels', XmlHead + '<Relationships xmlns="' +
      PackageSpace + 'relationships"><Relationship Id="rId1" Type="' + RelationSpace +
      '/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="' +
      RelationSpace + '/styles" Target="styles.xml"/></Relationships>'),
    NamedBytes('xl/worksheets/sheet1.xml', EmptySheetXml),
    NamedBytes('xl/styles.xml', DefaultStylesXml)], Now);
end;

{ TSheetPackage }

constructor TSheetPackage.Create(const Bytes: TBytes);
var
  Reader: TTagReader;
begin
  inherited Create;
  FBytes := Bytes;
  FArchive := TZipArchive.Create(Bytes);
  if Has('EncryptedPackage') then
    raise ESheetPackage.Create('암호로 잠긴 파일은 열 수 없습니다.');
  FWorkbookPart := 'xl/workbook.xml';
  if Has('_rels/.rels') then
  begin
    Reader.Init(Read('_rels/.rels'));
    while Reader.Next do
      if (Reader.Name = 'Relationship') and EndsStr('/officeDocument',
        Reader.Attribute('Type')) then
        FWorkbookPart := TargetPart('', Reader.Attribute('Target'));
  end;
  if not Has(FWorkbookPart) then
    raise ESheetPackage.Create('엑셀 통합 문서가 아닙니다.');
end;

destructor TSheetPackage.Destroy;
begin
  FArchive.Free;
  inherited;
end;

function TSheetPackage.FindChanged(const Name: string): Integer;
begin
  for Result := 0 to High(FChanged) do
    if FChanged[Result].Name = Name then
      Exit;
  Result := -1;
end;

function TSheetPackage.Has(const Name: string): Boolean;
var
  At: Integer;
begin
  At := FindChanged(Name);
  if At >= 0 then
    Exit(not FChanged[At].Removed);
  Result := FArchive.IndexOf(Name) >= 0;
end;

function TSheetPackage.Read(const Name: string): string;
var
  At: Integer;
  Data: TBytes;
begin
  At := FindChanged(Name);
  if At >= 0 then
    Exit(FChanged[At].Text);
  for At := 0 to High(FRead) do
    if FRead[At].Name = Name then
      Exit(FRead[At].Text);
  Data := nil;
  if not FArchive.Read(Name, Data) then
    raise ESheetPackage.Create('파일 안에 ' + Name + '이(가) 없습니다.');
  Result := TextOfBytes(Data);
  if StartsStr(#$EF#$BB#$BF, Result) then
    Delete(Result, 1, 3);
  if StartsStr(#$FF#$FE, Result) or StartsStr(#$FE#$FF, Result) then
    raise ESheetPackage.Create('UTF-16으로 쓴 파일은 열 수 없습니다.');
  Result := WithoutMainPrefix(Result);
  { Large parts are read once, and their texts live with the ones who asked }
  if Length(Result) > 2000000 then
    Exit;
  SetLength(FRead, Length(FRead) + 1);
  FRead[High(FRead)].Name := Name;
  FRead[High(FRead)].Text := Result;
end;

procedure TSheetPackage.Write(const Name, Text: string);
var
  At: Integer;
begin
  At := FindChanged(Name);
  if At < 0 then
  begin
    At := Length(FChanged);
    SetLength(FChanged, At + 1);
    FChanged[At].Name := Name;
  end;
  FChanged[At].Text := Text;
  FChanged[At].Removed := False;
end;

procedure TSheetPackage.Remove(const Name: string);
begin
  if not Has(Name) then
    Exit;
  Write(Name, '');
  FChanged[FindChanged(Name)].Removed := True;
end;

function TSheetPackage.Snapshot: TPartTexts;
begin
  Result := Copy(FChanged);
end;

procedure TSheetPackage.Restore(const Parts: TPartTexts);
begin
  FChanged := Copy(Parts);
end;

function TSheetPackage.PartsLike(const Start, Ending: string): TPartNames;

  procedure Add(const Name: string);
  begin
    if not StartsStr(Start, Name) or not EndsStr(Ending, Name) then
      Exit;
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := Name;
  end;

var
  I: Integer;
begin
  Result := nil;
  for I := 0 to FArchive.Count - 1 do
    if FindChanged(FArchive.Parts[I].Name) < 0 then
      Add(FArchive.Parts[I].Name);
  for I := 0 to High(FChanged) do
    if not FChanged[I].Removed then
      Add(FChanged[I].Name);
end;

function TSheetPackage.Related(const Part, Kind: string): TPartNames;
var
  Reader: TTagReader;
  Name: string;
begin
  Result := nil;
  if not Has(RelationsOf(Part)) then
    Exit;
  Reader.Init(Read(RelationsOf(Part)));
  while Reader.Next do
  begin
    if (Reader.Name <> 'Relationship') or (Reader.Kind = tkClose) or
      (Reader.Attribute('TargetMode') = 'External') then
      Continue;
    if (Kind <> '') and not EndsStr('/' + Kind, Reader.Attribute('Type')) then
      Continue;
    Name := TargetPart(Part, Reader.Attribute('Target'));
    if not Has(Name) then
      Continue;
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := Name;
  end;
end;

function TSheetPackage.Sheets: TSheetEntries;
var
  Reader, Relations: TTagReader;
  Entry: TSheetEntry;
  Text: string;
  I: Integer;
begin
  Result := nil;
  Text := Read(FWorkbookPart);
  Reader.Init(Text);
  while Reader.Next do
  begin
    if (Reader.Name <> 'sheet') or (Reader.Kind = tkClose) then
      Continue;
    Entry := Default(TSheetEntry);
    Entry.Name := Reader.Attribute('name');
    Entry.SheetId := Reader.Whole('sheetId', 0);
    Entry.State := Reader.Attribute('state');
    if Entry.State = '' then
      Entry.State := 'visible';
    Entry.RelationId := Reader.RelationId;
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := Entry;
  end;
  Relations.Init(Read(RelationsOf(FWorkbookPart)));
  while Relations.Next do
    if (Relations.Name = 'Relationship') and (Relations.Kind <> tkClose) then
      for I := 0 to High(Result) do
        if Result[I].RelationId = Relations.Attribute('Id') then
        begin
          Result[I].Part := TargetPart(FWorkbookPart, Relations.Attribute('Target'));
          Result[I].IsWorksheet := EndsStr('/worksheet', Relations.Attribute('Type')) and
            Has(Result[I].Part);
        end;
end;

procedure TSheetPackage.AddToTypes(const Part, ContentType: string);
var
  Text: string;
begin
  Text := Read(TypesPart);
  if Pos('PartName="/' + Part + '"', Text) > 0 then
    Exit;
  Write(TypesPart, Splice(Text, LastPos('</Types>', Text), LastPos('</Types>', Text),
    '<Override PartName="/' + Part + '" ContentType="' + ContentType + '"/>'));
end;

function FreeRelationId(const Relations: string): string;
var
  Reader: TTagReader;
  Id: string;
  Highest: Integer;
begin
  Highest := 0;
  Reader.Init(Relations);
  while Reader.Next do
    if Reader.Name = 'Relationship' then
    begin
      Id := Reader.Attribute('Id');
      if StartsStr('rId', Id) and (StrToIntDef(Copy(Id, 4, MaxInt), 0) > Highest) then
        Highest := StrToIntDef(Copy(Id, 4, MaxInt), 0);
    end;
  Result := 'rId' + IntToStr(Highest + 1);
end;

procedure TSheetPackage.AddRelation(const Owner, Id, RelationType, Target: string);
var
  Text: string;
  At: Integer;
begin
  Text := Read(RelationsOf(Owner));
  At := LastPos('</Relationships>', Text);
  Write(RelationsOf(Owner), Splice(Text, At, At, '<Relationship Id="' + Id + '" Type="' +
    RelationType + '" Target="' + Target + '"/>'));
end;

{ Removes a part, its relations and its content type }
procedure TSheetPackage.DropPart(const Name: string);
var
  Reader: TTagReader;
  Text: string;
begin
  Text := Read(TypesPart);
  Reader.Init(Text);
  while Reader.Next do
    if (Reader.Name = 'Override') and (Reader.Attribute('PartName') = '/' + Name) then
    begin
      Write(TypesPart, Splice(Text, Reader.Start, Reader.Finish, ''));
      Break;
    end;
  Remove(Name);
  Remove(RelationsOf(Name));
end;

{ Names that hold for one sheet say so by its number. -1 stands for a sheet that is gone. }
procedure TSheetPackage.RenumberNames(const NewIndex: array of Integer);
var
  Reader: TTagReader;
  Output: TTextOut;
  Text, Tag: string;
  Copied, Old, Left: Integer;
  Element: TElement;
begin
  Text := Read(FWorkbookPart);
  Reader.Init(Text);
  Output.Init(Length(Text) + 256);
  Copied := 1;
  Left := 0;
  while Reader.Next do
  begin
    if (Reader.Name <> 'definedName') or (Reader.Kind = tkClose) then
      Continue;
    Old := Reader.Whole('localSheetId', -1);
    if (Old < 0) or (Old > High(NewIndex)) then
    begin
      Inc(Left);
      Continue;
    end;
    Output.AddPart(Text, Copied, Reader.Start - Copied);
    Tag := Copy(Text, Reader.Start, Reader.Finish - Reader.Start);
    if NewIndex[Old] < 0 then
    begin
      Reader.Skip;
      Copied := Reader.Finish;
      Continue;
    end;
    Inc(Left);
    Output.Add(SetTagAttribute(Tag, 'localSheetId', IntToStr(NewIndex[Old])));
    Copied := Reader.Finish;
  end;
  Output.AddPart(Text, Copied, Length(Text) + 1 - Copied);
  Text := Output.Text;
  if (Left = 0) and FindElement(Text, 'definedNames', 1, Element) then
    Text := Splice(Text, Element.Start, Element.Finish, '');
  Write(FWorkbookPart, Text);
end;

function TSheetPackage.ActiveSheet: Integer;
var
  Reader: TTagReader;
begin
  Result := 0;
  Reader.Init(Read(FWorkbookPart));
  while Reader.Next do
    if Reader.Name = 'workbookView' then
      Exit(Reader.Whole('activeTab', 0));
end;

procedure TSheetPackage.SetActiveSheet(Index: Integer);
var
  Reader: TTagReader;
  Text, Tag: string;
begin
  Text := Read(FWorkbookPart);
  Reader.Init(Text);
  while Reader.Next do
    if Reader.Name = 'workbookView' then
    begin
      if Reader.Whole('activeTab', 0) = Index then
        Exit;
      Tag := Copy(Text, Reader.Start, Reader.Finish - Reader.Start);
      if Index = 0 then
        Tag := DropTagAttribute(Tag, 'activeTab')
      else
        Tag := SetTagAttribute(Tag, 'activeTab', IntToStr(Index));
      Write(FWorkbookPart, Splice(Text, Reader.Start, Reader.Finish, Tag));
      Exit;
    end;
end;

function TSheetPackage.AddSheet(const Name: string; Index: Integer): string;
var
  Reader: TTagReader;
  Text, Id, Tag, Folder: string;
  Names: TPartNames;
  All: TSheetEntries;
  Moved: array of Integer;
  I, Highest, Number, At, Count: Integer;
begin
  All := Sheets;
  Folder := Copy(FWorkbookPart, 1, LastDelimiter('/', FWorkbookPart));
  Highest := 0;
  Names := PartsLike(Folder + 'worksheets/sheet', '.xml');
  for I := 0 to High(Names) do
  begin
    Number := StrToIntDef(ChangeFileExt(Copy(Names[I], Length(Folder) + 17, MaxInt), ''), 0);
    if Number > Highest then
      Highest := Number;
  end;
  Result := Folder + 'worksheets/sheet' + IntToStr(Highest + 1) + '.xml';
  Write(Result, EmptySheetXml);
  AddToTypes(Result, TypeStart + 'worksheet+xml');
  Id := FreeRelationId(Read(RelationsOf(FWorkbookPart)));
  AddRelation(FWorkbookPart, Id, RelationSpace + '/worksheet', 'worksheets/sheet' +
    IntToStr(Highest + 1) + '.xml');
  Highest := 0;
  for I := 0 to High(All) do
    if All[I].SheetId > Highest then
      Highest := All[I].SheetId;
  Tag := '<sheet name="' + EscapeXmlAttribute(Name) + '" sheetId="' + IntToStr(Highest + 1) +
    '" r:id="' + Id + '"/>';
  Text := Read(FWorkbookPart);
  Reader.Init(Text);
  At := 0;
  Count := 0;
  while Reader.Next do
    if (Reader.Name = 'sheets') and (Reader.Kind = tkClose) then
    begin
      if At = 0 then
        At := Reader.Start;
      Break;
    end
    else if (Reader.Name = 'sheet') and (Reader.Kind <> tkClose) then
    begin
      if Count = Index then
        At := Reader.Start;
      Inc(Count);
    end;
  if At = 0 then
    raise ESheetPackage.Create('통합 문서의 시트 목록을 읽을 수 없습니다.');
  Write(FWorkbookPart, Splice(Text, At, At, Tag));
  if Index >= Length(All) then
    Exit;
  SetLength(Moved, Length(All));
  for I := 0 to High(Moved) do
    Moved[I] := I + Ord(I >= Index);
  RenumberNames(Moved);
end;

{ The text without one element }
function Without(const Text: string; const Name, Attribute, Value: string): string;
var
  Reader: TTagReader;
  Start: Integer;
begin
  Reader.Init(Text);
  while Reader.Next do
    if (Reader.Name = Name) and (Reader.Kind <> tkClose) and
      ((Attribute = 'r:id') and (Reader.RelationId = Value) or
      (Reader.Attribute(Attribute) = Value)) then
    begin
      Start := Reader.Start;
      if Reader.Kind = tkOpen then
        Reader.Skip;
      Exit(Splice(Text, Start, Reader.Finish, ''));
    end;
  Result := Text;
end;

procedure TSheetPackage.RemoveSheet(Index: Integer);
var
  All: TSheetEntries;
  Owned, Kept: TPartNames;
  Moved: array of Integer;
  I: Integer;

  procedure Gather(var List: TPartNames; const Name: string);
  var
    J: Integer;
    Next: TPartNames;
  begin
    for J := 0 to High(List) do
      if List[J] = Name then
        Exit;
    SetLength(List, Length(List) + 1);
    List[High(List)] := Name;
    Next := Related(Name, '');
    for J := 0 to High(Next) do
      if Next[J] <> FWorkbookPart then
        Gather(List, Next[J]);
  end;

  function IsKept(const Name: string): Boolean;
  var
    J: Integer;
  begin
    for J := 0 to High(Kept) do
      if Kept[J] = Name then
        Exit(True);
    Result := False;
  end;

begin
  All := Sheets;
  Owned := nil;
  Kept := nil;
  Gather(Owned, All[Index].Part);
  Write(FWorkbookPart, Without(Read(FWorkbookPart), 'sheet', 'r:id', All[Index].RelationId));
  Write(RelationsOf(FWorkbookPart), Without(Read(RelationsOf(FWorkbookPart)), 'Relationship',
    'Id', All[Index].RelationId));
  { What the rest of the workbook reaches stays }
  Gather(Kept, FWorkbookPart);
  for I := 0 to High(Owned) do
    if not IsKept(Owned[I]) then
      DropPart(Owned[I]);
  SetLength(Moved, Length(All));
  for I := 0 to High(Moved) do
    Moved[I] := I - Ord(I > Index);
  Moved[Index] := -1;
  RenumberNames(Moved);
end;

procedure TSheetPackage.RenameSheet(Index: Integer; const NewName: string);
var
  All: TSheetEntries;
  Names: TPartNames;
  Text, Changed: string;
  Reader: TTagReader;
  I, Count: Integer;
begin
  All := Sheets;
  Text := RenameSheetInElements(Read(FWorkbookPart), 'definedName', All[Index].Name, NewName);
  Reader.Init(Text);
  Count := 0;
  while Reader.Next do
    if (Reader.Name = 'sheet') and (Reader.Kind <> tkClose) then
    begin
      if Count = Index then
      begin
        Text := Splice(Text, Reader.Start, Reader.Finish, SetTagAttribute(Copy(Text,
          Reader.Start, Reader.Finish - Reader.Start), 'name', NewName));
        Break;
      end;
      Inc(Count);
    end;
  Write(FWorkbookPart, Text);
  Names := PartsLike('xl/charts/', '.xml');
  for I := 0 to High(Names) do
  begin
    Text := Read(Names[I]);
    Changed := RenameSheetInElements(Text, 'c:f', All[Index].Name, NewName);
    if Changed <> Text then
      Write(Names[I], Changed);
  end;
  Names := PartsLike('xl/pivotCache/pivotCacheDefinition', '.xml');
  for I := 0 to High(Names) do
  begin
    Text := Read(Names[I]);
    Reader.Init(Text);
    while Reader.Next do
      if (Reader.Name = 'worksheetSource') and SameSheetName(Reader.Attribute('sheet'),
        All[Index].Name) then
      begin
        Write(Names[I], Splice(Text, Reader.Start, Reader.Finish, SetTagAttribute(Copy(Text,
          Reader.Start, Reader.Finish - Reader.Start), 'sheet', NewName)));
        Break;
      end;
  end;
end;

procedure TSheetPackage.MoveSheet(From, Target: Integer);
var
  Reader: TTagReader;
  Text, Inner: string;
  Tags: TPartNames;
  Moved: array of Integer;
  Order: array of Integer;
  First, Last, I, J: Integer;
begin
  if From = Target then
    Exit;
  Text := Read(FWorkbookPart);
  Reader.Init(Text);
  Tags := nil;
  First := 0;
  Last := 0;
  while Reader.Next do
    if (Reader.Name = 'sheet') and (Reader.Kind <> tkClose) then
    begin
      if First = 0 then
        First := Reader.Start;
      I := Reader.Start;
      if Reader.Kind = tkOpen then
        Reader.Skip;
      Last := Reader.Finish;
      SetLength(Tags, Length(Tags) + 1);
      Tags[High(Tags)] := Copy(Text, I, Last - I);
    end;
  Order := nil;
  for I := 0 to High(Tags) do
    if I <> From then
    begin
      SetLength(Order, Length(Order) + 1);
      Order[High(Order)] := I;
    end;
  SetLength(Order, Length(Tags));
  for J := High(Order) downto Target + 1 do
    Order[J] := Order[J - 1];
  Order[Target] := From;
  SetLength(Moved, Length(Tags));
  Inner := '';
  for I := 0 to High(Order) do
  begin
    Inner := Inner + Tags[Order[I]];
    Moved[Order[I]] := I;
  end;
  Write(FWorkbookPart, Splice(Text, First, Last, Inner));
  RenumberNames(Moved);
end;

procedure TSheetPackage.HideSheet(Index: Integer; Hidden: Boolean);
var
  Reader: TTagReader;
  Text, Tag: string;
  Count: Integer;
begin
  Text := Read(FWorkbookPart);
  Reader.Init(Text);
  Count := 0;
  while Reader.Next do
    if (Reader.Name = 'sheet') and (Reader.Kind <> tkClose) then
    begin
      if Count = Index then
      begin
        Tag := DropTagAttribute(Copy(Text, Reader.Start, Reader.Finish - Reader.Start),
          'state');
        if Hidden then
          Tag := AddTagAttribute(Tag, 'state', 'hidden');
        Write(FWorkbookPart, Splice(Text, Reader.Start, Reader.Finish, Tag));
        Exit;
      end;
      Inc(Count);
    end;
end;

procedure TSheetPackage.AskForCalculation;
var
  Text: string;
  Reader: TTagReader;
  At: Integer;
begin
  Text := Read(FWorkbookPart);
  Reader.Init(Text);
  while Reader.Next do
    if (Reader.Name = 'calcPr') and (Reader.Kind <> tkClose) then
    begin
      if Reader.Attribute('fullCalcOnLoad') <> '1' then
        Write(FWorkbookPart, Splice(Text, Reader.Start, Reader.Finish, SetTagAttribute(
          Copy(Text, Reader.Start, Reader.Finish - Reader.Start), 'fullCalcOnLoad', '1')));
      Exit;
    end;
  At := Pos('</definedNames>', Text) + Length('</definedNames>');
  if At = Length('</definedNames>') then
    At := Pos('</sheets>', Text) + Length('</sheets>');
  if At > Length('</sheets>') then
    Write(FWorkbookPart, Splice(Text, At, At, '<calcPr fullCalcOnLoad="1"/>'));
end;

procedure TSheetPackage.DropCalcChain;
var
  Names: TPartNames;
  I: Integer;
  Reader: TTagReader;
  Text: string;
begin
  Names := Related(FWorkbookPart, 'calcChain');
  for I := 0 to High(Names) do
  begin
    DropPart(Names[I]);
    Text := Read(RelationsOf(FWorkbookPart));
    Reader.Init(Text);
    while Reader.Next do
      if (Reader.Name = 'Relationship') and EndsStr('/calcChain', Reader.Attribute('Type')) then
      begin
        Write(RelationsOf(FWorkbookPart), Splice(Text, Reader.Start, Reader.Finish, ''));
        Break;
      end;
  end;
end;

procedure TSheetPackage.WriteStyles(const Xml: string);
var
  Names: TPartNames;
  Folder: string;
begin
  Names := Related(FWorkbookPart, 'styles');
  if Names <> nil then
  begin
    Write(Names[0], Xml);
    Exit;
  end;
  Folder := Copy(FWorkbookPart, 1, LastDelimiter('/', FWorkbookPart));
  Write(Folder + 'styles.xml', Xml);
  AddToTypes(Folder + 'styles.xml', TypeStart + 'styles+xml');
  AddRelation(FWorkbookPart, FreeRelationId(Read(RelationsOf(FWorkbookPart))), RelationSpace +
    '/styles', 'styles.xml');
end;

{ Which record of the metadata stands for a dynamic array. Types and records count from 1,
  and other kinds of metadata may come first. }
function DynamicRecord(const Xml: string): Integer;
var
  Reader: TTagReader;
  Types, Wanted, Records: Integer;
  Inside: Boolean;
begin
  Types := 0;
  Wanted := 0;
  Records := 0;
  Inside := False;
  Reader.Init(Xml);
  while Reader.Next do
  begin
    if Reader.Name = 'cellMetadata' then
      Inside := Reader.Kind = tkOpen;
    if Reader.Kind = tkClose then
      Continue;
    if Reader.Name = 'metadataType' then
    begin
      Inc(Types);
      if (Wanted = 0) and (Reader.Attribute('name') = 'XLDAPR') then
        Wanted := Types;
    end;
    if Inside and (Reader.Name = 'bk') then
      Inc(Records);
    if Inside and (Wanted > 0) and (Reader.Name = 'rc') and (Reader.Whole('t', 0) = Wanted) then
      Exit(Records);
  end;
  Result := 0;
end;

function TSheetPackage.DynamicArrayMark: Integer;
const
  Mark = XmlHead + '<metadata xmlns="' + MainSpace + '" xmlns:xda="http://schemas.microsoft.' +
    'com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType ' +
    'name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" ' +
    'merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" ' +
    'coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk>' +
    '<extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties ' +
    'fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata ' +
    'count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';
var
  Name: string;
begin
  Name := Copy(FWorkbookPart, 1, LastDelimiter('/', FWorkbookPart)) + 'metadata.xml';
  if Has(Name) then
    Exit(DynamicRecord(Read(Name)));
  Write(Name, Mark);
  AddToTypes(Name, TypeStart + 'sheetMetadata+xml');
  if Related(FWorkbookPart, 'sheetMetadata') = nil then
    AddRelation(FWorkbookPart, FreeRelationId(Read(RelationsOf(FWorkbookPart))),
      RelationSpace + '/sheetMetadata', 'metadata.xml');
  Result := 1;
end;

function TSheetPackage.Save(const Extra: array of TNamedBytes; NowUtc: TDateTime): TBytes;
var
  Parts: TNamedBytesArray;
  Removed: array of string;
  I, J: Integer;
  Replaced: Boolean;
begin
  Parts := nil;
  Removed := nil;
  for I := 0 to High(FChanged) do
  begin
    if FChanged[I].Removed then
    begin
      SetLength(Removed, Length(Removed) + 1);
      Removed[High(Removed)] := FChanged[I].Name;
      Continue;
    end;
    Replaced := False;
    for J := 0 to High(Extra) do
      Replaced := Replaced or (Extra[J].Name = FChanged[I].Name);
    if Replaced then
      Continue;
    SetLength(Parts, Length(Parts) + 1);
    Parts[High(Parts)] := NamedBytes(FChanged[I].Name, FChanged[I].Text);
  end;
  for J := 0 to High(Extra) do
  begin
    SetLength(Parts, Length(Parts) + 1);
    Parts[High(Parts)] := Extra[J];
  end;
  { Without a change, not one byte is different }
  if (Parts = nil) and (Removed = nil) then
    Exit(FBytes);
  Result := FArchive.Rewrite(Parts, Removed, NowUtc);
end;

end.
