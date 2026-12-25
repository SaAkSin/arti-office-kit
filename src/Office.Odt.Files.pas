{ OpenDocument texts: the parts of the file, its styles, and what the styles say in the terms of
  Word and back. The rules are those of packages/odt-engine. }
unit Office.Odt.Files;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils, Office.Drawio.Xml, Office.ZipArchive, Office.Word.Types;

type
  EOdtFile = class(Exception);

  { Both parts have styles of their own, and the same name can be in both of them. }
  TOdtPart = (opContent, opStyles);

  TOdtStyle = class
  public
    Name, Family, Parent: string;
    Node: TXmlNode;
    Part: TOdtPart;
    IsAuto: Boolean;
  end;

  { What the elements of a style, or of several on top of each other, say }
  TOdtProps = class
  private
    FItems: array of TXmlAttribute;
    function GetValue(const Name: string): string;
  public
    { The style:tab-stops that count, or nil }
    Tabs: TXmlNode;
    function Has(const Name: string): Boolean;
    procedure Put(const Name, Value: string);
    { The attributes of an element of a style. Node may be nil. }
    procedure Take(Node: TXmlNode);
    property Values[const Name: string]: string read GetValue; default;
  end;

  { The same of both formats, with the same rounding. Lengths are in twips. }
  TOdtParaKeys = record
    Align, Line, Shading, Tabs: string;
    Left, Right, First, Before, After: Integer;
    KeepNext, KeepLines, PageBreak, IsRtl, OffGrid, IsClose: Boolean;
  end;
  TOdtRunKeys = record
    Bold, Italic, Underline, Strike, Hidden: Boolean;
    Vertical: TWordVertical;
    Caps: TWordCaps;
    Color, Ascii, EastAsia, Cs, Ground: string;
    Size, Spacing, Scale: Integer;
  end;

  { Changes of attributes. An empty value takes the attribute away. }
  TOdtChanges = array of TXmlAttribute;

  TOdtFile = class
  private
    FArchive: TZipArchive;
    FBytes: TBytes;
    FFaces: array[TOdtPart] of TStringList;
    FPool: TXmlPool;
    FStyles: TObjectList;
    FIndex: TStringList;
    FOwnCount: Integer;
    function NewStyle(Node: TXmlNode; const Family, Name: string; Part: TOdtPart;
      IsAuto: Boolean): TOdtStyle;
    procedure ReadStyles(Root: TXmlNode; Part: TOdtPart);
    procedure CheckKind;
  public
    { Everything at the top of the two parts, and the roots }
    Nodes: array[TOdtPart] of TXmlNodes;
    Roots: array[TOdtPart] of TXmlNode;
    { The office:text }
    Text: TXmlNode;
    { Raises EOdtFile, EZipError or EXmlError. The messages of EOdtFile are "encrypted",
      "no text" and "broken". }
    constructor Create(const Bytes: TBytes);
    destructor Destroy; override;
    { Nil when there is no such style. An automatic one of the part comes first. }
    function Find(const Family, Name: string; Part: TOdtPart): TOdtStyle;
    function FindCommon(const Family, Name: string): TOdtStyle;
    function DefaultStyle(const Family: string): TXmlNode;
    { The style of text:list-style and the like }
    function FindNode(const Element, Name: string; Part: TOdtPart): TXmlNode;
    { Adds what the element Properties of a style and of those below it says }
    procedure Collect(Style: TOdtStyle; const Properties: string; Props: TOdtProps;
      WithParents: Boolean = True; WithDefault: Boolean = True);
    { Adds a style that is not in the file, until ForgetStyles }
    function AddStyle(const Xml: string; Part: TOdtPart; IsAuto: Boolean): TOdtStyle;
    procedure ForgetStyles;
    { The family of a font that a style names }
    function Face(const Name: string; Part: TOdtPart): string;
    { The name of a font, or empty when the part does not know it }
    function FaceNamed(const Family: string; Part: TOdtPart): string;
    function Read(const Name: string): TBytes;
    property Archive: TZipArchive read FArchive;
    property Bytes: TBytes read FBytes;
    property Pool: TXmlPool read FPool;
    property Styles: TObjectList read FStyles;
  end;

const
  OdtMimeType = 'application/vnd.oasis.opendocument.text';
  PartNames: array[TOdtPart] of string = ('content.xml', 'styles.xml');
  ParaProps = 'style:paragraph-properties';
  TextProps = 'style:text-properties';

{ In twips. False for what is no length, such as a part of something. }
function ReadLength(const Text: string; out Value: Double): Boolean;
function TwipsOf(const Text: string; Default: Integer = 0): Integer;
{ As a length in centimeters. What a tenth of a millimeter fits is written that way. }
function LengthText(Twips: Double): string;
function PartOf(const Text: string; out Value: Double): Boolean;
function ColorOf(const Text: string): string;
function QuoteFont(const Name: string): string;

function OdtParaKeys(Props: TOdtProps): TOdtParaKeys;
function OdtRunKeys(Props: TOdtProps; Source: TOdtFile; Part: TOdtPart): TOdtRunKeys;
function WordParaKeys(const Look: TWordParaLook; Before, After: Integer): TOdtParaKeys;
function WordRunKeys(const Look: TWordRunLook): TOdtRunKeys;
{ The inside of a w:pPr. Only what the attributes say. Left is what tabs are counted from. }
function WordParaXml(Props: TOdtProps; Left: Integer): string;
function WordRunXml(Props: TOdtProps; Source: TOdtFile; Part: TOdtPart): string;
{ What has to be said on top of Old so that New comes out }
function ParaChanges(const Old, New: TOdtParaKeys): TOdtChanges;
function RunChanges(const Old, New: TOdtRunKeys): TOdtChanges;
{ The elements style:tab-stop for the keys }
function TabStopsXml(const Keys: string; Left: Integer): string;
procedure AddChange(var Changes: TOdtChanges; const Name, Value: string);

{ Node may be nil. }
function ChildElement(Node: TXmlNode; const Name: string): TXmlNode;

implementation

uses
  Math, StrUtils, Office.ZipGate, Office.Word.Lines;

var
  PlainNumbers: TFormatSettings;

function ReadLength(const Text: string; out Value: Double): Boolean;
var
  I: Integer;
  Factor: Double;
  Dimension: string;
begin
  I := 1;
  while (I <= Length(Text)) and (Text[I] in ['0'..'9', '.', '-', '+']) do
    Inc(I);
  Dimension := LowerCase(Trim(Copy(Text, I, MaxInt)));
  Factor := 0;
  if Dimension = 'cm' then Factor := 1440 / 2.54
  else if Dimension = 'mm' then Factor := 144 / 2.54
  else if (Dimension = 'in') or (Dimension = 'inch') then Factor := 1440
  else if Dimension = 'pt' then Factor := 20
  else if Dimension = 'pc' then Factor := 240
  else if Dimension = 'px' then Factor := 15;
  Result := (Factor > 0) and TryStrToFloat(Copy(Text, 1, I - 1), Value, PlainNumbers);
  if Result then
    Value := Value * Factor
  else
  begin
    Value := 0;
    Result := Trim(Text) = '0';
  end;
end;

function TwipsOf(const Text: string; Default: Integer): Integer;
var
  Value: Double;
begin
  Result := Default;
  if ReadLength(Text, Value) then
    Result := Round(EnsureRange(Value, -1000000, 1000000));
end;

function LengthText(Twips: Double): string;
var
  Rounded: Double;
begin
  Rounded := Round(Twips * 254 / 1440) / 100;
  if Round(Rounded * 1440 / 2.54) <> Round(Twips) then
    Rounded := Twips * 2.54 / 1440;
  Result := FormatFloat('0.000', Rounded, PlainNumbers) + 'cm';
  if Result = '-0.000cm' then
    Result := '0.000cm';
end;

function PartOf(const Text: string; out Value: Double): Boolean;
begin
  Result := (Text <> '') and (Text[Length(Text)] = '%') and
    TryStrToFloat(Copy(Text, 1, Length(Text) - 1), Value, PlainNumbers);
  if Result then
    Value := Value / 100;
end;

function ColorOf(const Text: string): string;
begin
  Result := UpperCase(WithoutHash(Trim(Text)));
  if (Length(Result) <> 6) or not IsHexColor(Result) then
    Result := '';
end;

function QuoteFont(const Name: string): string;
begin
  Result := Name;
  if Pos(' ', Name) > 0 then
    Result := '''' + Name + '''';
end;

function WithoutQuotes(const Name: string): string;
begin
  Result := Trim(Name);
  if Pos(',', Result) > 0 then
    Result := Trim(Copy(Result, 1, Pos(',', Result) - 1));
  if (Length(Result) > 1) and (Result[1] in ['''', '"']) and
    (Result[Length(Result)] = Result[1]) then
    Result := Copy(Result, 2, Length(Result) - 2);
end;

function ChildElement(Node: TXmlNode; const Name: string): TXmlNode;
begin
  Result := nil;
  if Node <> nil then
    Result := Node.Child(Name);
end;

procedure AddChange(var Changes: TOdtChanges; const Name, Value: string);
begin
  SetLength(Changes, Length(Changes) + 1);
  Changes[High(Changes)].Name := Name;
  Changes[High(Changes)].Value := Value;
end;

{ TOdtProps }

function TOdtProps.GetValue(const Name: string): string;
var
  I: Integer;
begin
  for I := 0 to High(FItems) do
    if FItems[I].Name = Name then
      Exit(FItems[I].Value);
  Result := '';
end;

function TOdtProps.Has(const Name: string): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(FItems) do
    if FItems[I].Name = Name then
      Exit(True);
  Result := False;
end;

procedure TOdtProps.Put(const Name, Value: string);
var
  I: Integer;
begin
  for I := 0 to High(FItems) do
    if FItems[I].Name = Name then
    begin
      FItems[I].Value := Value;
      Exit;
    end;
  SetLength(FItems, Length(FItems) + 1);
  FItems[High(FItems)].Name := Name;
  FItems[High(FItems)].Value := Value;
end;

procedure TOdtProps.Take(Node: TXmlNode);
const
  { A family and the name of a face say the same. The upper layer wins. }
  Faces: array[0..2, 0..1] of string = (('style:font-name', 'fo:font-family'),
    ('style:font-name-asian', 'style:font-family-asian'),
    ('style:font-name-complex', 'style:font-family-complex'));
var
  Item: TXmlAttribute;
  Part, Size: Double;
  I: Integer;
begin
  if Node = nil then Exit;
  for Item in Node.Attributes do
  begin
    if (Pos('font-size', Item.Name) > 0) and PartOf(Item.Value, Part) and
      ReadLength(Values[Item.Name], Size) and (Size > 0) then
      Put(Item.Name, FormatFloat('0.##', Size * Part / 20, PlainNumbers) + 'pt')
    else
      Put(Item.Name, Item.Value);
    for I := 0 to High(Faces) do
      if (Item.Name = Faces[I, 0]) and not Node.Has(Faces[I, 1]) and Has(Faces[I, 1]) then
        Put(Faces[I, 1], '')
      else if (Item.Name = Faces[I, 1]) and not Node.Has(Faces[I, 0]) and Has(Faces[I, 0]) then
        Put(Faces[I, 0], '');
    if Item.Name = 'fo:line-height' then
      Put('style:line-height-at-least', Node.Attribute('style:line-height-at-least'))
    else if (Item.Name = 'style:line-height-at-least') and not Node.Has('fo:line-height') then
      Put('fo:line-height', '');
  end;
  if Node.Child('style:tab-stops') <> nil then
    Tabs := Node.Child('style:tab-stops');
end;

{ TOdtFile }

constructor TOdtFile.Create(const Bytes: TBytes);
var
  Data: TBytes;
  Part: TOdtPart;
  Text: string;
begin
  inherited Create;
  FBytes := Bytes;
  FPool := TXmlPool.Create;
  FStyles := TObjectList.Create(True);
  FIndex := TStringList.Create;
  FIndex.CaseSensitive := True;
  for Part := Low(TOdtPart) to High(TOdtPart) do
  begin
    FFaces[Part] := TStringList.Create;
    FFaces[Part].CaseSensitive := True;
    FFaces[Part].NameValueSeparator := #9;
  end;
  CheckZip(Bytes, DefaultZipLimits);
  FArchive := TZipArchive.Create(Bytes);
  CheckKind;
  for Part := High(TOdtPart) downto Low(TOdtPart) do
  begin
    if not FArchive.Read(PartNames[Part], Data) then Continue;
    Text := TextOfBytes(Data);
    if not IsValidUtf8(Text) then
      raise EOdtFile.Create('broken');
    { A mark of the encoding is kept, and is no text at the top. }
    Roots[Part] := FPool.Parse(Text, Nodes[Part]);
    ReadStyles(Roots[Part], Part);
  end;
  FOwnCount := FStyles.Count;
  Self.Text := ChildElement(ChildElement(Roots[opContent], 'office:body'), 'office:text');
  if Self.Text = nil then
    raise EOdtFile.Create('no text');
  FIndex.Sorted := True;
end;

destructor TOdtFile.Destroy;
var
  Part: TOdtPart;
begin
  for Part := Low(TOdtPart) to High(TOdtPart) do
    FFaces[Part].Free;
  FIndex.Free;
  FStyles.Free;
  FArchive.Free;
  FPool.Free;
  inherited Destroy;
end;

procedure TOdtFile.CheckKind;
var
  Data: TBytes;
begin
  if FArchive.Read('META-INF/manifest.xml', Data) and
    (Pos('encryption-data', TextOfBytes(Data)) > 0) then
    raise EOdtFile.Create('encrypted');
  if FArchive.Read('mimetype', Data) and (Trim(TextOfBytes(Data)) <> OdtMimeType) then
    raise EOdtFile.Create('no text');
end;

function TOdtFile.NewStyle(Node: TXmlNode; const Family, Name: string; Part: TOdtPart;
  IsAuto: Boolean): TOdtStyle;
var
  Key: string;
begin
  Result := TOdtStyle.Create;
  FStyles.Add(Result);
  Result.Name := Name;
  Result.Family := Family;
  Result.Parent := Node.Attribute('style:parent-style-name');
  Result.Node := Node;
  Result.Part := Part;
  Result.IsAuto := IsAuto;
  Key := 'c';
  if IsAuto then
    Key := IntToStr(Ord(Part));
  FIndex.AddObject(Key + #9 + Family + #9 + Name, Result);
end;

function TOdtFile.AddStyle(const Xml: string; Part: TOdtPart; IsAuto: Boolean): TOdtStyle;
var
  Node: TXmlNode;
begin
  Node := FPool.Parse(Xml);
  Result := NewStyle(Node, Node.Attribute('style:family', Node.Name),
    Node.Attribute('style:name'), Part, IsAuto);
end;

procedure TOdtFile.ForgetStyles;
var
  I: Integer;
begin
  for I := FIndex.Count - 1 downto 0 do
    if FStyles.IndexOf(FIndex.Objects[I]) >= FOwnCount then
      FIndex.Delete(I);
  FStyles.Count := FOwnCount;
end;

procedure TOdtFile.ReadStyles(Root: TXmlNode; Part: TOdtPart);
var
  Group, Node: TXmlNode;
  IsAuto: Boolean;
  Family: string;
begin
  if Root = nil then Exit;
  for Group in Root.Items do
    if Group.Name = 'office:font-face-decls' then
    begin
      for Node in Group.Items do
        if Node.Name = 'style:font-face' then
          FFaces[Part].Values[Node.Attribute('style:name')] :=
            WithoutQuotes(Node.Attribute('svg:font-family'));
    end
    else if (Group.Name = 'office:styles') or (Group.Name = 'office:automatic-styles') or
      (Group.Name = 'office:master-styles') then
    begin
      IsAuto := Group.Name = 'office:automatic-styles';
      for Node in Group.Items do
        if Node.Kind = xnElement then
        begin
          Family := Node.Name;
          if Node.Name = 'style:style' then
            Family := Node.Attribute('style:family')
          else if Node.Name = 'style:default-style' then
            Family := 'default ' + Node.Attribute('style:family');
          NewStyle(Node, Family, Node.Attribute('style:name'), Part, IsAuto);
        end;
    end;
end;

function TOdtFile.Find(const Family, Name: string; Part: TOdtPart): TOdtStyle;
var
  I: Integer;
begin
  if FIndex.Find(IntToStr(Ord(Part)) + #9 + Family + #9 + Name, I) then
    Exit(TOdtStyle(FIndex.Objects[I]));
  Result := FindCommon(Family, Name);
end;

function TOdtFile.FindCommon(const Family, Name: string): TOdtStyle;
var
  I: Integer;
begin
  Result := nil;
  if FIndex.Find('c'#9 + Family + #9 + Name, I) then
    Result := TOdtStyle(FIndex.Objects[I]);
end;

function TOdtFile.DefaultStyle(const Family: string): TXmlNode;
var
  Style: TOdtStyle;
begin
  Result := nil;
  Style := FindCommon('default ' + Family, '');
  if Style <> nil then
    Result := Style.Node;
end;

function TOdtFile.FindNode(const Element, Name: string; Part: TOdtPart): TXmlNode;
var
  Style: TOdtStyle;
begin
  Result := nil;
  Style := Find(Element, Name, Part);
  if Style <> nil then
    Result := Style.Node;
end;

procedure TOdtFile.Collect(Style: TOdtStyle; const Properties: string; Props: TOdtProps;
  WithParents, WithDefault: Boolean);
var
  Chain: array of TOdtStyle;
  Family: string;
  I: Integer;
begin
  Chain := nil;
  Family := 'paragraph';
  if Style <> nil then
    Family := Style.Family;
  while (Style <> nil) and (Length(Chain) < 40) do
  begin
    SetLength(Chain, Length(Chain) + 1);
    Chain[High(Chain)] := Style;
    if not WithParents or (Style.Parent = '') then Break;
    Style := FindCommon(Family, Style.Parent);
  end;
  if WithDefault then
    Props.Take(ChildElement(DefaultStyle(Family), Properties));
  for I := High(Chain) downto 0 do
    Props.Take(Chain[I].Node.Child(Properties));
end;

function TOdtFile.Face(const Name: string; Part: TOdtPart): string;
begin
  Result := FFaces[Part].Values[Name];
  if Result = '' then
    Result := Name;
end;

function TOdtFile.FaceNamed(const Family: string; Part: TOdtPart): string;
var
  I: Integer;
begin
  for I := 0 to FFaces[Part].Count - 1 do
    if FFaces[Part].ValueFromIndex[I] = Family then
      Exit(FFaces[Part].Names[I]);
  Result := '';
end;

function TOdtFile.Read(const Name: string): TBytes;
begin
  if not FArchive.Read(Name, Result) then
    Result := nil;
end;

{ Paragraphs }

function TabKeys(Tabs: TXmlNode; Left: Integer): string;
var
  Node: TXmlNode;
  Kind, Leader, Line, Sign: string;
  Position: Double;
begin
  Result := '';
  if Tabs = nil then Exit;
  for Node in Tabs.Items do
  begin
    if (Node.Name <> 'style:tab-stop') or
      not ReadLength(Node.Attribute('style:position'), Position) then Continue;
    Kind := Node.Attribute('style:type', 'left');
    if Kind = 'char' then
      Kind := 'decimal'
    else if (Kind <> 'right') and (Kind <> 'center') then
      Kind := 'left';
    Line := Node.Attribute('style:leader-style');
    Sign := Node.Attribute('style:leader-text');
    Leader := 'none';
    if (Line = 'solid') or (Line = '') and (Sign = '_') then
      Leader := 'underscore'
    else if (Line = '') and (Sign = '-') or (Pos('dash', Line) > 0) or (Line = 'wave') then
      Leader := 'hyphen'
    else if (Line <> '') and (Line <> 'none') or (Line = '') and (Sign = '.') then
      Leader := 'dot';
    Result := Result + Kind + ':' + IntToStr(Round(Position) + Left) + ':' + Leader + ';';
  end;
end;

function IsRtl(Props: TOdtProps): Boolean;
begin
  Result := (Props['style:writing-mode'] = 'rl-tb') or (Props['style:writing-mode'] = 'rl');
end;

{ A margin that is a part of the one below it does not count. }
function MarginOf(Props: TOdtProps; const Side: string): Integer;
begin
  if Props.Has('fo:margin-' + Side) then
    Result := TwipsOf(Props['fo:margin-' + Side])
  else
    Result := TwipsOf(Props['fo:margin']);
end;

function LineOf(Props: TOdtProps): string;
var
  Value: Double;
begin
  Result := '';
  if PartOf(Props['fo:line-height'], Value) and (Value > 0) then
    Result := 'auto:' + IntToStr(Round(Value * 240))
  else if ReadLength(Props['fo:line-height'], Value) and (Value > 0) then
    Result := 'exact:' + IntToStr(Round(Value))
  else if ReadLength(Props['style:line-height-at-least'], Value) and (Value > 0) then
    Result := 'atLeast:' + IntToStr(Round(Value));
end;

{ LibreOffice means the left side with "start", also in a text from right to left. There Word
  has the names the other way round. The margins are the same in both: the left one is that
  where a line begins. }
function AlignOf(Props: TOdtProps): string;
var
  Text: string;
begin
  Text := Props['fo:text-align'];
  Result := '';
  if (Text = 'end') or (Text = 'right') then
    Result := 'right'
  else if Text = 'center' then
    Result := 'center'
  else if Text = 'justify' then
  begin
    Result := 'both';
    if Props['fo:text-align-last'] = 'justify' then
      Result := 'distribute';
  end
  else if (Text = 'start') or (Text = 'left') then
    Result := 'left';
  if (Result = 'left') and IsRtl(Props) then
    Result := 'right'
  else if (Result = 'right') and IsRtl(Props) then
    Result := 'left';
end;

function OdtParaKeys(Props: TOdtProps): TOdtParaKeys;
begin
  Result := Default(TOdtParaKeys);
  Result.Align := AlignOf(Props);
  if Result.Align = '' then
    Result.Align := 'left';
  Result.IsRtl := IsRtl(Props);
  Result.IsClose := Props['style:contextual-spacing'] = 'true';
  Result.OffGrid := Props['style:snap-to-layout-grid'] = 'false';
  Result.Left := MarginOf(Props, 'left');
  Result.Right := MarginOf(Props, 'right');
  Result.First := TwipsOf(Props['fo:text-indent']);
  Result.Before := Max(0, MarginOf(Props, 'top'));
  Result.After := Max(0, MarginOf(Props, 'bottom'));
  Result.Line := LineOf(Props);
  if Result.Line = '' then
    Result.Line := 'auto:240';
  Result.KeepNext := Props['fo:keep-with-next'] = 'always';
  Result.KeepLines := Props['fo:keep-together'] = 'always';
  Result.PageBreak := Props['fo:break-before'] = 'page';
  Result.Shading := ColorOf(Props['fo:background-color']);
  Result.Tabs := TabKeys(Props.Tabs, Result.Left);
end;

function WordParaKeys(const Look: TWordParaLook; Before, After: Integer): TOdtParaKeys;
const
  Kinds: array[TWordTabKind] of string = ('left', 'center', 'right', 'decimal', '', '');
  Leaders: array[TWordLeader] of string = ('none', 'dot', 'hyphen', 'underscore', 'underscore',
    'dot');
  Aligns: array[TWordAlign] of string = ('left', 'left', 'center', 'right', 'both',
    'distribute');
  Rules: array[TWordLineRule] of string = ('auto', 'atLeast', 'exact');
var
  Tab: TWordTab;
begin
  Result := Default(TOdtParaKeys);
  Result.Align := Aligns[Look.Align];
  Result.Left := Look.Left;
  Result.Right := Look.Right;
  Result.First := Look.First;
  Result.Before := Before;
  Result.After := After;
  Result.Line := 'auto:240';
  if (wpLine in Look.Given) and (Look.Line > 0) then
    Result.Line := Rules[Look.LineRule] + ':' + IntToStr(Look.Line);
  Result.IsRtl := wpBidi in Look.IsOn;
  Result.IsClose := wpContextual in Look.IsOn;
  Result.OffGrid := (wpSnap in Look.Given) and not (wpSnap in Look.IsOn);
  Result.KeepNext := wpKeepNext in Look.IsOn;
  Result.KeepLines := wpKeepLines in Look.IsOn;
  Result.PageBreak := wpPageBreak in Look.IsOn;
  Result.Shading := UpperCase(Look.Shading);
  for Tab in Look.Tabs do
    if Kinds[Tab.Kind] <> '' then
      Result.Tabs := Result.Tabs + Kinds[Tab.Kind] + ':' + IntToStr(Tab.Pos) + ':' +
        Leaders[Tab.Leader] + ';';
end;

function WordParaXml(Props: TOdtProps; Left: Integer): string;
var
  Tabs, Spacing, Indent, Line, Text: string;
  Item: string;
  Parts: TStringArray;

  procedure Switch(const Name, Value: string);
  begin
    if Props.Has(Name) then
      if Props[Name] = Value then
        Result := Result + Text + '/>'
      else
        Result := Result + Text + ' w:val="0"/>';
  end;

  function Side(const Name: string): Boolean;
  var
    Value: Double;
  begin
    Result := ReadLength(Props['fo:margin-' + Name], Value) or
      not Props.Has('fo:margin-' + Name) and ReadLength(Props['fo:margin'], Value);
  end;

begin
  Result := '';
  Text := '<w:keepNext';
  Switch('fo:keep-with-next', 'always');
  Text := '<w:keepLines';
  Switch('fo:keep-together', 'always');
  Text := '<w:pageBreakBefore';
  Switch('fo:break-before', 'page');
  if Props.Has('fo:widows') or Props.Has('fo:orphans') then
    if (StrToIntDef(Props['fo:widows'], 0) > 1) or (StrToIntDef(Props['fo:orphans'], 0) > 1) then
      Result := Result + '<w:widowControl/>'
    else
      Result := Result + '<w:widowControl w:val="0"/>';
  if Props.Has('fo:background-color') then
    if ColorOf(Props['fo:background-color']) <> '' then
      Result := Result + '<w:shd w:val="clear" w:color="auto" w:fill="' +
        ColorOf(Props['fo:background-color']) + '"/>'
    else
      Result := Result + '<w:shd w:val="clear" w:color="auto" w:fill="auto"/>';
  Tabs := '';
  for Item in TabKeys(Props.Tabs, Left).Split([';']) do
  begin
    Parts := Item.Split([':']);
    if Length(Parts) < 3 then Continue;
    Tabs := Tabs + '<w:tab w:val="' + Parts[0] + '"';
    if Parts[2] <> 'none' then
      Tabs := Tabs + ' w:leader="' + Parts[2] + '"';
    Tabs := Tabs + ' w:pos="' + Parts[1] + '"/>';
  end;
  if Tabs <> '' then
    Result := Result + '<w:tabs>' + Tabs + '</w:tabs>';
  if Props.Has('style:writing-mode') then
    if IsRtl(Props) then
      Result := Result + '<w:bidi/>'
    else if Copy(Props['style:writing-mode'], 1, 2) = 'lr' then
      Result := Result + '<w:bidi w:val="0"/>';
  if Props['style:snap-to-layout-grid'] = 'false' then
    Result := Result + '<w:snapToGrid w:val="0"/>';
  Spacing := '';
  if Side('top') then
    Spacing := Spacing + ' w:before="' + IntToStr(Max(0, MarginOf(Props, 'top'))) + '"';
  if Side('bottom') then
    Spacing := Spacing + ' w:after="' + IntToStr(Max(0, MarginOf(Props, 'bottom'))) + '"';
  Line := LineOf(Props);
  if Line <> '' then
    Spacing := Spacing + ' w:line="' + Copy(Line, Pos(':', Line) + 1, 10) + '" w:lineRule="' +
      Copy(Line, 1, Pos(':', Line) - 1) + '"';
  if Spacing <> '' then
    Result := Result + '<w:spacing' + Spacing + '/>';
  Indent := '';
  if Side('left') then
    Indent := Indent + ' w:left="' + IntToStr(MarginOf(Props, 'left')) + '"';
  if Side('right') then
    Indent := Indent + ' w:right="' + IntToStr(MarginOf(Props, 'right')) + '"';
  if Props.Has('fo:text-indent') then
    if TwipsOf(Props['fo:text-indent']) < 0 then
      Indent := Indent + ' w:hanging="' + IntToStr(-TwipsOf(Props['fo:text-indent'])) + '"'
    else
      Indent := Indent + ' w:firstLine="' + IntToStr(TwipsOf(Props['fo:text-indent'])) + '"';
  if Indent <> '' then
    Result := Result + '<w:ind' + Indent + '/>';
  Text := '<w:contextualSpacing';
  Switch('style:contextual-spacing', 'true');
  if AlignOf(Props) <> '' then
    Result := Result + '<w:jc w:val="' + AlignOf(Props) + '"/>';
end;

function TabStopsXml(const Keys: string; Left: Integer): string;
var
  Item, Kind, Leader: string;
  Parts: TStringArray;
begin
  Result := '';
  for Item in Keys.Split([';']) do
  begin
    Parts := Item.Split([':']);
    if Length(Parts) < 3 then Continue;
    Kind := Parts[0];
    if Kind = 'decimal' then
      Kind := 'char" style:char=".';
    Leader := '" style:leader-style="none"';
    if Parts[2] = 'dot' then
      Leader := '" style:leader-style="dotted" style:leader-text="."'
    else if Parts[2] = 'hyphen' then
      Leader := '" style:leader-style="dash" style:leader-text="-"'
    else if Parts[2] = 'underscore' then
      Leader := '" style:leader-style="solid" style:leader-text="_"';
    Result := Result + '<style:tab-stop style:position="' +
      LengthText(StrToIntDef(Parts[1], 0) - Left) + '" style:type="' + Kind + Leader + '/>';
  end;
end;

function ParaChanges(const Old, New: TOdtParaKeys): TOdtChanges;

  procedure Distance(const Name: string; Old, New: Integer);
  begin
    if Old <> New then
      AddChange(Result, Name, LengthText(New));
  end;

  procedure Switch(const Name, Value: string; Old, New: Boolean);
  begin
    if Old <> New then
      AddChange(Result, Name, IfThen(New, Value, 'auto'));
  end;

var
  Rule, Value: string;
begin
  Result := nil;
  if (Old.Align <> New.Align) or (Old.IsRtl <> New.IsRtl) then
  begin
    if New.Align = IfThen(New.IsRtl, 'right', 'left') then
      AddChange(Result, 'fo:text-align', 'start')
    else if New.Align = IfThen(New.IsRtl, 'left', 'right') then
      AddChange(Result, 'fo:text-align', 'end')
    else if New.Align = 'center' then
      AddChange(Result, 'fo:text-align', 'center')
    else
      AddChange(Result, 'fo:text-align', 'justify');
    if New.Align = 'distribute' then
      AddChange(Result, 'fo:text-align-last', 'justify')
    else if Old.Align = 'distribute' then
      AddChange(Result, 'fo:text-align-last', '');
  end;
  if Old.IsRtl <> New.IsRtl then
    AddChange(Result, 'style:writing-mode', IfThen(New.IsRtl, 'rl-tb', 'lr-tb'));
  if Old.IsClose <> New.IsClose then
    AddChange(Result, 'style:contextual-spacing', IfThen(New.IsClose, 'true', 'false'));
  if Old.OffGrid <> New.OffGrid then
    AddChange(Result, 'style:snap-to-layout-grid', IfThen(New.OffGrid, 'false', 'true'));
  Distance('fo:margin-left', Old.Left, New.Left);
  Distance('fo:margin-right', Old.Right, New.Right);
  Distance('fo:text-indent', Old.First, New.First);
  Distance('fo:margin-top', Old.Before, New.Before);
  Distance('fo:margin-bottom', Old.After, New.After);
  if Old.Line <> New.Line then
  begin
    Rule := Copy(New.Line, 1, Pos(':', New.Line) - 1);
    Value := Copy(New.Line, Pos(':', New.Line) + 1, 10);
    if Rule = 'auto' then
      Value := IntToStr(Round(StrToIntDef(Value, 240) / 2.4)) + '%'
    else
      Value := LengthText(StrToIntDef(Value, 240));
    AddChange(Result, 'fo:line-height', IfThen(Rule = 'atLeast', '', Value));
    AddChange(Result, 'style:line-height-at-least', IfThen(Rule = 'atLeast', Value, ''));
  end;
  Switch('fo:keep-with-next', 'always', Old.KeepNext, New.KeepNext);
  Switch('fo:keep-together', 'always', Old.KeepLines, New.KeepLines);
  Switch('fo:break-before', 'page', Old.PageBreak, New.PageBreak);
  if Old.Shading <> New.Shading then
    AddChange(Result, 'fo:background-color', IfThen(New.Shading = '', 'transparent',
      '#' + LowerCase(New.Shading)));
end;

{ Letters }

function OdtRunKeys(Props: TOdtProps; Source: TOdtFile; Part: TOdtPart): TOdtRunKeys;
var
  Value: Double;
  Text: string;

  function First(const Name, Other: string): string;
  begin
    Result := Props[Name];
    if Result = '' then
      Result := Props[Other];
  end;

  function FontOf(const Face, Family: string): string;
  begin
    if Props[Face] <> '' then
      Result := Source.Face(Props[Face], Part)
    else
      Result := WithoutQuotes(Props[Family]);
  end;

  function IsLine(const Style, Kind: string): Boolean;
  begin
    Result := (Props[Style] <> '') and (Props[Style] <> 'none') and (Props[Kind] <> 'none');
  end;

begin
  Result := Default(TOdtRunKeys);
  Result.Hidden := Props['text:display'] = 'none';
  Text := First('fo:font-weight', 'style:font-weight-asian');
  Result.Bold := (Text = 'bold') or (StrToIntDef(Text, 0) >= 600);
  Text := First('fo:font-style', 'style:font-style-asian');
  Result.Italic := (Text = 'italic') or (Text = 'oblique');
  Result.Underline := IsLine('style:text-underline-style', 'style:text-underline-type');
  Result.Strike := IsLine('style:text-line-through-style', 'style:text-line-through-type');
  Text := Props['style:text-position'];
  if Pos(' ', Text) > 0 then
    Text := Copy(Text, 1, Pos(' ', Text) - 1);
  if (Text = 'super') or PartOf(Text, Value) and (Value > 0) then
    Result.Vertical := wvSuperscript
  else if (Text = 'sub') or PartOf(Text, Value) and (Value < 0) then
    Result.Vertical := wvSubscript;
  if Props['fo:text-transform'] = 'uppercase' then
    Result.Caps := wcAll
  else if Props['fo:font-variant'] = 'small-caps' then
    Result.Caps := wcSmall;
  Result.Color := ColorOf(Props['fo:color']);
  if Props['style:use-window-font-color'] = 'true' then
    Result.Color := '';
  if ReadLength(First('fo:font-size', 'style:font-size-asian'), Value) and (Value > 0) then
    Result.Size := Max(1, Round(Value / 10))
  else
    Result.Size := 24;
  Result.Ascii := FontOf('style:font-name', 'fo:font-family');
  Result.EastAsia := FontOf('style:font-name-asian', 'style:font-family-asian');
  Result.Cs := FontOf('style:font-name-complex', 'style:font-family-complex');
  Result.Spacing := TwipsOf(Props['fo:letter-spacing']);
  Result.Scale := 100;
  if PartOf(Props['style:text-scale'], Value) and (Value > 0) then
    Result.Scale := Round(Value * 100);
  Result.Ground := ColorOf(Props['fo:background-color']);
end;

function WordRunKeys(const Look: TWordRunLook): TOdtRunKeys;
var
  I: Integer;
begin
  Result := Default(TOdtRunKeys);
  Result.Bold := Look.Has(wrBold);
  Result.Hidden := Look.Has(wrVanish);
  Result.Italic := Look.Has(wrItalic);
  Result.Underline := Look.HasUnderline;
  Result.Strike := Look.Has(wrStrike) or Look.Has(wrDoubleStrike);
  Result.Vertical := Look.Vertical;
  Result.Caps := Look.Caps;
  if Look.Color <> 'auto' then
    Result.Color := UpperCase(Look.Color);
  Result.Size := Look.Size;
  if not (wrSize in Look.Given) then
    Result.Size := 20;
  Result.Ascii := Look.Ascii;
  Result.EastAsia := Look.EastAsia;
  Result.Cs := Look.Cs;
  Result.Spacing := Look.Spacing;
  Result.Scale := 100;
  if (wrScale in Look.Given) and (Look.Scale > 0) then
    Result.Scale := Look.Scale;
  Result.Ground := UpperCase(Look.Shading);
  for I := 0 to High(HighlightNames) do
    if SameText(HighlightNames[I], Look.Highlight) then
      Result.Ground := IntToHex(HighlightColors[I], 6);
end;

function WordRunXml(Props: TOdtProps; Source: TOdtFile; Part: TOdtPart): string;
var
  Keys: TOdtRunKeys;
  Fonts: string;

  function Any(const Names: array of string): Boolean;
  var
    Name: string;
  begin
    Result := False;
    for Name in Names do
      Result := Result or Props.Has(Name) and (Props[Name] <> '');
  end;

  procedure Switch(const Name: string; IsOn: Boolean);
  begin
    Result := Result + '<w:' + Name + IfThen(IsOn, '/>', ' w:val="0"/>');
  end;

begin
  Keys := OdtRunKeys(Props, Source, Part);
  Result := '';
  Fonts := '';
  if Keys.Ascii <> '' then
    Fonts := ' w:ascii="' + EscapeAttribute(Keys.Ascii) + '" w:hAnsi="' +
      EscapeAttribute(Keys.Ascii) + '"';
  if Keys.EastAsia <> '' then
    Fonts := Fonts + ' w:eastAsia="' + EscapeAttribute(Keys.EastAsia) + '"';
  if Keys.Cs <> '' then
    Fonts := Fonts + ' w:cs="' + EscapeAttribute(Keys.Cs) + '"';
  if Fonts <> '' then
    Result := '<w:rFonts' + Fonts + '/>';
  if Any(['fo:font-weight', 'style:font-weight-asian']) then
    Switch('b', Keys.Bold);
  if Any(['fo:font-style', 'style:font-style-asian']) then
    Switch('i', Keys.Italic);
  if Any(['fo:text-transform', 'fo:font-variant']) then
  begin
    Switch('caps', Keys.Caps = wcAll);
    Switch('smallCaps', Keys.Caps = wcSmall);
  end;
  if Any(['style:text-line-through-style', 'style:text-line-through-type']) then
    Switch('strike', Keys.Strike);
  if Any(['text:display']) then
    Switch('vanish', Keys.Hidden);
  if Keys.Color <> '' then
    Result := Result + '<w:color w:val="' + Keys.Color + '"/>'
  else if Any(['fo:color', 'style:use-window-font-color']) then
    Result := Result + '<w:color w:val="auto"/>';
  if Any(['fo:letter-spacing']) then
    Result := Result + '<w:spacing w:val="' + IntToStr(Keys.Spacing) + '"/>';
  if Any(['style:text-scale']) then
    Result := Result + '<w:w w:val="' + IntToStr(Keys.Scale) + '"/>';
  if Any(['fo:font-size', 'style:font-size-asian']) then
    Result := Result + '<w:sz w:val="' + IntToStr(Keys.Size) + '"/>';
  if Any(['style:text-underline-style', 'style:text-underline-type']) then
    if not Keys.Underline then
      Result := Result + '<w:u w:val="none"/>'
    else if Props['style:text-underline-type'] = 'double' then
      Result := Result + '<w:u w:val="double"/>'
    else if Props['style:text-underline-style'] = 'dotted' then
      Result := Result + '<w:u w:val="dotted"/>'
    else if Props['style:text-underline-style'] = 'dash' then
      Result := Result + '<w:u w:val="dash"/>'
    else if Props['style:text-underline-style'] = 'wave' then
      Result := Result + '<w:u w:val="wave"/>'
    else
      Result := Result + '<w:u w:val="single"/>';
  if Any(['fo:background-color']) then
    Result := Result + '<w:shd w:val="clear" w:color="auto" w:fill="' +
      IfThen(Keys.Ground = '', 'auto', Keys.Ground) + '"/>';
  if Any(['style:text-position']) then
    case Keys.Vertical of
      wvSuperscript: Result := Result + '<w:vertAlign w:val="superscript"/>';
      wvSubscript: Result := Result + '<w:vertAlign w:val="subscript"/>';
    else
      Result := Result + '<w:vertAlign w:val="baseline"/>';
    end;
end;

function RunChanges(const Old, New: TOdtRunKeys): TOdtChanges;

  procedure Trio(const Name, Value: string);
  begin
    AddChange(Result, 'fo:' + Name, Value);
    AddChange(Result, 'style:' + Name + '-asian', Value);
    AddChange(Result, 'style:' + Name + '-complex', Value);
  end;

begin
  Result := nil;
  if (Old.Ascii <> New.Ascii) and (New.Ascii <> '') then
  begin
    AddChange(Result, 'style:font-name', New.Ascii);
    AddChange(Result, 'fo:font-family', QuoteFont(New.Ascii));
  end;
  if (Old.EastAsia <> New.EastAsia) and (New.EastAsia <> '') then
  begin
    AddChange(Result, 'style:font-name-asian', New.EastAsia);
    AddChange(Result, 'style:font-family-asian', QuoteFont(New.EastAsia));
  end;
  if (Old.Cs <> New.Cs) and (New.Cs <> '') then
  begin
    AddChange(Result, 'style:font-name-complex', New.Cs);
    AddChange(Result, 'style:font-family-complex', QuoteFont(New.Cs));
  end;
  if Old.Bold <> New.Bold then
    Trio('font-weight', IfThen(New.Bold, 'bold', 'normal'));
  if Old.Italic <> New.Italic then
    Trio('font-style', IfThen(New.Italic, 'italic', 'normal'));
  if Old.Underline <> New.Underline then
  begin
    AddChange(Result, 'style:text-underline-style', IfThen(New.Underline, 'solid', 'none'));
    AddChange(Result, 'style:text-underline-type', IfThen(New.Underline, 'single', 'none'));
    if New.Underline then
    begin
      AddChange(Result, 'style:text-underline-width', 'auto');
      AddChange(Result, 'style:text-underline-color', 'font-color');
    end;
  end;
  if Old.Strike <> New.Strike then
  begin
    AddChange(Result, 'style:text-line-through-style', IfThen(New.Strike, 'solid', 'none'));
    AddChange(Result, 'style:text-line-through-type', IfThen(New.Strike, 'single', 'none'));
  end;
  if Old.Hidden <> New.Hidden then
    AddChange(Result, 'text:display', IfThen(New.Hidden, 'none', 'true'));
  if Old.Vertical <> New.Vertical then
    case New.Vertical of
      wvSuperscript: AddChange(Result, 'style:text-position', 'super 58%');
      wvSubscript: AddChange(Result, 'style:text-position', 'sub 58%');
    else
      AddChange(Result, 'style:text-position', '0% 100%');
    end;
  if Old.Caps <> New.Caps then
  begin
    AddChange(Result, 'fo:text-transform', IfThen(New.Caps = wcAll, 'uppercase', 'none'));
    AddChange(Result, 'fo:font-variant', IfThen(New.Caps = wcSmall, 'small-caps', 'normal'));
  end;
  if Old.Color <> New.Color then
    if New.Color = '' then
    begin
      AddChange(Result, 'fo:color', '');
      AddChange(Result, 'style:use-window-font-color', 'true');
    end
    else
    begin
      AddChange(Result, 'fo:color', '#' + LowerCase(New.Color));
      AddChange(Result, 'style:use-window-font-color', '');
    end;
  if Old.Size <> New.Size then
    Trio('font-size', FormatFloat('0.#', New.Size / 2, PlainNumbers) + 'pt');
  if Old.Spacing <> New.Spacing then
    AddChange(Result, 'fo:letter-spacing', FormatFloat('0.##', New.Spacing / 20, PlainNumbers) + 'pt');
  if Old.Scale <> New.Scale then
    AddChange(Result, 'style:text-scale', IntToStr(New.Scale) + '%');
  if Old.Ground <> New.Ground then
    AddChange(Result, 'fo:background-color', IfThen(New.Ground = '', 'transparent',
      '#' + LowerCase(New.Ground)));
end;

initialization
  PlainNumbers := DefaultFormatSettings;
  PlainNumbers.DecimalSeparator := '.';

end.
