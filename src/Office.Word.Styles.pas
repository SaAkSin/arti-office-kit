{ What the styles, the theme and the defaults of a Word document say, and how they come together
  for one paragraph and one run of text. From theme.ts, parse-props.ts, parse-styles.ts and
  resolve-props.ts of packages/docx-engine. }
unit Office.Word.Styles;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Contnrs, Office.Drawio.Xml, Office.Word.Types;

type
  TWordThemeSlot = (wtDark1, wtLight1, wtDark2, wtLight2, wtAccent1, wtAccent2, wtAccent3,
    wtAccent4, wtAccent5, wtAccent6, wtLink, wtVisited);

  TWordScriptFont = record
    Script, Font: string;
  end;

  TWordFontGroup = record
    Latin, EastAsia, Cs: string;
    Scripts: array of TWordScriptFont;
    function FontOf(const Script: string): string;
  end;

  { The fonts and colors of a document. Without a theme part these are those of Word. }
  TWordTheme = class
  public
    Colors: array[TWordThemeSlot] of string;
    HasFonts: Boolean;
    Major, Minor: TWordFontGroup;
    { The languages that the settings name for the fonts of the theme }
    EastAsiaLang, BidiLang: string;
    { Both may be nil }
    constructor Create(Theme, Settings: TXmlNode);
    { The color that an attribute names, with its tint and shade in hex. Empty when there is no
      such color. }
    function Color(const Name, Tint, Shade: string): string;
    { w:color, or the like, inside of Node: six digits, "auto", or empty }
    function ColorIn(Node: TXmlNode): string;
    { The one color that a w:shd shows }
    function Fill(Shd: TXmlNode): string;
    { The font behind a reference such as minorEastAsia. Empty when there is none. }
    function Font(const Reference: string): string;
    function EmptyEastAsia(const Reference: string; out Known: Boolean): string;
    function ReadBorder(Node: TXmlNode): TWordBorder;
    { The sides of a w:tblBorders or w:tcBorders }
    procedure ReadBorders(Node: TXmlNode; var Borders: TWordBorders);
    function ReadPara(PPr: TXmlNode): TWordParaLook;
    function ReadRun(RPr: TXmlNode): TWordRunLook;
  end;

  { The parts of a table that a style can treat in its own way. A later one wins. }
  TWordTablePart = (wtpWhole, wtpBand1Vert, wtpBand2Vert, wtpBand1Horz, wtpBand2Horz,
    wtpLastCol, wtpFirstCol, wtpLastRow, wtpFirstRow, wtpSeCell, wtpSwCell, wtpNeCell,
    wtpNwCell);
  TWordTableParts = set of TWordTablePart;

  TWordTablePartLook = record
    Given: Boolean;
    Para: TWordParaLook;
    Run: TWordRunLook;
    Fill: string;
    Borders: TWordBorders;
    Margins: TWordMargins;
    procedure Clear;
    procedure Apply(const Other: TWordTablePartLook);
  end;

  TWordStyleKind = (wsParagraph, wsCharacter, wsTable, wsNumbering);

  TWordStyle = class
  public
    Id, Name, BasedOn, Next, Link: string;
    Kind: TWordStyleKind;
    IsDefault, Quick, Hidden, UnhideWhenUsed, Custom: Boolean;
    { 99 when nothing is said }
    Priority: Integer;
    { With what comes from the styles below }
    Para: TWordParaLook;
    Run: TWordRunLook;
    Parts: array[TWordTablePart] of TWordTablePartLook;
    { The space inside of cells, for the whole table }
    CellMargins: TWordMargins;
    BandSize, ColBandSize: Integer;
    { The list that comes with the style. Empty for none. }
    NumId: string;
    NumLevel: Integer;
    { 1 to 9, or 0 }
    HeadingLevel: Integer;
    { The w:style in the file }
    Node: TXmlNode;
  private
    OutlineOff, OwnNumbers, HasNumId, HasNumLevel, Resolved: Boolean;
  end;

  { Where a paragraph is inside of a table with a style }
  TWordTablePlace = record
    Style: TWordStyle;
    Parts: TWordTableParts;
  end;

  { All that applies to a paragraph }
  TWordParaResult = record
    Look: TWordParaLook;
    Style: TWordStyle;
    { Whether Word finds the text of the paragraph in its own layer of a list }
    NumId: string;
    NumLevel: Integer;
    { In a right-to-left paragraph left and right change places. This is where the text is. }
    function Align: TWordAlign;
    { With the space that Word gives to paragraphs of web pages }
    function SpaceBefore: Integer;
    function SpaceAfter: Integer;
  end;

  TWordRunResult = record
    Look: TWordRunLook;
    { It takes the bold, the italic and the size for complex scripts, which are in the common
      fields then. }
    Complex: Boolean;
  end;

  TWordStyles = class
  private
    FList: TObjectList;
    FTheme: TWordTheme;
    function GetCount: Integer;
    function GetStyle(Index: Integer): TWordStyle;
    procedure ReadDefaults(Node: TXmlNode);
    procedure ReadStyle(Node: TXmlNode);
    procedure Resolve(Style: TWordStyle; Depth: Integer);
    procedure PickDefaults;
    procedure FillShells;
  public
    Defaults: TWordParaLook;
    DefaultRun: TWordRunLook;
    { Each of the roots may be nil. The nodes must stay as long as the styles. }
    constructor Create(Styles, Theme, Settings: TXmlNode);
    destructor Destroy; override;
    { Without regard to the case, as Word does it. Nil when there is no such style. }
    function Find(const Id: string): TWordStyle;
    function FindByName(const Name: string; Kind: TWordStyleKind): TWordStyle;
    function DefaultStyle(Kind: TWordStyleKind): TWordStyle;
    { The style that a paragraph names, or the default one. Nil when there is neither. }
    function ParaStyle(PPr: TXmlNode): TWordStyle;
    { The list of a paragraph. NumId is empty when it is in none. }
    procedure ListOf(PPr: TXmlNode; Style: TWordStyle; out NumId: string; out Level: Integer);
    { ListLook is what the level of the list says about the paragraph, when it is in one. }
    function ResolvePara(PPr: TXmlNode; const Table: TWordTablePlace;
      const ListLook: TWordParaLook): TWordParaResult;
    { ForMark is the sign at the end of the paragraph. }
    function ResolveRun(RPr: TXmlNode; const Para: TWordParaResult;
      const Table: TWordTablePlace; ForMark: Boolean = False): TWordRunResult;
    { The size of the letters in the default style, in half points }
    function NormalSize: Integer;
    { 1 to 9 for headings, 0 for others }
    function HeadingOf(PPr: TXmlNode): Integer;
    property Theme: TWordTheme read FTheme;
    property Count: Integer read GetCount;
    property Items[Index: Integer]: TWordStyle read GetStyle; default;
  end;

const
  { The indents in letters take the size of a letter from here. }
  WordDefaultSize = 20;

function NoTable: TWordTablePlace;
{ The indents in letters turned into twips. RunUnit is the width of a letter of the first run,
  NormalUnit that of the default style. }
procedure ResolveCharIndents(var Look: TWordParaLook; RunUnit, NormalUnit: Integer);

implementation

uses
  Math;

const
  SlotNames: array[TWordThemeSlot] of string = ('dk1', 'lt1', 'dk2', 'lt2', 'accent1',
    'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink');
  DefaultColors: array[TWordThemeSlot] of string = ('000000', 'FFFFFF', '44546A', 'E7E6E6',
    '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72');
  PartNames: array[TWordTablePart] of string = ('wholeTable', 'band1Vert', 'band2Vert',
    'band1Horz', 'band2Horz', 'lastCol', 'firstCol', 'lastRow', 'firstRow', 'seCell', 'swCell',
    'neCell', 'nwCell');
  SideNames: array[TWordSide] of string = ('w:top', 'w:left', 'w:bottom', 'w:right',
    'w:insideH', 'w:insideV');
  { A language, and the name of its script in the theme }
  EastAsiaScripts: array[0..7, 0..1] of string = (('ko', 'Hang'), ('ja', 'Jpan'),
    ('zh', 'Hans'), ('zh-cn', 'Hans'), ('zh-sg', 'Hans'), ('zh-tw', 'Hant'), ('zh-hk', 'Hant'),
    ('zh-mo', 'Hant'));
  BidiScripts: array[0..29, 0..1] of string = (('ar', 'Arab'), ('fa', 'Arab'), ('ur', 'Arab'),
    ('ps', 'Arab'), ('ug', 'Arab'), ('he', 'Hebr'), ('yi', 'Hebr'), ('th', 'Thai'),
    ('syr', 'Syrc'), ('dv', 'Thaa'), ('hi', 'Deva'), ('mr', 'Deva'), ('ne', 'Deva'),
    ('bn', 'Beng'), ('pa', 'Guru'), ('gu', 'Gujr'), ('ta', 'Taml'), ('te', 'Telu'),
    ('kn', 'Knda'), ('ml', 'Mlym'), ('si', 'Sinh'), ('km', 'Khmr'), ('lo', 'Laoo'),
    ('bo', 'Tibt'), ('my', 'Mymr'), ('am', 'Ethi'), ('ti', 'Ethi'), ('ka', 'Geor'),
    ('hy', 'Armn'), ('mn', 'Mong'));
  { What stands in for an empty font, by the language of the document }
  LangFonts: array[0..6, 0..1] of string = (('ko', 'Malgun Gothic'),
    ('ko-kr', 'Malgun Gothic'), ('ja', 'MS Mincho'), ('ja-jp', 'MS Mincho'),
    ('zh-cn', 'SimSun'), ('zh-tw', 'PMingLiU'), ('zh-hk', 'PMingLiU'));

function LookUp(const Table; Count: Integer; const Key: string): string;
type
  TPairs = array[0..99, 0..1] of string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to Count - 1 do
    if TPairs(Table)[I, 0] = Key then
      Exit(TPairs(Table)[I, 1]);
end;

{ The language without its country }
function ShortLang(const Lang: string): string;
begin
  Result := LowerCase(Lang);
  if Pos('-', Result) > 0 then
    Result := Copy(Result, 1, Pos('-', Result) - 1);
end;

function NoTable: TWordTablePlace;
begin
  Result.Style := nil;
  Result.Parts := [];
end;

{ TWordFontGroup }

function TWordFontGroup.FontOf(const Script: string): string;
var
  I: Integer;
begin
  Result := '';
  if Script <> '' then
    for I := 0 to High(Scripts) do
      if Scripts[I].Script = Script then
        Result := Scripts[I].Font;
end;

{ TWordTheme }

constructor TWordTheme.Create(Theme, Settings: TXmlNode);
var
  Elements, Scheme, Item, Inner, Lang: TXmlNode;
  Slot: TWordThemeSlot;
  Value: string;

  procedure ReadGroup(Node: TXmlNode; out Group: TWordFontGroup);
  var
    Item: TXmlNode;
  begin
    Group.Scripts := nil;
    if Node = nil then Exit;
    if Node.Child('a:latin') <> nil then
    begin
      Group.Latin := Node.Child('a:latin').Attribute('typeface');
      HasFonts := True;
    end;
    if Node.Child('a:ea') <> nil then
      Group.EastAsia := Node.Child('a:ea').Attribute('typeface');
    if Node.Child('a:cs') <> nil then
      Group.Cs := Node.Child('a:cs').Attribute('typeface');
    for Item in Node.Items do
      if (Item.Name = 'a:font') and (Item.Attribute('typeface') <> '') then
      begin
        SetLength(Group.Scripts, Length(Group.Scripts) + 1);
        Group.Scripts[High(Group.Scripts)].Script := Item.Attribute('script');
        Group.Scripts[High(Group.Scripts)].Font := Item.Attribute('typeface');
      end;
  end;

begin
  inherited Create;
  for Slot := Low(Slot) to High(Slot) do
    Colors[Slot] := DefaultColors[Slot];
  Elements := ChildOf(Theme, 'a:themeElements');
  Scheme := ChildOf(Elements, 'a:clrScheme');
  if Scheme <> nil then
  begin
    { Colors that a theme leaves out are not known, but black and white always are. }
    for Slot := wtDark2 to High(Slot) do
      Colors[Slot] := '';
    for Slot := Low(Slot) to High(Slot) do
    begin
      Item := Scheme.Child('a:' + SlotNames[Slot]);
      if Item = nil then Continue;
      Value := '';
      Inner := Item.Child('a:srgbClr');
      if Inner <> nil then
        Value := Inner.Attribute('val')
      else if Item.Child('a:sysClr') <> nil then
        Value := Item.Child('a:sysClr').Attribute('lastClr');
      if IsHexColor(Value) then
        Colors[Slot] := UpperCase(Value);
    end;
  end;
  Scheme := ChildOf(Elements, 'a:fontScheme');
  ReadGroup(ChildOf(Scheme, 'a:majorFont'), Major);
  ReadGroup(ChildOf(Scheme, 'a:minorFont'), Minor);
  Lang := ChildOf(Settings, 'w:themeFontLang');
  if Lang <> nil then
  begin
    EastAsiaLang := LowerCase(Lang.Attribute('w:eastAsia'));
    BidiLang := Lang.Attribute('w:bidi');
  end;
end;

type
  TColorParts = array[0..2] of Double;

function ToHsl(const Rgb: TColorParts): TColorParts;
var
  Most, Least, D: Double;
begin
  Most := Max(Rgb[0], Max(Rgb[1], Rgb[2]));
  Least := Min(Rgb[0], Min(Rgb[1], Rgb[2]));
  Result[0] := 0;
  Result[1] := 0;
  Result[2] := (Most + Least) / 2;
  D := Most - Least;
  if D = 0 then Exit;
  Result[1] := D / (1 - Abs(2 * Result[2] - 1));
  if Most = Rgb[0] then
  begin
    Result[0] := (Rgb[1] - Rgb[2]) / D;
    if Result[0] < 0 then
      Result[0] := Result[0] + 6;
  end
  else if Most = Rgb[1] then
    Result[0] := (Rgb[2] - Rgb[0]) / D + 2
  else
    Result[0] := (Rgb[0] - Rgb[1]) / D + 4;
  Result[0] := Result[0] / 6;
end;

function ToRgb(const Hsl: TColorParts): TColorParts;
var
  P, Q: Double;

  function Channel(T: Double): Double;
  begin
    if T < 0 then T := T + 1;
    if T >= 1 then T := T - 1;
    if T < 1 / 6 then
      Result := P + (Q - P) * 6 * T
    else if T < 1 / 2 then
      Result := Q
    else if T < 2 / 3 then
      Result := P + (Q - P) * (2 / 3 - T) * 6
    else
      Result := P;
  end;

begin
  if Hsl[1] = 0 then
  begin
    Result[0] := Hsl[2];
    Result[1] := Hsl[2];
    Result[2] := Hsl[2];
    Exit;
  end;
  if Hsl[2] < 0.5 then
    Q := Hsl[2] * (1 + Hsl[1])
  else
    Q := Hsl[2] + Hsl[1] - Hsl[2] * Hsl[1];
  P := 2 * Hsl[2] - Q;
  Result[0] := Channel(Hsl[0] + 1 / 3);
  Result[1] := Channel(Hsl[0]);
  Result[2] := Channel(Hsl[0] - 1 / 3);
end;

function HexByte(const Color: string; Index: Integer): Integer;
begin
  Result := StrToIntDef('$' + Copy(Color, Index * 2 + 1, 2), 0);
end;

function ColorText(const Rgb: TColorParts): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to 2 do
    Result := Result + IntToHex(EnsureRange(Floor(Rgb[I] * 255 + 0.5), 0, 255), 2);
end;

function TWordTheme.Color(const Name, Tint, Shade: string): string;
const
  Names: array[TWordThemeSlot, 0..2] of string = (('dark1', 'text1', 'dk1'),
    ('light1', 'background1', 'lt1'), ('dark2', 'text2', 'dk2'), ('light2', 'background2', 'lt2'),
    ('accent1', '', ''), ('accent2', '', ''), ('accent3', '', ''), ('accent4', '', ''),
    ('accent5', '', ''), ('accent6', '', ''), ('hyperlink', 'hlink', ''),
    ('followedHyperlink', 'folHlink', ''));
var
  Slot: TWordThemeSlot;
  Base: string;
  Rgb, Hsl: TColorParts;
  I, S, T: Integer;
begin
  Result := '';
  if Name = '' then Exit;
  Base := '';
  for Slot := Low(Slot) to High(Slot) do
    for I := 0 to 2 do
      if Names[Slot, I] = Name then
        Base := Colors[Slot];
  if Base = '' then Exit;
  S := StrToIntDef('$' + Shade, -1);
  T := StrToIntDef('$' + Tint, -1);
  if (S < 0) and (T < 0) then
    Exit(Base);
  for I := 0 to 2 do
    Rgb[I] := HexByte(Base, I) / 255;
  Hsl := ToHsl(Rgb);
  if S >= 0 then
    Hsl[2] := Hsl[2] * Min(S, 255) / 255;
  if T >= 0 then
    Hsl[2] := Hsl[2] * Min(T, 255) / 255 + (1 - Min(T, 255) / 255);
  Result := ColorText(ToRgb(Hsl));
end;

function TWordTheme.ColorIn(Node: TXmlNode): string;
begin
  Result := '';
  if Node = nil then Exit;
  Result := Color(Node.Attribute('w:themeColor'), Node.Attribute('w:themeTint'),
    Node.Attribute('w:themeShade'));
  if Result = '' then
    Result := WithoutHash(Node.Attribute('w:val'));
end;

function TWordTheme.Fill(Shd: TXmlNode): string;
var
  Kind, Ink, Base: string;
  Ratio: Double;
  I: Integer;
  Rgb: TColorParts;

  function Plain(const Name: string): string;
  begin
    Result := WithoutHash(Shd.Attribute(Name));
    if not IsHexColor(Result) then
      Result := '';
  end;

begin
  Result := '';
  if Shd = nil then Exit;
  Result := Color(Shd.Attribute('w:themeFill'), Shd.Attribute('w:themeFillTint'),
    Shd.Attribute('w:themeFillShade'));
  if Result = '' then
    Result := Plain('w:fill');
  Kind := Shd.Attribute('w:val', 'clear');
  if (Kind = 'clear') or (Kind = 'nil') then Exit;
  Ink := Color(Shd.Attribute('w:themeColor'), Shd.Attribute('w:themeTint'),
    Shd.Attribute('w:themeShade'));
  if Ink = '' then
    Ink := Plain('w:color');
  if Ink = '' then
    Ink := '000000';
  if Kind = 'solid' then
    Exit(Ink);
  Ratio := 0;
  if Copy(Kind, 1, 3) = 'pct' then
  begin
    Ratio := WholeOf(Copy(Kind, 4, 3), 0) / 100;
    { These names are rounded. }
    if (Kind = 'pct12') or (Kind = 'pct37') or (Kind = 'pct62') or (Kind = 'pct87') then
      Ratio := Ratio + 0.005;
  end
  else if (Pos('stripe', LowerCase(Kind)) > 0) or (Pos('cross', LowerCase(Kind)) > 0) then
    if Copy(Kind, 1, 4) = 'thin' then
      Ratio := 0.25
    else
      Ratio := 0.5;
  if (Ratio <= 0) or (Ratio > 1) then Exit;
  Base := Result;
  if Base = '' then
    Base := 'FFFFFF';
  for I := 0 to 2 do
    Rgb[I] := (HexByte(Ink, I) * Ratio + HexByte(Base, I) * (1 - Ratio)) / 255;
  Result := ColorText(Rgb);
end;

{ What Word takes for an empty font of East Asia. Known is False when only the last resort is
  left. }
function TWordTheme.EmptyEastAsia(const Reference: string; out Known: Boolean): string;
var
  Lang, Script: string;
begin
  Known := True;
  Lang := ShortLang(EastAsiaLang);
  Script := LookUp(EastAsiaScripts, Length(EastAsiaScripts), EastAsiaLang);
  if Script = '' then
    Script := LookUp(EastAsiaScripts, Length(EastAsiaScripts), Lang);
  if Reference = 'majorEastAsia' then
    Result := Major.FontOf(Script)
  else
    Result := Minor.FontOf(Script);
  if Result <> '' then Exit;
  if Lang = 'ko' then
    Exit('Malgun Gothic');
  if Lang = 'ja' then
    if Reference = 'majorEastAsia' then
      Exit('Yu Gothic')
    else
      Exit('Yu Mincho');
  Known := False;
  Result := 'DengXian';
end;

function TWordTheme.Font(const Reference: string): string;
var
  Script: string;
  Known: Boolean;
begin
  Result := '';
  if not HasFonts then Exit;
  if (Reference = 'majorAscii') or (Reference = 'majorHAnsi') then
    Result := Major.Latin
  else if (Reference = 'minorAscii') or (Reference = 'minorHAnsi') then
    Result := Minor.Latin
  else if (Reference = 'majorBidi') or (Reference = 'minorBidi') then
  begin
    Script := LookUp(BidiScripts, Length(BidiScripts), ShortLang(BidiLang));
    if Reference = 'majorBidi' then
      Result := Major.Cs
    else
      Result := Minor.Cs;
    if Result = '' then
      if Reference = 'majorBidi' then
        Result := Major.FontOf(Script)
      else
        Result := Minor.FontOf(Script);
    if Result = '' then
      Result := 'Times New Roman';
  end
  else if (Reference = 'majorEastAsia') or (Reference = 'minorEastAsia') then
  begin
    { The table of scripts wins over the font that is written. }
    Result := EmptyEastAsia(Reference, Known);
    if (Reference = 'majorEastAsia') and (Major.EastAsia <> '') or
      (Reference = 'minorEastAsia') and (Minor.EastAsia <> '') then
    begin
      Script := LookUp(EastAsiaScripts, Length(EastAsiaScripts), EastAsiaLang);
      if Script = '' then
        Script := LookUp(EastAsiaScripts, Length(EastAsiaScripts), ShortLang(EastAsiaLang));
      if Reference = 'majorEastAsia' then
        Result := Major.FontOf(Script)
      else
        Result := Minor.FontOf(Script);
      if Result = '' then
        if Reference = 'majorEastAsia' then
          Result := Major.EastAsia
        else
          Result := Minor.EastAsia;
    end;
  end;
end;

function TWordTheme.ReadBorder(Node: TXmlNode): TWordBorder;
var
  Size: Integer;
begin
  Result := Default(TWordBorder);
  if Node = nil then Exit;
  Result.Style := Node.Attribute('w:val');
  Size := WholeOf(Node.Attribute('w:sz'), 4);
  if Size <= 0 then
    Size := 2;
  Result.Width := Min(Size, 96) / 8;
  Result.Space := Max(0, Min(31, WholeOf(Node.Attribute('w:space'), 0)));
  Result.Color := Color(Node.Attribute('w:themeColor'), Node.Attribute('w:themeTint'),
    Node.Attribute('w:themeShade'));
  if Result.Color = '' then
    Result.Color := WithoutHash(Node.Attribute('w:color'));
  if not IsHexColor(Result.Color) then
    Result.Color := '';
end;

procedure TWordTheme.ReadBorders(Node: TXmlNode; var Borders: TWordBorders);
var
  Side: TWordSide;
  Border: TWordBorder;
  Item: TXmlNode;
begin
  if Node = nil then Exit;
  for Side := Low(Side) to High(Side) do
  begin
    Item := Node.Child(SideNames[Side]);
    if (Item = nil) and (Side = wsLeft) then
      Item := Node.Child('w:start');
    if (Item = nil) and (Side = wsRight) then
      Item := Node.Child('w:end');
    Border := ReadBorder(Item);
    if Border.IsGiven then
      Borders[Side] := Border;
  end;
end;

function TWordTheme.ReadPara(PPr: TXmlNode): TWordParaLook;
const
  Switches: array[wpBidi..wpOverflow] of string = ('w:bidi', 'w:keepNext', 'w:keepLines',
    'w:pageBreakBefore', 'w:widowControl', 'w:contextualSpacing', 'w:suppressLineNumbers',
    'w:snapToGrid', 'w:autoSpaceDE', 'w:autoSpaceDN', 'w:wordWrap', 'w:overflowPunct');
var
  Prop: TWordParaProp;
  Side: TWordSide;
  Value: Boolean;
  Text: string;
  Node: TXmlNode;
  Number: Integer;

  function Whole(const Name: string; out Number: Integer): Boolean;
  begin
    Result := Node.Has(Name) and ReadWhole(Node.Attribute(Name), Number);
  end;

  procedure Take(Prop: TWordParaProp; Number: Integer; var Field: Integer);
  begin
    Include(Result.Given, Prop);
    Field := Number;
  end;

begin
  Result := Default(TWordParaLook);
  if PPr = nil then Exit;
  for Prop := Low(Switches) to High(Switches) do
    if SwitchOf(PPr, Switches[Prop], Value) then
      Result.SetSwitch(Prop, Value);
  if ValOf(PPr, 'w:jc', Text) then
  begin
    if (Text = 'left') or (Text = 'start') then
      Result.Align := waLeft
    else if Text = 'center' then
      Result.Align := waCenter
    else if (Text = 'right') or (Text = 'end') then
      Result.Align := waRight
    else if Text = 'distribute' then
      Result.Align := waDistribute
    else if (Text = 'both') or (Text = 'justify') or (Pos('ashida', Text) > 0) or
      (Text = 'thaiDistribute') then
      Result.Align := waJustify;
    if Result.Align <> waNone then
      Include(Result.Given, wpAlign);
  end;
  Node := PPr.Child('w:spacing');
  if Node <> nil then
  begin
    if Whole('w:line', Number) and
      ((Number > 0) or (Number = 0) and (Node.Attribute('w:lineRule') = 'atLeast')) then
    begin
      Take(wpLine, Number, Result.Line);
      Text := Node.Attribute('w:lineRule');
      if Text = 'exact' then
        Result.LineRule := wlExact
      else if Text = 'atLeast' then
        Result.LineRule := wlAtLeast;
    end;
    if Node.Has('w:beforeAutospacing') then
      Result.SetSwitch(wpBeforeAuto, IsOnText(Node.Attribute('w:beforeAutospacing')));
    if Node.Has('w:afterAutospacing') then
      Result.SetSwitch(wpAfterAuto, IsOnText(Node.Attribute('w:afterAutospacing')));
    if Whole('w:before', Number) and (Number >= 0) then
      Take(wpBefore, Number, Result.Before);
    if Whole('w:after', Number) and (Number >= 0) then
      Take(wpAfter, Number, Result.After);
  end;
  Node := PPr.Child('w:ind');
  if Node <> nil then
  begin
    if Whole('w:left', Number) or Whole('w:start', Number) then
      Take(wpLeft, Number, Result.Left);
    if Whole('w:right', Number) or Whole('w:end', Number) then
      Take(wpRight, Number, Result.Right);
    if Whole('w:firstLine', Number) then
      Take(wpFirst, Max(0, Number), Result.First);
    if Whole('w:hanging', Number) and ((Number > 0) or not (wpFirst in Result.Given)) then
      Take(wpFirst, -Max(0, Number), Result.First);
    if Whole('w:leftChars', Number) or Whole('w:startChars', Number) then
      Take(wpLeftChars, Number, Result.LeftChars);
    if Whole('w:rightChars', Number) or Whole('w:endChars', Number) then
      Take(wpRightChars, Number, Result.RightChars);
    if Whole('w:firstLineChars', Number) and (Number >= 0) then
      Take(wpFirstChars, Number, Result.FirstChars);
    if Whole('w:hangingChars', Number) and (Number >= 0) then
      Take(wpHangingChars, Number, Result.HangingChars);
  end;
  Node := PPr.Child('w:shd');
  if Node <> nil then
  begin
    Include(Result.Given, wpShading);
    Result.Shading := Fill(Node);
  end;
  if ReadTabs(PPr, Result.Tabs) then
    Include(Result.Given, wpTabs);
  if ReadWhole(ValOf(PPr, 'w:outlineLvl'), Number) then
    Take(wpOutline, EnsureRange(Number, 0, 9), Result.Outline);
  Node := PPr.Child('w:pBdr');
  if Node <> nil then
    for Side := wsTop to wsRight do
      Result.Borders[Side] := ReadBorder(Node.Child(SideNames[Side]));
end;

function TWordTheme.ReadRun(RPr: TXmlNode): TWordRunLook;
const
  Switches: array[wrBold..wrRtl] of string = ('w:b', 'w:i', 'w:strike', 'w:vanish', 'w:bCs',
    'w:iCs', 'w:dstrike', 'w:rtl');
var
  Prop: TWordRunProp;
  Value, Caps, Small: Boolean;
  Node: TXmlNode;
  Text: string;
  Known: Boolean;

  procedure Take(Prop: TWordRunProp; const Name: string; var Field: Integer);
  begin
    if ReadWhole(ValOf(RPr, Name), Field) then
      Include(Result.Given, Prop);
  end;

  { A font of the theme wins over the one that is written beside it. }
  function FontOf(const ThemeName, Name: string): string;
  begin
    Result := '';
    if Node.Has(ThemeName) then
      Result := Font(Node.Attribute(ThemeName));
    if Result = '' then
      Result := Node.Attribute(Name);
  end;

begin
  Result := Default(TWordRunLook);
  if RPr = nil then Exit;
  for Prop := Low(Switches) to High(Switches) do
    if SwitchOf(RPr, Switches[Prop], Value) then
      Result.SetSwitch(Prop, Value);
  { This marks the place where two paragraphs are drawn as one, and hides nothing. }
  if SwitchOf(RPr, 'w:specVanish', Value) and Value then
    Exclude(Result.Given, wrVanish);
  Take(wrSize, 'w:sz', Result.Size);
  Take(wrSizeCs, 'w:szCs', Result.SizeCs);
  Result.Size := Max(1, Result.Size);
  Result.SizeCs := Max(1, Result.SizeCs);
  Node := RPr.Child('w:rFonts');
  if Node <> nil then
  begin
    Result.Ascii := FontOf('w:asciiTheme', 'w:ascii');
    if Result.Ascii = '' then
      Result.Ascii := FontOf('w:hAnsiTheme', 'w:hAnsi');
    Result.EastAsia := FontOf('w:eastAsiaTheme', 'w:eastAsia');
    Result.Cs := FontOf('w:cstheme', 'w:cs');
    if Result.Ascii <> '' then
      Include(Result.Given, wrAscii);
    if Result.EastAsia <> '' then
    begin
      Include(Result.Given, wrEastAsia);
      Text := Node.Attribute('w:eastAsiaTheme');
      Result.SetSwitch(wrEmptyEastAsia, HasFonts and
        ((Text = 'majorEastAsia') and (Major.EastAsia = '') or
        (Text = 'minorEastAsia') and (Minor.EastAsia = '')));
    end;
    if Result.Cs <> '' then
      Include(Result.Given, wrCs);
  end;
  Text := ColorIn(RPr.Child('w:color'));
  if Text <> '' then
  begin
    Include(Result.Given, wrColor);
    Result.Color := Text;
  end;
  Node := RPr.Child('w:u');
  if (Node <> nil) and Node.Has('w:val') then
  begin
    Include(Result.Given, wrUnderline);
    Result.Underline := Node.Attribute('w:val');
    Result.UnderlineColor := Color(Node.Attribute('w:themeColor'),
      Node.Attribute('w:themeTint'), Node.Attribute('w:themeShade'));
    if (Result.UnderlineColor = '') and IsHexColor(WithoutHash(Node.Attribute('w:color'))) then
      Result.UnderlineColor := WithoutHash(Node.Attribute('w:color'));
  end;
  Known := SwitchOf(RPr, 'w:caps', Caps);
  if SwitchOf(RPr, 'w:smallCaps', Small) or Known then
  begin
    Include(Result.Given, wrCaps);
    if Caps then
      Result.Caps := wcAll
    else if Small then
      Result.Caps := wcSmall;
  end;
  Take(wrSpacing, 'w:spacing', Result.Spacing);
  Take(wrKern, 'w:kern', Result.Kern);
  Take(wrPosition, 'w:position', Result.Position);
  Take(wrScale, 'w:w', Result.Scale);
  if ValOf(RPr, 'w:vertAlign', Text) then
  begin
    Include(Result.Given, wrVertical);
    if Text = 'superscript' then
      Result.Vertical := wvSuperscript
    else if Text = 'subscript' then
      Result.Vertical := wvSubscript;
  end;
  Node := RPr.Child('w:bdr');
  if Node <> nil then
  begin
    Include(Result.Given, wrBorder);
    Result.Border := ReadBorder(Node);
  end;
  Node := RPr.Child('w:shd');
  if Node <> nil then
  begin
    Include(Result.Given, wrShading);
    Result.Shading := Fill(Node);
  end;
  if ValOf(RPr, 'w:highlight', Text) then
  begin
    Include(Result.Given, wrHighlight);
    if Text <> 'none' then
      Result.Highlight := Text;
  end;
  if ValOf(RPr, 'w:em', Text) then
  begin
    Include(Result.Given, wrEmphasis);
    if Text <> 'none' then
      Result.Emphasis := Text;
  end;
end;

{ TWordTablePartLook }

procedure TWordTablePartLook.Clear;
begin
  Self := Default(TWordTablePartLook);
  Margins.Clear;
end;

procedure TWordTablePartLook.Apply(const Other: TWordTablePartLook);
var
  Side: TWordSide;
begin
  if not Other.Given then Exit;
  Given := True;
  Para.Apply(Other.Para);
  Run.Apply(Other.Run);
  if Other.Fill <> '' then
    Fill := Other.Fill;
  for Side := Low(Side) to High(Side) do
    if Other.Borders[Side].IsGiven then
      Borders[Side] := Other.Borders[Side];
  Margins.Apply(Other.Margins);
end;

{ TWordParaResult }

function TWordParaResult.Align: TWordAlign;
begin
  Result := Look.Align;
  if Result = waNone then
    Result := waLeft;
  if wpBidi in Look.IsOn then
    if Result = waLeft then
      Result := waRight
    else if Result = waRight then
      Result := waLeft;
end;

function TWordParaResult.SpaceBefore: Integer;
begin
  if wpBeforeAuto in Look.IsOn then
    Result := AutoSpacing
  else
    Result := Look.Before;
end;

function TWordParaResult.SpaceAfter: Integer;
begin
  if wpAfterAuto in Look.IsOn then
    Result := AutoSpacing
  else
    Result := Look.After;
end;

{ TWordStyles }

constructor TWordStyles.Create(Styles, Theme, Settings: TXmlNode);
var
  Node: TXmlNode;
  I: Integer;
begin
  inherited Create;
  FList := TObjectList.Create(True);
  FTheme := TWordTheme.Create(Theme, Settings);
  if Styles = nil then
  begin
    { What Word does without any styles }
    Defaults.After := 160;
    Defaults.Line := 276;
    Defaults.Given := [wpAfter, wpLine];
    DefaultRun.Ascii := 'Aptos';
    DefaultRun.Size := 24;
    DefaultRun.Given := [wrAscii, wrSize];
    Exit;
  end;
  ReadDefaults(Styles.Child('w:docDefaults'));
  for Node in Styles.Items do
    if Node.Name = 'w:style' then
      ReadStyle(Node);
  PickDefaults;
  for I := 0 to Count - 1 do
    Resolve(Items[I], 0);
  FillShells;
end;

destructor TWordStyles.Destroy;
begin
  FList.Free;
  FTheme.Free;
  inherited;
end;

function TWordStyles.GetCount: Integer;
begin
  Result := FList.Count;
end;

function TWordStyles.GetStyle(Index: Integer): TWordStyle;
begin
  Result := TWordStyle(FList[Index]);
end;

procedure TWordStyles.ReadDefaults(Node: TXmlNode);
var
  RPr, Fonts, Lang: TXmlNode;
  Face, Reference: string;
  Known: Boolean;
begin
  if (Node = nil) or (Node.Child('w:pPrDefault') = nil) then
  begin
    { Word has its own space between paragraphs as long as nothing is said about it. }
    Defaults.After := 160;
    Defaults.Line := 276;
    Defaults.Given := [wpAfter, wpLine];
    if Node = nil then Exit;
  end
  else
    Defaults := FTheme.ReadPara(Node.Child('w:pPrDefault').Child('w:pPr'));
  RPr := ChildOf(Node.Child('w:rPrDefault'), 'w:rPr');
  DefaultRun := FTheme.ReadRun(RPr);
  Fonts := ChildOf(RPr, 'w:rFonts');
  if not (wrAscii in DefaultRun.Given) and
    (not FTheme.HasFonts or (FTheme.Minor.Latin = '')) and
    ((Fonts = nil) or not Fonts.Has('w:asciiTheme') and not Fonts.Has('w:hAnsiTheme')) then
  begin
    { The font of old, not that of the theme }
    DefaultRun.Ascii := 'Times New Roman';
    Include(DefaultRun.Given, wrAscii);
    if not (wrSize in DefaultRun.Given) then
    begin
      DefaultRun.Size := WordDefaultSize;
      Include(DefaultRun.Given, wrSize);
    end;
  end;
  { An empty font for East Asia is filled by the language of the document. }
  Lang := ChildOf(RPr, 'w:lang');
  if (Lang <> nil) and (not (wrEastAsia in DefaultRun.Given) or
    (wrEmptyEastAsia in DefaultRun.IsOn)) then
  begin
    Face := LookUp(LangFonts, Length(LangFonts), LowerCase(Lang.Attribute('w:eastAsia')));
    if Face <> '' then
    begin
      if wrEmptyEastAsia in DefaultRun.IsOn then
      begin
        Reference := Fonts.Attribute('w:eastAsiaTheme');
        Reference := FTheme.EmptyEastAsia(Reference, Known);
        if Known then
          Face := Reference;
      end;
      DefaultRun.EastAsia := Face;
      Include(DefaultRun.Given, wrEastAsia);
    end;
  end;
end;

procedure TWordStyles.ReadStyle(Node: TXmlNode);
const
  Kinds: array[TWordStyleKind] of string = ('paragraph', 'character', 'table', 'numbering');
var
  Style: TWordStyle;
  Kind: TWordStyleKind;
  Item, PPr, NumPr: TXmlNode;
  Part: TWordTablePart;
  Text: string;
  Value: Boolean;

  procedure ReadPart(From: TXmlNode; var Part: TWordTablePartLook; Whole: Boolean);
  begin
    Part.Given := True;
    Part.Para := FTheme.ReadPara(From.Child('w:pPr'));
    Part.Run := FTheme.ReadRun(From.Child('w:rPr'));
    if From.Child('w:tcPr') <> nil then
    begin
      Part.Fill := FTheme.Fill(From.Child('w:tcPr').Child('w:shd'));
      FTheme.ReadBorders(From.Child('w:tcPr').Child('w:tcBorders'), Part.Borders);
      Part.Margins := ReadMargins(From.Child('w:tcPr').Child('w:tcMar'));
    end;
    if Whole then Exit;
    if From.Child('w:tblPr') <> nil then
      FTheme.ReadBorders(From.Child('w:tblPr').Child('w:tblBorders'), Part.Borders);
  end;

begin
  Style := nil;
  for Kind := Low(Kind) to High(Kind) do
    if Node.Attribute('w:type', 'paragraph') = Kinds[Kind] then
    begin
      Style := TWordStyle.Create;
      Style.Kind := Kind;
    end;
  if (Style = nil) or (Node.Attribute('w:styleId') = '') then
  begin
    Style.Free;
    Exit;
  end;
  FList.Add(Style);
  Style.Node := Node;
  Style.Id := Node.Attribute('w:styleId');
  Style.Name := ValOf(Node, 'w:name');
  if Style.Name = '' then
    Style.Name := Style.Id;
  Style.BasedOn := ValOf(Node, 'w:basedOn');
  Style.Next := ValOf(Node, 'w:next');
  Style.Link := ValOf(Node, 'w:link');
  Style.IsDefault := Node.Has('w:default') and IsOnText(Node.Attribute('w:default'));
  Style.Custom := Node.Has('w:customStyle') and IsOnText(Node.Attribute('w:customStyle'));
  Style.Quick := SwitchOf(Node, 'w:qFormat', Value) and Value;
  Style.Hidden := SwitchOf(Node, 'w:semiHidden', Value) and Value;
  Style.UnhideWhenUsed := SwitchOf(Node, 'w:unhideWhenUsed', Value) and Value;
  Style.Priority := WholeOf(ValOf(Node, 'w:uiPriority'), 99);
  PPr := Node.Child('w:pPr');
  for Part := Low(Part) to High(Part) do
    Style.Parts[Part].Clear;
  Style.CellMargins.Clear;
  if Style.Kind = wsTable then
  begin
    ReadPart(Node, Style.Parts[wtpWhole], True);
    Item := Node.Child('w:tblPr');
    if Item <> nil then
    begin
      FTheme.ReadBorders(Item.Child('w:tblBorders'), Style.Parts[wtpWhole].Borders);
      Style.CellMargins := ReadMargins(Item.Child('w:tblCellMar'));
      Style.BandSize := BandSizeOf(Item);
      Style.ColBandSize := WholeOf(ValOf(Item, 'w:tblStyleColBandSize'), 0);
    end;
    for Item in Node.Items do
      if Item.Name = 'w:tblStylePr' then
        for Part := Low(Part) to High(Part) do
          if Item.Attribute('w:type') = PartNames[Part] then
            ReadPart(Item, Style.Parts[Part], False);
    Exit;
  end;
  Style.Run := FTheme.ReadRun(Node.Child('w:rPr'));
  if Style.Kind <> wsParagraph then Exit;
  Style.Para := FTheme.ReadPara(PPr);
  Text := LowerCase(Style.Name);
  if (Copy(Text, 1, 7) = 'heading') and (Length(Trim(Copy(Text, 8, 99))) = 1) and
    (Trim(Copy(Text, 8, 99))[1] in ['1'..'9']) then
    Style.HeadingLevel := Ord(Trim(Copy(Text, 8, 99))[1]) - Ord('0')
  else if (Copy(Style.Id, 1, 7) = 'Heading') and (Length(Style.Id) = 8) and
    (Style.Id[8] in ['1'..'9']) then
    Style.HeadingLevel := Ord(Style.Id[8]) - Ord('0')
  else if wpOutline in Style.Para.Given then
    if Style.Para.Outline <= 8 then
      Style.HeadingLevel := Style.Para.Outline + 1
    else
      Style.OutlineOff := True;
  NumPr := ChildOf(PPr, 'w:numPr');
  if NumPr <> nil then
  begin
    Style.HasNumId := ValOf(NumPr, 'w:numId', Style.NumId);
    Style.HasNumLevel := ReadWhole(ValOf(NumPr, 'w:ilvl'), Style.NumLevel);
  end;
end;

{ The last style that says so is the default one. Where none does, it is "Normal". }
procedure TWordStyles.PickDefaults;
var
  Kind: TWordStyleKind;
  I: Integer;
  Pick: TWordStyle;
begin
  for Kind := Low(Kind) to High(Kind) do
  begin
    Pick := nil;
    for I := 0 to Count - 1 do
      if (Items[I].Kind = Kind) and Items[I].IsDefault then
      begin
        Pick := Items[I];
        Items[I].IsDefault := False;
      end;
    if Pick = nil then
      for I := Count - 1 downto 0 do
        if (Items[I].Kind = Kind) and
          (SameText(Items[I].Id, 'normal') or SameText(Items[I].Name, 'normal')) then
          Pick := Items[I];
    if Pick <> nil then
      Pick.IsDefault := True;
  end;
end;

procedure TWordStyles.Resolve(Style: TWordStyle; Depth: Integer);
var
  Parent: TWordStyle;
  Para: TWordParaLook;
  Run: TWordRunLook;
  Part: TWordTablePart;
  Look: TWordTablePartLook;
  Margins: TWordMargins;
begin
  if Style.Resolved then Exit;
  Style.Resolved := True;
  if (Style.BasedOn = '') or (Depth > 100) then
    Parent := nil
  else
    Parent := Find(Style.BasedOn);
  if (Parent <> nil) and (Parent <> Style) then
  begin
    Resolve(Parent, Depth + 1);
    Para := Parent.Para;
    { What removes a tab has to reach the tabs of the layers below, so it stays in the list. }
    Para.Apply(Style.Para);
    Style.Para := Para;
    Run := Parent.Run;
    Run.Apply(Style.Run);
    Style.Run := Run;
    if Style.Kind = wsTable then
    begin
      for Part := Low(Part) to High(Part) do
      begin
        Look := Parent.Parts[Part];
        Look.Apply(Style.Parts[Part]);
        Style.Parts[Part] := Look;
      end;
      Margins := Parent.CellMargins;
      Margins.Apply(Style.CellMargins);
      Style.CellMargins := Margins;
      if Style.BandSize = 0 then
        Style.BandSize := Parent.BandSize;
      if Style.ColBandSize = 0 then
        Style.ColBandSize := Parent.ColBandSize;
    end;
    if (Style.HeadingLevel = 0) and not Style.OutlineOff then
      Style.HeadingLevel := Parent.HeadingLevel;
    if not Style.HasNumId then
      Style.NumId := Parent.NumId;
    if not Style.HasNumLevel then
      Style.NumLevel := Parent.NumLevel;
  end;
  if (Style.NumId = '0') or (Style.NumId = '') then
    Style.NumId := '';
end;

{ A character style that belongs to a paragraph style and says nothing of its own takes the
  letters from there. }
procedure TWordStyles.FillShells;
var
  I: Integer;
  Style, Other: TWordStyle;
  Run: TWordRunLook;
begin
  for I := 0 to Count - 1 do
  begin
    Style := Items[I];
    if (Style.Kind <> wsCharacter) or (Style.Link = '') then Continue;
    Other := Find(Style.Link);
    if (Other = nil) or (Other.Kind <> wsParagraph) or
      (Other.Link <> '') and not SameText(Other.Link, Style.Id) then Continue;
    Run := Other.Run;
    Run.Apply(Style.Run);
    Style.Run := Run;
  end;
end;

function TWordStyles.Find(const Id: string): TWordStyle;
var
  I: Integer;
begin
  Result := nil;
  if Id = '' then Exit;
  for I := 0 to Count - 1 do
    if Items[I].Id = Id then
      Exit(Items[I]);
  for I := 0 to Count - 1 do
    if SameText(Items[I].Id, Id) then
      Exit(Items[I]);
end;

function TWordStyles.FindByName(const Name: string; Kind: TWordStyleKind): TWordStyle;
var
  I: Integer;
begin
  for I := 0 to Count - 1 do
    if (Items[I].Kind = Kind) and SameText(Items[I].Name, Name) then
      Exit(Items[I]);
  Result := nil;
end;

function TWordStyles.DefaultStyle(Kind: TWordStyleKind): TWordStyle;
var
  I: Integer;
begin
  for I := 0 to Count - 1 do
    if (Items[I].Kind = Kind) and Items[I].IsDefault then
      Exit(Items[I]);
  Result := nil;
end;

function TWordStyles.ParaStyle(PPr: TXmlNode): TWordStyle;
begin
  Result := Find(ValOf(PPr, 'w:pStyle'));
  if (Result = nil) or (Result.Kind <> wsParagraph) then
    Result := DefaultStyle(wsParagraph);
end;

procedure TWordStyles.ListOf(PPr: TXmlNode; Style: TWordStyle; out NumId: string;
  out Level: Integer);
var
  NumPr: TXmlNode;
begin
  NumId := '';
  Level := 0;
  if Style <> nil then
  begin
    NumId := Style.NumId;
    if NumId <> '' then
      Level := Style.NumLevel;
  end;
  NumPr := ChildOf(PPr, 'w:numPr');
  if NumPr <> nil then
  begin
    if NumPr.Child('w:numId') <> nil then
      NumId := ValOf(NumPr, 'w:numId');
    if NumPr.Child('w:ilvl') <> nil then
      Level := WholeOf(ValOf(NumPr, 'w:ilvl'), 0);
  end;
  if NumId = '0' then
    NumId := '';
  Level := EnsureRange(Level, 0, 8);
end;

function TWordStyles.ResolvePara(PPr: TXmlNode; const Table: TWordTablePlace;
  const ListLook: TWordParaLook): TWordParaResult;
var
  Layer: TWordParaLook;
  Part: TWordTablePart;
begin
  Result.Look := Default(TWordParaLook);
  Result.Look.IsOn := [wpWidow, wpSnap, wpSpaceDE, wpSpaceDN, wpWordWrap, wpOverflow];
  Result.Look.Given := Result.Look.IsOn;
  Result.Look.Outline := 9;
  Result.Look.Apply(Defaults);
  if Table.Style <> nil then
    for Part := Low(Part) to High(Part) do
      if (Part = wtpWhole) or (Part in Table.Parts) then
        Result.Look.Apply(Table.Style.Parts[Part].Para);
  Result.Style := ParaStyle(PPr);
  ListOf(PPr, Result.Style, Result.NumId, Result.NumLevel);
  if Result.Style <> nil then
  begin
    Layer := Result.Style.Para;
    { The list sets the indents of its items. }
    if Result.NumId <> '' then
      Layer.Given := Layer.Given - [wpLeftChars, wpRightChars, wpFirstChars, wpHangingChars];
    Result.Look.Apply(Layer);
  end;
  if Result.NumId <> '' then
    Result.Look.Apply(ListLook);
  if PPr <> nil then
    Result.Look.Apply(FTheme.ReadPara(PPr));
end;

function TWordStyles.ResolveRun(RPr: TXmlNode; const Para: TWordParaResult;
  const Table: TWordTablePlace; ForMark: Boolean): TWordRunResult;
var
  Direct, Layer, Merged: TWordRunLook;
  CharStyle: TWordStyle;
  Part: TWordTablePart;
  Value, Styled: Boolean;
  Toggled, Earlier: TWordRunProps;

  { Two layers of styles that both turn on bold make it regular again. }
  procedure ApplyStyle(const Layer: TWordRunLook);
  const
    Toggles = [wrBold, wrItalic, wrStrike, wrVanish, wrBoldCs, wrItalicCs];
  var
    Prop: TWordRunProp;
  begin
    Earlier := Result.Look.IsOn;
    Result.Look.Apply(Layer);
    for Prop in Layer.Given * Toggles do
      if Prop in Toggled then
        Result.Look.SetSwitch(Prop, (Prop in Earlier) <> (Prop in Layer.IsOn));
    Toggled := Toggled + Layer.Given * Toggles;
  end;

begin
  Result.Look := Default(TWordRunLook);
  Result.Look.Size := WordDefaultSize;
  Result.Look.SizeCs := WordDefaultSize;
  Result.Look.Scale := 100;
  Result.Look.Apply(DefaultRun);
  Toggled := [];
  if Table.Style <> nil then
  begin
    Merged := Default(TWordRunLook);
    Styled := False;
    for Part := Low(Part) to High(Part) do
      if ((Part = wtpWhole) or (Part in Table.Parts)) and Table.Style.Parts[Part].Given then
      begin
        Merged.Apply(Table.Style.Parts[Part].Run);
        Styled := True;
      end;
    if Styled then
      ApplyStyle(Merged);
  end;
  if Para.Style <> nil then
    ApplyStyle(Para.Style.Run);
  CharStyle := Find(ValOf(RPr, 'w:rStyle'));
  if (CharStyle <> nil) and (CharStyle.Kind = wsCharacter) then
  begin
    Layer := CharStyle.Run;
    ApplyStyle(Layer);
  end;
  Direct := FTheme.ReadRun(RPr);
  Result.Look.Apply(Direct);
  Result.Complex := (wrRtl in Result.Look.IsOn) or
    ForMark and (wpBidi in Para.Look.IsOn) or SwitchOf(RPr, 'w:cs', Value) and Value;
  if Result.Complex then
  begin
    Result.Look.SetSwitch(wrBold, wrBoldCs in Result.Look.IsOn);
    Result.Look.SetSwitch(wrItalic, wrItalicCs in Result.Look.IsOn);
    Result.Look.Size := Result.Look.SizeCs;
  end;
end;

function TWordStyles.NormalSize: Integer;
var
  Style: TWordStyle;
begin
  Result := WordDefaultSize;
  if wrSize in DefaultRun.Given then
    Result := DefaultRun.Size;
  Style := DefaultStyle(wsParagraph);
  if (Style <> nil) and (wrSize in Style.Run.Given) then
    Result := Style.Run.Size;
end;

function TWordStyles.HeadingOf(PPr: TXmlNode): Integer;
var
  Level: Integer;
  Id: string;
  Style: TWordStyle;
begin
  if ReadWhole(ValOf(PPr, 'w:outlineLvl'), Level) then
    if (Level >= 0) and (Level <= 8) then
      Exit(Level + 1)
    else
      Exit(0);
  Result := 0;
  Id := ValOf(PPr, 'w:pStyle');
  if Id = '' then Exit;
  Style := Find(Id);
  if Style <> nil then
    Result := Style.HeadingLevel
  else if SameText(Copy(Id, 1, 7), 'heading') and (Length(Id) = 8) and (Id[8] in ['1'..'9']) then
    Result := Ord(Id[8]) - Ord('0');
end;

procedure ResolveCharIndents(var Look: TWordParaLook; RunUnit, NormalUnit: Integer);
var
  Hanging, FirstLine, Left: Integer;

  function Twips(Hundredths, OneLetter: Integer): Integer;
  begin
    Result := Floor(Hundredths / 100 * OneLetter + 0.5);
  end;

begin
  if (Look.LeftChars = 0) and (Look.RightChars = 0) and (Look.FirstChars = 0) and
    (Look.HangingChars = 0) then Exit;
  Hanging := Max(0, -Look.First);
  FirstLine := Max(0, Look.First);
  if Look.HangingChars <> 0 then
    Hanging := Twips(Look.HangingChars, RunUnit)
  else if Look.FirstChars <> 0 then
    Hanging := 0;
  if Hanging > 0 then
    FirstLine := 0
  else if Look.FirstChars <> 0 then
    FirstLine := Twips(Look.FirstChars, RunUnit);
  if (Look.LeftChars <> 0) or (Look.HangingChars <> 0) then
  begin
    { The left edge is that of the first line here. }
    Left := 0;
    if Look.LeftChars <> 0 then
      Left := Twips(Look.LeftChars, NormalUnit);
    Look.Left := Left + Hanging;
  end;
  if Hanging > 0 then
    Look.First := -Hanging
  else
    Look.First := FirstLine;
  if Look.RightChars <> 0 then
    Look.Right := Twips(Look.RightChars, NormalUnit);
end;

end.
