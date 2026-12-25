{ What the parts of a presentation say about looks: the colors and fonts of the theme, fills,
  lines and effects of DrawingML, and the default styles of text. From theme.ts, color.ts,
  placeholder.ts and the matching parts of parse.ts of packages/pptx-engine. }
unit Office.Slide.Theme;

{ The mode of Delphi has no case for strings. }
{$mode objfpc}{$H+}{$modeswitch advancedrecords}

interface

uses
  SysUtils, Classes, Math, Office.Drawio.Xml, Office.Slide.Shapes;

const
  { Numbers that nobody said. A double holds this one exactly, so it can be compared. }
  Unset = -9e15;
  { A color with its opacity on top: AARRGGBB. Nothing visible has the value 0. }
  NoColor = 0;
  EmuPerPixel = 9525;
  EmuPerPoint = 12700;

type
  ESlideFile = class(Exception);

  TSlideColor = LongWord;
  TTriState = (tsUnset, tsNo, tsYes);

  TSlideRect = record
    Left, Top, Right, Bottom: Double;
  end;

  TGradientStop = record
    { From 0 to 1 }
    Pos: Double;
    Color: TSlideColor;
  end;
  TGradientStops = array of TGradientStop;

  TSlideFillKind = (fkUnset, fkNone, fkSolid, fkGradient, fkPicture, fkPattern);
  TSlideFill = record
    Kind: TSlideFillKind;
    { Of a solid fill, and the ink of a pattern }
    Color, Back: TSlideColor;
    Pattern: string;
    Stops: TGradientStops;
    { Degrees, clockwise from the right }
    Angle: Double;
    Scaled: Boolean;
    { circle, rect or shape for a fill that goes out from a point }
    Path: string;
    { The middle of such a fill, as parts of the box }
    CenterX, CenterY: Double;
    { The part with the picture }
    Media: string;
    Alpha: Double;
    { What the picture leaves free on every side, as parts of the box }
    Inset: TSlideRect;
    IsTiled: Boolean;
    TileX, TileY, TileScaleX, TileScaleY: Double;
    TileAlign: string;
    function IsGiven: Boolean;
    function IsDrawn: Boolean;
  end;

  TArrowEnd = record
    { Empty for none }
    Kind: string;
    { 0 small, 1 medium, 2 large }
    Width, Length: Integer;
  end;

  TSlideStroke = record
    { False when nothing is said. A line that is said not to be there has a fill of fkNone. }
    Given: Boolean;
    Fill: TSlideFill;
    { EMU }
    Width: Double;
    Dash, Cap, Join, Compound: string;
    Head, Tail: TArrowEnd;
    function IsDrawn: Boolean;
    function Color: TSlideColor;
  end;

  TSlideShadow = record
    Color: TSlideColor;
    { EMU, and degrees }
    Blur, Distance, Angle: Double;
    Inner: Boolean;
  end;

  TSlideGlow = record
    Color: TSlideColor;
    Radius: Double;
  end;

  TSlideReflection = record
    Given: Boolean;
    Blur, StartAlpha, EndPos, Distance: Double;
  end;

  TSlideAlign = (saUnset, saLeft, saCenter, saRight, saJustify);

  TBulletKind = (bkUnset, bkNone, bkChar, bkNumber, bkPicture);
  TSlideBullet = record
    Kind: TBulletKind;
    Text, Font, Media, Scheme: string;
    Color: TSlideColor;
    { Of the size of the text, or in points. 0 when nothing is said. }
    Percent, Points: Double;
    StartAt: Integer;
  end;

  { What one layer says about the text of one level }
  TSlideTextLook = record
    Given: Boolean;
    { Points }
    Size: Double;
    Bold, Italic: TTriState;
    Caps: string;
    Color: TSlideColor;
    Shadow: TSlideShadow;
    Latin, EastAsian, Complex: string;
    { The name in the theme that EastAsian came from }
    EastAsianRef: string;
    { ja, ko, sc or tc }
    Script: string;
    Align: TSlideAlign;
    Bullet: TSlideBullet;
    { EMU }
    Left, Indent: Double;
    HangingPunct, LatinBreak, EastAsianBreak: TTriState;
    { Percent of a line, or points }
    LinePercent, LinePoints, BeforePoints, BeforePercent, AfterPoints, AfterPercent: Double;
    procedure Clear;
    { Takes what is not said yet from the layer below }
    procedure Inherit(const Layer: TSlideTextLook);
  end;
  TSlideLevels = array[0..8] of TSlideTextLook;
  TSlideStyle = record
    Given: Boolean;
    Levels: TSlideLevels;
  end;
  TSlideStyles = array of TSlideStyle;

  { Finds the part that a relation leads to. Empty when there is none. }
  TFindPart = function(const From, Id: string): string of object;

  TSlideTheme = class
  private
    FColors, FMap, FFonts: TStringList;
    FFills, FBackFills, FLines, FEffects: TXmlNodes;
    FFindPart: TFindPart;
    procedure ReadFonts(const Key: string; Node: TXmlNode);
  public
    { The part that the theme was read from }
    PartName: string;
    constructor Create(AFindPart: TFindPart);
    destructor Destroy; override;
    { Reads a theme, or what takes the place of parts of it }
    procedure Read(Node: TXmlNode);
    { The colors that the names in a slide stand for. Nil for the usual ones. }
    procedure SetMap(Node: TXmlNode);
    procedure Assign(Source: TSlideTheme);
    { NoColor when it is unknown. Holder stands for phClr. }
    function Scheme(const Name: string; Holder: TSlideColor = NoColor): TSlideColor;
    { The font that a name such as +mn-lt stands for. Other names stay. }
    function Font(const Name: string; const Script: string = ''): string;
    { The color in a node such as a:solidFill }
    function ColorIn(Node: TXmlNode; Holder: TSlideColor = NoColor): TSlideColor;
    { The fill in properties such as p:spPr. Group is what a:grpFill stands for. }
    function FillIn(Node: TXmlNode; const Part: string; Holder: TSlideColor;
      const Group: TSlideFill): TSlideFill; overload;
    function FillIn(Node: TXmlNode; const Part: string): TSlideFill; overload;
    { The a:ln in properties }
    function StrokeIn(Node: TXmlNode; const Part: string; Holder: TSlideColor = NoColor;
      Fallback: TSlideColor = NoColor): TSlideStroke; overload;
    function StrokeOf(Line: TXmlNode; const Part: string; Holder: TSlideColor = NoColor;
      Fallback: TSlideColor = NoColor): TSlideStroke; overload;
    function ShadowIn(Node: TXmlNode; Holder: TSlideColor = NoColor): TSlideShadow;
    function GlowIn(Node: TXmlNode; Holder: TSlideColor = NoColor): TSlideGlow;
    { The fill, line and effects with a number of the theme. The numbers of fills for
      backgrounds begin at 1001. }
    function StyleFill(Number: Integer; Holder: TSlideColor): TSlideFill;
    function StyleStroke(Number: Integer; Holder: TSlideColor): TSlideStroke;
    function StyleEffect(Number: Integer): TXmlNode;
    { The width of a line of the theme, or 12700 }
    function StyleWidth(Number: Integer): Double;
    { What a:defRPr says }
    procedure ReadRunLook(Node: TXmlNode; Holder: TSlideColor; var Look: TSlideTextLook);
    function ReadLevel(Node: TXmlNode; const Part: string): TSlideTextLook;
    { a:lstStyle, or one of the styles of a master }
    function ReadStyle(Node: TXmlNode; const Part: string): TSlideStyle;
  end;

  { A place for content in a layout or a master }
  TSlideHolder = record
    Kind, Index: string;
    HasFrame: Boolean;
    { EMU }
    X, Y, Width, Height, Rotation: Double;
    FlipH, FlipV: Boolean;
    Style: TSlideStyle;
    { t, ctr, b or empty }
    Anchor: string;
    AnchorCenter: TTriState;
    { Unset where nothing is said }
    Insets: TSlideRect;
    { The properties when they have a fill }
    FillNode: TXmlNode;
    Preset: string;
    Adjusts: TSlideAdjusts;
    { It says anything of the above. }
    IsGiven: Boolean;
  end;
  TSlideHolders = array of TSlideHolder;

{ Percent of the kinds that the files have: thousandths of a percent, or with a sign }
function PartOf(const Text: string; Default: Double): Double;
{ The whole number that a text begins with }
function EmuOf(Node: TXmlNode; const Name: string; Default: Double): Double;
function IsTrue(const Text: string): Boolean;
function TriOf(Node: TXmlNode; const Name: string): TTriState;
{ Follows names divided by slashes. Nil when one is missing, or for nil. }
function NodeAt(Node: TXmlNode; const Path: string): TXmlNode;
function AttributeAt(Node: TXmlNode; const Path, Name: string): string;
{ The letters inside of an element, with the space around them }
function LettersOf(Node: TXmlNode): string;
{ The script that a language is written in: ja, ko, sc, tc or empty }
function ScriptOfLanguage(const Language: string): string;
function ReadAdjusts(List: TXmlNode): TSlideAdjusts;
function ReadBullet(Theme: TSlideTheme; Node: TXmlNode; const Part: string): TSlideBullet;
procedure ReadSpacing(Node: TXmlNode; out Points, Percent: Double);

function HexColor(const Text: string): TSlideColor;
{ Six hex digits, or eight with the opacity at the end }
function ColorText(Color: TSlideColor): string;
function MixColor(Color: TSlideColor; Part: Double; Target: TSlideColor): TSlideColor;
function IsDarkColor(Color: TSlideColor): Boolean;

function ReadHolders(Theme: TSlideTheme; Root: TXmlNode; const Part: string): TSlideHolders;
{ The holder of a layer that a placeholder takes something from. What says what is looked for. }
type
  THolderTopic = (htFrame, htStyle, htAnchor, htAnchorCenter, htInsets, htLook);
function FindHolder(const Holders: TSlideHolders; const Kind, Index: string;
  Topic: THolderTopic): Integer;
function IsTitleKind(const Kind: string): Boolean;
function IsBodyKind(const Kind: string): Boolean;

implementation

const
  PresetColors: array[0..189] of string = (
    'aliceBlue=F0F8FF', 'antiqueWhite=FAEBD7', 'aqua=00FFFF', 'aquamarine=7FFFD4', 'azure=F0FFFF',
    'beige=F5F5DC', 'bisque=FFE4C4', 'black=000000', 'blanchedAlmond=FFEBCD', 'blue=0000FF',
    'blueViolet=8A2BE2', 'brown=A52A2A', 'burlyWood=DEB887', 'cadetBlue=5F9EA0',
    'chartreuse=7FFF00', 'chocolate=D2691E', 'coral=FF7F50', 'cornflowerBlue=6495ED',
    'cornsilk=FFF8DC', 'crimson=DC143C', 'cyan=00FFFF', 'darkBlue=00008B', 'darkCyan=008B8B',
    'darkGoldenrod=B8860B', 'darkGray=A9A9A9', 'darkGreen=006400', 'darkGrey=A9A9A9',
    'darkKhaki=BDB76B', 'darkMagenta=8B008B', 'darkOliveGreen=556B2F', 'darkOrange=FF8C00',
    'darkOrchid=9932CC', 'darkRed=8B0000', 'darkSalmon=E9967A', 'darkSeaGreen=8FBC8F',
    'darkSlateBlue=483D8B', 'darkSlateGray=2F4F4F', 'darkSlateGrey=2F4F4F', 'darkTurquoise=00CED1',
    'darkViolet=9400D3', 'deepPink=FF1493', 'deepSkyBlue=00BFFF', 'dimGray=696969',
    'dimGrey=696969', 'dkBlue=00008B', 'dkCyan=008B8B', 'dkGoldenrod=B8860B', 'dkGray=A9A9A9',
    'dkGreen=006400', 'dkGrey=A9A9A9', 'dkKhaki=BDB76B', 'dkMagenta=8B008B', 'dkOliveGreen=556B2F',
    'dkOrange=FF8C00', 'dkOrchid=9932CC', 'dkRed=8B0000', 'dkSalmon=E9967A', 'dkSeaGreen=8FBC8F',
    'dkSlateBlue=483D8B', 'dkSlateGray=2F4F4F', 'dkSlateGrey=2F4F4F', 'dkTurquoise=00CED1',
    'dkViolet=9400D3', 'dodgerBlue=1E90FF', 'firebrick=B22222', 'floralWhite=FFFAF0',
    'forestGreen=228B22', 'fuchsia=FF00FF', 'gainsboro=DCDCDC', 'ghostWhite=F8F8FF', 'gold=FFD700',
    'goldenrod=DAA520', 'gray=808080', 'green=008000', 'greenYellow=ADFF2F', 'grey=808080',
    'honeydew=F0FFF0', 'hotPink=FF69B4', 'indianRed=CD5C5C', 'indigo=4B0082', 'ivory=FFFFF0',
    'khaki=F0E68C', 'lavender=E6E6FA', 'lavenderBlush=FFF0F5', 'lawnGreen=7CFC00',
    'lemonChiffon=FFFACD', 'lightBlue=ADD8E6', 'lightCoral=F08080', 'lightCyan=E0FFFF',
    'lightGoldenrodYellow=FAFAD2', 'lightGray=D3D3D3', 'lightGreen=90EE90', 'lightGrey=D3D3D3',
    'lightPink=FFB6C1', 'lightSalmon=FFA07A', 'lightSeaGreen=20B2AA', 'lightSkyBlue=87CEFA',
    'lightSlateGray=778899', 'lightSlateGrey=778899', 'lightSteelBlue=B0C4DE',
    'lightYellow=FFFFE0', 'lime=00FF00', 'limeGreen=32CD32', 'linen=FAF0E6', 'ltBlue=ADD8E6',
    'ltCoral=F08080', 'ltCyan=E0FFFF', 'ltGoldenrodYellow=FAFAD2', 'ltGray=D3D3D3',
    'ltGreen=90EE90', 'ltGrey=D3D3D3', 'ltPink=FFB6C1', 'ltSalmon=FFA07A', 'ltSeaGreen=20B2AA',
    'ltSkyBlue=87CEFA', 'ltSlateGray=778899', 'ltSlateGrey=778899', 'ltSteelBlue=B0C4DE',
    'ltYellow=FFFFE0', 'magenta=FF00FF', 'maroon=800000', 'medAquamarine=66CDAA', 'medBlue=0000CD',
    'mediumAquamarine=66CDAA', 'mediumBlue=0000CD', 'mediumOrchid=BA55D3', 'mediumPurple=9370DB',
    'mediumSeaGreen=3CB371', 'mediumSlateBlue=7B68EE', 'mediumSpringGreen=00FA9A',
    'mediumTurquoise=48D1CC', 'mediumVioletRed=C71585', 'medOrchid=BA55D3', 'medPurple=9370DB',
    'medSeaGreen=3CB371', 'medSlateBlue=7B68EE', 'medSpringGreen=00FA9A', 'medTurquoise=48D1CC',
    'medVioletRed=C71585', 'midnightBlue=191970', 'mintCream=F5FFFA', 'mistyRose=FFE4E1',
    'moccasin=FFE4B5', 'navajoWhite=FFDEAD', 'navy=000080', 'oldLace=FDF5E6', 'olive=808000',
    'oliveDrab=6B8E23', 'orange=FFA500', 'orangeRed=FF4500', 'orchid=DA70D6',
    'paleGoldenrod=EEE8AA', 'paleGreen=98FB98', 'paleTurquoise=AFEEEE', 'paleVioletRed=DB7093',
    'papayaWhip=FFEFD5', 'peachPuff=FFDAB9', 'peru=CD853F', 'pink=FFC0CB', 'plum=DDA0DD',
    'powderBlue=B0E0E6', 'purple=800080', 'red=FF0000', 'rosyBrown=BC8F8F', 'royalBlue=4169E1',
    'saddleBrown=8B4513', 'salmon=FA8072', 'sandyBrown=F4A460', 'seaGreen=2E8B57',
    'seaShell=FFF5EE', 'sienna=A0522D', 'silver=C0C0C0', 'skyBlue=87CEEB', 'slateBlue=6A5ACD',
    'slateGray=708090', 'slateGrey=708090', 'snow=FFFAFA', 'springGreen=00FF7F',
    'steelBlue=4682B4', 'tan=D2B48C', 'teal=008080', 'thistle=D8BFD8', 'tomato=FF6347',
    'turquoise=40E0D0', 'violet=EE82EE', 'wheat=F5DEB3', 'white=FFFFFF', 'whiteSmoke=F5F5F5',
    'yellow=FFFF00', 'yellowGreen=9ACD32');
  ThemeColors: array[0..11] of string = ('dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2',
    'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink');
  { These never lend their looks to other placeholders. }
  FunctionKinds: array[0..11] of string = ('dt', 'ftr', 'sldNum', 'sldImg', 'hdr', 'clipArt',
    'dgm', 'media', 'oleObj', 'chart', 'tbl', 'pic');

var
  PlainNumbers: TFormatSettings;

{ Small readers }

function NodeAt(Node: TXmlNode; const Path: string): TXmlNode;
var
  Rest: string;
  At: Integer;
begin
  Result := Node;
  Rest := Path;
  while (Result <> nil) and (Rest <> '') do
  begin
    At := Pos('/', Rest);
    if At = 0 then
      At := Length(Rest) + 1;
    Result := Result.Child(Copy(Rest, 1, At - 1));
    Delete(Rest, 1, At);
  end;
end;

function AttributeAt(Node: TXmlNode; const Path, Name: string): string;
begin
  Result := '';
  Node := NodeAt(Node, Path);
  if Node <> nil then
    Result := Node.Attribute(Name);
end;

function LettersOf(Node: TXmlNode): string;
var
  Item: TXmlNode;
begin
  Result := '';
  if Node <> nil then
    for Item in Node.Items do
      if Item.Kind = xnText then
        Result := Result + DecodeXmlText(Item.Raw)
      else if Copy(Item.Raw, 1, 9) = '<![CDATA[' then
        Result := Result + Copy(Item.Raw, 10, Length(Item.Raw) - 12);
end;

function StartNumber(const Text: string; out Value: Double): Boolean;
var
  I, Start: Integer;
begin
  I := 1;
  while (I <= Length(Text)) and (Text[I] in [#9, #10, #13, ' ']) do
    Inc(I);
  Start := I;
  if (I <= Length(Text)) and (Text[I] in ['+', '-']) then
    Inc(I);
  while (I <= Length(Text)) and (Text[I] in ['0'..'9', '.']) do
    Inc(I);
  Result := TryStrToFloat(Copy(Text, Start, I - Start), Value, PlainNumbers);
  if not Result then
    Value := 0;
end;

function PartOf(const Text: string; Default: Double): Double;
begin
  if not StartNumber(Text, Result) then
    Result := Default
  else if Copy(TrimRight(Text), Length(TrimRight(Text)), 1) = '%' then
    Result := Result / 100
  else
    Result := Result / 100000;
end;

function EmuOf(Node: TXmlNode; const Name: string; Default: Double): Double;
begin
  Result := Default;
  if Node <> nil then
    if StartNumber(Node.Attribute(Name), Result) then
      Result := Int(Result)
    else
      Result := Default;
end;

function IsTrue(const Text: string): Boolean;
begin
  Result := (Text = '1') or (Text = 'true');
end;

function TriOf(Node: TXmlNode; const Name: string): TTriState;
var
  Text: string;
begin
  Result := tsUnset;
  if Node = nil then Exit;
  Text := Node.Attribute(Name);
  if IsTrue(Text) then
    Result := tsYes
  else if (Text = '0') or (Text = 'false') then
    Result := tsNo;
end;

function ScriptOfLanguage(const Language: string): string;
var
  Text: string;
begin
  Text := LowerCase(Language);
  Result := '';
  if Copy(Text, 1, 2) = 'ja' then
    Result := 'ja'
  else if Copy(Text, 1, 2) = 'ko' then
    Result := 'ko'
  else if (Copy(Text, 1, 5) = 'zh-tw') or (Copy(Text, 1, 5) = 'zh-hk') or
    (Copy(Text, 1, 5) = 'zh-mo') or (Copy(Text, 1, 7) = 'zh-hant') then
    Result := 'tc'
  else if Copy(Text, 1, 2) = 'zh' then
    Result := 'sc';
end;

function ReadAdjusts(List: TXmlNode): TSlideAdjusts;
var
  Item: TXmlNode;
  Text: string;
  Value: Double;
begin
  Result := nil;
  if List <> nil then
    for Item in List.Items do
      if Item.Name = 'a:gd' then
      begin
        Text := Item.Attribute('fmla');
        if (Copy(Text, 1, 4) = 'val ') and StartNumber(Copy(Text, 5, MaxInt), Value) then
          SetAdjust(Result, Item.Attribute('name'), Int(Value));
      end;
end;

procedure ReadSpacing(Node: TXmlNode; out Points, Percent: Double);
var
  Text: string;
begin
  Points := Unset;
  Percent := Unset;
  Text := AttributeAt(Node, 'a:spcPts', 'val');
  if Text <> '' then
    Points := EmuOf(NodeAt(Node, 'a:spcPts'), 'val', 0) / 100;
  Text := AttributeAt(Node, 'a:spcPct', 'val');
  if Text <> '' then
  begin
    Percent := PartOf(Text, Unset);
    if Percent <> Unset then
      Percent := Percent * 100;
  end;
end;

{ Colors }

function Rgba(R, G, B, A: Double): TSlideColor;

  { Halves go up, as Math.round has it. }
  function ByteOf(Value: Double): LongWord;
  begin
    Result := Max(0, Min(255, Floor(Value + 0.5)));
  end;

begin
  Result := ByteOf(A * 255) shl 24 or ByteOf(R) shl 16 or ByteOf(G) shl 8 or ByteOf(B);
  { Clear black would read as no color at all. }
  if Result = NoColor then
    Result := 1;
end;

function HexColor(const Text: string): TSlideColor;
var
  Digits: string;
  Value: Int64;
  Alpha: LongWord;
begin
  Result := NoColor;
  Digits := Trim(Text);
  if Copy(Digits, 1, 1) = '#' then
    Delete(Digits, 1, 1);
  if not (Length(Digits) in [6, 8]) or not TryStrToInt64('$' + Digits, Value) or
    (Pos('-', Digits) > 0) then
    Exit;
  Alpha := 255;
  if Length(Digits) = 8 then
  begin
    Alpha := Value and 255;
    Value := Value shr 8;
  end;
  Result := Alpha shl 24 or LongWord(Value);
  if Result = NoColor then
    Result := 1;
end;

function ColorText(Color: TSlideColor): string;
begin
  Result := IntToHex(Color and $FFFFFF, 6);
  if Color shr 24 < 255 then
    Result := Result + IntToHex(Color shr 24, 2);
end;

function Channel(Color: TSlideColor; Shift: Integer): Double;
begin
  Result := (Color shr Shift) and 255;
end;

function MixColor(Color: TSlideColor; Part: Double; Target: TSlideColor): TSlideColor;

  function Mix(Shift: Integer): Double;
  begin
    Result := Channel(Target, Shift) * (1 - Part) + Channel(Color, Shift) * Part;
  end;

begin
  Result := Rgba(Mix(16), Mix(8), Mix(0), 1);
end;

function IsDarkColor(Color: TSlideColor): Boolean;
begin
  Result := (Channel(Color, 16) * 299 + Channel(Color, 8) * 587 + Channel(Color, 0) * 114) /
    1000 < 128;
end;

procedure ToHsl(R, G, B: Double; out H, S, L: Double);
var
  High, Low, D: Double;
begin
  R := R / 255;
  G := G / 255;
  B := B / 255;
  High := Max(R, Max(G, B));
  Low := Min(R, Min(G, B));
  L := (High + Low) / 2;
  H := 0;
  S := 0;
  if High = Low then Exit;
  D := High - Low;
  if L > 0.5 then
    S := D / (2 - High - Low)
  else
    S := D / (High + Low);
  if High = R then
  begin
    H := (G - B) / D;
    if G < B then
      H := H + 6;
  end
  else if High = G then
    H := (B - R) / D + 2
  else
    H := (R - G) / D + 4;
  H := H / 6;
end;

procedure FromHsl(H, S, L: Double; out R, G, B: Double);
var
  P, Q: Double;

  function Part(T: Double): Double;
  begin
    if T < 0 then
      T := T + 1;
    if T > 1 then
      T := T - 1;
    if T < 1 / 6 then
      Exit((P + (Q - P) * 6 * T) * 255);
    if T < 1 / 2 then
      Exit(Q * 255);
    if T < 2 / 3 then
      Exit((P + (Q - P) * (2 / 3 - T) * 6) * 255);
    Result := P * 255;
  end;

begin
  if S = 0 then
  begin
    R := L * 255;
    G := R;
    B := R;
    Exit;
  end;
  if L < 0.5 then
    Q := L * (1 + S)
  else
    Q := L + S - L * S;
  P := 2 * L - Q;
  R := Part(H + 1 / 3);
  G := Part(H);
  B := Part(H - 1 / 3);
end;

function Linear(Value: Double): Double;
begin
  Result := Power(Max(Value, 0) / 255, 2.2);
end;

function Unlinear(Value: Double): Double;
begin
  if Value <= 0 then
    Exit(0);
  Result := 255 * Power(Value, 1 / 2.2);
end;

{ Applies what the elements inside of a color say }
function ChangeColor(Base: TSlideColor; Node: TXmlNode): TSlideColor;
var
  R, G, B, H, S, L, LumMod, LumOff, HueOff, SatOff, SatMod, Shade, Tint, Alpha: Double;

  { Factors are multiplied, what is added is added. }
  function Total(const Name: string; IsFactor: Boolean): Double;
  var
    Item: TXmlNode;
    Value: Double;
  begin
    Result := Unset;
    for Item in Node.Items do
      if (Item.Name = Name) and Item.Has('val') then
      begin
        if Name = 'a:hueOff' then
          Value := EmuOf(Item, 'val', 0) / 60000
        else
          Value := PartOf(Item.Attribute('val'), 0);
        if Result = Unset then
          Result := Value
        else if IsFactor then
          Result := Result * Value
        else if Name = 'a:alpha' then
          Result := Value
        else
          Result := Result + Value;
      end;
  end;

  function OrElse(Value, Default: Double): Double;
  begin
    Result := Value;
    if Value = Unset then
      Result := Default;
  end;

begin
  R := Channel(Base, 16);
  G := Channel(Base, 8);
  B := Channel(Base, 0);
  HueOff := OrElse(Total('a:hueOff', False), 0);
  SatOff := OrElse(Total('a:satOff', False), 0);
  if (HueOff <> 0) or (SatOff <> 0) then
  begin
    ToHsl(R, G, B, H, S, L);
    H := H + HueOff / 360;
    H := H - Floor(H);
    FromHsl(H, EnsureRange(S + SatOff, 0, 1), L, R, G, B);
  end;
  SatMod := Total('a:satMod', True);
  if SatMod <> Unset then
  begin
    ToHsl(R, G, B, H, S, L);
    FromHsl(H, EnsureRange(S * SatMod, 0, 1), L, R, G, B);
  end;
  LumMod := Total('a:lumMod', True);
  LumOff := Total('a:lumOff', False);
  if (LumMod <> Unset) or (LumOff <> Unset) then
  begin
    ToHsl(R, G, B, H, S, L);
    FromHsl(H, S, EnsureRange(L * OrElse(LumMod, 1) + OrElse(LumOff, 0), 0, 1), R, G, B);
  end;
  Shade := Total('a:shade', True);
  if Shade <> Unset then
  begin
    R := Unlinear(Linear(R) * Shade);
    G := Unlinear(Linear(G) * Shade);
    B := Unlinear(Linear(B) * Shade);
  end;
  Tint := Total('a:tint', True);
  if Tint <> Unset then
  begin
    R := Unlinear(Linear(R) * Tint + (1 - Tint));
    G := Unlinear(Linear(G) * Tint + (1 - Tint));
    B := Unlinear(Linear(B) * Tint + (1 - Tint));
  end;
  Alpha := OrElse(Total('a:alpha', False), 1);
  if Alpha > 1 then
    Alpha := 1;
  Result := Rgba(R, G, B, Alpha);
end;

function PresetColor(const Name: string): TSlideColor;
var
  I, At: Integer;
begin
  for I := 0 to High(PresetColors) do
  begin
    At := Pos('=', PresetColors[I]);
    if SameText(Copy(PresetColors[I], 1, At - 1), Name) then
      Exit(HexColor(Copy(PresetColors[I], At + 1, 6)));
  end;
  Result := NoColor;
end;

{ TSlideFill }

function TSlideFill.IsGiven: Boolean;
begin
  Result := Kind <> fkUnset;
end;

function TSlideFill.IsDrawn: Boolean;
begin
  Result := not (Kind in [fkUnset, fkNone]);
end;

{ TSlideStroke }

function TSlideStroke.IsDrawn: Boolean;
begin
  Result := Given and (Fill.Kind in [fkSolid, fkGradient, fkPattern]);
end;

function TSlideStroke.Color: TSlideColor;
begin
  if Fill.Kind = fkGradient then
    Exit(Fill.Stops[0].Color);
  Result := Fill.Color;
end;

{ TSlideTextLook }

procedure TSlideTextLook.Clear;
begin
  Self := Default(TSlideTextLook);
  Left := Unset;
  Indent := Unset;
  LinePercent := Unset;
  LinePoints := Unset;
  BeforePoints := Unset;
  BeforePercent := Unset;
  AfterPoints := Unset;
  AfterPercent := Unset;
end;

procedure TSlideTextLook.Inherit(const Layer: TSlideTextLook);

  { Two ways to say the same thing }
  procedure Pair(var First, Second: Double; NewFirst, NewSecond: Double);
  begin
    if (First = Unset) and (Second = Unset) then
    begin
      First := NewFirst;
      Second := NewSecond;
    end;
  end;

begin
  if not Layer.Given then Exit;
  Given := True;
  if Size = 0 then
    Size := Layer.Size;
  if Bold = tsUnset then
    Bold := Layer.Bold;
  if Italic = tsUnset then
    Italic := Layer.Italic;
  if Caps = '' then
    Caps := Layer.Caps;
  if Color = NoColor then
    Color := Layer.Color;
  if Shadow.Color = NoColor then
    Shadow := Layer.Shadow;
  if Latin = '' then
    Latin := Layer.Latin;
  if EastAsian = '' then
  begin
    EastAsian := Layer.EastAsian;
    if (Layer.EastAsian <> '') and (Layer.EastAsianRef <> '') then
      EastAsianRef := Layer.EastAsianRef;
  end;
  if Complex = '' then
    Complex := Layer.Complex;
  if Script = '' then
    Script := Layer.Script;
  if Align = saUnset then
    Align := Layer.Align;
  if Bullet.Kind = bkUnset then
    Bullet := Layer.Bullet;
  if Left = Unset then
    Left := Layer.Left;
  if Indent = Unset then
    Indent := Layer.Indent;
  if HangingPunct = tsUnset then
    HangingPunct := Layer.HangingPunct;
  if LatinBreak = tsUnset then
    LatinBreak := Layer.LatinBreak;
  if EastAsianBreak = tsUnset then
    EastAsianBreak := Layer.EastAsianBreak;
  Pair(LinePercent, LinePoints, Layer.LinePercent, Layer.LinePoints);
  Pair(BeforePoints, BeforePercent, Layer.BeforePoints, Layer.BeforePercent);
  Pair(AfterPoints, AfterPercent, Layer.AfterPoints, Layer.AfterPercent);
end;

{ TSlideTheme }

constructor TSlideTheme.Create(AFindPart: TFindPart);
begin
  inherited Create;
  FFindPart := AFindPart;
  FColors := TStringList.Create;
  FMap := TStringList.Create;
  FFonts := TStringList.Create;
end;

destructor TSlideTheme.Destroy;
begin
  FFonts.Free;
  FMap.Free;
  FColors.Free;
  inherited;
end;

procedure TSlideTheme.Assign(Source: TSlideTheme);
begin
  FColors.Assign(Source.FColors);
  FMap.Assign(Source.FMap);
  FFonts.Assign(Source.FFonts);
  FFills := Source.FFills;
  FBackFills := Source.FBackFills;
  FLines := Source.FLines;
  FEffects := Source.FEffects;
  PartName := Source.PartName;
end;

procedure TSlideTheme.ReadFonts(const Key: string; Node: TXmlNode);
var
  Item: TXmlNode;
  Face: string;
begin
  if Node = nil then Exit;
  for Item in Node.Items do
  begin
    if Item.Kind <> xnElement then Continue;
    Face := Item.Attribute('typeface');
    if Face = '' then Continue;
    if Item.Name = 'a:font' then
      FFonts.Values[Key + Item.Attribute('script')] := Face
    else
      FFonts.Values[Key + Copy(Item.Name, 3, MaxInt)] := Face;
  end;
end;

procedure TSlideTheme.Read(Node: TXmlNode);
var
  Elements, List: TXmlNode;
  Name: string;
  Color: TSlideColor;

  procedure ReadList(const Name: string; var Nodes: TXmlNodes);
  var
    List, Item: TXmlNode;
  begin
    List := NodeAt(Elements, 'a:fmtScheme/' + Name);
    if List = nil then Exit;
    Nodes := nil;
    for Item in List.Items do
      if Item.Kind = xnElement then
        AddNode(Nodes, Item);
  end;

begin
  if Node = nil then Exit;
  Elements := Node.Child('a:themeElements');
  { What takes the place of a theme has the schemes at the top. }
  if Elements = nil then
    Elements := Node;
  List := Elements.Child('a:clrScheme');
  if List <> nil then
    for Name in ThemeColors do
    begin
      Color := ColorIn(List.Child('a:' + Name));
      if Color <> NoColor then
        FColors.Values[Name] := ColorText(Color);
    end;
  ReadFonts('mj-', NodeAt(Elements, 'a:fontScheme/a:majorFont'));
  ReadFonts('mn-', NodeAt(Elements, 'a:fontScheme/a:minorFont'));
  ReadList('a:fillStyleLst', FFills);
  ReadList('a:bgFillStyleLst', FBackFills);
  ReadList('a:lnStyleLst', FLines);
  ReadList('a:effectStyleLst', FEffects);
end;

procedure TSlideTheme.SetMap(Node: TXmlNode);
var
  I: Integer;
begin
  FMap.Clear;
  if Node <> nil then
    for I := 0 to High(Node.Attributes) do
      FMap.Values[Node.Attributes[I].Name] := Node.Attributes[I].Value;
end;

function TSlideTheme.Scheme(const Name: string; Holder: TSlideColor): TSlideColor;
var
  Key: string;
begin
  if Name = 'phClr' then
    Exit(Holder);
  Key := FMap.Values[Name];
  if Key = '' then
    case Name of
      'tx1': Key := 'dk1';
      'bg1': Key := 'lt1';
      'tx2': Key := 'dk2';
      'bg2': Key := 'lt2';
    else
      Key := Name;
    end;
  Result := HexColor(FColors.Values[Key]);
end;

function TSlideTheme.Font(const Name, Script: string): string;
const
  Han: array[0..2] of string = ('Jpan', 'Hans', 'Hant');
var
  Key, Kind, Item: string;
begin
  Result := Name;
  if Copy(Name, 1, 1) <> '+' then Exit;
  Key := Copy(Name, 2, 3);
  Kind := Copy(Name, 5, 2);
  if (Key <> 'mj-') and (Key <> 'mn-') then
    Exit(FFonts.Values['mn-latin']);
  Result := '';
  if Kind = 'ea' then
  begin
    Result := FFonts.Values[Key + 'ea'];
    if Result = '' then
      case Script of
        'ja': Result := FFonts.Values[Key + 'Jpan'];
        'ko': Result := FFonts.Values[Key + 'Hang'];
        'sc': Result := FFonts.Values[Key + 'Hans'];
        'tc': Result := FFonts.Values[Key + 'Hant'];
        { Chinese signs alone do not say the language. They do when the theme knows only one. }
        'han':
          for Item in Han do
            if FFonts.Values[Key + Item] <> '' then
              if Result <> '' then
              begin
                Result := '';
                Break;
              end
              else
                Result := FFonts.Values[Key + Item];
      end;
  end
  else if Kind = 'cs' then
    Result := FFonts.Values[Key + 'cs'];
  if Result = '' then
    Result := FFonts.Values[Key + 'latin'];
end;

function TSlideTheme.ColorIn(Node: TXmlNode; Holder: TSlideColor): TSlideColor;
var
  Item: TXmlNode;
  Text: string;
begin
  Result := NoColor;
  if Node = nil then Exit;
  for Item in Node.Items do
  begin
    Text := Item.Attribute('val');
    case Item.Name of
      'a:srgbClr': Result := HexColor(Text);
      'a:schemeClr': Result := Scheme(Text, Holder);
      'a:sysClr':
        if Text = 'window' then
          Result := $FFFFFFFF
        else if Text = 'windowText' then
          Result := $FF000000
        else
          Result := HexColor(Item.Attribute('lastClr', '000000'));
      'a:prstClr': Result := PresetColor(Text);
    else
      Continue;
    end;
    if Result <> NoColor then
      Result := ChangeColor(Result, Item);
    Exit;
  end;
end;

function TSlideTheme.FillIn(Node: TXmlNode; const Part: string): TSlideFill;
begin
  Result := FillIn(Node, Part, NoColor, Default(TSlideFill));
end;

function TSlideTheme.FillIn(Node: TXmlNode; const Part: string; Holder: TSlideColor;
  const Group: TSlideFill): TSlideFill;
var
  Fill, Item: TXmlNode;
  Id: string;

  function Insets(Node: TXmlNode): TSlideRect;
  begin
    Result.Left := PartOf(Node.Attribute('l'), 0);
    Result.Top := PartOf(Node.Attribute('t'), 0);
    Result.Right := PartOf(Node.Attribute('r'), 0);
    Result.Bottom := PartOf(Node.Attribute('b'), 0);
  end;

begin
  Result := Default(TSlideFill);
  Result.Alpha := 1;
  if Node = nil then Exit;
  if Node.Child('a:noFill') <> nil then
  begin
    Result.Kind := fkNone;
    Exit;
  end;
  if Node.Child('a:grpFill') <> nil then
    Exit(Group);
  Fill := Node.Child('a:solidFill');
  if Fill <> nil then
  begin
    Result.Color := ColorIn(Fill, Holder);
    if Result.Color <> NoColor then
    begin
      Result.Kind := fkSolid;
      Exit;
    end;
  end;
  Fill := Node.Child('a:gradFill');
  if Fill <> nil then
  begin
    Item := Fill.Child('a:gsLst');
    if Item <> nil then
      for Item in Item.Items do
        if (Item.Name = 'a:gs') and (ColorIn(Item, Holder) <> NoColor) then
        begin
          SetLength(Result.Stops, Length(Result.Stops) + 1);
          Result.Stops[High(Result.Stops)].Pos := PartOf(Item.Attribute('pos'), 0);
          Result.Stops[High(Result.Stops)].Color := ColorIn(Item, Holder);
        end;
    if Result.Stops = nil then Exit;
    Result.Kind := fkGradient;
    Item := Fill.Child('a:lin');
    if Item <> nil then
    begin
      Result.Angle := EmuOf(Item, 'ang', 0) / 60000;
      Result.Scaled := IsTrue(Item.Attribute('scaled'));
    end
    else if Fill.Child('a:path') = nil then
      Result.Angle := 90;
    Item := Fill.Child('a:path');
    if Item <> nil then
    begin
      Result.Path := Item.Attribute('path');
      Result.CenterX := 0.5;
      Result.CenterY := 0.5;
      Item := Item.Child('a:fillToRect');
      if Item <> nil then
        with Insets(Item) do
        begin
          Result.CenterX := (Left + 1 - Right) / 2;
          Result.CenterY := (Top + 1 - Bottom) / 2;
        end;
    end;
    Exit;
  end;
  Fill := Node.Child('a:blipFill');
  if Fill <> nil then
  begin
    Id := AttributeAt(Fill, 'a:blip', 'r:embed');
    if (Id <> '') and Assigned(FFindPart) then
      Result.Media := FFindPart(Part, Id);
    if Result.Media <> '' then
    begin
      Result.Kind := fkPicture;
      Result.Alpha := EnsureRange(PartOf(AttributeAt(Fill, 'a:blip/a:alphaModFix', 'amt'), 1),
        0, 1);
      Item := NodeAt(Fill, 'a:stretch/a:fillRect');
      if Item <> nil then
        Result.Inset := Insets(Item);
      Item := Fill.Child('a:tile');
      if Item <> nil then
      begin
        Result.IsTiled := True;
        Result.TileX := EmuOf(Item, 'tx', 0);
        Result.TileY := EmuOf(Item, 'ty', 0);
        Result.TileScaleX := EmuOf(Item, 'sx', 100000) / 100000;
        Result.TileScaleY := EmuOf(Item, 'sy', 100000) / 100000;
        Result.TileAlign := Item.Attribute('algn', 'tl');
      end;
      Exit;
    end;
  end;
  Fill := Node.Child('a:pattFill');
  if Fill <> nil then
  begin
    Result.Kind := fkPattern;
    Result.Pattern := Fill.Attribute('prst', 'pct50');
    Result.Color := ColorIn(Fill.Child('a:fgClr'), Holder);
    if Result.Color = NoColor then
      Result.Color := $FF000000;
    Result.Back := ColorIn(Fill.Child('a:bgClr'), Holder);
    if Result.Back = NoColor then
      Result.Back := $FFFFFFFF;
  end;
end;

function TSlideTheme.StrokeIn(Node: TXmlNode; const Part: string; Holder,
  Fallback: TSlideColor): TSlideStroke;
begin
  Result := StrokeOf(NodeAt(Node, 'a:ln'), Part, Holder, Fallback);
end;

function TSlideTheme.StrokeOf(Line: TXmlNode; const Part: string; Holder,
  Fallback: TSlideColor): TSlideStroke;

  function EndOf(const Name: string): TArrowEnd;
  var
    Item: TXmlNode;

    function Size(const Name: string): Integer;
    begin
      case Item.Attribute(Name) of
        'sm': Result := 0;
        'lg': Result := 2;
      else
        Result := 1;
      end;
    end;

  begin
    Result := Default(TArrowEnd);
    Item := Line.Child(Name);
    if (Item = nil) or (Item.Attribute('type', 'none') = 'none') then Exit;
    Result.Kind := Item.Attribute('type');
    Result.Width := Size('w');
    Result.Length := Size('len');
  end;

begin
  Result := Default(TSlideStroke);
  if (Line = nil) or ((Line.Attributes = nil) and (Line.Child = nil)) then Exit;
  Result.Fill := FillIn(Line, Part, Holder, Default(TSlideFill));
  if Result.Fill.Kind = fkNone then
  begin
    Result.Given := True;
    Exit;
  end;
  if not Result.Fill.IsGiven then
  begin
    if Fallback = NoColor then Exit;
    Result.Fill.Kind := fkSolid;
    Result.Fill.Color := Fallback;
  end;
  Result.Given := True;
  Result.Width := EmuOf(Line, 'w', 12700);
  Result.Dash := AttributeAt(Line, 'a:prstDash', 'val');
  if Result.Dash = 'solid' then
    Result.Dash := '';
  Result.Cap := Line.Attribute('cap');
  Result.Compound := Line.Attribute('cmpd');
  if Result.Compound = 'sng' then
    Result.Compound := '';
  if Line.Child('a:round') <> nil then
    Result.Join := 'round'
  else if Line.Child('a:bevel') <> nil then
    Result.Join := 'bevel'
  else if Line.Child('a:miter') <> nil then
    Result.Join := 'miter';
  Result.Head := EndOf('a:headEnd');
  Result.Tail := EndOf('a:tailEnd');
end;

function TSlideTheme.ShadowIn(Node: TXmlNode; Holder: TSlideColor): TSlideShadow;
var
  Item: TXmlNode;
begin
  Result := Default(TSlideShadow);
  Item := NodeAt(Node, 'a:effectLst/a:outerShdw');
  if Item = nil then
  begin
    Item := NodeAt(Node, 'a:effectLst/a:innerShdw');
    Result.Inner := Item <> nil;
  end;
  if Item = nil then Exit;
  Result.Color := ColorIn(Item, Holder);
  Result.Blur := EmuOf(Item, 'blurRad', 0);
  Result.Distance := EmuOf(Item, 'dist', 0);
  Result.Angle := EmuOf(Item, 'dir', 0) / 60000;
end;

function TSlideTheme.GlowIn(Node: TXmlNode; Holder: TSlideColor): TSlideGlow;
var
  Item: TXmlNode;
begin
  Result := Default(TSlideGlow);
  Item := NodeAt(Node, 'a:effectLst/a:glow');
  Result.Color := ColorIn(Item, Holder);
  Result.Radius := EmuOf(Item, 'rad', 0);
end;

{ A list of the theme holds the fill itself. The readers want what is around it. }
function Around(Node: TXmlNode): TXmlNode;
begin
  Result := TXmlNode.Create;
  Result.Kind := xnElement;
  AddNode(Result.Items, Node);
end;

function TSlideTheme.StyleFill(Number: Integer; Holder: TSlideColor): TSlideFill;
var
  Node: TXmlNode;
begin
  Result := Default(TSlideFill);
  Node := nil;
  if (Number > 1000) and (Number <= 1000 + Length(FBackFills)) then
    Node := FBackFills[Number - 1001]
  else if (Number > 0) and (Number <= Length(FFills)) then
    Node := FFills[Number - 1];
  if Node <> nil then
  begin
    Node := Around(Node);
    try
      Result := FillIn(Node, PartName, Holder, Default(TSlideFill));
    finally
      Node.Free;
    end;
  end;
  if not Result.IsGiven and (Holder <> NoColor) and (Number > 0) then
  begin
    Result.Kind := fkSolid;
    Result.Color := Holder;
  end;
end;

function TSlideTheme.StyleStroke(Number: Integer; Holder: TSlideColor): TSlideStroke;
begin
  Result := Default(TSlideStroke);
  if Number <= 0 then Exit;
  if Number <= Length(FLines) then
    Result := StrokeOf(FLines[Number - 1], PartName, Holder);
  if not Result.Given and (Holder <> NoColor) then
  begin
    Result.Given := True;
    Result.Fill.Kind := fkSolid;
    Result.Fill.Color := Holder;
    Result.Width := 12700;
  end;
end;

function TSlideTheme.StyleEffect(Number: Integer): TXmlNode;
begin
  Result := nil;
  if (Number > 0) and (Number <= Length(FEffects)) then
    Result := FEffects[Number - 1];
end;

function TSlideTheme.StyleWidth(Number: Integer): Double;
begin
  Result := 12700;
  if (Number > 0) and (Number <= Length(FLines)) then
    Result := EmuOf(FLines[Number - 1], 'w', 12700);
end;

procedure TSlideTheme.ReadRunLook(Node: TXmlNode; Holder: TSlideColor; var Look: TSlideTextLook);
var
  Name: string;
begin
  if Node = nil then Exit;
  if (Node.Attributes <> nil) or (Node.Child <> nil) then
    Look.Given := True;
  Look.Size := EmuOf(Node, 'sz', 0) / 100;
  if Node.Has('b') then
    if IsTrue(Node.Attribute('b')) then
      Look.Bold := tsYes
    else
      Look.Bold := tsNo;
  if Node.Has('i') then
    if IsTrue(Node.Attribute('i')) then
      Look.Italic := tsYes
    else
      Look.Italic := tsNo;
  Look.Caps := Node.Attribute('cap');
  Look.Color := ColorIn(Node.Child('a:solidFill'), Holder);
  if NodeAt(Node, 'a:effectLst/a:outerShdw') <> nil then
    Look.Shadow := ShadowIn(Node, Holder);
  Look.Script := ScriptOfLanguage(Node.Attribute('altLang'));
  if Look.Script = '' then
    Look.Script := ScriptOfLanguage(Node.Attribute('lang'));
  Look.Latin := Font(AttributeAt(Node, 'a:latin', 'typeface'), Look.Script);
  Name := AttributeAt(Node, 'a:ea', 'typeface');
  Look.EastAsian := Font(Name, Look.Script);
  if Copy(Name, 1, 1) = '+' then
    Look.EastAsianRef := Name;
  Look.Complex := Font(AttributeAt(Node, 'a:cs', 'typeface'), Look.Script);
end;

function ReadBullet(Theme: TSlideTheme; Node: TXmlNode; const Part: string): TSlideBullet;
var
  Item: TXmlNode;
  Id: string;
begin
  Result := Default(TSlideBullet);
  if Node = nil then Exit;
  if Node.Child('a:buNone') <> nil then
  begin
    Result.Kind := bkNone;
    Exit;
  end;
  if (Node.Child('a:buChar') <> nil) and Node.Child('a:buChar').Has('char') then
  begin
    Result.Kind := bkChar;
    Result.Text := Node.Child('a:buChar').Attribute('char');
  end
  else if Node.Child('a:buAutoNum') <> nil then
  begin
    Item := Node.Child('a:buAutoNum');
    Result.Kind := bkNumber;
    Result.Scheme := Item.Attribute('type');
    Result.StartAt := Round(EnsureRange(EmuOf(Item, 'startAt', 0), 0, 32767));
    if Result.StartAt = 1 then
      Result.StartAt := 0;
  end
  else if Node.Child('a:buBlip') <> nil then
  begin
    Result.Kind := bkPicture;
    Id := AttributeAt(Node, 'a:buBlip/a:blip', 'r:embed');
    if (Id <> '') and Assigned(Theme.FFindPart) then
      Result.Media := Theme.FFindPart(Part, Id);
  end
  else
    Exit;
  Result.Font := AttributeAt(Node, 'a:buFont', 'typeface');
  Result.Color := Theme.ColorIn(Node.Child('a:buClr'));
  Id := AttributeAt(Node, 'a:buSzPct', 'val');
  if Id <> '' then
    Result.Percent := PartOf(Id, 0);
  Result.Points := EmuOf(Node.Child('a:buSzPts'), 'val', 0) / 100;
end;

function AlignOf(const Text: string): TSlideAlign;
begin
  case Text of
    'l': Result := saLeft;
    'ctr': Result := saCenter;
    'r': Result := saRight;
    'just': Result := saJustify;
  else
    Result := saUnset;
  end;
end;

function TSlideTheme.ReadLevel(Node: TXmlNode; const Part: string): TSlideTextLook;
begin
  Result.Clear;
  if (Node = nil) or ((Node.Attributes = nil) and (Node.Child = nil)) then Exit;
  Result.Given := True;
  Result.Align := AlignOf(Node.Attribute('algn'));
  ReadSpacing(Node.Child('a:lnSpc'), Result.LinePoints, Result.LinePercent);
  ReadSpacing(Node.Child('a:spcBef'), Result.BeforePoints, Result.BeforePercent);
  ReadSpacing(Node.Child('a:spcAft'), Result.AfterPoints, Result.AfterPercent);
  Result.Bullet := ReadBullet(Self, Node, Part);
  Result.Left := EmuOf(Node, 'marL', Unset);
  Result.Indent := EmuOf(Node, 'indent', Unset);
  Result.HangingPunct := TriOf(Node, 'hangingPunct');
  Result.LatinBreak := TriOf(Node, 'latinLnBrk');
  Result.EastAsianBreak := TriOf(Node, 'eaLnBrk');
  ReadRunLook(Node.Child('a:defRPr'), NoColor, Result);
end;

function TSlideTheme.ReadStyle(Node: TXmlNode; const Part: string): TSlideStyle;
var
  I: Integer;
begin
  Result.Given := False;
  for I := 0 to 8 do
  begin
    Result.Levels[I] := ReadLevel(NodeAt(Node, 'a:lvl' + IntToStr(I + 1) + 'pPr'), Part);
    if Result.Levels[I].Given then
      Result.Given := True;
  end;
  { nil has no child either, but NodeAt gives nil for it. }
  if Node = nil then
    Result.Given := False;
end;

{ Holders }

function IsTitleKind(const Kind: string): Boolean;
begin
  Result := (Kind = 'title') or (Kind = 'ctrTitle');
end;

function IsBodyKind(const Kind: string): Boolean;
begin
  Result := (Kind = 'body') or (Kind = 'subTitle') or (Kind = 'obj') or (Kind = '');
end;

function IsFunctionKind(const Kind: string): Boolean;
var
  Item: string;
begin
  for Item in FunctionKinds do
    if Item = Kind then
      Exit(True);
  Result := False;
end;

function ReadHolders(Theme: TSlideTheme; Root: TXmlNode; const Part: string): TSlideHolders;
const
  FillNames: array[0..4] of string = ('a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill',
    'a:noFill');
var
  Tree, Item, Ph, Props, Frame, Body: TXmlNode;
  Holder: TSlideHolder;
  Pass: Integer;
  Name, Wanted: string;
begin
  Result := nil;
  Tree := NodeAt(Root, 'p:cSld/p:spTree');
  if Tree = nil then Exit;
  { Shapes count before frames, and frames before pictures. }
  for Pass := 0 to 2 do
  begin
    case Pass of
      0: Wanted := 'p:sp';
      1: Wanted := 'p:graphicFrame';
    else
      Wanted := 'p:pic';
    end;
    for Item in Tree.Items do
    begin
      if Item.Name <> Wanted then Continue;
      Ph := nil;
      case Pass of
        0: Ph := NodeAt(Item, 'p:nvSpPr/p:nvPr/p:ph');
        1: Ph := NodeAt(Item, 'p:nvGraphicFramePr/p:nvPr/p:ph');
        2: Ph := NodeAt(Item, 'p:nvPicPr/p:nvPr/p:ph');
      end;
      if Ph = nil then Continue;
      Holder := Default(TSlideHolder);
      Holder.Kind := Ph.Attribute('type', 'body');
      Holder.Index := Ph.Attribute('idx');
      Props := Item.Child('p:spPr');
      if Pass = 1 then
        Frame := Item.Child('p:xfrm')
      else
        Frame := NodeAt(Props, 'a:xfrm');
      if (Frame <> nil) and ((Frame.Child('a:off') <> nil) or (Frame.Child('a:ext') <> nil)) then
      begin
        Holder.HasFrame := True;
        Holder.X := EmuOf(Frame.Child('a:off'), 'x', 0);
        Holder.Y := EmuOf(Frame.Child('a:off'), 'y', 0);
        Holder.Width := EmuOf(Frame.Child('a:ext'), 'cx', 0);
        Holder.Height := EmuOf(Frame.Child('a:ext'), 'cy', 0);
        Holder.Rotation := EmuOf(Frame, 'rot', 0);
        Holder.FlipH := IsTrue(Frame.Attribute('flipH'));
        Holder.FlipV := IsTrue(Frame.Attribute('flipV'));
      end;
      Holder.Style := Theme.ReadStyle(NodeAt(Item, 'p:txBody/a:lstStyle'), Part);
      Body := NodeAt(Item, 'p:txBody/a:bodyPr');
      Name := AttributeAt(Body, '', 'anchor');
      if (Name = 't') or (Name = 'ctr') or (Name = 'b') then
        Holder.Anchor := Name;
      if (Body <> nil) and Body.Has('anchorCtr') then
        if IsTrue(Body.Attribute('anchorCtr')) then
          Holder.AnchorCenter := tsYes
        else
          Holder.AnchorCenter := tsNo;
      Holder.Insets.Left := EmuOf(Body, 'lIns', Unset);
      Holder.Insets.Top := EmuOf(Body, 'tIns', Unset);
      Holder.Insets.Right := EmuOf(Body, 'rIns', Unset);
      Holder.Insets.Bottom := EmuOf(Body, 'bIns', Unset);
      for Name in FillNames do
        if (Props <> nil) and (Props.Child(Name) <> nil) then
          Holder.FillNode := Props;
      Holder.Preset := AttributeAt(Props, 'a:prstGeom', 'prst');
      if Holder.Preset = 'rect' then
        Holder.Preset := '';
      if Holder.Preset <> '' then
        Holder.Adjusts := ReadAdjusts(NodeAt(Props, 'a:prstGeom/a:avLst'));
      Holder.IsGiven := Holder.HasFrame or Holder.Style.Given or (Holder.Anchor <> '') or
        (Holder.AnchorCenter <> tsUnset) or (Holder.Insets.Left <> Unset) or
        (Holder.Insets.Top <> Unset) or (Holder.Insets.Right <> Unset) or
        (Holder.Insets.Bottom <> Unset) or (Holder.FillNode <> nil) or (Holder.Preset <> '');
      SetLength(Result, Length(Result) + 1);
      Result[High(Result)] := Holder;
    end;
  end;
end;

function FindHolder(const Holders: TSlideHolders; const Kind, Index: string;
  Topic: THolderTopic): Integer;
type
  TRule = (ruExact, ruIndex, ruKind, ruTitle, ruBody);
var
  Wanted: string;

  function Carries(const Holder: TSlideHolder): Boolean;
  begin
    case Topic of
      htFrame: Result := Holder.HasFrame;
      htStyle: Result := Holder.Style.Given;
      htAnchor: Result := Holder.Anchor <> '';
      htAnchorCenter: Result := Holder.AnchorCenter <> tsUnset;
      htInsets: Result := (Holder.Insets.Left <> Unset) or (Holder.Insets.Top <> Unset) or
        (Holder.Insets.Right <> Unset) or (Holder.Insets.Bottom <> Unset);
    else
      Result := Holder.IsGiven;
    end;
  end;

  function Search(Rule: TRule; Any: Boolean = False): Integer;
  var
    I: Integer;
    Fits: Boolean;
  begin
    for I := 0 to High(Holders) do
      if Any or Carries(Holders[I]) then
      begin
        case Rule of
          ruExact: Fits := (Holders[I].Kind = Wanted) and (Holders[I].Index = Index);
          ruIndex: Fits := (Holders[I].Index = Index) and
            ((Topic = htLook) or not IsFunctionKind(Holders[I].Kind));
          ruKind: Fits := Holders[I].Kind = Wanted;
          ruTitle: Fits := IsTitleKind(Wanted) and IsTitleKind(Holders[I].Kind);
        else
          Fits := IsBodyKind(Wanted) and IsBodyKind(Holders[I].Kind);
        end;
        if Fits then
          Exit(I);
      end;
    Result := -1;
  end;

begin
  Wanted := Kind;
  if Wanted = '' then
    Wanted := 'body';
  if (Topic = htStyle) and (Index <> '') then
  begin
    { The holder that this one belongs to decides, even when it says nothing about text. }
    Result := Search(ruExact, True);
    if Result < 0 then
      Result := Search(ruIndex, True);
    if Result >= 0 then
    begin
      if not Holders[Result].Style.Given then
        Result := -1;
      Exit;
    end;
  end;
  Result := Search(ruExact);
  if Result >= 0 then Exit;
  if Topic in [htAnchor, htAnchorCenter, htInsets] then
  begin
    { Numbers of masters are used again for other kinds, so they do not count here. }
    if (Index <> '') then
    begin
      Result := Search(ruExact, True);
      if (Result >= 0) and Holders[Result].IsGiven then
        Exit(-1);
    end;
  end
  else if Index <> '' then
  begin
    Result := Search(ruIndex);
    if Result >= 0 then Exit;
  end;
  Result := Search(ruKind);
  if Result < 0 then
    Result := Search(ruTitle);
  if Result < 0 then
    Result := Search(ruBody);
end;

initialization
  PlainNumbers := DefaultFormatSettings;
  PlainNumbers.DecimalSeparator := '.';
end.
