{ The styles of a workbook: xl/styles.xml, read for the screen and extended for edits.

  An entry that is there is never changed. A cell that gets another look gets a new entry
  that comes from its old one, so what this program does not know stays in the file. The
  new entries are those of xlsx-styles.ts of the original engine, letter by letter. }
unit Office.Sheet.Styles;

{$mode delphi}{$H+}

interface

uses
  SysUtils;

type
  ESheetStyles = class(Exception);

  TSheetColorKind = (ckNone, ckRgb, ckTheme);
  TSheetColor = record
    Kind: TSheetColorKind;
    { $RRGGBB }
    Rgb: LongWord;
    Theme: Integer;
    Tint: Double;
  end;

  TSheetEdge = (seLeft, seRight, seTop, seBottom, seDiagonal);
  TSheetLine = record
    { thin, medium, dashed and so on. Empty for no line. }
    Style: string;
    Color: TSheetColor;
  end;

  TStyleField = (sfBold, sfItalic, sfUnderline, sfDoubleUnderline, sfStrike, sfFontName,
    sfFontSize, sfFontColor, sfFill, sfNumberFormat, sfHorizontal, sfVertical, sfWrap,
    sfRotation, sfIndent, sfLeft, sfRight, sfTop, sfBottom);
  TStyleFields = set of TStyleField;

  { What an edit changes. Only the fields in Fields count. }
  TStyleChange = record
    Fields: TStyleFields;
    Bold, Italic, Underline, DoubleUnderline, Strike, Wrap: Boolean;
    FontName, NumberFormat, Horizontal, Vertical: string;
    FontSize: Double;
    { ckNone takes the color away }
    FontColor, Fill: TSheetColor;
    Rotation, Indent: Integer;
    Lines: array[seLeft..seBottom] of TSheetLine;
    procedure Clear;
    { This change with the other one on top of it }
    procedure Merge(const Other: TStyleChange);
  end;

  { How a cell looks }
  TCellLook = record
    FontName: string;
    FontSize: Double;
    Bold, Italic, Underline, DoubleUnderline, Strike, Wrap, Shrink: Boolean;
    { -1 below the line, 1 above it }
    Raised: Integer;
    { ckNone for the color of the program }
    FontColor, Fill: TSheetColor;
    { Anything but solid is shown as a mixture of the two colors }
    Pattern: string;
    PatternBack: TSheetColor;
    NumberFormat: string;
    { Empty for what the kind of the value asks for }
    Horizontal: string;
    { top, center or bottom }
    Vertical: string;
    { 0 to 90 to the left, 91 to 180 to the right, 255 for letters below each other }
    Rotation, Indent: Integer;
    Lines: array[TSheetEdge] of TSheetLine;
    DiagonalUp, DiagonalDown: Boolean;
    Locked: Boolean;
  end;

  TTextArray = array of string;

  { The differences that conditional formats bring }
  TLookChange = record
    HasBold, Bold, HasItalic, Italic, Underline, Strike: Boolean;
    FontColor, Fill: TSheetColor;
    NumberFormat: string;
  end;

  TStylesheet = class
  private
    FSource: string;
    FNumFmts, FFonts, FFills, FBorders, FXfs, FDxfs: TTextArray;
    FHadBorders: Boolean;
    FCounts: array[0..4] of Integer;
    FNextFormat: Integer;
    FLooks: array of TCellLook;
    FLookReady: array of Boolean;
    FTheme: array[0..11] of LongWord;
    FMajorFont, FMinorFont: string;
    FIndexed: array of LongWord;
    FCacheKeys: TTextArray;
    FCacheValues: array of Integer;
    function GetCount: Integer;
    function GetChanged: Boolean;
    function Intern(var List: TTextArray; const Entry: string): Integer;
    function InternFormat(const Pattern: string): Integer;
    function ReadLook(Index: Integer): TCellLook;
    function ReadColor(const Tag: string): TSheetColor;
    function FormatOfId(Id: Integer): string;
  public
    { ThemeXml may be empty }
    constructor Create(const StylesXml, ThemeXml: string);
    { The number of a style that is the old one with the change }
    function Resolve(Base: Integer; const Change: TStyleChange): Integer;
    function Look(Index: Integer): TCellLook;
    function RgbOf(const Color: TSheetColor; Default: LongWord): LongWord;
    { The color of a tag such as <color rgb=""/> or <tabColor theme=""/> }
    function ColorOfTag(const Tag: string): TSheetColor;
    function Difference(Index: Integer): TLookChange;
    function Serialize: string;
    property Count: Integer read GetCount;
    property Changed: Boolean read GetChanged;
    { The colors of the theme, in the order of the file format }
    function ThemeColor(Index: Integer): LongWord;
  end;

function RgbColor(Rgb: LongWord): TSheetColor;
function ThemeSheetColor(Theme: Integer; Tint: Double): TSheetColor;
function NoSheetColor: TSheetColor;
function SameColor(const A, B: TSheetColor): Boolean;
function TintColor(Rgb: LongWord; Tint: Double): LongWord;
function SheetLine(const Style: string; const Color: TSheetColor): TSheetLine;
{ The styles of a workbook that has none }
function DefaultStylesXml: string;
{ -1 when the pattern has no number of its own }
function BuiltinFormatId(const Pattern: string): Integer;

implementation

uses
  Math, Office.Sheet.Xml, Office.Sheet.NumberFormat, Office.Numbers;

const
  OfficeTheme: array[0..11] of LongWord = ($FFFFFF, $000000, $E7E6E6, $44546A, $4472C4,
    $ED7D31, $A5A5A5, $FFC000, $5B9BD5, $70AD47, $0563C1, $954F72);
  ThemeSlots: array[0..11] of string = ('lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2',
    'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink');
  { Colors that old files name by number }
  IndexedColors: array[0..65] of LongWord = ($000000, $FFFFFF, $FF0000, $00FF00, $0000FF,
    $FFFF00, $FF00FF, $00FFFF, $000000, $FFFFFF, $FF0000, $00FF00, $0000FF, $FFFF00, $FF00FF,
    $00FFFF, $800000, $008000, $000080, $808000, $800080, $008080, $C0C0C0, $808080, $9999FF,
    $993366, $FFFFCC, $CCFFFF, $660066, $FF8080, $0066CC, $CCCCFF, $000080, $FF00FF, $FFFF00,
    $00FFFF, $800080, $800000, $008080, $0000FF, $00CCFF, $CCFFFF, $CCFFCC, $FFFF99, $99CCFF,
    $FF99CC, $CC99FF, $FFCC99, $3366FF, $33CCCC, $99CC00, $FFCC00, $FF9900, $FF6600, $666699,
    $969696, $003366, $339966, $003300, $333300, $993300, $993366, $333399, $333333, $000000,
    $FFFFFF);
  LineNames: array[seLeft..seDiagonal] of string = ('left', 'right', 'top', 'bottom',
    'diagonal');
  LineFields: array[seLeft..seBottom] of TStyleField = (sfLeft, sfRight, sfTop, sfBottom);

function RgbColor(Rgb: LongWord): TSheetColor;
begin
  Result.Kind := ckRgb;
  Result.Rgb := Rgb;
  Result.Theme := 0;
  Result.Tint := 0;
end;

function ThemeSheetColor(Theme: Integer; Tint: Double): TSheetColor;
begin
  Result.Kind := ckTheme;
  Result.Rgb := 0;
  Result.Theme := Theme;
  Result.Tint := Tint;
end;

function NoSheetColor: TSheetColor;
begin
  Result.Kind := ckNone;
  Result.Rgb := 0;
  Result.Theme := 0;
  Result.Tint := 0;
end;

function SameColor(const A, B: TSheetColor): Boolean;
begin
  Result := (A.Kind = B.Kind) and (A.Rgb = B.Rgb) and (A.Theme = B.Theme) and
    (A.Tint = B.Tint);
end;

function SheetLine(const Style: string; const Color: TSheetColor): TSheetLine;
begin
  Result.Style := Style;
  Result.Color := Color;
end;

{ Lighter towards white or darker towards black, as Excel works it out }
function TintColor(Rgb: LongWord; Tint: Double): LongWord;
var
  R, G, B, High, Low, L, S, H, D: Double;

  function Channel(T: Double): LongWord;
  var
    P, Q, V: Double;
  begin
    if L < 0.5 then
      Q := L * (1 + S)
    else
      Q := L + S - L * S;
    P := 2 * L - Q;
    if T < 0 then
      T := T + 1;
    if T > 1 then
      T := T - 1;
    if T < 1 / 6 then
      V := P + (Q - P) * 6 * T
    else if T < 1 / 2 then
      V := Q
    else if T < 2 / 3 then
      V := P + (Q - P) * (2 / 3 - T) * 6
    else
      V := P;
    Result := Min(255, Floor(V * 255 + 1E-9));
  end;

begin
  if Tint = 0 then
    Exit(Rgb);
  R := ((Rgb shr 16) and $FF) / 255;
  G := ((Rgb shr 8) and $FF) / 255;
  B := (Rgb and $FF) / 255;
  High := Max(R, Max(G, B));
  Low := Min(R, Min(G, B));
  L := (High + Low) / 2;
  H := 0;
  S := 0;
  if High <> Low then
  begin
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
  if Tint < 0 then
    L := L * (1 + Tint)
  else
    L := L * (1 - Tint) + Tint;
  L := Max(0, Min(1, L));
  Result := (Channel(H + 1 / 3) shl 16) or (Channel(H) shl 8) or Channel(H - 1 / 3);
end;

{ TStyleChange }

procedure TStyleChange.Clear;
begin
  Self := Default(TStyleChange);
end;

procedure TStyleChange.Merge(const Other: TStyleChange);
var
  Edge: TSheetEdge;
begin
  if sfBold in Other.Fields then
    Bold := Other.Bold;
  if sfItalic in Other.Fields then
    Italic := Other.Italic;
  if sfUnderline in Other.Fields then
    Underline := Other.Underline;
  if sfDoubleUnderline in Other.Fields then
    DoubleUnderline := Other.DoubleUnderline;
  if sfStrike in Other.Fields then
    Strike := Other.Strike;
  if sfFontName in Other.Fields then
    FontName := Other.FontName;
  if sfFontSize in Other.Fields then
    FontSize := Other.FontSize;
  if sfFontColor in Other.Fields then
    FontColor := Other.FontColor;
  if sfFill in Other.Fields then
    Fill := Other.Fill;
  if sfNumberFormat in Other.Fields then
    NumberFormat := Other.NumberFormat;
  if sfHorizontal in Other.Fields then
    Horizontal := Other.Horizontal;
  if sfVertical in Other.Fields then
    Vertical := Other.Vertical;
  if sfWrap in Other.Fields then
    Wrap := Other.Wrap;
  if sfRotation in Other.Fields then
    Rotation := Other.Rotation;
  if sfIndent in Other.Fields then
    Indent := Other.Indent;
  for Edge := seLeft to seBottom do
    if LineFields[Edge] in Other.Fields then
      Lines[Edge] := Other.Lines[Edge];
  Fields := Fields + Other.Fields;
end;

{ Reading entries }

{ mc:AlternateContent stands for the entry in its Fallback, or in its first Choice }
function EntryOf(const Slot, Name: string): string;
var
  Part, Entry: TElement;
begin
  Result := Slot;
  if Pos('AlternateContent', Copy(Slot, 1, 40)) = 0 then
    Exit;
  if not FindElement(Slot, 'mc:Fallback', 1, Part) and
    not FindElement(Slot, 'mc:Choice', 1, Part) then
    raise ESheetStyles.Create('이 파일의 서식 목록에 읽을 수 없는 항목이 있습니다.');
  if not FindElement(ElementInner(Slot, Part), Name, 1, Entry) then
    raise ESheetStyles.Create('이 파일의 서식 목록에 읽을 수 없는 항목이 있습니다.');
  Result := ElementText(ElementInner(Slot, Part), Entry);
end;

{ The entries of a section as they are written }
function ReadSlots(const Xml, Section, Name: string; out Slots: TTextArray): Boolean;
var
  List: TElement;
  Inner, Tag: string;
  Reader: TTagReader;
  Start: Integer;
begin
  Slots := nil;
  Result := FindElement(Xml, Section, 1, List);
  if not Result or List.Empty then
    Exit;
  Inner := ElementInner(Xml, List);
  Reader.Init(Inner);
  while Reader.Next do
  begin
    if Reader.Kind = tkClose then
      Break;
    Start := Reader.Start;
    Tag := Reader.Name;
    Reader.Skip;
    if (Tag <> Name) and (Tag <> 'AlternateContent') then
      Continue;
    SetLength(Slots, Length(Slots) + 1);
    Slots[High(Slots)] := Copy(Inner, Start, Reader.Finish - Start);
  end;
end;

function ReplaceSection(const Xml, Section: string; const Entries: TTextArray): string;
var
  List: TElement;
  Tag: string;
  Output: TTextOut;
  I: Integer;
begin
  if not FindElement(Xml, Section, 1, List) then
    Exit(Xml);
  Tag := ElementTag(Xml, List);
  if List.Empty then
    Tag := TrimRight(Copy(Tag, 1, Length(Tag) - 2)) + '>';
  Tag := SetTagAttribute(Tag, 'count', IntToStr(Length(Entries)));
  Output.Init(Length(Xml) + 1024);
  Output.AddPart(Xml, 1, List.Start - 1);
  Output.Add(Tag);
  for I := 0 to High(Entries) do
    Output.Add(Entries[I]);
  Output.Add('</' + Section + '>');
  Output.AddPart(Xml, List.Finish, Length(Xml) - List.Finish + 1);
  Result := Output.Text;
end;

function ChildTag(const Xml, Name: string; out Tag: string): Boolean;
var
  Element: TElement;
begin
  Result := FindElement(Xml, Name, 1, Element);
  Tag := '';
  if Result then
    Tag := ElementTag(Xml, Element);
end;

function ChildText(const Xml, Name: string): string;
var
  Element: TElement;
begin
  Result := '';
  if FindElement(Xml, Name, 1, Element) then
    Result := ElementText(Xml, Element);
end;

function FloatOf(const Text: string; Default: Double): Double;
var
  Code: Integer;
begin
  Val(Text, Result, Code);
  if Code <> 0 then
    Result := Default;
end;

{ <b/> and <b val="1"/> are on, <b val="0"/> is off }
function SwitchOf(const Xml, Name: string): Boolean;
var
  Tag, Value: string;
begin
  Result := ChildTag(Xml, Name, Tag);
  if Result and TagAttribute(Tag, 'val', Value) then
    Result := (Value <> '0') and not SameText(Value, 'false');
end;

{ TStylesheet }

constructor TStylesheet.Create(const StylesXml, ThemeXml: string);
var
  I, Value: Integer;
  Part, Entry: TElement;
  Inner, Tag, Text: string;
  Slots: TTextArray;
begin
  inherited Create;
  FSource := StylesXml;
  ReadSlots(FSource, 'numFmts', 'numFmt', FNumFmts);
  if not ReadSlots(FSource, 'fonts', 'font', FFonts) or
    not ReadSlots(FSource, 'fills', 'fill', FFills) or
    not ReadSlots(FSource, 'cellXfs', 'xf', FXfs) or (Length(FFonts) = 0) or
    (Length(FXfs) = 0) then
    raise ESheetStyles.Create('이 파일의 서식 목록에 글꼴, 채우기 또는 셀 서식이 없습니다.');
  FHadBorders := ReadSlots(FSource, 'borders', 'border', FBorders);
  if Length(FBorders) = 0 then
  begin
    SetLength(FBorders, 1);
    FBorders[0] := '<border/>';
  end;
  ReadSlots(FSource, 'dxfs', 'dxf', FDxfs);
  FCounts[0] := Length(FNumFmts);
  FCounts[1] := Length(FFonts);
  FCounts[2] := Length(FFills);
  FCounts[3] := Length(FBorders);
  FCounts[4] := Length(FXfs);
  FNextFormat := 164;
  for I := 0 to High(FNumFmts) do
  begin
    Value := StrToIntDef(TagAttribute(EntryOf(FNumFmts[I], 'numFmt'), 'numFmtId'), 0);
    FNextFormat := Max(FNextFormat, Value + 1);
  end;
  for I := 0 to 11 do
  begin
    FTheme[I] := OfficeTheme[I];
    if FindElement(ThemeXml, 'a:' + ThemeSlots[I], 1, Part) then
    begin
      Inner := ElementInner(ThemeXml, Part);
      if ChildTag(Inner, 'a:srgbClr', Tag) then
        Text := TagAttribute(Tag, 'val')
      else if ChildTag(Inner, 'a:sysClr', Tag) then
        Text := TagAttribute(Tag, 'lastClr')
      else
        Text := '';
      if Length(Text) = 6 then
        FTheme[I] := StrToIntDef('$' + Text, FTheme[I]);
    end;
  end;
  if FindElement(ThemeXml, 'a:majorFont', 1, Part) then
    if ChildTag(ElementInner(ThemeXml, Part), 'a:latin', Tag) then
      FMajorFont := DecodeXml(TagAttribute(Tag, 'typeface'));
  if FindElement(ThemeXml, 'a:minorFont', 1, Part) then
    if ChildTag(ElementInner(ThemeXml, Part), 'a:latin', Tag) then
      FMinorFont := DecodeXml(TagAttribute(Tag, 'typeface'));
  SetLength(FIndexed, Length(IndexedColors));
  for I := 0 to High(IndexedColors) do
    FIndexed[I] := IndexedColors[I];
  if FindElement(FSource, 'indexedColors', 1, Entry) then
  begin
    ReadSlots(FSource, 'indexedColors', 'rgbColor', Slots);
    for I := 0 to Min(High(Slots), 63) do
      FIndexed[I] := StrToIntDef('$' + Copy(TagAttribute(Slots[I], 'rgb'), 3, 6), FIndexed[I]);
  end;
end;

function TStylesheet.GetCount: Integer;
begin
  Result := Length(FXfs);
end;

function TStylesheet.GetChanged: Boolean;
begin
  Result := (Length(FNumFmts) <> FCounts[0]) or (Length(FFonts) <> FCounts[1]) or
    (Length(FFills) <> FCounts[2]) or (Length(FBorders) <> FCounts[3]) or
    (Length(FXfs) <> FCounts[4]);
end;

function TStylesheet.Intern(var List: TTextArray; const Entry: string): Integer;
begin
  for Result := 0 to High(List) do
    if List[Result] = Entry then
      Exit;
  Result := Length(List);
  SetLength(List, Result + 1);
  List[Result] := Entry;
end;

{ Colors }

function TStylesheet.ReadColor(const Tag: string): TSheetColor;
var
  Value: string;
  Index: Integer;
begin
  Result := NoSheetColor;
  if TagAttribute(Tag, 'rgb', Value) then
  begin
    if Length(Value) = 8 then
      Delete(Value, 1, 2);
    Index := StrToIntDef('$' + Value, -1);
    if Index >= 0 then
      Result := RgbColor(Index);
  end
  else if TagAttribute(Tag, 'theme', Value) then
    Result := ThemeSheetColor(StrToIntDef(Value, 0), FloatOf(TagAttribute(Tag, 'tint'), 0))
  else if TagAttribute(Tag, 'indexed', Value) then
  begin
    Index := StrToIntDef(Value, -1);
    { 64 and 65 are the colors of the system }
    if (Index >= 0) and (Index < 64) then
      Result := RgbColor(FIndexed[Index]);
  end;
end;

function TStylesheet.ColorOfTag(const Tag: string): TSheetColor;
begin
  Result := ReadColor(Tag);
end;

function TStylesheet.ThemeColor(Index: Integer): LongWord;
begin
  if (Index < 0) or (Index > 11) then
    Exit(0);
  Result := FTheme[Index];
end;

function TStylesheet.RgbOf(const Color: TSheetColor; Default: LongWord): LongWord;
begin
  case Color.Kind of
    ckRgb: Result := Color.Rgb;
    ckTheme: Result := TintColor(ThemeColor(Color.Theme), Color.Tint);
  else
    Result := Default;
  end;
end;

{ Number formats }

function BuiltinFormat(Id: Integer): string;
begin
  case Id of
    0: Result := GeneralFormat;
    1, 59: Result := '0';
    2, 60: Result := '0.00';
    3, 61: Result := '#,##0';
    4, 62: Result := '#,##0.00';
    5: Result := '"$"#,##0_);("$"#,##0)';
    6: Result := '"$"#,##0_);[Red]("$"#,##0)';
    7: Result := '"$"#,##0.00_);("$"#,##0.00)';
    8: Result := '"$"#,##0.00_);[Red]("$"#,##0.00)';
    9, 67: Result := '0%';
    10, 68: Result := '0.00%';
    11: Result := '0.00E+00';
    12, 69: Result := '# ?/?';
    13, 70: Result := '# ??/??';
    14: Result := ShortDateFormat;
    15: Result := 'd-mmm-yy';
    16: Result := 'd-mmm';
    17: Result := 'mmm-yy';
    18: Result := 'h:mm AM/PM';
    19: Result := 'h:mm:ss AM/PM';
    20: Result := 'hh:mm';
    21: Result := 'hh:mm:ss';
    22: Result := ShortDateFormat + ' hh:mm';
    27, 36, 50, 57: Result := 'yyyy"年" mm"月" dd"日"';
    28, 29, 51, 54, 58: Result := 'mm-dd';
    30: Result := 'mm-dd-yy';
    31: Result := 'yyyy"년" mm"월" dd"일"';
    32: Result := 'h"시" mm"분"';
    33: Result := 'h"시" mm"분" ss"초"';
    34, 35, 52, 53: Result := 'yyyy-mm-dd';
    55, 56: Result := 'yyyy/m/d';
    37: Result := '#,##0 ;(#,##0)';
    38: Result := '#,##0 ;[Red](#,##0)';
    39: Result := '#,##0.00;(#,##0.00)';
    40: Result := '#,##0.00;[Red](#,##0.00)';
    41: Result := '_(* #,##0_);_(* \(#,##0\);_(* "-"_);_(@_)';
    42: Result := '_("$"* #,##0_);_("$"* \(#,##0\);_("$"* "-"_);_(@_)';
    43: Result := '_(* #,##0.00_);_(* \(#,##0.00\);_(* "-"??_);_(@_)';
    44: Result := '_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)';
    45: Result := 'mm:ss';
    46: Result := '[h]:mm:ss';
    47: Result := 'mm:ss.0';
    48: Result := '##0.0E+0';
    49: Result := '@';
    71: Result := 'd/m/yyyy';
    72: Result := 'd-mmm-yy';
    73: Result := 'd-mmm';
    74: Result := 'mmm-yy';
    75: Result := 'h:mm';
    76: Result := 'h:mm:ss';
    77: Result := 'd/m/yyyy h:mm';
    78: Result := 'mm:ss';
    79: Result := '[h]:mm:ss';
    80: Result := 'mm:ss.0';
    81: Result := 'd/m/bb';
  else
    Result := GeneralFormat;
  end;
end;

function BuiltinFormatId(const Pattern: string): Integer;
const
  Known: array[0..10] of Integer = (0, 1, 2, 3, 4, 9, 10, 11, 49, 14, 22);
var
  I: Integer;
begin
  for I := 0 to High(Known) do
    if BuiltinFormat(Known[I]) = Pattern then
      Exit(Known[I]);
  Result := -1;
end;

function TStylesheet.FormatOfId(Id: Integer): string;
var
  I: Integer;
  Entry: string;
begin
  for I := 0 to High(FNumFmts) do
  begin
    Entry := EntryOf(FNumFmts[I], 'numFmt');
    if StrToIntDef(TagAttribute(Entry, 'numFmtId'), -1) = Id then
    begin
      Result := DecodeXml(TagAttribute(Entry, 'formatCode'));
      { The date of the system is the same in every language, but its text is not }
      if (Id <> 14) and (Id <> 22) then
        Exit;
    end;
  end;
  Result := BuiltinFormat(Id);
end;

function EscapeFormat(const Pattern: string): string;
begin
  Result := StringReplace(EscapeXmlAttribute(Pattern), '''', '&apos;', [rfReplaceAll]);
end;

function TStylesheet.InternFormat(const Pattern: string): Integer;
var
  I: Integer;
  Entry: string;
begin
  Result := BuiltinFormatId(Pattern);
  if Result >= 0 then
    Exit;
  for I := 0 to High(FNumFmts) do
  begin
    Entry := EntryOf(FNumFmts[I], 'numFmt');
    if DecodeXml(TagAttribute(Entry, 'formatCode')) = Pattern then
      Exit(StrToIntDef(TagAttribute(Entry, 'numFmtId'), 0));
  end;
  Result := FNextFormat;
  Inc(FNextFormat);
  Intern(FNumFmts, '<numFmt numFmtId="' + IntToStr(Result) + '" formatCode="' +
    EscapeFormat(Pattern) + '"/>');
end;

{ New entries }

function ColorAttributes(const Color: TSheetColor): string;
begin
  if Color.Kind = ckRgb then
    Exit('rgb="FF' + IntToHex(Color.Rgb, 6) + '"');
  Result := 'theme="' + IntToStr(Color.Theme) + '"';
  if Color.Tint <> 0 then
    Result := Result + ' tint="' + DoubleToJsonText(Color.Tint) + '"';
end;

function BuildFont(const Base: string; const Change: TStyleChange): string;
var
  Element: TElement;
  Inner, Added: string;

  procedure Put(const Name, Text: string);
  var
    Old: TElement;
  begin
    while FindElement(Inner, Name, 1, Old) do
      Inner := Splice(Inner, Old.Start, Old.Finish, '');
    Added := Added + Text;
  end;

  function OnOff(On: Boolean; const Text: string): string;
  begin
    Result := '';
    if On then
      Result := Text;
  end;

begin
  Inner := '';
  Added := '';
  if FindElement(Base, 'font', 1, Element) and not Element.Empty then
    Inner := ElementInner(Base, Element);
  if sfBold in Change.Fields then
    Put('b', OnOff(Change.Bold, '<b/>'));
  if sfItalic in Change.Fields then
    Put('i', OnOff(Change.Italic, '<i/>'));
  if (sfDoubleUnderline in Change.Fields) and Change.DoubleUnderline then
    Put('u', '<u val="double"/>')
  else if sfUnderline in Change.Fields then
    Put('u', OnOff(Change.Underline, '<u/>'))
  else if sfDoubleUnderline in Change.Fields then
    Put('u', '');
  if sfStrike in Change.Fields then
    Put('strike', OnOff(Change.Strike, '<strike/>'));
  if sfFontSize in Change.Fields then
    Put('sz', '<sz val="' + DoubleToJsonText(Change.FontSize) + '"/>');
  if sfFontColor in Change.Fields then
    Put('color', OnOff(Change.FontColor.Kind <> ckNone, '<color ' +
      ColorAttributes(Change.FontColor) + '/>'));
  if sfFontName in Change.Fields then
  begin
    Put('name', '<name val="' + EscapeFormat(Change.FontName) + '"/>');
    { With a scheme the font of the theme would win over the name }
    Put('scheme', '');
  end;
  Result := Added + Inner;
  if Result = '' then
    Result := '<font/>'
  else
    Result := '<font>' + Result + '</font>';
end;

function BuildBorder(const Base: string; const Change: TStyleChange): string;
var
  Element: TElement;
  Inner, Attributes, Content: string;
  Edge: TSheetEdge;
begin
  Inner := '';
  Attributes := '';
  if FindElement(Base, 'border', 1, Element) then
  begin
    Attributes := ElementTag(Base, Element);
    Attributes := Copy(Attributes, 8, Length(Attributes) - 8);
    if Element.Empty then
      Attributes := Copy(Attributes, 1, Length(Attributes) - 1)
    else
      Inner := ElementInner(Base, Element);
  end;
  Content := '';
  for Edge := seLeft to seBottom do
    if not (LineFields[Edge] in Change.Fields) then
      Content := Content + ChildText(Inner, LineNames[Edge])
    else if Change.Lines[Edge].Style = '' then
      Content := Content + '<' + LineNames[Edge] + '/>'
    else if Change.Lines[Edge].Color.Kind = ckNone then
      Content := Content + '<' + LineNames[Edge] + ' style="' + Change.Lines[Edge].Style + '"/>'
    else
      Content := Content + '<' + LineNames[Edge] + ' style="' + Change.Lines[Edge].Style +
        '"><color ' + ColorAttributes(Change.Lines[Edge].Color) + '/></' + LineNames[Edge] + '>';
  Content := Content + ChildText(Inner, 'diagonal') + ChildText(Inner, 'vertical') +
    ChildText(Inner, 'horizontal');
  if (Content = '') and (Trim(Attributes) = '') then
    Result := '<border/>'
  else
    Result := '<border' + Attributes + '>' + Content + '</border>';
end;

function BuildAlignment(const Base: string; const Change: TStyleChange): string;
const
  Carried: array[0..3] of string = ('relativeIndent', 'justifyLastLine', 'shrinkToFit',
    'readingOrder');
var
  Tag, Value, Horizontal, Vertical, Rotation, Indent: string;
  Wrap, Plain: Boolean;
  Reader: TTagReader;
  I: Integer;
begin
  ChildTag(Base, 'alignment', Tag);
  Horizontal := TagAttribute(Tag, 'horizontal');
  Vertical := TagAttribute(Tag, 'vertical');
  Rotation := TagAttribute(Tag, 'textRotation');
  Indent := TagAttribute(Tag, 'indent');
  Wrap := TagAttribute(Tag, 'wrapText') = '1';
  if sfHorizontal in Change.Fields then
    Horizontal := Change.Horizontal;
  if sfVertical in Change.Fields then
    Vertical := Change.Vertical;
  if sfWrap in Change.Fields then
    Wrap := Change.Wrap;
  if sfRotation in Change.Fields then
  begin
    Rotation := '';
    if Change.Rotation <> 0 then
      Rotation := IntToStr(Change.Rotation);
  end;
  if sfIndent in Change.Fields then
  begin
    Indent := '';
    if Change.Indent <> 0 then
      Indent := IntToStr(Change.Indent);
  end;
  Result := '';
  if Horizontal <> '' then
    Result := Result + ' horizontal="' + Horizontal + '"';
  if Vertical <> '' then
    Result := Result + ' vertical="' + Vertical + '"';
  if Wrap then
    Result := Result + ' wrapText="1"';
  if Rotation <> '' then
    Result := Result + ' textRotation="' + Rotation + '"';
  if Indent <> '' then
    Result := Result + ' indent="' + Indent + '"';
  { An extension could hold an alignment of its own, so only plain entries are trusted }
  Plain := True;
  Reader.Init(Base);
  while Reader.Next do
    Plain := Plain and ((Reader.Name = 'xf') or (Reader.Name = 'alignment') or
      (Reader.Name = 'protection'));
  Value := TagAttribute(Copy(Base, 1, Pos('>', Base)), 'applyAlignment');
  if Plain and ((Result <> '') or (Value = '1') or (Value = 'true')) then
    for I := 0 to High(Carried) do
      if TagAttribute(Tag, Carried[I], Value) then
        Result := Result + ' ' + Carried[I] + '="' + Value + '"';
  if Result <> '' then
    Result := '<alignment' + Result + '/>';
end;

function BuildProtection(const Base: string): string;
var
  Tag: string;
begin
  Result := '';
  if not ChildTag(Base, 'protection', Tag) then
    Exit;
  if TagAttribute(Tag, 'locked') = '0' then
    Result := Result + ' locked="0"';
  if TagAttribute(Tag, 'hidden') = '1' then
    Result := Result + ' hidden="1"';
  if Result <> '' then
    Result := '<protection' + Result + '/>';
end;

{ A text that is the same for the same change }
function KeyOf(Base: Integer; const Change: TStyleChange): string;
var
  Edge: TSheetEdge;

  function ColorKey(const Color: TSheetColor): string;
  begin
    if Color.Kind = ckNone then
      Result := '-'
    else
      Result := ColorAttributes(Color);
  end;

begin
  Result := IntToStr(Base) + '|' + IntToStr(LongWord(Change.Fields)) + '|' +
    IntToStr(Ord(Change.Bold) + 2 * Ord(Change.Italic) + 4 * Ord(Change.Underline) +
    8 * Ord(Change.DoubleUnderline) + 16 * Ord(Change.Strike) + 32 * Ord(Change.Wrap)) + '|' +
    Change.FontName + '|' + Change.NumberFormat + '|' + Change.Horizontal + '|' +
    Change.Vertical + '|' + FloatToStr(Change.FontSize) + '|' + ColorKey(Change.FontColor) +
    '|' + ColorKey(Change.Fill) + '|' + IntToStr(Change.Rotation) + '|' +
    IntToStr(Change.Indent);
  for Edge := seLeft to seBottom do
    Result := Result + '|' + Change.Lines[Edge].Style + ColorKey(Change.Lines[Edge].Color);
end;

function TStylesheet.Resolve(Base: Integer; const Change: TStyleChange): Integer;
var
  Entry, Tag, Text, XfId, Alignment, Protection, Key: string;
  Font, Fill, Format, Border, I: Integer;

  function IdOf(const Name: string): Integer;
  begin
    Result := StrToIntDef(TagAttribute(Tag, Name), 0);
  end;

begin
  if (Base < 0) or (Base > High(FXfs)) then
    Base := 0;
  if Change.Fields = [] then
    Exit(Base);
  Key := KeyOf(Base, Change);
  for I := High(FCacheKeys) downto 0 do
    if FCacheKeys[I] = Key then
      Exit(FCacheValues[I]);
  Entry := EntryOf(FXfs[Base], 'xf');
  Tag := Copy(Entry, 1, Pos('>', Entry));
  Font := IdOf('fontId');
  Fill := IdOf('fillId');
  Format := IdOf('numFmtId');
  Border := IdOf('borderId');
  if Change.Fields * [sfBold, sfItalic, sfUnderline, sfDoubleUnderline, sfStrike, sfFontName,
    sfFontSize, sfFontColor] <> [] then
  begin
    Text := '<font/>';
    if Font <= High(FFonts) then
      Text := EntryOf(FFonts[Font], 'font');
    Font := Intern(FFonts, BuildFont(Text, Change));
  end;
  { The first fill of every file is no fill }
  if sfFill in Change.Fields then
    if Change.Fill.Kind = ckNone then
      Fill := 0
    else
      Fill := Intern(FFills, '<fill><patternFill patternType="solid"><fgColor ' +
        ColorAttributes(Change.Fill) + '/><bgColor indexed="64"/></patternFill></fill>');
  if sfNumberFormat in Change.Fields then
    Format := InternFormat(Change.NumberFormat);
  if Change.Fields * [sfLeft, sfRight, sfTop, sfBottom] <> [] then
  begin
    Text := '<border/>';
    if Border <= High(FBorders) then
      Text := EntryOf(FBorders[Border], 'border');
    Border := Intern(FBorders, BuildBorder(Text, Change));
  end;
  Alignment := BuildAlignment(Entry, Change);
  Protection := BuildProtection(Entry);
  Text := '<xf numFmtId="' + IntToStr(Format) + '" fontId="' + IntToStr(Font) + '" fillId="' +
    IntToStr(Fill) + '" borderId="' + IntToStr(Border) + '"';
  if TagAttribute(Tag, 'xfId', XfId) then
    Text := Text + ' xfId="' + XfId + '"';
  if Format <> 0 then
    Text := Text + ' applyNumberFormat="1"';
  if Font <> 0 then
    Text := Text + ' applyFont="1"';
  if Fill <> 0 then
    Text := Text + ' applyFill="1"';
  if Border <> 0 then
    Text := Text + ' applyBorder="1"';
  if Alignment <> '' then
    Text := Text + ' applyAlignment="1"';
  if Protection <> '' then
    Text := Text + ' applyProtection="1"';
  if Alignment + Protection = '' then
    Text := Text + '/>'
  else
    Text := Text + '>' + Alignment + Protection + '</xf>';
  Result := Intern(FXfs, Text);
  SetLength(FCacheKeys, Length(FCacheKeys) + 1);
  SetLength(FCacheValues, Length(FCacheKeys));
  FCacheKeys[High(FCacheKeys)] := Key;
  FCacheValues[High(FCacheKeys)] := Result;
end;

function TStylesheet.Serialize: string;
var
  Element: TElement;
  Text: string;
  I: Integer;
begin
  if not Changed then
    Exit(FSource);
  Result := ReplaceSection(FSource, 'fonts', FFonts);
  Result := ReplaceSection(Result, 'fills', FFills);
  if FHadBorders then
    Result := ReplaceSection(Result, 'borders', FBorders)
  else if (Length(FBorders) > FCounts[3]) and FindElement(Result, 'fills', 1, Element) then
  begin
    Text := '';
    for I := 0 to High(FBorders) do
      Text := Text + FBorders[I];
    Result := Splice(Result, Element.Finish, Element.Finish, '<borders count="' +
      IntToStr(Length(FBorders)) + '">' + Text + '</borders>');
  end;
  Result := ReplaceSection(Result, 'cellXfs', FXfs);
  if Length(FNumFmts) = 0 then
    Exit;
  if FindElement(Result, 'numFmts', 1, Element) then
    Exit(ReplaceSection(Result, 'numFmts', FNumFmts));
  { The order of the sections is fixed: number formats come before fonts }
  Text := '';
  for I := 0 to High(FNumFmts) do
    Text := Text + FNumFmts[I];
  if FindElement(Result, 'fonts', 1, Element) then
    Result := Splice(Result, Element.Start, Element.Start, '<numFmts count="' +
      IntToStr(Length(FNumFmts)) + '">' + Text + '</numFmts>');
end;

{ For the screen }

procedure ReadFont(Styles: TStylesheet; const Font: string; var Look: TCellLook);
var
  Tag, Value: string;
begin
  if ChildTag(Font, 'name', Tag) then
    Look.FontName := DecodeXml(TagAttribute(Tag, 'val'));
  if ChildTag(Font, 'scheme', Tag) then
  begin
    Value := TagAttribute(Tag, 'val');
    if (Value = 'major') and (Styles.FMajorFont <> '') then
      Look.FontName := Styles.FMajorFont
    else if (Value = 'minor') and (Styles.FMinorFont <> '') and (Look.FontName = '') then
      Look.FontName := Styles.FMinorFont;
  end;
  if ChildTag(Font, 'sz', Tag) then
    Look.FontSize := FloatOf(TagAttribute(Tag, 'val'), 11);
  Look.Bold := SwitchOf(Font, 'b');
  Look.Italic := SwitchOf(Font, 'i');
  Look.Strike := SwitchOf(Font, 'strike');
  if ChildTag(Font, 'u', Tag) then
  begin
    Value := TagAttribute(Tag, 'val');
    Look.DoubleUnderline := Pos('double', Value) = 1;
    Look.Underline := (Value <> 'none') and not Look.DoubleUnderline;
  end;
  if ChildTag(Font, 'vertAlign', Tag) then
  begin
    Value := TagAttribute(Tag, 'val');
    if Value = 'superscript' then
      Look.Raised := 1
    else if Value = 'subscript' then
      Look.Raised := -1;
  end;
  if ChildTag(Font, 'color', Tag) then
    Look.FontColor := Styles.ReadColor(Tag);
end;

function TStylesheet.ReadLook(Index: Integer): TCellLook;
var
  Entry, Tag, Text, Value: string;
  Id: Integer;
  Edge: TSheetEdge;
  Part: string;
begin
  Result := Default(TCellLook);
  Result.FontSize := 11;
  Result.Vertical := 'bottom';
  Result.NumberFormat := GeneralFormat;
  Result.Locked := True;
  if (Index < 0) or (Index > High(FXfs)) then
    Index := 0;
  Entry := EntryOf(FXfs[Index], 'xf');
  Tag := Copy(Entry, 1, Pos('>', Entry));
  Id := StrToIntDef(TagAttribute(Tag, 'fontId'), 0);
  if (Id >= 0) and (Id <= High(FFonts)) then
    ReadFont(Self, EntryOf(FFonts[Id], 'font'), Result);
  Result.NumberFormat := FormatOfId(StrToIntDef(TagAttribute(Tag, 'numFmtId'), 0));
  Id := StrToIntDef(TagAttribute(Tag, 'fillId'), 0);
  if (Id > 0) and (Id <= High(FFills)) then
  begin
    Text := EntryOf(FFills[Id], 'fill');
    if ChildTag(Text, 'patternFill', Part) then
    begin
      Result.Pattern := TagAttribute(Part, 'patternType');
      if (Result.Pattern <> '') and (Result.Pattern <> 'none') then
      begin
        if ChildTag(Text, 'fgColor', Part) then
          Result.Fill := ReadColor(Part);
        if Result.Fill.Kind = ckNone then
          Result.Fill := RgbColor(0);
        if ChildTag(Text, 'bgColor', Part) then
          Result.PatternBack := ReadColor(Part);
      end;
    end
    else if ChildTag(Text, 'color', Part) then
    begin
      { A gradient shows its first color }
      Result.Pattern := 'solid';
      Result.Fill := ReadColor(Part);
    end;
  end;
  Id := StrToIntDef(TagAttribute(Tag, 'borderId'), 0);
  if (Id >= 0) and (Id <= High(FBorders)) then
  begin
    Text := EntryOf(FBorders[Id], 'border');
    for Edge := seLeft to seDiagonal do
    begin
      Part := ChildText(Text, LineNames[Edge]);
      if Part = '' then
        Continue;
      Value := TagAttribute(Copy(Part, 1, Pos('>', Part)), 'style');
      if Value = 'none' then
        Value := '';
      Result.Lines[Edge].Style := Value;
      if ChildTag(Part, 'color', Value) then
        Result.Lines[Edge].Color := ReadColor(Value);
    end;
    Value := Copy(Text, 1, Pos('>', Text));
    Result.DiagonalUp := (TagAttribute(Value, 'diagonalUp') = '1') or
      (TagAttribute(Value, 'diagonalUp') = 'true');
    Result.DiagonalDown := (TagAttribute(Value, 'diagonalDown') = '1') or
      (TagAttribute(Value, 'diagonalDown') = 'true');
  end;
  if ChildTag(Entry, 'alignment', Part) then
  begin
    Result.Horizontal := TagAttribute(Part, 'horizontal');
    if Result.Horizontal = 'general' then
      Result.Horizontal := '';
    if TagAttribute(Part, 'vertical', Value) then
      Result.Vertical := Value;
    Value := TagAttribute(Part, 'wrapText');
    Result.Wrap := (Value = '1') or (Value = 'true');
    Value := TagAttribute(Part, 'shrinkToFit');
    Result.Shrink := (Value = '1') or (Value = 'true');
    Result.Rotation := StrToIntDef(TagAttribute(Part, 'textRotation'), 0);
    Result.Indent := StrToIntDef(TagAttribute(Part, 'indent'), 0);
  end;
  if ChildTag(Entry, 'protection', Part) then
    Result.Locked := TagAttribute(Part, 'locked') <> '0';
end;

function TStylesheet.Look(Index: Integer): TCellLook;
begin
  if (Index < 0) or (Index > High(FXfs)) then
    Index := 0;
  if Length(FLooks) < Length(FXfs) then
  begin
    SetLength(FLooks, Length(FXfs) + 16);
    SetLength(FLookReady, Length(FLooks));
  end;
  if not FLookReady[Index] then
  begin
    FLooks[Index] := ReadLook(Index);
    FLookReady[Index] := True;
  end;
  Result := FLooks[Index];
end;

function TStylesheet.Difference(Index: Integer): TLookChange;
var
  Entry, Part, Font: string;
begin
  Result := Default(TLookChange);
  if (Index < 0) or (Index > High(FDxfs)) then
    Exit;
  Entry := EntryOf(FDxfs[Index], 'dxf');
  Font := ChildText(Entry, 'font');
  if Font <> '' then
  begin
    Result.HasBold := ChildTag(Font, 'b', Part);
    Result.Bold := SwitchOf(Font, 'b');
    Result.HasItalic := ChildTag(Font, 'i', Part);
    Result.Italic := SwitchOf(Font, 'i');
    Result.Strike := SwitchOf(Font, 'strike');
    Result.Underline := SwitchOf(Font, 'u');
    if ChildTag(Font, 'color', Part) then
      Result.FontColor := ReadColor(Part);
  end;
  if ChildTag(ChildText(Entry, 'fill'), 'bgColor', Part) then
    Result.Fill := ReadColor(Part)
  else if ChildTag(ChildText(Entry, 'fill'), 'fgColor', Part) then
    Result.Fill := ReadColor(Part);
  if ChildTag(Entry, 'numFmt', Part) then
    Result.NumberFormat := DecodeXml(TagAttribute(Part, 'formatCode'));
end;

function DefaultStylesXml: string;
begin
  Result := '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="1"><font><sz val="11"/><name val="맑은 고딕"/><family val="2"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill>' +
    '<fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    '</styleSheet>';
end;

end.
