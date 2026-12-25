{ Reads and writes .hwpx files, from the parser and the serializer of rhwp.

  HWPX says in XML what the binary file says in records, with names instead of numbers. Reading
  turns the names into the numbers, so that everything else knows only one kind of document. As
  with the binary file, whatever nobody touched is written as it was. }
unit Office.Hwp.Xml;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Hwp.Types, Office.Hwp.Document;

{ Raises EHwpFile for what can not be opened }
function ReadHwpx(const Bytes: TBytes): THwpDocument;
{ The bytes of a .hwpx file. Losses of the document names what did not come over from .hwp. }
function WriteHwpx(Document: THwpDocument): TBytes;

implementation

uses
  Classes, Math, StrUtils, Office.ZipArchive, Office.ZipGate, Office.Drawio.Xml,
  Office.Hwp.Records;

const
  Scripts: array[THwpScript] of string = ('HANGUL', 'LATIN', 'HANJA', 'JAPANESE', 'OTHER',
    'SYMBOL', 'USER');
  Aligns: array[0..5] of string = ('JUSTIFY', 'LEFT', 'RIGHT', 'CENTER', 'DISTRIBUTE',
    'DISTRIBUTE_SPACE');
  SpacingKinds: array[0..3] of string = ('PERCENT', 'FIXED', 'BETWEEN_LINES', 'AT_LEAST');
  Heads: array[0..3] of string = ('NONE', 'OUTLINE', 'NUMBER', 'BULLET');
  { DOT and DASH are the other way round than their names say, as in Hangul. }
  LineKinds: array[0..17] of string = ('NONE', 'SOLID', 'DOT', 'DASH', 'DASH_DOT',
    'DASH_DOT_DOT', 'LONG_DASH', 'CIRCLE', 'DOUBLE_SLIM', 'SLIM_THICK', 'THICK_SLIM',
    'SLIM_THICK_SLIM', 'WAVE', 'DOUBLE_WAVE', 'THICK_3D', 'THICK_3D_REVERS_LI', 'SOLID_3D',
    'SOLID_3D_REVERS_LI');
  { Those below and through letters have no NONE. }
  LetterLines: array[0..12] of string = ('SOLID', 'DASH', 'DOT', 'DASH_DOT', 'DASH_DOT_DOT',
    'LONG_DASH', 'CIRCLE', 'DOUBLE_SLIM', 'SLIM_THICK', 'THICK_SLIM', 'SLIM_THICK_SLIM', 'WAVE',
    'DOUBLE_WAVE');
  Marks: array[0..6] of string = ('NONE', 'DOT_ABOVE', 'RING_ABOVE', 'TILDE', 'CARON', 'SIDE',
    'COLON');
  Outlines: array[0..7] of string = ('NONE', 'SOLID', 'DASH', 'DOT', 'DASH_DOT', 'DASH_DOT_DOT',
    'LONG_DASH', 'CIRCLE');
  LetterShadows: array[0..2] of string = ('NONE', 'DROP', 'CONTINUOUS');
  Numbers: array[0..16] of string = ('DIGIT', 'CIRCLED_DIGIT', 'ROMAN_CAPITAL', 'ROMAN_SMALL',
    'LATIN_CAPITAL', 'LATIN_SMALL', 'CIRCLED_LATIN_CAPITAL', 'CIRCLED_LATIN_SMALL',
    'HANGUL_SYLLABLE', 'CIRCLED_HANGUL_SYLLABLE', 'HANGUL_JAMO', 'CIRCLED_HANGUL_JAMO',
    'HANGUL_PHONETIC', 'IDEOGRAPH', 'CIRCLED_IDEOGRAPH', 'DECAGON_CIRCLE',
    'DECAGON_CIRCLE_HANJA');
  NumberOf: array[0..6] of string = ('PAGE', 'FOOTNOTE', 'ENDNOTE', 'PICTURE', 'TABLE',
    'EQUATION', 'TOTAL_PAGE');
  TabKinds: array[0..3] of string = ('LEFT', 'RIGHT', 'CENTER', 'DECIMAL');
  Ramps: array[0..4] of string = ('', 'LINEAR', 'RADIAL', 'CONICAL', 'SQUARE');
  PictureModes: array[0..15] of string = ('TILE', 'TILE_HORZ_TOP', 'TILE_HORZ_BOTTOM',
    'TILE_VERT_LEFT', 'TILE_VERT_RIGHT', 'TOTAL', 'CENTER', 'CENTER_TOP', 'CENTER_BOTTOM',
    'LEFT_CENTER', 'LEFT_TOP', 'LEFT_BOTTOM', 'RIGHT_CENTER', 'RIGHT_TOP', 'RIGHT_BOTTOM',
    'ZOOM');
  Effects: array[0..3] of string = ('REAL_PIC', 'GRAY_SCALE', 'BLACK_WHITE', 'PATTERN_8x8');
  Hatches: array[0..5] of string = ('HORIZONTAL', 'VERTICAL', 'BACK_SLASH', 'SLASH', 'CROSS',
    'CROSS_DIAGONAL');
  Wraps: array[0..3] of string = ('SQUARE', 'TOP_AND_BOTTOM', 'BEHIND_TEXT',
    'IN_FRONT_OF_TEXT');
  Flows: array[0..3] of string = ('BOTH_SIDES', 'LEFT_ONLY', 'RIGHT_ONLY', 'LARGEST_ONLY');
  VertRels: array[0..2] of string = ('PAPER', 'PAGE', 'PARA');
  HorzRels: array[0..3] of string = ('PAPER', 'PAGE', 'COLUMN', 'PARA');
  VertAligns: array[0..4] of string = ('TOP', 'CENTER', 'BOTTOM', 'INSIDE', 'OUTSIDE');
  HorzAligns: array[0..4] of string = ('LEFT', 'CENTER', 'RIGHT', 'INSIDE', 'OUTSIDE');
  WidthRels: array[0..4] of string = ('PAPER', 'PAGE', 'COLUMN', 'PARA', 'ABSOLUTE');
  HeightRels: array[0..2] of string = ('PAPER', 'PAGE', 'ABSOLUTE');
  Sides: array[0..3] of string = ('LEFT', 'RIGHT', 'TOP', 'BOTTOM');
  PageKinds: array[0..2] of string = ('BOTH', 'EVEN', 'ODD');
  ColumnKinds: array[0..2] of string = ('NEWSPAPER', 'BALANCED_NEWSPAPER', 'PARALLEL');
  ColumnLayouts: array[0..2] of string = ('LEFT', 'RIGHT', 'MIRROR');
  NumberPlaces: array[0..10] of string = ('NONE', 'TOP_LEFT', 'TOP_CENTER', 'TOP_RIGHT',
    'BOTTOM_LEFT', 'BOTTOM_CENTER', 'BOTTOM_RIGHT', 'OUTSIDE_TOP', 'OUTSIDE_BOTTOM',
    'INSIDE_TOP', 'INSIDE_BOTTOM');
  Hides: array[0..5] of string = ('hideHeader', 'hideFooter', 'hideMasterPage', 'hideBorder',
    'hideFill', 'hidePageNum');
  FieldNames: array[0..15] of string = ('CLICK_HERE', 'HYPERLINK', 'BOOKMARK', 'DATE', 'DOC_DATE',
    'PATH', 'MAILMERGE', 'CROSSREF', 'FORMULA', 'SUMMERY', 'USER_INFO', 'MEMO', 'PRIVATE_INFO',
    'TABLEOFCONTENTS', 'METADATA', 'UNKNOWN');
  FieldIds: array[0..15] of LongWord = ($25636C6B, $25686C6B, $25626D6B, $25647465, $25646474,
    $25706174, $256D6D67, $25787266, $25666D75, $25736D72, $25757372, $25256D65, $25637072,
    $25746F63, $256D6574, $25756E6B);
  LineEnds: array[0..14] of string = ('NORMAL', 'ARROW', 'SPEAR', 'CONCAVE_ARROW',
    'EMPTY_DIAMOND', 'EMPTY_CIRCLE', 'EMPTY_BOX', 'FILLED_DIAMOND', 'FILLED_CIRCLE',
    'FILLED_BOX', '', '', '', '', '');
  EndSizes: array[0..8] of string = ('SMALL_SMALL', 'SMALL_MEDIUM', 'SMALL_LARGE',
    'MEDIUM_SMALL', 'MEDIUM_MEDIUM', 'MEDIUM_LARGE', 'LARGE_SMALL', 'LARGE_MEDIUM',
    'LARGE_LARGE');
  Arcs: array[0..2] of string = ('NORMAL', 'PIE', 'CHORD');
  Circles: array[0..13] of string = ('CHAR', 'SHAPE_CIRCLE', 'SHAPE_REVERSAL_CIRCLE',
    'SHAPE_RECTANGLE', 'SHAPE_REVERSAL_RECTANGLE', 'SHAPE_TRIANGLE',
    'SHAPE_REVERSAL_TIRANGLE', 'SHAPE_LIGHT', 'SHAPE_RHOMBUS', 'SHAPE_REVERSAL_RHOMBUS',
    'SHAPE_ROUNDED_RECTANGLE', 'SHAPE_EMPTY_CIRCULATE_TRIANGLE',
    'SHAPE_THIN_CIRCULATE_TRIANGLE', 'SHAPE_THICK_CIRCULATE_TRIANGLE');

function CodeOf(const Text: string; const Names: array of string; Default: Integer = 0): Integer;
begin
  Result := IndexStr(Text, Names);
  if Result < 0 then
    Result := Default;
end;

function NameOf(Code: Integer; const Names: array of string): string;
begin
  if (Code < 0) or (Code > High(Names)) then
    Code := 0;
  Result := Names[Code];
end;

{ Names are looked at without what is before the colon: files may call that anything. }
function LocalName(Node: TXmlNode): string;
begin
  Result := Copy(Node.Name, Pos(':', Node.Name) + 1, MaxInt);
end;

{ The text of an element with its spaces, which count in the commands of fields and in equations }
function AllText(Node: TXmlNode): string;
var
  Item: TXmlNode;
begin
  Result := '';
  for Item in Node.Items do
    if Item.Kind = xnText then
      Result := Result + DecodeXmlText(Item.Raw);
end;

function ChildOf(Node: TXmlNode; const Name: string): TXmlNode;
var
  I: Integer;
begin
  Result := nil;
  if Node = nil then Exit;
  for I := 0 to High(Node.Items) do
    if (Node.Items[I].Kind = xnElement) and (LocalName(Node.Items[I]) = Name) then
      Exit(Node.Items[I]);
end;

function Num(Node: TXmlNode; const Name: string; Default: Integer = 0): Integer;
var
  Value: Int64;
  Text: string;
  Code: Integer;
  Real: Double;
begin
  Result := Default;
  if Node = nil then Exit;
  Text := Node.Attribute(Name);
  if Text = '' then Exit;
  Val(Text, Value, Code);
  if Code <> 0 then
  begin
    Val(Text, Real, Code);
    if (Code <> 0) or (Abs(Real) > 4e9) then Exit;
    Value := Round(Real);
  end;
  { Numbers below 0 are often written as if they were without a sign. }
  if (Value < -$80000000) or (Value > $FFFFFFFF) then Exit;
  Result := Integer(LongWord(Value and $FFFFFFFF));
end;

function Flag(Node: TXmlNode; const Name: string; Default: Boolean = False): Boolean;
var
  Text: string;
begin
  Result := Default;
  if Node = nil then Exit;
  Text := Node.Attribute(Name);
  if Text <> '' then
    Result := (Text = '1') or SameText(Text, 'true');
end;

function Word_(Node: TXmlNode; const Name: string): string;
begin
  Result := '';
  if Node <> nil then
    Result := Node.Attribute(Name);
end;

function Real_(Node: TXmlNode; const Name: string; Default: Double): Double;
var
  Code: Integer;
begin
  Val(Word_(Node, Name), Result, Code);
  if Code <> 0 then
    Result := Default;
end;

{ #RRGGBB, or #AARRGGBB }
function ColorOf(Node: TXmlNode; const Name: string; Default: THwpColor = 0): THwpColor;
var
  Text: string;
  Value: Int64;
begin
  Text := Word_(Node, Name);
  if Text = '' then Exit(Default);
  if SameText(Text, 'none') then Exit(NoHwpColor);
  if Text[1] <> '#' then Exit(Default);
  Value := StrToInt64Def('$' + Copy(Text, 2, 8), -1);
  if Value < 0 then Exit(Default);
  if Value = $FFFFFFFF then Exit(NoHwpColor);
  Result := (Value and $FF) shl 16 or Value and $FF00 or Value shr 16 and $FF;
end;

function ColorText(Color: THwpColor): string;
begin
  if Color = NoHwpColor then Exit('none');
  Result := '#' + IntToHex(Color and $FF, 2) + IntToHex(Color shr 8 and $FF, 2) +
    IntToHex(Color shr 16 and $FF, 2);
end;

function WidthOf(Node: TXmlNode; const Name: string): Integer;
var
  Text: string;
  Value: Double;
  Code: Integer;
begin
  Text := Trim(StringReplace(Word_(Node, Name), 'mm', '', []));
  Val(Text, Value, Code);
  if Code <> 0 then Exit(0);
  Result := HwpLineWidthIndex(Value);
end;

function FirstLetter(const Text: string): WideChar;
var
  Units: UnicodeString;
begin
  Units := UTF8Decode(Text);
  if Units = '' then Exit(#0);
  Result := Units[1];
end;

type
  { Reads the parts of one file }
  TXmlReader = class
  private
    FDocument: THwpDocument;
    FPool: TXmlPool;
    { The text of the part that is read }
    FText: RawByteString;
    FPhysical: Boolean;
    FField: LongWord;
    function Source(Node: TXmlNode): THwpSource;
    procedure ReadPackage;
    procedure ReadHead(Root: TXmlNode);
    function ReadFill(Node: TXmlNode): THwpFill;
    function ReadBorderFill(Node: TXmlNode): THwpBorderFill;
    function ReadLook(Node: TXmlNode): THwpLook;
    function ReadParaLook(Node: TXmlNode): THwpParaLook;
    function ReadTabs(Node: TXmlNode): THwpTabDef;
    procedure ReadLevel(Node: TXmlNode; var Level: THwpLevel);
    function PictureNumber(const Id: string): Integer;
    procedure ReadParas(List: THwpList; Node: TXmlNode);
    function ReadPara(Node: TXmlNode): THwpPara;
    procedure ReadLetters(Para: THwpPara; Node: TXmlNode);
    procedure AddControl(Para: THwpPara; Node: TXmlNode; Control: THwpControl);
    procedure ReadInside(Para: THwpPara; Node: TXmlNode);
    procedure ReadObject(Control: THwpObject; Node: TXmlNode);
    function ReadTable(Node: TXmlNode): THwpTable;
    function ReadDrawing(Owner: THwpShape; Node: TXmlNode): THwpDrawing;
    function ReadSection(Node: TXmlNode): THwpSectionDef;
    function ReadColumns(Node: TXmlNode): THwpColumnDef;
    function ReadField(Node: TXmlNode): THwpField;
    procedure ReadPart(Section: THwpSection);
  public
    constructor Create(Document: THwpDocument);
    destructor Destroy; override;
  end;

constructor TXmlReader.Create(Document: THwpDocument);
begin
  inherited Create;
  FDocument := Document;
  FPool := TXmlPool.Create;
end;

destructor TXmlReader.Destroy;
begin
  FPool.Free;
  inherited Destroy;
end;

function TXmlReader.Source(Node: TXmlNode): THwpSource;
begin
  Result := HwpSource(FText, Node.Start, Node.Finish - Node.Start, True);
end;

function TXmlReader.PictureNumber(const Id: string): Integer;
var
  I: Integer;
begin
  for I := 0 to High(FDocument.Binaries) do
    if FDocument.Binaries[I].Id = Id then
      Exit(I + 1);
  Result := 0;
end;

procedure TXmlReader.ReadPackage;
var
  Data: TBytes;
  Root, Manifest, Item: TXmlNode;
  I: Integer;
  Path: string;
  Major, Minor: Integer;
begin
  FPhysical := False;
  if FDocument.Zip.Read('version.xml', Data) then
  begin
    Path := Word_(FPool.Parse(TextOfBytes(Data)), 'xmlVersion');
    Major := StrToIntDef(Copy(Path, 1, Pos('.', Path + '.') - 1), 0);
    Minor := StrToIntDef(Copy(Path, Pos('.', Path + '.') + 1, 4), 0);
    FPhysical := (Major > 1) or (Major = 1) and (Minor >= 4);
    FDocument.IsPhysical := FPhysical;
  end;
  if FDocument.Zip.IndexOf('META-INF/manifest.xml') >= 0 then
  begin
    FDocument.Zip.Read('META-INF/manifest.xml', Data);
    if Pos('encryption-data', TextOfBytes(Data)) > 0 then
      raise EHwpFile.Create('암호가 걸린 한글 문서는 열 수 없습니다.');
  end;
  if not FDocument.Zip.Read('Contents/content.hpf', Data) then
    raise EHwpFile.Create('한글 문서가 아닙니다.');
  Root := FPool.Parse(TextOfBytes(Data));
  Manifest := ChildOf(Root, 'manifest');
  if Manifest = nil then
    raise EHwpFile.Create('한글 문서에 내용 목록이 없습니다.');
  FDocument.InfoPath := 'Contents/header.xml';
  for Item in Manifest.Items do
  begin
    if Item.Kind <> xnElement then Continue;
    Path := Word_(Item, 'href');
    if (FDocument.Zip.IndexOf(Path) < 0) and
      (FDocument.Zip.IndexOf('Contents/' + Path) >= 0) then
      Path := 'Contents/' + Path;
    if Word_(Item, 'id') = 'header' then
      FDocument.InfoPath := Path
    else if (Pos('image/', Word_(Item, 'media-type')) = 1) or (Pos('BinData/', Path) > 0) or
      (Pos('ole', Word_(Item, 'media-type')) > 0) then
    begin
      SetLength(FDocument.Binaries, Length(FDocument.Binaries) + 1);
      Major := High(FDocument.Binaries);
      FDocument.Binaries[Major].Id := Word_(Item, 'id');
      FDocument.Binaries[Major].Path := Path;
      FDocument.Binaries[Major].Extension := LowerCase(Copy(ExtractFileExt(Path), 2, 9));
      FDocument.Binaries[Major].Kind := Ord(FDocument.Zip.IndexOf(Path) >= 0);
      if Pos('ole', Word_(Item, 'media-type')) > 0 then
        FDocument.Binaries[Major].Kind := 2;
    end;
  end;
  for I := 0 to 9999 do
  begin
    Path := Format('Contents/section%d.xml', [I]);
    if FDocument.Zip.IndexOf(Path) < 0 then Break;
    SetLength(FDocument.Sections, I + 1);
    FDocument.Sections[I] := THwpSection.Create;
    FDocument.Sections[I].Path := Path;
  end;
end;

{ The head }

function TXmlReader.ReadFill(Node: TXmlNode): THwpFill;
var
  Brush, Item: TXmlNode;
begin
  Result.Clear;
  if Node = nil then Exit;
  Brush := ChildOf(Node, 'winBrush');
  if Brush <> nil then
  begin
    Result.Color := ColorOf(Brush, 'faceColor', NoHwpColor);
    Result.PatternColor := ColorOf(Brush, 'hatchColor');
    Result.Pattern := CodeOf(Word_(Brush, 'hatchStyle'), Hatches, -1);
    if (Result.Color <> NoHwpColor) or (Result.Pattern >= 0) then
      Result.Kinds := 1;
    Result.Alpha := Byte(Round(EnsureRange(Real_(Brush, 'alpha', 0), 0, 1) * 255));
  end;
  Brush := ChildOf(Node, 'gradation');
  if Brush <> nil then
  begin
    Result.Kinds := Result.Kinds or 4;
    Result.Ramp := CodeOf(Word_(Brush, 'type'), Ramps, 1);
    Result.Angle := Num(Brush, 'angle');
    Result.CenterX := Num(Brush, 'centerX');
    Result.CenterY := Num(Brush, 'centerY');
    Result.Steps := Num(Brush, 'step', 50);
    Result.RampCenter := Num(Brush, 'stepCenter', 50) and $FF;
    for Item in Brush.Items do
      if (Item.Kind = xnElement) and (LocalName(Item) = 'color') then
      begin
        SetLength(Result.RampColors, Length(Result.RampColors) + 1);
        Result.RampColors[High(Result.RampColors)] := ColorOf(Item, 'value');
      end;
    Result.Alpha := Byte(Round(EnsureRange(Real_(Brush, 'alpha', 0), 0, 1) * 255));
  end;
  Brush := ChildOf(Node, 'imgBrush');
  if Brush <> nil then
  begin
    Result.Kinds := Result.Kinds or 2;
    case IndexStr(Word_(Brush, 'mode'), ['FIT', 'FIT_TO_SIZE', 'STRETCH', 'TOP_LEFT_ALIGN']) of
      0..2: Result.PictureMode := 5;
      3: Result.PictureMode := 10;
    else
      Result.PictureMode := CodeOf(Word_(Brush, 'mode'), PictureModes);
    end;
    Item := ChildOf(Brush, 'img');
    Result.Bright := ShortInt(Num(Item, 'bright') and $FF);
    Result.Contrast := ShortInt(Num(Item, 'contrast') and $FF);
    Result.Effect := CodeOf(Word_(Item, 'effect'), Effects);
    Result.Picture := PictureNumber(Word_(Item, 'binaryItemIDRef'));
    Result.Alpha := Byte(Round(EnsureRange(Real_(Item, 'alpha', 0), 0, 1) * 255));
  end;
end;

function TXmlReader.ReadBorderFill(Node: TXmlNode): THwpBorderFill;

  function Line(const Name: string): THwpBorder;
  var
    Item: TXmlNode;
  begin
    Item := ChildOf(Node, Name);
    Result.Kind := CodeOf(Word_(Item, 'type'), LineKinds);
    Result.Width := WidthOf(Item, 'width');
    Result.Color := ColorOf(Item, 'color');
  end;

  function Slash(const Name: string): Integer;
  begin
    case IndexStr(Word_(ChildOf(Node, Name), 'type'),
      ['', 'NONE', 'CENTER', 'CENTER_BELOW', 'CENTER_ABOVE']) of
      0, 1: Result := 0;
      2: Result := 2;
      3: Result := 3;
      4: Result := 6;
    else
      Result := 7;
    end;
  end;

begin
  Result.Attr := Ord(Flag(Node, 'threeD')) or Ord(Flag(Node, 'shadow')) shl 1 or
    Slash('slash') shl 2 or Slash('backSlash') shl 5;
  if (Word_(Node, 'centerLine') <> '') and (Word_(Node, 'centerLine') <> 'NONE') then
    Result.Attr := Result.Attr or $2000;
  Result.Sides[0] := Line('leftBorder');
  Result.Sides[1] := Line('rightBorder');
  Result.Sides[2] := Line('topBorder');
  Result.Sides[3] := Line('bottomBorder');
  Result.Diagonal := Line('diagonal');
  Result.Fill := ReadFill(ChildOf(Node, 'fillBrush'));
end;

function TXmlReader.ReadLook(Node: TXmlNode): THwpLook;
var
  Item: TXmlNode;
  I: THwpScript;
  Name: string;

  function Bits(Value, Shift: Integer): LongWord;
  begin
    Result := LongWord(Value) shl Shift;
  end;

begin
  Result := DefaultHwpLook;
  Result.Height := Num(Node, 'height', 1000);
  Result.Color := ColorOf(Node, 'textColor');
  Result.ShadeColor := ColorOf(Node, 'shadeColor', NoHwpColor);
  Result.BorderFill := FDocument.BorderFillIds.Find(Num(Node, 'borderFillIDRef'), -1) + 1;
  Result.Attr := Bits(CodeOf(Word_(Node, 'symMark'), Marks), 21) or
    Bits(Ord(Flag(Node, 'useFontSpace')), 25) or Bits(Ord(Flag(Node, 'useKerning')), 30);
  for Item in Node.Items do
  begin
    if Item.Kind <> xnElement then Continue;
    case IndexStr(LocalName(Item), ['fontRef', 'ratio', 'spacing', 'relSz', 'offset', 'bold',
      'italic', 'underline', 'strikeout', 'outline', 'shadow', 'emboss', 'engrave', 'supscript',
      'subscript']) of
      0:
        for I := Low(I) to High(I) do
          Result.Fonts[I] := Max(0, FDocument.FontIds[I].Find(
            Num(Item, LowerCase(Scripts[I])), 0));
      1:
        for I := Low(I) to High(I) do
          Result.Ratios[I] := Num(Item, LowerCase(Scripts[I]), 100) and $FF;
      2:
        for I := Low(I) to High(I) do
          Result.Spacings[I] := ShortInt(Num(Item, LowerCase(Scripts[I])) and $FF);
      3:
        for I := Low(I) to High(I) do
          Result.Sizes[I] := Num(Item, LowerCase(Scripts[I]), 100) and $FF;
      4:
        for I := Low(I) to High(I) do
          Result.Offsets[I] := ShortInt(Num(Item, LowerCase(Scripts[I])) and $FF);
      5: Result.Attr := Result.Attr or 2;
      6: Result.Attr := Result.Attr or 1;
      7:
        begin
          Name := Word_(Item, 'type');
          if Name = 'BOTTOM' then
            Result.Attr := Result.Attr or Bits(1, 2)
          else if Name = 'TOP' then
            Result.Attr := Result.Attr or Bits(3, 2);
          Result.Attr := Result.Attr or Bits(CodeOf(Word_(Item, 'shape'), LetterLines), 4);
          Result.UnderlineColor := ColorOf(Item, 'color');
        end;
      8:
        begin
          Name := Word_(Item, 'shape');
          { "3D" stands for none. }
          if IndexStr(Name, LetterLines) >= 0 then
            Result.Attr := Result.Attr or Bits(1, 18) or
              Bits(CodeOf(Name, LetterLines), 26);
          Result.StrikeColor := ColorOf(Item, 'color');
        end;
      9: Result.Attr := Result.Attr or Bits(CodeOf(Word_(Item, 'type'), Outlines), 8);
      10:
        begin
          Result.Attr := Result.Attr or Bits(CodeOf(Word_(Item, 'type'), LetterShadows), 11);
          Result.ShadowColor := ColorOf(Item, 'color');
          Result.ShadowX := ShortInt(Num(Item, 'offsetX') and $FF);
          Result.ShadowY := ShortInt(Num(Item, 'offsetY') and $FF);
        end;
      11: Result.Attr := Result.Attr or Bits(1, 13);
      12: Result.Attr := Result.Attr or Bits(1, 14);
      13: Result.Attr := Result.Attr or Bits(1, 15);
      14: Result.Attr := Result.Attr or Bits(1, 16);
    end;
  end;
end;

{ The part of a switch for programs that know what the numbers in it mean, or the other one }
procedure FindCases(Node: TXmlNode; out ForNew, ForOld: TXmlNode);
var
  Item: TXmlNode;
  I: Integer;
begin
  ForNew := nil;
  ForOld := ChildOf(Node, 'default');
  for Item in Node.Items do
    if (Item.Kind = xnElement) and (LocalName(Item) = 'case') then
      for I := 0 to High(Item.Attributes) do
        if Pos('HwpUnitChar', Item.Attributes[I].Value) > 0 then
          ForNew := Item;
end;

function TXmlReader.ReadParaLook(Node: TXmlNode): THwpParaLook;
var
  Item, ForNew, ForOld, Deep: TXmlNode;
  NumberingId: Integer;

  procedure Bit(Number: Integer; Value: Boolean);
  begin
    if Value then
      Result.Attr1 := Result.Attr1 or LongWord(1) shl Number;
  end;

  procedure ReadMargin(Margin: TXmlNode; Factor: Integer);

    function One(const Name: string; Old: Integer): Integer;
    var
      Item: TXmlNode;
    begin
      Item := ChildOf(Margin, Name);
      if Item = nil then Exit(Old);
      Result := Num(Item, 'value') * Factor;
      if (Word_(Item, 'unit') = 'CHAR') and (Factor > 1) then
        Inc(Result);
    end;

  begin
    if Margin = nil then Exit;
    Result.Indent := One('intent', Result.Indent);
    Result.Left := One('left', Result.Left);
    Result.Right := One('right', Result.Right);
    Result.Before := One('prev', Result.Before);
    Result.After := One('next', Result.After);
  end;

  procedure ReadSpacing(Spacing: TXmlNode; Factor: Integer);
  var
    Kind: Integer;
  begin
    if Spacing = nil then Exit;
    Kind := CodeOf(Word_(Spacing, 'type'), SpacingKinds);
    case IndexStr(Word_(Spacing, 'type'), ['SPACEONLY', 'SPACE_ONLY', 'MINIMUM']) of
      0, 1: Kind := 2;
      2: Kind := 3;
    end;
    if Kind = 0 then
      Factor := 1;
    Result.SetSpacing(THwpSpacing(Kind), Num(Spacing, 'value', 160) * Factor);
  end;

  procedure ReadHeading(Heading: TXmlNode);
  begin
    if Heading = nil then Exit;
    Result.Attr1 := Result.Attr1 and not LongWord($0F800000);
    Result.SetHead(THwpHead(CodeOf(Word_(Heading, 'type'), Heads)),
      EnsureRange(Num(Heading, 'level'), 0, 9), 0);
    NumberingId := Num(Heading, 'idRef');
  end;

  procedure Prefer(var Old: Integer; New: Integer);
  begin
    if Abs(Old - New) > 1 then
      Old := New;
  end;

var
  New_: THwpParaLook;
begin
  Result := DefaultHwpParaLook;
  Result.Attr1 := 0;
  NumberingId := 0;
  Result.TabDef := FDocument.TabIds.Find(Num(Node, 'tabPrIDRef'), 0);
  Bit(8, Flag(Node, 'snapToGrid', True));
  Bit(22, Flag(Node, 'fontLineHeight'));
  Result.Attr1 := Result.Attr1 or LongWord(EnsureRange(Num(Node, 'condense'), 0, 75)) shl 9;
  for Item in Node.Items do
  begin
    if Item.Kind <> xnElement then Continue;
    case IndexStr(LocalName(Item), ['align', 'heading', 'margin', 'lineSpacing', 'border',
      'breakSetting', 'autoSpacing', 'switch']) of
      0:
        begin
          Result.SetAlign(THwpAlign(CodeOf(Word_(Item, 'horizontal'), Aligns)));
          Result.Attr1 := Result.Attr1 or LongWord(CodeOf(Word_(Item, 'vertical'),
            ['BASELINE', 'TOP', 'CENTER', 'BOTTOM'])) shl 20;
        end;
      1: ReadHeading(Item);
      2: ReadMargin(Item, 1 + Ord(FPhysical));
      3: ReadSpacing(Item, 1 + Ord(FPhysical));
      4:
        begin
          Result.BorderFill := FDocument.BorderFillIds.Find(Num(Item, 'borderFillIDRef'), -1) + 1;
          Result.BorderOffsets[0] := SmallInt(Num(Item, 'offsetLeft') and $FFFF);
          Result.BorderOffsets[1] := SmallInt(Num(Item, 'offsetRight') and $FFFF);
          Result.BorderOffsets[2] := SmallInt(Num(Item, 'offsetTop') and $FFFF);
          Result.BorderOffsets[3] := SmallInt(Num(Item, 'offsetBottom') and $FFFF);
          Bit(28, Flag(Item, 'connect'));
          Bit(29, Flag(Item, 'ignoreMargin'));
        end;
      5:
        begin
          Result.Attr1 := Result.Attr1 or LongWord(CodeOf(Word_(Item, 'breakLatinWord'),
            ['KEEP_WORD', 'HYPHENATION', 'BREAK_WORD'])) shl 5;
          Bit(7, Word_(Item, 'breakNonLatinWord') = 'KEEP_WORD');
          Bit(16, Flag(Item, 'widowOrphan'));
          Bit(17, Flag(Item, 'keepWithNext'));
          Bit(18, Flag(Item, 'keepLines'));
          Bit(19, Flag(Item, 'pageBreakBefore'));
          Result.Attr2 := Result.Attr2 or LongWord(CodeOf(Word_(Item, 'lineWrap'),
            ['BREAK', 'SQUEEZE', 'KEEP']));
        end;
      6:
        Result.Attr2 := Result.Attr2 or LongWord(Ord(Flag(Item, 'eAsianEng'))) shl 4 or
          LongWord(Ord(Flag(Item, 'eAsianNum'))) shl 5;
      7:
        begin
          FindCases(Item, ForNew, ForOld);
          ReadMargin(ChildOf(ForNew, 'margin'), 2);
          ReadSpacing(ChildOf(ForNew, 'lineSpacing'), 2);
          { The old numbers are twice as large, and so are ours. Some programs write the same ones
            in both places, and then the new ones count. }
          New_ := Result;
          ReadMargin(ChildOf(ForOld, 'margin'), 1);
          if ChildOf(ForNew, 'margin') <> nil then
          begin
            Prefer(Result.Left, New_.Left);
            Prefer(Result.Right, New_.Right);
            Prefer(Result.Indent, New_.Indent);
            Prefer(Result.Before, New_.Before);
            Prefer(Result.After, New_.After);
          end;
          ReadSpacing(ChildOf(ForOld, 'lineSpacing'), 1);
          if not FPhysical and (ChildOf(ForNew, 'margin') <> nil) then
          begin
            Result.Left := Result.Left div 2;
            Result.Right := Result.Right div 2;
            Result.Indent := Result.Indent div 2;
            Result.Before := Result.Before div 2;
            Result.After := Result.After div 2;
          end;
          ReadHeading(ChildOf(ForOld, 'heading'));
          for Deep in Item.Items do
            if (Deep.Kind = xnElement) and (LocalName(Deep) = 'case') then
              ReadHeading(ChildOf(Deep, 'heading'));
        end;
    end;
  end;
  case Result.Head of
    hhBullet: Result.Numbering := FDocument.BulletIds.Find(NumberingId, -1) + 1;
    hhNumber, hhOutline: Result.Numbering := FDocument.NumberingIds.Find(NumberingId, -1) + 1;
  end;
end;

function TXmlReader.ReadTabs(Node: TXmlNode): THwpTabDef;

  procedure Add(Parent: TXmlNode; Factor: Integer);
  var
    Item: TXmlNode;
  begin
    if Parent = nil then Exit;
    for Item in Parent.Items do
      if (Item.Kind = xnElement) and (LocalName(Item) = 'tabItem') then
      begin
        SetLength(Result.Tabs, Length(Result.Tabs) + 1);
        with Result.Tabs[High(Result.Tabs)] do
        begin
          Pos := Num(Item, 'pos') * Factor;
          Kind := CodeOf(Word_(Item, 'type'), TabKinds);
          Leader := CodeOf(Word_(Item, 'leader'), LineKinds);
        end;
      end;
  end;

var
  Item, ForNew, ForOld: TXmlNode;
begin
  Result.Attr := Ord(Flag(Node, 'autoTabLeft')) or Ord(Flag(Node, 'autoTabRight')) shl 1;
  Result.Tabs := nil;
  Add(Node, 1);
  for Item in Node.Items do
    if (Item.Kind = xnElement) and (LocalName(Item) = 'switch') then
    begin
      FindCases(Item, ForNew, ForOld);
      if ChildOf(ForOld, 'tabItem') <> nil then
        Add(ForOld, 1)
      else
        Add(ForNew, 2);
    end;
end;

procedure TXmlReader.ReadLevel(Node: TXmlNode; var Level: THwpLevel);
begin
  Level.Attr := LongWord(CodeOf(Word_(Node, 'align'), ['LEFT', 'CENTER', 'RIGHT'])) or
    LongWord(Ord(Flag(Node, 'useInstWidth'))) shl 2 or
    LongWord(Ord(Flag(Node, 'autoIndent'))) shl 3 or
    LongWord(Ord(Word_(Node, 'textOffsetType') = 'HWPUNIT')) shl 4 or
    LongWord(CodeOf(Word_(Node, 'numFormat'), Numbers)) shl 5;
  Level.WidthAdjust := SmallInt(Num(Node, 'widthAdjust') and $FFFF);
  Level.Distance := SmallInt(Num(Node, 'textOffset', 50) and $FFFF);
  Level.Look := $FFFFFFFF;
  if (Node <> nil) and (Num(Node, 'charPrIDRef', -1) <> -1) then
    Level.Look := LongWord(FDocument.LookIds.Find(Num(Node, 'charPrIDRef'), -1));
  Level.Start := Max(0, Num(Node, 'start', 1));
  if Node <> nil then
    Level.Text := AllText(Node);
end;

procedure TXmlReader.ReadHead(Root: TXmlNode);
var
  Refs, Group, Item, Deep: TXmlNode;
  Script: THwpScript;
  I, Level: Integer;
begin
  Item := ChildOf(Root, 'beginNum');
  for I := 0 to 5 do
    FDocument.Starts[I] := Max(1, Num(Item, NameOf(I, ['page', 'footnote', 'endnote', 'pic',
      'tbl', 'equation']), 1));
  { Parts that the head does not count do not belong to the document. }
  Level := Num(Root, 'secCnt');
  if Level > 0 then
    for I := High(FDocument.Sections) downto Level do
    begin
      FDocument.Sections[I].Free;
      SetLength(FDocument.Sections, I);
    end;
  Refs := ChildOf(Root, 'refList');
  if Refs = nil then
    raise EHwpFile.Create('한글 문서에 서식 정보가 없습니다.');
  Group := ChildOf(Refs, 'fontfaces');
  if Group <> nil then
    for Item in Group.Items do
    begin
      if Item.Kind <> xnElement then Continue;
      I := IndexStr(Word_(Item, 'lang'), Scripts);
      if I < 0 then Continue;
      Script := I;
      for Deep in Item.Items do
        if (Deep.Kind = xnElement) and (LocalName(Deep) = 'font') then
        begin
          I := Length(FDocument.Fonts[Script]);
          SetLength(FDocument.Fonts[Script], I + 1);
          FDocument.Fonts[Script][I].Name := Word_(Deep, 'face');
          FDocument.Fonts[Script][I].Kind := 1 + Ord(Word_(Deep, 'type') = 'HFT');
          FDocument.Fonts[Script][I].Substitute := Word_(ChildOf(Deep, 'substFont'), 'face');
          FDocument.FontIds[Script].Add(Num(Deep, 'id', I));
        end;
    end;
  Group := ChildOf(Refs, 'borderFills');
  if Group <> nil then
    for Item in Group.Items do
      if (Item.Kind = xnElement) and (LocalName(Item) = 'borderFill') then
        with FDocument do
        begin
          SetLength(BorderFills, Length(BorderFills) + 1);
          BorderFills[High(BorderFills)] := ReadBorderFill(Item);
          BorderFillIds.Add(Num(Item, 'id', Length(BorderFills)));
        end;
  Group := ChildOf(Refs, 'charProperties');
  if Group <> nil then
    for Item in Group.Items do
      if (Item.Kind = xnElement) and (LocalName(Item) = 'charPr') then
        with FDocument do
        begin
          SetLength(Looks, Length(Looks) + 1);
          Looks[High(Looks)] := ReadLook(Item);
          LookIds.Add(Num(Item, 'id', High(Looks)));
        end;
  Group := ChildOf(Refs, 'tabProperties');
  if Group <> nil then
    for Item in Group.Items do
      if (Item.Kind = xnElement) and (LocalName(Item) = 'tabPr') then
        with FDocument do
        begin
          SetLength(TabDefs, Length(TabDefs) + 1);
          TabDefs[High(TabDefs)] := ReadTabs(Item);
          TabIds.Add(Num(Item, 'id', High(TabDefs)));
        end;
  Group := ChildOf(Refs, 'numberings');
  if Group <> nil then
    for Item in Group.Items do
      if (Item.Kind = xnElement) and (LocalName(Item) = 'numbering') then
        with FDocument do
        begin
          SetLength(Numberings, Length(Numberings) + 1);
          with Numberings[High(Numberings)] do
          begin
            Start := Num(Item, 'start') and $FFFF;
            for I := 0 to 9 do
              Levels[I].Start := 1;
            for Deep in Item.Items do
              if (Deep.Kind = xnElement) and (LocalName(Deep) = 'paraHead') then
              begin
                Level := Num(Deep, 'level', 1) - 1;
                if (Level >= 0) and (Level <= 9) then
                  ReadLevel(Deep, Levels[Level]);
              end;
          end;
          NumberingIds.Add(Num(Item, 'id', Length(Numberings)));
        end;
  Group := ChildOf(Refs, 'bullets');
  if Group <> nil then
    for Item in Group.Items do
      if (Item.Kind = xnElement) and (LocalName(Item) = 'bullet') then
        with FDocument do
        begin
          SetLength(Bullets, Length(Bullets) + 1);
          Bullets[High(Bullets)].Sign := Word_(Item, 'char');
          Bullets[High(Bullets)].CheckedSign := Word_(Item, 'checkedChar');
          Bullets[High(Bullets)].Picture := PictureNumber(Word_(ChildOf(Item, 'img'),
            'binaryItemIDRef'));
          ReadLevel(ChildOf(Item, 'paraHead'), Bullets[High(Bullets)].Head);
          BulletIds.Add(Num(Item, 'id', Length(Bullets)));
        end;
  Group := ChildOf(Refs, 'paraProperties');
  if Group <> nil then
    for Item in Group.Items do
      if (Item.Kind = xnElement) and (LocalName(Item) = 'paraPr') then
        with FDocument do
        begin
          SetLength(ParaLooks, Length(ParaLooks) + 1);
          ParaLooks[High(ParaLooks)] := ReadParaLook(Item);
          ParaLookIds.Add(Num(Item, 'id', High(ParaLooks)));
        end;
  Group := ChildOf(Refs, 'styles');
  if Group <> nil then
    for Item in Group.Items do
      if (Item.Kind = xnElement) and (LocalName(Item) = 'style') then
        with FDocument do
        begin
          SetLength(Styles, Length(Styles) + 1);
          with Styles[High(Styles)] do
          begin
            Name := Word_(Item, 'name');
            EnglishName := Word_(Item, 'engName');
            Kind := Ord(Word_(Item, 'type') = 'CHAR');
            ParaLook := Max(0, ParaLookIds.Find(Num(Item, 'paraPrIDRef'), 0));
            Look := Max(0, LookIds.Find(Num(Item, 'charPrIDRef'), 0));
            Next := Num(Item, 'nextStyleIDRef') and $FF;
            Language := SmallInt(Num(Item, 'langID', 1042) and $FFFF);
          end;
          StyleIds.Add(Num(Item, 'id', High(Styles)));
        end;
end;

{ The text }

function UnitsOfXml(const Raw: string): UnicodeString;
var
  I: Integer;
begin
  Result := UTF8Decode(DecodeXmlText(Raw));
  for I := 1 to Length(Result) do
    if Result[I] < ' ' then
      Result[I] := ' ';
end;

procedure AddMark(Para: THwpPara; const Xml: string);
begin
  SetLength(Para.Marks, Length(Para.Marks) + 1);
  Para.Marks[High(Para.Marks)].Pos := Length(Para.Text);
  Para.Marks[High(Para.Marks)].Xml := Xml;
end;

procedure OpenRange(Para: THwpPara; Tag: LongWord);
begin
  SetLength(Para.Ranges, Length(Para.Ranges) + 1);
  Para.Ranges[High(Para.Ranges)].Start := Length(Para.Text);
  Para.Ranges[High(Para.Ranges)].Finish := -1;
  Para.Ranges[High(Para.Ranges)].Tag := Tag;
end;

procedure CloseRange(Para: THwpPara; Kind: Integer);
var
  I: Integer;
begin
  for I := High(Para.Ranges) downto 0 do
    if (Para.Ranges[I].Finish < 0) and (Para.Ranges[I].Tag shr 24 = LongWord(Kind)) then
    begin
      Para.Ranges[I].Finish := Length(Para.Text);
      Exit;
    end;
end;

procedure TXmlReader.ReadLetters(Para: THwpPara; Node: TXmlNode);
var
  Item: TXmlNode;
  Raw: string;
begin
  for Item in Node.Items do
    case Item.Kind of
      xnText: Para.Text := Para.Text + UnitsOfXml(Item.Raw);
      xnMarkup:
        if Copy(Item.Raw, 1, 9) = '<![CDATA[' then
        begin
          Raw := Copy(Item.Raw, 10, Length(Item.Raw) - 12);
          Para.Text := Para.Text + UTF8Decode(Raw);
        end;
      xnElement:
        case IndexStr(LocalName(Item), ['tab', 'lineBreak', 'nbSpace', 'fwSpace', 'hyphen',
          'hypen', 'titleMark', 'markpenBegin', 'markpenEnd', 'insertBegin', 'insertEnd',
          'deleteBegin', 'deleteEnd']) of
          0: Para.Text := Para.Text + TabUnits(Num(Item, 'width'), Num(Item, 'leader'),
              Num(Item, 'type'));
          1: Para.Text := Para.Text + #10;
          2: Para.Text := Para.Text + WideChar(30);
          3: Para.Text := Para.Text + WideChar(31);
          4, 5: Para.Text := Para.Text + WideChar(24);
          6:
            if Flag(Item, 'ignore') then
              Para.Text := Para.Text + ControlUnits(8, idTitleOff)
            else
              Para.Text := Para.Text + ControlUnits(8, idTitleOn);
          7: OpenRange(Para, $02000000 or ColorOf(Item, 'color', $FFFF) and $FFFFFF);
          8: CloseRange(Para, 2);
          9..12:
            begin
              AddMark(Para, Source(Item).Text);
              if LocalName(Item) = 'deleteBegin' then
                OpenRange(Para, $20000000)
              else if LocalName(Item) = 'deleteEnd' then
                CloseRange(Para, $20);
            end;
        else
          AddMark(Para, Source(Item).Text);
        end;
    end;
end;

procedure TXmlReader.AddControl(Para: THwpPara; Node: TXmlNode; Control: THwpControl);
begin
  Control.Source := Source(Node);
  SetLength(Para.Controls, Length(Para.Controls) + 1);
  Para.Controls[High(Para.Controls)] := Control;
  Control.Para := Para;
  Para.Text := Para.Text + ControlUnits(Control.Code, Control.Id);
end;

procedure TXmlReader.ReadObject(Control: THwpObject; Node: TXmlNode);
var
  Item, List: TXmlNode;
begin
  Control.InstanceId := LongWord(Num(Node, 'id'));
  Control.ZOrder := Num(Node, 'zOrder');
  Control.SetBits(21, 7, CodeOf(Word_(Node, 'textWrap'), Wraps));
  Control.SetBits(24, 3, CodeOf(Word_(Node, 'textFlow'), Flows));
  Control.SetBits(26, 7, CodeOf(Word_(Node, 'numberingType'), ['NONE', 'PICTURE', 'TABLE',
    'EQUATION']));
  Item := ChildOf(Node, 'sz');
  Control.Width := Num(Item, 'width');
  Control.Height := Num(Item, 'height');
  Control.SetBits(15, 7, CodeOf(Word_(Item, 'widthRelTo'), WidthRels, 4));
  Control.SetBits(18, 3, CodeOf(Word_(Item, 'heightRelTo'), HeightRels, 2));
  Control.SetBits(20, 1, Ord(Flag(Item, 'protect')));
  Item := ChildOf(Node, 'pos');
  Control.SetBits(0, 1, Ord(Flag(Item, 'treatAsChar')));
  Control.SetBits(2, 1, Ord(Flag(Item, 'affectLSpacing')));
  Control.SetBits(13, 1, Ord(Flag(Item, 'flowWithText')));
  Control.SetBits(14, 1, Ord(Flag(Item, 'allowOverlap')));
  Control.SetBits(3, 3, CodeOf(Word_(Item, 'vertRelTo'), VertRels));
  Control.SetBits(8, 3, CodeOf(Word_(Item, 'horzRelTo'), HorzRels));
  Control.SetBits(5, 7, CodeOf(Word_(Item, 'vertAlign'), VertAligns));
  Control.SetBits(10, 7, CodeOf(Word_(Item, 'horzAlign'), HorzAligns));
  Control.OffsetY := Num(Item, 'vertOffset');
  Control.OffsetX := Num(Item, 'horzOffset');
  Item := ChildOf(Node, 'outMargin');
  Control.Margins[0] := SmallInt(Num(Item, 'left') and $FFFF);
  Control.Margins[1] := SmallInt(Num(Item, 'right') and $FFFF);
  Control.Margins[2] := SmallInt(Num(Item, 'top') and $FFFF);
  Control.Margins[3] := SmallInt(Num(Item, 'bottom') and $FFFF);
  Item := ChildOf(Node, 'shapeComment');
  if Item <> nil then
    Control.Description := AllText(Item);
  Item := ChildOf(Node, 'caption');
  if Item <> nil then
  begin
    Control.Caption := THwpCaption.Create(Control);
    Control.Caption.Side := CodeOf(Word_(Item, 'side'), Sides, 3);
    Control.Caption.FullSize := Flag(Item, 'fullSz');
    Control.Caption.Width := Num(Item, 'width');
    Control.Caption.Gap := Num(Item, 'gap', 850);
    Control.Caption.MaxWidth := Num(Item, 'lastWidth');
    List := ChildOf(Item, 'subList');
    Control.Caption.ListAttr := LongWord(CodeOf(Word_(List, 'vertAlign'), VertAligns)) shl 21;
    ReadParas(Control.Caption.List, List);
  end;
end;

function DirectionOf(List: TXmlNode): LongWord;
begin
  Result := LongWord(CodeOf(Word_(List, 'textDirection'), ['HORIZONTAL', 'VERTICAL',
    'VERTICALALL'])) shl 16 or
    LongWord(CodeOf(Word_(List, 'lineWrap'), ['BREAK', 'SQUEEZE', 'KEEP'])) shl 19 or
    LongWord(Min(2, CodeOf(Word_(List, 'vertAlign'), VertAligns))) shl 21;
end;

function TXmlReader.ReadTable(Node: TXmlNode): THwpTable;
var
  Row, Item, Part: TXmlNode;
  Cell: THwpCell;
begin
  Result := THwpTable.Create(idTable);
  ReadObject(Result, Node);
  Result.TableAttr := LongWord(CodeOf(Word_(Node, 'pageBreak'), ['NONE', 'TABLE', 'CELL'])) or
    LongWord(Ord(Flag(Node, 'repeatHeader'))) shl 2 or LongWord(Ord(Flag(Node, 'noAdjust'))) shl 3;
  Result.RowCount := EnsureRange(Num(Node, 'rowCnt'), 0, $FFFF);
  Result.ColCount := EnsureRange(Num(Node, 'colCnt'), 0, $FFFF);
  Result.CellSpacing := SmallInt(Num(Node, 'cellSpacing') and $FFFF);
  Result.BorderFill := FDocument.BorderFillIds.Find(Num(Node, 'borderFillIDRef'), -1) + 1;
  Item := ChildOf(Node, 'inMargin');
  Result.Padding[0] := SmallInt(Num(Item, 'left') and $FFFF);
  Result.Padding[1] := SmallInt(Num(Item, 'right') and $FFFF);
  Result.Padding[2] := SmallInt(Num(Item, 'top') and $FFFF);
  Result.Padding[3] := SmallInt(Num(Item, 'bottom') and $FFFF);
  Item := ChildOf(Node, 'cellzoneList');
  if Item <> nil then
    for Part in Item.Items do
      if (Part.Kind = xnElement) and (LocalName(Part) = 'cellzone') then
      begin
        SetLength(Result.Zones, Length(Result.Zones) + 1);
        with Result.Zones[High(Result.Zones)] do
        begin
          Row1 := Num(Part, 'startRowAddr');
          Col1 := Num(Part, 'startColAddr');
          Row2 := Num(Part, 'endRowAddr');
          Col2 := Num(Part, 'endColAddr');
          BorderFill := FDocument.BorderFillIds.Find(Num(Part, 'borderFillIDRef'), -1) + 1;
        end;
      end;
  for Row in Node.Items do
  begin
    if (Row.Kind <> xnElement) or (LocalName(Row) <> 'tr') then Continue;
    for Item in Row.Items do
    begin
      if (Item.Kind <> xnElement) or (LocalName(Item) <> 'tc') then Continue;
      Cell := THwpCell.Create(Result);
      SetLength(Result.Cells, Length(Result.Cells) + 1);
      Result.Cells[High(Result.Cells)] := Cell;
      Cell.Source := Source(Item);
      Cell.Name := Word_(Item, 'name');
      Cell.Flags := Ord(Flag(Item, 'hasMargin')) or Ord(Flag(Item, 'protect')) shl 1 or
        Ord(Flag(Item, 'header')) shl 2 or Ord(Flag(Item, 'editable')) shl 3;
      Cell.BorderFill := FDocument.BorderFillIds.Find(Num(Item, 'borderFillIDRef'), -1) + 1;
      Part := ChildOf(Item, 'cellAddr');
      Cell.Col := EnsureRange(Num(Part, 'colAddr'), 0, $FFFF);
      Cell.Row := EnsureRange(Num(Part, 'rowAddr'), 0, $FFFF);
      Part := ChildOf(Item, 'cellSpan');
      Cell.ColSpan := EnsureRange(Num(Part, 'colSpan', 1), 1, $FFFF);
      Cell.RowSpan := EnsureRange(Num(Part, 'rowSpan', 1), 1, $FFFF);
      Part := ChildOf(Item, 'cellSz');
      Cell.Width := Num(Part, 'width');
      Cell.Height := Num(Part, 'height');
      Part := ChildOf(Item, 'cellMargin');
      Cell.Margins[0] := SmallInt(Num(Part, 'left') and $FFFF);
      Cell.Margins[1] := SmallInt(Num(Part, 'right') and $FFFF);
      Cell.Margins[2] := SmallInt(Num(Part, 'top') and $FFFF);
      Cell.Margins[3] := SmallInt(Num(Part, 'bottom') and $FFFF);
      Part := ChildOf(Item, 'subList');
      Cell.ListAttr := DirectionOf(Part);
      ReadParas(Cell.List, Part);
      Result.RowCount := Max(Result.RowCount, Min($FFFF, Cell.Row + Cell.RowSpan));
      Result.ColCount := Max(Result.ColCount, Min($FFFF, Cell.Col + Cell.ColSpan));
    end;
  end;
end;

function ReadXmlMatrix(Node: TXmlNode): THwpMatrix;
var
  I: Integer;
begin
  for I := 0 to 5 do
    Result[I] := Real_(Node, 'e' + IntToStr(I + 1), Ord((I = 0) or (I = 4)));
end;

function MatrixAlong(const A, B: THwpMatrix): THwpMatrix;
begin
  Result[0] := A[0] * B[0] + A[1] * B[3];
  Result[1] := A[0] * B[1] + A[1] * B[4];
  Result[2] := A[0] * B[2] + A[1] * B[5] + A[2];
  Result[3] := A[3] * B[0] + A[4] * B[3];
  Result[4] := A[3] * B[1] + A[4] * B[4];
  Result[5] := A[3] * B[2] + A[4] * B[5] + A[5];
end;

function TXmlReader.ReadDrawing(Owner: THwpShape; Node: TXmlNode): THwpDrawing;
var
  Item, Part: TXmlNode;
  Sum, Scale: THwpMatrix;

  procedure Point(Item: TXmlNode; const NameX: string = 'x'; const NameY: string = 'y');
  begin
    SetLength(Result.Points, Length(Result.Points) + 1);
    Result.Points[High(Result.Points)].X := Num(Item, NameX);
    Result.Points[High(Result.Points)].Y := Num(Item, NameY);
  end;

begin
  Result := THwpDrawing.Create(hdUnknown);
  case IndexStr(LocalName(Node), ['rect', 'line', 'ellipse', 'arc', 'polygon', 'curve', 'pic',
    'ole', 'container', 'connectLine', 'textart', 'chart']) of
    0: Result.Kind := hdRect;
    1: Result.Kind := hdLine;
    2: Result.Kind := hdEllipse;
    3: Result.Kind := hdArc;
    4: Result.Kind := hdPolygon;
    5: Result.Kind := hdCurve;
    6: Result.Kind := hdPicture;
    7: Result.Kind := hdOle;
    8: Result.Kind := hdGroup;
    9: Result.Kind := hdConnector;
    10: Result.Kind := hdText;
    11: Result.Kind := hdChart;
  end;
  if Result.Kind = hdRect then
    Result.Round := EnsureRange(Num(Node, 'ratio'), 0, 100);
  if Result.Kind = hdArc then
    Result.Round := CodeOf(Word_(Node, 'type'), Arcs);
  if (Result.Kind = hdEllipse) and Flag(Node, 'hasArcPr') then
    Result.Round := 1 + CodeOf(Word_(Node, 'arcType'), Arcs);
  if Result.Kind = hdText then
    Result.ArtText := Word_(Node, 'text');
  if Result.Kind = hdOle then
    Result.Picture := PictureNumber(Word_(Node, 'binaryItemIDRef'));
  for Item in Node.Items do
  begin
    if Item.Kind <> xnElement then Continue;
    case IndexStr(LocalName(Item), ['offset', 'orgSz', 'curSz', 'flip', 'rotationInfo',
      'renderingInfo', 'lineShape', 'fillBrush', 'shadow', 'drawText', 'imgRect', 'imgClip',
      'imgDim', 'img', 'startPt', 'endPt', 'pt', 'seg', 'center', 'textartPr', 'extent']) of
      0:
        begin
          Result.X := Num(Item, 'x');
          Result.Y := Num(Item, 'y');
        end;
      1:
        begin
          Result.OwnWidth := Num(Item, 'width');
          Result.OwnHeight := Num(Item, 'height');
        end;
      2:
        begin
          Result.Width := Num(Item, 'width');
          Result.Height := Num(Item, 'height');
        end;
      3: Result.Flip := Ord(Flag(Item, 'horizontal')) or Ord(Flag(Item, 'vertical')) shl 1;
      4:
        begin
          Result.Angle := SmallInt(Num(Item, 'angle') and $FFFF);
          Result.CenterX := Num(Item, 'centerX');
          Result.CenterY := Num(Item, 'centerY');
        end;
      5:
        begin
          Sum := ReadXmlMatrix(ChildOf(Item, 'transMatrix'));
          Scale := ReadXmlMatrix(nil);
          for Part in Item.Items do
            if Part.Kind = xnElement then
              if LocalName(Part) = 'scaMatrix' then
                Scale := ReadXmlMatrix(Part)
              else if LocalName(Part) = 'rotMatrix' then
              begin
                Sum := MatrixAlong(MatrixAlong(Sum, ReadXmlMatrix(Part)), Scale);
                Scale := ReadXmlMatrix(nil);
              end;
          Result.Matrix := Sum;
        end;
      6:
        begin
          Result.LineColor := ColorOf(Item, 'color');
          Result.LineWidth := Num(Item, 'width');
          Result.LineAttr := LongWord(CodeOf(Word_(Item, 'style'), LineKinds)) or
            LongWord(Ord(Word_(Item, 'endCap') = 'FLAT')) shl 6 or
            LongWord(CodeOf(Word_(Item, 'headStyle'), LineEnds)) shl 10 or
            LongWord(CodeOf(Word_(Item, 'tailStyle'), LineEnds)) shl 16 or
            LongWord(CodeOf(Word_(Item, 'headSz'), EndSizes)) shl 22 or
            LongWord(CodeOf(Word_(Item, 'tailSz'), EndSizes)) shl 26 or
            LongWord(Ord(Flag(Item, 'headfill'))) shl 30 or
            LongWord(Ord(Flag(Item, 'tailfill'))) shl 31;
        end;
      7: Result.Fill := ReadFill(Item);
      8:
        begin
          Result.ShadowKind := CodeOf(Word_(Item, 'type'), ['NONE', 'PARELLEL_LEFTTOP',
            'PARELLEL_RIGHTTOP', 'PARELLEL_LEFTBOTTOM', 'PARELLEL_RIGHTBOTTOM']);
          Result.ShadowColor := ColorOf(Item, 'color');
          Result.ShadowX := Num(Item, 'offsetX');
          Result.ShadowY := Num(Item, 'offsetY');
        end;
      9:
        begin
          Result.NeedText(Owner);
          Part := ChildOf(Item, 'subList');
          Result.TextAlign := Min(2, CodeOf(Word_(Part, 'vertAlign'), VertAligns));
          ReadParas(Result.Text, Part);
          Part := ChildOf(Item, 'textMargin');
          Result.TextMargins[0] := SmallInt(Num(Part, 'left') and $FFFF);
          Result.TextMargins[1] := SmallInt(Num(Part, 'right') and $FFFF);
          Result.TextMargins[2] := SmallInt(Num(Part, 'top') and $FFFF);
          Result.TextMargins[3] := SmallInt(Num(Part, 'bottom') and $FFFF);
        end;
      10:
        for Part in Item.Items do
          if Part.Kind = xnElement then
            Point(Part);
      11:
        begin
          Result.CropLeft := Num(Item, 'left');
          Result.CropRight := Num(Item, 'right');
          Result.CropTop := Num(Item, 'top');
          Result.CropBottom := Num(Item, 'bottom');
        end;
      12:
        begin
          Result.PictureWidth := Num(Item, 'dimwidth');
          Result.PictureHeight := Num(Item, 'dimheight');
        end;
      13:
        begin
          Result.Picture := PictureNumber(Word_(Item, 'binaryItemIDRef'));
          Result.PictureBright := ShortInt(EnsureRange(Num(Item, 'bright'), -100, 100));
          Result.PictureContrast := ShortInt(EnsureRange(Num(Item, 'contrast'), -100, 100));
          Result.PictureEffect := CodeOf(Word_(Item, 'effect'), Effects);
          Result.Transparency := EnsureRange(Num(Item, 'alpha'), 0, 255) * 100 div 255;
        end;
      14, 15, 16, 18: Point(Item);
      17:
        begin
          if Result.Points = nil then
            Point(Item, 'x1', 'y1');
          Point(Item, 'x2', 'y2');
          SetLength(Result.Segments, Length(Result.Segments) + 1);
          Result.Segments[High(Result.Segments)] := Ord(Word_(Item, 'type') = 'CURVE');
        end;
      19: Result.ArtFont := Word_(Item, 'fontName');
      20:
        begin
          Result.PictureWidth := Num(Item, 'x');
          Result.PictureHeight := Num(Item, 'y');
        end;
    else
      { The other points of an ellipse and an arc, and the corners of a rectangle }
      if (LocalName(Item) = 'ax1') or (LocalName(Item) = 'ax2') or
        (Pos('start', LocalName(Item)) = 1) or (Pos('end', LocalName(Item)) = 1) or
        (LocalName(Item) = 'pt0') or (LocalName(Item) = 'pt1') or (LocalName(Item) = 'pt2') or
        (LocalName(Item) = 'pt3') then
        Point(Item)
      else if IndexStr(LocalName(Item), ['rect', 'line', 'ellipse', 'arc', 'polygon', 'curve',
        'pic', 'ole', 'container', 'connectLine', 'textart']) >= 0 then
      begin
        SetLength(Result.Items, Length(Result.Items) + 1);
        Result.Items[High(Result.Items)] := ReadDrawing(Owner, Item);
      end;
    end;
  end;
  if (Result.Width = 0) and (Result.Height = 0) then
  begin
    Result.Width := Result.OwnWidth;
    Result.Height := Result.OwnHeight;
  end;
end;

function TXmlReader.ReadSection(Node: TXmlNode): THwpSectionDef;

  function NoteLook(const Name: string; IsEnd: Boolean): THwpNoteLook;
  var
    Note, Item: TXmlNode;
  begin
    Result := HwpNoteLookDefault(IsEnd);
    Note := ChildOf(Node, Name);
    if Note = nil then Exit;
    Item := ChildOf(Note, 'autoNumFormat');
    Result.Attr := LongWord(CodeOf(Word_(Item, 'type'), Numbers)) or
      LongWord(Ord(Flag(Item, 'supscript'))) shl 12;
    Result.UserSign := FirstLetter(Word_(Item, 'userChar'));
    Result.Prefix := FirstLetter(Word_(Item, 'prefixChar'));
    Result.Suffix := FirstLetter(Word_(Item, 'suffixChar'));
    Item := ChildOf(Note, 'noteLine');
    Result.LineLength := Num(Item, 'length', Result.LineLength);
    Result.LineKind := CodeOf(Word_(Item, 'type'), LineKinds);
    Result.LineWidth := WidthOf(Item, 'width');
    Result.LineColor := ColorOf(Item, 'color');
    Item := ChildOf(Note, 'noteSpacing');
    Result.Between := SmallInt(Num(Item, 'betweenNotes') and $FFFF);
    Result.LineBelow := SmallInt(Num(Item, 'belowLine') and $FFFF);
    Result.LineAbove := SmallInt(Num(Item, 'aboveLine') and $FFFF);
    Item := ChildOf(Note, 'numbering');
    Result.Start := Num(Item, 'newNum', 1) and $FFFF;
    Result.Attr := Result.Attr or LongWord(CodeOf(Word_(Item, 'type'),
      ['CONTINUOUS', 'ON_SECTION', 'ON_PAGE'])) shl 10;
    Item := ChildOf(Note, 'placement');
    Result.Attr := Result.Attr or LongWord(CodeOf(Word_(Item, 'place'),
      ['EACH_COLUMN', 'MERGED_COLUMN', 'RIGHT_MOST_COLUMN'])) shl 8 or
      LongWord(Ord(Flag(Item, 'beneathText'))) shl 13;
    if IsEnd then
      Result.Attr := Result.Attr and not LongWord($300) or
        LongWord(CodeOf(Word_(Item, 'place'), ['END_OF_DOCUMENT', 'END_OF_SECTION'])) shl 8;
  end;

var
  Item, Part: TXmlNode;
  I, J: Integer;
  Name: string;
  Data: TBytes;
  Master: THwpMaster;
  Text: RawByteString;
  To_: THwpBytes;
begin
  Result := THwpSectionDef.Create(idSection);
  Result.ColumnGap := SmallInt(Num(Node, 'spaceColumns', 1134) and $FFFF);
  Result.TabStop := Num(Node, 'tabStop', 8000);
  Result.Outline := FDocument.NumberingIds.Find(Num(Node, 'outlineShapeIDRef'), -1) + 1;
  Item := ChildOf(Node, 'grid');
  Result.LineGrid := SmallInt(Num(Item, 'lineGrid') and $FFFF);
  Result.LetterGrid := SmallInt(Num(Item, 'charGrid') and $FFFF);
  Item := ChildOf(Node, 'startNum');
  Result.FirstPage := Num(Item, 'page') and $FFFF;
  Result.FirstPicture := Num(Item, 'pic') and $FFFF;
  Result.FirstTable := Num(Item, 'tbl') and $FFFF;
  Result.FirstEquation := Num(Item, 'equation') and $FFFF;
  Result.Flags := LongWord(CodeOf(Word_(Item, 'pageStartsOn'), ['BOTH', 'ODD', 'EVEN'])) shl 20;
  Item := ChildOf(Node, 'visibility');
  Result.Flags := Result.Flags or Ord(Flag(Item, 'hideFirstHeader')) or
    Ord(Flag(Item, 'hideFirstFooter')) shl 1 or Ord(Flag(Item, 'hideFirstMasterPage')) shl 2 or
    Ord(Word_(Item, 'border') = 'HIDE_FIRST') shl 3 or
    Ord(Word_(Item, 'fill') = 'HIDE_FIRST') shl 4 or
    Ord(Flag(Item, 'hideFirstPageNum')) shl 5 or
    Ord(Word_(Item, 'border') = 'SHOW_FIRST') shl 8 or
    Ord(Word_(Item, 'fill') = 'SHOW_FIRST') shl 9 or
    LongWord(Ord(Flag(Item, 'hideFirstEmptyLine'))) shl 19;
  Item := ChildOf(Node, 'pagePr');
  Result.Page := DefaultHwpPage;
  if Item <> nil then
  begin
    Result.Page.Width := Num(Item, 'width', 59528);
    Result.Page.Height := Num(Item, 'height', 84188);
    { WIDELY means that the paper is not turned. }
    Result.Page.Attr := Ord(Word_(Item, 'landscape') = 'NARROWLY') or
      CodeOf(Word_(Item, 'gutterType'), ['LEFT_ONLY', 'LEFT_RIGHT', 'TOP_BOTTOM']) shl 1;
    Item := ChildOf(Item, 'margin');
    Result.Page.Left := Num(Item, 'left');
    Result.Page.Right := Num(Item, 'right');
    Result.Page.Top := Num(Item, 'top');
    Result.Page.Bottom := Num(Item, 'bottom');
    Result.Page.Header := Num(Item, 'header');
    Result.Page.Footer := Num(Item, 'footer');
    Result.Page.Gutter := Num(Item, 'gutter');
  end;
  Result.Footnotes := NoteLook('footNotePr', False);
  Result.Endnotes := NoteLook('endNotePr', True);
  for Item in Node.Items do
  begin
    if Item.Kind <> xnElement then Continue;
    Name := LocalName(Item);
    if Name = 'pageBorderFill' then
    begin
      I := CodeOf(Word_(Item, 'type'), PageKinds);
      Result.Borders[I].BorderFill :=
        FDocument.BorderFillIds.Find(Num(Item, 'borderFillIDRef'), -1) + 1;
      Result.Borders[I].Attr := Ord(Word_(Item, 'textBorder') = 'PAPER') or
        Ord(Flag(Item, 'headerInside')) shl 1 or Ord(Flag(Item, 'footerInside')) shl 2 or
        CodeOf(Word_(Item, 'fillArea'), ['PAPER', 'PAGE', 'BORDER']) shl 3;
      Part := ChildOf(Item, 'offset');
      for J := 0 to 3 do
        Result.Borders[I].Offsets[J] := SmallInt(Num(Part, LowerCase(Sides[J])) and $FFFF);
    end
    else if Name = 'masterPage' then
    begin
      Name := 'Contents/' + Word_(Item, 'idRef') + '.xml';
      if not FDocument.Zip.Read(Name, Data) then Continue;
      Text := FText;
      FText := TextOfBytes(Data);
      Part := FPool.Parse(FText);
      Master := THwpMaster.Create(Result);
      SetLength(Result.Masters, Length(Result.Masters) + 1);
      Result.Masters[High(Result.Masters)] := Master;
      Master.Part := Name;
      Master.Pages := CodeOf(Word_(Part, 'type'), PageKinds);
      Master.Extra := IndexStr(Word_(Part, 'type'), PageKinds) < 0;
      Master.Overlaps := Flag(Part, 'pageDuplicate');
      Part := ChildOf(Part, 'subList');
      Master.Width := Num(Part, 'textWidth');
      Master.Height := Num(Part, 'textHeight');
      ReadParas(Master.List, Part);
      FText := Text;
    end;
  end;
  To_.Clear;
  To_.U32(Result.Flags);
  To_.U16(Result.ColumnGap);
  To_.U16(Result.LineGrid);
  To_.U16(Result.LetterGrid);
  To_.U32(Result.TabStop);
  To_.U16(Result.Outline);
  To_.U16(Result.FirstPage);
  To_.U16(Result.FirstPicture);
  To_.U16(Result.FirstTable);
  To_.U16(Result.FirstEquation);
  Result.Data := To_.Text;
end;

function TXmlReader.ReadColumns(Node: TXmlNode): THwpColumnDef;
var
  Item: TXmlNode;
begin
  Result := THwpColumnDef.Create(idColumns);
  Result.Kind := CodeOf(Word_(Node, 'type'), ColumnKinds);
  Result.Count := EnsureRange(Num(Node, 'colCount', 1), 1, 255);
  Result.Direction := CodeOf(Word_(Node, 'layout'), ColumnLayouts);
  Result.SameWidth := Flag(Node, 'sameSz', True);
  Result.Gap := Num(Node, 'sameGap');
  for Item in Node.Items do
    if Item.Kind = xnElement then
      if LocalName(Item) = 'colSz' then
      begin
        SetLength(Result.Widths, Length(Result.Widths) + 1);
        SetLength(Result.Gaps, Length(Result.Widths));
        Result.Widths[High(Result.Widths)] := Num(Item, 'width');
        Result.Gaps[High(Result.Gaps)] := Num(Item, 'gap');
      end
      else if LocalName(Item) = 'colLine' then
      begin
        Result.LineKind := CodeOf(Word_(Item, 'type'), LineKinds);
        Result.LineWidth := WidthOf(Item, 'width');
        Result.LineColor := ColorOf(Item, 'color');
      end;
  if Length(Result.Widths) <> Result.Count then
    Result.SameWidth := True;
  Result.Pack;
end;

function TXmlReader.ReadField(Node: TXmlNode): THwpField;
var
  Item, Part: TXmlNode;
  To_: THwpBytes;
begin
  Result := THwpField.Create(FieldIds[CodeOf(Word_(Node, 'type'), FieldNames, 15)]);
  Result.Name := Word_(Node, 'name');
  Result.FieldId := LongWord(Num(Node, 'id'));
  Item := ChildOf(Node, 'parameters');
  if Item <> nil then
    for Part in Item.Items do
      if Part.Kind = xnElement then
        if Word_(Part, 'name') = 'Command' then
          Result.Command := AllText(Part)
        else if Word_(Part, 'name') = 'Prop' then
          Result.Properties := LongWord(StrToInt64Def(Trim(AllText(Part)), 0));
  To_.Clear;
  To_.U32(Result.Properties);
  { Hancom says these here for what a user fills in and for what is counted. }
  if Result.Id = idFieldClick then
    To_.U8(9)
  else if HwpIdText(Result.Id) = '%fmu' then
    To_.U8(8)
  else
    To_.U8(0);
  To_.Words(Result.Command);
  To_.U32(Result.FieldId);
  To_.U32(0);
  Result.Data := To_.Text;
end;

procedure TXmlReader.ReadInside(Para: THwpPara; Node: TXmlNode);
var
  Item, Part: TXmlNode;
  Text: THwpText;
  Equation: THwpEquation;
  Shape: THwpShape;
  Form: THwpForm;
  Plain: THwpControl;
  To_: THwpBytes;
  I: Integer;
  Name: string;
  Units: UnicodeString;

  procedure Simple(Id: LongWord);
  begin
    Plain := NewHwpControl(Id);
    Plain.Data := To_.Text;
    AddControl(Para, Node, Plain);
  end;

  procedure Letter(const Attribute: string; Format: TXmlNode);
  begin
    To_.U16(Ord(FirstLetter(Word_(Format, Attribute))));
  end;

begin
  To_.Clear;
  Name := LocalName(Node);
  case IndexStr(Name, ['secPr', 'ctrl', 'colPr', 't', 'tbl', 'equation', 'fieldBegin',
    'fieldEnd', 'header', 'footer', 'footNote', 'endNote', 'hiddenComment', 'autoNum', 'newNum',
    'pageNum', 'pageHiding', 'pageNumCtrl', 'bookmark', 'indexmark', 'compose', 'dutmal',
    'switch', 'markpenBegin', 'markpenEnd', 'linesegarray']) of
    0: AddControl(Para, Node, ReadSection(Node));
    1:
      for Item in Node.Items do
        if Item.Kind = xnElement then
          ReadInside(Para, Item);
    2: AddControl(Para, Node, ReadColumns(Node));
    3: ReadLetters(Para, Node);
    4: AddControl(Para, Node, ReadTable(Node));
    5:
      begin
        Equation := THwpEquation.Create(idEquation);
        ReadObject(Equation, Node);
        Item := ChildOf(Node, 'script');
        if Item <> nil then
          Equation.Script := AllText(Item);
        Equation.FontSize := Num(Node, 'baseUnit', 1000);
        Equation.Baseline := SmallInt(Num(Node, 'baseLine', 85) and $FFFF);
        Equation.Color := ColorOf(Node, 'textColor');
        Equation.Version := Word_(Node, 'version');
        Equation.Font := Word_(Node, 'font');
        AddControl(Para, Node, Equation);
      end;
    6: AddControl(Para, Node, ReadField(Node));
    7:
      begin
        { The end of a field is no control, but what it ends is kept in its units. }
        Units := ControlUnits(4, idFieldUnknown);
        { One that began in an earlier paragraph says its kind itself. }
        for I := 0 to High(FieldIds) do
          if FieldIds[I] = LongWord(Num(Node, 'fieldid')) then
            Units := ControlUnits(4, FieldIds[I]);
        for I := High(Para.Controls) downto 0 do
          if (Para.Controls[I] is THwpField) and (THwpField(Para.Controls[I]).FieldId =
            LongWord(Num(Node, 'beginIDRef'))) then
          begin
            Units := ControlUnits(4, Para.Controls[I].Id);
            Break;
          end;
        Units[4] := WideChar(LongWord(Num(Node, 'beginIDRef')) and $FFFF);
        Units[5] := WideChar(LongWord(Num(Node, 'beginIDRef')) shr 16);
        Units[6] := WideChar(LongWord(Num(Node, 'fieldid')) and $FFFF);
        Units[7] := WideChar(LongWord(Num(Node, 'fieldid')) shr 16);
        Para.Text := Para.Text + Units;
      end;
    8..12:
      begin
        case IndexStr(Name, ['header', 'footer', 'footNote', 'endNote']) of
          0: Text := THwpText.Create(idHeader);
          1: Text := THwpText.Create(idFooter);
          2: Text := THwpText.Create(idFootnote);
          3: Text := THwpText.Create(idEndnote);
        else
          Text := THwpText.Create(idComment);
        end;
        Part := ChildOf(Node, 'subList');
        case Text.Id of
          idHeader, idFooter:
            begin
              To_.U32(CodeOf(Word_(Node, 'applyPageType'), PageKinds));
              To_.U32(Num(Node, 'id'));
            end;
          idFootnote, idEndnote:
            begin
              To_.U32(Num(Node, 'number', 1));
              To_.U16(Num(Node, 'prefixChar'));
              To_.U16(Num(Node, 'suffixChar'));
              To_.U32(0);
              To_.U32(Num(Node, 'instId'));
            end;
        end;
        Text.Data := To_.Text;
        To_.Clear;
        To_.U16(1);
        To_.U32(DirectionOf(Part));
        To_.U16(0);
        To_.U32(Num(Part, 'textWidth'));
        To_.U32(Num(Part, 'textHeight'));
        To_.U16(0);
        Text.ListData := To_.Text;
        AddControl(Para, Node, Text);
        ReadParas(Text.List, Part);
      end;
    13:
      begin
        Part := ChildOf(Node, 'autoNumFormat');
        To_.U32(CodeOf(Word_(Node, 'numType'), NumberOf) or
          CodeOf(Word_(Part, 'type'), Numbers) shl 4 or Ord(Flag(Part, 'supscript')) shl 12);
        To_.U16(Num(Node, 'num', 1));
        Letter('userChar', Part);
        Letter('prefixChar', Part);
        Letter('suffixChar', Part);
        Simple(idAutoNumber);
      end;
    14:
      begin
        To_.U32(CodeOf(Word_(Node, 'numType'), NumberOf));
        To_.U16(Num(Node, 'num', 1));
        Simple(idNewNumber);
      end;
    15:
      begin
        To_.U32(CodeOf(Word_(Node, 'formatType'), Numbers) or
          CodeOf(Word_(Node, 'pos'), NumberPlaces) shl 8);
        To_.U16(0);
        To_.U16(0);
        To_.U16(0);
        Letter('sideChar', Node);
        Simple(idPageNumber);
      end;
    16:
      begin
        for I := 0 to 5 do
          if Flag(Node, Hides[I]) then
            Inc(FField, 1 shl I);
        To_.U32(FField);
        FField := 0;
        Simple(idPageHide);
      end;
    17:
      begin
        To_.U32(CodeOf(Word_(Node, 'pageStartsOn'), ['BOTH', 'EVEN', 'ODD']));
        Simple(idPageControl);
      end;
    18:
      begin
        To_.Words(Word_(Node, 'name'));
        Simple(idBookmark);
      end;
    19:
      begin
        Part := ChildOf(Node, 'firstKey');
        if Part <> nil then
          To_.Words(AllText(Part))
        else
          To_.U16(0);
        Part := ChildOf(Node, 'secondKey');
        if Part <> nil then
          To_.Words(AllText(Part))
        else
          To_.U16(0);
        To_.U16(0);
        Simple(idIndexMark);
      end;
    20:
      begin
        To_.Words(Word_(Node, 'composeText'));
        To_.U8(CodeOf(Word_(Node, 'circleType'), Circles));
        To_.U8(Num(Node, 'charSz'));
        To_.U8(CodeOf(Word_(Node, 'composeType'), ['SPREAD', 'OVERLAP']));
        To_.U8(Num(Node, 'charPrCnt'));
        for Part in Node.Items do
          if Part.Kind = xnElement then
            To_.U32(FDocument.LookIds.Find(Num(Part, 'prIDRef', -1), -1));
        Simple(idCompose);
      end;
    21:
      begin
        Part := ChildOf(Node, 'mainText');
        if Part <> nil then
          To_.Words(AllText(Part))
        else
          To_.U16(0);
        Part := ChildOf(Node, 'subText');
        if Part <> nil then
          To_.Words(AllText(Part))
        else
          To_.U16(0);
        To_.U32(CodeOf(Word_(Node, 'posType'), ['TOP', 'BOTTOM', 'CENTER']));
        To_.U32(Num(Node, 'szRatio'));
        To_.U32(Num(Node, 'option'));
        To_.U32(Num(Node, 'styleIDRef'));
        To_.U32(CodeOf(Word_(Node, 'align'), Aligns));
        Simple(idRuby);
      end;
    22:
      begin
        { A chart for new programs, and an object for old ones. All of it is one letter. }
        Part := ChildOf(Node, 'default');
        for Item in Node.Items do
          if (Item.Kind = xnElement) and (LocalName(Item) = 'case') then
            if ChildOf(Item, 'chart') <> nil then
              Part := Item;
        if Part = nil then Exit;
        I := Length(Para.Controls);
        for Item in Part.Items do
          if Item.Kind = xnElement then
            ReadInside(Para, Item);
        if Length(Para.Controls) > I then
          Para.Controls[I].Source := Source(Node);
      end;
    23: OpenRange(Para, $02000000 or ColorOf(Node, 'color', $FFFF) and $FFFFFF);
    24: CloseRange(Para, 2);
    25: ;
  else
    I := IndexStr(Name, ['btn', 'checkBtn', 'comboBox', 'radioBtn', 'edit']);
    if I >= 0 then
    begin
      Form := THwpForm.Create(idForm);
      ReadObject(Form, Node);
      Form.Kind := I;
      Form.Caption_ := Word_(Node, 'caption');
      Form.Text := Word_(Node, 'selectedValue');
      Part := ChildOf(Node, 'text');
      if Part <> nil then
        Form.Text := AllText(Part);
      Form.Checked := Word_(Node, 'value') = 'CHECKED';
      Form.ForeColor := ColorOf(Node, 'foreColor');
      Form.BackColor := ColorOf(Node, 'backColor', NoHwpColor);
      AddControl(Para, Node, Form);
    end
    else if ChildOf(Node, 'sz') <> nil then
    begin
      Shape := THwpShape.Create(idShape);
      ReadObject(Shape, Node);
      Shape.Drawing := ReadDrawing(Shape, Node);
      AddControl(Para, Node, Shape);
    end
    else
      AddMark(Para, Source(Node).Text);
  end;
end;

function TXmlReader.ReadPara(Node: TXmlNode): THwpPara;
var
  Run, Item: TXmlNode;
  I, Shift, HasSection: Integer;
begin
  Result := THwpPara.Create;
  Result.Source := Source(Node);
  Result.Look := FDocument.ParaLookIds.Find(Num(Node, 'paraPrIDRef'), 0);
  Result.Style := FDocument.StyleIds.Find(Num(Node, 'styleIDRef'), 0);
  if Flag(Node, 'pageBreak') then
    Result.Breaks := 4;
  if Flag(Node, 'columnBreak') then
    Result.Breaks := Result.Breaks or 8;
  for Run in Node.Items do
  begin
    if Run.Kind <> xnElement then Continue;
    if LocalName(Run) = 'run' then
    begin
      SetLength(Result.Runs, Length(Result.Runs) + 1);
      Result.Runs[High(Result.Runs)].Start := Length(Result.Text);
      Result.Runs[High(Result.Runs)].Look := FDocument.LookIds.Find(Num(Run, 'charPrIDRef'), 0);
      for Item in Run.Items do
        if Item.Kind = xnElement then
          ReadInside(Result, Item);
    end
    else if LocalName(Run) = 'linesegarray' then
      for Item in Run.Items do
        if (Item.Kind = xnElement) and (LocalName(Item) = 'lineseg') then
        begin
          SetLength(Result.Lines, Length(Result.Lines) + 1);
          with Result.Lines[High(Result.Lines)] do
          begin
            Start := Num(Item, 'textpos');
            Y := Num(Item, 'vertpos');
            Height := Num(Item, 'vertsize');
            TextHeight := Num(Item, 'textheight');
            Baseline := Num(Item, 'baseline');
            Spacing := Num(Item, 'spacing');
            X := Num(Item, 'horzpos');
            Width := Num(Item, 'horzsize');
            Flags := LongWord(Num(Item, 'flags'));
          end;
        end;
  end;
  for I := 0 to High(Result.Ranges) do
    if Result.Ranges[I].Finish < 0 then
      Result.Ranges[I].Finish := Length(Result.Text);
  if Result.Runs = nil then
    SetLength(Result.Runs, 1);
  Result.MergeRuns;
  { The definition of the section takes no place in the numbers of HWPX. }
  HasSection := 0;
  for I := 0 to High(Result.Controls) do
    if Result.Controls[I] is THwpSectionDef then
      HasSection := 8;
  Shift := HasSection;
  if Shift > 0 then
    for I := 1 to High(Result.Lines) do
      Inc(Result.Lines[I].Start, Shift);
end;

procedure TXmlReader.ReadParas(List: THwpList; Node: TXmlNode);
var
  Item: TXmlNode;
begin
  if Node <> nil then
    for Item in Node.Items do
      if (Item.Kind = xnElement) and (LocalName(Item) = 'p') then
        List.Add(ReadPara(Item));
  if List.Count = 0 then
  begin
    { There is always one to write in. }
    List.Add(THwpPara.Create);
    SetLength(List[0].Runs, 1);
  end;
end;

procedure TXmlReader.ReadPart(Section: THwpSection);
var
  Data: TBytes;
  Root, Item: TXmlNode;
begin
  FDocument.Zip.Read(Section.Path, Data);
  Section.Raw := TextOfBytes(Data);
  FText := Section.Raw;
  Root := FPool.Parse(FText);
  ReadParas(Section.List, Root);
  Section.TextStart := Root.EndTagStart;
  Section.TextFinish := Root.EndTagStart;
  for Item in Root.Items do
    if (Item.Kind = xnElement) and (LocalName(Item) = 'p') then
    begin
      Section.TextStart := Min(Section.TextStart, Item.Start);
      Section.TextFinish := Item.Finish;
    end;
end;

function ReadHwpx(const Bytes: TBytes): THwpDocument;
var
  Reader: TXmlReader;
  Data: TBytes;
  I: Integer;
begin
  Result := THwpDocument.Create;
  try
    Result.IsXml := True;
    try
      CheckZip(Bytes, DefaultZipLimits, True);
      Result.Zip := TZipArchive.Create(Bytes);
      Reader := TXmlReader.Create(Result);
      try
        Reader.ReadPackage;
        if not Result.Zip.Read(Result.InfoPath, Data) then
          raise EHwpFile.Create('한글 문서에 서식 정보가 없습니다.');
        Result.Info := TextOfBytes(Data);
        Reader.FText := Result.Info;
        Reader.ReadHead(Reader.FPool.Parse(Result.Info));
      finally
        Reader.Free;
      end;
      { Each part has nodes of its own, so that a long document does not hold all at once. }
      for I := 0 to High(Result.Sections) do
      begin
        Reader := TXmlReader.Create(Result);
        try
          Reader.ReadPart(Result.Sections[I]);
        finally
          Reader.Free;
        end;
      end;
      if (Result.Sections = nil) or (Result.Sections[0].List.Count = 0) then
        raise EHwpFile.Create('한글 문서에 본문이 없습니다.');
      Result.MarkLoaded;
    except
      on E: EZipError do
        raise EHwpFile.Create('한글 문서를 읽을 수 없습니다. 파일이 손상되었습니다.');
      on E: EXmlError do
        raise EHwpFile.Create('한글 문서를 읽을 수 없습니다. 파일이 손상되었습니다.');
    end;
  except
    Result.Free;
    raise;
  end;
end;

{ Writing }

const
  SpaceNames: array[0..14] of string = ('ha', 'hp', 'hp10', 'hs', 'hc', 'hh', 'hhs', 'hm', 'hpf',
    'dc', 'opf', 'ooxmlchart', 'hwpunitchar', 'epub', 'config');
  Spaces: array[0..14] of string = ('http://www.hancom.co.kr/hwpml/2011/app',
    'http://www.hancom.co.kr/hwpml/2011/paragraph',
    'http://www.hancom.co.kr/hwpml/2016/paragraph',
    'http://www.hancom.co.kr/hwpml/2011/section', 'http://www.hancom.co.kr/hwpml/2011/core',
    'http://www.hancom.co.kr/hwpml/2011/head', 'http://www.hancom.co.kr/hwpml/2011/history',
    'http://www.hancom.co.kr/hwpml/2011/master-page', 'http://www.hancom.co.kr/schema/2011/hpf',
    'http://purl.org/dc/elements/1.1/', 'http://www.idpf.org/2007/opf/',
    'http://www.hancom.co.kr/hwpml/2016/ooxmlchart',
    'http://www.hancom.co.kr/hwpml/2016/HwpUnitChar', 'http://www.idpf.org/2007/ops',
    'urn:oasis:names:tc:opendocument:xmlns:config:1.0');
  XmlHead = '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>';
  UnitCase = '<hp:switch><hp:case hp:required-namespace="' +
    'http://www.hancom.co.kr/hwpml/2016/HwpUnitChar">';
  DrawingNames: array[THwpDrawingKind] of string = ('', 'rect', 'line', 'ellipse', 'arc',
    'polygon', 'curve', 'pic', 'ole', 'container', 'connectLine', 'textart', '');

type
  { Puts pieces of XML one after another }
  TXmlText = record
  private
    FTo: THwpBytes;
  public
    procedure Clear;
    procedure Raw(const Xml: string);
    { <Name A="1" B="2">, with the names and the values in turn }
    procedure Open(const Name: string; const Pairs: array of const);
    procedure Close(const Name: string);
    { The same without anything in it }
    procedure Empty(const Name: string; const Pairs: array of const);
    function Text: string;
  end;

  TXmlWriter = class
  private
    FDocument: THwpDocument;
    { The document was read from HWPX, so what nobody touched stays as it is. }
    FKeeps: Boolean;
    FPool: TXmlPool;
    { The fields that are open, by the ids of their controls and of their own }
    FOpenIds, FOpenFields: array of LongWord;
    FNextField: LongWord;
    { New parts of the file }
    FParts: TNamedBytesArray;
    FMasterCount: Integer;
    function CanCopy(const Source: THwpSource): Boolean;
    function LookId(Index: Integer): Integer;
    function ParaLookId(Index: Integer): Integer;
    function BorderFillId(Number: Integer): Integer;
    function PictureId(Number: Integer): string;
    function FillXml(const Fill: THwpFill): string;
    function LookXml(Index: Integer): string;
    function ParaLookXml(Index: Integer): string;
    function BorderFillXml(Index: Integer): string;
    function TabsXml(Index: Integer): string;
    function LevelXml(const Level: THwpLevel; Number: Integer): string;
    function NumberingXml(Index: Integer): string;
    function BulletXml(Index: Integer): string;
    function StyleXml(Index: Integer): string;
    function HeadXml(const Old: string; const Known: THwpCounts): string;
    function ParasXml(List: THwpList): string;
    function ParaXml(Para: THwpPara): string;
    function ListXml(List: THwpList; Attr: LongWord; Width: Integer = 0;
      Height: Integer = 0): string;
    function ControlXml(Control: THwpControl): string;
    function NewControlXml(Control: THwpControl): string;
    function ObjectAttributes(Control: THwpObject): string;
    function ObjectInside(Control: THwpObject): string;
    function TableXml(Table: THwpTable): string;
    function DrawingXml(Drawing: THwpDrawing; Shape: THwpShape; Depth: Integer): string;
    function SectionXml(Section: THwpSectionDef): string;
    function FieldXml(Field: THwpField): string;
    function FieldEndXml(const Units: UnicodeString): string;
    procedure Merge(Old, New_: TXmlNode);
    procedure AddPart(const Name, Text: string);
  public
    constructor Create(Document: THwpDocument);
    destructor Destroy; override;
  end;

procedure TXmlText.Clear;
begin
  FTo.Clear;
end;

procedure TXmlText.Raw(const Xml: string);
begin
  FTo.Raw(Xml);
end;

function PairsText(const Pairs: array of const): string;
var
  I: Integer;
  Value: string;
begin
  Result := '';
  I := 0;
  while I < High(Pairs) do
  begin
    with Pairs[I + 1] do
      case VType of
        vtInteger: Value := IntToStr(VInteger);
        vtInt64: Value := IntToStr(VInt64^);
        vtQWord: Value := IntToStr(VQWord^);
        vtBoolean: Value := IntToStr(Ord(VBoolean));
        vtChar: Value := EscapeAttribute(VChar);
        vtAnsiString: Value := EscapeAttribute(string(VAnsiString));
      else
        Value := '';
      end;
    with Pairs[I] do
      case VType of
        vtAnsiString: Result := Result + ' ' + string(VAnsiString);
        vtChar: Result := Result + ' ' + VChar;
      end;
    Result := Result + '="' + Value + '"';
    Inc(I, 2);
  end;
end;

procedure TXmlText.Open(const Name: string; const Pairs: array of const);
begin
  FTo.Raw('<' + Name + PairsText(Pairs) + '>');
end;

procedure TXmlText.Close(const Name: string);
begin
  FTo.Raw('</' + Name + '>');
end;

procedure TXmlText.Empty(const Name: string; const Pairs: array of const);
begin
  FTo.Raw('<' + Name + PairsText(Pairs) + '/>');
end;

function TXmlText.Text: string;
begin
  Result := FTo.Text;
end;

function RealText(Value: Double): string;
var
  Format: TFormatSettings;
begin
  Format := DefaultFormatSettings;
  Format.DecimalSeparator := '.';
  Result := FloatToStrF(Value, ffFixed, 18, 6, Format);
  while (Pos('.', Result) > 0) and (Result[Length(Result)] in ['0', '.']) do
    if Result[Length(Result)] = '.' then
    begin
      SetLength(Result, Length(Result) - 1);
      Break;
    end
    else
      SetLength(Result, Length(Result) - 1);
  if Result = '-0' then
    Result := '0';
end;

function EscapeText(const Text: string): string;
begin
  Result := StringReplace(Text, '&', '&amp;', [rfReplaceAll]);
  Result := StringReplace(Result, '<', '&lt;', [rfReplaceAll]);
  Result := StringReplace(Result, '>', '&gt;', [rfReplaceAll]);
end;

function WidthText(Index: Integer): string;
begin
  Result := RealText(HwpLineWidths[EnsureRange(Index, 0, 15)]) + ' mm';
end;

function LetterOf(Code: Integer): string;
begin
  Result := '';
  if Code >= 32 then
    Result := UTF8Encode(UnicodeString(WideChar(Code)));
end;

{ All the names that a part can use }
function SpacesText: string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Spaces) do
    Result := Result + ' xmlns:' + SpaceNames[I] + '="' + Spaces[I] + '"';
end;

constructor TXmlWriter.Create(Document: THwpDocument);
begin
  inherited Create;
  FDocument := Document;
  FKeeps := Document.IsXml;
  FPool := TXmlPool.Create;
  FNextField := $60000000;
end;

destructor TXmlWriter.Destroy;
begin
  FPool.Free;
  inherited Destroy;
end;

procedure TXmlWriter.AddPart(const Name, Text: string);
begin
  SetLength(FParts, Length(FParts) + 1);
  FParts[High(FParts)] := NamedBytes(Name, Text);
end;

function TXmlWriter.CanCopy(const Source: THwpSource): Boolean;
begin
  Result := FKeeps and Source.IsGiven and Source.IsXml;
end;

function TXmlWriter.LookId(Index: Integer): Integer;
begin
  Result := FDocument.LookIds.IdOf(Index, 0);
end;

function TXmlWriter.ParaLookId(Index: Integer): Integer;
begin
  Result := FDocument.ParaLookIds.IdOf(Index, 0);
end;

function TXmlWriter.BorderFillId(Number: Integer): Integer;
begin
  Result := 0;
  if Number > 0 then
    Result := FDocument.BorderFillIds.IdOf(Number - 1, 1);
end;

function TXmlWriter.PictureId(Number: Integer): string;
begin
  Result := '';
  if (Number < 1) or (Number > Length(FDocument.Binaries)) then Exit;
  Result := FDocument.Binaries[Number - 1].Id;
  if Result = '' then
    if FDocument.Binaries[Number - 1].Kind = 2 then
      Result := 'ole' + IntToStr(Number)
    else
      Result := 'image' + IntToStr(Number);
end;

{ The head }

function TXmlWriter.FillXml(const Fill: THwpFill): string;
var
  To_: TXmlText;
  I: Integer;
  Name: string;
begin
  Result := '';
  if Fill.Kinds and 7 = 0 then Exit;
  To_.Clear;
  To_.Open('hc:fillBrush', []);
  if Fill.Kinds and 1 <> 0 then
    if Fill.Pattern >= 0 then
      To_.Empty('hc:winBrush', ['faceColor', ColorText(Fill.Color), 'hatchColor',
        ColorText(Fill.PatternColor), 'hatchStyle', NameOf(Fill.Pattern, Hatches), 'alpha',
        RealText(Fill.Alpha / 255)])
    else
      To_.Empty('hc:winBrush', ['faceColor', ColorText(Fill.Color), 'hatchColor',
        ColorText(Fill.PatternColor), 'alpha', RealText(Fill.Alpha / 255)]);
  if Fill.Kinds and 4 <> 0 then
  begin
    Name := NameOf(Fill.Ramp, Ramps);
    if Name = '' then
      Name := 'LINEAR';
    To_.Open('hc:gradation', ['type', Name, 'angle', Fill.Angle, 'centerX', Fill.CenterX,
      'centerY', Fill.CenterY, 'step', Fill.Steps, 'colorNum', Length(Fill.RampColors),
      'stepCenter', Fill.RampCenter, 'alpha', RealText(Fill.Alpha / 255)]);
    for I := 0 to High(Fill.RampColors) do
      To_.Empty('hc:color', ['value', ColorText(Fill.RampColors[I])]);
    To_.Close('hc:gradation');
  end;
  if (Fill.Kinds and 2 <> 0) and (PictureId(Fill.Picture) <> '') then
  begin
    To_.Open('hc:imgBrush', ['mode', NameOf(Fill.PictureMode, PictureModes)]);
    To_.Empty('hc:img', ['binaryItemIDRef', PictureId(Fill.Picture), 'bright', Fill.Bright,
      'contrast', Fill.Contrast, 'effect', NameOf(Fill.Effect, Effects), 'alpha',
      RealText(Fill.Alpha / 255)]);
    To_.Close('hc:imgBrush');
  end;
  To_.Close('hc:fillBrush');
  Result := To_.Text;
end;

function TXmlWriter.LookXml(Index: Integer): string;
var
  To_: TXmlText;
  Look: THwpLook;

  function Seven(Kind: Integer): string;
  var
    I: THwpScript;
    Value: Integer;
  begin
    Result := '';
    for I := Low(I) to High(I) do
    begin
      case Kind of
        0: Value := FDocument.FontIds[I].IdOf(Look.Fonts[I], 0);
        1: Value := Look.Ratios[I];
        2: Value := Look.Spacings[I];
        3: Value := Look.Sizes[I];
      else
        Value := Look.Offsets[I];
      end;
      Result := Result + ' ' + LowerCase(Scripts[I]) + '="' + IntToStr(Value) + '"';
    end;
  end;

begin
  Look := FDocument.Looks[Index];
  To_.Clear;
  To_.Open('hh:charPr', ['id', LookId(Index), 'height', Look.Height, 'textColor',
    ColorText(Look.Color), 'shadeColor', ColorText(Look.ShadeColor), 'useFontSpace',
    Look.Attr shr 25 and 1 <> 0, 'useKerning', Look.Attr shr 30 and 1 <> 0, 'symMark',
    NameOf(Look.Attr shr 21 and 15, Marks), 'borderFillIDRef', BorderFillId(Look.BorderFill)]);
  To_.Raw('<hh:fontRef' + Seven(0) + '/><hh:ratio' + Seven(1) + '/><hh:spacing' + Seven(2) +
    '/><hh:relSz' + Seven(3) + '/><hh:offset' + Seven(4) + '/>');
  if Look.Italic then
    To_.Empty('hh:italic', []);
  if Look.Bold then
    To_.Empty('hh:bold', []);
  To_.Empty('hh:underline', ['type', NameOf(Look.Underline, ['NONE', 'BOTTOM', 'NONE', 'TOP']),
    'shape', NameOf(Look.UnderlineShape, LetterLines), 'color', ColorText(Look.UnderlineColor)]);
  if Look.Strike then
    To_.Empty('hh:strikeout', ['shape', NameOf(Look.Attr shr 26 and 15, LetterLines), 'color',
      ColorText(Look.StrikeColor)])
  else
    To_.Empty('hh:strikeout', ['shape', 'NONE', 'color', ColorText(Look.StrikeColor)]);
  To_.Empty('hh:outline', ['type', NameOf(Look.Attr shr 8 and 7, Outlines)]);
  To_.Empty('hh:shadow', ['type', NameOf(Look.Attr shr 11 and 3, LetterShadows), 'color',
    ColorText(Look.ShadowColor), 'offsetX', Look.ShadowX, 'offsetY', Look.ShadowY]);
  if Look.Attr shr 13 and 1 <> 0 then
    To_.Empty('hh:emboss', []);
  if Look.Attr shr 14 and 1 <> 0 then
    To_.Empty('hh:engrave', []);
  if Look.Superscript then
    To_.Empty('hh:supscript', []);
  if Look.Subscript then
    To_.Empty('hh:subscript', []);
  To_.Close('hh:charPr');
  Result := To_.Text;
end;

function TXmlWriter.ParaLookXml(Index: Integer): string;
var
  To_: TXmlText;
  Look: THwpParaLook;
  Id: Integer;

  procedure Lengths(Divisor: Integer);

    function One(Value: Integer): string;
    begin
      Result := '';
      if (Divisor = 2) and Odd(Value) then
        Result := IntToStr(Floor(Value / 2))
      else
        Result := IntToStr(Value div Divisor);
    end;

  var
    Value: Integer;
  begin
    To_.Raw('<hh:margin><hc:intent value="' + One(Look.Indent) + '" unit="HWPUNIT"/>' +
      '<hc:left value="' + One(Look.Left) + '" unit="HWPUNIT"/><hc:right value="' +
      One(Look.Right) + '" unit="HWPUNIT"/><hc:prev value="' + One(Look.Before) +
      '" unit="HWPUNIT"/><hc:next value="' + One(Look.After) + '" unit="HWPUNIT"/></hh:margin>');
    Value := Look.SpacingValue;
    if Look.SpacingKind <> hsPercent then
      Value := Value div Divisor;
    To_.Empty('hh:lineSpacing', ['type', NameOf(Ord(Look.SpacingKind), SpacingKinds), 'value',
      Value, 'unit', 'HWPUNIT']);
  end;

  function Bit(Number: Integer): Boolean;
  begin
    Result := Look.Attr1 shr Number and 1 <> 0;
  end;

begin
  Look := FDocument.ParaLooks[Index];
  To_.Clear;
  To_.Open('hh:paraPr', ['id', ParaLookId(Index), 'tabPrIDRef',
    FDocument.TabIds.IdOf(Look.TabDef, 0), 'condense', Look.Attr1 shr 9 and $7F,
    'fontLineHeight', Bit(22), 'snapToGrid', Bit(8), 'suppressLineNumbers', 0, 'checked', 0,
    'textDir', 'LTR']);
  To_.Empty('hh:align', ['horizontal', NameOf(Ord(Look.Align), Aligns), 'vertical',
    NameOf(Look.Attr1 shr 20 and 3, ['BASELINE', 'TOP', 'CENTER', 'BOTTOM'])]);
  Id := 0;
  if Look.Numbering > 0 then
    if Look.Head = hhBullet then
      Id := FDocument.BulletIds.IdOf(Look.Numbering - 1, 1)
    else if Look.Head <> hhNone then
      Id := FDocument.NumberingIds.IdOf(Look.Numbering - 1, 1);
  To_.Empty('hh:heading', ['type', NameOf(Ord(Look.Head), Heads), 'idRef', Id, 'level',
    Look.Level]);
  To_.Empty('hh:breakSetting', ['breakLatinWord', NameOf(Look.Attr1 shr 5 and 3, ['KEEP_WORD',
    'HYPHENATION', 'BREAK_WORD']), 'breakNonLatinWord', NameOf(Ord(Bit(7)), ['BREAK_WORD',
    'KEEP_WORD']), 'widowOrphan', Bit(16), 'keepWithNext', Bit(17), 'keepLines', Bit(18),
    'pageBreakBefore', Bit(19), 'lineWrap', NameOf(Look.Attr2 and 3, ['BREAK', 'SQUEEZE',
    'KEEP'])]);
  To_.Empty('hh:autoSpacing', ['eAsianEng', Look.Attr2 shr 4 and 1 <> 0, 'eAsianNum',
    Look.Attr2 shr 5 and 1 <> 0]);
  if FKeeps and not FDocument.IsPhysical then
    Lengths(1)
  else
  begin
    To_.Raw(UnitCase);
    Lengths(2);
    To_.Raw('</hp:case><hp:default>');
    Lengths(1);
    To_.Raw('</hp:default></hp:switch>');
  end;
  To_.Empty('hh:border', ['borderFillIDRef', BorderFillId(Look.BorderFill), 'offsetLeft',
    Look.BorderOffsets[0], 'offsetRight', Look.BorderOffsets[1], 'offsetTop',
    Look.BorderOffsets[2], 'offsetBottom', Look.BorderOffsets[3], 'connect', Bit(28),
    'ignoreMargin', Bit(29)]);
  To_.Close('hh:paraPr');
  Result := To_.Text;
end;

function TXmlWriter.BorderFillXml(Index: Integer): string;
var
  To_: TXmlText;
  Fill: THwpBorderFill;

  procedure Side(const Name: string; const Border: THwpBorder);
  begin
    To_.Empty(Name, ['type', NameOf(Border.Kind, LineKinds), 'width', WidthText(Border.Width),
      'color', ColorText(Border.Color)]);
  end;

  function Slash(Shift: Integer): string;
  begin
    case Fill.Attr shr Shift and 7 of
      0: Result := 'NONE';
      2: Result := 'CENTER';
      3: Result := 'CENTER_BELOW';
      6: Result := 'CENTER_ABOVE';
    else
      Result := 'ALL';
    end;
  end;

begin
  Fill := FDocument.BorderFills[Index];
  To_.Clear;
  To_.Open('hh:borderFill', ['id', BorderFillId(Index + 1), 'threeD', Fill.Attr and 1 <> 0,
    'shadow', Fill.Attr and 2 <> 0, 'centerLine', NameOf(Ord(Fill.Attr and $2000 <> 0), ['NONE',
    'CROSS']), 'breakCellSeparateLine', 0]);
  To_.Empty('hh:slash', ['type', Slash(2), 'Crooked', 0, 'isCounter', 0]);
  To_.Empty('hh:backSlash', ['type', Slash(5), 'Crooked', 0, 'isCounter', 0]);
  Side('hh:leftBorder', Fill.Sides[0]);
  Side('hh:rightBorder', Fill.Sides[1]);
  Side('hh:topBorder', Fill.Sides[2]);
  Side('hh:bottomBorder', Fill.Sides[3]);
  Side('hh:diagonal', Fill.Diagonal);
  To_.Raw(FillXml(Fill.Fill));
  To_.Close('hh:borderFill');
  Result := To_.Text;
end;

function TXmlWriter.TabsXml(Index: Integer): string;
var
  To_: TXmlText;
  I: Integer;
begin
  To_.Clear;
  with FDocument.TabDefs[Index] do
  begin
    To_.Open('hh:tabPr', ['id', FDocument.TabIds.IdOf(Index, 0), 'autoTabLeft',
      Attr and 1 <> 0, 'autoTabRight', Attr and 2 <> 0]);
    for I := 0 to High(Tabs) do
      if FKeeps and not FDocument.IsPhysical then
        To_.Empty('hh:tabItem', ['pos', Tabs[I].Pos, 'type', NameOf(Tabs[I].Kind, TabKinds),
          'leader', NameOf(Tabs[I].Leader, LineKinds)])
      else
      begin
        To_.Raw(UnitCase);
        To_.Empty('hh:tabItem', ['pos', Tabs[I].Pos div 2, 'type', NameOf(Tabs[I].Kind,
          TabKinds), 'leader', NameOf(Tabs[I].Leader, LineKinds), 'unit', 'HWPUNIT']);
        To_.Raw('</hp:case><hp:default>');
        To_.Empty('hh:tabItem', ['pos', Tabs[I].Pos, 'type', NameOf(Tabs[I].Kind, TabKinds),
          'leader', NameOf(Tabs[I].Leader, LineKinds)]);
        To_.Raw('</hp:default></hp:switch>');
      end;
  end;
  To_.Close('hh:tabPr');
  Result := To_.Text;
end;

function TXmlWriter.LevelXml(const Level: THwpLevel; Number: Integer): string;
var
  To_: TXmlText;
  Look: Int64;
begin
  Look := $FFFFFFFF;
  if Level.Look <> $FFFFFFFF then
    Look := LookId(Level.Look);
  To_.Clear;
  To_.Open('hh:paraHead', ['start', Int64(Level.Start), 'level', Number, 'align',
    NameOf(Level.Attr and 3, ['LEFT', 'CENTER', 'RIGHT']), 'useInstWidth',
    Level.Attr and 4 <> 0, 'autoIndent', Level.Attr and 8 <> 0, 'widthAdjust',
    Level.WidthAdjust, 'textOffsetType', NameOf(Level.Attr shr 4 and 1, ['PERCENT', 'HWPUNIT']),
    'textOffset', Level.Distance, 'numFormat', NameOf(Level.NumberKind, Numbers), 'charPrIDRef',
    Look, 'checkable', 0]);
  To_.Raw(EscapeText(Level.Text));
  To_.Close('hh:paraHead');
  Result := To_.Text;
end;

function TXmlWriter.NumberingXml(Index: Integer): string;
var
  I: Integer;
begin
  with FDocument.Numberings[Index] do
  begin
    Result := '<hh:numbering id="' + IntToStr(FDocument.NumberingIds.IdOf(Index, 1)) +
      '" start="' + IntToStr(Start) + '">';
    for I := 0 to 9 do
      Result := Result + LevelXml(Levels[I], I + 1);
  end;
  Result := Result + '</hh:numbering>';
end;

function TXmlWriter.BulletXml(Index: Integer): string;
var
  To_: TXmlText;
begin
  To_.Clear;
  with FDocument.Bullets[Index] do
  begin
    To_.Raw('<hh:bullet' + PairsText(['id', FDocument.BulletIds.IdOf(Index, 1), 'char', Sign]));
    if CheckedSign <> '' then
      To_.Raw(PairsText(['checkedChar', CheckedSign]));
    To_.Raw(PairsText(['useImage', Picture > 0]) + '>');
    if Picture > 0 then
      To_.Empty('hc:img', ['binaryItemIDRef', PictureId(Picture), 'bright', 0, 'contrast', 0,
        'effect', 'REAL_PIC', 'alpha', 0]);
    To_.Raw(LevelXml(Head, 0));
  end;
  To_.Close('hh:bullet');
  Result := To_.Text;
end;

function TXmlWriter.StyleXml(Index: Integer): string;
var
  To_: TXmlText;
begin
  To_.Clear;
  with FDocument.Styles[Index] do
    To_.Empty('hh:style', ['id', FDocument.StyleIds.IdOf(Index, 0), 'type', NameOf(Kind and 1,
      ['PARA', 'CHAR']), 'name', Name, 'engName', EnglishName, 'paraPrIDRef',
      ParaLookId(ParaLook), 'charPrIDRef', LookId(Look), 'nextStyleIDRef',
      FDocument.StyleIds.IdOf(Next, 0), 'langID', Language, 'lockForm', 0]);
  Result := To_.Text;
end;

{ The head with what is new in the document. Known tells how many of each the text has already. }
function TXmlWriter.HeadXml(const Old: string; const Known: THwpCounts): string;
const
  Groups: array[0..7] of string = ('fontfaces', 'borderFills', 'charProperties',
    'tabProperties', 'numberings', 'bullets', 'paraProperties', 'styles');
var
  Root, Refs: TXmlNode;
  Nodes: TXmlNodes;
  I: Integer;

  function Group(Index: Integer): TXmlNode;
  var
    Place, Each: Integer;
  begin
    Result := ChildOf(Refs, Groups[Index]);
    if Result <> nil then Exit;
    Result := FPool.NewElement('hh:' + Groups[Index], []);
    { They have their order. }
    Place := 0;
    for Each := 0 to High(Refs.Items) do
      if (Refs.Items[Each].Kind = xnElement) and
        (IndexStr(LocalName(Refs.Items[Each]), Groups) in [0..Index - 1]) then
        Place := Each + 1;
    InsertNode(Refs.Items, Place, Result);
    Refs.ItemsChanged := True;
  end;

  procedure Add(Parent: TXmlNode; const Xml, Counter: string; Count: Integer);
  begin
    AddNode(Parent.Items, FPool.NewRaw(Xml));
    Parent.ItemsChanged := True;
    Parent.SetAttribute(Counter, IntToStr(Count));
  end;

  procedure AddFonts;
  var
    Script: THwpScript;
    Faces, Item, Each: TXmlNode;
    J: Integer;
    Text: string;
  begin
    for Script := Low(Script) to High(Script) do
    begin
      if Length(FDocument.Fonts[Script]) <= Known.Fonts[Script] then Continue;
      Faces := Group(0);
      Item := nil;
      for Each in Faces.Items do
        if (Each.Kind = xnElement) and (Word_(Each, 'lang') = Scripts[Script]) then
          Item := Each;
      if Item = nil then
      begin
        Item := FPool.NewElement('hh:fontface', ['lang', Scripts[Script]]);
        AddNode(Faces.Items, Item);
        Faces.ItemsChanged := True;
        J := 0;
        for Each in Faces.Items do
          Inc(J, Ord(Each.Kind = xnElement));
        Faces.SetAttribute('itemCnt', IntToStr(J));
      end;
      for J := Known.Fonts[Script] to High(FDocument.Fonts[Script]) do
        with FDocument.Fonts[Script][J] do
        begin
          Text := '<hh:font' + PairsText(['id', FDocument.FontIds[Script].IdOf(J, 0), 'face',
            Name, 'type', NameOf(Ord(Kind = 2), ['TTF', 'HFT']), 'isEmbedded', 0]);
          if Substitute <> '' then
            Text := Text + '><hh:substFont' + PairsText(['face', Substitute, 'type', 'TTF',
              'isEmbedded', 0, 'binaryItemIDRef', '']) + '/></hh:font>'
          else
            Text := Text + '/>';
          Add(Item, Text, 'fontCnt', J + 1);
        end;
      { What holds a changed element is changed itself. }
      Faces.ItemsChanged := True;
    end;
  end;

begin
  Root := FPool.Parse(Old, Nodes);
  Refs := ChildOf(Root, 'refList');
  AddFonts;
  for I := Known.BorderFills to High(FDocument.BorderFills) do
    Add(Group(1), BorderFillXml(I), 'itemCnt', I + 1);
  for I := Known.Looks to High(FDocument.Looks) do
    Add(Group(2), LookXml(I), 'itemCnt', I + 1);
  for I := Known.TabDefs to High(FDocument.TabDefs) do
    Add(Group(3), TabsXml(I), 'itemCnt', I + 1);
  for I := Known.Numberings to High(FDocument.Numberings) do
    Add(Group(4), NumberingXml(I), 'itemCnt', I + 1);
  for I := Known.Bullets to High(FDocument.Bullets) do
    Add(Group(5), BulletXml(I), 'itemCnt', I + 1);
  for I := Known.ParaLooks to High(FDocument.ParaLooks) do
    Add(Group(6), ParaLookXml(I), 'itemCnt', I + 1);
  for I := Known.Styles to High(FDocument.Styles) do
    Add(Group(7), StyleXml(I), 'itemCnt', I + 1);
  Refs.ItemsChanged := True;
  Root.ItemsChanged := True;
  Result := WriteNodes(Nodes);
end;

{ The text }

function TXmlWriter.ParasXml(List: THwpList): string;
var
  To_: TXmlText;
  I: Integer;
begin
  To_.Clear;
  for I := 0 to List.Count - 1 do
    To_.Raw(ParaXml(List[I]));
  Result := To_.Text;
end;

function TXmlWriter.ListXml(List: THwpList; Attr: LongWord; Width, Height: Integer): string;
begin
  Result := '<hp:subList' + PairsText(['id', '', 'textDirection', NameOf(Attr shr 16 and 7,
    ['HORIZONTAL', 'VERTICAL', 'VERTICALALL']), 'lineWrap', NameOf(Attr shr 19 and 3, ['BREAK',
    'SQUEEZE', 'KEEP']), 'vertAlign', NameOf(Attr shr 21 and 3, VertAligns), 'linkListIDRef', 0,
    'linkListNextIDRef', 0, 'textWidth', Width, 'textHeight', Height, 'hasTextRef', 0,
    'hasNumRef', 0]) + '>' + ParasXml(List) + '</hp:subList>';
end;

{ The value of an attribute in the first tag of a piece of XML }
function AttributeIn(const Xml, Name, Default: string): string;
var
  First, Last: Integer;
begin
  Result := Default;
  First := Pos(' ' + Name + '="', Xml);
  if (First = 0) or (First > Pos('>', Xml)) then Exit;
  Inc(First, Length(Name) + 3);
  Last := PosEx('"', Xml, First);
  if Last > 0 then
    Result := Copy(Xml, First, Last - First);
end;

function TXmlWriter.ParaXml(Para: THwpPara): string;
var
  To_: TXmlText;
  Letters: UnicodeString;
  InRun, InText, HasSection: Boolean;
  At, Step, Run, Control, Mark, I: Integer;
  Id: string;

  procedure FlushLetters;
  begin
    if Letters <> '' then
      To_.Raw(EscapeText(UTF8Encode(Letters)));
    Letters := '';
  end;

  procedure NeedRun;
  var
    Look: Integer;
  begin
    if InRun then Exit;
    Look := 0;
    if Run < Length(Para.Runs) then
      Look := Para.Runs[Run].Look;
    To_.Open('hp:run', ['charPrIDRef', LookId(Look)]);
    InRun := True;
  end;

  procedure NeedText;
  begin
    NeedRun;
    if not InText then
      To_.Open('hp:t', []);
    InText := True;
  end;

  procedure EndText;
  begin
    FlushLetters;
    if InText then
      To_.Close('hp:t');
    InText := False;
  end;

  procedure EndRun;
  begin
    EndText;
    if InRun then
      To_.Close('hp:run');
    InRun := False;
  end;

  procedure Sign(const Name: string);
  begin
    NeedText;
    FlushLetters;
    To_.Raw('<hp:' + Name + '/>');
  end;

  procedure WriteMark(const Xml: string);
  var
    Name: string;
  begin
    Name := Copy(Xml, 2, 40);
    Name := Copy(Name, 1, Pos(' ', StringReplace(StringReplace(Name, '/', ' ', []), '>', ' ',
      [])) - 1);
    Name := Copy(Name, Pos(':', Name) + 1, MaxInt);
    if IndexStr(Name, ['insertBegin', 'insertEnd', 'deleteBegin', 'deleteEnd']) >= 0 then
    begin
      NeedText;
      FlushLetters;
    end
    else
    begin
      EndText;
      NeedRun;
    end;
    To_.Raw(Xml);
  end;

begin
  if CanCopy(Para.Source) and not Para.Touched then
    Exit(Para.Source.Text);
  Id := '0';
  if CanCopy(Para.Source) then
    Id := AttributeIn(Para.Source.Text, 'id', '0');
  To_.Clear;
  To_.Open('hp:p', ['id', Id, 'paraPrIDRef', ParaLookId(Para.Look), 'styleIDRef',
    FDocument.StyleIds.IdOf(Para.Style, 0), 'pageBreak', Para.Breaks and 4 <> 0, 'columnBreak',
    Para.Breaks and 8 <> 0, 'merged', 0]);
  InRun := False;
  InText := False;
  HasSection := False;
  Letters := '';
  Run := 0;
  Control := 0;
  Mark := 0;
  At := 0;
  while At <= Length(Para.Text) do
  begin
    for I := 0 to High(Para.Ranges) do
      if (Para.Ranges[I].Finish = At) and (Para.Ranges[I].Start < At) and
        (Para.Ranges[I].Tag shr 24 = 2) then
        Sign('markpenEnd');
    if (Run < High(Para.Runs)) and (Para.Runs[Run + 1].Start <= At) and
      (At < Length(Para.Text)) then
    begin
      EndRun;
      while (Run < High(Para.Runs)) and (Para.Runs[Run + 1].Start <= At) do
        Inc(Run);
    end;
    while (Mark < Length(Para.Marks)) and (Para.Marks[Mark].Pos <= At) do
    begin
      if FKeeps then
        WriteMark(Para.Marks[Mark].Xml);
      Inc(Mark);
    end;
    if At = Length(Para.Text) then Break;
    for I := 0 to High(Para.Ranges) do
      if (Para.Ranges[I].Start = At) and (Para.Ranges[I].Finish > At) and
        (Para.Ranges[I].Tag shr 24 = 2) then
        Sign('markpenBegin color="' + ColorText(Para.Ranges[I].Tag and $FFFFFF) + '"');
    Step := Para.UnitsAt(At);
    case Ord(Para.Text[At + 1]) of
      9:
        if At + 4 <= Length(Para.Text) then
          Sign(Format('tab width="%d" leader="%d" type="%d"', [Ord(Para.Text[At + 2]) or
            Ord(Para.Text[At + 3]) shl 16, Ord(Para.Text[At + 4]) and $FF,
            Ord(Para.Text[At + 4]) shr 8]));
      10: Sign('lineBreak');
      24: Sign('hyphen');
      30: Sign('nbSpace');
      31: Sign('fwSpace');
      8:
        if Copy(Para.Text, At + 2, 2) = Copy(ControlUnits(8, idTitleOff), 2, 2) then
          Sign('titleMark ignore="1"')
        else
          Sign('titleMark ignore="0"');
      4:
        begin
          EndText;
          NeedRun;
          To_.Raw(FieldEndXml(Copy(Para.Text, At + 1, 8)));
        end;
      32..$FFFF:
        begin
          NeedText;
          { Half a letter, as old files have them, can't be in XML. }
          if (Step = 1) and (Ord(Para.Text[At + 1]) shr 8 in [$D8..$DF]) then
            Letters := Letters + WideChar($25A1)
          else
            Letters := Letters + Copy(Para.Text, At + 1, Step);
        end;
    else
      if Ord(Para.Text[At + 1]) in ControlCodes then
      begin
        EndText;
        NeedRun;
        if Control < Length(Para.Controls) then
        begin
          HasSection := HasSection or (Para.Controls[Control] is THwpSectionDef);
          To_.Raw(ControlXml(Para.Controls[Control]));
        end;
        Inc(Control);
      end;
    end;
    Inc(At, Step);
  end;
  NeedRun;
  EndRun;
  if (Para.Lines <> nil) and not Para.LinesStale then
  begin
    To_.Open('hp:linesegarray', []);
    for I := 0 to High(Para.Lines) do
      with Para.Lines[I] do
        To_.Empty('hp:lineseg', ['textpos', Max(0, Start - 8 * Ord(HasSection and (I > 0))),
          'vertpos', Y, 'vertsize', Height, 'textheight', TextHeight, 'baseline', Baseline,
          'spacing', Spacing, 'horzpos', X, 'horzsize', Width, 'flags', Int64(Flags)]);
    To_.Close('hp:linesegarray');
  end;
  To_.Close('hp:p');
  if Para.Tail <> '' then
    FDocument.Lose('메모');
  Result := To_.Text;
end;

{ What a control says is put over what the file says about it. Elements with the same name go in
  the place of the old ones, and those that only the file has stay. }
procedure TXmlWriter.Merge(Old, New_: TXmlNode);
var
  I, J, Skip, Place: Integer;
  Name: string;
  Item: TXmlNode;
begin
  for I := 0 to High(New_.Attributes) do
    { Ids stay, for something may name them. }
    if (New_.Attributes[I].Name <> 'instid') and (Old.Attribute(New_.Attributes[I].Name) <>
      New_.Attributes[I].Value) then
      Old.SetAttribute(New_.Attributes[I].Name, New_.Attributes[I].Value);
  { A table is told as a whole. }
  if LocalName(New_) = 'tbl' then
  begin
    Old.Items := New_.Items;
    Old.ItemsChanged := True;
    Exit;
  end;
  { What is there no more }
  for I := High(Old.Items) downto 0 do
    if (Old.Items[I].Kind = xnElement) and (IndexStr(LocalName(Old.Items[I]), ['caption',
      'fillBrush', 'drawText', 'shapeComment', 'pt', 'seg']) >= 0) and
      (ChildOf(New_, LocalName(Old.Items[I])) = nil) then
      RemoveNodes(Old.Items, I, 1);
  for I := 0 to High(New_.Items) do
  begin
    if New_.Items[I].Kind <> xnElement then Continue;
    Name := LocalName(New_.Items[I]);
    Skip := 0;
    for J := 0 to I - 1 do
      if (New_.Items[J].Kind = xnElement) and (LocalName(New_.Items[J]) = Name) then
        Inc(Skip);
    Place := -1;
    Item := nil;
    for J := 0 to High(Old.Items) do
      if (Old.Items[J].Kind = xnElement) and (LocalName(Old.Items[J]) = Name) then
      begin
        Place := J + 1;
        if Skip = 0 then
        begin
          Item := Old.Items[J];
          Break;
        end;
        Dec(Skip);
      end;
    if Item = nil then
    begin
      if Place < 0 then
      begin
        { Behind the one that it follows in the new order }
        Place := Length(Old.Items);
        for J := I - 1 downto 0 do
          if ChildOf(Old, LocalName(New_.Items[J])) <> nil then
          begin
            Place := IndexOfNode(Old.Items, ChildOf(Old, LocalName(New_.Items[J]))) + 1;
            Break;
          end;
      end;
      InsertNode(Old.Items, Place, New_.Items[I]);
    end
    else if (IndexStr(Name, DrawingNames) > 0) or (IndexStr(Name, ['pageBorderFill',
      'footNotePr', 'endNotePr', 'pagePr', 'visibility', 'startNum', 'grid', 'lineShape',
      'img', 'rotationInfo']) >= 0) then
      Merge(Item, New_.Items[I])
    else
      Old.Items[IndexOfNode(Old.Items, Item)] := New_.Items[I];
  end;
  Old.ItemsChanged := True;
end;

function TXmlWriter.ControlXml(Control: THwpControl): string;
const
  { These are not told as controls of the text. }
  Bare: array[0..2] of LongWord = (idSection, idCompose, idRuby);
var
  IsBare: Boolean;
  Old, New_, Item, Deep, Deeper: TXmlNode;
  Text: string;
  I: Integer;
begin
  Text := '';
  if CanCopy(Control.Source) then
    Text := Control.Source.Text;
  if (Text = '') or Control.Touched then
  begin
    Result := NewControlXml(Control);
    if Control is THwpField then
      if Text <> '' then
        Result := Text;
    if (Text <> '') and (Result <> '') and ((Control is THwpObject) or
      (Control is THwpSectionDef)) then
    begin
      Old := FPool.Parse(Text);
      New_ := FPool.Parse(Result);
      if LocalName(Old) = 'switch' then
      begin
        { A chart, once for new programs and once for old ones }
        for Item in Old.Items do
          for Deep in Item.Items do
            if (Deep.Kind = xnElement) and (ChildOf(Deep, 'sz') <> nil) then
              for I := 0 to High(Deep.Items) do
              begin
                Deeper := nil;
                if Deep.Items[I].Kind = xnElement then
                  if IndexStr(LocalName(Deep.Items[I]), ['sz', 'pos', 'outMargin']) >= 0 then
                    Deeper := ChildOf(New_, LocalName(Deep.Items[I]));
                if Deeper = nil then Continue;
                Deep.Items[I] := Deeper;
                Deep.ItemsChanged := True;
                Item.ItemsChanged := True;
                Old.ItemsChanged := True;
              end;
      end
      else
        Merge(Old, New_);
      Result := Old.Write;
    end
    else if (Result = '') and (Text <> '') then
      Result := Text;
  end
  else
    Result := Text;
  if Control is THwpField then
  begin
    SetLength(FOpenIds, Length(FOpenIds) + 1);
    SetLength(FOpenFields, Length(FOpenIds));
    FOpenIds[High(FOpenIds)] := Control.Id;
    FOpenFields[High(FOpenIds)] := LongWord(StrToInt64Def(AttributeIn(Result, 'id', '0'), 0));
  end;
  IsBare := Control is THwpObject;
  for I := 0 to High(Bare) do
    IsBare := IsBare or (Control.Id = Bare[I]);
  if (Result <> '') and not IsBare then
    Result := '<hp:ctrl>' + Result + '</hp:ctrl>';
end;

function TXmlWriter.FieldXml(Field: THwpField): string;
var
  To_: TXmlText;
  Id: LongWord;
  Kind, I: Integer;
begin
  Id := Field.FieldId;
  if (Id = 0) or not FKeeps then
  begin
    Id := FNextField;
    Inc(FNextField);
  end;
  Kind := 15;
  for I := 0 to High(FieldIds) do
    if FieldIds[I] = Field.Id then
      Kind := I;
  To_.Clear;
  To_.Open('hp:fieldBegin', ['id', Int64(Id), 'type', FieldNames[Kind], 'name', Field.Name,
    'editable', Field.Properties and 1 <> 0, 'dirty', 0, 'zorder', -1, 'fieldid',
    Int64(Field.Id), 'metaTag', '']);
  To_.Raw('<hp:parameters cnt="2" name=""><hp:integerParam name="Prop">' +
    IntToStr(Field.Properties) + '</hp:integerParam><hp:stringParam name="Command" ' +
    'xml:space="preserve">' + EscapeText(Field.Command) + '</hp:stringParam></hp:parameters>');
  To_.Close('hp:fieldBegin');
  Result := To_.Text;
end;

function TXmlWriter.FieldEndXml(const Units: UnicodeString): string;
var
  Id, Own: LongWord;
  I: Integer;
begin
  Id := 0;
  Own := 0;
  if Length(Units) = 8 then
  begin
    Id := Ord(Units[2]) or LongWord(Ord(Units[3])) shl 16;
    if FKeeps then
      Own := Ord(Units[4]) or LongWord(Ord(Units[5])) shl 16;
  end;
  { It ends the last one of its kind. }
  for I := High(FOpenIds) downto 0 do
    if (Own <> 0) and (FOpenFields[I] = Own) or (Own = 0) and
      { HWP files say only three letters of the name at the end. }
      ((FOpenIds[I] xor Id) and $FFFFFF = 0) then
    begin
      Id := FOpenIds[I];
      Own := FOpenFields[I];
      Delete(FOpenIds, I, 1);
      Delete(FOpenFields, I, 1);
      Break;
    end;
  Result := '<hp:ctrl><hp:fieldEnd' + PairsText(['beginIDRef', Int64(Own), 'fieldid',
    Int64(Id)]) + '/></hp:ctrl>';
end;

function TXmlWriter.ObjectAttributes(Control: THwpObject): string;
begin
  Result := PairsText(['id', Int64(Control.InstanceId), 'zOrder', Control.ZOrder,
    'numberingType', NameOf(Control.Attr shr 26 and 3, ['NONE', 'PICTURE', 'TABLE',
    'EQUATION']), 'textWrap', NameOf(Control.Attr shr 21 and 7, Wraps), 'textFlow',
    NameOf(Control.Attr shr 24 and 3, Flows), 'lock', 0, 'dropcapstyle', 'None']);
end;

function TXmlWriter.ObjectInside(Control: THwpObject): string;
var
  To_: TXmlText;

  function Bit(Number: Integer): Boolean;
  begin
    Result := Control.Attr shr Number and 1 <> 0;
  end;

begin
  To_.Clear;
  To_.Empty('hp:sz', ['width', Control.Width, 'widthRelTo', NameOf(Control.Attr shr 15 and 7,
    WidthRels), 'height', Control.Height, 'heightRelTo', NameOf(Control.Attr shr 18 and 3,
    HeightRels), 'protect', Bit(20)]);
  To_.Empty('hp:pos', ['treatAsChar', Bit(0), 'affectLSpacing', Bit(2), 'flowWithText', Bit(13),
    'allowOverlap', Bit(14), 'holdAnchorAndSO', 0, 'vertRelTo', NameOf(Control.VertRel,
    VertRels), 'horzRelTo', NameOf(Control.HorzRel, HorzRels), 'vertAlign',
    NameOf(Control.VertAlign, VertAligns), 'horzAlign', NameOf(Control.HorzAlign, HorzAligns),
    'vertOffset', Int64(LongWord(Control.OffsetY)), 'horzOffset',
    Int64(LongWord(Control.OffsetX))]);
  To_.Empty('hp:outMargin', ['left', Control.Margins[0], 'right', Control.Margins[1], 'top',
    Control.Margins[2], 'bottom', Control.Margins[3]]);
  if Control.Caption <> nil then
    with Control.Caption do
    begin
      To_.Open('hp:caption', ['side', NameOf(Side, Sides), 'fullSz', FullSize, 'width', Width,
        'gap', Gap, 'lastWidth', MaxWidth]);
      To_.Raw(ListXml(List, ListAttr));
      To_.Close('hp:caption');
    end;
  if Control.Description <> '' then
    To_.Raw('<hp:shapeComment>' + EscapeText(Control.Description) + '</hp:shapeComment>');
  Result := To_.Text;
end;

function TXmlWriter.TableXml(Table: THwpTable): string;
var
  To_: TXmlText;
  I, Row: Integer;
  Cell: THwpCell;
begin
  To_.Clear;
  To_.Raw('<hp:tbl' + ObjectAttributes(Table) + PairsText(['pageBreak',
    NameOf(Table.TableAttr and 3, ['NONE', 'TABLE', 'CELL', 'CELL']), 'repeatHeader',
    Table.TableAttr and 4 <> 0, 'rowCnt', Table.RowCount, 'colCnt', Table.ColCount,
    'cellSpacing', Table.CellSpacing, 'borderFillIDRef', BorderFillId(Table.BorderFill),
    'noAdjust', Table.TableAttr and 8 <> 0]) + '>');
  To_.Raw(ObjectInside(Table));
  To_.Empty('hp:inMargin', ['left', Table.Padding[0], 'right', Table.Padding[1], 'top',
    Table.Padding[2], 'bottom', Table.Padding[3]]);
  if Table.Zones <> nil then
  begin
    To_.Open('hp:cellzoneList', []);
    for I := 0 to High(Table.Zones) do
      with Table.Zones[I] do
        To_.Empty('hp:cellzone', ['startRowAddr', Row1, 'startColAddr', Col1, 'endRowAddr',
          Row2, 'endColAddr', Col2, 'borderFillIDRef', BorderFillId(BorderFill)]);
    To_.Close('hp:cellzoneList');
  end;
  I := 0;
  for Row := 0 to Table.RowCount - 1 do
  begin
    To_.Open('hp:tr', []);
    while (I <= High(Table.Cells)) and ((Table.Cells[I].Row <= Row) or
      (Row = Table.RowCount - 1)) do
    begin
      Cell := Table.Cells[I];
      To_.Open('hp:tc', ['name', Cell.Name, 'header', Cell.Flags and 4 <> 0, 'hasMargin',
        Cell.Flags and 1 <> 0, 'protect', Cell.Flags and 2 <> 0, 'editable',
        Cell.Flags and 8 <> 0, 'dirty', 0, 'borderFillIDRef', BorderFillId(Cell.BorderFill)]);
      To_.Raw(ListXml(Cell.List, Cell.ListAttr));
      To_.Empty('hp:cellAddr', ['colAddr', Cell.Col, 'rowAddr', Cell.Row]);
      To_.Empty('hp:cellSpan', ['colSpan', Cell.ColSpan, 'rowSpan', Cell.RowSpan]);
      To_.Empty('hp:cellSz', ['width', Cell.Width, 'height', Cell.Height]);
      To_.Empty('hp:cellMargin', ['left', Cell.Margins[0], 'right', Cell.Margins[1], 'top',
        Cell.Margins[2], 'bottom', Cell.Margins[3]]);
      To_.Close('hp:tc');
      Inc(I);
    end;
    To_.Close('hp:tr');
  end;
  To_.Close('hp:tbl');
  Result := To_.Text;
end;

function TXmlWriter.DrawingXml(Drawing: THwpDrawing; Shape: THwpShape; Depth: Integer): string;
var
  To_: TXmlText;
  Name: string;
  I: Integer;
  ScaleX, ScaleY: Double;

  procedure Matrix(const AName: string; A, B, C, D, E, F: Double);
  begin
    To_.Raw('<hc:' + AName + ' e1="' + RealText(A) + '" e2="' + RealText(B) + '" e3="' +
      RealText(C) + '" e4="' + RealText(D) + '" e5="' + RealText(E) + '" e6="' + RealText(F) +
      '"/>');
  end;

  procedure Point(const AName: string; Index: Integer; const More: string = '');
  begin
    if Index < Length(Drawing.Points) then
      To_.Raw('<' + AName + PairsText(['x', Drawing.Points[Index].X, 'y',
        Drawing.Points[Index].Y]) + More + '/>')
    else
      To_.Raw('<' + AName + ' x="0" y="0"' + More + '/>');
  end;

begin
  Name := DrawingNames[Drawing.Kind];
  if (Name = '') or (Drawing.Kind = hdText) and not FKeeps then
  begin
    FDocument.Lose('OLE 개체, 차트, 글맵시');
    Exit('');
  end;
  if Drawing.Kind = hdOle then
    FDocument.Lose('OLE 개체, 차트, 글맵시');
  To_.Clear;
  To_.Raw('<hp:' + Name);
  if Depth = 0 then
    To_.Raw(ObjectAttributes(Shape))
  else
    To_.Raw(PairsText(['id', 0, 'zOrder', 0, 'numberingType', 'NONE', 'textWrap',
      'TOP_AND_BOTTOM', 'textFlow', 'BOTH_SIDES', 'lock', 0, 'dropcapstyle', 'None']));
  To_.Raw(PairsText(['href', '', 'groupLevel', Depth, 'instid',
    Int64(Shape.InstanceId and $3FFFFFFF)]));
  case Drawing.Kind of
    hdRect: To_.Raw(PairsText(['ratio', Drawing.Round]));
    hdLine: To_.Raw(PairsText(['isReverseHV', 0]));
    hdEllipse:
      To_.Raw(PairsText(['intervalDirty', 0, 'hasArcPr', Drawing.Round > 0, 'arcType',
        NameOf(Max(0, Drawing.Round - 1), Arcs)]));
    hdArc: To_.Raw(PairsText(['type', NameOf(Drawing.Round, Arcs)]));
    hdConnector: To_.Raw(PairsText(['type', 'STRAIGHT_NOARROW']));
    hdPicture: To_.Raw(PairsText(['reverse', 0]));
    hdOle:
      To_.Raw(PairsText(['objectType', 'EMBEDDED', 'binaryItemIDRef',
        PictureId(Drawing.Picture), 'hasMoniker', 0, 'drawAspect', 'CONTENT', 'eqBaseLine', 0]));
    hdText: To_.Raw(PairsText(['text', Drawing.ArtText]));
  end;
  To_.Raw('>');
  To_.Empty('hp:offset', ['x', Int64(LongWord(Drawing.X)), 'y', Int64(LongWord(Drawing.Y))]);
  To_.Empty('hp:orgSz', ['width', Drawing.OwnWidth, 'height', Drawing.OwnHeight]);
  To_.Empty('hp:curSz', ['width', Drawing.Width, 'height', Drawing.Height]);
  To_.Empty('hp:flip', ['horizontal', Drawing.Flip and 1 <> 0, 'vertical',
    Drawing.Flip and 2 <> 0]);
  To_.Empty('hp:rotationInfo', ['angle', Drawing.Angle, 'centerX', Drawing.CenterX, 'centerY',
    Drawing.CenterY, 'rotateimage', 1]);
  To_.Open('hp:renderingInfo', []);
  Matrix('transMatrix', 1, 0, Drawing.Matrix[2], 0, 1, Drawing.Matrix[5]);
  ScaleX := 1;
  ScaleY := 1;
  if (Drawing.OwnWidth > 0) and (Drawing.Width > 0) then
    ScaleX := Drawing.Width / Drawing.OwnWidth;
  if (Drawing.OwnHeight > 0) and (Drawing.Height > 0) then
    ScaleY := Drawing.Height / Drawing.OwnHeight;
  Matrix('scaMatrix', ScaleX, 0, 0, 0, ScaleY, 0);
  Matrix('rotMatrix', Drawing.Matrix[0] / ScaleX, Drawing.Matrix[1] / ScaleY, 0,
    Drawing.Matrix[3] / ScaleX, Drawing.Matrix[4] / ScaleY, 0);
  To_.Close('hp:renderingInfo');
  if (Drawing.Kind <> hdGroup) and ((Drawing.Kind <> hdPicture) or (Drawing.LineWidth > 0)) then
    To_.Empty('hp:lineShape', ['color', ColorText(Drawing.LineColor), 'width',
      Drawing.LineWidth, 'style', NameOf(Drawing.LineAttr and $3F, LineKinds), 'endCap',
      NameOf(Drawing.LineAttr shr 6 and 1, ['ROUND', 'FLAT']), 'headStyle',
      NameOf(Drawing.LineAttr shr 10 and $3F, LineEnds), 'tailStyle',
      NameOf(Drawing.LineAttr shr 16 and $3F, LineEnds), 'headfill',
      Drawing.LineAttr shr 30 and 1 <> 0, 'tailfill', Drawing.LineAttr shr 31 <> 0, 'headSz',
      NameOf(Drawing.LineAttr shr 22 and 15, EndSizes), 'tailSz',
      NameOf(Drawing.LineAttr shr 26 and 15, EndSizes), 'outlineStyle', 'NORMAL', 'alpha', 0]);
  if not (Drawing.Kind in [hdGroup, hdPicture, hdOle]) then
  begin
    To_.Raw(FillXml(Drawing.Fill));
    To_.Empty('hp:shadow', ['type', NameOf(Drawing.ShadowKind, ['NONE', 'PARELLEL_LEFTTOP',
      'PARELLEL_RIGHTTOP', 'PARELLEL_LEFTBOTTOM', 'PARELLEL_RIGHTBOTTOM']), 'color',
      ColorText(Drawing.ShadowColor), 'offsetX', Drawing.ShadowX, 'offsetY', Drawing.ShadowY,
      'alpha', 0]);
  end;
  if Drawing.Text <> nil then
  begin
    To_.Open('hp:drawText', ['lastWidth', Drawing.Width, 'name', '', 'editable', 0]);
    To_.Raw(ListXml(Drawing.Text, LongWord(Drawing.TextAlign) shl 21));
    To_.Empty('hp:textMargin', ['left', Drawing.TextMargins[0], 'right',
      Drawing.TextMargins[1], 'top', Drawing.TextMargins[2], 'bottom', Drawing.TextMargins[3]]);
    To_.Close('hp:drawText');
  end;
  case Drawing.Kind of
    hdRect:
      for I := 0 to 3 do
        Point('hc:pt' + IntToStr(I), I);
    hdLine:
      begin
        Point('hc:startPt', 0);
        Point('hc:endPt', 1);
      end;
    hdConnector:
      begin
        Point('hp:startPt', 0, ' subjectIDRef="0" subjectIdx="0"');
        Point('hp:endPt', Max(1, High(Drawing.Points)), ' subjectIDRef="0" subjectIdx="0"');
        To_.Open('hp:controlPoints', []);
        for I := 0 to High(Drawing.Points) do
          Point('hp:point', I, IfThen((I = 0) or (I = High(Drawing.Points)), ' type="3"',
            ' type="2"'));
        To_.Close('hp:controlPoints');
      end;
    hdEllipse, hdArc:
      begin
        Point('hc:center', 0);
        Point('hc:ax1', 1);
        Point('hc:ax2', 2);
        if Drawing.Kind = hdEllipse then
        begin
          Point('hc:start1', 3);
          Point('hc:end1', 4);
          Point('hc:start2', 5);
          Point('hc:end2', 6);
        end;
      end;
    hdPolygon:
      for I := 0 to High(Drawing.Points) do
        Point('hc:pt', I);
    hdCurve:
      for I := 1 to High(Drawing.Points) do
        To_.Empty('hp:seg', ['type', NameOf(Ord((I <= Length(Drawing.Segments)) and
          (Drawing.Segments[I - 1] = 1)), ['LINE', 'CURVE']), 'x1', Drawing.Points[I - 1].X,
          'y1', Drawing.Points[I - 1].Y, 'x2', Drawing.Points[I].X, 'y2', Drawing.Points[I].Y]);
    hdPicture:
      begin
        To_.Empty('hc:img', ['binaryItemIDRef', PictureId(Drawing.Picture), 'bright',
          Drawing.PictureBright, 'contrast', Drawing.PictureContrast, 'effect',
          NameOf(Drawing.PictureEffect, Effects), 'alpha',
          (Drawing.Transparency * 255 + 99) div 100]);
        To_.Open('hp:imgRect', []);
        if Length(Drawing.Points) = 4 then
          for I := 0 to 3 do
            Point('hc:pt' + IntToStr(I), I)
        else
          To_.Raw(Format('<hc:pt0 x="0" y="0"/><hc:pt1 x="%d" y="0"/><hc:pt2 x="%d" y="%d"/>' +
            '<hc:pt3 x="0" y="%d"/>', [Drawing.OwnWidth, Drawing.OwnWidth, Drawing.OwnHeight,
            Drawing.OwnHeight]));
        To_.Close('hp:imgRect');
        To_.Empty('hp:imgClip', ['left', Drawing.CropLeft, 'right', Drawing.CropRight, 'top',
          Drawing.CropTop, 'bottom', Drawing.CropBottom]);
        To_.Raw('<hp:inMargin left="0" right="0" top="0" bottom="0"/>');
        To_.Empty('hp:imgDim', ['dimwidth', Drawing.PictureWidth, 'dimheight',
          Drawing.PictureHeight]);
        To_.Raw('<hp:effects/>');
      end;
    hdOle: To_.Empty('hc:extent', ['x', Drawing.PictureWidth, 'y', Drawing.PictureHeight]);
  end;
  for I := 0 to High(Drawing.Items) do
    To_.Raw(DrawingXml(Drawing.Items[I], Shape, Depth + 1));
  if Depth = 0 then
    To_.Raw(ObjectInside(Shape));
  To_.Close('hp:' + Name);
  Result := To_.Text;
end;

function TXmlWriter.SectionXml(Section: THwpSectionDef): string;
var
  To_: TXmlText;
  I, Outline: Integer;
  Name, Kind, Inside: string;
  Data: TBytes;
  Text: string;
  Root, List: TXmlNode;
  Nodes: TXmlNodes;

  procedure Note(const AName: string; const Look: THwpNoteLook; IsEnd: Boolean);
  begin
    To_.Open('hp:' + AName, []);
    To_.Empty('hp:autoNumFormat', ['type', NameOf(Look.Attr and $FF, Numbers), 'userChar',
      LetterOf(Ord(Look.UserSign)), 'prefixChar', LetterOf(Ord(Look.Prefix)), 'suffixChar',
      LetterOf(Ord(Look.Suffix)), 'supscript', Look.Attr shr 12 and 1 <> 0]);
    To_.Empty('hp:noteLine', ['length', Look.LineLength, 'type', NameOf(Look.LineKind,
      LineKinds), 'width', WidthText(Look.LineWidth), 'color', ColorText(Look.LineColor)]);
    To_.Empty('hp:noteSpacing', ['betweenNotes', Look.Between, 'belowLine', Look.LineBelow,
      'aboveLine', Look.LineAbove]);
    To_.Empty('hp:numbering', ['type', NameOf(Look.Attr shr 10 and 3, ['CONTINUOUS',
      'ON_SECTION', 'ON_PAGE']), 'newNum', Look.Start]);
    if IsEnd then
      Kind := NameOf(Look.Attr shr 8 and 3, ['END_OF_DOCUMENT', 'END_OF_SECTION'])
    else
      Kind := NameOf(Look.Attr shr 8 and 3, ['EACH_COLUMN', 'MERGED_COLUMN',
        'RIGHT_MOST_COLUMN']);
    To_.Empty('hp:placement', ['place', Kind, 'beneathText', Look.Attr shr 13 and 1 <> 0]);
    To_.Close('hp:' + AName);
  end;

  function Shown(Hides, Shows: Integer): string;
  begin
    if Section.Flags shr Hides and 1 <> 0 then
      Result := 'HIDE_FIRST'
    else if Section.Flags shr Shows and 1 <> 0 then
      Result := 'SHOW_FIRST'
    else
      Result := 'SHOW_ALL';
  end;

  function Bit(Number: Integer): Boolean;
  begin
    Result := Section.Flags shr Number and 1 <> 0;
  end;

begin
  Inside := '';
  for I := 0 to High(Section.Masters) do
    with Section.Masters[I] do
      if (Part <> '') and FKeeps then
      begin
        { The part stays, with the text of now in it. }
        if not FDocument.Zip.Read(Part, Data) then Continue;
        Text := TextOfBytes(Data);
        Root := FPool.Parse(Text, Nodes);
        Root := ChildOf(Root, 'subList');
        if Root = nil then Continue;
        AddPart(Part, Copy(Text, 1, Root.StartTagEnd - 1) + ParasXml(List) +
          Copy(Text, Root.EndTagStart, MaxInt));
        Inside := Inside + '<hp:masterPage idRef="' + ChangeFileExt(ExtractFileName(Part), '') +
          '"/>';
      end
      else if Extra then
        FDocument.Lose('마지막 쪽과 특정 쪽의 바탕쪽')
      else
      begin
        Name := 'masterpage' + IntToStr(FMasterCount);
        Inc(FMasterCount);
        AddPart('Contents/' + Name + '.xml', XmlHead + '<masterPage' + SpacesText +
          PairsText(['id', Name, 'type', NameOf(Pages, PageKinds), 'pageNumber', 0,
          'pageDuplicate', Overlaps, 'pageFront', 0]) + '>' + ListXml(List, 0, Width, Height) +
          '</masterPage>');
        Inside := Inside + '<hp:masterPage idRef="' + Name + '"/>';
      end;
  Outline := 0;
  if Section.Outline > 0 then
    Outline := FDocument.NumberingIds.IdOf(Section.Outline - 1, 1);
  To_.Clear;
  To_.Open('hp:secPr', ['id', '', 'textDirection', 'HORIZONTAL', 'spaceColumns',
    Section.ColumnGap, 'tabStop', Section.TabStop, 'outlineShapeIDRef', Outline,
    'memoShapeIDRef', 0, 'textVerticalWidthHead', 0, 'masterPageCnt', Length(Section.Masters)]);
  To_.Empty('hp:grid', ['lineGrid', Section.LineGrid, 'charGrid', Section.LetterGrid,
    'wonggojiFormat', 0]);
  To_.Empty('hp:startNum', ['pageStartsOn', NameOf(Section.Flags shr 20 and 3, ['BOTH', 'ODD',
    'EVEN']), 'page', Section.FirstPage, 'pic', Section.FirstPicture, 'tbl', Section.FirstTable,
    'equation', Section.FirstEquation]);
  To_.Empty('hp:visibility', ['hideFirstHeader', Bit(0), 'hideFirstFooter', Bit(1),
    'hideFirstMasterPage', Bit(2), 'border', Shown(3, 8), 'fill', Shown(4, 9),
    'hideFirstPageNum', Bit(5), 'hideFirstEmptyLine', Bit(19), 'showLineNumber', 0]);
  if not CanCopy(Section.Source) then
    To_.Raw('<hp:lineNumberShape restartType="0" countBy="0" distance="0" startNumber="0"/>');
  with Section.Page do
  begin
    To_.Open('hp:pagePr', ['landscape', NameOf(Attr and 1, ['WIDELY', 'NARROWLY']), 'width',
      Width, 'height', Height, 'gutterType', NameOf(Attr shr 1 and 3, ['LEFT_ONLY',
      'LEFT_RIGHT', 'TOP_BOTTOM'])]);
    To_.Empty('hp:margin', ['header', Header, 'footer', Footer, 'gutter', Gutter, 'left', Left,
      'right', Right, 'top', Top, 'bottom', Bottom]);
    To_.Close('hp:pagePr');
  end;
  Note('footNotePr', Section.Footnotes, False);
  Note('endNotePr', Section.Endnotes, True);
  for I := 0 to 2 do
    with Section.Borders[I] do
    begin
      To_.Open('hp:pageBorderFill', ['type', PageKinds[I], 'borderFillIDRef',
        BorderFillId(BorderFill), 'textBorder', NameOf(Attr and 1, ['CONTENT', 'PAPER']),
        'headerInside', Attr and 2 <> 0, 'footerInside', Attr and 4 <> 0, 'fillArea',
        NameOf(Attr shr 3 and 3, ['PAPER', 'PAGE', 'BORDER'])]);
      To_.Empty('hp:offset', ['left', Offsets[0], 'right', Offsets[1], 'top', Offsets[2],
        'bottom', Offsets[3]]);
      To_.Close('hp:pageBorderFill');
    end;
  To_.Raw(Inside);
  To_.Close('hp:secPr');
  Result := To_.Text;
end;

function TXmlWriter.NewControlXml(Control: THwpControl): string;
var
  To_: TXmlText;
  From: THwpCursor;
  Attr: LongWord;
  I, Count, Width, Height: Integer;
  Name, First, Second: string;
begin
  Result := '';
  To_.Clear;
  From := THwpCursor.Over(Control.Data);
  if Control is THwpSectionDef then
    Exit(SectionXml(THwpSectionDef(Control)));
  if Control is THwpTable then
    Exit(TableXml(THwpTable(Control)));
  if Control is THwpField then
    Exit(FieldXml(THwpField(Control)));
  if Control is THwpShape then
  begin
    if THwpShape(Control).Drawing <> nil then
      Result := DrawingXml(THwpShape(Control).Drawing, THwpShape(Control), 0);
    { A chart is patched, and only its place counts. }
    if (Result = '') and CanCopy(Control.Source) then
      Result := '<hp:rect>' + ObjectInside(THwpShape(Control)) + '</hp:rect>';
    Exit;
  end;
  if Control is THwpEquation then
    with THwpEquation(Control) do
      Exit('<hp:equation' + ObjectAttributes(THwpObject(Control)) + PairsText(['version',
        IfThen(Version = '', 'Equation Version 60', Version), 'baseLine', Baseline, 'textColor',
        ColorText(Color), 'baseUnit', FontSize, 'lineMode', 'CHAR', 'font',
        IfThen(Font = '', 'HYhwpEQ', Font)]) + '>' + ObjectInside(THwpObject(Control)) +
        '<hp:script>' + EscapeText(Script) + '</hp:script></hp:equation>');
  if Control is THwpForm then
  begin
    if CanCopy(Control.Source) then Exit(Control.Source.Text);
    FDocument.Lose('양식 개체(단추, 확인란 등)');
    Exit;
  end;
  if Control is THwpColumnDef then
    with THwpColumnDef(Control) do
    begin
      To_.Open('hp:colPr', ['id', '', 'type', NameOf(Kind, ColumnKinds), 'layout',
        NameOf(Direction, ColumnLayouts), 'colCount', Count, 'sameSz', SameWidth, 'sameGap',
        Gap]);
      if LineKind > 0 then
        To_.Empty('hp:colLine', ['type', NameOf(LineKind, LineKinds), 'width',
          WidthText(LineWidth), 'color', ColorText(LineColor)]);
      if not SameWidth then
        for I := 0 to High(Widths) do
          To_.Empty('hp:colSz', ['width', Widths[I], 'gap', Gaps[I]]);
      To_.Close('hp:colPr');
      Exit(To_.Text);
    end;
  if Control is THwpText then
  begin
    Attr := 0;
    Width := 0;
    Height := 0;
    with THwpCursor.Over(THwpText(Control).ListData) do
    begin
      U16;
      Attr := U32;
      U16;
      if not THwpText(Control).IsNote then
      begin
        Width := I32;
        Height := I32;
      end;
    end;
    case Control.Id of
      idHeader, idFooter:
        begin
          Name := NameOf(Ord(Control.Id = idFooter), ['hp:header', 'hp:footer']);
          Attr := Attr and $FFFFFFFF;
          To_.Open(Name, ['id', Int64(THwpCursor.Over(Copy(Control.Data, 5, 4)).U32),
            'applyPageType', NameOf(THwpText(Control).Pages, PageKinds)]);
        end;
      idFootnote, idEndnote:
        begin
          Name := NameOf(Ord(Control.Id = idEndnote), ['hp:footNote', 'hp:endNote']);
          Count := From.I32;
          To_.Raw('<' + Name + PairsText(['number', Count]));
          I := From.U16;
          if I > 0 then
            To_.Raw(PairsText(['prefixChar', I]));
          I := From.U16;
          if I > 0 then
            To_.Raw(PairsText(['suffixChar', I]));
          From.U32;
          To_.Raw(PairsText(['instId', Int64(From.U32)]) + '>');
        end;
    else
      Name := 'hp:hiddenComment';
      To_.Open(Name, []);
    end;
    To_.Raw(ListXml(THwpText(Control).List, Attr, Width, Height));
    To_.Close(Name);
    Exit(To_.Text);
  end;
  case Control.Id of
    idAutoNumber:
      begin
        Attr := From.U32;
        To_.Open('hp:autoNum', ['num', From.U16, 'numType', NameOf(Attr and 15, NumberOf)]);
        Name := LetterOf(From.U16);
        First := LetterOf(From.U16);
        Second := LetterOf(From.U16);
        To_.Empty('hp:autoNumFormat', ['type', NameOf(Attr shr 4 and $FF, Numbers), 'userChar',
          Name, 'prefixChar', First, 'suffixChar', Second, 'supscript',
          Attr shr 12 and 1 <> 0]);
        To_.Close('hp:autoNum');
      end;
    idNewNumber:
      begin
        Attr := From.U32;
        To_.Empty('hp:newNum', ['num', From.U16, 'numType', NameOf(Attr and 15, NumberOf)]);
      end;
    idPageNumber:
      begin
        Attr := From.U32;
        From.Skip(6);
        To_.Empty('hp:pageNum', ['pos', NameOf(Attr shr 8 and 15, NumberPlaces), 'formatType',
          NameOf(Attr and $FF, Numbers), 'sideChar', LetterOf(From.U16)]);
      end;
    idPageHide:
      begin
        Attr := From.U32;
        To_.Raw('<hp:pageHiding');
        for I := 0 to High(Hides) do
          To_.Raw(PairsText([Hides[I], Attr shr I and 1 <> 0]));
        To_.Raw('/>');
      end;
    idPageControl:
      To_.Empty('hp:pageNumCtrl', ['pageStartsOn', NameOf(From.U32 and 3, ['BOTH', 'EVEN',
        'ODD'])]);
    idBookmark: To_.Empty('hp:bookmark', ['name', From.Words]);
    idIndexMark:
      begin
        First := From.Words;
        Second := From.Words;
        To_.Open('hp:indexmark', []);
        if First <> '' then
          To_.Raw('<hp:firstKey>' + EscapeText(First) + '</hp:firstKey>');
        if Second <> '' then
          To_.Raw('<hp:secondKey>' + EscapeText(Second) + '</hp:secondKey>');
        To_.Close('hp:indexmark');
      end;
    idCompose:
      begin
        Name := From.Words;
        First := NameOf(From.U8, Circles);
        I := From.I8;
        Second := NameOf(From.U8, ['SPREAD', 'OVERLAP']);
        Count := From.U8;
        To_.Open('hp:compose', ['circleType', First, 'charSz', I, 'composeType', Second,
          'charPrCnt', Count, 'composeText', Name]);
        for I := 1 to Count do
        begin
          Attr := From.U32;
          if Attr = $FFFFFFFF then
            To_.Empty('hp:charPr', ['prIDRef', Int64(Attr)])
          else
            To_.Empty('hp:charPr', ['prIDRef', LookId(Attr)]);
        end;
        To_.Close('hp:compose');
      end;
    idRuby:
      begin
        First := From.Words;
        Second := From.Words;
        Attr := From.U32;
        Width := From.I32;
        Height := From.I32;
        I := From.I32;
        To_.Open('hp:dutmal', ['posType', NameOf(Attr, ['TOP', 'BOTTOM', 'CENTER']), 'szRatio',
          Width, 'option', Height, 'styleIDRef', I, 'align', NameOf(From.I32, Aligns)]);
        To_.Raw('<hp:mainText>' + EscapeText(First) + '</hp:mainText><hp:subText>' +
          EscapeText(Second) + '</hp:subText>');
        To_.Close('hp:dutmal');
      end;
  else
    FDocument.Lose('알 수 없는 조판 부호');
  end;
  Result := To_.Text;
end;

{ The first thousand letters, which file managers show }
function PreviewText(Document: THwpDocument): string;
var
  I: Integer;
begin
  Result := '';
  with Document.Sections[0].List do
    for I := 0 to Count - 1 do
    begin
      if Length(Result) > 3000 then Break;
      Result := Result + Items[I].PlainText + #13#10;
    end;
  Result := UTF8Encode(Copy(UTF8Decode(Result), 1, 1000));
end;

{ A list of parts for a file that has none yet }
function PackageXml(Writer: TXmlWriter): string;
var
  I: Integer;
  Items, Spine, Name: string;
begin
  Items := '<opf:item id="header" href="Contents/header.xml" media-type="application/xml"/>';
  Spine := '<opf:itemref idref="header" linear="yes"/>';
  with Writer.FDocument do
    for I := 0 to High(Binaries) do
      if Binaries[I].Kind <> 0 then
      begin
        Name := Writer.PictureId(I + 1);
        Items := Items + '<opf:item' + PairsText(['id', Name, 'href', 'BinData/' + Name + '.' +
          Binaries[I].Extension, 'media-type', 'image/' + Binaries[I].Extension, 'isEmbeded',
          1]) + '/>';
      end;
  for I := 0 to Writer.FMasterCount - 1 do
    Items := Items + Format('<opf:item id="masterpage%d" href="Contents/masterpage%d.xml" ' +
      'media-type="application/xml"/>', [I, I]);
  for I := 0 to High(Writer.FDocument.Sections) do
  begin
    Items := Items + Format('<opf:item id="section%d" href="Contents/section%d.xml" ' +
      'media-type="application/xml"/>', [I, I]);
    Spine := Spine + Format('<opf:itemref idref="section%d" linear="yes"/>', [I]);
  end;
  Result := XmlHead + '<opf:package' + SpacesText + ' version="" unique-identifier="" id="">' +
    '<opf:metadata><opf:title/><opf:language>ko</opf:language></opf:metadata><opf:manifest>' +
    Items + '<opf:item id="settings" href="settings.xml" media-type="application/xml"/>' +
    '</opf:manifest><opf:spine>' + Spine + '</opf:spine></opf:package>';
end;

function RelationsXml(Count: Integer): string;
const
  Kind = 'http://www.hancom.co.kr/hwpml/2016/meta/pkg#';

  procedure Add(const Path, Name: string);
  begin
    Result := Result + '<rdf:Description rdf:about=""><ns0:hasPart xmlns:ns0="' + Kind +
      '" rdf:resource="' + Path + '"/></rdf:Description><rdf:Description rdf:about="' + Path +
      '"><rdf:type rdf:resource="' + Kind + Name + '"/></rdf:Description>';
  end;

var
  I: Integer;
begin
  Result := XmlHead + '<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">';
  Add('Contents/header.xml', 'HeaderFile');
  for I := 0 to Count - 1 do
    Add(Format('Contents/section%d.xml', [I]), 'SectionFile');
  Result := Result + '<rdf:Description rdf:about=""><rdf:type rdf:resource="' + Kind +
    'Document"/></rdf:Description></rdf:RDF>';
end;

function WriteNewPackage(Writer: TXmlWriter): TBytes;
var
  Document: THwpDocument;
  Parts: TNamedBytesArray;
  Section: TXmlText;
  Head: string;
  I: Integer;
  Data: TBytes;

  procedure Add(const Name: string; const Bytes: TBytes);
  begin
    SetLength(Parts, Length(Parts) + 1);
    Parts[High(Parts)] := NamedBytes(Name, Bytes);
  end;

  procedure AddText(const Name, Text: string);
  begin
    Add(Name, BytesOfText(Text));
  end;

begin
  Document := Writer.FDocument;
  Parts := nil;
  AddText('mimetype', 'application/hwp+zip');
  AddText('version.xml', XmlHead + '<hv:HCFVersion xmlns:hv="' +
    'http://www.hancom.co.kr/hwpml/2011/version" tagetApplication="WORDPROCESSOR" major="5" ' +
    'minor="1" micro="0" buildNumber="1" os="1" xmlVersion="1.4" application="Hancom Office ' +
    'Hangul" appVersion="11, 0, 0, 0 WIN32LEWindows_10"/>');
  Head := XmlHead + '<hh:head' + SpacesText + ' version="1.4" secCnt="' +
    IntToStr(Length(Document.Sections)) + '">';
  with Document do
    Head := Head + '<hh:beginNum' + PairsText(['page', Starts[0], 'footnote', Starts[1],
      'endnote', Starts[2], 'pic', Starts[3], 'tbl', Starts[4], 'equation', Starts[5]]) +
      '/><hh:refList></hh:refList><hh:compatibleDocument targetProgram="HWP201X">' +
      '<hh:layoutCompatibility/></hh:compatibleDocument><hh:docOption><hh:linkinfo path="" ' +
      'pageInherit="0" footnoteInherit="0"/></hh:docOption><hh:trackchageConfig flags="56"/>' +
      '</hh:head>';
  AddText('Contents/header.xml', Writer.HeadXml(Head, Default(THwpCounts)));
  for I := 0 to High(Document.Sections) do
  begin
    Section.Clear;
    Section.Raw(XmlHead + '<hs:sec' + SpacesText + '>');
    Section.Raw(Writer.ParasXml(Document.Sections[I].List));
    Section.Raw('</hs:sec>');
    AddText(Format('Contents/section%d.xml', [I]), Section.Text);
  end;
  Parts := Concat(Parts, Writer.FParts);
  for I := 0 to High(Document.Binaries) do
    if Document.Binaries[I].Kind <> 0 then
    begin
      Data := Document.PictureBytes(I + 1);
      Add('BinData/' + Writer.PictureId(I + 1) + '.' + Document.Binaries[I].Extension, Data);
    end;
  AddText('Preview/PrvText.txt', PreviewText(Document));
  AddText('settings.xml', XmlHead + '<ha:HWPApplicationSetting xmlns:ha="' + Spaces[0] +
    '" xmlns:config="' + Spaces[14] + '"><ha:CaretPosition listIDRef="0" paraIDRef="0" ' +
    'pos="0"/></ha:HWPApplicationSetting>');
  AddText('META-INF/container.rdf', RelationsXml(Length(Document.Sections)));
  AddText('Contents/content.hpf', PackageXml(Writer));
  AddText('META-INF/container.xml', XmlHead + '<ocf:container xmlns:ocf="' +
    'urn:oasis:names:tc:opendocument:xmlns:container" xmlns:hpf="' + Spaces[8] +
    '"><ocf:rootfiles><ocf:rootfile full-path="Contents/content.hpf" media-type="' +
    'application/hwpml-package+xml"/><ocf:rootfile full-path="Preview/PrvText.txt" ' +
    'media-type="text/plain"/><ocf:rootfile full-path="META-INF/container.rdf" ' +
    'media-type="application/rdf+xml"/></ocf:rootfiles></ocf:container>');
  AddText('META-INF/manifest.xml', XmlHead + '<odf:manifest xmlns:odf="' +
    'urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>');
  Result := BuildZip(Parts, Now);
end;

{ New pieces are written with the usual names. Where a part does not know them, its root says
  what they are. }
function WithSpaces(const Text: string): string;
var
  First, Last, I: Integer;
  Tag, Missing: string;
begin
  Result := Text;
  First := 1;
  repeat
    First := PosEx('<', Text, First);
    if First = 0 then Exit;
    if not (Text[First + 1] in ['?', '!']) then Break;
    Inc(First);
  until False;
  Last := PosEx('>', Text, First);
  Tag := Copy(Text, First, Last - First);
  Missing := '';
  for I := 1 to 5 do
    if (I in [1, 4, 5]) and (Pos(' xmlns:' + SpaceNames[I] + '=', Tag) = 0) then
      Missing := Missing + ' xmlns:' + SpaceNames[I] + '="' + Spaces[I] + '"';
  if Missing = '' then Exit;
  if Text[Last - 1] = '/' then Dec(Last);
  Result := Copy(Text, 1, Last - 1) + Missing + Copy(Text, Last, MaxInt);
end;

function WriteHwpx(Document: THwpDocument): TBytes;
var
  Writer: TXmlWriter;
  Section: THwpSection;
  I: Integer;
  Text: string;
  Data: TBytes;
  Root, Item: TXmlNode;
  Nodes: TXmlNodes;
begin
  Document.Losses.Clear;
  if Document.IsDistributed then
    raise EHwpFile.Create('배포용 한글 문서는 고쳐서 저장할 수 없습니다.');
  Writer := TXmlWriter.Create(Document);
  try
    if not Document.IsXml then
      Exit(WriteNewPackage(Writer));
    for I := 0 to High(Document.Sections) do
    begin
      Section := Document.Sections[I];
      if Section.List.Version = 0 then Continue;
      Text := Copy(Section.Raw, 1, Section.TextStart - 1) + Writer.ParasXml(Section.List) +
        Copy(Section.Raw, Section.TextFinish, MaxInt);
      Writer.AddPart(Section.Path, WithSpaces(Text));
    end;
    if Document.HasNew then
      Writer.AddPart(Document.InfoPath, WithSpaces(Writer.HeadXml(Document.Info,
        Document.Loaded)));
    if Length(Document.Binaries) > Document.Loaded.Binaries then
    begin
      Document.Zip.Read('Contents/content.hpf', Data);
      Root := Writer.FPool.Parse(TextOfBytes(Data), Nodes);
      Item := ChildOf(Root, 'manifest');
      for I := Document.Loaded.Binaries to High(Document.Binaries) do
        with Document.Binaries[I] do
        begin
          AddNode(Item.Items, Writer.FPool.NewRaw('<opf:item' + PairsText(['id', Id, 'href',
            Path, 'media-type', 'image/' + Extension, 'isEmbeded', 1]) + '/>'));
          SetLength(Writer.FParts, Length(Writer.FParts) + 1);
          Writer.FParts[High(Writer.FParts)] := NamedBytes(Path, Data);
        end;
      Item.ItemsChanged := True;
      Root.ItemsChanged := True;
      Writer.AddPart('Contents/content.hpf', WriteNodes(Nodes));
    end;
    if Document.Touched and (Document.Zip.IndexOf('Preview/PrvText.txt') >= 0) then
      Writer.AddPart('Preview/PrvText.txt', PreviewText(Document));
    Result := Document.Zip.Rewrite(Writer.FParts, Now);
  finally
    Writer.Free;
  end;
end;

end.
