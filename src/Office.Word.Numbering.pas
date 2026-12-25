{ The lists of a Word document: what their levels look like, and the numbers before their
  paragraphs. From list-markers.ts and parse-package.ts of packages/docx-engine. }
unit Office.Word.Numbering;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Contnrs, Office.Drawio.Xml, Office.Word.Types, Office.Word.Styles;

type
  TWordSuffix = (wxTab, wxSpace, wxNothing);

  TWordLevel = class
  public
    Format, Text, CustomFormat, PStyle: string;
    Start: Integer;
    Suffix: TWordSuffix;
    { All numbers in Arabic digits, as laws have them }
    Legal: Boolean;
    Align: TWordAlign;
    { Its indents, its tabs and the direction of the text }
    Para: TWordParaLook;
    Run: TWordRunLook;
    { The font that is written in the file, for the signs of fonts such as Symbol }
    Font: string;
    { The relation of a picture that is the bullet, or empty }
    PictureId: string;
    function IsBullet: Boolean;
  end;
  TWordLevels = array[0..8] of TWordLevel;

  TWordList = class
  public
    Id, AbstractId: string;
    Levels: TWordLevels;
    { -1 where nothing is said }
    StartOver: array[0..8] of Integer;
  end;

  TWordMarker = record
    { False when the paragraph is in no list }
    Given: Boolean;
    { As it is shown. Empty for a list without signs, and for a picture. }
    Text: string;
    { The sign as the font Symbol or Wingdings has it, or empty }
    SymbolText, SymbolFont: string;
    Value: Integer;
    Level: TWordLevel;
  end;

  TWordCounters = array[0..8] of Integer;

  TWordNumbering = class
  private
    FLevels, FLists: TObjectList;
    FStyles: TWordStyles;
    FCounters: array of record
      AbstractId: string;
      Values: TWordCounters;
      Used: Integer;
    end;
    FApplied: array of string;
    function GetCount: Integer;
    function GetList(Index: Integer): TWordList;
    function ReadLevel(Node, Root: TXmlNode): TWordLevel;
  public
    { Root may be nil }
    constructor Create(Root: TXmlNode; Styles: TWordStyles);
    destructor Destroy; override;
    function Find(const Id: string): TWordList;
    function LevelOf(const Id: string; Level: Integer): TWordLevel;
    { Starts to count anew }
    procedure Restart;
    { The sign of the next paragraph of the document. One that is about to vanish, because its
      end was deleted, shows a number and does not use it up. }
    function Next(const Id: string; Level: Integer; Deleted: Boolean = False): TWordMarker;
    property Count: Integer read GetCount;
    property Items[Index: Integer]: TWordList read GetList; default;
  end;

{ A number the way that w:numFmt names }
function FormatWordNumber(Value: Integer; const Format: string;
  const Custom: string = ''): string;
{ From the start of the sign to the start of the text, in twips. Zero or less when the text
  starts where the paragraph is indented to. Stops are those that the paragraph has itself. }
function MarkerAdvance(MarkerStart, MarkerWidth, TextIndent, DefaultTab: Double;
  const Stops: TWordTabs): Double;

implementation

uses
  Math, Office.Word.Symbols;

type
  TTexts = array of string;

function Letters(const Text: string): TTexts;
var
  At: Integer;
begin
  Result := nil;
  At := 1;
  while At <= Length(Text) do
  begin
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := Copy(Text, At, CharLength(Text, At));
    Inc(At, CharLength(Text, At));
  end;
end;

function Repeated(const Text: string; Count: Integer): string;
var
  I: Integer;
begin
  Result := '';
  for I := 1 to Count do
    Result := Result + Text;
end;

function LatinLetters(Value: Integer; First: Char): string;
begin
  Value := Max(1, Value) - 1;
  Result := StringOfChar(Chr(Ord(First) + Value mod 26), Value div 26 + 1);
end;

function GreekLetters(Value, First: Integer): string;
var
  N: Integer;
begin
  if Value < 1 then
    Exit(IntToStr(Value));
  N := (Value - 1) mod 24;
  { The sigma that ends a word is no number. }
  if N >= 17 then
    Inc(N);
  Result := Repeated(CodePointToUtf8(First + N), (Value - 1) div 24 + 1);
end;

function RomanNumber(Value: Integer): string;
const
  Values: array[0..12] of Integer = (1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1);
  Signs: array[0..12] of string = ('M', 'CM', 'D', 'CD', 'C', 'XC', 'L', 'XL', 'X', 'IX', 'V',
    'IV', 'I');
var
  I: Integer;
begin
  Result := '';
  Value := Max(1, Value);
  for I := 0 to High(Values) do
    while Value >= Values[I] do
    begin
      Result := Result + Signs[I];
      Dec(Value, Values[I]);
    end;
end;

function HanNumber(Value: Integer; const Digits, Units: string; DropOne: Boolean): string;
var
  Names, Places: TTexts;
  Text: string;
  I, Digit: Integer;
  Zero: Boolean;
begin
  if (Value <= 0) or (Value > 9999) then
    Exit(IntToStr(Value));
  Names := Letters(Digits);
  Places := Letters(Units);
  Text := IntToStr(Value);
  Result := '';
  Zero := False;
  for I := 1 to Length(Text) do
  begin
    Digit := Ord(Text[I]) - Ord('0');
    if Digit = 0 then
    begin
      Zero := True;
      Continue;
    end;
    { One zero stands for all that follow each other, and none ends the number. }
    if Zero then
      Result := Result + Names[0];
    Zero := False;
    if not (DropOne and (I = 1) and (Digit = 1) and (Length(Text) = 2)) then
      Result := Result + Names[Digit];
    if I < Length(Text) then
      Result := Result + Places[Length(Text) - I - 1];
  end;
end;

function DigitByDigit(Value: Integer; const Digits: string): string;
var
  Names: TTexts;
  C: Char;
begin
  Result := IntToStr(Value);
  if Value < 0 then Exit;
  Names := Letters(Digits);
  Result := '';
  for C in IntToStr(Value) do
    Result := Result + Names[Ord(C) - Ord('0')];
end;

function FromAlphabet(Value: Integer; const Alphabet: string): string;
var
  Names: TTexts;
begin
  Names := Letters(Alphabet);
  if (Value >= 1) and (Value <= Length(Names)) then
    Result := Names[Value - 1]
  else
    Result := IntToStr(Value);
end;

function Enclosed(Value, First, Count: Integer): string;
begin
  if (Value >= 1) and (Value <= Count) then
    Result := CodePointToUtf8(First + Value - 1)
  else
    Result := IntToStr(Value);
end;

function CardinalWords(Value: Integer): string;
const
  Ones: array[1..19] of string = ('One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven',
    'Eight', 'Nine', 'Ten', 'Eleven', 'Twelve', 'Thirteen', 'Fourteen', 'Fifteen', 'Sixteen',
    'Seventeen', 'Eighteen', 'Nineteen');
  Tens: array[2..9] of string = ('Twenty', 'Thirty', 'Forty', 'Fifty', 'Sixty', 'Seventy',
    'Eighty', 'Ninety');

  function Rest(Value: Integer; const Between: string): string;
  begin
    Result := '';
    if Value > 0 then
      Result := Between + CardinalWords(Value);
  end;

begin
  if (Value < 1) or (Value > 999999) then
    Result := IntToStr(Value)
  else if Value < 20 then
    Result := Ones[Value]
  else if Value < 100 then
    Result := Tens[Value div 10] + Rest(Value mod 10, '-')
  else if Value < 1000 then
    Result := Ones[Value div 100] + ' Hundred' + Rest(Value mod 100, ' ')
  else
    Result := CardinalWords(Value div 1000) + ' Thousand' + Rest(Value mod 1000, ' ');
end;

function OrdinalWords(Value: Integer): string;
const
  Irregular: array[0..6, 0..1] of string = (('One', 'First'), ('Two', 'Second'),
    ('Three', 'Third'), ('Five', 'Fifth'), ('Eight', 'Eighth'), ('Nine', 'Ninth'),
    ('Twelve', 'Twelfth'));
var
  At, I: Integer;
  Last: string;
begin
  Result := CardinalWords(Value);
  if not (Result[Length(Result)] in ['A'..'Z', 'a'..'z']) then Exit;
  At := Length(Result);
  while (At > 0) and (Result[At] in ['A'..'Z', 'a'..'z']) do
    Dec(At);
  Last := Copy(Result, At + 1, MaxInt);
  Result := Copy(Result, 1, At);
  for I := 0 to High(Irregular) do
    if Irregular[I, 0] = Last then
      Exit(Result + Irregular[I, 1]);
  if Last[Length(Last)] = 'y' then
    Result := Result + Copy(Last, 1, Length(Last) - 1) + 'ieth'
  else
    Result := Result + Last + 'th';
end;

{ "α, β, γ, ..." }
function CustomItems(const Format: string): TTexts;
var
  Rest, Item: string;
  At: Integer;
  Last: Boolean;
begin
  Result := nil;
  Rest := Format;
  repeat
    At := Pos(',', Rest);
    Last := At = 0;
    if Last then
      At := Length(Rest) + 1;
    Item := Trim(Copy(Rest, 1, At - 1));
    Delete(Rest, 1, At);
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := Item;
  until Last;
  while (Result <> nil) and ((Result[High(Result)] = '') or (Result[High(Result)] = '...') or
    (Result[High(Result)] = '…')) do
    SetLength(Result, Length(Result) - 1);
  for Item in Result do
    if Item = '' then
      Exit(nil);
  if Length(Result) < 2 then
    Result := nil;
end;

function FormatWordNumber(Value: Integer; const Format, Custom: string): string;
const
  HanDigits = '零一二三四五六七八九';
  HanPlain = '〇一二三四五六七八九';
  Counting: array[0..4] of string = ('chineseCounting', 'chineseCountingThousand',
    'japaneseCounting', 'taiwaneseCounting', 'taiwaneseCountingThousand');
  Plain: array[0..3] of string = ('ideographDigital', 'japaneseDigitalTenThousand',
    'taiwaneseDigital', 'koreanDigital2');
  Suffixes: array[0..3] of string = ('th', 'st', 'nd', 'rd');
  RussianLower = 'абвгдежзиклмнопрстуфхцчшщэюя';
  RussianUpper = 'АБВГДЕЖЗИКЛМНОПРСТУФХЦЧШЩЭЮЯ';
var
  Items: TTexts;
  Name: string;
begin
  Value := Min(Value, 999999);
  for Name in Counting do
    if Format = Name then
      Exit(HanNumber(Value, HanDigits, '十百千', True));
  for Name in Plain do
    if Format = Name then
      Exit(DigitByDigit(Value, HanPlain));
  Result := IntToStr(Value);
  if Format = 'custom' then
  begin
    Items := CustomItems(Custom);
    if (Items <> nil) and (Value >= 1) then
      Result := Items[(Value - 1) mod Length(Items)];
  end
  else if Format = 'decimalZero' then
  begin
    if (Value >= 0) and (Value < 10) then
      Result := '0' + Result;
  end
  else if Format = 'lowerLetter' then
    Result := LatinLetters(Value, 'a')
  else if Format = 'upperLetter' then
    Result := LatinLetters(Value, 'A')
  else if Format = 'lowerRoman' then
    Result := LowerCase(RomanNumber(Value))
  else if Format = 'upperRoman' then
    Result := RomanNumber(Value)
  else if Format = 'lowerGreek' then
    Result := GreekLetters(Value, $3B1)
  else if Format = 'upperGreek' then
    Result := GreekLetters(Value, $391)
  else if Format = 'chineseLegalSimplified' then
    Result := HanNumber(Value, '零壹贰叁肆伍陆柒捌玖', '拾佰仟', False)
  else if Format = 'ideographLegalTraditional' then
    Result := HanNumber(Value, '零壹貳參肆伍陸柒捌玖', '拾佰仟', False)
  else if Format = 'koreanDigital' then
    Result := DigitByDigit(Value, '영일이삼사오육칠팔구')
  else if (Format = 'decimalFullWidth') or (Format = 'decimalFullWidth2') then
    Result := DigitByDigit(Value, '０１２３４５６７８９')
  else if Format = 'thaiNumbers' then
    Result := DigitByDigit(Value, '๐๑๒๓๔๕๖๗๘๙')
  else if Format = 'hindiNumbers' then
    Result := DigitByDigit(Value, '०१२३४५६७८९')
  else if (Format = 'decimalEnclosedCircle') or (Format = 'decimalEnclosedCircleChinese') then
    Result := Enclosed(Value, $2460, 20)
  else if Format = 'decimalEnclosedParen' then
    Result := Enclosed(Value, $2474, 20)
  else if Format = 'decimalEnclosedFullstop' then
    Result := Enclosed(Value, $2488, 20)
  else if Format = 'ideographEnclosedCircle' then
    Result := Enclosed(Value, $3280, 10)
  else if Format = 'ideographTraditional' then
    Result := FromAlphabet(Value, '甲乙丙丁戊己庚辛壬癸')
  else if Format = 'ideographZodiac' then
    Result := FromAlphabet(Value, '子丑寅卯辰巳午未申酉戌亥')
  else if Format = 'aiueo' then
    Result := FromAlphabet(Value, 'ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝ')
  else if Format = 'aiueoFullWidth' then
    Result := FromAlphabet(Value,
      'アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン')
  else if Format = 'irohaFullWidth' then
    Result := FromAlphabet(Value,
      'イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセス')
  else if Format = 'ganada' then
    Result := FromAlphabet(Value, '가나다라마바사아자차카타파하')
  else if Format = 'chosung' then
    Result := FromAlphabet(Value, 'ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ')
  else if Format = 'russianLower' then
    Result := FromAlphabet(Value, RussianLower)
  else if Format = 'russianUpper' then
    Result := FromAlphabet(Value, RussianUpper)
  else if Format = 'ordinal' then
  begin
    if (Value mod 100 >= 11) and (Value mod 100 <= 13) or (Value mod 10 > 3) or (Value < 0) then
      Result := Result + 'th'
    else
      Result := Result + Suffixes[Value mod 10];
  end
  else if Format = 'cardinalText' then
    Result := CardinalWords(Value)
  else if Format = 'ordinalText' then
    Result := OrdinalWords(Value)
  else if Format = 'numberInDash' then
    Result := '- ' + Result + ' -'
  else if Format = 'none' then
    Result := '';
end;

function MarkerAdvance(MarkerStart, MarkerWidth, TextIndent, DefaultTab: Double;
  const Stops: TWordTabs): Double;
var
  Finish, Lowest: Double;
  Tab: TWordTab;
begin
  Result := 0;
  Finish := MarkerStart + MarkerWidth;
  if (MarkerStart < TextIndent) and (Finish <= TextIndent) then
  begin
    for Tab in Stops do
      if (Tab.Kind <> wtClear) and (Tab.Pos > Finish) and (Tab.Pos < TextIndent) then
        Exit(Tab.Pos - MarkerStart);
    Exit;
  end;
  Lowest := Finish;
  for Tab in Stops do
    if Tab.Kind <> wtClear then
    begin
      if Tab.Pos > Finish then
        Exit(Tab.Pos - MarkerStart);
      Lowest := Max(Lowest, Tab.Pos);
    end;
  if DefaultTab <= 0 then
    Exit(MarkerWidth);
  Result := (Floor(Lowest / DefaultTab) + 1) * DefaultTab - MarkerStart;
end;

{ TWordLevel }

function TWordLevel.IsBullet: Boolean;
begin
  Result := Format = 'bullet';
end;

{ TWordNumbering }

function PictureOf(Node: TXmlNode): string;
var
  Item: TXmlNode;
begin
  if Node.Name = 'v:imagedata' then
    Exit(Node.Attribute('r:id'));
  if Node.Name = 'a:blip' then
    Exit(Node.Attribute('r:embed'));
  Result := '';
  for Item in Node.Items do
    if Result = '' then
      Result := PictureOf(Item);
end;

function TWordNumbering.ReadLevel(Node, Root: TXmlNode): TWordLevel;
var
  Text: string;
  Item, Choice, Fallback, Fonts: TXmlNode;
  Value: Boolean;

  function EndsWith(const Text, Tail: string): Boolean;
  begin
    Result := Copy(Text, Length(Text) - Length(Tail) + 1, MaxInt) = Tail;
  end;

begin
  Result := TWordLevel.Create;
  FLevels.Add(Result);
  Result.Start := WholeOf(ValOf(Node, 'w:start'), 0);
  Result.Format := ValOf(Node, 'w:numFmt');
  if Node.Child('w:numFmt') = nil then
    for Item in Node.Items do
      if EndsWith(Item.Name, ':AlternateContent') then
      begin
        Choice := ChildOf(Item.Child('mc:Choice'), 'w:numFmt');
        Fallback := ChildOf(Item.Child('mc:Fallback'), 'w:numFmt');
        if (Choice <> nil) and (Choice.Attribute('w:val') = 'custom') and
          (CustomItems(Choice.Attribute('w:format')) <> nil) then
        begin
          Result.Format := 'custom';
          Result.CustomFormat := Choice.Attribute('w:format');
        end
        else if (Choice <> nil) and (Choice.Attribute('w:val') <> 'custom') then
          Result.Format := Choice.Attribute('w:val')
        else if Fallback <> nil then
          Result.Format := Fallback.Attribute('w:val');
      end;
  if Result.Format = '' then
    Result.Format := 'decimal';
  Result.Text := ValOf(Node, 'w:lvlText');
  Result.PStyle := ValOf(Node, 'w:pStyle');
  Text := ValOf(Node, 'w:suff');
  if Text = 'space' then
    Result.Suffix := wxSpace
  else if Text = 'nothing' then
    Result.Suffix := wxNothing;
  Result.Legal := SwitchOf(Node, 'w:isLgl', Value) and Value;
  Text := ValOf(Node, 'w:lvlJc');
  Result.Align := waLeft;
  if (Text = 'right') or (Text = 'end') then
    Result.Align := waRight
  else if Text = 'center' then
    Result.Align := waCenter;
  Result.Para := FStyles.Theme.ReadPara(Node.Child('w:pPr'));
  { A level with an indent has all of them. }
  if ChildOf(Node.Child('w:pPr'), 'w:ind') <> nil then
    Include(Result.Para.Given, wpLeft);
  Result.Para.Given := Result.Para.Given * [wpLeft, wpRight, wpFirst, wpBidi, wpTabs,
    wpLeftChars, wpFirstChars, wpHangingChars];
  Result.Para.Borders := Default(TWordParaLook).Borders;
  Result.Run := FStyles.Theme.ReadRun(Node.Child('w:rPr'));
  Fonts := ChildOf(Node.Child('w:rPr'), 'w:rFonts');
  if Fonts <> nil then
  begin
    Result.Font := Fonts.Attribute('w:ascii');
    if Result.Font = '' then
      Result.Font := Fonts.Attribute('w:hAnsi');
    if Result.Font = '' then
      Result.Font := Fonts.Attribute('w:eastAsia');
  end;
  if ValOf(Node, 'w:lvlPicBulletId', Text) then
    for Item in Root.Items do
      if (Item.Name = 'w:numPicBullet') and (Item.Attribute('w:numPicBulletId') = Text) then
        Result.PictureId := PictureOf(Item);
end;

type
  TAbstract = class
    Id, Link, StyleLink: string;
    Levels: TWordLevels;
  end;

constructor TWordNumbering.Create(Root: TXmlNode; Styles: TWordStyles);
var
  Abstracts: TObjectList;
  Node, Item, Level: TXmlNode;
  One, Other: TAbstract;
  List: TWordList;
  I, J, K, Index: Integer;

  function AbstractOf(const Id: string): TAbstract;
  var
    I: Integer;
  begin
    Result := nil;
    for I := 0 to Abstracts.Count - 1 do
      if TAbstract(Abstracts[I]).Id = Id then
        Result := TAbstract(Abstracts[I]);
  end;

begin
  inherited Create;
  FStyles := Styles;
  FLevels := TObjectList.Create(True);
  FLists := TObjectList.Create(True);
  if Root = nil then Exit;
  Abstracts := TObjectList.Create(True);
  try
    for Node in Root.Items do
      if Node.Name = 'w:abstractNum' then
      begin
        One := TAbstract.Create;
        Abstracts.Add(One);
        One.Id := Node.Attribute('w:abstractNumId');
        One.Link := ValOf(Node, 'w:numStyleLink');
        One.StyleLink := ValOf(Node, 'w:styleLink');
        for Item in Node.Items do
          if (Item.Name = 'w:lvl') and ReadWhole(Item.Attribute('w:ilvl'), Index) and
            (Index in [0..8]) then
            One.Levels[Index] := ReadLevel(Item, Root);
      end;
    { Some only name a style, and the levels are with the list that this style belongs to. }
    for I := 0 to Abstracts.Count - 1 do
    begin
      One := TAbstract(Abstracts[I]);
      Other := One;
      for K := 1 to 10 do
      begin
        if Other.Link = '' then Break;
        for J := 0 to Abstracts.Count - 1 do
          if TAbstract(Abstracts[J]).StyleLink = Other.Link then
          begin
            Other := TAbstract(Abstracts[J]);
            Break;
          end;
      end;
      for K := 0 to 8 do
        if One.Levels[K] = nil then
          One.Levels[K] := Other.Levels[K];
    end;
    for Node in Root.Items do
      if Node.Name = 'w:num' then
      begin
        One := AbstractOf(ValOf(Node, 'w:abstractNumId'));
        List := TWordList.Create;
        FLists.Add(List);
        List.Id := Node.Attribute('w:numId');
        List.AbstractId := ValOf(Node, 'w:abstractNumId');
        if One <> nil then
          List.Levels := One.Levels;
        for K := 0 to 8 do
          List.StartOver[K] := -1;
        for Item in Node.Items do
          if (Item.Name = 'w:lvlOverride') and ReadWhole(Item.Attribute('w:ilvl'), Index) and
            (Index in [0..8]) then
          begin
            List.StartOver[Index] := WholeOf(ValOf(Item, 'w:startOverride'), -1);
            Level := Item.Child('w:lvl');
            if Level <> nil then
              List.Levels[Index] := ReadLevel(Level, Root);
          end;
      end;
  finally
    Abstracts.Free;
  end;
end;

destructor TWordNumbering.Destroy;
begin
  FLists.Free;
  FLevels.Free;
  inherited;
end;

function TWordNumbering.GetCount: Integer;
begin
  Result := FLists.Count;
end;

function TWordNumbering.GetList(Index: Integer): TWordList;
begin
  Result := TWordList(FLists[Index]);
end;

function TWordNumbering.Find(const Id: string): TWordList;
var
  I: Integer;
begin
  Result := nil;
  if Id <> '' then
    for I := Count - 1 downto 0 do
      if Items[I].Id = Id then
        Exit(Items[I]);
end;

function TWordNumbering.LevelOf(const Id: string; Level: Integer): TWordLevel;
var
  List: TWordList;
begin
  Result := nil;
  List := Find(Id);
  if (List <> nil) and (Level in [0..8]) then
    Result := List.Levels[Level];
end;

procedure TWordNumbering.Restart;
begin
  FCounters := nil;
  FApplied := nil;
end;

{ Bullets come from private areas of fonts. These are the signs that look the same. }
procedure ShowBullet(Level: TWordLevel; Index: Integer; var Marker: TWordMarker);
const
  Plain: array[0..2] of string = ('•', '◦', '▪');
var
  Decoded, Letter: string;
  At: Integer;
  Code: LongWord;
  Known, Symbols: Boolean;
begin
  if Level.PictureId <> '' then
  begin
    Marker.Text := Plain[0];
    Exit;
  end;
  Symbols := IsSymbolFont(Level.Font);
  Known := True;
  Decoded := '';
  At := 1;
  while At <= Length(Level.Text) do
  begin
    Code := CodePointAt(Level.Text, At);
    Letter := Copy(Level.Text, At, CharLength(Level.Text, At));
    Inc(At, CharLength(Level.Text, At));
    if Symbols then
    begin
      if (Code > $20) and (Code <> $A0) then
        Letter := DecodeSymbol(Level.Font, Code);
      if (Code > $20) and (Code <= $FF) then
        Marker.SymbolText := Marker.SymbolText + CodePointToUtf8($F000 + Code)
      else
        Marker.SymbolText := Marker.SymbolText + CodePointToUtf8(Code);
    end
    else if (Code >= $E000) and (Code <= $F8FF) then
      case Code of
        $F0B7: Letter := '•';
        $F0A7: Letter := '▪';
        $F0D8: Letter := '➢';
        $F076: Letter := '❖';
        $F0FC: Letter := '✓';
      else
        Letter := '';
      end
    else if (Letter = 'o') and (Level.Font = '') then
      Letter := '◦';
    if Letter = '' then
      Known := False;
    Decoded := Decoded + Letter;
  end;
  if Symbols then
    Marker.SymbolFont := Level.Font;
  if not Known or (Decoded = '') then
    Decoded := Plain[Index mod 3];
  Marker.Text := Decoded;
end;

function TWordNumbering.Next(const Id: string; Level: Integer; Deleted: Boolean): TWordMarker;
var
  List: TWordList;
  Counter, I, Used, Value: Integer;
  Values: TWordCounters;
  One, Other: TWordLevel;
  At: Integer;
  Format, Custom: string;

  { The first time that a list uses a level, its own start counts. }
  function StartsOver(Index: Integer): Boolean;
  var
    Key: string;
    I: Integer;
  begin
    Result := False;
    if List.StartOver[Index] < 0 then Exit;
    Key := List.Id + ':' + IntToStr(Index);
    for I := 0 to High(FApplied) do
      if FApplied[I] = Key then Exit;
    Result := True;
    if Deleted then Exit;
    SetLength(FApplied, Length(FApplied) + 1);
    FApplied[High(FApplied)] := Key;
  end;

begin
  Result := Default(TWordMarker);
  List := Find(Id);
  if (List = nil) or not (Level in [0..8]) or (List.Levels[Level] = nil) then Exit;
  One := List.Levels[Level];
  Result.Given := True;
  Result.Level := One;
  Result.Value := 1;
  if One.IsBullet then
  begin
    ShowBullet(One, Level, Result);
    Exit;
  end;
  Counter := -1;
  for I := 0 to High(FCounters) do
    if FCounters[I].AbstractId = List.AbstractId then
      Counter := I;
  if Counter < 0 then
  begin
    SetLength(FCounters, Length(FCounters) + 1);
    Counter := High(FCounters);
    FCounters[Counter].AbstractId := List.AbstractId;
    FCounters[Counter].Used := 0;
  end;
  Values := FCounters[Counter].Values;
  Used := FCounters[Counter].Used;
  { Levels above that were not used yet are there with their first number. }
  for I := Used to Level - 1 do
    if StartsOver(I) then
      Values[I] := List.StartOver[I]
    else if List.Levels[I] <> nil then
      Values[I] := List.Levels[I].Start
    else
      Values[I] := 1;
  if StartsOver(Level) then
    Values[Level] := List.StartOver[Level]
  else if Level < Used then
    Inc(Values[Level])
  else
    Values[Level] := One.Start;
  if not Deleted then
  begin
    FCounters[Counter].Values := Values;
    FCounters[Counter].Used := Level + 1;
  end;
  Result.Value := Values[Level];
  At := 1;
  while At <= Length(One.Text) do
  begin
    if (One.Text[At] = '%') and (At < Length(One.Text)) and (One.Text[At + 1] in ['1'..'9']) then
    begin
      I := Ord(One.Text[At + 1]) - Ord('1');
      Other := List.Levels[I];
      Format := 'decimal';
      Custom := '';
      Value := 1;
      if Other <> nil then
      begin
        Format := Other.Format;
        Custom := Other.CustomFormat;
        Value := Other.Start;
      end;
      if I <= Level then
        Value := Values[I];
      if One.Legal and (Format <> 'decimal') and (Format <> 'decimalZero') then
        Format := 'decimal';
      Result.Text := Result.Text + FormatWordNumber(Value, Format, Custom);
      Inc(At, 2);
    end
    else
    begin
      Result.Text := Result.Text + One.Text[At];
      Inc(At);
    end;
  end;
end;

end.
