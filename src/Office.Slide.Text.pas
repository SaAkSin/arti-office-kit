{ Where the letters of a text box stand: lines, bullets, columns, text that shrinks to its box and
  text that runs downwards. From text-layout.ts, metrics.ts and auto-num.ts of
  packages/pptx-render. All numbers are pixels of 1/96 inch. }
unit Office.Slide.Text;

{$mode objfpc}{$H+}{$modeswitch advancedrecords}

interface

uses
  SysUtils, Classes, Math, Office.Slide.Theme, Office.Slide.Reader;

type
  TLetterStyle = record
    Font: string;
    Size: Double;
    Bold, Italic: Boolean;
  end;

  { Knows how wide letters are }
  TSlideMetrics = class
  public
    function Measure(const Text: string; const Style: TLetterStyle): Double; virtual; abstract;
    { What letters have above and below the line that they stand on }
    procedure Heights(const Style: TLetterStyle; out Ascent, Descent: Double); virtual; abstract;
  end;

  { Goes by the kind of the letters. It gives the same numbers on every computer. }
  TRoughMetrics = class(TSlideMetrics)
  public
    function Measure(const Text: string; const Style: TLetterStyle): Double; override;
    procedure Heights(const Style: TLetterStyle; out Ascent, Descent: Double); override;
  end;

  TGlyphRun = record
    Text: string;
    Style: TLetterStyle;
    { The left end, and the line that the letters stand on }
    X, Baseline, Width, Ascent: Double;
    Color, Highlight: TSlideColor;
    Underline, Strike: string;
    { Between the letters }
    Spacing: Double;
    OutlineColor: TSlideColor;
    OutlineWidth: Double;
    { EMU }
    Shadow: TSlideShadow;
    Gradient: TSlideFill;
    Link: string;
    { 0, 90 or 270 degrees around its start }
    Turn: Integer;
    IsBullet, RightToLeft: Boolean;
    { The part with the picture of a bullet }
    Media: string;
    { What it was made from: the bytes from Start on in the text of the paragraph }
    Run, Start, Count: Integer;
  end;
  TGlyphRuns = array of TGlyphRun;

  TTextLine = record
    Runs: TGlyphRuns;
    Top, Height: Double;
    { Where the letters that have none would stand, for the caret }
    Left, Baseline: Double;
    Para: Integer;
    IsFirst: Boolean;
    { The bytes of the paragraph that the line holds. Blanks at its end count. }
    Start, Finish: Integer;
  end;
  TTextLines = array of TTextLine;

  TTextLayout = record
    Lines: TTextLines;
    Insets: TSlideRect;
    FontScale, ContentHeight, InkBottom: Double;
    Vertical: string;
  end;

  TLayoutOptions = record
    { In a cell of a table the space after the last paragraph does not count. }
    IsCell: Boolean;
    { Looks for the size that fits even when the file has one }
    Refit: Boolean;
  end;

{ How wide a picture is for its height }
type
  TAspectOf = function(const Media: string): Double of object;

function LayoutBody(const Body: TSlideBody; BoxWidth, BoxHeight: Double; Metrics: TSlideMetrics;
  const Options: TLayoutOptions; Aspect: TAspectOf = nil): TTextLayout;
{ The sign of a numbered paragraph }
function NumberSign(Number: Integer; const Scheme: string): string;
{ How many bytes the letter at this place has, with all that belongs to it }
function ClusterLength(const Text: string; At: Integer): Integer;
function IsWideLetter(Code: LongWord): Boolean;
function EmuToPixels(Value: Double): Double;
function PointsToPixels(Value: Double): Double;

implementation

uses
  Office.Drawio.Xml, Office.Word.Types;

const
  SingleLine = 1.2;
  BaselinePart = 0.88 / 1.2;
  DefaultFont = 'Arial';
  DefaultSize = 18;
  ShrinkSteps: array[0..9, 0..1] of Double = ((0.925, 0), (0.85, 0.1), (0.775, 0.1), (0.7, 0.2),
    (0.625, 0.2), (0.55, 0.2), (0.475, 0.2), (0.4, 0.2), (0.325, 0.2), (0.25, 0.2));
  NoStart = '、。々,.!?:;)]}%，．！？：；）］｝％〉》」』】〕〟｡｣､･ｰﾞﾟ・ーぁぃぅぇぉっゃゅょゎゕゖァィゥェォッャュョヮヵヶ゛゜ゝゞヽヾ';
  NoEnd = '([{$（［｛＄〈《「『【〔〝｢£¥￡￥';
  Hanging = '、。，．,.)]}）］｝〉》」』】〕〗〙〛!?！？:;：；';
  { The letters of the font Symbol, from its code 32 on in pairs of code and letter }
  SymbolLetters: array[0..121] of array[0..1] of Word = (
    ($22, $2200), ($24, $2203), ($27, $220B), ($2A, $2217), ($2D, $2212), ($40, $2245),
    ($41, $0391), ($42, $0392), ($43, $03A7), ($44, $0394), ($45, $0395), ($46, $03A6),
    ($47, $0393), ($48, $0397), ($49, $0399), ($4A, $03D1), ($4B, $039A), ($4C, $039B),
    ($4D, $039C), ($4E, $039D), ($4F, $039F), ($50, $03A0), ($51, $0398), ($52, $03A1),
    ($53, $03A3), ($54, $03A4), ($55, $03A5), ($56, $03C2), ($57, $03A9), ($58, $039E),
    ($59, $03A8), ($5A, $0396), ($5C, $2234), ($5E, $22A5), ($60, $203E), ($61, $03B1),
    ($62, $03B2), ($63, $03C7), ($64, $03B4), ($65, $03B5), ($66, $03C6), ($67, $03B3),
    ($68, $03B7), ($69, $03B9), ($6A, $03D5), ($6B, $03BA), ($6C, $03BB), ($6D, $03BC),
    ($6E, $03BD), ($6F, $03BF), ($70, $03C0), ($71, $03B8), ($72, $03C1), ($73, $03C3),
    ($74, $03C4), ($75, $03C5), ($76, $03D6), ($77, $03C9), ($78, $03BE), ($79, $03C8),
    ($7A, $03B6), ($7E, $223C), ($A1, $03D2), ($A2, $2032), ($A3, $2264), ($A4, $2044),
    ($A5, $221E), ($A6, $0192), ($A7, $2663), ($A8, $2666), ($A9, $2665), ($AA, $2660),
    ($AB, $2194), ($AC, $2190), ($AD, $2191), ($AE, $2192), ($AF, $2193), ($B0, $00B0),
    ($B1, $00B1), ($B2, $2033), ($B3, $2265), ($B4, $00D7), ($B5, $221D), ($B6, $2202),
    ($B7, $2022), ($B8, $00F7), ($B9, $2260), ($BA, $2261), ($BB, $2248), ($BC, $2026),
    ($BF, $21B5), ($C0, $2135), ($C1, $2111), ($C2, $211C), ($C3, $2118), ($C4, $2297),
    ($C5, $2295), ($C6, $2205), ($C7, $2229), ($C8, $222A), ($C9, $2283), ($CA, $2287),
    ($CB, $2284), ($CC, $2282), ($CD, $2286), ($CE, $2208), ($CF, $2209), ($D0, $2220),
    ($D1, $2207), ($D2, $00AE), ($D3, $00A9), ($D4, $2122), ($D5, $220F), ($D6, $221A),
    ($D7, $22C5), ($D8, $00AC), ($D9, $2227), ($DA, $2228), ($DB, $21D4), ($DC, $21D0),
    ($DD, $21D1), ($DE, $21D2));

type
  TToken = record
    Text: string;
    Style: TLetterStyle;
    { Of TSlideRun }
    Run: Integer;
    Start, Count: Integer;
    Spacing, Shift: Double;
    IsSpace, IsTab, IsBreak: Boolean;
    { What a tab leaves free, or -1 }
    Free: Double;
    Level: Integer;
  end;
  TTokens = array of TToken;

  TLaidLine = record
    Runs: TGlyphRuns;
    Height, Ascent, Descent, Single, Lead: Double;
    EndsWithBreak: Boolean;
    Start, Finish: Integer;
  end;
  TLaidLines = array of TLaidLine;

  TNumberCounter = record
    Counts, Starts: array[0..8] of Integer;
    Schemes: array[0..8] of string;
    function Next(const Para: TSlideParagraph; HasText: Boolean): Integer;
  end;

function EmuToPixels(Value: Double): Double;
begin
  Result := Value / EmuPerPixel;
end;

function PointsToPixels(Value: Double): Double;
begin
  Result := Value * 96 / 72;
end;

{ Letters }

function IsWideLetter(Code: LongWord): Boolean;
begin
  case Code of
    $1100..$115F, $2E80..$303E, $3041..$33FF, $3400..$4DBF, $4E00..$9FFF, $A000..$A4CF,
      $A960..$A97F, $AC00..$D7A3, $F900..$FAFF, $FE30..$FE4F, $FF00..$FF60, $FFE0..$FFE6,
      $1B000..$1B2FF, $20000..$3FFFD: Result := True;
  else
    Result := False;
  end;
end;

function IsKorean(Code: LongWord): Boolean;
begin
  case Code of
    $AC00..$D7A3, $1100..$11FF, $3130..$318F, $A960..$A97F, $D7B0..$D7FF: Result := True;
  else
    Result := False;
  end;
end;

{ It has no width of its own. }
function IsMark(Code: LongWord): Boolean;
begin
  case Code of
    $00AD, $0300..$036F, $0483..$0489, $0591..$05BD, $05BF, $05C1..$05C2, $0610..$061A,
      $064B..$065F, $0670, $06D6..$06DC, $0900..$0902, $093C, $0941..$0948, $094D, $0E31,
      $0E34..$0E3A, $0E47..$0E4E, $1AB0..$1AFF, $1DC0..$1DFF, $200B..$200F, $202A..$202E,
      $2060..$2064, $20D0..$20F0, $302A..$302D, $3099..$309A, $FE00..$FE0F, $FE20..$FE2F, $FEFF,
      $E0100..$E01EF: Result := True;
  else
    Result := False;
  end;
end;

function JoinsBefore(Code: LongWord): Boolean;
begin
  case Code of
    $1160..$11FF, $D7B0..$D7FF, $1F3FB..$1F3FF, $093E..$0940, $0949..$094C, $200D: Result := True;
    $200B, $200E, $200F, $202A..$202E, $2060..$2064, $FEFF, $00AD: Result := False;
  else
    Result := IsMark(Code);
  end;
end;

function ClusterLength(const Text: string; At: Integer): Integer;
var
  Next, Before: Integer;
  Code: LongWord;
  Joined: Boolean;
begin
  if At > Length(Text) then Exit(0);
  Code := CodePointAt(Text, At);
  Next := At + CharLength(Text, At);
  if (Code = 13) and (Next <= Length(Text)) and (Text[Next] = #10) then
    Exit(2);
  { Two letters make a flag. }
  if (Code >= $1F1E6) and (Code <= $1F1FF) and (Next <= Length(Text)) then
  begin
    Code := CodePointAt(Text, Next);
    if (Code >= $1F1E6) and (Code <= $1F1FF) then
      Next := Next + CharLength(Text, Next);
  end;
  Joined := False;
  while Next <= Length(Text) do
  begin
    Code := CodePointAt(Text, Next);
    Before := Next;
    if JoinsBefore(Code) or Joined and (Code >= $2190) then
      Next := Next + CharLength(Text, Next);
    Joined := Code = $200D;
    if Next = Before then Break;
  end;
  Result := Min(Next, Length(Text) + 1) - At;
end;

function LetterCount(const Text: string): Integer;
var
  I: Integer;
begin
  Result := 0;
  for I := 1 to Length(Text) do
    if Byte(Text[I]) and $C0 <> $80 then
      Inc(Result);
end;

function LastLetter(const Text: string): string;
var
  At: Integer;
begin
  At := Length(Text);
  while (At > 1) and (Byte(Text[At]) and $C0 = $80) do
    Dec(At);
  Result := Copy(Text, At, MaxInt);
end;

function HasWide(const Text: string): Boolean;
var
  At: Integer;
begin
  At := 1;
  while At <= Length(Text) do
  begin
    if IsWideLetter(CodePointAt(Text, At)) then
      Exit(True);
    Inc(At, CharLength(Text, At));
  end;
  Result := False;
end;

function HasRightToLeft(const Text: string): Boolean;
var
  At: Integer;
begin
  At := 1;
  while At <= Length(Text) do
  begin
    case CodePointAt(Text, At) of
      $0590..$08FF, $FB1D..$FDFF, $FE70..$FEFF: Exit(True);
    end;
    Inc(At, CharLength(Text, At));
  end;
  Result := False;
end;

{ Latin letters, and signs that go with them }
function IsLatinWord(const Text: string): Boolean;
var
  At: Integer;
begin
  At := 1;
  while At <= Length(Text) do
  begin
    case CodePointAt(Text, At) of
      $0020..$024F, $1E00..$1EFF, $2000..$206F, $20A0..$20CF, $2100..$214F: ;
    else
      Exit(False);
    end;
    Inc(At, CharLength(Text, At));
  end;
  Result := Text <> '';
end;

{ TRoughMetrics }

function TRoughMetrics.Measure(const Text: string; const Style: TLetterStyle): Double;
var
  At, Finish, Letters: Integer;
  Code: LongWord;
  Sum, Cluster: Double;
  IsPicture: Boolean;

  function Advance: Double;
  begin
    if IsWideLetter(Code) or (Code >= $1F000) or (Code >= $2600) and (Code <= $27BF) or
      (Code >= $25A0) and (Code <= $25FF) or (Code = $203B) or
      (Code >= $2460) and (Code <= $24FF) then
      Exit(1);
    if Code < 128 then
      case Chr(Code) of
        'i', 'I', 'l', 'j', '.', ',', ':', ';', '''', '!', '|': Exit(0.28);
        ' ', 'f', 't', 'r': Exit(0.32);
        'm', 'w', 'M', 'W': Exit(0.82);
      end;
    Result := 0.52;
  end;

begin
  Sum := 0;
  At := 1;
  while At <= Length(Text) do
  begin
    Finish := At + ClusterLength(Text, At);
    Cluster := 0;
    Letters := 0;
    IsPicture := False;
    while At < Finish do
    begin
      Code := CodePointAt(Text, At);
      Inc(Letters);
      if Code > $FFFF then
        Inc(Letters);
      if (Code = $200D) or (Code = $FE0F) or (Code >= $1F1E6) and (Code <= $1F1FF) or
        (Code >= $1F3FB) and (Code <= $1F3FF) then
        IsPicture := True;
      if not IsMark(Code) then
        Cluster := Cluster + Advance;
      Inc(At, CharLength(Text, At));
    end;
    if IsPicture and (Letters > 1) then
      Cluster := 1;
    Sum := Sum + Cluster;
  end;
  Result := Sum * Style.Size;
  if Style.Bold then
    Result := Result * 1.04;
end;

procedure TRoughMetrics.Heights(const Style: TLetterStyle; out Ascent, Descent: Double);
begin
  Ascent := Style.Size * 0.8;
  Descent := Style.Size * 0.2;
end;

{ Numbers }

function NumberSign(Number: Integer; const Scheme: string): string;

  function Roman(N: Integer): string;
  const
    Values: array[0..12] of Integer = (1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1);
    Signs: array[0..12] of string = ('m', 'cm', 'd', 'cd', 'c', 'xc', 'l', 'xl', 'x', 'ix', 'v',
      'iv', 'i');
  var
    I: Integer;
  begin
    if N > 3999 then
      Exit(IntToStr(N));
    Result := '';
    for I := 0 to 12 do
      while N >= Values[I] do
      begin
        Result := Result + Signs[I];
        Dec(N, Values[I]);
      end;
  end;

  function Alpha(N: Integer): string;
  begin
    if N > 1000000 then
      Exit(IntToStr(N));
    Result := '';
    while N > 0 do
    begin
      Dec(N);
      Result := Chr(97 + N mod 26) + Result;
      N := N div 26;
    end;
  end;

  function Chinese(N: Integer): string;
  const
    Digits: array[0..9] of string = ('〇', '一', '二', '三', '四', '五', '六', '七', '八', '九');
  begin
    if N < 10 then
      Exit(Digits[N]);
    if N >= 100 then
      Exit(IntToStr(N));
    Result := '十';
    if N >= 20 then
      Result := Digits[N div 10] + Result;
    if N mod 10 > 0 then
      Result := Result + Digits[N mod 10];
  end;

  function Begins(const Start: string): Boolean;
  begin
    Result := Copy(Scheme, 1, Length(Start)) = Start;
  end;

  function Ends(const Tail: string): Boolean;
  begin
    Result := Copy(Scheme, Length(Scheme) - Length(Tail) + 1, MaxInt) = Tail;
  end;

var
  Text: string;
  Digit: Char;
begin
  Number := Max(1, Number);
  if Begins('circleNum') then
  begin
    if (Scheme = 'circleNumWdBlackPlain') and (Number <= 10) then
      Exit(CodePointToUtf8($2775 + Number));
    if (Scheme = 'circleNumWdBlackPlain') and (Number <= 20) then
      Exit(CodePointToUtf8($24EB + Number - 11));
    if Number <= 20 then
      Exit(CodePointToUtf8($245F + Number));
    Exit(IntToStr(Number));
  end;
  if Begins('alphaLc') then
    Result := Alpha(Number)
  else if Begins('alphaUc') then
    Result := UpperCase(Alpha(Number))
  else if Begins('romanLc') then
    Result := Roman(Number)
  else if Begins('romanUc') then
    Result := UpperCase(Roman(Number))
  else if Begins('arabicDb') then
  begin
    Text := IntToStr(Number);
    Result := '';
    for Digit in Text do
      Result := Result + CodePointToUtf8($FF10 + Ord(Digit) - 48);
  end
  else if Begins('ea1Chs') or Begins('ea1Cht') then
    Result := Chinese(Number)
  else
    Result := IntToStr(Number);
  if Ends('ParenBoth') then
    Result := '(' + Result + ')'
  else if Ends('ParenR') then
    Result := Result + ')'
  else if not Ends('Plain') then
    Result := Result + '.';
end;

function TNumberCounter.Next(const Para: TSlideParagraph; HasText: Boolean): Integer;
var
  I, From, Start: Integer;
  Scheme: string;
begin
  Result := 0;
  if not HasText then Exit;
  From := Para.Level;
  if Para.Look.Bullet.Kind = bkNumber then
    Inc(From);
  for I := From to 8 do
    Counts[I] := 0;
  if Para.Look.Bullet.Kind <> bkNumber then Exit;
  Scheme := Para.Look.Bullet.Scheme;
  if Scheme = '' then
    Scheme := 'arabicPeriod';
  Start := Max(1, Para.Look.Bullet.StartAt);
  if (Counts[Para.Level] > 0) and (Schemes[Para.Level] = Scheme) and
    (Starts[Para.Level] = Start) then
    Result := Counts[Para.Level] + 1
  else
  begin
    Result := Start;
    Starts[Para.Level] := Start;
  end;
  Counts[Para.Level] := Result;
  Schemes[Para.Level] := Scheme;
end;

{ Signs of old fonts }

function SymbolText(const Text: string): string;
var
  At, I: Integer;
  Code: LongWord;
begin
  Result := '';
  At := 1;
  while At <= Length(Text) do
  begin
    Code := CodePointAt(Text, At);
    Inc(At, CharLength(Text, At));
    if (Code >= $F000) and (Code <= $F0FF) then
      Dec(Code, $F000);
    for I := 0 to High(SymbolLetters) do
      if SymbolLetters[I][0] = Code then
      begin
        Code := SymbolLetters[I][1];
        Break;
      end;
    Result := Result + CodePointToUtf8(Code);
  end;
end;

{ The letters that such a font has in the place of a usual one }
function BulletText(const Font, Text: string; out InFont: Boolean): string;
var
  Code: LongWord;
  Name: string;
begin
  Result := Text;
  Name := LowerCase(Font);
  InFont := True;
  if Name = 'symbol' then
    Exit(SymbolText(Text));
  if (Copy(Name, 1, 9) = 'wingdings') or (Copy(Name, 1, 8) = 'webdings') then
  begin
    if Text = '' then Exit;
    Code := CodePointAt(Text, 1);
    if (Code >= $20) and (Code <= $FF) then
      Result := CodePointToUtf8($F000 + Code);
    Exit;
  end;
  InFont := False;
end;

{ Tokens }

{ A light font that is made bold looks about as heavy as a usual one, so it does not get wider. }
function IsLightFont(const Font: string): Boolean;
var
  Name, Last: string;
  At: Integer;
begin
  Name := LowerCase(Font);
  At := LastDelimiter(' ', Name);
  Last := Copy(Name, At + 1, MaxInt);
  if At = 0 then
    Exit(False);
  case Last of
    'thin', 'hairline', 'light', 'extralight', 'ultralight', 'semilight', 'extra-light',
      'ultra-light', 'semi-light': Result := True;
  else
    Result := False;
  end;
end;

function StyleOf(const Run: TSlideRun; Scale, Part: Double): TLetterStyle;
var
  Points: Double;
begin
  Points := Run.Size;
  if Points = 0 then
    Points := DefaultSize;
  Points := Points * Part;
  if Run.Baseline <> 0 then
    Points := Points * 2 / 3;
  if Scale <> 1 then
    Points := Max(1, Floor(Points * Scale + 0.5));
  Result.Font := Run.Font;
  if Result.Font = '' then
    Result.Font := DefaultFont;
  Result.Size := PointsToPixels(Points);
  Result.Bold := Run.Bold and not IsLightFont(Result.Font);
  Result.Italic := Run.Italic;
end;

function UpperLetter(const Letter: string): string;
begin
  Result := UTF8Encode(UnicodeUpperCase(UTF8Decode(Letter)));
  if LetterCount(Result) <> LetterCount(Letter) then
    Result := Letter;
end;

function Tokenize(const Para: TSlideParagraph; Scale: Double): TTokens;
var
  R, At, Size, Count, Base, WordStart: Integer;
  Run: ^TSlideRun;
  Token: TToken;
  Style, LatinStyle, SmallStyle: TLetterStyle;
  HasLatin, IsLower, WasLower: Boolean;
  Letter, Shown, Buffer: string;
  Code: LongWord;

  procedure Add(const Text: string; Start, Bytes: Integer);
  begin
    Token.Text := Text;
    Token.Start := Base + Start - 1;
    Token.Count := Bytes;
    if Count = Length(Result) then
      SetLength(Result, Count * 2 + 16);
    Result[Count] := Token;
    Inc(Count);
  end;

  procedure Flush(Upto: Integer);
  begin
    if Buffer = '' then Exit;
    if WasLower then
      Token.Style := SmallStyle
    else if HasLatin and IsLatinWord(Buffer) then
      Token.Style := LatinStyle
    else
      Token.Style := Style;
    if WasLower and HasLatin and IsLatinWord(Buffer) then
      Token.Style.Font := LatinStyle.Font;
    Add(Buffer, WordStart, Upto - WordStart);
    Token.Style := Style;
    Buffer := '';
  end;

begin
  Result := nil;
  Count := 0;
  Base := 0;
  for R := 0 to High(Para.Runs) do
  begin
    Run := @Para.Runs[R];
    Style := StyleOf(Run^, Scale, 1);
    SmallStyle := StyleOf(Run^, Scale, 0.8);
    LatinStyle := Style;
    HasLatin := Run^.LatinFont <> '';
    if HasLatin then
      LatinStyle.Font := Run^.LatinFont;
    Token := Default(TToken);
    Token.Style := Style;
    Token.Run := R;
    Token.Free := -1;
    if Run^.Spacing <> 0 then
      Token.Spacing := PointsToPixels(Run^.Spacing) * Scale;
    if Run^.Baseline <> 0 then
      Token.Shift := Style.Size * 1.5 * Run^.Baseline / 100;
    Buffer := '';
    WasLower := False;
    WordStart := 1;
    At := 1;
    while At <= Length(Run^.Text) do
    begin
      Size := ClusterLength(Run^.Text, At);
      Letter := Copy(Run^.Text, At, Size);
      Code := CodePointAt(Letter, 1);
      Shown := Letter;
      IsLower := False;
      if LowerCase(Style.Font) = 'symbol' then
        Shown := SymbolText(Letter)
      else if Run^.Caps <> '' then
      begin
        Shown := UpperLetter(Letter);
        IsLower := (Run^.Caps = 'small') and (Run^.Size <> 0) and (Shown <> Letter);
      end;
      if (Buffer <> '') and (IsLower <> WasLower) and not (Code in [9, 10, 11, 32]) then
        Flush(At);
      if (Code = 10) or (Code = 11) then
      begin
        Flush(At);
        Token.IsBreak := True;
        Add(#10, At, Size);
        Token.IsBreak := False;
      end
      else if (Code = 32) or (Code = $3000) then
      begin
        Flush(At);
        Token.IsSpace := True;
        Add(Letter, At, Size);
        Token.IsSpace := False;
      end
      else if Code = 9 then
      begin
        Flush(At);
        Token.IsSpace := True;
        Token.IsTab := True;
        Add(Letter, At, Size);
        Token.IsSpace := False;
        Token.IsTab := False;
      end
      else if IsWideLetter(Code) and (not IsKorean(Code) or (Para.Look.LatinBreak = tsYes)) then
      begin
        Flush(At);
        Add(Shown, At, Size);
      end
      else
      begin
        if Buffer = '' then
          WordStart := At;
        WasLower := IsLower;
        Shown := StringReplace(Shown, #$C2#$A0, ' ', [rfReplaceAll]);
        Buffer := Buffer + Shown;
        case Code of
          $2D, $2010, $2012, $2013, $2014:
            if Length(Buffer) > Length(Shown) then
              Flush(At + Size);
        end;
      end;
      Inc(At, Size);
    end;
    Flush(At);
    Inc(Base, Length(Run^.Text));
  end;
  SetLength(Result, Count);
end;

function IsParagraphRightToLeft(const Para: TSlideParagraph): Boolean;
var
  R, At: Integer;
begin
  if Para.RightToLeft then Exit(True);
  if (Para.Node <> nil) and (NodeAt(Para.Node, 'a:pPr') <> nil) and
    Para.Node.Child('a:pPr').Has('rtl') then
    Exit(False);
  for R := 0 to High(Para.Runs) do
  begin
    At := 1;
    while At <= Length(Para.Runs[R].Text) do
    begin
      case CodePointAt(Para.Runs[R].Text, At) of
        $0590..$08FF, $FB1D..$FDFF, $FE70..$FEFF: Exit(True);
        $41..$5A, $61..$7A, $C0..$058F, $0900..$D7FF, $F900..$FB1C: Exit(False);
      end;
      Inc(At, CharLength(Para.Runs[R].Text, At));
    end;
  end;
  Result := False;
end;

{ Words from the right and from the left in one line. Blanks go with what is around them. }
procedure SetLevels(var Tokens: TTokens; IsRight: Boolean);
var
  I, Before, After, Base: Integer;
  Any: Boolean;
begin
  Any := IsRight;
  for I := 0 to High(Tokens) do
    Any := Any or HasRightToLeft(Tokens[I].Text);
  if not Any then Exit;
  Base := Ord(IsRight);
  for I := 0 to High(Tokens) do
    if Tokens[I].IsSpace or Tokens[I].IsBreak then
      Tokens[I].Level := -1
    else if HasRightToLeft(Tokens[I].Text) then
      Tokens[I].Level := 1
    else
      Tokens[I].Level := Base * 2;
  Before := Base;
  for I := 0 to High(Tokens) do
    if Tokens[I].Level < 0 then
    begin
      After := I + 1;
      while (After <= High(Tokens)) and (Tokens[After].Level < 0) do
        Inc(After);
      if (After <= High(Tokens)) and (Tokens[After].Level = Before) then
        Tokens[I].Level := Before
      else
        Tokens[I].Level := Base;
    end
    else
      Before := Tokens[I].Level;
end;

procedure SortForEye(var Tokens: TTokens);
var
  Level, I, J, A, B: Integer;
  Swap: TToken;
begin
  for Level := 2 downto 1 do
  begin
    I := 0;
    while I <= High(Tokens) do
      if Tokens[I].Level >= Level then
      begin
        J := I;
        while (J <= High(Tokens)) and (Tokens[J].Level >= Level) do
          Inc(J);
        A := I;
        B := J - 1;
        while A < B do
        begin
          Swap := Tokens[A];
          Tokens[A] := Tokens[B];
          Tokens[B] := Swap;
          Inc(A);
          Dec(B);
        end;
        I := J;
      end
      else
        Inc(I);
  end;
end;

function TokenWidth(const Token: TToken; Metrics: TSlideMetrics): Double;
begin
  if Token.Free >= 0 then
    Exit(Token.Free);
  Result := Metrics.Measure(Token.Text, Token.Style);
  if Token.Spacing <> 0 then
    Result := Result + Token.Spacing * LetterCount(Token.Text);
end;

function LineHeight(const Para: TSlideParagraph; Size, Reduction: Double): Double;
begin
  if Para.Look.LinePoints <> Unset then
    Exit(PointsToPixels(Para.Look.LinePoints));
  Result := SingleLine * Size;
  if Para.Look.LinePercent <> Unset then
    Result := Result * Para.Look.LinePercent / 100;
  Result := Result * (1 - Reduction);
end;

function BaselineIn(const Para: TSlideParagraph; Box, Descent: Double): Double;
begin
  if (Para.Look.LinePoints <> Unset) or
    (Para.Look.LinePercent <> Unset) and (Para.Look.LinePercent <> 100) then
    Result := BaselinePart * Box
  else
    Result := Box - Descent;
end;

procedure TakeLook(var Glyphs: TGlyphRun; const Run: TSlideRun; Scale: Double);
begin
  Glyphs.Color := Run.Color;
  if Glyphs.Color = NoColor then
    Glyphs.Color := $FF000000;
  Glyphs.Highlight := Run.Highlight;
  Glyphs.Underline := Run.Underline;
  Glyphs.Strike := Run.Strike;
  Glyphs.OutlineColor := Run.OutlineColor;
  Glyphs.OutlineWidth := EmuToPixels(Run.OutlineWidth) * Scale;
  Glyphs.Shadow := Run.Shadow;
  Glyphs.Shadow.Blur := Glyphs.Shadow.Blur * Scale;
  Glyphs.Shadow.Distance := Glyphs.Shadow.Distance * Scale;
  Glyphs.Gradient := Run.Gradient;
  Glyphs.Link := Run.Link;
end;

function FromToken(const Token: TToken; const Para: TSlideParagraph; Scale: Double;
  Metrics: TSlideMetrics): TGlyphRun;
var
  Descent: Double;
begin
  Result := Default(TGlyphRun);
  Result.Text := Token.Text;
  Result.Style := Token.Style;
  Result.Spacing := Token.Spacing;
  Result.Run := Token.Run;
  Result.Start := Token.Start;
  Result.Count := Token.Count;
  Result.RightToLeft := Token.Level = 1;
  Result.Baseline := -Token.Shift;
  Metrics.Heights(Token.Style, Result.Ascent, Descent);
  TakeLook(Result, Para.Runs[Token.Run], Scale);
end;

{ Lines of a paragraph }

function LayoutParagraph(const Para: TSlideParagraph; Avail: Double; Wrap: Boolean;
  Metrics: TSlideMetrics; Scale, Reduction, FirstShift, Origin: Double): TLaidLines;
var
  Lines: TLaidLines;
  Tokens, Line, Carry, Pieces: TTokens;
  Used, W, Hang, Cursor, TabSize, Stop: Double;
  LastStop, I, K, Ends: Integer;
  HangingOn, EndedWithBreak: Boolean;

  procedure Add(var List: TTokens; const Token: TToken; First: Boolean = False);
  var
    J: Integer;
  begin
    SetLength(List, Length(List) + 1);
    if First then
    begin
      for J := High(List) downto 1 do
        List[J] := List[J - 1];
      List[0] := Token;
    end
    else
      List[High(List)] := Token;
  end;

  function Space: Double;
  begin
    Result := Avail;
    if Lines = nil then
      Result := Avail - FirstShift;
  end;

  procedure Push(List: TTokens; Upto: Integer);
  var
    Laid: TLaidLine;
    Keep, J: Integer;
    Size, Ascent, Descent, X: Double;
    Style: TLetterStyle;
    Glyphs: TGlyphRun;

    procedure Count(const AStyle: TLetterStyle);
    begin
      Metrics.Heights(AStyle, Ascent, Descent);
      Laid.Ascent := Max(Laid.Ascent, Ascent);
      Laid.Descent := Max(Laid.Descent, Descent);
      Size := Max(Size, AStyle.Size);
    end;

  begin
    Laid := Default(TLaidLine);
    Size := 0;
    Laid.Start := Ends;
    Laid.Finish := Upto;
    Ends := Upto;
    Keep := Length(List);
    while (Keep > 0) and List[Keep - 1].IsSpace do
    begin
      Dec(Keep);
      Count(List[Keep].Style);
    end;
    if (Keep = 0) and (Length(List) = 0) then
      if Length(Para.Runs) > 0 then
        Count(StyleOf(Para.Runs[0], Scale, 1))
      else
      begin
        Style.Font := DefaultFont;
        Style.Bold := False;
        Style.Italic := False;
        Style.Size := DefaultSize;
        if Scale <> 1 then
          Style.Size := Max(1, Floor(DefaultSize * Scale + 0.5));
        Style.Size := PointsToPixels(Style.Size);
        Count(Style);
      end;
    SetLength(List, Keep);
    SortForEye(List);
    X := 0;
    SetLength(Laid.Runs, Keep);
    for J := 0 to Keep - 1 do
    begin
      Count(List[J].Style);
      Glyphs := FromToken(List[J], Para, Scale, Metrics);
      Glyphs.X := X;
      Glyphs.Width := TokenWidth(List[J], Metrics);
      X := X + Glyphs.Width;
      Laid.Runs[J] := Glyphs;
    end;
    Laid.Single := SingleLine * Size;
    Laid.Height := LineHeight(Para, Size, Reduction);
    Laid.Lead := BaselineIn(Para, Laid.Height, Laid.Descent) - Laid.Ascent;
    SetLength(Lines, Length(Lines) + 1);
    Lines[High(Lines)] := Laid;
  end;

  procedure Split(const Token: TToken; Limit: Double);
  var
    At, Size, SourceAt, SourceSize: Integer;
    Piece, Letter: TToken;
    Width, Taken: Double;
    IsSame: Boolean;
  begin
    Pieces := nil;
    Piece := Token;
    Piece.Text := '';
    Piece.Count := 0;
    Letter := Token;
    Taken := 0;
    SourceAt := Token.Start;
    IsSame := Length(Token.Text) = Token.Count;
    At := 1;
    while At <= Length(Token.Text) do
    begin
      Size := ClusterLength(Token.Text, At);
      SourceSize := Size;
      if not IsSame then
        SourceSize := Max(0, Min(Size, Token.Start + Token.Count - SourceAt));
      Letter.Text := Copy(Token.Text, At, Size);
      Width := TokenWidth(Letter, Metrics);
      if (Piece.Text <> '') and (Taken + Width > Limit) then
      begin
        Add(Pieces, Piece);
        Piece.Text := '';
        Piece.Start := SourceAt;
        Piece.Count := 0;
        Taken := 0;
      end;
      Piece.Text := Piece.Text + Letter.Text;
      Inc(Piece.Count, SourceSize);
      Taken := Taken + Width;
      Inc(SourceAt, SourceSize);
      Inc(At, Size);
    end;
    Add(Pieces, Piece);
  end;

  function InSet(const Letter, Letters: string): Boolean;
  begin
    Result := (Letter <> '') and (LetterCount(Letter) = 1) and (Pos(Letter, Letters) > 0);
  end;

  function StartOf(const List: TTokens; Default: Integer): Integer;
  begin
    if List = nil then
      Result := Default
    else
      Result := List[0].Start;
  end;

var
  Last, Head: TToken;
begin
  Lines := nil;
  Ends := 0;
  Tokens := Tokenize(Para, Scale);
  SetLevels(Tokens, IsParagraphRightToLeft(Para));
  HangingOn := False;
  if Para.Look.HangingPunct <> tsNo then
    for I := 0 to High(Para.Runs) do
      HangingOn := HangingOn or HasWide(Para.Runs[I].Text);
  TabSize := Max(EmuToPixels(Para.TabSize), 0);
  if TabSize = 0 then
    TabSize := 96;
  Line := nil;
  Used := 0;
  LastStop := -1;
  EndedWithBreak := False;
  for I := 0 to High(Tokens) do
  begin
    if Tokens[I].IsBreak then
    begin
      Push(Line, Tokens[I].Start);
      Lines[High(Lines)].EndsWithBreak := True;
      Ends := Tokens[I].Start + Tokens[I].Count;
      Line := nil;
      Used := 0;
      LastStop := -1;
      EndedWithBreak := True;
      Continue;
    end;
    EndedWithBreak := False;
    if Tokens[I].IsTab then
    begin
      Cursor := Origin + Used;
      if Lines = nil then
        Cursor := Cursor + FirstShift;
      Stop := -1;
      for K := LastStop + 1 to High(Para.Tabs) do
        if EmuToPixels(Para.Tabs[K].Pos) >= Cursor - 0.5 then
        begin
          LastStop := K;
          Stop := EmuToPixels(Para.Tabs[K].Pos);
          Break;
        end;
      if Stop < 0 then
        Stop := (Floor(Cursor / TabSize) + 1) * TabSize;
      Tokens[I].Free := Max(Stop - Cursor, 0);
    end;
    W := TokenWidth(Tokens[I], Metrics);
    Hang := 0;
    if HangingOn and not Tokens[I].IsSpace then
    begin
      Last := Tokens[I];
      Last.Text := LastLetter(Last.Text);
      if InSet(Last.Text, Hanging) then
        Hang := TokenWidth(Last, Metrics);
    end;
    if Wrap and (Line <> nil) and not Tokens[I].IsSpace and (Used + W - Hang > Space) then
    begin
      { Some signs do not begin a line and others do not end one. }
      Carry := nil;
      while Length(Line) > 1 do
      begin
        if Carry <> nil then
          Head := Carry[0]
        else
          Head := Tokens[I];
        Last := Line[High(Line)];
        if Last.IsSpace or (Para.Look.EastAsianBreak = tsNo) then Break;
        if not InSet(Head.Text, NoStart) and not InSet(Last.Text, NoEnd) then Break;
        Add(Carry, Last, True);
        SetLength(Line, High(Line));
      end;
      Push(Line, StartOf(Carry, Tokens[I].Start));
      Line := Carry;
      Used := 0;
      for K := 0 to High(Carry) do
        Used := Used + TokenWidth(Carry[K], Metrics);
      LastStop := -1;
    end;
    if Wrap and (Line = nil) and (W - Hang > Space) and not Tokens[I].IsSpace and
      (LetterCount(Tokens[I].Text) > 1) then
    begin
      Split(Tokens[I], Space);
      for K := 0 to High(Pieces) - 1 do
      begin
        SetLength(Line, 1);
        Line[0] := Pieces[K];
        Push(Line, Pieces[K].Start + Pieces[K].Count);
      end;
      Line := nil;
      Add(Line, Pieces[High(Pieces)]);
      Used := TokenWidth(Pieces[High(Pieces)], Metrics);
      Continue;
    end;
    Add(Line, Tokens[I]);
    Used := Used + W;
  end;
  K := 0;
  for I := 0 to High(Para.Runs) do
    Inc(K, Length(Para.Runs[I].Text));
  if (Line <> nil) or EndedWithBreak or (Lines = nil) then
    Push(Line, K);
  Result := Lines;
end;

{ All paragraphs }

function BulletStyle(const Base: TLetterStyle; const Bullet: TSlideBullet;
  Scale: Double): TLetterStyle;
begin
  Result := Base;
  if Bullet.Points > 0 then
  begin
    Result.Size := Bullet.Points;
    if Scale <> 1 then
      Result.Size := Max(1, Floor(Bullet.Points * Scale + 0.5));
    Result.Size := PointsToPixels(Result.Size);
  end
  else if Bullet.Percent > 0 then
    Result.Size := Result.Size * Bullet.Percent;
end;

function HasInk(const Para: TSlideParagraph): Boolean;
var
  R: Integer;
begin
  for R := 0 to High(Para.Runs) do
    if Trim(Para.Runs[R].Text) <> '' then
      Exit(True);
  Result := False;
end;

function SpaceOf(Points, Percent, Single: Double): Double;
begin
  Result := 0;
  if Points <> Unset then
    Result := PointsToPixels(Points);
  if Percent <> Unset then
    Result := Result + Single * Percent / 100;
end;

{ Fills the line up to the right edge }
procedure Justify(var Runs: TGlyphRuns; Extra: Double; Metrics: TSlideMetrics);
var
  I, J, At, Start, Blanks, Remaining, Here, Letters, Seen: Integer;
  Per, Shift, X, Sum, Natural: Double;
  Text: string;
  Pieces: array of string;
  New: TGlyphRuns;
  Piece: TGlyphRun;
begin
  Blanks := 0;
  for I := 0 to High(Runs) do
  begin
    if Runs[I].RightToLeft then
    begin
      Blanks := 0;
      Break;
    end;
    Text := Runs[I].Text;
    if I = High(Runs) then
      Text := TrimRight(Text);
    for J := 1 to Length(Text) do
      if Text[J] = ' ' then
        Inc(Blanks);
  end;
  if Extra <= 0 then Exit;
  if Blanks = 0 then
  begin
    Letters := 0;
    for I := 0 to High(Runs) do
      Inc(Letters, LetterCount(Runs[I].Text));
    if Letters < 2 then Exit;
    Per := Extra / (Letters - 1);
    Seen := 0;
    for I := 0 to High(Runs) do
    begin
      Letters := LetterCount(Runs[I].Text);
      Runs[I].X := Runs[I].X + Seen * Per;
      Runs[I].Width := Runs[I].Width + Letters * Per;
      Runs[I].Spacing := Runs[I].Spacing + Per;
      Inc(Seen, Letters);
    end;
    Exit;
  end;
  Per := Extra / Blanks;
  Remaining := Blanks;
  Shift := 0;
  New := nil;
  for I := 0 to High(Runs) do
  begin
    Text := Runs[I].Text;
    if (Remaining <= 0) or (Pos(' ', Text) = 0) then
    begin
      SetLength(New, Length(New) + 1);
      New[High(New)] := Runs[I];
      New[High(New)].X := Runs[I].X + Shift;
      Continue;
    end;
    { Words with the blanks behind them }
    Pieces := nil;
    At := 1;
    while At <= Length(Text) do
    begin
      Start := At;
      while (At <= Length(Text)) and (Text[At] <> ' ') do
        Inc(At);
      while (At <= Length(Text)) and (Text[At] = ' ') do
        Inc(At);
      SetLength(Pieces, Length(Pieces) + 1);
      Pieces[High(Pieces)] := Copy(Text, Start, At - Start);
    end;
    Sum := 0;
    for J := 0 to High(Pieces) do
      Sum := Sum + Metrics.Measure(Pieces[J], Runs[I].Style) +
        Runs[I].Spacing * LetterCount(Pieces[J]);
    X := Runs[I].X + Shift;
    Start := Runs[I].Start;
    for J := 0 to High(Pieces) do
    begin
      Natural := Metrics.Measure(Pieces[J], Runs[I].Style) +
        Runs[I].Spacing * LetterCount(Pieces[J]);
      if Sum > 0 then
        Natural := Natural * Runs[I].Width / Sum;
      Here := Min(Length(Pieces[J]) - Length(TrimRight(Pieces[J])), Remaining);
      Dec(Remaining, Here);
      Piece := Runs[I];
      Piece.Text := Pieces[J];
      Piece.X := X;
      Piece.Width := Natural + Here * Per;
      Piece.Start := Start;
      Piece.Count := Min(Length(Pieces[J]), Runs[I].Start + Runs[I].Count - Start);
      Inc(Start, Piece.Count);
      X := X + Piece.Width;
      Shift := Shift + Here * Per;
      SetLength(New, Length(New) + 1);
      New[High(New)] := Piece;
    end;
  end;
  Runs := New;
end;

function LayoutAll(const Body: TSlideBody; Avail: Double; Metrics: TSlideMetrics;
  Scale, Reduction: Double; IsCell: Boolean; Aspect: TAspectOf): TTextLayout;
var
  Counter: TNumberCounter;
  P, L, R, Number: Integer;
  Para: ^TSlideParagraph;
  Laid: TLaidLines;
  Y, Left, Indent, Right, Width, Descent: Double;
  HasBullet, Mirror, InFont, Spread: Boolean;
  Align: TSlideAlign;
  BulletLook: TLetterStyle;
  Sign, Media: string;
  BulletWidth, BulletHeight, BulletX, Overflow, FirstShift: Double;
  Single, Baseline, LineWidth, First, Extra, Off, DX, Edge: Double;
  Line: TTextLine;
  Bullet: TGlyphRun;
begin
  Result := Default(TTextLayout);
  Counter := Default(TNumberCounter);
  Y := 0;
  for P := 0 to High(Body.Paragraphs) do
  begin
    Para := @Body.Paragraphs[P];
    Left := Para^.Look.Left;
    if Left = Unset then
      Left := Para^.Level * 457200;
    Left := EmuToPixels(Left);
    Indent := 0;
    if Para^.Look.Indent <> Unset then
      Indent := EmuToPixels(Para^.Look.Indent);
    HasBullet := HasInk(Para^) and (Para^.Look.Bullet.Kind > bkNone);
    Number := Counter.Next(Para^, HasInk(Para^));
    Media := '';
    Sign := '';
    InFont := False;
    if HasBullet then
      case Para^.Look.Bullet.Kind of
        bkNumber: Sign := NumberSign(Number, Para^.Look.Bullet.Scheme);
        bkPicture:
          if Assigned(Aspect) and (Para^.Look.Bullet.Media <> '') then
            Media := Para^.Look.Bullet.Media
          else
            Sign := '•';
      else
        Sign := BulletText(Para^.Look.Bullet.Font, Para^.Look.Bullet.Text, InFont);
      end;
    Right := EmuToPixels(Para^.MarginRight);
    Width := Max(Avail - Left - Right, 1);
    Mirror := IsParagraphRightToLeft(Para^);
    Align := Para^.Look.Align;
    if (Align = saUnset) and Mirror then
      Align := saRight;
    BulletWidth := 0;
    BulletHeight := 0;
    if HasBullet then
    begin
      BulletLook := BulletStyle(StyleOf(Para^.Runs[0], Scale, 1), Para^.Look.Bullet, Scale);
      if InFont then
        BulletLook.Font := Para^.Look.Bullet.Font;
      if Media <> '' then
      begin
        BulletHeight := BulletLook.Size * 0.75;
        BulletWidth := BulletHeight * Aspect(Media);
      end
      else
        BulletWidth := Metrics.Measure(Sign, BulletLook);
    end;
    BulletX := Max(Left + Indent, 0);
    Overflow := 0;
    if HasBullet then
    begin
      Overflow := Max(BulletX + BulletWidth - Left, 0);
      FirstShift := Overflow;
    end
    else
      FirstShift := Max(Indent, -Left);
    Laid := LayoutParagraph(Para^, Width, Body.Wrap, Metrics, Scale, Reduction, FirstShift, Left);
    Single := Laid[0].Single;
    if P > 0 then
      Y := Y + SpaceOf(Para^.Look.BeforePoints, Para^.Look.BeforePercent, Single);
    for L := 0 to High(Laid) do
    begin
      Baseline := Y + Laid[L].Lead + Laid[L].Ascent;
      Result.InkBottom := Max(Result.InkBottom, Baseline + Laid[L].Descent);
      LineWidth := 0;
      for R := 0 to High(Laid[L].Runs) do
        LineWidth := Max(LineWidth, Laid[L].Runs[R].X + Laid[L].Runs[R].Width);
      First := 0;
      if L = 0 then
        First := FirstShift;
      Spread := False;
      if (Align = saJustify) and Body.Wrap and (L < High(Laid)) and
        not Laid[L].EndsWithBreak and (Laid[L].Runs <> nil) then
      begin
        Extra := Width - First - LineWidth;
        Spread := Extra > 0;
        Justify(Laid[L].Runs, Extra, Metrics);
      end;
      Off := 0;
      case Align of
        saCenter: Off := (Width - First - LineWidth) / 2;
        saRight: Off := Width - First - LineWidth;
      end;
      DX := Left + First + Off;
      if Mirror then
      begin
        Edge := Avail - Left - First;
        if (Align = saLeft) or Spread then
          DX := Right
        else if Align = saCenter then
          DX := Right + (Edge - Right - LineWidth) / 2
        else
          DX := Edge - LineWidth;
      end;
      Line := Default(TTextLine);
      Line.Runs := Laid[L].Runs;
      for R := 0 to High(Line.Runs) do
      begin
        Line.Runs[R].X := Line.Runs[R].X + DX;
        Line.Runs[R].Baseline := Line.Runs[R].Baseline + Baseline;
      end;
      if HasBullet and (L = 0) then
      begin
        Bullet := Default(TGlyphRun);
        Bullet.Text := Sign;
        Bullet.Media := Media;
        Bullet.Style := BulletLook;
        Bullet.Style.Italic := False;
        Bullet.Width := BulletWidth;
        Bullet.Baseline := Baseline;
        Bullet.IsBullet := True;
        Bullet.Color := Para^.Look.Bullet.Color;
        if Bullet.Color = NoColor then
          Bullet.Color := Para^.Runs[0].Color;
        if Bullet.Color = NoColor then
          Bullet.Color := $FF000000;
        if Media <> '' then
          Bullet.Ascent := BulletHeight
        else
          Metrics.Heights(BulletLook, Bullet.Ascent, Descent);
        Bullet.X := BulletX + Off;
        if Mirror then
          Bullet.X := DX + LineWidth + Left + Overflow - BulletX - BulletWidth;
        Insert(Bullet, Line.Runs, 0);
      end;
      Line.Top := Y;
      Line.Height := Laid[L].Height;
      Line.Left := DX;
      Line.Baseline := Baseline;
      Line.Para := P;
      Line.IsFirst := L = 0;
      Line.Start := Laid[L].Start;
      Line.Finish := Laid[L].Finish;
      SetLength(Result.Lines, Length(Result.Lines) + 1);
      Result.Lines[High(Result.Lines)] := Line;
      Y := Y + Laid[L].Height;
    end;
    if not IsCell or (P < High(Body.Paragraphs)) then
      Y := Y + SpaceOf(Para^.Look.AfterPoints, Para^.Look.AfterPercent, Single);
  end;
  Result.ContentHeight := Y;
end;

procedure MoveLines(var Lines: TTextLines; DX, DY: Double);
var
  L, R: Integer;
begin
  for L := 0 to High(Lines) do
  begin
    Lines[L].Top := Lines[L].Top + DY;
    Lines[L].Left := Lines[L].Left + DX;
    Lines[L].Baseline := Lines[L].Baseline + DY;
    for R := 0 to High(Lines[L].Runs) do
    begin
      Lines[L].Runs[R].X := Lines[L].Runs[R].X + DX;
      Lines[L].Runs[R].Baseline := Lines[L].Runs[R].Baseline + DY;
    end;
  end;
end;

procedure FlowIntoColumns(var Layout: TTextLayout; Height, Stride: Double; Columns: Integer);
var
  L, Col: Integer;
  ColTop, Top, Bottom: Double;
  One: TTextLines;
begin
  Col := 0;
  ColTop := 0;
  Bottom := 0;
  for L := 0 to High(Layout.Lines) do
  begin
    Top := Layout.Lines[L].Top - ColTop;
    if (Col < Columns - 1) and (Top > 0) and (Top + Layout.Lines[L].Height > Height) then
    begin
      Inc(Col);
      ColTop := Layout.Lines[L].Top;
      Top := 0;
    end;
    One := Copy(Layout.Lines, L, 1);
    MoveLines(One, Col * Stride, Top - Layout.Lines[L].Top);
    Layout.Lines[L] := One[0];
    Bottom := Max(Bottom, Top + Layout.Lines[L].Height);
  end;
  Layout.ContentHeight := Bottom;
  Layout.InkBottom := Bottom;
end;

{ Text that runs downwards, letter below letter. Latin words lie on their side. }
function LayoutDownwards(const Body: TSlideBody; Width, Height: Double;
  Metrics: TSlideMetrics): TTextLayout;
type
  TColumn = record
    Runs: TGlyphRuns;
    Used, Wide, Before, After, Size: Double;
    Para, Start, Finish: Integer;
    IsFirst: Boolean;
  end;
var
  Columns: array of TColumn;
  Column: TColumn;
  Counter: TNumberCounter;
  P, I, K, At, Size, FirstColumn, Ends: Integer;
  Scale, X, DY, All, Ascent, Descent: Double;
  Tokens: TTokens;
  Letter, Sign: TToken;
  Number: Integer;
  InFont, FromLeft: Boolean;
  Line: TTextLine;

  procedure Finish(Upto: Integer);
  begin
    if Column.Runs = nil then
    begin
      Column.Size := DefaultSize;
      if Scale <> 1 then
        Column.Size := Max(1, Floor(DefaultSize * Scale + 0.5));
      Column.Size := PointsToPixels(Column.Size);
    end;
    Column.Wide := LineHeight(Body.Paragraphs[P], Column.Size, 0);
    Column.Para := P;
    Column.Start := Ends;
    Column.Finish := Upto;
    Column.IsFirst := Length(Columns) = FirstColumn;
    Ends := Upto;
    SetLength(Columns, Length(Columns) + 1);
    Columns[High(Columns)] := Column;
    Column := Default(TColumn);
  end;

  procedure Put(const Token: TToken; Turned, IsBullet: Boolean);
  var
    Glyphs: TGlyphRun;
    Advance: Double;
  begin
    Metrics.Heights(Token.Style, Ascent, Descent);
    if Turned then
      Advance := TokenWidth(Token, Metrics)
    else
      Advance := Ascent + Descent + Token.Spacing;
    if Body.Wrap and (Column.Runs <> nil) and (Column.Used + Advance > Height) then
      Finish(Token.Start);
    Glyphs := FromToken(Token, Body.Paragraphs[P], Scale, Metrics);
    Glyphs.Baseline := Column.Used + Ascent;
    Glyphs.IsBullet := IsBullet;
    if IsBullet and (Body.Paragraphs[P].Look.Bullet.Color <> NoColor) then
      Glyphs.Color := Body.Paragraphs[P].Look.Bullet.Color;
    if Turned then
    begin
      Glyphs.Turn := 90;
      Glyphs.Width := Advance;
    end
    else
      Glyphs.Width := Metrics.Measure(Token.Text, Token.Style);
    Insert(Glyphs, Column.Runs, Length(Column.Runs));
    Column.Size := Max(Column.Size, Token.Style.Size);
    Column.Used := Column.Used + Advance;
  end;

begin
  Result := Default(TTextLayout);
  Result.Vertical := Body.Vertical;
  Scale := 1;
  if (Body.Autofit = 'shrink') and (Body.FontScale > 0) then
    Scale := Body.FontScale;
  Result.FontScale := Scale;
  Columns := nil;
  Counter := Default(TNumberCounter);
  for P := 0 to High(Body.Paragraphs) do
  begin
    FirstColumn := Length(Columns);
    Column := Default(TColumn);
    Ends := 0;
    Number := Counter.Next(Body.Paragraphs[P], HasInk(Body.Paragraphs[P]));
    if HasInk(Body.Paragraphs[P]) and (Body.Paragraphs[P].Look.Bullet.Kind > bkNone) then
    begin
      Sign := Default(TToken);
      Sign.Free := -1;
      Sign.Style := BulletStyle(StyleOf(Body.Paragraphs[P].Runs[0], Scale, 1),
        Body.Paragraphs[P].Look.Bullet, Scale);
      case Body.Paragraphs[P].Look.Bullet.Kind of
        bkNumber: Sign.Text := NumberSign(Number, Body.Paragraphs[P].Look.Bullet.Scheme);
        bkPicture: Sign.Text := '•';
      else
        Sign.Text := BulletText(Body.Paragraphs[P].Look.Bullet.Font,
          Body.Paragraphs[P].Look.Bullet.Text, InFont);
        if InFont then
          Sign.Style.Font := Body.Paragraphs[P].Look.Bullet.Font;
      end;
      Put(Sign, False, True);
    end;
    Tokens := Tokenize(Body.Paragraphs[P], Scale);
    for I := 0 to High(Tokens) do
      if Tokens[I].IsBreak then
      begin
        Finish(Tokens[I].Start);
        Ends := Tokens[I].Start + Tokens[I].Count;
      end
      else if (Body.Vertical <> 'wordArtVert') and not HasWide(Tokens[I].Text) and
        (Trim(Tokens[I].Text) <> '') then
        Put(Tokens[I], True, False)
      else
      begin
        At := 1;
        while At <= Length(Tokens[I].Text) do
        begin
          Size := ClusterLength(Tokens[I].Text, At);
          Letter := Tokens[I];
          Letter.Text := Copy(Tokens[I].Text, At, Size);
          Letter.Start := Tokens[I].Start + At - 1;
          Letter.Count := Size;
          Put(Letter, False, False);
          Inc(At, Size);
        end;
      end;
    K := 0;
    for I := 0 to High(Body.Paragraphs[P].Runs) do
      Inc(K, Length(Body.Paragraphs[P].Runs[I].Text));
    if (Column.Runs <> nil) or (Length(Columns) = FirstColumn) then
      Finish(K);
    with Body.Paragraphs[P].Look do
    begin
      Columns[FirstColumn].Before := SpaceOf(BeforePoints, BeforePercent,
        Columns[FirstColumn].Wide);
      Columns[High(Columns)].After := SpaceOf(AfterPoints, AfterPercent,
        Columns[FirstColumn].Wide);
    end;
  end;
  All := 0;
  for I := 0 to High(Columns) do
    All := All + Columns[I].Before + Columns[I].Wide + Columns[I].After;
  FromLeft := Body.Vertical = 'wordArtVert';
  X := 0;
  if Body.Anchor = 'ctr' then
    X := (Width - All) / 2
  else if Body.Anchor = 'b' then
    X := Width - All;
  if not FromLeft then
    X := Width - X;
  for I := 0 to High(Columns) do
  begin
    if FromLeft then
      X := X + Columns[I].Before
    else
      X := X - Columns[I].Before - Columns[I].Wide;
    DY := 0;
    case Body.Paragraphs[Columns[I].Para].Look.Align of
      saCenter: DY := (Height - Columns[I].Used) / 2;
      saRight: DY := Height - Columns[I].Used;
    end;
    Line := Default(TTextLine);
    Line.Runs := Columns[I].Runs;
    for K := 0 to High(Line.Runs) do
    begin
      if Line.Runs[K].Turn = 90 then
        Line.Runs[K].X := X + (Columns[I].Wide + Line.Runs[K].Style.Size) / 2
      else
        Line.Runs[K].X := X + (Columns[I].Wide - Line.Runs[K].Width) / 2;
      Line.Runs[K].Baseline := Line.Runs[K].Baseline + DY;
    end;
    Line.Top := DY;
    Line.Height := Columns[I].Used;
    Line.Left := X;
    Line.Baseline := DY + Columns[I].Size * 0.8;
    Line.Para := Columns[I].Para;
    Line.IsFirst := Columns[I].IsFirst;
    Line.Start := Columns[I].Start;
    Line.Finish := Columns[I].Finish;
    SetLength(Result.Lines, Length(Result.Lines) + 1);
    Result.Lines[High(Result.Lines)] := Line;
    Result.ContentHeight := Max(Result.ContentHeight, DY + Columns[I].Used);
    if FromLeft then
      X := X + Columns[I].Wide + Columns[I].After
    else
      X := X - Columns[I].After;
  end;
  Result.InkBottom := Result.ContentHeight;
end;

function LayoutBody(const Body: TSlideBody; BoxWidth, BoxHeight: Double; Metrics: TSlideMetrics;
  const Options: TLayoutOptions; Aspect: TAspectOf): TTextLayout;
var
  Width, Height, ColumnWidth, Gap, Scale, Reduction, Stored, StoredReduction: Double;
  Flat: TSlideBody;
  L, R, I: Integer;
  TopOff, Extra, Smallest, Largest, X, Shift: Double;
  Insets: TSlideRect;

  { From the first line with letters to the last one }
  function Span(const Layout: TTextLayout): Double;
  var
    K, J: Integer;
    Top, Bottom: Double;
    HasTop, Any: Boolean;
  begin
    HasTop := False;
    Top := 0;
    Bottom := 0;
    for K := 0 to High(Layout.Lines) do
    begin
      Any := False;
      for J := 0 to High(Layout.Lines[K].Runs) do
        Any := Any or (Trim(Layout.Lines[K].Runs[J].Text) <> '');
      if not Any then Continue;
      if not HasTop then
        Top := Layout.Lines[K].Top;
      HasTop := True;
      Bottom := Layout.Lines[K].Top + Layout.Lines[K].Height;
    end;
    if HasTop then
      Result := Bottom - Top
    else
      Result := Layout.ContentHeight;
  end;

begin
  Insets.Left := EmuToPixels(Body.Insets.Left);
  Insets.Top := EmuToPixels(Body.Insets.Top);
  Insets.Right := EmuToPixels(Body.Insets.Right);
  Insets.Bottom := EmuToPixels(Body.Insets.Bottom);
  Width := Max(BoxWidth - Insets.Left - Insets.Right, 1);
  Height := Max(BoxHeight - Insets.Top - Insets.Bottom, 1);
  if (Body.Vertical = 'vert') or (Body.Vertical = 'vert270') then
  begin
    { The same as a box that lies on its side }
    Flat := Body;
    Flat.Vertical := '';
    Flat.Insets.Left := Body.Insets.Top;
    Flat.Insets.Right := Body.Insets.Bottom;
    Flat.Insets.Top := Body.Insets.Left;
    Flat.Insets.Bottom := Body.Insets.Right;
    Result := LayoutBody(Flat, BoxHeight, BoxWidth, Metrics, Options, Aspect);
    Result.Insets := Insets;
    Result.Vertical := Body.Vertical;
    Result.ContentHeight := 0;
    for L := 0 to High(Result.Lines) do
      for R := 0 to High(Result.Lines[L].Runs) do
        with Result.Lines[L].Runs[R] do
        begin
          Result.ContentHeight := Max(Result.ContentHeight, X + Width);
          TopOff := 0.8 * Style.Size;
          Extra := X;
          if Body.Vertical = 'vert' then
          begin
            X := Max(BoxWidth - Insets.Left - Insets.Right, 1) - (Baseline - TopOff);
            Baseline := Extra + TopOff;
            Turn := 90;
          end
          else
          begin
            X := Baseline - TopOff;
            Baseline := Height - Extra + TopOff;
            Turn := 270;
          end;
        end;
    Exit;
  end;
  if Body.Vertical <> '' then
  begin
    Result := LayoutDownwards(Body, Width, Height, Metrics);
    Result.Insets := Insets;
    Exit;
  end;
  Gap := 0;
  ColumnWidth := Width;
  if Body.Columns > 1 then
  begin
    Gap := EmuToPixels(Body.ColumnGap);
    ColumnWidth := Max((Width - (Body.Columns - 1) * Gap) / Body.Columns, 1);
  end;
  Stored := 1;
  StoredReduction := 0;
  if Body.Autofit = 'shrink' then
  begin
    if Body.FontScale > 0 then
      Stored := Body.FontScale;
    StoredReduction := Body.LineReduction;
  end;
  Scale := Stored;
  Result := LayoutAll(Body, ColumnWidth, Metrics, Scale, StoredReduction, Options.IsCell, Aspect);
  if (Body.Autofit = 'shrink') and (Options.Refit or (Body.FontScale = 0)) and
    (Span(Result) > Height * Max(1, Body.Columns) * 1.03) then
    for I := 0 to High(ShrinkSteps) do
    begin
      if ShrinkSteps[I, 0] >= Stored - 1E-6 then Continue;
      Scale := ShrinkSteps[I, 0];
      Reduction := Max(ShrinkSteps[I, 1], StoredReduction);
      Result := LayoutAll(Body, ColumnWidth, Metrics, Scale, Reduction, Options.IsCell, Aspect);
      if Span(Result) <= Height * Max(1, Body.Columns) then Break;
    end;
  Result.FontScale := Scale;
  Result.Insets := Insets;
  if Body.Columns > 1 then
    FlowIntoColumns(Result, Height, ColumnWidth + Gap, Body.Columns);
  Extra := Height - Result.InkBottom;
  if Body.Anchor = 'ctr' then
    Extra := Extra / 2
  else if Body.Anchor <> 'b' then
    Extra := 0;
  Shift := 0;
  if Body.AnchorCenter and (Body.Columns <= 1) then
  begin
    Smallest := 1E30;
    Largest := -1E30;
    for L := 0 to High(Result.Lines) do
      for R := 0 to High(Result.Lines[L].Runs) do
        if Result.Lines[L].Runs[R].Text <> '' then
        begin
          X := Result.Lines[L].Runs[R].X;
          Smallest := Min(Smallest, X);
          Largest := Max(Largest, X + Result.Lines[L].Runs[R].Width);
        end;
    if Largest > Smallest then
      Shift := (Width - (Largest - Smallest)) / 2 - Smallest;
  end;
  if (Extra <> 0) or (Shift <> 0) then
    MoveLines(Result.Lines, Shift, Extra);
end;

end.
