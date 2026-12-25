{ How high the lines of a font are in Word. Every program has its own fonts, and Word lays a
  document out with those that it brings along, so the numbers are those of Word and not of the
  font that draws the letters here. They are from apps/docs/src/renderer/line-metrics.ts. }
unit Office.Word.Fonts;

{$mode delphi}{$H+}

interface

uses
  Classes;

type
  { The letters that a font is asked for }
  TWordScript = (wfLatin, wfKorean, wfChinese, wfJapanese);

{ The height of a line with single spacing, as a part of the size }
function WordLineFactor(const Font: string): Double;
{ What of it is below the line that the letters stand on }
function WordDescent(const Font: string): Double;
{ The font that draws the letters on this computer. Of a font that is not there it is one that
  looks like it. The system would take its own font, whose letters have another width in every
  size, so that a line would not fit the place that was measured for it. }
function ScreenFont(const Font: string; Script: TWordScript = wfLatin): string;
{ Whether a font of the screen has no bold letters of its own }
function HasNoBold(const Font: string): Boolean;

var
  { The names of the fonts of this computer. Without them every font is taken as it is. }
  ScreenFonts: TStrings;

implementation

uses
  SysUtils{$ifdef DARWIN}, Vcl.Forms{$endif};

type
  TFactor = record
    { A part of the name. One that begins with "=" is the whole name. }
    Name: string;
    Value: Double;
  end;

const
  { The first one that fits }
  Factors: array[0..104] of TFactor = (
    (Name: '=symbol'; Value: 1.2251), (Name: '=wingdings'; Value: 1.1099),
    (Name: '=wingdings 2'; Value: 1.0542), (Name: '=wingdings 3'; Value: 1.1387),
    (Name: '=webdings'; Value: 1), (Name: 'aptos'; Value: 1.22),
    (Name: 'mingliu'; Value: 1.3029), (Name: 'nanumgothic'; Value: 1.495),
    (Name: 'nanum gothic'; Value: 1.495), (Name: '나눔고딕'; Value: 1.495),
    (Name: '나눔 고딕'; Value: 1.495), (Name: 'nanummyeongjo'; Value: 1.5),
    (Name: 'nanum myeongjo'; Value: 1.5), (Name: '나눔명조'; Value: 1.5),
    (Name: '나눔 명조'; Value: 1.5), (Name: 'malgun'; Value: 1.7371),
    (Name: '맑은'; Value: 1.7371), (Name: 'batang'; Value: 1.3029),
    (Name: 'gungsuh'; Value: 1.3029), (Name: 'gulim'; Value: 1.3029),
    (Name: 'dotum'; Value: 1.3029), (Name: 'noto sans kr'; Value: 1.3029),
    (Name: '游'; Value: 1.44), (Name: 'yu gothic'; Value: 1.44),
    (Name: 'yu mincho'; Value: 1.44), (Name: 'meiryo ui'; Value: 1.65),
    (Name: 'メイリオ ui'; Value: 1.65), (Name: 'meiryo'; Value: 1.9429),
    (Name: 'メイリオ'; Value: 1.9429), (Name: 'mincho'; Value: 1.3029),
    (Name: '明朝'; Value: 1.3029), (Name: 'ゴシック'; Value: 1.3029),
    (Name: 'ms gothic'; Value: 1.3029), (Name: 'ms pgothic'; Value: 1.3029),
    (Name: 'hiragino'; Value: 1.3029), (Name: 'noto sans cjk'; Value: 1.3029),
    (Name: 'noto serif cjk'; Value: 1.3029), (Name: 'source han'; Value: 1.3029),
    (Name: 'simsun'; Value: 1.3029), (Name: '仿宋'; Value: 1.3029),
    (Name: 'fangsong'; Value: 1.3029), (Name: 'songti'; Value: 1.7),
    (Name: 'stsong'; Value: 1.7), (Name: 'zhongsong'; Value: 1.725),
    (Name: '中宋'; Value: 1.725), (Name: 'stxihei'; Value: 1.79),
    (Name: '楷体_gb2312'; Value: 1.7143), (Name: '黑体'; Value: 1.3029),
    (Name: 'simhei'; Value: 1.3029), (Name: '楷体'; Value: 1.3029),
    (Name: 'kaiti'; Value: 1.3029), (Name: 'yahei'; Value: 1.7143),
    (Name: '雅黑'; Value: 1.7143), (Name: 'dengxian'; Value: 1.36),
    (Name: '等线'; Value: 1.36), (Name: '標楷'; Value: 1.7143),
    (Name: 'dfkai'; Value: 1.7143), (Name: 'jhenghei'; Value: 1.775),
    (Name: '正黑'; Value: 1.775), (Name: '宋'; Value: 1.3029),
    (Name: 'simplified arabic'; Value: 1.66), (Name: 'traditional arabic'; Value: 1.5),
    (Name: 'times'; Value: 1.15), (Name: 'liberation serif'; Value: 1.15),
    (Name: 'georgia pro'; Value: 0.98), (Name: 'georgia'; Value: 1.1375),
    (Name: 'cambria'; Value: 1.172), (Name: 'caladea'; Value: 1.172),
    (Name: 'palatino linotype'; Value: 1.35), (Name: 'palatino'; Value: 1.105),
    (Name: 'nunito'; Value: 1.365), (Name: 'poppins'; Value: 1.5),
    (Name: 'dm sans'; Value: 1.302), (Name: 'helvetica neue'; Value: 1),
    (Name: 'helvetica'; Value: 1.2), (Name: 'arial unicode'; Value: 1.74),
    (Name: 'arial'; Value: 1.15), (Name: 'liberation sans'; Value: 1.15),
    (Name: 'calibri'; Value: 1.22), (Name: 'carlito'; Value: 1.22),
    (Name: 'tahoma'; Value: 1.2083), (Name: 'verdana'; Value: 1.2167),
    (Name: 'dejavu'; Value: 1.2167), (Name: 'consolas'; Value: 1.1667),
    (Name: 'courier'; Value: 1.1333), (Name: 'century gothic'; Value: 1.226),
    (Name: 'century'; Value: 1.206), (Name: 'book antiqua'; Value: 1.21),
    (Name: 'segoe ui'; Value: 1.3301), (Name: 'segoe'; Value: 1.15),
    (Name: 'lato'; Value: 1.2), (Name: 'trebuchet'; Value: 1.1615),
    (Name: 'comic sans'; Value: 1.3936), (Name: '=inter'; Value: 1.21),
    (Name: 'ubuntu'; Value: 1.15), (Name: 'avenir'; Value: 1.369),
    (Name: 'lucida handwriting'; Value: 1.3794), (Name: 'lucida console'; Value: 1),
    (Name: 'lucida sans'; Value: 1.179), (Name: 'bradley hand'; Value: 1.25),
    (Name: 'open sans'; Value: 1.365), (Name: 'roboto'; Value: 1.172),
    (Name: 'montserrat'; Value: 1.219), (Name: 'merriweather'; Value: 1.257),
    (Name: 'apple sd gothic'; Value: 1.56));

  Descents: array[0..24] of TFactor = (
    (Name: 'calibri'; Value: 0.2686), (Name: 'carlito'; Value: 0.2686),
    (Name: 'aptos'; Value: 0.2817), (Name: 'cambria'; Value: 0.2222),
    (Name: 'caladea'; Value: 0.2222), (Name: 'times'; Value: 0.2163),
    (Name: 'liberation serif'; Value: 0.2163), (Name: 'arial'; Value: 0.2119),
    (Name: 'helvetica'; Value: 0.2119), (Name: 'liberation sans'; Value: 0.2119),
    (Name: 'georgia'; Value: 0.2192), (Name: 'consolas'; Value: 0.251),
    (Name: 'courier'; Value: 0.3003), (Name: 'verdana'; Value: 0.21),
    (Name: 'tahoma'; Value: 0.2065), (Name: 'segoe ui'; Value: 0.251),
    (Name: 'roboto'; Value: 0.25), (Name: 'lato'; Value: 0.213),
    (Name: 'montserrat'; Value: 0.251), (Name: 'dm sans'; Value: 0.31),
    (Name: 'merriweather'; Value: 0.273), (Name: 'open sans'; Value: 0.293),
    (Name: '=symbol'; Value: 0.2197), (Name: '=wingdings'; Value: 0.211),
    (Name: 'malgun'; Value: 0.4485));

  { Fonts of Windows and Office with those that take their place, the best one first. Carlito GO
    and Caladea come with the program and have letters of the same width as the ones that they
    are for. Longer names come before those that are a part of them. }
  Screens: array[0..55, 0..1] of string = (
    ('calibri', 'Carlito GO|Carlito'), ('carlito', 'Carlito GO'), ('aptos mono', 'Menlo'),
    ('aptos', 'Carlito GO|Carlito'), ('cambria', 'Caladea|Times New Roman'),
    ('liberation serif', 'Times New Roman'), ('liberation sans', 'Arial'),
    ('liberation mono', 'Courier New'), ('palatino', 'Palatino'),
    ('book antiqua', 'Palatino'), ('garamond', 'Times New Roman'), ('consolas', 'Menlo'),
    ('lucida console', 'Menlo'), ('cascadia', 'Menlo'), ('courier', 'Courier New'),
    ('lucida sans', 'Lucida Grande'), ('century gothic', 'Futura'),
    ('century', 'Times New Roman'), ('segoe', 'Helvetica Neue'),
    ('dejavu sans mono', 'Menlo'), ('dejavu sans', 'Verdana'),
    ('dejavu serif', 'Georgia'), ('나눔고딕', 'NanumGothic|Nanum Gothic|Apple SD Gothic Neo'),
    ('나눔 고딕', 'NanumGothic|Nanum Gothic|Apple SD Gothic Neo'),
    ('나눔명조', 'NanumMyeongjo|Nanum Myeongjo|AppleMyungjo'),
    ('나눔 명조', 'NanumMyeongjo|Nanum Myeongjo|AppleMyungjo'),
    ('nanummyeongjo', 'Nanum Myeongjo|AppleMyungjo'), ('batang', 'AppleMyungjo'),
    ('바탕', 'AppleMyungjo'), ('gungsuh', 'GungSeo|AppleMyungjo'),
    ('궁서', 'GungSeo|AppleMyungjo'), ('명조', 'AppleMyungjo'),
    ('mincho', 'Hiragino Mincho ProN'), ('明朝', 'Hiragino Mincho ProN'),
    ('ms gothic', 'Hiragino Sans'), ('ms pgothic', 'Hiragino Sans'),
    ('yu gothic', 'YuGothic|Hiragino Sans'), ('meiryo', 'Hiragino Sans'),
    ('ゴシック', 'Hiragino Sans'), ('simsun', 'Songti SC|STSong'),
    ('fangsong', 'STFangsong|Songti SC'), ('仿宋', 'STFangsong|Songti SC'),
    ('mingliu', 'Songti TC'), ('宋', 'Songti SC|STSong'), ('simhei', 'Heiti SC|PingFang SC'),
    ('黑体', 'Heiti SC|PingFang SC'), ('kaiti', 'Kaiti SC|STKaiti|PingFang SC'),
    ('楷体', 'Kaiti SC|STKaiti|PingFang SC'), ('yahei', 'PingFang SC'),
    ('雅黑', 'PingFang SC'), ('dengxian', 'PingFang SC'), ('等线', 'PingFang SC'),
    ('jhenghei', 'PingFang TC'),
    ('malgun', 'Apple SD Gothic Neo'), ('gulim', 'Apple SD Gothic Neo'),
    ('dotum', 'Apple SD Gothic Neo'));

  { For letters that the font of the document does not have }
  ScriptFonts: array[TWordScript] of string = ('Arial', 'Apple SD Gothic Neo', 'PingFang SC',
    'Hiragino Sans');

var
  LastFont: string;
  LastFactor, LastDescent: Double;
  { The questions to ScreenFont with their answers: the number of the font behind the first one,
    or 0 for the name as it is }
  Known: TStringList;
  { The fonts that they are about }
  KnownFonts: TStrings;

function Fits(const Name, Part: string): Boolean;
begin
  if Part[1] = '=' then
    Result := Name = Copy(Part, 2, MaxInt)
  else
    Result := Pos(Part, Name) > 0;
end;

{ Whether the name is in Korean, Chinese or Japanese letters }
function IsWideName(const Name: string): Boolean;
var
  I: Integer;
begin
  for I := 1 to Length(Name) do
    if Name[I] >= #$E3 then
      Exit(True);
  Result := False;
end;

function HasHangul(const Name: string): Boolean;
var
  I: Integer;
begin
  for I := 1 to Length(Name) do
    if Name[I] in [#$EA..#$ED] then
      Exit(True);
  Result := False;
end;

procedure LookUpFont(const Font: string);
var
  Name: string;
  Item: TFactor;
  IsLatin: Boolean;
begin
  if (Font = LastFont) and (LastFactor > 0) then Exit;
  LastFont := Font;
  Name := LowerCase(Trim(Font));
  LastFactor := 1.172;
  if IsWideName(Name) then
    LastFactor := 1.3029;
  for Item in Factors do
    if Fits(Name, Item.Name) then
    begin
      LastFactor := Item.Value;
      Break;
    end;
  IsLatin := False;
  LastDescent := 0.25;
  for Item in Descents do
    if Fits(Name, Item.Name) then
    begin
      LastDescent := Item.Value;
      IsLatin := True;
      Break;
    end;
  { Fonts for East Asian text have half of the space between lines below. }
  if not IsLatin and (LastFactor > 1.28) then
    LastDescent := LastFactor * 0.2264
  else if Pos('맑은', Name) > 0 then
    LastDescent := 0.4485;
end;

function WordLineFactor(const Font: string): Double;
begin
  LookUpFont(Font);
  Result := LastFactor;
end;

function WordDescent(const Font: string): Double;
begin
  LookUpFont(Font);
  Result := LastDescent;
end;

{ Whether it is a common font without letters of East Asia }
function IsLatinFont(const Name: string): Boolean;
var
  Item: TFactor;
begin
  Result := False;
  if (Pos('malgun', Name) > 0) or (Pos('unicode', Name) > 0) or IsWideName(Name) then Exit;
  for Item in Descents do
    if Fits(Name, Item.Name) then
      Exit(True);
end;

{ A font for Japanese or Chinese has no Korean letters. Returns the Korean font that looks like
  it, or nothing for any other font. }
function KoreanFor(const Name: string): string;
const
  Serif: array[0..12] of string = ('mincho', '明朝', 'simsun', 'songti', 'stsong', 'zhongsong',
    'fangsong', '仿宋', 'mingliu', '宋', 'kaiti', '楷体', '標楷');
  Sans: array[0..15] of string = ('ms gothic', 'ms pgothic', 'ms ui gothic', 'yu gothic',
    'yugothic', 'ゴシック', 'meiryo', 'メイリオ', 'hiragino', 'simhei', '黑体', 'yahei', '雅黑',
    'dengxian', '等线', 'pingfang');
var
  Part: string;
begin
  for Part in Serif do
    if Pos(Part, Name) > 0 then
      Exit('AppleMyungjo');
  for Part in Sans do
    if Pos(Part, Name) > 0 then
      Exit(ScriptFonts[wfKorean]);
  Result := '';
end;

{ The number of the font, or -1 }
function FindFont(Fonts: TStrings; const Font: string; Script: TWordScript): Integer;
var
  Name, Part: string;
  I: Integer;
begin
  Name := LowerCase(Trim(Font));
  if Script = wfKorean then
  begin
    Result := Fonts.IndexOf(KoreanFor(Name));
    if Result >= 0 then Exit;
  end;
  if (Script = wfLatin) or not IsLatinFont(Name) then
  begin
    Result := Fonts.IndexOf(Trim(Font));
    if Result >= 0 then Exit;
    for I := 0 to High(Screens) do
      if Pos(Screens[I, 0], Name) > 0 then
      begin
        for Part in Screens[I, 1].Split(['|']) do
        begin
          Result := Fonts.IndexOf(Part);
          if Result >= 0 then Exit;
        end;
        Break;
      end;
  end;
  if (Script = wfLatin) and IsWideName(Name) then
    if HasHangul(Name) then
      Script := wfKorean
    else
      Script := wfChinese;
  Result := Fonts.IndexOf(ScriptFonts[Script]);
end;

function ScreenFont(const Font: string; Script: TWordScript): string;
var
  Key: string;
  I: Integer;
begin
  Result := Font;
{$ifdef DARWIN}
  if ScreenFonts = nil then
    ScreenFonts := Screen.Fonts;
{$endif}
  if ScreenFonts = nil then Exit;
  if Known = nil then
  begin
    Known := TStringList.Create;
    Known.CaseSensitive := True;
    Known.Sorted := True;
  end;
  if KnownFonts <> ScreenFonts then
  begin
    Known.Clear;
    KnownFonts := ScreenFonts;
  end;
  Key := Chr(Ord('0') + Ord(Script)) + Font;
  if not Known.Find(Key, I) then
    I := Known.AddObject(Key, TObject(PtrInt(FindFont(ScreenFonts, Font, Script) + 1)));
  if Known.Objects[I] <> nil then
    Result := ScreenFonts[PtrInt(Known.Objects[I]) - 1];
end;

function HasNoBold(const Font: string): Boolean;
begin
  Result := (Font = 'AppleMyungjo') or (Font = 'GungSeo') or (Font = 'STFangsong') or
    (Font = 'STKaiti');
end;

finalization
  Known.Free;

end.
