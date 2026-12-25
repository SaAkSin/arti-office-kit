{ The themes of a map: 4 skeletons, 8 bands of colors and 3 grounds make 96. From theme-*.ts
  of packages/xmind-engine.

  The colors are contents of the document. They do not follow the light or the dark look of
  the app. The bands, their names and the skeletons are this project's own. }
unit Office.Xmind.Theme;

{$mode delphi}{$H+}

interface

uses
  Office.Json, Office.Xmind.Types;

type
  TThemeFill = (tfNone, tfSoft, tfSolid);
  TThemeBorder = (tbNone, tbOutline, tbUnderline);
  TThemeBranch = (tbCurve, tbRoundedElbow);

  { One level of a skeleton, in pixels }
  TThemeShape = record
    FontSize, FontWeight, PaddingY, PaddingX, Radius: Double;
    Fill: TThemeFill;
    Border: TThemeBorder;
    BorderWidth: Double;
  end;

  { '#rrggbb', or '' for a part that is not drawn }
  TThemeColors = record
    Fill, Text, Border: string;
  end;

  { A main branch with all that is below it }
  TThemeBranchLook = record
    Color: string;
    Main, Sub, TagColors: TThemeColors;
  end;

  TThemeLook = record
    Id: string;
    Ground, Text, StrongText: string;
    Band: array[0..5] of string;
    Central, Main, Sub: TThemeShape;
    SubBranch: TThemeBranch;
    { The sizes of the fourth level and of those below it }
    DeepSizes: array[0..2] of Double;
    CentralColors: TThemeColors;
    Branches: array[0..3] of TThemeBranchLook;
  end;

  { The two settings of a whole map, which are the user's and not the theme's }
  TLineSettings = record
    Tapered, Rainbow: Boolean;
    { The list as the file holds it, or '' }
    Colors: string;
  end;

const
  ThemeSkeletons: array[0..3] of string = ('pill', 'capsule', 'line', 'block');
  ThemeBands: array[0..7] of string = ('paper', 'slate', 'moss', 'harbor', 'clay', 'plum',
    'signal', 'poppy');
  ThemeVariants: array[0..2] of string = ('light', 'dark', 'tint');
  ThemeCount = 96;
  { "skeleton/band/ground" }
  DefaultThemeId = 'pill/paper/light';

  ThemeMainLine = 2.25;
  ThemeSubLine = 1.5;
  ThemeSubLineOpacity = 0.72;
  ThemeCornerRadius = 8;
  ThemeMainGapX = 56;
  ThemeMainGapY = 22;
  ThemeSubGapX = 26;
  ThemeSubGapY = 6;

function ThemeId(Index: Integer): string;
{ -1 for what is no theme }
function ThemeIndex(const Id: string): Integer;
function ThemeLook(const Id: string): TThemeLook;

{ A theme as the file holds it, with new ids. The caller frees it. }
function ThemeTable(const Id: string): TJson;
{ The theme of a sheet, or '' when this app did not write it. Only reads. }
function RecognizeTheme(Theme: TJson): string;
{ Sets the theme of a sheet. The settings of the lines are carried over. }
procedure WriteSheetTheme(Sheet: TJson; const Id: string);

function SheetLineSettings(Sheet: TJson): TLineSettings;
{ These write only their own key, and return whether the sheet has changed. }
function WriteSheetTapered(Sheet: TJson; Value: Boolean): Boolean;
function WriteSheetRainbow(Sheet: TJson; Value: Boolean;
  const PreviousColors: string = ''): Boolean;
{ No theme, or one with nothing but the settings of the lines }
function IsBlankTheme(Theme: TJson): Boolean;
{ Whether the sheet has a theme of another program, which is drawn with the default look }
function IsUnknownTheme(Sheet: TJson): Boolean;

function IsHexColor(const Color: string): Boolean;
function MixColors(const From, Target: string; Amount: Double): string;
function RaiseColor(const Color: string; Step: Integer): string;
function ContrastRatio(const First, Second: string): Double;

implementation

uses
  Classes, SysUtils, Math;

const
  { A light ground, four accents and a dark ink }
  BandColors: array[0..7, 0..5] of string = (
    ('#faf8f3', '#bb4a36', '#106758', '#b48427', '#264684', '#1f2328'),
    ('#f4f6f8', '#015ab0', '#007b80', '#d57241', '#5d3484', '#1b2430'),
    ('#f5f7f0', '#1b6734', '#978f29', '#b4502b', '#004e6e', '#18241d'),
    ('#f2f7fa', '#0975ab', '#2e4195', '#0a684e', '#c07f20', '#12263a'),
    ('#fbf5ef', '#ac5622', '#4a6327', '#ac8823', '#7f293a', '#2b1d18'),
    ('#f9f5fa', '#7a419e', '#d96792', '#047c79', '#313e9b', '#251a2e'),
    ('#ffffff', '#0469e2', '#b5151a', '#23a250', '#6020ab', '#14171c'),
    ('#fdf5f3', '#c9384b', '#34662f', '#bf7f1d', '#752b68', '#2e1a1f'));

  TintGround: Double = 0.1;
  DarkGroundRaise = 62;
  BodyTextSoftening: Double = 0.15;
  SoftMain: Double = 0.16;
  SoftSub: Double = 0.11;
  SoftTag: Double = 0.14;
  SoftFillText: Double = 0.45;
  SoftFillInFile: Double = 0.08;
  { For all text, on what it stands on }
  ReadableContrast: Double = 4.5;
  Steps = 20;

  MapLevel = 'map';
  LineTapered = 'line-tapered';
  MultiLineColors = 'multi-line-colors';
  Tapered = 'tapered';
  SettingOff = 'none';

{ Colors }

type
  TChannels = array[0..2] of Integer;

function IsHexColor(const Color: string): Boolean;
var
  I: Integer;
begin
  Result := (Length(Color) = 7) and (Color[1] = '#');
  for I := 2 to Length(Color) do
    if not (Color[I] in ['0'..'9', 'a'..'f']) then Exit(False);
end;

function ChannelsOf(const Color: string): TChannels;
var
  Value: Integer;
begin
  if not IsHexColor(Color) then
    raise EJsonError.CreateFmt('xmind: not a #rrggbb color: %s', [Color]);
  Value := StrToInt('$' + Copy(Color, 2, 6));
  Result[0] := Value shr 16;
  Result[1] := (Value shr 8) and $FF;
  Result[2] := Value and $FF;
end;

function ColorOf(const Channels: TChannels): string;
begin
  Result := '#' + LowerCase(IntToHex(Channels[0], 2) + IntToHex(Channels[1], 2) +
    IntToHex(Channels[2], 2));
end;

{ These two make every color that goes into a file: the result is the same everywhere. }
function MixColors(const From, Target: string; Amount: Double): string;
var
  A, B: TChannels;
  I: Integer;
  Value: Double;
begin
  A := ChannelsOf(From);
  B := ChannelsOf(Target);
  for I := 0 to 2 do
  begin
    Value := (B[I] - A[I]) * Amount;
    Value := A[I] + Value;
    A[I] := Floor(Value + 0.5);
  end;
  Result := ColorOf(A);
end;

function RaiseColor(const Color: string; Step: Integer): string;
var
  A: TChannels;
  I: Integer;
begin
  A := ChannelsOf(Color);
  for I := 0 to 2 do
    A[I] := Min(255, A[I] + Step);
  Result := ColorOf(A);
end;

function Luminance(const Color: string): Double;
var
  A: TChannels;

  function Share(Channel: Integer): Double;
  begin
    Result := Channel / 255;
    if Result <= 0.04045 then
      Result := Result / 12.92
    else
      Result := Power((Result + 0.055) / 1.055, 2.4);
  end;

begin
  A := ChannelsOf(Color);
  Result := 0.2126 * Share(A[0]) + 0.7152 * Share(A[1]) + 0.0722 * Share(A[2]);
end;

function ContrastRatio(const First, Second: string): Double;
var
  A, B: Double;
begin
  A := Luminance(First);
  B := Luminance(Second);
  Result := (Max(A, B) + 0.05) / (Min(A, B) + 0.05);
end;

{ Color, moved toward another one until it stands off well enough }
function StepToward(const Color, Target, Against: string): string;
var
  Step: Integer;
begin
  for Step := 0 to Steps - 1 do
  begin
    Result := MixColors(Color, Target, Step / Steps);
    if ContrastRatio(Result, Against) >= ReadableContrast then Exit;
  end;
  Result := Target;
end;

{ Ids }

function ThemeId(Index: Integer): string;
begin
  Result := ThemeSkeletons[Index div 24] + '/' + ThemeBands[Index div 3 mod 8] + '/' +
    ThemeVariants[Index mod 3];
end;

function ThemeIndex(const Id: string): Integer;
begin
  for Result := 0 to ThemeCount - 1 do
    if ThemeId(Result) = Id then Exit;
  Result := -1;
end;

{ Looks }

function Shape(FontSize, FontWeight, PaddingY, PaddingX, Radius: Double; Fill: TThemeFill;
  Border: TThemeBorder = tbNone; BorderWidth: Double = 0): TThemeShape;
begin
  Result.FontSize := FontSize;
  Result.FontWeight := FontWeight;
  Result.PaddingY := PaddingY;
  Result.PaddingX := PaddingX;
  Result.Radius := Radius;
  Result.Fill := Fill;
  Result.Border := Border;
  Result.BorderWidth := BorderWidth;
end;

procedure SetSkeleton(var Look: TThemeLook; Skeleton: Integer);
const
  { Rounds the ends of any topic fully }
  Full = 999;
begin
  Look.SubBranch := tbCurve;
  Look.Sub := Shape(13.5, 400, 5, 10, 0, tfNone);
  case Skeleton of
    0:
      begin
        Look.Central := Shape(18, 700, 14, 26, 16, tfSolid);
        Look.Main := Shape(14.5, 650, 7, 16, Full, tfSoft);
      end;
    1:
      begin
        Look.Central := Shape(18, 700, 14, 26, 18, tfSolid);
        Look.Main := Shape(14.5, 650, 7, 16, Full, tfNone, tbOutline, 1.5);
      end;
    2:
      begin
        Look.Central := Shape(18, 700, 14, 26, 10, tfNone, tbOutline, 2);
        Look.Main := Shape(14.5, 650, 5, 4, 0, tfNone, tbUnderline, ThemeMainLine);
        Look.Sub := Shape(13.5, 400, 5, 2, 0, tfNone, tbUnderline, ThemeSubLine);
      end;
  else
    Look.Central := Shape(18, 700, 14, 26, 12, tfSolid);
    Look.Main := Shape(14.5, 650, 7, 16, 10, tfSolid);
    Look.Sub := Shape(13.5, 400, 5, 11, 8, tfSoft);
    Look.SubBranch := tbRoundedElbow;
  end;
end;

function BuildLook(Index: Integer): TThemeLook;
var
  Look: TThemeLook;
  Light, Dark, Color: string;
  OnDark: Boolean;
  I: Integer;

  function ReadableOn(const Fill: string): string;
  begin
    if ContrastRatio(Light, Fill) >= ContrastRatio(Dark, Fill) then
      Result := StepToward(Light, '#ffffff', Fill)
    else
      Result := StepToward(Dark, '#000000', Fill);
  end;

  function Readable(const Wanted, Ground: string): string;
  begin
    Result := StepToward(Wanted, Look.StrongText, Ground);
  end;

begin
  Look := Default(TThemeLook);
  Look.Id := ThemeId(Index);
  for I := 0 to 5 do
    Look.Band[I] := BandColors[Index div 3 mod 8, I];
  Light := Look.Band[0];
  Dark := Look.Band[5];
  OnDark := Index mod 3 = 1;
  Look.Ground := Light;
  Look.StrongText := Dark;
  if OnDark then
  begin
    Look.Ground := Dark;
    Look.StrongText := Light;
  end
  else if Index mod 3 = 2 then
    Look.Ground := MixColors(Light, Look.Band[1], TintGround);
  Look.Text := MixColors(Look.StrongText, Look.Ground, BodyTextSoftening);
  SetSkeleton(Look, Index div 24);
  for I := 0 to 2 do
    Look.DeepSizes[I] := Max(12, Look.Sub.FontSize - 0.5 * (I + 1));

  Look.CentralColors.Text := Look.StrongText;
  if Look.Central.Fill <> tfNone then
  begin
    Look.CentralColors.Fill := Look.StrongText;
    Look.CentralColors.Text := ReadableOn(Look.StrongText);
  end;
  if Look.Central.Border <> tbNone then
    Look.CentralColors.Border := Look.StrongText;

  for I := 0 to 3 do
  begin
    Color := Look.Band[I + 1];
    if OnDark then
      Color := RaiseColor(Color, DarkGroundRaise);
    Look.Branches[I].Color := Color;
    { A filled box takes the text that reads on it. A soft or an outlined one has its color
      in the text. Bare text on a line stays strong. }
    with Look.Branches[I].Main do
      case Look.Main.Fill of
        tfSolid:
          begin
            Fill := Color;
            Text := ReadableOn(Color);
          end;
        tfSoft:
          begin
            Fill := MixColors(Look.Ground, Color, SoftMain);
            Text := Readable(MixColors(Color, Look.StrongText, SoftFillText), Fill);
          end;
      else
        if Look.Main.Border = tbOutline then
          Text := Readable(Color, Look.Ground)
        else
          Text := Look.StrongText;
      end;
    if Look.Main.Border <> tbNone then
      Look.Branches[I].Main.Border := Color;
    if Look.Sub.Fill = tfSoft then
    begin
      Look.Branches[I].Sub.Fill := MixColors(Look.Ground, Color, SoftSub);
      Look.Branches[I].Sub.Text := Readable(Look.Text, Look.Branches[I].Sub.Fill);
    end
    else
      Look.Branches[I].Sub.Text := Readable(Look.Text, Look.Ground);
    if Look.Sub.Border <> tbNone then
      Look.Branches[I].Sub.Border := Color;
    Look.Branches[I].TagColors.Fill := MixColors(Look.Ground, Color, SoftTag);
    Look.Branches[I].TagColors.Text := Readable(Color, Look.Branches[I].TagColors.Fill);
  end;
  Result := Look;
end;

var
  Looks: array[0..ThemeCount - 1] of TThemeLook;

function ThemeLook(const Id: string): TThemeLook;
var
  Index: Integer;
begin
  Index := ThemeIndex(Id);
  if Index < 0 then
    raise EJsonError.CreateFmt('xmind: there is no theme %s', [Id]);
  if Looks[Index].Id = '' then
    Looks[Index] := BuildLook(Index);
  Result := Looks[Index];
end;

{ Tables }

{ A half goes down, so that a thinner line stays the thinner one. }
function WholeNumber(Value: Double): Integer;
begin
  Result := Ceil(Value - 0.5);
end;

function Points(Value: Double): string;
begin
  Result := IntToStr(WholeNumber(Value)) + 'pt';
end;

{ One text color for all that the file may put below the text }
function TextOn(const Surfaces: array of string; const Wanted, StrongText: string): string;
var
  Ends: array[0..2] of string;
  Candidate: string;
  I, Step: Integer;
  Reach: Double;

  function Worst(const Color: string): Double;
  var
    J: Integer;
  begin
    Result := 100;
    for J := 0 to High(Surfaces) do
      Result := Min(Result, ContrastRatio(Color, Surfaces[J]));
  end;

begin
  Ends[0] := StrongText;
  Ends[1] := '#ffffff';
  Ends[2] := '#000000';
  Result := Wanted;
  for I := 0 to 2 do
    for Step := 0 to Steps do
    begin
      Candidate := MixColors(Wanted, Ends[I], Step / Steps);
      Reach := Worst(Candidate);
      if Reach >= ReadableContrast then Exit(Candidate);
      if Reach > Worst(Result) then
        Result := Candidate;
    end;
end;

function LevelOf(const AShape: TThemeShape; const Fill, Text, Line: string; LineWidth: Double;
  Branch: TThemeBranch): TJson;
begin
  Result := TJson.CreateObject;
  Result.Put('fo:font-size', Points(AShape.FontSize));
  Result.Put('fo:font-weight', IntToStr(WholeNumber(AShape.FontWeight / 100) * 100));
  Result.Put('fo:color', Text);
  Result.Put('svg:fill', Fill);
  if AShape.Fill = tfNone then
    Result.Put('fill-pattern', 'none')
  else
    Result.Put('fill-pattern', 'solid');
  Result.Put('line-width', Points(LineWidth));
  Result.Put('line-color', Line);
  Result.Put('border-line-color', Line);
  Result.Put('border-line-width', Points(AShape.BorderWidth));
  if AShape.Border = tbUnderline then
    Result.Put('shape-class', 'org.xmind.topicShape.underline')
  else
    Result.Put('shape-class', 'org.xmind.topicShape.roundedRect');
  if Branch = tbCurve then
    Result.Put('line-class', 'org.xmind.branchConnection.curve')
  else
    Result.Put('line-class', 'org.xmind.branchConnection.roundedElbow');
end;

{ The levels with their properties, without ids }
function WrittenProperties(const Look: TThemeLook): TJson;
const
  Inherited_ = 'inherited';
var
  Level: TJson;
  SoftFill, Fill: string;

  function BranchLevel(const AShape: TThemeShape; const SolidText, PlainText: string): TJson;
  var
    Text, LevelFill: string;
  begin
    LevelFill := Inherited_;
    case AShape.Fill of
      tfSoft:
        begin
          LevelFill := SoftFill;
          Text := TextOn([SoftFill], PlainText, Look.StrongText);
        end;
      tfSolid:
        Text := TextOn([Look.Branches[0].Color, Look.Branches[1].Color, Look.Branches[2].Color,
          Look.Branches[3].Color], SolidText, Look.StrongText);
    else
      Text := TextOn([Look.Ground], PlainText, Look.StrongText);
    end;
    Result := LevelOf(AShape, LevelFill, Text, Inherited_, ThemeSubLine, Look.SubBranch);
  end;

begin
  SoftFill := MixColors(Look.Ground, Look.StrongText, SoftFillInFile);
  Result := TJson.CreateObject;
  Level := TJson.CreateObject;
  Level.Put('svg:fill', Look.Ground);
  Level.Put(MultiLineColors, Look.Branches[0].Color + ' ' + Look.Branches[1].Color + ' ' +
    Look.Branches[2].Color + ' ' + Look.Branches[3].Color);
  Level.Put('color-list', Look.Band[0] + ' ' + Look.Band[1] + ' ' + Look.Band[2] + ' ' +
    Look.Band[3] + ' ' + Look.Band[4] + ' ' + Look.Band[5]);
  Level.Put(LineTapered, SettingOff);
  Result.Put(MapLevel, Level);
  Fill := Look.StrongText;
  if Look.Central.Fill = tfNone then
    Fill := Look.Ground;
  Result.Put('centralTopic', LevelOf(Look.Central, Fill,
    TextOn([Fill], Look.CentralColors.Text, Look.StrongText), Look.StrongText, ThemeMainLine,
    tbCurve));
  Result.Put('mainTopic', BranchLevel(Look.Main, Look.Branches[0].Main.Text, Look.StrongText));
  Result.Put('subTopic', BranchLevel(Look.Sub, Look.Branches[0].Sub.Text, Look.Text));
end;

{ What a table is compared by. Ids are made anew with every write, and lines may be tapered
  by the user, so neither counts. Returns '' for what is no table of a theme. }
function TableKey(Theme: TJson): string;
var
  Levels, Names: TStringList;
  I, J: Integer;
  Level, Properties: TJson;

  function Sorted(Table: TJson): TStringList;
  var
    K: Integer;
  begin
    Result := TStringList.Create;
    Result.CaseSensitive := True;
    Result.UseLocale := False;
    for K := 0 to Table.Count - 1 do
      Result.Add(Table.Keys[K]);
    Result.Sort;
  end;

begin
  Result := '';
  if not IsRecord(Theme) then Exit;
  Levels := Sorted(Theme);
  try
    Result := '[';
    for I := 0 to Levels.Count - 1 do
    begin
      Level := Theme.Find(Levels[I]);
      Properties := Member(Level, 'properties');
      if not IsRecord(Properties) then Exit('');
      for J := 0 to Level.Count - 1 do
        if (Level.Keys[J] <> 'id') and (Level.Keys[J] <> 'properties') then Exit('');
      Result := Result + QuoteJson(Levels[I]) + '{';
      Names := Sorted(Properties);
      try
        for J := 0 to Names.Count - 1 do
        begin
          if not IsText(Properties.Find(Names[J])) then Exit('');
          Result := Result + QuoteJson(Names[J]) + ':';
          if (Levels[I] <> MapLevel) or (Names[J] <> LineTapered) then
            Result := Result + QuoteJson(Properties.Find(Names[J]).AsString);
          Result := Result + ',';
        end;
      finally
        Names.Free;
      end;
      Result := Result + '}';
    end;
  finally
    Levels.Free;
  end;
end;

function ThemeTable(const Id: string): TJson;
var
  Written, Level: TJson;
  I: Integer;
begin
  Written := WrittenProperties(ThemeLook(Id));
  try
    Result := TJson.CreateObject;
    for I := 0 to Written.Count - 1 do
    begin
      Level := TJson.CreateObject;
      Level.Put('id', NewXmindId);
      Level.Put('properties', Written[I].Clone);
      Result.Put(Written.Keys[I], Level);
    end;
  finally
    Written.Free;
  end;
end;

var
  { The keys of all tables that this app writes or wrote, with the number of the theme }
  Known: TStringList;

procedure AddKnown(Table: TJson; Index: Integer);
var
  Key: string;
  At: Integer;
begin
  Key := TableKey(Table);
  if Known.Find(Key, At) then
  begin
    if PtrInt(Known.Objects[At]) <> Index then
      raise EJsonError.CreateFmt('xmind: themes %s and %s have the same table',
        [ThemeId(PtrInt(Known.Objects[At])), ThemeId(Index)]);
  end
  else
    Known.AddObject(Key, TObject(PtrInt(Index)));
end;

procedure MakeKnown;
const
  { The releases 0.12 wrote larger text. Their files are still recognized. }
  Levels: array[0..2] of string = ('centralTopic', 'mainTopic', 'subTopic');
  OldSizes: array[0..2] of string = ('21pt', '15pt', '14pt');
var
  I, J, Release: Integer;
  Written, Table, Level: TJson;
begin
  Known := TStringList.Create;
  Known.CaseSensitive := True;
  Known.UseLocale := False;
  Known.Sorted := True;
  for I := 0 to ThemeCount - 1 do
    for Release := 0 to 1 do
    begin
      Table := TJson.CreateObject;
      Written := WrittenProperties(ThemeLook(ThemeId(I)));
      try
        if Release = 1 then
          for J := 0 to 2 do
            Written.Find(Levels[J]).Put('fo:font-size', OldSizes[J]);
        for J := 0 to Written.Count - 1 do
        begin
          Level := TJson.CreateObject;
          Level.Put('properties', Written[J].Clone);
          Table.Put(Written.Keys[J], Level);
        end;
        AddKnown(Table, I);
        { With the colors of the branches switched off }
        Table.Find(MapLevel).Find('properties').Put(MultiLineColors, SettingOff);
        AddKnown(Table, I);
      finally
        Written.Free;
        Table.Free;
      end;
    end;
end;

function RecognizeTheme(Theme: TJson): string;
var
  Key: string;
  At: Integer;
begin
  Result := '';
  Key := TableKey(Theme);
  if Key = '' then Exit;
  if Known = nil then
    MakeKnown;
  if Known.Find(Key, At) then
    Result := ThemeId(PtrInt(Known.Objects[At]));
end;

procedure WriteSheetTheme(Sheet: TJson; const Id: string);
var
  Settings: TLineSettings;
  Table, Map: TJson;
begin
  Settings := SheetLineSettings(Sheet);
  Table := ThemeTable(Id);
  Map := Table.Find(MapLevel).Find('properties');
  if Settings.Tapered then
    Map.Put(LineTapered, Tapered);
  if not Settings.Rainbow then
    Map.Put(MultiLineColors, SettingOff);
  Sheet.Put('theme', Table);
end;

{ The settings of the lines }

{ The table of the level "map", or nil }
function MapProperties(Sheet: TJson): TJson;
begin
  Result := Member(Member(Sheet.Find('theme'), MapLevel), 'properties');
  if not IsRecord(Result) then
    Result := nil;
end;

function SheetLineSettings(Sheet: TJson): TLineSettings;
var
  Map: TJson;
begin
  Map := MapProperties(Sheet);
  Result.Tapered := TextOf(Member(Map, LineTapered)) = Tapered;
  Result.Colors := TextOf(Member(Map, MultiLineColors));
  Result.Rainbow := Result.Colors <> SettingOff;
  if not Result.Rainbow then
    Result.Colors := '';
end;

function IsBlankTheme(Theme: TJson): Boolean;
var
  Level, Map: TJson;
  I: Integer;
begin
  if (Theme = nil) or (Theme.Kind = jkNull) then Exit(True);
  if not IsRecord(Theme) then Exit(False);
  if Theme.Count = 0 then Exit(True);
  Level := Theme.Find(MapLevel);
  Map := Member(Level, 'properties');
  if (Theme.Count > 1) or not IsRecord(Map) then Exit(False);
  for I := 0 to Level.Count - 1 do
    if (Level.Keys[I] <> 'id') and (Level.Keys[I] <> 'properties') then Exit(False);
  for I := 0 to Map.Count - 1 do
    if not IsText(Map[I]) or
      ((Map.Keys[I] <> LineTapered) and (Map.Keys[I] <> MultiLineColors)) then Exit(False);
  Result := True;
end;

function IsUnknownTheme(Sheet: TJson): Boolean;
var
  Theme: TJson;
begin
  Theme := Sheet.Find('theme');
  Result := IsRecord(Theme) and not IsBlankTheme(Theme) and (RecognizeTheme(Theme) = '');
end;

{ Puts one value on the level "map", which is made when it is missing }
function WriteSetting(Sheet: TJson; const Key, Value: string): Boolean;
var
  Theme, Level: TJson;
begin
  Result := False;
  Theme := Sheet.Find('theme');
  if (Theme = nil) or (Theme.Kind = jkNull) then
  begin
    Theme := TJson.CreateObject;
    Sheet.Put('theme', Theme);
  end;
  if not IsRecord(Theme) then Exit;
  Level := Theme.Find(MapLevel);
  if Level = nil then
  begin
    Level := TJson.CreateObject;
    Level.Put('id', NewXmindId);
    Level.Put('properties', TJson.CreateObject);
    Theme.Put(MapLevel, Level);
  end;
  if not IsRecord(Level) then Exit;
  if Level.Find('properties') = nil then
    Level.Put('properties', TJson.CreateObject);
  if not IsRecord(Level.Find('properties')) then Exit;
  Level.Find('properties').Put(Key, Value);
  Result := True;
end;

function WriteSheetTapered(Sheet: TJson; Value: Boolean): Boolean;
begin
  if SheetLineSettings(Sheet).Tapered = Value then Exit(False);
  if Value then
    Result := WriteSetting(Sheet, LineTapered, Tapered)
  else
    Result := WriteSetting(Sheet, LineTapered, SettingOff);
end;

function WriteSheetRainbow(Sheet: TJson; Value: Boolean; const PreviousColors: string): Boolean;
var
  Id: string;
  Table, Map: TJson;
begin
  if SheetLineSettings(Sheet).Rainbow = Value then Exit(False);
  if not Value then Exit(WriteSetting(Sheet, MultiLineColors, SettingOff));
  Map := MapProperties(Sheet);
  Id := RecognizeTheme(Sheet.Find('theme'));
  if Id <> '' then
  begin
    Table := WrittenProperties(ThemeLook(Id));
    try
      Map.Put(MultiLineColors, Table.Find(MapLevel).Find(MultiLineColors).AsString);
    finally
      Table.Free;
    end;
  end
  else if (PreviousColors <> '') and (PreviousColors <> SettingOff) then
    Map.Put(MultiLineColors, PreviousColors)
  else
  begin
    { A theme that holds nothing else was made by switching the setting. }
    Map.Remove(MultiLineColors);
    if (Map.Count = 0) and IsBlankTheme(Sheet.Find('theme')) then
      Sheet.Remove('theme');
  end;
  Result := True;
end;

initialization

finalization
  Known.Free;
end.
