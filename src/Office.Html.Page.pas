{ The page as a whole: the paper it is made for, the copy that the preview shows, and the colors and
  sizes that can be set for all of it. Ported from apps/html/src/renderer/document/page-setup.ts and
  blank.ts, apps/html/src/renderer/preview/instrument.ts and deck-canvas.ts,
  apps/html/src/renderer/tweaks/html-tweaks.ts and apps/html/src/main/preview-document.ts. }
unit Office.Html.Page;

{$mode delphi}{$H+}

interface

uses
  Office.Html.Map;

type
  { In CSS pixels. Width and Height are what is left between the margins. }
  TPageSetup = record
    Width, Height: Double;
    MarginTop, MarginRight, MarginBottom, MarginLeft: Double;
  end;

{ Whether the page has a rule about its paper }
function DeclaresPaper(const Html: string): Boolean;
{ A4 with small margins when it says nothing }
function ReadPageSetup(const Html: string): TPageSetup;
{ From the top of a sheet to the top of the next }
function SheetPeriod(const Setup: TPageSetup; Gap: Double): Double;
{ The page that one is reading. Pages count from 0. }
function PageAtScroll(Scroll, ViewHeight, Period: Double; Pages: Integer): Integer;

{ Whether nothing can be seen yet }
function IsPageEmpty(const Html: string): Boolean;

{ The copy with the address that relative names start from }
function PreviewDocument(const Html, BaseHref: string): string;
{ Numbers the elements for the inspector and puts its script in. Script is empty for a copy that
  only needs the numbers. }
function InstrumentPage(const Html: string; Map: THtmlMap; const Script: string): string;

type
  THtmlPalette = (paDefault, paEditorial, paNavy, paForest, paSlate, paSand);

  THtmlTweaks = record
    Palette: THtmlPalette;
    { #rrggbb }
    Accent: string;
    { 85 to 125 percent, 1.35 to 1.85 lines, 0 to 2 for tight to wide and sharp to round }
    FontScale: Integer;
    LineHeight: Double;
    Density, Radius: Integer;
  end;

const
  PaletteNames: array[THtmlPalette] of string = ('기본', '에디토리얼', '네이비', '포레스트',
    '슬레이트', '웜 샌드');
  { Background, surface, text, faint text, accent, border }
  PaletteColors: array[THtmlPalette, 0..5] of string = (
    ('#ffffff', '#f8fafc', '#18181b', '#52525b', '#2563eb', '#d4d4d8'),
    ('#fbfaf7', '#f3f0e8', '#1f1d1a', '#5c574f', '#9a3412', '#ddd6c7'),
    ('#ffffff', '#f1f5f9', '#0f172a', '#475569', '#1e3a5f', '#cbd5e1'),
    ('#fcfdfb', '#f1f6f2', '#14261c', '#466151', '#1f6f4a', '#cfe0d5'),
    ('#ffffff', '#f4f4f5', '#18181b', '#52525b', '#3f3f46', '#d4d4d8'),
    ('#fdfbf7', '#f6efe4', '#292118', '#6b5b49', '#b45309', '#e5d8c3'));

function DefaultTweaks: THtmlTweaks;
{ Puts the style element of the tweaks in, or changes the one that is there }
function TweaksPatch(const Html: string; const Tweaks: THtmlTweaks): THtmlPatch;

{ How small a slide of this size must be to fit the stage }
function DeckScale(StageWidth, StageHeight, Width, Height, Zoom: Double): Double;

implementation

uses
  SysUtils, Math, Office.Numbers;

const
  Blanks = [' ', #9, #10, #11, #12, #13];
  Letters = ['a'..'z', 'A'..'Z'];
  WordSigns = Letters + ['0'..'9', '_'];

{ The place of a text in lower case, from the place on, or 0 }
function FindText(const Lower, Part: string; From: Integer): Integer;
begin
  Result := Pos(Part, Lower, From);
end;

{ Paper }

const
  Inch = 96.0;
  Millimeter = 96 / 25.4;
  MinContent = 48;

function ReadLength(const Text: string; out Value: Double): Boolean;
const
  Units: array[0..6] of string = ('px', 'in', 'cm', 'mm', 'q', 'pt', 'pc');
  Scales: array[0..6] of Double = (1, 96, 96 / 2.54, 96 / 25.4, 96 / 101.6, 96 / 72, 16);
var
  I, Digits: Integer;
  Name: string;
  Settings: TFormatSettings;
begin
  Result := False;
  Value := 0;
  I := 1;
  if (Text <> '') and (Text[1] in ['+', '-']) then
    Inc(I);
  Digits := 0;
  while (I <= Length(Text)) and (Text[I] in ['0'..'9']) do
  begin
    Inc(I);
    Inc(Digits);
  end;
  if (I <= Length(Text)) and (Text[I] = '.') then
  begin
    Inc(I);
    while (I <= Length(Text)) and (Text[I] in ['0'..'9']) do
    begin
      Inc(I);
      Inc(Digits);
    end;
  end;
  if Digits = 0 then
    Exit;
  Settings := DefaultFormatSettings;
  Settings.DecimalSeparator := '.';
  if not TryStrToFloat(Copy(Text, 1, I - 1), Value, Settings) then
    Exit;
  Name := LowerCase(Copy(Text, I, MaxInt));
  if Name = '' then
    Exit(Value = 0);
  for I := 0 to High(Units) do
    if Units[I] = Name then
    begin
      Value := Value * Scales[I];
      Exit(True);
    end;
end;

function SplitWords(const Text: string): TStringArray;
begin
  Result := Text.Split([' ', #9, #10, #11, #12, #13], TStringSplitOptions.ExcludeEmpty);
end;

function ReadSize(const Value: string; var Width, Height: Double): Boolean;
const
  Names: array[0..9] of string = ('a5', 'a4', 'a3', 'b5', 'b4', 'jis-b5', 'jis-b4', 'letter',
    'legal', 'ledger');
  Sizes: array[0..9, 0..1] of Double = ((148, 210), (210, 297), (297, 420), (176, 250),
    (250, 353), (182, 257), (257, 364), (215.9, 279.4), (215.9, 355.6), (279.4, 431.8));
var
  Parts: TStringArray;
  I, J, Named: Integer;
  Turn: Integer;
  Lengths: array of Double;
  Size: Double;
begin
  Result := False;
  Parts := SplitWords(LowerCase(Value));
  Named := -1;
  Turn := 0;
  Lengths := nil;
  for I := 0 to High(Parts) do
  begin
    if Parts[I] = 'portrait' then
      Turn := 1
    else if Parts[I] = 'landscape' then
      Turn := 2
    else if Parts[I] = 'auto' then
      Named := 1
    else
    begin
      J := 0;
      while (J <= High(Names)) and (Names[J] <> Parts[I]) do
        Inc(J);
      if J <= High(Names) then
        Named := J
      else if ReadLength(Parts[I], Size) and (Size > 0) then
        Insert(Size, Lengths, Length(Lengths))
      else
        Exit;
    end;
  end;
  if Lengths <> nil then
  begin
    if Length(Lengths) > 2 then
      Exit;
    Width := Lengths[0];
    Height := Lengths[High(Lengths)];
    Exit(True);
  end;
  if (Named < 0) and (Turn = 0) then
    Exit;
  if Named < 0 then
    Named := 1;
  Width := Sizes[Named, Ord(Turn = 2)] * Millimeter;
  Height := Sizes[Named, Ord(Turn <> 2)] * Millimeter;
  Result := True;
end;

function WithoutComments(const Css: string): string;
var
  At, Last: Integer;
begin
  Result := Css;
  At := Pos('/*', Result);
  while At > 0 do
  begin
    Last := Pos('*/', Result, At + 2);
    if Last = 0 then
      Break;
    Result := Copy(Result, 1, At - 1) + ' ' + Copy(Result, Last + 2, MaxInt);
    At := Pos('/*', Result, At);
  end;
end;

{ What the rules about all pages say, one after the other. Those about the first page or about named
  pages are left out. }
function PageRules(const Html: string): TStringArray;
var
  Lower, Css, CssLower, Body: string;
  At, Open, Last, Close, I, Depth: Integer;
begin
  Result := nil;
  Lower := LowerCase(Html);
  if Pos('@page', Lower) = 0 then
    Exit;
  At := FindText(Lower, '<style', 1);
  while At > 0 do
  begin
    Last := At + 6;
    if (Last <= Length(Lower)) and (Lower[Last] in WordSigns) then
    begin
      At := FindText(Lower, '<style', Last);
      Continue;
    end;
    Open := Pos('>', Lower, Last);
    if Open = 0 then
      Exit;
    Close := FindText(Lower, '</style', Open);
    while Close > 0 do
    begin
      Last := Close + 7;
      while (Last <= Length(Lower)) and (Lower[Last] in Blanks) do
        Inc(Last);
      if (Last <= Length(Lower)) and (Lower[Last] = '>') then
        Break;
      Close := FindText(Lower, '</style', Last);
    end;
    if Close = 0 then
      Exit;
    Css := WithoutComments(Copy(Html, Open + 1, Close - Open - 1));
    CssLower := LowerCase(Css);
    I := Pos('@page', CssLower);
    while I > 0 do
    begin
      Inc(I, 5);
      Open := I;
      while (I <= Length(Css)) and not (Css[I] in ['{', '}', ';']) do
        Inc(I);
      if (I > Length(Css)) or (Css[I] <> '{') then
      begin
        I := Pos('@page', CssLower, I);
        Continue;
      end;
      Body := '';
      Depth := 1;
      Last := I;
      Inc(I);
      while (I <= Length(Css)) and (Depth > 0) do
      begin
        if Css[I] = '{' then
          Inc(Depth)
        else if Css[I] = '}' then
          Dec(Depth)
        else if Depth = 1 then
          Body := Body + Css[I];
        Inc(I);
      end;
      if Trim(Copy(Css, Open, Last - Open)) = '' then
        Insert(Body, Result, Length(Result));
      I := Pos('@page', CssLower, I);
    end;
    At := FindText(Lower, '<style', Close);
  end;
end;

function DeclaresPaper(const Html: string): Boolean;
begin
  Result := PageRules(Html) <> nil;
end;

function ReadPageSetup(const Html: string): TPageSetup;
const
  Sides: array[0..3] of string = ('margin-top', 'margin-right', 'margin-bottom', 'margin-left');
var
  Rules, Parts, Words: TStringArray;
  I, J, K, At: Integer;
  SheetWidth, SheetHeight, Size: Double;
  Margins, Values: array[0..3] of Double;
  Name, Value: string;
  IsGood: Boolean;

  function Rounded(Number: Double): Double;
  begin
    Result := Floor(Number * 100 + 0.5) / 100;
  end;

begin
  SheetWidth := 210 * Millimeter;
  SheetHeight := 297 * Millimeter;
  for I := 0 to 3 do
    Margins[I] := 0.6 * Inch;
  Rules := PageRules(Html);
  for I := 0 to High(Rules) do
  begin
    Parts := Rules[I].Split([';']);
    for J := 0 to High(Parts) do
    begin
      At := Pos(':', Parts[J]);
      if At = 0 then
        Continue;
      Name := LowerCase(Trim(Copy(Parts[J], 1, At - 1)));
      Value := Trim(Copy(Parts[J], At + 1, MaxInt));
      At := LastDelimiter('!', Value);
      if (At > 0) and (LowerCase(Trim(Copy(Value, At + 1, MaxInt))) = 'important') then
        Value := Trim(Copy(Value, 1, At - 1));
      if Name = 'size' then
        ReadSize(Value, SheetWidth, SheetHeight)
      else if Name = 'margin' then
      begin
        Words := SplitWords(Value);
        IsGood := (Length(Words) > 0) and (Length(Words) <= 4);
        for K := 0 to High(Words) do
          if IsGood then
            IsGood := ReadLength(Words[K], Values[K]) and (Values[K] >= 0);
        if not IsGood then
          Continue;
        if Length(Words) < 2 then
          Values[1] := Values[0];
        if Length(Words) < 3 then
          Values[2] := Values[0];
        if Length(Words) < 4 then
          Values[3] := Values[1];
        Margins := Values;
      end
      else
        for K := 0 to 3 do
          if (Sides[K] = Name) and ReadLength(Value, Size) and (Size >= 0) then
            Margins[K] := Size;
    end;
  end;
  if (SheetWidth - Margins[1] - Margins[3] < MinContent) or
    (SheetHeight - Margins[0] - Margins[2] < MinContent) then
  begin
    { A page that nobody prints }
    Size := 0.6 * Inch;
    if SheetWidth / 8 < Size then
      Size := SheetWidth / 8;
    if SheetHeight / 8 < Size then
      Size := SheetHeight / 8;
    for K := 0 to 3 do
      Margins[K] := Size;
  end;
  Result.Width := Floor(SheetWidth - Margins[3] - Margins[1] + 0.5);
  Result.Height := Rounded(SheetHeight - Margins[0] - Margins[2]);
  Result.MarginTop := Rounded(Margins[0]);
  Result.MarginRight := Rounded(Margins[1]);
  Result.MarginBottom := Rounded(Margins[2]);
  Result.MarginLeft := Rounded(Margins[3]);
end;

function SheetPeriod(const Setup: TPageSetup; Gap: Double): Double;
begin
  Result := Setup.MarginTop + Setup.Height + Setup.MarginBottom + Gap;
end;

function PageAtScroll(Scroll, ViewHeight, Period: Double; Pages: Integer): Integer;
begin
  Result := 0;
  if Period > 0 then
    Result := Max(0, Min(Pages - 1, Floor((Scroll + ViewHeight / 3) / Period)));
end;

{ Reading tags without a tree }

{ Behind the > of the tag, or 0 }
function TagEnd(const Text: string; At: Integer): Integer;
var
  I: Integer;
  Quote: Char;
begin
  Quote := #0;
  for I := At + 1 to Length(Text) do
    if Quote <> #0 then
    begin
      if Text[I] = Quote then
        Quote := #0;
    end
    else if Text[I] in ['"', ''''] then
      Quote := Text[I]
    else if Text[I] = '>' then
      Exit(I + 1);
  Result := 0;
end;

{ The name of a tag in lower case. The place is that of its first letter. }
function TagName(const Text: string; At: Integer): string;
var
  I: Integer;
begin
  I := At;
  if (I <= Length(Text)) and (Text[I] in Letters) then
    while (I <= Length(Text)) and (Text[I] in Letters + ['0'..'9', ':', '-']) do
      Inc(I);
  Result := LowerCase(Copy(Text, At, I - At));
end;

{ Behind the end tag that closes a text like that of a script, or 0 }
function FindRawEnd(const Text: string; At: Integer; const Name: string): Integer;
var
  I, J: Integer;
begin
  I := Pos('</', Text, At);
  while I > 0 do
  begin
    J := I + 2 + Length(Name);
    if SameText(Copy(Text, I + 2, Length(Name)), Name) then
    begin
      while (J <= Length(Text)) and (Text[J] in Blanks) do
        Inc(J);
      if (J <= Length(Text)) and (Text[J] = '>') then
        Exit(J + 1);
    end;
    I := Pos('</', Text, I + 2);
  end;
  Result := 0;
end;

{ The same, or the end of the text }
function RawEnd(const Text: string; At: Integer; const Name: string): Integer;
begin
  Result := FindRawEnd(Text, At, Name);
  if Result = 0 then
    Result := Length(Text) + 1;
end;

{ Skips a comment or a declaration. False when none stands there. }
function SkipOther(const Text: string; Start: Integer; out Next: Integer): Boolean;
begin
  Result := True;
  if Copy(Text, Start, 4) = '<!--' then
  begin
    Next := Pos('-->', Text, Start + 4);
    if Next = 0 then
      Next := Length(Text) + 1
    else
      Inc(Next, 3);
  end
  else if (Copy(Text, Start, 2) = '<!') or (Copy(Text, Start, 2) = '<?') then
  begin
    Next := TagEnd(Text, Start);
    if Next = 0 then
      Next := Length(Text) + 1;
  end
  else
    Result := False;
end;

function IsRawName(const Name: string): Boolean;
begin
  Result := (Name = 'script') or (Name = 'style') or (Name = 'textarea') or (Name = 'title');
end;

function SkipTemplate(const Text: string; At: Integer): Integer;
var
  Depth, Start, Next: Integer;
  IsEnd: Boolean;
  Name: string;
begin
  Depth := 1;
  Result := At;
  while Result <= Length(Text) do
  begin
    Start := Pos('<', Text, Result);
    if Start = 0 then
      Break;
    if SkipOther(Text, Start, Result) then
      Continue;
    IsEnd := Copy(Text, Start + 1, 1) = '/';
    Name := TagName(Text, Start + 1 + Ord(IsEnd));
    if Name = '' then
    begin
      Result := Start + 1;
      Continue;
    end;
    Next := TagEnd(Text, Start);
    if Next = 0 then
      Break;
    if Name = 'template' then
    begin
      if not IsEnd then
        Inc(Depth)
      else
        Dec(Depth);
      if Depth = 0 then
        Exit(Next);
    end;
    Result := Next;
    if not IsEnd and IsRawName(Name) then
      Result := RawEnd(Text, Result, Name);
  end;
  Result := Length(Text) + 1;
end;

function PreviewDocument(const Html, BaseHref: string): string;
var
  At, Start, Next, Place, HtmlEnd: Integer;
  Name: string;
begin
  if BaseHref = '' then
    Exit(Html);
  Place := 0;
  HtmlEnd := 0;
  At := 1;
  while At <= Length(Html) do
  begin
    Start := Pos('<', Html, At);
    if Start = 0 then
      Break;
    if SkipOther(Html, Start, At) then
      Continue;
    Name := TagName(Html, Start + 1);
    if Name = '' then
    begin
      At := Start + 1;
      Continue;
    end;
    Next := TagEnd(Html, Start);
    if Next = 0 then
      Break;
    { The page has its own. }
    if Name = 'base' then
      Exit(Html);
    if (Name = 'head') and (Place = 0) then
      Place := Next
    else if (Name = 'html') and (HtmlEnd = 0) then
      HtmlEnd := Next;
    if Name = 'template' then
      At := SkipTemplate(Html, Next)
    else
    begin
      At := Next;
      if IsRawName(Name) then
        At := RawEnd(Html, At, Name);
    end;
  end;
  if Place = 0 then
    Place := HtmlEnd;
  if Place = 0 then
    Place := 1;
  Result := Copy(Html, 1, Place - 1) + '<base href="' +
    StringReplace(BaseHref, '"', '%22', [rfReplaceAll]) + '">' + Copy(Html, Place, MaxInt);
end;

function IsPageEmpty(const Html: string): Boolean;
const
  Unseen: array[0..4] of string = ('title', 'script', 'style', 'template', 'noscript');
  Media: array[0..8] of string = ('img', 'svg', 'video', 'audio', 'canvas', 'iframe', 'picture',
    'object', 'embed');
var
  I, J, Next: Integer;

  function IsName(const Name: string; const After: TSysCharSet): Boolean;
  var
    Last: Integer;
  begin
    Last := I + 1 + Length(Name);
    Result := SameText(Copy(Html, I + 1, Length(Name)), Name) and
      ((After = []) and ((Last > Length(Html)) or not (Html[Last] in WordSigns)) or
      (After <> []) and (Last <= Length(Html)) and (Html[Last] in After));
  end;

begin
  Result := False;
  I := 1;
  while I <= Length(Html) do
  begin
    if Html[I] in Blanks then
    begin
      Inc(I);
      Continue;
    end;
    if (Copy(Html, I, 2) = #$C2#$A0) then
    begin
      Inc(I, 2);
      Continue;
    end;
    if (Html[I] = '&') and SameText(Copy(Html, I, 6), '&nbsp;') or
      (Copy(Html, I, 6) = '&#160;') then
    begin
      Inc(I, 6);
      Continue;
    end;
    if (Html[I] <> '<') or (I = Length(Html)) or
      not (Html[I + 1] in Letters + ['/', '!', '?']) then
      Exit;
    if Copy(Html, I, 4) = '<!--' then
    begin
      Next := Pos('-->', Html, I + 4);
      if Next > 0 then
      begin
        I := Next + 3;
        Continue;
      end;
    end;
    Next := 0;
    for J := 0 to High(Unseen) do
      if IsName(Unseen[J], Blanks + ['>']) then
      begin
        Next := Pos('>', Html, I + 1);
        if Next > 0 then
          Next := FindRawEnd(Html, Next + 1, Unseen[J]);
        Break;
      end;
    if Next > 0 then
    begin
      I := Next;
      Continue;
    end;
    for J := 0 to High(Media) do
      if IsName(Media[J], []) then
        Exit;
    Next := Pos('>', Html, I + 1);
    if Next = 0 then
      Exit;
    I := Next + 1;
  end;
  Result := True;
end;

{ The numbers for the inspector }

{ The tag without numbers that the page itself has }
function CleanTag(const Tag: string): string;
var
  Close, I, Start, Next: Integer;
  Parts, Name: string;
  Has: Boolean;
begin
  Close := Length(Tag);
  if (Close > 0) and (Tag[Close] = '>') then
  begin
    Dec(Close);
    if (Close > 0) and (Tag[Close] = '/') then
      Dec(Close);
    while (Close > 0) and (Tag[Close] in Blanks) do
      Dec(Close);
  end;
  I := 2;
  while (I <= Length(Tag)) and not (Tag[I] in Blanks + ['/', '>']) do
    Inc(I);
  Result := Copy(Tag, 1, I - 1);
  Parts := '';
  Has := False;
  while I <= Close do
  begin
    while (I <= Close) and (Tag[I] in Blanks) do
      Inc(I);
    if I > Close then
      Break;
    Start := I;
    while (I <= Close) and not (Tag[I] in Blanks + ['=', '>']) do
      Inc(I);
    if I = Start then
    begin
      Inc(I);
      Continue;
    end;
    Name := Copy(Tag, Start, I - Start);
    while (I <= Close) and (Tag[I] in Blanks) do
      Inc(I);
    if (I <= Length(Tag)) and (Tag[I] = '=') then
    begin
      Inc(I);
      while (I <= Close) and (Tag[I] in Blanks) do
        Inc(I);
      if (I <= Length(Tag)) and (Tag[I] in ['"', '''']) then
      begin
        Next := Pos(Tag[I], Tag, I + 1);
        if (Next > 0) and (Next <= Close) then
          I := Next + 1
        else
          I := Close + 1;
      end
      else
        while (I <= Close) and not (Tag[I] in Blanks) do
          Inc(I);
    end;
    if SameText(Name, 'data-gx-sid') then
      Has := True
    else
      Parts := Parts + ' ' + Copy(Tag, Start, I - Start);
  end;
  if Has then
    Result := Result + Parts + Copy(Tag, Close + 1, MaxInt)
  else
    Result := Tag;
end;

function InstrumentPage(const Html: string; Map: THtmlMap; const Script: string): string;
var
  Elements: THtmlElements;
  Element: THtmlElement;
  Body: THtmlElement;
  I, J, Cursor, BodyEnd, Used, At: Integer;
  Tag, Whole, Mark: string;

  procedure Put(const Part: string);
  begin
    if Part = '' then
      Exit;
    if Used + Length(Part) > Length(Whole) then
      SetLength(Whole, (Used + Length(Part)) * 2);
    System.Move(Part[1], Whole[Used + 1], Length(Part));
    Inc(Used, Length(Part));
  end;

begin
  SetLength(Elements, Map.Count);
  for I := 0 to Map.Count - 1 do
  begin
    Element := Map[I];
    J := I;
    while (J > 0) and (Elements[J - 1].StartTag.First > Element.StartTag.First) do
    begin
      Elements[J] := Elements[J - 1];
      Dec(J);
    end;
    Elements[J] := Element;
  end;
  BodyEnd := -1;
  Body := Map.FirstOf('body');
  if (Script <> '') and (Body <> nil) and Body.HasEndTag then
    BodyEnd := Body.EndTag.First;
  Mark := '';
  if Script <> '' then
    Mark := '<script data-gx-inspector>' + Script + '</script>';
  SetLength(Whole, Length(Html) + Length(Mark) + 24 * Map.Count);
  Used := 0;
  Cursor := 0;
  for I := 0 to High(Elements) do
  begin
    Element := Elements[I];
    if Element.StartTag.First < Cursor then
      Continue;
    if (BodyEnd >= 0) and (BodyEnd <= Element.StartTag.First) then
    begin
      Put(Copy(Html, Cursor + 1, BodyEnd - Cursor));
      Put(Mark);
      Mark := '';
      Cursor := BodyEnd;
      BodyEnd := -1;
    end;
    Put(Copy(Html, Cursor + 1, Element.StartTag.First - Cursor));
    Tag := SpanText(Html, Element.StartTag);
    if Pos('data-gx-sid', LowerCase(Tag)) > 0 then
      Tag := CleanTag(Tag);
    At := Length(Tag);
    if (At > 0) and (Tag[At] = '>') then
    begin
      Dec(At);
      if (At > 0) and (Tag[At] = '/') then
        Dec(At);
      while (At > 0) and (Tag[At] in Blanks) do
        Dec(At);
    end;
    Put(Copy(Tag, 1, At));
    Put(' data-gx-sid="' + IntToStr(Element.Sid) + '"');
    Put(Copy(Tag, At + 1, MaxInt));
    Cursor := Element.StartTag.Last;
  end;
  if (Mark <> '') and (BodyEnd >= Cursor) then
  begin
    Put(Copy(Html, Cursor + 1, BodyEnd - Cursor));
    Put(Mark);
    Mark := '';
    Cursor := BodyEnd;
  end;
  Put(Copy(Html, Cursor + 1, MaxInt));
  Put(Mark);
  SetLength(Whole, Used);
  Result := Whole;
end;

{ Tweaks }

function DefaultTweaks: THtmlTweaks;
begin
  Result.Palette := paDefault;
  Result.Accent := PaletteColors[paDefault, 4];
  Result.FontScale := 100;
  Result.LineHeight := 1.6;
  Result.Density := 1;
  Result.Radius := 1;
end;

function IsHexColor(const Text: string): Boolean;
var
  I: Integer;
begin
  Result := (Length(Text) = 7) and (Text[1] = '#');
  for I := 2 to 7 do
    Result := Result and (Text[I] in ['0'..'9', 'a'..'f', 'A'..'F']);
end;

function TweaksTag(const Tweaks: THtmlTweaks): string;
const
  Paddings: array[0..2] of string = ('16px 20px', '28px 32px', '40px 44px');
  Radii: array[0..2] of string = ('0px', '6px', '12px');
  Names: array[0..5] of string = ('bg', 'surface', 'text', 'muted', 'accent', 'border');
var
  I: Integer;
  Color: string;
  Line: Double;
begin
  Result := '<style id="ieum-tweaks">'#10':root {'#10;
  for I := 0 to 5 do
  begin
    Color := PaletteColors[Tweaks.Palette, I];
    if (I = 4) and IsHexColor(Tweaks.Accent) then
      Color := Tweaks.Accent;
    Result := Result + '  --tweak-' + Names[I] + ': ' + Color + ';'#10;
  end;
  Line := Tweaks.LineHeight;
  if Line < 1.35 then
    Line := 1.35;
  if Line > 1.85 then
    Line := 1.85;
  Result := Result + '  --tweak-radius: ' + Radii[EnsureRange(Tweaks.Radius, 0, 2)] + ';'#10 +
    '}'#10 +
    'html { font-size: ' + IntToStr(EnsureRange(Tweaks.FontScale, 85, 125)) + '%; }'#10 +
    'body {'#10 +
    '  background-color: var(--tweak-bg);'#10 +
    '  color: var(--tweak-text);'#10 +
    '  line-height: ' + DoubleToJsonText(Round(Line * 100) / 100) + ';'#10 +
    '  padding: ' + Paddings[EnsureRange(Tweaks.Density, 0, 2)] + ';'#10 +
    '}'#10 +
    'h1, h2, h3, a { color: var(--tweak-accent); }'#10 +
    'table, th, td, .kpi, .card, .callout { border-color: var(--tweak-border); ' +
    'border-radius: var(--tweak-radius); }'#10 +
    'th, .kpi, .card, .callout { background-color: var(--tweak-surface); }'#10 +
    '</style>';
end;

function TweaksPatch(const Html: string; const Tweaks: THtmlTweaks): THtmlPatch;
var
  Lower, Tag: string;
  At, I, Last: Integer;
begin
  Lower := LowerCase(Html);
  Tag := TweaksTag(Tweaks);
  At := Pos('<style', Lower);
  while At > 0 do
  begin
    I := At + 6;
    while (I <= Length(Lower)) and (Lower[I] in Blanks) do
      Inc(I);
    if (I > At + 6) and ((Copy(Lower, I, 16) = 'id="ieum-tweaks"') or
      (Copy(Lower, I, 16) = 'id=''ieum-tweaks''')) then
    begin
      Last := Pos('</style>', Lower, I);
      if (Last > 0) and (Pos('>', Lower, I) < Last) then
        Exit(HtmlPatch(At - 1, Last + 7, Tag));
    end;
    At := Pos('<style', Lower, At + 6);
  end;
  At := Pos('</head>', Lower);
  if At = 0 then
    At := 1;
  Result := HtmlPatch(At - 1, At - 1, Tag + #10);
end;

function DeckScale(StageWidth, StageHeight, Width, Height, Zoom: Double): Double;
const
  { Room at each side }
  Margin = 16;
var
  Other: Double;
begin
  if Width <= 0 then
    Width := 1920;
  if Height <= 0 then
    Height := 1080;
  Result := (StageWidth - 2 * Margin) / Width;
  Other := (StageHeight - 2 * Margin) / Height;
  if Other < Result then
    Result := Other;
  Result := Result * Zoom;
  if Result < 0.01 then
    Result := 0.01;
end;

end.
