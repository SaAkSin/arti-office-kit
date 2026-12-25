{ Puts a chapter into lines for a width, as a reader of books does, and draws it. Every letter
  knows the block of the chapter that it is from and its place there, so that there can be a caret.

  Text that is written from the top down is shown in lines from left to right. }
unit Office.Epub.Layout;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.Epub.Xml, Office.Epub.Chapter, Office.Epub.Book,
  Office.Epub.Style, Office.Slide.Text, Office.Slide.Canvas;

type
  TEpubTheme = (etLight, etSepia, etDark);

  { How the reader wants it. It is not written into the book. }
  TEpubPrefs = record
    { 1 is what the book says. }
    FontScale: Double;
    { 0 is what the book says. }
    LineHeight: Double;
    Theme: TEpubTheme;
    { Instead of the font of the book. Nothing leaves it. }
    Family: string;
    { Room beside the text and above it }
    Side, Above: Double;
  end;

  TEpubRunKind = (rkText, rkPicture, rkBreak);

  TEpubRun = record
    Kind: TEpubRunKind;
    Text: string;
    Style: TLetterStyle;
    X, Width, Baseline, Ascent, Descent: Double;
    Color, Back: LongWord;
    IsUnderlined, IsStruck, IsHidden: Boolean;
    { Bold, in a font that has no bold letters }
    IsHeavy: Boolean;
    Spacing: Double;
    { The block of the chapter, or -1, and the bytes there. Space that is shown as one can have
      more of them. }
    Block, First, Size: Integer;
    { It is the sign of an item and not in the text. }
    IsSign: Boolean;
    { Written small above }
    Ruby: string;
    Link: string;
    Picture: TSlidePicture;
    Height: Double;
  end;
  TEpubRuns = array of TEpubRun;

  TEpubLine = record
    Top, Height, Baseline: Double;
    { Where text begins, and how wide it may be }
    X, Room: Double;
    Block: Integer;
    { Bytes of the block }
    First, Till: Integer;
    Runs: TEpubRuns;
    { A new page begins with it. }
    BreaksBefore: Boolean;
    { Lines of cells in one row stay on one page. }
    KeepTop, KeepBottom: Double;
  end;

  TEpubBox = record
    X, Y, W, H: Double;
    HasFill: Boolean;
    Fill: LongWord;
    Border: array[TCssSide] of TCssBorder;
  end;

  TEpubAnchor = record
    Name: string;
    Y: Double;
  end;

  TFontQuestion = function(const Name: string): Boolean of object;

  { A chapter that is laid out }
  TEpubFlow = class
  public
    Lines: array of TEpubLine;
    LineCount: Integer;
    Boxes: array of TEpubBox;
    BoxCount: Integer;
    Anchors: array of TEpubAnchor;
    Width, Height: Double;
    { The first line that has the place, or -1 }
    function LineOf(Block, Offset: Integer; IsAfter: Boolean = False): Integer;
    function XOf(Line, Offset: Integer; Metrics: TSlideMetrics): Double;
    { The nearest place in the text. False when there is no text at all. }
    function PlaceAt(X, Y: Double; Metrics: TSlideMetrics; out Block, Offset: Integer): Boolean;
    { In one line }
    function OffsetAt(Line: Integer; X: Double; Metrics: TSlideMetrics): Integer;
    { The run at a place, or False }
    function RunAt(X, Y: Double; out Run: TEpubRun): Boolean;
    { -1 when there is none }
    function AnchorY(const Name: string): Double;
    { Where pages of this height begin. The last number is where the last one ends. }
    function Pages(PageHeight: Double): TArray<Double>;
    { Ground and lines from Top to Bottom }
    procedure Draw(Canvas: TSlideCanvas; const Prefs: TEpubPrefs; Top, Bottom: Double);
  end;

  TEpubLayout = class
  private type
    TToken = record
      Run: TEpubRun;
      IsSpace, IsGlued, IsForced: Boolean;
    end;
    TTokens = array of TToken;
  private
    FBook: TEpubBook;
    FMetrics: TSlideMetrics;
    FPictures: TStringList;
    FRules: TCssRules;
    { The sheets that the rules are of }
    FRulesOf: string;
    FFlow: TEpubFlow;
    FChapter: TEpubChapter;
    FPath: string;
    FBase: Double;
    FPrefs: TEpubPrefs;
    FMaxPicture: Double;
    FY, FMargin: Double;
    FNextBreaks: Boolean;
    FTokens: TTokens;
    FTokenCount: Integer;
    { Set while a table finds out how wide its cells want to be }
    FIsMeasuring: Boolean;
    FWidest, FMost: Double;
    { The first word that a reading of ruby is above }
    FRubyFrom: Integer;
    { The sign of the item that is to stand before the next line }
    FSign: string;
    FSignStyle: TCssStyle;
    { Of the block that text is taken from }
    FBlock, FOffset: Integer;
    FLastSpace: Boolean;
    FOnHasFont: TFontQuestion;
    FHasTyped: Boolean;
    procedure ReadRules(Root: TEpubNode);
    procedure ReadSheet(const Path: string; Depth: Integer; var Text: string);
    function FamilyOf(const Style: TCssStyle): string;
    function LettersOf(const Style: TCssStyle): TLetterStyle;
    procedure Space(Margin: Double);
    procedure EndMargin;
    procedure PlaceBlock(Node: TEpubNode; const Parent: TCssStyle; X, Room: Double);
    procedure PlaceContent(Node: TEpubNode; const Style: TCssStyle; X, Room: Double);
    procedure PlaceTable(Node: TEpubNode; const Style: TCssStyle; X, Room: Double;
      IsCentered: Boolean);
    procedure Collect(Node: TEpubNode; const Style: TCssStyle; Room: Double; const Link: string);
    procedure CollectItem(Item: TEpubNode; const Style: TCssStyle; Room: Double;
      const Link: string);
    procedure CollectText(const S: string; Size: Integer; const Style: TCssStyle;
      const Link: string);
    procedure CollectNode(Node: TEpubNode; const Style: TCssStyle; const Link: string);
    procedure CollectPicture(Node: TEpubNode; const Style: TCssStyle; Room: Double;
      const Link: string);
    procedure AddToken(const Token: TToken);
    procedure Fill(const Style: TCssStyle; X, Room: Double; Block: Integer);
    function AddBox: Integer;
    procedure AddAnchor(Node: TEpubNode);
    procedure Shift(Line, LineEnd, Box, BoxEnd: Integer; DY: Double);
    function BlockOf(Node: TEpubNode): Integer;
  public
    { What is being put together at a place, and not in the chapter yet }
    TypingBlock, TypingOffset: Integer;
    TypingText: string;
    constructor Create(ABook: TEpubBook; AMetrics: TSlideMetrics);
    destructor Destroy; override;
    { Pictures are no higher than MaxPicture, when that is not 0. The result belongs to the
      caller. }
    function Place(Chapter: Integer; Width: Double; const Prefs: TEpubPrefs;
      MaxPicture: Double = 0): TEpubFlow;
    function PictureOf(const Path: string): TSlidePicture;
    { Whether a font is on this computer. Without it all of them are taken to be. }
    property OnHasFont: TFontQuestion read FOnHasFont write FOnHasFont;
  end;

function DefaultPrefs: TEpubPrefs;
function PaperColor(Theme: TEpubTheme): LongWord;
function InkColor(Theme: TEpubTheme): LongWord;
{ Numbers of lists }
function CountSign(Number: Integer; const Kind: string): string;

implementation

uses
  Math, Office.Word.Fonts, Office.Markdown.Inline, Office.Slide.Shapes, Office.Slide.Theme;

function DefaultPrefs: TEpubPrefs;
begin
  Result := Default(TEpubPrefs);
  Result.FontScale := 1;
end;

function PaperColor(Theme: TEpubTheme): LongWord;
const
  Colors: array[TEpubTheme] of LongWord = ($FFFFFFFF, $FFF4ECD8, $FF1E1F22);
begin
  Result := Colors[Theme];
end;

function InkColor(Theme: TEpubTheme): LongWord;
const
  Colors: array[TEpubTheme] of LongWord = ($FF000000, $FF433422, $FFD8D9DC);
begin
  Result := Colors[Theme];
end;

function CountSign(Number: Integer; const Kind: string): string;
const
  Romans: array[0..12] of string = ('m', 'cm', 'd', 'cd', 'c', 'xc', 'l', 'xl', 'x', 'ix', 'v',
    'iv', 'i');
  Values: array[0..12] of Integer = (1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1);
var
  I, N: Integer;
begin
  Result := '';
  N := Number;
  if (Kind = 'none') then Exit;
  if Kind = 'disc' then Exit('•');
  if Kind = 'circle' then Exit('◦');
  if Kind = 'square' then Exit('▪');
  if (Pos('roman', Kind) > 0) and (N > 0) and (N < 4000) then
  begin
    for I := 0 to High(Values) do
      while N >= Values[I] do
      begin
        Result := Result + Romans[I];
        Dec(N, Values[I]);
      end;
  end
  else if ((Pos('alpha', Kind) > 0) or (Pos('latin', Kind) > 0)) and (N > 0) then
    while N > 0 do
    begin
      Result := Chr(97 + (N - 1) mod 26) + Result;
      N := (N - 1) div 26;
    end
  else
    Result := IntToStr(Number);
  if Pos('upper', Kind) = 1 then
    Result := UpperCase(Result);
  Result := Result + '.';
end;

{ TEpubFlow }

function TEpubFlow.LineOf(Block, Offset: Integer; IsAfter: Boolean): Integer;
var
  I: Integer;
begin
  Result := -1;
  for I := 0 to LineCount - 1 do
    if Lines[I].Block = Block then
    begin
      if (Offset >= Lines[I].First) and (Offset <= Lines[I].Till) then
      begin
        Result := I;
        { At the end of a line a caret goes to the beginning of the next one. }
        if IsAfter or (Offset < Lines[I].Till) or (I = LineCount - 1) or
          (Lines[I + 1].Block <> Block) then Exit;
      end
      else if (Result < 0) or (Offset > Lines[I].Till) then
        Result := I;
    end;
end;

function TEpubFlow.XOf(Line, Offset: Integer; Metrics: TSlideMetrics): Double;
var
  I: Integer;
  S: string;
begin
  Result := Lines[Line].X;
  for I := 0 to High(Lines[Line].Runs) do
    with Lines[Line].Runs[I] do
    begin
      if IsSign then Continue;
      if Offset <= First then
      begin
        if (Offset = First) or (I = 0) then
          Result := X;
        Exit;
      end;
      Result := X + Width;
      if Offset < First + Size then
      begin
        if (Kind <> rkText) or (Size <> Length(Text)) then
        begin
          Result := X + Width * (Offset - First) / Size;
          Exit;
        end;
        S := Copy(Text, 1, Offset - First);
        Result := X + Metrics.Measure(S, Style) + Spacing * (Offset - First);
        Exit;
      end;
    end;
end;

function TEpubFlow.OffsetAt(Line: Integer; X: Double; Metrics: TSlideMetrics): Integer;
var
  I, P, N: Integer;
  Last, Next: Double;
begin
  Result := Lines[Line].First;
  for I := 0 to High(Lines[Line].Runs) do
  begin
    if Lines[Line].Runs[I].IsSign then Continue;
    if X < Lines[Line].Runs[I].X then
    begin
      if I = 0 then
        Result := Lines[Line].Runs[I].First;
      Exit;
    end;
    Result := Lines[Line].Runs[I].First;
    if X >= Lines[Line].Runs[I].X + Lines[Line].Runs[I].Width then
    begin
      Inc(Result, Lines[Line].Runs[I].Size);
      Continue;
    end;
    if (Lines[Line].Runs[I].Kind <> rkText) or (Lines[Line].Runs[I].Size <>
      Length(Lines[Line].Runs[I].Text)) then
    begin
      if X > Lines[Line].Runs[I].X + Lines[Line].Runs[I].Width / 2 then
        Inc(Result, Lines[Line].Runs[I].Size);
      Exit;
    end;
    P := 0;
    Last := Lines[Line].Runs[I].X;
    while P < Lines[Line].Runs[I].Size do
    begin
      N := ClusterLength(Lines[Line].Runs[I].Text, P + 1);
      Next := XOf(Line, Lines[Line].Runs[I].First + P + N, Metrics);
      if X < (Last + Next) / 2 then
        Exit(Lines[Line].Runs[I].First + P);
      Last := Next;
      Inc(P, N);
    end;
    Exit(Lines[Line].Runs[I].First + P);
  end;
end;

function TEpubFlow.PlaceAt(X, Y: Double; Metrics: TSlideMetrics; out Block,
  Offset: Integer): Boolean;
var
  I, Best: Integer;
  Far, Least: Double;
begin
  Best := -1;
  Least := 1E30;
  for I := 0 to LineCount - 1 do
  begin
    if Lines[I].Block < 0 then Continue;
    { What is above or below counts more than what is beside. }
    Far := Max(0, Max(Lines[I].Top - Y, Y - Lines[I].Top - Lines[I].Height)) * 1000 +
      Max(0, Max(Lines[I].X - X, X - Lines[I].X - Lines[I].Room));
    if Far < Least then
    begin
      Least := Far;
      Best := I;
    end;
  end;
  Result := Best >= 0;
  if not Result then Exit;
  Block := Lines[Best].Block;
  Offset := EnsureRange(OffsetAt(Best, X, Metrics), Lines[Best].First, Lines[Best].Till);
end;

function TEpubFlow.RunAt(X, Y: Double; out Run: TEpubRun): Boolean;
var
  I, K: Integer;
begin
  for I := 0 to LineCount - 1 do
    if (Y >= Lines[I].Top) and (Y < Lines[I].Top + Lines[I].Height) then
      for K := 0 to High(Lines[I].Runs) do
        if (X >= Lines[I].Runs[K].X) and (X < Lines[I].Runs[K].X + Lines[I].Runs[K].Width) then
        begin
          Run := Lines[I].Runs[K];
          Exit(True);
        end;
  Result := False;
end;

function TEpubFlow.AnchorY(const Name: string): Double;
var
  I: Integer;
begin
  for I := 0 to High(Anchors) do
    if Anchors[I].Name = Name then Exit(Anchors[I].Y);
  Result := -1;
end;

function TEpubFlow.Pages(PageHeight: Double): TArray<Double>;
var
  Begins, Next: Double;
  I: Integer;

  procedure Put(Y: Double);
  begin
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := Y;
  end;

begin
  Result := nil;
  Begins := 0;
  Put(0);
  I := 0;
  while I < LineCount do
  begin
    if (Lines[I].BreaksBefore and (Lines[I].Top > Begins + 1)) or
      (Lines[I].Top + Lines[I].Height > Begins + PageHeight + 0.5) then
    begin
      Next := Lines[I].Top;
      { A whole row goes along when there is room for it on a page. }
      if (Lines[I].KeepBottom > Lines[I].KeepTop) and (Lines[I].KeepTop > Begins + 1) and
        (Lines[I].KeepBottom - Lines[I].KeepTop < PageHeight) then
        Next := Min(Next, Lines[I].KeepTop);
      if Next > Begins + 1 then
      begin
        Begins := Next;
        Put(Next);
      end
      else if Lines[I].Top + Lines[I].Height > Begins + PageHeight + 0.5 then
      begin
        { Higher than a page }
        Begins := Lines[I].Top + Lines[I].Height;
        if I < LineCount - 1 then
          Put(Begins);
      end;
    end;
    Inc(I);
  end;
  Put(Max(Height, Begins));
end;

{ Books say serif, and browsers take a serif font for each script then. }
function DrawnFor(const Style: TLetterStyle; const Text: string): TLetterStyle;
const
  Serifs: array[TWordScript] of string = ('', '바탕', 'SimSun', 'MS Mincho');
var
  Script: TWordScript;
begin
  Result := Style;
  Script := ScriptOf(Text);
  if (Style.Font = 'Times New Roman') and (Script <> wfLatin) then
    Result.Font := Serifs[Script];
  Result := DrawnStyle(Result, Text);
end;

procedure TEpubFlow.Draw(Canvas: TSlideCanvas; const Prefs: TEpubPrefs; Top, Bottom: Double);
var
  I, K: Integer;
  S: TCssSide;
  Path: TSlidePath;
  Letters: TSlideLetters;
  Pen: TSlidePen;
  IsDark: Boolean;
  Whole: TSlideRect;

  procedure Show(IsHeavy: Boolean);
  begin
    Canvas.DrawLetters(Letters);
    if not IsHeavy then Exit;
    { Some fonts of East Asia have no bold letters. Browsers make them in this way as well. }
    Letters.Underline := False;
    Letters.Strike := False;
    Letters.X := Letters.X + Letters.Style.Size / 32;
    Canvas.DrawLetters(Letters);
  end;

  procedure FillRect(X, Y, W, H: Double; Color: LongWord);
  begin
    if (W <= 0) or (H <= 0) then Exit;
    Path.Clear;
    Path.Rect(X, Y, W, H);
    Canvas.FillPath(Path, SolidInk(Color));
  end;

  function Ink(Color: LongWord): LongWord;
  begin
    Result := Color;
    if IsDark or (Color = $FF000000) then
      Result := InkColor(Prefs.Theme);
  end;

begin
  IsDark := Prefs.Theme = etDark;
  for I := 0 to BoxCount - 1 do
    with Boxes[I] do
    begin
      if (Y > Bottom) or (Y + H < Top) then Continue;
      if HasFill and not IsDark then
        FillRect(X, Y, W, H, Fill);
      for S := 0 to 3 do
      begin
        if Border[S].Width <= 0 then Continue;
        if Border[S].IsDashed then
        begin
          Pen := Default(TSlidePen);
          Pen.Color := Ink(Border[S].Color);
          Pen.Width := Border[S].Width;
          SetLength(Pen.Dash, 2);
          Pen.Dash[0] := Border[S].Width * 3;
          Pen.Dash[1] := Border[S].Width * 2;
          Path.Clear;
          case S of
            0: begin Path.M(X, Y + Pen.Width / 2); Path.L(X + W, Y + Pen.Width / 2); end;
            1: begin Path.M(X + W - Pen.Width / 2, Y); Path.L(X + W - Pen.Width / 2, Y + H); end;
            2: begin Path.M(X, Y + H - Pen.Width / 2); Path.L(X + W, Y + H - Pen.Width / 2); end;
          else
            Path.M(X + Pen.Width / 2, Y);
            Path.L(X + Pen.Width / 2, Y + H);
          end;
          Canvas.StrokePath(Path, Pen);
          Continue;
        end;
        case S of
          0: FillRect(X, Y, W, Border[S].Width, Ink(Border[S].Color));
          1: FillRect(X + W - Border[S].Width, Y, Border[S].Width, H, Ink(Border[S].Color));
          2: FillRect(X, Y + H - Border[S].Width, W, Border[S].Width, Ink(Border[S].Color));
        else
          FillRect(X, Y, Border[S].Width, H, Ink(Border[S].Color));
        end;
      end;
    end;
  for I := 0 to LineCount - 1 do
  begin
    if (Lines[I].Top > Bottom) or (Lines[I].Top + Lines[I].Height < Top) then Continue;
    for K := 0 to High(Lines[I].Runs) do
      with Lines[I].Runs[K] do
      begin
        if IsHidden then Continue;
        if (Back shr 24 > 0) and not IsDark then
          FillRect(X, Baseline - Ascent, Width, Ascent + Descent, Back);
        if Kind = rkPicture then
        begin
          if Picture <> nil then
          begin
            Whole := Default(TSlideRect);
            Canvas.DrawPicture(Picture, Whole, X, Baseline - Height, Width, Height, 1);
          end
          else
          begin
            { A picture that is not there or cannot be shown }
            Pen := Default(TSlidePen);
            Pen.Color := $FFB0B4BA;
            Pen.Width := 1;
            Path.Clear;
            Path.Rect(X + 0.5, Baseline - Height + 0.5, Width - 1, Height - 1);
            Canvas.StrokePath(Path, Pen);
          end;
          Continue;
        end;
        if (Kind <> rkText) or (Text = '') then Continue;
        Letters := Default(TSlideLetters);
        Letters.Text := Text;
        Letters.Style := Style;
        Letters.Color := Ink(Color);
        if IsDark and (Link <> '') then
          Letters.Color := $FF8AB4F8;
        Letters.X := X;
        Letters.Baseline := Baseline;
        Letters.Width := Width;
        Letters.Spacing := Spacing;
        Letters.Underline := IsUnderlined;
        Letters.Strike := IsStruck;
        Show(IsHeavy);
        if Ruby = '' then Continue;
        Letters.Text := Ruby;
        Letters.Style := DrawnFor(Style, Ruby);
        Letters.Style.Size := Style.Size / 2;
        Letters.Underline := False;
        Letters.Strike := False;
        Letters.Baseline := Baseline - Ascent + Style.Size * 0.12;
        Letters.Width := Lines[I].Runs[K].Height;
        Letters.X := X + (Width - Letters.Width) / 2;
        Canvas.DrawLetters(Letters);
      end;
  end;
end;

{ TEpubLayout }

constructor TEpubLayout.Create(ABook: TEpubBook; AMetrics: TSlideMetrics);
begin
  inherited Create;
  FBook := ABook;
  FMetrics := AMetrics;
  FPictures := TStringList.Create;
  FPictures.OwnsObjects := True;
  FPictures.CaseSensitive := True;
  FPictures.Sorted := True;
end;

destructor TEpubLayout.Destroy;
begin
  FPictures.Free;
  FRules.Free;
  inherited;
end;

{ The size of a drawing in SVG, which only some systems can show }
procedure SvgSize(const Data: TBytes; out Width, Height: Integer);
var
  Root, Node: TEpubNode;
  Text: string;
  Box: TStringArray;

  function Number(const Value: string): Integer;
  var
    P: Integer;
    Size: Double;
    Settings: TFormatSettings;
  begin
    P := 1;
    while (P <= Length(Value)) and (Value[P] in ['0'..'9', '.']) do
      Inc(P);
    Settings := DefaultFormatSettings;
    Settings.DecimalSeparator := '.';
    Size := StrToFloatDef(Copy(Value, 1, P - 1), 0, Settings);
    if Pos('pt', Value) > 0 then
      Size := Size * 4 / 3
    else if Pos('ex', Value) > 0 then
      Size := Size * 8
    else if Pos('em', Value) > 0 then
      Size := Size * 16
    else if Pos('%', Value) > 0 then
      Size := 0;
    Result := Min(10000, Round(Size));
  end;

begin
  Width := 0;
  Height := 0;
  SetString(Text, PAnsiChar(Data), Min(Length(Data), 4000));
  if Pos('<svg', Text) = 0 then Exit;
  SetString(Text, PAnsiChar(Data), Length(Data));
  try
    Root := ParseEpubXml(Text);
  except
    on EEpubXml do Exit;
  end;
  try
    Node := Root;
    if Node.Local <> 'svg' then
      Node := Root.Find('svg');
    if Node <> nil then
    begin
      Width := Number(Node.Attribute('width'));
      Height := Number(Node.Attribute('height'));
      Box := StringReplace(Node.Attribute('viewBox'), ',', ' ', [rfReplaceAll]).Split([' '],
        TStringSplitOptions.ExcludeEmpty);
    end;
    if (Length(Box) = 4) and (Number(Box[2]) > 0) and (Number(Box[3]) > 0) then
      if Width * Height = 0 then
      begin
        Width := Number(Box[2]);
        Height := Number(Box[3]);
      end;
  finally
    Root.Free;
  end;
end;

function TEpubLayout.PictureOf(const Path: string): TSlidePicture;
var
  I: Integer;
  Data: TBytes;
begin
  if FPictures.Find(Path, I) then Exit(TSlidePicture(FPictures.Objects[I]));
  Result := nil;
  if FBook.ReadFile(Path, Data) then
  begin
    Result := TSlidePicture.Create(Data);
    if Result.Width = 0 then
      SvgSize(Data, Result.Width, Result.Height);
    if Result.Width = 0 then
      FreeAndNil(Result);
  end;
  FPictures.AddObject(Path, Result);
end;

procedure TEpubLayout.ReadSheet(const Path: string; Depth: Integer; var Text: string);
var
  Data: TBytes;
  Encoding: TEpubEncoding;
  IsValid: Boolean;
  S, Name, Target, Fragment: string;
begin
  if (Depth > 4) or not FBook.ReadFile(Path, Data) then Exit;
  S := DecodeChapter(Data, Encoding, IsValid);
  for Name in ImportsOf(S) do
    if ResolveHref(Path, Name, Target, Fragment) then
      ReadSheet(Target, Depth + 1, Text);
  Text := Text + S + #10;
end;

procedure TEpubLayout.ReadRules(Root: TEpubNode);
var
  Text: string;

  procedure Walk(Node: TEpubNode);
  var
    I: Integer;
    Path, Fragment: string;
  begin
    if (Node.Local = 'link') and (Pos('stylesheet', LowerCase(Node.Attribute('rel'))) > 0) and
      (Pos('alternate', LowerCase(Node.Attribute('rel'))) = 0) and
      ResolveHref(FPath, Node.Attribute('href'), Path, Fragment) then
      ReadSheet(Path, 0, Text);
    if Node.Local = 'style' then
      Text := Text + Node.Text + #10;
    if Node.Local <> 'body' then
      for I := 0 to High(Node.Items) do
        if Node.Items[I].Kind = nkElement then
          Walk(Node.Items[I]);
  end;

begin
  Text := '';
  Walk(Root);
  if (FRules <> nil) and (Text = FRulesOf) then Exit;
  FRules.Free;
  FRules := TCssRules.Create;
  FRules.Add(Text);
  FRulesOf := Text;
end;

function TEpubLayout.FamilyOf(const Style: TCssStyle): string;
var
  Low: string;
begin
  Low := LowerCase(Style.Family);
  if Pos('mono', Low) + Pos('courier', Low) + Pos('consol', Low) > 0 then Exit('Courier New');
  if FPrefs.Family <> '' then Exit(FPrefs.Family);
  for Result in Style.Family.Split([',']) do
  begin
    if (Result = 'serif') or (Result = 'sans-serif') then Break;
    if not Assigned(FOnHasFont) or FOnHasFont(Result) then Exit;
  end;
  if Pos('sans', Low) > 0 then
    Result := 'Arial'
  else
    Result := 'Times New Roman';
end;

function TEpubLayout.LettersOf(const Style: TCssStyle): TLetterStyle;
begin
  Result.Font := FamilyOf(Style);
  Result.Size := Style.Size;
  Result.Bold := Style.IsBold;
  Result.Italic := Style.IsItalic;
end;

{ Margins above and below each other are not added. The larger one counts. }
procedure TEpubLayout.Space(Margin: Double);
begin
  if Margin >= 0 then
    FMargin := Max(FMargin, Margin)
  else
    FMargin := FMargin + Margin;
end;

procedure TEpubLayout.EndMargin;
begin
  FY := Max(0, FY + FMargin);
  FMargin := 0;
end;

function TEpubLayout.AddBox: Integer;
begin
  Result := FFlow.BoxCount;
  if Result = Length(FFlow.Boxes) then
    SetLength(FFlow.Boxes, Result * 2 + 16);
  FFlow.Boxes[Result] := Default(TEpubBox);
  Inc(FFlow.BoxCount);
end;

procedure TEpubLayout.AddAnchor(Node: TEpubNode);
var
  Name: string;
begin
  Name := Node.Attribute('id');
  if (Name = '') and (Node.Local = 'a') then
    Name := Node.Attribute('name');
  if (Name = '') or FIsMeasuring then Exit;
  SetLength(FFlow.Anchors, Length(FFlow.Anchors) + 1);
  FFlow.Anchors[High(FFlow.Anchors)].Name := Name;
  FFlow.Anchors[High(FFlow.Anchors)].Y := FY + FMargin;
end;

procedure TEpubLayout.Shift(Line, LineEnd, Box, BoxEnd: Integer; DY: Double);
var
  I, K: Integer;
begin
  for I := Line to LineEnd - 1 do
  begin
    FFlow.Lines[I].Top := FFlow.Lines[I].Top + DY;
    FFlow.Lines[I].Baseline := FFlow.Lines[I].Baseline + DY;
    for K := 0 to High(FFlow.Lines[I].Runs) do
      FFlow.Lines[I].Runs[K].Baseline := FFlow.Lines[I].Runs[K].Baseline + DY;
  end;
  for I := Box to BoxEnd - 1 do
    FFlow.Boxes[I].Y := FFlow.Boxes[I].Y + DY;
end;

function TEpubLayout.BlockOf(Node: TEpubNode): Integer;
begin
  { Their numbers are kept in the tree, counted from 1. }
  Result := Node.Tag - 1;
end;

procedure TEpubLayout.AddToken(const Token: TToken);
begin
  if FTokenCount = Length(FTokens) then
    SetLength(FTokens, FTokenCount * 2 + 32);
  FTokens[FTokenCount] := Token;
  Inc(FTokenCount);
  if not Token.IsSpace then
    FWidest := Max(FWidest, Token.Run.Width);
end;

function IsClosing(Code: Cardinal): Boolean;
begin
  case Code of
    Ord('!'), Ord(')'), Ord(','), Ord('.'), Ord(':'), Ord(';'), Ord('?'), Ord(']'), Ord('}'),
    Ord('%'), $BB, $2019, $201D, $2026, $3001, $3002, $3005, $3009, $300B, $300D, $300F, $3011,
    $3015, $3017, $3041, $3043, $3045, $3047, $3049, $3063, $3083, $3085, $3087, $30A1, $30A3,
    $30A5, $30A7, $30A9, $30C3, $30E3, $30E5, $30E7, $30FB, $30FC, $FF01, $FF09, $FF0C, $FF0E,
    $FF1A, $FF1B, $FF1F, $B7: Result := True;
  else
    Result := False;
  end;
end;

function IsOpening(Code: Cardinal): Boolean;
begin
  case Code of
    Ord('('), Ord('['), Ord('{'), $AB, $2018, $201C, $3008, $300A, $300C, $300E, $3010, $3014,
    $3016, $FF08: Result := True;
  else
    Result := False;
  end;
end;

{ Letters that are being put together stand between those of the text. }
procedure TEpubLayout.CollectNode(Node: TEpubNode; const Style: TCssStyle; const Link: string);
var
  At: Integer;
begin
  At := TypingOffset - FOffset;
  if (TypingText <> '') and not FHasTyped and (FBlock = TypingBlock) and (FBlock >= 0) and
    (At >= 0) and (At <= Length(Node.Value)) then
  begin
    FHasTyped := True;
    CollectText(Copy(Node.Value, 1, At), At, Style, Link);
    CollectText(TypingText, 0, Style, Link);
    CollectText(Copy(Node.Value, At + 1, MaxInt), Length(Node.Value) - At, Style, Link);
  end
  else
    CollectText(Node.Value, Length(Node.Value), Style, Link);
end;

{ Cuts text into words and spaces. Letters of Korean, Chinese and Japanese are words of their
  own, since lines can end between them. }
{ Size is 0 for letters that are not in the chapter yet. }
procedure TEpubLayout.CollectText(const S: string; Size: Integer; const Style: TCssStyle;
  const Link: string);
var
  Part: string;
  P, E, Bytes, First: Integer;
  Code, Before: Cardinal;
  Token: TToken;
  Letters: TLetterStyle;
  Raise_: Double;
  KeepsSpace, KeepsLines: Boolean;

  procedure Put(const Text: string; Count: Integer; IsSpace, IsForced: Boolean);
  begin
    Token.IsSpace := IsSpace;
    Token.IsForced := IsForced;
    Token.Run.Text := Text;
    if IsForced then
      Token.Run.Kind := rkBreak
    else
      Token.Run.Kind := rkText;
    if Style.IsUpper then
      Token.Run.Text := UTF8Encode(UnicodeUpperCase(UTF8Decode(Text)))
    else if Style.IsLower then
      Token.Run.Text := UTF8Encode(UnicodeLowerCase(UTF8Decode(Text)));
    { The font that is really there for these letters. Space goes on in the one before it. }
    if not IsSpace and not IsForced then
    begin
      Token.Run.Style := DrawnFor(Letters, Token.Run.Text);
      Token.Run.IsHeavy := Letters.Bold and not Token.Run.Style.Bold;
    end;
    Token.Run.First := First;
    if Size = 0 then
      Count := 0;
    Token.Run.Size := Count;
    Token.Run.Width := FMetrics.Measure(Token.Run.Text, Token.Run.Style) + Style.LetterSpace *
      Length(UTF8Decode(Text));
    AddToken(Token);
    FLastSpace := IsSpace or IsForced;
    Inc(First, Count);
  end;

begin
  First := FOffset;
  Inc(FOffset, Size);
  if S = '' then Exit;
  Letters := LettersOf(Style);
  Token := Default(TToken);
  Token.Run.Style := Letters;
  Token.Run.Color := Style.Color;
  if Style.HasBack and (Style.Display = cdInline) then
    Token.Run.Back := Style.Back;
  Token.Run.IsUnderlined := Style.IsUnderlined;
  Token.Run.IsStruck := Style.IsStruck;
  Token.Run.IsHidden := Style.IsHidden;
  Token.Run.Spacing := Style.LetterSpace;
  Token.Run.Block := FBlock;
  Token.Run.Link := Link;
  FMetrics.Heights(Letters, Token.Run.Ascent, Token.Run.Descent);
  Raise_ := Style.Raise_ * Style.Size;
  { Kept until the line is known }
  Token.Run.Baseline := -Raise_;
  KeepsSpace := Style.Space in [csPre, csPreWrap];
  KeepsLines := Style.Space in [csPre, csPreWrap, csPreLine];
  P := 1;
  Before := 0;
  while P <= Length(S) do
  begin
    if S[P] in [#9, #10, #13, #12, ' '] then
    begin
      if KeepsLines and (S[P] = #10) then
      begin
        Put('', 1, False, True);
        Inc(P);
        Continue;
      end;
      E := P;
      while (E <= Length(S)) and (S[E] in [#9, #10, #13, #12, ' ']) and not (KeepsLines and
        (S[E] = #10)) do
        Inc(E);
      if KeepsSpace then
        Part := StringReplace(Copy(S, P, E - P), #9, '    ', [rfReplaceAll])
      else if FLastSpace then
        { It belongs to the space before. }
        Part := ''
      else
        Part := ' ';
      Put(Part, E - P, True, False);
      P := E;
      Before := 0;
      Continue;
    end;
    E := P;
    while E <= Length(S) do
    begin
      if S[E] in [#9, #10, #13, #12, ' '] then Break;
      Code := CodeAt(S, E, Bytes);
      if (E > P) and (IsWideLetter(Code) or IsWideLetter(Before)) and not IsClosing(Code) and
        not IsOpening(Before) then Break;
      { Long words and addresses can be cut behind these. }
      Before := Code;
      Inc(E, Max(1, ClusterLength(S, E)));
      if (Code = Ord('-')) or (Code = $2014) or (Code = $AD) then Break;
    end;
    { No line ends where a mark is close to the word before it, over the end of an element too. }
    Token.IsGlued := False;
    if (P = 1) and (FTokenCount > 0) and not FLastSpace then
    begin
      Code := CodeAt(S, P, Bytes);
      Token.IsGlued := not IsWideLetter(Code) or IsClosing(Code);
      if FTokens[FTokenCount - 1].Run.Text <> '' then
        Token.IsGlued := Token.IsGlued and not IsWideLetter(CodeBefore(FTokens[FTokenCount -
          1].Run.Text, Length(FTokens[FTokenCount - 1].Run.Text) + 1)) or IsClosing(Code);
    end;
    Put(Copy(S, P, E - P), E - P, False, False);
    Token.IsGlued := False;
    P := E;
  end;
end;

procedure TEpubLayout.CollectPicture(Node: TEpubNode; const Style: TCssStyle; Room: Double;
  const Link: string);
var
  Token: TToken;
  Path, Fragment, Href: string;
  Image: TEpubNode;
  W, H, Limit: Double;
begin
  Token := Default(TToken);
  Image := Node;
  if Node.Local = 'svg' then
    Image := Node.Find('image');
  Href := '';
  if Image <> nil then
  begin
    Href := Image.Attribute('src');
    if (Href = '') or (Image.Local = 'image') then
      Href := Image.Attribute('href');
  end;
  if (Href <> '') and ResolveHref(FPath, Href, Path, Fragment) then
    Token.Run.Picture := PictureOf(Path);
  W := 0;
  H := 0;
  if Token.Run.Picture <> nil then
  begin
    W := Token.Run.Picture.Width;
    H := Token.Run.Picture.Height;
  end;
  if W * H <= 0 then
  begin
    W := 120;
    H := 80;
  end;
  if (Node.Local = 'svg') and (Image <> nil) then
    { Covers fill the page. }
    H := Room * H / W;
  if Node.Local = 'svg' then
    W := IfThen(Image <> nil, Room, W);
  if Style.Width.IsSet and not (FIsMeasuring and Style.Width.IsPart) then
  begin
    Limit := Style.Width.Of_(Room);
    if not Style.Height.IsSet or Style.Height.IsPart then
      H := H * Limit / W;
    W := Limit;
  end;
  if Style.Height.IsSet and not Style.Height.IsPart then
  begin
    if not Style.Width.IsSet then
      W := W * Style.Height.Value / H;
    H := Style.Height.Value;
  end;
  if Style.MaxWidth.IsSet and not FIsMeasuring and (W > Style.MaxWidth.Of_(Room)) and (W > 0) then
  begin
    H := H * Style.MaxWidth.Of_(Room) / W;
    W := Style.MaxWidth.Of_(Room);
  end;
  if (W > Room) and (Room > 0) then
  begin
    H := H * Room / W;
    W := Room;
  end;
  if (FMaxPicture > 0) and (H > FMaxPicture) then
  begin
    W := W * FMaxPicture / H;
    H := FMaxPicture;
  end;
  Token.Run.Kind := rkPicture;
  Token.Run.Width := Max(1, W);
  Token.Run.Height := Max(1, H);
  Token.Run.Ascent := Token.Run.Height;
  Token.Run.Block := FBlock;
  Token.Run.First := FOffset;
  Token.Run.Size := 1;
  Token.Run.Link := Link;
  Token.Run.Style := LettersOf(Style);
  if FIsMeasuring then
    Token.Run.Width := Min(Token.Run.Width, 400);
  Inc(FOffset);
  FLastSpace := False;
  AddToken(Token);
  if Style.VerticalAlign = 'middle' then
    FTokens[FTokenCount - 1].Run.Baseline := Token.Run.Height / 2 - Style.Size * 0.3;
end;

procedure TEpubLayout.Collect(Node: TEpubNode; const Style: TCssStyle; Room: Double;
  const Link: string);
var
  I: Integer;
begin
  for I := 0 to High(Node.Items) do
    CollectItem(Node.Items[I], Style, Room, Link);
end;

{ How many places something takes that is not shown }
function PlacesIn(Node: TEpubNode): Integer;
var
  I: Integer;
begin
  Result := 0;
  if Node.Kind = nkText then
    Result := Length(Node.Value)
  else if Node.Kind = nkElement then
    if (Node.Local = 'br') or (Node.Local = 'img') or IsOpaque(Node.Local) then
      Result := 1
    else
      for I := 0 to High(Node.Items) do
        Inc(Result, PlacesIn(Node.Items[I]));
end;

procedure TEpubLayout.CollectItem(Item: TEpubNode; const Style: TCssStyle; Room: Double;
  const Link: string);
var
  I, OldRuby: Integer;
  Own: TCssStyle;
  Token: TToken;
  Href: string;
  IsLine: Boolean;

  { One that breaks the line. Size is 0 for one that is not in the text. }
  procedure AddBreak(Size: Integer);
  begin
    Token := Default(TToken);
    Token.IsForced := True;
    Token.Run.Kind := rkBreak;
    Token.Run.Block := FBlock;
    Token.Run.First := FOffset;
    Token.Run.Size := Size;
    Token.Run.Style := LettersOf(Style);
    Inc(FOffset, Size);
    FLastSpace := True;
    AddToken(Token);
  end;

begin
  if Item.Kind = nkText then
    CollectNode(Item, Style, Link);
  if Item.Kind <> nkElement then Exit;
  AddAnchor(Item);
  if Item.Local = 'br' then
  begin
    AddBreak(1);
    Exit;
  end;
  Own := FRules.StyleOf(Item, Style, FBase);
  if Own.Display = cdNone then
  begin
    Inc(FOffset, PlacesIn(Item));
    Exit;
  end;
  if (Item.Local = 'img') or (Item.Local = 'svg') then
  begin
    CollectPicture(Item, Own, Room, Link);
    Exit;
  end;
  if IsOpaque(Item.Local) then
  begin
    { Formulas are shown by their letters. }
    if CollapseSpace(Item.Text) <> '' then
    begin
      Token := Default(TToken);
      Token.Run.Text := CollapseSpace(Item.Text);
      Token.Run.Style := LettersOf(Own);
      Token.Run.Style.Italic := True;
      Token.Run.Color := Own.Color;
      Token.Run.Block := FBlock;
      Token.Run.First := FOffset;
      Token.Run.Size := 1;
      FMetrics.Heights(Token.Run.Style, Token.Run.Ascent, Token.Run.Descent);
      Token.Run.Width := FMetrics.Measure(Token.Run.Text, Token.Run.Style);
      AddToken(Token);
      FLastSpace := False;
    end;
    Inc(FOffset);
    Exit;
  end;
  if Item.Local = 'rt' then
  begin
    { The letters below it become one word. }
    if (FRubyFrom >= 0) and (FTokenCount > FRubyFrom) then
    begin
      for I := FRubyFrom + 1 to FTokenCount - 1 do
      begin
        FTokens[FRubyFrom].Run.Text := FTokens[FRubyFrom].Run.Text + FTokens[I].Run.Text;
        FTokens[FRubyFrom].Run.Size := FTokens[FRubyFrom].Run.Size + FTokens[I].Run.Size;
        FTokens[FRubyFrom].Run.Width := FTokens[FRubyFrom].Run.Width + FTokens[I].Run.Width;
      end;
      FTokenCount := FRubyFrom + 1;
      FTokens[FRubyFrom].Run.Ruby := CollapseSpace(Item.Text);
    end;
    Inc(FOffset, PlacesIn(Item));
    FRubyFrom := FTokenCount;
    Exit;
  end;
  Href := Link;
  if (Item.Local = 'a') and Item.Has('href') then
    Href := Item.Attribute('href');
  { Some books make lines of their own out of parts of a text. }
  IsLine := Own.Display <> cdInline;
  Own.Display := cdInline;
  if IsLine and (FTokenCount > 0) and not FTokens[FTokenCount - 1].IsForced then
    AddBreak(0);
  OldRuby := FRubyFrom;
  if Item.Local = 'ruby' then
    FRubyFrom := FTokenCount;
  I := FTokenCount;
  Collect(Item, Own, Room, Href);
  FRubyFrom := OldRuby;
  if IsLine and (FTokenCount > I) and not FTokens[FTokenCount - 1].IsForced then
    AddBreak(0);
end;

function CanJoin(const A, B: TEpubRun): Boolean;
begin
  Result := (A.Kind = rkText) and (B.Kind = rkText) and not A.IsSign and (A.Block = B.Block) and
    (A.First + A.Size = B.First) and (A.Size = Length(A.Text)) and (B.Size = Length(B.Text)) and
    (A.Ruby = '') and (B.Ruby = '') and (A.Style.Font = B.Style.Font) and
    (A.Style.Size = B.Style.Size) and (A.Style.Bold = B.Style.Bold) and
    (A.Style.Italic = B.Style.Italic) and (A.Color = B.Color) and (A.Back = B.Back) and
    (A.IsHeavy = B.IsHeavy) and (A.IsUnderlined = B.IsUnderlined) and
    (A.IsStruck = B.IsStruck) and
    (A.IsHidden = B.IsHidden) and (A.Spacing = B.Spacing) and (A.Baseline = B.Baseline) and
    (A.Link = B.Link);
end;

{ Puts the words into lines }
procedure TEpubLayout.Fill(const Style: TCssStyle; X, Room: Double; Block: Integer);
var
  I, K, From, Till, LastBreak, Line: Integer;
  Used, UsedAtBreak, Indent, Ascent, Descent, Height, Extra, At, Spare,
    Drop: Double;
  Spaces: Integer;
  Letters: TLetterStyle;
  Align: TCssAlign;
  Runs: TEpubRuns;
  EndsPart, IsFirst, NeedsMore: Boolean;
  Sign: TEpubRun;
  Copied: TToken;

  { A space at the end of a line takes no room. }
  function Trailing(Index: Integer): Boolean;
  begin
    Result := FTokens[Index].IsSpace and (Style.Space <> csPre);
  end;

begin
  Letters := LettersOf(Style);
  Indent := 0;
  if Style.Align in [caStart, caLeft, caJustify] then
    Indent := Style.Indent.Of_(Room);
  From := 0;
  IsFirst := True;
  NeedsMore := (FTokenCount > 1) and (Block >= 0) and (FMaxPicture = 0) and
    FTokens[FTokenCount - 1].IsForced and (FTokens[FTokenCount - 1].Run.Size > 0);
  repeat
    { As many words as fit }
    Used := Indent;
    UsedAtBreak := Used;
    Till := From;
    LastBreak := -1;
    while Till < FTokenCount do
    begin
      if FTokens[Till].IsForced then
      begin
        Inc(Till);
        LastBreak := -1;
        Break;
      end;
      if (Till > From) and not FTokens[Till].IsGlued and not FTokens[Till].IsSpace then
      begin
        LastBreak := Till;
        UsedAtBreak := Used;
      end;
      if not Trailing(Till) and (Used + FTokens[Till].Run.Width > Room + 0.01) and
        (Till > From) and not (Style.Space in [csPre, csNoWrap]) then
      begin
        if LastBreak > From then
          Till := LastBreak;
        Used := UsedAtBreak;
        Break;
      end;
      { A word that is wider than the whole room is cut into letters. }
      if (Till = From) and (FTokens[Till].Run.Kind = rkText) and not FIsMeasuring and
        (Used + FTokens[Till].Run.Width > Room) and (Length(FTokens[Till].Run.Text) > 1) and
        (FTokens[Till].Run.Size = Length(FTokens[Till].Run.Text)) and
        not (Style.Space in [csPre, csNoWrap]) then
      begin
        K := 0;
        At := Used;
        while K < Length(FTokens[Till].Run.Text) do
        begin
          I := ClusterLength(FTokens[Till].Run.Text, K + 1);
          At := FMetrics.Measure(Copy(FTokens[Till].Run.Text, 1, K + I),
            FTokens[Till].Run.Style);
          if (Used + At > Room) and (K > 0) then Break;
          Inc(K, I);
        end;
        if K < Length(FTokens[Till].Run.Text) then
        begin
          Copied := FTokens[Till];
          AddToken(Copied);
          for I := FTokenCount - 1 downto Till + 2 do
            FTokens[I] := FTokens[I - 1];
          FTokens[Till + 1] := FTokens[Till];
          with FTokens[Till + 1].Run do
          begin
            System.Delete(Text, 1, K);
            Inc(First, K);
            Dec(Size, K);
            Width := FMetrics.Measure(Text, Style);
            Ruby := '';
          end;
          FTokens[Till + 1].IsGlued := False;
          with FTokens[Till].Run do
          begin
            SetLength(Text, K);
            Size := K;
            Width := FMetrics.Measure(Text, Style);
          end;
        end;
      end;
      Used := Used + FTokens[Till].Run.Width;
      Inc(Till);
    end;
    EndsPart := (Till >= FTokenCount) or FTokens[Till - 1].IsForced;
    { Space at both ends has no width. }
    K := From;
    while (K < Till) and Trailing(K) and (Style.Space <> csPreWrap) do
    begin
      Used := Used - FTokens[K].Run.Width;
      FTokens[K].Run.Width := 0;
      FTokens[K].Run.Text := '';
      Inc(K);
    end;
    K := Till - 1;
    { The one that was just written at the end of a text is seen, so that the caret goes on. }
    if EndsPart and (Till = FTokenCount) and (FMaxPicture = 0) and (Block >= 0) and (K > From) and
      (Style.Align in [caStart, caLeft, caJustify]) and FTokens[K].IsSpace then
      Dec(K);
    while (K >= From) and (Trailing(K) or FTokens[K].IsForced) do
    begin
      Used := Used - FTokens[K].Run.Width;
      FTokens[K].Run.Width := 0;
      FTokens[K].Run.Text := '';
      Dec(K);
    end;
    { How high it is }
    FMetrics.Heights(Letters, Ascent, Descent);
    Height := Max(Ascent + Descent, Style.Size * 1.2);
    if FPrefs.LineHeight > 0 then
      Height := FPrefs.LineHeight * Style.Size
    else if Style.LinePixels > 0 then
      Height := Style.LinePixels
    else if Style.LineFactor > 0 then
      Height := Style.LineFactor * Style.Size;
    Extra := (Height - Ascent - Descent) / 2;
    Ascent := Ascent + Extra;
    Descent := Descent + Extra;
    for K := From to Till - 1 do
    begin
      Drop := FTokens[K].Run.Baseline;
      if FTokens[K].Run.Kind = rkPicture then
      begin
        Ascent := Max(Ascent, FTokens[K].Run.Height - Drop);
        Descent := Max(Descent, Drop);
      end
      else if FTokens[K].Run.Kind = rkText then
      begin
        Ascent := Max(Ascent, FTokens[K].Run.Ascent - Drop);
        Descent := Max(Descent, FTokens[K].Run.Descent + Drop);
        if FTokens[K].Run.Ruby <> '' then
          Ascent := Max(Ascent, FTokens[K].Run.Ascent + FTokens[K].Run.Style.Size * 0.45);
      end;
    end;
    { Where it stands }
    Align := Style.Align;
    Spare := Room - Used;
    At := X + Indent;
    if Spare < 0 then
      Spare := 0;
    if not FIsMeasuring then
      if Align = caCenter then
        At := At + Spare / 2
      else if Align = caRight then
        At := At + Spare;
    Spaces := 0;
    if (Align = caJustify) and not EndsPart and not FIsMeasuring then
    begin
      for K := From to Till - 1 do
        if FTokens[K].IsSpace and (FTokens[K].Run.Width > 0) then
          Inc(Spaces);
      if Spaces > 0 then
        for K := From to Till - 1 do
          if FTokens[K].IsSpace and (FTokens[K].Run.Width > 0) then
            FTokens[K].Run.Width := FTokens[K].Run.Width + Spare / Spaces;
    end;
    Line := FFlow.LineCount;
    if Line = Length(FFlow.Lines) then
      SetLength(FFlow.Lines, Line * 2 + 32);
    FFlow.Lines[Line] := Default(TEpubLine);
    Inc(FFlow.LineCount);
    Runs := nil;
    SetLength(Runs, Till - From + 1);
    I := 0;
    if IsFirst and (FSign <> '') then
    begin
      Sign := Default(TEpubRun);
      Sign.Text := FSign;
      Sign.Style := LettersOf(FSignStyle);
      Sign.Color := FSignStyle.Color;
      Sign.Width := FMetrics.Measure(FSign, Sign.Style);
      Sign.IsSign := True;
      Sign.Block := -1;
      Sign.X := X - Sign.Width - Style.Size * 0.4;
      Sign.Baseline := FY + Ascent;
      Runs[0] := Sign;
      I := 1;
      FSign := '';
    end;
    for K := From to Till - 1 do
    begin
      FTokens[K].Run.X := At;
      At := At + FTokens[K].Run.Width;
      { Now the real place }
      FTokens[K].Run.Baseline := FY + Ascent + FTokens[K].Run.Baseline;
      { Words that look the same are drawn together, but not over wide spaces. }
      if (I > 0) and (Spaces = 0) and CanJoin(Runs[I - 1], FTokens[K].Run) then
      begin
        Runs[I - 1].Text := Runs[I - 1].Text + FTokens[K].Run.Text;
        Runs[I - 1].Size := Runs[I - 1].Size + FTokens[K].Run.Size;
        Runs[I - 1].Width := Runs[I - 1].Width + FTokens[K].Run.Width;
        Continue;
      end;
      Runs[I] := FTokens[K].Run;
      if Runs[I].Ruby <> '' then
      begin
        Letters.Font := Runs[I].Style.Font;
        Letters.Bold := Runs[I].Style.Bold;
        Letters.Italic := Runs[I].Style.Italic;
        Letters.Size := Runs[I].Style.Size / 2;
        Runs[I].Height := FMetrics.Measure(Runs[I].Ruby, Letters);
        Letters := LettersOf(Style);
      end;
      Inc(I);
    end;
    SetLength(Runs, I);
    FFlow.Lines[Line].Runs := Runs;
    FFlow.Lines[Line].Top := FY;
    FFlow.Lines[Line].Height := Ascent + Descent;
    FFlow.Lines[Line].Baseline := FY + Ascent;
    FFlow.Lines[Line].X := X + Indent;
    if (Align in [caCenter, caRight]) and not FIsMeasuring then
      FFlow.Lines[Line].X := X + Indent + Spare / (1 + Ord(Align = caCenter));
    FFlow.Lines[Line].Room := Room;
    FFlow.Lines[Line].Block := Block;
    FFlow.Lines[Line].BreaksBefore := FNextBreaks;
    FNextBreaks := False;
    if Till > From then
    begin
      FFlow.Lines[Line].First := FTokens[From].Run.First;
      FFlow.Lines[Line].Till := FTokens[Till - 1].Run.First + FTokens[Till - 1].Run.Size;
      { The caret does not stand behind a break, but in the next line. }
      if FTokens[Till - 1].IsForced then
        Dec(FFlow.Lines[Line].Till, FTokens[Till - 1].Run.Size);
    end
    else if From > 0 then
    begin
      FFlow.Lines[Line].First := FTokens[From - 1].Run.First + FTokens[From - 1].Run.Size;
      FFlow.Lines[Line].Till := FFlow.Lines[Line].First;
    end;
    FY := FY + Ascent + Descent;
    FMost := Max(FMost, X + Used);
    From := Till;
    Indent := 0;
    IsFirst := False;
    { A break at the end of a block makes no line in browsers. One is shown while it is edited,
      so that the caret has a place. }
    if (From >= FTokenCount) and not NeedsMore then Break;
    if From >= FTokenCount then
      NeedsMore := False;
  until False;
  FTokenCount := 0;
  FLastSpace := True;
end;

function HasBlocks(Node: TEpubNode): Boolean;
var
  I: Integer;
begin
  Result := (Node.Kind = nkElement) and IsBlockLevel(Node.Local);
  if (Node.Kind = nkElement) and not IsOpaque(Node.Local) then
    for I := 0 to High(Node.Items) do
      if not Result then
        Result := HasBlocks(Node.Items[I]);
end;

procedure TEpubLayout.PlaceContent(Node: TEpubNode; const Style: TCssStyle; X, Room: Double);
var
  I, Number: Integer;
  HasText: Boolean;

  { Text that stands beside blocks, and is not in one }
  procedure EndText;
  var
    J: Integer;
  begin
    HasText := False;
    for J := 0 to FTokenCount - 1 do
      if not FTokens[J].IsSpace then
        HasText := True;
    if HasText then
    begin
      EndMargin;
      Fill(Style, X, Room, -1);
    end;
    FTokenCount := 0;
    FLastSpace := True;
  end;

begin
  FTokenCount := 0;
  FLastSpace := True;
  FRubyFrom := -1;
  FOffset := 0;
  FBlock := BlockOf(Node);
  if FBlock >= 0 then
  begin
    Collect(Node, Style, Room, '');
    if (TypingText <> '') and not FHasTyped and (FBlock = TypingBlock) then
    begin
      FHasTyped := True;
      CollectText(TypingText, 0, Style, '');
    end;
    EndMargin;
    Fill(Style, X, Room, BlockOf(Node));
    Exit;
  end;
  Number := StrToIntDef(Node.Attribute('start'), 1);
  for I := 0 to High(Node.Items) do
    if not HasBlocks(Node.Items[I]) then
    begin
      FBlock := -1;
      CollectItem(Node.Items[I], Style, Room, '');
    end
    else
    begin
      EndText;
      if Node.Items[I].Local = 'li' then
      begin
        Number := StrToIntDef(Node.Items[I].Attribute('value'), Number);
        { It is shown by the first line inside. }
        FSign := '#' + IntToStr(Number);
        Inc(Number);
      end;
      PlaceBlock(Node.Items[I], Style, X, Room);
    end;
  EndText;
end;

procedure TEpubLayout.PlaceBlock(Node: TEpubNode; const Parent: TCssStyle; X, Room: Double);
var
  Style: TCssStyle;
  Left, Right, Wide, Inner, Top, OldMost, Edges: Double;
  Box, I: Integer;
  HasBox, IsItem: Boolean;

  function Side(const Value: TCssLength): Double;
  begin
    Result := 0;
    if not (FIsMeasuring and Value.IsPart) then
      Result := Value.Of_(Room);
  end;

begin
  Style := FRules.StyleOf(Node, Parent, FBase);
  if Style.Display = cdNone then
  begin
    FSign := '';
    Exit;
  end;
  if Style.Display = cdInline then
    Style.Display := cdBlock;
  IsItem := (Copy(FSign, 1, 1) = '#') and (Node.Local = 'li');
  if IsItem then
  begin
    FSign := CountSign(StrToInt(Copy(FSign, 2, 10)), Style.ListKind);
    if Style.Display <> cdItem then
      FSign := '';
    FSignStyle := Style;
  end;
  Left := Side(Style.Margin[3]);
  Right := Side(Style.Margin[1]);
  Edges := Side(Style.Padding[1]) + Side(Style.Padding[3]) + Style.Border[1].Width +
    Style.Border[3].Width;
  if Style.BreaksBefore and not FIsMeasuring then
    FNextBreaks := FFlow.LineCount > 0;
  if Node.Local = 'table' then
  begin
    Space(Side(Style.Margin[0]));
    EndMargin;
    AddAnchor(Node);
    IsItem := Style.IsAuto[1] and Style.IsAuto[3] or SameText(Node.Attribute('align'), 'center');
    { It says where the table goes, and not its text. }
    if Node.Has('align') then
      Style.Align := Parent.Align;
    PlaceTable(Node, Style, X + Left, Max(20, Room - Left - Right), IsItem);
    Space(Side(Style.Margin[2]));
    Exit;
  end;
  Wide := Max(20, Room - Left - Right);
  if not FIsMeasuring or not Style.Width.IsPart then
  begin
    Inner := Wide;
    if Style.Width.IsSet then
      Inner := Side(Style.Width) + Edges;
    if Style.MaxWidth.IsSet and not (FIsMeasuring and Style.MaxWidth.IsPart) then
      Inner := Min(Inner, Side(Style.MaxWidth) + Edges);
    if Inner < Wide then
    begin
      if Style.IsAuto[1] and Style.IsAuto[3] and not FIsMeasuring then
        Left := Left + (Wide - Inner) / 2
      else if Style.IsAuto[3] and not FIsMeasuring then
        Left := Left + Wide - Inner;
      Wide := Max(20, Inner);
    end;
  end;
  Space(Side(Style.Margin[0]));
  HasBox := Style.HasBack;
  for I := 0 to 3 do
    HasBox := HasBox or (Style.Border[I].Width > 0);
  Box := -1;
  if HasBox or (Side(Style.Padding[0]) > 0) then
    EndMargin;
  AddAnchor(Node);
  Top := FY;
  if HasBox and not Style.IsHidden then
  begin
    Box := AddBox;
    FFlow.Boxes[Box].X := X + Left;
    FFlow.Boxes[Box].W := Wide;
    FFlow.Boxes[Box].HasFill := Style.HasBack;
    FFlow.Boxes[Box].Fill := Style.Back;
    for I := 0 to 3 do
      FFlow.Boxes[Box].Border[I] := Style.Border[I];
  end;
  FY := FY + Style.Border[0].Width + Side(Style.Padding[0]);
  OldMost := FMost;
  FMost := 0;
  Inner := Max(16, Wide - Edges);
  if (Node.Local <> 'hr') and (Node.Local <> 'col') then
    PlaceContent(Node, Style, X + Left + Style.Border[3].Width + Side(Style.Padding[3]), Inner);
  FMost := Max(OldMost, FMost + Right + Side(Style.Padding[1]) + Style.Border[1].Width);
  if FIsMeasuring then
    FWidest := Max(FWidest, FWidest + Edges);
  if IsItem then
    FSign := '';
  if HasBox or (Side(Style.Padding[2]) > 0) then
    EndMargin;
  FY := FY + Side(Style.Padding[2]) + Style.Border[2].Width;
  if Style.Height.IsSet and not Style.Height.IsPart then
    FY := Max(FY, Top + Style.Height.Value);
  if Box >= 0 then
  begin
    FFlow.Boxes[Box].Y := Top;
    FFlow.Boxes[Box].H := FY - Top;
  end;
  Space(Side(Style.Margin[2]));
  if Style.BreaksAfter and not FIsMeasuring then
    FNextBreaks := True;
end;

procedure TEpubLayout.PlaceTable(Node: TEpubNode; const Style: TCssStyle; X, Room: Double;
  IsCentered: Boolean);
type
  TCell = record
    Node: TEpubNode;
    Style: TCssStyle;
    Row, Column, Rows, Columns: Integer;
    Least, Most, Height: Double;
    Line, LineEnd, Box, BoxEnd: Integer;
  end;
  TRow = record
    Style: TCssStyle;
    Top, Height: Double;
  end;
var
  Cells: array of TCell;
  Rows: array of TRow;
  Least, Most, Wide, Lefts: array of Double;
  { How many more rows a column is taken for }
  Taken: array of Integer;
  Columns, I, K, R, OldLines, OldBoxes, Box: Integer;
  Gap, Sum, SumLeast, Avail, Width, Y, Need, CellX, OldMost, OldWidest, Top: Double;
  IsNested, IsWide: Boolean;
  Captions: TEpubNodes;

  function Edges(const Style: TCssStyle; A, B: TCssSide): Double;
  begin
    Result := Style.Border[A].Width + Style.Border[B].Width;
    if not Style.Padding[A].IsPart then
      Result := Result + Style.Padding[A].Value;
    if not Style.Padding[B].IsPart then
      Result := Result + Style.Padding[B].Value;
  end;

  procedure AddRow(Item: TEpubNode; const Parent: TCssStyle);
  var
    J, C, N, M: Integer;
    Cell: TCell;
  begin
    N := Length(Rows);
    SetLength(Rows, N + 1);
    Rows[N].Style := FRules.StyleOf(Item, Parent, FBase);
    for J := 0 to High(Taken) do
      Taken[J] := Max(0, Taken[J] - 1);
    if Rows[N].Style.Display = cdNone then
    begin
      SetLength(Rows, N);
      Exit;
    end;
    C := 0;
    for J := 0 to High(Item.Items) do
    begin
      if (Item.Items[J].Local <> 'td') and (Item.Items[J].Local <> 'th') then Continue;
      Cell := Default(TCell);
      Cell.Node := Item.Items[J];
      Cell.Style := FRules.StyleOf(Cell.Node, Rows[N].Style, FBase);
      if Cell.Style.Display = cdNone then Continue;
      while (C < Length(Taken)) and (Taken[C] > 0) do
        Inc(C);
      Cell.Row := N;
      Cell.Column := C;
      Cell.Columns := EnsureRange(StrToIntDef(Cell.Node.Attribute('colspan'), 1), 1, 200);
      Cell.Rows := EnsureRange(StrToIntDef(Cell.Node.Attribute('rowspan'), 1), 1, 1000);
      if C + Cell.Columns > Length(Taken) then
        SetLength(Taken, C + Cell.Columns);
      for M := C to C + Cell.Columns - 1 do
        Taken[M] := Cell.Rows;
      Inc(C, Cell.Columns);
      SetLength(Cells, Length(Cells) + 1);
      Cells[High(Cells)] := Cell;
    end;
  end;

  procedure AddRows(Item: TEpubNode; const Parent: TCssStyle);
  var
    J: Integer;
  begin
    for J := 0 to High(Item.Items) do
      if Item.Items[J].Local = 'tr' then
        AddRow(Item.Items[J], Parent)
      else if (Item.Items[J].Local = 'tbody') or (Item.Items[J].Local = 'thead') or
        (Item.Items[J].Local = 'tfoot') then
        AddRows(Item.Items[J], FRules.StyleOf(Item.Items[J], Parent, FBase))
      else if Item.Items[J].Local = 'caption' then
      begin
        SetLength(Captions, Length(Captions) + 1);
        Captions[High(Captions)] := Item.Items[J];
      end;
  end;

  { Gives columns at least so much together }
  procedure Widen(var Values: array of Double; Column, Count: Integer; Need: Double);
  var
    J: Integer;
    Have: Double;
  begin
    Have := Gap * (Count - 1);
    for J := Column to Column + Count - 1 do
      Have := Have + Values[J];
    if Need > Have then
      for J := Column to Column + Count - 1 do
        Values[J] := Values[J] + (Need - Have) / Count;
  end;

  procedure MakeBox(const Look: TCssStyle; X, Y, W, H: Double; HasBorder: Boolean);
  var
    J: Integer;
  begin
    Box := -1;
    if not Look.HasBack and (not HasBorder or (Look.Border[0].Width + Look.Border[1].Width +
      Look.Border[2].Width + Look.Border[3].Width = 0)) then Exit;
    Box := AddBox;
    FFlow.Boxes[Box].X := X;
    FFlow.Boxes[Box].Y := Y;
    FFlow.Boxes[Box].W := W;
    FFlow.Boxes[Box].H := H;
    FFlow.Boxes[Box].HasFill := Look.HasBack;
    FFlow.Boxes[Box].Fill := Look.Back;
    if HasBorder then
      for J := 0 to 3 do
        FFlow.Boxes[Box].Border[J] := Look.Border[J];
  end;

begin
  Cells := nil;
  Rows := nil;
  Taken := nil;
  Captions := nil;
  AddRows(Node, Style);
  for I := 0 to High(Captions) do
    PlaceBlock(Captions[I], Style, X, Room);
  EndMargin;
  Columns := Length(Taken);
  if Columns = 0 then Exit;
  Gap := 2;
  if Node.Has('cellspacing') then
    Gap := StrToIntDef(Node.Attribute('cellspacing'), 2);
  if Style.CollapsesBorders then
    Gap := 0;
  { How wide the cells want to be }
  SetLength(Least, Columns);
  SetLength(Most, Columns);
  IsNested := FIsMeasuring;
  OldMost := FMost;
  OldWidest := FWidest;
  OldLines := FFlow.LineCount;
  OldBoxes := FFlow.BoxCount;
  Top := FY;
  FIsMeasuring := True;
  for I := 0 to High(Cells) do
  begin
    FMost := 0;
    FWidest := 0;
    PlaceContent(Cells[I].Node, Cells[I].Style, 0, 1E6);
    FFlow.LineCount := OldLines;
    FFlow.BoxCount := OldBoxes;
    FMargin := 0;
    FY := Top;
    Cells[I].Least := FWidest + Edges(Cells[I].Style, 1, 3) + 0.5;
    Cells[I].Most := Max(FMost, FWidest) + Edges(Cells[I].Style, 1, 3) + 0.5;
    if Cells[I].Style.Width.IsSet then
      if not Cells[I].Style.Width.IsPart then
        Cells[I].Most := Max(Cells[I].Least, Cells[I].Style.Width.Value + Edges(Cells[I].Style,
          1, 3))
      else if not IsNested and (Style.Width.IsSet or (Cells[I].Style.Width.Value < 1)) then
        Cells[I].Most := Max(Cells[I].Least, Cells[I].Style.Width.Of_(Room));
  end;
  FIsMeasuring := IsNested;
  FMost := OldMost;
  FWidest := OldWidest;
  for K := 0 to 1 do
    for I := 0 to High(Cells) do
      if (Cells[I].Columns = 1) = (K = 0) then
      begin
        Widen(Least, Cells[I].Column, Cells[I].Columns, Cells[I].Least);
        Widen(Most, Cells[I].Column, Cells[I].Columns, Cells[I].Most);
      end;
  Sum := 0;
  SumLeast := 0;
  for I := 0 to Columns - 1 do
  begin
    Most[I] := Max(Most[I], Least[I]);
    Sum := Sum + Most[I];
    SumLeast := SumLeast + Least[I];
  end;
  if IsNested then
  begin
    Need := Edges(Style, 1, 3) + Gap * (Columns + 1);
    FMost := Max(FMost, X + Sum + Need);
    FWidest := Max(FWidest, SumLeast + Need);
    Exit;
  end;
  IsWide := Style.Width.IsSet;
  Avail := Room;
  if IsWide then
    Avail := Min(Room, Style.Width.Of_(Room));
  Avail := Avail - Edges(Style, 1, 3) - Gap * (Columns + 1);
  SetLength(Wide, Columns);
  for I := 0 to Columns - 1 do
    if Sum <= Avail then
    begin
      Wide[I] := Most[I];
      if IsWide and (Sum > 0) then
        Wide[I] := Most[I] * Avail / Sum;
    end
    else if SumLeast < Avail then
      Wide[I] := Least[I] + (Most[I] - Least[I]) * (Avail - SumLeast) / (Sum - SumLeast)
    else
      { Words are cut then. }
      Wide[I] := Max(8, Least[I] * Avail / Max(1, SumLeast));
  Width := Edges(Style, 1, 3) + Gap * (Columns + 1);
  for I := 0 to Columns - 1 do
    Width := Width + Wide[I];
  if IsCentered and (Width < Room) then
    X := X + (Room - Width) / 2;
  SetLength(Lefts, Columns);
  Y := X + Style.Border[3].Width + Gap;
  if not Style.Padding[3].IsPart then
    Y := Y + Style.Padding[3].Value;
  for I := 0 to Columns - 1 do
  begin
    Lefts[I] := Y;
    Y := Y + Wide[I] + Gap;
  end;
  { Boxes of the table and its rows go behind those of the cells. }
  OldBoxes := FFlow.BoxCount;
  for I := 0 to Length(Rows) do
    AddBox;
  Y := Top + Style.Border[0].Width + Gap;
  if not Style.Padding[0].IsPart then
    Y := Y + Style.Padding[0].Value;
  { First all cells as if they began at the top of their row }
  K := 0;
  for R := 0 to High(Rows) do
  begin
    Rows[R].Top := Y;
    Rows[R].Height := 0;
    if Rows[R].Style.Height.IsSet and not Rows[R].Style.Height.IsPart then
      Rows[R].Height := Rows[R].Style.Height.Value;
    while (K <= High(Cells)) and (Cells[K].Row = R) do
    begin
      FY := Y;
      FMargin := 0;
      Need := Gap * (Cells[K].Columns - 1);
      for I := Cells[K].Column to Cells[K].Column + Cells[K].Columns - 1 do
        Need := Need + Wide[I];
      CellX := Lefts[Cells[K].Column];
      Cells[K].Box := FFlow.BoxCount;
      MakeBox(Cells[K].Style, CellX, Y, Need, 0, True);
      if (Box >= 0) and Style.CollapsesBorders then
        FFlow.Boxes[Box].W := Need + Cells[K].Style.Border[1].Width;
      if Box < 0 then
        Cells[K].Box := -1;
      Cells[K].Line := FFlow.LineCount;
      I := FFlow.BoxCount;
      FY := Y + Cells[K].Style.Border[0].Width + Cells[K].Style.Padding[0].Of_(Need);
      PlaceContent(Cells[K].Node, Cells[K].Style, CellX + Cells[K].Style.Border[3].Width +
        Cells[K].Style.Padding[3].Of_(Need), Max(8, Need - Cells[K].Style.Border[1].Width -
        Cells[K].Style.Border[3].Width - Cells[K].Style.Padding[1].Of_(Need) -
        Cells[K].Style.Padding[3].Of_(Need)));
      EndMargin;
      Cells[K].LineEnd := FFlow.LineCount;
      Cells[K].BoxEnd := FFlow.BoxCount;
      Cells[K].Rows := Min(Cells[K].Rows, Length(Rows) - R);
      Cells[K].Height := FY - Y + Cells[K].Style.Border[2].Width +
        Cells[K].Style.Padding[2].Of_(Need);
      { Where the boxes inside begin }
      if Cells[K].Box < 0 then
        Cells[K].Box := -1 - I;
      if Cells[K].Style.Height.IsSet and not Cells[K].Style.Height.IsPart then
        Cells[K].Height := Max(Cells[K].Height, Cells[K].Style.Height.Value);
      if Cells[K].Rows = 1 then
        Rows[R].Height := Max(Rows[R].Height, Cells[K].Height);
      Inc(K);
    end;
    { Cells over several rows that end with this one }
    for I := 0 to K - 1 do
      if (Cells[I].Rows > 1) and (Cells[I].Row + Cells[I].Rows - 1 = R) then
        Rows[R].Height := Max(Rows[R].Height, Cells[I].Height - (Y - Rows[Cells[I].Row].Top));
    Y := Y + Rows[R].Height + Gap;
  end;
  { Then to where they belong }
  for K := 0 to High(Cells) do
  begin
    R := Cells[K].Row + Cells[K].Rows - 1;
    Need := Rows[R].Top + Rows[R].Height - Rows[Cells[K].Row].Top;
    if Cells[K].Box >= 0 then
    begin
      FFlow.Boxes[Cells[K].Box].H := Need;
      if Style.CollapsesBorders then
        FFlow.Boxes[Cells[K].Box].H := Need + Cells[K].Style.Border[2].Width;
      I := Cells[K].Box + 1;
    end
    else
      I := -1 - Cells[K].Box;
    Sum := Need - Cells[K].Height;
    if Cells[K].Style.VerticalAlign = 'middle' then
      Sum := Sum / 2
    else if Cells[K].Style.VerticalAlign <> 'bottom' then
      Sum := 0;
    if Sum > 0 then
      Shift(Cells[K].Line, Cells[K].LineEnd, I, Cells[K].BoxEnd, Sum);
    for I := Cells[K].Line to Cells[K].LineEnd - 1 do
      if Cells[K].Rows = 1 then
      begin
        FFlow.Lines[I].KeepTop := Rows[R].Top;
        FFlow.Lines[I].KeepBottom := Rows[R].Top + Rows[R].Height;
      end;
  end;
  FY := Y + Style.Border[2].Width;
  if not Style.Padding[2].IsPart then
    FY := FY + Style.Padding[2].Value;
  FMargin := 0;
  K := FFlow.BoxCount;
  MakeBox(Style, X, Top, Width, FY - Top, True);
  if Box >= 0 then
    FFlow.Boxes[OldBoxes] := FFlow.Boxes[Box];
  FFlow.BoxCount := K;
  for R := 0 to High(Rows) do
  begin
    MakeBox(Rows[R].Style, Lefts[0], Rows[R].Top, Width - Edges(Style, 1, 3) - Gap * 2,
      Rows[R].Height, Style.CollapsesBorders);
    if Box >= 0 then
      FFlow.Boxes[OldBoxes + 1 + R] := FFlow.Boxes[Box];
    FFlow.BoxCount := K;
  end;
end;

function TEpubLayout.Place(Chapter: Integer; Width: Double; const Prefs: TEpubPrefs;
  MaxPicture: Double): TEpubFlow;
var
  Body: TEpubNode;
  Style, Root: TCssStyle;
  I: Integer;
begin
  Result := TEpubFlow.Create;
  try
    FFlow := Result;
    FPrefs := Prefs;
    FMaxPicture := MaxPicture;
    FBase := 16 * Prefs.FontScale;
    FChapter := FBook.Tree(Chapter);
    FPath := FBook.Chapters[Chapter].Path;
    FY := Prefs.Above;
    FMargin := 0;
    FSign := '';
    FNextBreaks := False;
    FIsMeasuring := False;
    FBlock := -1;
    FHasTyped := False;
    Result.Width := Width;
    if FChapter.Root = nil then Exit;
    for I := 0 to High(FChapter.Blocks) do
      FChapter.Blocks[I].Node.Tag := I + 1;
    ReadRules(FChapter.Root);
    Body := FChapter.Root.Find('body');
    if Body = nil then
      Body := FChapter.Root;
    Root := RootStyle(FBase);
    if FBook.IsVertical then
      Root.Align := caStart;
    { The page itself has what is around the text. The rest of the body counts. }
    Style := Root;
    if Body.Parent <> nil then
      Style := FRules.StyleOf(Body.Parent, Root, FBase);
    Style := FRules.StyleOf(Body, Style, FBase);
    if BlockOf(Body) < 0 then
      PlaceContent(Body, Style, Prefs.Side, Max(40, Width - 2 * Prefs.Side));
    EndMargin;
    Result.Height := FY + Prefs.Above;
  except
    Result.Free;
    raise;
  end;
end;

end.
