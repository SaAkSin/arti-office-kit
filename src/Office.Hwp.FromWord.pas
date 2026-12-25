{ A Word document as a Hangul one, from packages/docx2hwp. The text, the looks, tables, pictures,
  notes, lists, links, headers and columns come over. What Hangul has no place for is named in a
  list, so that the user can be asked first. }
unit Office.Hwp.FromWord;

{$mode delphi}{$H+}

interface

uses
  Classes, Office.Hwp.Document, Office.Word.Document;

{ The document belongs to the caller. Losses gets what does not come over as it is, in the words
  of the user and one for a line. }
function WordToHwp(Word: TWordDocument; Losses: TStrings): THwpDocument;

implementation

uses
  SysUtils, Math, Office.Drawio.Xml, Office.Word.Types, Office.Word.Styles,
  Office.Word.Numbering, Office.Word.Package, Office.Word.Content, Office.Word.Tables,
  Office.Hwp.Types, Office.Hwp.Binary, Office.Hwp.Blank, Office.Hwp.Edit;

type
  { In the order of the list }
  TLoss = (lsComment, lsRevision, lsEquation, lsChart, lsShape, lsTextBox, lsObject, lsHidden,
    lsPicture, lsNote, lsPageBorder, lsLineNumbers, lsProtection, lsLink, lsSection, lsColumns,
    lsHeaderVariant, lsFloating, lsNoteTable, lsTableLayout, lsNumbering, lsTabStop, lsToc,
    lsField, lsTextEffect, lsDirection);
  TPlaceKind = (plBody, plCell, plHeader, plNote);

  TConverter = class
  private
    FWord: TWordDocument;
    FHwp: THwpDocument;
    FLosses: set of TLoss;
    { Lists of Word with the number that they have here }
    FNumberings: TStringList;
    { Of what has no lines and no ground }
    FNoFrame: Integer;
    { The footnotes and endnotes until now }
    FNotes: array[Boolean] of Integer;
    { The number that the text of a note may begin with }
    FNoteMark: string;
    { The paragraph that the blank document has, until something is put into it }
    FFirst: THwpPara;
    FStory: TWordStory;
    procedure Lose(Loss: TLoss);
    function PageOf(const Section: TWordSection): THwpPageDef;
    function ColumnsOf(const Section: TWordSection; Def: THwpColumnDef): THwpColumnDef;
    procedure CheckDocument;
    procedure CheckSections;
    { Of the paragraph with this look }
    function TabsOf(const Look: TWordParaLook): Integer;
    function NumberingOf(List: TWordList): Integer;
    procedure SetList(const Para: TWordParaResult; Index: Integer; var Look: THwpParaLook);
    function ParaLookOf(Index: Integer): Integer;
    function LookOf(const Run: TWordRunLook): Integer;
    function BorderOf(const Border: TWordBorder): THwpBorder;
    procedure AddLetters(Target: THwpPara; const Text: string; Look: Integer);
    procedure AddDrawing(Target: THwpPara; Item: TXmlNode; Look, Room: Integer);
    procedure AddNote(Target: THwpPara; Item: TXmlNode; Look: Integer; Kind: TPlaceKind);
    function LinkOf(const Content: TWordContent; const Piece: TWordPiece): string;
    procedure Fill(Target: THwpPara; Index: Integer; Kind: TPlaceKind; Room: Integer;
      List: THwpList);
    function NewPara(List: THwpList; Style, ParaLook, Look: Integer): THwpPara;
    procedure AddPara(List: THwpList; Index: Integer; Kind: TPlaceKind; Room: Integer);
    procedure AddTable(List: THwpList; Source: TWordTable; Kind: TPlaceKind; Room, Below: Integer);
    procedure CellTexts(List: THwpList; Source: TWordTable; Kind: TPlaceKind; Room: Integer);
    procedure AddBlocks(List: THwpList; const Items: TWordBlocks; Kind: TPlaceKind; Room: Integer);
    procedure AddHeaders(const Section: TWordSection);
    procedure StartSection(Index: Integer; Para: THwpPara);
  public
    constructor Create(AWord: TWordDocument);
    destructor Destroy; override;
    function Run(ALosses: TStrings): THwpDocument;
  end;

const
  LossTexts: array[TLoss] of string = ('메모', '변경 기록', '수식의 모양(글자는 남습니다)', '차트', '도형', '글상자',
    '기타 개체', '숨긴 글자', '읽을 수 없는 그림', '머리말이나 각주 안의 각주·미주', '쪽 테두리', '줄 번호',
    '편집 제한·읽기 전용 권장', '문서 안으로 가는 하이퍼링크(글로만 남음)', '구역마다 다른 용지와 머리말(첫 구역의 것으로)',
    '폭이 다른 단', '첫 쪽 머리말·꼬리말', '그림의 위치·효과(글자처럼 놓임)', '각주 안의 표(글로 풀림)', '표 배치·테두리 모양',
    '번호 모양', '탭 설정', '목차(글로 남음)', '필드(결과 글로 남음)', '글자 효과', '세로 쓰기');
  { What a slot of Hangul has when Word names no font for it }
  DefaultFace = '함초롬바탕';
  { These have no Hangul. }
  LatinFaces = '|calibri|calibri light|cambria|aptos|arial|times new roman|verdana|tahoma|' +
    'georgia|segoe ui|helvetica|courier new|consolas|garamond|trebuchet ms|century gothic|' +
    'book antiqua|liberation sans|liberation serif|liberation mono|';
  DefaultBullet = '●';
  { Numbers that look the same in both }
  NumberNames: array[0..16] of string = ('decimal', 'decimalEnclosedCircle', 'upperRoman',
    'lowerRoman', 'upperLetter', 'lowerLetter', 'ganada', 'chosung', 'koreanDigital',
    'koreanCounting', 'koreanDigital2', 'ideographDigital', 'chineseCounting',
    'japaneseCounting', 'taiwaneseCounting', 'ideographTraditional', 'ideographZodiac');
  NumberKinds: array[0..16] of Integer = (0, 1, 2, 3, 4, 5, 8, 10, 12, 12, 12, 13, 13, 13, 13,
    15, 16);
  { Of a cell above and below its text. Hangul leaves no gap below the last line. }
  CellGap = 283;
  { Below a table, at least and at most }
  TableGap = 283;
  MostTableGap = 2400;
  { From twips to 1/7200 of an inch, and to the lengths of paragraphs }
  Units = 5;
  ParaUnits = 10;

constructor TConverter.Create(AWord: TWordDocument);
begin
  inherited Create;
  FWord := AWord;
  FNumberings := TStringList.Create;
end;

destructor TConverter.Destroy;
begin
  FNumberings.Free;
  inherited Destroy;
end;

procedure TConverter.Lose(Loss: TLoss);
begin
  Include(FLosses, Loss);
end;

{ Six hex digits as the color of a file }
function ColorOf(const Text: string; Default: THwpColor): THwpColor;
var
  Value: Integer;
begin
  Result := Default;
  if IsHexColor(Text) and TryStrToInt('$' + Text, Value) then
    Result := (Value and $FF) shl 16 or (Value and $FF00) or (Value shr 16 and $FF);
end;

function HighlightOf(const Name: string): THwpColor;
const
  Names: array[0..15] of string = ('yellow', 'green', 'cyan', 'magenta', 'blue', 'red',
    'darkBlue', 'darkCyan', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray',
    'lightGray', 'black', 'white');
  Colors: array[0..15] of string = ('FFFF00', '00FF00', '00FFFF', 'FF00FF', '0000FF', 'FF0000',
    '000080', '008080', '008000', '800080', '800000', '808000', '808080', 'C0C0C0', '000000',
    'FFFFFF');
var
  I: Integer;
begin
  Result := NoHwpColor;
  for I := 0 to High(Names) do
    if SameText(Names[I], Name) then
      Exit(ColorOf(Colors[I], NoHwpColor));
end;

{ The page }

function TConverter.PageOf(const Section: TWordSection): THwpPageDef;
var
  Head, Foot: Integer;
begin
  Result := Default(THwpPageDef);
  { The file has the paper upright, and says that it lies. }
  Result.Width := Min(Section.Width, Section.Height) * Units;
  Result.Height := Max(Section.Width, Section.Height) * Units;
  Result.Attr := Ord(Section.Width > Section.Height);
  Result.Left := Section.Left * Units;
  Result.Right := Section.Right * Units;
  { The upper margin of Word ends at the text. That of Hangul ends at the header, which has a
    room of its own. }
  Head := EnsureRange(Section.Header, 0, Section.Top);
  Foot := EnsureRange(Section.Footer, 0, Section.Bottom);
  Result.Top := Head * Units;
  Result.Header := (Section.Top - Head) * Units;
  Result.Bottom := Foot * Units;
  Result.Footer := (Section.Bottom - Foot) * Units;
end;

function TConverter.ColumnsOf(const Section: TWordSection; Def: THwpColumnDef): THwpColumnDef;
var
  I: Integer;
begin
  Result := Def;
  Result.Count := Max(1, Length(Section.Columns));
  Result.Kind := 0;
  Result.SameWidth := True;
  Result.Gap := 0;
  if Section.Spaces <> nil then
    Result.Gap := Section.Spaces[0] * Units;
  for I := 1 to High(Section.Columns) do
    if Abs(Section.Columns[I] - Section.Columns[0]) > 20 then
      Lose(lsColumns);
  Result.Widths := nil;
  Result.Gaps := nil;
  Result.LineKind := Ord(Section.ColumnLine);
  Result.LineWidth := 1;
  Result.Pack;
  Result.Touched := True;
end;

procedure TConverter.CheckSections;
var
  Sections: TWordSections;
  Direction: string;
  I: Integer;

  function Differs(const A, B: TWordSection): Boolean;
  begin
    Result := (A.Width <> B.Width) or (A.Height <> B.Height) or (A.Left <> B.Left) or
      (A.Right <> B.Right) or (A.Top <> B.Top) or (A.Bottom <> B.Bottom) or
      (A.Headers[whDefault] <> B.Headers[whDefault]) or
      (A.Footers[whDefault] <> B.Footers[whDefault]) or (B.PageStart >= 0);
  end;

begin
  Sections := FWord.Sections;
  for I := 0 to High(Sections) do
  begin
    if (I > 0) and Differs(Sections[0], Sections[I]) then
      Lose(lsSection);
    if Sections[I].TitlePage and ((Sections[I].Headers[whFirst] <> '') or
      (Sections[I].Footers[whFirst] <> '')) then
      Lose(lsHeaderVariant);
    if ChildOf(Sections[I].Node, 'w:pgBorders') <> nil then
      Lose(lsPageBorder);
    if ChildOf(Sections[I].Node, 'w:lnNumType') <> nil then
      Lose(lsLineNumbers);
    Direction := ValOf(Sections[I].Node, 'w:textDirection');
    if (Direction <> '') and (Direction <> 'lrTb') then
      Lose(lsDirection);
  end;
end;

procedure TConverter.CheckDocument;
var
  Root: TXmlNode;
begin
  Root := FWord.Package.Root(FWord.Package.RelatedPart(FWord.Package.MainName, 'comments'));
  if (Root <> nil) and (Root.Child('w:comment') <> nil) then
    Lose(lsComment);
  Root := FWord.Package.Root(FWord.Package.RelatedPart(FWord.Package.MainName, 'settings'));
  Root := ChildOf(Root, 'w:documentProtection');
  if (Root <> nil) and IsOnText(Root.Attribute('w:enforcement', '0')) then
    Lose(lsProtection);
end;

{ Looks }

function TConverter.TabsOf(const Look: TWordParaLook): Integer;
const
  Kinds: array[TWordTabKind] of Integer = (0, 2, 1, 3, 0, 0);
  Leaders: array[TWordLeader] of Integer = (0, 3, 2, 1, 1, 3);
var
  Def: THwpTabDef;
  I, J: Integer;
  Held: THwpTab;
begin
  Def := Default(THwpTabDef);
  for I := 0 to High(Look.Tabs) do
  begin
    if Look.Tabs[I].Kind = wtClear then Continue;
    if Look.Tabs[I].Kind = wtBar then
    begin
      Lose(lsTabStop);
      Continue;
    end;
    if Look.Tabs[I].Leader = wdMiddleDot then
      Lose(lsTabStop);
    SetLength(Def.Tabs, Length(Def.Tabs) + 1);
    Def.Tabs[High(Def.Tabs)].Pos := Look.Tabs[I].Pos * ParaUnits;
    Def.Tabs[High(Def.Tabs)].Kind := Kinds[Look.Tabs[I].Kind];
    Def.Tabs[High(Def.Tabs)].Leader := Leaders[Look.Tabs[I].Leader];
  end;
  for I := 1 to High(Def.Tabs) do
    for J := I downto 1 do
      if Def.Tabs[J].Pos < Def.Tabs[J - 1].Pos then
      begin
        Held := Def.Tabs[J];
        Def.Tabs[J] := Def.Tabs[J - 1];
        Def.Tabs[J - 1] := Held;
      end;
  Result := FHwp.AddTabDef(Def);
end;

function KindOfNumber(const Format: string): Integer;
var
  I: Integer;
begin
  Result := -1;
  for I := 0 to High(NumberNames) do
    if NumberNames[I] = Format then
      Exit(NumberKinds[I]);
end;

function TConverter.NumberingOf(List: TWordList): Integer;
var
  Numbering: THwpNumbering;
  Key, Text: string;
  I, Kind, Start: Integer;
  Level: TWordLevel;
begin
  { Numbers go on through lists of the same kind, unless one of them begins anew. }
  Key := List.AbstractId;
  for I := 0 to High(List.StartOver) do
    if List.StartOver[I] >= 0 then
      Key := List.AbstractId + '#' + List.Id;
  I := FNumberings.IndexOf(Key);
  if I >= 0 then
    Exit(Integer(PtrInt(FNumberings.Objects[I])));
  Numbering := DefaultHwpNumbering;
  for I := 0 to 6 do
  begin
    Level := List.Levels[I];
    Text := '^' + IntToStr(I + 1) + '.';
    Kind := 0;
    if (Level <> nil) and not Level.IsBullet and (Level.Format <> 'none') then
    begin
      Text := StringReplace(Level.Text, '%', '^', [rfReplaceAll]);
      Kind := KindOfNumber(Level.Format);
      Start := Level.Start;
      if List.StartOver[I] >= 0 then
        Start := List.StartOver[I];
      if (Kind < 0) or Level.Legal then
        Lose(lsNumbering);
      Kind := Max(0, Kind);
      Numbering.Levels[I].Start := Max(0, Start);
      if I = 0 then
        Numbering.Start := Max(0, Start);
      if Level.Suffix = wxNothing then
        Numbering.Levels[I].Distance := 0;
    end;
    Numbering.Levels[I].Text := Text;
    Numbering.Levels[I].Attr := 12 or LongWord(Kind) shl 5;
  end;
  Result := FHwp.AddNumbering(Numbering);
  FNumberings.AddObject(Key, TObject(PtrInt(Result)));
end;

procedure TConverter.SetList(const Para: TWordParaResult; Index: Integer; var Look: THwpParaLook);
var
  List: TWordList;
  Level: TWordLevel;
  Sign: string;
  Code: LongWord;
begin
  if Para.NumId = '' then Exit;
  List := FWord.Numbering.Find(Para.NumId);
  Level := FWord.Numbering.LevelOf(Para.NumId, Para.NumLevel);
  if (List = nil) or (Level = nil) or (Level.Format = 'none') then Exit;
  if Para.NumLevel > 6 then
    Lose(lsNumbering);
  if not Level.IsBullet then
  begin
    Look.SetHead(hhNumber, Min(6, Para.NumLevel), NumberingOf(List));
    Exit;
  end;
  if Level.PictureId <> '' then
    Lose(lsNumbering);
  Sign := FWord.Marker(FStory, Index).Text;
  if Sign <> '' then
  begin
    Code := CodePointAt(Sign, 1);
    Sign := Copy(Sign, 1, CharLength(Sign, 1));
    { Such a letter is in a font that Hangul may not have. }
    if (Code >= $E000) and (Code <= $F8FF) then
      Sign := '';
  end;
  if Sign = '' then
    Sign := DefaultBullet;
  Look.SetHead(hhBullet, Min(6, Para.NumLevel), FHwp.AddBullet(Sign));
end;

function TConverter.ParaLookOf(Index: Integer): Integer;
const
  Aligns: array[TWordAlign] of THwpAlign = (haLeft, haLeft, haCenter, haRight, haJustify,
    haDistribute);
  Sides: array[0..3] of TWordSide = (wsLeft, wsRight, wsTop, wsBottom);
var
  Para: TWordParaResult;
  Source: TWordParaLook;
  Look: THwpParaLook;
  Frame: THwpBorderFill;
  Mark: TWordRunResult;
  I: Integer;
  HasFrame: Boolean;

  { Paragraphs of one style can stand close together. }
  function IsClose(Other: Integer): Boolean;
  begin
    Result := (wpContextual in Source.IsOn) and (Other >= 0) and (Other < FStory.Count) and
      (FStory.CellOf(Other) = FStory.CellOf(Index)) and
      (FWord.ParaLook(FStory, Other).Style = Para.Style);
  end;

begin
  Para := FWord.ParaLook(FStory, Index);
  Source := Para.Look;
  Mark := FWord.Styles.ResolveRun(ChildOf(FStory.Content(Index).PPr, 'w:rPr'), Para,
    FWord.TablePlace(FStory.CellOf(Index)), True);
  ResolveCharIndents(Source, Mark.Look.Size * 10, FWord.Styles.NormalSize * 10);
  Look := DefaultHwpParaLook;
  Look.BorderFill := FNoFrame;
  Look.SetAlign(Aligns[Para.Align]);
  { Word moves the first line to the left, and Hangul the others to the right. }
  Look.Left := (Source.Left + Min(0, Source.First)) * ParaUnits;
  Look.Right := Source.Right * ParaUnits;
  Look.Indent := Source.First * ParaUnits;
  if not IsClose(Index - 1) then
    Look.Before := Para.SpaceBefore * ParaUnits;
  if not IsClose(Index + 1) then
    Look.After := Para.SpaceAfter * ParaUnits;
  if (Source.Line <= 0) or not (wpLine in Source.Given) then
    Look.SetSpacing(hsPercent, 160)
  else
    case Source.LineRule of
      { One line of Word is as high as 160 per cent of the letters. }
      wlAuto: Look.SetSpacing(hsPercent, Round(Source.Line / 240 * 160));
      wlExact: Look.SetSpacing(hsFixed, Source.Line * ParaUnits);
      wlAtLeast: Look.SetSpacing(hsMinimum, Source.Line * ParaUnits);
    end;
  if wpWidow in Source.IsOn then
    Look.Attr1 := Look.Attr1 or $10000;
  if wpKeepNext in Source.IsOn then
    Look.Attr1 := Look.Attr1 or $20000;
  if wpKeepLines in Source.IsOn then
    Look.Attr1 := Look.Attr1 or $40000;
  if wpPageBreak in Source.IsOn then
    Look.Attr1 := Look.Attr1 or $80000;
  { Words of Hangul stay together in Word unless it is switched off. }
  if not (wpWordWrap in Source.IsOn) then
    Look.Attr1 := Look.Attr1 or $80;
  Look.TabDef := TabsOf(Source);
  Frame := NoHwpBorders;
  HasFrame := IsHexColor(Source.Shading);
  if HasFrame then
    Frame.Fill.SetColor(ColorOf(Source.Shading, 0));
  for I := 0 to 3 do
    if Source.Borders[Sides[I]].IsDrawn then
    begin
      HasFrame := True;
      Frame.Sides[I] := BorderOf(Source.Borders[Sides[I]]);
      Look.BorderOffsets[I] := Round(Source.Borders[Sides[I]].Space * 100);
    end;
  if HasFrame then
    Look.BorderFill := FHwp.AddBorderFill(Frame);
  SetList(Para, Index, Look);
  Result := FHwp.AddParaLook(Look);
end;

function TConverter.LookOf(const Run: TWordRunLook): Integer;
var
  Look: THwpLook;
  EastAsian, Latin: string;
  Script: THwpScript;
  Size, Spacing: Integer;
begin
  Look := DefaultHwpLook;
  Look.BorderFill := FNoFrame;
  Size := Run.Size;
  if not (wrSize in Run.Given) or (Size <= 0) then
    Size := WordDefaultSize;
  Look.Height := Size * 50;
  EastAsian := Run.EastAsia;
  if (EastAsian = '') or (wrEmptyEastAsia in Run.IsOn) or
    (Pos('|' + LowerCase(EastAsian) + '|', LatinFaces) > 0) then
    EastAsian := DefaultFace;
  Latin := Run.Ascii;
  if Latin = '' then
    Latin := EastAsian;
  Spacing := 0;
  if Run.Spacing <> 0 then
    Spacing := EnsureRange(Round(Run.Spacing / 20 / (Size / 2) * 100), -50, 50);
  for Script := Low(Script) to High(Script) do
  begin
    { Word writes signs such as ※ with the font for East Asian letters. }
    if Script in [0, 2, 3, 5] then
      Look.Fonts[Script] := FHwp.AddFont(EastAsian, Script)
    else
      Look.Fonts[Script] := FHwp.AddFont(Latin, Script);
    Look.Spacings[Script] := Spacing;
    if (wrScale in Run.Given) and (Run.Scale > 0) then
      Look.Ratios[Script] := EnsureRange(Run.Scale, 50, 200);
  end;
  Look.SetBold(wrBold in Run.IsOn);
  Look.SetItalic(wrItalic in Run.IsOn);
  Look.Color := ColorOf(Run.Color, 0);
  Look.UnderlineColor := Look.Color;
  Look.StrikeColor := Look.Color;
  if Run.HasUnderline then
  begin
    Look.SetUnderline(1);
    Look.UnderlineColor := ColorOf(Run.UnderlineColor, Look.Color);
  end;
  Look.SetStrike((wrStrike in Run.IsOn) or (wrDoubleStrike in Run.IsOn));
  case Run.Vertical of
    wvSuperscript: Look.SetVertical(1);
    wvSubscript: Look.SetVertical(-1);
  end;
  Look.ShadeColor := HighlightOf(Run.Highlight);
  if Look.ShadeColor = NoHwpColor then
    Look.ShadeColor := ColorOf(Run.Shading, NoHwpColor);
  if (Run.Caps = wcSmall) or (wrDoubleStrike in Run.IsOn) or Run.Border.IsDrawn or
    (Run.Position <> 0) or ((wrEmphasis in Run.Given) and (Run.Emphasis <> '') and
    (Run.Emphasis <> 'none')) then
    Lose(lsTextEffect);
  Result := FHwp.AddLook(Look);
end;

function TConverter.BorderOf(const Border: TWordBorder): THwpBorder;
const
  Names: array[0..7] of string = ('single', 'thick', 'double', 'dotted', 'dashed',
    'dashSmallGap', 'dotDash', 'dotDotDash');
  Kinds: array[0..7] of Integer = (1, 1, 8, 3, 2, 2, 4, 5);
var
  I: Integer;
  Wide: Double;
begin
  Result := Default(THwpBorder);
  if not Border.IsDrawn then Exit;
  for I := 0 to High(Names) do
    if Names[I] = Border.Style then
      Result.Kind := Kinds[I];
  if Result.Kind = 0 then
  begin
    Result.Kind := 1;
    Lose(lsTableLayout);
  end;
  Wide := Border.Width * 25.4 / 72;
  for I := 1 to High(HwpLineWidths) do
    if Abs(HwpLineWidths[I] - Wide) < Abs(HwpLineWidths[Result.Width] - Wide) then
      Result.Width := I;
  Result.Color := ColorOf(Border.Color, 0);
end;

{ What is in a paragraph }

procedure TConverter.AddLetters(Target: THwpPara; const Text: string; Look: Integer);
var
  Source, Piece: UnicodeString;
  I: Integer;
begin
  Source := UTF8Decode(Text);
  Piece := '';
  for I := 1 to Length(Source) do
    case Ord(Source[I]) of
      9: Piece := Piece + TabUnits;
      10: Piece := Piece + #10;
      { Spaces and hyphens where no line ends }
      $A0: Piece := Piece + #30;
      $AD: ;
      0..8, 11..31: ;
    else
      Piece := Piece + Source[I];
    end;
  if Piece <> '' then
    Target.Insert(Length(Target.Text), Piece, Look);
end;

procedure TConverter.AddDrawing(Target: THwpPara; Item: TXmlNode; Look, Room: Integer);
var
  Source: TWordDrawing;
  Shape: TWordShape;
  Made: THwpShape;
  Frame: THwpDrawing;
  Data: TBytes;
  Extension: string;
  I, Wide, Tall: Integer;
  Factor: Double;
begin
  Source := TWordDrawing.Create(Item);
  try
    if Source.What = 'chart' then
      Lose(lsChart)
    else if Source.What <> '' then
      Lose(lsObject);
    for I := 0 to Source.Count - 1 do
    begin
      Shape := Source[I];
      if Shape.Box <> nil then
        Lose(lsTextBox)
      else if Shape.Picture = '' then
        Lose(lsShape);
      if Shape.Picture = '' then Continue;
      Data := FWord.Package.Read(FWord.Package.Target(FStory.PartName, Shape.Picture));
      Extension := PictureExtension(Data);
      if (Extension <> 'png') and (Extension <> 'jpg') and (Extension <> 'gif') and
        (Extension <> 'bmp') then
      begin
        Lose(lsPicture);
        Continue;
      end;
      if not Source.Inline or (Source.Count > 1) then
        Lose(lsFloating);
      Wide := Max(75, Round(Shape.Width * 100));
      Tall := Max(75, Round(Shape.Height * 100));
      Factor := Min(1, Room / Wide);
      Wide := Round(Wide * Factor);
      Tall := Round(Tall * Factor);
      Made := NewHwpPicture(FHwp, Data, Extension, Wide, Tall);
      { What is cut off is outside of the frame. The numbers count in the whole picture. }
      if (Shape.CropLeft + Shape.CropRight < 0.99) and
        (Shape.CropTop + Shape.CropBottom < 0.99) then
      begin
        Frame := Made.Drawing;
        Frame.PictureWidth := Round(Wide / (1 - Shape.CropLeft - Shape.CropRight));
        Frame.PictureHeight := Round(Tall / (1 - Shape.CropTop - Shape.CropBottom));
        Frame.CropLeft := Round(Frame.PictureWidth * Shape.CropLeft);
        Frame.CropTop := Round(Frame.PictureHeight * Shape.CropTop);
        Frame.CropRight := Frame.CropLeft + Wide;
        Frame.CropBottom := Frame.CropTop + Tall;
      end;
      Made.Touched := True;
      Target.InsertControl(Length(Target.Text), Made, Look);
    end;
  finally
    Source.Free;
  end;
end;

procedure TConverter.AddNote(Target: THwpPara; Item: TXmlNode; Look: Integer; Kind: TPlaceKind);
var
  Story, Outer: TWordStory;
  Made: THwpText;
  Section: TWordSection;
  Room, I: Integer;
begin
  { The number in the note itself is made with it. }
  if (Item.Name <> 'w:footnoteReference') and (Item.Name <> 'w:endnoteReference') then Exit;
  if Item.Name = 'w:footnoteReference' then
    Story := FWord.NoteStory(wtFootnote, Item.Attribute('w:id'))
  else
    Story := FWord.NoteStory(wtEndnote, Item.Attribute('w:id'));
  if not (Kind in [plBody, plCell]) or (Story = nil) then
  begin
    Lose(lsNote);
    Exit;
  end;
  Inc(FNotes[Item.Name = 'w:endnoteReference']);
  FNoteMark := IntToStr(FNotes[Item.Name = 'w:endnoteReference']);
  Made := NewHwpNote(FHwp, Item.Name = 'w:endnoteReference');
  Made.Touched := True;
  Section := FWord.Sections[0];
  Room := (Section.Width - Section.Left - Section.Right) * Units;
  Outer := FStory;
  FStory := Story;
  try
    for I := 0 to Story.Count - 1 do
      if I = 0 then
        { After its number }
        Fill(Made.List[0], 0, plNote, Room, Made.List)
      else
        AddPara(Made.List, I, plNote, Room);
    if (Story.Count > 0) and (Story.CellOf(0) <> nil) then
      Lose(lsNoteTable);
  finally
    FStory := Outer;
  end;
  Target.InsertControl(Length(Target.Text), Made, Look);
end;

function TConverter.LinkOf(const Content: TWordContent; const Piece: TWordPiece): string;
var
  Found: TWordRelation;
  Name, Place: string;
begin
  Result := '';
  if Piece.Link <> nil then
  begin
    if FWord.Package.Relation(FStory.PartName, Piece.Link.Attribute('r:id'), Found) then
      Result := Found.Target
    else
      Lose(lsLink);
    Exit;
  end;
  if (Piece.Field < 0) or (Piece.Kind = wkField) then Exit;
  Name := FieldName(Content.Fields[Piece.Field].Code);
  if Name = 'HYPERLINK' then
  begin
    ReadLinkField(Content.Fields[Piece.Field].Code, Result, Place);
    if Result = '' then
      Lose(lsLink);
  end
  else if (Name = 'TOC') or (Name = 'PAGEREF') then
    Lose(lsToc)
  else
    Lose(lsField);
end;

{ Puts the text of a paragraph of the story behind what the other one has. What comes after a
  break of the page goes to a new paragraph. }
procedure TConverter.Fill(Target: THwpPara; Index: Integer; Kind: TPlaceKind; Room: Integer;
  List: THwpList);
var
  Content: TWordContent;
  Para: TWordParaResult;
  Place: TWordTablePlace;
  Piece: TWordPiece;
  Run: TWordRunLook;
  Text, Address, Open: string;
  Field: THwpField;
  Next: THwpPara;
  I, Look, Skipped: Integer;
  RPr, LastRPr: TXmlNode;
  HasRun: Boolean;

  { Hangul numbers the note, with a space behind it. A number that somebody has typed would be
    there twice. }
  function StartOfNote(const Text: string): Integer;
  begin
    Result := 0;
    while (Copy(Text, Result + 1, 1) = ' ') or
      (Copy(Text, Result + 1, Length(ObjectSign)) = ObjectSign) do
      Inc(Result, IfThen(Text[Result + 1] = ' ', 1, Length(ObjectSign)));
    if (Pos(ObjectSign, Copy(Text, 1, Result)) = 0) and
      (Copy(Text, Result + 1, Length(FNoteMark) + 1) = FNoteMark + ' ') then
    begin
      Inc(Result, Length(FNoteMark));
      while Copy(Text, Result + 1, 1) = ' ' do
        Inc(Result);
    end;
  end;

  procedure CloseLink;
  begin
    if Field = nil then Exit;
    Target.Insert(Length(Target.Text), HwpFieldEnd(Field, FHwp.IsXml),
      Target.LookAt(Max(0, Length(Target.Text) - 1)));
    Field := nil;
    Open := '';
  end;

begin
  Content := FStory.Content(Index);
  Para := FWord.ParaLook(FStory, Index);
  Place := FWord.TablePlace(FStory.CellOf(Index));
  Field := nil;
  Open := '';
  HasRun := False;
  LastRPr := nil;
  Look := 0;
  Skipped := 0;
  if (Kind = plNote) and (Index = 0) then
    Skipped := StartOfNote(Content.Text);
  if (ChildOf(ChildOf(Content.PPr, 'w:rPr'), 'w:del') <> nil) or
    (ChildOf(ChildOf(Content.PPr, 'w:rPr'), 'w:ins') <> nil) or
    (ChildOf(Content.PPr, 'w:pPrChange') <> nil) then
    Lose(lsRevision);
  for I := 0 to High(Content.Pieces) do
  begin
    Piece := Content.Pieces[I];
    if Piece.Change <> wcgNone then
      Lose(lsRevision);
    if Piece.Change = wcgDeleted then Continue;
    RPr := ChildOf(Piece.Run, 'w:rPr');
    if not HasRun or (RPr <> LastRPr) then
    begin
      Run := FWord.Styles.ResolveRun(RPr, Para, Place).Look;
      Look := LookOf(Run);
      LastRPr := RPr;
      HasRun := True;
    end;
    if (wrVanish in Run.IsOn) and (Piece.Kind <> wkNote) then
    begin
      Lose(lsHidden);
      Continue;
    end;
    Address := LinkOf(Content, Piece);
    if Address <> Open then
    begin
      CloseLink;
      if Address <> '' then
      begin
        Field := NewHwpLink(FHwp, Address);
        Target.InsertControl(Length(Target.Text), Field, Look);
        Open := Address;
      end;
    end;
    case Piece.Kind of
      wkText, wkTab, wkBreak:
        begin
          Text := Copy(Content.Text, Piece.Start + 1, Piece.Count);
          if Piece.Start < Skipped then
            Text := Copy(Text, Skipped - Piece.Start + 1, MaxInt);
          if Run.Caps = wcAll then
            Text := UTF8Encode(UnicodeUpperCase(UTF8Decode(Text)));
          AddLetters(Target, Text, Look);
        end;
      wkPageBreak, wkColumnBreak:
        if Kind = plBody then
        begin
          CloseLink;
          Next := NewHwpPara(Target.Style, Target.Look, Look);
          Next.Breaks := IfThen(Piece.Kind = wkPageBreak, 4, 8);
          List.Add(Next);
          Target := Next;
        end;
      wkSymbol, wkCheck: AddLetters(Target, Piece.Show, Look);
      wkFormula:
        begin
          Lose(lsEquation);
          AddLetters(Target, Piece.Show, Look);
        end;
      wkOther:
        begin
          Lose(lsTextEffect);
          AddLetters(Target, Piece.Show, Look);
        end;
      wkDrawing: AddDrawing(Target, Content.Atoms[Piece.FirstAtom].Item, Look, Room);
      wkNote: AddNote(Target, Content.Atoms[Piece.FirstAtom].Item, Look, Kind);
      wkField:
        if Piece.Font = 'PAGE' then
          Target.InsertControl(Length(Target.Text), NewHwpNumber(0, #0), Look)
        else if (Piece.Font = 'NUMPAGES') or (Piece.Font = 'SECTIONPAGES') then
          Target.InsertControl(Length(Target.Text), NewHwpNumber(6, #0), Look)
        else
        begin
          Lose(lsField);
          AddLetters(Target, Piece.Show, Look);
        end;
    end;
  end;
  CloseLink;
end;

function TConverter.NewPara(List: THwpList; Style, ParaLook, Look: Integer): THwpPara;
begin
  if (FFirst <> nil) and (List = FFirst.List) then
  begin
    { The one that has the page and the columns of the document }
    Result := FFirst;
    FFirst := nil;
    Result.Style := Style;
    Result.Look := ParaLook;
    Result.SetLook(0, Length(Result.Text), Look);
    SetLength(Result.Runs, 1);
    Result.Runs[0].Look := Look;
    Exit;
  end;
  Result := NewHwpPara(Style, ParaLook, Look);
  List.Add(Result);
end;

procedure TConverter.AddPara(List: THwpList; Index: Integer; Kind: TPlaceKind; Room: Integer);
var
  Content: TWordContent;
  Look: TWordParaResult;
  Para: THwpPara;
  Level, Style, Mark, I: Integer;
  IsGone: Boolean;
begin
  Content := FStory.Content(Index);
  { A paragraph that was deleted with its end is not there anymore. }
  IsGone := ChildOf(ChildOf(Content.PPr, 'w:rPr'), 'w:del') <> nil;
  for I := 0 to High(Content.Pieces) do
    IsGone := IsGone and (Content.Pieces[I].Change = wcgDeleted);
  if IsGone then
  begin
    Lose(lsRevision);
    Exit;
  end;
  { It is only there to end a section. }
  if (Content.Text = '') and (ChildOf(Content.PPr, 'w:sectPr') <> nil) then Exit;
  Look := FWord.ParaLook(FStory, Index);
  Level := FWord.Styles.HeadingOf(Content.PPr);
  Style := -1;
  if (Level > 0) and (Kind = plBody) and (ValOf(Content.PPr, 'w:pStyle') <> '') then
    Style := FHwp.StyleIndex('개요 ' + IntToStr(Level));
  if Style < 0 then
    Style := Max(0, FHwp.StyleIndex('바탕글'));
  Mark := LookOf(FWord.Styles.ResolveRun(ChildOf(Content.PPr, 'w:rPr'), Look,
    FWord.TablePlace(FStory.CellOf(Index)), True).Look);
  Para := NewPara(List, Style, ParaLookOf(Index), Mark);
  Fill(Para, Index, Kind, Room, List);
end;

{ The cells of a table one after another, where there can be none }
procedure TConverter.CellTexts(List: THwpList; Source: TWordTable; Kind: TPlaceKind;
  Room: Integer);
var
  Row: TWordRow;
  Cell: TWordCell;
begin
  for Row in Source.Rows do
    for Cell in Row.Cells do
      AddBlocks(List, Cell.Blocks, Kind, Room);
end;

procedure TConverter.AddTable(List: THwpList; Source: TWordTable; Kind: TPlaceKind; Room,
  Below: Integer);
const
  Sides: array[0..3] of TWordSide = (wsLeft, wsRight, wsTop, wsBottom);
var
  Made: THwpTable;
  Para: THwpPara;
  Look: THwpParaLook;
  Border: THwpBorderFill;
  Row: TWordRow;
  Cell, Last: TWordCell;
  Box: THwpCell;
  Margins: TWordMargins;
  Widths, Heights: array of Integer;
  I, J, Total, Wanted, Align: Integer;
  Text, Value: string;
  Theme: TWordTheme;
  Width: TXmlNode;
  Inner: TPlaceKind;
begin
  if Kind = plNote then
  begin
    Lose(lsNoteTable);
    CellTexts(List, Source, Kind, Room);
    Exit;
  end;
  if (Source.ColCount < 1) or (Length(Source.Rows) = 0) then Exit;
  Theme := FWord.Styles.Theme;
  if (ChildOf(Source.Properties, 'w:tblpPr') <> nil) or
    (ChildOf(Source.Properties, 'w:bidiVisual') <> nil) or
    (ChildOf(Source.Properties, 'w:tblCellSpacing') <> nil) then
    Lose(lsTableLayout);
  if ChildOf(Source.Properties, 'w:tblPrChange') <> nil then
    Lose(lsRevision);

  { The columns }
  SetLength(Widths, Source.ColCount);
  Total := 0;
  for I := 0 to High(Widths) do
  begin
    if I < Length(Source.Grid) then
      Widths[I] := Source.Grid[I] * Units;
    Inc(Total, Widths[I]);
  end;
  if Total < 200 * Source.ColCount then
  begin
    Total := Room;
    for I := 0 to High(Widths) do
      Widths[I] := Room div Source.ColCount;
  end;
  Wanted := Total;
  Width := ChildOf(Source.Properties, 'w:tblW');
  if Width <> nil then
  begin
    Value := Width.Attribute('w:w');
    if Pos('%', Value) > 0 then
      Wanted := Round(Room * StrToFloatDef(StringReplace(Value, '%', '', []), 100) / 100)
    else if Width.Attribute('w:type') = 'pct' then
      Wanted := Round(Room * WholeOf(Value, 5000) / 5000);
  end;
  { Hangul cuts off what is wider than a cell. }
  if List.Owner <> nil then
    Wanted := Min(Wanted, Room);
  if Wanted < 200 * Source.ColCount then
    Wanted := Total;
  for I := 0 to High(Widths) do
    Widths[I] := Max(200, Round(Widths[I] * (Wanted / Total)));
  Total := 0;
  for I := 0 to High(Widths) do
    Inc(Total, Widths[I]);

  Made := THwpTable.Create(idTable);
  Made.Touched := True;
  Made.Attr := $082A2211;
  Made.InstanceId := FHwp.NextInstance;
  { Goes on to the next page between two rows }
  Made.TableAttr := 1;
  if Source.Rows[0].IsHeader then
    Made.TableAttr := Made.TableAttr or 4;
  Made.RowCount := Length(Source.Rows);
  Made.ColCount := Source.ColCount;
  Made.BorderFill := FNoFrame;
  Margins := CellMarginsOf(Source, nil);
  Made.Padding[0] := Margins.Left * Units;
  Made.Padding[1] := Margins.Right * Units;
  Made.Padding[2] := Max(CellGap, Margins.Top * Units);
  Made.Padding[3] := Max(CellGap, Margins.Bottom * Units);
  Text := ValOf(Source.Properties, 'w:jc');
  Align := 0;
  if Text = 'center' then
    Align := 1
  else if (Text = 'right') or (Text = 'end') then
    Align := 2;
  if (List.Owner = nil) or (List.Owner is THwpText) then
  begin
    Made.SetIsLetter(False);
    Made.SetWrap(hwTopBottom);
    { From the paragraph, and in its column }
    Made.SetBits(3, 3, 2);
    Made.SetBits(5, 7, 0);
    Made.SetBits(8, 3, 2);
    Made.SetBits(10, 7, Align);
    Made.Margins[3] := Below;
  end;

  SetLength(Heights, Length(Source.Rows));
  for I := 0 to High(Source.Rows) do
    Heights[I] := Max(282, WholeOf(ValOf(Source.Rows[I].Properties, 'w:trHeight'), 0) * Units);
  for I := 0 to High(Source.Rows) do
  begin
    Row := Source.Rows[I];
    if (ChildOf(Row.Properties, 'w:ins') <> nil) or (ChildOf(Row.Properties, 'w:del') <> nil) then
      Lose(lsRevision);
    for Cell in Row.Cells do
    begin
      if (Cell.RowSpan < 1) or (Cell.Col >= Source.ColCount) then Continue;
      Box := THwpCell.Create(Made);
      SetLength(Made.Cells, Length(Made.Cells) + 1);
      Made.Cells[High(Made.Cells)] := Box;
      Box.Row := I;
      Box.Col := Cell.Col;
      Box.RowSpan := Min(Cell.RowSpan, Made.RowCount - I);
      Box.ColSpan := EnsureRange(Cell.Span, 1, Source.ColCount - Cell.Col);
      for J := Box.Col to Box.Col + Box.ColSpan - 1 do
        Inc(Box.Width, Widths[J]);
      for J := I to I + Box.RowSpan - 1 do
        Inc(Box.Height, Heights[J]);
      { Its own margins }
      Box.Flags := 1;
      if Row.IsHeader then
        Box.Flags := Box.Flags or 4;
      Margins := CellMarginsOf(Source, Cell);
      Box.Margins[0] := Margins.Left * Units;
      Box.Margins[1] := Margins.Right * Units;
      Box.Margins[2] := Max(CellGap, Margins.Top * Units);
      Box.Margins[3] := Max(CellGap, Margins.Bottom * Units);
      Border := NoHwpBorders;
      { The lower line of a merged cell is that of its last part. }
      Last := Source.CellAt(I + Box.RowSpan - 1, Cell.Col);
      if Last = nil then
        Last := Cell;
      for J := 0 to 3 do
        if J = 3 then
          Border.Sides[J] := BorderOf(CellBorderOf(Theme, Source, Last, wsBottom))
        else
          Border.Sides[J] := BorderOf(CellBorderOf(Theme, Source, Cell, Sides[J]));
      Text := CellFillOf(Theme, Source, Cell);
      if IsHexColor(Text) then
        Border.Fill.SetColor(ColorOf(Text, 0));
      Box.BorderFill := FHwp.AddBorderFill(Border);
      Text := ValOf(Cell.Properties, 'w:vAlign');
      if Text = 'center' then
        Box.SetVertAlign(1)
      else if Text = 'bottom' then
        Box.SetVertAlign(2);
      Text := ValOf(Cell.Properties, 'w:textDirection');
      if (Text <> '') and (Text <> 'lrTb') then
        Lose(lsDirection);
      if Kind = plBody then
        Inner := plCell
      else
        Inner := Kind;
      AddBlocks(Box.List, Cell.Blocks, Inner, Max(200, Box.Width - Box.Margins[0] -
        Box.Margins[1]));
    end;
  end;
  Made.SortCells;
  Made.Width := Total;
  Made.Height := 0;
  for I := 0 to High(Heights) do
    Inc(Made.Height, Heights[I]);

  Look := DefaultHwpParaLook;
  Look.BorderFill := FNoFrame;
  Look.SetAlign(haLeft);
  if Align = 1 then
    Look.SetAlign(haCenter)
  else if Align = 2 then
    Look.SetAlign(haRight);
  Look.SetSpacing(hsPercent, 100);
  { Programs differ in which of the two spaces they keep. }
  if not Made.IsLetter then
    Look.After := Below * 2;
  Para := NewPara(List, Max(0, FHwp.StyleIndex('바탕글')), FHwp.AddParaLook(Look), 0);
  Para.InsertControl(Length(Para.Text), Made, 0);
end;

procedure TConverter.StartSection(Index: Integer; Para: THwpPara);
var
  Sections: TWordSections;
  Def: THwpColumnDef;

  function SameColumns(const A, B: TWordSection): Boolean;
  begin
    Result := Max(1, Length(A.Columns)) = Max(1, Length(B.Columns));
    if Result and (Length(A.Columns) > 1) then
      Result := (A.Spaces = nil) or (B.Spaces = nil) or (A.Spaces[0] = B.Spaces[0]);
  end;

begin
  Sections := FWord.Sections;
  if Sections[Index].Start <> 'continuous' then
    Para.Breaks := Para.Breaks or 4;
  if SameColumns(Sections[Index - 1], Sections[Index]) then Exit;
  Def := ColumnsOf(Sections[Index], THwpColumnDef.Create(idColumns));
  Para.InsertControl(0, Def, Para.LookAt(0));
  Para.Breaks := Para.Breaks or 2;
end;

procedure TConverter.AddBlocks(List: THwpList; const Items: TWordBlocks; Kind: TPlaceKind;
  Room: Integer);
var
  I, Section, Count, Below: Integer;
  Sections: TWordSections;
begin
  Sections := nil;
  if Kind = plBody then
    Sections := FWord.Sections;
  Section := 0;
  for I := 0 to High(Items) do
  begin
    Count := List.Count;
    if Items[I].Table <> nil then
    begin
      Below := TableGap;
      if (I < High(Items)) and (Items[I + 1].Table = nil) then
        Below := EnsureRange(FWord.ParaLook(FStory, Items[I + 1].Para).SpaceBefore * Units,
          TableGap, MostTableGap);
      AddTable(List, Items[I].Table, Kind, Room, Below);
    end
    else
      AddPara(List, Items[I].Para, Kind, Room);
    { The first block of the next section }
    if (Kind = plBody) and (Section < High(Sections)) and
      (Items[I].Para > Sections[Section].LastPara) and (List.Count > Count) then
    begin
      while (Section < High(Sections)) and (Items[I].Para > Sections[Section].LastPara) do
        Inc(Section);
      StartSection(Section, List[Count]);
    end;
  end;
  if List.Count = 0 then
    NewPara(List, Max(0, FHwp.StyleIndex('바탕글')), 0, 0);
end;

procedure TConverter.AddHeaders(const Section: TWordSection);
var
  IsHeader: Boolean;
  Part: string;
  Room: Integer;

  procedure Add(Kind: TWordHeaderKind; Pages: Integer);
  var
    Made: THwpText;
    Para: THwpPara;
    At, I: Integer;
    HasText: Boolean;
  begin
    if IsHeader then
      Part := Section.Headers[Kind]
    else
      Part := Section.Footers[Kind];
    if Part = '' then Exit;
    if IsHeader then
      FStory := FWord.PartStory(wtHeader, Part)
    else
      FStory := FWord.PartStory(wtFooter, Part);
    if FStory = nil then Exit;
    HasText := False;
    for I := 0 to FStory.Count - 1 do
      HasText := HasText or (Trim(FStory.Text(I)) <> '');
    if not HasText then Exit;
    Made := NewHwpHeader(FHwp, 0, IsHeader, Pages);
    AddBlocks(Made.List, FStory.Blocks, plHeader, Room);
    Para := FHwp.Sections[0].List[0];
    At := 0;
    while (Para.ControlAt(At) is THwpSectionDef) or (Para.ControlAt(At) is THwpColumnDef) do
      Inc(At, 8);
    Para.InsertControl(At, Made, Para.LookAt(At));
  end;

begin
  Room := (Section.Width - Section.Left - Section.Right) * Units;
  for IsHeader := False to True do
    if FWord.EvenOdd then
    begin
      Add(whDefault, 2);
      Add(whEven, 1);
    end
    else
      Add(whDefault, 0);
end;

function TConverter.Run(ALosses: TStrings): THwpDocument;
var
  Section: TWordSection;
  Def: THwpSectionDef;
  Text: THwpPara;
  Loss: TLoss;
begin
  FHwp := ReadHwp(BlankHwp);
  FNoFrame := FHwp.AddBorderFill(NoHwpBorders);
  try
    CheckDocument;
    CheckSections;
    Section := FWord.Sections[0];
    Text := FHwp.Sections[0].List[0];
    Def := FHwp.Sections[0].Def;
    Def.Page := PageOf(Section);
    Def.TabStop := FWord.DefaultTab * ParaUnits;
    if Text.ControlAt(8) is THwpColumnDef then
      ColumnsOf(Section, THwpColumnDef(Text.ControlAt(8)));
    FFirst := Text;
    FStory := FWord.Body;
    AddBlocks(FHwp.Sections[0].List, FStory.Blocks, plBody,
      (Section.Width - Section.Left - Section.Right) * Units);
    AddHeaders(Section);
    Def.Touch;
    Text.TouchText;
  except
    FHwp.Free;
    raise;
  end;
  Result := FHwp;
  for Loss := Low(TLoss) to High(TLoss) do
    if (Loss in FLosses) and (ALosses <> nil) then
      ALosses.Add(LossTexts[Loss]);
end;

function WordToHwp(Word: TWordDocument; Losses: TStrings): THwpDocument;
var
  Converter: TConverter;
begin
  Converter := TConverter.Create(Word);
  try
    Result := Converter.Run(Losses);
  finally
    Converter.Free;
  end;
end;

end.
