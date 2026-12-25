{ Compares the HTML engine with what the original editor makes of the same pages. }
program HtmlTests;

{$mode delphi}{$H+}

uses
  {$ifdef unix}cwstring, {$endif}SysUtils, Classes, Office.Json, Office.Html.Parser,
  Office.Html.Map,
  Office.Html.Edit, Office.Html.Slides, Office.Html.Page, Office.Html.Clip, Office.Html.Templates;

const
  MaxShown = 12;

var
  Count, Failed: Integer;

procedure Check(const Title, Got, Wanted: string);
begin
  Inc(Count);
  if Got = Wanted then
    Exit;
  Inc(Failed);
  if Failed > MaxShown then
    Exit;
  WriteLn('Failed: ', Copy(Title, 1, 1500));
  WriteLn('  got    ', Copy(Got, 1, 1500));
  WriteLn('  wanted ', Copy(Wanted, 1, 1500));
end;

function MapText(Map: THtmlMap): string;
var
  I, J: Integer;
  Element: THtmlElement;
  EndAt: Integer;
  Parts: string;
begin
  Result := '';
  for I := 0 to Map.Count - 1 do
  begin
    Element := Map[I];
    EndAt := -1;
    if Element.HasEndTag then
      EndAt := Element.EndTag.First;
    Parts := '';
    for J := 0 to High(Element.Texts) do
      Parts := Parts + ',' + IntToStr(Element.Texts[J].First) + ',' +
        IntToStr(Element.Texts[J].Last);
    Result := Result + Format('%s[%d,%s,%d,%d,%d,%d,%d,%d,%d,%s,[%s]]', [
      Copy(',', 1, Ord(I > 0)), Element.Sid, QuoteJson(Element.Tag), Element.ParentSid,
      Element.Depth, Element.Range.First, Element.Range.Last, Element.StartTag.Last, EndAt,
      Element.Inner.Last,
      QuoteJson(Copy(Element.Path, LastDelimiter('>', Element.Path) + 1 +
        Ord(Pos('>', Element.Path) > 0), MaxInt)), Copy(Parts, 2, MaxInt)]);
  end;
  Result := '[' + Result + ']';
end;

procedure TestMap(Line: TJson);
var
  Map: THtmlMap;
begin
  Map := THtmlMap.Create(TextOf(Member(Line, 'text')), 1);
  try
    Check(TextOf(Member(Line, 'text')), MapText(Map), Member(Line, 'map').ToText);
  finally
    Map.Free;
  end;
end;

procedure TestAgain(Line: TJson);
var
  Map, Next: THtmlMap;
  Got: string;
  I: Integer;
begin
  Map := THtmlMap.Create(TextOf(Member(Line, 'text')), 1);
  Next := THtmlMap.Create(TextOf(Member(Line, 'next')), 2, Map);
  try
    Got := '';
    for I := 0 to Next.Count - 1 do
      Got := Got + ',' + IntToStr(Next[I].Sid);
    Check('again ' + TextOf(Member(Line, 'next')), '[' + Copy(Got, 2, MaxInt) + ']',
      Member(Line, 'sids').ToText);
  finally
    Next.Free;
    Map.Free;
  end;
end;

{ Commands }

function Num(Value: TJson): Integer;
begin
  Result := 0;
  if IsNumber(Value) then
    Result := Round(Value.AsNumber);
end;

{ Nothing for null, so that it is not the same as an empty page }
function Wanted(Value: TJson): string;
begin
  Result := '(nothing)';
  if IsText(Value) then
    Result := Value.AsString;
end;

function After(const Text: string; Map: THtmlMap; const Ops: THtmlOps): string;
var
  Patches: THtmlPatches;
begin
  Result := '(nothing)';
  if CompileOps(Text, Map, Ops, Patches) <> hbNone then
    Exit;
  Check('valid ' + Text, BoolToStr(ArePatchesValid(Patches, Length(Text)), True), 'True');
  Result := ApplyPatches(Text, Patches);
end;

{ No commands: it cannot be done }
function AfterSome(const Text: string; Map: THtmlMap; const Ops: THtmlOps): string;
begin
  Result := '(nothing)';
  if Ops <> nil then
    Result := After(Text, Map, Ops);
end;

function One(const Op: THtmlOp): THtmlOps;
begin
  Result := nil;
  AddOp(Result, Op);
end;

function ReadPosition(Value: TJson): THtmlPosition;
begin
  if TextOf(Value) = 'before' then
    Result := hpBefore
  else if TextOf(Value) = 'after' then
    Result := hpAfter
  else if TextOf(Value) = 'prepend' then
    Result := hpPrepend
  else
    Result := hpAppend;
end;

function ReadSettings(Value: TJson): THtmlSettings;
var
  I: Integer;
begin
  Result := nil;
  if IsRecord(Value) then
    for I := 0 to Value.Count - 1 do
      if IsText(Value[I]) then
        AddSetting(Result, Value.Keys[I], Value[I].AsString)
      else
        AddNoSetting(Result, Value.Keys[I]);
end;

function ReadOp(Value: TJson): THtmlOp;
var
  Name: string;
  Sid: Integer;
begin
  Name := TextOf(Member(Value, 'op'));
  Sid := Num(Member(Value, 'sid'));
  Result := Default(THtmlOp);
  if Name = 'replace_element' then
  begin
    Result.Kind := hoReplaceElement;
    Result.Sid := Sid;
    Result.Text := TextOf(Member(Value, 'html'));
  end
  else if Name = 'set_inner_html' then
    Result := OpInner(Sid, TextOf(Member(Value, 'html')))
  else if Name = 'set_text' then
  begin
    Result.Kind := hoSetText;
    Result.Sid := Sid;
    Result.Text := TextOf(Member(Value, 'text'));
  end
  else if Name = 'insert_html' then
    Result := OpInsertHtml(Sid, ReadPosition(Member(Value, 'position')),
      TextOf(Member(Value, 'html')))
  else if Name = 'remove' then
    Result := OpRemoveElement(Sid)
  else if Name = 'move' then
    Result := OpMove(Sid, ReadPosition(Member(Value, 'position')), Num(Member(Value, 'ref_sid')))
  else if Name = 'set_attr' then
  begin
    if IsText(Member(Value, 'value')) then
      Result := OpAttr(Sid, TextOf(Member(Value, 'name')), TextOf(Member(Value, 'value')))
    else
      Result := OpNoAttr(Sid, TextOf(Member(Value, 'name')));
  end
  else if Name = 'set_style' then
    Result := OpStyle(Sid, ReadSettings(Member(Value, 'styles')))
  else if Name = 'set_tag' then
    Result := OpTag(Sid, TextOf(Member(Value, 'tag')))
  else if Name = 'set_text_node' then
    Result := OpText(Sid, Num(Member(Value, 'index')), TextOf(Member(Value, 'text')))
  else if Name = 'wrap_text' then
    Result := OpWrap(Sid, Num(Member(Value, 'index')), Num(Member(Value, 'start')),
      Num(Member(Value, 'end')), TextOf(Member(Value, 'tag')),
      ReadSettings(Member(Value, 'attrs')))
  else
  begin
    Result.Kind := hoUnwrap;
    Result.Sid := Sid;
  end;
end;

procedure TestOps(Line: TJson);
var
  Text: string;
  Map: THtmlMap;
  Ops: THtmlOps;
  I: Integer;
begin
  Text := TextOf(Member(Line, 'text'));
  Map := THtmlMap.Create(Text, 1);
  try
    Ops := nil;
    for I := 0 to Member(Line, 'ops').Count - 1 do
      AddOp(Ops, ReadOp(Member(Line, 'ops')[I]));
    Check(Member(Line, 'ops').ToText + ' ' + Text, After(Text, Map, Ops),
      Wanted(Member(Line, 'after')));
  finally
    Map.Free;
  end;
end;

procedure TestPlace(Line: TJson);
var
  Text, Got: string;
  Map: THtmlMap;
  Op: THtmlOp;
  Sid, Slide: Integer;
  Element: THtmlElement;
begin
  Text := TextOf(Member(Line, 'text'));
  Sid := Num(Member(Line, 'sid'));
  Slide := Num(Member(Line, 'slide'));
  Map := THtmlMap.Create(Text, 1);
  try
    Got := '(nothing)';
    if InsertOp(Map, Sid, '<hr>', Slide, Op) then
      Got := After(Text, Map, One(Op));
    Check(Format('insert %d %d ', [Sid, Slide]) + Text, Got, Wanted(Member(Line, 'insert')));
    Got := '(nothing)';
    if MoveOp(Map, Sid, False, Op) then
      Got := After(Text, Map, One(Op));
    Check(Format('up %d ', [Sid]) + Text, Got, Wanted(Member(Line, 'up')));
    Got := '(nothing)';
    if MoveOp(Map, Sid, True, Op) then
      Got := After(Text, Map, One(Op));
    Check(Format('down %d ', [Sid]) + Text, Got, Wanted(Member(Line, 'down')));
    Got := '(nothing)';
    if PasteOp(Map, Sid, TextOf(Member(Line, 'pasted')), Slide, Op) then
      Got := After(Text, Map, One(Op));
    Check(Format('paste %d ', [Sid]) + Text, Got, Wanted(Member(Line, 'paste')));
    Element := Map.Covering(Num(Member(Line, 'range')[0]), Num(Member(Line, 'range')[1]));
    Got := '0';
    if Element <> nil then
      Got := IntToStr(Element.Sid);
    Check('covering ' + Member(Line, 'range').ToText + Text, Got,
      IntToStr(Num(Member(Line, 'covering'))));
  finally
    Map.Free;
  end;
end;

function PairText(const Settings: THtmlSettings): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Settings) do
    Result := Result + ',[' + QuoteJson(Settings[I].Name) + ',' + QuoteJson(Settings[I].Value) +
      ']';
  Result := '[' + Copy(Result, 2, MaxInt) + ']';
end;

procedure TestSmall(Line: TJson; const Kind: string);
var
  Raw, Got: string;
  I: Integer;
  Turn: TImageTurn;
begin
  if Kind = 'preset' then
    Check('preset', InsertHtml(THtmlInsert(Num(Member(Line, 'index'))), 'assets/a&b "1".png',
      Num(Member(Line, 'rows')), Num(Member(Line, 'cols')), Num(Member(Line, 'sizes')[0]),
      Num(Member(Line, 'sizes')[1])), TextOf(Member(Line, 'html')))
  else if Kind = 'units' then
  begin
    Raw := TextOf(Member(Line, 'raw'));
    Got := '';
    for I := 0 to 11 do
      Got := Got + ',' + IntToStr(PageToSource(Raw, I));
    Check('units ' + Raw, '[' + Copy(Got, 2, MaxInt) + ']', Member(Line, 'units').ToText);
    for I := 0 to Member(Line, 'back').Count - 1 do
      Check('back ' + Raw, IntToStr(SourceToPage(Raw, Num(Member(Line, 'back')[I][0]))),
        IntToStr(Num(Member(Line, 'back')[I][1])));
  end
  else if Kind = 'turn' then
  begin
    Turn := ReadImageTurn(TextOf(Member(Line, 'style')));
    Check('turn', ImageTurnText(Turn), TextOf(Member(Line, 'same')));
    Check('left', ImageTurnText(TurnedImage(Turn, False)), TextOf(Member(Line, 'left')));
    Check('right', ImageTurnText(TurnedImage(Turn, True)), TextOf(Member(Line, 'right')));
    Check('h', ImageTurnText(FlippedImage(Turn, True)), TextOf(Member(Line, 'h')));
    Check('v', ImageTurnText(FlippedImage(Turn, False)), TextOf(Member(Line, 'v')));
  end
  else
    Check('declarations', PairText(ReadDeclarations(TextOf(Member(Line, 'css')))),
      Member(Line, 'out').ToText);
end;

function ReadSids(Value: TJson): TSids;
var
  I: Integer;
begin
  SetLength(Result, Value.Count);
  for I := 0 to High(Result) do
    Result[I] := Num(Value[I]);
end;

procedure TestSlides(Line: TJson);
var
  Text, Note, Title: string;
  Map: THtmlMap;
  Sids: TSids;
  Index, Slide, Some: Integer;
  Size: Double;
begin
  Text := TextOf(Member(Line, 'text'));
  Sids := ReadSids(Member(Line, 'sids'));
  Index := Num(Member(Line, 'index'));
  Some := Num(Member(Line, 'some'));
  Slide := Sids[Index];
  Title := Member(Line, 'sids').ToText + ' ' + IntToStr(Index) + ' ' + Text;
  Map := THtmlMap.Create(Text, 1);
  try
    Check('note ' + Title, ReadSlideNote(Text, Map, Slide).Text, TextOf(Member(Line, 'read')));
    Note := TextOf(Member(Line, 'note'));
    Check('new note ' + Note + ' ' + Title, After(Text, Map, SlideNoteOps(Text, Map, Sids, Slide,
      Note)), Wanted(Member(Line, 'written')));
    Check('copy ' + Title, AfterSome(Text, Map, DuplicateSlideOps(Text, Map, Sids, Index)),
      Wanted(Member(Line, 'copy')));
    Size := Ord(Member(Line, 'sized').AsBoolean);
    Check('new ' + Title, AfterSome(Text, Map, AddSlideOps(Text, Map, Sids, Index,
      '슬라이드 <제목>', '내용을 입력하세요.', 1080 * 0.0553 * Size, 32.4 * Size)),
      Wanted(Member(Line, 'added')));
    Check('remove ' + Title, AfterSome(Text, Map, RemoveSlideOps(Text, Map, Sids, Index)),
      Wanted(Member(Line, 'removed')));
    Check('move ' + Title, AfterSome(Text, Map, MoveSlideOps(Map, Sids, Index,
      Num(Member(Line, 'other')))), Wanted(Member(Line, 'moved')));
    Check('slide of ' + Title, IntToStr(SlideOfElement(Map, Sids, Some)),
      IntToStr(Num(Member(Line, 'slideOf'))));
    Check('holds ' + Title, BoolToStr(HoldsSlides(Map, Sids, Some), True),
      BoolToStr(Member(Line, 'holds').AsBoolean, True));
    Check('at ' + Title, IntToStr(SlideAtPlace(Map, Sids, Num(Member(Line, 'place')))),
      IntToStr(Num(Member(Line, 'slideAt'))));
  finally
    Map.Free;
  end;
end;

procedure TestPage(Line: TJson);
var
  Text, Tweaked: string;
  Setup: TPageSetup;
  Tweaks: THtmlTweaks;
  Map: THtmlMap;
  Value: TJson;
begin
  Text := TextOf(Member(Line, 'text'));
  Check('paper ' + Text, BoolToStr(DeclaresPaper(Text), True),
    BoolToStr(Member(Line, 'paper').AsBoolean, True));
  Setup := ReadPageSetup(Text);
  Check('setup ' + Text, Format('["%.2f","%.2f","%.2f","%.2f","%.2f","%.2f"]', [Setup.Width,
    Setup.Height, Setup.MarginTop, Setup.MarginRight, Setup.MarginBottom, Setup.MarginLeft]),
    Member(Line, 'setup').ToText);
  Check('base ' + Text, PreviewDocument(Text, 'html-asset://local/a"b/'),
    TextOf(Member(Line, 'base')));
  Check('empty ' + Text, BoolToStr(IsPageEmpty(Text), True),
    BoolToStr(Member(Line, 'empty').AsBoolean, True));
  Map := THtmlMap.Create(Text, 3);
  Check('numbered ' + Text, InstrumentPage(Text, Map, 'v=3'), TextOf(Member(Line, 'numbered')));
  Check('plain ' + Text, InstrumentPage(Text, Map, ''), TextOf(Member(Line, 'plain')));
  Map.Free;
  Value := Member(Line, 'tweaks');
  Tweaks.Palette := THtmlPalette(Num(Member(Value, 'palette')));
  Tweaks.Accent := TextOf(Member(Value, 'accent'));
  Tweaks.FontScale := Num(Member(Value, 'fontScale'));
  Tweaks.LineHeight := Member(Value, 'lineHeight').AsNumber;
  Tweaks.Density := Num(Member(Value, 'density'));
  Tweaks.Radius := Num(Member(Value, 'radius'));
  Tweaked := ApplyPatches(Text, [TweaksPatch(Text, Tweaks)]);
  Check('tweaked ' + Text, Tweaked, TextOf(Member(Line, 'tweaked')));
  Check('tweaked again ' + Text, ApplyPatches(Tweaked, [TweaksPatch(Tweaked, DefaultTweaks)]),
    TextOf(Member(Line, 'again')));
  Check('changed ' + Text, IntToStr(ChangedAt(Text, TextOf(Member(Line, 'next')))),
    IntToStr(Num(Member(Line, 'changed'))));
end;

procedure TestTemplates(Line: TJson);
var
  I: Integer;
  Page: TJson;
begin
  Check('templates', IntToStr(TemplateCount), IntToStr(Member(Line, 'pages').Count));
  for I := 0 to TemplateCount - 1 do
  begin
    Page := Member(Line, 'pages')[I];
    Check('template name', TemplateNames[I], TextOf(Page[0]));
    Check('template hint', TemplateHints[I], TextOf(Page[1]));
    Check('template', TemplatePage(I), TextOf(Page[2]));
  end;
  Check('empty page', EmptyPage, TextOf(Member(Line, 'empty')));
end;

procedure TestClip(Line: TJson; const Kind: string);
var
  Html, Plain: string;
  Map: THtmlMap;
begin
  Html := TextOf(Member(Line, 'html'));
  if Kind = 'own' then
    Check('own ' + Html, OwnHtml(TextOf(Member(Line, 'page')), Html), TextOf(Member(Line, 'out')))
  else if Kind = 'foreign' then
    Check('foreign ' + Html, ForeignHtml(Html, TextOf(Member(Line, 'plain'))),
      TextOf(Member(Line, 'out')))
  else
  begin
    Map := THtmlMap.Create(TextOf(Member(Line, 'text')), 1);
    CopyElements(TextOf(Member(Line, 'text')), Map, ReadSids(Member(Line, 'sids')), Html, Plain);
    Map.Free;
    Check('copy', Html, TextOf(Member(Line, 'html')));
    Check('copied text ' + Html, Plain, TextOf(Member(Line, 'plain')));
  end;
end;

procedure TestLine(Line: TJson);
var
  Kind: string;
begin
  Kind := TextOf(Member(Line, 'kind'));
  if Kind = 'map' then
    TestMap(Line)
  else if Kind = 'again' then
    TestAgain(Line)
  else if Kind = 'ops' then
    TestOps(Line)
  else if Kind = 'place' then
    TestPlace(Line)
  else if (Kind = 'preset') or (Kind = 'units') or (Kind = 'turn') or (Kind = 'declarations') then
    TestSmall(Line, Kind)
  else if Kind = 'slides' then
    TestSlides(Line)
  else if Kind = 'page' then
    TestPage(Line)
  else if Kind = 'templates' then
    TestTemplates(Line)
  else if (Kind = 'own') or (Kind = 'foreign') or (Kind = 'copy') then
    TestClip(Line, Kind)
  else
    Check(Kind, 'no such test', '');
end;

var
  Lines: TStringList;
  Line: TJson;
  I: Integer;
begin
  { As the VCL does }
  SetMultiByteConversionCodePage(CP_UTF8);
  Lines := TStringList.Create;
  Lines.LoadFromFile(ParamStr(1));
  for I := 0 to Lines.Count - 1 do
  begin
    Line := TJson.Parse(Lines[I]);
    try
      TestLine(Line);
    finally
      Line.Free;
    end;
  end;
  Lines.Free;
  WriteLn('HtmlTests: ', Count, ' checks, ', Failed, ' failed');
  if Failed > 0 then
    Halt(1);
end.
