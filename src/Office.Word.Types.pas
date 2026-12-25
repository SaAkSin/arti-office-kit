{ The words of the Word engine: what a paragraph and a run of text can look like, and small
  helpers for the elements of a document. From types.ts, parse-props.ts and parse-xml-text.ts of
  packages/docx-engine.

  Lengths are in twips (a twentieth of a point) unless a name says otherwise, and sizes of
  letters in half points, as they are in the files. }
unit Office.Word.Types;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Drawio.Xml;

type
  EWordFile = class(Exception);

  TWordAlign = (waNone, waLeft, waCenter, waRight, waJustify, waDistribute);
  TWordLineRule = (wlAuto, wlAtLeast, wlExact);
  TWordTabKind = (wtLeft, wtCenter, wtRight, wtDecimal, wtBar, wtClear);
  TWordLeader = (wdNone, wdDot, wdHyphen, wdUnderscore, wdHeavy, wdMiddleDot);

  TWordTab = record
    Pos: Integer;
    Kind: TWordTabKind;
    Leader: TWordLeader;
  end;
  TWordTabs = array of TWordTab;

  { One line of a border. Style is empty when nothing is said about it. }
  TWordBorder = record
    Style: string;
    { In points }
    Width, Space: Double;
    { Six hex digits, or empty for the color of the text }
    Color: string;
    function IsGiven: Boolean;
    function IsDrawn: Boolean;
  end;

  TWordSide = (wsTop, wsLeft, wsBottom, wsRight, wsInsideH, wsInsideV);
  TWordBorders = array[TWordSide] of TWordBorder;

  { What a layer says about a paragraph. Those up to wpAfterAuto are on or off. }
  TWordParaProp = (wpBidi, wpKeepNext, wpKeepLines, wpPageBreak, wpWidow, wpContextual,
    wpNoNumbers, wpSnap, wpSpaceDE, wpSpaceDN, wpWordWrap, wpOverflow, wpBeforeAuto, wpAfterAuto,
    wpAlign, wpLeft, wpRight, wpFirst, wpLeftChars, wpRightChars, wpFirstChars, wpHangingChars,
    wpBefore, wpAfter, wpLine, wpShading, wpTabs, wpOutline);
  TWordParaProps = set of TWordParaProp;

  TWordParaLook = record
    { What is said, and which of the switches among it are on }
    Given, IsOn: TWordParaProps;
    Align: TWordAlign;
    Left, Right, First: Integer;
    { Hundredths of a letter }
    LeftChars, RightChars, FirstChars, HangingChars: Integer;
    Before, After, Line: Integer;
    LineRule: TWordLineRule;
    { Six hex digits, or empty for none }
    Shading: string;
    Tabs: TWordTabs;
    Borders: array[wsTop..wsRight] of TWordBorder;
    { 0 to 8, and 9 for the text of the body }
    Outline: Integer;
    procedure SetSwitch(Prop: TWordParaProp; Value: Boolean);
    { Takes over what the other layer says }
    procedure Apply(const Layer: TWordParaLook);
  end;

  TWordCaps = (wcNone, wcAll, wcSmall);
  TWordVertical = (wvBaseline, wvSuperscript, wvSubscript);

  { Those up to wrEmptyEastAsia are on or off. }
  TWordRunProp = (wrBold, wrItalic, wrStrike, wrVanish, wrBoldCs, wrItalicCs, wrDoubleStrike,
    wrRtl, wrEmptyEastAsia,
    wrSize, wrSizeCs, wrAscii, wrEastAsia, wrCs, wrColor, wrUnderline, wrCaps, wrSpacing, wrKern,
    wrVertical, wrBorder, wrShading, wrHighlight, wrPosition, wrScale, wrEmphasis);
  TWordRunProps = set of TWordRunProp;

  TWordRunLook = record
    Given, IsOn: TWordRunProps;
    Size, SizeCs: Integer;
    { Names of fonts for Latin, East Asian and other letters }
    Ascii, EastAsia, Cs: string;
    { Six hex digits, or "auto" }
    Color: string;
    { The kind of line, or "none" }
    Underline: string;
    UnderlineColor: string;
    Caps: TWordCaps;
    Spacing, Kern, Position, Scale: Integer;
    Vertical: TWordVertical;
    Border: TWordBorder;
    Shading, Highlight: string;
    Emphasis: string;
    procedure SetSwitch(Prop: TWordRunProp; Value: Boolean);
    procedure Apply(const Layer: TWordRunLook);
    function Has(Prop: TWordRunProp): Boolean;
    function HasUnderline: Boolean;
  end;

  TWordMargins = record
    { -1 where nothing is said }
    Top, Left, Bottom, Right: Integer;
    procedure Clear;
    procedure Apply(const Other: TWordMargins);
  end;

const
  SwitchParaProps = [wpBidi..wpAfterAuto];
  SwitchRunProps = [wrBold..wrEmptyEastAsia];
  { Stands in the text of a paragraph for a picture, a note and everything else that is no
    letter }
  ObjectSign = #$EF#$BF#$BC;
  { Word's space before and after paragraphs that come from web pages }
  AutoSpacing = 280;

  PPrOrder: array[0..35] of string = ('w:pStyle', 'w:keepNext', 'w:keepLines',
    'w:pageBreakBefore', 'w:framePr', 'w:widowControl', 'w:numPr', 'w:suppressLineNumbers',
    'w:pBdr', 'w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap',
    'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN', 'w:bidi',
    'w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind', 'w:contextualSpacing',
    'w:mirrorIndents', 'w:suppressOverlap', 'w:jc', 'w:textDirection', 'w:textAlignment',
    'w:textboxTightWrap', 'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr',
    'w:pPrChange');
  RPrOrder: array[0..39] of string = ('w:ins', 'w:del', 'w:rStyle', 'w:rFonts', 'w:b', 'w:bCs',
    'w:i', 'w:iCs', 'w:caps', 'w:smallCaps', 'w:strike', 'w:dstrike', 'w:outline', 'w:shadow',
    'w:emboss', 'w:imprint', 'w:noProof', 'w:snapToGrid', 'w:vanish', 'w:webHidden', 'w:color',
    'w:spacing', 'w:w', 'w:kern', 'w:position', 'w:sz', 'w:szCs', 'w:highlight', 'w:u',
    'w:effect', 'w:bdr', 'w:shd', 'w:fitText', 'w:vertAlign', 'w:rtl', 'w:cs', 'w:em', 'w:lang',
    'w:eastAsianLayout', 'w:specVanish');
  TblPrOrder: array[0..16] of string = ('w:tblStyle', 'w:tblpPr', 'w:tblOverlap',
    'w:bidiVisual', 'w:tblStyleRowBandSize', 'w:tblStyleColBandSize', 'w:tblW', 'w:jc',
    'w:tblCellSpacing', 'w:tblInd', 'w:tblBorders', 'w:shd', 'w:tblLayout', 'w:tblCellMar',
    'w:tblLook', 'w:tblCaption', 'w:tblPrChange');
  TcPrOrder: array[0..15] of string = ('w:cnfStyle', 'w:tcW', 'w:gridSpan', 'w:hMerge',
    'w:vMerge', 'w:tcBorders', 'w:shd', 'w:noWrap', 'w:tcMar', 'w:textDirection', 'w:tcFitText',
    'w:vAlign', 'w:hideMark', 'w:cellIns', 'w:cellDel', 'w:tcPrChange');
  SectPrOrder: array[0..21] of string = ('w:headerReference', 'w:footerReference',
    'w:footnotePr', 'w:endnotePr', 'w:type', 'w:pgSz', 'w:pgMar', 'w:paperSrc', 'w:pgBorders',
    'w:lnNumType', 'w:pgNumType', 'w:cols', 'w:formProt', 'w:vAlign', 'w:noEndnote', 'w:titlePg',
    'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid', 'w:printerSettings',
    'w:sectPrChange');

{ The whole number that a text begins with. False when there is none. }
function ReadWhole(const Text: string; out Value: Integer): Boolean;
function WholeOf(const Text: string; Default: Integer): Integer;
{ The attribute w:val of the element Name inside of Node. Node may be nil. }
function ValOf(Node: TXmlNode; const Name: string; out Value: string): Boolean; overload;
function ValOf(Node: TXmlNode; const Name: string): string; overload;
function ChildOf(Node: TXmlNode; const Name: string): TXmlNode;
{ A switch such as w:b. False when it is not there at all. }
function SwitchOf(Node: TXmlNode; const Name: string; out Value: Boolean): Boolean;
function IsOnText(const Text: string): Boolean;
function WithoutHash(const Text: string): string;
function IsHexColor(const Text: string): Boolean;
function ReadTabs(PPr: TXmlNode; out Tabs: TWordTabs): Boolean;
{ The tabs of Over on top of those of Base }
function MergeTabs(const Base, Over: TWordTabs): TWordTabs;
function ReadMargins(Node: TXmlNode): TWordMargins;
function BandSizeOf(TblPr: TXmlNode): Integer;
{ Letters of UTF-8 }
function CharLength(const Text: string; At: Integer): Integer;
function CodePointAt(const Text: string; At: Integer): LongWord;
function IsHangul(Code: LongWord): Boolean;
{ Signs that stand in the font for East Asian text }
function IsEastAsian(Code: LongWord): Boolean;
function IsRightToLeft(Code: LongWord): Boolean;

implementation

function TWordBorder.IsGiven: Boolean;
begin
  Result := Style <> '';
end;

function TWordBorder.IsDrawn: Boolean;
begin
  Result := (Style <> '') and (Style <> 'none') and (Style <> 'nil');
end;

procedure TWordParaLook.SetSwitch(Prop: TWordParaProp; Value: Boolean);
begin
  Include(Given, Prop);
  if Value then
    Include(IsOn, Prop)
  else
    Exclude(IsOn, Prop);
end;

procedure TWordParaLook.Apply(const Layer: TWordParaLook);
var
  Side: TWordSide;
begin
  Given := Given + Layer.Given;
  IsOn := IsOn - (Layer.Given * SwitchParaProps) + (Layer.IsOn * Layer.Given);
  if wpAlign in Layer.Given then Align := Layer.Align;
  if wpLeft in Layer.Given then Left := Layer.Left;
  if wpRight in Layer.Given then Right := Layer.Right;
  if wpFirst in Layer.Given then First := Layer.First;
  if wpLeftChars in Layer.Given then LeftChars := Layer.LeftChars;
  if wpRightChars in Layer.Given then RightChars := Layer.RightChars;
  { The first line has one indent, whichever way it is written. }
  if [wpFirstChars, wpHangingChars] * Layer.Given <> [] then
  begin
    FirstChars := 0;
    HangingChars := 0;
    if wpFirstChars in Layer.Given then FirstChars := Layer.FirstChars;
    if wpHangingChars in Layer.Given then HangingChars := Layer.HangingChars;
  end;
  if wpBefore in Layer.Given then Before := Layer.Before;
  if wpAfter in Layer.Given then After := Layer.After;
  if wpLine in Layer.Given then
  begin
    Line := Layer.Line;
    LineRule := Layer.LineRule;
  end;
  if wpShading in Layer.Given then Shading := Layer.Shading;
  if wpTabs in Layer.Given then Tabs := MergeTabs(Tabs, Layer.Tabs);
  if wpOutline in Layer.Given then Outline := Layer.Outline;
  for Side := wsTop to wsRight do
    if Layer.Borders[Side].IsGiven then
      Borders[Side] := Layer.Borders[Side];
end;

procedure TWordRunLook.SetSwitch(Prop: TWordRunProp; Value: Boolean);
begin
  Include(Given, Prop);
  if Value then
    Include(IsOn, Prop)
  else
    Exclude(IsOn, Prop);
end;

procedure TWordRunLook.Apply(const Layer: TWordRunLook);
begin
  Given := Given + Layer.Given;
  IsOn := IsOn - (Layer.Given * SwitchRunProps) + (Layer.IsOn * Layer.Given);
  if wrSize in Layer.Given then Size := Layer.Size;
  if wrSizeCs in Layer.Given then SizeCs := Layer.SizeCs;
  if wrAscii in Layer.Given then Ascii := Layer.Ascii;
  if wrEastAsia in Layer.Given then EastAsia := Layer.EastAsia;
  if wrCs in Layer.Given then Cs := Layer.Cs;
  if wrColor in Layer.Given then Color := Layer.Color;
  if wrUnderline in Layer.Given then
  begin
    Underline := Layer.Underline;
    UnderlineColor := Layer.UnderlineColor;
  end;
  if wrCaps in Layer.Given then Caps := Layer.Caps;
  if wrSpacing in Layer.Given then Spacing := Layer.Spacing;
  if wrKern in Layer.Given then Kern := Layer.Kern;
  if wrVertical in Layer.Given then Vertical := Layer.Vertical;
  if wrBorder in Layer.Given then Border := Layer.Border;
  if wrShading in Layer.Given then Shading := Layer.Shading;
  if wrHighlight in Layer.Given then Highlight := Layer.Highlight;
  if wrPosition in Layer.Given then Position := Layer.Position;
  if wrScale in Layer.Given then Scale := Layer.Scale;
  if wrEmphasis in Layer.Given then Emphasis := Layer.Emphasis;
end;

function TWordRunLook.Has(Prop: TWordRunProp): Boolean;
begin
  Result := Prop in IsOn;
end;

function TWordRunLook.HasUnderline: Boolean;
begin
  Result := (Underline <> '') and (Underline <> 'none');
end;

procedure TWordMargins.Clear;
begin
  Top := -1;
  Left := -1;
  Bottom := -1;
  Right := -1;
end;

procedure TWordMargins.Apply(const Other: TWordMargins);
begin
  if Other.Top >= 0 then Top := Other.Top;
  if Other.Left >= 0 then Left := Other.Left;
  if Other.Bottom >= 0 then Bottom := Other.Bottom;
  if Other.Right >= 0 then Right := Other.Right;
end;

function ReadWhole(const Text: string; out Value: Integer): Boolean;
var
  I: Integer;
  Sum: Int64;
  Minus: Boolean;
begin
  Value := 0;
  I := 1;
  while (I <= Length(Text)) and (Text[I] in [' ', #9, #10, #13]) do
    Inc(I);
  Minus := (I <= Length(Text)) and (Text[I] = '-');
  if (I <= Length(Text)) and (Text[I] in ['-', '+']) then
    Inc(I);
  Result := (I <= Length(Text)) and (Text[I] in ['0'..'9']);
  Sum := 0;
  while (I <= Length(Text)) and (Text[I] in ['0'..'9']) do
  begin
    { Nothing in a document is that large. }
    if Sum < 100000000 then
      Sum := Sum * 10 + Ord(Text[I]) - Ord('0');
    Inc(I);
  end;
  if Minus then
    Sum := -Sum;
  Value := Sum;
end;

function WholeOf(const Text: string; Default: Integer): Integer;
begin
  if not ReadWhole(Text, Result) then
    Result := Default;
end;

function ChildOf(Node: TXmlNode; const Name: string): TXmlNode;
begin
  Result := nil;
  if Node <> nil then
    Result := Node.Child(Name);
end;

function ValOf(Node: TXmlNode; const Name: string; out Value: string): Boolean;
var
  Child: TXmlNode;
begin
  Value := '';
  Child := ChildOf(Node, Name);
  Result := (Child <> nil) and Child.Has('w:val');
  if Result then
    Value := Child.Attribute('w:val');
end;

function ValOf(Node: TXmlNode; const Name: string): string;
begin
  ValOf(Node, Name, Result);
end;

function IsOnText(const Text: string): Boolean;
begin
  Result := not (SameText(Text, '0') or SameText(Text, 'false') or SameText(Text, 'none') or
    SameText(Text, 'off'));
end;

function SwitchOf(Node: TXmlNode; const Name: string; out Value: Boolean): Boolean;
var
  Child: TXmlNode;
begin
  Value := False;
  Child := ChildOf(Node, Name);
  Result := Child <> nil;
  if Result then
    Value := not Child.Has('w:val') or IsOnText(Child.Attribute('w:val'));
end;

function WithoutHash(const Text: string): string;
begin
  Result := Trim(Text);
  if Copy(Result, 1, 1) = '#' then
    Delete(Result, 1, 1);
end;

function IsHexColor(const Text: string): Boolean;
var
  C: Char;
begin
  Result := Length(Text) = 6;
  for C in Text do
    if not (C in ['0'..'9', 'a'..'f', 'A'..'F']) then
      Exit(False);
end;

function ReadTabs(PPr: TXmlNode; out Tabs: TWordTabs): Boolean;
const
  Kinds: array[TWordTabKind] of string = ('left', 'center', 'right', 'decimal', 'bar', 'clear');
  Leaders: array[TWordLeader] of string = ('none', 'dot', 'hyphen', 'underscore', 'heavy',
    'middleDot');
var
  Node, Item: TXmlNode;
  Tab: TWordTab;
  Kind: TWordTabKind;
  Leader: TWordLeader;
begin
  Tabs := nil;
  Node := ChildOf(PPr, 'w:tabs');
  if Node <> nil then
    for Item in Node.Items do
      if (Item.Name = 'w:tab') and ReadWhole(Item.Attribute('w:pos'), Tab.Pos) then
      begin
        Tab.Kind := wtLeft;
        for Kind := Low(Kind) to High(Kind) do
          if Item.Attribute('w:val') = Kinds[Kind] then
            Tab.Kind := Kind;
        if Item.Attribute('w:val') = 'end' then
          Tab.Kind := wtRight;
        Tab.Leader := wdNone;
        for Leader := Low(Leader) to High(Leader) do
          if Item.Attribute('w:leader') = Leaders[Leader] then
            Tab.Leader := Leader;
        SetLength(Tabs, Length(Tabs) + 1);
        Tabs[High(Tabs)] := Tab;
      end;
  Result := Tabs <> nil;
end;

function MergeTabs(const Base, Over: TWordTabs): TWordTabs;
var
  I, J: Integer;
  Tab: TWordTab;
  Found: Boolean;

  procedure Put(const Tab: TWordTab);
  var
    At, K: Integer;
  begin
    At := Length(Result);
    while (At > 0) and (Result[At - 1].Pos > Tab.Pos) do
      Dec(At);
    SetLength(Result, Length(Result) + 1);
    for K := High(Result) downto At + 1 do
      Result[K] := Result[K - 1];
    Result[At] := Tab;
  end;

begin
  Result := nil;
  for I := 0 to High(Base) do
  begin
    Found := False;
    for J := 0 to High(Over) do
      if Over[J].Pos = Base[I].Pos then
        Found := True;
    if not Found then
      Put(Base[I]);
  end;
  for Tab in Over do
    if Tab.Kind <> wtClear then
      Put(Tab);
end;

function ReadMargins(Node: TXmlNode): TWordMargins;

  function One(const Name: string): Integer;
  var
    Item: TXmlNode;
  begin
    Result := -1;
    Item := ChildOf(Node, Name);
    if (Item = nil) or (Item.Attribute('w:type', 'dxa') <> 'dxa') or
      not ReadWhole(Item.Attribute('w:w'), Result) then
      Result := -1;
  end;

  function Side(const Name, Other: string): Integer;
  begin
    Result := One(Name);
    if (Result < 0) and (Other <> '') then
      Result := One(Other);
  end;

begin
  Result.Clear;
  if Node = nil then Exit;
  Result.Top := Side('w:top', '');
  Result.Left := Side('w:left', 'w:start');
  Result.Bottom := Side('w:bottom', '');
  Result.Right := Side('w:right', 'w:end');
end;

function BandSizeOf(TblPr: TXmlNode): Integer;
begin
  Result := WholeOf(ValOf(TblPr, 'w:tblStyleRowBandSize'), 0);
  if Result < 0 then
    Result := 0;
end;

function CharLength(const Text: string; At: Integer): Integer;
begin
  if (At < 1) or (At > Length(Text)) then
    Exit(0);
  case Text[At] of
    #$F0..#$FF: Result := 4;
    #$E0..#$EF: Result := 3;
    #$C0..#$DF: Result := 2;
  else
    Result := 1;
  end;
  if At + Result - 1 > Length(Text) then
    Result := Length(Text) - At + 1;
end;

function CodePointAt(const Text: string; At: Integer): LongWord;
var
  Size, I: Integer;
begin
  Size := CharLength(Text, At);
  if Size = 0 then
    Exit(0);
  Result := Ord(Text[At]);
  case Size of
    2: Result := Result and $1F;
    3: Result := Result and $0F;
    4: Result := Result and $07;
  end;
  for I := 1 to Size - 1 do
    Result := Result shl 6 or LongWord(Ord(Text[At + I]) and $3F);
end;

function IsHangul(Code: LongWord): Boolean;
begin
  Result := (Code >= $AC00) and (Code <= $D7A3) or (Code >= $1100) and (Code <= $11FF) or
    (Code >= $3130) and (Code <= $318F);
end;

function IsEastAsian(Code: LongWord): Boolean;
begin
  Result := (Code >= $1100) and (Code <= $11FF) or (Code >= $2E80) and (Code <= $A4CF) or
    (Code >= $AC00) and (Code <= $D7FF) or (Code >= $F900) and (Code <= $FAFF) or
    (Code >= $FE30) and (Code <= $FE4F) or (Code >= $FF00) and (Code <= $FFEF) or
    (Code >= $20000) and (Code <= $3FFFF);
end;

function IsRightToLeft(Code: LongWord): Boolean;
begin
  Result := (Code >= $0590) and (Code <= $08FF) or (Code >= $FB1D) and (Code <= $FDFF) or
    (Code >= $FE70) and (Code <= $FEFE);
end;

end.
