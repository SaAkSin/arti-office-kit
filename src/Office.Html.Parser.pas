{ Reads HTML into a tree the way browsers do, and remembers where each element stands in the text.
  Written after parse5 8.0.1 (dist/tokenizer/index.js, dist/parser/index.js,
  dist/parser/open-element-stack.js, dist/parser/formatting-element-list.js and dist/common), by
  Ivan Nikulin and others, MIT, see NOTICE. The names of the steps are those of the HTML standard.

  Errors are not counted. Positions count bytes from 0. }
unit Office.Html.Parser;

{$mode delphi}{$H+}

interface

type
  THtmlTag = (
    tgUnknown, tgA, tgAddress, tgAnnotationXml, tgApplet, tgArea, tgArticle, tgAside, tgB, tgBase,
    tgBasefont, tgBgsound, tgBig, tgBlockquote, tgBody, tgBr, tgButton, tgCaption, tgCenter,
    tgCode, tgCol, tgColgroup, tgDd, tgDesc, tgDetails, tgDialog, tgDir, tgDiv, tgDl, tgDt, tgEm,
    tgEmbed, tgFieldset, tgFigcaption, tgFigure, tgFont, tgFooter, tgForeignObject, tgForm,
    tgFrame, tgFrameset, tgH1, tgH2, tgH3, tgH4, tgH5, tgH6, tgHead, tgHeader, tgHgroup, tgHr,
    tgHtml, tgI, tgImg, tgImage, tgInput, tgIframe, tgKeygen, tgLabel, tgLi, tgLink, tgListing,
    tgMain, tgMalignmark, tgMarquee, tgMath, tgMenu, tgMeta, tgMglyph, tgMi, tgMo, tgMn, tgMs,
    tgMtext, tgNav, tgNobr, tgNoframes, tgNoembed, tgNoscript, tgObject, tgOl, tgOptgroup,
    tgOption, tgP, tgParam, tgPlaintext, tgPre, tgRb, tgRp, tgRt, tgRtc, tgRuby, tgS, tgScript,
    tgSearch, tgSection, tgSelect, tgSource, tgSmall, tgSpan, tgStrike, tgStrong, tgStyle, tgSub,
    tgSummary, tgSup, tgTable, tgTbody, tgTemplate, tgTextarea, tgTfoot, tgTd, tgTh, tgThead,
    tgTitle, tgTr, tgTrack, tgTt, tgU, tgUl, tgSvg, tgVar, tgWbr, tgXmp);
  THtmlTags = set of THtmlTag;

  THtmlNodeKind = (hkDocument, hkElement, hkText, hkComment, hkFragment);
  THtmlSpace = (hsHtml, hsSvg, hsMathMl);

  { The value is as the text has it: HtmlDecode gives what it says. }
  THtmlAttr = record
    Name, Value: string;
    { From the first letter of the name to the end of the value }
    First, Last: Integer;
  end;
  THtmlAttrs = array of THtmlAttr;

  THtmlNode = class
  private
    FItems: array of THtmlNode;
    FCount: Integer;
    function GetItem(Index: Integer): THtmlNode;
    function IndexOf(Node: THtmlNode): Integer;
    procedure Insert(Index: Integer; Node: THtmlNode);
    procedure Append(Node: THtmlNode);
    procedure Detach;
  public
    Kind: THtmlNodeKind;
    Name: string;
    Tag: THtmlTag;
    Space: THtmlSpace;
    Attrs: THtmlAttrs;
    Parent: THtmlNode;
    { What is in a template }
    Content: THtmlNode;
    { Of a text, as the source has it }
    Value: string;
    { False when the text does not name it }
    HasPlace: Boolean;
    { The start tag, or the whole text }
    Start, StartEnd: Integer;
    HasEndTag: Boolean;
    EndStart, EndEnd: Integer;
    { Where it ends }
    Finish: Integer;
    property Count: Integer read FCount;
    property Items[Index: Integer]: THtmlNode read GetItem; default;
  end;

  { A tree, which owns its nodes }
  THtmlTree = class
  private
    FNodes: array of THtmlNode;
    FCount: Integer;
    FRoot: THtmlNode;
    function NewNode(Kind: THtmlNodeKind): THtmlNode;
  public
    constructor Create(const Text: string);
    { A piece of a page. What it consists of are the items of Root. }
    constructor CreateFragment(const Text: string);
    destructor Destroy; override;
    property Root: THtmlNode read FRoot;
  end;

function HtmlTagOf(const Name: string): THtmlTag;
{ Puts characters in the place of references such as &amp;. Attributes keep some that lack the
  semicolon. }
function HtmlDecode(const Text: string; IsAttribute: Boolean = False): string;

implementation

uses
  SysUtils, Office.Json, Office.Markdown.Inline;

type
  TTokenKind = (tkChars, tkNull, tkBlank, tkComment, tkDoctype, tkStart, tkEnd, tkEof);

  TToken = class
    Kind: TTokenKind;
    Name: string;
    Tag: THtmlTag;
    SelfClosing: Boolean;
    Attrs: THtmlAttrs;
    First, Last: Integer;
    { Characters: whether the first is a line feed, and whether there are more }
    IsLine, HasMore: Boolean;
    { Doctypes }
    PublicId, SystemId: string;
    HasPublic, HasSystem, IsQuirky: Boolean;
  end;

  TTextState = (xsData, xsRcData, xsRawText, xsScript, xsEscaped, xsDoubleEscaped, xsPlain,
    xsCData);

  TInsertion = (imInitial, imBeforeHtml, imBeforeHead, imInHead, imAfterHead, imInBody, imText,
    imInTable, imInTableText, imInCaption, imInColumnGroup, imInTableBody, imInRow, imInCell,
    imInSelect, imInSelectInTable, imInTemplate, imAfterBody, imInFrameset, imAfterFrameset,
    imAfterAfterBody, imAfterAfterFrameset);

  { An entry of the list of active formatting elements. No element: a marker. }
  TEntry = class
    Element: THtmlNode;
    Token: TToken;
  end;

  TParser = class
  private
    FTree: THtmlTree;
    FText: string;
    { Tokens }
    FTokens: array of TToken;
    FTokenCount: Integer;
    FPos, FLength: Integer;
    FState: TTextState;
    FLastStart: string;
    FChars: TToken;
    FHasChars: Boolean;
    { Where the next characters begin }
    FPlace: Integer;
    FEnded: Boolean;
    { The tree }
    FMode, FOldMode: TInsertion;
    FTemplates: array of TInsertion;
    FStack: array of THtmlNode;
    FTags: array of THtmlTag;
    FTop, FTemplateCount: Integer;
    FEntries: array of TEntry;
    FAllEntries: array of TEntry;
    FBookmark: TEntry;
    FHead, FForm: THtmlNode;
    FCurrent: TToken;
    FIsFragment, FNotHtml, FInForeign, FFramesetOk, FSkipLine, FFosters, FIsQuirks: Boolean;
    FPending: array of TToken;
    FHasPendingText: Boolean;
    { Tokens }
    function NewToken(Kind: TTokenKind): TToken;
    function Ch(At: Integer): Char; inline;
    procedure Chars(Kind: TTokenKind; At, Next: Integer);
    procedure Flush(Finish: Integer);
    procedure Finished(Token: TToken);
    procedure Reference;
    function ReadTag(IsEnd: Boolean; Start: Integer): Boolean;
    function EndTagHere: Boolean;
    procedure ReadComment(Start: Integer; IsBogus: Boolean);
    procedure ReadMarkup;
    procedure ReadDoctype;
    procedure ReadLess;
    procedure ReadScript;
    procedure Run;
    procedure Process(Token: TToken);
    { The stack of open elements }
    function Current: THtmlNode; inline;
    function CurrentTag: THtmlTag; inline;
    function IsInTemplate: Boolean; inline;
    procedure SetContext;
    procedure Push(Element: THtmlNode; Tag: THtmlTag);
    procedure Popped(Element: THtmlNode; IsTop: Boolean);
    procedure Pop;
    procedure Shorten(Count: Integer);
    procedure RemoveOpen(Element: THtmlNode);
    function StackIndex(Element: THtmlNode): Integer;
    procedure PopUntil(Tag: THtmlTag);
    function IndexOfTags(const Tags: THtmlTags): Integer;
    procedure ClearBackTo(const Tags: THtmlTags);
    function InScope(Tag: THtmlTag; const Limits: THtmlTags): Boolean;
    function HasInScope(Tag: THtmlTag): Boolean;
    function HasInButtonScope(Tag: THtmlTag): Boolean;
    function HasHeadingInScope: Boolean;
    function HasInTableScope(Tag: THtmlTag): Boolean;
    function HasTableBodyInScope: Boolean;
    function HasInSelectScope(Tag: THtmlTag): Boolean;
    procedure Imply(const Tags: THtmlTags; Except_: THtmlTag = tgUnknown);
    function BodyOnStack: THtmlNode;
    { Formatting elements }
    function NewEntry(Element: THtmlNode; Token: TToken): TEntry;
    procedure InsertEntry(Index: Integer; Entry: TEntry);
    procedure RemoveEntry(Entry: TEntry);
    procedure PushFormat(Token: TToken);
    procedure ClearToMarker;
    function EntryOf(Element: THtmlNode): TEntry;
    function EntryNamed(const Name: string): TEntry;
    procedure Reconstruct;
    procedure Adopt(Token: TToken);
    { Nodes }
    function NewElement(Token: TToken; Space: THtmlSpace): THtmlNode;
    function Holder: THtmlNode;
    function ShouldFoster: Boolean;
    procedure FosterPlace(out Parent, Before: THtmlNode);
    procedure Foster(Element: THtmlNode);
    procedure Attach(Element: THtmlNode; Token: TToken);
    procedure AppendElement(Token: TToken; Space: THtmlSpace = hsHtml);
    procedure InsertElement(Token: TToken; Space: THtmlSpace = hsHtml);
    procedure InsertFake(const Name: string; Tag: THtmlTag);
    procedure InsertChars(Token: TToken);
    procedure AppendComment(Token: TToken; Parent: THtmlNode);
    procedure SetFinish(Element: THtmlNode; Token: TToken);
    function IsIntegration(Element: THtmlNode; Tag: THtmlTag; OnlyHtml: Boolean = False): Boolean;
    procedure CloseP;
    procedure CloseCell;
    procedure ResetMode;
    procedure ToText(Token: TToken; State: TTextState);
    procedure StopParsing(Token: TToken);
    { Insertion modes }
    procedure StartTag(Token: TToken);
    procedure StartOutside(Token: TToken);
    procedure EndTag(Token: TToken);
    procedure EndOutside(Token: TToken);
    procedure AtEof(Token: TToken);
    procedure StartForeign(Token: TToken);
    procedure EndForeign(Token: TToken);
    procedure PopToHtml;
    procedure InHead(Token: TToken);
    procedure EndTemplate;
    procedure InBody(Token: TToken);
    procedure StartInBody(Token: TToken);
    procedure EndInBody(Token: TToken);
    procedure EndGeneric(Token: TToken);
    procedure InTable(Token: TToken);
    procedure FosterInBody(Token: TToken);
    procedure TableChars(Token: TToken);
    procedure PendChars(Token: TToken);
    procedure InTableText(Token: TToken);
    procedure InColumnGroup(Token: TToken);
    procedure InTableBody(Token: TToken);
    procedure InRow(Token: TToken);
    procedure StartInSelect(Token: TToken);
    procedure EndInSelect(Token: TToken);
    procedure StartInTemplate(Token: TToken);
    procedure EndAfterBody(Token: TToken);
  public
    constructor Create(Tree: THtmlTree; const Text: string; IsFragment: Boolean);
    destructor Destroy; override;
  end;

const
  TagNames: array[THtmlTag] of string = (
    '', 'a', 'address', 'annotation-xml', 'applet', 'area', 'article', 'aside', 'b', 'base',
    'basefont', 'bgsound', 'big', 'blockquote', 'body', 'br', 'button', 'caption', 'center',
    'code', 'col', 'colgroup', 'dd', 'desc', 'details', 'dialog', 'dir', 'div', 'dl', 'dt', 'em',
    'embed', 'fieldset', 'figcaption', 'figure', 'font', 'footer', 'foreignObject', 'form',
    'frame', 'frameset', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'head', 'header', 'hgroup', 'hr',
    'html', 'i', 'img', 'image', 'input', 'iframe', 'keygen', 'label', 'li', 'link', 'listing',
    'main', 'malignmark', 'marquee', 'math', 'menu', 'meta', 'mglyph', 'mi', 'mo', 'mn', 'ms',
    'mtext', 'nav', 'nobr', 'noframes', 'noembed', 'noscript', 'object', 'ol', 'optgroup',
    'option', 'p', 'param', 'plaintext', 'pre', 'rb', 'rp', 'rt', 'rtc', 'ruby', 's', 'script',
    'search', 'section', 'select', 'source', 'small', 'span', 'strike', 'strong', 'style', 'sub',
    'summary', 'sup', 'table', 'tbody', 'template', 'textarea', 'tfoot', 'td', 'th', 'thead',
    'title', 'tr', 'track', 'tt', 'u', 'ul', 'svg', 'var', 'wbr', 'xmp');

  Special: THtmlTags = [
    tgAddress, tgApplet, tgArea, tgArticle, tgAside, tgBase, tgBasefont, tgBgsound, tgBlockquote,
    tgBody, tgBr, tgButton, tgCaption, tgCenter, tgCol, tgColgroup, tgDd, tgDetails, tgDir, tgDiv,
    tgDl, tgDt, tgEmbed, tgFieldset, tgFigcaption, tgFigure, tgFooter, tgForm, tgFrame,
    tgFrameset, tgH1, tgH2, tgH3, tgH4, tgH5, tgH6, tgHead, tgHeader, tgHgroup, tgHr, tgHtml,
    tgIframe, tgImg, tgInput, tgLi, tgLink, tgListing, tgMain, tgMarquee, tgMenu, tgMeta, tgNav,
    tgNoembed, tgNoframes, tgNoscript, tgObject, tgOl, tgP, tgParam, tgPlaintext, tgPre, tgScript,
    tgSection, tgSelect, tgSource, tgStyle, tgSummary, tgTable, tgTbody, tgTd, tgTemplate,
    tgTextarea, tgTfoot, tgTh, tgThead, tgTitle, tgTr, tgTrack, tgUl, tgWbr, tgXmp];

  ExitsForeign: THtmlTags = [
    tgB, tgBig, tgBlockquote, tgBody, tgBr, tgCenter, tgCode, tgDd, tgDiv, tgDl, tgDt, tgEm,
    tgEmbed, tgH1, tgH2, tgH3, tgH4, tgH5, tgH6, tgHead, tgHr, tgI, tgImg, tgLi, tgListing,
    tgMenu, tgMeta, tgNobr, tgOl, tgP, tgPre, tgRuby, tgS, tgSmall, tgSpan, tgStrong, tgStrike,
    tgSub, tgSup, tgTable, tgTt, tgU, tgUl, tgVar];

  SvgNames: array[0..35] of string = (
    'altGlyph', 'altGlyphDef', 'altGlyphItem', 'animateColor', 'animateMotion',
    'animateTransform', 'clipPath', 'feBlend', 'feColorMatrix', 'feComponentTransfer',
    'feComposite', 'feConvolveMatrix', 'feDiffuseLighting', 'feDisplacementMap', 'feDistantLight',
    'feFlood', 'feFuncA', 'feFuncB', 'feFuncG', 'feFuncR', 'feGaussianBlur', 'feImage', 'feMerge',
    'feMergeNode', 'feMorphology', 'feOffset', 'fePointLight', 'feSpecularLighting',
    'feSpotLight', 'feTile', 'feTurbulence', 'foreignObject', 'glyphRef', 'linearGradient',
    'radialGradient', 'textPath');

  QuirkyIds: array[0..54] of string = (
    '+//silmaril//dtd html pro v0r11 19970101//',
    '-//as//dtd html 3.0 aswedit + extensions//',
    '-//advasoft ltd//dtd html 3.0 aswedit + extensions//',
    '-//ietf//dtd html 2.0 level 1//',
    '-//ietf//dtd html 2.0 level 2//',
    '-//ietf//dtd html 2.0 strict level 1//',
    '-//ietf//dtd html 2.0 strict level 2//',
    '-//ietf//dtd html 2.0 strict//',
    '-//ietf//dtd html 2.0//',
    '-//ietf//dtd html 2.1e//',
    '-//ietf//dtd html 3.0//',
    '-//ietf//dtd html 3.2 final//',
    '-//ietf//dtd html 3.2//',
    '-//ietf//dtd html 3//',
    '-//ietf//dtd html level 0//',
    '-//ietf//dtd html level 1//',
    '-//ietf//dtd html level 2//',
    '-//ietf//dtd html level 3//',
    '-//ietf//dtd html strict level 0//',
    '-//ietf//dtd html strict level 1//',
    '-//ietf//dtd html strict level 2//',
    '-//ietf//dtd html strict level 3//',
    '-//ietf//dtd html strict//',
    '-//ietf//dtd html//',
    '-//metrius//dtd metrius presentational//',
    '-//microsoft//dtd internet explorer 2.0 html strict//',
    '-//microsoft//dtd internet explorer 2.0 html//',
    '-//microsoft//dtd internet explorer 2.0 tables//',
    '-//microsoft//dtd internet explorer 3.0 html strict//',
    '-//microsoft//dtd internet explorer 3.0 html//',
    '-//microsoft//dtd internet explorer 3.0 tables//',
    '-//netscape comm. corp.//dtd html//',
    '-//netscape comm. corp.//dtd strict html//',
    '-//o''reilly and associates//dtd html 2.0//',
    '-//o''reilly and associates//dtd html extended 1.0//',
    '-//o''reilly and associates//dtd html extended relaxed 1.0//',
    '-//sq//dtd html 2.0 hotmetal + extensions//',
    '-//softquad software//dtd hotmetal pro 6.0::19990601::extensions to html 4.0//',
    '-//softquad//dtd hotmetal pro 4.0::19971010::extensions to html 4.0//',
    '-//spyglass//dtd html 2.0 extended//',
    '-//sun microsystems corp.//dtd hotjava html//',
    '-//sun microsystems corp.//dtd hotjava strict html//',
    '-//w3c//dtd html 3 1995-03-24//',
    '-//w3c//dtd html 3.2 draft//',
    '-//w3c//dtd html 3.2 final//',
    '-//w3c//dtd html 3.2//',
    '-//w3c//dtd html 3.2s draft//',
    '-//w3c//dtd html 4.0 frameset//',
    '-//w3c//dtd html 4.0 transitional//',
    '-//w3c//dtd html experimental 19960712//',
    '-//w3c//dtd html experimental 970421//',
    '-//w3c//dtd w3 html//',
    '-//w3o//dtd w3 html 3.0//',
    '-//webtechs//dtd mozilla html 2.0//',
    '-//webtechs//dtd mozilla html//');

  Blanks = [' ', #9, #10, #12, #13];
  Letters = ['A'..'Z', 'a'..'z'];

  Implied: THtmlTags = [tgDd, tgDt, tgLi, tgOptgroup, tgOption, tgP, tgRb, tgRp, tgRt, tgRtc];
  ImpliedAll: THtmlTags = [tgDd, tgDt, tgLi, tgOptgroup, tgOption, tgP, tgRb, tgRp, tgRt, tgRtc,
    tgCaption, tgColgroup, tgTbody, tgTd, tgTfoot, tgTh, tgThead, tgTr];
  Scoping: THtmlTags = [tgApplet, tgCaption, tgHtml, tgMarquee, tgObject, tgTable, tgTd,
    tgTemplate, tgTh];
  ScopingMath: THtmlTags = [tgAnnotationXml, tgMi, tgMn, tgMo, tgMs, tgMtext];
  ScopingSvg: THtmlTags = [tgDesc, tgForeignObject, tgTitle];
  Headings: THtmlTags = [tgH1, tgH2, tgH3, tgH4, tgH5, tgH6];
  TableParts: THtmlTags = [tgCaption, tgCol, tgColgroup, tgTbody, tgTd, tgTfoot, tgTh, tgThead,
    tgTr];
  TableStructure: THtmlTags = [tgTable, tgTbody, tgTfoot, tgThead, tgTr];

var
  { The tags in the order of their names }
  Sorted: array of THtmlTag;

procedure SortTags;
var
  Tag, Other: THtmlTag;
  I: Integer;
begin
  SetLength(Sorted, Ord(High(THtmlTag)));
  for Tag := Succ(tgUnknown) to High(THtmlTag) do
  begin
    I := Ord(Tag) - 1;
    while (I > 0) and (TagNames[Sorted[I - 1]] > TagNames[Tag]) do
    begin
      Other := Sorted[I - 1];
      Sorted[I] := Other;
      Dec(I);
    end;
    Sorted[I] := Tag;
  end;
end;

function HtmlTagOf(const Name: string): THtmlTag;
var
  Low_, High_, Middle: Integer;
begin
  Low_ := 0;
  High_ := High(Sorted);
  while Low_ <= High_ do
  begin
    Middle := (Low_ + High_) div 2;
    Result := Sorted[Middle];
    if TagNames[Result] = Name then
      Exit;
    if TagNames[Result] < Name then
      Low_ := Middle + 1
    else
      High_ := Middle - 1;
  end;
  Result := tgUnknown;
end;

{ References }

const
  { These may stand without a semicolon. }
  OldNames = ' AElig AMP Aacute Acirc Agrave Aring Atilde Auml COPY Ccedil ETH Eacute Ecirc ' +
    'Egrave Euml GT Iacute Icirc Igrave Iuml LT Ntilde Oacute Ocirc Ograve Oslash Otilde Ouml ' +
    'QUOT REG THORN Uacute Ucirc Ugrave Uuml Yacute aacute acirc acute aelig agrave amp aring ' +
    'atilde auml brvbar ccedil cedil cent copy curren deg divide eacute ecirc egrave eth euml ' +
    'frac12 frac14 frac34 gt iacute icirc iexcl igrave iquest iuml laquo lt macr micro middot ' +
    'nbsp not ntilde oacute ocirc ograve ordf ordm oslash otilde ouml para plusmn pound quot ' +
    'raquo reg sect shy sup1 sup2 sup3 szlig thorn times uacute ucirc ugrave uml uuml yacute ' +
    'yen yuml ';
  { What the numbers from 128 to 159 stand for }
  OldNumbers: array[$80..$9F] of Word = ($20AC, $81, $201A, $0192, $201E, $2026, $2020, $2021,
    $02C6, $2030, $0160, $2039, $0152, $8D, $017D, $8F, $90, $2018, $2019, $201C, $201D, $2022,
    $2013, $2014, $02DC, $2122, $0161, $203A, $0153, $9D, $017E, $0178);

function HtmlDecode(const Text: string; IsAttribute: Boolean): string;

  { The reference that begins after the ampersand at the place. Size 0: none. }
  function Reference(At: Integer; out Size: Integer): string;
  var
    I, Code, Digit, Base: Integer;
    Name: string;
  begin
    Result := '';
    Size := 0;
    I := At + 1;
    if (I <= Length(Text)) and (Text[I] = '#') then
    begin
      Inc(I);
      Base := 10;
      if (I <= Length(Text)) and (Text[I] in ['x', 'X']) then
      begin
        Base := 16;
        Inc(I);
      end;
      Code := -1;
      while I <= Length(Text) do
      begin
        case Text[I] of
          '0'..'9': Digit := Ord(Text[I]) - 48;
          'a'..'f': Digit := Ord(Text[I]) - 87;
          'A'..'F': Digit := Ord(Text[I]) - 55;
        else
          Digit := 99;
        end;
        if Digit >= Base then
          Break;
        if Code < 0 then
          Code := 0;
        if Code < $200000 then
          Code := Code * Base + Digit;
        Inc(I);
      end;
      if Code < 0 then
        Exit;
      if (I <= Length(Text)) and (Text[I] = ';') then
        Inc(I);
      if (Code = 0) or (Code > $10FFFF) or (Code >= $D800) and (Code < $E000) then
        Code := $FFFD
      else if (Code >= $80) and (Code <= $9F) then
        Code := OldNumbers[Code];
      Size := I - At;
      Exit(Utf8Char(Code));
    end;
    while (I <= Length(Text)) and (I - At < 33) and (Text[I] in Letters + ['0'..'9']) do
      Inc(I);
    Name := Copy(Text, At + 1, I - At - 1);
    if Name = '' then
      Exit;
    if (I <= Length(Text)) and (Text[I] = ';') then
    begin
      Result := DecodeEntities('&' + Name + ';');
      if Result <> '&' + Name + ';' then
      begin
        Size := Length(Name) + 2;
        Exit;
      end;
    end;
    Digit := Length(Name);
    while (Name <> '') and (Pos(' ' + Name + ' ', OldNames) = 0) do
      SetLength(Name, Length(Name) - 1);
    if (Name = '') or IsAttribute and ((Length(Name) < Digit) or (I <= Length(Text)) and
      (Text[I] = '=')) then
      Exit('');
    Result := DecodeEntities('&' + Name + ';');
    Size := Length(Name) + 1;
  end;

var
  I, Start, Size: Integer;
  Part: string;
begin
  if Pos('&', Text) = 0 then
    Exit(Text);
  Result := '';
  I := 1;
  Start := 1;
  while I <= Length(Text) do
  begin
    Size := 0;
    if Text[I] = '&' then
      Part := Reference(I, Size);
    if Size = 0 then
    begin
      Inc(I);
      Continue;
    end;
    Result := Result + Copy(Text, Start, I - Start) + Part;
    Inc(I, Size);
    Start := I;
  end;
  Result := Result + Copy(Text, Start, MaxInt);
end;

{ THtmlNode }

function THtmlNode.GetItem(Index: Integer): THtmlNode;
begin
  Result := FItems[Index];
end;

function THtmlNode.IndexOf(Node: THtmlNode): Integer;
begin
  Result := FCount - 1;
  while (Result >= 0) and (FItems[Result] <> Node) do
    Dec(Result);
end;

procedure THtmlNode.Insert(Index: Integer; Node: THtmlNode);
var
  I: Integer;
begin
  if FCount = Length(FItems) then
    SetLength(FItems, FCount * 2 + 4);
  for I := FCount downto Index + 1 do
    FItems[I] := FItems[I - 1];
  FItems[Index] := Node;
  Inc(FCount);
  Node.Parent := Self;
end;

procedure THtmlNode.Append(Node: THtmlNode);
begin
  Insert(FCount, Node);
end;

procedure THtmlNode.Detach;
var
  I, At: Integer;
begin
  if Parent = nil then
    Exit;
  At := Parent.IndexOf(Self);
  if At >= 0 then
  begin
    for I := At to Parent.FCount - 2 do
      Parent.FItems[I] := Parent.FItems[I + 1];
    Dec(Parent.FCount);
  end;
  Parent := nil;
end;

{ THtmlTree }

constructor THtmlTree.Create(const Text: string);
begin
  inherited Create;
  FRoot := NewNode(hkDocument);
  TParser.Create(Self, Text, False).Free;
end;

constructor THtmlTree.CreateFragment(const Text: string);
begin
  inherited Create;
  FRoot := NewNode(hkDocument);
  TParser.Create(Self, Text, True).Free;
  FRoot := FRoot[0];
  FRoot.Kind := hkFragment;
end;

destructor THtmlTree.Destroy;
var
  I: Integer;
begin
  for I := 0 to FCount - 1 do
    FNodes[I].Free;
  inherited;
end;

function THtmlTree.NewNode(Kind: THtmlNodeKind): THtmlNode;
begin
  Result := THtmlNode.Create;
  Result.Kind := Kind;
  if FCount = Length(FNodes) then
    SetLength(FNodes, FCount * 2 + 64);
  FNodes[FCount] := Result;
  Inc(FCount);
end;

{ Whether a page with this doctype is laid out the old way }
function IsQuirksDoctype(const Name, PublicId, SystemId: string;
  HasPublic, HasSystem: Boolean): Boolean;
var
  I: Integer;
  Id: string;
begin
  if (Name <> 'html') or
    (LowerCase(SystemId) = 'http://www.ibm.com/data/dtd/v11/ibmxhtml1-transitional.dtd') then
    Exit(True);
  Result := False;
  if not HasPublic then
    Exit;
  Id := LowerCase(PublicId);
  if (Id = '-//w3o//dtd w3 html strict 3.0//en//') or (Id = '-/w3c/dtd html 4.0 transitional/en') or
    (Id = 'html') then
    Exit(True);
  for I := 0 to High(QuirkyIds) do
    if Copy(Id, 1, Length(QuirkyIds[I])) = QuirkyIds[I] then
      Exit(True);
  Result := not HasSystem and ((Pos('-//w3c//dtd html 4.01 frameset//', Id) = 1) or
    (Pos('-//w3c//dtd html 4.01 transitional//', Id) = 1));
end;

{ TParser: tokens }

constructor TParser.Create(Tree: THtmlTree; const Text: string; IsFragment: Boolean);
begin
  inherited Create;
  FTree := Tree;
  FText := Text;
  FLength := Length(Text);
  FTop := -1;
  FFramesetOk := True;
  FChars := TToken.Create;
  FIsFragment := IsFragment;
  if IsFragment then
  begin
    InsertFake('html', tgHtml);
    Insert(imInTemplate, FTemplates, 0);
    ResetMode;
  end;
  Run;
end;

destructor TParser.Destroy;
var
  I: Integer;
begin
  for I := 0 to FTokenCount - 1 do
    FTokens[I].Free;
  for I := 0 to High(FAllEntries) do
    FAllEntries[I].Free;
  FChars.Free;
  inherited;
end;

function TParser.NewToken(Kind: TTokenKind): TToken;
begin
  Result := TToken.Create;
  Result.Kind := Kind;
  if FTokenCount = Length(FTokens) then
    SetLength(FTokens, FTokenCount * 2 + 64);
  FTokens[FTokenCount] := Result;
  Inc(FTokenCount);
end;

{ The character at a position, or #0 after the end }
function TParser.Ch(At: Integer): Char;
begin
  if At < FLength then
    Result := FText[At + 1]
  else
    Result := #0;
end;

{ Characters of one kind from At up to Next }
procedure TParser.Chars(Kind: TTokenKind; At, Next: Integer);
begin
  if FHasChars and (FChars.Kind <> Kind) then
  begin
    FPlace := At;
    Flush(At);
  end;
  if FHasChars then
    FChars.HasMore := True
  else
  begin
    FHasChars := True;
    FChars.Kind := Kind;
    FChars.First := FPlace;
    FChars.IsLine := Ch(At) in [#10, #13];
    FChars.HasMore := False;
    if Next - At > 1 then
      FChars.HasMore := not ((Next - At = 2) and (Ch(At) = #13) and (Ch(At + 1) = #10));
  end;
end;

procedure TParser.Flush(Finish: Integer);
begin
  if not FHasChars then
    Exit;
  FHasChars := False;
  FChars.Last := Finish;
  Process(FChars);
end;

{ A token other than characters ends before the position }
procedure TParser.Finished(Token: TToken);
begin
  Flush(Token.First);
  Token.Last := FPos;
  FPlace := FPos;
  Process(Token);
end;

{ An ampersand. Only references to blanks are different from other characters here. }
procedure TParser.Reference;
var
  At, Code, Digit: Integer;
  IsHex: Boolean;
begin
  At := FPos + 1;
  if Ch(At) = '#' then
  begin
    Inc(At);
    IsHex := Ch(At) in ['x', 'X'];
    if IsHex then
      Inc(At);
    Code := -1;
    while True do
    begin
      case Ch(At) of
        '0'..'9': Digit := Ord(Ch(At)) - 48;
        'a'..'f': Digit := Ord(Ch(At)) - 87;
        'A'..'F': Digit := Ord(Ch(At)) - 55;
      else
        Digit := 99;
      end;
      if (Digit > 15) or not IsHex and (Digit > 9) then
        Break;
      if Code < 0 then
        Code := 0;
      if Code < $200000 then
        Code := Code * (10 + 6 * Ord(IsHex)) + Digit;
      Inc(At);
    end;
    if Code >= 0 then
    begin
      if Ch(At) = ';' then
        Inc(At);
      if Code in [9, 10, 12, 32] then
      begin
        Chars(tkBlank, FPos, At);
        FChars.IsLine := FChars.IsLine or (Code = 10) and not FChars.HasMore;
      end
      else
        Chars(tkChars, FPos, At);
      FPos := At;
      Exit;
    end;
  end
  else if (Copy(FText, FPos + 1, 5) = '&Tab;') or (Copy(FText, FPos + 1, 9) = '&NewLine;') then
  begin
    At := FPos + 5 + 4 * Ord(Ch(FPos + 1) = 'N');
    Chars(tkBlank, FPos, At);
    FPos := At;
    Exit;
  end;
  Chars(tkChars, FPos, FPos + 1);
  Inc(FPos);
end;

{ A tag whose name begins at the position. False when the text ends in it. }
function TParser.ReadTag(IsEnd: Boolean; Start: Integer): Boolean;
var
  Token: TToken;
  From, First, Last, I: Integer;
  Name, Value: string;
  Quote: Char;
  IsNew: Boolean;
begin
  Result := False;
  if IsEnd then
    Token := NewToken(tkEnd)
  else
    Token := NewToken(tkStart);
  Token.First := Start;
  From := FPos;
  while (FPos < FLength) and not (Ch(FPos) in Blanks + ['/', '>']) do
    Inc(FPos);
  Token.Name := LowerCase(Copy(FText, From + 1, FPos - From));
  if Pos(#0, Token.Name) > 0 then
    Token.Name := StringReplace(Token.Name, #0, #$EF#$BF#$BD, [rfReplaceAll]);
  while True do
  begin
    while Ch(FPos) in Blanks do
      Inc(FPos);
    if FPos >= FLength then
      Exit;
    if Ch(FPos) = '>' then
      Break;
    if Ch(FPos) = '/' then
    begin
      Inc(FPos);
      if FPos >= FLength then
        Exit;
      if Ch(FPos) = '>' then
      begin
        Token.SelfClosing := True;
        Break;
      end;
      Continue;
    end;
    { An attribute. Its name can begin with an equals sign. }
    From := FPos;
    First := FPos;
    Inc(FPos);
    while (FPos < FLength) and not (Ch(FPos) in Blanks + ['/', '>', '=']) do
      Inc(FPos);
    Name := LowerCase(Copy(FText, From + 1, FPos - From));
    Value := '';
    Last := FPos;
    while Ch(FPos) in Blanks do
      Inc(FPos);
    if Ch(FPos) = '=' then
    begin
      Inc(FPos);
      while Ch(FPos) in Blanks do
        Inc(FPos);
      Quote := Ch(FPos);
      From := FPos;
      if Quote in ['"', ''''] then
      begin
        Inc(FPos);
        while (FPos < FLength) and (Ch(FPos) <> Quote) do
          Inc(FPos);
        Value := Copy(FText, From + 2, FPos - From - 1);
        Inc(FPos);
      end
      else
      begin
        while (FPos < FLength) and not (Ch(FPos) in Blanks + ['>']) do
          Inc(FPos);
        Value := Copy(FText, From + 1, FPos - From);
      end;
      Last := FPos;
    end;
    IsNew := True;
    for I := 0 to High(Token.Attrs) do
      if Token.Attrs[I].Name = Name then
        IsNew := False;
    if IsNew then
    begin
      I := Length(Token.Attrs);
      SetLength(Token.Attrs, I + 1);
      Token.Attrs[I].Name := Name;
      Token.Attrs[I].Value := Value;
      Token.Attrs[I].First := First;
      Token.Attrs[I].Last := Last;
    end;
    if FPos >= FLength then
      Exit;
  end;
  Inc(FPos);
  Token.Tag := HtmlTagOf(Token.Name);
  FState := xsData;
  if not IsEnd then
    FLastStart := Token.Name;
  Finished(Token);
  Result := True;
end;

{ Whether the end tag of the element that holds plain text stands here }
function TParser.EndTagHere: Boolean;
var
  Count: Integer;
begin
  Count := Length(FLastStart);
  Result := (Ch(FPos + 1) = '/') and (Count > 0) and
    (LowerCase(Copy(FText, FPos + 3, Count)) = FLastStart) and
    (Ch(FPos + 2 + Count) in Blanks + ['/', '>']);
end;

{ The position is after what opens the comment }
procedure TParser.ReadComment(Start: Integer; IsBogus: Boolean);
var
  Token: TToken;
  At: Integer;
begin
  Token := NewToken(tkComment);
  Token.First := Start;
  At := FPos;
  if IsBogus then
  begin
    At := Pos('>', FText, FPos + 1);
    if At = 0 then
      FPos := FLength
    else
      FPos := At;
  end
  else if Ch(At) = '>' then
    FPos := At + 1
  else if (Ch(At) = '-') and (Ch(At + 1) = '>') then
    FPos := At + 2
  else
  begin
    while True do
    begin
      At := Pos('--', FText, At + 1);
      if At = 0 then
      begin
        FPos := FLength;
        Break;
      end;
      { At is now the position of the second dash. }
      if Ch(At + 1) = '>' then
      begin
        FPos := At + 2;
        Break;
      end;
      if (Ch(At + 1) = '!') and (Ch(At + 2) = '>') then
      begin
        FPos := At + 3;
        Break;
      end;
    end;
  end;
  Finished(Token);
end;

procedure TParser.ReadDoctype;
var
  Token: TToken;

  procedure Skip;
  begin
    while Ch(FPos) in Blanks do
      Inc(FPos);
  end;

  function Quoted(out Value: string): Boolean;
  var
    Quote: Char;
    From: Integer;
  begin
    Quote := Ch(FPos);
    Result := Quote in ['"', ''''];
    if not Result then
      Exit;
    Inc(FPos);
    From := FPos;
    while (FPos < FLength) and not (Ch(FPos) in [Quote, '>']) do
      Inc(FPos);
    Value := Copy(FText, From + 1, FPos - From);
    if Ch(FPos) = Quote then
      Inc(FPos)
    else
      Token.IsQuirky := True;
  end;

var
  From: Integer;
  Key: string;
begin
  Token := NewToken(tkDoctype);
  { The place of a doctype is that of the text before it. Nobody asks for it. }
  Token.First := FPos;
  Inc(FPos, 9);
  Skip;
  From := FPos;
  while (FPos < FLength) and not (Ch(FPos) in Blanks + ['>']) do
    Inc(FPos);
  Token.Name := LowerCase(Copy(FText, From + 1, FPos - From));
  Token.IsQuirky := Token.Name = '';
  Skip;
  Key := LowerCase(Copy(FText, FPos + 1, 6));
  if Key = 'public' then
  begin
    Inc(FPos, 6);
    Skip;
    Token.HasPublic := Quoted(Token.PublicId);
    if not Token.HasPublic then
      Token.IsQuirky := True
    else
    begin
      Skip;
      Token.HasSystem := Quoted(Token.SystemId);
      if not Token.HasSystem and (Ch(FPos) <> '>') then
        Token.IsQuirky := True;
    end;
  end
  else if Key = 'system' then
  begin
    Inc(FPos, 6);
    Skip;
    Token.HasSystem := Quoted(Token.SystemId);
    if not Token.HasSystem then
      Token.IsQuirky := True;
  end
  else if Ch(FPos) <> '>' then
    Token.IsQuirky := True;
  while (FPos < FLength) and (Ch(FPos) <> '>') do
    Inc(FPos);
  if FPos >= FLength then
    Token.IsQuirky := True
  else
    Inc(FPos);
  Finished(Token);
end;

{ What begins with <! }
procedure TParser.ReadMarkup;
var
  Start: Integer;
begin
  Start := FPos;
  if (Ch(FPos + 2) = '-') and (Ch(FPos + 3) = '-') then
  begin
    Inc(FPos, 4);
    ReadComment(Start, False);
  end
  else if LowerCase(Copy(FText, FPos + 3, 7)) = 'doctype' then
    ReadDoctype
  else if FInForeign and (Copy(FText, FPos + 3, 7) = '[CDATA[') then
  begin
    Inc(FPos, 9);
    FState := xsCData;
  end
  else
  begin
    Inc(FPos, 2);
    ReadComment(Start, True);
  end;
end;

{ A < in ordinary text }
procedure TParser.ReadLess;
var
  Start: Integer;
begin
  Start := FPos;
  if Ch(FPos + 1) in Letters then
  begin
    Inc(FPos);
    if not ReadTag(False, Start) then
      FEnded := True;
    Exit;
  end;
  case Ch(FPos + 1) of
    '!':
      ReadMarkup;
    '?':
      begin
        Inc(FPos);
        ReadComment(Start, True);
      end;
    '/':
      if Ch(FPos + 2) in Letters then
      begin
        Inc(FPos, 2);
        if not ReadTag(True, Start) then
          FEnded := True;
      end
      else if Ch(FPos + 2) = '>' then
        Inc(FPos, 3)
      else if FPos + 2 >= FLength then
      begin
        Chars(tkChars, FPos, FPos + 2);
        Inc(FPos, 2);
      end
      else
      begin
        Inc(FPos, 2);
        ReadComment(Start, True);
      end;
  else
    Chars(tkChars, FPos, FPos + 1);
    Inc(FPos);
  end;
end;

{ The text of a script up to its end tag. A comment in it can hide end tags. }
procedure TParser.ReadScript;

  function IsScriptWord(At: Integer): Boolean;
  begin
    Result := (LowerCase(Copy(FText, At + 1, 6)) = 'script') and
      (Ch(At + 6) in Blanks + ['/', '>']);
  end;

var
  Dashes: Integer;
begin
  Dashes := 0;
  if (FState = xsScript) and (Copy(FText, FPos + 1, 4) = '<!--') then
  begin
    FState := xsEscaped;
    Chars(tkChars, FPos, FPos + 4);
    Inc(FPos, 4);
    Dashes := 2;
  end;
  while FPos < FLength do
  begin
    case Ch(FPos) of
      '-':
        Inc(Dashes);
      '>':
        if (FState <> xsScript) and (Dashes >= 2) then
        begin
          FState := xsScript;
          Dashes := 0;
        end
        else
          Dashes := 0;
      '<':
        begin
          Dashes := 0;
          if FState = xsDoubleEscaped then
          begin
            if (Ch(FPos + 1) = '/') and IsScriptWord(FPos + 2) then
            begin
              FState := xsEscaped;
              Chars(tkChars, FPos, FPos + 9);
              Inc(FPos, 9);
              Continue;
            end;
          end
          else if EndTagHere then
          begin
            Inc(FPos, 2);
            if not ReadTag(True, FPos - 2) then
              FEnded := True;
            Exit;
          end
          else if (FState = xsEscaped) and IsScriptWord(FPos + 1) then
          begin
            FState := xsDoubleEscaped;
            Chars(tkChars, FPos, FPos + 8);
            Inc(FPos, 8);
            Continue;
          end
          else if (FState = xsScript) and (Copy(FText, FPos + 1, 4) = '<!--') then
          begin
            FState := xsEscaped;
            Chars(tkChars, FPos, FPos + 4);
            Inc(FPos, 4);
            Dashes := 2;
            Continue;
          end;
        end;
    else
      Dashes := 0;
    end;
    if Ch(FPos) in Blanks then
      Chars(tkBlank, FPos, FPos + 1)
    else
      Chars(tkChars, FPos, FPos + 1);
    Inc(FPos);
  end;
end;

procedure TParser.Run;
var
  From: Integer;
  Token: TToken;
begin
  while not FEnded and (FPos < FLength) do
  begin
    if FState = xsScript then
    begin
      ReadScript;
      Continue;
    end;
    case Ch(FPos) of
      '<':
        begin
          if FState = xsData then
          begin
            ReadLess;
            Continue;
          end;
          if (FState in [xsRcData, xsRawText]) and EndTagHere then
          begin
            Inc(FPos, 2);
            if not ReadTag(True, FPos - 2) then
              FEnded := True;
            Continue;
          end;
          Chars(tkChars, FPos, FPos + 1);
          Inc(FPos);
        end;
      '&':
        if FState in [xsData, xsRcData] then
          Reference
        else
        begin
          Chars(tkChars, FPos, FPos + 1);
          Inc(FPos);
        end;
      #0:
        begin
          if FState in [xsData, xsCData] then
            Chars(tkNull, FPos, FPos + 1)
          else
            Chars(tkChars, FPos, FPos + 1);
          Inc(FPos);
        end;
      ']':
        if (FState = xsCData) and (Ch(FPos + 1) = ']') and (Ch(FPos + 2) = '>') then
        begin
          Inc(FPos, 3);
          FState := xsData;
        end
        else
        begin
          Chars(tkChars, FPos, FPos + 1);
          Inc(FPos);
        end;
    else
      From := FPos;
      if Ch(FPos) in Blanks then
      begin
        while Ch(FPos) in Blanks do
          Inc(FPos);
        Chars(tkBlank, From, FPos);
      end
      else
      begin
        while (FPos < FLength) and not (Ch(FPos) in Blanks + ['<', '&', #0, ']']) do
          Inc(FPos);
        Chars(tkChars, From, FPos);
      end;
    end;
  end;
  FPos := FLength;
  Flush(FLength);
  Token := NewToken(tkEof);
  Token.First := FLength;
  Token.Last := FLength;
  AtEof(Token);
end;

{ The stack of open elements }

function TParser.Current: THtmlNode;
begin
  if FTop >= 0 then
    Result := FStack[FTop]
  else
    Result := FTree.Root;
end;

function TParser.CurrentTag: THtmlTag;
begin
  if FTop >= 0 then
    Result := FTags[FTop]
  else
    Result := tgUnknown;
end;

function TParser.IsInTemplate: Boolean;
begin
  Result := (CurrentTag = tgTemplate) and (Current.Space = hsHtml);
end;

procedure TParser.SetContext;
begin
  FNotHtml := (FTop >= 0) and (FStack[FTop].Space <> hsHtml);
  FInForeign := FNotHtml and not IsIntegration(FStack[FTop], FTags[FTop]);
end;

procedure TParser.Push(Element: THtmlNode; Tag: THtmlTag);
begin
  Inc(FTop);
  if FTop >= Length(FStack) then
  begin
    SetLength(FStack, FTop * 2 + 32);
    SetLength(FTags, FTop * 2 + 32);
  end;
  FStack[FTop] := Element;
  FTags[FTop] := Tag;
  if IsInTemplate then
    Inc(FTemplateCount);
  if FTop > 0 then
    SetContext;
end;

procedure TParser.Popped(Element: THtmlNode; IsTop: Boolean);
begin
  SetFinish(Element, FCurrent);
  if IsTop then
    SetContext;
end;

procedure TParser.Pop;
var
  Element: THtmlNode;
begin
  Element := Current;
  if (FTemplateCount > 0) and IsInTemplate then
    Dec(FTemplateCount);
  Dec(FTop);
  Popped(Element, True);
end;

procedure TParser.Shorten(Count: Integer);
begin
  while FTop >= Count do
    Pop;
end;

function TParser.StackIndex(Element: THtmlNode): Integer;
begin
  Result := FTop;
  while (Result >= 0) and (FStack[Result] <> Element) do
    Dec(Result);
end;

procedure TParser.RemoveOpen(Element: THtmlNode);
var
  I, At: Integer;
begin
  At := StackIndex(Element);
  if At < 0 then
    Exit;
  if At = FTop then
  begin
    Pop;
    Exit;
  end;
  for I := At to FTop - 1 do
  begin
    FStack[I] := FStack[I + 1];
    FTags[I] := FTags[I + 1];
  end;
  Dec(FTop);
  Popped(Element, False);
end;

procedure TParser.PopUntil(Tag: THtmlTag);
var
  I: Integer;
begin
  I := FTop;
  while (I > 0) and ((FTags[I] <> Tag) or (FStack[I].Space <> hsHtml)) do
    Dec(I);
  if I < 0 then
    I := 0;
  Shorten(I);
end;

function TParser.IndexOfTags(const Tags: THtmlTags): Integer;
begin
  Result := FTop;
  while (Result >= 0) and (not (FTags[Result] in Tags) or (FStack[Result].Space <> hsHtml)) do
    Dec(Result);
end;

procedure TParser.ClearBackTo(const Tags: THtmlTags);
begin
  Shorten(IndexOfTags(Tags) + 1);
end;

function TParser.InScope(Tag: THtmlTag; const Limits: THtmlTags): Boolean;
var
  I: Integer;
begin
  for I := FTop downto 0 do
    case FStack[I].Space of
      hsHtml:
        begin
          if FTags[I] = Tag then
            Exit(True);
          if FTags[I] in Limits then
            Exit(False);
        end;
      hsSvg:
        if FTags[I] in ScopingSvg then
          Exit(False);
      hsMathMl:
        if FTags[I] in ScopingMath then
          Exit(False);
    end;
  Result := True;
end;

function TParser.HasInScope(Tag: THtmlTag): Boolean;
begin
  Result := InScope(Tag, Scoping);
end;

function TParser.HasInButtonScope(Tag: THtmlTag): Boolean;
begin
  Result := InScope(Tag, Scoping + [tgButton]);
end;

function TParser.HasHeadingInScope: Boolean;
var
  I: Integer;
begin
  for I := FTop downto 0 do
    case FStack[I].Space of
      hsHtml:
        begin
          if FTags[I] in Headings then
            Exit(True);
          if FTags[I] in Scoping then
            Exit(False);
        end;
      hsSvg:
        if FTags[I] in ScopingSvg then
          Exit(False);
      hsMathMl:
        if FTags[I] in ScopingMath then
          Exit(False);
    end;
  Result := True;
end;

function TParser.HasInTableScope(Tag: THtmlTag): Boolean;
var
  I: Integer;
begin
  for I := FTop downto 0 do
  begin
    if FStack[I].Space <> hsHtml then
      Continue;
    if FTags[I] = Tag then
      Exit(True);
    if FTags[I] in [tgTable, tgHtml] then
      Exit(False);
  end;
  Result := True;
end;

function TParser.HasTableBodyInScope: Boolean;
var
  I: Integer;
begin
  for I := FTop downto 0 do
  begin
    if FStack[I].Space <> hsHtml then
      Continue;
    if FTags[I] in [tgTbody, tgThead, tgTfoot] then
      Exit(True);
    if FTags[I] in [tgTable, tgHtml] then
      Exit(False);
  end;
  Result := True;
end;

function TParser.HasInSelectScope(Tag: THtmlTag): Boolean;
var
  I: Integer;
begin
  for I := FTop downto 0 do
  begin
    if FStack[I].Space <> hsHtml then
      Continue;
    if FTags[I] = Tag then
      Exit(True);
    if not (FTags[I] in [tgOption, tgOptgroup]) then
      Exit(False);
  end;
  Result := True;
end;

procedure TParser.Imply(const Tags: THtmlTags; Except_: THtmlTag);
begin
  while (CurrentTag in Tags) and (CurrentTag <> Except_) do
    Pop;
end;

function TParser.BodyOnStack: THtmlNode;
begin
  Result := nil;
  if (FTop >= 1) and (FTags[1] = tgBody) then
    Result := FStack[1];
end;

{ Formatting elements. The newest is the first. }

function TParser.NewEntry(Element: THtmlNode; Token: TToken): TEntry;
begin
  Result := TEntry.Create;
  Result.Element := Element;
  Result.Token := Token;
  SetLength(FAllEntries, Length(FAllEntries) + 1);
  FAllEntries[High(FAllEntries)] := Result;
end;

procedure TParser.InsertEntry(Index: Integer; Entry: TEntry);
begin
  Insert(Entry, FEntries, Index);
end;

procedure TParser.RemoveEntry(Entry: TEntry);
var
  I: Integer;
begin
  for I := 0 to High(FEntries) do
    if FEntries[I] = Entry then
    begin
      Delete(FEntries, I, 1);
      Exit;
    end;
end;

{ The element that was just put in }
procedure TParser.PushFormat(Token: TToken);

  function IsSame(Other: THtmlNode): Boolean;
  var
    I, J: Integer;
    Found: Boolean;
  begin
    Result := (Other.Name = Current.Name) and (Other.Space = Current.Space) and
      (Length(Other.Attrs) = Length(Current.Attrs));
    if not Result then
      Exit;
    for I := 0 to High(Other.Attrs) do
    begin
      Found := False;
      for J := 0 to High(Current.Attrs) do
        if (Current.Attrs[J].Name = Other.Attrs[I].Name) and
          (Current.Attrs[J].Value = Other.Attrs[I].Value) then
          Found := True;
      if not Found then
        Exit(False);
    end;
  end;

var
  I, Count: Integer;
begin
  { Not more than three that are the same }
  Count := 0;
  I := 0;
  while (I < Length(FEntries)) and (FEntries[I].Element <> nil) do
  begin
    if IsSame(FEntries[I].Element) then
      Inc(Count);
    if Count >= 3 then
    begin
      Delete(FEntries, I, 1);
      Break;
    end;
    Inc(I);
  end;
  InsertEntry(0, NewEntry(Current, Token));
end;

procedure TParser.ClearToMarker;
var
  I: Integer;
begin
  I := 0;
  while (I < Length(FEntries)) and (FEntries[I].Element <> nil) do
    Inc(I);
  Delete(FEntries, 0, I + 1);
end;

function TParser.EntryOf(Element: THtmlNode): TEntry;
var
  I: Integer;
begin
  for I := 0 to High(FEntries) do
    if FEntries[I].Element = Element then
      Exit(FEntries[I]);
  Result := nil;
end;

{ The one with this name after the last marker }
function TParser.EntryNamed(const Name: string): TEntry;
var
  I: Integer;
begin
  Result := nil;
  for I := 0 to High(FEntries) do
  begin
    if FEntries[I].Element = nil then
      Exit;
    if FEntries[I].Element.Name = Name then
      Exit(FEntries[I]);
  end;
end;

procedure TParser.Reconstruct;
var
  I: Integer;
begin
  I := 0;
  while (I < Length(FEntries)) and (FEntries[I].Element <> nil) and
    (StackIndex(FEntries[I].Element) < 0) do
    Inc(I);
  for I := I - 1 downto 0 do
  begin
    InsertElement(FEntries[I].Token, FEntries[I].Element.Space);
    FEntries[I].Element := Current;
  end;
end;

{ The adoption agency: an end tag of a formatting element that has blocks in it }
procedure TParser.Adopt(Token: TToken);

  function Below(Element: THtmlNode): THtmlNode;
  var
    I: Integer;
  begin
    I := StackIndex(Element) - 1;
    if I >= 0 then
      Result := FStack[I]
    else
      Result := nil;
  end;

  function Copied(Entry: TEntry): THtmlNode;
  begin
    Result := NewElement(Entry.Token, Entry.Element.Space);
  end;

var
  Round_, I, At: Integer;
  Entry, Inner: TEntry;
  Block, Last, Next, Element, New_, Common, Child: THtmlNode;
  IsOver: Boolean;
begin
  for Round_ := 1 to 8 do
  begin
    Entry := EntryNamed(Token.Name);
    if Entry = nil then
    begin
      EndGeneric(Token);
      Exit;
    end;
    if StackIndex(Entry.Element) < 0 then
    begin
      RemoveEntry(Entry);
      Exit;
    end;
    if not HasInScope(Token.Tag) then
      Exit;
    { The outermost special element inside it }
    Block := nil;
    At := FTop;
    while (At >= 0) and (FStack[At] <> Entry.Element) do
    begin
      if (FStack[At].Space = hsHtml) and (FTags[At] in Special) or
        (FStack[At].Space = hsSvg) and (FTags[At] in ScopingSvg) or
        (FStack[At].Space = hsMathMl) and (FTags[At] in ScopingMath) then
        Block := FStack[At];
      Dec(At);
    end;
    if Block = nil then
    begin
      if At < 0 then
        At := 0;
      Shorten(At);
      RemoveEntry(Entry);
      Exit;
    end;
    FBookmark := Entry;
    Last := Block;
    Next := Below(Block);
    I := 0;
    Element := Next;
    while Element <> Entry.Element do
    begin
      Next := Below(Element);
      Inner := EntryOf(Element);
      IsOver := (Inner <> nil) and (I >= 3);
      if (Inner = nil) or IsOver then
      begin
        if IsOver then
          RemoveEntry(Inner);
        RemoveOpen(Element);
      end
      else
      begin
        New_ := Copied(Inner);
        FStack[StackIndex(Inner.Element)] := New_;
        Inner.Element := New_;
        if Last = Block then
          FBookmark := Inner;
        Last.Detach;
        New_.Append(Last);
        Last := New_;
      end;
      Inc(I);
      Element := Next;
    end;
    Common := Below(Entry.Element);
    Last.Detach;
    if Common <> nil then
    begin
      if HtmlTagOf(Common.Name) in TableStructure then
        Foster(Last)
      else
      begin
        if (Common.Tag = tgTemplate) and (Common.Space = hsHtml) then
          Common := Common.Content;
        Common.Append(Last);
      end;
    end;
    New_ := Copied(Entry);
    while Block.Count > 0 do
    begin
      Child := Block[0];
      Child.Detach;
      New_.Append(Child);
    end;
    Block.Append(New_);
    I := 0;
    while (I < Length(FEntries)) and (FEntries[I] <> FBookmark) do
      Inc(I);
    InsertEntry(I, NewEntry(New_, Entry.Token));
    RemoveEntry(Entry);
    RemoveOpen(Entry.Element);
    { After the block on the stack }
    At := StackIndex(Block) + 1;
    Push(New_, Entry.Token.Tag);
    if IsInTemplate then
      Dec(FTemplateCount);
    for I := FTop downto At + 1 do
    begin
      FStack[I] := FStack[I - 1];
      FTags[I] := FTags[I - 1];
    end;
    FStack[At] := New_;
    FTags[At] := Entry.Token.Tag;
    SetContext;
  end;
end;

{ Nodes }

function TParser.NewElement(Token: TToken; Space: THtmlSpace): THtmlNode;
begin
  Result := FTree.NewNode(hkElement);
  Result.Name := Token.Name;
  Result.Tag := Token.Tag;
  Result.Space := Space;
  Result.Attrs := Token.Attrs;
end;

{ Where new nodes go }
function TParser.Holder: THtmlNode;
begin
  Result := Current;
  if IsInTemplate then
    Result := Result.Content;
end;

function TParser.ShouldFoster: Boolean;
begin
  Result := FFosters and (CurrentTag in TableStructure);
end;

procedure TParser.FosterPlace(out Parent, Before: THtmlNode);
var
  I: Integer;
begin
  Before := nil;
  for I := FTop downto 0 do
  begin
    if (FTags[I] = tgTemplate) and (FStack[I].Space = hsHtml) then
    begin
      Parent := FStack[I].Content;
      Exit;
    end;
    if FTags[I] = tgTable then
    begin
      Parent := FStack[I].Parent;
      if Parent <> nil then
        Before := FStack[I]
      else if I > 0 then
        Parent := FStack[I - 1]
      else
        Parent := FTree.Root;
      Exit;
    end;
  end;
  Parent := FStack[0];
end;

procedure TParser.Foster(Element: THtmlNode);
var
  Parent, Before: THtmlNode;
begin
  FosterPlace(Parent, Before);
  if Before <> nil then
    Parent.Insert(Parent.IndexOf(Before), Element)
  else
    Parent.Append(Element);
end;

procedure TParser.Attach(Element: THtmlNode; Token: TToken);
begin
  if Token <> nil then
  begin
    Element.HasPlace := True;
    Element.Start := Token.First;
    Element.StartEnd := Token.Last;
    Element.Finish := Token.Last;
  end;
  if ShouldFoster then
    Foster(Element)
  else
    Holder.Append(Element);
end;

procedure TParser.AppendElement(Token: TToken; Space: THtmlSpace);
begin
  Attach(NewElement(Token, Space), Token);
end;

procedure TParser.InsertElement(Token: TToken; Space: THtmlSpace);
var
  Element: THtmlNode;
begin
  Element := NewElement(Token, Space);
  if (Token.Tag = tgTemplate) and (Space = hsHtml) then
    Element.Content := FTree.NewNode(hkFragment);
  Attach(Element, Token);
  Push(Element, Token.Tag);
end;

procedure TParser.InsertFake(const Name: string; Tag: THtmlTag);
var
  Element: THtmlNode;
begin
  Element := FTree.NewNode(hkElement);
  Element.Name := Name;
  Element.Tag := Tag;
  Attach(Element, nil);
  Push(Element, Tag);
end;

procedure TParser.InsertChars(Token: TToken);
var
  Parent, Before, Text: THtmlNode;
  At: Integer;
  Value: string;
begin
  if ShouldFoster then
    FosterPlace(Parent, Before)
  else
  begin
    Parent := Holder;
    Before := nil;
  end;
  if Before <> nil then
    At := Parent.IndexOf(Before)
  else
    At := Parent.Count;
  if (At > 0) and (Parent[At - 1].Kind = hkText) then
    Text := Parent[At - 1]
  else
  begin
    Text := FTree.NewNode(hkText);
    Parent.Insert(At, Text);
  end;
  if not Text.HasPlace then
  begin
    Text.HasPlace := True;
    Text.Start := Token.First;
  end;
  Text.Finish := Token.Last;
  Value := Copy(FText, Token.First + 1, Token.Last - Token.First);
  { An end tag without a name is nothing. }
  if (FMode <> imText) and (Pos('</>', Value) > 0) then
    Value := StringReplace(Value, '</>', '', [rfReplaceAll]);
  Text.Value := Text.Value + Value;
end;

procedure TParser.AppendComment(Token: TToken; Parent: THtmlNode);
var
  Node: THtmlNode;
begin
  Node := FTree.NewNode(hkComment);
  Node.Start := Token.First;
  Node.Finish := Token.Last;
  Parent.Append(Node);
end;

procedure TParser.SetFinish(Element: THtmlNode; Token: TToken);
begin
  if not Element.HasPlace or (Token = nil) then
    Exit;
  if (Token.Kind = tkEnd) and (Token.Name = Element.Name) then
  begin
    Element.HasEndTag := True;
    Element.EndStart := Token.First;
    Element.EndEnd := Token.Last;
    Element.Finish := Token.Last;
  end
  else
    Element.Finish := Token.First;
end;

{ Whether the contents of a foreign element are HTML again }
function TParser.IsIntegration(Element: THtmlNode; Tag: THtmlTag; OnlyHtml: Boolean): Boolean;
var
  I: Integer;
  Value: string;
begin
  Result := (Element.Space = hsSvg) and (Tag in ScopingSvg);
  if Result or (Element.Space <> hsMathMl) then
    Exit;
  if Tag = tgAnnotationXml then
  begin
    for I := 0 to High(Element.Attrs) do
      if Element.Attrs[I].Name = 'encoding' then
      begin
        Value := LowerCase(Element.Attrs[I].Value);
        Exit((Value = 'text/html') or (Value = 'application/xhtml+xml'));
      end;
    Exit;
  end;
  Result := not OnlyHtml and (Tag in ScopingMath);
end;

procedure TParser.CloseP;
begin
  if not HasInButtonScope(tgP) then
    Exit;
  Imply(ImpliedAll, tgP);
  PopUntil(tgP);
end;

procedure TParser.CloseCell;
var
  I: Integer;
begin
  Imply(Implied);
  I := IndexOfTags([tgTd, tgTh]);
  if I < 0 then
    I := 0;
  Shorten(I);
  ClearToMarker;
  FMode := imInRow;
end;

procedure TParser.ResetMode;
var
  I, J: Integer;
begin
  for I := FTop downto 0 do
  begin
    if FIsFragment and (I = 0) then
    begin
      { A piece is read as if it stood in a template. }
      FMode := FTemplates[0];
      Exit;
    end;
    case FTags[I] of
      tgTr: begin FMode := imInRow; Exit; end;
      tgTbody, tgThead, tgTfoot: begin FMode := imInTableBody; Exit; end;
      tgCaption: begin FMode := imInCaption; Exit; end;
      tgColgroup: begin FMode := imInColumnGroup; Exit; end;
      tgTable: begin FMode := imInTable; Exit; end;
      tgBody: begin FMode := imInBody; Exit; end;
      tgFrameset: begin FMode := imInFrameset; Exit; end;
      tgSelect:
        begin
          FMode := imInSelect;
          for J := I - 1 downto 1 do
          begin
            if FTags[J] = tgTemplate then
              Break;
            if FTags[J] = tgTable then
            begin
              FMode := imInSelectInTable;
              Break;
            end;
          end;
          Exit;
        end;
      tgTemplate:
        begin
          if FTemplates <> nil then
            FMode := FTemplates[0];
          Exit;
        end;
      tgHtml:
        begin
          if FHead <> nil then
            FMode := imAfterHead
          else
            FMode := imBeforeHead;
          Exit;
        end;
      tgTd, tgTh: if I > 0 then begin FMode := imInCell; Exit; end;
      tgHead: if I > 0 then begin FMode := imInHead; Exit; end;
    end;
  end;
  FMode := imInBody;
end;

procedure TParser.ToText(Token: TToken; State: TTextState);
begin
  InsertElement(Token);
  FState := State;
  FOldMode := FMode;
  FMode := imText;
end;

procedure TParser.StopParsing(Token: TToken);
var
  I: Integer;
begin
  for I := FTop downto 2 do
    SetFinish(FStack[I], Token);
  if (FTop >= 0) and FStack[0].HasPlace and not FStack[0].HasEndTag then
  begin
    SetFinish(FStack[0], Token);
    if (FTop >= 1) and FStack[1].HasPlace and not FStack[1].HasEndTag then
      SetFinish(FStack[1], Token);
  end;
end;

{ Tokens in the insertion modes }

procedure TParser.Process(Token: TToken);
begin
  if not (Token.Kind in [tkBlank, tkEof]) then
    FSkipLine := False;
  case Token.Kind of
    tkStart:
      begin
        FCurrent := Token;
        StartTag(Token);
        Exit;
      end;
    tkEnd:
      begin
        FCurrent := Token;
        EndTag(Token);
        Exit;
      end;
    tkEof:
      begin
        AtEof(Token);
        Exit;
      end;
    tkDoctype:
      begin
        if FMode = imInTableText then
          InTableText(Token)
        else if FMode = imInitial then
        begin
          FIsQuirks := Token.IsQuirky;
          if not FIsQuirks then
            FIsQuirks := IsQuirksDoctype(Token.Name, Token.PublicId, Token.SystemId,
              Token.HasPublic, Token.HasSystem);
          FMode := imBeforeHtml;
        end;
        Exit;
      end;
    tkComment:
      begin
        if FNotHtml then
          AppendComment(Token, Holder)
        else
          case FMode of
            imInTableText: InTableText(Token);
            imAfterBody: AppendComment(Token, FStack[0]);
            imAfterAfterBody, imAfterAfterFrameset: AppendComment(Token, FTree.Root);
            imText: ;
          else
            AppendComment(Token, Holder);
          end;
        Exit;
      end;
    tkBlank:
      begin
        if FSkipLine then
        begin
          FSkipLine := False;
          if Token.IsLine and not Token.HasMore then
            Exit;
        end;
        if FInForeign then
        begin
          InsertChars(Token);
          Exit;
        end;
        case FMode of
          imInHead, imAfterHead, imText, imInColumnGroup, imInSelect, imInSelectInTable,
          imInFrameset, imAfterFrameset:
            InsertChars(Token);
          imInBody, imInCaption, imInCell, imInTemplate, imAfterBody, imAfterAfterBody,
          imAfterAfterFrameset:
            begin
              Reconstruct;
              InsertChars(Token);
            end;
          imInTable, imInTableBody, imInRow:
            TableChars(Token);
          imInTableText:
            PendChars(Token);
        end;
        Exit;
      end;
  end;
  { Other characters }
  if FInForeign then
  begin
    InsertChars(Token);
    if Token.Kind = tkChars then
      FFramesetOk := False;
    Exit;
  end;
  case FMode of
    imInitial:
      begin
        FIsQuirks := True;
        FMode := imBeforeHtml;
        Process(Token);
      end;
    imBeforeHtml:
      begin
        InsertFake('html', tgHtml);
        FMode := imBeforeHead;
        Process(Token);
      end;
    imBeforeHead:
      begin
        InsertFake('head', tgHead);
        FHead := Current;
        FMode := imInHead;
        Process(Token);
      end;
    imInHead:
      begin
        Pop;
        FMode := imAfterHead;
        Process(Token);
      end;
    imAfterHead:
      begin
        InsertFake('body', tgBody);
        FMode := imInBody;
        InBody(Token);
      end;
    imInBody, imInCaption, imInCell, imInTemplate:
      InBody(Token);
    imText:
      InsertChars(Token);
    imInSelect, imInSelectInTable:
      if Token.Kind = tkChars then
        InsertChars(Token);
    imInTable, imInTableBody, imInRow:
      TableChars(Token);
    imInTableText:
      PendChars(Token);
    imInColumnGroup:
      InColumnGroup(Token);
    imAfterBody, imAfterAfterBody:
      begin
        FMode := imInBody;
        InBody(Token);
      end;
  end;
end;

procedure TParser.AtEof(Token: TToken);
begin
  case FMode of
    imInitial:
      begin
        FIsQuirks := True;
        FMode := imBeforeHtml;
        AtEof(Token);
      end;
    imBeforeHtml:
      begin
        InsertFake('html', tgHtml);
        FMode := imBeforeHead;
        AtEof(Token);
      end;
    imBeforeHead:
      begin
        InsertFake('head', tgHead);
        FHead := Current;
        FMode := imInHead;
        AtEof(Token);
      end;
    imInHead:
      begin
        Pop;
        FMode := imAfterHead;
        AtEof(Token);
      end;
    imAfterHead:
      begin
        InsertFake('body', tgBody);
        FMode := imInBody;
        AtEof(Token);
      end;
    imText:
      begin
        Pop;
        FMode := FOldMode;
        AtEof(Token);
      end;
    imInTableText:
      InTableText(Token);
    imAfterBody, imInFrameset, imAfterFrameset, imAfterAfterBody, imAfterAfterFrameset:
      StopParsing(Token);
  else
    if (FTemplates <> nil) and (FTemplateCount > 0) then
    begin
      PopUntil(tgTemplate);
      ClearToMarker;
      Delete(FTemplates, 0, 1);
      ResetMode;
      AtEof(Token);
    end
    else
      StopParsing(Token);
  end;
end;

procedure TParser.StartTag(Token: TToken);
var
  IsForeign: Boolean;
begin
  IsForeign := False;
  if FNotHtml and not ((Token.Tag = tgSvg) and (Current.Name = 'annotation-xml') and
    (Current.Space = hsMathMl)) then
    IsForeign := FInForeign or (Token.Tag in [tgMglyph, tgMalignmark]) and
      not IsIntegration(Current, CurrentTag, True);
  if IsForeign then
    StartForeign(Token)
  else
    StartOutside(Token);
end;

procedure TParser.StartOutside(Token: TToken);
begin
  case FMode of
    imInitial:
      begin
        FIsQuirks := True;
        FMode := imBeforeHtml;
        StartTag(Token);
      end;
    imBeforeHtml:
      begin
        if Token.Tag = tgHtml then
        begin
          InsertElement(Token);
          FMode := imBeforeHead;
          Exit;
        end;
        InsertFake('html', tgHtml);
        FMode := imBeforeHead;
        StartTag(Token);
      end;
    imBeforeHead:
      case Token.Tag of
        tgHtml: StartInBody(Token);
        tgHead:
          begin
            InsertElement(Token);
            FHead := Current;
            FMode := imInHead;
          end;
      else
        InsertFake('head', tgHead);
        FHead := Current;
        FMode := imInHead;
        StartTag(Token);
      end;
    imInHead:
      InHead(Token);
    imAfterHead:
      case Token.Tag of
        tgHtml: StartInBody(Token);
        tgBody:
          begin
            InsertElement(Token);
            FFramesetOk := False;
            FMode := imInBody;
          end;
        tgFrameset:
          begin
            InsertElement(Token);
            FMode := imInFrameset;
          end;
        tgBase, tgBasefont, tgBgsound, tgLink, tgMeta, tgNoframes, tgScript, tgStyle, tgTemplate,
        tgTitle:
          begin
            Push(FHead, tgHead);
            InHead(Token);
            RemoveOpen(FHead);
          end;
        tgHead: ;
      else
        InsertFake('body', tgBody);
        FMode := imInBody;
        InBody(Token);
      end;
    imInBody:
      StartInBody(Token);
    imInTable:
      InTable(Token);
    imInTableText:
      InTableText(Token);
    imInCaption:
      if Token.Tag in TableParts then
      begin
        if not HasInTableScope(tgCaption) then
          Exit;
        Imply(Implied);
        PopUntil(tgCaption);
        ClearToMarker;
        FMode := imInTable;
        InTable(Token);
      end
      else
        StartInBody(Token);
    imInColumnGroup:
      InColumnGroup(Token);
    imInTableBody:
      InTableBody(Token);
    imInRow:
      InRow(Token);
    imInCell:
      if Token.Tag in TableParts then
      begin
        if HasInTableScope(tgTd) or HasInTableScope(tgTh) then
        begin
          CloseCell;
          InRow(Token);
        end;
      end
      else
        StartInBody(Token);
    imInSelect:
      StartInSelect(Token);
    imInSelectInTable:
      if Token.Tag in [tgCaption, tgTable, tgTbody, tgTfoot, tgThead, tgTr, tgTd, tgTh] then
      begin
        PopUntil(tgSelect);
        ResetMode;
        StartTag(Token);
      end
      else
        StartInSelect(Token);
    imInTemplate:
      StartInTemplate(Token);
    imAfterBody, imAfterAfterBody:
      if Token.Tag = tgHtml then
        StartInBody(Token)
      else
      begin
        FMode := imInBody;
        InBody(Token);
      end;
    imInFrameset:
      case Token.Tag of
        tgHtml: StartInBody(Token);
        tgFrameset: InsertElement(Token);
        tgFrame: AppendElement(Token);
        tgNoframes: InHead(Token);
      end;
    imAfterFrameset, imAfterAfterFrameset:
      case Token.Tag of
        tgHtml: StartInBody(Token);
        tgNoframes: InHead(Token);
      end;
  end;
end;

procedure TParser.EndTag(Token: TToken);
begin
  if FNotHtml then
    EndForeign(Token)
  else
    EndOutside(Token);
end;

procedure TParser.EndOutside(Token: TToken);
begin
  case FMode of
    imInitial:
      begin
        FIsQuirks := True;
        FMode := imBeforeHtml;
        EndTag(Token);
      end;
    imBeforeHtml:
      if Token.Tag in [tgHtml, tgHead, tgBody, tgBr] then
      begin
        InsertFake('html', tgHtml);
        FMode := imBeforeHead;
        EndTag(Token);
      end;
    imBeforeHead:
      if Token.Tag in [tgHead, tgBody, tgHtml, tgBr] then
      begin
        InsertFake('head', tgHead);
        FHead := Current;
        FMode := imInHead;
        EndTag(Token);
      end;
    imInHead:
      case Token.Tag of
        tgHead:
          begin
            Pop;
            FMode := imAfterHead;
          end;
        tgBody, tgBr, tgHtml:
          begin
            Pop;
            FMode := imAfterHead;
            EndTag(Token);
          end;
        tgTemplate:
          EndTemplate;
      end;
    imAfterHead:
      case Token.Tag of
        tgBody, tgHtml, tgBr:
          begin
            InsertFake('body', tgBody);
            FMode := imInBody;
            InBody(Token);
          end;
        tgTemplate:
          EndTemplate;
      end;
    imInBody:
      EndInBody(Token);
    imText:
      begin
        Pop;
        FMode := FOldMode;
      end;
    imInTable:
      InTable(Token);
    imInTableText:
      InTableText(Token);
    imInCaption:
      if Token.Tag in [tgCaption, tgTable] then
      begin
        if not HasInTableScope(tgCaption) then
          Exit;
        Imply(Implied);
        PopUntil(tgCaption);
        ClearToMarker;
        FMode := imInTable;
        if Token.Tag = tgTable then
          InTable(Token);
      end
      else if not (Token.Tag in [tgBody, tgCol, tgColgroup, tgHtml, tgTbody, tgTd, tgTfoot, tgTh,
        tgThead, tgTr]) then
        EndInBody(Token);
    imInColumnGroup:
      InColumnGroup(Token);
    imInTableBody:
      InTableBody(Token);
    imInRow:
      InRow(Token);
    imInCell:
      case Token.Tag of
        tgTd, tgTh:
          if HasInTableScope(Token.Tag) then
          begin
            Imply(Implied);
            PopUntil(Token.Tag);
            ClearToMarker;
            FMode := imInRow;
          end;
        tgTable, tgTbody, tgTfoot, tgThead, tgTr:
          if HasInTableScope(Token.Tag) then
          begin
            CloseCell;
            InRow(Token);
          end;
        tgBody, tgCaption, tgCol, tgColgroup, tgHtml: ;
      else
        EndInBody(Token);
      end;
    imInSelect:
      EndInSelect(Token);
    imInSelectInTable:
      if Token.Tag in [tgCaption, tgTable, tgTbody, tgTfoot, tgThead, tgTr, tgTd, tgTh] then
      begin
        if HasInTableScope(Token.Tag) then
        begin
          PopUntil(tgSelect);
          ResetMode;
          EndTag(Token);
        end;
      end
      else
        EndInSelect(Token);
    imInTemplate:
      if Token.Tag = tgTemplate then
        EndTemplate;
    imAfterBody:
      EndAfterBody(Token);
    imInFrameset:
      if (Token.Tag = tgFrameset) and not ((FTop = 0) and (FTags[0] = tgHtml)) then
      begin
        Pop;
        if CurrentTag <> tgFrameset then
          FMode := imAfterFrameset;
      end;
    imAfterFrameset:
      if Token.Tag = tgHtml then
        FMode := imAfterAfterFrameset;
    imAfterAfterBody:
      begin
        FMode := imInBody;
        InBody(Token);
      end;
  end;
end;

{ SVG and MathML }

procedure TParser.PopToHtml;
begin
  while (FTop >= 0) and (Current.Space <> hsHtml) and not IsIntegration(Current, CurrentTag) do
    Pop;
end;

procedure TParser.StartForeign(Token: TToken);
var
  I: Integer;
  Exits: Boolean;
  Space: THtmlSpace;
begin
  Exits := Token.Tag in ExitsForeign;
  if Token.Tag = tgFont then
    for I := 0 to High(Token.Attrs) do
      if (Token.Attrs[I].Name = 'color') or (Token.Attrs[I].Name = 'size') or
        (Token.Attrs[I].Name = 'face') then
        Exits := True;
  if Exits then
  begin
    PopToHtml;
    StartOutside(Token);
    Exit;
  end;
  Space := Current.Space;
  if Space = hsSvg then
    for I := 0 to High(SvgNames) do
      if LowerCase(SvgNames[I]) = Token.Name then
      begin
        Token.Name := SvgNames[I];
        Token.Tag := HtmlTagOf(Token.Name);
        Break;
      end;
  if Token.SelfClosing then
    AppendElement(Token, Space)
  else
    InsertElement(Token, Space);
end;

procedure TParser.EndForeign(Token: TToken);
var
  I: Integer;
begin
  if Token.Tag in [tgP, tgBr] then
  begin
    PopToHtml;
    EndOutside(Token);
    Exit;
  end;
  for I := FTop downto 1 do
  begin
    if FStack[I].Space = hsHtml then
    begin
      EndOutside(Token);
      Exit;
    end;
    if LowerCase(FStack[I].Name) = Token.Name then
    begin
      Token.Name := FStack[I].Name;
      Shorten(I);
      Exit;
    end;
  end;
end;

{ In head }

procedure TParser.InHead(Token: TToken);
begin
  case Token.Tag of
    tgHtml:
      StartInBody(Token);
    tgBase, tgBasefont, tgBgsound, tgLink, tgMeta:
      AppendElement(Token);
    tgTitle:
      ToText(Token, xsRcData);
    tgNoscript, tgNoframes, tgStyle:
      ToText(Token, xsRawText);
    tgScript:
      ToText(Token, xsScript);
    tgTemplate:
      begin
        InsertElement(Token);
        InsertEntry(0, NewEntry(nil, nil));
        FFramesetOk := False;
        FMode := imInTemplate;
        Insert(imInTemplate, FTemplates, 0);
      end;
    tgHead: ;
  else
    Pop;
    FMode := imAfterHead;
    StartTag(Token);
  end;
end;

procedure TParser.EndTemplate;
begin
  if FTemplateCount = 0 then
    Exit;
  Imply(ImpliedAll);
  PopUntil(tgTemplate);
  ClearToMarker;
  Delete(FTemplates, 0, 1);
  ResetMode;
end;

{ In body }

procedure TParser.InBody(Token: TToken);
begin
  case Token.Kind of
    tkChars, tkBlank:
      begin
        Reconstruct;
        InsertChars(Token);
        if Token.Kind = tkChars then
          FFramesetOk := False;
      end;
    tkComment: AppendComment(Token, Holder);
    tkStart: StartInBody(Token);
    tkEnd: EndInBody(Token);
    tkEof: AtEof(Token);
  end;
end;

procedure TParser.StartInBody(Token: TToken);

  function IsHidden: Boolean;
  var
    I: Integer;
  begin
    Result := False;
    for I := 0 to High(Token.Attrs) do
      if Token.Attrs[I].Name = 'type' then
        Exit(LowerCase(Token.Attrs[I].Value) = 'hidden');
  end;

var
  I: Integer;
  Entry: TEntry;
  Open: THtmlTag;
begin
  case Token.Tag of
    tgI, tgS, tgB, tgU, tgEm, tgTt, tgBig, tgCode, tgFont, tgSmall, tgStrike, tgStrong:
      begin
        Reconstruct;
        InsertElement(Token);
        PushFormat(Token);
      end;
    tgA:
      begin
        Entry := EntryNamed('a');
        if Entry <> nil then
        begin
          Adopt(Token);
          RemoveOpen(Entry.Element);
          RemoveEntry(Entry);
        end;
        Reconstruct;
        InsertElement(Token);
        PushFormat(Token);
      end;
    tgH1, tgH2, tgH3, tgH4, tgH5, tgH6:
      begin
        CloseP;
        if CurrentTag in Headings then
          Pop;
        InsertElement(Token);
      end;
    tgP, tgDl, tgOl, tgUl, tgDiv, tgDir, tgNav, tgMain, tgMenu, tgAside, tgCenter, tgFigure,
    tgFooter, tgHeader, tgHgroup, tgDialog, tgDetails, tgAddress, tgArticle, tgSearch, tgSection,
    tgSummary, tgFieldset, tgBlockquote, tgFigcaption:
      begin
        CloseP;
        InsertElement(Token);
      end;
    tgLi, tgDd, tgDt:
      begin
        FFramesetOk := False;
        for I := FTop downto 0 do
        begin
          if (Token.Tag = tgLi) and (FTags[I] = tgLi) or
            (Token.Tag in [tgDd, tgDt]) and (FTags[I] in [tgDd, tgDt]) then
          begin
            Open := FTags[I];
            Imply(ImpliedAll, Open);
            PopUntil(Open);
            Break;
          end;
          if not (FTags[I] in [tgAddress, tgDiv, tgP]) and
            ((FStack[I].Space = hsHtml) and (FTags[I] in Special) or
            (FStack[I].Space = hsSvg) and (FTags[I] in ScopingSvg) or
            (FStack[I].Space = hsMathMl) and (FTags[I] in ScopingMath)) then
            Break;
        end;
        CloseP;
        InsertElement(Token);
      end;
    tgBr, tgImg, tgWbr, tgArea, tgEmbed, tgKeygen, tgImage:
      begin
        if Token.Tag = tgImage then
        begin
          Token.Name := 'img';
          Token.Tag := tgImg;
        end;
        Reconstruct;
        AppendElement(Token);
        FFramesetOk := False;
      end;
    tgHr:
      begin
        CloseP;
        AppendElement(Token);
        FFramesetOk := False;
      end;
    tgRb, tgRtc:
      begin
        if HasInScope(tgRuby) then
          Imply(Implied);
        InsertElement(Token);
      end;
    tgRt, tgRp:
      begin
        if HasInScope(tgRuby) then
          Imply(ImpliedAll, tgRtc);
        InsertElement(Token);
      end;
    tgPre, tgListing:
      begin
        CloseP;
        InsertElement(Token);
        FSkipLine := True;
        FFramesetOk := False;
      end;
    tgXmp:
      begin
        CloseP;
        Reconstruct;
        FFramesetOk := False;
        ToText(Token, xsRawText);
      end;
    tgSvg, tgMath:
      begin
        Reconstruct;
        if Token.SelfClosing then
        begin
          if Token.Tag = tgSvg then
            AppendElement(Token, hsSvg)
          else
            AppendElement(Token, hsMathMl);
        end
        else if Token.Tag = tgSvg then
          InsertElement(Token, hsSvg)
        else
          InsertElement(Token, hsMathMl);
      end;
    tgHtml: ;
    tgBase, tgLink, tgMeta, tgStyle, tgTitle, tgScript, tgBgsound, tgBasefont, tgTemplate:
      InHead(Token);
    tgBody:
      if (BodyOnStack <> nil) and (FTemplateCount = 0) then
        FFramesetOk := False;
    tgForm:
      if (FForm = nil) or (FTemplateCount > 0) then
      begin
        CloseP;
        InsertElement(Token);
        if FTemplateCount = 0 then
          FForm := Current;
      end;
    tgNobr:
      begin
        Reconstruct;
        if HasInScope(tgNobr) then
        begin
          Adopt(Token);
          Reconstruct;
        end;
        InsertElement(Token);
        PushFormat(Token);
      end;
    tgTable:
      begin
        if not FIsQuirks then
          CloseP;
        InsertElement(Token);
        FFramesetOk := False;
        FMode := imInTable;
      end;
    tgInput:
      begin
        Reconstruct;
        AppendElement(Token);
        if not IsHidden then
          FFramesetOk := False;
      end;
    tgParam, tgTrack, tgSource:
      AppendElement(Token);
    tgButton:
      begin
        if HasInScope(tgButton) then
        begin
          Imply(Implied);
          PopUntil(tgButton);
        end;
        Reconstruct;
        InsertElement(Token);
        FFramesetOk := False;
      end;
    tgApplet, tgObject, tgMarquee:
      begin
        Reconstruct;
        InsertElement(Token);
        InsertEntry(0, NewEntry(nil, nil));
        FFramesetOk := False;
      end;
    tgIframe:
      begin
        FFramesetOk := False;
        ToText(Token, xsRawText);
      end;
    tgSelect:
      begin
        Reconstruct;
        InsertElement(Token);
        FFramesetOk := False;
        if FMode in [imInTable, imInCaption, imInTableBody, imInRow, imInCell] then
          FMode := imInSelectInTable
        else
          FMode := imInSelect;
      end;
    tgOption, tgOptgroup:
      begin
        if CurrentTag = tgOption then
          Pop;
        Reconstruct;
        InsertElement(Token);
      end;
    tgNoembed, tgNoframes, tgNoscript:
      ToText(Token, xsRawText);
    tgFrameset:
      if FFramesetOk and (BodyOnStack <> nil) then
      begin
        BodyOnStack.Detach;
        FTemplateCount := 0;
        Shorten(1);
        InsertElement(Token);
        FMode := imInFrameset;
      end;
    tgTextarea:
      begin
        ToText(Token, xsRcData);
        FSkipLine := True;
        FFramesetOk := False;
      end;
    tgPlaintext:
      begin
        CloseP;
        InsertElement(Token);
        FState := xsPlain;
      end;
    tgCol, tgTh, tgTd, tgTr, tgHead, tgFrame, tgTbody, tgTfoot, tgThead, tgCaption, tgColgroup: ;
  else
    Reconstruct;
    InsertElement(Token);
  end;
end;

procedure TParser.EndGeneric(Token: TToken);
var
  I: Integer;
begin
  for I := FTop downto 1 do
  begin
    if (Token.Tag = FTags[I]) and ((Token.Tag <> tgUnknown) or (FStack[I].Name = Token.Name)) then
    begin
      Imply(ImpliedAll, Token.Tag);
      if FTop >= I then
        Shorten(I);
      Exit;
    end;
    if (FStack[I].Space = hsHtml) and (FTags[I] in Special) or
      (FStack[I].Space = hsSvg) and (FTags[I] in ScopingSvg) or
      (FStack[I].Space = hsMathMl) and (FTags[I] in ScopingMath) then
      Exit;
  end;
end;

procedure TParser.EndInBody(Token: TToken);
var
  Form, Body: THtmlNode;
  I: Integer;
begin
  case Token.Tag of
    tgA, tgB, tgI, tgS, tgU, tgEm, tgTt, tgBig, tgCode, tgFont, tgNobr, tgSmall, tgStrike,
    tgStrong:
      Adopt(Token);
    tgP:
      begin
        if not HasInButtonScope(tgP) then
          InsertFake('p', tgP);
        CloseP;
      end;
    tgDl, tgUl, tgOl, tgDir, tgDiv, tgNav, tgPre, tgMain, tgMenu, tgAside, tgButton, tgCenter,
    tgFigure, tgFooter, tgHeader, tgHgroup, tgDialog, tgAddress, tgArticle, tgDetails, tgSearch,
    tgSection, tgSummary, tgListing, tgFieldset, tgBlockquote, tgFigcaption:
      if HasInScope(Token.Tag) then
      begin
        Imply(Implied);
        PopUntil(Token.Tag);
      end;
    tgLi:
      if InScope(tgLi, Scoping + [tgOl, tgUl]) then
      begin
        Imply(ImpliedAll, tgLi);
        PopUntil(tgLi);
      end;
    tgDd, tgDt:
      if HasInScope(Token.Tag) then
      begin
        Imply(ImpliedAll, Token.Tag);
        PopUntil(Token.Tag);
      end;
    tgH1, tgH2, tgH3, tgH4, tgH5, tgH6:
      if HasHeadingInScope then
      begin
        Imply(Implied);
        I := IndexOfTags(Headings);
        if I < 0 then
          I := 0;
        Shorten(I);
      end;
    tgBr:
      begin
        Reconstruct;
        InsertFake('br', tgBr);
        Pop;
        FFramesetOk := False;
      end;
    tgBody:
      if HasInScope(tgBody) then
      begin
        FMode := imAfterBody;
        Body := BodyOnStack;
        if Body <> nil then
          SetFinish(Body, Token);
      end;
    tgHtml:
      if HasInScope(tgBody) then
      begin
        FMode := imAfterBody;
        EndAfterBody(Token);
      end;
    tgForm:
      begin
        Form := FForm;
        if FTemplateCount = 0 then
          FForm := nil;
        if ((Form <> nil) or (FTemplateCount > 0)) and HasInScope(tgForm) then
        begin
          Imply(Implied);
          if FTemplateCount > 0 then
            PopUntil(tgForm)
          else
            RemoveOpen(Form);
        end;
      end;
    tgApplet, tgObject, tgMarquee:
      if HasInScope(Token.Tag) then
      begin
        Imply(Implied);
        PopUntil(Token.Tag);
        ClearToMarker;
      end;
    tgTemplate:
      EndTemplate;
  else
    EndGeneric(Token);
  end;
end;

procedure TParser.EndAfterBody(Token: TToken);
begin
  if Token.Tag <> tgHtml then
  begin
    FMode := imInBody;
    InBody(Token);
    Exit;
  end;
  FMode := imAfterAfterBody;
  if FTags[0] <> tgHtml then
    Exit;
  SetFinish(FStack[0], Token);
  if (FTop >= 1) and not FStack[1].HasEndTag then
    SetFinish(FStack[1], Token);
end;

{ Tables }

{ As in body, but what is not a part of the table goes before it }
procedure TParser.FosterInBody(Token: TToken);
var
  Before: Boolean;
begin
  Before := FFosters;
  FFosters := True;
  InBody(Token);
  FFosters := Before;
end;

procedure TParser.PendChars(Token: TToken);
var
  Copy_: TToken;
begin
  Copy_ := NewToken(Token.Kind);
  Copy_.First := Token.First;
  Copy_.Last := Token.Last;
  Copy_.IsLine := Token.IsLine;
  Copy_.HasMore := Token.HasMore;
  Insert(Copy_, FPending, Length(FPending));
  if Token.Kind <> tkBlank then
    FHasPendingText := True;
end;

procedure TParser.TableChars(Token: TToken);
begin
  if not (CurrentTag in TableStructure) then
  begin
    FosterInBody(Token);
    Exit;
  end;
  FPending := nil;
  FHasPendingText := False;
  FOldMode := FMode;
  FMode := imInTableText;
  if Token.Kind <> tkNull then
    PendChars(Token);
end;

procedure TParser.InTableText(Token: TToken);
var
  I: Integer;
begin
  for I := 0 to High(FPending) do
    if FHasPendingText then
      FosterInBody(FPending[I])
    else
      InsertChars(FPending[I]);
  FPending := nil;
  FMode := FOldMode;
  Process(Token);
end;

procedure TParser.InTable(Token: TToken);

  function IsHidden: Boolean;
  var
    I: Integer;
  begin
    Result := False;
    for I := 0 to High(Token.Attrs) do
      if Token.Attrs[I].Name = 'type' then
        Exit(LowerCase(Token.Attrs[I].Value) = 'hidden');
  end;

begin
  if Token.Kind = tkEnd then
  begin
    case Token.Tag of
      tgTable:
        if HasInTableScope(tgTable) then
        begin
          PopUntil(tgTable);
          ResetMode;
        end;
      tgTemplate:
        EndTemplate;
      tgBody, tgCaption, tgCol, tgColgroup, tgHtml, tgTbody, tgTd, tgTfoot, tgTh, tgThead, tgTr: ;
    else
      FosterInBody(Token);
    end;
    Exit;
  end;
  case Token.Tag of
    tgTd, tgTh, tgTr:
      begin
        ClearBackTo([tgTable, tgTemplate, tgHtml]);
        InsertFake('tbody', tgTbody);
        FMode := imInTableBody;
        InTableBody(Token);
      end;
    tgStyle, tgScript, tgTemplate:
      InHead(Token);
    tgCol:
      begin
        ClearBackTo([tgTable, tgTemplate, tgHtml]);
        InsertFake('colgroup', tgColgroup);
        FMode := imInColumnGroup;
        InColumnGroup(Token);
      end;
    tgForm:
      if (FForm = nil) and (FTemplateCount = 0) then
      begin
        InsertElement(Token);
        FForm := Current;
        Pop;
      end;
    tgTable:
      if HasInTableScope(tgTable) then
      begin
        PopUntil(tgTable);
        ResetMode;
        StartTag(Token);
      end;
    tgTbody, tgTfoot, tgThead:
      begin
        ClearBackTo([tgTable, tgTemplate, tgHtml]);
        InsertElement(Token);
        FMode := imInTableBody;
      end;
    tgInput:
      if IsHidden then
        AppendElement(Token)
      else
        FosterInBody(Token);
    tgCaption:
      begin
        ClearBackTo([tgTable, tgTemplate, tgHtml]);
        InsertEntry(0, NewEntry(nil, nil));
        InsertElement(Token);
        FMode := imInCaption;
      end;
    tgColgroup:
      begin
        ClearBackTo([tgTable, tgTemplate, tgHtml]);
        InsertElement(Token);
        FMode := imInColumnGroup;
      end;
  else
    FosterInBody(Token);
  end;
end;

procedure TParser.InColumnGroup(Token: TToken);
begin
  if Token.Kind = tkStart then
    case Token.Tag of
      tgHtml:
        begin
          StartInBody(Token);
          Exit;
        end;
      tgCol:
        begin
          AppendElement(Token);
          Exit;
        end;
      tgTemplate:
        begin
          InHead(Token);
          Exit;
        end;
    end
  else if Token.Kind = tkEnd then
    case Token.Tag of
      tgColgroup:
        begin
          if CurrentTag = tgColgroup then
          begin
            Pop;
            FMode := imInTable;
          end;
          Exit;
        end;
      tgTemplate:
        begin
          EndTemplate;
          Exit;
        end;
      tgCol:
        Exit;
    end;
  if CurrentTag <> tgColgroup then
    Exit;
  Pop;
  FMode := imInTable;
  Process(Token);
end;

procedure TParser.InTableBody(Token: TToken);
begin
  if Token.Kind = tkEnd then
  begin
    case Token.Tag of
      tgTbody, tgTfoot, tgThead:
        if HasInTableScope(Token.Tag) then
        begin
          ClearBackTo([tgTbody, tgTfoot, tgThead, tgTemplate, tgHtml]);
          Pop;
          FMode := imInTable;
        end;
      tgTable:
        if HasTableBodyInScope then
        begin
          ClearBackTo([tgTbody, tgTfoot, tgThead, tgTemplate, tgHtml]);
          Pop;
          FMode := imInTable;
          InTable(Token);
        end;
      tgBody, tgCaption, tgCol, tgColgroup, tgHtml, tgTd, tgTh, tgTr: ;
    else
      InTable(Token);
    end;
    Exit;
  end;
  case Token.Tag of
    tgTr:
      begin
        ClearBackTo([tgTbody, tgTfoot, tgThead, tgTemplate, tgHtml]);
        InsertElement(Token);
        FMode := imInRow;
      end;
    tgTh, tgTd:
      begin
        ClearBackTo([tgTbody, tgTfoot, tgThead, tgTemplate, tgHtml]);
        InsertFake('tr', tgTr);
        FMode := imInRow;
        InRow(Token);
      end;
    tgCaption, tgCol, tgColgroup, tgTbody, tgTfoot, tgThead:
      if HasTableBodyInScope then
      begin
        ClearBackTo([tgTbody, tgTfoot, tgThead, tgTemplate, tgHtml]);
        Pop;
        FMode := imInTable;
        InTable(Token);
      end;
  else
    InTable(Token);
  end;
end;

procedure TParser.InRow(Token: TToken);

  procedure CloseRow;
  begin
    ClearBackTo([tgTr, tgTemplate, tgHtml]);
    Pop;
    FMode := imInTableBody;
  end;

begin
  if Token.Kind = tkEnd then
  begin
    case Token.Tag of
      tgTr:
        if HasInTableScope(tgTr) then
          CloseRow;
      tgTable:
        if HasInTableScope(tgTr) then
        begin
          CloseRow;
          InTableBody(Token);
        end;
      tgTbody, tgTfoot, tgThead:
        if HasInTableScope(Token.Tag) or HasInTableScope(tgTr) then
        begin
          CloseRow;
          InTableBody(Token);
        end;
      tgBody, tgCaption, tgCol, tgColgroup, tgHtml, tgTd, tgTh: ;
    else
      InTable(Token);
    end;
    Exit;
  end;
  case Token.Tag of
    tgTh, tgTd:
      begin
        ClearBackTo([tgTr, tgTemplate, tgHtml]);
        InsertElement(Token);
        FMode := imInCell;
        InsertEntry(0, NewEntry(nil, nil));
      end;
    tgCaption, tgCol, tgColgroup, tgTbody, tgTfoot, tgThead, tgTr:
      if HasInTableScope(tgTr) then
      begin
        CloseRow;
        InTableBody(Token);
      end;
  else
    InTable(Token);
  end;
end;

{ Lists to choose from }

procedure TParser.StartInSelect(Token: TToken);
begin
  case Token.Tag of
    tgHtml:
      StartInBody(Token);
    tgOption:
      begin
        if CurrentTag = tgOption then
          Pop;
        InsertElement(Token);
      end;
    tgOptgroup, tgHr:
      begin
        if CurrentTag = tgOption then
          Pop;
        if CurrentTag = tgOptgroup then
          Pop;
        if Token.Tag = tgHr then
          AppendElement(Token)
        else
          InsertElement(Token);
      end;
    tgInput, tgKeygen, tgTextarea, tgSelect:
      if HasInSelectScope(tgSelect) then
      begin
        PopUntil(tgSelect);
        ResetMode;
        if Token.Tag <> tgSelect then
          StartTag(Token);
      end;
    tgScript, tgTemplate:
      InHead(Token);
  end;
end;

procedure TParser.EndInSelect(Token: TToken);
begin
  case Token.Tag of
    tgOptgroup:
      begin
        if (FTop > 0) and (CurrentTag = tgOption) and (FTags[FTop - 1] = tgOptgroup) then
          Pop;
        if CurrentTag = tgOptgroup then
          Pop;
      end;
    tgOption:
      if CurrentTag = tgOption then
        Pop;
    tgSelect:
      if HasInSelectScope(tgSelect) then
      begin
        PopUntil(tgSelect);
        ResetMode;
      end;
    tgTemplate:
      EndTemplate;
  end;
end;

procedure TParser.StartInTemplate(Token: TToken);

  procedure Change(Mode: TInsertion);
  begin
    FTemplates[0] := Mode;
    FMode := Mode;
  end;

begin
  case Token.Tag of
    tgBase, tgBasefont, tgBgsound, tgLink, tgMeta, tgNoframes, tgScript, tgStyle, tgTemplate,
    tgTitle:
      InHead(Token);
    tgCaption, tgColgroup, tgTbody, tgTfoot, tgThead:
      begin
        Change(imInTable);
        InTable(Token);
      end;
    tgCol:
      begin
        Change(imInColumnGroup);
        InColumnGroup(Token);
      end;
    tgTr:
      begin
        Change(imInTableBody);
        InTableBody(Token);
      end;
    tgTd, tgTh:
      begin
        Change(imInRow);
        InRow(Token);
      end;
  else
    Change(imInBody);
    StartInBody(Token);
  end;
end;

initialization
  SortTags;

end.
