{ Reads a line of Markdown: emphasis, links, pictures, code, formulas, notes and the tags of HTML
  that have a meaning in Markdown. It follows GitHub and what apps/markdown adds to it:
  [[links]] and ![[pictures]] to other notes, ==marked== text, $formulas$ and text that is hidden
  from the AI. }
unit Office.Markdown.Inline;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, StrUtils, Office.Markdown.Types, Office.Markdown.Style;

type
  { The addresses that a document defines with [name]: address }
  TMdReferences = class
  private
    FNames, FLinks, FTitles: TStringList;
  public
    constructor Create;
    destructor Destroy; override;
    { The first address of a name counts. }
    procedure Add(const Name, Link, Title: string);
    function Find(const Name: string; out Link, Title: string): Boolean;
    function Count: Integer;
  end;

{ Votes counts how the author writes, when it is not nil. }
function ParseSpans(const Text: string; References: TMdReferences = nil;
  Votes: TMdVotes = nil): TMdSpans;

{ The length of a formula such as $x^2$ that begins at a place, or 0. An amount of money is none. }
function MatchFormula(const S: string; Start: Integer; out Latex: string): Integer;
{ Whether a text would be read as a formula when it is written as it is }
function HasFormula(const Text: string): Boolean;
{ The length of a tag, a comment or another piece of HTML at a place, or 0 }
function MatchTag(const S: string; Start: Integer): Integer;
{ The name of a tag in small letters }
function TagName(const Tag: string): string;
{ The value of an attribute of a tag }
function TagAttribute(const Tag, Name: string; out Value: string): Boolean;
function DecodeEntities(const Text: string): string;
{ Without the backslashes before signs }
function Unescaped(const Text: string): string;
{ Where the bracket that begins at Start is closed, or 0 }
function ClosingBracket(const S: string; Start: Integer): Integer;
{ An address with a title, as it stands after ( or after []: . Moves Position behind them. }
function ReadTarget(const S: string; var Position: Integer; InParens: Boolean;
  out Link, Title: string): Boolean;
function IsEscapable(Sign: Char): Boolean;
{ The character that begins at a place, and how many bytes it has. 0 behind the end }
function CodeAt(const S: string; Position: Integer; out Size: Integer): Cardinal;
function CodeBefore(const S: string; Position: Integer): Cardinal;
function IsWordCode(Code: Cardinal): Boolean;
function IsSpaceCode(Code: Cardinal): Boolean;

implementation

const
  { Those of HTML 4 and the signs of ASCII }
  EntityNames =
    'AElig=198 Aacute=193 Acirc=194 Agrave=192 Alpha=913 Aring=197 Atilde=195 Auml=196 ' +
    'Beta=914 Ccedil=199 Chi=935 Dagger=8225 Delta=916 ETH=208 Eacute=201 Ecirc=202 ' +
    'Egrave=200 Epsilon=917 Eta=919 Euml=203 Gamma=915 Iacute=205 Icirc=206 Igrave=204 ' +
    'Iota=921 Iuml=207 Kappa=922 Lambda=923 Mu=924 NewLine=10 Ntilde=209 Nu=925 OElig=338 ' +
    'Oacute=211 Ocirc=212 Ograve=210 Omega=937 Omicron=927 Oslash=216 Otilde=213 Ouml=214 ' +
    'Phi=934 Pi=928 Prime=8243 Psi=936 Rho=929 Scaron=352 Sigma=931 THORN=222 Tab=9 Tau=932 ' +
    'Theta=920 Uacute=218 Ucirc=219 Ugrave=217 Upsilon=933 Uuml=220 Xi=926 Yacute=221 ' +
    'Yuml=376 Zeta=918 aacute=225 acirc=226 acute=180 aelig=230 agrave=224 alefsym=8501 ' +
    'alpha=945 amp=38 and=8743 ang=8736 apos=39 aring=229 ast=42 asymp=8776 atilde=227 ' +
    'auml=228 bdquo=8222 beta=946 brvbar=166 bsol=92 bull=8226 cap=8745 ccedil=231 cedil=184 ' +
    'cent=162 check=10003 chi=967 circ=710 clubs=9827 colon=58 comma=44 commat=64 cong=8773 ' +
    'copy=169 crarr=8629 cross=10007 cup=8746 curren=164 dArr=8659 dagger=8224 darr=8595 ' +
    'deg=176 delta=948 diams=9830 divide=247 dollar=36 eacute=233 ecirc=234 egrave=232 ' +
    'empty=8709 emsp=8195 ensp=8194 epsilon=949 equals=61 equiv=8801 eta=951 eth=240 ' +
    'euml=235 euro=8364 excl=33 exist=8707 fnof=402 forall=8704 frac12=189 frac14=188 ' +
    'frac34=190 frasl=8260 gamma=947 ge=8805 grave=96 gt=62 hArr=8660 harr=8596 hearts=9829 ' +
    'hellip=8230 iacute=237 icirc=238 iexcl=161 igrave=236 image=8465 infin=8734 int=8747 ' +
    'iota=953 iquest=191 isin=8712 iuml=239 kappa=954 lArr=8656 lambda=955 lang=9001 ' +
    'laquo=171 larr=8592 lbrace=123 lbrack=91 lceil=8968 lcub=123 ldquo=8220 le=8804 ' +
    'lfloor=8970 lowast=8727 lowbar=95 loz=9674 lpar=40 lrm=8206 lsaquo=8249 lsqb=91 ' +
    'lsquo=8216 lt=60 macr=175 mdash=8212 micro=181 middot=183 minus=8722 mu=956 nabla=8711 ' +
    'nbsp=160 ndash=8211 ne=8800 ni=8715 not=172 notin=8713 nsub=8836 ntilde=241 nu=957 ' +
    'num=35 oacute=243 ocirc=244 oelig=339 ograve=242 oline=8254 omega=969 omicron=959 ' +
    'oplus=8853 or=8744 ordf=170 ordm=186 oslash=248 otilde=245 otimes=8855 ouml=246 ' +
    'para=182 part=8706 percnt=37 period=46 permil=8240 perp=8869 phi=966 phone=9742 pi=960 ' +
    'piv=982 plus=43 plusmn=177 pound=163 prime=8242 prod=8719 prop=8733 psi=968 quest=63 ' +
    'quot=34 rArr=8658 radic=8730 rang=9002 raquo=187 rarr=8594 rbrace=125 rbrack=93 ' +
    'rceil=8969 rcub=125 rdquo=8221 real=8476 reg=174 rfloor=8971 rho=961 rlm=8207 rpar=41 ' +
    'rsaquo=8250 rsqb=93 rsquo=8217 sbquo=8218 scaron=353 sdot=8901 sect=167 semi=59 shy=173 ' +
    'sigma=963 sigmaf=962 sim=8764 sol=47 spades=9824 star=9734 starf=9733 sub=8834 ' +
    'sube=8838 sum=8721 sup=8835 sup1=185 sup2=178 sup3=179 supe=8839 szlig=223 tau=964 ' +
    'there4=8756 theta=952 thetasym=977 thinsp=8201 thorn=254 tilde=732 times=215 trade=8482 ' +
    'uArr=8657 uacute=250 uarr=8593 ucirc=251 ugrave=249 uml=168 upsih=978 upsilon=965 ' +
    'uuml=252 verbar=124 vert=124 weierp=8472 xi=958 yacute=253 yen=165 yuml=255 zeta=950 ' +
    'zwj=8205 zwnj=8204';

type
  TPiece = record
    Span: TMdSpan;
    { It is no text, or its signs were written with a backslash. }
    IsLiteral: Boolean;
    { *, _ or ~ when it is a run of them, and [ or ! for the start of a link or a picture }
    Sign: Char;
    { How many signs of the run are left }
    Left: Integer;
    CanOpen, CanClose: Boolean;
    IsActive: Boolean;
    { Where the text behind a bracket begins }
    Place: Integer;
    { The name of a tag that is still open }
    Tag: string;
  end;

  TSpanParser = class
  private
    S: string;
    FReferences: TMdReferences;
    FPieces: array of TPiece;
    FCount: Integer;
    { Text that has no piece yet }
    FText: string;
    FVotes: TMdVotes;
    procedure Vote(Habit: TMdHabit; const Value: string);
    procedure AddPiece(const Span: TMdSpan; IsLiteral: Boolean = True);
    procedure FlushText;
    procedure AddRun(var I: Integer);
    procedure ReadCode(var I: Integer);
    function ReadAddress(var I: Integer): Boolean;
    function ReadMail(var I: Integer): Boolean;
    function ReadAngle(var I: Integer): Boolean;
    function ReadNote(var I: Integer): Boolean;
    procedure ReadBreak(var I: Integer);
    procedure ReadHtml(const Tag: string);
    procedure CloseTag(const Name: string);
    procedure CloseBracket(var I: Integer);
    function FindTarget(const Name: string; var After: Integer; out Link, Title: string): Boolean;
    procedure Emphasize(First: Integer);
    procedure MarkPieces(First, Last: Integer; Mark: TMdMark; const Reason: string = '');
    function IsPlain(Index: Integer): Boolean;
    procedure JoinPieces;
    procedure HighlightInside;
    procedure HighlightAcross;
  public
    function Parse(const Text: string; References: TMdReferences): TMdSpans;
  end;

const
  WordSigns = ['0'..'9', 'A'..'Z', 'a'..'z'];
  MailSigns = WordSigns + ['.', '_', '+', '-'];
  Spaces = [' ', #9, #10];

var
  Entities: TStringList;

{ TMdReferences }

constructor TMdReferences.Create;
begin
  inherited Create;
  FNames := TStringList.Create;
  FNames.CaseSensitive := True;
  FLinks := TStringList.Create;
  FTitles := TStringList.Create;
end;

destructor TMdReferences.Destroy;
begin
  FNames.Free;
  FLinks.Free;
  FTitles.Free;
  inherited Destroy;
end;

{ The letters of Latin, Greek and Cyrillic, which are all that names are compared by. The function
  of the system needs a string manager that not every program has. }
function SmallLetters(const Text: string): string;
var
  I: Integer;
begin
  Result := LowerCase(Text);
  I := 1;
  while I < Length(Result) do
  begin
    case Result[I] of
      #$C3:
        if (Result[I + 1] in [#$80..#$9E]) and (Result[I + 1] <> #$97) then
          Inc(Result[I + 1], 32);
      #$CE:
        case Result[I + 1] of
          #$91..#$9F: Inc(Result[I + 1], 32);
          #$A0..#$A9:
            begin
              Result[I] := #$CF;
              Dec(Result[I + 1], 32);
            end;
        end;
      #$D0:
        case Result[I + 1] of
          #$90..#$9F: Inc(Result[I + 1], 32);
          #$A0..#$AF:
            begin
              Result[I] := #$D1;
              Dec(Result[I + 1], 32);
            end;
        end;
    end;
    Inc(I);
  end;
end;

{ Names are the same when only their case or their spaces are different. }
function ReferenceName(const Name: string): string;
var
  I: Integer;
  WasSpace: Boolean;
begin
  Result := '';
  WasSpace := False;
  for I := 1 to Length(Name) do
    if Name[I] in Spaces then
      WasSpace := True
    else
    begin
      if WasSpace and (Result <> '') then
        Result := Result + ' ';
      WasSpace := False;
      Result := Result + Name[I];
    end;
  Result := SmallLetters(Result);
end;

procedure TMdReferences.Add(const Name, Link, Title: string);
var
  Key: string;
begin
  Key := ReferenceName(Name);
  if FNames.IndexOf(Key) >= 0 then
    Exit;
  FNames.Add(Key);
  FLinks.Add(Link);
  FTitles.Add(Title);
end;

function TMdReferences.Find(const Name: string; out Link, Title: string): Boolean;
var
  Index: Integer;
begin
  Index := -1;
  Link := '';
  Title := '';
  if FNames.Count > 0 then
    Index := FNames.IndexOf(ReferenceName(Name));
  Result := Index >= 0;
  if Result then
  begin
    Link := FLinks[Index];
    Title := FTitles[Index];
  end;
end;

function TMdReferences.Count: Integer;
begin
  Result := FNames.Count;
end;

{ Characters }

function CodeAt(const S: string; Position: Integer; out Size: Integer): Cardinal;
var
  I: Integer;
begin
  Size := 1;
  if (Position < 1) or (Position > Length(S)) then
    Exit(0);
  Result := Ord(S[Position]);
  if Result < $C0 then
    Exit;
  if Result >= $F0 then
  begin
    Size := 4;
    Result := Result and 7;
  end
  else if Result >= $E0 then
  begin
    Size := 3;
    Result := Result and 15;
  end
  else
  begin
    Size := 2;
    Result := Result and 31;
  end;
  if Position + Size - 1 > Length(S) then
  begin
    Size := 1;
    Exit;
  end;
  for I := 1 to Size - 1 do
    Result := (Result shl 6) or Cardinal(Ord(S[Position + I]) and 63);
end;

function CodeBefore(const S: string; Position: Integer): Cardinal;
var
  Size: Integer;
begin
  Dec(Position);
  if Position < 1 then
    Exit(0);
  while (Position > 1) and (Ord(S[Position]) and $C0 = $80) do
    Dec(Position);
  Result := CodeAt(S, Position, Size);
end;

{ The end of the text counts as a space. }
function IsSpaceCode(Code: Cardinal): Boolean;
begin
  case Code of
    0, 9..13, 32, $A0, $1680, $2000..$200A, $2028, $2029, $202F, $205F, $3000, $FEFF:
      Result := True;
  else
    Result := False;
  end;
end;

{ Punctuation and symbols. Of the many outside ASCII those that stand beside words }
function IsSignCode(Code: Cardinal): Boolean;
begin
  case Code of
    33..47, 58..64, 91..96, 123..126, $A1..$A9, $AB, $AC, $AE..$B1, $B4, $B6..$B8, $BB, $BF, $D7,
    $F7, $2010..$2027, $2030..$205E, $207A..$207E, $20A0..$20C0, $2100, $2101, $2103..$2106,
    $2108, $2109, $2114, $2116..$2118, $211E..$2123, $2190..$2426, $249C..$24E9, $2500..$2775,
    $2794..$2BFF, $2E00..$2E5D, $3001..$3004, $3008..$3020, $3030, $303D..$303F, $309B, $309C,
    $30A0, $30FB, $3200..$321E, $322A..$3247, $3250, $3260..$327F, $328A..$32B0, $32C0..$33FF,
    $FE10..$FE19, $FE30..$FE6B, $FF01..$FF0F, $FF1A..$FF20, $FF3B..$FF40, $FF5B..$FF65,
    $FFE0..$FFEE, $1F000..$1FAFF:
      Result := True;
  else
    Result := False;
  end;
end;

function IsWordCode(Code: Cardinal): Boolean;
begin
  if Code < $80 then
    Result := Chr(Code) in WordSigns
  else
    Result := not IsSpaceCode(Code) and not IsSignCode(Code);
end;

function IsEscapable(Sign: Char): Boolean;
begin
  Result := Sign in ['!'..'/', ':'..'@', '['..'`', '{'..'~'];
end;

function Unescaped(const Text: string): string;
var
  I: Integer;
begin
  if Pos('\', Text) = 0 then
    Exit(Text);
  Result := '';
  I := 1;
  while I <= Length(Text) do
  begin
    if (Text[I] = '\') and (I < Length(Text)) and IsEscapable(Text[I + 1]) then
      Inc(I);
    Result := Result + Text[I];
    Inc(I);
  end;
end;

function CodeText(Code: Cardinal): string;
begin
  if (Code = 0) or (Code > $10FFFF) or ((Code >= $D800) and (Code <= $DFFF)) then
    Code := $FFFD;
  if Code < $80 then
    Result := Chr(Code)
  else if Code < $800 then
    Result := Chr($C0 or (Code shr 6)) + Chr($80 or (Code and 63))
  else if Code < $10000 then
    Result := Chr($E0 or (Code shr 12)) + Chr($80 or ((Code shr 6) and 63)) +
      Chr($80 or (Code and 63))
  else
    Result := Chr($F0 or (Code shr 18)) + Chr($80 or ((Code shr 12) and 63)) +
      Chr($80 or ((Code shr 6) and 63)) + Chr($80 or (Code and 63));
end;

{ What an entity such as &amp; or &#8212; stands for, and how long it is. 0 for others }
function MatchEntity(const S: string; Start: Integer; out Text: string): Integer;
var
  Last, Code: Integer;
  Name: string;
begin
  Result := 0;
  Last := Start + 1;
  while (Last <= Length(S)) and (Last - Start < 34) and (S[Last] in WordSigns + ['#']) do
    Inc(Last);
  if (Last > Length(S)) or (S[Last] <> ';') or (Last < Start + 3) then
    Exit;
  Name := Copy(S, Start + 1, Last - Start - 1);
  if Name[1] = '#' then
  begin
    if Name[2] in ['x', 'X'] then
      Code := StrToIntDef('$' + Copy(Name, 3, 8), -1)
    else
      Code := StrToIntDef(Copy(Name, 2, 8), -1);
    if Code < 0 then
      Exit;
  end
  else
  begin
    Code := Entities.IndexOfName(Name);
    if Code < 0 then
      Exit;
    Code := StrToInt(Entities.ValueFromIndex[Code]);
  end;
  Text := CodeText(Code);
  Result := Last - Start + 1;
end;

function DecodeEntities(const Text: string): string;
var
  I, Size: Integer;
  Part: string;
begin
  if Pos('&', Text) = 0 then
    Exit(Text);
  Result := '';
  I := 1;
  while I <= Length(Text) do
  begin
    Size := 0;
    if Text[I] = '&' then
      Size := MatchEntity(Text, I, Part);
    if Size = 0 then
    begin
      Part := Text[I];
      Size := 1;
    end;
    Result := Result + Part;
    Inc(I, Size);
  end;
end;

{ Formulas }

{ Two amounts with only words between them: "5 and 10" }
function IsMoney(const Latex: string): Boolean;
var
  Words: TStringList;
  I, J, Size: Integer;

  function IsAmount(const Word: string): Boolean;
  var
    K: Integer;
  begin
    Result := Word[1] in ['0'..'9'];
    for K := 2 to Length(Word) do
      if not (Word[K] in ['0'..'9', '.', ',']) then
        Result := False;
  end;

begin
  Words := TStringList.Create;
  try
    ExtractStrings([' ', #9], [], PChar(Latex), Words);
    Result := (Words.Count > 1) and IsAmount(Words[0]) and IsAmount(Words[Words.Count - 1]);
    for I := 1 to Words.Count - 2 do
    begin
      J := 1;
      while J <= Length(Words[I]) do
      begin
        if not IsWordCode(CodeAt(Words[I], J, Size)) then
          Result := False;
        Inc(J, Size);
      end;
    end;
  finally
    Words.Free;
  end;
end;

function MatchFormula(const S: string; Start: Integer; out Latex: string): Integer;
var
  I: Integer;
begin
  Result := 0;
  Latex := '';
  if (Start >= Length(S)) or (S[Start] <> '$') or (S[Start + 1] in Spaces + ['$']) then
    Exit;
  I := Start + 1;
  while (I <= Length(S)) and not (S[I] in ['$', #10]) do
    Inc(I);
  if (I > Length(S)) or (S[I] <> '$') or (S[I - 1] in [' ', #9, '\']) then
    Exit;
  if (I < Length(S)) and (S[I + 1] in ['$', '0'..'9']) then
    Exit;
  Latex := Copy(S, Start + 1, I - Start - 1);
  if not IsMoney(Latex) then
    Result := I - Start + 1;
end;

function HasFormula(const Text: string): Boolean;
var
  I: Integer;
  Latex: string;
begin
  Result := False;
  I := 1;
  while I <= Length(Text) do
  begin
    if Text[I] = '\' then
      Inc(I)
    else if (Text[I] = '$') and ((MatchFormula(Text, I, Latex) > 0) or
      (Copy(Text, I, 2) = '$$')) then
      Exit(True);
    Inc(I);
  end;
end;

{ HTML }

function MatchTag(const S: string; Start: Integer): Integer;
var
  I, Last: Integer;

  function Till(const Mark: string; From: Integer): Integer;
  begin
    Result := PosEx(Mark, S, From);
    if Result > 0 then
      Result := Result + Length(Mark) - Start;
  end;

  procedure SkipSpace;
  begin
    while (I <= Last) and (S[I] in Spaces) do
      Inc(I);
  end;

  { Leaves I where it was when there is none }
  function ReadAttribute: Boolean;
  var
    From, Back: Integer;
  begin
    Result := False;
    From := I;
    SkipSpace;
    if (I = From) or (I > Last) or not (S[I] in ['A'..'Z', 'a'..'z', ':', '_']) then
    begin
      I := From;
      Exit;
    end;
    while (I <= Last) and (S[I] in WordSigns + [':', '_', '.', '-']) do
      Inc(I);
    Result := True;
    Back := I;
    SkipSpace;
    if (I > Last) or (S[I] <> '=') then
    begin
      I := Back;
      Exit;
    end;
    Inc(I);
    SkipSpace;
    if (I <= Last) and (S[I] in ['"', '''']) then
    begin
      I := PosEx(S[I], S, I + 1);
      if I > 0 then
      begin
        Inc(I);
        Exit;
      end;
    end
    else
    begin
      Back := I;
      while (I <= Last) and not (S[I] in Spaces + ['"', '''', '=', '<', '>', '`']) do
        Inc(I);
      if I > Back then
        Exit;
    end;
    I := From;
    Result := False;
  end;

begin
  Result := 0;
  Last := Length(S);
  if (Start >= Last) or (S[Start] <> '<') then
    Exit;
  if Copy(S, Start, 4) = '<!--' then
  begin
    if Copy(S, Start, 5) = '<!-->' then
      Exit(5);
    if Copy(S, Start, 6) = '<!--->' then
      Exit(6);
    Exit(Till('-->', Start + 4));
  end;
  if Copy(S, Start, 2) = '<?' then
    Exit(Till('?>', Start + 2));
  if Copy(S, Start, 9) = '<![CDATA[' then
    Exit(Till(']]>', Start + 9));
  I := Start + 1;
  if S[I] = '!' then
  begin
    if (I < Last) and (S[I + 1] in ['A'..'Z', 'a'..'z']) then
      Result := Till('>', I);
    Exit;
  end;
  if S[I] = '/' then
    Inc(I);
  if (I > Last) or not (S[I] in ['A'..'Z', 'a'..'z']) then
    Exit;
  while (I <= Last) and (S[I] in WordSigns + ['-', '_', ':']) do
    Inc(I);
  if S[Start + 1] <> '/' then
    while ReadAttribute do ;
  SkipSpace;
  if (I <= Last) and (S[I] = '/') and (S[Start + 1] <> '/') then
    Inc(I);
  if (I <= Last) and (S[I] = '>') then
    Result := I - Start + 1;
end;

function TagName(const Tag: string): string;
var
  I: Integer;
begin
  I := 2;
  if Copy(Tag, 2, 1) = '/' then
    I := 3;
  Result := '';
  while (I <= Length(Tag)) and (Tag[I] in WordSigns + ['-']) do
  begin
    Result := Result + LowerCase(Tag[I]);
    Inc(I);
  end;
end;

function TagAttribute(const Tag, Name: string; out Value: string): Boolean;
var
  I: Integer;

  procedure SkipSpace;
  begin
    while (I <= Length(Tag)) and (Tag[I] in Spaces) do
      Inc(I);
  end;

  function ReadTill(Ends: TSysCharSet): string;
  var
    From: Integer;
  begin
    From := I;
    while (I <= Length(Tag)) and not (Tag[I] in Ends) do
      Inc(I);
    Result := Copy(Tag, From, I - From);
  end;

var
  Found, Text: string;
begin
  Result := False;
  Value := '';
  I := 1;
  ReadTill(Spaces + ['>']);
  while I <= Length(Tag) do
  begin
    SkipSpace;
    Found := LowerCase(ReadTill(Spaces + ['=', '>', '/']));
    if Found = '' then
    begin
      Inc(I);
      Continue;
    end;
    SkipSpace;
    Text := '';
    if (I <= Length(Tag)) and (Tag[I] = '=') then
    begin
      Inc(I);
      SkipSpace;
      if (I <= Length(Tag)) and (Tag[I] in ['"', '''']) then
      begin
        Inc(I);
        Text := ReadTill([Tag[I - 1]]);
        Inc(I);
      end
      else
        Text := ReadTill(Spaces + ['>']);
    end;
    if Found = Name then
    begin
      Value := DecodeEntities(Text);
      Exit(True);
    end;
  end;
end;

{ Links }

function ClosingBracket(const S: string; Start: Integer): Integer;
var
  I, Depth: Integer;
begin
  Result := 0;
  Depth := 0;
  I := Start;
  while I <= Length(S) do
  begin
    case S[I] of
      '\': Inc(I);
      '[': Inc(Depth);
      ']':
        begin
          Dec(Depth);
          if Depth = 0 then
            Exit(I);
        end;
    end;
    Inc(I);
  end;
end;

function ReadTarget(const S: string; var Position: Integer; InParens: Boolean;
  out Link, Title: string): Boolean;
var
  I, From, Depth: Integer;
  Quote: Char;

  procedure SkipSpace;
  begin
    while (I <= Length(S)) and (S[I] in Spaces) do
      Inc(I);
  end;

  { The parenthesis, or the end of the line }
  function IsEnd: Boolean;
  begin
    if InParens then
    begin
      SkipSpace;
      Result := (I <= Length(S)) and (S[I] = ')');
    end
    else
    begin
      while (I <= Length(S)) and (S[I] = ' ') do
        Inc(I);
      Result := (I > Length(S)) or (S[I] = #10);
    end;
    if Result then
      Position := I;
  end;

begin
  Result := False;
  Link := '';
  Title := '';
  I := Position;
  SkipSpace;
  From := I;
  if (I <= Length(S)) and (S[I] = '<') then
  begin
    Inc(I);
    while (I <= Length(S)) and not (S[I] in ['>', '<', #10]) do
    begin
      if S[I] = '\' then
        Inc(I);
      Inc(I);
    end;
    if (I > Length(S)) or (S[I] <> '>') then
      Exit;
    Link := Copy(S, From + 1, I - From - 1);
    Inc(I);
  end
  else
  begin
    Depth := 0;
    while (I <= Length(S)) and not (S[I] in [#0..' ']) do
    begin
      if (S[I] = '\') and (I < Length(S)) and IsEscapable(S[I + 1]) then
        Inc(I)
      else if InParens and (S[I] = '(') then
        Inc(Depth)
      else if InParens and (S[I] = ')') then
      begin
        if Depth = 0 then
          Break;
        Dec(Depth);
      end;
      Inc(I);
    end;
    Link := Copy(S, From, I - From);
    if (Link = '') and not InParens then
      Exit;
  end;
  Link := Unescaped(Link);
  From := I;
  if IsEnd then
    Exit(True);
  I := From;
  SkipSpace;
  if (I > From) and (I <= Length(S)) and (S[I] in ['"', '''', '(']) then
  begin
    Quote := S[I];
    if Quote = '(' then
      Quote := ')';
    Inc(I);
    Depth := I;
    while (I <= Length(S)) and (S[I] <> Quote) do
    begin
      if S[I] = '\' then
        Inc(I);
      Inc(I);
    end;
    if I <= Length(S) then
    begin
      Title := Unescaped(Copy(S, Depth, I - Depth));
      Inc(I);
      if IsEnd then
        Exit(True);
      Title := '';
    end;
  end;
end;

{ TSpanParser }

procedure TSpanParser.Vote(Habit: TMdHabit; const Value: string);
begin
  if FVotes <> nil then
    FVotes.Vote(Habit, Value);
end;

procedure TSpanParser.AddPiece(const Span: TMdSpan; IsLiteral: Boolean);
begin
  if FCount = Length(FPieces) then
    SetLength(FPieces, FCount * 2 + 8);
  FPieces[FCount] := Default(TPiece);
  FPieces[FCount].Span := Span;
  FPieces[FCount].IsLiteral := IsLiteral;
  Inc(FCount);
end;

procedure TSpanParser.FlushText;
begin
  if FText <> '' then
    AddPiece(TextSpan(FText), False);
  FText := '';
end;

{ A run of *, _ or ~ }
procedure TSpanParser.AddRun(var I: Integer);
var
  First, Size: Integer;
  Before, After: Cardinal;
  IsLeft, IsRight: Boolean;
  Run: Char;

  { Beside * a ~ is no sign, because it begins a text of its own. }
  function IsSign(Code: Cardinal): Boolean;
  begin
    Result := IsSignCode(Code) and ((Code <> Ord('~')) or (Run <> '*'));
  end;

begin
  FlushText;
  First := I;
  Run := S[I];
  while (I <= Length(S)) and (S[I] = Run) do
    Inc(I);
  Before := CodeBefore(S, First);
  After := CodeAt(S, I, Size);
  IsLeft := not IsSpaceCode(After) and
    (not IsSign(After) or IsSpaceCode(Before) or IsSign(Before));
  IsRight := not IsSpaceCode(Before) and
    (not IsSign(Before) or IsSpaceCode(After) or IsSign(After));
  AddPiece(TextSpan(Copy(S, First, I - First)), False);
  if (Run = '~') and (I - First > 2) then
    Exit;
  with FPieces[FCount - 1] do
  begin
    Sign := Run;
    Left := I - First;
    CanOpen := IsLeft;
    CanClose := IsRight;
    if Run = '_' then
    begin
      CanOpen := IsLeft and (not IsRight or IsSign(Before));
      CanClose := IsRight and (not IsLeft or IsSign(After));
    end;
    { One tilde between numbers is a range: 14:00~16:00 }
    if (Run = '~') and (Left = 1) then
    begin
      CanOpen := CanOpen and not IsWordCode(Before);
      CanClose := CanClose and not IsWordCode(After);
    end;
  end;
end;

procedure TSpanParser.ReadCode(var I: Integer);
var
  Size, J, Run: Integer;
  Code: string;
begin
  Size := 0;
  while (I + Size <= Length(S)) and (S[I + Size] = '`') do
    Inc(Size);
  J := I + Size;
  Run := 0;
  while (J <= Length(S)) and (Run <> Size) do
  begin
    Run := 0;
    while (J <= Length(S)) and (S[J] <> '`') do
      Inc(J);
    while (J <= Length(S)) and (S[J] = '`') do
    begin
      Inc(J);
      Inc(Run);
    end;
  end;
  if Run <> Size then
  begin
    FText := FText + Copy(S, I, Size);
    Inc(I, Size);
    Exit;
  end;
  Code := StringReplace(Copy(S, I + Size, J - I - 2 * Size), #10, ' ', [rfReplaceAll]);
  if (Trim(Code) <> '') and (Code[1] = ' ') and (Code[Length(Code)] = ' ') then
    Code := Copy(Code, 2, Length(Code) - 2);
  FlushText;
  AddPiece(TextSpan(Code, [mmCode]));
  I := J;
end;

{ An address of the internet without brackets around it }
function TSpanParser.ReadAddress(var I: Integer): Boolean;
var
  J, K, Depth: Integer;
  Start: string;
  Span: TMdSpan;
  IsDone: Boolean;
begin
  Result := False;
  Start := LowerCase(Copy(S, I, 8));
  if StartsStr('http://', Start) then
    J := I + 7
  else if StartsStr('https://', Start) then
    J := I + 8
  else if StartsStr('ftp://', Start) then
    J := I + 6
  else if StartsStr('www.', Start) then
    J := I + 4
  else
    Exit;
  if (J > Length(S)) or not (S[J] in WordSigns + ['-']) then
    Exit;
  while (J <= Length(S)) and not (S[J] in Spaces + ['<']) do
    Inc(J);
  { Signs at the end belong to the sentence. J is behind the address. }
  repeat
    IsDone := True;
    if S[J - 1] = ')' then
    begin
      Depth := 0;
      for K := I to J - 1 do
        Depth := Depth + Ord(S[K] = '(') - Ord(S[K] = ')');
      IsDone := Depth >= 0;
      if not IsDone then
        Dec(J);
    end
    else if S[J - 1] in ['?', '!', '.', ',', ':', ';', '*', '_', '''', '"', '~'] then
    begin
      IsDone := False;
      K := J - 2;
      if S[J - 1] = ';' then
        while S[K] in WordSigns do
          Dec(K);
      if (S[J - 1] = ';') and (S[K] = '&') then
        J := K
      else
        Dec(J);
    end;
  until IsDone;
  FlushText;
  Span := TextSpan(Copy(S, I, J - I));
  Span.IsLink := True;
  Span.Link := Span.Text;
  if StartsStr('www.', Start) then
    Span.Link := 'http://' + Span.Text;
  AddPiece(Span);
  I := J;
  Result := True;
end;

{ An address for mail that begins here }
function TSpanParser.ReadMail(var I: Integer): Boolean;
var
  J, Last: Integer;
  HasDot: Boolean;
  Span: TMdSpan;
begin
  Result := False;
  J := I;
  while (J <= Length(S)) and (S[J] in MailSigns) do
    Inc(J);
  if (J > Length(S)) or (S[J] <> '@') then
    Exit;
  Inc(J);
  HasDot := False;
  Last := 0;
  while (J <= Length(S)) and (S[J] in WordSigns + ['-', '_', '.']) do
  begin
    if S[J] = '.' then
      HasDot := True
    else if HasDot and (S[J] in WordSigns) then
      Last := J;
    Inc(J);
  end;
  if (Last = 0) or ((Last < Length(S)) and (S[Last + 1] in ['-', '_'])) then
    Exit;
  FlushText;
  Span := TextSpan(Copy(S, I, Last - I + 1));
  Span.IsLink := True;
  Span.Link := 'mailto:' + Span.Text;
  AddPiece(Span);
  I := Last + 1;
  Result := True;
end;

{ <address> or a tag }
function TSpanParser.ReadAngle(var I: Integer): Boolean;
var
  J, Size: Integer;
  Span: TMdSpan;

  function IsAddress(const Text: string): Boolean;
  var
    K, Colon: Integer;
  begin
    Colon := Pos(':', Text);
    Result := (Colon > 2) and (Colon <= 33) and (Text[1] in ['A'..'Z', 'a'..'z']);
    for K := 2 to Colon - 1 do
      if not (Text[K] in WordSigns + ['+', '.', '-']) then
        Result := False;
  end;

  function IsMail(const Text: string): Boolean;
  begin
    Result := (Pos('@', Text) > 1) and (PosEx('.', Text, Pos('@', Text)) > 0) and
      (Pos('/', Text) = 0) and (Pos(':', Text) = 0);
  end;

begin
  J := I + 1;
  while (J <= Length(S)) and not (S[J] in [#0..' ', '<', '>']) do
    Inc(J);
  if (J <= Length(S)) and (S[J] = '>') then
  begin
    Span := TextSpan(Copy(S, I + 1, J - I - 1));
    Span.IsLink := True;
    Span.Link := Span.Text;
    if IsMail(Span.Text) then
      Span.Link := 'mailto:' + Span.Text;
    if IsMail(Span.Text) or IsAddress(Span.Text) then
    begin
      FlushText;
      AddPiece(Span);
      I := J + 1;
      Exit(True);
    end;
  end;
  Size := MatchTag(S, I);
  Result := Size > 0;
  if Result then
  begin
    FlushText;
    ReadHtml(Copy(S, I, Size));
    Inc(I, Size);
    { The new line behind <br> is the same one. }
    if (FCount > 0) and (FPieces[FCount - 1].Span.Kind = skBreak) and (I <= Length(S)) and
      (S[I] = #10) then
      Inc(I);
  end;
end;

procedure TSpanParser.ReadHtml(const Tag: string);
const
  Formats: array[0..8] of string = ('a', 'b', 'code', 'del', 'em', 'i', 's', 'strike', 'strong');
var
  Name, Value: string;
  Span: TMdSpan;
begin
  Name := TagName(Tag);
  if Copy(Tag, 1, 2) = '</' then
  begin
    AddPiece(ThingSpan(skTag, Tag));
    CloseTag(Name);
    Exit;
  end;
  if Name = 'br' then
  begin
    AddPiece(ThingSpan(skBreak));
    Vote(mhBreak, 'html');
  end
  else if Name = 'img' then
  begin
    Span := ThingSpan(skImage);
    TagAttribute(Tag, 'src', Span.Source);
    TagAttribute(Tag, 'alt', Span.Text);
    TagAttribute(Tag, 'title', Span.Title);
    TagAttribute(Tag, 'width', Span.Width);
    TagAttribute(Tag, 'height', Span.Height);
    AddPiece(Span);
  end
  else
  begin
    AddPiece(ThingSpan(skTag, Tag));
    if (AnsiIndexStr(Name, Formats) >= 0) or
      ((Name = 'span') and TagAttribute(Tag, 'data-redaction', Value)) then
      FPieces[FCount - 1].Tag := Name;
  end;
end;

{ Its tag is the last piece. }
procedure TSpanParser.CloseTag(const Name: string);
var
  First, I: Integer;
  Value, Title: string;
begin
  First := FCount - 2;
  while (First >= 0) and (FPieces[First].Tag <> Name) do
    Dec(First);
  if (Name = '') or (First < 0) then
    Exit;
  case AnsiIndexStr(Name, ['b', 'strong', 'i', 'em', 'del', 's', 'strike', 'code', 'a', 'span']) of
    0, 1: MarkPieces(First + 1, FCount - 2, mmBold);
    2, 3: MarkPieces(First + 1, FCount - 2, mmItalic);
    4, 5, 6: MarkPieces(First + 1, FCount - 2, mmStrike);
    7: MarkPieces(First + 1, FCount - 2, mmCode);
    8:
      begin
        if not TagAttribute(FPieces[First].Span.Text, 'href', Value) then
          Exit;
        TagAttribute(FPieces[First].Span.Text, 'title', Title);
        for I := First + 1 to FCount - 2 do
        begin
          FPieces[I].Span.IsLink := True;
          FPieces[I].Span.Link := Value;
          FPieces[I].Span.LinkTitle := Title;
        end;
      end;
    9:
      begin
        TagAttribute(FPieces[First].Span.Text, 'data-label', Value);
        Value := Trim(Value);
        if Value = '' then
          Value := 'private';
        MarkPieces(First + 1, FCount - 2, mmRedact, Value);
      end;
  end;
  { The marks take the place of the tags. }
  FPieces[First].Span := TextSpan('');
  FPieces[First].Tag := '';
  Dec(FCount);
end;

{ [[note]], ![[note]] and [^1] }
function TSpanParser.ReadNote(var I: Integer): Boolean;
var
  J, First, Pipe: Integer;
  Span: TMdSpan;
begin
  Result := False;
  First := I + Ord(S[I] = '!');
  if Copy(S, First, 2) = '[[' then
  begin
    J := First + 2;
    Pipe := 0;
    while (J <= Length(S)) and not (S[J] in ['[', ']', #10]) do
    begin
      if (S[J] = '|') and (Pipe = 0) then
        Pipe := J;
      Inc(J);
    end;
    if (Copy(S, J, 2) <> ']]') or (J = First + 2) or (Pipe = First + 2) or
      ((Pipe > 0) and (Pipe = J - 1)) then
      Exit;
    Inc(J, 2);
    if S[I] = '!' then
      Span := ThingSpan(skEmbed, Copy(S, I, J - I))
    else
      Span := TextSpan(Copy(S, I, J - I), [mmWiki]);
  end
  else if Copy(S, I, 2) = '[^' then
  begin
    J := I + 2;
    while (J <= Length(S)) and not (S[J] in ['[', ']', '^', #0..' ']) do
      Inc(J);
    if (J > Length(S)) or (S[J] <> ']') or (J = I + 2) then
      Exit;
    Span := ThingSpan(skFootnote, Copy(S, I + 2, J - I - 2));
    Inc(J);
  end
  else
    Exit;
  FlushText;
  AddPiece(Span);
  I := J;
  Result := True;
end;

{ Where the brackets lead that end before After. Moves After behind what belongs to them. }
function TSpanParser.FindTarget(const Name: string; var After: Integer;
  out Link, Title: string): Boolean;
var
  First, Last: Integer;
  Reference: string;
begin
  First := After;
  Result := False;
  if Copy(S, First, 1) = '(' then
  begin
    Inc(After);
    Result := ReadTarget(S, After, True, Link, Title);
    Inc(After);
  end;
  if Result or (FReferences = nil) then
    Exit;
  After := First;
  if Copy(S, First, 1) = '[' then
  begin
    Last := ClosingBracket(S, First);
    if Last > 0 then
    begin
      Reference := Copy(S, First + 1, Last - First - 1);
      if Trim(Reference) = '' then
        Reference := Name;
      Result := FReferences.Find(Reference, Link, Title);
      After := Last + 1;
      if Result then
        Exit;
    end;
  end;
  After := First;
  Result := (Name <> '') and FReferences.Find(Name, Link, Title);
end;

procedure TSpanParser.CloseBracket(var I: Integer);
var
  Opener, J, After: Integer;
  Name, Link, Title: string;
  Span: TMdSpan;
begin
  FlushText;
  Opener := FCount - 1;
  while (Opener >= 0) and not (FPieces[Opener].Sign in ['[', '!']) do
    Dec(Opener);
  After := I + 1;
  if Opener >= 0 then
    Name := Copy(S, FPieces[Opener].Place, I - FPieces[Opener].Place);
  if (Opener < 0) or not FPieces[Opener].IsActive or not FindTarget(Name, After, Link, Title) then
  begin
    if Opener >= 0 then
      FPieces[Opener].Sign := #0;
    FText := ']';
    Inc(I);
    Exit;
  end;
  if FPieces[Opener].Sign = '!' then
  begin
    FCount := Opener;
    Span := ThingSpan(skImage, Unescaped(Name));
    Span.Source := Link;
    Span.Title := Title;
    AddPiece(Span);
  end
  else
  begin
    Emphasize(Opener + 1);
    for J := Opener + 1 to FCount - 1 do
    begin
      FPieces[J].Span.IsLink := True;
      FPieces[J].Span.Link := Link;
      FPieces[J].Span.LinkTitle := Title;
    end;
    FPieces[Opener].Sign := #0;
    FPieces[Opener].Span.Text := '';
    { There is no link in a link. }
    for J := 0 to Opener - 1 do
      if FPieces[J].Sign = '[' then
        FPieces[J].IsActive := False;
  end;
  I := After;
end;

procedure TSpanParser.MarkPieces(First, Last: Integer; Mark: TMdMark; const Reason: string);
var
  I: Integer;
begin
  for I := First to Last do
  begin
    Include(FPieces[I].Span.Marks, Mark);
    if Mark = mmRedact then
      FPieces[I].Span.Reason := Reason;
  end;
end;

{ Finds the pairs among the runs from First on }
procedure TSpanParser.Emphasize(First: Integer);
var
  Closer, Opener, Used, I, Group, Rest: Integer;
  { No run before this one can open for a closing run of the same kind. }
  Bottom: array[0..1, 0..5] of Integer;
  Mark: TMdMark;

  { A pair needs runs of the same length for ~, and for the others the rule of three. }
  function Fits: Boolean;
  begin
    Result := (FPieces[Opener].Sign = FPieces[Closer].Sign) and FPieces[Opener].CanOpen and
      (FPieces[Opener].Left > 0);
    if not Result then
      Exit;
    if Group > 1 then
      Result := FPieces[Opener].Left = FPieces[Closer].Left
    else if FPieces[Opener].CanClose or FPieces[Closer].CanOpen then
      Result := ((FPieces[Opener].Left + FPieces[Closer].Left) mod 3 <> 0) or
        ((FPieces[Opener].Left mod 3 = 0) and (FPieces[Closer].Left mod 3 = 0));
  end;

begin
  for Group := 0 to 1 do
    for Rest := 0 to 5 do
      Bottom[Group, Rest] := First;
  Closer := First;
  while Closer < FCount do
  begin
    if not (FPieces[Closer].Sign in ['*', '_', '~']) or not FPieces[Closer].CanClose or
      (FPieces[Closer].Left = 0) then
    begin
      Inc(Closer);
      Continue;
    end;
    Group := Pos(FPieces[Closer].Sign, '*_~') - 1;
    Rest := FPieces[Closer].Left mod 3 + 3 * Ord(FPieces[Closer].CanOpen);
    Used := First;
    if Group < 2 then
      Used := Bottom[Group, Rest];
    Opener := Closer - 1;
    while (Opener >= Used) and not Fits do
      Dec(Opener);
    if Opener < Used then
    begin
      if Group < 2 then
        Bottom[Group, Rest] := Closer;
      Inc(Closer);
      Continue;
    end;
    Mark := mmItalic;
    Used := 1;
    if (FPieces[Opener].Left > 1) and (FPieces[Closer].Left > 1) then
    begin
      Mark := mmBold;
      Used := 2;
    end;
    if Group > 1 then
      Mark := mmStrike
    else if Used = 2 then
      Vote(mhBold, StringOfChar(FPieces[Closer].Sign, 2))
    else
      Vote(mhItalic, FPieces[Closer].Sign);
    MarkPieces(Opener + 1, Closer - 1, Mark);
    Dec(FPieces[Opener].Left, Used);
    Dec(FPieces[Closer].Left, Used);
    SetLength(FPieces[Opener].Span.Text, FPieces[Opener].Left);
    SetLength(FPieces[Closer].Span.Text, FPieces[Closer].Left);
    for I := Opener + 1 to Closer - 1 do
    begin
      FPieces[I].CanOpen := False;
      FPieces[I].CanClose := False;
    end;
  end;
  { What is left is text. }
  for I := First to FCount - 1 do
    if FPieces[I].Sign in ['*', '_', '~'] then
      FPieces[I].Sign := #0;
end;

function TSpanParser.IsPlain(Index: Integer): Boolean;
begin
  Result := (FPieces[Index].Span.Kind = skText) and not FPieces[Index].IsLiteral and
    not (mmCode in FPieces[Index].Span.Marks);
end;

{ Neighbours that look the same become one. }
procedure TSpanParser.JoinPieces;
var
  I, Last: Integer;
begin
  Last := -1;
  for I := 0 to FCount - 1 do
  begin
    if (FPieces[I].Span.Kind = skText) and (FPieces[I].Span.Text = '') then
      Continue;
    if (Last >= 0) and IsPlain(I) and IsPlain(Last) and
      SameLook(FPieces[I].Span, FPieces[Last].Span) then
      FPieces[Last].Span.Text := FPieces[Last].Span.Text + FPieces[I].Span.Text
    else
    begin
      Inc(Last);
      FPieces[Last] := FPieces[I];
    end;
  end;
  FCount := Last + 1;
end;

{ ==marked== text that begins and ends in one piece }
procedure TSpanParser.HighlightInside;
var
  Old: array of TPiece;
  I, J, Last, At, Search: Integer;
  Text: string;

  procedure AddPart(From, Behind: Integer; IsMarked: Boolean);
  begin
    if Behind <= From then
      Exit;
    AddPiece(Old[I].Span, False);
    FPieces[FCount - 1].Span.Text := Copy(Text, From, Behind - From);
    if IsMarked then
      Include(FPieces[FCount - 1].Span.Marks, mmHighlight);
  end;

begin
  Old := Copy(FPieces, 0, FCount);
  FCount := 0;
  for I := 0 to High(Old) do
  begin
    AddPiece(Old[I].Span, Old[I].IsLiteral);
    Text := Old[I].Span.Text;
    if not IsPlain(FCount - 1) or (Pos('==', Text) = 0) then
      Continue;
    Dec(FCount);
    At := 1;
    Search := 1;
    repeat
      J := PosEx('==', Text, Search);
      if J = 0 then
        Break;
      Last := J + 2;
      while (Last <= Length(Text)) and not (Text[Last] in ['=', #10]) do
        Inc(Last);
      Search := J + 1;
      if (Last > J + 2) and (Copy(Text, Last, 2) = '==') then
      begin
        AddPart(At, J, False);
        AddPart(J + 2, Last, True);
        At := Last + 2;
        Search := At;
      end;
    until False;
    AddPart(At, Length(Text) + 1, False);
  end;
end;

{ ==marked **text**== that goes over other pieces }
procedure TSpanParser.HighlightAcross;
var
  First, Last, I, At, Behind: Integer;
  Text: string;

  { Makes two pieces of one. The two signs between them are left out. }
  procedure Split(Index, At: Integer);
  var
    K: Integer;
  begin
    AddPiece(TextSpan(''));
    for K := FCount - 1 downto Index + 1 do
      FPieces[K] := FPieces[K - 1];
    FPieces[Index].Span.Text := Copy(FPieces[Index].Span.Text, 1, At - 1);
    FPieces[Index + 1].Span.Text := Copy(FPieces[Index + 1].Span.Text, At + 2, MaxInt);
  end;

begin
  First := 0;
  while First < FCount do
  begin
    Text := FPieces[First].Span.Text;
    At := RPos('==', Text);
    if IsPlain(First) and (At > 0) and (Pos(#10, Text) = 0) and
      (Pos('=', Copy(Text, At + 2, MaxInt)) = 0) and not (Copy(Text, At + 2, 1) = ' ') then
      for Last := First + 1 to FCount - 1 do
      begin
        Text := FPieces[Last].Span.Text;
        Behind := Pos('==', Text);
        if not IsPlain(Last) or (Behind = 0) or (Pos(#10, Text) > 0) or
          ((Behind > 1) and (Text[Behind - 1] = ' ')) then
          Continue;
        Split(Last, Behind);
        Split(First, At);
        for I := First + 1 to Last + 1 do
          Include(FPieces[I].Span.Marks, mmHighlight);
        First := Last + 1;
        Break;
      end;
    Inc(First);
  end;
end;

{ A new line in the file. After two spaces it is one that stays. }
procedure TSpanParser.ReadBreak(var I: Integer);
var
  J, Next: Integer;
begin
  J := Length(FText);
  while (J > 0) and (FText[J] = ' ') do
    Dec(J);
  Next := I;
  while (Next <= Length(S)) and (S[Next] in Spaces) do
    Inc(Next);
  if (Length(FText) - J > 1) and (Next <= Length(S)) then
  begin
    SetLength(FText, J);
    FlushText;
    AddPiece(ThingSpan(skBreak));
    Vote(mhBreak, 'spaces');
  end
  else
    FText := FText + #10;
  Inc(I);
end;

function TSpanParser.Parse(const Text: string; References: TMdReferences): TMdSpans;
var
  I, Size: Integer;
  Part: string;

  { The sign is text. }
  procedure Take;
  begin
    FText := FText + S[I];
    Inc(I);
  end;

begin
  S := Text;
  FReferences := References;
  I := 1;
  while I <= Length(S) do
    case S[I] of
      '\':
        if Copy(S, I + 1, 1) = #10 then
        begin
          FlushText;
          AddPiece(ThingSpan(skBreak));
          Vote(mhBreak, 'backslash');
          Inc(I, 2);
        end
        else if (I < Length(S)) and IsEscapable(S[I + 1]) then
        begin
          FlushText;
          AddPiece(TextSpan(S[I + 1]));
          Inc(I, 2);
        end
        else
          Take;
      #10: ReadBreak(I);
      '`': ReadCode(I);
      '*', '_', '~': AddRun(I);
      '$':
        begin
          Size := MatchFormula(S, I, Part);
          if Size > 0 then
          begin
            FlushText;
            AddPiece(ThingSpan(skMath, Part));
            Inc(I, Size);
          end
          else
            Take;
        end;
      '&':
        begin
          Size := MatchEntity(S, I, Part);
          if Size > 0 then
          begin
            FText := FText + Part;
            Inc(I, Size);
          end
          else
            Take;
        end;
      '<':
        if not ReadAngle(I) then
          Take;
      '[', '!':
        if not ReadNote(I) then
          if (S[I] = '[') or (Copy(S, I, 2) = '![') then
          begin
            FlushText;
            Size := 1 + Ord(S[I] = '!');
            AddPiece(TextSpan(Copy(S, I, Size)), False);
            FPieces[FCount - 1].Sign := S[I];
            FPieces[FCount - 1].IsActive := True;
            Inc(I, Size);
            FPieces[FCount - 1].Place := I;
          end
          else
            Take;
      ']': CloseBracket(I);
    else
      if (S[I] in ['h', 'H', 'f', 'F', 'w', 'W']) and ReadAddress(I) then
        Continue;
      if (S[I] in MailSigns) and ((I = 1) or not (S[I - 1] in MailSigns)) and ReadMail(I) then
        Continue;
      Take;
    end;
  FlushText;
  Emphasize(0);
  JoinPieces;
  HighlightInside;
  HighlightAcross;
  Result := nil;
  SetLength(Result, FCount);
  for I := 0 to FCount - 1 do
    Result[I] := FPieces[I].Span;
  Result := Merged(Result);
end;

function ParseSpans(const Text: string; References: TMdReferences; Votes: TMdVotes): TMdSpans;
var
  Parser: TSpanParser;
begin
  if Text = '' then
    Exit(nil);
  Parser := TSpanParser.Create;
  Parser.FVotes := Votes;
  try
    Result := Parser.Parse(Text, References);
  finally
    Parser.Free;
  end;
end;

initialization
  Entities := TStringList.Create;
  Entities.CaseSensitive := True;
  Entities.Delimiter := ' ';
  Entities.StrictDelimiter := True;
  Entities.DelimitedText := EntityNames;

finalization
  Entities.Free;

end.
