{ How the elements of a book look: its style sheets and what browsers do without them. It knows
  what books use for text, tables and pictures, and leaves out what moves things around freely. }
unit Office.Epub.Style;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.Epub.Xml;

type
  TCssDisplay = (cdInline, cdBlock, cdNone, cdItem, cdTable, cdRowGroup, cdRow, cdCell, cdCaption);
  TCssAlign = (caStart, caLeft, caRight, caCenter, caJustify);
  TCssSpace = (csNormal, csPre, csPreWrap, csPreLine, csNoWrap);

  { Pixels, or a part of the room when IsPart is set, or nothing at all }
  TCssLength = record
    IsSet, IsPart: Boolean;
    Value: Double;
    function Of_(Room: Double): Double;
  end;

  TCssBorder = record
    Width: Double;
    Color: LongWord;
    HasColor: Boolean;
    IsDashed, IsDouble: Boolean;
  end;

  { Sides go from the top one clockwise. }
  TCssSide = 0..3;

  TCssStyle = record
    { These go down to what is inside. }
    Family: string;
    Size: Double;
    { A factor of the size, or pixels. Both are 0 for what the font says. }
    LineFactor, LinePixels: Double;
    IsBold, IsItalic: Boolean;
    Color: LongWord;
    Align: TCssAlign;
    Indent: TCssLength;
    ListKind: string;
    Space: TCssSpace;
    LetterSpace: Double;
    IsUpper, IsLower: Boolean;
    IsHidden: Boolean;
    { Lines go to all text inside, though the property itself does not go down. }
    IsUnderlined, IsStruck: Boolean;
    CollapsesBorders: Boolean;
    { These do not. }
    Display: TCssDisplay;
    Back: LongWord;
    HasBack: Boolean;
    Margin, Padding: array[TCssSide] of TCssLength;
    { Margins that take what is left }
    IsAuto: array[TCssSide] of Boolean;
    Border: array[TCssSide] of TCssBorder;
    Width, Height, MaxWidth, MaxHeight: TCssLength;
    { How far letters are raised, as a part of the size }
    Raise_: Double;
    { top, middle or bottom, in cells }
    VerticalAlign: string;
    IsFloating: Boolean;
    { A new page begins in the preview. }
    BreaksBefore, BreaksAfter: Boolean;
  end;

  TCssDeclaration = record
    Name, Value: string;
    IsImportant: Boolean;
  end;
  TCssDeclarations = array of TCssDeclaration;

  TCssRules = class
  private type
    TStep = record
      Tag, Id: string;
      Classes: array of string;
      Attributes: array of record
        Name, Value: string;
        HasValue: Boolean;
      end;
      IsFirst, IsLast: Boolean;
      { It has to be the parent of the next one, or the one right before it. }
      IsParent, IsBefore: Boolean;
    end;
    TRule = class
      Steps: array of TStep;
      Weight: Integer;
      Look: TCssDeclarations;
    end;
  private
    FRules: TObjectList;
    { Files that are read already }
    FNames: TStringList;
    procedure AddRule(const Selector: string; const Look: TCssDeclarations);
    function Fits(const Step: TStep; Node: TEpubNode): Boolean;
    function Matches(Rule: TRule; Node: TEpubNode; Index: Integer): Boolean;
  public
    constructor Create;
    destructor Destroy; override;
    { OnImport is asked for other sheets that this one names. }
    procedure Add(const Text: string);
    { Base is the size of plain text. }
    function StyleOf(Node: TEpubNode; const Parent: TCssStyle; Base: Double): TCssStyle;
    function Count: Integer;
  end;

{ What everything is in }
function RootStyle(Size: Double): TCssStyle;
{ The links to other sheets at the beginning of one }
function ImportsOf(const Text: string): TStringArray;
{ False for what is no color. The result has the opacity in its highest byte. }
function CssColor(const Text: string; out Color: LongWord): Boolean;

implementation

uses
  Math, Office.Epub.Chapter;

function TCssLength.Of_(Room: Double): Double;
begin
  if not IsSet then
    Result := 0
  else if IsPart then
    Result := Value * Room
  else
    Result := Value;
end;

function Pixels(Value: Double): TCssLength;
begin
  Result.IsSet := True;
  Result.IsPart := False;
  Result.Value := Value;
end;

function RootStyle(Size: Double): TCssStyle;
begin
  Result := Default(TCssStyle);
  Result.Family := 'serif';
  Result.Size := Size;
  Result.Color := $FF000000;
  Result.ListKind := 'disc';
  Result.Display := cdBlock;
end;

{ Reading }

function WithoutComments(const Text: string): string;
var
  P, E: Integer;
begin
  Result := Text;
  P := Pos('/*', Result);
  while P > 0 do
  begin
    E := Pos('*/', Result, P + 2);
    if E = 0 then
      E := Length(Result);
    System.Delete(Result, P, E + 2 - P);
    System.Insert(' ', Result, P);
    P := Pos('/*', Result);
  end;
end;

function ImportsOf(const Text: string): TStringArray;
var
  S, Name: string;
  P, E: Integer;
begin
  Result := nil;
  S := WithoutComments(Text);
  P := Pos('@import', LowerCase(S));
  while P > 0 do
  begin
    E := Pos(';', S, P);
    if E = 0 then Exit;
    Name := Trim(Copy(S, P + 7, E - P - 7));
    if SameText(Copy(Name, 1, 4), 'url(') then
      Name := Trim(Copy(Name, 5, Pos(')', Name + ')') - 5))
    else if (Name <> '') and (Name[1] in ['"', '''']) then
      Name := Copy(Name, 1, Pos(Name[1], Name, 2));
    Name := Name.Trim(['"', '''', ' ']);
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := Name;
    P := Pos('@import', LowerCase(S), E);
  end;
end;

{ The place behind the block that begins with a brace at P }
function BehindBlock(const S: string; P: Integer): Integer;
var
  Depth: Integer;
  Quote: Char;
begin
  Depth := 0;
  Quote := #0;
  Result := P;
  while Result <= Length(S) do
  begin
    if Quote <> #0 then
    begin
      if S[Result] = Quote then
        Quote := #0;
    end
    else
      case S[Result] of
        '"', '''': Quote := S[Result];
        '{': Inc(Depth);
        '}':
        begin
          Dec(Depth);
          if Depth = 0 then Exit(Result + 1);
        end;
      end;
    Inc(Result);
  end;
end;

function ReadDeclarations(const Text: string): TCssDeclarations;
var
  P, E, C: Integer;
  Part: string;
  Quote: Char;
  Depth: Integer;
begin
  Result := nil;
  P := 1;
  while P <= Length(Text) do
  begin
    { A semicolon can be within a text or an address. }
    E := P;
    Quote := #0;
    Depth := 0;
    while (E <= Length(Text)) and ((Text[E] <> ';') or (Quote <> #0) or (Depth > 0)) do
    begin
      if Quote <> #0 then
      begin
        if Text[E] = Quote then
          Quote := #0;
      end
      else if Text[E] in ['"', ''''] then
        Quote := Text[E]
      else if Text[E] = '(' then
        Inc(Depth)
      else if Text[E] = ')' then
        Dec(Depth);
      Inc(E);
    end;
    Part := Copy(Text, P, E - P);
    P := E + 1;
    C := Pos(':', Part);
    if C = 0 then Continue;
    SetLength(Result, Length(Result) + 1);
    with Result[High(Result)] do
    begin
      Name := LowerCase(Trim(Copy(Part, 1, C - 1)));
      Value := Trim(Copy(Part, C + 1, MaxInt));
      C := Pos('!', Value);
      IsImportant := (C > 0) and SameText(Trim(Copy(Value, C + 1, 20)), 'important');
      if IsImportant then
        Value := Trim(Copy(Value, 1, C - 1));
      if Copy(Name, 1, 6) = '-epub-' then
        System.Delete(Name, 1, 6)
      else if Copy(Name, 1, 8) = '-webkit-' then
        System.Delete(Name, 1, 8);
    end;
  end;
end;

constructor TCssRules.Create;
begin
  inherited;
  FRules := TObjectList.Create(True);
  FNames := TStringList.Create;
end;

destructor TCssRules.Destroy;
begin
  FRules.Free;
  FNames.Free;
  inherited;
end;

function TCssRules.Count: Integer;
begin
  Result := FRules.Count;
end;

procedure TCssRules.Add(const Text: string);
var
  S, Head, Selector: string;
  P, E, B, K: Integer;
  Look: TCssDeclarations;
  Parts: TStringArray;
begin
  S := WithoutComments(Text);
  P := 1;
  while P <= Length(S) do
  begin
    while (P <= Length(S)) and (S[P] in [#9, #10, #12, #13, ' ', '}', ';']) do
      Inc(P);
    if P > Length(S) then Break;
    { Marks of old HTML around it }
    if Copy(S, P, 4) = '<!--' then
    begin
      Inc(P, 4);
      Continue;
    end;
    if Copy(S, P, 3) = '-->' then
    begin
      Inc(P, 3);
      Continue;
    end;
    B := Pos('{', S, P);
    if S[P] = '@' then
    begin
      E := Pos(';', S, P);
      if (E > 0) and ((B = 0) or (E < B)) then
      begin
        P := E + 1;
        Continue;
      end;
      if B = 0 then Break;
      Head := LowerCase(Copy(S, P, B - P));
      E := BehindBlock(S, B);
      { Rules for screens count, and those for certain sizes or for printers do not. }
      if (Pos('@media', Head) = 1) and (Pos('(', Head) = 0) and (Pos('not', Head) = 0) and
        ((Pos('all', Head) > 0) or (Pos('screen', Head) > 0)) then
        Add(Copy(S, B + 1, E - B - 2));
      P := E;
      Continue;
    end;
    if B = 0 then Break;
    E := BehindBlock(S, B);
    Look := ReadDeclarations(Copy(S, B + 1, E - B - 2));
    if Look <> nil then
    begin
      Parts := Copy(S, P, B - P).Split([',']);
      for K := 0 to High(Parts) do
      begin
        Selector := Trim(Parts[K]);
        if Selector <> '' then
          AddRule(Selector, Look);
      end;
    end;
    P := E;
  end;
end;

procedure TCssRules.AddRule(const Selector: string; const Look: TCssDeclarations);
var
  Rule: TRule;
  P, E: Integer;
  Name: string;

  function ReadName: string;
  begin
    E := P;
    while (P <= Length(Selector)) and (Selector[P] in ['a'..'z', 'A'..'Z', '0'..'9', '-', '_',
      '\', #$80..#$FF]) do
      Inc(P);
    Result := StringReplace(Copy(Selector, E, P - E), '\', '', [rfReplaceAll]);
  end;

  procedure NewStep;
  begin
    SetLength(Rule.Steps, Length(Rule.Steps) + 1);
    Rule.Steps[High(Rule.Steps)] := Default(TStep);
  end;

begin
  Rule := TRule.Create;
  Rule.Look := Look;
  NewStep;
  P := 1;
  while P <= Length(Selector) do
    with Rule.Steps[High(Rule.Steps)] do
      case Selector[P] of
        #9, #10, #12, #13, ' ', '>', '+', '~':
        begin
          Name := '';
          while (P <= Length(Selector)) and (Selector[P] in [#9, #10, #12, #13, ' ', '>', '+',
            '~']) do
          begin
            if Selector[P] in ['>', '+', '~'] then
              Name := Selector[P];
            Inc(P);
          end;
          if Name = '~' then
          begin
            Rule.Free;
            Exit;
          end;
          IsParent := Name = '>';
          IsBefore := Name = '+';
          NewStep;
        end;
        '*':
          Inc(P);
        '#':
        begin
          Inc(P);
          Id := ReadName;
          Inc(Rule.Weight, 10000);
        end;
        '.':
        begin
          Inc(P);
          Name := ReadName;
          SetLength(Classes, Length(Classes) + 1);
          Classes[High(Classes)] := Name;
          Inc(Rule.Weight, 100);
        end;
        '[':
        begin
          E := Pos(']', Selector, P);
          if E = 0 then
          begin
            Rule.Free;
            Exit;
          end;
          Name := Copy(Selector, P + 1, E - P - 1);
          P := E + 1;
          SetLength(Attributes, Length(Attributes) + 1);
          E := Pos('=', Name);
          Attributes[High(Attributes)].HasValue := E > 0;
          if E > 0 then
          begin
            Attributes[High(Attributes)].Value := Trim(Copy(Name, E + 1, MaxInt)).Trim(['"',
              '''']);
            Name := Copy(Name, 1, E - 1);
          end;
          Attributes[High(Attributes)].Name := StringReplace(LowerCase(Name.Trim(['~', '|', '^',
            '$', '*', ' '])), '|', ':', []);
          Inc(Rule.Weight, 100);
        end;
        ':':
        begin
          while (P <= Length(Selector)) and (Selector[P] = ':') do
            Inc(P);
          Name := LowerCase(ReadName);
          if Name = 'first-child' then
            IsFirst := True
          else if Name = 'last-child' then
            IsLast := True
          else if (Name <> 'link') and (Name <> 'root') then
          begin
            { Parts of an element and other states are not known. }
            Rule.Free;
            Exit;
          end;
          Inc(Rule.Weight, 100);
        end;
      else
        Tag := LowerCase(ReadName);
        if Tag = '' then
        begin
          Rule.Free;
          Exit;
        end;
        Inc(Rule.Weight);
      end;
  { What comes later wins at the same weight. }
  FRules.Add(Rule);
end;

function HasWord(const Word, Text: string): Boolean;
var
  P: Integer;
begin
  P := Pos(Word, Text);
  while P > 0 do
  begin
    if ((P = 1) or (Text[P - 1] <= ' ')) and ((P + Length(Word) > Length(Text)) or
      (Text[P + Length(Word)] <= ' ')) then Exit(True);
    P := Pos(Word, Text, P + 1);
  end;
  Result := False;
end;

{ The element before or after this one, or nil }
function Beside(Node: TEpubNode; Step: Integer): TEpubNode;
var
  I: Integer;
begin
  Result := nil;
  if Node.Parent = nil then Exit;
  I := 0;
  while Node.Parent.Items[I] <> Node do
    Inc(I);
  Inc(I, Step);
  while (I >= 0) and (I <= High(Node.Parent.Items)) do
  begin
    if Node.Parent.Items[I].Kind = nkElement then Exit(Node.Parent.Items[I]);
    Inc(I, Step);
  end;
end;

function TCssRules.Fits(const Step: TStep; Node: TEpubNode): Boolean;
var
  I: Integer;
  Names: string;
begin
  Result := False;
  if (Step.Tag <> '') and not SameText(Step.Tag, Node.Local) then Exit;
  if (Step.Id <> '') and (Node.Attribute('id') <> Step.Id) then Exit;
  if Step.Classes <> nil then
  begin
    Names := Node.Attribute('class');
    for I := 0 to High(Step.Classes) do
      if not HasWord(Step.Classes[I], Names) then Exit;
  end;
  for I := 0 to High(Step.Attributes) do
    if not Node.Has(Step.Attributes[I].Name) or Step.Attributes[I].HasValue and
      not HasWord(Step.Attributes[I].Value, Node.Attribute(Step.Attributes[I].Name)) then Exit;
  if Step.IsFirst and (Beside(Node, -1) <> nil) then Exit;
  if Step.IsLast and (Beside(Node, 1) <> nil) then Exit;
  Result := True;
end;

function TCssRules.Matches(Rule: TRule; Node: TEpubNode; Index: Integer): Boolean;
var
  Other: TEpubNode;
begin
  if not Fits(Rule.Steps[Index], Node) then Exit(False);
  if Index = 0 then Exit(True);
  if Rule.Steps[Index - 1].IsBefore then
  begin
    Other := Beside(Node, -1);
    Exit((Other <> nil) and Matches(Rule, Other, Index - 1));
  end;
  Other := Node.Parent;
  while Other <> nil do
  begin
    if Matches(Rule, Other, Index - 1) then Exit(True);
    if Rule.Steps[Index - 1].IsParent then Exit(False);
    Other := Other.Parent;
  end;
  Result := False;
end;

{ Values }

function ReadNumber(const Text: string; out Value: Double; out Rest: string): Boolean;
var
  P: Integer;
  Settings: TFormatSettings;
begin
  P := 1;
  while (P <= Length(Text)) and (Text[P] in ['0'..'9', '.', '+', '-']) do
    Inc(P);
  Settings := DefaultFormatSettings;
  Settings.DecimalSeparator := '.';
  Result := TryStrToFloat(Copy(Text, 1, P - 1), Value, Settings);
  Rest := LowerCase(Trim(Copy(Text, P, MaxInt)));
end;

function ReadLength(const Text: string; Size, Root: Double; out Length_: TCssLength): Boolean;
var
  Value: Double;
  Unit_: string;
begin
  Length_ := Default(TCssLength);
  Result := ReadNumber(Text, Value, Unit_);
  if not Result then Exit;
  Length_.IsSet := True;
  if (Unit_ = '') or (Unit_ = 'px') then
    Length_.Value := Value
  else if Unit_ = 'em' then
    Length_.Value := Value * Size
  else if Unit_ = 'rem' then
    Length_.Value := Value * Root
  else if (Unit_ = 'ex') or (Unit_ = 'ch') then
    Length_.Value := Value * Size / 2
  else if Unit_ = 'pt' then
    Length_.Value := Value * 4 / 3
  else if Unit_ = 'pc' then
    Length_.Value := Value * 16
  else if Unit_ = 'in' then
    Length_.Value := Value * 96
  else if Unit_ = 'cm' then
    Length_.Value := Value * 96 / 2.54
  else if Unit_ = 'mm' then
    Length_.Value := Value * 9.6 / 2.54
  else if (Unit_ = '%') or (Unit_ = 'vw') then
  begin
    Length_.IsPart := True;
    Length_.Value := Value / 100;
  end
  else
    Result := False;
  Length_.IsSet := Result;
end;

function CssColor(const Text: string; out Color: LongWord): Boolean;
const
  Names: array[0..38, 0..1] of string = (('black', '000000'), ('white', 'FFFFFF'),
    ('red', 'FF0000'), ('green', '008000'), ('blue', '0000FF'), ('gray', '808080'),
    ('grey', '808080'), ('silver', 'C0C0C0'), ('maroon', '800000'), ('navy', '000080'),
    ('purple', '800080'), ('teal', '008080'), ('olive', '808000'), ('yellow', 'FFFF00'),
    ('orange', 'FFA500'), ('lime', '00FF00'), ('aqua', '00FFFF'), ('cyan', '00FFFF'),
    ('fuchsia', 'FF00FF'), ('magenta', 'FF00FF'), ('brown', 'A52A2A'), ('pink', 'FFC0CB'),
    ('gold', 'FFD700'), ('beige', 'F5F5DC'), ('ivory', 'FFFFF0'), ('lightgray', 'D3D3D3'),
    ('lightgrey', 'D3D3D3'), ('darkgray', 'A9A9A9'), ('darkgrey', 'A9A9A9'),
    ('dimgray', '696969'), ('dimgrey', '696969'), ('whitesmoke', 'F5F5F5'),
    ('gainsboro', 'DCDCDC'), ('darkred', '8B0000'), ('darkblue', '00008B'),
    ('darkgreen', '006400'), ('steelblue', '4682B4'), ('crimson', 'DC143C'),
    ('indigo', '4B0082'));
var
  S: string;
  Parts: TStringArray;
  I: Integer;
  V: array[0..3] of Double;
  Rest: string;
begin
  Result := False;
  Color := 0;
  S := LowerCase(Trim(Text));
  if S = 'transparent' then Exit(True);
  for I := 0 to High(Names) do
    if Names[I, 0] = S then
      S := '#' + Names[I, 1];
  if (S <> '') and (S[1] = '#') then
  begin
    System.Delete(S, 1, 1);
    if Length(S) in [3, 4] then
    begin
      Rest := '';
      for I := 1 to Length(S) do
        Rest := Rest + S[I] + S[I];
      S := Rest;
    end;
    if not (Length(S) in [6, 8]) then Exit;
    if Length(S) = 8 then
      S := Copy(S, 7, 2) + Copy(S, 1, 6)
    else
      S := 'FF' + S;
    Exit(TryStrToDWord('$' + S, Color));
  end;
  if Copy(S, 1, 3) <> 'rgb' then Exit;
  S := Copy(S, Pos('(', S) + 1, MaxInt);
  S := StringReplace(StringReplace(StringReplace(S, ')', '', []), '/', ' ', []), ',', ' ',
    [rfReplaceAll]);
  Parts := S.Split([' '], TStringSplitOptions.ExcludeEmpty);
  if Length(Parts) < 3 then Exit;
  V[3] := 1;
  for I := 0 to Min(3, High(Parts)) do
  begin
    if not ReadNumber(Parts[I], V[I], Rest) then Exit;
    if Rest = '%' then
      V[I] := V[I] / 100 * IfThen(I < 3, 255, 1);
  end;
  for I := 0 to 2 do
    Color := Color shl 8 or LongWord(EnsureRange(Round(V[I]), 0, 255));
  Color := Color or LongWord(EnsureRange(Round(V[3] * 255), 0, 255)) shl 24;
  Result := True;
end;

{ Values with spaces between, but not within brackets }
function Words(const Text: string): TStringArray;
var
  I, From, Depth: Integer;

  procedure Put(Till: Integer);
  begin
    if Till <= From then Exit;
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := Copy(Text, From, Till - From);
  end;

begin
  Result := nil;
  From := 1;
  Depth := 0;
  for I := 1 to Length(Text) do
    if Text[I] = '(' then
      Inc(Depth)
    else if Text[I] = ')' then
      Dec(Depth)
    else if (Text[I] <= ' ') and (Depth = 0) then
    begin
      Put(I);
      From := I + 1;
    end;
  Put(Length(Text) + 1);
end;

procedure Apply(var Style: TCssStyle; const Name, Value: string; const Parent: TCssStyle;
  Root: Double);
const
  Sides: array[TCssSide] of string = ('top', 'right', 'bottom', 'left');
var
  V: string;
  L: TCssLength;
  C: LongWord;
  Number: Double;
  Rest: string;
  I: Integer;

  procedure SetSide(IsMargin: Boolean; Side: TCssSide; const Text: string);
  begin
    if IsMargin then
      Style.IsAuto[Side] := Text = 'auto';
    if (Text = 'auto') or not ReadLength(Text, Style.Size, Root, L) then Exit;
    if IsMargin then
      Style.Margin[Side] := L
    else
      Style.Padding[Side] := L;
  end;

  procedure SetSides(IsMargin: Boolean);
  var
    Parts: TStringArray;
    K: Integer;
  begin
    Parts := Words(V);
    case Length(Parts) of
      1: Parts := [Parts[0], Parts[0], Parts[0], Parts[0]];
      2: Parts := [Parts[0], Parts[1], Parts[0], Parts[1]];
      3: Parts := [Parts[0], Parts[1], Parts[2], Parts[1]];
      4: ;
    else
      Exit;
    end;
    for K := 0 to 3 do
      SetSide(IsMargin, K, Parts[K]);
  end;

  procedure SetBorder(var Border: TCssBorder; const Text: string);
  begin
    Border.Color := Style.Color;
    if (Text = 'none') or (Text = 'hidden') then
      Border.Width := 0
    else if Text = 'thin' then
      Border.Width := 1
    else if Text = 'medium' then
      Border.Width := 3
    else if Text = 'thick' then
      Border.Width := 5
    else if (Text = 'solid') or (Text = 'dashed') or (Text = 'dotted') or (Text = 'double') or
      (Text = 'groove') or (Text = 'ridge') or (Text = 'inset') or (Text = 'outset') then
    begin
      if Border.Width = 0 then
        Border.Width := 1;
      Border.IsDashed := (Text = 'dashed') or (Text = 'dotted');
      Border.IsDouble := Text = 'double';
    end
    else if CssColor(Text, C) then
    begin
      Border.Color := C;
      Border.HasColor := True;
    end
    else if ReadLength(Text, Style.Size, Root, L) then
      Border.Width := L.Value;
  end;

  procedure SetBorders(const Text: string; From, Till: TCssSide);
  var
    Parts: TStringArray;
    K, M: Integer;
    Border: TCssBorder;
    HasNone: Boolean;
  begin
    Parts := Words(Text);
    Border := Default(TCssBorder);
    HasNone := True;
    { The kind says whether there is one. }
    for K := 0 to High(Parts) do
      if (Parts[K] = 'solid') or (Parts[K] = 'dashed') or (Parts[K] = 'dotted') or
        (Parts[K] = 'double') or (Parts[K] = 'groove') or (Parts[K] = 'ridge') or
        (Parts[K] = 'inset') or (Parts[K] = 'outset') then
        HasNone := False;
    for K := 0 to High(Parts) do
      SetBorder(Border, Parts[K]);
    if HasNone then
      Border.Width := 0;
    for M := From to Till do
      Style.Border[M] := Border;
  end;

begin
  V := LowerCase(Value);
  if V = 'inherit' then
  begin
    if Name = 'color' then
      Style.Color := Parent.Color
    else if Name = 'text-align' then
      Style.Align := Parent.Align
    else if Name = 'font-size' then
      Style.Size := Parent.Size;
    Exit;
  end;
  if Name = 'display' then
  begin
    if V = 'none' then
      Style.Display := cdNone
    else if V = 'block' then
      Style.Display := cdBlock
    else if V = 'list-item' then
      Style.Display := cdItem
    else if (V = 'inline') or (V = 'inline-block') then
      Style.Display := cdInline
    else if V = 'table' then
      Style.Display := cdTable
    else if V = 'table-row' then
      Style.Display := cdRow
    else if V = 'table-cell' then
      Style.Display := cdCell
    else if (V = 'flex') or (V = 'grid') then
      Style.Display := cdBlock;
  end
  else if Name = 'color' then
  begin
    if CssColor(V, C) then
      Style.Color := C;
  end
  else if (Name = 'background-color') or (Name = 'background') then
  begin
    for Rest in Words(V) do
      if CssColor(Rest, C) then
      begin
        Style.Back := C;
        Style.HasBack := C shr 24 > 0;
      end
      else if Rest = 'none' then
        Style.HasBack := False;
  end
  else if Name = 'font-weight' then
  begin
    if (V = 'bold') or (V = 'bolder') then
      Style.IsBold := True
    else if (V = 'normal') or (V = 'lighter') then
      Style.IsBold := False
    else if TryStrToInt(V, I) then
      Style.IsBold := I >= 600;
  end
  else if Name = 'font-style' then
    Style.IsItalic := (V = 'italic') or (V = 'oblique')
  else if Name = 'font-family' then
  begin
    { All of them, since the first ones may not be on this computer }
    Style.Family := '';
    for Rest in Value.Split([',']) do
    begin
      if Style.Family <> '' then
        Style.Family := Style.Family + ',';
      Style.Family := Style.Family + Rest.Trim(['"', '''', ' ', #9, #10, #13]);
    end;
  end
  else if Name = 'font-size' then
  begin
    if V = 'smaller' then
      Style.Size := Parent.Size / 1.2
    else if V = 'larger' then
      Style.Size := Parent.Size * 1.2
    else if V = 'medium' then
      Style.Size := Root
    else if V = 'small' then
      Style.Size := Root * 13 / 16
    else if V = 'x-small' then
      Style.Size := Root * 10 / 16
    else if V = 'xx-small' then
      Style.Size := Root * 9 / 16
    else if V = 'large' then
      Style.Size := Root * 18 / 16
    else if V = 'x-large' then
      Style.Size := Root * 24 / 16
    else if V = 'xx-large' then
      Style.Size := Root * 2
    else if ReadLength(V, Parent.Size, Root, L) then
      if L.IsPart then
        Style.Size := Parent.Size * L.Value
      else if (Pos('px', V) > 0) or (Pos('pt', V) > 0) then
        { Sizes that are fixed go along with the size that the reader wants. }
        Style.Size := L.Value * Root / 16
      else
        Style.Size := L.Value;
    Style.Size := EnsureRange(Style.Size, 1, 400);
  end
  else if Name = 'line-height' then
  begin
    Style.LineFactor := 0;
    Style.LinePixels := 0;
    if (V <> 'normal') and ReadNumber(V, Number, Rest) then
      if Rest = '' then
        Style.LineFactor := Number
      else if (Rest = '%') then
        Style.LineFactor := Number / 100
      else if Rest = 'em' then
        Style.LineFactor := Number
      else if ReadLength(V, Style.Size, Root, L) then
        Style.LinePixels := L.Value;
  end
  else if Name = 'text-align' then
  begin
    if V = 'left' then
      Style.Align := caLeft
    else if V = 'right' then
      Style.Align := caRight
    else if V = 'center' then
      Style.Align := caCenter
    else if V = 'justify' then
      Style.Align := caJustify
    else if V = 'start' then
      Style.Align := caStart
    else if V = 'end' then
      Style.Align := caRight;
  end
  else if Name = 'text-indent' then
  begin
    if ReadLength(V, Style.Size, Root, L) then
      Style.Indent := L;
  end
  else if (Name = 'text-decoration') or (Name = 'text-decoration-line') then
  begin
    if V = 'none' then
    begin
      Style.IsUnderlined := False;
      Style.IsStruck := False;
    end;
    if Pos('underline', V) > 0 then
      Style.IsUnderlined := True;
    if Pos('line-through', V) > 0 then
      Style.IsStruck := True;
  end
  else if Name = 'text-transform' then
  begin
    Style.IsUpper := V = 'uppercase';
    Style.IsLower := V = 'lowercase';
  end
  else if Name = 'letter-spacing' then
  begin
    Style.LetterSpace := 0;
    if ReadLength(V, Style.Size, Root, L) and not L.IsPart then
      Style.LetterSpace := L.Value;
  end
  else if Name = 'white-space' then
  begin
    if V = 'pre' then
      Style.Space := csPre
    else if V = 'pre-wrap' then
      Style.Space := csPreWrap
    else if V = 'pre-line' then
      Style.Space := csPreLine
    else if V = 'nowrap' then
      Style.Space := csNoWrap
    else
      Style.Space := csNormal;
  end
  else if Name = 'visibility' then
    Style.IsHidden := V = 'hidden'
  else if (Name = 'list-style') or (Name = 'list-style-type') then
  begin
    for Rest in Words(V) do
      if (Rest <> 'inside') and (Rest <> 'outside') and (Pos('url(', Rest) = 0) then
        Style.ListKind := Rest;
  end
  else if Name = 'border-collapse' then
    Style.CollapsesBorders := V = 'collapse'
  else if Name = 'vertical-align' then
  begin
    if V = 'super' then
      Style.Raise_ := 0.4
    else if V = 'sub' then
      Style.Raise_ := -0.2
    else if (V = 'top') or (V = 'middle') or (V = 'bottom') then
      Style.VerticalAlign := V
    else if (V = 'baseline') then
      Style.Raise_ := 0
    else if ReadLength(V, 1, Root, L) and (Pos('em', V) > 0) then
      Style.Raise_ := L.Value;
  end
  else if Name = 'float' then
    Style.IsFloating := V <> 'none'
  else if (Name = 'page-break-before') or (Name = 'break-before') then
    Style.BreaksBefore := (V = 'always') or (V = 'page') or (V = 'left') or (V = 'right')
  else if (Name = 'page-break-after') or (Name = 'break-after') then
    Style.BreaksAfter := (V = 'always') or (V = 'page')
  else if (Name = 'width') or (Name = 'height') or (Name = 'max-width') or
    (Name = 'max-height') then
  begin
    L := Default(TCssLength);
    { Parts of the height of the screen are not of the room for text. }
    if (V <> 'auto') and (V <> 'none') and not ReadLength(V, Style.Size, Root, L) then Exit;
    if Name = 'width' then
      Style.Width := L
    else if Name = 'height' then
      Style.Height := L
    else if Name = 'max-width' then
      Style.MaxWidth := L
    else
      Style.MaxHeight := L;
  end
  else if Name = 'margin' then
    SetSides(True)
  else if Name = 'padding' then
    SetSides(False)
  else if Name = 'border' then
    SetBorders(V, 0, 3)
  else if (Name = 'border-width') or (Name = 'border-style') or (Name = 'border-color') then
  begin
    for I := 0 to 3 do
      if Words(V) <> nil then
        SetBorder(Style.Border[I], Words(V)[Min(High(Words(V)), I and (1 + 2 *
          Ord(Length(Words(V)) > 2)))]);
  end
  else
    for I := 0 to 3 do
      if Name = 'margin-' + Sides[I] then
        SetSide(True, I, V)
      else if Name = 'padding-' + Sides[I] then
        SetSide(False, I, V)
      else if Name = 'border-' + Sides[I] then
        SetBorders(V, I, I)
      else if (Name = 'border-' + Sides[I] + '-width') or (Name = 'border-' + Sides[I] +
        '-style') or (Name = 'border-' + Sides[I] + '-color') then
        SetBorder(Style.Border[I], V);
end;

{ What browsers do with the elements }
procedure ApplyDefaults(var Style: TCssStyle; Node: TEpubNode; const Parent: TCssStyle);
const
  Heads: array['1'..'6', 0..1] of Double = ((2, 0.67), (1.5, 0.83), (1.17, 1), (1, 1.33),
    (0.83, 1.67), (0.67, 2.33));
var
  Name: string;
  L: TCssLength;
  I: Integer;
  C: LongWord;
  Table: TEpubNode;

  procedure UpDown(Value: Double);
  begin
    Style.Margin[0] := Pixels(Value);
    Style.Margin[2] := Pixels(Value);
  end;

  function Is_(const Names: string): Boolean;
  begin
    Result := Pos(' ' + Name + ' ', Names) > 0;
  end;

begin
  Name := Node.Local;
  if IsBlockLevel(Name) then
    Style.Display := cdBlock;
  if Is_(' head script style template title link meta rp noscript audio video source ') then
    Style.Display := cdNone
  else if (Length(Name) = 2) and (Name[1] = 'h') and (Name[2] in ['1'..'6']) then
  begin
    Style.Size := Parent.Size * Heads[Name[2], 0];
    UpDown(Style.Size * Heads[Name[2], 1]);
    Style.IsBold := True;
  end
  else if Is_(' p dl ') then
    UpDown(Style.Size)
  else if Is_(' ul ol menu dir ') then
  begin
    { Lists within lists have no space around them. }
    if (Node.Parent = nil) or (Node.Parent.Local <> 'li') then
      UpDown(Style.Size);
    Style.Padding[3] := Pixels(40);
    Style.Padding[3].Value := Style.Size * 2.5;
    if Name = 'ol' then
      Style.ListKind := 'decimal'
    else if (Node.Parent <> nil) and (Node.Parent.Local = 'li') then
      Style.ListKind := 'circle'
    else
      Style.ListKind := 'disc';
    if Node.Attribute('type') = 'a' then
      Style.ListKind := 'lower-alpha'
    else if Node.Attribute('type') = 'A' then
      Style.ListKind := 'upper-alpha'
    else if Node.Attribute('type') = 'i' then
      Style.ListKind := 'lower-roman'
    else if Node.Attribute('type') = 'I' then
      Style.ListKind := 'upper-roman';
  end
  else if Name = 'li' then
    Style.Display := cdItem
  else if Is_(' blockquote figure ') then
  begin
    UpDown(Style.Size);
    Style.Margin[1] := Pixels(Style.Size * 2.5);
    Style.Margin[3] := Pixels(Style.Size * 2.5);
  end
  else if Name = 'dd' then
    Style.Margin[3] := Pixels(Style.Size * 2.5)
  else if Name = 'center' then
    Style.Align := caCenter
  else if Name = 'pre' then
  begin
    UpDown(Style.Size);
    Style.Family := 'monospace';
    Style.Space := csPre;
  end
  else if Name = 'hr' then
  begin
    UpDown(Style.Size / 2);
    Style.Border[0].Width := 1;
    Style.Border[0].Color := $FF999999;
  end
  else if Name = 'table' then
  begin
    Style.Display := cdTable;
    { Some old books say it here. }
    if StrToIntDef(Node.Attribute('border'), 0) > 0 then
      for I := 0 to 3 do
      begin
        Style.Border[I].Width := 1;
        Style.Border[I].Color := $FF808080;
      end;
  end
  else if Is_(' thead tbody tfoot ') then
    Style.Display := cdRowGroup
  else if Name = 'tr' then
    Style.Display := cdRow
  else if Is_(' td th ') then
  begin
    Style.Display := cdCell;
    for I := 0 to 3 do
      Style.Padding[I] := Pixels(1);
    Style.VerticalAlign := 'middle';
    Table := Node.Parent;
    while (Table <> nil) and (Table.Local <> 'table') do
      Table := Table.Parent;
    if (Table <> nil) and (StrToIntDef(Table.Attribute('border'), 0) > 0) then
      for I := 0 to 3 do
      begin
        Style.Border[I].Width := 1;
        Style.Border[I].Color := $FF808080;
      end;
    if Name = 'th' then
    begin
      Style.IsBold := True;
      Style.Align := caCenter;
    end;
  end
  else if Name = 'caption' then
  begin
    Style.Display := cdCaption;
    Style.Align := caCenter;
  end
  else if Is_(' col colgroup ') then
    Style.Display := cdNone
  else if Is_(' b strong ') then
    Style.IsBold := True
  else if Is_(' i em cite dfn var address ') then
    Style.IsItalic := True
  else if Is_(' code kbd samp tt ') then
  begin
    Style.Family := 'monospace';
    Style.Size := Parent.Size * 0.9;
  end
  else if Is_(' u ins ') then
    Style.IsUnderlined := True
  else if Is_(' s strike del ') then
    Style.IsStruck := True
  else if Name = 'small' then
    Style.Size := Parent.Size / 1.2
  else if Name = 'big' then
    Style.Size := Parent.Size * 1.2
  else if Name = 'sup' then
  begin
    Style.Size := Parent.Size / 1.2;
    Style.Raise_ := 0.4;
  end
  else if Name = 'sub' then
  begin
    Style.Size := Parent.Size / 1.2;
    Style.Raise_ := -0.2;
  end
  else if Name = 'mark' then
  begin
    Style.HasBack := True;
    Style.Back := $FFFFFF00;
  end
  else if (Name = 'a') and Node.Has('href') then
  begin
    Style.Color := $FF0000EE;
    Style.IsUnderlined := True;
  end;
  { What HTML itself can say }
  if Node.Has('align') and not Is_(' img ') then
  begin
    Name := LowerCase(Node.Attribute('align'));
    if Name = 'center' then
      Style.Align := caCenter
    else if Name = 'right' then
      Style.Align := caRight
    else if Name = 'left' then
      Style.Align := caLeft
    else if Name = 'justify' then
      Style.Align := caJustify;
  end;
  if (Node.Local = 'font') and CssColor(Node.Attribute('color'), C) then
    Style.Color := C;
  if Node.Has('bgcolor') and CssColor(Node.Attribute('bgcolor'), C) then
  begin
    Style.HasBack := True;
    Style.Back := C;
  end;
  if Node.Has('hidden') then
    Style.Display := cdNone;
  if ((Node.Local = 'img') or (Node.Local = 'table') or (Node.Local = 'td') or
    (Node.Local = 'th') or (Node.Local = 'image')) and ReadLength(Node.Attribute('width'),
    Style.Size, 16, L) then
    Style.Width := L;
  if (Node.Local = 'img') and ReadLength(Node.Attribute('height'), Style.Size, 16, L) then
    Style.Height := L;
end;

function TCssRules.StyleOf(Node: TEpubNode; const Parent: TCssStyle; Base: Double): TCssStyle;
type
  TFound = record
    Rule: TRule;
    Order: Integer;
  end;
var
  Found: array of TFound;
  I, K, Pass: Integer;
  F: TFound;
  Own: TCssDeclarations;

  procedure Take(const Look: TCssDeclarations; Important, IsSize: Boolean);
  var
    J: Integer;
  begin
    for J := 0 to High(Look) do
      if (Look[J].IsImportant = Important) and ((Look[J].Name = 'font-size') = IsSize) then
        Apply(Result, Look[J].Name, Look[J].Value, Parent, Base);
  end;

begin
  { What does not go down begins anew. }
  Result := Default(TCssStyle);
  Result.Family := Parent.Family;
  Result.Size := Parent.Size;
  Result.LineFactor := Parent.LineFactor;
  Result.LinePixels := Parent.LinePixels;
  Result.IsBold := Parent.IsBold;
  Result.IsItalic := Parent.IsItalic;
  Result.Color := Parent.Color;
  Result.Align := Parent.Align;
  Result.Indent := Parent.Indent;
  Result.ListKind := Parent.ListKind;
  Result.Space := Parent.Space;
  Result.LetterSpace := Parent.LetterSpace;
  Result.IsUpper := Parent.IsUpper;
  Result.IsLower := Parent.IsLower;
  Result.IsHidden := Parent.IsHidden;
  Result.IsUnderlined := Parent.IsUnderlined;
  Result.IsStruck := Parent.IsStruck;
  Result.CollapsesBorders := Parent.CollapsesBorders;
  { Raised letters stay so in what is inside of them. }
  if Parent.Display = cdInline then
    Result.Raise_ := Parent.Raise_;
  ApplyDefaults(Result, Node, Parent);
  Found := nil;
  for I := 0 to FRules.Count - 1 do
    if Matches(TRule(FRules[I]), Node, High(TRule(FRules[I]).Steps)) then
    begin
      F.Rule := TRule(FRules[I]);
      F.Order := I;
      SetLength(Found, Length(Found) + 1);
      K := High(Found);
      while (K > 0) and (Found[K - 1].Rule.Weight > F.Rule.Weight) do
      begin
        Found[K] := Found[K - 1];
        Dec(K);
      end;
      Found[K] := F;
    end;
  Own := nil;
  if Node.Has('style') then
    Own := ReadDeclarations(Node.Attribute('style'));
  { The size comes first, since the others are measured with it. }
  for Pass := 0 to 1 do
  begin
    for I := 0 to High(Found) do
      Take(Found[I].Rule.Look, False, Pass = 0);
    Take(Own, False, Pass = 0);
    for I := 0 to High(Found) do
      Take(Found[I].Rule.Look, True, Pass = 0);
    Take(Own, True, Pass = 0);
  end;
end;

end.
