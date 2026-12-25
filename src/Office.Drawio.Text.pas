{ The labels of a diagram: what their HTML says about the letters, and where each word stands }
unit Office.Drawio.Text;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils, Vcl.Graphics, Vcl.VectorGraphics, Office.Drawio.Style,
  Office.Drawio.Document, Office.Drawio.Layout;

type
  TLetters = record
    FontName: string;
    Size: Double;
    Style: TFontStyles;
    { As the file has it, or '' for the usual one }
    Color: string;
    Align: Char;
    { How far the line begins from the left }
    Indent: Double;
  end;

  { A gap is as high as its letters, and a rule is a line across the label. }
  TLabelTokenKind = (tkWord, tkSpace, tkBreak, tkGap, tkRule);

  TLabelToken = record
    Kind: TLabelTokenKind;
    Text: string;
    Letters: TLetters;
    { A line may end behind it, though no space follows. }
    MayBreak: Boolean;
  end;
  TLabelTokens = array of TLabelToken;

  { A word at its place on the page. X and Y are where its first letter stands. }
  TLabelPiece = record
    Text: string;
    X, Y: Double;
    Letters: TLetters;
  end;

  TDiagramLabel = class
  public
    Pieces: array of TLabelPiece;
    { Around the text }
    Box: TDiagramRect;
    { Lines across the label: from X on, Width long }
    Rules: array of TDiagramRect;
    { The text goes up. }
    Upwards: Boolean;
    Ground, Border: string;
    Alpha: Double;
  end;

  TLabelWriter = class
  private
    FMeasure: TVectorCanvas;
    FWidths: TFPHashList;
    procedure ForgetWidths;
    function WidthOf(const Text: string; const Letters: TLetters): Double;
  public
    constructor Create;
    destructor Destroy; override;
    { nil for a cell that shows no text }
    function Write(Place: TCellPlace): TDiagramLabel;
  end;

{ Cuts a label into words. Html tells whether it has tags. }
function ReadLabel(const Value: string; Html: Boolean; const Letters: TLetters): TLabelTokens;
procedure SetLetters(Canvas: TVectorCanvas; const Letters: TLetters);

implementation

uses
  Math, StrUtils, Office.Drawio.Shapes;

const
  LineHeight = 1.2;
  RuleHeight = 17;
  { How far below the middle of a line its letters stand, in sizes of the letters }
  BaseShift = 0.345;

procedure SetLetters(Canvas: TVectorCanvas; const Letters: TLetters);
var
  Name: string;
begin
  { The first of several names }
  Name := Letters.FontName;
  if Pos(',', Name) > 0 then
    Name := Copy(Name, 1, Pos(',', Name) - 1);
  Name := AnsiDequotedStr(Trim(Name), '''');
  if (Name = '') or SameText(Name, 'Helvetica') then
    Name := DefaultFontName;
  Canvas.Font.Name := Name;
  Canvas.Font.Style := Letters.Style;
  Canvas.FontSize := Letters.Size;
end;

{ Reading }

{ How many bytes the letter at I has }
function LetterLength(const Text: string; I: Integer): Integer;
begin
  Result := 1;
  while (I + Result <= Length(Text)) and (Ord(Text[I + Result]) and $C0 = $80) do
    Inc(Result);
end;

{ Letters between which a line may end: Hangul, Chinese and Japanese }
function IsWide(const Text: string; I: Integer): Boolean;
begin
  Result := (Text[I] >= #$E1) and (Text[I] <= #$ED) and
    not ((Text[I] = #$E2) and (Copy(Text, I + 1, 1) < #$BA));
  { From U+1100 on }
  if Text[I] = #$E1 then
    Result := (Copy(Text, I + 1, 1) >= #$84) and (Copy(Text, I + 1, 1) <= #$87);
end;

function AttributeOf(const Tag, Name: string): string;
var
  I, Ends: Integer;
  Quote: Char;
begin
  Result := '';
  I := 1;
  repeat
    I := PosEx(Name, LowerCase(Tag), I);
    if I = 0 then Exit;
    Ends := I + Length(Name);
    if (I > 1) and (Tag[I - 1] in [' ', #9, #10, '"', '''']) and (Ends <= Length(Tag)) and
      (Trim(Copy(Tag, Ends, PosEx('=', Tag + '=', Ends) - Ends)) = '') then
      Break;
    I := Ends;
  until False;
  I := PosEx('=', Tag, Ends);
  if I = 0 then Exit;
  Inc(I);
  while (I <= Length(Tag)) and (Tag[I] in [' ', #9, #10]) do
    Inc(I);
  if I > Length(Tag) then Exit;
  Quote := ' ';
  if Tag[I] in ['"', ''''] then
  begin
    Quote := Tag[I];
    Inc(I);
  end;
  Ends := PosEx(Quote, Tag + Quote, I);
  Result := StringReplace(Copy(Tag, I, Ends - I), '&quot;', '"', [rfReplaceAll]);
end;

{ "12px", "1.5em" or "9pt" }
function ReadSize(const Text: string; Now: Double): Double;
var
  Value: Double;
  I: Integer;
  Name: string;
begin
  Result := Now;
  I := 1;
  while (I <= Length(Text)) and (Text[I] in ['0'..'9', '.']) do
    Inc(I);
  if not ReadNumber(Copy(Text, 1, I - 1), Value) then Exit;
  Name := LowerCase(Trim(Copy(Text, I, MaxInt)));
  if Name = 'pt' then
    Value := Value * 4 / 3
  else if (Name = 'em') or (Name = 'rem') then
    Value := Value * Now
  else if Name = '%' then
    Value := Value * Now / 100;
  if (Value >= 1) and (Value < 1000) then
    Result := Value;
end;

procedure Dress(var Letters: TLetters; const Css: string);
var
  Rest, Part, Key, Value: string;
  I: Integer;
begin
  Rest := Css + ';';
  while Rest <> '' do
  begin
    I := Pos(';', Rest);
    Part := Copy(Rest, 1, I - 1);
    Delete(Rest, 1, I);
    I := Pos(':', Part);
    if I = 0 then Continue;
    Key := LowerCase(Trim(Copy(Part, 1, I - 1)));
    Value := Trim(Copy(Part, I + 1, MaxInt));
    if Key = 'font-size' then
      Letters.Size := ReadSize(Value, Letters.Size)
    else if Key = 'color' then
      Letters.Color := PlainColour(Value, Letters.Color)
    else if Key = 'font-family' then
      Letters.FontName := Value
    else if Key = 'font-weight' then
    begin
      if (LowerCase(Value) = 'normal') or (StrToIntDef(Value, 700) < 600) then
        Exclude(Letters.Style, fsBold)
      else
        Include(Letters.Style, fsBold);
    end
    else if Key = 'font-style' then
    begin
      if LowerCase(Value) = 'normal' then
        Exclude(Letters.Style, fsItalic)
      else
        Include(Letters.Style, fsItalic);
    end
    else if (Key = 'text-decoration') or (Key = 'text-decoration-line') then
    begin
      if Pos('underline', Value) > 0 then
        Include(Letters.Style, fsUnderline);
      if Pos('line-through', Value) > 0 then
        Include(Letters.Style, fsStrikeOut);
    end
    else if (Key = 'text-align') and (Value <> '') then
      case LowerCase(Value)[1] of
        'l', 's', 'j': Letters.Align := 'l';
        'c': Letters.Align := 'c';
        'r', 'e': Letters.Align := 'r';
      end;
  end;
end;

{ A margin of a block in pixels }
function MarginOf(const Css, Name: string): Double;
var
  I, Ends: Integer;
begin
  Result := 0;
  I := Pos(Name + ':', LowerCase(Css));
  if I = 0 then Exit;
  Inc(I, Length(Name) + 1);
  Ends := PosEx(';', Css + ';', I);
  { ReadSize leaves out what is no size, and has no zero. }
  Result := ReadSize(Trim(Copy(Css, I, Ends - I)), 0);
  if Result > 200 then
    Result := 0;
end;

function ReadLabel(const Value: string; Html: Boolean; const Letters: TLetters): TLabelTokens;
const
  { The seven sizes of <font size> }
  FontSizes: array[1..7] of Double = (10, 13, 16, 18, 24, 32, 48);
  HeadSizes: array[1..6] of Double = (2, 1.5, 1.17, 1, 0.83, 0.67);
type
  TOpenTag = record
    Name: string;
    Letters: TLetters;
  end;
var
  Now: TLetters;
  Open: array of TOpenTag;
  { Whether the line has anything yet }
  LineEmpty: Boolean;

  procedure Add(Kind: TLabelTokenKind; const Text: string; MayBreak: Boolean = False);
  var
    I: Integer;
  begin
    I := Length(Result);
    SetLength(Result, I + 1);
    Result[I].Kind := Kind;
    Result[I].Text := Text;
    Result[I].Letters := Now;
    Result[I].MayBreak := MayBreak;
    LineEmpty := Kind in [tkBreak, tkGap, tkRule];
  end;

  procedure AddText(const Text: string);
  var
    I, First, Size: Integer;
  begin
    I := 1;
    while I <= Length(Text) do
    begin
      if Text[I] in [' ', #9, #10, #13] then
      begin
        if Html then
        begin
          while (I <= Length(Text)) and (Text[I] in [' ', #9, #10, #13]) do
            Inc(I);
          if not LineEmpty and (Result[High(Result)].Kind <> tkSpace) then
            Add(tkSpace, ' ');
        end
        else
        begin
          if Text[I] = #10 then
            Add(tkBreak, '')
          else if Text[I] <> #13 then
            Add(tkSpace, ' ');
          Inc(I);
        end;
        Continue;
      end;
      First := I;
      while (I <= Length(Text)) and not (Text[I] in [' ', #9, #10, #13]) do
      begin
        Size := LetterLength(Text, I);
        if IsWide(Text, I) then
        begin
          if I > First then
            Add(tkWord, Copy(Text, First, I - First), True);
          Add(tkWord, Copy(Text, I, Size), True);
          First := I + Size;
        end;
        Inc(I, Size);
      end;
      if I > First then
        Add(tkWord, Copy(Text, First, I - First));
    end;
  end;

  procedure EndLine;
  begin
    if not LineEmpty then
      Add(tkBreak, '');
  end;

  function IsBlock(const Name: string): Boolean;
  begin
    Result := (Name = 'div') or (Name = 'p') or (Name = 'li') or (Name = 'tr') or (Name = 'ul') or
      (Name = 'ol') or (Name = 'table') or (Name = 'hr') or
      (Length(Name) = 2) and (Name[1] = 'h') and (Name[2] in ['1'..'6']);
  end;

  { The entities, but not the spaces that must not break }
  function Decode(const Text: string): string;
  begin
    Result := StringReplace(Text, '&nbsp;', #$C2#$A0, [rfReplaceAll]);
    Result := LabelToText('x' + StringReplace(StringReplace(Result, #10, ' ', [rfReplaceAll]),
      #9, ' ', [rfReplaceAll]) + 'x', True);
    Result := Copy(Result, 2, Length(Result) - 2);
  end;

  procedure Tag(const Text: string);
  var
    Name, Size: string;
    Closes: Boolean;
    I, Level: Integer;
    Gap, Own: Double;
  begin
    I := 1;
    Closes := Copy(Text, 1, 1) = '/';
    if Closes then
      Inc(I);
    Name := '';
    while (I <= Length(Text)) and (Text[I] in ['A'..'Z', 'a'..'z', '0'..'9']) do
    begin
      Name := Name + LowerCase(Text[I]);
      Inc(I);
    end;
    if Name = '' then Exit;
    if Name = 'br' then
    begin
      Add(tkBreak, '');
      Exit;
    end;
    if IsBlock(Name) then
      EndLine;
    if Closes then
    begin
      if (Name = 'td') or (Name = 'th') then
        AddText(#$C2#$A0#$C2#$A0);
      for I := High(Open) downto 0 do
        if Open[I].Name = Name then
        begin
          Now := Open[I].Letters;
          SetLength(Open, I);
          Exit;
        end;
      Exit;
    end;
    if Name = 'hr' then
      Add(tkRule, '');
    if (Name = 'hr') or (Name = 'img') or (Copy(Text, Length(Text), 1) = '/') then Exit;
    { Nobody nests this deep on purpose. }
    if Length(Open) > 200 then Exit;
    SetLength(Open, Length(Open) + 1);
    Open[High(Open)].Name := Name;
    Open[High(Open)].Letters := Now;
    if (Name = 'b') or (Name = 'strong') or (Name = 'th') then
      Include(Now.Style, fsBold)
    else if (Name = 'i') or (Name = 'em') then
      Include(Now.Style, fsItalic)
    else if (Name = 'u') or (Name = 'a') then
      Include(Now.Style, fsUnderline)
    else if (Name = 's') or (Name = 'strike') or (Name = 'del') then
      Include(Now.Style, fsStrikeOut)
    else if (Name = 'sub') or (Name = 'sup') or (Name = 'small') then
      Now.Size := Now.Size * 0.83
    else if (Length(Name) = 2) and (Name[1] = 'h') and (Name[2] in ['1'..'6']) then
    begin
      Include(Now.Style, fsBold);
      Now.Size := Letters.Size * HeadSizes[Ord(Name[2]) - 48];
    end
    else if Name = 'font' then
    begin
      Now.Color := PlainColour(AttributeOf(Text, 'color'), Now.Color);
      if Now.Color = '' then
        Now.Color := Open[High(Open)].Letters.Color;
      if AttributeOf(Text, 'face') <> '' then
        Now.FontName := AttributeOf(Text, 'face');
      Size := AttributeOf(Text, 'size');
      Level := StrToIntDef(Size, 0);
      if (Level >= 1) and (Level <= 7) then
        Now.Size := FontSizes[Level];
    end;
    if AttributeOf(Text, 'align') <> '' then
      Dress(Now, 'text-align:' + AttributeOf(Text, 'align'));
    Dress(Now, AttributeOf(Text, 'style'));
    if IsBlock(Name) then
    begin
      Gap := MarginOf(AttributeOf(Text, 'style'), 'margin-top');
      Own := Now.Size;
      Now.Size := Gap / LineHeight;
      if Gap > 0 then
        Add(tkGap, '');
      Now.Size := Own;
      Now.Indent := Now.Indent + MarginOf(AttributeOf(Text, 'style'), 'margin-left');
    end;
    if Name = 'li' then
      AddText('•' + #$C2#$A0);
  end;

var
  I, Ends: Integer;
begin
  Result := nil;
  Open := nil;
  Now := Letters;
  LineEmpty := True;
  if not Html then
  begin
    AddText(LabelToText(Value, False));
    Exit;
  end;
  I := 1;
  while I <= Length(Value) do
  begin
    if Value[I] = '<' then
    begin
      Ends := PosEx('>', Value, I);
      if Copy(Value, I, 4) = '<!--' then
        Ends := PosEx('-->', Value, I) + 2;
      if Ends > I then
      begin
        Tag(Copy(Value, I + 1, Ends - I - 1));
        I := Ends + 1;
        Continue;
      end;
    end;
    Ends := PosEx('<', Value + '<', I + 1);
    AddText(Decode(Copy(Value, I, Ends - I)));
    I := Ends;
  end;
  { What ends the last line does not begin another one. }
  if (Result <> nil) and (Result[High(Result)].Kind = tkBreak) then
    SetLength(Result, High(Result));
end;

{ TLabelWriter }

constructor TLabelWriter.Create;
begin
  inherited Create;
  FMeasure := TVectorCanvas.Create(nil);
  FWidths := TFPHashList.Create;
end;

destructor TLabelWriter.Destroy;
begin
  if FWidths <> nil then
    ForgetWidths;
  FWidths.Free;
  FMeasure.Free;
  inherited Destroy;
end;

procedure TLabelWriter.ForgetWidths;
var
  I: Integer;
begin
  for I := 0 to FWidths.Count - 1 do
    Dispose(PDouble(FWidths[I]));
  FWidths.Clear;
end;

function TLabelWriter.WidthOf(const Text: string; const Letters: TLetters): Double;
var
  Key: string;
  Known: PDouble;
begin
  { A hash list takes no long names. }
  Key := Format('%s/%d/%d/', [Letters.FontName, Ord(fsBold in Letters.Style) +
    2 * Ord(fsItalic in Letters.Style), Round(Letters.Size * 100)]) + Text;
  if Length(Key) > 200 then
  begin
    SetLetters(FMeasure, Letters);
    Exit(FMeasure.TextWidth(Text));
  end;
  Known := FWidths.Find(Key);
  if Known = nil then
  begin
    if FWidths.Count > 100000 then
      ForgetWidths;
    SetLetters(FMeasure, Letters);
    New(Known);
    Known^ := FMeasure.TextWidth(Text);
    FWidths.Add(Key, Known);
  end;
  Result := Known^;
end;

function TLabelWriter.Write(Place: TCellPlace): TDiagramLabel;
type
  TTextLine = record
    First, Last: Integer;
    Width, Height, Size: Double;
    Align: Char;
    Indent: Double;
    IsRule: Boolean;
  end;
var
  Style: TCellStyle;
  Tokens: TLabelTokens;
  Widths: array of Double;
  Lines: array of TTextLine;
  Letters: TLetters;
  Room, Height, Wide: Double;

  procedure AddLine(First, Last: Integer);
  var
    I, N: Integer;
  begin
    while (Last >= First) and (Tokens[Last].Kind <> tkWord) do
      Dec(Last);
    N := Length(Lines);
    SetLength(Lines, N + 1);
    Lines[N].First := First;
    Lines[N].Last := Last;
    Lines[N].Width := 0;
    Lines[N].Size := 0;
    Lines[N].Align := Letters.Align;
    for I := First to Last do
    begin
      Lines[N].Width := Lines[N].Width + Widths[I];
      Lines[N].Size := Max(Lines[N].Size, Tokens[I].Letters.Size);
    end;
    if (First <= High(Tokens)) then
    begin
      Lines[N].Align := Tokens[First].Letters.Align;
      if Lines[N].Size = 0 then
        Lines[N].Size := Tokens[First].Letters.Size;
    end;
    if Lines[N].Size = 0 then
      Lines[N].Size := Letters.Size;
    Lines[N].Height := Lines[N].Size * LineHeight;
    Lines[N].IsRule := (First <= High(Tokens)) and (Tokens[First].Kind = tkRule);
    Lines[N].Indent := 0;
    if First <= High(Tokens) then
      Lines[N].Indent := Tokens[First].Letters.Indent;
    if Lines[N].IsRule then
      Lines[N].Height := RuleHeight;
    Wide := Max(Wide, Lines[N].Width + Lines[N].Indent);
    Height := Height + Lines[N].Height;
  end;

  procedure MakeLines;
  var
    I, First, Fits: Integer;
    Now: Double;
  begin
    First := 0;
    { The last token before which the line may end }
    Fits := -1;
    Now := 0;
    I := 0;
    while I <= High(Tokens) do
    begin
      if Tokens[I].Kind in [tkGap, tkRule] then
      begin
        AddLine(I, I);
        First := I + 1;
        Fits := -1;
        Now := 0;
        Inc(I);
        if I > High(Tokens) then Exit;
        Continue;
      end;
      if Tokens[I].Kind = tkBreak then
      begin
        AddLine(First, I - 1);
        First := I + 1;
        Fits := -1;
        Now := 0;
        Inc(I);
        Continue;
      end;
      if Tokens[I].Kind = tkSpace then
        Fits := I
      else if (I > First) and Tokens[I - 1].MayBreak or (I > First) and
        (Tokens[I].Kind = tkWord) and Tokens[I].MayBreak and IsWide(Tokens[I].Text, 1) then
        Fits := I - 1;
      Now := Now + Widths[I];
      if (Room > 0) and (Tokens[I].Kind = tkWord) and (Now + Tokens[I].Letters.Indent > Room + 0.01) and (Fits >= First) then
      begin
        AddLine(First, Fits);
        First := Fits + 1;
        while (First <= High(Tokens)) and (Tokens[First].Kind = tkSpace) do
          Inc(First);
        I := First;
        Now := 0;
        Fits := -1;
        Continue;
      end;
      Inc(I);
    end;
    AddLine(First, High(Tokens));
  end;

var
  Space: TDiagramRect;
  Center: TDiagramPoint;
  Spacing, Left, Top, X, Y, Turn, Value: Double;
  PadLeft, PadRight, PadTop, PadBottom: Double;
  Name: string;
  Fills, Reduce: Boolean;
  I, J, N, Bits: Integer;
begin
  Result := nil;
  Style := Place.Style;
  if (Place.Cell.Value = '') or Style.Flag('noLabel') then Exit;
  if Place.IsEdge and not Place.Placed then Exit;
  Letters.FontName := Style.Text('fontFamily', 'Helvetica');
  Letters.Size := EnsureRange(Style.Number('fontSize', IfThen(Place.IsEdge, 11, 12)), 1, 1000);
  Letters.Color := PlainColour(Style.Text('fontColor', '#000000'), '#000000');
  if Letters.Color = '' then Exit;
  Letters.Style := [];
  Bits := Trunc(EnsureRange(Style.Number('fontStyle'), 0, 15));
  if Bits and 1 <> 0 then
    Include(Letters.Style, fsBold);
  if Bits and 2 <> 0 then
    Include(Letters.Style, fsItalic);
  if Bits and 4 <> 0 then
    Include(Letters.Style, fsUnderline);
  if Bits and 8 <> 0 then
    Include(Letters.Style, fsStrikeOut);
  Name := Style.Text('align', 'center');
  Letters.Indent := 0;
  Letters.Align := 'c';
  if (Name = 'left') or (Name = 'right') then
    Letters.Align := Name[1];
  Tokens := ReadLabel(Place.Cell.Value, HasHtmlLabel(Place.Cell.Style), Letters);
  if Tokens = nil then Exit;
  SetLength(Widths, Length(Tokens));
  for I := 0 to High(Tokens) do
    if not (Tokens[I].Kind in [tkWord, tkSpace]) then
      Widths[I] := 0
    else
      Widths[I] := WidthOf(Tokens[I].Text, Tokens[I].Letters);

  { Where the label may be }
  Turn := 0;
  Reduce := False;
  Name := Style.Text('overflow');
  Fills := (Name = 'fill') or (Name = 'width') or (Name = 'block') or (Name = 'blockWidth');
  Spacing := Style.Number('spacing', 2);
  PadLeft := Style.Number('spacingLeft') + Spacing;
  PadRight := Style.Number('spacingRight') + Spacing;
  PadTop := Style.Number('spacingTop') + Spacing + 5;
  PadBottom := Style.Number('spacingBottom') + Spacing + 1;
  if Fills then
  begin
    PadLeft := 0;
    PadRight := 0;
    PadTop := 0;
    PadBottom := 0;
  end;
  if Place.IsEdge then
    Space := DiagramRect(Place.LabelX, Place.LabelY, 0, 0)
  else
  begin
    { Beside the shape a label has room as wide as the shape, whatever this looks like. }
    Space := Place.Box;
    Reduce := not Style.Has('labelWidth');
    if (Style.Text('labelPosition', 'center') = 'center') and
      (Style.Text('verticalLabelPosition', 'middle') = 'middle') then
      Space := LabelSpace(Place)
    else
      Reduce := Reduce and (Style.Text('labelPosition', 'center') = 'center');
    Space.X := Space.X + Place.LabelX;
    Space.Y := Space.Y + Place.LabelY;
    Space.Width := Style.Number('labelWidth', Space.Width);
    Turn := Place.Rotation;
  end;
  Center := TurnPoint(Space.X + Space.Width / 2, Space.Y + Space.Height / 2, Turn,
    Place.CenterX, Place.CenterY);
  if Place.IsEdge then
    Center := DiagramPoint(Space.X, Space.Y);
  if not Style.Flag('horizontal', True) then
  begin
    Turn := Turn - 90;
    Value := Space.Width;
    Space.Width := Space.Height;
    Space.Height := Value;
  end;
  Turn := Turn - 360 * Int(Turn / 360);
  if Turn < 0 then
    Turn := Turn + 360;

  Room := 0;
  if Style.Text('whiteSpace') = 'wrap' then
  begin
    Room := Space.Width;
    if Place.IsEdge then
      Room := Place.Cell.Width
    else if Reduce and not Fills then
      Room := Room - PadLeft - PadRight;
    if Room > 0 then
      Room := Room + 1
    else if Space.Width > 1 then
      Room := 1;
  end;
  Lines := nil;
  Height := 0;
  Wide := 0;
  MakeLines;

  Result := TDiagramLabel.Create;
  { Text that is turned a little stands level, because letters cannot be drawn aslant. }
  Result.Upwards := (Turn > 45) and (Turn < 135) or (Turn > 225) and (Turn < 315);
  Result.Ground := PlainColour(Style.Text('labelBackgroundColor'), '#ffffff');
  Result.Border := PlainColour(Style.Text('labelBorderColor'), '#000000');
  Result.Alpha := EnsureRange(Style.Number('textOpacity', 100) / 100, 0, 1);
  { From here on the middle of the space is at 0, and the text runs to the right. }
  case Letters.Align of
    'l': Left := -Space.Width / 2 + PadLeft;
    'r': Left := Space.Width / 2 - PadRight - Wide;
  else
    Left := -Wide / 2 + (PadLeft - PadRight) / 2;
  end;
  if Fills and (Space.Width > 0) then
  begin
    Left := -Space.Width / 2;
    Wide := Space.Width;
  end;
  Name := Style.Text('verticalAlign', 'middle');
  if Name = 'top' then
    Top := -Space.Height / 2 + PadTop
  else if Name = 'bottom' then
    Top := Space.Height / 2 - PadBottom - Height
  else
    Top := -Height / 2 + (Style.Number('spacingTop') - Style.Number('spacingBottom')) / 2;
  Y := Top;
  for I := 0 to High(Lines) do
  begin
    case Lines[I].Align of
      'l': X := Left + Lines[I].Indent;
      'r': X := Left + Wide - Lines[I].Width;
    else
      X := Left + (Wide - Lines[I].Width) / 2;
    end;
    if Lines[I].IsRule and not Result.Upwards then
    begin
      N := Length(Result.Rules);
      SetLength(Result.Rules, N + 1);
      Result.Rules[N] := DiagramRect(Center.X + Left, Center.Y + Y + Lines[I].Height / 2, Wide, 0);
    end;
    for J := Lines[I].First to Lines[I].Last do
    begin
      if Tokens[J].Kind = tkWord then
      begin
        N := Length(Result.Pieces);
        SetLength(Result.Pieces, N + 1);
        Result.Pieces[N].Text := Tokens[J].Text;
        Result.Pieces[N].Letters := Tokens[J].Letters;
        Value := Y + Lines[I].Height / 2 + Lines[I].Size * BaseShift;
        if Result.Upwards then
        begin
          Result.Pieces[N].X := Center.X + Value;
          Result.Pieces[N].Y := Center.Y - X;
        end
        else
        begin
          Result.Pieces[N].X := Center.X + X;
          Result.Pieces[N].Y := Center.Y + Value;
        end;
      end;
      X := X + Widths[J];
    end;
    Y := Y + Lines[I].Height;
  end;
  if Result.Upwards then
    Result.Box := DiagramRect(Center.X + Top, Center.Y - Left - Wide, Height, Wide)
  else
    Result.Box := DiagramRect(Center.X + Left, Center.Y + Top, Wide, Height);
end;

end.
