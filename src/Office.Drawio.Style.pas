{ The styles and labels of diagrams. From style.ts and label.ts of packages/drawio-model, and what
  the names in a style stand for from the default style sheet of draw.io (Apache-2.0). }
unit Office.Drawio.Style;

{$mode delphi}{$H+}

interface

uses
  SysUtils;

type
  TStyleEntry = record
    Key, Value: string;
    { A word alone, such as "ellipse" }
    IsWord: Boolean;
  end;
  TStyleEntries = array of TStyleEntry;

  { What a style comes to, with what its names and the kind of cell stand for }
  TCellStyle = class
  private
    FEntries: TStyleEntries;
    procedure Put(const Key, Value: string);
    procedure PutNamed(const Name: string);
  public
    constructor Create(const Style: string; IsEdge: Boolean);
    function Has(const Key: string): Boolean;
    function Text(const Key: string; const Default: string = ''): string;
    function Number(const Key: string; Default: Double = 0): Double;
    { "1" is True }
    function Flag(const Key: string; Default: Boolean = False): Boolean;
  end;

  TShapeKind = record
    Name, Style: string;
  end;

const
  EdgeStyleText = 'edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;html=1;';

  { The styles that the palette of draw.io uses for these shapes }
  ShapeKinds: array[0..11] of TShapeKind = (
    (Name: 'rectangle'; Style: 'rounded=0;whiteSpace=wrap;html=1;'),
    (Name: 'rounded'; Style: 'rounded=1;whiteSpace=wrap;html=1;'),
    (Name: 'ellipse'; Style: 'ellipse;whiteSpace=wrap;html=1;'),
    (Name: 'rhombus'; Style: 'rhombus;whiteSpace=wrap;html=1;'),
    (Name: 'parallelogram'; Style: 'shape=parallelogram;perimeter=parallelogramPerimeter;' +
      'whiteSpace=wrap;html=1;fixedSize=1;'),
    (Name: 'hexagon'; Style: 'shape=hexagon;perimeter=hexagonPerimeter2;whiteSpace=wrap;html=1;' +
      'fixedSize=1;'),
    (Name: 'cylinder'; Style: 'shape=cylinder3;whiteSpace=wrap;html=1;boundedLbl=1;' +
      'backgroundOutline=1;size=15;'),
    (Name: 'document'; Style: 'shape=document;whiteSpace=wrap;html=1;boundedLbl=1;'),
    (Name: 'cloud'; Style: 'ellipse;shape=cloud;whiteSpace=wrap;html=1;'),
    (Name: 'actor'; Style: 'shape=umlActor;verticalLabelPosition=bottom;verticalAlign=top;html=1;' +
      'outlineConnect=0;'),
    (Name: 'text'; Style: 'text;html=1;align=center;verticalAlign=middle;whiteSpace=wrap;rounded=0;'),
    (Name: 'note'; Style: 'shape=note;whiteSpace=wrap;html=1;backgroundOutline=1;size=15;'));

function ParseStyle(const Style: string): TStyleEntries;
function FormatStyle(const Entries: TStyleEntries): string;
{ The last value of a key as it is written, or Default }
function StyleValue(const Style, Key: string; const Default: string = ''): string;
{ Gives a key a value in its place, or at the end. An empty value takes the key away. }
function WithStyle(const Style, Key, Value: string): string;
{ Several of them, written as "key=value;" }
function MergeStyle(const Style, Patch: string): string;
function HasHtmlLabel(const Style: string): Boolean;
{ What the shape of a cell is called: "shape=" before a word, and a rectangle for neither }
function ShapeName(const Style: string): string;

function HtmlToText(const Html: string): string;
function TextToHtml(const Text: string): string;
function LabelToText(const Value: string; Html: Boolean): string;
function TextToLabel(const Text: string; Html: Boolean): string;
{ A number as styles hold it. False for text that is none. }
function ReadNumber(const Text: string; out Value: Double): Boolean;

implementation

uses
  Office.Numbers, Office.Drawio.Xml;

{ Entries }

procedure AddEntry(var Entries: TStyleEntries; const Key, Value: string; IsWord: Boolean);
begin
  SetLength(Entries, Length(Entries) + 1);
  Entries[High(Entries)].Key := Key;
  Entries[High(Entries)].Value := Value;
  Entries[High(Entries)].IsWord := IsWord;
end;

procedure DeleteEntry(var Entries: TStyleEntries; Index: Integer);
var
  I: Integer;
begin
  for I := Index to High(Entries) - 1 do
    Entries[I] := Entries[I + 1];
  SetLength(Entries, Length(Entries) - 1);
end;

function ParseStyle(const Style: string): TStyleEntries;
var
  First, Ends, Sign: Integer;
  Part: string;
begin
  Result := nil;
  First := 1;
  while First <= Length(Style) do
  begin
    Ends := Pos(';', Style, First);
    if Ends = 0 then
      Ends := Length(Style) + 1;
    Part := Copy(Style, First, Ends - First);
    First := Ends + 1;
    if Part = '' then Continue;
    Sign := Pos('=', Part);
    if Sign = 0 then
      AddEntry(Result, Part, '', True)
    else
      AddEntry(Result, Copy(Part, 1, Sign - 1), Copy(Part, Sign + 1, MaxInt), False);
  end;
end;

function FormatStyle(const Entries: TStyleEntries): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Entries) do
    if Entries[I].IsWord then
      Result := Result + Entries[I].Key + ';'
    else
      Result := Result + Entries[I].Key + '=' + Entries[I].Value + ';';
end;

function StyleValue(const Style, Key, Default: string): string;
var
  Entries: TStyleEntries;
  I: Integer;
begin
  Entries := ParseStyle(Style);
  for I := High(Entries) downto 0 do
    if not Entries[I].IsWord and (Entries[I].Key = Key) then Exit(Entries[I].Value);
  Result := Default;
end;

function WithStyle(const Style, Key, Value: string): string;
var
  Entries: TStyleEntries;
  I, First: Integer;
begin
  Entries := ParseStyle(Style);
  First := -1;
  for I := High(Entries) downto 0 do
    if not Entries[I].IsWord and (Entries[I].Key = Key) then
    begin
      if First >= 0 then
        DeleteEntry(Entries, First);
      First := I;
    end;
  if Value = '' then
  begin
    if First >= 0 then
      DeleteEntry(Entries, First);
  end
  else if First >= 0 then
    Entries[First].Value := Value
  else
    AddEntry(Entries, Key, Value, False);
  Result := FormatStyle(Entries);
end;

function MergeStyle(const Style, Patch: string): string;
var
  Entries: TStyleEntries;
  I: Integer;
begin
  Result := Style;
  Entries := ParseStyle(Patch);
  for I := 0 to High(Entries) do
    if not Entries[I].IsWord then
      Result := WithStyle(Result, Trim(Entries[I].Key), Entries[I].Value);
end;

function HasHtmlLabel(const Style: string): Boolean;
begin
  Result := StyleValue(Style, 'html') = '1';
end;

function ShapeName(const Style: string): string;
var
  Entries: TStyleEntries;
  I: Integer;
  Found: Boolean;
begin
  Entries := ParseStyle(Style);
  Found := False;
  Result := '';
  for I := 0 to High(Entries) do
    if not Entries[I].IsWord and (Entries[I].Key = 'shape') then
    begin
      Result := Entries[I].Value;
      Found := True;
    end;
  if not Found then
    for I := 0 to High(Entries) do
      if Entries[I].IsWord then
      begin
        Result := Entries[I].Key;
        Found := True;
        Break;
      end;
  if not Found or (Result = 'rect') or (Result = 'rectangle') then
  begin
    Result := 'rectangle';
    if StyleValue(Style, 'rounded') = '1' then
      Result := 'rounded';
  end
  else if Result = 'cylinder3' then
    Result := 'cylinder'
  else if Result = 'umlActor' then
    Result := 'actor';
end;

{ TCellStyle }

const
  { The names of the default style sheet, those that an other name begins with after it }
  NamedStyles: array[0..41] of TShapeKind = (
    (Name: '*vertex'; Style: 'shape=label;perimeter=rectanglePerimeter;fontSize=12;' +
      'fontFamily=Helvetica;align=center;verticalAlign=middle;fillColor=default;' +
      'strokeColor=default;fontColor=default'),
    (Name: '*edge'; Style: 'shape=connector;labelBackgroundColor=default;endArrow=classic;' +
      'fontSize=11;fontFamily=Helvetica;align=center;verticalAlign=middle;rounded=1;' +
      'strokeColor=default;fontColor=default'),
    (Name: 'text'; Style: 'fillColor=none;gradientColor=none;strokeColor=none;align=left;' +
      'verticalAlign=top'),
    (Name: 'edgeLabel'; Style: 'text;labelBackgroundColor=default;fontSize=11'),
    (Name: 'label'; Style: 'fontStyle=1;align=left;verticalAlign=middle;spacing=2;' +
      'spacingLeft=52;imageWidth=42;imageHeight=42;rounded=1'),
    (Name: 'icon'; Style: 'label;align=center;imageAlign=center;verticalLabelPosition=bottom;' +
      'verticalAlign=top;labelBackgroundColor=default;spacing=0;spacingLeft=0;spacingTop=6;' +
      'fontStyle=0;imageWidth=48;imageHeight=48'),
    (Name: 'swimlane'; Style: 'shape=swimlane;fontSize=12;fontStyle=1;startSize=23'),
    (Name: 'group'; Style: 'verticalAlign=top;fillColor=none;strokeColor=none;' +
      'gradientColor=none;pointerEvents=0'),
    (Name: 'ellipse'; Style: 'shape=ellipse;perimeter=ellipsePerimeter'),
    (Name: 'rhombus'; Style: 'shape=rhombus;perimeter=rhombusPerimeter'),
    (Name: 'triangle'; Style: 'shape=triangle;perimeter=trianglePerimeter'),
    (Name: 'line'; Style: 'shape=line;strokeWidth=4;labelBackgroundColor=default;' +
      'verticalAlign=top;spacingTop=8'),
    (Name: 'image'; Style: 'shape=image;labelBackgroundColor=default;verticalAlign=top;' +
      'verticalLabelPosition=bottom'),
    (Name: 'roundImage'; Style: 'image;perimeter=ellipsePerimeter'),
    (Name: 'rhombusImage'; Style: 'image;perimeter=rhombusPerimeter'),
    (Name: 'arrow'; Style: 'shape=arrow;edgeStyle=none;fillColor=default'),
    (Name: 'fancy'; Style: 'shadow=1;glass=1'),
    (Name: 'gray'; Style: 'fancy;gradientColor=#B3B3B3;fillColor=#F5F5F5;strokeColor=#666666'),
    (Name: 'blue'; Style: 'fancy;gradientColor=#7EA6E0;fillColor=#DAE8FC;strokeColor=#6C8EBF'),
    (Name: 'green'; Style: 'fancy;gradientColor=#97D077;fillColor=#D5E8D4;strokeColor=#82B366'),
    (Name: 'turquoise'; Style: 'fancy;gradientColor=#67AB9F;fillColor=#D5E8D4;' +
      'strokeColor=#6A9153'),
    (Name: 'yellow'; Style: 'fancy;gradientColor=#FFD966;fillColor=#FFF2CC;strokeColor=#D6B656'),
    (Name: 'orange'; Style: 'fancy;gradientColor=#FFA500;fillColor=#FFCD28;strokeColor=#D79B00'),
    (Name: 'red'; Style: 'fancy;gradientColor=#EA6B66;fillColor=#F8CECC;strokeColor=#B85450'),
    (Name: 'pink'; Style: 'fancy;gradientColor=#B5739D;fillColor=#E6D0DE;strokeColor=#996185'),
    (Name: 'purple'; Style: 'fancy;gradientColor=#8C6C9C;fillColor=#E1D5E7;strokeColor=#9673A6'),
    (Name: 'plain-gray'; Style: 'gradientColor=#B3B3B3;fillColor=#F5F5F5;strokeColor=#666666'),
    (Name: 'plain-blue'; Style: 'gradientColor=#7EA6E0;fillColor=#DAE8FC;strokeColor=#6C8EBF'),
    (Name: 'plain-green'; Style: 'gradientColor=#97D077;fillColor=#D5E8D4;strokeColor=#82B366'),
    (Name: 'plain-turquoise'; Style: 'gradientColor=#67AB9F;fillColor=#D5E8D4;' +
      'strokeColor=#6A9153'),
    (Name: 'plain-yellow'; Style: 'gradientColor=#FFD966;fillColor=#FFF2CC;strokeColor=#D6B656'),
    (Name: 'plain-orange'; Style: 'gradientColor=#FFA500;fillColor=#FFCD28;strokeColor=#D79B00'),
    (Name: 'plain-red'; Style: 'gradientColor=#EA6B66;fillColor=#F8CECC;strokeColor=#B85450'),
    (Name: 'plain-pink'; Style: 'gradientColor=#B5739D;fillColor=#E6D0DE;strokeColor=#996185'),
    (Name: 'plain-purple'; Style: 'gradientColor=#8C6C9C;fillColor=#E1D5E7;strokeColor=#9673A6'),
    { Words that diagrams have, and that stand for nothing }
    (Name: 'rect'; Style: ''), (Name: 'rectangle'; Style: ''), (Name: 'rounded'; Style: ''),
    (Name: 'connector'; Style: ''), (Name: 'vertex'; Style: ''), (Name: 'edge'; Style: ''),
    (Name: 'html'; Style: ''));

constructor TCellStyle.Create(const Style: string; IsEdge: Boolean);
var
  Entries: TStyleEntries;
  I: Integer;
  Value: Double;
begin
  inherited Create;
  { A style that begins with a semicolon leaves the defaults out. }
  if (Style = '') or (Style[1] <> ';') then
    if IsEdge then
      PutNamed('*edge')
    else
      PutNamed('*vertex');
  Entries := ParseStyle(Style);
  for I := 0 to High(Entries) do
    if Entries[I].IsWord then
      PutNamed(Entries[I].Key)
    else if ReadNumber(Entries[I].Value, Value) then
      Put(Entries[I].Key, DoubleToJsonText(Value))
    else
      Put(Entries[I].Key, Entries[I].Value);
end;

procedure TCellStyle.PutNamed(const Name: string);
var
  Entries: TStyleEntries;
  I, J: Integer;
begin
  for I := 0 to High(NamedStyles) do
    if NamedStyles[I].Name = Name then
    begin
      Entries := ParseStyle(NamedStyles[I].Style);
      for J := 0 to High(Entries) do
        if Entries[J].IsWord then
          PutNamed(Entries[J].Key)
        else
          Put(Entries[J].Key, Entries[J].Value);
      Exit;
    end;
end;

procedure TCellStyle.Put(const Key, Value: string);
var
  I: Integer;
begin
  for I := 0 to High(FEntries) do
    if FEntries[I].Key = Key then
    begin
      if Value = 'none' then
        DeleteEntry(FEntries, I)
      else
        FEntries[I].Value := Value;
      Exit;
    end;
  if Value <> 'none' then
    AddEntry(FEntries, Key, Value, False);
end;

function TCellStyle.Has(const Key: string): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(FEntries) do
    if FEntries[I].Key = Key then Exit(True);
  Result := False;
end;

function TCellStyle.Text(const Key, Default: string): string;
var
  I: Integer;
begin
  for I := 0 to High(FEntries) do
    if FEntries[I].Key = Key then Exit(FEntries[I].Value);
  Result := Default;
end;

function TCellStyle.Number(const Key: string; Default: Double): Double;
begin
  if not ReadNumber(Text(Key), Result) then
    Result := Default;
end;

function TCellStyle.Flag(const Key: string; Default: Boolean): Boolean;
var
  Value: string;
begin
  Value := Text(Key);
  if Value = '' then Exit(Default);
  Result := Value = '1';
end;

function ReadNumber(const Text: string; out Value: Double): Boolean;
var
  I, Digits: Integer;
begin
  Value := 0;
  Result := False;
  Digits := 0;
  I := 1;
  if (I <= Length(Text)) and (Text[I] in ['-', '+']) then
    Inc(I);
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
  if Digits = 0 then Exit;
  if (I <= Length(Text)) and (Text[I] in ['e', 'E']) then
  begin
    Inc(I);
    if (I <= Length(Text)) and (Text[I] in ['-', '+']) then
      Inc(I);
    if (I > Length(Text)) or not (Text[I] in ['0'..'9']) then Exit;
    while (I <= Length(Text)) and (Text[I] in ['0'..'9']) do
      Inc(I);
  end;
  if I <= Length(Text) then Exit;
  Value := JsonTextToDouble(Text);
  Result := Abs(Value) < 1E300;
  if not Result then
    Value := 0;
end;

{ Labels }

function LinesOnly(const Text: string): string;
begin
  Result := Text;
  if Pos(#13, Result) = 0 then Exit;
  Result := StringReplace(Result, #13#10, #10, [rfReplaceAll]);
  Result := StringReplace(Result, #13, #10, [rfReplaceAll]);
end;

{ With the names that labels use }
function DecodeHtml(const Text: string): string;
begin
  Result := StringReplace(Text, '&nbsp;', ' ', [rfReplaceAll]);
  Result := StringReplace(Result, '&#X', '&#x', [rfReplaceAll]);
  Result := DecodeXmlText(Result);
end;

function HtmlToText(const Html: string): string;
var
  Source, Name: string;
  I, Ends, Next: Integer;
  Closes: Boolean;

  { The name of the tag at a place, in small letters }
  function TagName(At: Integer; out Closing: Boolean; out Behind: Integer): string;
  var
    J: Integer;
  begin
    Result := '';
    Closing := False;
    Behind := 0;
    if (At > Length(Source)) or (Source[At] <> '<') then Exit;
    Behind := Pos('>', Source, At);
    if Behind = 0 then Exit;
    Inc(Behind);
    J := At + 1;
    if (J <= Length(Source)) and (Source[J] = '/') then
    begin
      Closing := True;
      Inc(J);
    end;
    while (J < Behind) and (Source[J] in ['A'..'Z', 'a'..'z', '0'..'9']) do
    begin
      Result := Result + LowerCase(Source[J]);
      Inc(J);
    end;
  end;

  function IsBlock(const AName: string): Boolean;
  begin
    Result := (AName = 'div') or (AName = 'p') or (AName = 'li') or (AName = 'tr') or
      (Length(AName) = 2) and (AName[1] = 'h') and (AName[2] in ['1'..'6']);
  end;

var
  Other: string;
  { What stood last, and '>' for a tag that leaves nothing }
  Last: Char;
  OtherCloses: Boolean;
begin
  Source := LinesOnly(Html);
  Result := '';
  Last := #0;
  I := 1;
  while I <= Length(Source) do
  begin
    Name := TagName(I, Closes, Ends);
    if Ends = 0 then
    begin
      Result := Result + Source[I];
      Last := Source[I];
      Inc(I);
      Continue;
    end;
    if (Name = 'br') and not Closes then
    begin
      { A line that has nothing but its break is one line, and not two. }
      Other := TagName(Ends, OtherCloses, Next);
      if not (OtherCloses and ((Other = 'div') or (Other = 'p') or (Other = 'li'))) then
      begin
        Result := Result + #10;
        Last := #10;
      end;
    end
    else if IsBlock(Name) and Closes then
    begin
      Result := Result + #10;
      Last := #10;
    end
    else if ((Name = 'td') or (Name = 'th')) and Closes then
    begin
      Result := Result + #9;
      Last := #9;
    end
    else
    begin
      if IsBlock(Name) and (Last <> #0) and (Last <> #10) then
        Result := Result + #10;
      Last := '>';
    end;
    I := Ends;
  end;
  Result := DecodeHtml(Result);
  while Pos(#9#10, Result) > 0 do
    Result := StringReplace(Result, #9#10, #10, [rfReplaceAll]);
  I := Length(Result);
  while (I > 0) and (Result[I] = #9) do
    Dec(I);
  while (I > 0) and (Result[I] = #10) do
    Dec(I);
  Result := Copy(Result, 1, I);
  I := 1;
  while (I <= Length(Result)) and (Result[I] = #10) do
    Inc(I);
  Result := Copy(Result, I, MaxInt);
end;

function TextToHtml(const Text: string): string;
begin
  Result := StringReplace(Text, '&', '&amp;', [rfReplaceAll]);
  Result := StringReplace(Result, '<', '&lt;', [rfReplaceAll]);
  Result := StringReplace(Result, '>', '&gt;', [rfReplaceAll]);
  Result := StringReplace(Result, '"', '&quot;', [rfReplaceAll]);
  Result := StringReplace(LinesOnly(Result), #10, '<br>', [rfReplaceAll]);
end;

function LabelToText(const Value: string; Html: Boolean): string;
begin
  if Html then
    Result := HtmlToText(Value)
  else
    Result := LinesOnly(Value);
end;

function TextToLabel(const Text: string; Html: Boolean): string;
begin
  if Html then
    Result := TextToHtml(Text)
  else
    Result := LinesOnly(Text);
end;

end.
