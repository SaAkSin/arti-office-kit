{ The styles of tables: those in the file, and those that PowerPoint knows without the file saying
  what they look like. From table-style.ts of packages/pptx-engine. }
unit Office.Slide.TableStyle;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Drawio.Xml, Office.Slide.Theme;

type
  TTablePart = record
    Given: Boolean;
    Fill: TSlideFill;
    Bold: Boolean;
    Color: TSlideColor;
    { mn or mj, for the fonts of the theme }
    FontRef: string;
    Latin, EastAsian, Complex: string;
    procedure Apply(const Over: TTablePart);
  end;

  TTableRegion = (trWhole, trBand1H, trBand2H, trBand1V, trBand2V, trFirstRow, trLastRow,
    trFirstCol, trLastCol);
  TTableEdge = (teLeft, teRight, teTop, teBottom);
  TTableEdges = array[TTableEdge] of TSlideStroke;

  TTableFlag = (tfFirstRow, tfLastRow, tfFirstCol, tfLastCol, tfBandRow, tfBandCol);
  TTableFlags = set of TTableFlag;

  TTableStyle = record
    Given: Boolean;
    Parts: array[TTableRegion] of TTablePart;
    InsideH, InsideV: TSlideStroke;
    Outer: TTableEdges;
    FirstRowBottom, LastRowTop: TSlideStroke;
    Back: TSlideFill;
  end;

  TBuiltinTableStyle = record
    Id, Name: string;
  end;

const
  { The style that PowerPoint gives a new table: Medium Style 2 - Accent 1 }
  DefaultTableStyle = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}';
  NoStyleGrid = '{5940675A-B579-460E-94D1-54222C63F5DA}';
  FlagNames: array[TTableFlag] of string = ('firstRow', 'lastRow', 'firstCol', 'lastCol',
    'bandRow', 'bandCol');

{ Styles is the root of ppt/tableStyles.xml, or nil. }
function FindTableStyle(const Id: string; Styles: TXmlNode; Theme: TSlideTheme): TTableStyle;
{ The look of a cell, from the parts that it belongs to }
function CellPart(const Style: TTableStyle; Flags: TTableFlags; Row, Col, Rows,
  Cols: Integer): TTablePart;
function CellEdges(const Style: TTableStyle; Flags: TTableFlags; Row, Col, Rows,
  Cols: Integer): TTableEdges;
function BuiltinTableStyleCount: Integer;
function BuiltinTableStyle(Index: Integer): TBuiltinTableStyle;
{ The same styles by their kind, from 0 for the first of BuiltinTableStyle to 10 for the darkest,
  and by the color of the theme that they have: 1 to 6, or 0 for none. Where there is no such
  color, the one before it counts. }
function TableStyleOf(Family, Accent: Integer): string;
{ False for a style of the file }
function FamilyOfStyle(const Id: string; out Family, Accent: Integer): Boolean;

implementation

type
  TTableFamily = (tfThemed1, tfThemed2, tfLight1, tfLight2, tfLight3, tfMedium1, tfMedium2,
    tfMedium3, tfMedium4, tfDark1, tfDark2);
  TKnownStyle = record
    Id: string;
    Family: TTableFamily;
    Accent: Integer;
  end;

const
  Known: array[0..73] of TKnownStyle = (
    (Id: '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'; Family: tfThemed1; Accent: 0),
    (Id: '{3C2FFA5D-87B4-456A-9821-1D502468CF0F}'; Family: tfThemed1; Accent: 1),
    (Id: '{284E427A-3D55-4303-BF80-6455036E1DE7}'; Family: tfThemed1; Accent: 2),
    (Id: '{69C7853C-536D-4A76-A0AE-DD22124D55A5}'; Family: tfThemed1; Accent: 3),
    (Id: '{775DCB02-9BB8-47FD-8907-85C794F793BA}'; Family: tfThemed1; Accent: 4),
    (Id: '{35758FB7-9AC5-4552-8A53-C91805E547FA}'; Family: tfThemed1; Accent: 5),
    (Id: '{08FB837D-C827-4EFA-A057-4D05807E0F7C}'; Family: tfThemed1; Accent: 6),
    (Id: '{5940675A-B579-460E-94D1-54222C63F5DA}'; Family: tfThemed2; Accent: 0),
    (Id: '{D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7}'; Family: tfThemed2; Accent: 1),
    (Id: '{18603FDC-E32A-4AB5-989C-0864C3EAD2B8}'; Family: tfThemed2; Accent: 2),
    (Id: '{306799F8-075E-4A3A-A7F6-7FBC6576F1A4}'; Family: tfThemed2; Accent: 3),
    (Id: '{E269D01E-BC32-4049-B463-5C60D7B0CCD2}'; Family: tfThemed2; Accent: 4),
    (Id: '{327F97BB-C833-4FB7-BDE5-3F7075034690}'; Family: tfThemed2; Accent: 5),
    (Id: '{638B1855-1B75-4FBE-930C-398BA8C253C6}'; Family: tfThemed2; Accent: 6),
    (Id: '{9D7B26C5-4107-4FEC-AEDC-1716B250A1EF}'; Family: tfLight1; Accent: 0),
    (Id: '{3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5}'; Family: tfLight1; Accent: 1),
    (Id: '{0E3FDE45-AF77-4B5C-9715-49D594BDF05E}'; Family: tfLight1; Accent: 2),
    (Id: '{C083E6E3-FA7D-4D7B-A595-EF9225AFEA82}'; Family: tfLight1; Accent: 3),
    (Id: '{D27102A9-8310-4765-A935-A1911B00CA55}'; Family: tfLight1; Accent: 4),
    (Id: '{5FD0F851-EC5A-4D38-B0AD-8093EC10F338}'; Family: tfLight1; Accent: 5),
    (Id: '{68D230F3-CF80-4859-8CE7-A43EE81993B5}'; Family: tfLight1; Accent: 6),
    (Id: '{7E9639D4-E3E2-4D34-9284-5A2195B3D0D7}'; Family: tfLight2; Accent: 0),
    (Id: '{69012ECD-51FC-41F1-AA8D-1B2483CD663E}'; Family: tfLight2; Accent: 1),
    (Id: '{72833802-FEF1-4C79-8D5D-14CF1EAF98D9}'; Family: tfLight2; Accent: 2),
    (Id: '{F2DE63D5-997A-4646-A377-4702673A728D}'; Family: tfLight2; Accent: 3),
    (Id: '{17292A2E-F333-43FB-9621-5CBBE7FDCDCB}'; Family: tfLight2; Accent: 4),
    (Id: '{5A111915-BE36-4E01-A7E5-04B1672EAD32}'; Family: tfLight2; Accent: 5),
    (Id: '{912C8C85-51F0-491E-9774-3900AFEF0FD7}'; Family: tfLight2; Accent: 6),
    (Id: '{616DA210-FB5B-4158-B5E0-FEB733F419BA}'; Family: tfLight3; Accent: 0),
    (Id: '{BC89EF96-8CEA-46FF-86C4-4CE0E7609802}'; Family: tfLight3; Accent: 1),
    (Id: '{5DA37D80-6434-44D0-A028-1B22A696006F}'; Family: tfLight3; Accent: 2),
    (Id: '{8799B23B-EC83-4686-B30A-512413B5E67A}'; Family: tfLight3; Accent: 3),
    (Id: '{ED083AE6-46FA-4A59-8FB0-9F97EB10719F}'; Family: tfLight3; Accent: 4),
    (Id: '{BDBED569-4797-4DF1-A0F4-6AAB3CD982D8}'; Family: tfLight3; Accent: 5),
    (Id: '{E8B1032C-EA38-4F05-BA0D-38AFFFC7BED3}'; Family: tfLight3; Accent: 6),
    (Id: '{793D81CF-94F2-401A-BA57-92F5A7B2D0C5}'; Family: tfMedium1; Accent: 0),
    (Id: '{B301B821-A1FF-4177-AEE7-76D212191A09}'; Family: tfMedium1; Accent: 1),
    (Id: '{9DCAF9ED-07DC-4A11-8D7F-57B35C25682E}'; Family: tfMedium1; Accent: 2),
    (Id: '{1FECB4D8-DB02-4DC6-A0A2-4F2EBAE1DC90}'; Family: tfMedium1; Accent: 3),
    (Id: '{1E171933-4619-4E11-9A3F-F7608DF75F80}'; Family: tfMedium1; Accent: 4),
    (Id: '{FABFCF23-3B69-468F-B69F-88F6DE6A72F2}'; Family: tfMedium1; Accent: 5),
    (Id: '{10A1B5D5-9B99-4C35-A422-299274C87663}'; Family: tfMedium1; Accent: 6),
    (Id: '{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}'; Family: tfMedium2; Accent: 0),
    (Id: '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}'; Family: tfMedium2; Accent: 1),
    (Id: '{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}'; Family: tfMedium2; Accent: 2),
    (Id: '{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}'; Family: tfMedium2; Accent: 3),
    (Id: '{00A15C55-8517-42AA-B614-E9B94910E393}'; Family: tfMedium2; Accent: 4),
    (Id: '{7DF18680-E054-41AD-8BC1-D1AEF772440D}'; Family: tfMedium2; Accent: 5),
    (Id: '{93296810-A885-4BE3-A3E7-6D5BEEA58F35}'; Family: tfMedium2; Accent: 6),
    (Id: '{8EC20E35-A176-4012-BC5E-935CFFF8708E}'; Family: tfMedium3; Accent: 0),
    (Id: '{6E25E649-3F16-4E02-A733-19D2CDBF48F0}'; Family: tfMedium3; Accent: 1),
    (Id: '{85BE263C-DBD7-4A20-BB59-AAB30ACAA65A}'; Family: tfMedium3; Accent: 2),
    (Id: '{EB344D84-9AFB-497E-A393-DC336BA19D2E}'; Family: tfMedium3; Accent: 3),
    (Id: '{EB9631B5-78F2-41C9-869B-9F39066F8104}'; Family: tfMedium3; Accent: 4),
    (Id: '{74C1A8A3-306A-4EB7-A6B1-4F7E0EB9C5D6}'; Family: tfMedium3; Accent: 5),
    (Id: '{2A488322-F2BA-4B5B-9748-0D474271808F}'; Family: tfMedium3; Accent: 6),
    (Id: '{D7AC3CCA-C797-4891-BE02-D94E43425B78}'; Family: tfMedium4; Accent: 0),
    (Id: '{69CF1AB2-1976-4502-BF36-3FF5EA218861}'; Family: tfMedium4; Accent: 1),
    (Id: '{8A107856-5554-42FB-B03E-39F5DBC370BA}'; Family: tfMedium4; Accent: 2),
    (Id: '{0505E3EF-67EA-436B-97B2-0124C06EBD24}'; Family: tfMedium4; Accent: 3),
    (Id: '{C4B1156A-380E-4F78-BDF5-A606A8083BF9}'; Family: tfMedium4; Accent: 4),
    (Id: '{22838BEF-8BB2-4498-84A7-C5851F593DF1}'; Family: tfMedium4; Accent: 5),
    (Id: '{16D9F66E-5EB9-4882-86FB-DCBF35E3C3E4}'; Family: tfMedium4; Accent: 6),
    (Id: '{E8034E78-7F5D-4C2E-B375-FC64B27BC917}'; Family: tfDark1; Accent: 0),
    (Id: '{125E5076-3810-47DD-B79F-674D7AD40C01}'; Family: tfDark1; Accent: 1),
    (Id: '{37CE84F3-28C3-443E-9E96-99CF82512B78}'; Family: tfDark1; Accent: 2),
    (Id: '{D03447BB-5D67-496B-8E87-E561075AD55C}'; Family: tfDark1; Accent: 3),
    (Id: '{E929F9F4-4A8F-4326-A1B4-22849713DDAB}'; Family: tfDark1; Accent: 4),
    (Id: '{8FD4443E-F989-4FC4-A0C8-D5A2AF1F390B}'; Family: tfDark1; Accent: 5),
    (Id: '{AF606853-7671-496A-8E4F-DF71F8EC918B}'; Family: tfDark1; Accent: 6),
    (Id: '{5202B0CA-FC54-4496-8BCA-5EF66A818D29}'; Family: tfDark2; Accent: 0),
    (Id: '{0660B408-B3CF-4A94-85FC-2B1E0A45F4A2}'; Family: tfDark2; Accent: 1),
    (Id: '{91EBBBCC-DAD2-459C-BE2E-F6DE35CF9A28}'; Family: tfDark2; Accent: 3),
    (Id: '{46F890A9-2807-4EBB-B81D-B2AA78EC7F39}'; Family: tfDark2; Accent: 5));
  FamilyNames: array[TTableFamily] of string = ('Themed Style 1', 'Themed Style 2',
    'Light Style 1', 'Light Style 2', 'Light Style 3', 'Medium Style 1', 'Medium Style 2',
    'Medium Style 3', 'Medium Style 4', 'Dark Style 1', 'Dark Style 2');
  RegionNames: array[TTableRegion] of string = ('a:wholeTbl', 'a:band1H', 'a:band2H', 'a:band1V',
    'a:band2V', 'a:firstRow', 'a:lastRow', 'a:firstCol', 'a:lastCol');
  Black = $FF000000;

function BuiltinTableStyleCount: Integer;
begin
  Result := Length(Known);
end;

function BuiltinTableStyle(Index: Integer): TBuiltinTableStyle;
begin
  Result.Id := Known[Index].Id;
  Result.Name := FamilyNames[Known[Index].Family];
  if Known[Index].Accent > 0 then
  begin
    Result.Name := Result.Name + ' - Accent ' + IntToStr(Known[Index].Accent);
    if Known[Index].Family = tfDark2 then
      Result.Name := Result.Name + '/Accent ' + IntToStr(Known[Index].Accent + 1);
  end
  else if Known[Index].Family = tfThemed1 then
    Result.Name := 'No Style, No Grid'
  else if Known[Index].Family = tfThemed2 then
    Result.Name := 'No Style, Table Grid';
end;

function TableStyleOf(Family, Accent: Integer): string;
var
  I: Integer;
begin
  Result := DefaultTableStyle;
  for I := 0 to High(Known) do
    if (Ord(Known[I].Family) = Family) and (Known[I].Accent <= Accent) then
      Result := Known[I].Id;
end;

function FamilyOfStyle(const Id: string; out Family, Accent: Integer): Boolean;
var
  I: Integer;
begin
  Family := -1;
  Accent := 0;
  for I := 0 to High(Known) do
    if SameText(Known[I].Id, Id) then
    begin
      Family := Ord(Known[I].Family);
      Accent := Known[I].Accent;
    end;
  Result := Family >= 0;
end;

procedure TTablePart.Apply(const Over: TTablePart);
begin
  if not Over.Given then Exit;
  Given := True;
  if Over.Fill.IsGiven then
    Fill := Over.Fill;
  Bold := Bold or Over.Bold;
  if Over.Color <> NoColor then
    Color := Over.Color;
  if Over.FontRef <> '' then
    FontRef := Over.FontRef;
  if (Over.Latin <> '') or (Over.EastAsian <> '') or (Over.Complex <> '') then
  begin
    Latin := Over.Latin;
    EastAsian := Over.EastAsian;
    Complex := Over.Complex;
  end;
end;

function Line(Color: TSlideColor; Width: Double = 12700): TSlideStroke;
begin
  Result := Default(TSlideStroke);
  Result.Given := True;
  Result.Fill.Kind := fkSolid;
  Result.Fill.Color := Color;
  Result.Width := Width;
end;

function KnownStyle(Family: TTableFamily; AccentNumber: Integer; Theme: TSlideTheme): TTableStyle;
var
  Light, Dark, Accent, Own, Other: TSlideColor;
  HasAccent: Boolean;

  function Themed(const Name: string; Default: TSlideColor): TSlideColor;
  begin
    Result := Theme.Scheme(Name);
    if Result = NoColor then
      Result := Default;
  end;

  procedure Fill(const Regions: array of TTableRegion; Color: TSlideColor);
  var
    Region: TTableRegion;
  begin
    for Region in Regions do
    begin
      Result.Parts[Region].Given := True;
      Result.Parts[Region].Fill.Kind := fkSolid;
      Result.Parts[Region].Fill.Color := Color;
    end;
  end;

  procedure Text(Region: TTableRegion; Color: TSlideColor; Bold: Boolean = False);
  begin
    Result.Parts[Region].Given := True;
    if Color <> NoColor then
      Result.Parts[Region].Color := Color;
    Result.Parts[Region].Bold := Bold;
  end;

  procedure Bands(Color: TSlideColor);
  begin
    Fill([trBand1H, trBand1V], Color);
  end;

  procedure Border(Edges: array of TTableEdge; Color: TSlideColor);
  var
    Edge: TTableEdge;
  begin
    for Edge in Edges do
      Result.Outer[Edge] := Line(Color);
  end;

  function Tint(Color: TSlideColor; Part: Double): TSlideColor;
  begin
    Result := MixColor(Color, Part, $FFFFFFFF);
  end;

  { Lighter for the dark color of the theme, darker for the others }
  function Deep(Part: Double): TSlideColor;
  begin
    if HasAccent then
      Result := MixColor(Own, Part, Black)
    else
      Result := Tint(Own, Part);
  end;

begin
  Result := Default(TTableStyle);
  Result.Given := True;
  Light := Themed('lt1', $FFFFFFFF);
  Dark := Themed('dk1', Black);
  HasAccent := AccentNumber > 0;
  Accent := NoColor;
  Own := Dark;
  if HasAccent then
  begin
    Accent := Themed('accent' + IntToStr(AccentNumber), $FF4472C4);
    Own := Accent;
  end;
  Text(trWhole, Dark);
  case Family of
    tfThemed1:
      if HasAccent then
      begin
        Fill([trFirstRow], Accent);
        Text(trFirstRow, Light);
        Bands(MixColor(Accent, 0.4, Light));
        Result.InsideH := Line(Accent);
        Result.InsideV := Line(Accent);
        Border([teLeft, teRight, teTop, teBottom], Accent);
        Result.FirstRowBottom := Line(Light);
      end;
    tfThemed2:
      if HasAccent then
      begin
        Fill([trWhole], Accent);
        Text(trWhole, Light);
        Bands(MixColor(Light, 0.2, Accent));
        Border([teLeft, teRight, teTop, teBottom], Tint(Accent, 0.5));
        Result.FirstRowBottom := Line(Light);
        Result.LastRowTop := Line(Light);
      end
      else
      begin
        Result.InsideH := Line(Dark);
        Result.InsideV := Line(Dark);
        Border([teLeft, teRight, teTop, teBottom], Dark);
      end;
    tfLight1:
      begin
        Text(trFirstRow, Dark, True);
        Text(trFirstCol, NoColor, True);
        Text(trLastCol, Dark, True);
        Bands(MixColor(Own, 0.2, Light));
        Border([teTop, teBottom], Own);
        Result.FirstRowBottom := Line(Own);
        Result.LastRowTop := Line(Own);
      end;
    tfLight2:
      begin
        Fill([trFirstRow], Own);
        Text(trFirstRow, Light, True);
        Border([teLeft, teRight, teTop, teBottom], Own);
        Result.LastRowTop := Line(Own);
      end;
    tfLight3:
      begin
        Text(trFirstRow, Own, True);
        Bands(MixColor(Own, 0.2, Light));
        Result.InsideH := Line(Own);
        Result.InsideV := Line(Own);
        Border([teLeft, teRight, teTop, teBottom], Own);
        Result.FirstRowBottom := Line(Own);
        Result.LastRowTop := Line(Own);
      end;
    tfMedium1:
      begin
        Fill([trWhole, trLastRow], Light);
        Fill([trFirstRow], Own);
        Text(trFirstRow, Light, True);
        Text(trLastRow, NoColor, True);
        Bands(Tint(Own, 0.2));
        Result.InsideH := Line(Own);
        Border([teLeft, teRight, teTop, teBottom], Own);
        Result.LastRowTop := Line(Own);
      end;
    tfMedium2:
      begin
        Fill([trWhole], Tint(Own, 0.2));
        Bands(Tint(Own, 0.4));
        Fill([trFirstRow, trLastRow, trFirstCol, trLastCol], Own);
        Text(trFirstRow, Light, True);
        Text(trLastRow, Light, True);
        Text(trFirstCol, Light, True);
        Text(trLastCol, Light, True);
        Result.InsideH := Line(Light);
        Result.InsideV := Line(Light);
        Border([teLeft, teRight, teTop, teBottom], Light);
        Result.FirstRowBottom := Line(Light);
        Result.LastRowTop := Line(Light);
      end;
    tfMedium3:
      begin
        Fill([trWhole, trLastRow], Light);
        Fill([trFirstRow, trFirstCol, trLastCol], Own);
        Text(trFirstRow, Light, True);
        Text(trLastRow, NoColor, True);
        Text(trFirstCol, Light);
        Text(trLastCol, Light);
        Bands(Tint(Dark, 0.2));
        Border([teTop, teBottom], Dark);
        Result.FirstRowBottom := Line(Dark);
        Result.LastRowTop := Line(Dark);
      end;
    tfMedium4:
      begin
        Fill([trWhole, trFirstRow], Tint(Own, 0.2));
        Text(trFirstRow, Own, True);
        Fill([trLastRow], Tint(Dark, 0.2));
        Bands(Tint(Own, 0.4));
        Result.InsideH := Line(Own);
        Result.InsideV := Line(Own);
        Border([teLeft, teRight, teTop, teBottom], Own);
        Result.LastRowTop := Line(Dark);
      end;
    tfDark1:
      begin
        Other := Dark;
        if HasAccent then
          Other := Light;
        Fill([trWhole, trLastRow], Deep(0.2));
        Text(trWhole, Other);
        Fill([trFirstRow], Dark);
        Text(trFirstRow, Light, True);
        Text(trLastRow, Other, True);
        Fill([trFirstCol, trLastCol], Deep(0.6));
        Bands(Deep(0.4));
        Result.FirstRowBottom := Line(Light);
        Result.LastRowTop := Line(Light);
      end;
    tfDark2:
      begin
        Other := Dark;
        if HasAccent then
          Other := Themed('accent' + IntToStr(AccentNumber + 1), Dark);
        Fill([trWhole, trLastRow], Tint(Own, 0.2));
        Fill([trFirstRow], Other);
        Text(trFirstRow, Light, True);
        Text(trLastRow, NoColor, True);
        Bands(Tint(Own, 0.4));
        Result.LastRowTop := Line(Dark);
      end;
  end;
  Result.Parts[trWhole].FontRef := 'mn';
end;

function ReadPart(Node: TXmlNode; Theme: TSlideTheme): TTablePart;
var
  Look, Font: TXmlNode;
begin
  Result := Default(TTablePart);
  Result.Fill.Color := Theme.ColorIn(NodeAt(Node, 'a:tcStyle/a:fill/a:solidFill'));
  if Result.Fill.Color <> NoColor then
  begin
    Result.Fill.Kind := fkSolid;
    Result.Given := True;
  end;
  Look := NodeAt(Node, 'a:tcTxStyle');
  if Look = nil then Exit;
  Result.Bold := Look.Attribute('b') = 'on';
  Font := Look.Child('a:fontRef');
  if Font <> nil then
    if Font.Attribute('idx') = 'minor' then
      Result.FontRef := 'mn'
    else if Font.Attribute('idx') = 'major' then
      Result.FontRef := 'mj';
  Font := Look.Child('a:font');
  Result.Latin := AttributeAt(Font, 'a:latin', 'typeface');
  Result.EastAsian := AttributeAt(Font, 'a:ea', 'typeface');
  Result.Complex := AttributeAt(Font, 'a:cs', 'typeface');
  Result.Color := Theme.ColorIn(Look);
  Result.Given := Result.Given or Result.Bold or (Result.FontRef <> '') or (Font <> nil) or
    (Result.Color <> NoColor);
end;

function ReadEdge(Node: TXmlNode; const Name: string; Theme: TSlideTheme): TSlideStroke;
var
  Item: TXmlNode;
  Color: TSlideColor;
  Width: Double;
begin
  Result := Default(TSlideStroke);
  Node := NodeAt(Node, 'a:tcStyle/a:tcBdr/' + Name);
  if Node = nil then Exit;
  Item := Node.Child('a:ln');
  if Item <> nil then
  begin
    if Item.Child('a:noFill') <> nil then Exit;
    Color := Theme.ColorIn(Item.Child('a:solidFill'));
    Width := EmuOf(Item, 'w', 12700);
  end
  else
  begin
    Item := Node.Child('a:lnRef');
    if Item = nil then Exit;
    Color := Theme.ColorIn(Item);
    Width := Theme.StyleWidth(Round(EmuOf(Item, 'idx', 0)));
  end;
  if Width = 0 then
    Width := 12700;
  if Color <> NoColor then
    Result := Line(Color, Width);
end;

function FindTableStyle(const Id: string; Styles: TXmlNode; Theme: TSlideTheme): TTableStyle;
var
  Item, Whole, Back: TXmlNode;
  Region: TTableRegion;
  I: Integer;
begin
  Result := Default(TTableStyle);
  if Id = '' then Exit;
  if Styles <> nil then
    for Item in Styles.Items do
      if (Item.Name = 'a:tblStyle') and (Item.Attribute('styleId') = Id) then
      begin
        for Region := Low(TTableRegion) to High(TTableRegion) do
        begin
          Result.Parts[Region] := ReadPart(Item.Child(RegionNames[Region]), Theme);
          Result.Given := Result.Given or Result.Parts[Region].Given;
        end;
        Whole := Item.Child('a:wholeTbl');
        Result.InsideH := ReadEdge(Whole, 'a:insideH', Theme);
        Result.InsideV := ReadEdge(Whole, 'a:insideV', Theme);
        Result.Outer[teLeft] := ReadEdge(Whole, 'a:left', Theme);
        Result.Outer[teRight] := ReadEdge(Whole, 'a:right', Theme);
        Result.Outer[teTop] := ReadEdge(Whole, 'a:top', Theme);
        Result.Outer[teBottom] := ReadEdge(Whole, 'a:bottom', Theme);
        Back := Item.Child('a:tblBg');
        Result.Back.Color := Theme.ColorIn(NodeAt(Back, 'a:fill/a:solidFill'));
        if Result.Back.Color <> NoColor then
          Result.Back.Kind := fkSolid
        else if NodeAt(Back, 'a:fillRef') <> nil then
          Result.Back := Theme.StyleFill(Round(EmuOf(Back.Child('a:fillRef'), 'idx', 0)),
            Theme.ColorIn(Back.Child('a:fillRef')));
        Result.Given := Result.Given or Result.InsideH.Given or Result.InsideV.Given or
          Result.Outer[teLeft].Given or Result.Outer[teRight].Given or
          Result.Outer[teTop].Given or Result.Outer[teBottom].Given or Result.Back.IsGiven;
        if Result.Given then Exit;
      end;
  for I := 0 to High(Known) do
    if Known[I].Id = Id then
      Exit(KnownStyle(Known[I].Family, Known[I].Accent, Theme));
end;

function CellPart(const Style: TTableStyle; Flags: TTableFlags; Row, Col, Rows,
  Cols: Integer): TTablePart;
var
  IsFirstRow, IsLastRow, IsFirstCol, IsLastCol: Boolean;
begin
  Result := Default(TTablePart);
  if not Style.Given then Exit;
  Result := Style.Parts[trWhole];
  IsFirstRow := (tfFirstRow in Flags) and (Row = 0);
  IsLastRow := (tfLastRow in Flags) and (Row = Rows - 1);
  IsFirstCol := (tfFirstCol in Flags) and (Col = 0);
  IsLastCol := (tfLastCol in Flags) and (Col = Cols - 1);
  if (tfBandRow in Flags) and not IsFirstRow and not IsLastRow then
    if Odd(Row - Ord(tfFirstRow in Flags)) then
      Result.Apply(Style.Parts[trBand2H])
    else
      Result.Apply(Style.Parts[trBand1H]);
  if (tfBandCol in Flags) and not IsFirstCol and not IsLastCol then
    if Odd(Col - Ord(tfFirstCol in Flags)) then
      Result.Apply(Style.Parts[trBand2V])
    else
      Result.Apply(Style.Parts[trBand1V]);
  if IsLastCol then
    Result.Apply(Style.Parts[trLastCol]);
  if IsFirstCol then
    Result.Apply(Style.Parts[trFirstCol]);
  if IsLastRow then
    Result.Apply(Style.Parts[trLastRow]);
  if IsFirstRow then
    Result.Apply(Style.Parts[trFirstRow]);
end;

function CellEdges(const Style: TTableStyle; Flags: TTableFlags; Row, Col, Rows,
  Cols: Integer): TTableEdges;

  procedure Take(Edge: TTableEdge; const Stroke: TSlideStroke);
  begin
    if Stroke.Given then
      Result[Edge] := Stroke;
  end;

begin
  Result := Default(TTableEdges);
  if not Style.Given then Exit;
  if Row < Rows - 1 then
    Take(teBottom, Style.InsideH);
  if Col < Cols - 1 then
    Take(teRight, Style.InsideV);
  if Row = 0 then
    Take(teTop, Style.Outer[teTop]);
  if Row = Rows - 1 then
    Take(teBottom, Style.Outer[teBottom]);
  if Col = 0 then
    Take(teLeft, Style.Outer[teLeft]);
  if Col = Cols - 1 then
    Take(teRight, Style.Outer[teRight]);
  if (tfFirstRow in Flags) and (Row = 0) and (Rows > 1) then
    Take(teBottom, Style.FirstRowBottom);
  if (tfLastRow in Flags) and (Row = Rows - 1) and (Rows > 1) then
    Take(teTop, Style.LastRowTop);
end;

end.
