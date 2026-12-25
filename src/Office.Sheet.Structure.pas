{ Rows, columns and merged cells in the XML of a worksheet, and in the parts that hang on it.

  A port of xlsx-structure.ts of the original engine. Every operation rewrites the text it
  has to and leaves the rest alone. What cannot follow a change raises ESheetStructure, and
  the document asks before it accepts the change. }
unit Office.Sheet.Structure;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Sheet.Refs;

type
  ESheetStructure = class(Exception);

  TStructureKind = (stShift, stMerge, stUnmerge, stSize, stHidden);

  TStructureOp = record
    Kind: TStructureKind;
    { For stShift }
    Shift: TLineShift;
    { For stMerge and stUnmerge }
    Area: TCellArea;
    { For stSize and stHidden. Sizes are points for rows and letters for columns, and a
      negative one stands for the size that the sheet gives. }
    Axis: TSheetAxis;
    First, Last: Integer;
    Size: Double;
    Hidden: Boolean;
  end;

  TCellAt = record
    Row, Column: Integer;
  end;
  { Whether a cell is about to be written anew }
  TIsRewritten = function(Row, Column: Integer): Boolean of object;

function ShiftOp(Axis: TSheetAxis; Index, Count: Integer): TStructureOp;
function MergeOp(const Area: TCellArea; Merge: Boolean): TStructureOp;
function SizeOp(Axis: TSheetAxis; First, Last: Integer; Size: Double): TStructureOp;
function HiddenOp(Axis: TSheetAxis; First, Last: Integer; Hidden: Boolean): TStructureOp;

{ Rows and cells may leave out where they are. This writes it down. }
function WithAddresses(const Xml: string): string;
function ApplyStructure(const Xml, SheetName: string; const Op: TStructureOp): string;
{ Merged areas that shrank to one cell. Excel takes a file with them for a broken one. }
function WithoutSingleMerges(const Xml: string): string;
{ The formulas of other sheets that name the sheet whose lines move }
function ShiftOtherSheet(const Xml, SheetName: string; const Shift: TLineShift): string;
{ Elements that hold nothing but a formula: definedName, c:f }
function ShiftFormulaElements(const Xml, ElementName, SheetName: string;
  const Shift: TLineShift): string;
{ The places of pictures and charts }
function ShiftAnchors(const Xml: string; const Shift: TLineShift): string;
{ Notes, and the discussions beside them }
function ShiftComments(const Xml, ElementName: string; const Shift: TLineShift): string;
{ The boxes of notes and of embedded files in the older drawing language }
function ShiftVml(const Xml: string; const Shift: TLineShift): string;
{ A table. New columns inside of it get names of their own; Added tells them. }
type
  TAddedTableColumn = record
    HeaderRow, Column: Integer;
    Name: string;
  end;
  TAddedTableColumns = array of TAddedTableColumn;
function ShiftTable(const Xml: string; const Shift: TLineShift;
  out Added: TAddedTableColumns): string;
function TableArea(const Xml: string; out Area: TCellArea; out Name: string;
  out HeaderRows, TotalsRows: Integer): Boolean;

function RenameSheetInWorksheet(const Xml, OldName, NewName: string): string;
function RenameSheetInElements(const Xml, ElementName, OldName, NewName: string): string;

{ Cells that share a formula hold it only once, at the first of them. When that one is
  written anew, the others get their own copy first. }
function FreeSharedFormulas(const Xml: string; IsRewritten: TIsRewritten): string;

implementation

uses
  Math, Types, Office.Sheet.Xml, Office.Numbers;

function ShiftOp(Axis: TSheetAxis; Index, Count: Integer): TStructureOp;
begin
  FillChar(Result, SizeOf(Result), 0);
  Result.Kind := stShift;
  Result.Shift := LineShift(Axis, Index, Count);
end;

function MergeOp(const Area: TCellArea; Merge: Boolean): TStructureOp;
begin
  FillChar(Result, SizeOf(Result), 0);
  Result.Kind := stUnmerge;
  if Merge then
    Result.Kind := stMerge;
  Result.Area := Area;
end;

function SizeOp(Axis: TSheetAxis; First, Last: Integer; Size: Double): TStructureOp;
begin
  FillChar(Result, SizeOf(Result), 0);
  Result.Kind := stSize;
  Result.Axis := Axis;
  Result.First := First;
  Result.Last := Last;
  Result.Size := Size;
end;

function HiddenOp(Axis: TSheetAxis; First, Last: Integer; Hidden: Boolean): TStructureOp;
begin
  FillChar(Result, SizeOf(Result), 0);
  Result.Kind := stHidden;
  Result.Axis := Axis;
  Result.First := First;
  Result.Last := Last;
  Result.Hidden := Hidden;
end;

{ The body of sheetData, and what is around it. Data has no length when there is no row. }
procedure FindRows(const Xml: string; out DataStart, DataEnd: Integer);
var
  Start, TagEnd: Integer;
begin
  if not FindTag(Xml, 'sheetData', 1, Start, TagEnd) then
    raise ESheetStructure.Create('Worksheet has no sheetData element.');
  DataStart := TagEnd;
  DataEnd := TagEnd;
  if Xml[TagEnd - 2] <> '/' then
  begin
    DataEnd := LastPos('</sheetData>', Xml);
    if DataEnd < DataStart then
      raise ESheetStructure.Create('Worksheet has no sheetData element.');
  end;
end;

function PositiveOf(const Text: string): Integer;
var
  I: Integer;
begin
  for I := 1 to Length(Text) do
    if not (Text[I] in ['0'..'9']) then
      Exit(0);
  Result := StrToIntDef(Text, 0);
end;

function WithAddresses(const Xml: string): string;
var
  DataStart, DataEnd, At, CellAt, Row, Column, CellRow, NextColumn, Copied: Integer;
  RowEl, CellEl: TElement;
  Output: TTextOut;
  Tag, Value: string;
begin
  if Pos('<sheetData', Xml) = 0 then
    Exit(Xml);
  FindRows(Xml, DataStart, DataEnd);
  Output.Init(Length(Xml) + 1024);
  Copied := 1;
  At := DataStart;
  Row := 0;
  while (At < DataEnd) and FindElement(Xml, 'row', At, RowEl) do
  begin
    Tag := ElementTag(Xml, RowEl);
    if TagAttribute(Tag, 'r', Value) and (PositiveOf(Value) > 0) then
      Row := PositiveOf(Value)
    else
    begin
      Inc(Row);
      if Value = '' then
      begin
        Output.AddPart(Xml, Copied, RowEl.Start - Copied);
        Output.Add(AddTagAttribute(Tag, 'r', IntToStr(Row)));
        Copied := RowEl.TagEnd;
      end;
    end;
    NextColumn := 0;
    CellAt := RowEl.TagEnd;
    while (CellAt < RowEl.CloseStart) and FindTag(Xml, 'c', CellAt, CellEl.Start,
      CellEl.TagEnd) and (CellEl.Start < RowEl.CloseStart) do
    begin
      Tag := ElementTag(Xml, CellEl);
      if TagAttribute(Tag, 'r', Value) then
      begin
        if ParseCell(Value, CellRow, Column) then
          NextColumn := Column + 1
        else
          Inc(NextColumn);
      end
      else
      begin
        Output.AddPart(Xml, Copied, CellEl.Start - Copied);
        Output.Add(AddTagAttribute(Tag, 'r', CellName(Row - 1, NextColumn)));
        Copied := CellEl.TagEnd;
        Inc(NextColumn);
      end;
      CellAt := CellEl.TagEnd;
    end;
    At := RowEl.Finish;
  end;
  if Copied = 1 then
    Exit(Xml);
  Output.AddPart(Xml, Copied, Length(Xml) - Copied + 1);
  Result := Output.Text;
end;

{ Shared formulas }

type
  TSharedFormula = record
    Start, Finish, Row, Column: Integer;
    Tag, Group, Body: string;
    { Holds the formula of the group }
    IsAnchor: Boolean;
  end;
  TSharedFormulas = array of TSharedFormula;

function ReadSharedFormulas(const Xml: string): TSharedFormulas;
var
  At, Start, TagEnd, CellStart, Count, Close: Integer;
  Tag, Address: string;
  Item: TSharedFormula;
begin
  Result := nil;
  Count := 0;
  At := 1;
  while FindTag(Xml, 'f', At, Start, TagEnd) do
  begin
    At := TagEnd;
    Tag := Copy(Xml, Start, TagEnd - Start);
    if TagAttribute(Tag, 't') <> 'shared' then
      Continue;
    Item.Tag := Tag;
    Item.Start := Start;
    Item.Finish := TagEnd;
    Item.Body := '';
    if not TagAttribute(Tag, 'si', Item.Group) then
      Continue;
    if Xml[TagEnd - 2] <> '/' then
    begin
      Close := PosFrom('</f>', Xml, TagEnd);
      if Close = 0 then
        Break;
      Item.Body := Copy(Xml, TagEnd, Close - TagEnd);
      Item.Finish := Close + 4;
      At := Item.Finish;
    end;
    CellStart := Start - 1;
    while (CellStart > 0) and not ((Xml[CellStart] = '<') and (Xml[CellStart + 1] = 'c') and
      (Xml[CellStart + 2] in [' ', #9, #10, #13])) do
      Dec(CellStart);
    if CellStart = 0 then
      Continue;
    Address := TagAttribute(Copy(Xml, CellStart, Start - CellStart), 'r');
    if not ParseCell(Address, Item.Row, Item.Column) then
      Continue;
    Item.IsAnchor := (Item.Body <> '') and (TagAttribute(Tag, 'ref') <> '');
    if Count = Length(Result) then
      SetLength(Result, Count * 2 + 16);
    Result[Count] := Item;
    Inc(Count);
  end;
  SetLength(Result, Count);
end;

{ The tag of a formula that nothing shares }
function PlainFormulaTag(const Tag: string): string;
begin
  Result := DropTagAttribute(DropTagAttribute(DropTagAttribute(Tag, 't'), 'ref'), 'si');
  if (Length(Result) > 2) and (Result[Length(Result) - 1] = '/') then
    Delete(Result, Length(Result) - 1, 1);
end;

{ Puts copies of the formula into the groups that Broken names }
function ExpandGroups(const Xml: string; const Items: TSharedFormulas;
  const Anchors: array of Integer; const Broken, Kept: array of Boolean): string;
var
  Output: TTextOut;
  I, Copied, Anchor: Integer;
  Formula: string;
  Fits: Boolean;
begin
  Output.Init(Length(Xml) + 4096);
  Copied := 1;
  for I := 0 to High(Items) do
  begin
    Anchor := Anchors[I];
    if (Anchor < 0) or not Broken[Anchor] or Kept[I] then
      Continue;
    if I = Anchor then
      Formula := PlainFormulaTag(Items[I].Tag) + Items[I].Body + '</f>'
    else if Items[I].Body = '' then
    begin
      Formula := MoveFormula(DecodeXml(Items[Anchor].Body), Items[I].Row - Items[Anchor].Row,
        Items[I].Column - Items[Anchor].Column, Fits);
      Formula := PlainFormulaTag(Items[I].Tag) + EscapeXml(Formula) + '</f>';
    end
    else
      Continue;
    Output.AddPart(Xml, Copied, Items[I].Start - Copied);
    Output.Add(Formula);
    Copied := Items[I].Finish;
  end;
  if Copied = 1 then
    Exit(Xml);
  Output.AddPart(Xml, Copied, Length(Xml) - Copied + 1);
  Result := Output.Text;
end;

{ For every formula the number of the one that holds its text, or -1 }
procedure GroupFormulas(const Items: TSharedFormulas; out Anchors: TIntegerDynArray);
var
  I, J, Number: Integer;
  ByNumber: TIntegerDynArray;
begin
  SetLength(Anchors, Length(Items));
  SetLength(ByNumber, 0);
  for I := 0 to High(Items) do
  begin
    Number := StrToIntDef(Items[I].Group, -1);
    if Items[I].IsAnchor and (Number >= 0) and (Number < 10000000) then
    begin
      if Number > High(ByNumber) then
      begin
        J := Length(ByNumber);
        SetLength(ByNumber, Number * 2 + 16);
        for J := J to High(ByNumber) do
          ByNumber[J] := -1;
      end;
      ByNumber[Number] := I;
    end;
  end;
  for I := 0 to High(Items) do
  begin
    Number := StrToIntDef(Items[I].Group, -1);
    Anchors[I] := -1;
    if (Number >= 0) and (Number <= High(ByNumber)) then
      Anchors[I] := ByNumber[Number];
    { Another text under the same number belongs to nobody }
    if (Anchors[I] <> I) and (Items[I].Body <> '') then
      Anchors[I] := -1;
  end;
end;

function FreeSharedFormulas(const Xml: string; IsRewritten: TIsRewritten): string;
var
  Items: TSharedFormulas;
  Anchors: TIntegerDynArray;
  Broken, Kept: array of Boolean;
  I: Integer;
  Any: Boolean;
begin
  if Pos('t="shared"', Xml) = 0 then
    Exit(Xml);
  Items := ReadSharedFormulas(Xml);
  GroupFormulas(Items, Anchors);
  SetLength(Broken, Length(Items));
  SetLength(Kept, Length(Items));
  Any := False;
  for I := 0 to High(Items) do
  begin
    Kept[I] := IsRewritten(Items[I].Row, Items[I].Column);
    Broken[I] := (Anchors[I] = I) and Kept[I];
    Any := Any or Broken[I];
  end;
  if not Any then
    Exit(Xml);
  Result := ExpandGroups(Xml, Items, Anchors, Broken, Kept);
end;

{ The groups whose formula would no longer be the same for all cells after the change }
function FreeGroupsThatBreak(const Xml, SheetName: string; const Shift: TLineShift;
  CellsMove: Boolean): string;
var
  Items: TSharedFormulas;
  Anchors: TIntegerDynArray;
  Broken, Kept: array of Boolean;
  Moved: array of TCellAt;
  Shifted: array of string;
  I, A: Integer;
  Any: Boolean;
  Wanted, Got, Formula: string;
begin
  if Pos('t="shared"', Xml) = 0 then
    Exit(Xml);
  Items := ReadSharedFormulas(Xml);
  GroupFormulas(Items, Anchors);
  SetLength(Broken, Length(Items));
  SetLength(Kept, Length(Items));
  SetLength(Moved, Length(Items));
  SetLength(Shifted, Length(Items));
  Any := False;
  for I := 0 to High(Items) do
  begin
    Moved[I].Row := Items[I].Row;
    Moved[I].Column := Items[I].Column;
    if CellsMove then
      if Shift.Axis = saRow then
        Kept[I] := not MovePosition(Moved[I].Row, Shift)
      else
        Kept[I] := not MovePosition(Moved[I].Column, Shift);
    if Anchors[I] = I then
    begin
      Broken[I] := Kept[I];
      Shifted[I] := ShiftFormula(DecodeXml(Items[I].Body), SheetName, Shift, CellsMove);
    end;
  end;
  for I := 0 to High(Items) do
  begin
    A := Anchors[I];
    if A < 0 then
      Continue;
    Any := Any or Broken[A];
    if (A = I) or Broken[A] or Kept[I] then
      Continue;
    Formula := MoveFormula(DecodeXml(Items[A].Body), Items[I].Row - Items[A].Row,
      Items[I].Column - Items[A].Column);
    Wanted := ShiftFormula(Formula, SheetName, Shift, CellsMove);
    Got := MoveFormula(Shifted[A], Moved[I].Row - Moved[A].Row,
      Moved[I].Column - Moved[A].Column);
    if Wanted <> Got then
    begin
      Broken[A] := True;
      Any := True;
    end;
  end;
  if not Any then
    Exit(Xml);
  Result := ExpandGroups(Xml, Items, Anchors, Broken, Kept);
end;

{ Formulas }

{ False when nothing of it is left }
function ShiftReference(var Ref: string; const Shift: TLineShift): Boolean;
var
  Area: TCellArea;
  Moved: string;
begin
  if not ParseArea(Ref, Area) then
    Exit(True);
  Result := MoveArea(Area, Shift);
  if not Result then
    Exit;
  Moved := CellName(Area.Row, Area.Column);
  if Pos(':', Ref) > 0 then
    Moved := Moved + ':' + CellName(Area.LastRow, Area.LastColumn);
  Ref := Moved;
end;

{ The formulas of cells (f) and of rules (formula, formula1, formula2) }
function ShiftFormulas(const Xml, SheetName: string; const Shift: TLineShift;
  OnSheet: Boolean): string;
var
  Output: TTextOut;
  At, Copied, Stop, NameEnd: Integer;
  Name, Tag, NewTag, Body, NewBody, Ref: string;
  TagEnd, Close: Integer;
begin
  Output.Init(Length(Xml) + 4096);
  Copied := 1;
  At := PosFrom('<f', Xml, 1);
  while At > 0 do
  begin
    NameEnd := At + 2;
    while (NameEnd <= Length(Xml)) and (Xml[NameEnd] in ['a'..'z', 'A'..'Z', '0'..'9']) do
      Inc(NameEnd);
    Name := Copy(Xml, At + 1, NameEnd - At - 1);
    if (Name <> 'f') and (Name <> 'formula') and (Name <> 'formula1') and
      (Name <> 'formula2') then
    begin
      At := PosFrom('<f', Xml, NameEnd);
      Continue;
    end;
    if not FindTag(Xml, Name, At, Stop, TagEnd) then
      Break;
    if Xml[TagEnd - 2] = '/' then
    begin
      At := PosFrom('<f', Xml, TagEnd);
      Continue;
    end;
    Close := PosFrom('</' + Name + '>', Xml, TagEnd);
    if Close = 0 then
      Break;
    Tag := Copy(Xml, At, TagEnd - At);
    NewTag := Tag;
    if OnSheet and (Name = 'f') and TagAttribute(Tag, 'ref', Ref) then
      if ShiftReference(Ref, Shift) then
        NewTag := SetTagAttribute(Tag, 'ref', Ref)
      else
        NewTag := PlainFormulaTag(Tag);
    Body := Copy(Xml, TagEnd, Close - TagEnd);
    NewBody := DecodeXml(Body);
    Ref := ShiftFormula(NewBody, SheetName, Shift, OnSheet);
    if Ref = NewBody then
      NewBody := Body
    else
      NewBody := EscapeXml(Ref);
    if (NewTag <> Tag) or (NewBody <> Body) then
    begin
      Output.AddPart(Xml, Copied, At - Copied);
      Output.Add(NewTag);
      Output.Add(NewBody);
      Copied := Close;
    end;
    At := PosFrom('<f', Xml, Close);
  end;
  if Copied = 1 then
    Exit(Xml);
  Output.AddPart(Xml, Copied, Length(Xml) - Copied + 1);
  Result := Output.Text;
end;

function ShiftFormulaElements(const Xml, ElementName, SheetName: string;
  const Shift: TLineShift): string;
var
  Output: TTextOut;
  At, Copied: Integer;
  Element: TElement;
  Body, Moved: string;
begin
  Output.Init(Length(Xml) + 1024);
  Copied := 1;
  At := 1;
  while FindElement(Xml, ElementName, At, Element) do
  begin
    Body := DecodeXml(ElementInner(Xml, Element));
    Moved := ShiftFormula(Body, SheetName, Shift, False);
    if Moved <> Body then
    begin
      Output.AddPart(Xml, Copied, Element.TagEnd - Copied);
      Output.Add(EscapeXml(Moved));
      Copied := Element.CloseStart;
    end;
    At := Element.Finish;
  end;
  if Copied = 1 then
    Exit(Xml);
  Output.AddPart(Xml, Copied, Length(Xml) - Copied + 1);
  Result := Output.Text;
end;

function ShiftOtherSheet(const Xml, SheetName: string; const Shift: TLineShift): string;
var
  At: Integer;
  Element: TElement;
  Tag, Location, Moved: string;
begin
  Result := FreeGroupsThatBreak(Xml, SheetName, Shift, False);
  Result := ShiftFormulas(Result, SheetName, Shift, False);
  At := 1;
  while FindElement(Result, 'hyperlink', At, Element) do
  begin
    At := Element.Finish;
    Tag := ElementTag(Result, Element);
    if not TagAttribute(Tag, 'location', Location) then
      Continue;
    Location := DecodeXml(Location);
    Moved := ShiftFormula(Location, SheetName, Shift, False);
    if Moved <> Location then
    begin
      Tag := SetTagAttribute(Tag, 'location', EscapeXmlAttribute(Moved));
      Result := Splice(Result, Element.Start, Element.TagEnd, Tag);
      At := Element.Start + Length(Tag);
    end;
  end;
end;

{ Rows and columns }

{ The rows with their cells, all of them under their new numbers }
function ShiftRows(const Body: string; const Shift: TLineShift): string;
var
  Output: TTextOut;
  At, CellAt, Row, Column, Moved: Integer;
  RowEl: TElement;
  Start, TagEnd, Copied: Integer;
  Tag: string;
begin
  Output.Init(Length(Body) + 1024);
  Copied := 1;
  At := 1;
  while FindElement(Body, 'row', At, RowEl) do
  begin
    At := RowEl.Finish;
    Tag := ElementTag(Body, RowEl);
    Row := PositiveOf(TagAttribute(Tag, 'r')) - 1;
    if Row < 0 then
      Continue;
    Moved := Row;
    if not MovePosition(Moved, Shift) then
    begin
      Output.AddPart(Body, Copied, RowEl.Start - Copied);
      Copied := RowEl.Finish;
      Continue;
    end;
    if Moved = Row then
      Continue;
    Output.AddPart(Body, Copied, RowEl.Start - Copied);
    Output.Add(SetTagAttribute(Tag, 'r', IntToStr(Moved + 1)));
    Copied := RowEl.TagEnd;
    CellAt := RowEl.TagEnd;
    while (CellAt < RowEl.CloseStart) and FindTag(Body, 'c', CellAt, Start, TagEnd) and
      (Start < RowEl.CloseStart) do
    begin
      Tag := Copy(Body, Start, TagEnd - Start);
      if ParseCell(TagAttribute(Tag, 'r'), Row, Column) then
      begin
        Output.AddPart(Body, Copied, Start - Copied);
        Output.Add(SetTagAttribute(Tag, 'r', CellName(Moved, Column)));
        Copied := TagEnd;
      end;
      CellAt := TagEnd;
    end;
  end;
  if Copied = 1 then
    Exit(Body);
  Output.AddPart(Body, Copied, Length(Body) - Copied + 1);
  Result := Output.Text;
end;

function ShiftCells(const Body: string; const Shift: TLineShift): string;
var
  Output: TTextOut;
  At, CellAt, Row, Column, Moved, Copied: Integer;
  RowEl, CellEl: TElement;
  Tag, Plain: string;
  { A row without a cell that moves and without a formula stays as it is }
  Touched: Boolean;
begin
  Output.Init(Length(Body) + 1024);
  Copied := 1;
  At := 1;
  while FindElement(Body, 'row', At, RowEl) do
  begin
    At := RowEl.Finish;
    Touched := False;
    CellAt := PosFrom('<f', Body, RowEl.TagEnd);
    if (CellAt > 0) and (CellAt < RowEl.CloseStart) then
      Touched := True;
    CellAt := RowEl.TagEnd;
    while not Touched and (CellAt < RowEl.CloseStart) and FindTag(Body, 'c', CellAt,
      CellEl.Start, CellEl.TagEnd) and (CellEl.Start < RowEl.CloseStart) do
    begin
      if ParseCell(TagAttribute(ElementTag(Body, CellEl), 'r'), Row, Column) then
        Touched := Column >= Shift.Index;
      CellAt := CellEl.TagEnd;
    end;
    if not Touched then
      Continue;
    Tag := ElementTag(Body, RowEl);
    Plain := DropTagAttribute(Tag, 'spans');
    if Plain <> Tag then
    begin
      Output.AddPart(Body, Copied, RowEl.Start - Copied);
      Output.Add(Plain);
      Copied := RowEl.TagEnd;
    end;
    CellAt := RowEl.TagEnd;
    while (CellAt < RowEl.CloseStart) and FindElement(Body, 'c', CellAt, CellEl) and
      (CellEl.Start < RowEl.CloseStart) do
    begin
      CellAt := CellEl.Finish;
      Tag := ElementTag(Body, CellEl);
      if not ParseCell(TagAttribute(Tag, 'r'), Row, Column) then
        Continue;
      Moved := Column;
      if not MovePosition(Moved, Shift) then
      begin
        Output.AddPart(Body, Copied, CellEl.Start - Copied);
        Copied := CellEl.Finish;
      end
      else if Moved <> Column then
      begin
        Output.AddPart(Body, Copied, CellEl.Start - Copied);
        Output.Add(SetTagAttribute(Tag, 'r', CellName(Row, Moved)));
        Copied := CellEl.TagEnd;
      end;
    end;
  end;
  if Copied = 1 then
    Exit(Body);
  Output.AddPart(Body, Copied, Length(Body) - Copied + 1);
  Result := Output.Text;
end;

function ShiftColumnTags(const Xml: string; const Shift: TLineShift): string;
var
  At, Start, TagEnd, First, Last: Integer;
  Tag: string;
begin
  Result := Xml;
  At := 1;
  while FindTag(Result, 'col', At, Start, TagEnd) do
  begin
    Tag := Copy(Result, Start, TagEnd - Start);
    First := PositiveOf(TagAttribute(Tag, 'min')) - 1;
    Last := PositiveOf(TagAttribute(Tag, 'max')) - 1;
    At := TagEnd;
    if (First < 0) or (Last < 0) then
      Continue;
    if not MoveSpan(First, Last, Shift) or (First >= MaxSheetColumns) then
      Tag := ''
    else
      Tag := SetTagAttribute(SetTagAttribute(Tag, 'min', IntToStr(First + 1)), 'max',
        IntToStr(Min(Last, MaxSheetColumns - 1) + 1));
    Result := Splice(Result, Start, TagEnd, Tag);
    At := Start + Length(Tag);
  end;
end;

{ How many elements there are, and the count of the list after them }
function Recount(const Xml, ListName, ItemName: string): string;
var
  List: TElement;
  Inner, Tag: string;
  Count, At, Start, TagEnd: Integer;
begin
  Result := Xml;
  if not FindElement(Xml, ListName, 1, List) then
    Exit;
  Inner := ElementInner(Xml, List);
  Count := 0;
  At := 1;
  while FindTag(Inner, ItemName, At, Start, TagEnd) do
  begin
    Inc(Count);
    At := TagEnd;
  end;
  if Count = 0 then
    Exit(Splice(Xml, List.Start, List.Finish, ''));
  Tag := ElementTag(Xml, List);
  if TagAttribute(Tag, 'count') <> '' then
    Result := Splice(Xml, List.Start, List.TagEnd, SetTagAttribute(Tag, 'count',
      IntToStr(Count)));
end;

{ Moves the areas of an attribute. An element that loses all of them goes away. }
function ShiftAreasOf(const Xml, Name, AttributeName: string; const Shift: TLineShift): string;
var
  At, From, I: Integer;
  Element: TElement;
  Tag, List, Moved, Item: string;
begin
  Result := Xml;
  At := 1;
  while FindElement(Result, Name, At, Element) do
  begin
    At := Element.Finish;
    Tag := ElementTag(Result, Element);
    if not TagAttribute(Tag, AttributeName, List) or (List = '') then
      Continue;
    Moved := '';
    From := 1;
    for I := 1 to Length(List) + 1 do
      if (I > Length(List)) or (List[I] = ' ') then
      begin
        Item := Copy(List, From, I - From);
        if (Item <> '') and ShiftReference(Item, Shift) then
        begin
          if Moved <> '' then
            Moved := Moved + ' ';
          Moved := Moved + Item;
        end;
        From := I + 1;
      end;
    if Moved = List then
      Continue;
    if Moved = '' then
    begin
      Result := Splice(Result, Element.Start, Element.Finish, '');
      At := Element.Start;
    end
    else
    begin
      Tag := SetTagAttribute(Tag, AttributeName, Moved);
      Result := Splice(Result, Element.Start, Element.TagEnd, Tag);
      At := At + Length(Moved) - Length(List);
    end;
  end;
end;

{ The numbers of filterColumn count from the first column of the filter }
function ShiftFilterColumns(const Xml: string; OldFirst, NewFirst: Integer;
  const Shift: TLineShift): string;
var
  At, Column: Integer;
  Element: TElement;
  Tag: string;
begin
  Result := Xml;
  if Shift.Axis <> saColumn then
    Exit;
  At := 1;
  while FindElement(Result, 'filterColumn', At, Element) do
  begin
    Tag := ElementTag(Result, Element);
    Column := OldFirst + StrToIntDef(TagAttribute(Tag, 'colId'), 0);
    At := Element.Start;
    if not MovePosition(Column, Shift) then
      Result := Splice(Result, Element.Start, Element.Finish, '')
    else
    begin
      Tag := SetTagAttribute(Tag, 'colId', IntToStr(Column - NewFirst));
      Result := Splice(Result, Element.Start, Element.TagEnd, Tag);
      Inc(At, Length(Tag));
    end;
  end;
end;

function DropEmptySortState(const Xml: string): string;
var
  Element: TElement;
begin
  Result := Xml;
  if FindElement(Xml, 'sortState', 1, Element) and not Element.Empty and
    (Trim(ElementInner(Xml, Element)) = '') then
    Result := Splice(Xml, Element.Start, Element.Finish, '');
end;

function ShiftAutoFilter(const Xml: string; const Shift: TLineShift): string;
var
  Element: TElement;
  Text, Ref, Tag: string;
  Before, After: TCellArea;
begin
  Result := Xml;
  if not FindElement(Xml, 'autoFilter', 1, Element) then
    Exit;
  Text := ElementText(Xml, Element);
  Tag := ElementTag(Xml, Element);
  if not TagAttribute(Tag, 'ref', Ref) or not ParseArea(Ref, Before) or
    not ShiftReference(Ref, Shift) or not ParseArea(Ref, After) then
    Exit;
  Text := SetTagAttribute(Tag, 'ref', Ref) + Copy(Text, Length(Tag) + 1, MaxInt);
  if not Element.Empty then
  begin
    Text := ShiftFilterColumns(Text, Before.Column, After.Column, Shift);
    Text := ShiftAreasOf(Text, 'sortCondition', 'ref', Shift);
    Text := DropEmptySortState(ShiftAreasOf(Text, 'sortState', 'ref', Shift));
  end;
  Result := Splice(Xml, Element.Start, Element.Finish, Text);
end;

{ What stands before and behind the rows }
function ShiftSurroundings(const Xml, SheetName: string; const Shift: TLineShift): string;
var
  Start, TagEnd: Integer;
  Tag, Ref: string;
begin
  Result := ShiftFormulas(Xml, SheetName, Shift, True);
  Result := ShiftAreasOf(Result, 'mergeCell', 'ref', Shift);
  Result := Recount(Result, 'mergeCells', 'mergeCell');
  if FindTag(Result, 'dimension', 1, Start, TagEnd) then
  begin
    Tag := Copy(Result, Start, TagEnd - Start);
    if TagAttribute(Tag, 'ref', Ref) and ShiftReference(Ref, Shift) then
      Result := Splice(Result, Start, TagEnd, SetTagAttribute(Tag, 'ref', Ref));
  end;
  Result := ShiftAutoFilter(Result, Shift);
  Result := ShiftAreasOf(Result, 'hyperlink', 'ref', Shift);
  Result := ShiftAreasOf(Result, 'dataValidation', 'sqref', Shift);
  Result := ShiftAreasOf(Result, 'conditionalFormatting', 'sqref', Shift);
  Result := Recount(Result, 'dataValidations', 'dataValidation');
end;

function ApplyShift(const Xml, SheetName: string; const Shift: TLineShift): string;
var
  DataStart, DataEnd: Integer;
  Head, Body, Tail, Objects: string;
  Element: TElement;
begin
  Result := FreeGroupsThatBreak(Xml, SheetName, Shift, True);
  FindRows(Result, DataStart, DataEnd);
  Head := Copy(Result, 1, DataStart - 1);
  Body := Copy(Result, DataStart, DataEnd - DataStart);
  Tail := Copy(Result, DataEnd, MaxInt);
  if Shift.Axis = saRow then
    Body := ShiftRows(Body, Shift)
  else
  begin
    Body := ShiftCells(Body, Shift);
    Head := ShiftColumnTags(Head, Shift);
  end;
  Body := ShiftFormulas(Body, SheetName, Shift, True);
  Tail := ShiftSurroundings(Tail, SheetName, Shift);
  if FindElement(Tail, 'oleObjects', 1, Element) then
  begin
    Objects := ShiftAnchors(ElementText(Tail, Element), Shift);
    Tail := Splice(Tail, Element.Start, Element.Finish, Objects);
  end;
  Result := ShiftSurroundings(Head, SheetName, Shift) + Body + Tail;
end;

{ Merged cells }

function ApplyMerge(const Xml: string; const Area: TCellArea; Merge: Boolean): string;
var
  At, Start, TagEnd: Integer;
  Ref, Item, Section: string;
  Element: TElement;
begin
  Result := Xml;
  Ref := CellName(Area.Row, Area.Column) + ':' + CellName(Area.LastRow, Area.LastColumn);
  if not Merge then
  begin
    At := 1;
    while FindElement(Result, 'mergeCell', At, Element) do
    begin
      At := Element.Finish;
      if TagAttribute(ElementTag(Result, Element), 'ref') = Ref then
      begin
        Result := Splice(Result, Element.Start, Element.Finish, '');
        Break;
      end;
    end;
    Exit(Recount(Result, 'mergeCells', 'mergeCell'));
  end;
  Item := '<mergeCell ref="' + Ref + '"/>';
  At := PosFrom('</mergeCells>', Xml, 1);
  if At > 0 then
    Exit(Recount(Splice(Xml, At, At, Item), 'mergeCells', 'mergeCell'));
  { The order of the elements is fixed: rows, protection, the filter, then merged cells }
  Section := '<mergeCells count="1">' + Item + '</mergeCells>';
  if FindElement(Xml, 'autoFilter', 1, Element) then
    At := Element.Finish
  else
  begin
    if not FindTag(Xml, 'sheetData', 1, Start, TagEnd) then
      raise ESheetStructure.Create('Worksheet has no sheetData element.');
    At := TagEnd;
    if Xml[TagEnd - 2] <> '/' then
      At := LastPos('</sheetData>', Xml) + Length('</sheetData>');
    if FindElement(Xml, 'sheetProtection', At, Element) then
      At := Element.Finish;
    if FindElement(Xml, 'protectedRanges', At, Element) then
      At := Element.Finish;
  end;
  Result := Splice(Xml, At, At, Section);
end;

{ Sizes, and hidden lines }

function SizeText(Size: Double): string;
begin
  Result := DoubleToJsonText(Floor(Size * 100 + 0.5) / 100);
end;

function PatchRowTag(const Tag: string; const Op: TStructureOp): string;
var
  Added: string;
begin
  if Op.Kind = stSize then
  begin
    Result := DropTagAttribute(DropTagAttribute(Tag, 'ht'), 'customHeight');
    Added := '';
    if Op.Size >= 0 then
      Added := ' ht="' + SizeText(Op.Size) + '" customHeight="1"';
  end
  else
  begin
    Result := DropTagAttribute(Tag, 'hidden');
    Added := '';
    if Op.Hidden then
      Added := ' hidden="1"';
  end;
  if Added = '' then
    Exit;
  if Result[Length(Result) - 1] = '/' then
    Insert(Added, Result, Length(Result) - 1)
  else
    Insert(Added, Result, Length(Result));
end;

function OpSets(const Op: TStructureOp): Boolean;
begin
  Result := ((Op.Kind = stSize) and (Op.Size >= 0)) or ((Op.Kind = stHidden) and Op.Hidden);
end;

function PatchRows(const Xml: string; const Op: TStructureOp): string;
var
  Output: TTextOut;
  DataStart, DataEnd, At, Copied, Start, TagEnd, Row, Next: Integer;
  Tag: string;

  { Rows that the file does not have yet, up to this one }
  procedure AddMissing(Stop: Integer);
  begin
    if not OpSets(Op) then
      Exit;
    while (Next < Stop) and (Next <= Op.Last) do
    begin
      Output.Add(PatchRowTag('<row r="' + IntToStr(Next + 1) + '"/>', Op));
      Inc(Next);
    end;
  end;

begin
  FindRows(Xml, DataStart, DataEnd);
  Output.Init(Length(Xml) + 1024);
  Next := Op.First;
  if Xml[DataStart - 2] = '/' then
  begin
    if not OpSets(Op) then
      Exit(Xml);
    Output.AddPart(Xml, 1, DataStart - 3);
    Output.Add('>');
    AddMissing(MaxInt);
    Output.Add('</sheetData>');
    Output.AddPart(Xml, DataStart, Length(Xml) - DataStart + 1);
    Exit(Output.Text);
  end;
  Copied := 1;
  At := DataStart;
  while (At < DataEnd) and FindTag(Xml, 'row', At, Start, TagEnd) and (Start < DataEnd) do
  begin
    At := TagEnd;
    Tag := Copy(Xml, Start, TagEnd - Start);
    Row := PositiveOf(TagAttribute(Tag, 'r')) - 1;
    if Row < Op.First then
      Continue;
    Output.AddPart(Xml, Copied, Start - Copied);
    Copied := Start;
    AddMissing(Row);
    if Row > Op.Last then
      Break;
    Output.Add(PatchRowTag(Tag, Op));
    Copied := TagEnd;
    Next := Row + 1;
  end;
  if Next <= Op.Last then
  begin
    { Behind the last row of the file }
    if (Copied < DataEnd) and not (FindTag(Xml, 'row', Copied, Start, TagEnd) and
      (Start = Copied)) then
    begin
      Output.AddPart(Xml, Copied, DataEnd - Copied);
      Copied := DataEnd;
    end;
    AddMissing(MaxInt);
  end;
  Output.AddPart(Xml, Copied, Length(Xml) - Copied + 1);
  Result := Output.Text;
end;

type
  TColumnTag = record
    First, Last: Integer;
    { The attributes without min and max, each with a blank in front }
    Rest: string;
  end;
  TColumnTags = array of TColumnTag;

function PatchColumnRest(const Rest: string; const Op: TStructureOp): string;
begin
  if Op.Kind = stSize then
  begin
    Result := DropTagAttribute(DropTagAttribute(DropTagAttribute(Rest, 'width'),
      'customWidth'), 'bestFit');
    if Op.Size >= 0 then
      Result := Result + ' width="' + DoubleToJsonText(Op.Size) + '" customWidth="1"';
  end
  else
  begin
    Result := DropTagAttribute(Rest, 'hidden');
    if Op.Hidden then
      Result := Result + ' hidden="1"';
  end;
end;

function PatchColumns(const Xml: string; const Op: TStructureOp): string;
var
  List: TElement;
  HasList: Boolean;
  Tags: TColumnTags;
  At, Start, TagEnd, I, J, Cursor: Integer;
  Tag, Text, Inner: string;
  Item: TColumnTag;

  procedure Add(First, Last: Integer; const Rest: string);
  begin
    if (Trim(Rest) = '') or (First > Last) then
      Exit;
    SetLength(Tags, Length(Tags) + 1);
    Tags[High(Tags)].First := First;
    Tags[High(Tags)].Last := Last;
    Tags[High(Tags)].Rest := Rest;
  end;

begin
  Tags := nil;
  Cursor := Op.First;
  HasList := FindElement(Xml, 'cols', 1, List);
  if HasList then
  begin
    Inner := ElementInner(Xml, List);
    At := 1;
    while FindTag(Inner, 'col', At, Start, TagEnd) do
    begin
      At := TagEnd;
      Tag := Copy(Inner, Start, TagEnd - Start);
      Item.First := PositiveOf(TagAttribute(Tag, 'min')) - 1;
      Item.Last := PositiveOf(TagAttribute(Tag, 'max')) - 1;
      if (Item.First < 0) or (Item.Last < 0) then
        Continue;
      Item.Rest := DropTagAttribute(DropTagAttribute(Tag, 'min'), 'max');
      Item.Rest := TrimRight(Copy(Item.Rest, 5, Length(Item.Rest) - 6));
      if (Item.Last < Op.First) or (Item.First > Op.Last) then
      begin
        Add(Item.First, Item.Last, Item.Rest);
        Continue;
      end;
      Add(Item.First, Op.First - 1, Item.Rest);
      if OpSets(Op) then
        Add(Cursor, Item.First - 1, PatchColumnRest('', Op));
      Add(Max(Item.First, Op.First), Min(Item.Last, Op.Last), PatchColumnRest(Item.Rest, Op));
      Add(Op.Last + 1, Item.Last, Item.Rest);
      Cursor := Max(Cursor, Item.Last + 1);
    end;
  end;
  if OpSets(Op) then
    Add(Cursor, Op.Last, PatchColumnRest('', Op));
  for I := 1 to High(Tags) do
  begin
    Item := Tags[I];
    J := I;
    while (J > 0) and (Tags[J - 1].First > Item.First) do
    begin
      Tags[J] := Tags[J - 1];
      Dec(J);
    end;
    Tags[J] := Item;
  end;
  Text := '';
  for I := 0 to High(Tags) do
    Text := Text + '<col min="' + IntToStr(Tags[I].First + 1) + '" max="' +
      IntToStr(Tags[I].Last + 1) + '"' + Tags[I].Rest + '/>';
  if Text <> '' then
    Text := '<cols>' + Text + '</cols>';
  if HasList then
    Exit(Splice(Xml, List.Start, List.Finish, Text));
  if not FindTag(Xml, 'sheetData', 1, Start, TagEnd) then
    raise ESheetStructure.Create('Worksheet has no sheetData element.');
  Result := Splice(Xml, Start, Start, Text);
end;

function ApplyStructure(const Xml, SheetName: string; const Op: TStructureOp): string;
begin
  Result := WithAddresses(Xml);
  case Op.Kind of
    stShift:
      Result := ApplyShift(Result, SheetName, Op.Shift);
    stMerge, stUnmerge:
      Result := ApplyMerge(Result, Op.Area, Op.Kind = stMerge);
  else
    if Op.Axis = saRow then
      Result := PatchRows(Result, Op)
    else
      Result := PatchColumns(Result, Op);
  end;
end;

function WithoutSingleMerges(const Xml: string): string;
var
  At: Integer;
  Element: TElement;
  Area: TCellArea;
begin
  Result := Xml;
  At := 1;
  while FindElement(Result, 'mergeCell', At, Element) do
  begin
    At := Element.Finish;
    if ParseArea(TagAttribute(ElementTag(Result, Element), 'ref'), Area) and Area.IsCell then
    begin
      At := Element.Start;
      Result := Splice(Result, At, Element.Finish, '');
    end;
  end;
  if Result <> Xml then
    Result := Recount(Result, 'mergeCells', 'mergeCell');
end;

{ Parts beside the sheet }

function ShiftAnchors(const Xml: string; const Shift: TLineShift): string;
var
  Reader: TTagReader;
  Output: TTextOut;
  Copied, Position, Last: Integer;
  Inside, Clamped: Boolean;
  LineName: string;
begin
  Reader.Init(Xml);
  Output.Init(Length(Xml) + 256);
  Copied := 1;
  Inside := False;
  Clamped := False;
  LineName := 'col';
  if Shift.Axis = saRow then
    LineName := 'row';
  while Reader.Next do
  begin
    if (Reader.Name = 'from') or (Reader.Name = 'to') then
    begin
      Inside := Reader.Kind = tkOpen;
      Clamped := False;
      Continue;
    end;
    if not Inside or (Reader.Kind <> tkOpen) then
      Continue;
    if Reader.Name = LineName then
    begin
      Position := StrToIntDef(Trim(Reader.Text), -1);
      if Position < 0 then
        Continue;
      Last := Position;
      Clamped := not MovePosition(Position, Shift);
      if Clamped then
        Position := Shift.Index;
      if Position <> Last then
      begin
        Output.AddPart(Xml, Copied, Reader.Finish - Copied);
        Output.Add(IntToStr(Position));
        Copied := PosFrom('<', Xml, Reader.Finish);
      end;
    end
    else if Clamped and (Reader.Name = LineName + 'Off') then
    begin
      Output.AddPart(Xml, Copied, Reader.Finish - Copied);
      Output.Add('0');
      Copied := PosFrom('<', Xml, Reader.Finish);
    end;
  end;
  if Copied = 1 then
    Exit(Xml);
  Output.AddPart(Xml, Copied, Length(Xml) - Copied + 1);
  Result := Output.Text;
end;

function ShiftComments(const Xml, ElementName: string; const Shift: TLineShift): string;
begin
  Result := ShiftAreasOf(Xml, ElementName, 'ref', Shift);
end;

function ShiftVml(const Xml: string; const Shift: TLineShift): string;
var
  At, From, I, Position, Count, Comma: Integer;
  Shape, Box: TElement;
  Text, List, Tag, LineName: string;
  Numbers: array[0..7] of Integer;
  IsNote, Gone: Boolean;
begin
  Result := Xml;
  At := 1;
  LineName := 'x:Column';
  if Shift.Axis = saRow then
    LineName := 'x:Row';
  while FindElement(Result, 'v:shape', At, Shape) do
  begin
    At := Shape.Finish;
    Text := ElementText(Result, Shape);
    if not FindElement(Text, 'x:ClientData', 1, Box) then
      Continue;
    Tag := TagAttribute(ElementTag(Text, Box), 'ObjectType');
    IsNote := Tag = 'Note';
    if not IsNote and (Tag <> 'Pict') then
      Continue;
    Gone := False;
    if IsNote and FindElement(Text, LineName, 1, Box) then
    begin
      Position := StrToIntDef(Trim(ElementInner(Text, Box)), 0);
      if MovePosition(Position, Shift) then
        Text := Splice(Text, Box.TagEnd, Box.CloseStart, IntToStr(Position))
      else
        Gone := True;
    end;
    if Gone then
    begin
      Result := Splice(Result, Shape.Start, Shape.Finish, '');
      At := Shape.Start;
      Continue;
    end;
    { Column, offset, row, offset, and the same for the other corner }
    if FindElement(Text, 'x:Anchor', 1, Box) then
    begin
      List := ElementInner(Text, Box) + ',';
      Count := 0;
      From := 1;
      for Comma := 1 to Length(List) do
        if List[Comma] = ',' then
        begin
          if Count < 8 then
            Numbers[Count] := StrToIntDef(Trim(Copy(List, From, Comma - From)), -1);
          Inc(Count);
          From := Comma + 1;
        end;
      if Count = 8 then
      begin
        I := 0;
        if Shift.Axis = saRow then
          I := 2;
        while I < 8 do
        begin
          if not MovePosition(Numbers[I], Shift) then
          begin
            Numbers[I] := Shift.Index;
            Numbers[I + 1] := 0;
          end;
          Inc(I, 4);
        end;
        List := IntToStr(Numbers[0]);
        for I := 1 to 7 do
          List := List + ', ' + IntToStr(Numbers[I]);
        Text := Splice(Text, Box.TagEnd, Box.CloseStart, List);
      end;
    end;
    Result := Splice(Result, Shape.Start, Shape.Finish, Text);
    At := Shape.Start + Length(Text);
  end;
end;

{ Tables }

function TableArea(const Xml: string; out Area: TCellArea; out Name: string;
  out HeaderRows, TotalsRows: Integer): Boolean;
var
  Start, TagEnd: Integer;
  Tag: string;
begin
  Name := '';
  HeaderRows := 1;
  TotalsRows := 0;
  Area := CellArea(0, 0, 0, 0);
  Result := FindTag(Xml, 'table', 1, Start, TagEnd);
  if not Result then
    Exit;
  Tag := Copy(Xml, Start, TagEnd - Start);
  Result := ParseArea(TagAttribute(Tag, 'ref'), Area);
  Name := DecodeXml(TagAttribute(Tag, 'displayName'));
  if Name = '' then
    Name := DecodeXml(TagAttribute(Tag, 'name'));
  HeaderRows := StrToIntDef(TagAttribute(Tag, 'headerRowCount'), 1);
  TotalsRows := StrToIntDef(TagAttribute(Tag, 'totalsRowCount'), 0);
end;

type
  TTableColumn = record
    Start, Finish, Id: Integer;
    Name: string;
  end;
  TTableColumns = array of TTableColumn;

function ReadTableColumns(const Xml: string): TTableColumns;
var
  At: Integer;
  Element: TElement;
  Tag: string;
begin
  Result := nil;
  At := 1;
  while FindElement(Xml, 'tableColumn', At, Element) do
  begin
    SetLength(Result, Length(Result) + 1);
    Tag := ElementTag(Xml, Element);
    Result[High(Result)].Start := Element.Start;
    Result[High(Result)].Finish := Element.Finish;
    Result[High(Result)].Id := StrToIntDef(TagAttribute(Tag, 'id'), 0);
    Result[High(Result)].Name := DecodeXml(TagAttribute(Tag, 'name'));
    At := Element.Finish;
  end;
end;

procedure RefuseRows(const Area: TCellArea; const Name: string; HeaderRows, TotalsRows: Integer;
  const Shift: TLineShift);
var
  LastGone, First, Last: Integer;
begin
  if Shift.Count > 0 then
    Exit;
  LastGone := Shift.Index - Shift.Count - 1;
  if (Area.Row > LastGone) or (Area.LastRow < Shift.Index) then
    Exit;
  if (HeaderRows > 0) and (Shift.Index <= Area.Row + HeaderRows - 1) then
    raise ESheetStructure.CreateFmt('표 "%s"의 머리글 행은 지울 수 없습니다.', [Name]);
  if (TotalsRows > 0) and (LastGone >= Area.LastRow - TotalsRows + 1) then
    raise ESheetStructure.CreateFmt('표 "%s"의 요약 행은 지울 수 없습니다.', [Name]);
  First := Area.Row;
  Last := Area.LastRow;
  if not MoveSpan(First, Last, Shift) or (Last - First + 1 - HeaderRows - TotalsRows < 1) then
    raise ESheetStructure.CreateFmt('표 "%s"의 데이터 행을 모두 지울 수는 없습니다.', [Name]);
end;

function ShiftTable(const Xml: string; const Shift: TLineShift;
  out Added: TAddedTableColumns): string;
var
  Area, After: TCellArea;
  Name, Text, Candidate: string;
  HeaderRows, TotalsRows, First, Last, I, J, Id, Seed: Integer;
  Columns: TTableColumns;
  Taken: Boolean;
begin
  Added := nil;
  Result := Xml;
  if not TableArea(Xml, Area, Name, HeaderRows, TotalsRows) then
    raise ESheetStructure.Create('표의 범위를 읽을 수 없습니다.');
  After := Area;
  if Shift.Axis = saRow then
    RefuseRows(Area, Name, HeaderRows, TotalsRows, Shift)
  else if (Shift.Count > 0) and (Shift.Index > Area.Column) and
    (Shift.Index <= Area.LastColumn) or (Shift.Count < 0) and (Shift.Index <= Area.LastColumn)
    and (Shift.Index - Shift.Count > Area.Column) then
  begin
    Columns := ReadTableColumns(Xml);
    if Length(Columns) <> Area.LastColumn - Area.Column + 1 then
      raise ESheetStructure.CreateFmt('표 "%s"의 열 목록이 범위와 맞지 않습니다.', [Name]);
    if not MoveArea(After, Shift) then
      raise ESheetStructure.CreateFmt('표 "%s"의 열을 모두 지울 수는 없습니다.', [Name]);
    if Shift.Count > 0 then
    begin
      Id := 0;
      for I := 0 to High(Columns) do
        Id := Max(Id, Columns[I].Id);
      Seed := 1;
      Text := '';
      SetLength(Added, Shift.Count);
      for I := 0 to Shift.Count - 1 do
      begin
        repeat
          Candidate := 'Column' + IntToStr(Seed);
          Taken := False;
          for J := 0 to High(Columns) do
            Taken := Taken or SameText(Columns[J].Name, Candidate);
          Inc(Seed);
        until not Taken;
        Inc(Id);
        Text := Text + '<tableColumn id="' + IntToStr(Id) + '" name="' + Candidate + '"/>';
        Added[I].HeaderRow := -1;
        if HeaderRows > 0 then
          Added[I].HeaderRow := Area.Row;
        Added[I].Column := Shift.Index + I;
        Added[I].Name := Candidate;
      end;
      First := Columns[Shift.Index - Area.Column].Start;
      Result := Splice(Result, First, First, Text);
    end
    else
    begin
      First := Max(Shift.Index, Area.Column) - Area.Column;
      Last := Min(Shift.Index - Shift.Count - 1, Area.LastColumn) - Area.Column;
      Result := Splice(Result, Columns[First].Start, Columns[Last].Finish, '');
    end;
    Result := Recount(Result, 'tableColumns', 'tableColumn');
    Result := ShiftFilterColumns(Result, Area.Column, After.Column, Shift);
  end;
  Result := ShiftAreasOf(Result, 'table', 'ref', Shift);
  Result := ShiftAreasOf(Result, 'autoFilter', 'ref', Shift);
  Result := ShiftAreasOf(Result, 'sortState', 'ref', Shift);
  Result := DropEmptySortState(ShiftAreasOf(Result, 'sortCondition', 'ref', Shift));
end;

{ New names of sheets }

function RenameSheetInElements(const Xml, ElementName, OldName, NewName: string): string;
var
  Output: TTextOut;
  At, Copied: Integer;
  Element: TElement;
  Body, Renamed: string;
begin
  Output.Init(Length(Xml) + 1024);
  Copied := 1;
  At := 1;
  while FindElement(Xml, ElementName, At, Element) do
  begin
    At := Element.Finish;
    if Element.Empty then
      Continue;
    Body := DecodeXml(ElementInner(Xml, Element));
    if Pos('!', Body) = 0 then
      Continue;
    Renamed := RenameSheetInFormula(Body, OldName, NewName);
    if Renamed <> Body then
    begin
      Output.AddPart(Xml, Copied, Element.TagEnd - Copied);
      Output.Add(EscapeXml(Renamed));
      Copied := Element.CloseStart;
    end;
  end;
  if Copied = 1 then
    Exit(Xml);
  Output.AddPart(Xml, Copied, Length(Xml) - Copied + 1);
  Result := Output.Text;
end;

function RenameSheetInWorksheet(const Xml, OldName, NewName: string): string;
var
  At, Mark: Integer;
  Element: TElement;
  Tag, Location: string;
begin
  Result := Xml;
  if Pos('!', Xml) = 0 then
    Exit;
  Result := RenameSheetInElements(Result, 'f', OldName, NewName);
  Result := RenameSheetInElements(Result, 'formula', OldName, NewName);
  Result := RenameSheetInElements(Result, 'formula1', OldName, NewName);
  Result := RenameSheetInElements(Result, 'formula2', OldName, NewName);
  At := 1;
  while FindElement(Result, 'hyperlink', At, Element) do
  begin
    At := Element.Finish;
    Tag := ElementTag(Result, Element);
    if not TagAttribute(Tag, 'location', Location) then
      Continue;
    Location := DecodeXml(Location);
    Mark := LastPos('!', Location);
    if (Mark < 2) or not SameSheetName(UnquoteSheet(Copy(Location, 1, Mark - 1)), OldName) then
      Continue;
    Location := SheetQualifier(NewName) + Copy(Location, Mark, MaxInt);
    Tag := SetTagAttribute(Tag, 'location', EscapeXmlAttribute(Location));
    Result := Splice(Result, Element.Start, Element.TagEnd, Tag);
    At := Element.Start + Length(Tag);
  end;
end;

end.
