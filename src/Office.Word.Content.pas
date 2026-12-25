{ What is inside of one paragraph of a Word document: its text, and the runs that every part of it
  comes from. From scan.ts, parse.ts, parse-fields.ts, parse-vml.ts and
  parse-drawing-geometry.ts of packages/docx-engine. }
unit Office.Word.Content;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Contnrs, Office.Drawio.Xml, Office.Word.Types;

type
  TWordPieceKind = (wkText, wkTab, wkBreak, wkPageBreak, wkColumnBreak,
    { A letter that is written by its number in a font. Show is a sign that looks like it. }
    wkSymbol,
    wkDrawing,
    { The number of a note, in the text or before the note itself }
    wkNote,
    { A number that changes with the page. Show is what the file has. }
    wkField,
    { A check box of a form. Show is the box. }
    wkCheck,
    wkFormula,
    { Something that is kept and shown as a word in a frame }
    wkOther);
  TWordChange = (wcgNone, wcgInserted, wcgDeleted);
  TWordNodePath = array of TXmlNode;

  { One element of a run, or a formula }
  TWordAtom = record
    Item, Run: TXmlNode;
    { From the element right below the paragraph to the one around the item }
    Path: TWordNodePath;
    { Whether the element is some text, or steers a field }
    IsField: Boolean;
  end;

  TWordPiece = record
    Kind: TWordPieceKind;
    { Bytes of the text of the paragraph, counted from 0 }
    Start, Count: Integer;
    FirstAtom, LastAtom: Integer;
    Run: TXmlNode;
    { The element of the link that the piece is in, or nil }
    Link: TXmlNode;
    Change: TWordChange;
    { The w:ins or w:del }
    ChangeNode: TXmlNode;
    { The field whose result this is, or -1 }
    Field: Integer;
    Show, Font: string;
  end;

  TWordField = record
    Code: string;
    FirstAtom, LastAtom: Integer;
    { Both ends are in this paragraph. }
    Whole: Boolean;
  end;

  { It belongs to the w:p, and is only read. }
  TWordContent = class
  private
    FAtoms: array of TWordAtom;
    FAtomCount: Integer;
    procedure Gather(Node: TXmlNode; const Path: TWordNodePath);
    procedure AddPiece(Kind: TWordPieceKind; const Letters: string; First, Last: Integer);
    procedure MakePieces;
    function GetAtom(Index: Integer): TWordAtom;
  public
    Node, PPr: TXmlNode;
    { Everything that is no letter is one ObjectSign. Tabs are #9, line breaks #10, breaks of
      columns #11 and of pages #12. }
    Text: string;
    Pieces: array of TWordPiece;
    Fields: array of TWordField;
    { What a layout keeps with the paragraph }
    Layout: TObject;
    constructor Create(ANode: TXmlNode);
    destructor Destroy; override;
    { The piece that has the byte before this place, and when there is none the one behind it.
      -1 for an empty paragraph. }
    function PieceBefore(Offset: Integer): Integer;
    { The piece that has the byte behind this place, or -1 at the end }
    function PieceBehind(Offset: Integer): Integer;
    property Atoms[Index: Integer]: TWordAtom read GetAtom;
    property AtomCount: Integer read FAtomCount;
  end;

  TWordWrap = (wwNone, wwSquare, wwTopBottom);

  { One picture or shape of a drawing. Lengths are in points, from the corner of the drawing. }
  TWordShape = class
  public
    X, Y, Width, Height: Double;
    { The relation of the picture, or empty }
    Picture: string;
    { Parts of the picture that are cut off, from 0 to 1 }
    CropLeft, CropTop, CropRight, CropBottom: Double;
    { "rect", "ellipse", "line", "roundRect" and so on }
    Geometry: string;
    { The elements that have the colors, or nil. FillText and LineText are for the older kind. }
    Fill, Line: TXmlNode;
    FillText, LineText: string;
    { 0 for no line }
    LineWidth: Double;
    { The w:txbxContent, or nil }
    Box: TXmlNode;
    InsetLeft, InsetTop, InsetRight, InsetBottom: Double;
    { "t", "ctr" or "b" }
    Anchor: string;
  end;

  TWordDrawing = class
  private
    FShapes: TObjectList;
    function GetCount: Integer;
    function GetShape(Index: Integer): TWordShape;
    procedure ReadDrawing(Node: TXmlNode);
    procedure ReadVml(Node: TXmlNode);
    procedure ReadGraphic(Node: TXmlNode; X, Y, ScaleX, ScaleY: Double; Depth: Integer);
  public
    Width, Height: Double;
    { It stands in the line like a letter. }
    Inline: Boolean;
    { "page", "margin", "column", "paragraph" and so on }
    FromX, FromY: string;
    { "left", "center" and so on, or empty when there is a distance }
    AlignX, AlignY: string;
    X, Y: Double;
    Wrap: TWordWrap;
    Behind: Boolean;
    MarginTop, MarginBottom, MarginLeft, MarginRight: Double;
    { A chart or something else that is not drawn }
    What: string;
    { Where its sign is in the text of the paragraph }
    Start: Integer;
    { Item is a w:drawing, w:pict, w:object or mc:AlternateContent. }
    constructor Create(Item: TXmlNode);
    destructor Destroy; override;
    property Count: Integer read GetCount;
    property Shapes[Index: Integer]: TWordShape read GetShape; default;
  end;

{ The content of a w:p, which is read once }
function ContentOf(Para: TXmlNode): TWordContent;
{ After the paragraph was changed }
procedure ForgetContent(Para: TXmlNode);
{ The text of a w:t, as Word shows it }
function ItemText(Item: TXmlNode): string;
{ The name of the field: "PAGE" for " PAGE  \* MERGEFORMAT " }
function FieldName(const Code: string): string;
{ The address and the place in the document of a HYPERLINK }
procedure ReadLinkField(const Code: string; out Address, Place: string);
{ A formula in one line }
function FormulaText(Node: TXmlNode): string;

implementation

uses
  Math, Office.Word.Symbols;

const
  PointsPerEmu = 1 / 12700;

function ContentOf(Para: TXmlNode): TWordContent;
begin
  if Para.Extra = nil then
    Para.Extra := TWordContent.Create(Para);
  Result := Para.Extra as TWordContent;
end;

procedure ForgetContent(Para: TXmlNode);
begin
  FreeAndNil(Para.Extra);
end;

function ItemText(Item: TXmlNode): string;
var
  Child: TXmlNode;
  I: Integer;
begin
  Result := '';
  for Child in Item.Items do
    if Child.Kind = xnText then
      Result := Result + DecodeXmlText(Child.Raw)
    else if (Child.Kind = xnMarkup) and (Copy(Child.Raw, 1, 9) = '<![CDATA[') then
      Result := Result + Copy(Child.Raw, 10, Length(Child.Raw) - 12);
  for I := 1 to Length(Result) do
    if Result[I] < ' ' then
      Result[I] := ' ';
  if (Result <> '') and ((Result[1] = ' ') or (Result[Length(Result)] = ' ')) and
    (Item.Attribute('xml:space') <> 'preserve') then
    Result := Trim(Result);
end;

function FieldName(const Code: string): string;
begin
  Result := TrimLeft(Code);
  if Pos(' ', Result) > 0 then
    Result := Copy(Result, 1, Pos(' ', Result) - 1);
  if Pos('\', Result) > 0 then
    Result := Copy(Result, 1, Pos('\', Result) - 1);
  Result := UpperCase(Result);
end;

procedure ReadLinkField(const Code: string; out Address, Place: string);
var
  At: Integer;
  Next: string;
  IsPlace: Boolean;

  function Word: string;
  var
    Ends: Integer;
  begin
    while (At <= Length(Code)) and (Code[At] = ' ') do
      Inc(At);
    if At > Length(Code) then
      Exit('');
    if Code[At] = '"' then
    begin
      Ends := At + 1;
      while (Ends <= Length(Code)) and (Code[Ends] <> '"') do
        Inc(Ends);
      Result := '"' + Copy(Code, At + 1, Ends - At - 1);
      At := Ends + 1;
    end
    else
    begin
      Ends := At;
      while (Ends <= Length(Code)) and (Code[Ends] <> ' ') do
        Inc(Ends);
      Result := Copy(Code, At, Ends - At);
      At := Ends;
    end;
  end;

begin
  Address := '';
  Place := '';
  At := 1;
  Word;
  IsPlace := False;
  repeat
    Next := Word;
    if Next = '' then Exit;
    if Next[1] = '"' then
      Delete(Next, 1, 1)
    else if Next[1] = '\' then
    begin
      IsPlace := SameText(Next, '\l');
      { What a tooltip says is no address. }
      if SameText(Next, '\o') or SameText(Next, '\t') then
        Word;
      Continue;
    end;
    if IsPlace then
      Place := Next
    else if Address = '' then
      Address := Next;
    IsPlace := False;
  until False;
end;

{ The sign of a sum or an integral }
function BigSign(Node: TXmlNode): string;
var
  Pr: TXmlNode;
begin
  Result := '∫';
  Pr := Node.Child('m:naryPr');
  if (ChildOf(Pr, 'm:chr') <> nil) and Pr.Child('m:chr').Has('m:val') then
    Result := Pr.Child('m:chr').Attribute('m:val');
end;

function FormulaText(Node: TXmlNode): string;

  function Inside(Node: TXmlNode): string;
  var
    Item: TXmlNode;
  begin
    Result := '';
    if Node <> nil then
      for Item in Node.Items do
        Result := Result + FormulaText(Item);
  end;

  { More than one letter needs brackets when it is put into one line. }
  function Grouped(Node: TXmlNode): string;
  begin
    Result := Inside(Node);
    if Length(Result) > CharLength(Result, 1) then
      Result := '(' + Result + ')';
  end;

var
  Item: TXmlNode;
  Sign: string;
begin
  Result := '';
  if Node.Kind <> xnElement then Exit;
  if Node.Name = 'm:t' then
    Exit(ItemText(Node));
  if (Copy(Node.Name, Length(Node.Name) - 1, 2) = 'Pr') and (Copy(Node.Name, 1, 2) = 'm:') then
    Exit;
  if Node.Name = 'm:f' then
    Exit(Grouped(Node.Child('m:num')) + '/' + Grouped(Node.Child('m:den')));
  if Node.Name = 'm:rad' then
    Exit(Inside(Node.Child('m:deg')) + '√' + Grouped(Node.Child('m:e')));
  if Node.Name = 'm:sSup' then
    Exit(Inside(Node.Child('m:e')) + '^' + Grouped(Node.Child('m:sup')));
  if Node.Name = 'm:sSub' then
    Exit(Inside(Node.Child('m:e')) + '_' + Grouped(Node.Child('m:sub')));
  if Node.Name = 'm:sSubSup' then
    Exit(Inside(Node.Child('m:e')) + '_' + Grouped(Node.Child('m:sub')) + '^' +
      Grouped(Node.Child('m:sup')));
  if Node.Name = 'm:nary' then
  begin
    Sign := BigSign(Node);
    if Inside(Node.Child('m:sub')) <> '' then
      Sign := Sign + '_' + Grouped(Node.Child('m:sub'));
    if Inside(Node.Child('m:sup')) <> '' then
      Sign := Sign + '^' + Grouped(Node.Child('m:sup'));
    Exit(Sign + ' ' + Inside(Node.Child('m:e')));
  end;
  if Node.Name = 'm:d' then
  begin
    for Item in Node.Items do
      if Item.Name = 'm:e' then
      begin
        if Result <> '' then
          Result := Result + ', ';
        Result := Result + Inside(Item);
      end;
    Exit('(' + Result + ')');
  end;
  Result := Inside(Node);
end;

function TextInside(Node: TXmlNode): string; forward;
function IsLiveField(const Code: string): Boolean; forward;

{ TWordContent }

constructor TWordContent.Create(ANode: TXmlNode);
begin
  inherited Create;
  Node := ANode;
  PPr := Node.Child('w:pPr');
  Gather(Node, nil);
  MakePieces;
end;

destructor TWordContent.Destroy;
begin
  Layout.Free;
  inherited;
end;

function TWordContent.GetAtom(Index: Integer): TWordAtom;
begin
  Result := FAtoms[Index];
end;

procedure TWordContent.Gather(Node: TXmlNode; const Path: TWordNodePath);
const
  Around: array[0..11] of string = ('w:hyperlink', 'w:ins', 'w:del', 'w:moveTo', 'w:moveFrom',
    'w:smartTag', 'w:customXml', 'w:fldSimple', 'w:dir', 'w:bdo', 'w:sdt', 'w:sdtContent');
var
  Item, Inner: TXmlNode;
  Name: string;
  I, Count: Integer;

  function Longer(Item: TXmlNode): TWordNodePath;
  begin
    Result := Copy(Path);
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := Item;
  end;

  procedure Add(Item, Run: TXmlNode; const Path: TWordNodePath);
  begin
    if FAtomCount = Length(FAtoms) then
      SetLength(FAtoms, FAtomCount * 2 + 8);
    FAtoms[FAtomCount].Item := Item;
    FAtoms[FAtomCount].Run := Run;
    FAtoms[FAtomCount].Path := Path;
    FAtoms[FAtomCount].IsField := (Item.Name = 'w:fldChar') or (Item.Name = 'w:instrText') or
      (Item.Name = 'w:delInstrText');
    Inc(FAtomCount);
  end;

begin
  { Nothing real is nested this deep. }
  if Length(Path) > 64 then Exit;
  for Item in Node.Items do
  begin
    if Item.Kind <> xnElement then Continue;
    Name := Item.Name;
    if Name = 'w:r' then
    begin
      for Inner in Item.Items do
        if (Inner.Kind = xnElement) and (Inner.Name <> 'w:rPr') then
          Add(Inner, Item, Longer(Item));
    end
    else if (Name = 'm:oMath') or (Name = 'm:oMathPara') then
      Add(Item, nil, Copy(Path))
    else
      for I := 0 to High(Around) do
        if Name = Around[I] then
        begin
          Count := FAtomCount;
          Gather(Item, Longer(Item));
          { A page number that nothing has filled in yet }
          if (Count = FAtomCount) and (Name = 'w:fldSimple') and
            IsLiveField(Item.Attribute('w:instr')) then
            Add(Item, nil, Longer(Item));
        end;
  end;
end;

procedure TWordContent.AddPiece(Kind: TWordPieceKind; const Letters: string;
  First, Last: Integer);
var
  Piece: TWordPiece;
  I: Integer;
  Around: TXmlNode;
begin
  Piece := Default(TWordPiece);
  Piece.Kind := Kind;
  Piece.Start := Length(Text);
  Piece.Count := Length(Letters);
  Piece.FirstAtom := First;
  Piece.LastAtom := Last;
  Piece.Run := FAtoms[First].Run;
  Piece.Field := -1;
  for I := 0 to High(FAtoms[First].Path) do
  begin
    Around := FAtoms[First].Path[I];
    if Around.Name = 'w:hyperlink' then
      Piece.Link := Around
    else if (Around.Name = 'w:ins') or (Around.Name = 'w:moveTo') then
    begin
      if Piece.Change = wcgNone then
      begin
        Piece.Change := wcgInserted;
        Piece.ChangeNode := Around;
      end;
    end
    else if (Around.Name = 'w:del') or (Around.Name = 'w:moveFrom') then
    begin
      Piece.Change := wcgDeleted;
      Piece.ChangeNode := Around;
    end;
  end;
  Text := Text + Letters;
  SetLength(Pieces, Length(Pieces) + 1);
  Pieces[High(Pieces)] := Piece;
end;

function IsLiveField(const Code: string): Boolean;
var
  Name: string;
begin
  Name := FieldName(Code);
  Result := (Name = 'PAGE') or (Name = 'NUMPAGES') or (Name = 'SECTIONPAGES') or
    (Name = 'FORMCHECKBOX');
end;

function CheckSign(Begins: TXmlNode): string;
var
  Box: TXmlNode;
  Value: Boolean;
begin
  Result := '☐';
  Box := ChildOf(Begins.Child('w:ffData'), 'w:checkBox');
  if SwitchOf(Box, 'w:checked', Value) then
  begin
    if Value then
      Result := '☒';
  end
  else if SwitchOf(Box, 'w:default', Value) and Value then
    Result := '☒';
end;

procedure TWordContent.MakePieces;
var
  { The fields that are open, one inside of the other }
  Open: array of record
    Field: Integer;
    { Before its result nothing of a field is shown. }
    InCode: Boolean;
    Shown: string;
  end;
  Depth, I, J, Last: Integer;
  Atom: TWordAtom;
  Name, Kind: string;
  Simple: TXmlNode;

  function IsHidden: Boolean;
  var
    I: Integer;
  begin
    Result := False;
    for I := 0 to Depth - 1 do
      if Open[I].InCode or IsLiveField(Fields[Open[I].Field].Code) then
        Result := True;
  end;

  procedure AddLive(const Code, Shown: string; First, Last: Integer);
  begin
    if FieldName(Code) = 'FORMCHECKBOX' then
    begin
      AddPiece(wkCheck, ObjectSign, First, Last);
      Pieces[High(Pieces)].Show := CheckSign(FAtoms[First].Item);
    end
    else
    begin
      AddPiece(wkField, ObjectSign, First, Last);
      Pieces[High(Pieces)].Show := Shown;
    end;
    Pieces[High(Pieces)].Font := FieldName(Code);
  end;

  procedure Show(Kind: TWordPieceKind; const Letters: string);
  begin
    if IsHidden then Exit;
    AddPiece(Kind, Letters, I, I);
    if Depth > 0 then
      Pieces[High(Pieces)].Field := Open[0].Field;
  end;

  function SimpleField: TXmlNode;
  var
    Around: TXmlNode;
  begin
    for Around in Atom.Path do
      if (Around.Name = 'w:fldSimple') and IsLiveField(Around.Attribute('w:instr')) then
        Exit(Around);
    Result := nil;
  end;

  procedure Steer;
  begin
    Kind := Atom.Item.Attribute('w:fldCharType');
    if Kind = 'begin' then
    begin
      SetLength(Fields, Length(Fields) + 1);
      Fields[High(Fields)] := Default(TWordField);
      Fields[High(Fields)].FirstAtom := I;
      Fields[High(Fields)].LastAtom := FAtomCount - 1;
      if Depth = Length(Open) then
        SetLength(Open, Depth + 4);
      Open[Depth].Field := High(Fields);
      Open[Depth].InCode := True;
      Open[Depth].Shown := '';
      Inc(Depth);
    end
    else if Depth = 0 then
      Exit
    else if Kind = 'separate' then
      Open[Depth - 1].InCode := False
    else if Kind = 'end' then
    begin
      Dec(Depth);
      J := Open[Depth].Field;
      Fields[J].LastAtom := I;
      Fields[J].Whole := True;
      if IsLiveField(Fields[J].Code) and not IsHidden then
      begin
        AddLive(Fields[J].Code, Open[Depth].Shown, Fields[J].FirstAtom, I);
        if Depth > 0 then
          Pieces[High(Pieces)].Field := Open[0].Field;
      end;
    end;
  end;

begin
  Open := nil;
  Depth := 0;
  I := -1;
  while I < FAtomCount - 1 do
  begin
    Inc(I);
    Atom := FAtoms[I];
    Name := Atom.Item.Name;
    Simple := SimpleField;
    if Simple <> nil then
    begin
      { A field that is one element, with its result inside }
      Last := I;
      Kind := '';
      while (Last < FAtomCount) and (Length(FAtoms[Last].Path) > 0) and
        (IndexOfNode(TXmlNodes(FAtoms[Last].Path), Simple) >= 0) do
      begin
        if FAtoms[Last].Item.Name = 'w:t' then
          Kind := Kind + ItemText(FAtoms[Last].Item);
        Inc(Last);
      end;
      if not IsHidden then
        AddLive(Simple.Attribute('w:instr'), Kind, I, Last - 1);
      I := Last - 1;
      Continue;
    end;
    if Name = 'w:fldChar' then
      Steer
    else if (Name = 'w:instrText') or (Name = 'w:delInstrText') then
    begin
      if Depth > 0 then
        Fields[Open[Depth - 1].Field].Code := Fields[Open[Depth - 1].Field].Code +
          ItemText(Atom.Item);
    end
    else if (Name = 'w:t') or (Name = 'w:delText') then
    begin
      if Depth > 0 then
        Open[Depth - 1].Shown := Open[Depth - 1].Shown + ItemText(Atom.Item);
      if ItemText(Atom.Item) <> '' then
        Show(wkText, ItemText(Atom.Item));
    end
    else if (Name = 'w:tab') or (Name = 'w:ptab') then
      Show(wkTab, #9)
    else if (Name = 'w:br') or (Name = 'w:cr') then
    begin
      Kind := Atom.Item.Attribute('w:type');
      if Kind = 'page' then
        Show(wkPageBreak, #12)
      else if Kind = 'column' then
        Show(wkColumnBreak, #11)
      else
        Show(wkBreak, #10);
    end
    else if Name = 'w:noBreakHyphen' then
      Show(wkText, '‑')
    else if Name = 'w:softHyphen' then
      Show(wkText, #$C2#$AD)
    else if Name = 'w:sym' then
    begin
      Show(wkSymbol, ObjectSign);
      if Pieces <> nil then
        with Pieces[High(Pieces)] do
          if FirstAtom = I then
          begin
            Font := Atom.Item.Attribute('w:font');
            Show := DecodeSymbol(Font, StrToIntDef('$' + Atom.Item.Attribute('w:char'), 0));
          end;
    end
    else if (Name = 'w:footnoteReference') or (Name = 'w:endnoteReference') or
      (Name = 'w:footnoteRef') or (Name = 'w:endnoteRef') then
      Show(wkNote, ObjectSign)
    else if (Name = 'w:drawing') or (Name = 'w:pict') or (Name = 'w:object') or
      (Name = 'mc:AlternateContent') then
      Show(wkDrawing, ObjectSign)
    else if (Name = 'm:oMath') or (Name = 'm:oMathPara') then
    begin
      Show(wkFormula, ObjectSign);
      if (Pieces <> nil) and (Pieces[High(Pieces)].FirstAtom = I) then
        Pieces[High(Pieces)].Show := FormulaText(Atom.Item);
    end
    else if Name = 'w:ruby' then
    begin
      Show(wkOther, ObjectSign);
      if (Pieces <> nil) and (Pieces[High(Pieces)].FirstAtom = I) then
        Pieces[High(Pieces)].Show := TextInside(ChildOf(Atom.Item, 'w:rubyBase'));
    end
    else if Name = 'w:pgNum' then
    begin
      Show(wkField, ObjectSign);
      if (Pieces <> nil) and (Pieces[High(Pieces)].FirstAtom = I) then
        Pieces[High(Pieces)].Font := 'PAGE';
    end;
  end;
end;

function TWordContent.PieceBefore(Offset: Integer): Integer;
var
  I: Integer;
begin
  Result := -1;
  for I := 0 to High(Pieces) do
    if (Pieces[I].Start < Offset) or (Result < 0) then
      Result := I;
end;

function TWordContent.PieceBehind(Offset: Integer): Integer;
begin
  for Result := 0 to High(Pieces) do
    if Pieces[Result].Start + Pieces[Result].Count > Offset then
      Exit;
  Result := -1;
end;

{ TWordDrawing }

function Emus(const Text: string): Double;
var
  Value: Integer;
  Number: Int64;
begin
  if TryStrToInt64(Trim(Text), Number) and (Abs(Number) < Int64(12700) * 100000) then
    Exit(Number * PointsPerEmu);
  Result := 0;
  if ReadWhole(Text, Value) then
    Result := Value * PointsPerEmu;
end;

function AttributeOf(Node: TXmlNode; const Name: string): string;
begin
  Result := '';
  if Node <> nil then
    Result := Node.Attribute(Name);
end;

{ The first element with this name, however deep it is }
function FindInside(Node: TXmlNode; const Name: string): TXmlNode;
var
  Item: TXmlNode;
begin
  Result := nil;
  if Node = nil then Exit;
  for Item in Node.Items do
  begin
    if Item.Name = Name then
      Exit(Item);
    { What a text box has in it is not part of the shape. }
    if (Item.Kind = xnElement) and (Item.Name <> 'w:txbxContent') then
      Result := FindInside(Item, Name);
    if Result <> nil then Exit;
  end;
end;

function TextInside(Node: TXmlNode): string;
var
  Item: TXmlNode;
begin
  Result := '';
  if Node <> nil then
    for Item in Node.Items do
      if Item.Name = 'w:t' then
        Result := Result + ItemText(Item)
      else
        Result := Result + TextInside(Item);
end;

{ A length of the older kind of drawing: "12pt", "1in" or pixels }
function OldLength(const Text: string): Double;
var
  Ends, Code: Integer;
  Number: Double;
  Tail: string;
begin
  Ends := 1;
  while (Ends <= Length(Text)) and (Text[Ends] in ['0'..'9', '.', '-', '+']) do
    Inc(Ends);
  Val(Copy(Text, 1, Ends - 1), Number, Code);
  Result := 0;
  if (Code <> 0) or IsNan(Number) or (Abs(Number) > 100000) then Exit;
  Tail := LowerCase(Copy(Text, Ends, 2));
  if Tail = 'pt' then
    Result := Number
  else if Tail = 'in' then
    Result := Number * 72
  else if Tail = 'cm' then
    Result := Number * 72 / 2.54
  else if Tail = 'mm' then
    Result := Number * 72 / 25.4
  else
    Result := Number * 0.75;
end;

function OldStyle(const Style, Name: string): string;
var
  Rest, One: string;
  At: Integer;
begin
  Result := '';
  Rest := Style + ';';
  repeat
    At := Pos(';', Rest);
    One := Trim(Copy(Rest, 1, At - 1));
    Delete(Rest, 1, At);
    if SameText(Trim(Copy(One, 1, Pos(':', One) - 1)), Name) then
      Exit(Trim(Copy(One, Pos(':', One) + 1, MaxInt)));
  until Rest = '';
end;

constructor TWordDrawing.Create(Item: TXmlNode);
var
  Choice, Inside: TXmlNode;
begin
  inherited Create;
  FShapes := TObjectList.Create(True);
  Inline := True;
  if Item.Name = 'mc:AlternateContent' then
  begin
    { What only newer programs can show has something else for the older ones beside it. }
    Choice := Item.Child('mc:Choice');
    Inside := nil;
    if Choice <> nil then
      Inside := Choice.Child('w:drawing');
    if Inside = nil then
    begin
      Choice := Item.Child('mc:Fallback');
      if Choice <> nil then
        Inside := Choice.Child('w:pict');
    end;
    if Inside = nil then Exit;
    Item := Inside;
  end;
  if Item.Name = 'w:drawing' then
    ReadDrawing(Item)
  else
    ReadVml(Item);
end;

destructor TWordDrawing.Destroy;
begin
  FShapes.Free;
  inherited;
end;

function TWordDrawing.GetCount: Integer;
begin
  Result := FShapes.Count;
end;

function TWordDrawing.GetShape(Index: Integer): TWordShape;
begin
  Result := TWordShape(FShapes[Index]);
end;

procedure TWordDrawing.ReadDrawing(Node: TXmlNode);
var
  Frame, Extent, Data, Inner: TXmlNode;

  procedure Place(Node: TXmlNode; out From, Align: string; out Distance: Double);
  begin
    From := '';
    Align := '';
    Distance := 0;
    if Node = nil then Exit;
    From := Node.Attribute('relativeFrom');
    if Node.Child('wp:align') <> nil then
      Align := Node.Child('wp:align').Text
    else if Node.Child('wp:posOffset') <> nil then
      Distance := Emus(Node.Child('wp:posOffset').Text);
  end;

begin
  Frame := Node.Child('wp:inline');
  if Frame = nil then
  begin
    Frame := Node.Child('wp:anchor');
    Inline := False;
  end;
  if Frame = nil then Exit;
  Extent := Frame.Child('wp:extent');
  if Extent <> nil then
  begin
    Width := Max(0, Emus(Extent.Attribute('cx')));
    Height := Max(0, Emus(Extent.Attribute('cy')));
  end;
  if not Inline then
  begin
    Place(Frame.Child('wp:positionH'), FromX, AlignX, X);
    Place(Frame.Child('wp:positionV'), FromY, AlignY, Y);
    Behind := IsOnText(Frame.Attribute('behindDoc', '0'));
    if Frame.Child('wp:wrapTopAndBottom') <> nil then
      Wrap := wwTopBottom
    else if (Frame.Child('wp:wrapSquare') <> nil) or (Frame.Child('wp:wrapTight') <> nil) or
      (Frame.Child('wp:wrapThrough') <> nil) then
      Wrap := wwSquare;
    MarginTop := Emus(Frame.Attribute('distT'));
    MarginBottom := Emus(Frame.Attribute('distB'));
    MarginLeft := Emus(Frame.Attribute('distL'));
    MarginRight := Emus(Frame.Attribute('distR'));
  end;
  Data := ChildOf(Frame.Child('a:graphic'), 'a:graphicData');
  if Data = nil then Exit;
  for Inner in Data.Items do
  begin
    if Inner.Kind <> xnElement then Continue;
    if (Inner.Name = 'pic:pic') or (Inner.Name = 'wps:wsp') then
    begin
      { The size of the frame counts, whatever the shape says itself. }
      ReadGraphic(Inner, 0, 0, 0, 0, 0);
      if Count = 1 then
      begin
        Shapes[0].X := 0;
        Shapes[0].Y := 0;
        Shapes[0].Width := Width;
        Shapes[0].Height := Height;
      end;
    end
    else if (Inner.Name = 'wpg:wgp') or (Inner.Name = 'wpc:wpc') then
      ReadGraphic(Inner, 0, 0, 1, 1, 0)
    else if Inner.Name = 'c:chart' then
      What := 'chart'
    else if Inner.Name = 'dgm:relIds' then
      What := 'diagram'
    { Something of another format; see Office.Odt.Reader }
    else if Inner.Name = 'object' then
      What := 'object';
  end;
end;

{ A shape, or all of a group. Scale is how much larger the group is drawn than its inside. }
procedure TWordDrawing.ReadGraphic(Node: TXmlNode; X, Y, ScaleX, ScaleY: Double; Depth: Integer);
var
  Properties, Frame, Item, Blip, Rect, Body, Line, Inner, Extent: TXmlNode;
  Shape: TWordShape;
  Left, Top, Wide, High: Double;

  function Part(const Name: string): Double;
  begin
    Result := EnsureRange(WholeOf(Rect.Attribute(Name), 0) / 100000, 0, 1);
  end;

  function Inset(const Name: string; Default: Double): Double;
  begin
    Result := Default;
    if Body.Has(Name) then
      Result := Emus(Body.Attribute(Name));
  end;

begin
  if Depth > 16 then Exit;
  Properties := Node.Child('pic:spPr');
  if Properties = nil then
    Properties := Node.Child('wps:spPr');
  if Properties = nil then
    Properties := Node.Child('wpg:grpSpPr');
  Frame := ChildOf(Properties, 'a:xfrm');
  Left := X;
  Top := Y;
  Wide := Width;
  High := Height;
  if (Frame <> nil) and (Depth > 0) then
  begin
    Left := X + Emus(AttributeOf(Frame.Child('a:off'), 'x')) * ScaleX;
    Top := Y + Emus(AttributeOf(Frame.Child('a:off'), 'y')) * ScaleY;
    Wide := Emus(AttributeOf(Frame.Child('a:ext'), 'cx')) * ScaleX;
    High := Emus(AttributeOf(Frame.Child('a:ext'), 'cy')) * ScaleY;
  end;
  if (Node.Name = 'wpg:wgp') or (Node.Name = 'wpg:grpSp') or (Node.Name = 'wpc:wpc') then
  begin
    { The inside has its own measure. }
    Extent := ChildOf(Frame, 'a:chExt');
    ScaleX := 1;
    ScaleY := 1;
    if (Extent <> nil) and (Emus(Extent.Attribute('cx')) > 0) then
      ScaleX := Wide / Emus(Extent.Attribute('cx'));
    if (Extent <> nil) and (Emus(Extent.Attribute('cy')) > 0) then
      ScaleY := High / Emus(Extent.Attribute('cy'));
    if ChildOf(Frame, 'a:chOff') <> nil then
    begin
      Left := Left - Emus(Frame.Child('a:chOff').Attribute('x')) * ScaleX;
      Top := Top - Emus(Frame.Child('a:chOff').Attribute('y')) * ScaleY;
    end;
    for Item in Node.Items do
      if (Item.Name = 'pic:pic') or (Item.Name = 'wps:wsp') or (Item.Name = 'wpg:grpSp') then
        ReadGraphic(Item, Left, Top, ScaleX, ScaleY, Depth + 1);
    Exit;
  end;
  Shape := TWordShape.Create;
  FShapes.Add(Shape);
  Shape.X := Left;
  Shape.Y := Top;
  Shape.Width := Wide;
  Shape.Height := High;
  Shape.Geometry := 'rect';
  if ChildOf(Properties, 'a:prstGeom') <> nil then
    Shape.Geometry := Properties.Child('a:prstGeom').Attribute('prst');
  Shape.Fill := ChildOf(Properties, 'a:solidFill');
  Line := ChildOf(Properties, 'a:ln');
  if Line <> nil then
  begin
    Shape.Line := Line.Child('a:solidFill');
    if Shape.Line <> nil then
      Shape.LineWidth := Max(0.25, Emus(Line.Attribute('w', '9525')));
  end;
  Item := Node.Child('wps:style');
  if Item <> nil then
  begin
    { What the shape does not say comes from the theme. }
    Inner := Item.Child('a:lnRef');
    if (Line = nil) and (Inner <> nil) and (Inner.Attribute('idx') <> '0') then
    begin
      Shape.Line := Inner;
      Shape.LineWidth := 1;
    end;
    Inner := Item.Child('a:fillRef');
    if (Shape.Fill = nil) and (ChildOf(Properties, 'a:noFill') = nil) and (Inner <> nil) and
      (Inner.Attribute('idx') <> '0') then
      Shape.Fill := Inner;
  end;
  Item := Node.Child('pic:blipFill');
  Blip := ChildOf(Item, 'a:blip');
  if Blip <> nil then
  begin
    Shape.Picture := Blip.Attribute('r:embed');
    if Shape.Picture = '' then
      What := 'picture';
    Rect := Item.Child('a:srcRect');
    if Rect <> nil then
    begin
      Shape.CropLeft := Part('l');
      Shape.CropTop := Part('t');
      Shape.CropRight := Part('r');
      Shape.CropBottom := Part('b');
    end;
  end;
  Shape.Box := ChildOf(Node.Child('wps:txbx'), 'w:txbxContent');
  Shape.InsetLeft := 7.2;
  Shape.InsetRight := 7.2;
  Shape.InsetTop := 3.6;
  Shape.InsetBottom := 3.6;
  Body := Node.Child('wps:bodyPr');
  if Body <> nil then
  begin
    Shape.InsetLeft := Inset('lIns', 7.2);
    Shape.InsetRight := Inset('rIns', 7.2);
    Shape.InsetTop := Inset('tIns', 3.6);
    Shape.InsetBottom := Inset('bIns', 3.6);
    Shape.Anchor := Body.Attribute('anchor');
  end;
end;

procedure TWordDrawing.ReadVml(Node: TXmlNode);
var
  Item, Data: TXmlNode;
  Shape: TWordShape;
  Style: string;
begin
  Item := nil;
  for Data in Node.Items do
    if (Item = nil) and ((Data.Name = 'v:shape') or (Data.Name = 'v:rect') or
      (Data.Name = 'v:oval') or (Data.Name = 'v:roundrect') or (Data.Name = 'v:group') or
      (Data.Name = 'v:line')) then
      Item := Data;
  if Item = nil then
  begin
    What := 'object';
    Exit;
  end;
  Style := Item.Attribute('style');
  Width := OldLength(OldStyle(Style, 'width'));
  Height := OldLength(OldStyle(Style, 'height'));
  if SameText(OldStyle(Style, 'position'), 'absolute') then
  begin
    Inline := False;
    X := OldLength(OldStyle(Style, 'margin-left'));
    Y := OldLength(OldStyle(Style, 'margin-top'));
    FromX := OldStyle(Style, 'mso-position-horizontal-relative');
    FromY := OldStyle(Style, 'mso-position-vertical-relative');
    AlignX := OldStyle(Style, 'mso-position-horizontal');
    AlignY := OldStyle(Style, 'mso-position-vertical');
    if SameText(AlignX, 'absolute') then
      AlignX := '';
    if SameText(AlignY, 'absolute') then
      AlignY := '';
    if FromX = '' then
      FromX := 'column';
    if FromY = 'text' then
      FromY := 'paragraph';
    if FromX = 'text' then
      FromX := 'column';
    Behind := Copy(OldStyle(Style, 'z-index'), 1, 1) = '-';
    if FindInside(Item, 'w10:wrap') <> nil then
    begin
      Wrap := wwSquare;
      if FindInside(Item, 'w10:wrap').Attribute('type') = 'topAndBottom' then
        Wrap := wwTopBottom;
    end;
  end;
  if Item.Name = 'v:group' then
  begin
    What := 'object';
    Exit;
  end;
  Shape := TWordShape.Create;
  FShapes.Add(Shape);
  Shape.Width := Width;
  Shape.Height := Height;
  Shape.Geometry := 'rect';
  if Item.Name = 'v:oval' then
    Shape.Geometry := 'ellipse'
  else if Item.Name = 'v:roundrect' then
    Shape.Geometry := 'roundRect'
  else if Item.Name = 'v:line' then
    Shape.Geometry := 'line';
  Data := FindInside(Item, 'v:imagedata');
  if Data <> nil then
  begin
    Shape.Picture := Data.Attribute('r:id');
    Exit;
  end;
  if IsOnText(Item.Attribute('filled', 't')) and (Item.Attribute('filled', 't') <> 'f') then
    Shape.FillText := WithoutHash(Item.Attribute('fillcolor'));
  if (Item.Attribute('stroked', 't') <> 'f') and IsOnText(Item.Attribute('stroked', 't')) then
  begin
    Shape.LineText := WithoutHash(Item.Attribute('strokecolor', '000000'));
    Shape.LineWidth := 0.75;
    if Item.Has('strokeweight') then
      Shape.LineWidth := OldLength(Item.Attribute('strokeweight'));
  end;
  Data := FindInside(Item, 'v:textbox');
  if Data <> nil then
    Shape.Box := Data.Child('w:txbxContent');
  Shape.InsetLeft := 7.2;
  Shape.InsetRight := 7.2;
  Shape.InsetTop := 3.6;
  Shape.InsetBottom := 3.6;
end;

end.
