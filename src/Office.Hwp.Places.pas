unit Office.Hwp.Places;

{ Where on its pages the text of a HWP document is: which letter is at a point, where the caret
  stands, and which line is above or below another one. }

{$mode delphi}{$H+}

interface

uses
  SysUtils, Math, Office.Hwp.Types, Office.Hwp.Document, Office.Hwp.Layout, Office.Hwp.Edit;

type
  THwpSpotKind = (hsLine, hsObject, hsCell, hsText);

  { Something on a page, in units of the file from the corner of the paper }
  THwpSpot = record
    Kind: THwpSpotKind;
    X, Y, Width, Height: Integer;
    { It is turned by 90 degrees around its corner, and lines go from the right to the left. }
    IsTurned: Boolean;
    { The cell or the box with text that it is in, or -1 }
    Area: Integer;
    { The header, the footer or the note that it is in, or nil for the text of the page }
    Story: THwpControl;
    Line: THwpLineBox;
    Control: THwpObject;
    Cell: THwpCell;
    { Behind the text }
    IsBehind: Boolean;
    function Holds(PX, PY: Integer; Near: Integer = 0): Boolean;
    { From the page to the line and back }
    procedure ToLine(PX, PY: Integer; out LX, LY: Integer);
    procedure ToPage(LX, LY: Integer; out PX, PY: Integer);
  end;
  THwpSpots = array of THwpSpot;

  THwpCaretBox = record
    Page: Integer;
    { One of the sizes is 0. }
    X, Y, Width, Height: Integer;
  end;

  THwpPlaces = class
  private
    FEditor: THwpEditor;
    FLayout: THwpLayout;
    FPages: array of THwpSpots;
    function GetSpots(Page: Integer): THwpSpots;
    function IndexAt(const Spot: THwpSpot; X: Integer): Integer;
    function FindOn(Page: Integer; const Place: THwpPlace; out Spot: THwpSpot): Boolean;
    function InsideObject(Page: Integer; const Spot: THwpSpot; X: Integer; Down: Boolean;
      out Place: THwpPlace): Boolean;
  public
    constructor Create(AEditor: THwpEditor; ALayout: THwpLayout);
    { After the layout was made anew }
    procedure Clear;
    { The line with a place. Page is where it is looked for first, and then where it was found. }
    function FindLine(const Place: THwpPlace; var Page: Integer; out Spot: THwpSpot): Boolean;
    function CaretBox(const Place: THwpPlace; Page: Integer; out Box: THwpCaretBox): Boolean;
    { Only in one story }
    function PlaceAt(Page, X, Y: Integer; Story: THwpControl; out Place: THwpPlace): Boolean;
    { The note at a point, or nil }
    function NoteAt(Page, X, Y: Integer): THwpControl;
    { A picture, a formula and so on, but no table }
    function ObjectAt(Page, X, Y: Integer; Story: THwpControl; out Spot: THwpSpot): Boolean;
    function FindObject(Control: THwpObject; var Page: Integer; out Spot: THwpSpot): Boolean;
    { The edge of a cell that can be pulled there. Index is the column or the row that ends. }
    function EdgeAt(Page, X, Y, Near: Integer; Story: THwpControl; out Spot: THwpSpot;
      out IsColumn: Boolean; out Index: Integer): Boolean;
    function LineStart(const Place: THwpPlace; Page: Integer): THwpPlace;
    function LineEnd(const Place: THwpPlace; Page: Integer): THwpPlace;
    { To the line above or below. X is where the caret would like to be on the page. }
    function MoveLine(var Place: THwpPlace; Down: Boolean; X: Integer; var Page: Integer): Boolean;
    { Writes how wide the tabs are into the paragraphs that were changed. Hangul draws them with
      the width that the file says. }
    procedure KeepTabs;
    property Spots[Page: Integer]: THwpSpots read GetSpots;
  end;

{ The header, the footer or the note that a paragraph is in, or nil }
function HwpStoryOf(Para: THwpPara): THwpControl;

implementation

function HwpStoryOf(Para: THwpPara): THwpControl;
begin
  Result := nil;
  while (Para <> nil) and (Para.List <> nil) and (Para.List.Owner <> nil) do
  begin
    if (Para.List.Owner is THwpText) or (Para.List.Owner is THwpSectionDef) then
      Result := Para.List.Owner;
    Para := Para.List.Owner.Para;
  end;
end;

{ THwpSpot }

procedure THwpSpot.ToLine(PX, PY: Integer; out LX, LY: Integer);
begin
  if IsTurned then
  begin
    LX := PY - Y;
    LY := X - PX;
  end
  else
  begin
    LX := PX - X;
    LY := PY - Y;
  end;
end;

procedure THwpSpot.ToPage(LX, LY: Integer; out PX, PY: Integer);
begin
  if IsTurned then
  begin
    PX := X - LY;
    PY := Y + LX;
  end
  else
  begin
    PX := X + LX;
    PY := Y + LY;
  end;
end;

function THwpSpot.Holds(PX, PY: Integer; Near: Integer): Boolean;
var
  LX, LY: Integer;
begin
  ToLine(PX, PY, LX, LY);
  Result := (LX >= -Near) and (LY >= -Near) and (LX <= Width + Near) and (LY <= Height + Near);
end;

{ THwpPlaces }

constructor THwpPlaces.Create(AEditor: THwpEditor; ALayout: THwpLayout);
begin
  inherited Create;
  FEditor := AEditor;
  FLayout := ALayout;
end;

procedure THwpPlaces.Clear;
begin
  FPages := nil;
end;

function THwpPlaces.GetSpots(Page: Integer): THwpSpots;
var
  Found: THwpSpots;
  Count: Integer;

  { From a frame to the page }
  function Add(const Corner: THwpSpot; X, Y, Width, Height: Integer; Kind: THwpSpotKind): Integer;
  begin
    if Count = Length(Found) then
      SetLength(Found, Count * 2 + 32);
    Found[Count] := Corner;
    Corner.ToPage(X, Y, Found[Count].X, Found[Count].Y);
    Found[Count].Width := Width;
    Found[Count].Height := Height;
    Found[Count].Kind := Kind;
    Result := Count;
    Inc(Count);
  end;

  procedure WalkFrame(Frame: THwpFrame; const Corner: THwpSpot; From, Till: Integer); forward;

  { In the text of a cell or a box }
  procedure WalkInside(Frame: THwpFrame; const Corner: THwpSpot; X, Y, From, Till,
    Area: Integer; Turns: Boolean);
  var
    Inner: THwpSpot;
  begin
    if Frame = nil then Exit;
    Inner := Corner;
    Corner.ToPage(X, Y, Inner.X, Inner.Y);
    Inner.Area := Area;
    if Turns then
      Inner.IsTurned := not Inner.IsTurned;
    WalkFrame(Frame, Inner, From, Till);
  end;

  procedure WalkObject(Box: THwpObjectBox; const Corner: THwpSpot; X, Y: Integer);
  var
    I, Index, Left, Top, Till, Shift, Rest: Integer;
    Table: THwpTableBox;
  begin
    Left := X + Box.InnerX;
    Top := Y + Box.InnerY;
    Index := Add(Corner, Left, Top, Box.InnerWidth, Box.InnerHeight, hsObject);
    Found[Index].Control := Box.Control;
    Found[Index].IsBehind := Box.Layer < 0;
    if Box is THwpTableBox then
    begin
      Table := THwpTableBox(Box);
      for I := 0 to High(Table.Parts) do
      begin
        Index := Add(Corner, Left + Table.Parts[I].X, Top + Table.Parts[I].Y,
          Table.Parts[I].Width, Table.Parts[I].Height, hsCell);
        Found[Index].Control := Box.Control;
        Found[Index].Cell := Table.Parts[I].Cell;
        if Table.Parts[I].Cell.IsUpright and not Corner.IsTurned then
        begin
          Shift := Table.Parts[I].Width - Table.Table.CellMargin(Table.Parts[I].Cell, 1);
          Rest := Shift - Table.Table.CellMargin(Table.Parts[I].Cell, 0) -
            Table.Parts[I].Frame.Height;
          if Rest > 0 then
            Dec(Shift, Rest * Table.Parts[I].Cell.VertAlign div 2);
          WalkInside(Table.Parts[I].Frame, Corner, Left + Table.Parts[I].X + Shift, Top +
            Table.Parts[I].Y + Table.Table.CellMargin(Table.Parts[I].Cell, 2), 0, MaxInt, Index,
            True);
          Continue;
        end;
        Till := MaxInt;
        if Table.Parts[I].IsCutBelow then
          Till := Table.Parts[I].Till;
        WalkInside(Table.Parts[I].Frame, Corner, Left + Table.Parts[I].TextX, Top +
          Table.Parts[I].TextY - Table.Parts[I].From, Table.Parts[I].From, Till, Index, False);
      end;
    end
    else if Box is THwpShapeBox then
      for I := 0 to High(THwpShapeBox(Box).Texts) do
        with THwpShapeBox(Box).Texts[I] do
        begin
          Index := Add(Corner, Left + X, Top + Y, Width, Height, hsText);
          Found[Index].Control := Box.Control;
          WalkInside(Frame, Corner, Left + X, Top + TextY, 0, MaxInt, Index, False);
        end;
    if Box.Caption <> nil then
    begin
      Index := Add(Corner, X + Box.CaptionX, Y + Box.CaptionY, Box.Caption.Width,
        Box.Caption.Height, hsText);
      Found[Index].Control := Box.Control;
      WalkInside(Box.Caption, Corner, X + Box.CaptionX, Y + Box.CaptionY, 0, MaxInt, Index, False);
    end;
  end;

  procedure WalkFrame(Frame: THwpFrame; const Corner: THwpSpot; From, Till: Integer);
  var
    I, J, Index: Integer;
    Box: THwpBox;
    Line: THwpLineBox;
    Here: THwpSpot;
  begin
    for I := 0 to Frame.Count - 1 do
    begin
      Box := Frame[I];
      { What is on every page behind the text is not changed here. }
      if Box.Layer <= -2 then Continue;
      if (Box.Layer = 0) and ((Box.Y + Box.Height <= From) and (Box.Height > 0) and (From > 0) or
        (Box.Y >= Till)) then Continue;
      Here := Corner;
      if Box is THwpLineBox then
      begin
        Line := THwpLineBox(Box);
        if Frame is THwpPage then
          Here.Story := HwpStoryOf(Line.Para);
        Index := Add(Here, Line.X, Line.Y, Line.Width, Line.Height, hsLine);
        Found[Index].Line := Line;
        for J := 0 to High(Line.Items) do
          if Line.Items[J] is THwpObjectBox then
            WalkObject(THwpObjectBox(Line.Items[J]), Here, Line.X + Line.Items[J].X, Line.Y +
              Line.Items[J].Y);
      end
      else if Box is THwpObjectBox then
      begin
        if Frame is THwpPage then
          Here.Story := HwpStoryOf(THwpObjectBox(Box).Control.Para);
        WalkObject(THwpObjectBox(Box), Here, Box.X, Box.Y);
      end;
    end;
  end;

var
  Corner: THwpSpot;
begin
  if Length(FPages) <> FLayout.PageCount then
    SetLength(FPages, FLayout.PageCount);
  if (Page < 0) or (Page > High(FPages)) then Exit(nil);
  if FPages[Page] = nil then
  begin
    Found := nil;
    Count := 0;
    Corner := Default(THwpSpot);
    Corner.Area := -1;
    WalkFrame(FLayout.Pages[Page], Corner, 0, MaxInt);
    SetLength(Found, Count);
    FPages[Page] := Found;
  end;
  Result := FPages[Page];
end;

{ Lines }

function THwpPlaces.FindOn(Page: Integer; const Place: THwpPlace; out Spot: THwpSpot): Boolean;
var
  List: THwpSpots;
  I: Integer;
begin
  Result := False;
  List := GetSpots(Page);
  for I := 0 to High(List) do
    if (List[I].Kind = hsLine) and (List[I].Line.Para = Place.Para) and
      (List[I].Line.Start <= Place.Index) and ((Place.Index < List[I].Line.Finish) or
      List[I].Line.IsLast and (Place.Index = List[I].Line.Finish)) then
    begin
      Spot := List[I];
      Exit(True);
    end;
end;

function THwpPlaces.FindLine(const Place: THwpPlace; var Page: Integer;
  out Spot: THwpSpot): Boolean;
var
  I, First: Integer;
begin
  First := EnsureRange(Page, 0, FLayout.PageCount - 1);
  { The nearest page, since headers and the heads of tables are on many }
  for I := 0 to FLayout.PageCount - 1 do
  begin
    if First + I < FLayout.PageCount then
      if FindOn(First + I, Place, Spot) then
      begin
        Page := First + I;
        Exit(True);
      end;
    if (I > 0) and (First - I >= 0) then
      if FindOn(First - I, Place, Spot) then
      begin
        Page := First - I;
        Exit(True);
      end;
  end;
  Result := False;
end;

function THwpPlaces.CaretBox(const Place: THwpPlace; Page: Integer;
  out Box: THwpCaretBox): Boolean;
var
  Spot: THwpSpot;
  Size, Above, X, Y: Integer;
begin
  Box := Default(THwpCaretBox);
  Result := FindLine(Place, Page, Spot);
  if not Result then Exit;
  FLayout.Measure(Spot.Line);
  Size := FLayout.Document.Look(Place.Para.LookAt(Max(0, Place.Index - 1))).Height;
  Above := Round(Size * 0.85);
  X := Spot.Line.Places[EnsureRange(Place.Index - Spot.Line.Start, 0,
    High(Spot.Line.Places))];
  Y := Spot.Line.BaseOf(Above, Size - Above) - Above;
  Box.Page := Page;
  if Spot.IsTurned then
  begin
    Spot.ToPage(X, Y + Size, Box.X, Box.Y);
    Box.Width := Size;
  end
  else
  begin
    Spot.ToPage(X, Y, Box.X, Box.Y);
    Box.Height := Size;
  end;
end;

{ The place in a line that is nearest. X counts from the line. }
function THwpPlaces.IndexAt(const Spot: THwpSpot; X: Integer): Integer;
var
  I, N, Units, Before: Integer;
  Para: THwpPara;
begin
  FLayout.Measure(Spot.Line);
  Para := Spot.Line.Para;
  N := Spot.Line.Finish - Spot.Line.Start;
  I := 0;
  Before := 0;
  while I < N do
  begin
    Units := Max(1, Para.UnitsAt(Spot.Line.Start + I));
    if not FEditor.IsHidden(Para, Spot.Line.Start + I) then
    begin
      if X < (Spot.Line.Places[I] + Spot.Line.Places[Min(N, I + Units)]) div 2 then
        Exit(Spot.Line.Start + I);
      Before := I;
    end;
    Inc(I, Units);
  end;
  Result := Spot.Line.Finish;
  { The end of a line is the start of the next one, unless it is the last. }
  if not Spot.Line.IsLast then
    Result := Spot.Line.Start + Before;
end;

function THwpPlaces.PlaceAt(Page, X, Y: Integer; Story: THwpControl;
  out Place: THwpPlace): Boolean;
var
  List: THwpSpots;
  I, Area, LX, LY, Left, Cost, Least, Best, Try_: Integer;
begin
  List := GetSpots(Page);
  Area := -1;
  for I := High(List) downto 0 do
    if (List[I].Kind in [hsCell, hsText]) and (List[I].Story = Story) and List[I].Holds(X, Y) then
    begin
      Area := I;
      Break;
    end;
  Best := -1;
  for Try_ := 0 to 1 do
  begin
    Least := MaxInt;
    for I := 0 to High(List) do
    begin
      if (List[I].Kind <> hsLine) or (List[I].Story <> Story) or (List[I].Area <> Area) and
        (Try_ = 0) then Continue;
      List[I].ToLine(X, Y, LX, LY);
      { The columns first, then the lines in them }
      Left := Min(0, List[I].Line.ColumnX - List[I].Line.X);
      Cost := 0;
      if LX < Left then
        Cost := Min(100000, Left - LX) * 20
      else if LX > List[I].Width then
        Cost := Min(100000, LX - List[I].Width) * 20;
      if LY < 0 then
        Dec(Cost, LY)
      else if LY > List[I].Height then
        Inc(Cost, LY - List[I].Height);
      if Cost < Least then
      begin
        Least := Cost;
        Best := I;
      end;
    end;
    if Best >= 0 then Break;
  end;
  Result := Best >= 0;
  if not Result then Exit;
  List[Best].ToLine(X, Y, LX, LY);
  { Below a table is behind it. }
  if LY > List[Best].Height then
    for I := 0 to High(List[Best].Line.Items) do
      if List[Best].Line.Items[I] is THwpTableBox then
        LX := MaxInt;
  Place.Para := List[Best].Line.Para;
  Place.Index := Max(FEditor.StartOf(Place.Para), IndexAt(List[Best], LX));
end;

function THwpPlaces.NoteAt(Page, X, Y: Integer): THwpControl;
var
  List: THwpSpots;
  I: Integer;
begin
  Result := nil;
  List := GetSpots(Page);
  for I := 0 to High(List) do
    if (List[I].Kind = hsLine) and (List[I].Story is THwpText) and
      THwpText(List[I].Story).IsNote and List[I].Holds(X, Y, 200) then
      Exit(List[I].Story);
end;

function THwpPlaces.ObjectAt(Page, X, Y: Integer; Story: THwpControl;
  out Spot: THwpSpot): Boolean;
var
  List: THwpSpots;
  I: Integer;
  OnText: Boolean;
begin
  Result := False;
  List := GetSpots(Page);
  OnText := False;
  for I := High(List) downto 0 do
  begin
    if List[I].Story <> Story then Continue;
    { The inside of a box with text is for the caret, but not its edge. }
    if (List[I].Kind in [hsText, hsCell]) and List[I].Holds(X, Y, -300) then Exit;
    if (List[I].Kind = hsLine) and List[I].Holds(X, Y) then
      OnText := True;
    if (List[I].Kind = hsObject) and not (List[I].Control is THwpTable) and
      List[I].Holds(X, Y) then
    begin
      Spot := List[I];
      if not Spot.IsBehind then
        Exit(True);
      Result := True;
    end;
  end;
  if OnText then
    Result := False;
end;

function THwpPlaces.FindObject(Control: THwpObject; var Page: Integer;
  out Spot: THwpSpot): Boolean;
var
  I, J, Near: Integer;
  List: THwpSpots;
begin
  for I := 0 to 2 * FLayout.PageCount do
  begin
    { This page, the next one, the one before and so on }
    Near := (I + 1) div 2;
    if not Odd(I) then
      Near := -Near;
    Inc(Near, Page);
    if (Near < 0) or (Near >= FLayout.PageCount) then Continue;
    List := GetSpots(Near);
    for J := 0 to High(List) do
      if (List[J].Kind = hsObject) and (List[J].Control = Control) then
      begin
        Spot := List[J];
        Page := Near;
        Exit(True);
      end;
  end;
  Result := False;
end;

function THwpPlaces.EdgeAt(Page, X, Y, Near: Integer; Story: THwpControl; out Spot: THwpSpot;
  out IsColumn: Boolean; out Index: Integer): Boolean;
var
  List: THwpSpots;
  I: Integer;
begin
  List := GetSpots(Page);
  for I := High(List) downto 0 do
  begin
    if (List[I].Kind <> hsCell) or (List[I].Story <> Story) or List[I].IsTurned then Continue;
    Spot := List[I];
    if (Y >= Spot.Y - Near) and (Y <= Spot.Y + Spot.Height + Near) and
      (Abs(X - Spot.X - Spot.Width) <= Near) then
    begin
      IsColumn := True;
      Index := Spot.Cell.Col + Spot.Cell.ColSpan - 1;
      Exit(True);
    end;
    if (X > Spot.X + Near) and (X < Spot.X + Spot.Width - Near) and
      (Abs(Y - Spot.Y - Spot.Height) <= Near) then
    begin
      IsColumn := False;
      Index := Spot.Cell.Row + Spot.Cell.RowSpan - 1;
      Exit(True);
    end;
  end;
  Result := False;
end;

function THwpPlaces.LineStart(const Place: THwpPlace; Page: Integer): THwpPlace;
var
  Spot: THwpSpot;
begin
  Result := Place;
  if FindLine(Place, Page, Spot) then
    Result.Index := Max(FEditor.StartOf(Place.Para), Spot.Line.Start);
end;

function THwpPlaces.LineEnd(const Place: THwpPlace; Page: Integer): THwpPlace;
var
  Spot: THwpSpot;
begin
  Result := Place;
  if FindLine(Place, Page, Spot) then
    Result.Index := IndexAt(Spot, MaxInt);
end;

{ The first or the last line of a table in the line, when X is over one }
function THwpPlaces.InsideObject(Page: Integer; const Spot: THwpSpot; X: Integer; Down: Boolean;
  out Place: THwpPlace): Boolean;
var
  List: THwpSpots;
  I, J, Y: Integer;
begin
  Result := False;
  List := GetSpots(Page);
  for I := 0 to High(Spot.Line.Items) do
  begin
    if not (Spot.Line.Items[I] is THwpTableBox) then Continue;
    for J := 0 to High(List) do
    begin
      if (List[J].Kind <> hsObject) or List[J].IsTurned or
        (List[J].Control <> THwpTableBox(Spot.Line.Items[I]).Control) or
        (X < List[J].X) or (X > List[J].X + List[J].Width) then Continue;
      Y := List[J].Y + 100;
      if not Down then
        Y := List[J].Y + List[J].Height - 100;
      Exit(PlaceAt(Page, EnsureRange(X, List[J].X + 100, List[J].X + List[J].Width - 100), Y,
        Spot.Story, Place));
    end;
  end;
end;

function THwpPlaces.MoveLine(var Place: THwpPlace; Down: Boolean; X: Integer;
  var Page: Integer): Boolean;
var
  Spot, Next: THwpSpot;
  Where, Target: THwpPlace;
  Index, At, LX, LY: Integer;
  Cell, Beside: THwpCell;
  Table: THwpTable;
  Places: THwpInts;

  { The line of a paragraph with an index, and the place in it at X }
  function Go(Para: THwpPara; Index: Integer): Boolean;
  begin
    At := Page;
    Result := FindLine(HwpPlace(Para, Index), At, Next);
    if not Result then Exit;
    if InsideObject(At, Next, X, Down, Target) then
    begin
      Page := At;
      Exit;
    end;
    if Next.IsTurned <> Spot.IsTurned then
      LX := 0
    else if Next.IsTurned then
      Next.ToLine(Next.X, X, LX, LY)
    else
      Next.ToLine(X, Next.Y, LX, LY);
    Target := HwpPlace(Para, Max(FEditor.StartOf(Para), IndexAt(Next, LX)));
    Page := At;
  end;

begin
  Result := False;
  Where := Place;
  At := Page;
  if not FindLine(Where, At, Spot) then Exit;
  Page := At;
  while True do
  begin
    { In the same paragraph, then in the ones that follow }
    if Down and not Spot.Line.IsLast then
      Result := Go(Where.Para, Spot.Line.Finish)
    else if not Down and (Spot.Line.Start > 0) then
      Result := Go(Where.Para, Spot.Line.Start - 1);
    if not Result then
    begin
      Index := Where.Para.List.IndexOf(Where.Para);
      repeat
        Inc(Index, 2 * Ord(Down) - 1);
        if (Index < 0) or (Index >= Where.Para.List.Count) then Break;
        if Down then
          Result := Go(Where.Para.List[Index], 0)
        else
          Result := Go(Where.Para.List[Index], Length(Where.Para.List[Index].Text));
      until Result;
    end;
    if Result then
    begin
      Place := Target;
      Exit;
    end;
    { Out of a cell, to the one below or above }
    if Where.Para.List.Owner is THwpTable then
    begin
      Table := THwpTable(Where.Para.List.Owner);
      Cell := Table.CellOf(Where.Para.List);
      if Cell <> nil then
      begin
        Places := Table.ColumnPlaces;
        At := Page;
        Index := Cell.Col;
        if FindObject(Table, At, Next) and not Next.IsTurned then
          while (Index < Cell.Col + Cell.ColSpan - 1) and (Next.X + Places[Index + 1] < X) do
            Inc(Index);
        if Down then
          Beside := Table.CellAt(Cell.Row + Cell.RowSpan, Index)
        else
          Beside := Table.CellAt(Cell.Row - 1, Index);
        if (Beside <> nil) and (Beside <> Cell) and (Beside.List.Count > 0) then
        begin
          if Down then
            Result := Go(Beside.List[0], 0)
          else
            Result := Go(Beside.List[Beside.List.Count - 1],
              Length(Beside.List[Beside.List.Count - 1].Text));
          if Result then
          begin
            Place := Target;
            Exit;
          end;
        end;
      end;
    end
    else if (Where.Para.List.Owner = nil) then
    begin
      { The next section }
      Index := FEditor.SectionOf(Where.Para) + 2 * Ord(Down) - 1;
      if (Index < 0) or (Index > High(FLayout.Document.Sections)) then Exit;
      with FLayout.Document.Sections[Index] do
        if Down then
          Result := Go(List[0], 0)
        else
          Result := Go(List[List.Count - 1], Length(List[List.Count - 1].Text));
      if Result then
        Place := Target;
      Exit;
    end
    else if not (Where.Para.List.Owner is THwpObject) then
      { Notes and headers are left with the mouse. }
      Exit;
    { Around what it is in }
    Where := HwpPlace(Where.Para.List.Owner.Para, Where.Para.List.Owner.Para.PlaceOf(
      Where.Para.List.Owner));
    At := Page;
    if not FindLine(Where, At, Spot) then Exit;
    Page := At;
  end;
end;

procedure THwpPlaces.KeepTabs;
var
  Page, I, J, Width: Integer;
  List: THwpSpots;
  Line: THwpLineBox;
begin
  for Page := 0 to FLayout.PageCount - 1 do
  begin
    List := GetSpots(Page);
    for I := 0 to High(List) do
    begin
      if List[I].Kind <> hsLine then Continue;
      Line := List[I].Line;
      if not Line.Para.LinesStale or (Pos(#9, Line.Para.Text) = 0) then Continue;
      FLayout.Measure(Line);
      J := Line.Start;
      while J < Line.Finish do
      begin
        if (Line.Para.Text[J + 1] = #9) and (J + 8 <= Length(Line.Para.Text)) then
        begin
          Width := Max(0, Line.Places[Min(J + 8, Line.Finish) - Line.Start] -
            Line.Places[J - Line.Start]);
          Line.Para.Text[J + 2] := WideChar(Width and $FFFF);
          Line.Para.Text[J + 3] := WideChar(Width shr 16);
        end;
        Inc(J, Line.Para.UnitsAt(J));
      end;
    end;
  end;
end;

end.
