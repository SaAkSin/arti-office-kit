{ Places in text that is laid out: where the caret stands, which letter is at a point, and what a
  selection covers. All numbers are in the box of the text. }
unit Office.Slide.Caret;

{$mode objfpc}{$H+}

interface

uses
  SysUtils, Math, Office.Slide.Shapes, Office.Slide.Text;

type
  { From the upper end of the letters to the lower one }
  TCaretBar = record
    X1, Y1, X2, Y2: Double;
  end;
  { The corners of a box, x and y in turn }
  TTextQuad = array[0..7] of Double;
  TTextQuads = array of TTextQuad;

function CaretBarAt(const Layout: TTextLayout; Metrics: TSlideMetrics; Para, Offset: Integer;
  out Bar: TCaretBar): Boolean;
{ The place that is nearest to a point }
function PlaceNear(const Layout: TTextLayout; Metrics: TSlideMetrics; X, Y: Double; out Para,
  Offset: Integer): Boolean;
{ The line with a place, or -1. Between two lines it is the second one. }
function LineWith(const Layout: TTextLayout; Para, Offset: Integer): Integer;
{ The place in a line that is nearest to X, or to Y where the lines go down }
function PlaceInLine(const Layout: TTextLayout; Metrics: TSlideMetrics; Line: Integer;
  X, Y: Double; out Para, Offset: Integer): Boolean;
{ What lies between two places }
function QuadsBetween(const Layout: TTextLayout; Metrics: TSlideMetrics; Para1, Offset1, Para2,
  Offset2: Integer): TTextQuads;

implementation

{ How far from the start of a run its letter with this number of bytes before it is }
function AdvanceIn(const Run: TGlyphRun; Metrics: TSlideMetrics; Bytes: Integer): Double;
var
  Whole: Double;
begin
  if Bytes <= 0 then Exit(0);
  if Bytes >= Run.Count then
  begin
    { Blanks at the end of a line are not drawn. }
    Result := Run.Width;
    if Bytes > Run.Count then
      Result := Result + (Bytes - Run.Count) * Metrics.Measure(' ', Run.Style);
    Exit;
  end;
  if Length(Run.Text) <> Run.Count then
    Exit(Run.Width * Bytes / Run.Count);
  Whole := Metrics.Measure(Run.Text, Run.Style);
  if Whole <= 0 then
    Exit(Run.Width * Bytes / Run.Count);
  Result := Metrics.Measure(Copy(Run.Text, 1, Bytes), Run.Style) / Whole * Run.Width;
end;

function BarIn(const Layout: TTextLayout; const Run: TGlyphRun; Metrics: TSlideMetrics;
  Bytes: Integer): TCaretBar;
var
  Along, X, Y, Size: Double;
begin
  Size := Run.Style.Size;
  if (Layout.Vertical <> '') and (Run.Turn = 0) then
  begin
    { Upright letters below each other }
    Y := Run.Baseline - 0.8 * Size;
    if Bytes > 0 then
      Y := Y + Size;
    Result.X1 := Run.X + Run.Width;
    Result.X2 := Run.X;
    Result.Y1 := Y;
    Result.Y2 := Y;
  end
  else
  begin
    Along := AdvanceIn(Run, Metrics, Bytes);
    if Run.RightToLeft then
      Along := Run.Width - Along;
    X := Run.X;
    Y := Run.Baseline - 0.8 * Size;
    case Run.Turn of
      90:
        begin
          Result.X1 := X;
          Result.X2 := X - Size;
          Result.Y1 := Y + Along;
          Result.Y2 := Result.Y1;
        end;
      270:
        begin
          Result.X1 := X;
          Result.X2 := X + Size;
          Result.Y1 := Y - Along;
          Result.Y2 := Result.Y1;
        end;
    else
      Result.X1 := X + Along;
      Result.X2 := Result.X1;
      Result.Y1 := Run.Baseline - 0.95 * Size;
      Result.Y2 := Run.Baseline + 0.25 * Size;
    end;
  end;
  Result.X1 := Result.X1 + Layout.Insets.Left;
  Result.X2 := Result.X2 + Layout.Insets.Left;
  Result.Y1 := Result.Y1 + Layout.Insets.Top;
  Result.Y2 := Result.Y2 + Layout.Insets.Top;
end;

{ Where the caret is in a line without letters }
function EmptyBar(const Layout: TTextLayout; const Line: TTextLine): TCaretBar;
begin
  Result.X1 := Layout.Insets.Left + Line.Left;
  Result.X2 := Result.X1;
  Result.Y1 := Layout.Insets.Top + Line.Top;
  Result.Y2 := Result.Y1 + Line.Height;
end;

function LineWith(const Layout: TTextLayout; Para, Offset: Integer): Integer;
var
  I: Integer;
begin
  Result := -1;
  for I := 0 to High(Layout.Lines) do
    if (Layout.Lines[I].Para = Para) and
      ((Offset >= Layout.Lines[I].Start) or (Result < 0)) then
      Result := I;
end;

function BarInLine(const Layout: TTextLayout; Metrics: TSlideMetrics; Line,
  Offset: Integer): TCaretBar;
var
  I, Best: Integer;
begin
  Best := -1;
  with Layout.Lines[Line] do
  begin
    for I := 0 to High(Runs) do
    begin
      if Runs[I].IsBullet or (Runs[I].Count = 0) then Continue;
      if (Offset >= Runs[I].Start) and (Offset < Runs[I].Start + Runs[I].Count) then
        Exit(BarIn(Layout, Runs[I], Metrics, Offset - Runs[I].Start));
      { Else the last letters before it }
      if Best < 0 then
        Best := I
      else if (Runs[I].Start <= Offset) = (Runs[Best].Start <= Offset) then
      begin
        if (Runs[I].Start > Runs[Best].Start) = (Runs[I].Start <= Offset) then
          Best := I;
      end
      else if Runs[I].Start <= Offset then
        Best := I;
    end;
    if Best < 0 then
      Result := EmptyBar(Layout, Layout.Lines[Line])
    else
      Result := BarIn(Layout, Runs[Best], Metrics, Offset - Runs[Best].Start);
  end;
end;

function CaretBarAt(const Layout: TTextLayout; Metrics: TSlideMetrics; Para, Offset: Integer;
  out Bar: TCaretBar): Boolean;
var
  Line: Integer;
begin
  Bar := Default(TCaretBar);
  Line := LineWith(Layout, Para, Offset);
  Result := Line >= 0;
  if Result then
    Bar := BarInLine(Layout, Metrics, Line, Offset);
end;

{ Goes over all places of a line, and keeps the one that is nearest }
procedure Nearest(const Layout: TTextLayout; Metrics: TSlideMetrics; Line: Integer; X, Y: Double;
  OnlyAlong: Boolean; var Distance: Double; var Para, Offset: Integer);
var
  R, At: Integer;

  procedure Offer(const Bar: TCaretBar; Place: Integer);
  var
    DX, DY, Far: Double;
  begin
    if Layout.Vertical = '' then
    begin
      DX := Abs(X - Bar.X1);
      DY := Max(0, Max(Bar.Y1 - Y, Y - Bar.Y2));
      if OnlyAlong then
        DY := 0;
    end
    else
    begin
      DX := Max(0, Max(Min(Bar.X1, Bar.X2) - X, X - Max(Bar.X1, Bar.X2)));
      DY := Abs(Y - Bar.Y1);
      if OnlyAlong then
        DX := 0;
    end;
    Far := DX * DX + DY * DY;
    if Far >= Distance then Exit;
    Distance := Far;
    Para := Layout.Lines[Line].Para;
    Offset := Place;
  end;

begin
  with Layout.Lines[Line] do
  begin
    Offer(BarInLine(Layout, Metrics, Line, Start), Start);
    for R := 0 to High(Runs) do
    begin
      if Runs[R].IsBullet or (Runs[R].Count = 0) then Continue;
      At := 0;
      while At <= Runs[R].Count do
      begin
        { A break at the end of the line is behind the last place. }
        if Runs[R].Start + At <= Finish then
          Offer(BarIn(Layout, Runs[R], Metrics, At), Runs[R].Start + At);
        if At = Runs[R].Count then Break;
        if Length(Runs[R].Text) = Runs[R].Count then
          Inc(At, Max(1, ClusterLength(Runs[R].Text, At + 1)))
        else
          At := Runs[R].Count;
      end;
    end;
  end;
end;

{ The end of a line that goes on in the next one is the start of that one, so that the caret would
  jump there. The place before the last letter is taken. }
procedure StayInLine(const Layout: TTextLayout; Line: Integer; var Offset: Integer);
var
  R: Integer;
begin
  if (Line = High(Layout.Lines)) or (Layout.Lines[Line + 1].Para <> Layout.Lines[Line].Para) or
    (Offset < Layout.Lines[Line + 1].Start) then Exit;
  with Layout.Lines[Line] do
  begin
    Offset := Max(Start, Finish - 1);
    for R := High(Runs) downto 0 do
      if (Runs[R].Count > 0) and not Runs[R].IsBullet and (Offset >= Runs[R].Start) and
        (Offset < Runs[R].Start + Runs[R].Count) and (Length(Runs[R].Text) = Runs[R].Count) then
      begin
        while (Offset > Runs[R].Start) and
          (Byte(Runs[R].Text[Offset - Runs[R].Start + 1]) and $C0 = $80) do
          Dec(Offset);
        Break;
      end;
  end;
end;

function PlaceInLine(const Layout: TTextLayout; Metrics: TSlideMetrics; Line: Integer;
  X, Y: Double; out Para, Offset: Integer): Boolean;
var
  Distance: Double;
begin
  Para := 0;
  Offset := 0;
  Result := (Line >= 0) and (Line <= High(Layout.Lines));
  if not Result then Exit;
  Distance := 1E300;
  Nearest(Layout, Metrics, Line, X, Y, True, Distance, Para, Offset);
  StayInLine(Layout, Line, Offset);
end;

function PlaceNear(const Layout: TTextLayout; Metrics: TSlideMetrics; X, Y: Double; out Para,
  Offset: Integer): Boolean;
var
  I, Best: Integer;
  Distance, Far, X1, X2, Y1, DX, DY: Double;
  R: Integer;
begin
  Para := 0;
  Offset := 0;
  Result := Layout.Lines <> nil;
  if not Result then Exit;
  Distance := 1E300;
  if Layout.Vertical <> '' then
  begin
    for I := 0 to High(Layout.Lines) do
      Nearest(Layout, Metrics, I, X, Y, False, Distance, Para, Offset);
    Exit;
  end;
  { The nearest line comes first. Lines lie next to each other only in columns. }
  Best := 0;
  for I := 0 to High(Layout.Lines) do
    with Layout.Lines[I] do
    begin
      { The names of the line itself would change it. }
      X1 := Layout.Insets.Left + Left;
      X2 := X1;
      for R := 0 to High(Runs) do
      begin
        X1 := Min(X1, Layout.Insets.Left + Runs[R].X);
        X2 := Max(X2, Layout.Insets.Left + Runs[R].X + Runs[R].Width);
      end;
      Y1 := Layout.Insets.Top + Top;
      DX := Max(0, Max(X1 - X, X - X2));
      DY := Max(0, Max(Y1 - Y, Y - (Y1 + Height)));
      Far := DY * 1000 + DX;
      if Far < Distance then
      begin
        Distance := Far;
        Best := I;
      end;
    end;
  Result := PlaceInLine(Layout, Metrics, Best, X, Y, Para, Offset);
end;

function QuadsBetween(const Layout: TTextLayout; Metrics: TSlideMetrics; Para1, Offset1, Para2,
  Offset2: Integer): TTextQuads;
var
  L, R, From, Till: Integer;
  First, Last: TCaretBar;
  Upper, Lower, Swap: Double;
  Count: Integer;

  procedure Add(X1, Y1, X2, Y2, X3, Y3, X4, Y4: Double);
  begin
    SetLength(Result, Count + 1);
    Result[Count][0] := X1;
    Result[Count][1] := Y1;
    Result[Count][2] := X2;
    Result[Count][3] := Y2;
    Result[Count][4] := X3;
    Result[Count][5] := Y3;
    Result[Count][6] := X4;
    Result[Count][7] := Y4;
    Inc(Count);
  end;

begin
  Result := nil;
  Count := 0;
  for L := 0 to High(Layout.Lines) do
    with Layout.Lines[L] do
    begin
      if (Para < Para1) or (Para > Para2) then Continue;
      From := Start;
      Till := Finish;
      if Para = Para1 then
        From := Max(From, Offset1);
      if Para = Para2 then
        Till := Min(Till, Offset2);
      if From > Till then Continue;
      Upper := Layout.Insets.Top + Top;
      Lower := Upper + Height;
      for R := 0 to High(Runs) do
      begin
        if Runs[R].IsBullet or (Runs[R].Count = 0) or (Runs[R].Start >= Till) or
          (Runs[R].Start + Runs[R].Count <= From) then
          Continue;
        First := BarIn(Layout, Runs[R], Metrics, Max(0, From - Runs[R].Start));
        Last := BarIn(Layout, Runs[R], Metrics, Min(Runs[R].Count, Till - Runs[R].Start));
        if (Layout.Vertical = '') and (First.X1 > Last.X1) then
        begin
          Swap := First.X1;
          First.X1 := Last.X1;
          Last.X1 := Swap;
        end;
        if Layout.Vertical = '' then
          Add(First.X1, Upper, Last.X1, Upper, Last.X1, Lower, First.X1, Lower)
        else
          Add(First.X1, First.Y1, Last.X1, Last.Y1, Last.X2, Last.Y2, First.X2, First.Y2);
      end;
      { The end of a paragraph that belongs to the selection }
      if (Para < Para2) and ((L = High(Layout.Lines)) or (Layout.Lines[L + 1].Para <> Para)) and
        (Layout.Vertical = '') then
      begin
        Last := BarInLine(Layout, Metrics, L, Finish);
        Add(Last.X1, Upper, Last.X1 + Height * 0.25, Upper, Last.X1 + Height * 0.25, Lower,
          Last.X1, Lower);
      end;
    end;
end;

end.
