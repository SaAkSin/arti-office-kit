{ What lies on a page and is not part of its contents: marks for text, notes, drawings, pictures,
  links and the fields of forms. Making them, changing them, and drawing those that come without a
  look of their own. }
unit Office.Pdf.Notes;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Office.Pdf.Objects, Office.Pdf.Raster, Office.Pdf.Content, Office.Pdf.Text,
  Office.Pdf.Document;

type
  TPdfMark = (pmHighlight, pmUnderline, pmStrike, pmSquiggly);
  TPdfShape = (psBox, psEllipse, psLine, psArrow);

  TPdfRect = record
    X1, Y1, X2, Y2: Double;
    function Holds(X, Y: Double): Boolean;
    function Width: Double;
    function Height: Double;
  end;

  TPdfPoint = record
    X, Y: Double;
  end;
  TPdfPoints = array of TPdfPoint;

  TPdfNote = record
    Page, Index: Integer;
    { The number of the object, or 0 }
    Num: Integer;
    Kind: string;
    Text, Author, Date: string;
    Rect: TPdfRect;
    Color: TRgba;
    HasColor: Boolean;
    { The number of the note that it answers }
    ReplyTo: Integer;
    IsLocked: Boolean;
  end;
  TPdfNotes = array of TPdfNote;

  TPdfTextLook = record
    Family: string;
    Size: Double;
    Color: TRgba;
    IsBold, IsItalic: Boolean;
    { 0 is left, 1 is in the middle, and 2 is right. }
    Align: Integer;
  end;

  TPdfFieldKind = (fkText, fkCheck, fkRadio, fkCombo, fkList, fkButton, fkSignature);

  TPdfWidget = record
    Page, Num: Integer;
    Rect: TPdfRect;
    { For boxes that are ticked: the name of that state }
    OnState: string;
  end;

  TPdfField = record
    Num: Integer;
    Name: string;
    Kind: TPdfFieldKind;
    Value: string;
    { What is shown, and what is kept }
    Options, OptionValues: array of string;
    Flags, MaxLength: Integer;
    Widgets: array of TPdfWidget;
    function IsReadOnly: Boolean;
    function IsRequired: Boolean;
    function IsMultiLine: Boolean;
    function IsSecret: Boolean;
    { Text may be typed that is not in the list. }
    function IsOpenList: Boolean;
  end;
  TPdfFields = array of TPdfField;

const
  ffReadOnly = 1;
  ffRequired = 2;
  ffMultiLine = 1 shl 12;
  ffPassword = 1 shl 13;
  ffNoToggleOff = 1 shl 14;
  ffRadio = 1 shl 15;
  ffPushButton = 1 shl 16;
  ffCombo = 1 shl 17;
  ffEditCombo = 1 shl 18;
  ffComb = 1 shl 24;

function PdfRect(X1, Y1, X2, Y2: Double): TPdfRect;
function RectOf(Obj: TPdfObj): TPdfRect;
function TextLook(const Family: string; Size: Double; Color: TRgba): TPdfTextLook;

{ All of a page but popups, links and fields unless they are asked for }
function ReadNotes(Doc: TPdfDocument; Page: Integer; WithAll: Boolean = False): TPdfNotes;
{ The one on top at a place, or -1. In the space of the page. }
function NoteAt(const Notes: TPdfNotes; X, Y: Double): Integer;

{ These return the number of the new annotation. }
function AddMark(Doc: TPdfDocument; Page: Integer; Mark: TPdfMark; const Quads: TPdfQuads;
  Color: TRgba; const Text: string = ''): Integer;
function AddNote(Doc: TPdfDocument; Page: Integer; X, Y: Double; const Text: string;
  Color: TRgba): Integer;
function AddReply(Doc: TPdfDocument; Page, ToNum: Integer; const Text: string): Integer;
function AddTextBox(Doc: TPdfDocument; Page: Integer; const Rect: TPdfRect; const Text: string;
  const Look: TPdfTextLook): Integer;
function AddInk(Doc: TPdfDocument; Page: Integer; const Strokes: array of TPdfPoints;
  Color: TRgba; Width: Double): Integer;
{ For lines, the rectangle has the ends, in any order. }
function AddShape(Doc: TPdfDocument; Page: Integer; Shape: TPdfShape; const Rect: TPdfRect;
  Color: TRgba; Width: Double): Integer;
{ Picture is a number of an object, from AddPictureObject. }
function AddPictureNote(Doc: TPdfDocument; Page: Integer; const Rect: TPdfRect;
  Picture: Integer): Integer;
{ A signature that was drawn, in a box from 0 to 1 with up as the larger numbers }
function AddDrawnStamp(Doc: TPdfDocument; Page: Integer; const Rect: TPdfRect;
  const Strokes: array of TPdfPoints; Color: TRgba): Integer;
function AddLink(Doc: TPdfDocument; Page: Integer; const Rect: TPdfRect; const Uri: string;
  ToPage: Integer): Integer;

procedure DeleteNote(Doc: TPdfDocument; Page, Num: Integer);
procedure SetNoteRect(Doc: TPdfDocument; Page, Num: Integer; const Rect: TPdfRect);
procedure SetNoteText(Doc: TPdfDocument; Page, Num: Integer; const Text: string);
procedure SetNoteColor(Doc: TPdfDocument; Page, Num: Integer; Color: TRgba);
{ The font and the size of a text box }
function LookOfTextBox(Note: TPdfObj): TPdfTextLook;
procedure SetTextBox(Doc: TPdfDocument; Page, Num: Integer; const Text: string;
  const Look: TPdfTextLook);
{ Makes them part of the page. Links stay as they are. }
procedure FlattenPages(Doc: TPdfDocument; const List: TIntegers);

{ Raises an exception when the bytes are no picture. Gives the number of the object. }
function AddPictureObject(Pdf: TPdfFile; const Bytes: TBytes; out Width, Height: Integer): Integer;

function ReadFields(Doc: TPdfDocument): TPdfFields;
{ Value is a text, or the state of a box, with Off for none. }
procedure SetField(Doc: TPdfDocument; const Field: TPdfField; const Value: string);
{ The names must not be taken yet. Options are for lists, and the state for boxes. }
function AddField(Doc: TPdfDocument; Page: Integer; Kind: TPdfFieldKind; const Rect: TPdfRect;
  const Name: string; const Options: array of string; Flags: Integer = 0): Integer;
procedure DeleteWidget(Doc: TPdfDocument; Page, Num: Integer);
function FreeFieldName(const Fields: TPdfFields; const Prefix: string): string;
function HasXfa(Doc: TPdfDocument): Boolean;

{ The look for an annotation without one, or nil. IsLoose is for something that is only shown. }
function MakeLook(Pdf: TPdfFile; Note: TPdfObj; IsLoose: Boolean): TPdfObj;

implementation

uses
  Math, FPImage, FPReadPNG, FPReadGif, FPReadBMP, FPReadTiff, FPReadJPEG, Office.Pdf.Crypt,
  Office.Pdf.Embed, Office.Pdf.Images, Office.Pdf.Paint, Office.Pdf.Names, Office.Pdf.SysFonts;

{ Small helpers }

function TPdfRect.Holds(X, Y: Double): Boolean;
begin
  Result := (X >= X1) and (X <= X2) and (Y >= Y1) and (Y <= Y2);
end;

function TPdfRect.Width: Double;
begin
  Result := X2 - X1;
end;

function TPdfRect.Height: Double;
begin
  Result := Y2 - Y1;
end;

function PdfRect(X1, Y1, X2, Y2: Double): TPdfRect;
begin
  Result.X1 := Min(X1, X2);
  Result.Y1 := Min(Y1, Y2);
  Result.X2 := Max(X1, X2);
  Result.Y2 := Max(Y1, Y2);
end;

function RectOf(Obj: TPdfObj): TPdfRect;
begin
  Result := Default(TPdfRect);
  if Obj.Count >= 4 then
    Result := PdfRect(Obj[0].Num, Obj[1].Num, Obj[2].Num, Obj[3].Num);
end;

function RectObj(Pdf: TPdfFile; const R: TPdfRect): TPdfObj;
begin
  Result := Pdf.NewNumbers([R.X1, R.Y1, R.X2, R.Y2]);
end;

function TextLook(const Family: string; Size: Double; Color: TRgba): TPdfTextLook;
begin
  Result := Default(TPdfTextLook);
  Result.Family := Family;
  Result.Size := Size;
  Result.Color := Color;
end;

function ColorOf(Obj: TPdfObj; out Color: TRgba): Boolean;
var
  C, M, Y, K: Double;
begin
  Color := Rgba(0, 0, 0);
  Result := Obj.Count > 0;
  case Obj.Count of
    1: Color := Rgba(Obj[0].Num, Obj[0].Num, Obj[0].Num);
    3: Color := Rgba(Obj[0].Num, Obj[1].Num, Obj[2].Num);
    4:
      begin
        C := Obj[0].Num;
        M := Obj[1].Num;
        Y := Obj[2].Num;
        K := Obj[3].Num;
        Color := Rgba((1 - C) * (1 - K), (1 - M) * (1 - K), (1 - Y) * (1 - K));
      end;
  end;
end;

function ColorObj(Pdf: TPdfFile; Color: TRgba): TPdfObj;
begin
  Result := Pdf.NewNumbers([(Color and $FF) / 255, (Color shr 8 and $FF) / 255,
    (Color shr 16 and $FF) / 255]);
end;

{ Of the line around it. 0 is none. }
function BorderWidth(Note: TPdfObj): Double;
begin
  Result := 1;
  if Note.Get('BS').IsDict then
  begin
    if Note.Get('BS').Has('W') then
      Result := Note.Get('BS').Get('W').Num;
  end
  else if Note.Get('Border').Count >= 3 then
    Result := Note.Get('Border')[2].Num;
  Result := EnsureRange(Result, 0, 100);
end;

function DashOps(Note: TPdfObj): string;
var
  D: TPdfNumbers;
begin
  Result := '';
  if not Note.Get('BS').Get('S').IsName('D') then Exit;
  D := Note.Get('BS').Get('D').Numbers;
  if D = nil then
    D := TPdfNumbers.Create(3);
  Result := '[' + PdfNumbers(D) + '] 0 d'#10;
end;

{ An entry for what is written, such as "/Helv 12 Tf 0 g" }
function LookOfText(const Entry: string): TPdfTextLook;
var
  Dots: TFormatSettings;
  Parts: TStringArray;
  I: Integer;
  FontName: string;

  function V(Index: Integer): Double;
  begin
    Result := 0;
    if Index >= 0 then
      Result := StrToFloatDef(Parts[Index], 0, Dots);
  end;

begin
  Dots := DefaultFormatSettings;
  Dots.DecimalSeparator := '.';
  Result := TextLook('Helvetica', 0, Rgba(0, 0, 0));
  Parts := StringReplace(StringReplace(Entry, #10, ' ', [rfReplaceAll]), #13, ' ', [rfReplaceAll])
    .Split([' '], TStringSplitOptions.ExcludeEmpty);
  for I := 0 to High(Parts) do
    if (Parts[I] = 'Tf') and (I >= 2) then
    begin
      Result.Size := V(I - 1);
      FontName := Copy(Parts[I - 2], 2, 100);
      if FontName = 'Helv' then
        FontName := 'Helvetica'
      else if FontName = 'HeBo' then
        FontName := 'Helvetica-Bold'
      else if (FontName = 'TiRo') or (FontName = 'TiBo') then
        FontName := 'Times'
      else if (FontName = 'Cour') or (FontName = 'CoBo') then
        FontName := 'Courier'
      else if FontName = 'ZaDb' then
        FontName := 'ZapfDingbats';
      Result.IsBold := (Pos('Bold', FontName) > 0) or (Pos('Bo', FontName) = Length(FontName) - 1);
      Result.IsItalic := (Pos('Italic', FontName) > 0) or (Pos('Oblique', FontName) > 0);
      Result.Family := FontName;
      if Pos('-', FontName) > 1 then
        Result.Family := Copy(FontName, 1, Pos('-', FontName) - 1);
    end
    else if (Parts[I] = 'g') and (I >= 1) then
      Result.Color := Rgba(V(I - 1), V(I - 1), V(I - 1))
    else if (Parts[I] = 'rg') and (I >= 3) then
      Result.Color := Rgba(V(I - 3), V(I - 2), V(I - 1))
    else if (Parts[I] = 'k') and (I >= 4) then
      Result.Color := Rgba((1 - V(I - 4)) * (1 - V(I - 1)), (1 - V(I - 3)) * (1 - V(I - 1)),
        (1 - V(I - 2)) * (1 - V(I - 1)));
end;

{ The entries that a field has from those above it }
function FieldValue(Field: TPdfObj; const Key: string): TPdfObj;
var
  Guard: Integer;
begin
  Guard := 0;
  repeat
    Result := Field.Get(Key);
    if not Result.IsNull then Exit;
    Field := Field.Get('Parent');
    Inc(Guard);
  until not Field.IsDict or (Guard > 40);
end;

{ Looks }

type
  TLookMaker = class
  private
    FPdf: TPdfFile;
    FNote: TPdfObj;
    FIsLoose: Boolean;
    FRect: TPdfRect;
    FOps: string;
    FFonts: TPdfObj;
    FFontCount: Integer;
    procedure MakeMark;
    procedure MakeText;
    procedure MakeTextBox;
    procedure MakeShape;
    procedure MakeLine;
    procedure MakeInk;
    procedure MakePolygon;
    procedure MakeStamp;
    procedure MakeWidget;
    procedure WriteText(const Text: string; Look: TPdfTextLook; const Room: TPdfRect;
      Wraps, FromTop: Boolean);
    { The colors and the line. False when nothing is to be drawn. }
    function Style(out HasFill, HasLine: Boolean; out Width: Double): Boolean;
    procedure Paint(HasFill, HasLine: Boolean);
    procedure ArrowHead(X, Y, FromX, FromY, Width: Double; const Kind: string);
  public
    function Make: TPdfObj;
  end;

function TLookMaker.Style(out HasFill, HasLine: Boolean; out Width: Double): Boolean;
var
  C: TRgba;
begin
  Width := BorderWidth(FNote);
  HasFill := ColorOf(FNote.Get('IC'), C);
  if HasFill then
    FOps := FOps + PdfColorOps(C, False);
  ColorOf(FNote.Get('C'), C);
  HasLine := Width > 0;
  if HasLine then
    FOps := FOps + PdfColorOps(C, True) + PdfNumber(Width) + ' w'#10 + DashOps(FNote);
  Result := HasFill or HasLine;
end;

procedure TLookMaker.Paint(HasFill, HasLine: Boolean);
begin
  if HasFill and HasLine then
    FOps := FOps + 'B'#10
  else if HasFill then
    FOps := FOps + 'f'#10
  else
    FOps := FOps + 'S'#10;
end;

procedure TLookMaker.MakeMark;
var
  Q: TPdfNumbers;
  I, N, K: Integer;
  C: TRgba;
  Kind: string;
  X, Y, H, L, UX, UY, VX, VY, Step, T: Double;

  procedure Swap(A, B: Integer);
  var
    V: Double;
  begin
    V := Q[A];
    Q[A] := Q[B];
    Q[B] := V;
  end;

begin
  Kind := FNote.Get('Subtype').Str;
  if not ColorOf(FNote.Get('C'), C) then
    if Kind = 'Highlight' then
      C := Rgba(1, 0.87, 0.35);
  Q := FNote.Get('QuadPoints').Numbers;
  if Length(Q) < 8 then
    Q := TPdfNumbers.Create(FRect.X1, FRect.Y2, FRect.X2, FRect.Y2, FRect.X1, FRect.Y1, FRect.X2,
      FRect.Y1);
  FOps := FOps + PdfColorOps(C, Kind <> 'Highlight');
  for N := 0 to Length(Q) div 8 - 1 do
  begin
    I := N * 8;
    { Upper left, upper right, lower left, lower right is what programs write. What the standard
      says goes around. }
    if (Q[I + 2] - Q[I]) * (Q[I + 6] - Q[I + 4]) + (Q[I + 3] - Q[I + 1]) * (Q[I + 7] - Q[I + 5])
      < 0 then
    begin
      Swap(I + 4, I + 6);
      Swap(I + 5, I + 7);
    end;
    { The one with the letters above it }
    if (Q[I + 2] - Q[I]) * (Q[I + 1] - Q[I + 5]) - (Q[I + 3] - Q[I + 1]) * (Q[I] - Q[I + 4]) < 0
      then
      for K := 0 to 3 do
        Swap(I + K, I + 4 + K);
    if Kind = 'Highlight' then
    begin
      FOps := FOps + PdfNumbers([Q[I], Q[I + 1]]) + 'm ' + PdfNumbers([Q[I + 2], Q[I + 3]]) +
        'l ' + PdfNumbers([Q[I + 6], Q[I + 7]]) + 'l ' + PdfNumbers([Q[I + 4], Q[I + 5]]) +
        'l h f'#10;
      Continue;
    end;
    L := Sqrt(Sqr(Q[I + 6] - Q[I + 4]) + Sqr(Q[I + 7] - Q[I + 5]));
    H := Sqrt(Sqr(Q[I] - Q[I + 4]) + Sqr(Q[I + 1] - Q[I + 5]));
    if (L < 1E-6) or (H < 1E-6) then Continue;
    UX := (Q[I + 6] - Q[I + 4]) / L;
    UY := (Q[I + 7] - Q[I + 5]) / L;
    VX := (Q[I] - Q[I + 4]) / H;
    VY := (Q[I + 1] - Q[I + 5]) / H;
    FOps := FOps + PdfNumber(Max(0.5, H / 16)) + ' w'#10;
    if Kind = 'StrikeOut' then
      T := H * 0.42
    else
      T := H * 0.08;
    X := Q[I + 4] + VX * T;
    Y := Q[I + 5] + VY * T;
    FOps := FOps + PdfNumbers([X, Y]) + 'm'#10;
    if Kind = 'Squiggly' then
    begin
      Step := Max(H / 10, 0.8);
      K := 0;
      while (K + 1) * Step < L do
      begin
        Inc(K);
        T := Ord(Odd(K)) * Step;
        FOps := FOps + PdfNumbers([X + UX * K * Step + VX * T, Y + UY * K * Step + VY * T]) +
          'l'#10;
      end;
      FOps := FOps + 'S'#10;
    end
    else
      FOps := FOps + PdfNumbers([X + UX * L, Y + UY * L]) + 'l S'#10;
  end;
end;

{ A small sheet with lines }
procedure TLookMaker.MakeText;
var
  C: TRgba;
  X, Y: Double;
  P: TPdfPath;
begin
  if not ColorOf(FNote.Get('C'), C) then
    C := Rgba(1, 0.87, 0.35);
  { It has one size, wherever its rectangle ends. }
  FRect.X2 := FRect.X1 + 20;
  FRect.Y1 := FRect.Y2 - 20;
  X := FRect.X1;
  Y := FRect.Y1;
  P := Default(TPdfPath);
  P.Move(X + 3, Y + 18.5);
  P.Line(X + 17, Y + 18.5);
  P.Bend(X + 18.5, Y + 18.5, X + 18.5, Y + 17);
  P.Line(X + 18.5, Y + 7);
  P.Bend(X + 18.5, Y + 5.5, X + 17, Y + 5.5);
  P.Line(X + 9, Y + 5.5);
  P.Line(X + 5, Y + 1.5);
  P.Line(X + 5, Y + 5.5);
  P.Line(X + 3, Y + 5.5);
  P.Bend(X + 1.5, Y + 5.5, X + 1.5, Y + 7);
  P.Line(X + 1.5, Y + 17);
  P.Bend(X + 1.5, Y + 18.5, X + 3, Y + 18.5);
  P.Close;
  FOps := FOps + PdfColorOps(C, False) + '0.25 0.25 0.25 RG 1 w'#10 + PdfPathOps(P) + 'B'#10 +
    PdfNumbers([X + 5, Y + 14.5]) + 'm ' + PdfNumbers([X + 15, Y + 14.5]) + 'l ' +
    PdfNumbers([X + 5, Y + 11.8]) + 'm ' + PdfNumbers([X + 15, Y + 11.8]) + 'l ' +
    PdfNumbers([X + 5, Y + 9.1]) + 'm ' + PdfNumbers([X + 11.5, Y + 9.1]) + 'l S'#10;
end;

procedure TLookMaker.WriteText(const Text: string; Look: TPdfTextLook; const Room: TPdfRect;
  Wraps, FromTop: Boolean);
var
  Writer: TPdfWriter;
  Lines: TPdfLaidLines;
  LineHeight, Top, Size, Widest: Double;
begin
  if (Text = '') or (Room.Width <= 0) then Exit;
  Writer := TPdfWriter.Create(FPdf, Look.Family, Look.IsBold, Look.IsItalic);
  try
    Writer.IsLoose := FIsLoose;
    Inc(FFontCount);
    Writer.Prefix := 'AO' + AnsiChar(64 + FFontCount);
    Size := Look.Size;
    if Size <= 0 then
      if Wraps then
        Size := 12
      else
      begin
        { As large as there is room }
        Size := EnsureRange(Room.Height / (Writer.Ascent - Writer.Descent), 4, 12);
        Widest := Writer.WidthOf(Text) * Size;
        if Widest > Room.Width then
          Size := Max(4, Size * Room.Width / Widest);
      end;
    if Wraps then
      Lines := Writer.Lay(Text, Room.Width / Size)
    else
      Lines := Writer.Lay(StringReplace(Text, #10, ' ', [rfReplaceAll]));
    LineHeight := Size * (Writer.Ascent - Writer.Descent);
    if FromTop then
      Top := Room.Y2
    else
      Top := (Room.Y1 + Room.Y2 + LineHeight * Length(Lines)) / 2;
    FOps := FOps + 'q'#10 + PdfNumbers([Room.X1, Room.Y1, Room.Width, Room.Height]) +
      're W n'#10'1 0 0 1 ' + PdfNumbers([Room.X1, Top]) + 'cm'#10 +
      Writer.Block(Lines, Size, LineHeight, Room.Width, Look.Align, Look.Color) + 'Q'#10;
    if FFonts = nil then
      FFonts := FPdf.NewDict;
    Writer.Finish(FFonts);
  finally
    Writer.Free;
  end;
end;

procedure TLookMaker.MakeTextBox;
var
  Look: TPdfTextLook;
  C: TRgba;
  W: Double;
  Room: TPdfRect;
  Diff: TPdfNumbers;
begin
  Look := LookOfTextBox(FNote);
  Room := FRect;
  Diff := FNote.Get('RD').Numbers;
  if Length(Diff) = 4 then
    Room := PdfRect(Room.X1 + Diff[0], Room.Y1 + Diff[1], Room.X2 - Diff[2], Room.Y2 - Diff[3]);
  W := BorderWidth(FNote);
  if ColorOf(FNote.Get('C'), C) then
    FOps := FOps + PdfColorOps(C, False) + PdfNumbers([Room.X1, Room.Y1, Room.Width,
      Room.Height]) + 're f'#10;
  if W > 0 then
    FOps := FOps + PdfColorOps(Look.Color, True) + PdfNumber(W) + ' w'#10 +
      PdfNumbers([Room.X1 + W / 2, Room.Y1 + W / 2, Room.Width - W, Room.Height - W]) +
      're S'#10;
  WriteText(StringReplace(FNote.Get('Contents').Text, #13, #10, [rfReplaceAll]), Look,
    PdfRect(Room.X1 + W + 2, Room.Y1 + W, Room.X2 - W - 2, Room.Y2 - W - 1), True, True);
end;

procedure TLookMaker.MakeShape;
var
  HasFill, HasLine: Boolean;
  W: Double;
  P: TPdfPath;
  R: TPdfRect;
  Diff: TPdfNumbers;
begin
  if not Style(HasFill, HasLine, W) then Exit;
  R := FRect;
  Diff := FNote.Get('RD').Numbers;
  if Length(Diff) = 4 then
    R := PdfRect(R.X1 + Diff[0], R.Y1 + Diff[1], R.X2 - Diff[2], R.Y2 - Diff[3])
  else
    R := PdfRect(R.X1 + W / 2, R.Y1 + W / 2, Max(R.X1 + W / 2, R.X2 - W / 2),
      Max(R.Y1 + W / 2, R.Y2 - W / 2));
  P := Default(TPdfPath);
  if FNote.Get('Subtype').IsName('Circle') then
    P.Ellipse((R.X1 + R.X2) / 2, (R.Y1 + R.Y2) / 2, R.Width / 2, R.Height / 2)
  else
    P.Rect(R.X1, R.Y1, R.Width, R.Height);
  FOps := FOps + PdfPathOps(P);
  Paint(HasFill, HasLine);
end;

procedure TLookMaker.ArrowHead(X, Y, FromX, FromY, Width: Double; const Kind: string);
var
  L, UX, UY, S: Double;
begin
  L := Sqrt(Sqr(X - FromX) + Sqr(Y - FromY));
  if L < 1E-6 then Exit;
  UX := (X - FromX) / L;
  UY := (Y - FromY) / L;
  S := Max(6, Width * 4);
  if (Kind = 'OpenArrow') or (Kind = 'ClosedArrow') then
  begin
    FOps := FOps + PdfNumbers([X - UX * S - UY * S / 2, Y - UY * S + UX * S / 2]) + 'm ' +
      PdfNumbers([X, Y]) + 'l ' + PdfNumbers([X - UX * S + UY * S / 2, Y - UY * S - UX * S / 2]) +
      'l ';
    if Kind = 'ClosedArrow' then
      FOps := FOps + 'b'#10
    else
      FOps := FOps + 'S'#10;
  end;
end;

procedure TLookMaker.MakeLine;
var
  L: TPdfNumbers;
  C: TRgba;
  W: Double;
begin
  L := FNote.Get('L').Numbers;
  if Length(L) < 4 then Exit;
  ColorOf(FNote.Get('C'), C);
  W := Max(BorderWidth(FNote), 0.1);
  FOps := FOps + PdfColorOps(C, True) + PdfColorOps(C, False) + PdfNumber(W) + ' w 1 j'#10 +
    DashOps(FNote) + PdfNumbers([L[0], L[1]]) + 'm ' + PdfNumbers([L[2], L[3]]) + 'l S'#10 +
    '[] 0 d'#10;
  ArrowHead(L[0], L[1], L[2], L[3], W, FNote.Get('LE')[0].Str);
  ArrowHead(L[2], L[3], L[0], L[1], W, FNote.Get('LE')[1].Str);
end;

procedure TLookMaker.MakeInk;
var
  C: TRgba;
  I, K: Integer;
  P: TPdfNumbers;
begin
  ColorOf(FNote.Get('C'), C);
  FOps := FOps + PdfColorOps(C, True) + PdfNumber(Max(BorderWidth(FNote), 0.1)) +
    ' w 1 J 1 j'#10 + DashOps(FNote);
  for I := 0 to FNote.Get('InkList').Count - 1 do
  begin
    P := FNote.Get('InkList')[I].Numbers;
    if Length(P) < 2 then Continue;
    FOps := FOps + PdfNumbers([P[0], P[1]]) + 'm'#10;
    if Length(P) < 4 then
      FOps := FOps + PdfNumbers([P[0], P[1]]) + 'l'#10;
    { Curves from middle to middle look like a pen. }
    K := 2;
    while K + 3 < Length(P) do
    begin
      FOps := FOps + PdfNumbers([(P[K - 2] + 2 * P[K]) / 3, (P[K - 1] + 2 * P[K + 1]) / 3]) +
        PdfNumbers([(P[K] * 5 + P[K + 2]) / 6, (P[K + 1] * 5 + P[K + 3]) / 6]) +
        PdfNumbers([(P[K] + P[K + 2]) / 2, (P[K + 1] + P[K + 3]) / 2]) + 'c'#10;
      Inc(K, 2);
    end;
    if Length(P) >= 4 then
      FOps := FOps + PdfNumbers([P[High(P) - 1], P[High(P)]]) + 'l'#10;
    FOps := FOps + 'S'#10;
  end;
end;

procedure TLookMaker.MakePolygon;
var
  P: TPdfNumbers;
  K: Integer;
  HasFill, HasLine, IsClosed: Boolean;
  W: Double;
begin
  P := FNote.Get('Vertices').Numbers;
  if (Length(P) < 4) or not Style(HasFill, HasLine, W) then Exit;
  IsClosed := FNote.Get('Subtype').IsName('Polygon');
  FOps := FOps + PdfNumbers([P[0], P[1]]) + 'm'#10;
  K := 2;
  while K < High(P) do
  begin
    FOps := FOps + PdfNumbers([P[K], P[K + 1]]) + 'l'#10;
    Inc(K, 2);
  end;
  if IsClosed then
    FOps := FOps + 'h'#10;
  Paint(HasFill and IsClosed, HasLine);
end;

{ Stamps with a name, and no picture }
procedure TLookMaker.MakeStamp;
var
  C: TRgba;
  Text: string;
  Look: TPdfTextLook;
begin
  Text := FNote.Get('Name').Str;
  if Text = '' then
    Text := 'Draft';
  if not ColorOf(FNote.Get('C'), C) then
    C := Rgba(0.75, 0.1, 0.1);
  FOps := FOps + PdfColorOps(C, True) + '2 w'#10 + PdfNumbers([FRect.X1 + 2, FRect.Y1 + 2,
    FRect.Width - 4, FRect.Height - 4]) + 're S'#10;
  Look := TextLook('Helvetica', FRect.Height * 0.55, C);
  Look.IsBold := True;
  Look.Align := 1;
  WriteText(UpperCase(Text), Look, FRect, False, False);
end;

procedure TLookMaker.MakeWidget;
var
  Kind, Text, State, Sign: string;
  Look: TPdfTextLook;
  C, Line: TRgba;
  W, Side, Step: Double;
  Flags, I, P, From, Count, Limit: Integer;
  Room: TPdfRect;
  Options, V: TPdfObj;
  Path: TPdfPath;
  CX, CY, S: Double;
begin
  Kind := FieldValue(FNote, 'FT').Str;
  Flags := FieldValue(FNote, 'Ff').AsInt;
  W := 0;
  if FNote.Get('MK').Get('BC').Count > 0 then
    W := BorderWidth(FNote);
  if ColorOf(FNote.Get('MK').Get('BG'), C) then
    if (Kind = 'Btn') and (Flags and ffRadio <> 0) then
    begin
      Path := Default(TPdfPath);
      Path.Ellipse((FRect.X1 + FRect.X2) / 2, (FRect.Y1 + FRect.Y2) / 2,
        Min(FRect.Width, FRect.Height) / 2, Min(FRect.Width, FRect.Height) / 2);
      FOps := FOps + PdfColorOps(C, False) + PdfPathOps(Path) + 'f'#10;
    end
    else
      FOps := FOps + PdfColorOps(C, False) + PdfNumbers([FRect.X1, FRect.Y1, FRect.Width,
        FRect.Height]) + 're f'#10;
  if W > 0 then
  begin
    ColorOf(FNote.Get('MK').Get('BC'), Line);
    Path := Default(TPdfPath);
    if (Kind = 'Btn') and (Flags and ffRadio <> 0) then
      Path.Ellipse((FRect.X1 + FRect.X2) / 2, (FRect.Y1 + FRect.Y2) / 2,
        (Min(FRect.Width, FRect.Height) - W) / 2, (Min(FRect.Width, FRect.Height) - W) / 2)
    else
      Path.Rect(FRect.X1 + W / 2, FRect.Y1 + W / 2, FRect.Width - W, FRect.Height - W);
    FOps := FOps + PdfColorOps(Line, True) + PdfNumber(W) + ' w'#10 + PdfPathOps(Path) + 'S'#10;
  end;
  V := FieldValue(FNote, 'DA');
  if V.IsNull then
    V := FPdf.Trailer.Get('Root').Get('AcroForm').Get('DA');
  Look := LookOfText(V.Str);
  Look.Align := EnsureRange(FieldValue(FNote, 'Q').AsInt, 0, 2);
  Side := W + 2;
  Room := PdfRect(FRect.X1 + Side, FRect.Y1 + W, Max(FRect.X1 + Side, FRect.X2 - Side),
    FRect.Y2 - W);
  if Kind = 'Btn' then
  begin
    if Flags and ffPushButton <> 0 then
    begin
      Look.Align := 1;
      WriteText(FNote.Get('MK').Get('CA').Text, Look, Room, False, False);
      Exit;
    end;
    State := FNote.Get('AS').Str;
    if (State = '') or (State = 'Off') then Exit;
    Sign := FNote.Get('MK').Get('CA').Str;
    CX := (FRect.X1 + FRect.X2) / 2;
    CY := (FRect.Y1 + FRect.Y2) / 2;
    S := Min(FRect.Width, FRect.Height) - 2 * W;
    Path := Default(TPdfPath);
    if (Sign = 'l') or (Sign = '') and (Flags and ffRadio <> 0) then
    begin
      Path.Ellipse(CX, CY, S * 0.27, S * 0.27);
      FOps := FOps + PdfColorOps(Look.Color, False) + PdfPathOps(Path) + 'f'#10;
    end
    else if Sign = '8' then
    begin
      Path.Move(CX - S * 0.28, CY - S * 0.28);
      Path.Line(CX + S * 0.28, CY + S * 0.28);
      Path.Move(CX - S * 0.28, CY + S * 0.28);
      Path.Line(CX + S * 0.28, CY - S * 0.28);
      FOps := FOps + PdfColorOps(Look.Color, True) + PdfNumber(S * 0.1) + ' w'#10 +
        PdfPathOps(Path) + 'S'#10;
    end
    else if Sign = 'n' then
      FOps := FOps + PdfColorOps(Look.Color, False) + PdfNumbers([CX - S * 0.25, CY - S * 0.25,
        S * 0.5, S * 0.5]) + 're f'#10
    else
    begin
      Path.Move(CX - S * 0.3, CY + S * 0.02);
      Path.Line(CX - S * 0.08, CY - S * 0.24);
      Path.Line(CX + S * 0.32, CY + S * 0.28);
      FOps := FOps + PdfColorOps(Look.Color, True) + PdfNumber(S * 0.11) + ' w 1 J 1 j'#10 +
        PdfPathOps(Path) + 'S'#10;
    end;
    Exit;
  end;
  if (Kind <> 'Tx') and (Kind <> 'Ch') then Exit;
  V := FieldValue(FNote, 'V');
  if V.Kind = pkArray then
    V := V[0];
  if V.Kind = pkStream then
    Text := PdfTextOf(BytesToText(FPdf.Decode(V)))
  else
    Text := V.Text;
  Text := StringReplace(StringReplace(Text, #13#10, #10, [rfReplaceAll]), #13, #10,
    [rfReplaceAll]);
  if Kind = 'Ch' then
  begin
    Options := FieldValue(FNote, 'Opt');
    if Flags and ffCombo = 0 then
    begin
      { All that fits, with the chosen one marked }
      if Look.Size <= 0 then
        Look.Size := 12;
      Step := Look.Size * 1.2;
      S := Room.Y2;
      for I := Max(0, FieldValue(FNote, 'TI').AsInt) to Options.Count - 1 do
      begin
        if S <= Room.Y1 then Break;
        Sign := Options[I].Text;
        State := Sign;
        if Options[I].Kind = pkArray then
        begin
          State := Options[I][0].Text;
          Sign := Options[I][1].Text;
        end;
        if (Text <> '') and ((State = Text) or (Sign = Text)) then
          FOps := FOps + '0.6 0.75 0.85 rg ' + PdfNumbers([FRect.X1 + W, S - Step,
            FRect.Width - 2 * W, Step]) + 're f'#10;
        WriteText(Sign, Look, PdfRect(Room.X1, S - Step, Room.X2, S), False, False);
        S := S - Step;
      end;
      Exit;
    end;
    for I := 0 to Options.Count - 1 do
      if (Options[I].Kind = pkArray) and (Options[I][0].Text = Text) then
        Text := Options[I][1].Text;
  end
  else if Flags and ffPassword <> 0 then
  begin
    P := 1;
    Sign := '';
    while P <= Length(Text) do
    begin
      NextCode(Text, P);
      Sign := Sign + '*';
    end;
    Text := Sign;
  end;
  FOps := FOps + '/Tx BMC'#10;
  Limit := FieldValue(FNote, 'MaxLen').AsInt;
  if (Kind = 'Tx') and (Flags and ffComb <> 0) and (Limit > 0) then
  begin
    { A box for every letter }
    if Look.Size <= 0 then
      Look.Size := EnsureRange(FRect.Height * 0.7, 4, 12);
    P := 1;
    Count := 0;
    Look.Align := 1;
    Step := FRect.Width / Limit;
    while (P <= Length(Text)) and (Count < Limit) do
    begin
      From := P;
      NextCode(Text, P);
      WriteText(Copy(Text, From, P - From), Look, PdfRect(FRect.X1 + Count * Step, FRect.Y1,
        FRect.X1 + (Count + 1) * Step, FRect.Y2), False, False);
      Inc(Count);
    end;
  end
  else
    WriteText(Text, Look, Room, Flags and ffMultiLine <> 0, Flags and ffMultiLine <> 0);
  FOps := FOps + 'EMC'#10;
end;

function TLookMaker.Make: TPdfObj;
var
  Kind: string;
  Res, State: TPdfObj;
  Alpha: Double;
begin
  Kind := FNote.Get('Subtype').Str;
  FRect := RectOf(FNote.Get('Rect'));
  if (Kind = 'Highlight') or (Kind = 'Underline') or (Kind = 'StrikeOut') or (Kind = 'Squiggly')
    then
    MakeMark
  else if Kind = 'Text' then
  begin
    { An answer to another note is not on the page. }
    if FNote.Has('IRT') then Exit(nil);
    MakeText;
  end
  else if Kind = 'FreeText' then
    MakeTextBox
  else if (Kind = 'Square') or (Kind = 'Circle') then
    MakeShape
  else if Kind = 'Line' then
    MakeLine
  else if Kind = 'Ink' then
    MakeInk
  else if (Kind = 'Polygon') or (Kind = 'PolyLine') then
    MakePolygon
  else if Kind = 'Stamp' then
    MakeStamp
  else if Kind = 'Widget' then
    MakeWidget
  else
    Exit(nil);
  if (FOps = '') and (Kind <> 'Widget') then Exit(nil);
  Res := FPdf.NewDict;
  if FFonts <> nil then
    Res.Put('Font', FFonts);
  Alpha := FNote.Get('CA').Num(1);
  if (Alpha < 1) or (Kind = 'Highlight') then
  begin
    State := FPdf.NewDict('ExtGState');
    State.Put('ca', Alpha);
    State.Put('CA', Alpha);
    if Kind = 'Highlight' then
      State.PutName('BM', 'Multiply');
    Res.Put('ExtGState', FPdf.NewDict);
    Res.Get('ExtGState').Put('AOS', State);
    FOps := '/AOS gs'#10 + FOps;
  end;
  Result := FPdf.NewStream(TextToBytes(FOps));
  Result.PutName('Type', 'XObject');
  Result.PutName('Subtype', 'Form');
  Result.Put('BBox', RectObj(FPdf, FRect));
  Result.Put('Resources', Res);
  if Kind = 'Highlight' then
  begin
    State := FPdf.NewDict('Group');
    State.PutName('S', 'Transparency');
    Result.Put('Group', State);
  end;
end;

function MakeLook(Pdf: TPdfFile; Note: TPdfObj; IsLoose: Boolean): TPdfObj;
var
  Maker: TLookMaker;
begin
  Maker := TLookMaker.Create;
  try
    Maker.FPdf := Pdf;
    Maker.FNote := Note;
    Maker.FIsLoose := IsLoose;
    Result := Maker.Make;
  finally
    Maker.Free;
  end;
end;

{ For the painter: annotations without a look of their own }
function ShownLook(Note: TPdfObj): TPdfObj;
begin
  Result := MakeLook(Note.Owner, Note, True);
end;

{ Gives an annotation its look, after what it is made of has changed. }
procedure Refresh(Doc: TPdfDocument; Note: TPdfObj);
var
  Look, Looks: TPdfObj;
begin
  Look := MakeLook(Doc.Pdf, Note, False);
  if Look = nil then Exit;
  Looks := Doc.Pdf.NewDict;
  Looks.Put('N', Doc.Pdf.AddObject(Look));
  Note.Put('AP', Looks);
end;

{ Reading }

function ReadNotes(Doc: TPdfDocument; Page: Integer; WithAll: Boolean): TPdfNotes;
var
  List, Note: TPdfObj;
  I, N: Integer;
  Kind: string;
begin
  Result := nil;
  List := Doc[Page].Get('Annots');
  SetLength(Result, List.Count);
  N := 0;
  for I := 0 to List.Count - 1 do
  begin
    Note := List[I];
    if not Note.IsDict then Continue;
    Kind := Note.Get('Subtype').Str;
    if (Kind = 'Popup') or not WithAll and ((Kind = 'Link') or (Kind = 'Widget')) then Continue;
    if Note.Get('F').AsInt and 2 <> 0 then Continue;
    Result[N].Page := Page;
    Result[N].Index := I;
    if List.Items[I].Kind = pkRef then
      Result[N].Num := List.Items[I].Int;
    Result[N].Kind := Kind;
    Result[N].Text := StringReplace(Note.Get('Contents').Text, #13, #10, [rfReplaceAll]);
    Result[N].Author := Note.Get('T').Text;
    Result[N].Date := Note.Get('M').Str;
    if Result[N].Date = '' then
      Result[N].Date := Note.Get('CreationDate').Str;
    Result[N].Rect := RectOf(Note.Get('Rect'));
    { A note keeps its size. }
    if (Kind = 'Text') and (Note.Get('AP').Get('N').Kind <> pkStream) then
    begin
      Result[N].Rect.X2 := Result[N].Rect.X1 + 20;
      Result[N].Rect.Y1 := Result[N].Rect.Y2 - 20;
    end;
    Result[N].HasColor := ColorOf(Note.Get('C'), Result[N].Color);
    if Note.Raw('IRT').Kind = pkRef then
      Result[N].ReplyTo := Note.Raw('IRT').Int;
    Result[N].IsLocked := Note.Get('F').AsInt and (64 or 128) <> 0;
    Inc(N);
  end;
  SetLength(Result, N);
end;

function NoteAt(const Notes: TPdfNotes; X, Y: Double): Integer;
var
  I: Integer;
begin
  for I := High(Notes) downto 0 do
    if (Notes[I].ReplyTo = 0) and Notes[I].Rect.Holds(X, Y) then Exit(I);
  Result := -1;
end;

{ Making }

{ With what all of them have. The look is made by the caller. }
function NewNote(Doc: TPdfDocument; const Kind: string; const Rect: TPdfRect): TPdfObj;
begin
  Result := Doc.Pdf.NewDict('Annot');
  Result.PutName('Subtype', Kind);
  Result.Put('Rect', RectObj(Doc.Pdf, Rect));
  Result.PutInt('F', 4);
  Result.Put('M', Doc.Pdf.NewString(PdfDateNow));
  Result.Put('CreationDate', Doc.Pdf.NewString(PdfDateNow));
  Result.Put('NM', Doc.Pdf.NewString('ao-' + IntToHex(Random($7FFFFFFF), 8)));
end;

function PutOnPage(Doc: TPdfDocument; Page: Integer; Note: TPdfObj): Integer;
var
  Holder, List, Ref: TPdfObj;
begin
  Holder := Doc.EditPage(Page);
  Note.Put('P', Doc.Pdf.NewRef(Doc.PageNumber(Page)));
  List := Doc.Pdf.EditInside(Holder, 'Annots', pkArray);
  Ref := Doc.Pdf.AddObject(Note);
  List.Add(Ref);
  Result := Ref.Int;
end;

procedure PutBorder(Doc: TPdfDocument; Note: TPdfObj; Width: Double);
var
  Border: TPdfObj;
begin
  Border := Doc.Pdf.NewDict('Border');
  Border.Put('W', Width);
  Border.PutName('S', 'S');
  Note.Put('BS', Border);
end;

function AddMark(Doc: TPdfDocument; Page: Integer; Mark: TPdfMark; const Quads: TPdfQuads;
  Color: TRgba; const Text: string): Integer;
const
  Kinds: array[TPdfMark] of string = ('Highlight', 'Underline', 'StrikeOut', 'Squiggly');
  Names: array[TPdfMark] of string = ('형광펜', '밑줄', '취소선', '물결 밑줄');
var
  Note: TPdfObj;
  N: TPdfNumbers;
  I: Integer;
  R: TPdfRect;
begin
  if Quads = nil then Exit(0);
  N := nil;
  SetLength(N, Length(Quads) * 8);
  R := PdfRect(Quads[0].Left, Quads[0].Bottom, Quads[0].Right, Quads[0].Top);
  for I := 0 to High(Quads) do
  begin
    N[I * 8] := Quads[I].X[3];
    N[I * 8 + 1] := Quads[I].Y[3];
    N[I * 8 + 2] := Quads[I].X[2];
    N[I * 8 + 3] := Quads[I].Y[2];
    N[I * 8 + 4] := Quads[I].X[0];
    N[I * 8 + 5] := Quads[I].Y[0];
    N[I * 8 + 6] := Quads[I].X[1];
    N[I * 8 + 7] := Quads[I].Y[1];
    R := PdfRect(Min(R.X1, Quads[I].Left), Min(R.Y1, Quads[I].Bottom),
      Max(R.X2, Quads[I].Right), Max(R.Y2, Quads[I].Top));
  end;
  Doc.BeginStep(Names[Mark]);
  Note := NewNote(Doc, Kinds[Mark], PdfRect(R.X1 - 1, R.Y1 - 1, R.X2 + 1, R.Y2 + 1));
  Note.Put('C', ColorObj(Doc.Pdf, Color));
  Note.Put('QuadPoints', Doc.Pdf.NewNumbers(N));
  if Text <> '' then
    Note.PutText('Contents', Text);
  Refresh(Doc, Note);
  Result := PutOnPage(Doc, Page, Note);
  Doc.EndStep;
end;

function AddNote(Doc: TPdfDocument; Page: Integer; X, Y: Double; const Text: string;
  Color: TRgba): Integer;
var
  Note: TPdfObj;
begin
  Doc.BeginStep('메모');
  Note := NewNote(Doc, 'Text', PdfRect(X, Y - 20, X + 20, Y));
  { It does not turn or grow with the page. }
  Note.PutInt('F', 4 + 8 + 16);
  Note.PutText('Contents', Text);
  Note.PutName('Name', 'Comment');
  Note.Put('C', ColorObj(Doc.Pdf, Color));
  Refresh(Doc, Note);
  Result := PutOnPage(Doc, Page, Note);
  Doc.EndStep;
end;

function AddReply(Doc: TPdfDocument; Page, ToNum: Integer; const Text: string): Integer;
var
  Note, Look, Looks: TPdfObj;
begin
  Doc.BeginStep('답글');
  Note := NewNote(Doc, 'Text', RectOf(Doc.Pdf.Load(ToNum).Get('Rect')));
  Note.PutInt('F', 4 + 8 + 16);
  Note.PutText('Contents', Text);
  Note.Put('IRT', Doc.Pdf.NewRef(ToNum));
  Note.PutName('RT', 'R');
  { Programs draw their own sign for a note without a look. }
  Look := Doc.Pdf.NewStream(nil);
  Look.PutName('Type', 'XObject');
  Look.PutName('Subtype', 'Form');
  Look.Put('BBox', Doc.Pdf.NewNumbers([0, 0, 1, 1]));
  Looks := Doc.Pdf.NewDict;
  Looks.Put('N', Doc.Pdf.AddObject(Look));
  Note.Put('AP', Looks);
  Result := PutOnPage(Doc, Page, Note);
  Doc.EndStep;
end;

function TextEntry(const Look: TPdfTextLook): string;
begin
  Result := '/Helv ' + PdfNumber(Look.Size) + ' Tf ' + StringReplace(PdfColorOps(Look.Color,
    False), #10, '', []);
end;

procedure WriteTextLook(Note: TPdfObj; const Look: TPdfTextLook);
const
  Aligns: array[0..2] of string = ('left', 'center', 'right');
var
  Style: string;
begin
  Note.Put('DA', Note.Owner.NewString(TextEntry(Look)));
  Note.PutInt('Q', Look.Align);
  Style := 'font-family:' + Look.Family + ';font-size:' + PdfNumber(Look.Size) + 'pt;color:#' +
    IntToHex(Look.Color and $FF, 2) + IntToHex(Look.Color shr 8 and $FF, 2) +
    IntToHex(Look.Color shr 16 and $FF, 2) + ';text-align:' + Aligns[Look.Align];
  if Look.IsBold then
    Style := Style + ';font-weight:bold';
  if Look.IsItalic then
    Style := Style + ';font-style:italic';
  Note.PutText('DS', Style);
end;

function LookOfTextBox(Note: TPdfObj): TPdfTextLook;
var
  Part, Key, Value: string;
  P: Integer;
begin
  Result := LookOfText(Note.Get('DA').Str);
  if Result.Size <= 0 then
    Result.Size := 12;
  for Part in Note.Get('DS').Text.Split([';']) do
  begin
    P := Pos(':', Part);
    if P = 0 then Continue;
    Key := LowerCase(Trim(Copy(Part, 1, P - 1)));
    Value := Trim(Copy(Part, P + 1, MaxInt));
    if Key = 'font-family' then
      Result.Family := StringReplace(Value.Split([','])[0], '''', '', [rfReplaceAll])
    else if (Key = 'font-weight') and ((LowerCase(Value) = 'bold') or
      (StrToIntDef(Value, 0) >= 600)) then
      Result.IsBold := True
    else if (Key = 'font-style') and (LowerCase(Value) = 'italic') then
      Result.IsItalic := True;
  end;
  Result.Align := EnsureRange(Note.Get('Q').AsInt, 0, 2);
end;

function AddTextBox(Doc: TPdfDocument; Page: Integer; const Rect: TPdfRect; const Text: string;
  const Look: TPdfTextLook): Integer;
var
  Note: TPdfObj;
begin
  Doc.BeginStep('텍스트 상자');
  Note := NewNote(Doc, 'FreeText', Rect);
  Note.PutText('Contents', Text);
  Note.PutName('IT', 'FreeTextTypeWriter');
  PutBorder(Doc, Note, 0);
  WriteTextLook(Note, Look);
  Refresh(Doc, Note);
  Result := PutOnPage(Doc, Page, Note);
  Doc.EndStep;
end;

procedure SetTextBox(Doc: TPdfDocument; Page, Num: Integer; const Text: string;
  const Look: TPdfTextLook);
var
  Note: TPdfObj;
begin
  Doc.BeginStep('텍스트 상자');
  Note := Doc.Pdf.Edit(Num);
  Note.PutText('Contents', Text);
  Note.Remove('RC');
  Note.Put('M', Doc.Pdf.NewString(PdfDateNow));
  WriteTextLook(Note, Look);
  Refresh(Doc, Note);
  Doc.Touch(Page);
  Doc.EndStep;
end;

function BoundsOf(const Strokes: array of TPdfPoints): TPdfRect;
var
  I, K: Integer;
begin
  Result.X1 := 1E30;
  Result.Y1 := 1E30;
  Result.X2 := -1E30;
  Result.Y2 := -1E30;
  for I := 0 to High(Strokes) do
    for K := 0 to High(Strokes[I]) do
    begin
      Result.X1 := Min(Result.X1, Strokes[I][K].X);
      Result.Y1 := Min(Result.Y1, Strokes[I][K].Y);
      Result.X2 := Max(Result.X2, Strokes[I][K].X);
      Result.Y2 := Max(Result.Y2, Strokes[I][K].Y);
    end;
end;

function AddInk(Doc: TPdfDocument; Page: Integer; const Strokes: array of TPdfPoints;
  Color: TRgba; Width: Double): Integer;
var
  Note, List, Part: TPdfObj;
  R: TPdfRect;
  I, K: Integer;
begin
  R := BoundsOf(Strokes);
  if R.X1 > R.X2 then Exit(0);
  Doc.BeginStep('그리기');
  Note := NewNote(Doc, 'Ink', PdfRect(R.X1 - Width - 1, R.Y1 - Width - 1, R.X2 + Width + 1,
    R.Y2 + Width + 1));
  Note.Put('C', ColorObj(Doc.Pdf, Color));
  PutBorder(Doc, Note, Width);
  List := Doc.Pdf.NewArray;
  for I := 0 to High(Strokes) do
  begin
    if Strokes[I] = nil then Continue;
    Part := Doc.Pdf.NewArray;
    for K := 0 to High(Strokes[I]) do
    begin
      Part.Add(Strokes[I][K].X);
      Part.Add(Strokes[I][K].Y);
    end;
    List.Add(Part);
  end;
  Note.Put('InkList', List);
  Refresh(Doc, Note);
  Result := PutOnPage(Doc, Page, Note);
  Doc.EndStep;
end;

function AddShape(Doc: TPdfDocument; Page: Integer; Shape: TPdfShape; const Rect: TPdfRect;
  Color: TRgba; Width: Double): Integer;
const
  Kinds: array[TPdfShape] of string = ('Square', 'Circle', 'Line', 'Line');
var
  Note, Ends: TPdfObj;
  R: TPdfRect;
  Room: Double;
begin
  Doc.BeginStep('도형');
  R := PdfRect(Rect.X1, Rect.Y1, Rect.X2, Rect.Y2);
  if Shape in [psLine, psArrow] then
  begin
    Room := Width + 1;
    if Shape = psArrow then
      Room := Max(6, Width * 4) / 2 + Width + 1;
    R := PdfRect(R.X1 - Room, R.Y1 - Room, R.X2 + Room, R.Y2 + Room);
  end;
  Note := NewNote(Doc, Kinds[Shape], R);
  Note.Put('C', ColorObj(Doc.Pdf, Color));
  PutBorder(Doc, Note, Width);
  if Shape in [psLine, psArrow] then
  begin
    Note.Put('L', Doc.Pdf.NewNumbers([Rect.X1, Rect.Y1, Rect.X2, Rect.Y2]));
    if Shape = psArrow then
    begin
      Ends := Doc.Pdf.NewArray;
      Ends.Add(Doc.Pdf.NewName('None'));
      Ends.Add(Doc.Pdf.NewName('OpenArrow'));
      Note.Put('LE', Ends);
    end;
  end;
  Refresh(Doc, Note);
  Result := PutOnPage(Doc, Page, Note);
  Doc.EndStep;
end;

{ An annotation that is drawn by these operators, with its lower left corner at 0 }
function AddStamp(Doc: TPdfDocument; Page: Integer; const Rect: TPdfRect; const Ops: string;
  Res: TPdfObj): Integer;
var
  Note, Look, Looks: TPdfObj;
begin
  Note := NewNote(Doc, 'Stamp', Rect);
  Look := Doc.Pdf.NewStream(TextToBytes(Ops));
  Look.PutName('Type', 'XObject');
  Look.PutName('Subtype', 'Form');
  Look.Put('BBox', Doc.Pdf.NewNumbers([0, 0, Rect.Width, Rect.Height]));
  Look.Put('Resources', Res);
  Looks := Doc.Pdf.NewDict;
  Looks.Put('N', Doc.Pdf.AddObject(Look));
  Note.Put('AP', Looks);
  Result := PutOnPage(Doc, Page, Note);
end;

function AddPictureNote(Doc: TPdfDocument; Page: Integer; const Rect: TPdfRect;
  Picture: Integer): Integer;
var
  Res: TPdfObj;
begin
  Doc.BeginStep('이미지 삽입');
  Res := Doc.Pdf.NewDict;
  Res.Put('XObject', Doc.Pdf.NewDict);
  Res.Get('XObject').Put('Im', Doc.Pdf.NewRef(Picture));
  Result := AddStamp(Doc, Page, Rect, PdfNumbers([Rect.Width, 0, 0, Rect.Height, 0, 0]) +
    'cm /Im Do'#10, Res);
  Doc.EndStep;
end;

function AddDrawnStamp(Doc: TPdfDocument; Page: Integer; const Rect: TPdfRect;
  const Strokes: array of TPdfPoints; Color: TRgba): Integer;
var
  Ops: string;
  I, K: Integer;
begin
  Doc.BeginStep('서명');
  Ops := PdfColorOps(Color, True) + '1 J 1 j ' + PdfNumber(Max(0.8, Rect.Height / 28)) +
    ' w'#10;
  for I := 0 to High(Strokes) do
    for K := 0 to High(Strokes[I]) do
      if K = 0 then
        Ops := Ops + PdfNumbers([Strokes[I][K].X * Rect.Width, Strokes[I][K].Y * Rect.Height]) +
          'm'#10
      else
        Ops := Ops + PdfNumbers([Strokes[I][K].X * Rect.Width, Strokes[I][K].Y * Rect.Height]) +
          'l'#10;
  Ops := Ops + 'S'#10;
  Result := AddStamp(Doc, Page, Rect, Ops, Doc.Pdf.NewDict);
  Doc.EndStep;
end;

function AddLink(Doc: TPdfDocument; Page: Integer; const Rect: TPdfRect; const Uri: string;
  ToPage: Integer): Integer;
var
  Note, Action: TPdfObj;
  Place: TPdfPlace;
begin
  Doc.BeginStep('링크');
  Note := NewNote(Doc, 'Link', Rect);
  Note.Put('Border', Doc.Pdf.NewNumbers([0, 0, 0]));
  if Uri <> '' then
  begin
    Action := Doc.Pdf.NewDict('Action');
    Action.PutName('S', 'URI');
    Action.Put('URI', Doc.Pdf.NewString(Uri));
    Note.Put('A', Action);
  end
  else
  begin
    Place := Default(TPdfPlace);
    Place.Page := ToPage;
    Note.Put('Dest', Doc.NewDest(Place));
  end;
  Result := PutOnPage(Doc, Page, Note);
  Doc.EndStep;
end;

{ Changing }

procedure DeleteNote(Doc: TPdfDocument; Page, Num: Integer);
var
  Holder, List, Note: TPdfObj;
  I: Integer;
  Popup: Int64;
begin
  Doc.BeginStep('주석 삭제');
  Holder := Doc.EditPage(Page);
  List := Doc.Pdf.EditInside(Holder, 'Annots', pkArray);
  Popup := -1;
  if Doc.Pdf.Load(Num).Raw('Popup').Kind = pkRef then
    Popup := Doc.Pdf.Load(Num).Raw('Popup').Int;
  for I := List.Count - 1 downto 0 do
  begin
    if List.Items[I].Kind <> pkRef then Continue;
    Note := List[I];
    { With its answers and its window }
    if (List.Items[I].Int = Num) or (List.Items[I].Int = Popup) or
      (Note.Raw('IRT').Kind = pkRef) and (Note.Raw('IRT').Int = Num) or
      Note.Get('Subtype').IsName('Popup') and (Note.Raw('Parent').Kind = pkRef) and
      (Note.Raw('Parent').Int = Num) then
      List.Delete(I);
  end;
  Doc.EndStep;
end;

procedure SetNoteRect(Doc: TPdfDocument; Page, Num: Integer; const Rect: TPdfRect);
var
  Note, List, Ink: TPdfObj;
  Old: TPdfRect;
  SX, SY: Double;
  I, K: Integer;
const
  Places: array[0..3] of string = ('QuadPoints', 'Vertices', 'L', 'CL');

  function Moved(Values: TPdfObj): TPdfObj;
  var
    N: TPdfNumbers;
    P: Integer;
  begin
    N := Values.Numbers;
    P := 0;
    while P < High(N) do
    begin
      N[P] := Rect.X1 + (N[P] - Old.X1) * SX;
      N[P + 1] := Rect.Y1 + (N[P + 1] - Old.Y1) * SY;
      Inc(P, 2);
    end;
    Result := Doc.Pdf.NewNumbers(N);
  end;

begin
  Doc.BeginStep('주석 옮기기');
  Note := Doc.Pdf.Edit(Num);
  Old := RectOf(Note.Get('Rect'));
  SX := 1;
  SY := 1;
  if Old.Width > 0.01 then
    SX := Rect.Width / Old.Width;
  if Old.Height > 0.01 then
    SY := Rect.Height / Old.Height;
  Note.Put('Rect', RectObj(Doc.Pdf, Rect));
  for I := 0 to High(Places) do
    if Note.Get(Places[I]).Kind = pkArray then
      Note.Put(Places[I], Moved(Note.Get(Places[I])));
  if Note.Get('InkList').Kind = pkArray then
  begin
    List := Doc.Pdf.NewArray;
    Ink := Note.Get('InkList');
    for K := 0 to Ink.Count - 1 do
      List.Add(Moved(Ink[K]));
    Note.Put('InkList', List);
  end;
  Note.Put('M', Doc.Pdf.NewString(PdfDateNow));
  { Looks follow the rectangle by themselves. Those of texts and lines would be stretched. }
  if ((Abs(SX - 1) > 0.001) or (Abs(SY - 1) > 0.001)) and not
    Note.Get('Subtype').IsName('Stamp') then
    Refresh(Doc, Note);
  Doc.Touch(Page);
  Doc.EndStep;
end;

procedure SetNoteText(Doc: TPdfDocument; Page, Num: Integer; const Text: string);
var
  Note: TPdfObj;
begin
  Doc.BeginStep('메모 고치기');
  Note := Doc.Pdf.Edit(Num);
  Note.PutText('Contents', Text);
  Note.Remove('RC');
  Note.Put('M', Doc.Pdf.NewString(PdfDateNow));
  if Note.Get('Subtype').IsName('FreeText') then
    Refresh(Doc, Note);
  Doc.Touch(Page);
  Doc.EndStep;
end;

procedure SetNoteColor(Doc: TPdfDocument; Page, Num: Integer; Color: TRgba);
var
  Note: TPdfObj;
  Look: TPdfTextLook;
begin
  Doc.BeginStep('색');
  Note := Doc.Pdf.Edit(Num);
  if Note.Get('Subtype').IsName('FreeText') then
  begin
    Look := LookOfTextBox(Note);
    Look.Color := Color;
    WriteTextLook(Note, Look);
  end
  else
    Note.Put('C', ColorObj(Doc.Pdf, Color));
  if not Note.Get('Subtype').IsName('Stamp') then
    Refresh(Doc, Note);
  Doc.Touch(Page);
  Doc.EndStep;
end;

procedure FlattenPages(Doc: TPdfDocument; const List: TIntegers);
var
  I, K, N: Integer;
  Page, Notes, Note, Look, Kept, Form, Fields, Ref: TPdfObj;
  Ops, Name: string;
  Box, R, B: TPdfRect;
  M: TPdfMatrix;
  P: TPdfPath;
  V: TPdfNumbers;
  SX, SY: Double;
  Gone: TIntegers;
begin
  Doc.BeginStep('주석을 내용에 합치기');
  Gone := nil;
  for I := 0 to High(List) do
  begin
    Notes := Doc[List[I]].Get('Annots');
    if Notes.Count = 0 then Continue;
    Kept := Doc.Pdf.NewArray;
    Ops := '';
    for K := 0 to Notes.Count - 1 do
    begin
      Note := Notes[K];
      if Note.Get('Subtype').IsName('Link') then
      begin
        Kept.Add(Notes.Items[K]);
        Continue;
      end;
      if Note.Get('Subtype').IsName('Popup') or (Note.Get('F').AsInt and 34 <> 0) then Continue;
      if Note.Get('Subtype').IsName('Widget') and (Notes.Items[K].Kind = pkRef) then
      begin
        SetLength(Gone, Length(Gone) + 1);
        Gone[High(Gone)] := Notes.Items[K].Int;
      end;
      Look := NoteLook(Note);
      Ref := nil;
      if Look.Kind = pkStream then
      begin
        Ref := Note.Get('AP').Raw('N');
        if (Ref.Kind <> pkRef) or (Doc.Pdf.Resolve(Ref) <> Look) then
          Ref := nil;
        if Ref = nil then
          { One of several states, whose own reference is one step deeper }
          for N := 0 to Note.Get('AP').Get('N').Count - 1 do
            if Note.Get('AP').Get('N')[N] = Look then
              Ref := Note.Get('AP').Get('N').Items[N];
      end;
      if (Ref = nil) or (Ref.Kind <> pkRef) then
      begin
        Look := MakeLook(Doc.Pdf, Note, False);
        if Look = nil then Continue;
        Ref := Doc.Pdf.AddObject(Look);
      end;
      Box := RectOf(Look.Get('BBox'));
      M := UnitMatrix;
      V := Look.Get('Matrix').Numbers;
      if Length(V) = 6 then
        M := Matrix(V[0], V[1], V[2], V[3], V[4], V[5]);
      P := Default(TPdfPath);
      P.Rect(Box.X1, Box.Y1, Box.Width, Box.Height);
      P.Bounds(M, B.X1, B.Y1, B.X2, B.Y2);
      R := RectOf(Note.Get('Rect'));
      if (B.Width < 1E-6) or (B.Height < 1E-6) then Continue;
      SX := R.Width / B.Width;
      SY := R.Height / B.Height;
      if (Look.Get('Subtype').Str <> 'Form') and (Ref.Int > 0) then
        Doc.Pdf.Edit(Ref.Int).PutName('Subtype', 'Form');
      Name := Doc.AddResource(List[I], 'XObject', 'AOF', Doc.Pdf.NewRef(Ref.Int));
      Ops := Ops + 'q ' + PdfNumbers([SX, 0, 0, SY, R.X1 - B.X1 * SX, R.Y1 - B.Y1 * SY]) +
        'cm /' + Name + ' Do Q'#10;
    end;
    Page := Doc.EditPage(List[I]);
    if Kept.Count > 0 then
      Page.Put('Annots', Kept)
    else
      Page.Remove('Annots');
    if Ops <> '' then
      Doc.AddContents(List[I], Ops, True);
  end;
  { Fields without a place are of no use. }
  if (Gone <> nil) and (Length(List) = Doc.PageCount) then
  begin
    Form := Doc.Pdf.EditInside(Doc.Pdf.Edit(Doc.Pdf.Trailer.Raw('Root').Int), 'AcroForm', pkDict);
    Fields := Doc.Pdf.NewArray;
    Form.Put('Fields', Fields);
    Form.Remove('XFA');
  end;
  Doc.EndStep;
end;

{ Pictures }

function ReadImage(const Bytes: TBytes): TFPMemoryImage;
var
  Stream: TBytesStream;
  Reader: TFPCustomImageReader;
begin
  Reader := nil;
  if Length(Bytes) > 8 then
    if (Bytes[0] = $89) and (Bytes[1] = $50) then
      Reader := TFPReaderPNG.Create
    else if (Bytes[0] = Ord('G')) and (Bytes[1] = Ord('I')) then
      Reader := TFPReaderGif.Create
    else if (Bytes[0] = Ord('B')) and (Bytes[1] = Ord('M')) then
      Reader := TFPReaderBMP.Create
    else if (Bytes[0] in [Ord('I'), Ord('M')]) and (Bytes[1] = Bytes[0]) then
      Reader := TFPReaderTiff.Create;
  if Reader = nil then
    raise Exception.Create('읽을 수 없는 그림입니다');
  Result := TFPMemoryImage.Create(0, 0);
  Stream := TBytesStream.Create(Bytes);
  try
    try
      Result.LoadFromStream(Stream, Reader);
    except
      Result.Free;
      raise;
    end;
  finally
    Stream.Free;
    Reader.Free;
  end;
end;

function AddPictureObject(Pdf: TPdfFile; const Bytes: TBytes; out Width, Height: Integer): Integer;
var
  Image: TFPMemoryImage;
  Obj, Mask: TPdfObj;
  Data, Alpha: TBytes;
  X, Y, N, Parts: Integer;
  C: TFPColor;
  IsSolid: Boolean;
begin
  if (Length(Bytes) > 4) and (Bytes[0] = $FF) and (Bytes[1] = $D8) then
  begin
    { Goes in as it is }
    if not JpegSize(Bytes, Width, Height, Parts) then
      raise Exception.Create('읽을 수 없는 그림입니다');
    Obj := Pdf.NewStream(nil);
    Obj.SetData(Bytes, False);
    Obj.PutName('Filter', 'DCTDecode');
    case Parts of
      1: Obj.PutName('ColorSpace', 'DeviceGray');
      4:
        begin
          Obj.PutName('ColorSpace', 'DeviceCMYK');
          { Programs that write these files store them the other way round. }
          Obj.Put('Decode', Pdf.NewNumbers([1, 0, 1, 0, 1, 0, 1, 0]));
        end;
    else
      Obj.PutName('ColorSpace', 'DeviceRGB');
    end;
  end
  else
  begin
    Image := ReadImage(Bytes);
    try
      Width := Image.Width;
      Height := Image.Height;
      SetLength(Data, Width * Height * 3);
      SetLength(Alpha, Width * Height);
      IsSolid := True;
      N := 0;
      for Y := 0 to Height - 1 do
        for X := 0 to Width - 1 do
        begin
          C := Image.Colors[X, Y];
          Data[N * 3] := C.Red shr 8;
          Data[N * 3 + 1] := C.Green shr 8;
          Data[N * 3 + 2] := C.Blue shr 8;
          Alpha[N] := C.Alpha shr 8;
          IsSolid := IsSolid and (Alpha[N] = 255);
          Inc(N);
        end;
    finally
      Image.Free;
    end;
    Obj := Pdf.NewStream(Data);
    Obj.PutName('ColorSpace', 'DeviceRGB');
    if not IsSolid then
    begin
      Mask := Pdf.NewStream(Alpha);
      Mask.PutName('Type', 'XObject');
      Mask.PutName('Subtype', 'Image');
      Mask.PutInt('Width', Width);
      Mask.PutInt('Height', Height);
      Mask.PutInt('BitsPerComponent', 8);
      Mask.PutName('ColorSpace', 'DeviceGray');
      Obj.Put('SMask', Pdf.AddObject(Mask));
    end;
  end;
  Obj.PutName('Type', 'XObject');
  Obj.PutName('Subtype', 'Image');
  Obj.PutInt('Width', Width);
  Obj.PutInt('Height', Height);
  Obj.PutInt('BitsPerComponent', 8);
  Result := Pdf.AddObject(Obj).Int;
end;

{ Forms }

function TPdfField.IsReadOnly: Boolean;
begin
  Result := Flags and ffReadOnly <> 0;
end;

function TPdfField.IsRequired: Boolean;
begin
  Result := Flags and ffRequired <> 0;
end;

function TPdfField.IsMultiLine: Boolean;
begin
  Result := (Kind = fkText) and (Flags and ffMultiLine <> 0);
end;

function TPdfField.IsSecret: Boolean;
begin
  Result := (Kind = fkText) and (Flags and ffPassword <> 0);
end;

function TPdfField.IsOpenList: Boolean;
begin
  Result := (Kind = fkCombo) and (Flags and ffEditCombo <> 0);
end;

function OnStateOf(Widget: TPdfObj): string;
var
  Looks: TPdfObj;
  I: Integer;
begin
  Looks := Widget.Get('AP').Get('N');
  if Looks.Kind = pkDict then
    for I := 0 to Looks.Count - 1 do
      if Looks.Keys[I] <> 'Off' then Exit(Looks.Keys[I]);
  Result := Widget.Get('AS').Str;
  if (Result = '') or (Result = 'Off') then
    Result := 'Yes';
end;

function ReadFields(Doc: TPdfDocument): TPdfFields;
var
  N: Integer;
  { The page of every widget, by its number }
  Where: TIntegers;

  procedure Visit(Ref: TPdfObj; const Prefix: string; Depth: Integer);
  var
    Node, Kids, V, Opt: TPdfObj;
    Name, Kind: string;
    I, K, W: Integer;
    HasFields: Boolean;
    F: ^TPdfField;

    procedure AddWidget(Ref: TPdfObj);
    var
      Widget: TPdfObj;
    begin
      Widget := Doc.Pdf.Resolve(Ref);
      if (Ref.Kind <> pkRef) or (Ref.Int > High(Where)) or (Where[Ref.Int] = 0) then Exit;
      W := Length(F.Widgets);
      SetLength(F.Widgets, W + 1);
      F.Widgets[W].Page := Where[Ref.Int] - 1;
      F.Widgets[W].Num := Ref.Int;
      F.Widgets[W].Rect := RectOf(Widget.Get('Rect'));
      if F.Kind in [fkCheck, fkRadio] then
        F.Widgets[W].OnState := OnStateOf(Widget);
    end;

  begin
    Node := Doc.Pdf.Resolve(Ref);
    if not Node.IsDict or (Depth > 30) or (N > 20000) then Exit;
    Name := Prefix;
    if Node.Has('T') then
    begin
      if Name <> '' then
        Name := Name + '.';
      Name := Name + Node.Get('T').Text;
    end;
    Kids := Node.Get('Kids');
    HasFields := False;
    for I := 0 to Kids.Count - 1 do
      HasFields := HasFields or Kids[I].Has('T');
    if HasFields then
    begin
      for I := 0 to Kids.Count - 1 do
        Visit(Kids.Items[I], Name, Depth + 1);
      Exit;
    end;
    if Ref.Kind <> pkRef then Exit;
    if N = Length(Result) then
      SetLength(Result, N * 2 + 16);
    F := @Result[N];
    F^ := Default(TPdfField);
    F.Num := Ref.Int;
    F.Name := Name;
    F.Flags := FieldValue(Node, 'Ff').AsInt;
    F.MaxLength := FieldValue(Node, 'MaxLen').AsInt;
    Kind := FieldValue(Node, 'FT').Str;
    if Kind = 'Btn' then
    begin
      F.Kind := fkCheck;
      if F.Flags and ffPushButton <> 0 then
        F.Kind := fkButton
      else if F.Flags and ffRadio <> 0 then
        F.Kind := fkRadio;
    end
    else if Kind = 'Ch' then
    begin
      F.Kind := fkList;
      if F.Flags and ffCombo <> 0 then
        F.Kind := fkCombo;
    end
    else if Kind = 'Sig' then
      F.Kind := fkSignature
    else if Kind <> 'Tx' then
      Exit;
    V := FieldValue(Node, 'V');
    if V.Kind = pkArray then
      V := V[0];
    if V.Kind = pkName then
      F.Value := V.Str
    else if V.Kind = pkStream then
      F.Value := PdfTextOf(BytesToText(Doc.Pdf.Decode(V)))
    else
      F.Value := V.Text;
    F.Value := StringReplace(StringReplace(F.Value, #13#10, #10, [rfReplaceAll]), #13, #10,
      [rfReplaceAll]);
    Opt := FieldValue(Node, 'Opt');
    if F.Kind in [fkCombo, fkList] then
    begin
      SetLength(F.Options, Opt.Count);
      SetLength(F.OptionValues, Opt.Count);
      for K := 0 to Opt.Count - 1 do
        if Opt[K].Kind = pkArray then
        begin
          F.OptionValues[K] := Opt[K][0].Text;
          F.Options[K] := Opt[K][1].Text;
        end
        else
        begin
          F.Options[K] := Opt[K].Text;
          F.OptionValues[K] := F.Options[K];
        end;
    end;
    if Kids.Count = 0 then
      AddWidget(Ref)
    else
      for I := 0 to Kids.Count - 1 do
        AddWidget(Kids.Items[I]);
    if (F.Kind in [fkCheck, fkRadio]) and (F.Value = '') then
    begin
      F.Value := 'Off';
      for I := 0 to High(F.Widgets) do
        if Doc.Pdf.Load(F.Widgets[I].Num).Get('AS').Str = F.Widgets[I].OnState then
          F.Value := F.Widgets[I].OnState;
    end;
    Inc(N);
  end;

var
  I, K: Integer;
  List, Notes: TPdfObj;
  Loose: TPdfObj;
begin
  Result := nil;
  N := 0;
  List := Doc.Pdf.Trailer.Get('Root').Get('AcroForm').Get('Fields');
  Where := nil;
  Loose := nil;
  SetLength(Where, Doc.Pdf.Count);
  for I := 0 to Doc.PageCount - 1 do
  begin
    Notes := Doc[I].Get('Annots');
    for K := 0 to Notes.Count - 1 do
      if (Notes.Items[K].Kind = pkRef) and Notes[K].Get('Subtype').IsName('Widget') and
        (Notes.Items[K].Int <= High(Where)) then
      begin
        Where[Notes.Items[K].Int] := I + 1;
        if Notes[K].Has('T') and not Notes[K].Has('Parent') then
        begin
          if Loose = nil then
            Loose := Doc.Pdf.NewArray;
          Loose.Add(Notes.Items[K]);
        end;
      end;
  end;
  for I := 0 to List.Count - 1 do
    Visit(List.Items[I], '', 0);
  { Some files have fields on the pages only. }
  if Loose <> nil then
    for I := 0 to Loose.Count - 1 do
    begin
      K := 0;
      while (K < N) and (Result[K].Num <> Loose.Items[I].Int) do
        Inc(K);
      if K = N then
        Visit(Loose.Items[I], '', 0);
    end;
  SetLength(Result, N);
end;

function HasXfa(Doc: TPdfDocument): Boolean;
begin
  Result := Doc.Pdf.Trailer.Get('Root').Get('AcroForm').Has('XFA');
end;

{ The form of the file, to be changed }
function EditForm(Doc: TPdfDocument): TPdfObj;
begin
  Result := Doc.Pdf.EditInside(Doc.Pdf.Edit(Doc.Pdf.Trailer.Raw('Root').Int), 'AcroForm', pkDict);
end;

procedure SetField(Doc: TPdfDocument; const Field: TPdfField; const Value: string);
var
  Node, Widget, Look, Looks: TPdfObj;
  I: Integer;
  State: string;
begin
  Doc.BeginStep('양식 채우기');
  Node := Doc.Pdf.Edit(Field.Num);
  if Field.Kind in [fkCheck, fkRadio] then
    Node.PutName('V', Value)
  else if Value = '' then
    Node.Remove('V')
  else
    Node.PutText('V', StringReplace(Value, #10, #13, [rfReplaceAll]));
  Node.Remove('RV');
  if Field.Kind = fkList then
    Node.Remove('I');
  for I := 0 to High(Field.Widgets) do
  begin
    Widget := Doc.Pdf.Edit(Field.Widgets[I].Num);
    Doc.Touch(Field.Widgets[I].Page);
    if Field.Kind in [fkCheck, fkRadio] then
    begin
      State := 'Off';
      if Field.Widgets[I].OnState = Value then
        State := Value;
      Widget.PutName('AS', State);
      if (Widget.Get('AP').Get('N').Kind = pkDict) or (State = 'Off') then Continue;
      { Without a look of its own, it gets one for each state. }
      Looks := Doc.Pdf.NewDict;
      Looks.Put('N', Doc.Pdf.NewDict);
      Looks.Get('N').Put(State, Doc.Pdf.AddObject(MakeLook(Doc.Pdf, Widget, False)));
      Widget.Put('AP', Looks);
      Continue;
    end;
    Look := MakeLook(Doc.Pdf, Widget, False);
    if Look = nil then Continue;
    Looks := Doc.Pdf.NewDict;
    Looks.Put('N', Doc.Pdf.AddObject(Look));
    Widget.Put('AP', Looks);
  end;
  { The other form of the same data would win in some programs. }
  if HasXfa(Doc) then
    EditForm(Doc).Remove('XFA');
  Doc.EndStep;
end;

function FreeFieldName(const Fields: TPdfFields; const Prefix: string): string;
var
  N, I: Integer;
  Taken: Boolean;
begin
  N := 0;
  repeat
    Inc(N);
    Result := Prefix + IntToStr(N);
    Taken := False;
    for I := 0 to High(Fields) do
      Taken := Taken or (Fields[I].Name = Result);
  until not Taken;
end;

function AddField(Doc: TPdfDocument; Page: Integer; Kind: TPdfFieldKind; const Rect: TPdfRect;
  const Name: string; const Options: array of string; Flags: Integer): Integer;
var
  Widget, Form, Group, List, Look, Looks, Style, Res, Font: TPdfObj;
  I: Integer;
  State: string;
  Fields: TPdfFields;
  Parent: Integer;
begin
  Doc.BeginStep('필드 추가');
  Form := EditForm(Doc);
  if not Form.Has('DA') then
    Form.Put('DA', Doc.Pdf.NewString('/Helv 0 Tf 0 g'));
  Res := Doc.Pdf.EditInside(Doc.Pdf.EditInside(Form, 'DR', pkDict), 'Font', pkDict);
  if not Res.Has('Helv') then
  begin
    Font := Doc.Pdf.NewDict('Font');
    Font.PutName('Subtype', 'Type1');
    Font.PutName('BaseFont', 'Helvetica');
    Font.PutName('Encoding', 'WinAnsiEncoding');
    Res.Put('Helv', Doc.Pdf.AddObject(Font));
  end;
  Widget := NewNote(Doc, 'Widget', Rect);
  Widget.Remove('NM');
  Style := Doc.Pdf.NewDict;
  Style.Put('BC', Doc.Pdf.NewNumbers([0.4, 0.4, 0.4]));
  if Kind <> fkSignature then
    Style.Put('BG', Doc.Pdf.NewNumbers([1, 1, 1]));
  Widget.Put('MK', Style);
  PutBorder(Doc, Widget, 1);
  Widget.Put('DA', Doc.Pdf.NewString('/Helv 0 Tf 0 g'));
  Parent := 0;
  case Kind of
    fkText: Widget.PutName('FT', 'Tx');
    fkSignature: Widget.PutName('FT', 'Sig');
    fkCombo, fkList:
      begin
        Widget.PutName('FT', 'Ch');
        if Kind = fkCombo then
          Flags := Flags or ffCombo;
        List := Doc.Pdf.NewArray;
        for I := 0 to High(Options) do
          List.Add(Doc.Pdf.NewText(Options[I]));
        Widget.Put('Opt', List);
      end;
    fkCheck, fkRadio:
      begin
        State := 'Yes';
        if Length(Options) > 0 then
          State := Options[0];
        if Kind = fkRadio then
        begin
          Flags := Flags or ffRadio or ffNoToggleOff;
          Style.Put('CA', Doc.Pdf.NewString('l'));
          { Buttons with one name are one field. }
          Fields := ReadFields(Doc);
          for I := 0 to High(Fields) do
            if (Fields[I].Name = Name) and (Fields[I].Kind = fkRadio) then
              Parent := Fields[I].Num;
        end
        else
          Style.Put('CA', Doc.Pdf.NewString('4'));
        Widget.PutName('FT', 'Btn');
        Widget.PutInt('Ff', Flags);
        Looks := Doc.Pdf.NewDict;
        Looks.Put('N', Doc.Pdf.NewDict);
        Widget.PutName('AS', State);
        Look := MakeLook(Doc.Pdf, Widget, False);
        Looks.Get('N').Put(State, Doc.Pdf.AddObject(Look));
        Widget.PutName('AS', 'Off');
        Look := MakeLook(Doc.Pdf, Widget, False);
        Looks.Get('N').Put('Off', Doc.Pdf.AddObject(Look));
        Widget.Put('AP', Looks);
      end;
  end;
  List := Doc.Pdf.EditInside(Form, 'Fields', pkArray);
  if Kind = fkRadio then
  begin
    Widget.Remove('FT');
    Widget.Remove('Ff');
    if Parent = 0 then
    begin
      Group := Doc.Pdf.NewDict;
      Group.PutName('FT', 'Btn');
      Group.PutInt('Ff', Flags);
      Group.PutText('T', Name);
      Group.PutName('V', 'Off');
      Group.Put('Kids', Doc.Pdf.NewArray);
      Parent := Doc.Pdf.AddObject(Group).Int;
      List.Add(Doc.Pdf.NewRef(Parent));
    end;
    Widget.Put('Parent', Doc.Pdf.NewRef(Parent));
    Result := PutOnPage(Doc, Page, Widget);
    Doc.Pdf.EditInside(Doc.Pdf.Edit(Parent), 'Kids', pkArray).Add(Doc.Pdf.NewRef(Result));
  end
  else
  begin
    Widget.PutText('T', Name);
    if Flags <> 0 then
      Widget.PutInt('Ff', Flags);
    if Kind <> fkCheck then
      Refresh(Doc, Widget);
    Result := PutOnPage(Doc, Page, Widget);
    List.Add(Doc.Pdf.NewRef(Result));
  end;
  Doc.EndStep;
end;

procedure DeleteWidget(Doc: TPdfDocument; Page, Num: Integer);
var
  Child: Integer;

  { Out of the list of the one above, which goes, too, when it has nothing left }
  procedure Take(Num: Integer; Depth: Integer);
  var
    Node, Holder, List: TPdfObj;
    Parent, I: Integer;
  begin
    Node := Doc.Pdf.Load(Num);
    Parent := 0;
    if Node.Raw('Parent').Kind = pkRef then
    begin
      Parent := Node.Raw('Parent').Int;
      Holder := Doc.Pdf.Edit(Parent);
      List := Doc.Pdf.EditInside(Holder, 'Kids', pkArray);
    end
    else
      List := Doc.Pdf.EditInside(EditForm(Doc), 'Fields', pkArray);
    for I := List.Count - 1 downto 0 do
      if (List.Items[I].Kind = pkRef) and (List.Items[I].Int = Num) then
        List.Delete(I);
    if (Parent > 0) and (List.Count = 0) and (Depth < 30) then
      Take(Parent, Depth + 1);
  end;

begin
  Doc.BeginStep('필드 삭제');
  Child := Num;
  Take(Child, 0);
  DeleteNote(Doc, Page, Num);
  Doc.EndStep;
end;

initialization
  MissingLook := ShownLook;
end.
