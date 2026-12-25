unit Office.Hwp.Fonts;

{ How wide the letters of a document are, as Hancom Office places them, and which font of this
  computer draws them. }

{$mode delphi}{$H+}

interface

uses
  Office.Hwp.Types;

{ The number of a typeface, for HwpAdvance. The same name gives the same number. }
function HwpFaceNumber(const Name: string): Integer;
{ What a letter moves the pen by, in thousandths of its size. OwnWidth takes the marks that
  Hangul's own fonts make narrow as wide as the typeface has them. }
function HwpAdvance(Face: Integer; Code: LongWord; OwnWidth: Boolean = False): Integer;
{ The size of the letters of a script in a look: 100 for a point }
function HwpLetterSize(const Look: THwpLook; Script: THwpScript): Integer;
{ The whole way of a letter with its ratio and spacing. Hancom Office counts in quarters of a
  point's fiftieth, so 4 is the smallest step. }
function HwpLetterWidth(Advance, Size, Ratio, Spacing: Integer; IsSpace: Boolean): Integer;
{ A font for the name in a document: the one that a program with this family would take }
function HwpDrawnFont(const Name: string): string;

implementation

uses
  SysUtils, Classes, Math, Office.Hwp.FontTable;

type
  TFace = class
    Latin: array[32..126] of Word;
    Hangul: Integer;
    { Every page of 256 letters that has any widths }
    Pages: array[0..255] of array of Word;
    IsFixed: Boolean;
    procedure Load(const Source: THwpFace);
  end;

var
  Names: TStringList;
  Faces: array of TFace;
  Digits: array[Char] of Byte;

procedure TFace.Load(const Source: THwpFace);
var
  I, J, Code, Width: Integer;
begin
  Hangul := Source.Hangul;
  for I := 32 to 126 do
    Latin[I] := Digits[Source.Latin[(I - 32) * 2 + 1]] shl 6 + Digits[Source.Latin[(I - 32) * 2 + 2]];
  IsFixed := (Latin[Ord('i')] = Latin[Ord('W')]) and (Latin[Ord('i')] > 0);
  I := 1;
  while I + 5 <= Length(Source.Signs) do
  begin
    Code := Digits[Source.Signs[I]] shl 12 + Digits[Source.Signs[I + 1]] shl 6 +
      Digits[Source.Signs[I + 2]];
    Width := Digits[Source.Signs[I + 4]] shl 6 + Digits[Source.Signs[I + 5]];
    for J := Code to Code + Digits[Source.Signs[I + 3]] - 1 do
    begin
      if Pages[J shr 8] = nil then
        SetLength(Pages[J shr 8], 256);
      Pages[J shr 8][J and $FF] := Width;
    end;
    Inc(I, 6);
  end;
end;

function FindFace(const Name: string): Integer;
var
  I: Integer;
begin
  for I := 0 to High(HwpFaces) do
    if HwpFaces[I].Name = Name then
      Exit(I);
  Result := -1;
end;

function HasAny(const Name: string; const Parts: array of string): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(Parts) do
    if Pos(Parts[I], Name) > 0 then
      Exit(True);
  Result := False;
end;

function IsSerif(const Name: string): Boolean;
begin
  Result := HasAny(Name, ['명조', '바탕', '궁서', '해서', 'Batang', 'Myeong', 'Myungjo', 'Gungsuh',
    'Times', 'Serif', 'Poppy', 'Century', 'Garamond', 'Georgia', 'Cambria', 'Palatino', '순명',
    '예서', '송', '신문']) and not HasAny(Name, ['Sans Serif', '산세리프']);
end;

function HwpFaceNumber(const Name: string): Integer;
var
  I, Index: Integer;
  Face: string;
begin
  I := Names.IndexOf(Name);
  if I >= 0 then
    Exit(PtrInt(Names.Objects[I]));
  Face := Name;
  for I := 0 to High(HwpFaceAliases) do
    if HwpFaceAliases[I].Name = Name then
    begin
      Face := HwpFaceAliases[I].Face;
      Break;
    end;
  { All weights of this family are equally wide. }
  if Pos('KoPub', Name) = 1 then
    if HasAny(Name, ['바탕', 'Batang']) then
      Face := 'KoPubBatang'
    else
      Face := 'KoPubDotum';
  Index := FindFace(Face);
  if Index < 0 then
    if IsSerif(Name) then
      Index := FindFace('한양신명조')
    else
      Index := FindFace('한양중고딕');
  Index := Max(Index, 0);
  if Faces[Index] = nil then
  begin
    Faces[Index] := TFace.Create;
    Faces[Index].Load(HwpFaces[Index]);
  end;
  Names.AddObject(Name, TObject(PtrInt(Index)));
  Result := Index;
end;

function IsWide(Code: LongWord): Boolean;
begin
  case Code of
    $1100..$115F, $2100..$27BF, $2E80..$D7A3, $F900..$FAFF, $FE30..$FE6F, $FF00..$FF60,
    $FFE0..$FFE6, $E000..$F8FF, $1F000..$3FFFF, $F0000..$10FFFF: Result := True;
  else
    Result := False;
  end;
end;

function HwpAdvance(Face: Integer; Code: LongWord; OwnWidth: Boolean): Integer;
var
  F: TFace;
begin
  F := Faces[Face];
  Result := 0;
  case Code of
    { Blanks are half as wide as Hangul whatever the font says. }
    $20, $A0: Exit(500);
    { A fixed blank is a quarter. }
    $2007: Exit(250);
    $21..$7E: Result := F.Latin[Code];
    $AC00..$D7A3: Result := F.Hangul;
  else
    if (Code < $10000) and (F.Pages[Code shr 8] <> nil) then
      Result := F.Pages[Code shr 8][Code and $FF];
  end;
  if Result = 0 then
    if IsWide(Code) then
      if F.Hangul > 0 then
        Exit(F.Hangul)
      else
        Exit(1000)
    else
      case Code of
        $300..$36F, $1160..$11FF, $200B..$200F, $FE00..$FE0F: Exit(0);
      else
        Result := 500;
      end;
  { These marks are as wide as Hangul in the tables of many fonts, but not in Hangul's own. }
  if (Result >= 1000) and not F.IsFixed and not OwnWidth then
    case Code of
      $B7, $2018, $2019, $2027: Result := 300;
      $201A..$201F, $2023, $2024: Result := 500;
    end;
end;

function HwpLetterSize(const Look: THwpLook; Script: THwpScript): Integer;
begin
  Result := Look.Height;
  if (Look.Sizes[Script] <> 100) and (Look.Sizes[Script] > 0) then
    Result := Round(Result * Look.Sizes[Script] / 100);
  if Look.Superscript or Look.Subscript then
    Result := Round(Result * 0.7);
end;

function HwpLetterWidth(Advance, Size, Ratio, Spacing: Integer; IsSpace: Boolean): Integer;
const
  Tiny = 1E-6;
var
  Step: Double;
  Units: Integer;
begin
  Units := Size div 4;
  Step := Advance * Units / 1000;
  if Ratio <= 0 then
    Ratio := 100;
  if IsSpace then
  begin
    Result := Trunc(Step + Tiny);
    if Ratio <> 100 then
      Result := Trunc(Result * Ratio / 100 + 0.5 + Tiny);
  end
  else if Ratio = 100 then
    Result := Trunc(Step + 0.5 + Tiny)
  else
    Result := Trunc(Step * Ratio / 100 + Tiny);
  if Spacing <> 0 then
  begin
    Step := Result * Spacing / 100;
    if Step < 0 then
      Dec(Result, Trunc(-Step + 0.5 + Tiny))
    else
      Inc(Result, Trunc(Step + 0.5 + Tiny));
  end;
  Result := Result * 4;
end;

function HwpDrawnFont(const Name: string): string;
begin
  { Hangul's own fonts have names that no other program knows. Their families decide. }
  if (Name = '') or HasAny(Name, ['한양', '신명', '#', '윤명조', '윤고딕', '명조', '고딕', '헤드라인',
    '휴먼', '산세리프', '시스템', '옥수수', '한겨레', '제목체', 'HY', 'HCI']) and
    not HasAny(Name, ['나눔', '맑은', 'Nanum', 'Apple']) then
  begin
    if IsSerif(Name) then
      Exit('바탕');
    if HasAny(Name, ['헤드라인', '견고딕', 'HeadLine']) then
      Exit('HY헤드라인M');
    Exit('돋움');
  end;
  Result := Name;
end;

procedure Prepare;
const
  Alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
var
  I: Integer;
begin
  for I := 1 to 64 do
    Digits[Alphabet[I]] := I - 1;
  Names := TStringList.Create;
  Names.CaseSensitive := True;
  Names.Sorted := True;
  SetLength(Faces, Length(HwpFaces));
end;

var
  FaceIndex: Integer;

initialization
  Prepare;
finalization
  for FaceIndex := 0 to High(Faces) do
    Faces[FaceIndex].Free;
  Names.Free;
end.
