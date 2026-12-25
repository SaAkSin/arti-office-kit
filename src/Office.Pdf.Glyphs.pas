{ The outlines of the glyphs of font files: TrueType and OpenType with their collections, CFF as it
  is within PDF files, and Type 1. Everything is measured in parts of the size of the font. }
unit Office.Pdf.Glyphs;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.Pdf.Raster;

type
  TGlyphFont = class
  private
    FNames: TFPHashList;
  protected
    { Fills the list of names with numbers of glyphs. }
    procedure ReadNames; virtual;
    procedure AddName(const Name: string; Glyph: Integer);
  public
    GlyphCount: Integer;
    destructor Destroy; override;
    { Adds the outline to Path, with up as the larger numbers. False when there is no such glyph. }
    function Outline(Glyph: Integer; var Path: TPdfPath): Boolean; virtual; abstract;
    { How far the next letter is, or a number below 0 when the font does not say it }
    function Advance(Glyph: Integer): Double; virtual;
    { -1 when there is none }
    function GlyphOfName(const Name: string): Integer; virtual;
    { By the codes that the font has itself, or -1 }
    function GlyphOfCode(Code: Integer): Integer; virtual;
    { 0 when there is none }
    function GlyphOfUnicode(Code: LongWord): Integer; virtual;
    function NameOfGlyph(Glyph: Integer): string; virtual;
  end;

  { CFF and Type 1 have programs that draw glyphs. }
  TCffFont = class(TGlyphFont)
  private type
    TIndex = record
      Count, First, OffSize, Offsets: Integer;
    end;
    TPrivate = record
      Subrs: TIndex;
      DefaultWidth, NominalWidth: Double;
      Matrix: TPdfMatrix;
    end;
  private
    FData: TBytes;
    FStrings, FGlobal, FChars: TIndex;
    FPrivates: array of TPrivate;
    FMatrix: TPdfMatrix;
    FSids: array of Word;
    FGlyphOfCid: array of Integer;
    FCodes: array[0..255] of Integer;
    FSelect: TBytes;
    FWidths: array of Double;
    function U8(At: Integer): Integer; inline;
    function U16(At: Integer): Integer; inline;
    function ReadIndex(var At: Integer): TIndex;
    function Item(const Index: TIndex; Number: Integer; out From, Till: Integer): Boolean;
    function StringOf(Sid: Integer): string;
    procedure ReadPrivate(At, Size: Integer; var P: TPrivate);
    procedure ReadCharset(At: Integer);
    procedure ReadEncoding(At: Integer);
    function Run(Glyph: Integer; var Path: TPdfPath; out Width: Double; DX, DY: Double;
      Depth: Integer): Boolean;
  protected
    procedure ReadNames; override;
  public
    { Whether its glyphs have numbers of a collection instead of names }
    IsCid: Boolean;
    { Raises an exception when it is no font. }
    constructor Create(const AData: TBytes; At: Integer = 0);
    function Outline(Glyph: Integer; var Path: TPdfPath): Boolean; override;
    function Advance(Glyph: Integer): Double; override;
    function GlyphOfCode(Code: Integer): Integer; override;
    function GlyphOfUnicode(Code: LongWord): Integer; override;
    function GlyphOfCid(Cid: Integer): Integer;
    function NameOfGlyph(Glyph: Integer): string; override;
  end;

  TType1Font = class(TGlyphFont)
  private
    FSubrs, FChars: array of string;
    FCharNames: array of string;
    FCodeNames: array[0..255] of string;
    FMatrix: TPdfMatrix;
    FIsStandard: Boolean;
    procedure ReadClear(const Text: string);
    procedure ReadSecret(const Text: string);
    function Run(Glyph: Integer; var Path: TPdfPath; out Width: Double; DX, DY: Double;
      Depth: Integer): Boolean;
  protected
    procedure ReadNames; override;
  public
    constructor Create(const AData: TBytes);
    function Outline(Glyph: Integer; var Path: TPdfPath): Boolean; override;
    function Advance(Glyph: Integer): Double; override;
    function GlyphOfCode(Code: Integer): Integer; override;
    function GlyphOfUnicode(Code: LongWord): Integer; override;
    function NameOfGlyph(Glyph: Integer): string; override;
  end;

  TOpenFont = class(TGlyphFont)
  private type
    TMap = record
      Platform_, Encoding, Offset, Format: Integer;
    end;
  private
    FData: TBytes;
    FHead, FLoca, FGlyf, FHmtx, FPost, FNameAt, FOs2: Integer;
    FLocaSize, FGlyfSize, FHmtxSize, FPostSize: Integer;
    FLongLoca: Boolean;
    FMetrics: Integer;
    FMaps: array of TMap;
    function U8(At: Integer): Integer; inline;
    function U16(At: Integer): Integer; inline;
    function S16(At: Integer): Integer; inline;
    function U32(At: Integer): Int64; inline;
    function Add(Glyph: Integer; var Path: TPdfPath; const M: TPdfMatrix; Depth: Integer): Boolean;
    function Lookup(const Map: TMap; Code: LongWord): Integer;
  protected
    procedure ReadNames; override;
  public
    UnitsPerEm: Integer;
    { With outlines as in CFF }
    Cff: TCffFont;
    Ascent, Descent: Double;
    { Index is for collections. Raises an exception when it is no font. }
    constructor Create(const AData: TBytes; Index: Integer = 0);
    destructor Destroy; override;
    function Outline(Glyph: Integer; var Path: TPdfPath): Boolean; override;
    function Advance(Glyph: Integer): Double; override;
    function GlyphOfUnicode(Code: LongWord): Integer; override;
    { By one table for codes, or 0 }
    function GlyphOfMap(Platform_, Encoding: Integer; Code: LongWord): Integer;
    function HasMap(Platform_, Encoding: Integer): Boolean;
    { Whichever table comes first }
    function GlyphOfAnyMap(Code: LongWord): Integer;
    { Names of the family and others by their number, in UTF-8 }
    function NameText(Id: Integer): TArray<string>;
    function Weight: Integer;
    function IsItalic: Boolean;
    property Data: TBytes read FData;
  end;

{ Nil when it is no font that is known }
function LoadGlyphFont(const Data: TBytes): TGlyphFont;
{ How many fonts a file has }
function FontsInFile(const Data: TBytes): Integer;

const
  { The names that CFF has for each number up to 390 }
  CffStandardCount = 391;

function CffStandardString(Index: Integer): string;
{ The name of a letter in the standard encoding of Adobe, or nothing }
function StandardEncodingName(Code: Integer): string;

implementation

uses
  Math, Office.Pdf.Names;

{$R-}{$Q-}

function LoadGlyphFont(const Data: TBytes): TGlyphFont;
var
  Tag: LongWord;
begin
  Result := nil;
  if Length(Data) < 8 then Exit;
  Tag := LongWord(Data[0]) shl 24 or LongWord(Data[1]) shl 16 or LongWord(Data[2]) shl 8 or Data[3];
  try
    case Tag of
      $00010000, $00020000, $74727565, $4F54544F, $74746366: Result := TOpenFont.Create(Data);
    else
      if (Data[0] = $80) or (Data[0] = Ord('%')) then
        Result := TType1Font.Create(Data)
      else if Data[0] = 1 then
        Result := TCffFont.Create(Data)
      else
        Result := TType1Font.Create(Data);
    end;
  except
    on E: Exception do
      Result := nil;
  end;
end;

function FontsInFile(const Data: TBytes): Integer;
begin
  Result := 1;
  if (Length(Data) > 12) and (Data[0] = Ord('t')) and (Data[1] = Ord('t')) and
    (Data[2] = Ord('c')) and (Data[3] = Ord('f')) then
    Result := Data[10] shl 8 or Data[11];
end;

{ TGlyphFont }

destructor TGlyphFont.Destroy;
begin
  FNames.Free;
  inherited;
end;

procedure TGlyphFont.ReadNames;
begin
end;

procedure TGlyphFont.AddName(const Name: string; Glyph: Integer);
begin
  if (Name <> '') and (Length(Name) < 256) and (FNames.FindIndexOf(Name) < 0) then
    FNames.Add(Name, Pointer(PtrInt(Glyph + 1)));
end;

function TGlyphFont.Advance(Glyph: Integer): Double;
begin
  Result := -1;
end;

function TGlyphFont.GlyphOfName(const Name: string): Integer;
begin
  if FNames = nil then
  begin
    FNames := TFPHashList.Create;
    ReadNames;
  end;
  if Length(Name) > 255 then Exit(-1);
  Result := Integer(PtrInt(FNames.Find(Name))) - 1;
end;

function TGlyphFont.GlyphOfCode(Code: Integer): Integer;
begin
  Result := -1;
end;

function TGlyphFont.GlyphOfUnicode(Code: LongWord): Integer;
begin
  Result := 0;
end;

function TGlyphFont.NameOfGlyph(Glyph: Integer): string;
begin
  Result := '';
end;

{ The programs of glyphs }

type
  { What both kinds of programs share }
  TPen = record
    X, Y: Double;
    IsOpen: Boolean;
    M: TPdfMatrix;
    DX, DY: Double;
  end;

procedure PenMove(var Pen: TPen; var Path: TPdfPath; DX, DY: Double);
var
  X, Y: Double;
begin
  if Pen.IsOpen then
    Path.Close;
  Pen.X := Pen.X + DX;
  Pen.Y := Pen.Y + DY;
  Pen.M.Apply(Pen.X + Pen.DX, Pen.Y + Pen.DY, X, Y);
  Path.Move(X, Y);
  Pen.IsOpen := True;
end;

procedure PenLine(var Pen: TPen; var Path: TPdfPath; DX, DY: Double);
var
  X, Y: Double;
begin
  if not Pen.IsOpen then
    PenMove(Pen, Path, 0, 0);
  Pen.X := Pen.X + DX;
  Pen.Y := Pen.Y + DY;
  Pen.M.Apply(Pen.X + Pen.DX, Pen.Y + Pen.DY, X, Y);
  Path.Line(X, Y);
end;

procedure PenCurve(var Pen: TPen; var Path: TPdfPath; A, B, C, D, E, F: Double);
var
  X1, Y1, X2, Y2, X3, Y3: Double;
begin
  if not Pen.IsOpen then
    PenMove(Pen, Path, 0, 0);
  Pen.X := Pen.X + A;
  Pen.Y := Pen.Y + B;
  Pen.M.Apply(Pen.X + Pen.DX, Pen.Y + Pen.DY, X1, Y1);
  Pen.X := Pen.X + C;
  Pen.Y := Pen.Y + D;
  Pen.M.Apply(Pen.X + Pen.DX, Pen.Y + Pen.DY, X2, Y2);
  Pen.X := Pen.X + E;
  Pen.Y := Pen.Y + F;
  Pen.M.Apply(Pen.X + Pen.DX, Pen.Y + Pen.DY, X3, Y3);
  Path.Curve(X1, Y1, X2, Y2, X3, Y3);
end;

{ With the places themselves }
procedure PenCurveTo(var Pen: TPen; var Path: TPdfPath; X1, Y1, X2, Y2, X3, Y3: Double);
begin
  Pen.X := 0;
  Pen.Y := 0;
  PenCurve(Pen, Path, X1, Y1, X2 - X1, Y2 - Y1, X3 - X2, Y3 - Y2);
end;

{ TCffFont }

function TCffFont.U8(At: Integer): Integer;
begin
  if (At >= 0) and (At < Length(FData)) then
    Result := FData[At]
  else
    Result := 0;
end;

function TCffFont.U16(At: Integer): Integer;
begin
  Result := U8(At) shl 8 or U8(At + 1);
end;

function TCffFont.ReadIndex(var At: Integer): TIndex;
var
  From, Till: Integer;
begin
  Result := Default(TIndex);
  Result.Count := U16(At);
  if Result.Count = 0 then
  begin
    Inc(At, 2);
    Exit;
  end;
  Result.OffSize := U8(At + 2);
  if not (Result.OffSize in [1..4]) then
    raise Exception.Create('The font has a broken list.');
  Result.Offsets := At + 3;
  Result.First := Result.Offsets + (Result.Count + 1) * Result.OffSize - 1;
  From := Result.Count - 1;
  if not Item(Result, From, From, Till) then
    raise Exception.Create('The font has a broken list.');
  At := Till;
end;

function TCffFont.Item(const Index: TIndex; Number: Integer; out From, Till: Integer): Boolean;

  function Offset(N: Integer): Integer;
  var
    I: Integer;
  begin
    Result := 0;
    for I := 0 to Index.OffSize - 1 do
      Result := Result shl 8 or U8(Index.Offsets + N * Index.OffSize + I);
  end;

begin
  From := 0;
  Till := 0;
  if (Number < 0) or (Number >= Index.Count) then Exit(False);
  From := Index.First + Offset(Number);
  Till := Index.First + Offset(Number + 1);
  Result := (From > 0) and (From <= Till) and (Till <= Length(FData));
end;

type
  TDictNumbers = array of Double;
  TDictEntry = record
    Key: Integer;
    Values: TDictNumbers;
  end;
  TDictEntries = array of TDictEntry;

function ReadDict(const Data: TBytes; At, Till: Integer): TDictEntries;
var
  Values: TDictNumbers;
  B, N, K: Integer;
  S: string;
  V: Double;
begin
  Result := nil;
  Values := nil;
  while At < Till do
  begin
    B := Data[At];
    Inc(At);
    if B <= 21 then
    begin
      if B = 12 then
      begin
        if At >= Till then Exit;
        B := 1200 + Data[At];
        Inc(At);
      end;
      SetLength(Result, Length(Result) + 1);
      Result[High(Result)].Key := B;
      Result[High(Result)].Values := Values;
      Values := nil;
      Continue;
    end;
    V := 0;
    if B = 28 then
    begin
      if At + 2 > Till then Exit;
      V := SmallInt(Data[At] shl 8 or Data[At + 1]);
      Inc(At, 2);
    end
    else if B = 29 then
    begin
      if At + 4 > Till then Exit;
      V := LongInt(LongWord(Data[At]) shl 24 or LongWord(Data[At + 1]) shl 16 or
        LongWord(Data[At + 2]) shl 8 or Data[At + 3]);
      Inc(At, 4);
    end
    else if B = 30 then
    begin
      S := '';
      N := 0;
      while (At < Till) and (N <> 15) do
      begin
        for K := 1 downto 0 do
        begin
          N := (Data[At] shr (4 * K)) and 15;
          case N of
            0..9: S := S + Chr(48 + N);
            10: S := S + '.';
            11: S := S + 'E';
            12: S := S + 'E-';
            14: S := S + '-';
            15: Break;
          end;
        end;
        Inc(At);
      end;
      Val(S, V, K);
      if K <> 0 then
        V := 0;
    end
    else if B in [32..246] then
      V := B - 139
    else if (B in [247..254]) and (At < Till) then
    begin
      if B < 251 then
        V := (B - 247) * 256 + Data[At] + 108
      else
        V := -(B - 251) * 256 - Data[At] - 108;
      Inc(At);
    end;
    SetLength(Values, Length(Values) + 1);
    Values[High(Values)] := V;
  end;
end;

function DictValue(const Dict: TDictEntries; Key, Index: Integer; Default_: Double): Double;
var
  I: Integer;
begin
  Result := Default_;
  for I := 0 to High(Dict) do
    if (Dict[I].Key = Key) and (Index < Length(Dict[I].Values)) then
      Result := Dict[I].Values[Index];
end;

function DictMatrix(const Dict: TDictEntries; const Default_: TPdfMatrix): TPdfMatrix;
var
  I: Integer;
begin
  Result := Default_;
  for I := 0 to High(Dict) do
    if (Dict[I].Key = 1207) and (Length(Dict[I].Values) = 6) then
      with Dict[I] do
        Result := Matrix(Values[0], Values[1], Values[2], Values[3], Values[4], Values[5]);
end;

function DictHas(const Dict: TDictEntries; Key: Integer): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(Dict) do
    if Dict[I].Key = Key then Exit(True);
  Result := False;
end;

constructor TCffFont.Create(const AData: TBytes; At: Integer);
var
  Names, Tops, Fonts: TIndex;
  Top, Sub: TDictEntries;
  From, Till, I, K, N, First, Place: Integer;
begin
  inherited Create;
  FData := AData;
  if At > 0 then
    FData := Copy(AData, At, Length(AData) - At);
  for I := 0 to 255 do
    FCodes[I] := -1;
  { Some files have bytes in front of the font. }
  Place := U8(2);
  if (U8(0) <> 1) or (Place < 4) then
    raise Exception.Create('Not a CFF font');
  Names := ReadIndex(Place);
  Tops := ReadIndex(Place);
  FStrings := ReadIndex(Place);
  FGlobal := ReadIndex(Place);
  if (Names.Count > 65535) or not Item(Tops, 0, From, Till) then
    raise Exception.Create('Not a CFF font');
  Top := ReadDict(FData, From, Till);
  Place := Round(DictValue(Top, 17, 0, 0));
  if (Place <= 0) or (Place >= Length(FData)) then
    raise Exception.Create('The font has no glyphs.');
  FChars := ReadIndex(Place);
  GlyphCount := FChars.Count;
  FMatrix := DictMatrix(Top, Matrix(0.001, 0, 0, 0.001, 0, 0));
  IsCid := DictHas(Top, 1230);
  SetLength(FWidths, GlyphCount);
  for I := 0 to GlyphCount - 1 do
    FWidths[I] := NaN;
  if IsCid then
  begin
    Place := Round(DictValue(Top, 1236, 0, 0));
    Fonts := ReadIndex(Place);
    SetLength(FPrivates, Fonts.Count);
    for I := 0 to Fonts.Count - 1 do
    begin
      FPrivates[I] := Default(TPrivate);
      FPrivates[I].Matrix := FMatrix;
      if not Item(Fonts, I, From, Till) then Continue;
      Sub := ReadDict(FData, From, Till);
      if DictHas(Sub, 1207) then
        if DictHas(Top, 1207) then
          FPrivates[I].Matrix := DictMatrix(Sub, UnitMatrix).Times(FMatrix)
        else
          FPrivates[I].Matrix := DictMatrix(Sub, FMatrix);
      ReadPrivate(Round(DictValue(Sub, 18, 1, 0)), Round(DictValue(Sub, 18, 0, 0)), FPrivates[I]);
    end;
    SetLength(FSelect, GlyphCount);
    Place := Round(DictValue(Top, 1237, 0, 0));
    if Place > 0 then
      if U8(Place) = 0 then
        for I := 0 to GlyphCount - 1 do
          FSelect[I] := U8(Place + 1 + I)
      else if U8(Place) = 3 then
      begin
        N := U16(Place + 1);
        for K := 0 to N - 1 do
        begin
          First := U16(Place + 3 + 3 * K);
          for I := First to Min(U16(Place + 6 + 3 * K), GlyphCount) - 1 do
            FSelect[I] := U8(Place + 5 + 3 * K);
        end;
      end;
  end
  else
  begin
    SetLength(FPrivates, 1);
    FPrivates[0] := Default(TPrivate);
    FPrivates[0].Matrix := FMatrix;
    ReadPrivate(Round(DictValue(Top, 18, 1, 0)), Round(DictValue(Top, 18, 0, 0)), FPrivates[0]);
  end;
  ReadCharset(Round(DictValue(Top, 15, 0, 0)));
  if not IsCid then
    ReadEncoding(Round(DictValue(Top, 16, 0, 0)));
end;

procedure TCffFont.ReadPrivate(At, Size: Integer; var P: TPrivate);
var
  Dict: TDictEntries;
  Place: Integer;
begin
  if (At <= 0) or (Size <= 0) or (At + Size > Length(FData)) then Exit;
  Dict := ReadDict(FData, At, At + Size);
  P.DefaultWidth := DictValue(Dict, 20, 0, 0);
  P.NominalWidth := DictValue(Dict, 21, 0, 0);
  Place := Round(DictValue(Dict, 19, 0, 0));
  if Place > 0 then
  begin
    Place := Place + At;
    try
      P.Subrs := ReadIndex(Place);
    except
      on E: Exception do
        P.Subrs := Default(TIndex);
    end;
  end;
end;

procedure TCffFont.ReadCharset(At: Integer);
var
  I, N, Sid, Format, Most: Integer;
begin
  SetLength(FSids, GlyphCount);
  if (At <= 2) and not IsCid then
  begin
    { The sets of Adobe. The first one is in the order of the strings. }
    for I := 0 to GlyphCount - 1 do
      case At of
        0: FSids[I] := Min(I, 228);
        1: FSids[I] := CffExpertCharset(I);
      else
        FSids[I] := CffExpertSubset(I);
      end;
    Exit;
  end;
  if At <= 2 then
    for I := 0 to GlyphCount - 1 do
      FSids[I] := I
  else
  begin
    Format := U8(At);
    Inc(At);
    I := 1;
    if Format = 0 then
      while (I < GlyphCount) and (At < Length(FData)) do
      begin
        FSids[I] := U16(At);
        Inc(At, 2);
        Inc(I);
      end
    else
      while (I < GlyphCount) and (At < Length(FData)) do
      begin
        Sid := U16(At);
        if Format = 1 then
        begin
          N := U8(At + 2);
          Inc(At, 3);
        end
        else
        begin
          N := U16(At + 2);
          Inc(At, 4);
        end;
        while (N >= 0) and (I < GlyphCount) do
        begin
          FSids[I] := Sid;
          Inc(Sid);
          Inc(I);
          Dec(N);
        end;
      end;
  end;
  if IsCid then
  begin
    Most := 0;
    for I := 0 to GlyphCount - 1 do
      Most := Max(Most, FSids[I]);
    SetLength(FGlyphOfCid, Most + 1);
    for I := GlyphCount - 1 downto 1 do
      FGlyphOfCid[FSids[I]] := I;
  end;
end;

procedure TCffFont.ReadEncoding(At: Integer);
var
  I, K, N, Code, Glyph, Format, Sid: Integer;
begin
  if At <= 1 then
  begin
    for I := 1 to GlyphCount - 1 do
      for K := 0 to 255 do
        if (At = 0) and (FSids[I] <> 0) and (StandardEncodingSid(K) = FSids[I]) then
          FCodes[K] := I;
    Exit;
  end;
  Format := U8(At);
  N := U8(At + 1);
  Inc(At, 2);
  if Format and $7F = 0 then
  begin
    for I := 1 to N do
    begin
      if I < GlyphCount then
        FCodes[U8(At)] := I;
      Inc(At);
    end;
  end
  else
  begin
    Glyph := 1;
    for I := 1 to N do
    begin
      Code := U8(At);
      for K := 0 to U8(At + 1) do
      begin
        if (Glyph < GlyphCount) and (Code < 256) then
          FCodes[Code] := Glyph;
        Inc(Glyph);
        Inc(Code);
      end;
      Inc(At, 2);
    end;
  end;
  if Format and $80 <> 0 then
  begin
    N := U8(At);
    for I := 0 to N - 1 do
    begin
      Sid := U16(At + 2 + 3 * I);
      for K := 1 to GlyphCount - 1 do
        if FSids[K] = Sid then
        begin
          FCodes[U8(At + 1 + 3 * I)] := K;
          Break;
        end;
    end;
  end;
end;

function TCffFont.StringOf(Sid: Integer): string;
var
  From, Till: Integer;
begin
  if Sid < CffStandardCount then Exit(CffStandardString(Sid));
  Result := '';
  if Item(FStrings, Sid - CffStandardCount, From, Till) then
    SetString(Result, PAnsiChar(@FData[From]), Till - From);
end;

function TCffFont.NameOfGlyph(Glyph: Integer): string;
begin
  Result := '';
  if not IsCid and (Glyph >= 0) and (Glyph < GlyphCount) then
    Result := StringOf(FSids[Glyph]);
end;

procedure TCffFont.ReadNames;
var
  I: Integer;
begin
  if not IsCid then
    for I := 0 to GlyphCount - 1 do
      AddName(StringOf(FSids[I]), I);
end;

function TCffFont.GlyphOfCid(Cid: Integer): Integer;
begin
  Result := 0;
  if not IsCid then
  begin
    if (Cid >= 0) and (Cid < GlyphCount) then
      Result := Cid;
  end
  else if (Cid >= 0) and (Cid < Length(FGlyphOfCid)) then
    Result := FGlyphOfCid[Cid];
end;

function TCffFont.GlyphOfCode(Code: Integer): Integer;
begin
  Result := -1;
  if (Code >= 0) and (Code < 256) then
    Result := FCodes[Code];
end;

function TCffFont.GlyphOfUnicode(Code: LongWord): Integer;
begin
  Result := Max(0, GlyphOfName(NameOfUnicode(Code)));
end;

function TCffFont.Outline(Glyph: Integer; var Path: TPdfPath): Boolean;
var
  Width: Double;
begin
  Result := Run(Glyph, Path, Width, 0, 0, 0);
  if Result then
    FWidths[Glyph] := Width;
end;

function TCffFont.Advance(Glyph: Integer): Double;
var
  Path: TPdfPath;
begin
  if (Glyph < 0) or (Glyph >= GlyphCount) then Exit(-1);
  if IsNan(FWidths[Glyph]) then
  begin
    Path := Default(TPdfPath);
    FWidths[Glyph] := 0;
    Outline(Glyph, Path);
  end;
  Result := FWidths[Glyph];
end;

function TCffFont.Run(Glyph: Integer; var Path: TPdfPath; out Width: Double; DX, DY: Double;
  Depth: Integer): Boolean;
var
  Stack: array[0..63] of Double;
  Keep: array[0..31] of Double;
  N, Hints, Steps: Integer;
  Pen: TPen;
  P: ^TPrivate;
  HasWidth, Done: Boolean;

  procedure TakeWidth(Expected: Integer; Even: Boolean);
  var
    I: Integer;
  begin
    if HasWidth then Exit;
    HasWidth := True;
    if Even and Odd(N) or not Even and (N > Expected) then
    begin
      Width := P.NominalWidth + Stack[0];
      for I := 1 to N - 1 do
        Stack[I - 1] := Stack[I];
      Dec(N);
    end;
  end;

  procedure Exec(From, Till, Level: Integer);
  var
    B, I, K, F, T: Integer;
    V, A, C: Double;
    Horizontal: Boolean;
    Unused: Double;

    procedure Call(const Index: TIndex);
    begin
      if N = 0 then Exit;
      Dec(N);
      I := Trunc(Stack[N]);
      if Index.Count < 1240 then
        Inc(I, 107)
      else if Index.Count < 33900 then
        Inc(I, 1131)
      else
        Inc(I, 32768);
      if (Level < 12) and Item(Index, I, F, T) then
        Exec(F, T, Level + 1);
    end;

  begin
    while (From < Till) and not Done do
    begin
      Inc(Steps);
      if Steps > 200000 then
        Done := True;
      B := FData[From];
      Inc(From);
      if (B >= 32) or (B = 28) then
      begin
        V := 0;
        if B = 28 then
        begin
          V := SmallInt(U16(From));
          Inc(From, 2);
        end
        else if B <= 246 then
          V := B - 139
        else if B <= 250 then
        begin
          V := (B - 247) * 256 + U8(From) + 108;
          Inc(From);
        end
        else if B <= 254 then
        begin
          V := -(B - 251) * 256 - U8(From) - 108;
          Inc(From);
        end
        else
        begin
          V := LongInt(LongWord(U16(From)) shl 16 or LongWord(U16(From + 2))) / 65536;
          Inc(From, 4);
        end;
        if N < 64 then
        begin
          Stack[N] := V;
          Inc(N);
        end;
        Continue;
      end;
      case B of
        1, 3, 18, 23:
          begin
            TakeWidth(0, True);
            Inc(Hints, N div 2);
            N := 0;
          end;
        19, 20:
          begin
            TakeWidth(0, True);
            Inc(Hints, N div 2);
            N := 0;
            Inc(From, (Hints + 7) div 8);
          end;
        21:
          begin
            TakeWidth(2, False);
            if N >= 2 then
              PenMove(Pen, Path, Stack[N - 2], Stack[N - 1]);
            N := 0;
          end;
        22:
          begin
            TakeWidth(1, False);
            if N >= 1 then
              PenMove(Pen, Path, Stack[N - 1], 0);
            N := 0;
          end;
        4:
          begin
            TakeWidth(1, False);
            if N >= 1 then
              PenMove(Pen, Path, 0, Stack[N - 1]);
            N := 0;
          end;
        5:
          begin
            I := 0;
            while I + 1 < N do
            begin
              PenLine(Pen, Path, Stack[I], Stack[I + 1]);
              Inc(I, 2);
            end;
            N := 0;
          end;
        6, 7:
          begin
            Horizontal := B = 6;
            for I := 0 to N - 1 do
            begin
              if Horizontal then
                PenLine(Pen, Path, Stack[I], 0)
              else
                PenLine(Pen, Path, 0, Stack[I]);
              Horizontal := not Horizontal;
            end;
            N := 0;
          end;
        8, 24:
          begin
            I := 0;
            while I + 5 < N do
            begin
              PenCurve(Pen, Path, Stack[I], Stack[I + 1], Stack[I + 2], Stack[I + 3],
                Stack[I + 4], Stack[I + 5]);
              Inc(I, 6);
            end;
            if (B = 24) and (I + 1 < N) then
              PenLine(Pen, Path, Stack[I], Stack[I + 1]);
            N := 0;
          end;
        25:
          begin
            I := 0;
            while I + 7 < N do
            begin
              PenLine(Pen, Path, Stack[I], Stack[I + 1]);
              Inc(I, 2);
            end;
            if I + 5 < N then
              PenCurve(Pen, Path, Stack[I], Stack[I + 1], Stack[I + 2], Stack[I + 3],
                Stack[I + 4], Stack[I + 5]);
            N := 0;
          end;
        26:
          begin
            I := 0;
            V := 0;
            if Odd(N) then
            begin
              V := Stack[0];
              I := 1;
            end;
            while I + 3 < N do
            begin
              PenCurve(Pen, Path, V, Stack[I], Stack[I + 1], Stack[I + 2], 0, Stack[I + 3]);
              V := 0;
              Inc(I, 4);
            end;
            N := 0;
          end;
        27:
          begin
            I := 0;
            V := 0;
            if Odd(N) then
            begin
              V := Stack[0];
              I := 1;
            end;
            while I + 3 < N do
            begin
              PenCurve(Pen, Path, Stack[I], V, Stack[I + 1], Stack[I + 2], Stack[I + 3], 0);
              V := 0;
              Inc(I, 4);
            end;
            N := 0;
          end;
        30, 31:
          begin
            I := 0;
            Horizontal := B = 31;
            while I + 3 < N do
            begin
              V := 0;
              if N - I = 5 then
                V := Stack[I + 4];
              if Horizontal then
                PenCurve(Pen, Path, Stack[I], 0, Stack[I + 1], Stack[I + 2], V, Stack[I + 3])
              else
                PenCurve(Pen, Path, 0, Stack[I], Stack[I + 1], Stack[I + 2], Stack[I + 3], V);
              Horizontal := not Horizontal;
              Inc(I, 4);
            end;
            N := 0;
          end;
        10: Call(P.Subrs);
        29: Call(FGlobal);
        11: Exit;
        14:
          begin
            TakeWidth(0, N in [1, 5]);
            if (N >= 4) and (Depth = 0) then
            begin
              { A letter with an accent, by their codes }
              if Pen.IsOpen then
                Path.Close;
              Pen.IsOpen := False;
              K := GlyphOfName(StandardEncodingName(Trunc(Stack[N - 2]) and 255));
              if K > 0 then
                Run(K, Path, Unused, 0, 0, 1);
              K := GlyphOfName(StandardEncodingName(Trunc(Stack[N - 1]) and 255));
              if K > 0 then
                Run(K, Path, Unused, Stack[N - 4], Stack[N - 3], 1);
            end;
            Done := True;
          end;
        12:
          begin
            B := U8(From);
            Inc(From);
            case B of
              34:
                if N >= 7 then
                begin
                  PenCurve(Pen, Path, Stack[0], 0, Stack[1], Stack[2], Stack[3], 0);
                  PenCurve(Pen, Path, Stack[4], 0, Stack[5], -Stack[2], Stack[6], 0);
                end;
              35:
                if N >= 12 then
                begin
                  PenCurve(Pen, Path, Stack[0], Stack[1], Stack[2], Stack[3], Stack[4], Stack[5]);
                  PenCurve(Pen, Path, Stack[6], Stack[7], Stack[8], Stack[9], Stack[10],
                    Stack[11]);
                end;
              36:
                if N >= 9 then
                begin
                  PenCurve(Pen, Path, Stack[0], Stack[1], Stack[2], Stack[3], Stack[4], 0);
                  PenCurve(Pen, Path, Stack[5], 0, Stack[6], Stack[7], Stack[8],
                    -(Stack[1] + Stack[3] + Stack[7]));
                end;
              37:
                if N >= 11 then
                begin
                  A := Stack[0] + Stack[2] + Stack[4] + Stack[6] + Stack[8];
                  C := Stack[1] + Stack[3] + Stack[5] + Stack[7] + Stack[9];
                  PenCurve(Pen, Path, Stack[0], Stack[1], Stack[2], Stack[3], Stack[4], Stack[5]);
                  if Abs(A) > Abs(C) then
                    PenCurve(Pen, Path, Stack[6], Stack[7], Stack[8], Stack[9], Stack[10], -C)
                  else
                    PenCurve(Pen, Path, Stack[6], Stack[7], Stack[8], Stack[9], -A, Stack[10]);
                end;
              { Sums. Few fonts have them. }
              3, 4, 10, 11, 12, 15, 24:
                if N >= 2 then
                begin
                  Dec(N);
                  A := Stack[N - 1];
                  C := Stack[N];
                  case B of
                    3: Stack[N - 1] := Ord((A <> 0) and (C <> 0));
                    4: Stack[N - 1] := Ord((A <> 0) or (C <> 0));
                    10: Stack[N - 1] := A + C;
                    11: Stack[N - 1] := A - C;
                    12: if C <> 0 then Stack[N - 1] := A / C;
                    15: Stack[N - 1] := Ord(A = C);
                    24: Stack[N - 1] := A * C;
                  end;
                  Continue;
                end;
              5, 9, 14, 26:
                if N >= 1 then
                begin
                  A := Stack[N - 1];
                  case B of
                    5: Stack[N - 1] := Ord(A = 0);
                    9: Stack[N - 1] := Abs(A);
                    14: Stack[N - 1] := -A;
                    26: Stack[N - 1] := Sqrt(Abs(A));
                  end;
                  Continue;
                end;
              18:
                if N > 0 then
                begin
                  Dec(N);
                  Continue;
                end;
              20:
                if N >= 2 then
                begin
                  Dec(N, 2);
                  K := Trunc(Stack[N + 1]);
                  if (K >= 0) and (K < 32) then
                    Keep[K] := Stack[N];
                  Continue;
                end;
              21:
                if N >= 1 then
                begin
                  K := Trunc(Stack[N - 1]);
                  if (K >= 0) and (K < 32) then
                    Stack[N - 1] := Keep[K];
                  Continue;
                end;
              22:
                if N >= 4 then
                begin
                  Dec(N, 3);
                  if Stack[N + 1] > Stack[N + 2] then
                    Stack[N - 1] := Stack[N];
                  Continue;
                end;
              27:
                if (N >= 1) and (N < 64) then
                begin
                  Stack[N] := Stack[N - 1];
                  Inc(N);
                  Continue;
                end;
              28:
                if N >= 2 then
                begin
                  A := Stack[N - 1];
                  Stack[N - 1] := Stack[N - 2];
                  Stack[N - 2] := A;
                  Continue;
                end;
            end;
            N := 0;
          end;
      else
        N := 0;
      end;
    end;
  end;

var
  First, Last, Font: Integer;
begin
  Width := 0;
  Result := Item(FChars, Glyph, First, Last);
  if not Result then Exit;
  Font := 0;
  if IsCid then
    Font := FSelect[Glyph];
  if Font >= Length(FPrivates) then Exit(False);
  P := @FPrivates[Font];
  Width := P.DefaultWidth;
  Pen := Default(TPen);
  Pen.M := P.Matrix;
  Pen.DX := DX;
  Pen.DY := DY;
  N := 0;
  Hints := 0;
  Steps := 0;
  HasWidth := False;
  Done := False;
  FillChar(Keep, SizeOf(Keep), 0);
  FillChar(Stack, SizeOf(Stack), 0);
  Exec(First, Last, 0);
  if Pen.IsOpen then
    Path.Close;
  Width := Width * P.Matrix.A;
end;

{ TType1Font }

function Uncover(const Data: string; Key: Word; Skip: Integer): string;
var
  I: Integer;
  B: Byte;
begin
  SetLength(Result, Length(Data));
  for I := 1 to Length(Data) do
  begin
    B := Ord(Data[I]);
    Result[I] := AnsiChar(B xor (Key shr 8));
    Key := Word((LongWord(B) + Key) * 52845 + 22719);
  end;
  Delete(Result, 1, Skip);
end;

constructor TType1Font.Create(const AData: TBytes);
var
  Text, Clear_, Secret, Hex: string;
  At, Size, Kind, P, I, K: Integer;
  IsHex: Boolean;
begin
  inherited Create;
  FMatrix := Matrix(0.001, 0, 0, 0.001, 0, 0);
  Text := '';
  if AData[0] = $80 then
  begin
    { Parts with their sizes in front }
    At := 0;
    while (At + 6 <= Length(AData)) and (AData[At] = $80) do
    begin
      Kind := AData[At + 1];
      if Kind = 3 then Break;
      Size := AData[At + 2] or AData[At + 3] shl 8 or AData[At + 4] shl 16 or AData[At + 5] shl 24;
      Inc(At, 6);
      Size := EnsureRange(Size, 0, Length(AData) - At);
      if Size > 0 then
      begin
        SetString(Clear_, PAnsiChar(@AData[At]), Size);
        Text := Text + Clear_;
      end;
      Inc(At, Size);
    end;
  end
  else
    SetString(Text, PAnsiChar(@AData[0]), Length(AData));
  P := Pos('eexec', Text);
  if P = 0 then
    raise Exception.Create('Not a Type 1 font');
  Clear_ := Copy(Text, 1, P - 1);
  Inc(P, 5);
  while (P <= Length(Text)) and (Text[P] in [' ', #9, #10, #13]) do
    Inc(P);
  IsHex := P + 4 <= Length(Text);
  for I := P to Min(P + 3, Length(Text)) do
    if not (Text[I] in ['0'..'9', 'A'..'F', 'a'..'f']) then
      IsHex := False;
  Secret := Copy(Text, P, MaxInt);
  if IsHex then
  begin
    Hex := Secret;
    SetLength(Secret, Length(Hex) div 2);
    K := 0;
    Size := -1;
    for I := 1 to Length(Hex) do
    begin
      case Hex[I] of
        '0'..'9': Kind := Ord(Hex[I]) - 48;
        'A'..'F': Kind := Ord(Hex[I]) - 55;
        'a'..'f': Kind := Ord(Hex[I]) - 87;
      else
        Continue;
      end;
      if Size < 0 then
        Size := Kind
      else
      begin
        Inc(K);
        Secret[K] := AnsiChar(Size * 16 + Kind);
        Size := -1;
      end;
    end;
    SetLength(Secret, K);
  end;
  ReadClear(Clear_);
  ReadSecret(Uncover(Secret, 55665, 4));
  GlyphCount := Length(FChars);
  if GlyphCount = 0 then
    raise Exception.Create('The font has no glyphs.');
end;

type
  { Words of a PostScript program }
  TWords = record
    Text: string;
    Pos: Integer;
    function Next: string;
  end;

function TWords.Next: string;
var
  First, Depth: Integer;
begin
  while Pos <= Length(Text) do
    if Text[Pos] = '%' then
      while (Pos <= Length(Text)) and not (Text[Pos] in [#10, #13]) do
        Inc(Pos)
    else if Text[Pos] in [#0, #9, #10, #12, #13, ' '] then
      Inc(Pos)
    else
      Break;
  if Pos > Length(Text) then Exit('');
  First := Pos;
  Inc(Pos);
  case Text[First] of
    '[', ']', '{', '}': ;
    '(':
      begin
        Depth := 1;
        while (Pos <= Length(Text)) and (Depth > 0) do
        begin
          case Text[Pos] of
            '\': Inc(Pos);
            '(': Inc(Depth);
            ')': Dec(Depth);
          end;
          Inc(Pos);
        end;
      end;
  else
    while (Pos <= Length(Text)) and not (Text[Pos] in [#0, #9, #10, #12, #13, ' ', '/', '[', ']',
      '{', '}', '(', ')', '%']) do
      Inc(Pos);
  end;
  Result := Copy(Text, First, Pos - First);
end;

procedure TType1Font.ReadClear(const Text: string);
var
  W: TWords;
  S: string;
  I, Code, E: Integer;
  V: array[0..5] of Double;
begin
  W.Text := Text;
  W.Pos := Pos('/FontMatrix', Text);
  if W.Pos > 0 then
  begin
    W.Next;
    W.Next;
    E := 0;
    for I := 0 to 5 do
    begin
      Val(W.Next, V[I], Code);
      if Code <> 0 then
        E := 1;
    end;
    if (E = 0) and (V[0] <> 0) then
      FMatrix := Matrix(V[0], V[1], V[2], V[3], V[4], V[5]);
  end;
  W.Pos := Pos('/Encoding', Text);
  if W.Pos = 0 then Exit;
  W.Next;
  S := W.Next;
  if S = 'StandardEncoding' then
  begin
    FIsStandard := True;
    Exit;
  end;
  if S = '[' then
  begin
    for I := 0 to 255 do
    begin
      S := W.Next;
      if (S = ']') or (S = '') then Break;
      FCodeNames[I] := Copy(S, 2, MaxInt);
    end;
    Exit;
  end;
  repeat
    S := W.Next;
    if (S = 'def') or (S = 'readonly') or (S = '') then Break;
    if S = 'dup' then
    begin
      S := W.Next;
      if Pos('8#', S) = 1 then
        S := '&' + Copy(S, 3, MaxInt)
      else if Pos('16#', S) = 1 then
        S := '$' + Copy(S, 4, MaxInt);
      Val(S, Code, E);
      S := W.Next;
      if (E = 0) and (Code >= 0) and (Code < 256) and (S <> '') and (S[1] = '/') then
        FCodeNames[Code] := Copy(S, 2, MaxInt);
    end;
  until False;
end;

procedure TType1Font.ReadSecret(const Text: string);
var
  W: TWords;
  S, Name: string;
  Skip, N, Size, E, Count: Integer;
begin
  W.Text := Text;
  Skip := 4;
  W.Pos := Pos('/lenIV', Text);
  if W.Pos > 0 then
  begin
    W.Next;
    Skip := StrToIntDef(W.Next, 4);
  end;
  { Without the cover when Skip is below 0 }
  W.Pos := Pos('/Subrs', Text);
  if W.Pos > 0 then
  begin
    W.Next;
    SetLength(FSubrs, EnsureRange(StrToIntDef(W.Next, 0), 0, 65535));
    repeat
      S := W.Next;
      if S = 'dup' then
      begin
        Val(W.Next, N, E);
        if E <> 0 then Break;
        Val(W.Next, Size, E);
        if (E <> 0) or (Size < 0) then Break;
        W.Next;
        S := Copy(Text, W.Pos + 1, Size);
        W.Pos := W.Pos + 1 + Size;
        if Skip >= 0 then
          S := Uncover(S, 4330, Skip);
        if (N >= 0) and (N < Length(FSubrs)) then
          FSubrs[N] := S;
      end;
    until (S = '') or (S = '/CharStrings') or (S = 'def') or (S = 'ND') or (S = '|-');
  end;
  W.Pos := Pos('/CharStrings', Text);
  { The first one may be within a program. }
  while W.Pos > 0 do
  begin
    N := W.Pos;
    W.Next;
    if StrToIntDef(W.Next, -1) >= 0 then Break;
    W.Pos := Pos('/CharStrings', Text, N + 1);
  end;
  if W.Pos = 0 then Exit;
  Count := 0;
  repeat
    S := W.Next;
    if (S <> '') and (S[1] = '/') then
    begin
      Name := Copy(S, 2, MaxInt);
      Val(W.Next, Size, E);
      if (E <> 0) or (Size < 0) then Continue;
      W.Next;
      S := Copy(Text, W.Pos + 1, Size);
      W.Pos := W.Pos + 1 + Size;
      if Skip >= 0 then
        S := Uncover(S, 4330, Skip);
      if Count = Length(FChars) then
      begin
        SetLength(FChars, Count * 2 + 64);
        SetLength(FCharNames, Length(FChars));
      end;
      FChars[Count] := S;
      FCharNames[Count] := Name;
      Inc(Count);
      S := 'x';
    end;
  until (S = '') or (S = 'end');
  SetLength(FChars, Count);
  SetLength(FCharNames, Count);
end;

procedure TType1Font.ReadNames;
var
  I: Integer;
begin
  for I := 0 to High(FCharNames) do
    AddName(FCharNames[I], I);
end;

function TType1Font.NameOfGlyph(Glyph: Integer): string;
begin
  Result := '';
  if (Glyph >= 0) and (Glyph < GlyphCount) then
    Result := FCharNames[Glyph];
end;

function TType1Font.GlyphOfCode(Code: Integer): Integer;
begin
  Result := -1;
  if (Code < 0) or (Code > 255) then Exit;
  if FIsStandard then
    Result := GlyphOfName(StandardEncodingName(Code))
  else if FCodeNames[Code] <> '' then
    Result := GlyphOfName(FCodeNames[Code]);
end;

function TType1Font.GlyphOfUnicode(Code: LongWord): Integer;
begin
  Result := Max(0, GlyphOfName(NameOfUnicode(Code)));
end;

function TType1Font.Outline(Glyph: Integer; var Path: TPdfPath): Boolean;
var
  Width: Double;
begin
  Result := Run(Glyph, Path, Width, 0, 0, 0);
end;

function TType1Font.Advance(Glyph: Integer): Double;
var
  Path: TPdfPath;
begin
  Path := Default(TPdfPath);
  if not Run(Glyph, Path, Result, 0, 0, 0) then
    Result := -1;
end;

function TType1Font.Run(Glyph: Integer; var Path: TPdfPath; out Width: Double; DX, DY: Double;
  Depth: Integer): Boolean;
var
  Stack, Post: array[0..63] of Double;
  N, PostCount, Steps: Integer;
  Pen: TPen;
  Done, Flexes: Boolean;
  Flex: array[0..15] of Double;
  FlexCount: Integer;
  SideX: Double;

  procedure MoveBy(X, Y: Double);
  begin
    if not Flexes then
    begin
      PenMove(Pen, Path, X, Y);
      Exit;
    end;
    Pen.X := Pen.X + X;
    Pen.Y := Pen.Y + Y;
    if FlexCount < 7 then
    begin
      Flex[2 * FlexCount] := Pen.X;
      Flex[2 * FlexCount + 1] := Pen.Y;
      Inc(FlexCount);
    end;
  end;

  procedure Exec(const Code: string; Level: Integer);
  var
    At, B, I, K: Integer;
    V, X, Y, Unused: Double;
  begin
    At := 1;
    while (At <= Length(Code)) and not Done do
    begin
      Inc(Steps);
      if Steps > 200000 then
        Done := True;
      B := Ord(Code[At]);
      Inc(At);
      if B >= 32 then
      begin
        V := 0;
        if B <= 246 then
          V := B - 139
        else if (B <= 250) and (At <= Length(Code)) then
        begin
          V := (B - 247) * 256 + Ord(Code[At]) + 108;
          Inc(At);
        end
        else if (B <= 254) and (At <= Length(Code)) then
        begin
          V := -(B - 251) * 256 - Ord(Code[At]) - 108;
          Inc(At);
        end
        else if At + 3 <= Length(Code) then
        begin
          V := LongInt(LongWord(Ord(Code[At])) shl 24 or LongWord(Ord(Code[At + 1])) shl 16 or
            LongWord(Ord(Code[At + 2])) shl 8 or LongWord(Ord(Code[At + 3])));
          Inc(At, 4);
        end;
        if N < 64 then
        begin
          Stack[N] := V;
          Inc(N);
        end;
        Continue;
      end;
      case B of
        4: if N >= 1 then MoveBy(0, Stack[N - 1]);
        5: if N >= 2 then PenLine(Pen, Path, Stack[0], Stack[1]);
        6: if N >= 1 then PenLine(Pen, Path, Stack[0], 0);
        7: if N >= 1 then PenLine(Pen, Path, 0, Stack[0]);
        8:
          if N >= 6 then
            PenCurve(Pen, Path, Stack[0], Stack[1], Stack[2], Stack[3], Stack[4], Stack[5]);
        9:
          begin
            if Pen.IsOpen then
              Path.Close;
            Pen.IsOpen := False;
          end;
        10:
          begin
            if N = 0 then Exit;
            Dec(N);
            I := Trunc(Stack[N]);
            if (I >= 0) and (I < Length(FSubrs)) and (Level < 12) then
              Exec(FSubrs[I], Level + 1);
            Continue;
          end;
        11: Exit;
        13:
          if N >= 2 then
          begin
            SideX := Stack[0];
            Width := Stack[1];
            Pen.X := SideX;
            Pen.Y := 0;
          end;
        14: Done := True;
        21: if N >= 2 then MoveBy(Stack[N - 2], Stack[N - 1]);
        22: if N >= 1 then MoveBy(Stack[N - 1], 0);
        30:
          if N >= 4 then
            PenCurve(Pen, Path, 0, Stack[0], Stack[1], Stack[2], Stack[3], 0);
        31:
          if N >= 4 then
            PenCurve(Pen, Path, Stack[0], 0, Stack[1], Stack[2], 0, Stack[3]);
        12:
          begin
            if At > Length(Code) then Exit;
            B := Ord(Code[At]);
            Inc(At);
            case B of
              6:
                if (N >= 5) and (Depth = 0) then
                begin
                  X := SideX - Stack[0] + Stack[1];
                  Y := Stack[2];
                  I := GlyphOfName(StandardEncodingName(Trunc(Stack[3]) and 255));
                  K := GlyphOfName(StandardEncodingName(Trunc(Stack[4]) and 255));
                  if I >= 0 then
                    Run(I, Path, Unused, 0, 0, 1);
                  if K >= 0 then
                    Run(K, Path, Unused, X, Y, 1);
                  Done := True;
                end;
              7:
                if N >= 4 then
                begin
                  SideX := Stack[0];
                  Width := Stack[2];
                  Pen.X := Stack[0];
                  Pen.Y := Stack[1];
                end;
              12:
                if N >= 2 then
                begin
                  Dec(N);
                  if Stack[N] <> 0 then
                    Stack[N - 1] := Stack[N - 1] / Stack[N];
                  Continue;
                end;
              16:
                if N >= 2 then
                begin
                  { A call of a program outside. Those for curves that are almost flat matter. }
                  K := Trunc(Stack[N - 1]);
                  I := EnsureRange(Trunc(Stack[N - 2]), 0, N - 2);
                  Dec(N, 2);
                  PostCount := 0;
                  while I > 0 do
                  begin
                    Dec(N);
                    Post[PostCount] := Stack[N];
                    Inc(PostCount);
                    Dec(I);
                  end;
                  case K of
                    0:
                      begin
                        Flexes := False;
                        if FlexCount = 7 then
                        begin
                          { The first of the seven points is only what the others start from. }
                          PenCurveTo(Pen, Path, Flex[2], Flex[3], Flex[4], Flex[5], Flex[6],
                            Flex[7]);
                          PenCurveTo(Pen, Path, Flex[8], Flex[9], Flex[10], Flex[11], Flex[12],
                            Flex[13]);
                        end;
                        Post[0] := Pen.Y;
                        Post[1] := Pen.X;
                        PostCount := 2;
                      end;
                    1:
                      begin
                        Flexes := True;
                        FlexCount := 0;
                      end;
                    2: PostCount := 0;
                    3:
                      begin
                        Post[0] := 3;
                        PostCount := 1;
                      end;
                  end;
                  Continue;
                end;
              17:
                begin
                  V := 0;
                  if PostCount > 0 then
                  begin
                    Dec(PostCount);
                    V := Post[PostCount];
                  end;
                  if N < 64 then
                  begin
                    Stack[N] := V;
                    Inc(N);
                  end;
                  Continue;
                end;
              33:
                if N >= 2 then
                begin
                  Pen.X := Stack[0];
                  Pen.Y := Stack[1];
                end;
            end;
          end;
      end;
      N := 0;
    end;
  end;

begin
  Width := 0;
  Result := (Glyph >= 0) and (Glyph < Length(FChars));
  if not Result then Exit;
  Pen := Default(TPen);
  Pen.M := FMatrix;
  Pen.DX := DX;
  Pen.DY := DY;
  N := 0;
  PostCount := 0;
  Steps := 0;
  Done := False;
  Flexes := False;
  FlexCount := 0;
  SideX := 0;
  FillChar(Stack, SizeOf(Stack), 0);
  FillChar(Post, SizeOf(Post), 0);
  Exec(FChars[Glyph], 0);
  if Pen.IsOpen then
    Path.Close;
  Width := Width * FMatrix.A;
end;

{ TOpenFont }

function TOpenFont.U8(At: Integer): Integer;
begin
  if (At >= 0) and (At < Length(FData)) then
    Result := FData[At]
  else
    Result := 0;
end;

function TOpenFont.U16(At: Integer): Integer;
begin
  Result := U8(At) shl 8 or U8(At + 1);
end;

function TOpenFont.S16(At: Integer): Integer;
begin
  Result := SmallInt(U16(At));
end;

function TOpenFont.U32(At: Integer): Int64;
begin
  Result := Int64(U16(At)) shl 16 or U16(At + 2);
end;

constructor TOpenFont.Create(const AData: TBytes; Index: Integer);
var
  At, Count, I, Offset, Size, CffAt, CffSize, CmapAt: Integer;
  Tag: LongWord;
begin
  inherited Create;
  FData := AData;
  UnitsPerEm := 1000;
  At := 0;
  if U32(0) = $74746366 then
    At := U32(12 + 4 * Index);
  Count := U16(At + 4);
  CffAt := 0;
  CffSize := 0;
  CmapAt := 0;
  for I := 0 to Count - 1 do
  begin
    Tag := U32(At + 12 + 16 * I);
    if (U32(At + 20 + 16 * I) >= Length(FData)) then Continue;
    Offset := U32(At + 20 + 16 * I);
    Size := Min(U32(At + 24 + 16 * I), Length(FData) - Offset);
    case Tag of
      $68656164: FHead := Offset;
      $6C6F6361:
        begin
          FLoca := Offset;
          FLocaSize := Size;
        end;
      $676C7966:
        begin
          FGlyf := Offset;
          FGlyfSize := Size;
        end;
      $686D7478:
        begin
          FHmtx := Offset;
          FHmtxSize := Size;
        end;
      $6D617870: GlyphCount := U16(Offset + 4);
      $68686561:
        begin
          FMetrics := U16(Offset + 34);
          Ascent := S16(Offset + 4);
          Descent := S16(Offset + 6);
        end;
      $706F7374:
        begin
          FPost := Offset;
          FPostSize := Size;
        end;
      $6E616D65: FNameAt := Offset;
      $4F532F32: FOs2 := Offset;
      $636D6170: CmapAt := Offset;
      $43464620:
        begin
          CffAt := Offset;
          CffSize := Size;
        end;
    end;
  end;
  if FHead > 0 then
  begin
    UnitsPerEm := U16(FHead + 18);
    FLongLoca := U16(FHead + 50) <> 0;
  end;
  if UnitsPerEm = 0 then
    UnitsPerEm := 1000;
  Ascent := Ascent / UnitsPerEm;
  Descent := Descent / UnitsPerEm;
  if CffAt > 0 then
    Cff := TCffFont.Create(Copy(FData, CffAt, CffSize))
  else if (FLoca = 0) or (FGlyf = 0) then
    raise Exception.Create('The font has no glyphs.');
  if FLoca > 0 then
  begin
    if FLongLoca then
      I := FLocaSize div 4 - 1
    else
      I := FLocaSize div 2 - 1;
    if (GlyphCount = 0) or (I < GlyphCount) then
      GlyphCount := I;
  end
  else if GlyphCount = 0 then
    GlyphCount := Cff.GlyphCount;
  if CmapAt > 0 then
  begin
    Count := Min(U16(CmapAt + 2), 64);
    SetLength(FMaps, Count);
    for I := 0 to Count - 1 do
    begin
      FMaps[I].Platform_ := U16(CmapAt + 4 + 8 * I);
      FMaps[I].Encoding := U16(CmapAt + 6 + 8 * I);
      FMaps[I].Offset := Min(U32(CmapAt + 8 + 8 * I), Length(FData)) + CmapAt;
      FMaps[I].Format := U16(FMaps[I].Offset);
    end;
  end;
end;

destructor TOpenFont.Destroy;
begin
  Cff.Free;
  inherited;
end;

function TOpenFont.Lookup(const Map: TMap; Code: LongWord): Integer;
var
  O, Count, Low, High_, Mid, First, Last, Delta, Range: Integer;
  A: Int64;
begin
  Result := 0;
  O := Map.Offset;
  case Map.Format of
    0:
      if Code < 256 then
        Result := U8(O + 6 + Code);
    2:
      begin
        First := 0;
        if Code > 255 then
          First := U16(O + 6 + 2 * ((Code shr 8) and 255)) div 8;
        if (Code > 255) and (First = 0) then Exit;
        O := O + 518 + 8 * First;
        Mid := Code and 255 - U16(O);
        if (Mid < 0) or (Mid >= U16(O + 2)) then Exit;
        Result := U16(O + 6 + U16(O + 6) + 2 * Mid);
        if Result <> 0 then
          Result := (Result + S16(O + 4)) and $FFFF;
      end;
    4:
      if Code < $10000 then
      begin
        Count := U16(O + 6) div 2;
        Low := 0;
        High_ := Count - 1;
        while Low < High_ do
        begin
          Mid := (Low + High_) div 2;
          if U16(O + 14 + 2 * Mid) < Integer(Code) then
            Low := Mid + 1
          else
            High_ := Mid;
        end;
        Last := U16(O + 14 + 2 * Low);
        First := U16(O + 16 + 2 * Count + 2 * Low);
        if (Low >= Count) or (Integer(Code) < First) or (Integer(Code) > Last) then Exit;
        Delta := U16(O + 16 + 4 * Count + 2 * Low);
        Range := U16(O + 16 + 6 * Count + 2 * Low);
        if (Range = 0) or (Range = $FFFF) then
          Result := (Integer(Code) + Delta) and $FFFF
        else
        begin
          Result := U16(O + 16 + 6 * Count + 2 * Low + Range + 2 * (Integer(Code) - First));
          if Result <> 0 then
            Result := (Result + Delta) and $FFFF;
        end;
      end;
    6:
      begin
        First := U16(O + 6);
        if (Code >= LongWord(First)) and (Code < LongWord(First + U16(O + 8))) then
          Result := U16(O + 10 + 2 * (Integer(Code) - First));
      end;
    10:
      begin
        A := Code - U32(O + 12);
        if (A >= 0) and (A < U32(O + 16)) then
          Result := U16(O + 20 + 2 * A);
      end;
    12, 13:
      begin
        Count := Min(U32(O + 12), Length(FData) div 12);
        Low := 0;
        High_ := Count - 1;
        while Low <= High_ do
        begin
          Mid := (Low + High_) div 2;
          if Code < U32(O + 16 + 12 * Mid) then
            High_ := Mid - 1
          else if Code > U32(O + 20 + 12 * Mid) then
            Low := Mid + 1
          else
          begin
            Result := U32(O + 24 + 12 * Mid);
            if Map.Format = 12 then
              Result := Result + Code - U32(O + 16 + 12 * Mid);
            Break;
          end;
        end;
      end;
  end;
  if (Result < 0) or (Result >= GlyphCount) then
    Result := 0;
end;

function TOpenFont.HasMap(Platform_, Encoding: Integer): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(FMaps) do
    if (FMaps[I].Platform_ = Platform_) and (FMaps[I].Encoding = Encoding) then Exit(True);
  Result := False;
end;

function TOpenFont.GlyphOfMap(Platform_, Encoding: Integer; Code: LongWord): Integer;
var
  I: Integer;
begin
  Result := 0;
  for I := 0 to High(FMaps) do
    if (FMaps[I].Platform_ = Platform_) and (FMaps[I].Encoding = Encoding) then
    begin
      Result := Lookup(FMaps[I], Code);
      if Result <> 0 then Exit;
    end;
end;

function TOpenFont.GlyphOfAnyMap(Code: LongWord): Integer;
var
  I: Integer;
begin
  Result := 0;
  for I := 0 to High(FMaps) do
    if FMaps[I].Format <> 14 then
    begin
      Result := Lookup(FMaps[I], Code);
      if Result <> 0 then Exit;
    end;
end;

function TOpenFont.GlyphOfUnicode(Code: LongWord): Integer;
var
  I: Integer;
begin
  Result := GlyphOfMap(3, 10, Code);
  if Result = 0 then
    Result := GlyphOfMap(3, 1, Code);
  if Result = 0 then
    for I := 0 to High(FMaps) do
      if (FMaps[I].Platform_ = 0) and (FMaps[I].Format <> 14) then
      begin
        Result := Lookup(FMaps[I], Code);
        if Result <> 0 then Exit;
      end;
end;

function TOpenFont.Advance(Glyph: Integer): Double;
begin
  if (FMetrics = 0) or (Glyph < 0) or (Glyph >= GlyphCount) then Exit(-1);
  Glyph := Min(Glyph, FMetrics - 1);
  if Glyph * 4 + 2 > FHmtxSize then Exit(-1);
  Result := U16(FHmtx + Glyph * 4) / UnitsPerEm;
end;

function TOpenFont.Outline(Glyph: Integer; var Path: TPdfPath): Boolean;
begin
  if Cff <> nil then
    Result := Cff.Outline(Glyph, Path)
  else
    Result := Add(Glyph, Path, Matrix(1 / UnitsPerEm, 0, 0, 1 / UnitsPerEm, 0, 0), 0);
end;

function TOpenFont.Add(Glyph: Integer; var Path: TPdfPath; const M: TPdfMatrix;
  Depth: Integer): Boolean;
var
  From, Till: Int64;
  At, Contours, I, K, Count, First, Last, Flags, Child, V, W, Steps: Integer;
  Marks: array of Byte;
  X, Y: array of Double;
  PX, PY, QX, QY, SX, SY: Double;
  T: TPdfMatrix;
  A, B, C, D: Double;

  procedure Contour(First, Last: Integer);
  var
    I, N, Start: Integer;

    function Index(K: Integer): Integer; inline;
    begin
      Result := First + (Start + K) mod N;
    end;

  begin
    N := Last - First + 1;
    if N < 2 then Exit;
    Start := 0;
    while (Start < N) and (Marks[First + Start] and 1 = 0) do
      Inc(Start);
    if Start = N then
    begin
      { No point is on the line, so that it starts between two. }
      Start := 0;
      SX := (X[Last] + X[First]) / 2;
      SY := (Y[Last] + Y[First]) / 2;
      I := 0;
    end
    else
    begin
      SX := X[First + Start];
      SY := Y[First + Start];
      I := 1;
    end;
    Path.Move(SX, SY);
    while I < N do
    begin
      PX := X[Index(I)];
      PY := Y[Index(I)];
      if Marks[Index(I)] and 1 <> 0 then
        Path.Line(PX, PY)
      else
      begin
        if I + 1 >= N then
        begin
          QX := SX;
          QY := SY;
        end
        else if Marks[Index(I + 1)] and 1 <> 0 then
        begin
          QX := X[Index(I + 1)];
          QY := Y[Index(I + 1)];
          Inc(I);
        end
        else
        begin
          QX := (PX + X[Index(I + 1)]) / 2;
          QY := (PY + Y[Index(I + 1)]) / 2;
        end;
        Path.Bend(PX, PY, QX, QY);
      end;
      Inc(I);
    end;
    Path.Close;
  end;

begin
  Result := (Glyph >= 0) and (Glyph < GlyphCount);
  if not Result then Exit;
  if FLongLoca then
  begin
    From := U32(FLoca + 4 * Glyph);
    Till := U32(FLoca + 4 * Glyph + 4);
  end
  else
  begin
    From := 2 * U16(FLoca + 2 * Glyph);
    Till := 2 * U16(FLoca + 2 * Glyph + 2);
  end;
  if (Till <= From) or (From + 10 > FGlyfSize) then Exit;
  At := FGlyf + From;
  Contours := S16(At);
  Inc(At, 10);
  if Contours >= 0 then
  begin
    if Contours = 0 then Exit;
    Count := U16(At + 2 * Contours - 2) + 1;
    if Count > Length(FData) then Exit;
    First := At;
    At := At + 2 * Contours;
    At := At + 2 + U16(At);
    SetLength(Marks, Count);
    SetLength(X, Count);
    SetLength(Y, Count);
    I := 0;
    while I < Count do
    begin
      Flags := U8(At);
      Inc(At);
      Marks[I] := Flags;
      Inc(I);
      if Flags and 8 <> 0 then
      begin
        for K := 1 to U8(At) do
          if I < Count then
          begin
            Marks[I] := Flags;
            Inc(I);
          end;
        Inc(At);
      end;
    end;
    V := 0;
    for I := 0 to Count - 1 do
    begin
      if Marks[I] and 2 <> 0 then
      begin
        if Marks[I] and 16 <> 0 then
          V := V + U8(At)
        else
          V := V - U8(At);
        Inc(At);
      end
      else if Marks[I] and 16 = 0 then
      begin
        V := V + S16(At);
        Inc(At, 2);
      end;
      X[I] := V;
    end;
    V := 0;
    for I := 0 to Count - 1 do
    begin
      if Marks[I] and 4 <> 0 then
      begin
        if Marks[I] and 32 <> 0 then
          V := V + U8(At)
        else
          V := V - U8(At);
        Inc(At);
      end
      else if Marks[I] and 32 = 0 then
      begin
        V := V + S16(At);
        Inc(At, 2);
      end;
      M.Apply(X[I], V, X[I], Y[I]);
    end;
    K := 0;
    for I := 0 to Contours - 1 do
    begin
      Last := U16(First + 2 * I);
      if (Last >= Count) or (Last < K) then Break;
      Contour(K, Last);
      K := Last + 1;
    end;
    Exit;
  end;
  if Depth > 6 then Exit;
  Steps := 0;
  repeat
    Inc(Steps);
    Flags := U16(At);
    Child := U16(At + 2);
    Inc(At, 4);
    if Flags and 1 <> 0 then
    begin
      V := S16(At);
      W := S16(At + 2);
      Inc(At, 4);
    end
    else
    begin
      V := ShortInt(U8(At));
      W := ShortInt(U8(At + 1));
      Inc(At, 2);
    end;
    if Flags and 2 = 0 then
    begin
      { Points that lie on each other are not looked for. }
      V := 0;
      W := 0;
    end;
    A := 1;
    B := 0;
    C := 0;
    D := 1;
    if Flags and 8 <> 0 then
    begin
      A := S16(At) / 16384;
      D := A;
      Inc(At, 2);
    end
    else if Flags and $40 <> 0 then
    begin
      A := S16(At) / 16384;
      D := S16(At + 2) / 16384;
      Inc(At, 4);
    end
    else if Flags and $80 <> 0 then
    begin
      A := S16(At) / 16384;
      B := S16(At + 2) / 16384;
      C := S16(At + 4) / 16384;
      D := S16(At + 6) / 16384;
      Inc(At, 8);
    end;
    T := Matrix(A, B, C, D, V, W);
    Add(Child, Path, T.Times(M), Depth + 1);
  until (Flags and $20 = 0) or (Steps > 64);
end;

procedure TOpenFont.ReadNames;
var
  I, N, V, At, Till, Size: Integer;
  Own: array of string;
begin
  if Cff <> nil then
  begin
    for I := 0 to Cff.GlyphCount - 1 do
      AddName(Cff.NameOfGlyph(I), I);
    Exit;
  end;
  if FPost = 0 then Exit;
  case U32(FPost) of
    $00010000:
      for I := 0 to Min(258, GlyphCount) - 1 do
        AddName(MacGlyphName(I), I);
    $00020000:
      begin
        N := U16(FPost + 32);
        At := FPost + 34 + 2 * N;
        Till := FPost + FPostSize;
        Own := nil;
        while At < Till do
        begin
          Size := U8(At);
          Inc(At);
          if At + Size > Till then Break;
          SetLength(Own, Length(Own) + 1);
          if Size > 0 then
            SetString(Own[High(Own)], PAnsiChar(@FData[At]), Size);
          Inc(At, Size);
        end;
        for I := 0 to Min(N, GlyphCount) - 1 do
        begin
          V := U16(FPost + 34 + 2 * I);
          if V < 258 then
            AddName(MacGlyphName(V), I)
          else if V - 258 < Length(Own) then
            AddName(Own[V - 258], I);
        end;
      end;
  end;
end;

function TOpenFont.NameText(Id: Integer): TArray<string>;
var
  I, K, Count, Strings, Size, At, Platform_: Integer;
  Wide: UnicodeString;
  S: string;
begin
  Result := nil;
  if FNameAt = 0 then Exit;
  Count := U16(FNameAt + 2);
  Strings := FNameAt + U16(FNameAt + 4);
  for I := 0 to Count - 1 do
  begin
    At := FNameAt + 6 + 12 * I;
    if U16(At + 6) <> Id then Continue;
    Platform_ := U16(At);
    Size := U16(At + 8);
    At := Strings + U16(At + 10);
    if (Size = 0) or (At + Size > Length(FData)) then Continue;
    if (Platform_ = 1) then
    begin
      if U16(FNameAt + 8 + 12 * I) <> 0 then Continue;
      SetString(S, PAnsiChar(@FData[At]), Size);
      { What is not plain is in another set. }
      for K := 1 to Length(S) do
        if S[K] > #126 then
          S[K] := '?';
    end
    else
    begin
      SetLength(Wide, Size div 2);
      for K := 1 to Length(Wide) do
        Wide[K] := WideChar(U16(At + 2 * K - 2));
      S := UTF8Encode(Wide);
    end;
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := S;
  end;
end;

function TOpenFont.Weight: Integer;
begin
  Result := 400;
  if FOs2 > 0 then
    Result := U16(FOs2 + 4)
  else if (FHead > 0) and (U16(FHead + 44) and 1 <> 0) then
    Result := 700;
end;

function TOpenFont.IsItalic: Boolean;
begin
  Result := (FHead > 0) and (U16(FHead + 44) and 2 <> 0) or
    (FOs2 > 0) and (U16(FOs2 + 62) and 1 <> 0);
end;

function CffStandardString(Index: Integer): string;
begin
  Result := CffName(Index);
end;

function StandardEncodingName(Code: Integer): string;
begin
  Result := '';
  if StandardEncodingSid(Code) > 0 then
    Result := CffName(StandardEncodingSid(Code));
end;

end.
