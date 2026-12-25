{ The fonts that the computer has, for PDF files that only name theirs and for letters that are
  added to a page. The files are read here and not asked of the system, so that their outlines can
  be drawn and put into other files. }
unit Office.Pdf.SysFonts;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.Pdf.Glyphs;

type
  TFontFace = class
  private
    FFont: TOpenFont;
    FIsBroken: Boolean;
  public
    Path: string;
    { Within a file that has several }
    Index: Integer;
    { The names of the family, and all others, in small letters without spaces }
    Families, Names: TStringList;
    { As it is shown }
    Title: string;
    Weight: Integer;
    IsItalic: Boolean;
    constructor Create;
    destructor Destroy; override;
    { Nil when the file cannot be read }
    function Font: TOpenFont;
  end;

  TFontStyleOf = record
    IsBold, IsItalic, IsSerif, IsFixed: Boolean;
  end;

{ Folders where fonts are looked for before those of the system }
procedure AddFontFolder(const Path: string);
{ The font with this name, or nil }
function FindFace(const Name: string; IsBold, IsItalic: Boolean): TFontFace;
{ One that looks like it and has the letter. Nil when no font has it. Code may be 0. }
function FaceFor(const Name: string; const Style: TFontStyleOf; Code: LongWord): TFontFace;
{ The names of all families }
procedure ListFamilies(List: TStrings);

implementation

uses
  Math, Office.Pdf.Names;

type
  TFaces = class
  private
    FList: TFPObjectList;
    FByName: TFPHashList;
    procedure ReadFolder(const Path: string; Depth: Integer);
    procedure ReadFile(const Path: string);
  public
    { Fonts that had a letter, by the sort of font and the block of the letter }
    Found: TFPHashList;
    constructor Create;
    destructor Destroy; override;
  end;

var
  TheFaces: TFaces;
  Folders: TStringList;

function Plain(const Name: string): string;
var
  I: Integer;
  S: UnicodeString;
begin
  S := UnicodeLowerCase(UTF8Decode(Name));
  for I := Length(S) downto 1 do
    if (S[I] = ' ') or (S[I] = '-') or (S[I] = '_') or (S[I] = ',') then
      System.Delete(S, I, 1);
  Result := UTF8Encode(S);
end;

constructor TFontFace.Create;
begin
  inherited;
  Families := TStringList.Create;
  Names := TStringList.Create;
end;

destructor TFontFace.Destroy;
begin
  FFont.Free;
  Families.Free;
  Names.Free;
  inherited;
end;

function TFontFace.Font: TOpenFont;
var
  Data: TBytes;
  S: TFileStream;
begin
  if (FFont = nil) and not FIsBroken then
  try
    S := TFileStream.Create(Path, fmOpenRead or fmShareDenyNone);
    try
      SetLength(Data, S.Size);
      S.ReadBuffer(Data[0], Length(Data));
    finally
      S.Free;
    end;
    FFont := TOpenFont.Create(Data, Index);
  except
    on E: Exception do
      FIsBroken := True;
  end;
  Result := FFont;
end;

constructor TFaces.Create;
var
  I: Integer;
  Home: string;
begin
  inherited;
  FList := TFPObjectList.Create(True);
  FByName := TFPHashList.Create;
  Found := TFPHashList.Create;
  if Folders <> nil then
    for I := 0 to Folders.Count - 1 do
      ReadFolder(Folders[I], 0);
  Home := GetEnvironmentVariable('HOME');
  {$ifdef DARWIN}
  ReadFolder(Home + '/Library/Fonts', 0);
  ReadFolder('/Library/Fonts', 0);
  ReadFolder('/System/Library/Fonts', 0);
  {$else}
  ReadFolder(Home + '/.fonts', 0);
  ReadFolder(Home + '/.local/share/fonts', 0);
  ReadFolder('/usr/share/fonts', 0);
  ReadFolder('/usr/local/share/fonts', 0);
  {$endif}
end;

destructor TFaces.Destroy;
begin
  Found.Free;
  FByName.Free;
  FList.Free;
  inherited;
end;

procedure TFaces.ReadFolder(const Path: string; Depth: Integer);
var
  Rec: TSearchRec;
  Names: TStringList;
  I: Integer;
begin
  if Depth > 5 then Exit;
  Names := TStringList.Create;
  try
    if FindFirst(Path + '/*', faAnyFile, Rec) = 0 then
    begin
      repeat
        if (Rec.Name = '') or (Rec.Name[1] = '.') then Continue;
        if Rec.Attr and faDirectory <> 0 then
          Names.AddObject(Rec.Name, Self)
        else
          Names.Add(Rec.Name);
      until FindNext(Rec) <> 0;
      FindClose(Rec);
    end;
    Names.Sort;
    for I := 0 to Names.Count - 1 do
      if Names.Objects[I] <> nil then
        ReadFolder(Path + '/' + Names[I], Depth + 1)
      else if (Length(ExtractFileExt(Names[I])) = 4) and
          (Pos(LowerCase(ExtractFileExt(Names[I])), '.ttf.otf.ttc.otc') > 0) then
        ReadFile(Path + '/' + Names[I]);
  finally
    Names.Free;
  end;
end;

{ Only what says which fonts there are }
procedure TFaces.ReadFile(const Path: string);
var
  S: TFileStream;
  Head: TBytes;
  Count, I: Integer;

  function U16(const B: TBytes; At: Integer): Integer;
  begin
    Result := 0;
    if (At >= 0) and (At + 1 < Length(B)) then
      Result := B[At] shl 8 or B[At + 1];
  end;

  function U32(const B: TBytes; At: Integer): Int64;
  begin
    Result := Int64(U16(B, At)) shl 16 or U16(B, At + 2);
  end;

  function Part(At, Size: Int64): TBytes;
  begin
    Result := nil;
    if (At < 0) or (At >= S.Size) then Exit;
    Size := Min(Min(Size, S.Size - At), 1 shl 20);
    SetLength(Result, Size);
    if Size = 0 then Exit;
    S.Position := At;
    S.ReadBuffer(Result[0], Size);
  end;

  procedure ReadOne(At: Int64; Number: Integer);
  var
    Dir, T, Names: TBytes;
    K, N, Id, Platform_, Size, Place, C: Integer;
    Tag: Int64;
    Face: TFontFace;
    Wide: UnicodeString;
    Name, Key: string;
    HasEnglish: Boolean;
  begin
    Dir := Part(At, 12 + 16 * 80);
    Face := TFontFace.Create;
    Face.Path := Path;
    Face.Index := Number;
    Face.Weight := 400;
    Names := nil;
    for K := 0 to Min(U16(Dir, 4), 80) - 1 do
    begin
      Tag := U32(Dir, 12 + 16 * K);
      Place := 20 + 16 * K;
      if Tag = $6E616D65 then
        Names := Part(U32(Dir, Place), U32(Dir, Place + 4))
      else if Tag = $4F532F32 then
      begin
        T := Part(U32(Dir, Place), 80);
        Face.Weight := U16(T, 4);
        if U16(T, 62) and 1 <> 0 then
          Face.IsItalic := True;
      end
      else if Tag = $68656164 then
      begin
        T := Part(U32(Dir, Place), 54);
        if U16(T, 44) and 2 <> 0 then
          Face.IsItalic := True;
      end;
    end;
    N := U16(Names, 2);
    HasEnglish := False;
    for K := 0 to N - 1 do
    begin
      Place := 6 + 12 * K;
      Id := U16(Names, Place + 6);
      if not (Id in [1, 4, 6, 16]) then Continue;
      Platform_ := U16(Names, Place);
      Size := U16(Names, Place + 8);
      C := U16(Names, 4) + U16(Names, Place + 10);
      if (Size = 0) or (C + Size > Length(Names)) then Continue;
      if Platform_ = 1 then
      begin
        if U16(Names, Place + 2) <> 0 then Continue;
        SetString(Name, PAnsiChar(@Names[C]), Size);
      end
      else
      begin
        SetLength(Wide, Size div 2);
        for Size := 1 to Length(Wide) do
          Wide[Size] := WideChar(U16(Names, C + 2 * Size - 2));
        Name := UTF8Encode(Wide);
      end;
      Key := Plain(Name);
      if Key = '' then Continue;
      if Id in [1, 16] then
      begin
        if Face.Families.IndexOf(Key) < 0 then
          Face.Families.Add(Key);
        { The name of the family as a whole wins. }
        if (Face.Title = '') or (Id = 16) and not HasEnglish or
          (Platform_ = 3) and (U16(Names, Place + 4) = $409) and (Id = 16) then
          Face.Title := Name;
        if (Platform_ = 3) and (U16(Names, Place + 4) = $409) and (Id = 16) then
          HasEnglish := True;
      end
      else if Face.Names.IndexOf(Key) < 0 then
        Face.Names.Add(Key);
    end;
    if (Face.Families.Count = 0) and (Face.Names.Count = 0) then
    begin
      Face.Free;
      Exit;
    end;
    FList.Add(Face);
    for K := 0 to Face.Names.Count - 1 do
      if (Length(Face.Names[K]) < 256) and (FByName.FindIndexOf(Face.Names[K]) < 0) then
        FByName.Add(Face.Names[K], Face);
  end;

begin
  try
    S := TFileStream.Create(Path, fmOpenRead or fmShareDenyNone);
  except
    on E: Exception do Exit;
  end;
  try
    try
      Head := Part(0, 12 + 4 * 256);
      if U32(Head, 0) = $74746366 then
      begin
        Count := Min(U32(Head, 8), 256);
        for I := 0 to Count - 1 do
          ReadOne(U32(Head, 12 + 4 * I), I);
      end
      else
        ReadOne(0, 0);
    except
      on E: Exception do ;
    end;
  finally
    S.Free;
  end;
end;

function Faces: TFaces;
begin
  if TheFaces = nil then
    TheFaces := TFaces.Create;
  Result := TheFaces;
end;

procedure AddFontFolder(const Path: string);
begin
  if Folders = nil then
    Folders := TStringList.Create;
  if Folders.IndexOf(Path) < 0 then
    Folders.Add(Path);
end;

{ How far a face is from what is wanted }
function Distance(Face: TFontFace; IsBold, IsItalic: Boolean): Integer;
begin
  if IsBold then
    Result := Abs(Face.Weight - 700)
  else
    Result := Abs(Face.Weight - 400);
  if Face.IsItalic <> IsItalic then
    Inc(Result, 1000);
end;

function FaceOfFamily(const Key: string; IsBold, IsItalic: Boolean): TFontFace;
var
  I, D, Best: Integer;
  Face: TFontFace;
begin
  Result := nil;
  Best := MaxInt;
  for I := 0 to Faces.FList.Count - 1 do
  begin
    Face := TFontFace(Faces.FList[I]);
    if Face.Families.IndexOf(Key) < 0 then Continue;
    D := Distance(Face, IsBold, IsItalic);
    if D < Best then
    begin
      Best := D;
      Result := Face;
    end;
  end;
end;

const
  { Names of the same fonts elsewhere }
  Aliases: array[0..27, 0..1] of string = (
    ('arialmt', 'arial'), ('timesnewromanpsmt', 'timesnewroman'),
    ('timesnewromanps', 'timesnewroman'), ('couriernewpsmt', 'couriernew'),
    ('batangche', 'batang'), ('바탕체', 'batang'), ('바탕', 'batang'), ('굴림', 'gulim'),
    ('굴림체', 'gulimche'), ('돋움', 'dotum'), ('돋움체', 'dotumche'), ('궁서', 'gungsuh'),
    ('맑은고딕', 'malgungothic'), ('malgungothicregular', 'malgungothic'),
    ('나눔고딕', 'nanumgothic'), ('나눔명조', 'nanummyeongjo'), ('함초롬바탕', 'hcrbatang'),
    ('함초롬돋움', 'hcrdotum'), ('arialunicodems', 'arialunicodems'),
    ('calibri', 'carlito'), ('cambria', 'caladea'), ('arial', 'liberationsans'),
    ('helvetica', 'liberationsans'), ('timesnewroman', 'liberationserif'),
    ('times', 'liberationserif'), ('couriernew', 'liberationmono'),
    ('courier', 'liberationmono'), ('symbolmt', 'symbol'));

function FindFace(const Name: string; IsBold, IsItalic: Boolean): TFontFace;
var
  Key, Short: string;
  I: Integer;
begin
  Key := Name;
  if (Length(Key) > 7) and (Key[7] = '+') then
    Delete(Key, 1, 7);
  Key := Plain(Key);
  if (Key = '') or (Length(Key) > 255) then Exit(nil);
  Short := Key;
  for I := 0 to 6 do
    Short := StringReplace(Short, string(
      TStringArray.Create('bold', 'italic', 'oblique', 'regular', 'psmt', 'semi', 'medium')[I]),
      '', []);
  Result := FaceOfFamily(Key, IsBold, IsItalic);
  if (Result = nil) or (Distance(Result, IsBold, IsItalic) > 250) then
    if Faces.FByName.Find(Key) <> nil then
      Result := TFontFace(Faces.FByName.Find(Key));
  if (Result = nil) and (Short <> Key) and (Short <> '') then
    Result := FaceOfFamily(Short, IsBold, IsItalic);
  if Result <> nil then Exit;
  for I := 0 to High(Aliases) do
    if (Aliases[I, 0] = Key) or (Aliases[I, 0] = Short) then
    begin
      Result := FaceOfFamily(Aliases[I, 1], IsBold, IsItalic);
      if Result <> nil then Exit;
    end;
end;

const
  SansFonts: array[0..5] of string = ('helvetica', 'arial', 'liberationsans', 'dejavusans',
    'arialunicodems', 'freesans');
  SerifFonts: array[0..4] of string = ('timesnewroman', 'times', 'liberationserif',
    'dejavuserif', 'freeserif');
  FixedFonts: array[0..4] of string = ('couriernew', 'courier', 'liberationmono', 'menlo',
    'dejavusansmono');
  { Hangul, Japanese and Chinese, the first of them for all that they have }
  EastSans: array[0..14] of string = ('applesdgothicneo', 'malgungothic', 'nanumgothic',
    'notosanscjkkr', 'notosanskr', 'dotum', 'gulim', 'hiraginosans', 'hiraginokakugothicpron',
    'pingfangsc', 'pingfangtc', 'heitisc', 'notosanscjksc', 'wenquanyizenhei', 'ipagothic');
  EastSerif: array[0..11] of string = ('applemyungjo', 'nanummyeongjo', 'batang',
    'notoserifcjkkr', 'notoserifkr', 'hcrbatang', 'hiraginominchopron', 'hiraginominchopro',
    'songtisc', 'songtitc', 'stsong', 'applesdgothicneo');
  SignFonts: array[0..6] of string = ('symbol', 'applesymbols', 'zapfdingbats', 'dejavusans',
    'freeserif', 'arialunicodems', 'unifont');

function IsEastern(Code: LongWord): Boolean;
begin
  Result := (Code >= $1100) and (Code < $1200) or (Code >= $2E80) and (Code < $D7FF) or
    (Code >= $F900) and (Code < $FB00) or (Code >= $FE30) and (Code < $FE50) or
    (Code >= $FF00) and (Code < $FFF0) or (Code >= $20000) and (Code < $30000);
end;

function FaceFor(const Name: string; const Style: TFontStyleOf; Code: LongWord): TFontFace;
var
  Key: string;
  I: Integer;
  Face: TFontFace;

  function Has(Face: TFontFace): Boolean;
  begin
    Result := (Face <> nil) and (Face.Font <> nil) and
      ((Code = 0) or (Face.Font.GlyphOfUnicode(Code) > 0));
  end;

  function Of_(const Names: array of string): TFontFace;
  var
    K: Integer;
  begin
    for K := 0 to High(Names) do
    begin
      Result := FaceOfFamily(Names[K], Style.IsBold, Style.IsItalic);
      if Has(Result) then Exit;
    end;
    Result := nil;
  end;

begin
  Result := FindFace(Name, Style.IsBold, Style.IsItalic);
  if Has(Result) then Exit;
  Key := IntToStr(Ord(Style.IsBold) + 2 * Ord(Style.IsItalic) + 4 * Ord(Style.IsSerif) +
    8 * Ord(Style.IsFixed)) + ':' + IntToHex(Code shr 7, 1);
  Face := TFontFace(Faces.Found.Find(Key));
  if Has(Face) then Exit(Face);
  Result := nil;
  if IsEastern(Code) then
  begin
    if Style.IsSerif then
      Result := Of_(EastSerif);
    if Result = nil then
      Result := Of_(EastSans);
  end;
  if (Result = nil) and Style.IsFixed then
    Result := Of_(FixedFonts);
  if (Result = nil) and Style.IsSerif then
    Result := Of_(SerifFonts);
  if Result = nil then
    Result := Of_(SansFonts);
  if Result = nil then
    Result := Of_(EastSans);
  if Result = nil then
    Result := Of_(SignFonts);
  if (Result = nil) and (Code < $E000) or (Code >= $10000) and (Code < $F0000) then
    for I := 0 to Faces.FList.Count - 1 do
      if Has(TFontFace(Faces.FList[I])) then
      begin
        Result := TFontFace(Faces.FList[I]);
        Break;
      end;
  if (Result <> nil) and (Face = nil) then
    Faces.Found.Add(Key, Result);
end;

procedure ListFamilies(List: TStrings);
var
  I: Integer;
  Names: TStringList;
begin
  Names := TStringList.Create;
  try
    Names.Sorted := True;
    Names.Duplicates := dupIgnore;
    for I := 0 to Faces.FList.Count - 1 do
      if TFontFace(Faces.FList[I]).Title <> '' then
        if TFontFace(Faces.FList[I]).Title[1] <> '.' then
          Names.Add(TFontFace(Faces.FList[I]).Title);
    List.Assign(Names);
  finally
    Names.Free;
  end;
end;

initialization

finalization
  TheFaces.Free;
  Folders.Free;
end.
