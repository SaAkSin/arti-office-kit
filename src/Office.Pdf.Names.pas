{ Names of glyphs and what they stand for, the encodings that PDF files name, and the widths of the
  fonts that every reader has. }
unit Office.Pdf.Names;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs;

type
  TCodeNames = array[0..255] of string;

{ Strings of CFF by their number, up to 390 }
function CffName(Index: Integer): string;
{ Numbers of strings for the glyphs of fonts with the sets of Adobe }
function CffExpertCharset(Glyph: Integer): Integer;
function CffExpertSubset(Glyph: Integer): Integer;
{ The number of the string for a code in the standard encoding, or 0 }
function StandardEncodingSid(Code: Integer): Integer;
{ The glyphs that fonts of a Mac have, up to 257 }
function MacGlyphName(Index: Integer): string;
{ StandardEncoding, MacRomanEncoding, WinAnsiEncoding, Symbol or ZapfDingbats. False when the name is
  none of them. Codes without a glyph are empty. }
function EncodingNames(const Encoding: string; out Names: TCodeNames): Boolean;
{ The characters for a glyph in UTF-8, or nothing }
function TextOfGlyphName(const Name: string): string;
{ The first character of them, or 0 }
function UnicodeOfName(const Name: string): LongWord;
{ The name that a character has in fonts, or nothing }
function NameOfUnicode(Code: LongWord): string;
{ The width of a character in one of the 14 standard fonts, for a size of 1000. Below 0 when the
  font is none of them or has no such character. }
function StandardWidth(const Font: string; Code: LongWord): Integer;
{ The name of the standard font that a name means, such as Helvetica-Bold for Arial,Bold, or
  nothing }
function StandardFontOf(const Name: string): string;

function Utf8Of(Code: LongWord): string;
{ The next character of a text. Pos goes behind it. }
function NextCode(const Text: string; var Pos: Integer): LongWord;

implementation

uses
  Office.Pdf.Tables;

type
  TNames = class
  private
    function Section(const Name: string): string;
  public
    Text: string;
    Cff, Mac: array of string;
    Expert, Subset: array of Integer;
    StandardSids: array[0..255] of Integer;
    { The glyph names, with the place of their characters in the text }
    Glyphs: TFPHashList;
    Characters: TFPHashList;
    Widths: TStringList;
    constructor Create;
    destructor Destroy; override;
    procedure ReadGlyphs;
    function WidthsOf(const Font: string): TFPHashList;
  end;

var
  TheNames: TNames;

function Tables: TNames;
begin
  if TheNames = nil then
    TheNames := TNames.Create;
  Result := TheNames;
end;

function Parts(const Text: string): TStringArray;
begin
  Result := Text.Split([' ']);
end;

constructor TNames.Create;
var
  Bytes: TBytes;
  P: TStringArray;
  I, K: Integer;
  Codes: TCodeNames;
begin
  inherited;
  Bytes := PdfNameTables;
  SetString(Text, PAnsiChar(@Bytes[0]), Length(Bytes));
  Widths := TStringList.Create;
  Widths.OwnsObjects := True;
  P := Parts(Section('cff'));
  SetLength(Cff, Length(P));
  for I := 0 to High(P) do
    Cff[I] := P[I];
  P := Parts(Section('mac'));
  SetLength(Mac, Length(P));
  for I := 0 to High(P) do
    Mac[I] := P[I];
  P := Parts(Section('expert'));
  SetLength(Expert, Length(P));
  for I := 0 to High(P) do
    Expert[I] := StrToInt(P[I]);
  P := Parts(Section('subset'));
  SetLength(Subset, Length(P));
  for I := 0 to High(P) do
    Subset[I] := StrToInt(P[I]);
  P := Parts(Section('StandardEncoding'));
  for I := 0 to 255 do
  begin
    Codes[I] := P[I];
    if Codes[I] <> '-' then
      for K := 1 to High(Cff) do
        if Cff[K] = Codes[I] then
        begin
          StandardSids[I] := K;
          Break;
        end;
  end;
end;

destructor TNames.Destroy;
begin
  Glyphs.Free;
  Characters.Free;
  Widths.Free;
  inherited;
end;

function TNames.Section(const Name: string): string;
var
  First, Last: Integer;
begin
  First := Pos('[' + Name + ']'#10, Text);
  if First = 0 then Exit('');
  First := First + Length(Name) + 3;
  Last := Pos(#10'[', Text, First);
  if Last = 0 then
    Last := Length(Text) + 1;
  Result := Copy(Text, First, Last - First);
end;

procedure TNames.ReadGlyphs;
var
  At, Space, Last, Till, Code: Integer;
  Name, Key: string;
begin
  Glyphs := TFPHashList.Create;
  Characters := TFPHashList.Create;
  At := Pos('[glyphs]'#10, Text) + 9;
  Till := Pos(#10'[', Text, At);
  while At < Till do
  begin
    Last := Pos(#10, Text, At);
    Space := Pos(' ', Text, At);
    Name := Copy(Text, At, Space - At);
    Glyphs.Add(Name, Pointer(PtrInt(Space + 1)));
    Key := Copy(Text, Space + 1, Last - Space - 1);
    { Of names for the same character, the shortest one is what fonts have. }
    if Pos(' ', Key) = 0 then
    begin
      Code := Characters.FindIndexOf(Key);
      if Code < 0 then
        Characters.Add(Key, Pointer(PtrInt(At)))
      else if Pos(' ', Text, PtrInt(Characters[Code])) - PtrInt(Characters[Code]) >
        Length(Name) then
        Characters[Code] := Pointer(PtrInt(At));
    end;
    At := Last + 1;
  end;
end;

function TNames.WidthsOf(const Font: string): TFPHashList;
var
  I, K: Integer;
  P: TStringArray;
begin
  I := Widths.IndexOf(Font);
  if I < 0 then
  begin
    Result := TFPHashList.Create;
    P := Parts(Section('w:' + Font));
    for I := 0 to High(P) do
    begin
      K := Pos(':', P[I]);
      if K > 0 then
        Result.Add(Copy(P[I], 1, K - 1), Pointer(PtrInt(StrToInt(Copy(P[I], K + 1, MaxInt)) + 1)));
    end;
    Widths.AddObject(Font, Result);
  end
  else
    Result := TFPHashList(Widths.Objects[I]);
end;

function CffName(Index: Integer): string;
begin
  Result := '';
  if (Index >= 0) and (Index < Length(Tables.Cff)) then
    Result := Tables.Cff[Index];
end;

function CffExpertCharset(Glyph: Integer): Integer;
begin
  Result := 0;
  if (Glyph >= 0) and (Glyph < Length(Tables.Expert)) then
    Result := Tables.Expert[Glyph];
end;

function CffExpertSubset(Glyph: Integer): Integer;
begin
  Result := 0;
  if (Glyph >= 0) and (Glyph < Length(Tables.Subset)) then
    Result := Tables.Subset[Glyph];
end;

function StandardEncodingSid(Code: Integer): Integer;
begin
  Result := 0;
  if (Code >= 0) and (Code < 256) then
    Result := Tables.StandardSids[Code];
end;

function MacGlyphName(Index: Integer): string;
begin
  Result := '';
  if (Index >= 0) and (Index < Length(Tables.Mac)) then
    Result := Tables.Mac[Index];
end;

function EncodingNames(const Encoding: string; out Names: TCodeNames): Boolean;
var
  P: TStringArray;
  I: Integer;
begin
  for I := 0 to 255 do
    Names[I] := '';
  Result := (Encoding = 'StandardEncoding') or (Encoding = 'MacRomanEncoding') or
    (Encoding = 'WinAnsiEncoding') or (Encoding = 'Symbol') or (Encoding = 'ZapfDingbats');
  if not Result then Exit;
  P := Parts(Tables.Section(Encoding));
  for I := 0 to High(P) do
    if P[I] <> '-' then
      Names[I] := P[I];
end;

function Utf8Of(Code: LongWord): string;
begin
  if Code < $80 then
    Result := AnsiChar(Code)
  else if Code < $800 then
    Result := AnsiChar($C0 or Code shr 6) + AnsiChar($80 or Code and $3F)
  else if Code < $10000 then
    Result := AnsiChar($E0 or Code shr 12) + AnsiChar($80 or (Code shr 6) and $3F) +
      AnsiChar($80 or Code and $3F)
  else
    Result := AnsiChar($F0 or (Code shr 18) and 7) + AnsiChar($80 or (Code shr 12) and $3F) +
      AnsiChar($80 or (Code shr 6) and $3F) + AnsiChar($80 or Code and $3F);
end;

function NextCode(const Text: string; var Pos: Integer): LongWord;
var
  B, N: Integer;
begin
  B := Ord(Text[Pos]);
  Inc(Pos);
  if B < $C0 then Exit(B);
  if B < $E0 then
  begin
    N := 1;
    Result := B and $1F;
  end
  else if B < $F0 then
  begin
    N := 2;
    Result := B and $0F;
  end
  else
  begin
    N := 3;
    Result := B and 7;
  end;
  while (N > 0) and (Pos <= Length(Text)) and (Ord(Text[Pos]) and $C0 = $80) do
  begin
    Result := Result shl 6 or LongWord(Ord(Text[Pos]) and $3F);
    Inc(Pos);
    Dec(N);
  end;
end;

{ The number after a sign such as uni, when nothing else is there }
function HexOf(const Text: string; out Value: LongWord): Boolean;
var
  I: Integer;
begin
  Value := 0;
  Result := Text <> '';
  for I := 1 to Length(Text) do
    if not (Text[I] in ['0'..'9', 'A'..'F', 'a'..'f']) then Exit(False);
  if Length(Text) <= 6 then
    Value := StrToInt('$' + Text)
  else
    Result := False;
end;

function TextOfGlyphName(const Name: string): string;
var
  T: TNames;
  At, I, Last: Integer;
  S: string;
  Code: LongWord;
begin
  Result := '';
  if (Name = '') or (Name = '.notdef') or (Length(Name) > 200) then Exit;
  T := Tables;
  if T.Glyphs = nil then
    T.ReadGlyphs;
  At := PtrInt(T.Glyphs.Find(Name));
  if At > 0 then
  begin
    Last := Pos(#10, T.Text, At);
    for S in Copy(T.Text, At, Last - At).Split([' ']) do
      Result := Result + Utf8Of(StrToInt('$' + S));
    Exit;
  end;
  { Another form of a letter }
  I := Pos('.', Name);
  if I > 1 then Exit(TextOfGlyphName(Copy(Name, 1, I - 1)));
  if (Pos('_', Name) > 1) then
  begin
    for S in Name.Split(['_']) do
      Result := Result + TextOfGlyphName(S);
    Exit;
  end;
  if (Copy(Name, 1, 3) = 'uni') and (Length(Name) >= 7) and (Length(Name) mod 4 = 3) then
  begin
    I := 4;
    while I < Length(Name) do
    begin
      if not HexOf(Copy(Name, I, 4), Code) then Exit;
      Result := Result + Utf8Of(Code);
      Inc(I, 4);
    end;
  end
  else if (Name[1] = 'u') and (Length(Name) in [5..7]) and HexOf(Copy(Name, 2, 6), Code) and
    (Code < $110000) then
    Result := Utf8Of(Code);
end;

function UnicodeOfName(const Name: string): LongWord;
var
  S: string;
  At: Integer;
begin
  Result := 0;
  S := TextOfGlyphName(Name);
  At := 1;
  if S <> '' then
    Result := NextCode(S, At);
end;

function NameOfUnicode(Code: LongWord): string;
var
  T: TNames;
  At: Integer;
begin
  Result := '';
  T := Tables;
  if T.Glyphs = nil then
    T.ReadGlyphs;
  At := PtrInt(T.Characters.Find(IntToHex(Code, 1)));
  if At = 0 then
    At := PtrInt(T.Characters.Find(IntToHex(Code, 4)));
  if At > 0 then
    Result := Copy(T.Text, At, Pos(' ', T.Text, At) - At);
end;

function StandardWidth(const Font: string; Code: LongWord): Integer;
begin
  if Pos('Courier', Font) = 1 then Exit(600);
  Result := Integer(PtrInt(Tables.WidthsOf(Font).Find(IntToHex(Code, 1)))) - 1;
end;

function StandardFontOf(const Name: string): string;
var
  S, Base: string;
  IsBold, IsItalic: Boolean;
  I: Integer;
begin
  Result := '';
  S := LowerCase(StringReplace(Name, ' ', '', [rfReplaceAll]));
  { The mark of a part of a font }
  if (Length(S) > 7) and (S[7] = '+') then
    Delete(S, 1, 7);
  IsBold := Pos('bold', S) > 0;
  IsItalic := (Pos('italic', S) > 0) or (Pos('oblique', S) > 0);
  Base := S;
  I := Pos(',', Base);
  if I = 0 then
    I := Pos('-', Base);
  if I > 0 then
    Base := Copy(Base, 1, I - 1);
  if (Base = 'arial') or (Base = 'arialmt') or (Base = 'helvetica') or (Base = 'arialbold') then
    Result := 'Helvetica'
  else if (Base = 'timesnewroman') or (Base = 'timesnewromanps') or (Base = 'timesnewromanpsmt') or
    (Base = 'times') then
    Result := 'Times'
  else if (Base = 'couriernew') or (Base = 'couriernewpsmt') or (Base = 'couriernewps') or
    (Base = 'courier') then
    Result := 'Courier'
  else if (Base = 'symbol') or (Base = 'symbolmt') then
    Exit('Symbol')
  else if Base = 'zapfdingbats' then
    Exit('ZapfDingbats')
  else
    Exit;
  if Result = 'Times' then
  begin
    if IsBold and IsItalic then
      Result := 'Times-BoldItalic'
    else if IsBold then
      Result := 'Times-Bold'
    else if IsItalic then
      Result := 'Times-Italic'
    else
      Result := 'Times-Roman';
  end
  else if IsBold and IsItalic then
    Result := Result + '-BoldOblique'
  else if IsBold then
    Result := Result + '-Bold'
  else if IsItalic then
    Result := Result + '-Oblique';
end;

initialization

finalization
  TheNames.Free;
end.
