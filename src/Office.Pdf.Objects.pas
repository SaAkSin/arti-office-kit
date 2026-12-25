{ The objects that a PDF file is made of. Reading finds them by the tables of the file, or by going
  through all of it when these are broken. Every object belongs to its file, and none that was
  read is changed: an edit puts a copy in its place, so that undoing only has to put the old one
  back, and a file can be written as the old bytes with the changes behind them. }
unit Office.Pdf.Objects;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.Pdf.Crypt;

type
  EPdfFile = class(Exception);
  { The file is encrypted, and the password was not the right one. }
  EPdfPassword = class(EPdfFile);

  TPdfKind = (pkNull, pkBool, pkInt, pkReal, pkString, pkName, pkArray, pkDict, pkStream, pkRef);

  TPdfFile = class;
  TPdfObj = class;
  TPdfObjs = array of TPdfObj;
  TPdfNumbers = array of Double;

  TPdfObj = class
  private
    FFile: TPdfFile;
    FCount: Integer;
    FItems: TPdfObjs;
    FKeys: array of string;
    function GetItem(Index: Integer): TPdfObj;
    function GetKey(Index: Integer): string;
    function IndexOfKey(const Key: string): Integer;
  public
    Kind: TPdfKind;
    { A whole number, the number of the object of a reference, or 0 and 1 }
    Int: Int64;
    { Of a reference }
    Gen: Integer;
    Real: Double;
    { The bytes of a string or of a name }
    Str: string;
    { The bytes of a stream as they are in the file, or those that were given to it. The object
      that it was read for has the key for them. }
    Start, Size: Int64;
    Data: TBytes;
    HasData: Boolean;
    CryptNum, CryptGen: Integer;
    { Items of an array or a dictionary, with what references lead to }
    function At(Index: Integer): TPdfObj;
    function Get(const Key: string): TPdfObj; overload;
    { The first of two names, as in pictures within a page }
    function Get(const Key, Short: string): TPdfObj; overload;
    function Has(const Key: string): Boolean;
    { The reference itself }
    function Raw(const Key: string): TPdfObj;
    function Num(Default: Double = 0): Double;
    function AsInt(Default: Integer = 0): Integer;
    function AsBool(Default: Boolean = False): Boolean;
    function IsNum: Boolean;
    function IsDict: Boolean;
    function IsName(const Name: string): Boolean;
    function IsNull: Boolean;
    { A text for people, in UTF-8 }
    function Text: string;
    { Only for objects that are new, or that TPdfFile.Edit gave }
    procedure Put(const Key: string; Value: TPdfObj); overload;
    procedure Put(const Key: string; Value: Double); overload;
    procedure PutInt(const Key: string; Value: Int64);
    procedure PutName(const Key, Value: string);
    procedure PutText(const Key, Value: string);
    procedure Remove(const Key: string);
    procedure Add(Value: TPdfObj); overload;
    procedure Add(Value: Double); overload;
    procedure Insert(Index: Integer; Value: TPdfObj);
    procedure Delete(Index: Integer);
    procedure SetData(const Bytes: TBytes; Packed_: Boolean = True);
    { The numbers of an array }
    function Numbers: TPdfNumbers;
    { Of an array or a dictionary }
    property Count: Integer read FCount;
    { With what references lead to, and with the references themselves }
    property Values[Index: Integer]: TPdfObj read At; default;
    property Items[Index: Integer]: TPdfObj read GetItem;
    property Keys[Index: Integer]: string read GetKey;
    property Owner: TPdfFile read FFile;
  end;

  TPdfEntryKind = (peFree, peOffset, pePacked, peMemory);
  TPdfEntry = record
    Kind: TPdfEntryKind;
    { In the file, or the number of the stream that has it }
    Offset: Int64;
    Gen, Index: Integer;
    Value: TPdfObj;
    { While it is read. A length that leads back to its own stream would go on forever. }
    Busy: Boolean;
    { It differs from the file. }
    Changed: Boolean;
  end;

  { What an object was before a step and after it }
  TPdfChange = record
    Num: Integer;
    Before, After: TPdfEntry;
  end;
  TPdfChanges = array of TPdfChange;

  TPdfLexer = class
  private
    FFile: TPdfFile;
    FData: TBytes;
    function ReadString: TPdfObj;
    function ReadHex: TPdfObj;
    function ReadName: TPdfObj;
    function ReadNumber: TPdfObj;
    function NewObj(Kind: TPdfKind): TPdfObj;
  public
    Pos: Integer;
    Last: Integer;
    { The object whose strings are read, for their key }
    CryptNum, CryptGen: Integer;
    { References are only in files, and not in the contents of pages. }
    WithRefs: Boolean;
    constructor Create(AFile: TPdfFile; const AData: TBytes);
    procedure SkipSpace;
    { The next object. Nil at the end, and for a word, which is then in Word. }
    function Read(out Word: string; Depth: Integer = 0): TPdfObj;
    property Data: TBytes read FData;
  end;

  TPdfFile = class
  private
    FBytes: TBytes;
    FObjects: TFPObjectList;
    FEntries: array of TPdfEntry;
    FCount: Integer;
    FTrailer: TPdfObj;
    FNull: TPdfObj;
    FCrypt: TPdfCrypt;
    FStartXref: Int64;
    FHasXrefStream: Boolean;
    FRepaired: Boolean;
    FVersion: string;
    FStep: TPdfChanges;
    FInStep: Boolean;
    { Streams with other objects, unpacked }
    FPacks: TFPHashList;
    { Where objects are that the table does not tell right }
    FFound: TFPHashList;
    procedure Grow(Num: Integer);
    procedure ReadTables;
    function ReadTable(At: Int64; out Trailer: TPdfObj): Boolean;
    function ReadXrefStream(At: Int64; out Trailer: TPdfObj): Boolean;
    procedure Repair;
    procedure SetUpCrypt(const Password: string);
    function FindObject(Num: Integer): Int64;
    function LoadAt(Num: Integer): TPdfObj;
    function LoadPacked(Num: Integer): TPdfObj;
    procedure Keep(Num: Integer);
    function HasPages: Boolean;
  public
    { Raises EPdfPassword or EPdfFile }
    constructor Create(const ABytes: TBytes; const Password: string = '');
    { Without pages }
    constructor CreateEmpty;
    destructor Destroy; override;
    function Load(Num: Integer): TPdfObj;
    function Resolve(Obj: TPdfObj): TPdfObj;
    { New objects }
    function NewObj(Kind: TPdfKind): TPdfObj;
    function NewDict(const TypeName: string = ''): TPdfObj;
    function NewArray: TPdfObj;
    function NewNumbers(const Values: array of Double): TPdfObj;
    function NewInt(Value: Int64): TPdfObj;
    function NewReal(Value: Double): TPdfObj;
    function NewBool(Value: Boolean): TPdfObj;
    function NewName(const Value: string): TPdfObj;
    function NewString(const Bytes: string): TPdfObj;
    { A text for people }
    function NewText(const Value: string): TPdfObj;
    function NewStream(const Bytes: TBytes): TPdfObj;
    function NewRef(Num: Integer; Gen: Integer = 0): TPdfObj;
    { Gives the object a number of its own }
    function AddObject(Obj: TPdfObj): TPdfObj;
    { The copy that takes the place of the object with this number }
    function Edit(Num: Integer): TPdfObj;
    { The array or dictionary under the key of an object that is edited, as a copy that can be
      changed. Made when it is not there. }
    function EditInside(Holder: TPdfObj; const Key: string; Kind: TPdfKind): TPdfObj;
    procedure Replace(Num: Integer; Obj: TPdfObj);
    procedure Free_(Num: Integer);
    function Clone(Obj: TPdfObj): TPdfObj;
    { Copies an object of another file with all that it leads to. Map has the numbers of what is
      here already: pairs of the old and the new one. }
    function Import(Obj: TPdfObj; Map: TFPHashList; Depth: Integer = 0): TPdfObj;
    { What changes between these is one step. }
    procedure BeginStep;
    function EndStep: TPdfChanges;
    procedure TakeBack(const Changes: TPdfChanges);
    procedure DoAgain(const Changes: TPdfChanges);
    { The bytes of a stream without the filters of the file. The last filter stays when it is one
      for pictures, and is then in PictureFilter. }
    function Decode(Stream: TPdfObj; out PictureFilter: string; out Parms: TPdfObj): TBytes;
      overload;
    function Decode(Stream: TPdfObj): TBytes; overload;
    { The bytes as they are in the file, without the encryption }
    function RawData(Stream: TPdfObj): TBytes;
    { The old bytes with the changes behind them }
    function SaveChanges: TBytes;
    { All that can be reached, and nothing else. An empty password takes the encryption off. }
    function SaveNew(Crypt: TPdfCrypt; KeepsCrypt: Boolean = False): TBytes;
    function Changed: Boolean;
    { The tables of the file were broken. It can only be written anew. }
    property Repaired: Boolean read FRepaired;
    property Trailer: TPdfObj read FTrailer;
    property Null: TPdfObj read FNull;
    property Crypt: TPdfCrypt read FCrypt;
    property Bytes: TBytes read FBytes;
    property Version: string read FVersion;
    property Count: Integer read FCount;
    { How many objects are in memory }
    function ObjectCount: Integer;
  end;

function PdfNumber(Value: Double): string;
{ UTF-8 for what a string of a file says, and back }
function PdfTextOf(const Bytes: string): string;
function PdfBytesOf(const Text: string): string;
procedure WritePdfObj(Out_: TStream; Obj: TPdfObj; Crypt: TPdfCrypt; Num, Gen: Integer);

{ Why a file was not read, for the user }
function PdfProblem(E: Exception): string;

implementation

uses
  Math, Office.Pdf.Filters;

const
  MaxDepth = 200;
  MaxNumber = 8388607;

function IsSpace(B: Byte): Boolean; inline;
begin
  Result := B in [0, 9, 10, 12, 13, 32];
end;

function IsBreak(B: Byte): Boolean; inline;
begin
  Result := B in [0, 9, 10, 12, 13, 32, Ord('('), Ord(')'), Ord('<'), Ord('>'), Ord('['),
    Ord(']'), Ord('{'), Ord('}'), Ord('/'), Ord('%')];
end;

{ Texts }

const
  { The letters of PDFDocEncoding that are not those of Latin 1 }
  DocCodes18: array[$18..$1F] of Word = ($2D8, $2C7, $2C6, $2D9, $2DD, $2DB, $2DA, $2DC);
  DocCodes80: array[$80..$A0] of Word = ($2022, $2020, $2021, $2026, $2014, $2013, $192, $2044,
    $2039, $203A, $2212, $2030, $201E, $201C, $201D, $2018, $2019, $201A, $2122, $FB01, $FB02,
    $141, $152, $160, $178, $17D, $131, $142, $153, $161, $17E, $FFFD, $20AC);

function PdfTextOf(const Bytes: string): string;
var
  Wide: UnicodeString;
  I, N: Integer;
  Big: Boolean;
begin
  if (Length(Bytes) >= 2) and ((Ord(Bytes[1]) = $FE) and (Ord(Bytes[2]) = $FF) or
    (Ord(Bytes[1]) = $FF) and (Ord(Bytes[2]) = $FE)) then
  begin
    Big := Ord(Bytes[1]) = $FE;
    SetLength(Wide, (Length(Bytes) - 2) div 2);
    N := 0;
    I := 3;
    while I < Length(Bytes) do
    begin
      Inc(N);
      if Big then
        Wide[N] := WideChar(Ord(Bytes[I]) shl 8 or Ord(Bytes[I + 1]))
      else
        Wide[N] := WideChar(Ord(Bytes[I + 1]) shl 8 or Ord(Bytes[I]));
      { The language of the text can stand between two of these. }
      if Wide[N] = #$1B then
      begin
        Dec(N);
        Inc(I, 2);
        while (I < Length(Bytes)) and not ((Bytes[I] = #0) and (Bytes[I + 1] = #$1B)) do
          Inc(I, 2);
      end;
      Inc(I, 2);
    end;
    SetLength(Wide, N);
    Exit(UTF8Encode(Wide));
  end;
  if (Length(Bytes) >= 3) and (Ord(Bytes[1]) = $EF) and (Ord(Bytes[2]) = $BB) and
    (Ord(Bytes[3]) = $BF) then
    Exit(Copy(Bytes, 4, MaxInt));
  SetLength(Wide, Length(Bytes));
  for I := 1 to Length(Bytes) do
    case Ord(Bytes[I]) of
      $18..$1F: Wide[I] := WideChar(DocCodes18[Ord(Bytes[I])]);
      $80..$A0: Wide[I] := WideChar(DocCodes80[Ord(Bytes[I])]);
    else
      Wide[I] := WideChar(Ord(Bytes[I]));
    end;
  Result := UTF8Encode(Wide);
end;

function PdfBytesOf(const Text: string): string;
var
  Wide: UnicodeString;
  I: Integer;
  Plain: Boolean;
begin
  Plain := True;
  for I := 1 to Length(Text) do
    if not (Ord(Text[I]) in [9, 10, 13, 32..126]) then
      Plain := False;
  if Plain then Exit(Text);
  Wide := UTF8Decode(Text);
  SetLength(Result, 2 + 2 * Length(Wide));
  Byte(Result[1]) := $FE;
  Byte(Result[2]) := $FF;
  for I := 1 to Length(Wide) do
  begin
    Byte(Result[1 + 2 * I]) := Ord(Wide[I]) shr 8;
    Byte(Result[2 + 2 * I]) := Ord(Wide[I]) and $FF;
  end;
end;

function PdfNumber(Value: Double): string;
var
  Whole, Part: Int64;
begin
  if IsNan(Value) or IsInfinite(Value) then Exit('0');
  Value := EnsureRange(Value, -1E12, 1E12);
  Whole := Round(Abs(Value) * 100000);
  Part := Whole mod 100000;
  Whole := Whole div 100000;
  Result := IntToStr(Whole);
  if Part <> 0 then
  begin
    Result := Result + '.' + Copy(IntToStr(100000 + Part), 2, 5);
    while Result[Length(Result)] = '0' do
      SetLength(Result, Length(Result) - 1);
  end;
  if (Value < 0) and (Result <> '0') then
    Result := '-' + Result;
end;

{ TPdfObj }

function TPdfObj.GetItem(Index: Integer): TPdfObj;
begin
  if (Index < 0) or (Index >= FCount) then Exit(FFile.FNull);
  Result := FItems[Index];
end;

function TPdfObj.GetKey(Index: Integer): string;
begin
  Result := FKeys[Index];
end;

function TPdfObj.IndexOfKey(const Key: string): Integer;
begin
  if Kind in [pkDict, pkStream] then
    for Result := FCount - 1 downto 0 do
      if FKeys[Result] = Key then Exit;
  Result := -1;
end;

function TPdfObj.At(Index: Integer): TPdfObj;
begin
  Result := FFile.Resolve(GetItem(Index));
end;

function TPdfObj.Raw(const Key: string): TPdfObj;
begin
  Result := GetItem(IndexOfKey(Key));
end;

function TPdfObj.Get(const Key: string): TPdfObj;
begin
  Result := FFile.Resolve(GetItem(IndexOfKey(Key)));
end;

function TPdfObj.Get(const Key, Short: string): TPdfObj;
begin
  Result := Get(Key);
  if Result.Kind = pkNull then
    Result := Get(Short);
end;

function TPdfObj.Has(const Key: string): Boolean;
begin
  Result := Get(Key).Kind <> pkNull;
end;

function TPdfObj.IsNum: Boolean;
begin
  Result := Kind in [pkInt, pkReal];
end;

function TPdfObj.IsDict: Boolean;
begin
  Result := Kind in [pkDict, pkStream];
end;

function TPdfObj.IsNull: Boolean;
begin
  Result := Kind = pkNull;
end;

function TPdfObj.IsName(const Name: string): Boolean;
begin
  Result := (Kind = pkName) and (Str = Name);
end;

function TPdfObj.Num(Default: Double): Double;
begin
  case Kind of
    pkInt: Result := Int;
    pkReal: Result := Real;
  else
    Result := Default;
  end;
end;

function TPdfObj.AsInt(Default: Integer): Integer;
begin
  case Kind of
    pkInt: Result := EnsureRange(Int, -MaxInt, MaxInt);
    pkReal: Result := Trunc(EnsureRange(Real, -MaxInt, MaxInt));
  else
    Result := Default;
  end;
end;

function TPdfObj.AsBool(Default: Boolean): Boolean;
begin
  if Kind = pkBool then
    Result := Int <> 0
  else
    Result := Default;
end;

function TPdfObj.Text: string;
begin
  case Kind of
    pkString: Result := PdfTextOf(Str);
    pkName: Result := Str;
    pkStream: Result := PdfTextOf(BytesToText(FFile.Decode(Self)));
    pkInt: Result := IntToStr(Int);
    pkReal: Result := PdfNumber(Real);
  else
    Result := '';
  end;
end;

function TPdfObj.Numbers: TPdfNumbers;
var
  I: Integer;
begin
  Result := nil;
  if Kind <> pkArray then Exit;
  SetLength(Result, FCount);
  for I := 0 to FCount - 1 do
    Result[I] := At(I).Num;
end;

procedure TPdfObj.Add(Value: TPdfObj);
begin
  if FCount = Length(FItems) then
    SetLength(FItems, FCount * 2 + 4);
  FItems[FCount] := Value;
  Inc(FCount);
end;

procedure TPdfObj.Add(Value: Double);
begin
  if Frac(Value) = 0 then
    Add(FFile.NewInt(Round(Value)))
  else
    Add(FFile.NewReal(Value));
end;

procedure TPdfObj.Insert(Index: Integer; Value: TPdfObj);
var
  I: Integer;
begin
  Add(Value);
  for I := FCount - 1 downto Index + 1 do
    FItems[I] := FItems[I - 1];
  FItems[Index] := Value;
end;

procedure TPdfObj.Delete(Index: Integer);
var
  I: Integer;
begin
  for I := Index to FCount - 2 do
  begin
    FItems[I] := FItems[I + 1];
    if FKeys <> nil then
      FKeys[I] := FKeys[I + 1];
  end;
  Dec(FCount);
end;

procedure TPdfObj.Put(const Key: string; Value: TPdfObj);
var
  I: Integer;
begin
  I := IndexOfKey(Key);
  if I >= 0 then
  begin
    FItems[I] := Value;
    Exit;
  end;
  Add(Value);
  if Length(FKeys) < Length(FItems) then
    SetLength(FKeys, Length(FItems));
  FKeys[FCount - 1] := Key;
end;

procedure TPdfObj.Put(const Key: string; Value: Double);
begin
  if Frac(Value) = 0 then
    Put(Key, FFile.NewInt(Round(Value)))
  else
    Put(Key, FFile.NewReal(Value));
end;

procedure TPdfObj.PutInt(const Key: string; Value: Int64);
begin
  Put(Key, FFile.NewInt(Value));
end;

procedure TPdfObj.PutName(const Key, Value: string);
begin
  Put(Key, FFile.NewName(Value));
end;

procedure TPdfObj.PutText(const Key, Value: string);
begin
  Put(Key, FFile.NewText(Value));
end;

procedure TPdfObj.Remove(const Key: string);
var
  I: Integer;
begin
  I := IndexOfKey(Key);
  if I >= 0 then
    Delete(I);
end;

procedure TPdfObj.SetData(const Bytes: TBytes; Packed_: Boolean);
begin
  HasData := True;
  CryptNum := 0;
  Remove('DecodeParms');
  Remove('Filter');
  if Packed_ and (Length(Bytes) > 60) then
  begin
    Data := ZlibPack(Bytes);
    PutName('Filter', 'FlateDecode');
  end
  else
    Data := Bytes;
  PutInt('Length', Length(Data));
end;

{ TPdfLexer }

constructor TPdfLexer.Create(AFile: TPdfFile; const AData: TBytes);
begin
  inherited Create;
  FFile := AFile;
  FData := AData;
  Last := Length(AData);
end;

function TPdfLexer.NewObj(Kind: TPdfKind): TPdfObj;
begin
  Result := FFile.NewObj(Kind);
end;

procedure TPdfLexer.SkipSpace;
begin
  while Pos < Last do
    if IsSpace(FData[Pos]) then
      Inc(Pos)
    else if FData[Pos] = Ord('%') then
      while (Pos < Last) and not (FData[Pos] in [10, 13]) do
        Inc(Pos)
    else
      Break;
end;

function TPdfLexer.ReadString: TPdfObj;
var
  Text: string;
  N, Level, Code, I: Integer;
  B: Byte;

  procedure Put(Value: Byte);
  begin
    if N = Length(Text) then
      SetLength(Text, N * 2 + 32);
    Inc(N);
    Byte(Text[N]) := Value;
  end;

begin
  Text := '';
  N := 0;
  Level := 1;
  Inc(Pos);
  while Pos < Last do
  begin
    B := FData[Pos];
    Inc(Pos);
    case B of
      Ord('('):
        begin
          Inc(Level);
          Put(B);
        end;
      Ord(')'):
        begin
          Dec(Level);
          if Level = 0 then Break;
          Put(B);
        end;
      13:
        begin
          if (Pos < Last) and (FData[Pos] = 10) then
            Inc(Pos);
          Put(10);
        end;
      Ord('\'):
        begin
          if Pos >= Last then Break;
          B := FData[Pos];
          Inc(Pos);
          case Chr(B) of
            'n': Put(10);
            'r': Put(13);
            't': Put(9);
            'b': Put(8);
            'f': Put(12);
            #13:
              if (Pos < Last) and (FData[Pos] = 10) then
                Inc(Pos);
            #10: ;
            '0'..'7':
              begin
                Code := B - 48;
                for I := 1 to 2 do
                  if (Pos < Last) and (FData[Pos] in [48..55]) then
                  begin
                    Code := Code * 8 + FData[Pos] - 48;
                    Inc(Pos);
                  end
                  else
                    Break;
                Put(Code and $FF);
              end;
          else
            Put(B);
          end;
        end;
    else
      Put(B);
    end;
  end;
  SetLength(Text, N);
  Result := NewObj(pkString);
  Result.Str := Text;
end;

function HexValue(B: Byte): Integer; inline;
begin
  case B of
    48..57: Result := B - 48;
    65..70: Result := B - 55;
    97..102: Result := B - 87;
  else
    Result := -1;
  end;
end;

function TPdfLexer.ReadHex: TPdfObj;
var
  Text: string;
  N, V, High_: Integer;
begin
  Inc(Pos);
  Text := '';
  N := 0;
  High_ := -1;
  while (Pos < Last) and (FData[Pos] <> Ord('>')) do
  begin
    V := HexValue(FData[Pos]);
    Inc(Pos);
    if V < 0 then Continue;
    if High_ < 0 then
      High_ := V
    else
    begin
      if N = Length(Text) then
        SetLength(Text, N * 2 + 32);
      Inc(N);
      Byte(Text[N]) := High_ shl 4 or V;
      High_ := -1;
    end;
  end;
  Inc(Pos);
  SetLength(Text, N);
  if High_ >= 0 then
    Text := Text + Chr(High_ shl 4);
  Result := NewObj(pkString);
  Result.Str := Text;
end;

function TPdfLexer.ReadName: TPdfObj;
var
  From, N, A, B: Integer;
  Name: string;
begin
  Inc(Pos);
  From := Pos;
  while (Pos < Last) and not IsBreak(FData[Pos]) do
    Inc(Pos);
  SetLength(Name, Pos - From);
  N := 0;
  while From < Pos do
  begin
    Inc(N);
    Byte(Name[N]) := FData[From];
    if (FData[From] = Ord('#')) and (From + 2 < Pos) then
    begin
      A := HexValue(FData[From + 1]);
      B := HexValue(FData[From + 2]);
      if (A >= 0) and (B >= 0) then
      begin
        Byte(Name[N]) := A shl 4 or B;
        Inc(From, 2);
      end;
    end;
    Inc(From);
  end;
  SetLength(Name, N);
  Result := NewObj(pkName);
  Result.Str := Name;
end;

function TPdfLexer.ReadNumber: TPdfObj;
var
  Negative, HasPoint: Boolean;
  Whole: Int64;
  Value, Part: Double;
  Digits: Integer;
begin
  Negative := False;
  while (Pos < Last) and (FData[Pos] in [Ord('+'), Ord('-')]) do
  begin
    if FData[Pos] = Ord('-') then
      Negative := True;
    Inc(Pos);
  end;
  Whole := 0;
  Value := 0;
  Part := 1;
  Digits := 0;
  HasPoint := False;
  while Pos < Last do
  begin
    case FData[Pos] of
      48..57:
        begin
          Inc(Digits);
          if HasPoint then
          begin
            Part := Part / 10;
            Value := Value + (FData[Pos] - 48) * Part;
          end
          else
          begin
            if Digits < 18 then
              Whole := Whole * 10 + FData[Pos] - 48;
            Value := Value * 10 + FData[Pos] - 48;
          end;
        end;
      Ord('.'):
        begin
          if HasPoint then Break;
          HasPoint := True;
        end;
      { Some programs write 12-34 for a number. The rest is left out, as other readers do. }
      Ord('-'):
        begin
          while (Pos < Last) and not IsBreak(FData[Pos]) do
            Inc(Pos);
          Break;
        end;
    else
      Break;
    end;
    Inc(Pos);
  end;
  if HasPoint or (Digits >= 18) then
  begin
    Result := NewObj(pkReal);
    if Negative then
      Value := -Value;
    Result.Real := Value;
  end
  else
  begin
    Result := NewObj(pkInt);
    if Negative then
      Whole := -Whole;
    Result.Int := Whole;
  end;
end;

function TPdfLexer.Read(out Word: string; Depth: Integer): TPdfObj;
var
  From, Mark: Integer;
  Item, Second: TPdfObj;
  Name: string;
begin
  Word := '';
  Result := nil;
  if Depth > MaxDepth then
    raise EPdfFile.Create('too deep');
  SkipSpace;
  if Pos >= Last then Exit;
  case Chr(FData[Pos]) of
    '(': Result := ReadString;
    '/': Result := ReadName;
    '0'..'9', '+', '-', '.':
      begin
        From := Pos;
        Result := ReadNumber;
        if Pos = From then
          Inc(Pos);
        if WithRefs and (Result.Kind = pkInt) and (Result.Int >= 0) and (Pos < Last) and
          IsSpace(FData[Pos]) then
        begin
          { Two numbers and the letter R }
          Mark := Pos;
          while (Mark < Last) and IsSpace(FData[Mark]) do
            Inc(Mark);
          From := Mark;
          Second := nil;
          while (Mark < Last) and (FData[Mark] in [48..57]) and (Mark - From < 6) do
            Inc(Mark);
          if (Mark > From) and (Mark < Last) and IsSpace(FData[Mark]) then
          begin
            while (Mark < Last) and IsSpace(FData[Mark]) do
              Inc(Mark);
            if (Mark < Last) and (FData[Mark] = Ord('R')) and ((Mark + 1 >= Last) or
              IsBreak(FData[Mark + 1])) then
            begin
              Pos := From;
              Second := ReadNumber;
              Pos := Mark + 1;
              Result.Kind := pkRef;
              Result.Gen := Second.Int;
            end;
          end;
        end;
      end;
    '[':
      begin
        Inc(Pos);
        Result := NewObj(pkArray);
        while True do
        begin
          SkipSpace;
          if Pos >= Last then Break;
          if FData[Pos] = Ord(']') then
          begin
            Inc(Pos);
            Break;
          end;
          Mark := Pos;
          Item := Read(Name, Depth + 1);
          if Item <> nil then
            Result.Add(Item)
          else if (Name = 'endobj') or (Name = 'endstream') then
          begin
            Pos := Mark;
            Break;
          end;
          if Pos = Mark then
            Inc(Pos);
        end;
      end;
    '<':
      if (Pos + 1 < Last) and (FData[Pos + 1] = Ord('<')) then
      begin
        Inc(Pos, 2);
        Result := NewObj(pkDict);
        while True do
        begin
          SkipSpace;
          if Pos >= Last then Break;
          if FData[Pos] = Ord('>') then
          begin
            Inc(Pos);
            if (Pos < Last) and (FData[Pos] = Ord('>')) then
              Inc(Pos);
            Break;
          end;
          Mark := Pos;
          if FData[Pos] <> Ord('/') then
          begin
            { Not a key. What it is, is of no use. }
            Read(Name, Depth + 1);
            if (Name = 'endobj') or (Name = 'stream') then
            begin
              Pos := Mark;
              Break;
            end;
            if Pos = Mark then
              Inc(Pos);
            Continue;
          end;
          Item := ReadName;
          SkipSpace;
          if (Pos < Last) and (FData[Pos] = Ord('>')) then Continue;
          Mark := Pos;
          Second := Read(Name, Depth + 1);
          if Second <> nil then
            Result.Put(Item.Str, Second)
          else if (Name = 'endobj') or (Name = 'stream') then
          begin
            Pos := Mark;
            Break;
          end;
        end;
      end
      else
        Result := ReadHex;
    ')', '>', ']', '{', '}':
      begin
        Word := Chr(FData[Pos]);
        Inc(Pos);
      end;
  else
    From := Pos;
    while (Pos < Last) and not IsBreak(FData[Pos]) do
      Inc(Pos);
    SetString(Word, PAnsiChar(@FData[From]), Pos - From);
    if Word = 'true' then
      Result := FFile.NewBool(True)
    else if Word = 'false' then
      Result := FFile.NewBool(False)
    else if Word = 'null' then
      Result := FFile.FNull;
    if Result <> nil then
      Word := '';
  end;
  if (Result <> nil) and (Result.Kind = pkString) and (CryptNum > 0) and
    (FFile.FCrypt <> nil) then
    Result.Str := FFile.FCrypt.DecryptString(Result.Str, CryptNum, CryptGen);
end;

{ TPdfFile }

constructor TPdfFile.CreateEmpty;
begin
  inherited Create;
  FObjects := TFPObjectList.Create(True);
  FPacks := TFPHashList.Create;
  FNull := NewObj(pkNull);
  FTrailer := NewObj(pkDict);
  FVersion := '1.7';
  Grow(0);
  FRepaired := True;
end;

constructor TPdfFile.Create(const ABytes: TBytes; const Password: string);
var
  I: Integer;
  Good: Boolean;
begin
  CreateEmpty;
  FRepaired := False;
  { Some files have other things before their start. }
  I := 0;
  while (I < Min(Length(ABytes) - 8, 1024)) and not ((ABytes[I] = Ord('%')) and
    (ABytes[I + 1] = Ord('P')) and (ABytes[I + 2] = Ord('D')) and (ABytes[I + 3] = Ord('F')) and
    (ABytes[I + 4] = Ord('-'))) do
    Inc(I);
  if (Length(ABytes) < 8) or (I >= Min(Length(ABytes) - 8, 1024)) then
    I := 0;
  if I = 0 then
    FBytes := ABytes
  else
  begin
    { Places in the file count from its start or from the sign. Going through all of it finds the
      objects in any case. }
    FBytes := ABytes;
    FRepaired := True;
  end;
  if (Length(FBytes) >= I + 8) and (FBytes[I] = Ord('%')) then
  begin
    SetString(FVersion, PAnsiChar(@FBytes[I + 5]), 3);
    if not (FVersion[1] in ['1', '2']) then
      FVersion := '1.4';
  end;
  Good := False;
  if not FRepaired then
    try
      ReadTables;
      SetUpCrypt(Password);
      Good := HasPages;
    except
      on E: EPdfPassword do raise;
      on E: Exception do Good := False;
    end;
  if not Good then
  begin
    Repair;
    SetUpCrypt(Password);
    if not HasPages then
      raise EPdfFile.Create('no pages');
  end;
end;

destructor TPdfFile.Destroy;
begin
  FFound.Free;
  FPacks.Free;
  FObjects.Free;
  FCrypt.Free;
  inherited Destroy;
end;

function TPdfFile.HasPages: Boolean;
var
  Pages: TPdfObj;
begin
  Pages := FTrailer.Get('Root').Get('Pages');
  Result := Pages.IsDict and (Pages.Has('Kids') or Pages.Has('Contents'));
  if Result and Pages.Has('Kids') and (Pages.Get('Count').AsInt(1) > 0) then
    Result := Pages.Get('Kids').At(0).IsDict;
end;

procedure TPdfFile.Grow(Num: Integer);
begin
  if Num >= Length(FEntries) then
    SetLength(FEntries, Num + Num div 2 + 64);
  if Num >= FCount then
    FCount := Num + 1;
end;

function TPdfFile.ObjectCount: Integer;
begin
  Result := FObjects.Count;
end;

function TPdfFile.NewObj(Kind: TPdfKind): TPdfObj;
begin
  Result := TPdfObj.Create;
  Result.FFile := Self;
  Result.Kind := Kind;
  FObjects.Add(Result);
end;

function TPdfFile.NewDict(const TypeName: string): TPdfObj;
begin
  Result := NewObj(pkDict);
  if TypeName <> '' then
    Result.PutName('Type', TypeName);
end;

function TPdfFile.NewArray: TPdfObj;
begin
  Result := NewObj(pkArray);
end;

function TPdfFile.NewNumbers(const Values: array of Double): TPdfObj;
var
  I: Integer;
begin
  Result := NewObj(pkArray);
  for I := 0 to High(Values) do
    Result.Add(Values[I]);
end;

function TPdfFile.NewInt(Value: Int64): TPdfObj;
begin
  Result := NewObj(pkInt);
  Result.Int := Value;
end;

function TPdfFile.NewReal(Value: Double): TPdfObj;
begin
  Result := NewObj(pkReal);
  Result.Real := Value;
end;

function TPdfFile.NewBool(Value: Boolean): TPdfObj;
begin
  Result := NewObj(pkBool);
  Result.Int := Ord(Value);
end;

function TPdfFile.NewName(const Value: string): TPdfObj;
begin
  Result := NewObj(pkName);
  Result.Str := Value;
end;

function TPdfFile.NewString(const Bytes: string): TPdfObj;
begin
  Result := NewObj(pkString);
  Result.Str := Bytes;
end;

function TPdfFile.NewText(const Value: string): TPdfObj;
begin
  Result := NewString(PdfBytesOf(Value));
end;

function TPdfFile.NewStream(const Bytes: TBytes): TPdfObj;
begin
  Result := NewObj(pkStream);
  Result.SetData(Bytes);
end;

function TPdfFile.NewRef(Num, Gen: Integer): TPdfObj;
begin
  Result := NewObj(pkRef);
  Result.Int := Num;
  Result.Gen := Gen;
end;

{ Tables }

function TPdfFile.ReadTable(At: Int64; out Trailer: TPdfObj): Boolean;
var
  Lexer: TPdfLexer;
  Word: string;
  Item, Second: TPdfObj;
  First, Number, I: Integer;
  Offset: Int64;
begin
  Result := False;
  Trailer := nil;
  Lexer := TPdfLexer.Create(Self, FBytes);
  try
    Lexer.Pos := At;
    if (Lexer.Read(Word) <> nil) or (Word <> 'xref') then Exit;
    while True do
    begin
      Item := Lexer.Read(Word);
      if Item = nil then
      begin
        if Word <> 'trailer' then Exit;
        Lexer.WithRefs := True;
        Trailer := Lexer.Read(Word);
        Exit((Trailer <> nil) and (Trailer.Kind = pkDict));
      end;
      Second := Lexer.Read(Word);
      if (Second = nil) or (Item.Kind <> pkInt) or (Second.Kind <> pkInt) then Exit;
      First := Item.Int;
      Number := Second.Int;
      if (First < 0) or (Number < 0) or (Int64(First) + Number > MaxNumber) then Exit;
      for I := 0 to Number - 1 do
      begin
        Item := Lexer.Read(Word);
        if (Item = nil) or (Item.Kind <> pkInt) then Exit;
        Offset := Item.Int;
        Second := Lexer.Read(Word);
        if (Second = nil) or (Second.Kind <> pkInt) then Exit;
        Lexer.Read(Word);
        if (Word <> 'n') and (Word <> 'f') then Exit;
        { Some files count from 1 although the first one is the free one. }
        if (I = 0) and (First = 1) and (Word = 'f') and (Second.Int = 65535) then
          First := 0;
        Grow(First + I);
        if (FEntries[First + I].Kind = peFree) and (FEntries[First + I].Index = 0) then
        begin
          FEntries[First + I].Gen := Second.Int;
          if (Word = 'n') and (Offset > 0) then
          begin
            FEntries[First + I].Kind := peOffset;
            FEntries[First + I].Offset := Offset;
          end
          else
            { The newest table says that it is free. }
            FEntries[First + I].Index := -1;
        end;
      end;
    end;
  finally
    Lexer.Free;
  end;
end;

function TPdfFile.ReadXrefStream(At: Int64; out Trailer: TPdfObj): Boolean;
var
  Lexer: TPdfLexer;
  Word: string;
  Stream, Index: TPdfObj;
  Data: TBytes;
  W: array[0..2] of Integer;
  I, J, P, Num, First, Number: Integer;

  function Field(Which: Integer; Default: Int64): Int64;
  var
    K: Integer;
  begin
    if W[Which] = 0 then Exit(Default);
    Result := 0;
    for K := 1 to W[Which] do
    begin
      Result := (Result and $FFFFFFFFFFFF) shl 8 or Data[P];
      Inc(P);
    end;
  end;

var
  Kind, Second, Third: Int64;
begin
  Result := False;
  Trailer := nil;
  Lexer := TPdfLexer.Create(Self, FBytes);
  try
    Lexer.Pos := At;
    Lexer.WithRefs := True;
    if Lexer.Read(Word) = nil then Exit;
    if Lexer.Read(Word) = nil then Exit;
    Lexer.Read(Word);
    if Word <> 'obj' then Exit;
    Stream := Lexer.Read(Word);
    if (Stream = nil) or (Stream.Kind <> pkDict) or not Stream.Raw('Type').IsName('XRef') then
      Exit;
    Lexer.Read(Word);
    if Word <> 'stream' then Exit;
    P := Lexer.Pos;
    if (P < Length(FBytes)) and (FBytes[P] = 13) then Inc(P);
    if (P < Length(FBytes)) and (FBytes[P] = 10) then Inc(P);
    Stream.Kind := pkStream;
    Stream.Start := P;
    Stream.Size := Min(Stream.Raw('Length').AsInt, Length(FBytes) - P);
    if Stream.Size <= 0 then Exit;
    Data := Decode(Stream);
  finally
    Lexer.Free;
  end;
  if Stream.Raw('W').Count < 3 then Exit;
  for I := 0 to 2 do
    W[I] := EnsureRange(Stream.Raw('W').Items[I].AsInt, 0, 8);
  if W[0] + W[1] + W[2] = 0 then Exit;
  Index := Stream.Raw('Index');
  if Index.Kind <> pkArray then
    Index := NewNumbers([0, Stream.Raw('Size').AsInt]);
  P := 0;
  for I := 0 to Index.Count div 2 - 1 do
  begin
    First := Index.Items[2 * I].AsInt;
    Number := Index.Items[2 * I + 1].AsInt;
    if (First < 0) or (Int64(First) + Number > MaxNumber) then Exit;
    for J := 0 to Number - 1 do
    begin
      if P + W[0] + W[1] + W[2] > Length(Data) then Break;
      Kind := Field(0, 1);
      Second := Field(1, 0);
      Third := Field(2, 0);
      Num := First + J;
      Grow(Num);
      if (FEntries[Num].Kind <> peFree) or (FEntries[Num].Index <> 0) then Continue;
      case Kind of
        1:
          begin
            FEntries[Num].Kind := peOffset;
            FEntries[Num].Offset := Second;
            FEntries[Num].Gen := Third and $FFFF;
          end;
        2:
          begin
            FEntries[Num].Kind := pePacked;
            FEntries[Num].Offset := Second;
            FEntries[Num].Index := Third and $FFFFFF;
          end;
      else
        FEntries[Num].Index := -1;
      end;
    end;
  end;
  Trailer := Stream;
  Result := True;
end;

procedure TPdfFile.ReadTables;
var
  I, Steps: Integer;
  At: Int64;
  Lexer: TPdfLexer;
  Word: string;
  Item, Trailer: TPdfObj;
  Seen: array of Int64;

  function IsNew(Place: Int64): Boolean;
  var
    J: Integer;
  begin
    for J := 0 to High(Seen) do
      if Seen[J] = Place then Exit(False);
    SetLength(Seen, Length(Seen) + 1);
    Seen[High(Seen)] := Place;
    Result := True;
  end;

  function ReadOne(Place: Int64; out Found: TPdfObj): Boolean;
  begin
    Result := (Place > 0) and (Place < Length(FBytes));
    if not Result then Exit;
    while (Place < Length(FBytes)) and IsSpace(FBytes[Place]) do
      Inc(Place);
    if (Place < Length(FBytes)) and (FBytes[Place] = Ord('x')) then
      Result := ReadTable(Place, Found)
    else
    begin
      Result := ReadXrefStream(Place, Found);
      if Result and (Steps = 0) then
        FHasXrefStream := True;
    end;
  end;

begin
  I := Length(FBytes) - 9;
  while (I >= 0) and not ((FBytes[I] = Ord('s')) and (FBytes[I + 1] = Ord('t')) and
    (FBytes[I + 5] = Ord('x')) and (FBytes[I + 6] = Ord('r')) and (FBytes[I + 8] = Ord('f'))) do
    Dec(I);
  if I < 0 then
    raise EPdfFile.Create('no startxref');
  Lexer := TPdfLexer.Create(Self, FBytes);
  try
    Lexer.Pos := I + 9;
    Item := Lexer.Read(Word);
  finally
    Lexer.Free;
  end;
  if (Item = nil) or (Item.Kind <> pkInt) then
    raise EPdfFile.Create('no startxref');
  FStartXref := Item.Int;
  At := FStartXref;
  Steps := 0;
  Seen := nil;
  while IsNew(At) do
  begin
    if not ReadOne(At, Trailer) then
      raise EPdfFile.Create('broken table');
    if Steps = 0 then
      FTrailer := Trailer;
    Inc(Steps);
    { A file for old and new programs has a table and a stream. }
    if (Trailer.Kind = pkDict) and Trailer.Raw('XRefStm').IsNum and
      IsNew(Trailer.Raw('XRefStm').AsInt) then
      ReadOne(Trailer.Raw('XRefStm').AsInt, Item);
    if not Trailer.Raw('Prev').IsNum then Break;
    At := Trailer.Raw('Prev').AsInt;
  end;
end;

{ Finds all objects by their first words. The last one with a number counts. }
procedure TPdfFile.Repair;
var
  P, Q, Num, Gen, I, J, Number, First: Integer;
  Lexer: TPdfLexer;
  Word: string;
  Item, Trailer, Found: TPdfObj;
  Streams: array of Integer;
  Bytes: TBytes;
  Old: TPdfObj;

  { The number that ends before a place }
  function NumberBefore(var At: Integer; out Value: Integer): Boolean;
  var
    Factor: Int64;
    Sum: Int64;
    Digits: Integer;
  begin
    while (At > 0) and IsSpace(FBytes[At - 1]) do
      Dec(At);
    Sum := 0;
    Factor := 1;
    Digits := 0;
    while (At > 0) and (FBytes[At - 1] in [48..57]) and (Digits < 10) do
    begin
      Dec(At);
      Sum := Sum + (FBytes[At] - 48) * Factor;
      Factor := Factor * 10;
      Inc(Digits);
    end;
    Result := (Digits > 0) and (Sum <= MaxNumber);
    Value := 0;
    if Result then
      Value := Sum;
  end;

begin
  FRepaired := True;
  FHasXrefStream := False;
  Old := FTrailer;
  FTrailer := NewObj(pkDict);
  FreeAndNil(FCrypt);
  FPacks.Clear;
  SetLength(FEntries, 0);
  FCount := 0;
  Grow(0);
  Streams := nil;
  Lexer := TPdfLexer.Create(Self, FBytes);
  try
    Lexer.WithRefs := True;
    P := 0;
    while P < Length(FBytes) - 4 do
    begin
      if (FBytes[P] = Ord('o')) and (FBytes[P + 1] = Ord('b')) and (FBytes[P + 2] = Ord('j')) and
        (P > 3) and (IsSpace(FBytes[P - 1]) or (FBytes[P - 1] in [48..57])) then
      begin
        Q := P;
        if NumberBefore(Q, Gen) and (Q > 0) and IsSpace(FBytes[Q - 1]) and
          NumberBefore(Q, Num) then
        begin
          Grow(Num);
          FEntries[Num] := Default(TPdfEntry);
          FEntries[Num].Kind := peOffset;
          FEntries[Num].Offset := Q;
          FEntries[Num].Gen := Gen and $FFFF;
          { What streams of objects have is found later. }
          Lexer.Pos := P + 3;
          Lexer.SkipSpace;
          if (Lexer.Pos + 1 < Length(FBytes)) and (FBytes[Lexer.Pos] = Ord('<')) and
            (FBytes[Lexer.Pos + 1] = Ord('<')) then
          begin
            Item := nil;
            try
              Item := Lexer.Read(Word);
            except
              on EPdfFile do ;
            end;
            if (Item <> nil) and Item.IsDict then
            begin
              if Item.Raw('Type').IsName('ObjStm') then
              begin
                SetLength(Streams, Length(Streams) + 1);
                Streams[High(Streams)] := Num;
              end
              else if Item.Raw('Type').IsName('XRef') then
              begin
                for I := 0 to Item.Count - 1 do
                  if (Item.Keys[I] = 'Root') or (Item.Keys[I] = 'Info') or
                    (Item.Keys[I] = 'Encrypt') or (Item.Keys[I] = 'ID') then
                    FTrailer.Put(Item.Keys[I], Item.Items[I]);
              end
              else if Item.Raw('Type').IsName('Catalog') and
                (FTrailer.Raw('Root').Kind <> pkRef) then
                FTrailer.Put('Root', NewRef(Num, Gen));
              { A stream may hold what looks like objects. It is only passed over when its end is
                where it says. }
              Lexer.SkipSpace;
              if (Lexer.Pos + 6 < Length(FBytes)) and (FBytes[Lexer.Pos] = Ord('s')) and
                (FBytes[Lexer.Pos + 1] = Ord('t')) and Item.Raw('Length').IsNum then
              begin
                Q := Lexer.Pos + 6 + Item.Raw('Length').AsInt;
                if (Q > Lexer.Pos) and (Q + 12 < Length(FBytes)) then
                begin
                  Lexer.Pos := Q;
                  if (Lexer.Read(Word) = nil) and (Word = 'endstream') then
                    P := Q;
                end;
              end;
            end;
          end;
        end;
        Inc(P, 3);
      end
      else if (FBytes[P] = Ord('t')) and (FBytes[P + 1] = Ord('r')) and
        (FBytes[P + 2] = Ord('a')) and (P + 7 < Length(FBytes)) and (FBytes[P + 6] = Ord('r')) then
      begin
        Lexer.Pos := P + 7;
        Trailer := nil;
        try
          Trailer := Lexer.Read(Word);
        except
          on EPdfFile do ;
        end;
        if (Trailer <> nil) and (Trailer.Kind = pkDict) then
          for I := 0 to Trailer.Count - 1 do
            if (Trailer.Keys[I] <> 'Prev') and (Trailer.Keys[I] <> 'XRefStm') then
              FTrailer.Put(Trailer.Keys[I], Trailer.Items[I]);
        Inc(P, 7);
      end
      else
        Inc(P);
    end;
  finally
    Lexer.Free;
  end;
  if (FTrailer.Count = 0) and (Old <> nil) then
    FTrailer := Old;
  FTrailer.Remove('Prev');
  FTrailer.Remove('XRefStm');
  if FTrailer.Has('Encrypt') then
    try
      SetUpCrypt('');
    except
      { The password comes later. Without it the streams cannot be read, but most files of this
        kind have what is needed outside of them. }
      on EPdfPassword do ;
    end;
  for I := 0 to High(Streams) do
  begin
    Item := Load(Streams[I]);
    if Item.Kind <> pkStream then Continue;
    Number := Item.Get('N').AsInt;
    First := Item.Get('First').AsInt;
    try
      Bytes := Decode(Item);
    except
      on Exception do Continue;
    end;
    Lexer := TPdfLexer.Create(Self, Bytes);
    try
      for J := 0 to Number - 1 do
      begin
        Item := Lexer.Read(Word);
        if (Item = nil) or (Item.Kind <> pkInt) then Break;
        Found := Lexer.Read(Word);
        if (Found = nil) or (Item.Int < 0) or (Item.Int > MaxNumber) then Break;
        Num := Item.Int;
        Grow(Num);
        if (FEntries[Num].Kind = peOffset) and
          (FEntries[Num].Offset > FEntries[Streams[I]].Offset) then Continue;
        FEntries[Num] := Default(TPdfEntry);
        FEntries[Num].Kind := pePacked;
        FEntries[Num].Offset := Streams[I];
        FEntries[Num].Index := J;
      end;
    finally
      Lexer.Free;
    end;
  end;
  if not FTrailer.Get('Root').IsDict then
    for I := 0 to FCount - 1 do
      if FEntries[I].Kind <> peFree then
      begin
        Item := Load(I);
        if Item.IsDict and Item.Get('Type').IsName('Catalog') then
          FTrailer.Put('Root', NewRef(I, FEntries[I].Gen));
      end;
  { Without the first object of its tree the pages can still be there. }
  if not FTrailer.Get('Root').Get('Pages').IsDict then
  begin
    Found := NewDict('Pages');
    Trailer := NewArray;
    for I := 0 to FCount - 1 do
      if FEntries[I].Kind <> peFree then
      begin
        Item := Load(I);
        if Item.IsDict and Item.Get('Type').IsName('Page') then
          Trailer.Add(NewRef(I, FEntries[I].Gen));
      end;
    if Trailer.Count = 0 then
      raise EPdfFile.Create('no pages');
    Found.Put('Kids', Trailer);
    Found.PutInt('Count', Trailer.Count);
    Item := NewDict('Catalog');
    Item.Put('Pages', AddObject(Found));
    FTrailer.Put('Root', AddObject(Item));
  end;
end;

procedure TPdfFile.SetUpCrypt(const Password: string);
var
  Dict, Id, Obj: TPdfObj;
  FirstId: string;
  Setup: TPdfCryptSetup;
  I: Integer;

  function MethodOf(const Key: string): TPdfCryptMethod;
  var
    Name: string;
    Filter: TPdfObj;
  begin
    Name := Dict.Get(Key).Str;
    if (Name = '') or (Name = 'Identity') then Exit(cmNone);
    Filter := Dict.Get('CF').Get(Name);
    if Filter.Get('CFM').IsName('AESV2') then
      Result := cmAes128
    else if Filter.Get('CFM').IsName('AESV3') then
      Result := cmAes256
    else if Filter.Get('CFM').IsName('None') then
      Result := cmNone
    else
      Result := cmRc4;
  end;

begin
  FreeAndNil(FCrypt);
  Dict := FTrailer.Get('Encrypt');
  if not Dict.IsDict then Exit;
  if not Dict.Get('Filter').IsName('Standard') then
    raise EPdfFile.Create('certificate');
  Id := FTrailer.Get('ID');
  FirstId := '';
  if Id.Kind = pkArray then
    FirstId := Id.At(0).Str;
  Setup := Default(TPdfCryptSetup);
  Setup.V := Dict.Get('V').AsInt;
  Setup.R := Dict.Get('R').AsInt;
  Setup.Bits := Dict.Get('Length').AsInt(40);
  { Some files tell the length in bytes. }
  if (Setup.Bits < 40) and (Setup.Bits >= 5) then
    Setup.Bits := Setup.Bits * 8;
  Obj := Dict.Get('P');
  { Without its sign it is larger than the number can be. }
  if Obj.Kind = pkReal then
    Setup.P := LongInt(Int64(Round(Obj.Real)) and $FFFFFFFF)
  else
    {$push}{$R-}
    Setup.P := LongInt(Obj.Int and $FFFFFFFF);
    {$pop}
  Setup.O := Dict.Get('O').Str;
  Setup.U := Dict.Get('U').Str;
  Setup.OE := Dict.Get('OE').Str;
  Setup.UE := Dict.Get('UE').Str;
  Setup.Perms := Dict.Get('Perms').Str;
  Setup.Id := FirstId;
  Setup.HidesMetadata := Dict.Get('EncryptMetadata').AsBool(True);
  if Setup.V >= 4 then
  begin
    Setup.Streams := MethodOf('StmF');
    Setup.Strings := MethodOf('StrF');
    if Setup.V = 4 then
      Setup.Bits := 128;
  end
  else
  begin
    Setup.Streams := cmRc4;
    Setup.Strings := cmRc4;
  end;
  FCrypt := TPdfCrypt.Create(Setup);
  if not FCrypt.Open(Password) then
  begin
    FreeAndNil(FCrypt);
    raise EPdfPassword.Create('password');
  end;
  { What was read before had no key. }
  for I := 0 to FCount - 1 do
    if FEntries[I].Kind in [peOffset, pePacked] then
      FEntries[I].Value := nil;
  FPacks.Clear;
end;

{ Where the last object with this number is, by its words. -1 when there is none. }
function TPdfFile.FindObject(Num: Integer): Int64;
var
  I, P: Integer;
  Name: string;
begin
  if FFound = nil then
  begin
    FFound := TFPHashList.Create;
    for I := 4 to Length(FBytes) - 4 do
      if (FBytes[I] = Ord('o')) and (FBytes[I + 1] = Ord('b')) and (FBytes[I + 2] = Ord('j')) and
        IsSpace(FBytes[I - 1]) and (FBytes[I - 2] in [48..57]) and IsSpace(FBytes[I - 3]) then
      begin
        P := I - 3;
        Name := '';
        while (P > 0) and (FBytes[P - 1] in [48..57]) and (Length(Name) < 8) do
        begin
          Dec(P);
          Name := Chr(FBytes[P]) + Name;
        end;
        if Name = '' then Continue;
        if FFound.Find(Name) <> nil then
          FFound.Delete(FFound.FindIndexOf(Name));
        FFound.Add(Name, Pointer(PtrInt(P + 1)));
      end;
  end;
  Result := PtrInt(FFound.Find(IntToStr(Num))) - 1;
end;

function TPdfFile.LoadAt(Num: Integer): TPdfObj;
var
  Lexer: TPdfLexer;
  Word: string;
  Item, Length_: TPdfObj;
  P, Q: Int64;

  function EndsAt(Place: Int64): Boolean;
  begin
    while (Place < Length(FBytes)) and IsSpace(FBytes[Place]) do
      Inc(Place);
    Result := (Place + 9 <= Length(FBytes)) and (CompareByte(FBytes[Place],
      PAnsiChar('endstream')^, 9) = 0);
  end;

begin
  Result := FNull;
  if (FEntries[Num].Offset < 0) or (FEntries[Num].Offset >= Length(FBytes)) then Exit;
  Lexer := TPdfLexer.Create(Self, FBytes);
  try
    Lexer.Pos := FEntries[Num].Offset;
    Item := Lexer.Read(Word);
    if (Item = nil) or (Item.Kind <> pkInt) or (Item.Int <> Num) then
    begin
      { The table is wrong here. }
      Q := FindObject(Num);
      if Q < 0 then Exit;
      FEntries[Num].Offset := Q;
      Lexer.Pos := Q;
      Lexer.Read(Word);
    end;
    Lexer.Read(Word);
    Lexer.Read(Word);
    if Word <> 'obj' then
    begin
      { The object may begin right behind the word. }
      if Copy(Word, 1, 3) <> 'obj' then Exit;
      Dec(Lexer.Pos, Length(Word) - 3);
    end;
    Lexer.WithRefs := True;
    { The key is made from the number of the object. The strings of the encryption itself are
      plain. }
    if (FCrypt <> nil) and (FTrailer.Raw('Encrypt').Int <> Num) then
    begin
      Lexer.CryptNum := Num;
      Lexer.CryptGen := FEntries[Num].Gen;
    end;
    Item := Lexer.Read(Word);
    if Item = nil then Exit;
    Result := Item;
    if Item.Kind <> pkDict then Exit;
    Lexer.SkipSpace;
    P := Lexer.Pos;
    Lexer.CryptNum := 0;
    Lexer.Read(Word);
    if Copy(Word, 1, 6) <> 'stream' then Exit;
    Inc(P, 6);
    { Spaces before the end of the line do not belong here, but some have them. }
    Q := P;
    while (Q < Length(FBytes)) and (FBytes[Q] = 32) do
      Inc(Q);
    if (Q < Length(FBytes)) and (FBytes[Q] in [10, 13]) then
      P := Q;
    if (P < Length(FBytes)) and (FBytes[P] = 13) then
    begin
      Inc(P);
      if (P < Length(FBytes)) and (FBytes[P] = 10) then
        Inc(P);
    end
    else if (P < Length(FBytes)) and (FBytes[P] = 10) then
      Inc(P);
    Item.Kind := pkStream;
    Item.Start := P;
    Item.CryptNum := Num;
    Item.CryptGen := FEntries[Num].Gen;
    Length_ := Item.Get('Length');
    Item.Size := -1;
    if (Length_.Kind = pkInt) and (Length_.Int >= 0) and (P + Length_.Int <= Length(FBytes)) and
      EndsAt(P + Length_.Int) then
      Item.Size := Length_.Int
    else
    begin
      Q := P;
      while Q + 9 <= Length(FBytes) do
      begin
        if (FBytes[Q] = Ord('e')) and (FBytes[Q + 1] = Ord('n')) and (FBytes[Q + 2] = Ord('d')) and
          ((CompareByte(FBytes[Q], PAnsiChar('endstream')^, 9) = 0) or
          (CompareByte(FBytes[Q], PAnsiChar('endobj')^, 6) = 0)) then
        begin
          Item.Size := Q - P;
          if (Item.Size > 0) and (FBytes[P + Item.Size - 1] = 10) then
            Dec(Item.Size);
          if (Item.Size > 0) and (FBytes[P + Item.Size - 1] = 13) then
            Dec(Item.Size);
          Break;
        end;
        Inc(Q);
      end;
      if Item.Size < 0 then
        Item.Size := Length(FBytes) - P;
    end;
  finally
    Lexer.Free;
  end;
end;

type
  { The objects of a stream, and where each of them begins }
  TPack = class
    Data: TBytes;
    Nums, Starts: array of Integer;
  end;

function TPdfFile.LoadPacked(Num: Integer): TPdfObj;
var
  Pack: TPack;
  Stream, Item: TPdfObj;
  Lexer: TPdfLexer;
  Word: string;
  I, Index, Number, First: Integer;
begin
  Result := FNull;
  Pack := TPack(FPacks.Find(IntToStr(FEntries[Num].Offset)));
  if Pack = nil then
  begin
    if (FEntries[Num].Offset >= FCount) or
      (FEntries[FEntries[Num].Offset].Kind = pePacked) then Exit;
    Stream := Load(FEntries[Num].Offset);
    if Stream.Kind <> pkStream then Exit;
    { Belongs to the list of objects, so that it goes with the file }
    Pack := TPack.Create;
    FObjects.Add(Pack);
    FPacks.Add(IntToStr(FEntries[Num].Offset), Pack);
    Pack.Data := Decode(Stream);
    Number := EnsureRange(Stream.Get('N').AsInt, 0, Length(Pack.Data));
    First := Stream.Get('First').AsInt;
    SetLength(Pack.Nums, Number);
    SetLength(Pack.Starts, Number);
    Lexer := TPdfLexer.Create(Self, Pack.Data);
    try
      for I := 0 to Number - 1 do
      begin
        Item := Lexer.Read(Word);
        if Item = nil then Break;
        Pack.Nums[I] := Item.AsInt;
        Item := Lexer.Read(Word);
        if Item = nil then Break;
        Pack.Starts[I] := First + Item.AsInt;
      end;
    finally
      Lexer.Free;
    end;
  end;
  Index := FEntries[Num].Index;
  if (Index > High(Pack.Nums)) or (Index < 0) or (Pack.Nums[Index] <> Num) then
  begin
    Index := High(Pack.Nums);
    while (Index >= 0) and (Pack.Nums[Index] <> Num) do
      Dec(Index);
    if Index < 0 then Exit;
  end;
  if Pack.Starts[Index] < 0 then Exit;
  Lexer := TPdfLexer.Create(Self, Pack.Data);
  try
    Lexer.WithRefs := True;
    Lexer.Pos := Pack.Starts[Index];
    Item := Lexer.Read(Word);
    if Item <> nil then
      Result := Item;
  finally
    Lexer.Free;
  end;
end;

function TPdfFile.Load(Num: Integer): TPdfObj;
begin
  if (Num < 0) or (Num >= FCount) or (FEntries[Num].Kind = peFree) then Exit(FNull);
  if FEntries[Num].Value <> nil then Exit(FEntries[Num].Value);
  if FEntries[Num].Busy then Exit(FNull);
  FEntries[Num].Busy := True;
  try
    if FEntries[Num].Kind = pePacked then
      Result := LoadPacked(Num)
    else
      Result := LoadAt(Num);
  finally
    FEntries[Num].Busy := False;
  end;
  FEntries[Num].Value := Result;
end;

function TPdfFile.Resolve(Obj: TPdfObj): TPdfObj;
var
  Steps: Integer;
begin
  Result := Obj;
  Steps := 0;
  while Result.Kind = pkRef do
  begin
    if (Result.Int < 0) or (Result.Int > MaxNumber) or (Steps > 20) then Exit(FNull);
    Result := Load(Result.Int);
    Inc(Steps);
  end;
end;

{ Changes }

procedure TPdfFile.BeginStep;
begin
  FStep := nil;
  FInStep := True;
end;

function TPdfFile.EndStep: TPdfChanges;
var
  I: Integer;
begin
  Result := FStep;
  for I := 0 to High(Result) do
    Result[I].After := FEntries[Result[I].Num];
  FStep := nil;
  FInStep := False;
end;

procedure TPdfFile.Keep(Num: Integer);
var
  I: Integer;
begin
  if not FInStep then Exit;
  for I := 0 to High(FStep) do
    if FStep[I].Num = Num then Exit;
  SetLength(FStep, Length(FStep) + 1);
  FStep[High(FStep)].Num := Num;
  FStep[High(FStep)].Before := FEntries[Num];
end;

procedure TPdfFile.TakeBack(const Changes: TPdfChanges);
var
  I: Integer;
begin
  for I := High(Changes) downto 0 do
    FEntries[Changes[I].Num] := Changes[I].Before;
end;

procedure TPdfFile.DoAgain(const Changes: TPdfChanges);
var
  I: Integer;
begin
  for I := 0 to High(Changes) do
    FEntries[Changes[I].Num] := Changes[I].After;
end;

procedure TPdfFile.Replace(Num: Integer; Obj: TPdfObj);
begin
  Grow(Num);
  Keep(Num);
  FEntries[Num].Kind := peMemory;
  FEntries[Num].Value := Obj;
  FEntries[Num].Changed := True;
  if FEntries[Num].Gen = 65535 then
    FEntries[Num].Gen := 0;
end;

procedure TPdfFile.Free_(Num: Integer);
begin
  Keep(Num);
  FEntries[Num].Kind := peFree;
  FEntries[Num].Index := -1;
  FEntries[Num].Value := nil;
  FEntries[Num].Changed := True;
end;

function TPdfFile.AddObject(Obj: TPdfObj): TPdfObj;
var
  Num: Integer;
begin
  Num := Max(FCount, 1);
  Replace(Num, Obj);
  FEntries[Num].Gen := 0;
  Result := NewRef(Num, 0);
end;

function TPdfFile.Clone(Obj: TPdfObj): TPdfObj;
var
  I: Integer;
begin
  if not (Obj.Kind in [pkArray, pkDict, pkStream]) then Exit(Obj);
  Result := NewObj(Obj.Kind);
  Result.FCount := Obj.FCount;
  SetLength(Result.FItems, Obj.FCount);
  for I := 0 to Obj.FCount - 1 do
    Result.FItems[I] := Clone(Obj.FItems[I]);
  if Obj.Kind <> pkArray then
    Result.FKeys := Copy(Obj.FKeys, 0, Obj.FCount);
  Result.Start := Obj.Start;
  Result.Size := Obj.Size;
  Result.Data := Obj.Data;
  Result.HasData := Obj.HasData;
  Result.CryptNum := Obj.CryptNum;
  Result.CryptGen := Obj.CryptGen;
end;

function TPdfFile.Edit(Num: Integer): TPdfObj;
var
  I: Integer;
begin
  { Already a copy of this step }
  if FInStep then
    for I := 0 to High(FStep) do
      if (FStep[I].Num = Num) and (FEntries[Num].Value <> nil) and
        (FEntries[Num].Value <> FStep[I].Before.Value) then
        Exit(FEntries[Num].Value);
  Result := Clone(Load(Num));
  Replace(Num, Result);
end;

function TPdfFile.EditInside(Holder: TPdfObj; const Key: string; Kind: TPdfKind): TPdfObj;
var
  Raw: TPdfObj;
begin
  Raw := Holder.Raw(Key);
  if (Raw.Kind = pkRef) and (Resolve(Raw).Kind = Kind) then Exit(Edit(Raw.Int));
  if Raw.Kind = Kind then Exit(Raw);
  Result := NewObj(Kind);
  Holder.Put(Key, Result);
end;

function TPdfFile.Import(Obj: TPdfObj; Map: TFPHashList; Depth: Integer): TPdfObj;
var
  I, Num: Integer;
  Found: Pointer;
  Name: string;
begin
  if Depth > 2000 then Exit(FNull);
  case Obj.Kind of
    pkNull: Exit(FNull);
    pkRef:
      begin
        Name := IntToStr(Obj.Int);
        Found := Map.Find(Name);
        if Found <> nil then Exit(NewRef(PtrInt(Found)));
        if Obj.Owner.Resolve(Obj).IsNull then Exit(FNull);
        { Its number is known before what it leads to, which may lead back. }
        Result := AddObject(FNull);
        Num := Result.Int;
        Map.Add(Name, Pointer(PtrInt(Num)));
        Replace(Num, Import(Obj.Owner.Resolve(Obj), Map, Depth + 1));
        FEntries[Num].Gen := 0;
        Exit;
      end;
  end;
  Result := NewObj(Obj.Kind);
  Result.Int := Obj.Int;
  Result.Real := Obj.Real;
  Result.Str := Obj.Str;
  for I := 0 to Obj.Count - 1 do
    if Obj.Kind = pkArray then
      Result.Add(Import(Obj.Items[I], Map, Depth + 1))
    else
      Result.Put(Obj.Keys[I], Import(Obj.Items[I], Map, Depth + 1));
  if Obj.Kind = pkStream then
  begin
    Result.Data := Obj.Owner.RawData(Obj);
    Result.HasData := True;
    Result.PutInt('Length', Length(Result.Data));
  end;
end;

function TPdfFile.RawData(Stream: TPdfObj): TBytes;
begin
  if Stream.HasData then Exit(Stream.Data);
  Result := Copy(FBytes, Stream.Start, Stream.Size);
  if (FCrypt <> nil) and (Stream.CryptNum > 0) and not Stream.Get('Type').IsName('XRef') and
    not (Stream.Get('Type').IsName('Metadata') and not FCrypt.Setup.HidesMetadata) then
    Result := FCrypt.DecryptStream(Result, Stream.CryptNum, Stream.CryptGen);
end;

function TPdfFile.Decode(Stream: TPdfObj): TBytes;
var
  Filter: string;
  Parms: TPdfObj;
begin
  Result := Decode(Stream, Filter, Parms);
end;

function TPdfFile.Decode(Stream: TPdfObj; out PictureFilter: string; out Parms: TPdfObj): TBytes;
var
  Filters, All: TPdfObj;
  I, Number: Integer;
  Name: string;

  function ParmsAt(Index: Integer): TPdfObj;
  begin
    if All.Kind = pkArray then
      Result := All.At(Index)
    else if Index = 0 then
      Result := All
    else
      Result := FNull;
  end;

begin
  PictureFilter := '';
  Parms := FNull;
  if Stream.Kind <> pkStream then Exit(nil);
  Result := RawData(Stream);
  Filters := Stream.Get('Filter', 'F');
  All := Stream.Get('DecodeParms', 'DP');
  if Filters.Kind = pkName then
    Number := 1
  else if Filters.Kind = pkArray then
    Number := Filters.Count
  else
    Exit;
  for I := 0 to Min(Number, 20) - 1 do
  begin
    if Filters.Kind = pkName then
      Name := Filters.Str
    else
      Name := Filters.At(I).Str;
    Parms := ParmsAt(I);
    if (Name = 'FlateDecode') or (Name = 'Fl') then
      Result := ZlibUnpack(Result)
    else if (Name = 'LZWDecode') or (Name = 'LZW') then
      Result := LzwDecode(Result, Parms.Get('EarlyChange').AsInt(1))
    else if (Name = 'ASCII85Decode') or (Name = 'A85') then
      Result := Ascii85Decode(Result)
    else if (Name = 'ASCIIHexDecode') or (Name = 'AHx') then
      Result := AsciiHexDecode(Result)
    else if (Name = 'RunLengthDecode') or (Name = 'RL') then
      Result := RunLengthDecode(Result)
    else if Name = 'Crypt' then
      { Only the one that does nothing is used. }
    else
    begin
      PictureFilter := Name;
      Exit;
    end;
    if ((Name[1] = 'F') or (Name[1] = 'L')) and (Parms.Get('Predictor').AsInt(1) > 1) then
      Result := UndoPredictor(Result, Parms.Get('Predictor').AsInt, Parms.Get('Colors').AsInt(1),
        Parms.Get('BitsPerComponent').AsInt(8), Parms.Get('Columns').AsInt(1));
  end;
  Parms := FNull;
end;

{ Writing }

procedure WriteText(Out_: TStream; const S: string); inline;
begin
  if S <> '' then
    Out_.WriteBuffer(S[1], Length(S));
end;

function NameText(const Name: string): string;
var
  I: Integer;
begin
  Result := '/';
  for I := 1 to Length(Name) do
    if (Ord(Name[I]) < 33) or (Ord(Name[I]) > 126) or IsBreak(Ord(Name[I])) or
      (Name[I] = '#') then
      Result := Result + '#' + HexStr(Ord(Name[I]), 2)
    else
      Result := Result + Name[I];
end;

function StringText(const Bytes: string): string;
var
  I: Integer;
  Plain: Boolean;
begin
  Plain := True;
  for I := 1 to Length(Bytes) do
    if not (Ord(Bytes[I]) in [10, 32..126]) then
      Plain := False;
  if Plain then
  begin
    Result := '(';
    for I := 1 to Length(Bytes) do
    begin
      if Bytes[I] in ['(', ')', '\'] then
        Result := Result + '\';
      Result := Result + Bytes[I];
    end;
    Result := Result + ')';
  end
  else
  begin
    Result := '<';
    for I := 1 to Length(Bytes) do
      Result := Result + HexStr(Ord(Bytes[I]), 2);
    Result := Result + '>';
  end;
end;

procedure WritePdfObj(Out_: TStream; Obj: TPdfObj; Crypt: TPdfCrypt; Num, Gen: Integer);
var
  I: Integer;
  Data: TBytes;
begin
  case Obj.Kind of
    pkNull: WriteText(Out_, 'null');
    pkBool:
      if Obj.Int <> 0 then
        WriteText(Out_, 'true')
      else
        WriteText(Out_, 'false');
    pkInt: WriteText(Out_, IntToStr(Obj.Int));
    pkReal: WriteText(Out_, PdfNumber(Obj.Real));
    pkString:
      if Crypt <> nil then
        WriteText(Out_, StringText(Crypt.EncryptString(Obj.Str, Num, Gen)))
      else
        WriteText(Out_, StringText(Obj.Str));
    pkName: WriteText(Out_, NameText(Obj.Str));
    pkRef: WriteText(Out_, Format('%d %d R', [Obj.Int, Obj.Gen]));
    pkArray:
      begin
        WriteText(Out_, '[');
        for I := 0 to Obj.Count - 1 do
        begin
          if I > 0 then
            WriteText(Out_, ' ');
          WritePdfObj(Out_, Obj.Items[I], Crypt, Num, Gen);
        end;
        WriteText(Out_, ']');
      end;
    pkDict, pkStream:
      begin
        if Obj.Kind = pkStream then
        begin
          Data := Obj.Owner.RawData(Obj);
          if (Crypt <> nil) and not (Obj.Get('Type').IsName('Metadata') and
            not Crypt.Setup.HidesMetadata) then
            Data := Crypt.EncryptStream(Data, Num, Gen);
        end;
        WriteText(Out_, '<<');
        for I := 0 to Obj.Count - 1 do
        begin
          WriteText(Out_, NameText(Obj.Keys[I]) + ' ');
          if (Obj.Kind = pkStream) and (Obj.Keys[I] = 'Length') then
            WriteText(Out_, IntToStr(Length(Data)))
          else
            WritePdfObj(Out_, Obj.Items[I], Crypt, Num, Gen);
          if I < Obj.Count - 1 then
            WriteText(Out_, ' ');
        end;
        if (Obj.Kind = pkStream) and (Obj.Raw('Length').Kind = pkNull) then
          WriteText(Out_, '/Length ' + IntToStr(Length(Data)));
        WriteText(Out_, '>>');
        if Obj.Kind = pkStream then
        begin
          WriteText(Out_, #10'stream'#10);
          if Data <> nil then
            Out_.WriteBuffer(Data[0], Length(Data));
          WriteText(Out_, #10'endstream');
        end;
      end;
  end;
end;

function NewFileId: string;
var
  I: Integer;
  G: TGUID;
begin
  CreateGUID(G);
  SetLength(Result, 16);
  for I := 1 to 16 do
    Result[I] := PAnsiChar(@G)[I - 1];
end;

function TPdfFile.Changed: Boolean;
var
  I: Integer;
begin
  for I := 0 to FCount - 1 do
    if FEntries[I].Changed then Exit(True);
  Result := False;
end;

function TPdfFile.SaveChanges: TBytes;
var
  Out_: TMemoryStream;
  I, J, First: Integer;
  Offsets: array of Int64;
  Table, Trailer, Id: TPdfObj;
  Rows: TBytes;
  N: Integer;
  Start: Int64;

  procedure Row(Kind, Value, Third: Int64);
  begin
    if N + 11 > Length(Rows) then
      SetLength(Rows, Length(Rows) * 2 + 110);
    Rows[N] := Kind;
    Rows[N + 1] := (Value shr 32) and $FF;
    Rows[N + 2] := (Value shr 24) and $FF;
    Rows[N + 3] := (Value shr 16) and $FF;
    Rows[N + 4] := (Value shr 8) and $FF;
    Rows[N + 5] := Value and $FF;
    Rows[N + 6] := (Third shr 8) and $FF;
    Rows[N + 7] := Third and $FF;
    Inc(N, 8);
  end;

begin
  if not Changed then Exit(FBytes);
  if FRepaired then Exit(SaveNew(FCrypt, True));
  Out_ := TMemoryStream.Create;
  try
    Out_.WriteBuffer(FBytes[0], Length(FBytes));
    if not (FBytes[High(FBytes)] in [10, 13]) then
      WriteText(Out_, #10);
    SetLength(Offsets, FCount + 1);
    for I := 1 to FCount - 1 do
      if FEntries[I].Changed and (FEntries[I].Kind <> peFree) then
      begin
        Offsets[I] := Out_.Position;
        WriteText(Out_, Format('%d %d obj'#10, [I, FEntries[I].Gen]));
        WritePdfObj(Out_, FEntries[I].Value, FCrypt, I, FEntries[I].Gen);
        WriteText(Out_, #10'endobj'#10);
      end;
    Trailer := NewObj(pkDict);
    for I := 0 to FTrailer.Count - 1 do
      if (FTrailer.Keys[I] = 'Root') or (FTrailer.Keys[I] = 'Info') or
        (FTrailer.Keys[I] = 'Encrypt') then
        Trailer.Put(FTrailer.Keys[I], FTrailer.Items[I]);
    Id := NewArray;
    if FTrailer.Get('ID').Count > 0 then
      Id.Add(NewString(FTrailer.Get('ID').At(0).Str))
    else if FCrypt <> nil then
      { The key was made without one. }
      Id.Add(NewString(''))
    else
      Id.Add(NewString(NewFileId));
    Id.Add(NewString(NewFileId));
    Trailer.Put('ID', Id);
    Trailer.PutInt('Prev', FStartXref);
    Start := Out_.Position;
    if FHasXrefStream then
    begin
      { The stream lists itself, too. }
      Offsets[FCount] := Start;
      Trailer.PutInt('Size', FCount + 1);
      Table := NewArray;
      Rows := nil;
      N := 0;
      I := 1;
      while I <= FCount do
      begin
        if (I < FCount) and not FEntries[I].Changed then
        begin
          Inc(I);
          Continue;
        end;
        First := I;
        while (I <= FCount) and ((I = FCount) or FEntries[I].Changed) do
        begin
          if (I < FCount) and (FEntries[I].Kind = peFree) then
            Row(0, 0, Min(FEntries[I].Gen + 1, 65535))
          else if I < FCount then
            Row(1, Offsets[I], FEntries[I].Gen)
          else
            Row(1, Offsets[I], 0);
          Inc(I);
        end;
        Table.Add(First);
        Table.Add(I - First);
      end;
      SetLength(Rows, N);
      Trailer.Kind := pkStream;
      Trailer.PutName('Type', 'XRef');
      Trailer.Put('W', NewNumbers([1, 5, 2]));
      Trailer.Put('Index', Table);
      Trailer.SetData(Rows, False);
      WriteText(Out_, Format('%d 0 obj'#10, [FCount]));
      WritePdfObj(Out_, Trailer, nil, 0, 0);
      WriteText(Out_, #10'endobj'#10);
    end
    else
    begin
      Trailer.PutInt('Size', FCount);
      WriteText(Out_, 'xref'#10);
      I := 1;
      while I < FCount do
      begin
        if not FEntries[I].Changed then
        begin
          Inc(I);
          Continue;
        end;
        First := I;
        while (I < FCount) and FEntries[I].Changed do
          Inc(I);
        WriteText(Out_, Format('%d %d'#10, [First, I - First]));
        for J := First to I - 1 do
          if FEntries[J].Kind = peFree then
            WriteText(Out_, Format('0000000000 %.5d f'#13#10, [Min(FEntries[J].Gen + 1, 65535)]))
          else
            WriteText(Out_, Format('%.10d %.5d n'#13#10, [Offsets[J], FEntries[J].Gen]));
      end;
      WriteText(Out_, 'trailer'#10);
      WritePdfObj(Out_, Trailer, nil, 0, 0);
      WriteText(Out_, #10);
    end;
    WriteText(Out_, Format('startxref'#10'%d'#10'%%%%EOF'#10, [Start]));
    SetLength(Result, Out_.Size);
    Move(Out_.Memory^, Result[0], Out_.Size);
  finally
    Out_.Free;
  end;
end;

function TPdfFile.SaveNew(Crypt: TPdfCrypt; KeepsCrypt: Boolean): TBytes;
var
  Out_: TMemoryStream;
  Used: array of Integer;
  Queue: array of Integer;
  Offsets: array of Int64;
  Total, Head, I, CryptNum: Integer;
  Trailer, Dict, Obj: TPdfObj;
  Start: Int64;
  Head_: string;

  procedure Visit(Item: TPdfObj; Depth: Integer);
  var
    K, Num: Integer;
  begin
    if Depth > 3000 then Exit;
    if Item.Kind = pkRef then
    begin
      if (Item.Int <= 0) or (Item.Int >= FCount) or (Used[Item.Int] <> 0) or
        Load(Item.Int).IsNull then Exit;
      Num := Item.Int;
      { Files of the old kind can be left out when the pages are made anew. }
      Inc(Total);
      Used[Num] := Total;
      if Total > High(Queue) then
        SetLength(Queue, Length(Queue) * 2 + 64);
      Queue[Total] := Num;
      Exit;
    end;
    if Item.Kind in [pkArray, pkDict, pkStream] then
      for K := 0 to Item.Count - 1 do
        if (Item.Kind <> pkStream) or (Item.Keys[K] <> 'Length') then
          Visit(Item.Items[K], Depth + 1);
  end;

  { The same with the new numbers }
  function Renumber(Item: TPdfObj; Depth: Integer): TPdfObj;
  var
    K: Integer;
  begin
    case Item.Kind of
      pkRef:
        begin
          if (Item.Int <= 0) or (Item.Int >= FCount) or (Used[Item.Int] = 0) then Exit(FNull);
          Exit(NewRef(Used[Item.Int]));
        end;
      pkArray, pkDict, pkStream: ;
    else
      Exit(Item);
    end;
    if Depth > 3000 then Exit(FNull);
    Result := NewObj(Item.Kind);
    for K := 0 to Item.Count - 1 do
      if Item.Kind = pkArray then
        Result.Add(Renumber(Item.Items[K], Depth + 1))
      else if (Item.Kind = pkStream) and (Item.Keys[K] = 'Length') then
        Result.PutInt('Length', 0)
      else
        Result.Put(Item.Keys[K], Renumber(Item.Items[K], Depth + 1));
    Result.Start := Item.Start;
    Result.Size := Item.Size;
    Result.Data := Item.Data;
    Result.HasData := Item.HasData;
    Result.CryptNum := Item.CryptNum;
    Result.CryptGen := Item.CryptGen;
  end;

begin
  SetLength(Used, FCount);
  Total := 0;
  Queue := nil;
  SetLength(Queue, 64);
  Visit(FTrailer.Raw('Root'), 0);
  Visit(FTrailer.Raw('Info'), 0);
  Head := 1;
  while Head <= Total do
  begin
    Visit(Load(Queue[Head]), 0);
    Inc(Head);
  end;
  Out_ := TMemoryStream.Create;
  try
    Head_ := FVersion;
    if (Crypt <> nil) and (Crypt.Setup.R >= 5) and (Head_ < '1.7') then
      Head_ := '1.7';
    WriteText(Out_, '%PDF-' + Head_ + #10'%');
    { Bytes that say that this is not a text }
    for I := 0 to 3 do
      Out_.WriteByte($E2 + I);
    WriteText(Out_, #10);
    SetLength(Offsets, Total + 2);
    for I := 1 to Total do
    begin
      Offsets[I] := Out_.Position;
      WriteText(Out_, Format('%d 0 obj'#10, [I]));
      Obj := Renumber(Load(Queue[I]), 0);
      WritePdfObj(Out_, Obj, Crypt, I, 0);
      WriteText(Out_, #10'endobj'#10);
    end;
    Trailer := NewObj(pkDict);
    Trailer.Put('Root', Renumber(FTrailer.Raw('Root'), 0));
    if FTrailer.Has('Info') then
      Trailer.Put('Info', Renumber(FTrailer.Raw('Info'), 0));
    CryptNum := 0;
    if Crypt <> nil then
    begin
      CryptNum := Total + 1;
      Offsets[CryptNum] := Out_.Position;
      if KeepsCrypt then
        Dict := Clone(FTrailer.Get('Encrypt'))
      else
      begin
        Dict := NewDict;
        Dict.PutName('Filter', 'Standard');
        Dict.PutInt('V', Crypt.Setup.V);
        Dict.PutInt('R', Crypt.Setup.R);
        Dict.PutInt('Length', Crypt.Setup.Bits);
        Dict.PutInt('P', Crypt.Setup.P);
        Dict.Put('O', NewString(Crypt.Setup.O));
        Dict.Put('U', NewString(Crypt.Setup.U));
        Dict.Put('OE', NewString(Crypt.Setup.OE));
        Dict.Put('UE', NewString(Crypt.Setup.UE));
        Dict.Put('Perms', NewString(Crypt.Setup.Perms));
        Obj := NewDict;
        Obj.PutName('CFM', 'AESV3');
        Obj.PutName('AuthEvent', 'DocOpen');
        Obj.PutInt('Length', 32);
        Dict.Put('CF', NewDict);
        Dict.Raw('CF').Put('StdCF', Obj);
        Dict.PutName('StmF', 'StdCF');
        Dict.PutName('StrF', 'StdCF');
      end;
      WriteText(Out_, Format('%d 0 obj'#10, [CryptNum]));
      WritePdfObj(Out_, Dict, nil, 0, 0);
      WriteText(Out_, #10'endobj'#10);
      Trailer.Put('Encrypt', NewRef(CryptNum));
    end;
    Obj := NewArray;
    { The key of old kinds of encryption is made with it. }
    if FTrailer.Get('ID').Count > 0 then
      Obj.Add(NewString(FTrailer.Get('ID').At(0).Str))
    else if KeepsCrypt then
      Obj.Add(NewString(''))
    else
      Obj.Add(NewString(NewFileId));
    Obj.Add(NewString(NewFileId));
    Trailer.Put('ID', Obj);
    if CryptNum = 0 then
      CryptNum := Total;
    Trailer.PutInt('Size', CryptNum + 1);
    Start := Out_.Position;
    WriteText(Out_, Format('xref'#10'0 %d'#10'0000000000 65535 f'#13#10, [CryptNum + 1]));
    for I := 1 to CryptNum do
      WriteText(Out_, Format('%.10d 00000 n'#13#10, [Offsets[I]]));
    WriteText(Out_, 'trailer'#10);
    WritePdfObj(Out_, Trailer, nil, 0, 0);
    WriteText(Out_, Format(#10'startxref'#10'%d'#10'%%%%EOF'#10, [Start]));
    SetLength(Result, Out_.Size);
    Move(Out_.Memory^, Result[0], Out_.Size);
  finally
    Out_.Free;
  end;
end;

function PdfProblem(E: Exception): string;
begin
  Result := E.Message;
  if E is EPdfPassword then
    Result := '암호가 걸린 파일이라 암호를 알아야 열 수 있습니다.'
  else if E is EPdfFile then
    Result := '파일이 손상되었거나 PDF 파일이 아닙니다.';
end;

end.
