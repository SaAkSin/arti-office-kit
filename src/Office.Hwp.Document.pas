{ A Hangul document: its fonts, looks and pictures, and the sections with the text.

  What was in the file stays with it. Whoever saves takes the parts that nobody touched as they
  are, so what this program does not know comes back out as it went in. }
unit Office.Hwp.Document;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Office.Hwp.Types, Office.Hwp.Cfb, Office.ZipArchive;

type
  THwpSection = class
  public
    List: THwpList;
    { The stream or the part, unpacked }
    Raw: RawByteString;
    { Its name in the file }
    Path: string;
    { Where the text starts and ends in it, from 1. Notes and more may follow behind. }
    TextStart, TextFinish: Integer;
    constructor Create;
    destructor Destroy; override;
    function Def: THwpSectionDef;
  end;

  THwpFonts = array of THwpFont;

  { How many of each the file had. New ones follow. }
  THwpCounts = record
    Fonts: array[THwpScript] of Integer;
    Binaries, BorderFills, Looks, TabDefs, Numberings, Bullets, ParaLooks, Styles: Integer;
  end;

  { The ids that an HWPX file has given to things. In a sound file they just count up. }
  THwpIds = record
    Items: array of Integer;
    procedure Add(Id: Integer);
    { The number of the thing with this id, from 0. What is not there gets Default. }
    function Find(Id, Default: Integer): Integer;
    { Of a new thing the next one }
    function IdOf(Index, First: Integer): Integer;
  end;

  THwpDocument = class
  public
    IsXml: Boolean;
    { An HWPX file that says lengths as they are on paper, and twice as large for old programs }
    IsPhysical: Boolean;
    { It was made to be read only. }
    IsDistributed: Boolean;
    Cfb: TCompoundFile;
    Zip: TZipArchive;
    { The first stream of the binary file }
    Header: RawByteString;
    { DocInfo unpacked, or header.xml }
    Info: RawByteString;
    InfoPath: string;
    Fonts: array[THwpScript] of THwpFonts;
    BorderFills: array of THwpBorderFill;
    Looks: array of THwpLook;
    TabDefs: array of THwpTabDef;
    Numberings: array of THwpNumbering;
    Bullets: array of THwpBullet;
    ParaLooks: array of THwpParaLook;
    Styles: array of THwpStyle;
    Binaries: array of THwpBinary;
    { Page, footnote, endnote, picture, table and formula }
    Starts: array[0..5] of Integer;
    Loaded: THwpCounts;
    FontIds: array[THwpScript] of THwpIds;
    BorderFillIds, LookIds, TabIds, NumberingIds, BulletIds, ParaLookIds, StyleIds: THwpIds;
    Sections: array of THwpSection;
    { What Save has made anew: a text about something that did not come over, one for a line }
    Losses: TStringList;
    constructor Create;
    destructor Destroy; override;
    { Remembers that all there is until now is in the file }
    procedure MarkLoaded;
    function IsPacked: Boolean;
    { The changes of others are marked in it. }
    function IsTracked: Boolean;
    function Touched: Boolean;
    { Whether there are fonts, looks, pictures and so on that the file does not have }
    function HasNew: Boolean;
    { Adds to the losses what is not there yet }
    procedure Lose(const What: string);
    { Numbers from 1, as pictures are named in the text. nil when there is none. }
    function PictureBytes(Number: Integer): TBytes;
    { They return the number under which it is known, and add it only when there is none like it.
      Border fills count from 1. }
    function AddFont(const Name: string; Script: THwpScript): Integer;
    procedure SetLookFont(var Look: THwpLook; const Name: string);
    function AddLook(const Look: THwpLook): Integer;
    function AddParaLook(const Look: THwpParaLook): Integer;
    function AddBorderFill(const Fill: THwpBorderFill): Integer;
    function AddTabDef(const Tabs: THwpTabDef): Integer;
    { From 1 }
    function AddNumbering(const Numbering: THwpNumbering): Integer;
    function AddBullet(const Sign: string): Integer;
    function AddPicture(const Data: TBytes; const Extension: string): Integer;
    function Look(Index: Integer): THwpLook;
    function ParaLook(Index: Integer): THwpParaLook;
    function BorderFill(Number: Integer): THwpBorderFill;
    function FontName(Script: THwpScript; Index: Integer): string;
    function StyleIndex(const Name: string): Integer;
    { An id for a control that no other one has }
    function NextInstance: LongWord;
  private
    FInstance: LongWord;
  end;

function DefaultHwpLook: THwpLook;
function DefaultHwpParaLook: THwpParaLook;
function DefaultHwpNumbering: THwpNumbering;
function DefaultHwpPage: THwpPageDef;
function NoHwpBorders: THwpBorderFill;
{ png, jpg, gif, bmp and so on, by the first bytes }
function PictureExtension(const Data: TBytes): string;
{ A page number, a date and more in the text: what the control shows }
function HwpNoteLookDefault(IsEndnote: Boolean): THwpNoteLook;

implementation

uses
  Math, Office.Hwp.Records;

constructor THwpSection.Create;
begin
  inherited Create;
  List := THwpList.Create;
end;

destructor THwpSection.Destroy;
begin
  List.Free;
  inherited Destroy;
end;

function THwpSection.Def: THwpSectionDef;
var
  I: Integer;
begin
  Result := nil;
  if List.Count = 0 then Exit;
  for I := 0 to High(List[0].Controls) do
    if List[0].Controls[I] is THwpSectionDef then
      Exit(THwpSectionDef(List[0].Controls[I]));
end;

{ THwpIds }

procedure THwpIds.Add(Id: Integer);
begin
  SetLength(Items, Length(Items) + 1);
  Items[High(Items)] := Id;
end;

function THwpIds.Find(Id, Default: Integer): Integer;
var
  I: Integer;
begin
  if (Id >= 0) and (Id < Length(Items)) and (Items[Id] = Id) then Exit(Id);
  if (Id > 0) and (Id <= Length(Items)) and (Items[Id - 1] = Id) then Exit(Id - 1);
  for I := 0 to High(Items) do
    if Items[I] = Id then
      Exit(I);
  Result := Default;
end;

function THwpIds.IdOf(Index, First: Integer): Integer;
var
  I: Integer;
begin
  if (Index >= 0) and (Index < Length(Items)) then Exit(Items[Index]);
  Result := First - 1;
  for I := 0 to High(Items) do
    Result := Max(Result, Items[I]);
  Result := Result + 1 + Index - Length(Items);
end;

{ Defaults }

function DefaultHwpLook: THwpLook;
var
  I: THwpScript;
begin
  FillChar(Result, SizeOf(Result), 0);
  for I := Low(I) to High(I) do
  begin
    Result.Ratios[I] := 100;
    Result.Sizes[I] := 100;
  end;
  Result.Height := 1000;
  Result.ShadowX := 10;
  Result.ShadowY := 10;
  Result.ShadeColor := NoHwpColor;
  Result.ShadowColor := $00B2B2B2;
end;

function DefaultHwpParaLook: THwpParaLook;
begin
  FillChar(Result, SizeOf(Result), 0);
  { Latin words stay whole, and lines end between syllables of Hangul. }
  Result.Attr1 := $100;
  Result.SetSpacing(hsPercent, 160);
end;

function DefaultHwpNumbering: THwpNumbering;
const
  Kinds: array[0..6] of Integer = (0, 8, 0, 8, 0, 8, 1);
  Texts: array[0..6] of string = ('^1.', '^2.', '^3)', '^4)', '(^5)', '(^6)', '^7');
var
  I: Integer;
begin
  Result := Default(THwpNumbering);
  Result.Start := 0;
  for I := 0 to 9 do
  begin
    Result.Levels[I].Attr := 12;
    Result.Levels[I].Distance := 50;
    Result.Levels[I].Look := $FFFFFFFF;
    Result.Levels[I].Start := 1;
    if I < 7 then
    begin
      Result.Levels[I].Attr := 12 or Kinds[I] shl 5;
      Result.Levels[I].Text := Texts[I];
    end;
  end;
end;

function DefaultHwpPage: THwpPageDef;
begin
  Result := Default(THwpPageDef);
  Result.Width := 59528;
  Result.Height := 84188;
  Result.Left := 8504;
  Result.Right := 8504;
  Result.Top := 5668;
  Result.Bottom := 4252;
  Result.Header := 4252;
  Result.Footer := 4252;
end;

function NoHwpBorders: THwpBorderFill;
begin
  Result := Default(THwpBorderFill);
  Result.Fill.Clear;
end;

function HwpNoteLookDefault(IsEndnote: Boolean): THwpNoteLook;
begin
  Result := Default(THwpNoteLook);
  Result.Suffix := ')';
  Result.Start := 1;
  Result.LineLength := -1;
  if IsEndnote then
    Result.LineLength := 14692344;
  Result.LineAbove := 850;
  Result.LineBelow := 567;
  Result.Between := 283;
  if IsEndnote then
    Result.Between := 0;
  Result.LineKind := 1;
  Result.LineWidth := 1;
end;

function PictureExtension(const Data: TBytes): string;
begin
  Result := '';
  if Length(Data) < 12 then Exit;
  if (Data[0] = $89) and (Data[1] = $50) then
    Result := 'png'
  else if (Data[0] = $FF) and (Data[1] = $D8) then
    Result := 'jpg'
  else if (Data[0] = $47) and (Data[1] = $49) and (Data[2] = $46) then
    Result := 'gif'
  else if (Data[0] = $42) and (Data[1] = $4D) then
    Result := 'bmp'
  else if (Data[0] = $49) and (Data[1] = $49) or (Data[0] = $4D) and (Data[1] = $4D) then
    Result := 'tif'
  else if (Data[0] = $D7) and (Data[1] = $CD) then
    Result := 'wmf'
  else if (Data[0] = 1) and (Data[1] = 0) and (Data[2] = 0) then
    Result := 'emf'
  else if (Data[0] = $52) and (Data[1] = $49) and (Data[8] = $57) then
    Result := 'webp';
end;

{ THwpDocument }

constructor THwpDocument.Create;
var
  I: Integer;
begin
  inherited Create;
  Losses := TStringList.Create;
  for I := 0 to 5 do
    Starts[I] := 1;
end;

destructor THwpDocument.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(Sections) do
    Sections[I].Free;
  Losses.Free;
  Cfb.Free;
  Zip.Free;
  inherited Destroy;
end;

procedure THwpDocument.MarkLoaded;
var
  I: THwpScript;
begin
  for I := Low(I) to High(I) do
    Loaded.Fonts[I] := Length(Fonts[I]);
  Loaded.Binaries := Length(Binaries);
  Loaded.BorderFills := Length(BorderFills);
  Loaded.Looks := Length(Looks);
  Loaded.TabDefs := Length(TabDefs);
  Loaded.Numberings := Length(Numberings);
  Loaded.Bullets := Length(Bullets);
  Loaded.ParaLooks := Length(ParaLooks);
  Loaded.Styles := Length(Styles);
end;

function THwpDocument.IsPacked: Boolean;
begin
  Result := (Length(Header) < 37) or (Ord(Header[37]) and 1 <> 0);
end;

function THwpDocument.IsTracked: Boolean;
begin
  Result := not IsXml and (Length(Header) >= 40) and (Ord(Header[38]) and $40 <> 0);
end;

function THwpDocument.Touched: Boolean;
var
  I: Integer;
begin
  Result := False;
  for I := 0 to High(Sections) do
    Result := Result or (Sections[I].List.Version > 0);
end;

function THwpDocument.HasNew: Boolean;
var
  Script: THwpScript;
begin
  Result := (Length(Binaries) > Loaded.Binaries) or
    (Length(BorderFills) > Loaded.BorderFills) or (Length(Looks) > Loaded.Looks) or
    (Length(TabDefs) > Loaded.TabDefs) or (Length(Numberings) > Loaded.Numberings) or
    (Length(Bullets) > Loaded.Bullets) or (Length(ParaLooks) > Loaded.ParaLooks) or
    (Length(Styles) > Loaded.Styles);
  for Script := Low(Script) to High(Script) do
    Result := Result or (Length(Fonts[Script]) > Loaded.Fonts[Script]);
end;

procedure THwpDocument.Lose(const What: string);
begin
  if Losses.IndexOf(What) < 0 then
    Losses.Add(What);
end;

function THwpDocument.PictureBytes(Number: Integer): TBytes;
var
  Data: TBytes;
begin
  Result := nil;
  if (Number < 1) or (Number > Length(Binaries)) then Exit;
  with Binaries[Number - 1] do
  begin
    if Data <> nil then Exit(Data);
    if Kind <> 1 then Exit;
  end;
  if IsXml then
  begin
    if (Zip <> nil) and not Zip.Read(Binaries[Number - 1].Path, Result) then
      Result := nil;
  end
  else if (Cfb <> nil) and Cfb.Has(Binaries[Number - 1].Path) then
  begin
    Data := Cfb.Read(Binaries[Number - 1].Path);
    if not Binaries[Number - 1].Packed_ then Exit(Data);
    try
      Result := RawToBytes(UnpackStream(Data));
    except
      { Some programs do not pack them, and do not say so. }
      on EHwpFile do Result := Data;
    end;
  end;
end;

function THwpDocument.AddFont(const Name: string; Script: THwpScript): Integer;
var
  I: Integer;
begin
  for I := 0 to High(Fonts[Script]) do
    if Fonts[Script][I].Name = Name then
      Exit(I);
  Result := Length(Fonts[Script]);
  SetLength(Fonts[Script], Result + 1);
  Fonts[Script][Result] := Default(THwpFont);
  Fonts[Script][Result].Name := Name;
  Fonts[Script][Result].Kind := 1;
end;

procedure THwpDocument.SetLookFont(var Look: THwpLook; const Name: string);
var
  I: THwpScript;
begin
  for I := Low(I) to High(I) do
    Look.Fonts[I] := AddFont(Name, I);
end;

function THwpDocument.AddLook(const Look: THwpLook): Integer;
begin
  for Result := 0 to High(Looks) do
    if SameLook(Looks[Result], Look) then Exit;
  Result := Length(Looks);
  SetLength(Looks, Result + 1);
  Looks[Result] := Look;
end;

function THwpDocument.AddParaLook(const Look: THwpParaLook): Integer;
begin
  for Result := 0 to High(ParaLooks) do
    if SameParaLook(ParaLooks[Result], Look) then Exit;
  Result := Length(ParaLooks);
  SetLength(ParaLooks, Result + 1);
  ParaLooks[Result] := Look;
end;

function THwpDocument.AddBorderFill(const Fill: THwpBorderFill): Integer;
var
  I: Integer;
begin
  for I := 0 to High(BorderFills) do
    if BorderFills[I].Equals(Fill) then
      Exit(I + 1);
  SetLength(BorderFills, Length(BorderFills) + 1);
  BorderFills[High(BorderFills)] := Fill;
  Result := Length(BorderFills);
end;

function THwpDocument.AddTabDef(const Tabs: THwpTabDef): Integer;
var
  I, J: Integer;
  Same: Boolean;
begin
  for I := 0 to High(TabDefs) do
  begin
    Same := (TabDefs[I].Attr = Tabs.Attr) and (Length(TabDefs[I].Tabs) = Length(Tabs.Tabs));
    if Same then
      for J := 0 to High(Tabs.Tabs) do
        Same := Same and (TabDefs[I].Tabs[J].Pos = Tabs.Tabs[J].Pos) and
          (TabDefs[I].Tabs[J].Kind = Tabs.Tabs[J].Kind) and
          (TabDefs[I].Tabs[J].Leader = Tabs.Tabs[J].Leader);
    if Same then Exit(I);
  end;
  Result := Length(TabDefs);
  SetLength(TabDefs, Result + 1);
  TabDefs[Result] := Tabs;
end;

function THwpDocument.AddNumbering(const Numbering: THwpNumbering): Integer;
begin
  SetLength(Numberings, Length(Numberings) + 1);
  Numberings[High(Numberings)] := Numbering;
  Result := Length(Numberings);
end;

function THwpDocument.AddBullet(const Sign: string): Integer;
var
  I: Integer;
begin
  for I := 0 to High(Bullets) do
    if (Bullets[I].Sign = Sign) and (Bullets[I].Picture = 0) then
      Exit(I + 1);
  SetLength(Bullets, Length(Bullets) + 1);
  with Bullets[High(Bullets)] do
  begin
    Head.Attr := 8;
    Head.Distance := 50;
    Head.Look := $FFFFFFFF;
  end;
  Bullets[High(Bullets)].Sign := Sign;
  Result := Length(Bullets);
end;

function THwpDocument.AddPicture(const Data: TBytes; const Extension: string): Integer;
var
  I, Used: Integer;
  Name: string;
begin
  { The number in the name of the stream may be larger than that of the picture. }
  Used := Length(Binaries);
  for I := 0 to High(Binaries) do
  begin
    Name := ChangeFileExt(ExtractFileName(Binaries[I].Path), '');
    if IsXml then
      Used := Max(Used, StrToIntDef(StringReplace(LowerCase(Name), 'image', '', []), 0))
    else
      Used := Max(Used, StrToIntDef('$' + Copy(Name, 4, 9), 0));
  end;
  SetLength(Binaries, Length(Binaries) + 1);
  with Binaries[High(Binaries)] do
  begin
    Kind := 1;
    Packed_ := True;
    if IsXml then
    begin
      Id := 'image' + IntToStr(Used + 1);
      Path := 'BinData/' + Id + '.' + Extension;
    end
    else
      Path := Format('BinData/BIN%.4X.%s', [Used + 1, Extension]);
  end;
  Binaries[High(Binaries)].Extension := Extension;
  Binaries[High(Binaries)].Data := Data;
  Result := Length(Binaries);
end;

function THwpDocument.Look(Index: Integer): THwpLook;
begin
  if (Index >= 0) and (Index < Length(Looks)) then
    Result := Looks[Index]
  else if Looks <> nil then
    Result := Looks[0]
  else
    Result := DefaultHwpLook;
end;

function THwpDocument.ParaLook(Index: Integer): THwpParaLook;
begin
  if (Index >= 0) and (Index < Length(ParaLooks)) then
    Result := ParaLooks[Index]
  else if ParaLooks <> nil then
    Result := ParaLooks[0]
  else
    Result := DefaultHwpParaLook;
end;

function THwpDocument.BorderFill(Number: Integer): THwpBorderFill;
begin
  if (Number > 0) and (Number <= Length(BorderFills)) then
    Result := BorderFills[Number - 1]
  else
    Result := NoHwpBorders;
end;

function THwpDocument.FontName(Script: THwpScript; Index: Integer): string;
begin
  Result := '';
  if (Index >= 0) and (Index < Length(Fonts[Script])) then
    Result := Fonts[Script][Index].Name
  else if Fonts[Script] <> nil then
    Result := Fonts[Script][0].Name;
end;

function THwpDocument.StyleIndex(const Name: string): Integer;
begin
  for Result := 0 to High(Styles) do
    if (Styles[Result].Name = Name) or (Styles[Result].EnglishName = Name) then Exit;
  Result := -1;
end;

function THwpDocument.NextInstance: LongWord;

  procedure Look(List: THwpList);
  var
    I, J, K: Integer;
    Control: THwpControl;
  begin
    for I := 0 to List.Count - 1 do
      for J := 0 to High(List[I].Controls) do
      begin
        Control := List[I].Controls[J];
        if (Control is THwpObject) and (THwpObject(Control).InstanceId < $7FFFFFFF) then
          FInstance := Max(Int64(FInstance), THwpObject(Control).InstanceId);
        for K := 0 to Control.ListCount - 1 do
          Look(Control.ListAt(K));
      end;
  end;

var
  I: Integer;
begin
  if FInstance = 0 then
  begin
    FInstance := $40000000;
    for I := 0 to High(Sections) do
      Look(Sections[I].List);
  end;
  Inc(FInstance);
  Result := FInstance;
end;

end.
