{ Reads and writes .hwp files, from the parser and the serializer of rhwp.

  A paragraph that nobody touched is written with the bytes that it was read from. One that was
  gets new records, and what is not known in them is still taken from the old ones. }
unit Office.Hwp.Binary;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Hwp.Types, Office.Hwp.Document;

{ Raises EHwpFile for what can not be opened }
function ReadHwp(const Bytes: TBytes): THwpDocument;
{ The bytes of a .hwp file. Losses of the document names what did not come over from HWPX. }
function WriteHwp(Document: THwpDocument): TBytes;

implementation

uses
  Classes, Math, StrUtils, Office.Hwp.Records, Office.Hwp.Cfb, Office.Hwp.Blank;

{ DocInfo }

procedure ReadFill(var From: THwpCursor; out Fill: THwpFill);
var
  I, Count, More: Integer;
begin
  Fill.Clear;
  Fill.Kinds := From.U32;
  if Fill.Kinds = 0 then
  begin
    From.Skip(4);
    Exit;
  end;
  if Fill.Kinds and 1 <> 0 then
  begin
    Fill.Color := From.U32;
    Fill.PatternColor := From.U32;
    Fill.Pattern := From.I32;
  end;
  if Fill.Kinds and 4 <> 0 then
  begin
    Fill.Ramp := From.U8;
    Fill.Angle := From.I32;
    Fill.CenterX := From.I32;
    Fill.CenterY := From.I32;
    Fill.Steps := From.I32;
    Count := Min(From.U32, From.Left div 4);
    if Count > 2 then
    begin
      SetLength(Fill.RampPlaces, Count);
      for I := 0 to Count - 1 do
        Fill.RampPlaces[I] := From.I32;
    end;
    SetLength(Fill.RampColors, Count);
    for I := 0 to Count - 1 do
      Fill.RampColors[I] := From.U32;
  end;
  if Fill.Kinds and 2 <> 0 then
  begin
    Fill.PictureMode := From.U8;
    Fill.Bright := From.I8;
    Fill.Contrast := From.I8;
    Fill.Effect := From.U8;
    Fill.Picture := From.U16;
  end;
  More := Min(From.U32, From.Left);
  if (Fill.Kinds and 4 <> 0) and (More > 0) then
  begin
    Fill.RampCenter := From.U8;
    Dec(More);
  end;
  From.Skip(More);
  for I := 0 to 2 do
    if Fill.Kinds and (1 shl I) <> 0 then
      Fill.Alpha := From.U8;
end;

procedure WriteFill(var To_: THwpBytes; const Fill: THwpFill);
var
  I: Integer;
begin
  To_.U32(Fill.Kinds);
  if Fill.Kinds and 1 <> 0 then
  begin
    To_.U32(Fill.Color);
    To_.U32(Fill.PatternColor);
    To_.U32(Fill.Pattern);
  end;
  if Fill.Kinds and 4 <> 0 then
  begin
    To_.U8(Fill.Ramp);
    To_.U32(Fill.Angle);
    To_.U32(Fill.CenterX);
    To_.U32(Fill.CenterY);
    To_.U32(Fill.Steps);
    To_.U32(Length(Fill.RampColors));
    if Length(Fill.RampColors) > 2 then
      for I := 0 to High(Fill.RampColors) do
        if I < Length(Fill.RampPlaces) then
          To_.U32(Fill.RampPlaces[I])
        else
          To_.U32(I * 255 div High(Fill.RampColors));
    for I := 0 to High(Fill.RampColors) do
      To_.U32(Fill.RampColors[I]);
  end;
  if Fill.Kinds and 2 <> 0 then
  begin
    To_.U8(Fill.PictureMode);
    To_.U8(Fill.Bright);
    To_.U8(Fill.Contrast);
    To_.U8(Fill.Effect);
    To_.U16(Fill.Picture);
  end;
  if Fill.Kinds and 4 <> 0 then
  begin
    To_.U32(1);
    To_.U8(Fill.RampCenter);
  end
  else
    To_.U32(0);
  for I := 0 to 2 do
    if Fill.Kinds and (1 shl I) <> 0 then
      To_.U8(Fill.Alpha);
end;

function ReadBorder(var From: THwpCursor): THwpBorder;
begin
  Result.Kind := From.U8;
  Result.Width := Min(From.U8, 15);
  Result.Color := From.U32;
end;

procedure WriteBorder(var To_: THwpBytes; const Border: THwpBorder);
begin
  To_.U8(Border.Kind);
  To_.U8(Border.Width);
  To_.U32(Border.Color);
end;

function ReadLook(From: THwpCursor): THwpLook;
var
  I: THwpScript;
begin
  FillChar(Result, SizeOf(Result), 0);
  for I := Low(I) to High(I) do Result.Fonts[I] := From.U16;
  for I := Low(I) to High(I) do Result.Ratios[I] := From.U8;
  for I := Low(I) to High(I) do Result.Spacings[I] := From.I8;
  for I := Low(I) to High(I) do Result.Sizes[I] := From.U8;
  for I := Low(I) to High(I) do Result.Offsets[I] := From.I8;
  Result.Height := From.I32;
  Result.Attr := From.U32;
  Result.ShadowX := From.I8;
  Result.ShadowY := From.I8;
  Result.Color := From.U32;
  Result.UnderlineColor := From.U32;
  Result.ShadeColor := From.U32;
  Result.ShadowColor := From.U32;
  Result.BorderFill := From.U16;
  Result.StrikeColor := From.U32;
end;

function PackLook(const Look: THwpLook): RawByteString;
var
  To_: THwpBytes;
  I: THwpScript;
begin
  To_.Clear;
  for I := Low(I) to High(I) do To_.U16(Look.Fonts[I]);
  for I := Low(I) to High(I) do To_.U8(Look.Ratios[I]);
  for I := Low(I) to High(I) do To_.U8(Look.Spacings[I]);
  for I := Low(I) to High(I) do To_.U8(Look.Sizes[I]);
  for I := Low(I) to High(I) do To_.U8(Look.Offsets[I]);
  To_.U32(Look.Height);
  To_.U32(Look.Attr);
  To_.U8(Look.ShadowX);
  To_.U8(Look.ShadowY);
  To_.U32(Look.Color);
  To_.U32(Look.UnderlineColor);
  To_.U32(Look.ShadeColor);
  To_.U32(Look.ShadowColor);
  To_.U16(Look.BorderFill);
  To_.U32(Look.StrikeColor);
  Result := To_.Text;
end;

function ReadParaLook(From: THwpCursor): THwpParaLook;
var
  I: Integer;
begin
  FillChar(Result, SizeOf(Result), 0);
  Result.Attr1 := From.U32;
  Result.Left := From.I32;
  Result.Right := From.I32;
  Result.Indent := From.I32;
  Result.Before := From.I32;
  Result.After := From.I32;
  Result.OldSpacing := From.I32;
  Result.TabDef := From.U16;
  Result.Numbering := From.U16;
  Result.BorderFill := From.U16;
  for I := 0 to 3 do
    Result.BorderOffsets[I] := From.I16;
  Result.Attr2 := From.U32;
  if From.Left >= 8 then
  begin
    Result.Attr3 := From.U32;
    Result.Spacing := From.U32;
  end
  else
  begin
    { From before 2007 }
    Result.Attr3 := Result.Attr1 and 3;
    Result.Spacing := Result.OldSpacing;
  end;
  Result.Level8 := From.U32;
end;

function PackParaLook(const Look: THwpParaLook): RawByteString;
var
  To_: THwpBytes;
  I: Integer;
begin
  To_.Clear;
  To_.U32(Look.Attr1);
  To_.U32(Look.Left);
  To_.U32(Look.Right);
  To_.U32(Look.Indent);
  To_.U32(Look.Before);
  To_.U32(Look.After);
  To_.U32(Look.OldSpacing);
  To_.U16(Look.TabDef);
  To_.U16(Look.Numbering);
  To_.U16(Look.BorderFill);
  for I := 0 to 3 do
    To_.U16(Look.BorderOffsets[I]);
  To_.U32(Look.Attr2);
  To_.U32(Look.Attr3);
  To_.U32(Look.Spacing);
  To_.U32(Look.Level8);
  Result := To_.Text;
end;

procedure ReadLevel(var From: THwpCursor; var Level: THwpLevel; WithText: Boolean = True);
begin
  Level.Attr := From.U32;
  Level.WidthAdjust := From.I16;
  Level.Distance := From.I16;
  Level.Look := From.U32;
  if WithText then
    Level.Text := From.Words;
  Level.Start := 1;
end;

procedure WriteLevel(var To_: THwpBytes; const Level: THwpLevel; WithText: Boolean = True);
begin
  To_.U32(Level.Attr);
  To_.U16(Level.WidthAdjust);
  To_.U16(Level.Distance);
  To_.U32(Level.Look);
  if WithText then
    To_.Words(Level.Text);
end;

function ReadNumbering(From: THwpCursor): THwpNumbering;
var
  I: Integer;
begin
  Result := Default(THwpNumbering);
  for I := 0 to 6 do
    ReadLevel(From, Result.Levels[I]);
  Result.Start := From.U16;
  for I := 0 to 6 do
    if From.Left >= 4 then
      Result.Levels[I].Start := From.U32;
  for I := 7 to 9 do
    ReadLevel(From, Result.Levels[I]);
  for I := 7 to 9 do
    if From.Left >= 4 then
      Result.Levels[I].Start := From.U32;
end;

function PackNumbering(const Numbering: THwpNumbering): RawByteString;
var
  To_: THwpBytes;
  I: Integer;
begin
  To_.Clear;
  for I := 0 to 6 do
    WriteLevel(To_, Numbering.Levels[I]);
  To_.U16(Numbering.Start);
  for I := 0 to 6 do
    To_.U32(Numbering.Levels[I].Start);
  for I := 7 to 9 do
    WriteLevel(To_, Numbering.Levels[I]);
  for I := 7 to 9 do
    To_.U32(Numbering.Levels[I].Start);
  Result := To_.Text;
end;

function LetterText(Code: Word): string;
begin
  Result := '';
  if Code >= 32 then
    Result := UTF8Encode(UnicodeString(WideChar(Code)));
end;

function FirstUnit(const Text: string): Word;
var
  Units: UnicodeString;
begin
  Units := UTF8Decode(Text);
  Result := 0;
  if Units <> '' then
    Result := Ord(Units[1]);
end;

function ReadBullet(From: THwpCursor): THwpBullet;
begin
  Result := Default(THwpBullet);
  ReadLevel(From, Result.Head, False);
  Result.Sign := LetterText(From.U16);
  Result.Picture := Max(0, From.I32) and $FFFF;
  From.Skip(4);
  Result.CheckedSign := LetterText(From.U16);
end;

function PackBullet(const Bullet: THwpBullet): RawByteString;
var
  To_: THwpBytes;
begin
  To_.Clear;
  WriteLevel(To_, Bullet.Head, False);
  To_.U16(FirstUnit(Bullet.Sign));
  To_.U32(Bullet.Picture);
  To_.U32(0);
  To_.U16(FirstUnit(Bullet.CheckedSign));
  Result := To_.Text;
end;

function ReadFont(From: THwpCursor): THwpFont;
var
  Attr: Byte;
begin
  Attr := From.U8;
  Result := Default(THwpFont);
  Result.Kind := Attr and 3;
  Result.Name := From.Words;
  if Attr and $80 <> 0 then
  begin
    From.U8;
    Result.Substitute := From.Words;
  end;
  if Attr and $40 <> 0 then
    From.Skip(10);
  if Attr and $20 <> 0 then
    Result.BaseName := From.Words;
end;

function PackFont(const Font: THwpFont): RawByteString;
var
  To_: THwpBytes;
begin
  To_.Clear;
  To_.U8(Font.Kind or Ord(Font.Substitute <> '') shl 7 or Ord(Font.BaseName <> '') shl 5);
  To_.Words(Font.Name);
  if Font.Substitute <> '' then
  begin
    To_.U8(Font.Kind);
    To_.Words(Font.Substitute);
  end;
  if Font.BaseName <> '' then
    To_.Words(Font.BaseName);
  Result := To_.Text;
end;

function ReadTabs(From: THwpCursor): THwpTabDef;
var
  I: Integer;
begin
  Result.Attr := From.U32;
  I := From.U32;
  SetLength(Result.Tabs, EnsureRange(I, 0, From.Left div 8));
  for I := 0 to High(Result.Tabs) do
  begin
    Result.Tabs[I].Pos := From.I32;
    Result.Tabs[I].Kind := From.U8;
    Result.Tabs[I].Leader := From.U8;
    From.Skip(2);
  end;
end;

function PackTabs(const Tabs: THwpTabDef): RawByteString;
var
  To_: THwpBytes;
  I: Integer;
begin
  To_.Clear;
  To_.U32(Tabs.Attr);
  To_.U32(Length(Tabs.Tabs));
  for I := 0 to High(Tabs.Tabs) do
  begin
    To_.U32(Tabs.Tabs[I].Pos);
    To_.U8(Tabs.Tabs[I].Kind);
    To_.U8(Tabs.Tabs[I].Leader);
    To_.U16(0);
  end;
  Result := To_.Text;
end;

function ReadBorderFill(From: THwpCursor): THwpBorderFill;
var
  I: Integer;
begin
  Result.Attr := From.U16;
  for I := 0 to 3 do
    Result.Sides[I] := ReadBorder(From);
  Result.Diagonal := ReadBorder(From);
  ReadFill(From, Result.Fill);
end;

function PackBorderFill(const Fill: THwpBorderFill): RawByteString;
var
  To_: THwpBytes;
  I: Integer;
begin
  To_.Clear;
  To_.U16(Fill.Attr);
  for I := 0 to 3 do
    WriteBorder(To_, Fill.Sides[I]);
  WriteBorder(To_, Fill.Diagonal);
  WriteFill(To_, Fill.Fill);
  Result := To_.Text;
end;

function ReadStyle(From: THwpCursor): THwpStyle;
begin
  Result.Name := From.Words;
  Result.EnglishName := From.Words;
  Result.Kind := From.U8 and 7;
  Result.Next := From.U8;
  Result.Language := From.I16;
  Result.ParaLook := From.U16;
  Result.Look := From.U16;
end;

function PackStyle(const Style: THwpStyle): RawByteString;
var
  To_: THwpBytes;
begin
  To_.Clear;
  To_.Words(Style.Name);
  To_.Words(Style.EnglishName);
  To_.U8(Style.Kind);
  To_.U8(Style.Next);
  To_.U16(Style.Language);
  To_.U16(Style.ParaLook);
  To_.U16(Style.Look);
  To_.U16(0);
  Result := To_.Text;
end;

function ReadBinary(From: THwpCursor; Packed_: Boolean): THwpBinary;
var
  Attr: Word;
  Number: Integer;
begin
  Result := Default(THwpBinary);
  Attr := From.U16;
  Result.Kind := Attr and 15;
  case Attr shr 4 and 3 of
    0: Result.Packed_ := Packed_;
    1: Result.Packed_ := True;
  end;
  if Result.Kind = 0 then
  begin
    Result.Path := From.Words;
    if Result.Path = '' then
      Result.Path := From.Words;
    Exit;
  end;
  Number := From.U16;
  Result.Extension := From.Words;
  Result.Path := Format('BinData/BIN%.4X', [Number]);
  if Result.Extension <> '' then
    Result.Path := Result.Path + '.' + Result.Extension;
end;

{ The number that the stream of a picture has in its name. HWPX has names of its own. }
function BinaryNumber(const Binary: THwpBinary): Integer;
var
  Name: string;
begin
  Name := ChangeFileExt(ExtractFileName(Binary.Path), '');
  if Pos('image', LowerCase(Name)) = 1 then
    Result := StrToIntDef(Copy(Name, 6, 9), 1)
  else
    Result := StrToIntDef('$' + Copy(Name, 4, 9), 1);
end;

function BinaryPath(const Binary: THwpBinary): string;
begin
  Result := Format('BinData/BIN%.4X.%s', [BinaryNumber(Binary), Binary.Extension]);
end;

function PackBinary(const Binary: THwpBinary): RawByteString;
var
  To_: THwpBytes;
begin
  To_.Clear;
  To_.U16(Binary.Kind or $100);
  if Binary.Kind = 0 then
  begin
    To_.Words(Binary.Path);
    To_.Words('');
  end
  else
  begin
    To_.U16(BinaryNumber(Binary));
    To_.Words(Binary.Extension);
  end;
  Result := To_.Text;
end;

procedure ReadInfo(Document: THwpDocument);
var
  Each: THwpRecord;
  From: THwpCursor;
  I, Font: Integer;
  Counts: array[0..7] of Integer;
  Script: THwpScript;
begin
  FillChar(Counts, SizeOf(Counts), 0);
  Font := 0;
  for Each in ParseRecords(Document.Info) do
  begin
    From := THwpCursor.Of_(Document.Info, Each);
    case Each.Tag of
      tagDocumentProperties:
        begin
          From.U16;
          for I := 0 to 5 do
            Document.Starts[I] := Max(1, From.U16);
        end;
      tagIdMappings:
        for I := 0 to 7 do
          Counts[I] := From.I32;
      tagBinData:
        with Document do
        begin
          SetLength(Binaries, Length(Binaries) + 1);
          Binaries[High(Binaries)] := ReadBinary(From, IsPacked);
        end;
      tagFaceName:
        begin
          { The fonts of the seven kinds of letters are in one row. }
          Script := 0;
          I := Font;
          while (Script < 6) and (I >= Counts[1 + Script]) do
          begin
            Dec(I, Counts[1 + Script]);
            Inc(Script);
          end;
          Inc(Font);
          SetLength(Document.Fonts[Script], Length(Document.Fonts[Script]) + 1);
          Document.Fonts[Script][High(Document.Fonts[Script])] := ReadFont(From);
        end;
      tagBorderFill:
        with Document do
        begin
          SetLength(BorderFills, Length(BorderFills) + 1);
          BorderFills[High(BorderFills)] := ReadBorderFill(From);
        end;
      tagCharShape:
        with Document do
        begin
          SetLength(Looks, Length(Looks) + 1);
          Looks[High(Looks)] := ReadLook(From);
        end;
      tagTabDef:
        with Document do
        begin
          SetLength(TabDefs, Length(TabDefs) + 1);
          TabDefs[High(TabDefs)] := ReadTabs(From);
        end;
      tagNumbering:
        with Document do
        begin
          SetLength(Numberings, Length(Numberings) + 1);
          Numberings[High(Numberings)] := ReadNumbering(From);
        end;
      tagBullet:
        with Document do
        begin
          SetLength(Bullets, Length(Bullets) + 1);
          Bullets[High(Bullets)] := ReadBullet(From);
        end;
      tagParaShape:
        with Document do
        begin
          SetLength(ParaLooks, Length(ParaLooks) + 1);
          ParaLooks[High(ParaLooks)] := ReadParaLook(From);
        end;
      tagStyle:
        with Document do
        begin
          SetLength(Styles, Length(Styles) + 1);
          Styles[High(Styles)] := ReadStyle(From);
        end;
    end;
  end;
end;

{ The text }

type
  { Reads the records of one stream }
  TTextReader = class
  private
    FData: RawByteString;
    FItems: THwpRecords;
    function Over(Index: Integer): THwpCursor;
    procedure ReadParas(List: THwpList; First, Last: Integer);
    function ReadPara(First, Last: Integer): THwpPara;
    function ReadControl(First, Last: Integer): THwpControl;
    procedure ReadObject(Control: THwpObject; const Data: RawByteString);
    procedure ReadCaption(Control: THwpObject; First, Last: Integer);
    procedure ReadTable(Table: THwpTable; First, Last: Integer);
    function ReadDrawing(Owner: THwpShape; First, Last: Integer): THwpDrawing;
    procedure ReadSection(Section: THwpSectionDef; First, Last: Integer);
    { The first one from First with this tag, or Last }
    function Seek(Tag, First, Last: Integer; Level: Integer = -1): Integer;
  end;

function TTextReader.Over(Index: Integer): THwpCursor;
begin
  Result := THwpCursor.Of_(FData, FItems[Index]);
end;

function TTextReader.Seek(Tag, First, Last, Level: Integer): Integer;
begin
  Result := First;
  while (Result < Last) and ((FItems[Result].Tag <> Tag) or
    (Level >= 0) and (FItems[Result].Level <> Level)) do
    Inc(Result);
end;

procedure TTextReader.ReadParas(List: THwpList; First, Last: Integer);
var
  Next: Integer;
begin
  while First < Last do
  begin
    Next := RecordsEnd(FItems, First, Last);
    if FItems[First].Tag = tagParaHeader then
    begin
      { A paragraph whose records are not below it ends where the next one starts. }
      while (Next < Last) and (FItems[Next].Tag in [tagParaText..tagParaRanges]) do
        Inc(Next);
      List.Add(ReadPara(First, Next));
    end;
    First := Next;
  end;
end;

function TTextReader.ReadPara(First, Last: Integer): THwpPara;
var
  From: THwpCursor;
  I, Count, Index: Integer;
  Id: LongWord;
begin
  Result := THwpPara.Create;
  From := Over(First);
  From.U32;
  From.U32;
  Result.Look := From.U16;
  Result.Style := From.U8;
  Result.Breaks := From.U8;
  From.Skip(6);
  Result.HeaderTail := From.Rest;
  Result.Source := HwpSource(FData, FItems[First].Start, FItems[Last - 1].Finish -
    FItems[First].Start, False);
  Index := First + 1;
  while Index < Last do
  begin
    From := Over(Index);
    case FItems[Index].Tag of
      tagParaText:
        begin
          Count := From.Left div 2;
          SetLength(Result.Text, Count);
          if Count > 0 then
            Move(FData[From.At], Result.Text[1], Count * 2);
          { The end of a paragraph }
          if (Count > 0) and (Result.Text[Count] = #13) then
            SetLength(Result.Text, Count - 1);
        end;
      tagParaCharShape:
        begin
          SetLength(Result.Runs, From.Left div 8);
          for I := 0 to High(Result.Runs) do
          begin
            Result.Runs[I].Start := From.I32;
            Result.Runs[I].Look := From.I32;
          end;
        end;
      tagParaLines:
        begin
          SetLength(Result.Lines, From.Left div 36);
          for I := 0 to High(Result.Lines) do
            with Result.Lines[I] do
            begin
              Start := From.I32;
              Y := From.I32;
              Height := From.I32;
              TextHeight := From.I32;
              Baseline := From.I32;
              Spacing := From.I32;
              X := From.I32;
              Width := From.I32;
              Flags := From.U32;
            end;
        end;
      tagParaRanges:
        begin
          SetLength(Result.Ranges, From.Left div 12);
          for I := 0 to High(Result.Ranges) do
          begin
            Result.Ranges[I].Start := From.I32;
            Result.Ranges[I].Finish := From.I32;
            Result.Ranges[I].Tag := From.U32;
          end;
        end;
      tagControl:
        begin
          Count := RecordsEnd(FItems, Index, Last);
          SetLength(Result.Controls, Length(Result.Controls) + 1);
          Result.Controls[High(Result.Controls)] := ReadControl(Index, Count);
          Result.Controls[High(Result.Controls)].Para := Result;
          Index := Count - 1;
        end;
    else
      Count := RecordsEnd(FItems, Index, Last);
      Result.Tail := Result.Tail + Copy(FData, FItems[Index].Start, FItems[Count - 1].Finish -
        FItems[Index].Start);
      Index := Count - 1;
    end;
    Inc(Index);
  end;
  { A control whose records are missing would give those behind it the wrong ones. }
  I := 0;
  Index := 0;
  while I < Length(Result.Text) do
  begin
    if Ord(Result.Text[I + 1]) in ControlCodes then
    begin
      Id := 0;
      if I + 2 < Length(Result.Text) then
        Id := Ord(Result.Text[I + 2]) or LongWord(Ord(Result.Text[I + 3])) shl 16;
      if (Index >= Length(Result.Controls)) or (Result.Controls[Index].Id <> Id) and
        (Length(Result.Controls) - Index < 1) then
      begin
        System.Insert(THwpControl.Create(Id), Result.Controls, Index);
        Result.Controls[Index].Para := Result;
      end;
      Inc(Index);
    end;
    Inc(I, Result.UnitsAt(I));
  end;
  { Hangul has some with a control that is not in the text. They stay in the bytes. }
  while Length(Result.Controls) > Index do
  begin
    Result.Controls[High(Result.Controls)].Free;
    SetLength(Result.Controls, Length(Result.Controls) - 1);
  end;
  if Result.Runs = nil then
    SetLength(Result.Runs, 1);
end;

procedure TTextReader.ReadObject(Control: THwpObject; const Data: RawByteString);
var
  From: THwpCursor;
  I: Integer;
begin
  From := THwpCursor.Over(Data);
  Control.Attr := From.U32;
  Control.OffsetY := From.I32;
  Control.OffsetX := From.I32;
  Control.Width := From.I32;
  Control.Height := From.I32;
  Control.ZOrder := From.I32;
  for I := 0 to 3 do
    Control.Margins[I] := From.I16;
  Control.InstanceId := From.U32;
  Control.KeepsPage := From.I32;
  Control.Description := From.Words;
end;

procedure TTextReader.ReadCaption(Control: THwpObject; First, Last: Integer);
var
  From: THwpCursor;
  Attr: LongWord;
begin
  Control.Caption := THwpCaption.Create(Control);
  From := Over(First);
  From.U16;
  Control.Caption.ListAttr := From.U32;
  From.U16;
  Attr := From.U32;
  Control.Caption.Side := Attr and 3;
  Control.Caption.FullSize := Attr and 4 <> 0;
  Control.Caption.Width := From.I32;
  Control.Caption.Gap := From.I16;
  Control.Caption.MaxWidth := From.I32;
  ReadParas(Control.Caption.List, First + 1, Last);
end;

function NameInCell(const Tail: RawByteString): string;
var
  From: THwpCursor;
begin
  From := THwpCursor.Over(Tail);
  From.Skip(15);
  Result := From.Words;
end;

procedure TTextReader.ReadTable(Table: THwpTable; First, Last: Integer);
var
  Index, Next, I, Level, Paras: Integer;
  From: THwpCursor;
  Cell: THwpCell;
begin
  Level := FItems[First].Level + 1;
  Index := Seek(tagTable, First, Last, Level);
  I := Seek(tagList, First, Index, Level);
  if I < Index then
    ReadCaption(Table, I, Index);
  if Index >= Last then Exit;
  From := Over(Index);
  Table.TableAttr := From.U32;
  Table.RowCount := From.U16;
  Table.ColCount := From.U16;
  Table.CellSpacing := From.I16;
  for I := 0 to 3 do
    Table.Padding[I] := From.I16;
  From.Skip(Table.RowCount * 2);
  Table.BorderFill := From.U16;
  SetLength(Table.Zones, Min(From.U16, From.Left div 10));
  for I := 0 to High(Table.Zones) do
    with Table.Zones[I] do
    begin
      Row1 := From.U16;
      Col1 := From.U16;
      Row2 := From.U16;
      Col2 := From.U16;
      BorderFill := From.U16;
    end;
  Table.TableTail := From.Rest;
  Index := Seek(tagList, Index, Last, Level);
  while Index < Last do
  begin
    Next := Seek(tagList, Index + 1, Last, Level);
    Cell := THwpCell.Create(Table);
    SetLength(Table.Cells, Length(Table.Cells) + 1);
    Table.Cells[High(Table.Cells)] := Cell;
    From := Over(Index);
    Paras := From.U16;
    if Paras < 0 then Exit;
    Cell.ListAttr := From.U32;
    Cell.Flags := From.U16;
    Cell.Col := From.U16;
    Cell.Row := From.U16;
    Cell.ColSpan := Max(1, From.U16);
    Cell.RowSpan := Max(1, From.U16);
    Cell.Width := From.I32;
    Cell.Height := From.I32;
    for I := 0 to 3 do
      Cell.Margins[I] := From.I16;
    Cell.BorderFill := From.U16;
    Cell.Tail := From.Rest;
    Cell.Name := NameInCell(Cell.Tail);
    ReadParas(Cell.List, Index + 1, Next);
    { More cells than the table has would end its drawing. }
    Table.RowCount := Min(Max(Table.RowCount, Cell.Row + Cell.RowSpan), $FFFF);
    Table.ColCount := Min(Max(Table.ColCount, Cell.Col + Cell.ColSpan), $FFFF);
    Index := Next;
  end;
end;

procedure ReadShapeRecord(var From: THwpCursor; Drawing: THwpDrawing);
var
  First, Second: LongWord;
  Count, I: Integer;
  Sum: THwpMatrix;

  function OneMatrix: THwpMatrix;
  var
    J: Integer;
  begin
    for J := 0 to 5 do
      Result[J] := From.F64;
  end;

  function Along(const A, B: THwpMatrix): THwpMatrix;
  begin
    Result[0] := A[0] * B[0] + A[1] * B[3];
    Result[1] := A[0] * B[1] + A[1] * B[4];
    Result[2] := A[0] * B[2] + A[1] * B[5] + A[2];
    Result[3] := A[3] * B[0] + A[4] * B[3];
    Result[4] := A[3] * B[1] + A[4] * B[4];
    Result[5] := A[3] * B[2] + A[4] * B[5] + A[5];
  end;

var
  Scale, Turn: THwpMatrix;
begin
  First := From.U32;
  Second := From.U32;
  if First <> Second then
    Dec(From.At, 4);
  Drawing.X := From.I32;
  Drawing.Y := From.I32;
  From.U32;
  Drawing.OwnWidth := From.I32;
  Drawing.OwnHeight := From.I32;
  Drawing.Width := From.I32;
  Drawing.Height := From.I32;
  Drawing.Flip := From.U32;
  Drawing.Angle := From.I16;
  Drawing.CenterX := From.I32;
  Drawing.CenterY := From.I32;
  Count := From.U16;
  if From.Left >= 48 then
  begin
    Sum := OneMatrix;
    for I := 1 to Count do
    begin
      if From.Left < 96 then Break;
      Scale := OneMatrix;
      Turn := OneMatrix;
      Sum := Along(Along(Sum, Turn), Scale);
    end;
    Drawing.Matrix := Sum;
  end;
  if From.Left >= 13 then
  begin
    Drawing.LineColor := From.U32;
    Drawing.LineWidth := From.I32;
    Drawing.LineAttr := From.U32;
    From.U8;
  end;
  if From.Left >= 4 then
    ReadFill(From, Drawing.Fill);
  if From.Left >= 16 then
  begin
    Drawing.ShadowKind := From.U32;
    Drawing.ShadowColor := From.U32;
    Drawing.ShadowX := From.I32;
    Drawing.ShadowY := From.I32;
  end;
end;

function TTextReader.ReadDrawing(Owner: THwpShape; First, Last: Integer): THwpDrawing;
var
  From: THwpCursor;
  Level, I, Next, Count: Integer;
  Id: LongWord;
  IsGroup: Boolean;

  procedure Points(Number: Integer);
  var
    J: Integer;
  begin
    SetLength(Result.Points, EnsureRange(Number, 0, From.Left div 8));
    for J := 0 to High(Result.Points) do
    begin
      Result.Points[J].X := From.I32;
      Result.Points[J].Y := From.I32;
    end;
  end;

begin
  Result := THwpDrawing.Create(hdUnknown);
  From := Over(First);
  ReadShapeRecord(From, Result);
  From := Over(First);
  Id := From.U32;
  Level := FItems[First].Level + 1;
  IsGroup := (Id = $24636F6E) or (Seek(tagContainer, First + 1, Last, Level) < Last);
  I := First + 1;
  while I < Last do
  begin
    Next := RecordsEnd(FItems, I, Last);
    From := Over(I);
    if FItems[I].Level = Level then
      case FItems[I].Tag of
        tagShape:
          begin
            IsGroup := True;
            SetLength(Result.Items, Length(Result.Items) + 1);
            Result.Items[High(Result.Items)] := ReadDrawing(Owner, I, Next);
          end;
        tagLine:
          begin
            Result.Kind := hdLine;
            Points(2);
            if Id = $24636F6C then
            begin
              Result.Kind := hdConnector;
              From.Skip(20);
              Count := From.I32;
              { The points between, each with a kind }
              if (Count > 0) and (Count <= From.Left div 10) then
              begin
                SetLength(Result.Points, Count);
                for Count := 0 to High(Result.Points) do
                begin
                  Result.Points[Count].X := From.I32;
                  Result.Points[Count].Y := From.I32;
                  From.U16;
                end;
              end;
            end;
          end;
        tagRect:
          begin
            Result.Kind := hdRect;
            Result.Round := From.U8;
            Points(4);
          end;
        tagEllipse:
          begin
            Result.Kind := hdEllipse;
            Id := From.U32;
            { An arc that is an ellipse of which only a part is there }
            Result.Round := 0;
            if Id and 2 <> 0 then
              Result.Round := 1 + Id shr 2 and 3;
            Points(7);
          end;
        tagArc:
          begin
            Result.Kind := hdArc;
            Result.Round := From.U8;
            Points(3);
          end;
        tagPolygon:
          begin
            Result.Kind := hdPolygon;
            Points(From.I32);
          end;
        tagCurve:
          begin
            Result.Kind := hdCurve;
            Points(From.I32);
            SetLength(Result.Segments, Max(0, High(Result.Points)));
            for Count := 0 to High(Result.Segments) do
              Result.Segments[Count] := From.U8;
          end;
        tagTextArt:
          begin
            Result.Kind := hdText;
            Points(4);
            Result.ArtText := From.Words;
            Result.ArtFont := From.Words;
          end;
        tagChart:
          Result.Kind := hdChart;
        tagOle:
          begin
            Result.Kind := hdOle;
            From.U32;
            Result.PictureWidth := From.I32;
            Result.PictureHeight := From.I32;
            Result.Picture := From.U16;
          end;
        tagPicture:
          begin
            Result.Kind := hdPicture;
            Result.LineColor := From.U32;
            Result.LineWidth := From.I32;
            Result.LineAttr := From.U32;
            SetLength(Result.Points, 4);
            for Count := 0 to 3 do
            begin
              Result.Points[Count].X := From.I32;
              Result.Points[Count].Y := From.I32;
            end;
            Result.CropLeft := From.I32;
            Result.CropTop := From.I32;
            Result.CropRight := From.I32;
            Result.CropBottom := From.I32;
            From.Skip(8);
            { The other way round than in a fill }
            Result.PictureContrast := From.I8;
            Result.PictureBright := From.I8;
            Result.PictureEffect := From.U8;
            Result.Picture := From.U16;
            { Of the border, an id, effects, and then the size of the picture itself }
            From.U8;
            From.U32;
            if From.U32 = 0 then
            begin
              Result.PictureWidth := From.I32;
              Result.PictureHeight := From.I32;
              Result.Transparency := Integer(From.U8) * 100 div 255;
            end;
          end;
        tagList:
          begin
            { The paragraphs of a text are as deep as its header. }
            while (Next < Last) and
              ((FItems[Next].Level > Level) or (FItems[Next].Tag = tagParaHeader)) do
              Inc(Next);
            Result.NeedText(Owner);
            From.U16;
            From.U16;
            Result.TextAlign := Min(2, From.U32 shr 5 and 3);
            for Count := 0 to 3 do
              Result.TextMargins[Count] := From.I16;
            ReadParas(Result.Text, I + 1, Next);
          end;
      end;
    I := Next;
  end;
  if IsGroup then
    Result.Kind := hdGroup;
end;

procedure TTextReader.ReadSection(Section: THwpSectionDef; First, Last: Integer);
var
  From: THwpCursor;
  I, J, Level, Notes, Borders, Next, Lists: Integer;
  Kinds: array of Integer;
  Master: THwpMaster;
  More: Word;
begin
  From := THwpCursor.Over(Section.Data);
  Section.Flags := From.U32;
  Section.ColumnGap := From.I16;
  Section.LineGrid := From.I16;
  Section.LetterGrid := From.I16;
  Section.TabStop := From.I32;
  Section.Outline := From.U16;
  Section.FirstPage := From.U16;
  Section.FirstPicture := From.U16;
  Section.FirstTable := From.U16;
  Section.FirstEquation := From.U16;
  Section.Page := DefaultHwpPage;
  Section.Footnotes := HwpNoteLookDefault(False);
  Section.Endnotes := HwpNoteLookDefault(True);
  Level := FItems[First].Level + 1;
  Notes := 0;
  Borders := 0;
  Lists := 0;
  for I := First + 1 to Last - 1 do
    if FItems[I].Level = Level then
    begin
      From := Over(I);
      case FItems[I].Tag of
        tagPageDef:
          with Section.Page do
          begin
            Width := From.I32;
            Height := From.I32;
            Left := From.I32;
            Right := From.I32;
            Top := From.I32;
            Bottom := From.I32;
            Header := From.I32;
            Footer := From.I32;
            Gutter := From.I32;
            Attr := From.U32;
          end;
        tagNoteLook:
          begin
            Section.Endnotes.Attr := From.U32;
            with Section.Endnotes do
            begin
              UserSign := WideChar(From.U16);
              Prefix := WideChar(From.U16);
              Suffix := WideChar(From.U16);
              Start := From.U16;
              LineLength := From.I32;
              LineAbove := From.I16;
              LineBelow := From.I16;
              Between := From.I16;
              LineKind := From.U8;
              LineWidth := Min(15, From.U8);
              LineColor := From.U32;
            end;
            if Notes = 0 then
              Section.Footnotes := Section.Endnotes;
            Inc(Notes);
          end;
        tagPageBorder:
          if Borders < 3 then
          begin
            Section.Borders[Borders].Attr := From.U32;
            for J := 0 to 3 do
              Section.Borders[Borders].Offsets[J] := From.I16;
            Section.Borders[Borders].BorderFill := From.U16;
            Inc(Borders);
          end;
        tagList:
          Inc(Lists);
      end;
    end;
  { The masters are for all, even and odd pages, as far as the flags name them. }
  Kinds := nil;
  for I := 0 to 2 do
    if Section.Flags and (LongWord(1) shl (29 + I)) <> 0 then
    begin
      SetLength(Kinds, Length(Kinds) + 1);
      Kinds[High(Kinds)] := I;
    end;
  if Length(Kinds) <> Lists then
    Kinds := [0, 2, 1];
  J := 0;
  I := Seek(tagList, First, Last, Level);
  while I < Last do
  begin
    Next := Seek(tagList, I + 1, Last, Level);
    From := Over(I);
    From.Skip(8);
    Master := THwpMaster.Create(Section);
    SetLength(Section.Masters, Length(Section.Masters) + 1);
    Section.Masters[High(Section.Masters)] := Master;
    Master.Width := From.I32;
    Master.Height := From.I32;
    From.U16;
    More := From.U16;
    From.U16;
    Master.Overlaps := From.U32 and 1 <> 0;
    if J < Length(Kinds) then
      Master.Pages := Kinds[J];
    Inc(J);
    Master.Extra := More and 2 <> 0;
    ReadParas(Master.List, I + 1, Next);
    I := Next;
  end;
end;

procedure ReadColumns(Columns: THwpColumnDef);
var
  From: THwpCursor;
  Attr: Word;
  I: Integer;
begin
  From := THwpCursor.Over(Columns.Data);
  Attr := From.U16;
  Columns.Kind := Attr and 3;
  Columns.Count := Max(1, Attr shr 2 and $FF);
  Columns.Direction := Attr shr 10 and 3;
  Columns.SameWidth := Attr and $1000 <> 0;
  if not Columns.SameWidth and (Columns.Count > 1) then
  begin
    From.U16;
    SetLength(Columns.Widths, Columns.Count);
    SetLength(Columns.Gaps, Columns.Count);
    for I := 0 to Columns.Count - 1 do
    begin
      Columns.Widths[I] := From.U16;
      Columns.Gaps[I] := From.U16;
    end;
  end
  else
  begin
    Columns.Gap := From.I16;
    From.U16;
  end;
  Columns.LineKind := From.U8;
  Columns.LineWidth := Min(15, From.U8);
  Columns.LineColor := From.U32;
end;

{ "Name:type:value" with spaces between. A text has its length before it. }
procedure ReadForm(Form: THwpForm; From: THwpCursor);
var
  Units: UnicodeString;
  At: Integer;
  Name, Kind, Value: string;

  function UpTo(Stop: WideChar): string;
  var
    First: Integer;
  begin
    First := At;
    while (At <= Length(Units)) and (Units[At] <> Stop) do
      Inc(At);
    Result := UTF8Encode(Copy(Units, First, At - First));
    Inc(At);
  end;

begin
  Name := From.Bytes(4);
  Form.Kind := Max(0, IndexStr(Name, ['tbp+', 'tbc+', 'boc+', 'tbr+', 'tde+']));
  From.Skip(8);
  Units := UTF8Decode(From.Words);
  At := 1;
  while At <= Length(Units) do
  begin
    if Units[At] = ' ' then
    begin
      Inc(At);
      Continue;
    end;
    Name := UpTo(':');
    Kind := UpTo(':');
    if Kind = 'set' then
      Value := UpTo(':')
    else if Kind = 'wstring' then
    begin
      Value := UpTo(':');
      Value := UTF8Encode(Copy(Units, At, StrToIntDef(Value, 0)));
      Inc(At, Length(UTF8Decode(Value)));
    end
    else
      Value := UpTo(' ');
    case IndexStr(Name, ['Caption', 'Text', 'ForeColor', 'BackColor', 'Value']) of
      0: Form.Caption_ := Value;
      1: Form.Text := Value;
      2: Form.ForeColor := LongWord(StrToInt64Def(Value, 0));
      3: Form.BackColor := LongWord(StrToInt64Def(Value, 0));
      4: Form.Checked := StrToIntDef(Value, 0) = 1;
    end;
  end;
end;

function TTextReader.ReadControl(First, Last: Integer): THwpControl;
var
  From: THwpCursor;
  Index, Level: Integer;
begin
  From := Over(First);
  Result := NewHwpControl(From.U32);
  Result.Data := From.Rest;
  Result.Source := HwpSource(FData, FItems[First].Start, FItems[Last - 1].Finish -
    FItems[First].Start, False);
  Level := FItems[First].Level + 1;
  if Result is THwpObject then
    ReadObject(THwpObject(Result), Result.Data);
  if Result is THwpTable then
    ReadTable(THwpTable(Result), First, Last)
  else if Result is THwpShape then
  begin
    Index := Seek(tagShape, First, Last, Level);
    if Seek(tagList, First, Index, Level) < Index then
      ReadCaption(THwpShape(Result), Seek(tagList, First, Index, Level), Index);
    if Index < Last then
      THwpShape(Result).Drawing := ReadDrawing(THwpShape(Result), Index, Last);
  end
  else if Result is THwpEquation then
  begin
    Index := Seek(tagEquation, First, Last, Level);
    if Seek(tagList, First, Index, Level) < Index then
      ReadCaption(THwpEquation(Result), Seek(tagList, First, Index, Level), Index);
    if Index < Last then
      with THwpEquation(Result) do
      begin
        From := Over(Index);
        From.U32;
        Script := From.Words;
        FontSize := From.I32;
        Color := From.U32;
        Baseline := From.I16;
        From.U16;
        Version := From.Words;
        Font := From.Words;
      end;
  end
  else if Result is THwpForm then
  begin
    Index := Seek(tagForm, First, Last, Level);
    if Index < Last then
      ReadForm(THwpForm(Result), Over(Index));
  end
  else if Result is THwpText then
  begin
    Index := Seek(tagList, First, Last, Level);
    if Index < Last then
    begin
      THwpText(Result).ListData := Over(Index).Rest;
      ReadParas(THwpText(Result).List, Index + 1, Last);
    end;
  end
  else if Result is THwpField then
    with THwpField(Result) do
    begin
      From := THwpCursor.Over(Data);
      Properties := From.U32;
      From.U8;
      Command := From.Words;
      FieldId := From.U32;
      Index := Seek(tagControlData, First, Last, Level);
      if Index < Last then
      begin
        From := Over(Index);
        From.Skip(10);
        Name := From.Words;
      end;
    end
  else if Result is THwpSectionDef then
    ReadSection(THwpSectionDef(Result), First, Last)
  else if Result is THwpColumnDef then
    ReadColumns(THwpColumnDef(Result))
  else if (Result.Id = idBookmark) and (Result.Data = '') then
  begin
    { Its name is kept as for HWPX. }
    Index := Seek(tagControlData, First, Last, Level);
    if Index < Last then
      Result.Data := Copy(Over(Index).Rest, 11, MaxInt);
  end;
end;

procedure ReadText(Section: THwpSection);
var
  Reader: TTextReader;
  Last, Next: Integer;
begin
  Reader := TTextReader.Create;
  try
    Reader.FData := Section.Raw;
    Reader.FItems := ParseRecords(Section.Raw);
    { Behind the paragraphs there may be more, such as masters of single pages and memos. }
    Last := 0;
    while (Last < Length(Reader.FItems)) and (Reader.FItems[Last].Tag = tagParaHeader) do
    begin
      Next := RecordsEnd(Reader.FItems, Last);
      { Those belong to the last paragraph by their level, but not by what they are. }
      Last := Next;
    end;
    Reader.ReadParas(Section.List, 0, Last);
    Section.TextStart := 1;
    Section.TextFinish := Length(Section.Raw) + 1;
    if Last < Length(Reader.FItems) then
      Section.TextFinish := Reader.FItems[Last].Start;
  finally
    Reader.Free;
  end;
end;

function ReadHwp(const Bytes: TBytes): THwpDocument;
var
  Document: THwpDocument;
  Flags: LongWord;
  Number: Integer;
  Folder, Path: string;
  Section: THwpSection;
  Head: THwpCursor;

  function Stream(const Name: string): RawByteString;
  begin
    if Document.IsPacked then
      Result := UnpackStream(Document.Cfb.Read(Name))
    else
      Result := BytesToRaw(Document.Cfb.Read(Name));
  end;

begin
  Document := THwpDocument.Create;
  Result := Document;
  try
    try
      Result.Cfb := TCompoundFile.Create(Bytes);
      Result.Header := BytesToRaw(Result.Cfb.Read('FileHeader'));
      if (Copy(Result.Header, 1, 17) <> 'HWP Document File') or (Length(Result.Header) < 40) then
        raise EHwpFile.Create('한글 문서가 아닙니다.');
      if Ord(Result.Header[36]) <> 5 then
        raise EHwpFile.Create('한글 5.0보다 오래된 형식의 문서는 열 수 없습니다.');
      Head := THwpCursor.Over(Result.Header);
      Head.Skip(36);
      Flags := Head.U32;
      if Flags and 2 <> 0 then
        raise EHwpFile.Create('암호가 걸린 한글 문서는 열 수 없습니다.');
      if Flags and $110 <> 0 then
        raise EHwpFile.Create('DRM이나 인증서로 보호된 한글 문서는 열 수 없습니다.');
      Result.IsDistributed := Flags and 4 <> 0;
      Result.InfoPath := 'DocInfo';
      Result.Info := Stream('DocInfo');
      ReadInfo(Result);
      Folder := 'BodyText';
      if Result.IsDistributed then
        Folder := 'ViewText';
      Number := 0;
      while Number < 10000 do
      begin
        Path := Format('%s/Section%d', [Folder, Number]);
        if not Result.Cfb.Has(Path) then Break;
        Section := THwpSection.Create;
        SetLength(Result.Sections, Number + 1);
        Result.Sections[Number] := Section;
        Section.Path := Path;
        if Result.IsDistributed then
          Section.Raw := OpenDistributed(Result.Cfb.Read(Path), Result.IsPacked)
        else
          Section.Raw := Stream(Path);
        ReadText(Section);
        Inc(Number);
      end;
      if (Number = 0) or (Result.Sections[0].List.Count = 0) then
        raise EHwpFile.Create('한글 문서에 본문이 없습니다.');
      Result.MarkLoaded;
    except
      on E: ECompoundFile do
        raise EHwpFile.Create('한글 문서를 읽을 수 없습니다. 파일이 손상되었습니다.');
    end;
  except
    Result.Free;
    raise;
  end;
end;

{ Writing }

const
  { Instance ids of what is new are left out: Hangul gives them. }
  ShapeIds: array[THwpDrawingKind] of LongWord = (0, $24726563, $246C696E, $24656C6C, $24617263,
    $24706F6C, $24637572, $24706963, $246F6C65, $24636F6E, $24636F6C, $24746174, $246F6C65);
  { Header, footer, footnote and so on: how long the header of their text is }
  ListSizes: array[Boolean] of Integer = (34, 16);

type
  { Writes the records of one stream }
  TTextWriter = class
  private
    FDocument: THwpDocument;
    FTo: THwpBytes;
    function CanCopy(const Source: THwpSource): Boolean;
    procedure WriteParas(List: THwpList; Level: Integer);
    procedure WritePara(Para: THwpPara; Level: Integer; IsLast: Boolean);
    procedure WriteControl(Control: THwpControl; Level: Integer);
    procedure WriteCaption(Caption: THwpCaption; Level: Integer);
    procedure WriteTable(Table: THwpTable; Level: Integer);
    procedure WriteDrawing(Drawing: THwpDrawing; const Old: RawByteString; IsTop: Boolean;
      Level, Depth: Integer; InstanceId: LongWord);
    procedure WriteSection(Section: THwpSectionDef; const Old: RawByteString; Level: Integer);
    procedure WriteNamed(const Name: string; Level: Integer);
  end;

{ Puts a number over the first two bytes }
procedure SetCount(var Data: RawByteString; Count: Integer);
begin
  UniqueString(Data);
  if Length(Data) >= 2 then
  begin
    Data[1] := AnsiChar(Count and $FF);
    Data[2] := AnsiChar(Count shr 8 and $FF);
  end;
end;

{ The first bytes are new, and what is behind them stays. }
function Over_(const Data, Old: RawByteString): RawByteString;
begin
  Result := Data + Copy(Old, Length(Data) + 1, MaxInt);
end;

function TTextWriter.CanCopy(const Source: THwpSource): Boolean;
begin
  Result := Source.IsGiven and not Source.IsXml;
end;

procedure TTextWriter.WriteParas(List: THwpList; Level: Integer);
var
  I: Integer;
begin
  for I := 0 to List.Count - 1 do
    WritePara(List[I], Level, I = List.Count - 1);
end;

procedure TTextWriter.WritePara(Para: THwpPara; Level: Integer; IsLast: Boolean);
var
  Data: THwpBytes;
  Text: RawByteString;
  Units: UnicodeString;
  Mask: LongWord;
  I, Step, Place, Shift: Integer;
  Head: THwpRecords;
begin
  if CanCopy(Para.Source) and not Para.Touched then
  begin
    Text := Para.Source.Text;
    { The last one of a list says that it is. }
    if Length(Text) > 8 then
      if IsLast then
        Text[8] := AnsiChar(Ord(Text[8]) or $80)
      else
        Text[8] := AnsiChar(Ord(Text[8]) and $7F);
    Head := ParseRecords(Text);
    FTo.Records(Text, 1, Length(Text), Level - Head[0].Level);
    Exit;
  end;
  Units := Para.Text;
  Mask := 0;
  I := 0;
  while I < Length(Units) do
  begin
    Step := Para.UnitsAt(I);
    if Ord(Units[I + 1]) < 32 then
      Mask := Mask or LongWord(1) shl Ord(Units[I + 1]);
    { What HWPX says about the end of a field has no place here. Hancom writes three letters of
      the name and a 9. }
    if (Units[I + 1] = #4) and Para.Source.IsXml and (I + 8 <= Length(Units)) then
    begin
      Units[I + 3] := WideChar(Ord(Units[I + 3]) and $FF or $900);
      Units[I + 4] := #1;
      for Place := I + 5 to I + 7 do
        Units[Place] := #0;
    end;
    Inc(I, Step);
  end;
  Data.Clear;
  Data.U32((Length(Units) + 1) or Int64(Ord(IsLast)) shl 31);
  Data.U32(Mask);
  Data.U16(Para.Look);
  Data.U8(Para.Style);
  Data.U8(Para.Breaks);
  Data.U16(Max(1, Length(Para.Runs)));
  Data.U16(Length(Para.Ranges));
  if Para.LinesStale then
    Data.U16(0)
  else
    Data.U16(Length(Para.Lines));
  if Para.HeaderTail <> '' then
    Data.Raw(Para.HeaderTail)
  else
  begin
    Data.U32(0);
    Data.U16(0);
  end;
  FTo.Record_(tagParaHeader, Level, Data.Text);
  if Units <> '' then
  begin
    Units := Units + #13;
    SetString(Text, PAnsiChar(@Units[1]), Length(Units) * 2);
    FTo.Record_(tagParaText, Level + 1, Text);
  end;
  Data.Clear;
  for I := 0 to High(Para.Runs) do
  begin
    Data.U32(Para.Runs[I].Start);
    Data.U32(Para.Runs[I].Look);
  end;
  if Para.Runs = nil then
  begin
    Data.U32(0);
    Data.U32(0);
  end;
  FTo.Record_(tagParaCharShape, Level + 1, Data.Text);
  { Without its lines, Hangul breaks the text by itself when it opens the file. }
  if (Para.Lines <> nil) and not Para.LinesStale then
  begin
    Data.Clear;
    for I := 0 to High(Para.Lines) do
      with Para.Lines[I] do
      begin
        Data.U32(Start);
        Data.U32(Y);
        Data.U32(Height);
        Data.U32(TextHeight);
        Data.U32(Baseline);
        Data.U32(Spacing);
        Data.U32(X);
        Data.U32(Width);
        Data.U32(Flags);
      end;
    FTo.Record_(tagParaLines, Level + 1, Data.Text);
  end;
  if Para.Ranges <> nil then
  begin
    Data.Clear;
    for I := 0 to High(Para.Ranges) do
    begin
      Data.U32(Para.Ranges[I].Start);
      Data.U32(Para.Ranges[I].Finish);
      Data.U32(Para.Ranges[I].Tag);
    end;
    FTo.Record_(tagParaRanges, Level + 1, Data.Text);
  end;
  for I := 0 to High(Para.Controls) do
    WriteControl(Para.Controls[I], Level + 1);
  if Para.Tail <> '' then
  begin
    Shift := 0;
    Head := ParseRecords(Para.Tail);
    if Head <> nil then
      Shift := Level + 1 - Head[0].Level;
    FTo.Records(Para.Tail, 1, Length(Para.Tail), Shift);
  end;
  if Para.Marks <> nil then
    FDocument.Lose('HWPX에만 있는 표시(변경 추적 등)');
end;

procedure TTextWriter.WriteNamed(const Name: string; Level: Integer);
var
  Data: THwpBytes;
begin
  if Name = '' then Exit;
  Data.Clear;
  Data.U16($021B);
  Data.U16(1);
  Data.U16(0);
  Data.U16($4000);
  Data.U16(1);
  Data.Words(Name);
  FTo.Record_(tagControlData, Level, Data.Text);
end;

procedure TTextWriter.WriteCaption(Caption: THwpCaption; Level: Integer);
var
  Data: THwpBytes;
begin
  if Caption = nil then Exit;
  Data.Clear;
  Data.U16(Caption.List.Count);
  Data.U32(Caption.ListAttr);
  Data.U16(0);
  Data.U32(Caption.Side or Ord(Caption.FullSize) shl 2);
  Data.U32(Caption.Width);
  Data.U16(Caption.Gap);
  Data.U32(Caption.MaxWidth);
  Data.U32(0);
  Data.U32(0);
  FTo.Record_(tagList, Level, Data.Text);
  WriteParas(Caption.List, Level);
end;

function PackObject(Control: THwpObject): RawByteString;
var
  To_: THwpBytes;
  I: Integer;
begin
  To_.Clear;
  { Whether there is a caption }
  To_.U32(Control.Attr and not LongWord($20000000) or
    LongWord(Ord(Control.Caption <> nil)) shl 29);
  To_.U32(Control.OffsetY);
  To_.U32(Control.OffsetX);
  To_.U32(Control.Width);
  To_.U32(Control.Height);
  To_.U32(Control.ZOrder);
  for I := 0 to 3 do
    To_.U16(Control.Margins[I]);
  To_.U32(Control.InstanceId);
  To_.U32(Control.KeepsPage);
  To_.Words(Control.Description);
  Result := To_.Text;
end;

procedure TTextWriter.WriteTable(Table: THwpTable; Level: Integer);
var
  Data: THwpBytes;
  Counts: array of Integer;
  I, J: Integer;
  Cell: THwpCell;
begin
  WriteCaption(Table.Caption, Level);
  SetLength(Counts, Table.RowCount);
  for Cell in Table.Cells do
    if Cell.Row < Table.RowCount then
      Inc(Counts[Cell.Row]);
  Data.Clear;
  Data.U32(Table.TableAttr);
  Data.U16(Table.RowCount);
  Data.U16(Table.ColCount);
  Data.U16(Table.CellSpacing);
  for I := 0 to 3 do
    Data.U16(Table.Padding[I]);
  for I := 0 to High(Counts) do
    Data.U16(Counts[I]);
  Data.U16(Table.BorderFill);
  Data.U16(Length(Table.Zones));
  for I := 0 to High(Table.Zones) do
    with Table.Zones[I] do
    begin
      Data.U16(Row1);
      Data.U16(Col1);
      Data.U16(Row2);
      Data.U16(Col2);
      Data.U16(BorderFill);
    end;
  Data.Raw(Table.TableTail);
  FTo.Record_(tagTable, Level, Data.Text);
  for I := 0 to High(Table.Cells) do
  begin
    Cell := Table.Cells[I];
    Data.Clear;
    Data.U16(Cell.List.Count);
    Data.U32(Cell.ListAttr);
    if (Cell.Flags = 0) and (Cell.Tail = '') then
      Data.U16($400)
    else
      Data.U16(Cell.Flags);
    Data.U16(Cell.Col);
    Data.U16(Cell.Row);
    Data.U16(Cell.ColSpan);
    Data.U16(Cell.RowSpan);
    Data.U32(Cell.Width);
    Data.U32(Cell.Height);
    for J := 0 to 3 do
      Data.U16(Cell.Margins[J]);
    Data.U16(Cell.BorderFill);
    if (Cell.Tail <> '') and (NameInCell(Cell.Tail) = Cell.Name) then
      Data.Raw(Cell.Tail)
    else
    begin
      Data.U32(Cell.Width);
      if Cell.Name <> '' then
      begin
        Data.U32($01021BFF);
        Data.U32(0);
        Data.U16($0140);
        Data.U8(0);
        Data.Words(Cell.Name);
        Data.U32(0);
        Data.U32(0);
      end
      else
      begin
        Data.U32(0);
        Data.U32(0);
        Data.U8(0);
      end;
    end;
    FTo.Record_(tagList, Level, Data.Text);
    WriteParas(Cell.List, Level);
  end;
end;

{ The record that all shapes have. Old is the one from the file, or empty. }
function PackShape(Drawing: THwpDrawing; const Old: RawByteString; IsTop: Boolean;
  Depth: Integer; InstanceId: LongWord): RawByteString;
var
  To_: THwpBytes;
  From: THwpCursor;
  Before: THwpDrawing;
  Id: LongWord;
  I: Integer;
  ScaleX, ScaleY: Double;

  procedure Put(const Values: array of Double);
  var
    J: Integer;
  begin
    for J := 0 to High(Values) do
      To_.F64(Values[J]);
  end;

begin
  To_.Clear;
  Id := ShapeIds[Drawing.Kind];
  if Old <> '' then
    Id := THwpCursor.Over(Old).U32;
  To_.U32(Id);
  if IsTop then
    To_.U32(Id);
  To_.U32(Drawing.X);
  To_.U32(Drawing.Y);
  To_.U16(Depth);
  To_.U16(1);
  To_.U32(Drawing.OwnWidth);
  To_.U32(Drawing.OwnHeight);
  To_.U32(Drawing.Width);
  To_.U32(Drawing.Height);
  To_.U32(Drawing.Flip);
  To_.U16(Drawing.Angle);
  To_.U32(Drawing.CenterX);
  To_.U32(Drawing.CenterY);
  { It is moved, turned and scaled. A group says that once more for what is in it. }
  To_.U16(Depth + 1);
  Put([1, 0, Drawing.Matrix[2], 0, 1, Drawing.Matrix[5]]);
  ScaleX := 1;
  ScaleY := 1;
  if (Drawing.OwnWidth > 0) and (Drawing.Width > 0) then
    ScaleX := Drawing.Width / Drawing.OwnWidth;
  if (Drawing.OwnHeight > 0) and (Drawing.Height > 0) then
    ScaleY := Drawing.Height / Drawing.OwnHeight;
  Put([ScaleX, 0, 0, 0, ScaleY, 0]);
  Put([Drawing.Matrix[0] / ScaleX, Drawing.Matrix[1] / ScaleY, 0,
    Drawing.Matrix[3] / ScaleX, Drawing.Matrix[4] / ScaleY, 0]);
  for I := 1 to Depth * 2 do
    Put([1, 0, 0, 0, 1, 0]);
  if Drawing.Kind = hdGroup then
  begin
    To_.U16(Length(Drawing.Items));
    for I := 0 to High(Drawing.Items) do
      To_.U32(ShapeIds[Drawing.Items[I].Kind]);
    To_.U32(InstanceId);
    Exit(To_.Text);
  end;
  To_.U32(Drawing.LineColor);
  To_.U32(Drawing.LineWidth);
  To_.U32(Drawing.LineAttr);
  To_.U8(0);
  WriteFill(To_, Drawing.Fill);
  To_.U32(Drawing.ShadowKind);
  To_.U32(Drawing.ShadowColor);
  To_.U32(Drawing.ShadowX);
  To_.U32(Drawing.ShadowY);
  Result := To_.Text;
  From := THwpCursor.Over(Old);
  if Old <> '' then
  begin
    Before := THwpDrawing.Create(hdUnknown);
    try
      ReadShapeRecord(From, Before);
    finally
      Before.Free;
    end;
  end;
  if From.Left > 0 then
    Exit(Result + From.Rest);
  To_.U32(InstanceId and $3FFFFFFF);
  To_.U16(0);
  Result := To_.Text;
end;

{ The record that only this kind of shape has }
function PackKind(Drawing: THwpDrawing; const Old: RawByteString; InstanceId: LongWord;
  out Tag: Integer): RawByteString;
var
  To_: THwpBytes;
  I: Integer;

  procedure Points(First, Count: Integer);
  var
    J: Integer;
  begin
    for J := First to First + Count - 1 do
      if J < Length(Drawing.Points) then
      begin
        To_.U32(Drawing.Points[J].X);
        To_.U32(Drawing.Points[J].Y);
      end
      else
      begin
        To_.U32(0);
        To_.U32(0);
      end;
  end;

begin
  To_.Clear;
  Tag := 0;
  case Drawing.Kind of
    hdLine, hdConnector:
      begin
        Tag := tagLine;
        if Drawing.Points = nil then Exit('');
        Points(0, 1);
        Points(High(Drawing.Points), 1);
        if Drawing.Kind = hdConnector then
        begin
          for I := 1 to 5 do
            To_.U32(0);
          To_.U32(Length(Drawing.Points));
          for I := 0 to High(Drawing.Points) do
          begin
            Points(I, 1);
            To_.U16(IfThen((I = 0) or (I = High(Drawing.Points)), 3, 2));
          end;
        end;
        To_.U32(0);
      end;
    hdRect:
      begin
        Tag := tagRect;
        To_.U8(Drawing.Round);
        Points(0, 4);
      end;
    hdEllipse:
      begin
        Tag := tagEllipse;
        if Drawing.Round > 0 then
          To_.U32(2 or (Drawing.Round - 1) shl 2)
        else
          To_.U32(0);
        Points(0, 7);
      end;
    hdArc:
      begin
        Tag := tagArc;
        To_.U8(Drawing.Round);
        Points(0, 3);
      end;
    hdPolygon, hdCurve:
      begin
        Tag := IfThen(Drawing.Kind = hdPolygon, tagPolygon, tagCurve);
        To_.U32(Length(Drawing.Points));
        Points(0, Length(Drawing.Points));
        if Drawing.Kind = hdCurve then
          for I := 0 to High(Drawing.Points) - 1 do
            if I < Length(Drawing.Segments) then
              To_.U8(Drawing.Segments[I])
            else
              To_.U8(0);
        To_.U32(0);
      end;
    hdPicture:
      begin
        Tag := tagPicture;
        To_.U32(Drawing.LineColor);
        To_.U32(Drawing.LineWidth);
        To_.U32(Drawing.LineAttr);
        { The published format has all X first, but Hangul writes the corners one by one. }
        for I := 0 to 3 do
          if I < Length(Drawing.Points) then
          begin
            To_.U32(Drawing.Points[I].X);
            To_.U32(Drawing.Points[I].Y);
          end
          else
          begin
            To_.U32(IfThen(I in [1, 2], Drawing.OwnWidth, 0));
            To_.U32(IfThen(I in [2, 3], Drawing.OwnHeight, 0));
          end;
        To_.U32(Drawing.CropLeft);
        To_.U32(Drawing.CropTop);
        To_.U32(Drawing.CropRight);
        To_.U32(Drawing.CropBottom);
        if Length(Old) >= 68 then
          To_.Raw(Copy(Old, 61, 8))
        else
        begin
          To_.U32(0);
          To_.U32(0);
        end;
        To_.U8(Drawing.PictureContrast);
        To_.U8(Drawing.PictureBright);
        To_.U8(Drawing.PictureEffect);
        To_.U16(Drawing.Picture);
        if Length(Old) > 73 then
          Exit(Over_(To_.Text, Old));
        To_.U8(0);
        To_.U32(InstanceId and $3FFFFFFF);
        To_.U32(0);
        To_.U32(Drawing.PictureWidth);
        To_.U32(Drawing.PictureHeight);
        To_.U8(Drawing.Transparency * 255 div 100);
      end;
  end;
  Result := To_.Text;
end;

procedure TTextWriter.WriteDrawing(Drawing: THwpDrawing; const Old: RawByteString;
  IsTop: Boolean; Level, Depth: Integer; InstanceId: LongWord);
var
  Items: THwpRecords;
  I, Next, Child, Tag, Shift: Integer;
  Data: THwpBytes;
  Text: RawByteString;
  HasText: Boolean;

  function Raw(Index: Integer): RawByteString;
  begin
    Result := Copy(Old, Items[Index].DataStart, Items[Index].Size);
  end;

  procedure WriteText(const Head: RawByteString);
  var
    J: Integer;
    Attr: LongWord;
  begin
    HasText := True;
    if Drawing.Text = nil then Exit;
    Attr := 0;
    if Length(Head) >= 8 then
      Attr := THwpCursor.Over(Copy(Head, 5, 4)).U32;
    Data.Clear;
    Data.U32(Drawing.Text.Count);
    Data.U32(Attr and not LongWord($60) or LongWord(Drawing.TextAlign) shl 5);
    for J := 0 to 3 do
      Data.U16(Drawing.TextMargins[J]);
    if Head <> '' then
      Data.Raw(Copy(Head, 17, MaxInt))
    else
    begin
      Data.U32(Drawing.Width);
      for J := 1 to 13 do
        Data.U8(0);
    end;
    FTo.Record_(tagList, Level + 1, Data.Text);
    WriteParas(Drawing.Text, Level + 1);
  end;

begin
  Items := ParseRecords(Old);
  HasText := False;
  if Items = nil then
  begin
    if ShapeIds[Drawing.Kind] = 0 then Exit;
    FTo.Record_(tagShape, Level, PackShape(Drawing, '', IsTop, Depth, InstanceId));
    if Drawing.Text <> nil then
      WriteText('');
    for I := 0 to High(Drawing.Items) do
      WriteDrawing(Drawing.Items[I], '', False, Level + 1, Depth + 1, 0);
    if Drawing.Kind in [hdOle, hdChart, hdText] then
      FDocument.Lose('OLE 개체, 차트, 글맵시');
    Text := PackKind(Drawing, '', InstanceId, Tag);
    if Tag > 0 then
      FTo.Record_(Tag, Level + 1, Text);
    Exit;
  end;
  Shift := Level - Items[0].Level;
  if Drawing.Changed then
    FTo.Record_(tagShape, Level, PackShape(Drawing, Raw(0), IsTop, Depth, InstanceId))
  else
    FTo.Record_(tagShape, Level, Raw(0));
  Child := 0;
  I := 1;
  while I <= High(Items) do
  begin
    Next := RecordsEnd(Items, I);
    Tag := Items[I].Tag;
    if (Tag <> tagList) and not HasText and (Drawing.Text <> nil) and (Tag <> tagShape) and
      (Tag <> tagControlData) then
      WriteText('');
    if Tag = tagList then
    begin
      while (Next <= High(Items)) and
        ((Items[Next].Level > Items[I].Level) or (Items[Next].Tag = tagParaHeader)) do
        Inc(Next);
      WriteText(Raw(I));
    end
    else if (Tag = tagShape) and (Child < Length(Drawing.Items)) then
    begin
      WriteDrawing(Drawing.Items[Child], Copy(Old, Items[I].Start, Items[Next - 1].Finish -
        Items[I].Start), False, Level + 1, Depth + 1, 0);
      Inc(Child);
    end
    else if Drawing.Changed and (Tag in [tagLine..tagCurve, tagPicture]) and
      (Drawing.Kind <> hdConnector) then
    begin
      Text := PackKind(Drawing, Raw(I), InstanceId, Tag);
      FTo.Record_(Tag, Level + 1, Text);
    end
    else
      FTo.Records(Old, Items[I].Start, Items[Next - 1].Finish - Items[I].Start, Shift);
    I := Next;
  end;
end;

function PackNoteLook(const Look: THwpNoteLook): RawByteString;
var
  To_: THwpBytes;
begin
  To_.Clear;
  To_.U32(Look.Attr);
  To_.U16(Ord(Look.UserSign));
  To_.U16(Ord(Look.Prefix));
  To_.U16(Ord(Look.Suffix));
  To_.U16(Look.Start);
  To_.U32(Look.LineLength);
  To_.U16(Look.LineAbove);
  To_.U16(Look.LineBelow);
  To_.U16(Look.Between);
  To_.U8(Look.LineKind);
  To_.U8(Look.LineWidth);
  To_.U32(Look.LineColor);
  Result := To_.Text;
end;

function PackPage(const Page: THwpPageDef): RawByteString;
var
  To_: THwpBytes;
begin
  To_.Clear;
  To_.U32(Page.Width);
  To_.U32(Page.Height);
  To_.U32(Page.Left);
  To_.U32(Page.Right);
  To_.U32(Page.Top);
  To_.U32(Page.Bottom);
  To_.U32(Page.Header);
  To_.U32(Page.Footer);
  To_.U32(Page.Gutter);
  To_.U32(Page.Attr);
  Result := To_.Text;
end;

function PackPageBorder(const Border: THwpPageBorder): RawByteString;
var
  To_: THwpBytes;
  I: Integer;
begin
  To_.Clear;
  To_.U32(Border.Attr);
  for I := 0 to 3 do
    To_.U16(Border.Offsets[I]);
  To_.U16(Border.BorderFill);
  Result := To_.Text;
end;

procedure TTextWriter.WriteSection(Section: THwpSectionDef; const Old: RawByteString;
  Level: Integer);
var
  Items: THwpRecords;
  Data: THwpBytes;
  Text: RawByteString;
  I, J, Next, Notes, Borders, Masters: Integer;
  Flags: LongWord;

  procedure WriteMaster(Master: THwpMaster; const Head: RawByteString);
  begin
    if Head <> '' then
      Text := Head
    else
    begin
      Data.Clear;
      Data.U16(0);
      Data.U32(0);
      Data.U16(0);
      Data.U32(Master.Width);
      Data.U32(Master.Height);
      Data.U16(0);
      if Master.Extra then
        Data.U16(3)
      else
        Data.U16(0);
      Data.U16(0);
      Data.U32(Ord(Master.Extra and Master.Overlaps));
      Data.U32(0);
      Data.U32(0);
      Text := Data.Text;
    end;
    SetCount(Text, Master.List.Count);
    FTo.Record_(tagList, Level + 1, Text);
    WriteParas(Master.List, Level + 1);
  end;

begin
  Items := ParseRecords(Old);
  Flags := Section.Flags;
  if Items = nil then
  begin
    Flags := Flags and $1FFFFFFF;
    for I := 0 to High(Section.Masters) do
      if not Section.Masters[I].Extra then
        Flags := Flags or LongWord($20000000) shl Section.Masters[I].Pages;
  end;
  Data.Clear;
  Data.U32(idSection);
  Data.U32(Flags);
  Data.U16(Section.ColumnGap);
  Data.U16(Section.LineGrid);
  Data.U16(Section.LetterGrid);
  Data.U32(Section.TabStop);
  Data.U16(Section.Outline);
  Data.U16(Section.FirstPage);
  Data.U16(Section.FirstPicture);
  Data.U16(Section.FirstTable);
  Data.U16(Section.FirstEquation);
  if Items <> nil then
    FTo.Record_(tagControl, Level, Over_(Data.Text, Copy(Old, Items[0].DataStart, Items[0].Size)))
  else
  begin
    { The language, and more that is always 0 }
    for I := 28 to 46 do
      Data.U8(0);
    FTo.Record_(tagControl, Level, Data.Text);
    FTo.Record_(tagPageDef, Level + 1, PackPage(Section.Page));
    FTo.Record_(tagNoteLook, Level + 1, PackNoteLook(Section.Footnotes));
    FTo.Record_(tagNoteLook, Level + 1, PackNoteLook(Section.Endnotes));
    for I := 0 to 2 do
      FTo.Record_(tagPageBorder, Level + 1, PackPageBorder(Section.Borders[I]));
    for J := 0 to 2 do
      for I := 0 to High(Section.Masters) do
        if (Section.Masters[I].Pages = J) and not Section.Masters[I].Extra then
          WriteMaster(Section.Masters[I], '');
    for I := 0 to High(Section.Masters) do
      if Section.Masters[I].Extra then
        FDocument.Lose('마지막 쪽과 특정 쪽의 바탕쪽');
    Exit;
  end;
  Notes := 0;
  Borders := 0;
  Masters := 0;
  I := 1;
  while I <= High(Items) do
  begin
    Next := RecordsEnd(Items, I);
    Text := Copy(Old, Items[I].DataStart, Items[I].Size);
    if (Items[I].Tag = tagPageDef) then
      FTo.Record_(tagPageDef, Level + 1, Over_(PackPage(Section.Page), Text))
    else if (Items[I].Tag = tagNoteLook) and (Notes < 2) then
    begin
      if Notes = 0 then
        FTo.Record_(tagNoteLook, Level + 1, Over_(PackNoteLook(Section.Footnotes), Text))
      else
        FTo.Record_(tagNoteLook, Level + 1, Over_(PackNoteLook(Section.Endnotes), Text));
      Inc(Notes);
    end
    else if (Items[I].Tag = tagPageBorder) and (Borders < 3) then
    begin
      FTo.Record_(tagPageBorder, Level + 1, Over_(PackPageBorder(Section.Borders[Borders]),
        Text));
      Inc(Borders);
    end
    else if (Items[I].Tag = tagList) and (Masters < Length(Section.Masters)) then
    begin
      while (Next <= High(Items)) and ((Items[Next].Tag <> tagList) or
        (Items[Next].Level > Items[I].Level)) do
        Inc(Next);
      WriteMaster(Section.Masters[Masters], Text);
      Inc(Masters);
    end
    else
      FTo.Records(Old, Items[I].Start, Items[Next - 1].Finish - Items[I].Start,
        Level - Items[0].Level);
    I := Next;
  end;
end;

procedure TTextWriter.WriteControl(Control: THwpControl; Level: Integer);
var
  Old, Head, Text: RawByteString;
  Items: THwpRecords;
  Data: THwpBytes;
  I, Next, First: Integer;
  Equation: THwpEquation;

  { What Hangul keeps beside of a control }
  procedure WriteOthers(Tags: array of Integer);
  var
    J, K: Integer;
    IsOne: Boolean;
  begin
    J := 1;
    while J <= High(Items) do
    begin
      IsOne := False;
      for K := 0 to High(Tags) do
        IsOne := IsOne or (Items[J].Tag = Tags[K]) and (Items[J].Level = Items[0].Level + 1);
      if IsOne then
        FTo.Records(Old, Items[J].Start, Items[J].Finish - Items[J].Start,
          Level - Items[0].Level);
      Inc(J);
    end;
  end;

  procedure WriteHead(const More: RawByteString);
  begin
    Data.Clear;
    Data.U32(Control.Id);
    Data.Raw(More);
    FTo.Record_(tagControl, Level, Data.Text);
  end;

begin
  Old := '';
  if CanCopy(Control.Source) then
    Old := Control.Source.Text;
  Items := ParseRecords(Old);
  if (Items <> nil) and not Control.Touched then
  begin
    FTo.Records(Old, 1, Length(Old), Level - Items[0].Level);
    Exit;
  end;
  if Control is THwpSectionDef then
  begin
    WriteSection(THwpSectionDef(Control), Old, Level);
    Exit;
  end;
  if Control is THwpObject then
  begin
    Head := PackObject(THwpObject(Control));
    if Items <> nil then
    begin
      { What is behind the description, if there is more }
      Text := Copy(Old, Items[0].DataStart + 4, Items[0].Size - 4);
      if Length(Text) >= Length(Head) then
        Head := Over_(Head, Text);
    end;
    WriteHead(Head);
    WriteOthers([tagControlData]);
    if Control is THwpTable then
      WriteTable(THwpTable(Control), Level + 1)
    else if Control is THwpShape then
    begin
      WriteCaption(THwpShape(Control).Caption, Level + 1);
      Text := '';
      for I := 1 to High(Items) do
        if (Items[I].Tag = tagShape) and (Items[I].Level = Items[0].Level + 1) then
        begin
          Text := Copy(Old, Items[I].Start, MaxInt);
          Break;
        end;
      if THwpShape(Control).Drawing <> nil then
        WriteDrawing(THwpShape(Control).Drawing, Text, True, Level + 1, 0,
          THwpShape(Control).InstanceId);
    end
    else if Control is THwpEquation then
    begin
      Equation := THwpEquation(Control);
      WriteCaption(Equation.Caption, Level + 1);
      Data.Clear;
      Data.U32(0);
      Data.Words(Equation.Script);
      Data.U32(Equation.FontSize);
      Data.U32(Equation.Color);
      Data.U16(Equation.Baseline);
      Data.U16(0);
      Data.Words(Equation.Version);
      Data.Words(Equation.Font);
      FTo.Record_(tagEquation, Level + 1, Data.Text);
    end
    else if Items <> nil then
      WriteOthers([tagForm])
    else if Control is THwpForm then
      FDocument.Lose('양식 개체(단추, 확인란 등)');
    Exit;
  end;
  if (Control.Id = idBookmark) and (Items = nil) then
  begin
    WriteHead('');
    WriteNamed(THwpCursor.Over(Control.Data).Words, Level + 1);
    Exit;
  end;
  if Control is THwpText then
  begin
    WriteHead(Control.Data);
    WriteOthers([tagControlData]);
    Text := THwpText(Control).ListData;
    Next := ListSizes[THwpText(Control).IsNote];
    if (Length(Text) < Next) and (Items = nil) then
    begin
      First := Length(Text);
      SetLength(Text, Next);
      for I := First + 1 to Next do
        Text[I] := #0;
      { The size of the text of a note is not told. }
      if THwpText(Control).IsNote then
        for I := 9 to 16 do
          Text[I] := #0;
    end;
    SetCount(Text, THwpText(Control).List.Count);
    FTo.Record_(tagList, Level + 1, Text);
    WriteParas(THwpText(Control).List, Level + 1);
    Exit;
  end;
  WriteHead(Control.Data);
  if Items <> nil then
  begin
    if Length(Items) > 1 then
      FTo.Records(Old, Items[1].Start, Length(Old) + 1 - Items[1].Start,
        Level - Items[0].Level);
  end
  else if Control is THwpField then
    WriteNamed(THwpField(Control).Name, Level + 1);
end;

{ DocInfo with what is new in the document. Old holds what is there, and Known tells how many of
  each of its things the document has. The others come behind them. }
function PackInfo(Document: THwpDocument; const Old: RawByteString;
  const Known: THwpCounts): RawByteString;
var
  Items: THwpRecords;
  To_, Counts: THwpBytes;
  I, J, K, Tag, First: Integer;
  Text: RawByteString;
  IsNew: Boolean;
  Script: THwpScript;

  procedure Olds(ATag, From, Count: Integer);
  var
    Each: Integer;
  begin
    for Each := 0 to High(Items) do
      if Items[Each].Tag = ATag then
      begin
        if (From <= 0) and (Count > 0) then
        begin
          To_.Raw(Copy(Old, Items[Each].Start, Items[Each].Finish - Items[Each].Start));
          Dec(Count);
        end;
        Dec(From);
      end;
  end;

  procedure Add(const Data: RawByteString);
  begin
    To_.Record_(Tag, 1, Data);
  end;

begin
  Items := ParseRecords(Old);
  To_.Clear;
  IsNew := False;
  for I := 0 to High(Items) do
    case Items[I].Tag of
      tagDocumentProperties:
        begin
          Text := Copy(Old, Items[I].DataStart, Items[I].Size);
          Counts.Clear;
          Counts.U16(Length(Document.Sections));
          for J := 0 to 5 do
            Counts.U16(Document.Starts[J]);
          To_.Record_(tagDocumentProperties, Items[I].Level, Over_(Counts.Text, Text));
        end;
      tagIdMappings:
        begin
          Text := Copy(Old, Items[I].DataStart, Items[I].Size);
          Counts.Clear;
          Counts.U32(Length(Document.Binaries));
          for Script := Low(Script) to High(Script) do
            Counts.U32(Length(Document.Fonts[Script]));
          Counts.U32(Length(Document.BorderFills));
          Counts.U32(Length(Document.Looks));
          Counts.U32(Length(Document.TabDefs));
          Counts.U32(Length(Document.Numberings));
          Counts.U32(Length(Document.Bullets));
          Counts.U32(Length(Document.ParaLooks));
          Counts.U32(Length(Document.Styles));
          To_.Record_(tagIdMappings, Items[I].Level, Over_(Counts.Text, Text));
          Tag := tagBinData;
          Olds(Tag, 0, Known.Binaries);
          for J := Known.Binaries to High(Document.Binaries) do
            Add(PackBinary(Document.Binaries[J]));
          Tag := tagFaceName;
          First := 0;
          for Script := Low(Script) to High(Script) do
          begin
            Olds(Tag, First, Known.Fonts[Script]);
            Inc(First, Known.Fonts[Script]);
            for J := Known.Fonts[Script] to High(Document.Fonts[Script]) do
              Add(PackFont(Document.Fonts[Script][J]));
          end;
          Tag := tagBorderFill;
          Olds(Tag, 0, Known.BorderFills);
          for J := Known.BorderFills to High(Document.BorderFills) do
            Add(PackBorderFill(Document.BorderFills[J]));
          Tag := tagCharShape;
          Olds(Tag, 0, Known.Looks);
          for J := Known.Looks to High(Document.Looks) do
            Add(PackLook(Document.Looks[J]));
          Tag := tagTabDef;
          Olds(Tag, 0, Known.TabDefs);
          for J := Known.TabDefs to High(Document.TabDefs) do
            Add(PackTabs(Document.TabDefs[J]));
          Tag := tagNumbering;
          Olds(Tag, 0, Known.Numberings);
          for J := Known.Numberings to High(Document.Numberings) do
            Add(PackNumbering(Document.Numberings[J]));
          Tag := tagBullet;
          Olds(Tag, 0, Known.Bullets);
          for J := Known.Bullets to High(Document.Bullets) do
            Add(PackBullet(Document.Bullets[J]));
          Tag := tagParaShape;
          Olds(Tag, 0, Known.ParaLooks);
          for J := Known.ParaLooks to High(Document.ParaLooks) do
            Add(PackParaLook(Document.ParaLooks[J]));
          Tag := tagStyle;
          Olds(Tag, 0, Known.Styles);
          for J := Known.Styles to High(Document.Styles) do
            Add(PackStyle(Document.Styles[J]));
          IsNew := True;
        end;
    else
      K := Items[I].Tag;
      if not (IsNew and (K >= tagBinData) and (K <= tagStyle)) then
        To_.Raw(Copy(Old, Items[I].Start, Items[I].Finish - Items[I].Start));
    end;
  Result := To_.Text;
end;

{ The first thousand letters, which file managers show }
function PreviewOf(Document: THwpDocument): TBytes;
var
  Text: UnicodeString;
  I: Integer;
begin
  Text := '';
  with Document.Sections[0].List do
    for I := 0 to Count - 1 do
    begin
      if Length(Text) > 1000 then Break;
      Text := Text + UTF8Decode(Items[I].PlainText) + #13#10;
    end;
  Text := Copy(Text, 1, 1000);
  SetLength(Result, Length(Text) * 2);
  if Text <> '' then
    Move(Text[1], Result[0], Length(Result));
end;

function WriteHwp(Document: THwpDocument): TBytes;
var
  Base: THwpDocument;
  File_: TCompoundFile;
  Writer: TTextWriter;
  Section: THwpSection;
  I: Integer;
  Data: TBytes;
  Known: THwpCounts;
  Text: RawByteString;
  Name: string;

  procedure Put(const Path: string; const Raw: RawByteString);
  begin
    if Base.IsPacked then
      File_.Write(Path, PackStream(Raw))
    else
      File_.Write(Path, RawToBytes(Raw));
  end;

begin
  Document.Losses.Clear;
  if Document.IsDistributed then
    raise EHwpFile.Create('배포용 한글 문서는 고쳐서 저장할 수 없습니다.');
  Base := Document;
  if Document.IsXml then
    Base := ReadHwp(BlankHwp);
  File_ := nil;
  Writer := TTextWriter.Create;
  try
    Writer.FDocument := Document;
    File_ := TCompoundFile.Create(Base.Cfb.Save);
    if Document.IsXml then
      Known := Default(THwpCounts)
    else
      Known := Document.Loaded;
    if Document.IsXml or Document.HasNew then
      Put('DocInfo', PackInfo(Document, Base.Info, Known));
    for I := 0 to High(Document.Sections) do
    begin
      Section := Document.Sections[I];
      if not Document.IsXml and (Section.List.Version = 0) then Continue;
      Writer.FTo.Clear;
      if not Document.IsXml then
        Writer.FTo.Raw(Copy(Section.Raw, 1, Section.TextStart - 1));
      Writer.WriteParas(Section.List, 0);
      Text := Writer.FTo.Text;
      if not Document.IsXml then
        Text := Text + Copy(Section.Raw, Section.TextFinish, MaxInt);
      Put(Format('BodyText/Section%d', [I]), Text);
    end;
    for I := Known.Binaries to High(Document.Binaries) do
      if Document.Binaries[I].Kind <> 0 then
      begin
        Data := Document.PictureBytes(I + 1);
        if Data = nil then Continue;
        if Base.IsPacked then
          Data := PackStream(BytesToRaw(Data));
        File_.Write(BinaryPath(Document.Binaries[I]), Data);
      end;
    if Document.IsXml or Document.Touched then
    begin
      File_.Write('PrvText', PreviewOf(Document));
      { A document with marked changes has its text once more, with what was deleted. That is the
        text of before now, so it goes, and so does the word about it in the header. }
      for Name in File_.Names('ViewText') do
        File_.Remove('ViewText/' + Name);
      if Base.IsTracked and File_.Has('ViewText') then
        File_.Remove('ViewText');
      if Base.IsTracked then
      begin
        Text := Base.Header;
        Text[38] := AnsiChar(Ord(Text[38]) and not $40);
        File_.Write('FileHeader', RawToBytes(Text));
        Document.Lose('변경 내용 추적 표시');
      end;
    end;
    if Document.IsXml then
      File_.Remove('PrvImage');
    Result := File_.Save;
  finally
    Writer.Free;
    File_.Free;
    if Base <> Document then
      Base.Free;
  end;
end;

end.
