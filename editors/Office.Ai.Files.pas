{ What a model gets to read of a file that the user attaches to a question. Files are only read.
  One in which the user has hidden something from models is refused as a whole, as it is not sure
  that every place would be found. }
unit Office.Ai.Files;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Math, Vcl.Controls, Office.Json, Office.Ai.Types, Office.Ai.Editor,
  Office.Ai.Texts, Office.Ai.Words, Office.Ai.Hwps, Office.Ai.Sheets, Office.Ai.Slides,
  Office.Ai.Markdown, Office.Ai.Htmls, Office.Ai.Epubs, Office.Ai.Pdfs, Office.Ai.Boards,
  Office.Ai.Diagrams, Office.Ai.Images, Office.WordView, Office.HwpView, Office.SheetView,
  Office.SlideView, Office.MarkdownView, Office.HtmlView, Office.EpubView, Office.PdfView,
  Office.BoardView, Office.DiagramView, Office.MindMapView, Office.ImageView, Office.Image.Session,
  Office.Image.Bitmap, Office.Xmind.Outline, Office.Sheet.Types, Office.Pdf.Objects, Office.Editor,
  Office.Desk;

const
  { Bytes of one file, and of all of a question }
  MaxAttachedText = 120000;
  MaxAttachedTexts = 240000;
  MaxAttachments = 8;
  MaxAttachedFile = 100 * 1024 * 1024;

type
  { For the user }
  EAttachment = class(Exception);

  TAiAttachment = record
    Name, Text: string;
    { Of a picture. Base64 is '' for other files. }
    Image: TAiImage;
    { Only the beginning fits. }
    IsCut: Boolean;
  end;

function ReadAttachment(const FileName: string): TAiAttachment;
{ The user has marked something in the document that no model may read. Also when that cannot be
  told }
function HasHidden(Page: TDocumentPage): Boolean;

implementation

type
  { Reading all paragraphs is not for others. }
  TTextReader = class(TAiTextSkill);

function TextOfFile(const FileName: string): string;
var
  Stream: TStringStream;
begin
  Stream := TStringStream.Create('');
  try
    Stream.LoadFromFile(FileName);
    Result := Stream.DataString;
  finally
    Stream.Free;
  end;
  if Copy(Result, 1, 3) = #$EF#$BB#$BF then
    Delete(Result, 1, 3);
end;

function ReadParas(Skill: TAiTextSkill): string;
var
  I: Integer;
  Note, Text: string;
begin
  Result := '';
  for I := 0 to TTextReader(Skill).ParaCount - 1 do
  begin
    Text := TTextReader(Skill).ParaText(I);
    if Trim(Text) = '' then
      Continue;
    Note := TTextReader(Skill).ParaNote(I);
    if Note <> '' then
      Text := '[' + Note + '] ' + Text;
    Result := Result + Text + #10;
    if Length(Result) > MaxAttachedText then
      Exit;
  end;
end;

{ Another program has marked places of a page that are to be taken out. }
function HasRedactions(View: TPdfView): Boolean;
var
  I, J: Integer;
  Notes: TPdfObj;
begin
  Result := True;
  if View.RedactionCount > 0 then
    Exit;
  for I := 0 to View.Document.PageCount - 1 do
  begin
    Notes := View.Document[I].Get('Annots');
    for J := 0 to Notes.Count - 1 do
      if Notes[J].Get('Subtype').IsName('Redact') then
        Exit;
  end;
  Result := False;
end;

function IsHidden(Page: TDocumentPage): Boolean;
begin
  Result := False;
  if Page.Word <> nil then
    Result := HasHiddenParts(Page.Word.Document.Package)
  else if Page.Slides <> nil then
    Result := HasHiddenParts(Page.Slides.Document.Package)
  else if Page.Sheet <> nil then
    Result := HasHiddenCells(Page.Sheet.Document)
  else if Page.Hwp <> nil then
    Result := HasHiddenMemos(Page.Hwp.Document)
  else if Page.Html <> nil then
    Result := HasHiddenHtml(Page.Html.Text)
  else if Page.Pdf <> nil then
    Result := HasRedactions(Page.Pdf);
end;

function HasHidden(Page: TDocumentPage): Boolean;
begin
  try
    Result := IsHidden(Page);
  except
    on Exception do
      Result := True;
  end;
end;

procedure RefuseHidden(Value: Boolean);
begin
  if Value then
    raise EAttachment.Create('가리기 표시가 있는 파일이라 AI에 보내지 않습니다.');
end;

function ReadWord(const FileName: string): string;
var
  View: TWordView;
  Skill: TWordSkill;
begin
  View := TWordView.Create(nil);
  try
    View.LoadFromFile(FileName);
    RefuseHidden(HasHiddenParts(View.Document.Package));
    Skill := TWordSkill.Create(View);
    try
      Result := ReadParas(Skill);
    finally
      Skill.Free;
    end;
  finally
    View.Free;
  end;
end;

function ReadHwp(const FileName: string): string;
var
  View: THwpView;
  Skill: THwpSkill;
begin
  View := THwpView.Create(nil);
  try
    View.LoadFromFile(FileName);
    RefuseHidden(HasHiddenMemos(View.Document));
    Skill := THwpSkill.Create(View);
    try
      Result := ReadParas(Skill);
    finally
      Skill.Free;
    end;
  finally
    View.Free;
  end;
end;

function ReadSheet(const FileName: string): string;
var
  View: TSheetView;
  I: Integer;
begin
  Result := '';
  View := TSheetView.Create(nil);
  try
    View.LoadFromFile(FileName);
    RefuseHidden(HasHiddenCells(View.Document));
    for I := 0 to View.Document.SheetCount - 1 do
      if Length(Result) <= MaxAttachedText then
        Result := Result + 'Sheet "' + View.Document[I].State.Name + '"'#10 +
          CellsAsText(View.Document, I, View.Document[I].UsedArea, False,
          MaxAttachedText - Length(Result) + 1) + #10;
  finally
    View.Free;
  end;
end;

function ReadSlides(const FileName: string): string;
var
  View: TSlideView;
  I: Integer;
begin
  Result := '';
  View := TSlideView.Create(nil);
  try
    View.LoadFromFile(FileName);
    RefuseHidden(HasHiddenParts(View.Document.Package));
    for I := 0 to View.Document.SlideCount - 1 do
      if Length(Result) <= MaxAttachedText then
        Result := Result + SlideAsText(View.Document, I) + #10;
  finally
    View.Free;
  end;
end;

function ReadPdf(const FileName: string): string;
var
  View: TPdfView;
  I: Integer;
begin
  Result := '';
  View := TPdfView.Create(nil);
  try
    View.LoadFromFile(FileName);
    RefuseHidden(HasRedactions(View));
    for I := 0 to View.Document.PageCount - 1 do
      if Length(Result) <= MaxAttachedText then
        Result := Result + Format('Page %d'#10, [I + 1]) + PageAsText(View.Document, I) + #10#10;
  finally
    View.Free;
  end;
end;

function ReadEpub(const FileName: string): string;
var
  View: TEpubView;
  I, J: Integer;
begin
  Result := '';
  View := TEpubView.Create(nil);
  try
    View.LoadFromFile(FileName);
    for I := 0 to View.Book.ChapterCount - 1 do
      for J := 0 to High(View.Book.Tree(I).Blocks) do
        if Length(Result) <= MaxAttachedText then
          Result := Result + View.Book.Tree(I).Notation(J) + #10;
  finally
    View.Free;
  end;
end;

function ReadBoard(const FileName: string): string;
var
  View: TBoardView;
begin
  View := TBoardView.Create(nil);
  try
    View.LoadFromFile(FileName);
    Result := BoardTable(View.Session.Doc, '');
  finally
    View.Free;
  end;
end;

function ReadDiagram(const FileName: string): string;
var
  View: TOfficeDiagramView;
  I: Integer;
begin
  Result := '';
  View := TOfficeDiagramView.Create(nil);
  try
    View.LoadFromFile(FileName);
    for I := 0 to View.Document.PageCount - 1 do
      Result := Result + DiagramTable(View.Document, I, False) + #10;
  finally
    View.Free;
  end;
end;

function ReadMap(const FileName: string): string;
var
  View: TMindMapView;
  I: Integer;
begin
  Result := '';
  View := TMindMapView.Create(nil);
  try
    View.LoadFromFile(FileName);
    for I := 0 to View.Document.SheetCount - 1 do
      Result := Result + SheetToOutline(View.Document[I], PlainOutline) + #10;
  finally
    View.Free;
  end;
end;

function ReadPicture(const FileName: string): TAiImage;
var
  Session: TImageSession;
  Data: TBytesStream;
  Scale: TFloatPoint;
begin
  Data := TBytesStream.Create;
  try
    Data.LoadFromFile(FileName);
    Session := TImageSession.Open(Copy(Data.Bytes, 0, Data.Size));
    try
      Result := PictureForModel(Session.Composite, Scale);
    finally
      Session.Free;
    end;
  finally
    Data.Free;
  end;
end;

function SizeOfFile(const FileName: string): Int64;
var
  Info: TSearchRec;
begin
  Result := -1;
  if FindFirst(FileName, faAnyFile, Info) = 0 then
  begin
    Result := Info.Size;
    FindClose(Info);
  end;
end;

function ReadAttachment(const FileName: string): TAiAttachment;
var
  Kind: string;
begin
  Result := Default(TAiAttachment);
  Result.Name := ExtractFileName(FileName);
  if not CanOpen(FileName) then
    raise EAttachment.Create('첨부할 수 없는 파일 형식입니다.');
  if SizeOfFile(FileName) < 0 then
    raise EAttachment.Create('파일을 찾을 수 없습니다.');
  if SizeOfFile(FileName) > MaxAttachedFile then
    raise EAttachment.Create('첨부하기에 너무 큰 파일입니다(100MB까지).');
  try
    Kind := KindOfFile(FileName);
    if Kind = 'mindmap' then
      Result.Text := ReadMap(FileName)
    else if Kind = 'diagram' then
      Result.Text := ReadDiagram(FileName)
    else if Kind = 'board' then
      Result.Text := ReadBoard(FileName)
    else if Kind = 'image' then
      Result.Image := ReadPicture(FileName)
    else if Kind = 'sheet' then
      Result.Text := ReadSheet(FileName)
    else if Kind = 'word' then
      Result.Text := ReadWord(FileName)
    else if Kind = 'slide' then
      Result.Text := ReadSlides(FileName)
    else if Kind = 'hwp' then
      Result.Text := ReadHwp(FileName)
    else if Kind = 'pdf' then
      Result.Text := ReadPdf(FileName)
    else if Kind = 'epub' then
      Result.Text := ReadEpub(FileName)
    else if Kind = 'markdown' then
      Result.Text := ShownMarkdown(TextOfFile(FileName))
    else if Kind = 'html' then
    begin
      Result.Text := TextOfFile(FileName);
      RefuseHidden(HasHiddenHtml(Result.Text));
      Result.Text := ShownHtml(Result.Text);
    end
    else
    begin
      Result.Text := TextOfFile(FileName);
      if Pos(#0, Result.Text) > 0 then
        raise EAttachment.Create('글자로 된 파일이 아닙니다.');
    end;
  except
    on E: EAttachment do
      raise;
    { The hidden places of the file are not sure. }
    on E: EAiTool do
      RefuseHidden(True);
    on E: Exception do
      raise EAttachment.Create(OpenProblem(E));
  end;
  if (Result.Image.Base64 = '') and (Trim(Result.Text) = '') then
    raise EAttachment.Create('파일에서 읽을 글을 찾지 못했습니다.');
  Result.IsCut := Length(Result.Text) > MaxAttachedText;
  Result.Text := CutText(Result.Text, MaxAttachedText);
end;

end.
