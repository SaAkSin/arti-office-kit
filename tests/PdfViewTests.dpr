{ Tests of the pages of the PDF editor, without a screen: selecting, marks, notes, text, pictures,
  forms, searching, the list with small pages and files. Build with VCL_HEADLESS defined; see
  run.sh. With a folder as the parameter, what is drawn is written there as pictures, and with
  files behind it these are gone through too. }
program PdfViewTests;

{$mode delphi}{$H+}

uses
  {$ifdef UNIX} cwstring, {$endif}
  Classes, SysUtils, Types, Math, System.UITypes, Vcl.Backend, Vcl.Backend.Headless, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Clipbrd, Vcl.VectorGraphics, Office.Pdf.Objects,
  Office.Pdf.Raster, Office.Pdf.Text, Office.Pdf.Document, Office.Pdf.Notes, Office.Pdf.Edit,
  Office.Pdf.Convert, Office.PdfView;

type
  TEvents = class
    Changes, Rects: Integer;
    Page: Integer;
    Rect: TPdfRect;
    Link, Refusal: string;
    Field: TPdfField;
    Note: TPdfNote;
    procedure Changed(Sender: TObject);
    procedure Linked(Sender: TObject; const Address: string);
    procedure Refused(Sender: TObject; const Text: string);
    procedure RectDrawn(Sender: TObject; APage: Integer; const R: TPdfRect);
    procedure FieldClicked(Sender: TObject; const It: TPdfField; Widget, X, Y: Integer);
    procedure NoteOpened(Sender: TObject; const It: TPdfNote);
  end;

var
  Checks, Failures: Integer;
  Form: TForm;
  View: TPdfView;
  Thumbs: TPdfThumbs;
  Events: TEvents;
  OutFolder: string;

procedure TEvents.Changed(Sender: TObject);
begin
  Inc(Changes);
end;

procedure TEvents.Linked(Sender: TObject; const Address: string);
begin
  Link := Address;
end;

procedure TEvents.Refused(Sender: TObject; const Text: string);
begin
  Refusal := Text;
end;

procedure TEvents.RectDrawn(Sender: TObject; APage: Integer; const R: TPdfRect);
begin
  Inc(Rects);
  Page := APage;
  Rect := R;
end;

procedure TEvents.FieldClicked(Sender: TObject; const It: TPdfField; Widget, X, Y: Integer);
begin
  Field := It;
end;

procedure TEvents.NoteOpened(Sender: TObject; const It: TPdfNote);
begin
  Note := It;
end;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Checks);
  if Condition then Exit;
  Inc(Failures);
  if Failures < 40 then
    WriteLn('FAILED ', What);
end;

procedure CheckText(const Expected, Actual, What: string);
begin
  Check(Expected = Actual, Format('%s: expected "%s", got "%s"', [What, Expected, Actual]));
end;

function Widget: THeadlessWidget;
begin
  Result := View.Widget as THeadlessWidget;
end;

procedure Press(Key: Word; Shift: TShiftState = []);
begin
  Widget.Host.KeyDown(Key, Shift);
end;

procedure Enter(const Text: string);
begin
  Widget.Host.TextInput(Text);
end;

{ From one place of a page to another }
procedure Drag(Page: Integer; X1, Y1, X2, Y2: Double; Shift: TShiftState = []);
var
  P, Q: TPoint;
begin
  Widget.Host.MouseDown(mbRight, [ssRight], 5000, 5000);
  Widget.Host.MouseUp(mbRight, [], 5000, 5000);
  P := View.PointAt(Page, X1, Y1);
  Q := View.PointAt(Page, X2, Y2);
  Widget.Host.MouseDown(mbLeft, [ssLeft] + Shift, P.X, P.Y);
  if (P.X <> Q.X) or (P.Y <> Q.Y) then
  begin
    Widget.Host.MouseMove([ssLeft] + Shift, (P.X + Q.X) div 2, (P.Y + Q.Y) div 2);
    Widget.Host.MouseMove([ssLeft] + Shift, Q.X, Q.Y);
  end;
  Widget.Host.MouseUp(mbLeft, Shift, Q.X, Q.Y);
end;

procedure Click(Page: Integer; X, Y: Double);
begin
  Drag(Page, X, Y, X, Y);
end;

procedure DoubleClick(Page: Integer; X, Y: Double);
var
  P: TPoint;
begin
  Click(Page, X, Y);
  P := View.PointAt(Page, X, Y);
  Widget.Host.MouseDown(mbLeft, [ssLeft], P.X, P.Y);
  Widget.Host.MouseUp(mbLeft, [], P.X, P.Y);
end;

function Drawn: string;
var
  Canvas: TSvgCanvas;
begin
  Canvas := TSvgCanvas.Create(View.Width, View.Height);
  try
    View.Draw(Canvas, nil, View.Width, View.Height);
    Result := Canvas.Content;
  finally
    Canvas.Free;
  end;
end;

procedure Keep(const Name: string);
var
  List: TStringList;
begin
  if OutFolder = '' then Exit;
  List := TStringList.Create;
  try
    View.PaintVisible;
    List.Text := Drawn;
    List.SaveToFile(OutFolder + '/' + Name + '.svg');
  finally
    List.Free;
  end;
end;

function PageText(Page: Integer): string;
var
  Text: TPdfPageText;
begin
  Text := TPdfPageText.Create(View.Document.Store, View.Document[Page]);
  try
    Result := Text.TextOf(0, High(Text.Letters));
  finally
    Text.Free;
  end;
end;

function Notes(Page: Integer): TPdfNotes;
begin
  Result := ReadNotes(View.Document, Page);
end;

{ Three pages with some text }
procedure Open;
var
  I: Integer;
  Look: TPdfTextLook;
begin
  View.NewDocument;
  View.ReadOnly := False;
  Look := TextLook('Helvetica', 14, RgbaBytes(0, 0, 0, 255));
  View.BeginStep('시험');
  View.Document.InsertBlank(1, 595, 842);
  View.Document.InsertBlank(2, 595, 842);
  for I := 0 to 2 do
  begin
    InsertText(View.Document, I, 72, 770, 400, Format('Page number %d', [I + 1]), Look);
    InsertText(View.Document, I, 72, 720, 400, '한글 문장과 apple 하나, apple 둘', Look);
  end;
  View.EndStep;
  View.Document.Saved;
  View.Scale := 1;
  View.ScrollY := 0;
  View.SetFocus;
  Clipboard.AsText := '';
  Events.Refusal := '';
end;

procedure TestReading;
var
  Middle: Integer;
begin
  Open;
  Check(View.PageCount = 3, 'three pages');
  Check(not View.Document.Modified, 'as it was saved');
  Press(Ord('A'), [ssMeta]);
  Press(Ord('C'), [ssMeta]);
  Check(Pos('Page number 3', Clipboard.AsText) > 0, 'all of the text');
  Check(Pos('한글 문장과 apple', Clipboard.AsText) > 0, 'Korean too');
  DoubleClick(0, 76, 760);
  CheckText('Page', View.SelectedText, 'two clicks take a word');
  Drag(0, 70, 760, 300, 760);
  CheckText('Page number 1', View.SelectedText, 'a line');
  Keep('selection');
  Press(vkEscape);
  Check(not View.HasSelection, 'nothing');
  Check(View.CurrentPage = 0, 'the first page');
  Press(vkEnd);
  Check(View.CurrentPage = 2, 'the last one');
  View.CurrentPage := 1;
  Check(View.CurrentPage = 1, 'and the one between');
  Middle := View.PointAt(1, 100, 500).Y;
  View.Scale := 1.5;
  Check(View.CurrentPage = 1, 'also when it is larger');
  View.Scale := 1;
  Check(Abs(View.PointAt(1, 100, 500).Y - Middle) < 4, 'where it was');
  View.ZoomToPage;
  Check(View.Scale < 1.1, 'a whole page');
  View.ZoomToWidth;
  Check(View.Scale > 1.05, 'as wide as there is room');
end;

procedure TestFinding;
begin
  Open;
  Check(View.FindNext('APPLE', False, False, False), 'found');
  CheckText('apple', View.SelectedText, 'and selected');
  Check(View.FindNext('apple', False, False, False), 'the second one');
  Check(View.FindNext('apple', False, False, False), 'the third one');
  Check(View.CurrentPage = 1, 'is on the next page');
  Check(View.FindNext('apple', True, False, False), 'and back');
  Check(View.CurrentPage = 0, 'to the first page');
  Check(not View.FindNext('APPLE', False, True, False), 'not with these letters');
  Check(View.FindNext('number 3', False, False, False), 'on the last page');
  Keep('found');
  Check(View.ReplaceSelected('number 33'), 'replaced');
  Check(Pos('number 33', PageText(2)) > 0, 'in the page');
  Check(View.ReplaceAll('apple', '사과', False, False) = 6, 'all of them');
  Check(Pos('사과 하나, 사과 둘', PageText(1)) > 0, 'in all pages');
  View.Undo;
  Check(Pos('apple 하나, apple 둘', PageText(1)) > 0, 'taken back in one step');
  View.ShowFinds('', False, False);
end;

procedure TestMarks;
var
  Note: TPdfNote;
begin
  Open;
  Drag(0, 70, 760, 300, 760);
  View.Mark(pmHighlight);
  Check(Length(Notes(0)) = 1, 'marked');
  CheckText('Highlight', Notes(0)[0].Kind, 'with a marker');
  Check(View.Tool = ptSelect, 'nothing more is marked');
  { First the tool, and then the text }
  View.Mark(pmUnderline);
  Check(View.Tool = ptUnderline, 'the tool is taken');
  Drag(0, 70, 710, 300, 710);
  Check(Length(Notes(0)) = 2, 'and used');
  Press(vkEscape);
  Check(View.Tool = ptSelect, 'and put down');
  View.Tool := ptBox;
  Drag(0, 100, 600, 200, 500);
  Check(Length(Notes(0)) = 3, 'a box');
  Check(View.SelectedNote(Note) and (Note.Kind = 'Square'), 'that is selected');
  Drag(0, 150, 550, 170, 540);
  Check(View.SelectedNote(Note) and (Abs(Note.Rect.X1 - 120) < 3) and (Abs(Note.Rect.Y2 - 590) < 3),
    'pulled');
  Drag(0, Note.Rect.X2, Note.Rect.Y1, Note.Rect.X2 + 40, Note.Rect.Y1 - 20);
  Check(View.SelectedNote(Note) and (Abs(Note.Rect.Width - 140) < 4) and (Abs(Note.Rect.Height -
    120) < 4), 'and made larger');
  Keep('marks');
  Press(vkDelete);
  Check(Length(Notes(0)) = 2, 'deleted');
  View.Undo;
  Check(Length(Notes(0)) = 3, 'and there again');
  View.Tool := ptArrow;
  Drag(0, 300, 600, 400, 550);
  View.Tool := ptEllipse;
  Drag(0, 300, 500, 400, 450);
  View.Tool := ptInk;
  Drag(0, 100, 400, 200, 420);
  Check(Length(Notes(0)) = 6, 'an arrow, an ellipse and a line of a pen');
  View.Tool := ptErase;
  Click(0, 150, 410);
  Check(Length(Notes(0)) = 5, 'the last one is wiped away');
  View.Tool := ptNote;
  Click(0, 400, 700);
  Check((Events.Rects = 1) and (Abs(Events.Rect.X1 - 400) < 2), 'a place for a note');
  View.BeginStep('메모');
  AddNote(View.Document, Events.Page, Events.Rect.X1, Events.Rect.Y2, '적은 말', View.Color);
  View.EndStep;
  View.Tool := ptSelect;
  DoubleClick(0, 410, 690);
  CheckText('적은 말', Events.Note.Text, 'a note is opened');
  Keep('notes');
  View.ReadOnly := True;
  View.Tool := ptBox;
  Check((View.Tool = ptSelect) and (Events.Refusal <> ''), 'only to be read');
  View.ReadOnly := False;
end;

procedure TestText;
var
  Note: TPdfNote;
begin
  Open;
  View.Tool := ptTextBox;
  Drag(0, 100, 600, 300, 550);
  Check(View.IsEditing and View.EditMemo.Visible, 'a place to write');
  View.EditMemo.Text := '새 글상자';
  View.CommitEdit;
  Check(View.SelectedNote(Note) and (Note.Kind = 'FreeText') and (Note.Text = '새 글상자'),
    'a box with text');
  DoubleClick(0, 150, 580);
  Check(View.IsEditing, 'and again');
  CheckText('새 글상자', View.EditMemo.Text, 'with its text');
  View.EditMemo.Text := '고친 글';
  View.CommitEdit;
  CheckText('고친 글', Notes(0)[0].Text, 'changed');
  View.Tool := ptEditText;
  Click(0, 100, 760);
  Check(View.IsEditing, 'the text of the page');
  CheckText('Page number 1', View.EditMemo.Text, 'as it is there');
  View.EditMemo.Text := '첫째 쪽 number one';
  View.CommitEdit;
  Check(Pos('첫째 쪽 number one', PageText(0)) > 0, 'other text');
  Check(Pos('Page number', PageText(0)) = 0, 'in place of the old one');
  Click(0, 100, 710);
  View.EditMemo.Text := '버릴 것';
  View.CancelEdit;
  Check(Pos('버릴', PageText(0)) = 0, 'thrown away');
  View.Tool := ptInsertText;
  Click(0, 100, 300);
  View.EditMemo.Text := '끼운 글';
  View.CommitEdit;
  Check(Pos('끼운 글', PageText(0)) > 0, 'new text');
  View.Tool := ptSelect;
  Keep('text');
  Drag(0, 95, 295, 200, 295);
  View.RedactSelection;
  Check(View.RedactionCount = 1, 'to be painted over');
  View.Tool := ptRedact;
  Drag(0, 60, 730, 300, 700);
  Check(View.RedactionCount = 2, 'and a rectangle');
  Keep('redact');
  View.ApplyRedactions;
  Check((Pos('끼운 글', PageText(0)) = 0) and (Pos('apple', PageText(0)) = 0), 'gone');
  Check(Pos('첫째 쪽', PageText(0)) > 0, 'and nothing else');
end;

procedure TestForms;
var
  Fields: TPdfFields;
begin
  Open;
  View.PlaceField(fkText, []);
  Drag(0, 100, 600, 300, 580);
  View.PlaceField(fkCheck, []);
  Click(0, 100, 540);
  View.PlaceField(fkCombo, ['하나', '둘']);
  Drag(0, 100, 500, 300, 480);
  View.PlaceField(fkText, []);
  Drag(0, 100, 440, 300, 420);
  Fields := ReadFields(View.Document);
  Check(Length(Fields) = 4, 'four fields');
  View.Tool := ptSelect;
  Click(0, 200, 590);
  Check(View.IsEditing, 'to be filled in');
  View.EditMemo.Text := '홍길동';
  View.GoToField(1);
  Check(View.IsEditing, 'on to the next one');
  View.EditMemo.Text := '서울';
  View.CommitEdit;
  Click(0, 107, 533);
  Click(0, 200, 490);
  Check(Length(Events.Field.Options) = 2, 'a list to choose from');
  View.BeginStep('양식 채우기');
  SetField(View.Document, Events.Field, '둘');
  View.EndStep;
  Fields := ReadFields(View.Document);
  CheckText('홍길동', Fields[0].Value, 'the first one');
  CheckText(Fields[1].Widgets[0].OnState, Fields[1].Value, 'ticked');
  CheckText('둘', Fields[2].Value, 'chosen');
  CheckText('서울', Fields[3].Value, 'the last one');
  Keep('form');
  Click(0, 107, 533);
  CheckText('Off', ReadFields(View.Document)[1].Value, 'not ticked any more');
  View.Tool := ptCheck;
  Click(0, 400, 400);
  Check(Length(Notes(0)) = 1, 'a sign on paper');
end;

procedure TestPictures;
var
  Pixels: TRgbaArray;
  I, W, H, Num: Integer;
  Picture: TPdfPlaced;
  Strokes: array[0..0] of TPdfPoints;
begin
  Open;
  SetLength(Pixels, 200);
  for I := 0 to 199 do
    Pixels[I] := RgbaBytes(I, 100, 255 - I, 255);
  View.BeginStep('그림');
  Num := AddPictureObject(View.Document.Pdf, PngOf(Pixels, 20, 10, False), W, H);
  InsertPicture(View.Document, 0, PdfRect(100, 400, 300, 500), Num);
  View.EndStep;
  Check((W = 20) and (H = 10), 'its size');
  View.Tool := ptPicture;
  Click(0, 200, 450);
  Check(View.SelectedPicture(Picture), 'a picture');
  Drag(0, 200, 450, 250, 420);
  Check(View.SelectedPicture(Picture) and (Abs(Picture.Left - 150) < 3) and
    (Abs(Picture.Bottom - 370) < 3), 'pulled');
  Drag(0, Picture.Right, Picture.Bottom, Picture.Right - 100, Picture.Bottom + 50);
  Check(View.SelectedPicture(Picture) and (Abs(Picture.Right - Picture.Left - 100) < 4) and
    (Abs(Picture.Top - Picture.Bottom - 50) < 4), 'half as large');
  Keep('picture');
  Press(vkDelete);
  Check(not View.SelectedPicture(Picture), 'deleted');
  SetLength(Strokes[0], 3);
  Strokes[0][1].X := 0.5;
  Strokes[0][1].Y := 1;
  Strokes[0][2].X := 1;
  View.SetSign(Strokes, 2);
  Click(0, 300, 300);
  Check(Length(Notes(0)) = 1, 'signed');
  Check(View.Tool = ptSelect, 'once');
end;

procedure TestLinks;
var
  Place: TPdfPlace;
begin
  Open;
  View.BeginStep('링크');
  AddLink(View.Document, 0, PdfRect(100, 600, 200, 620), 'https://a.b/c', -1);
  AddLink(View.Document, 0, PdfRect(100, 500, 200, 520), '', 2);
  AddLink(View.Document, 0, PdfRect(100, 400, 200, 420), 'file:///etc/passwd', -1);
  View.EndStep;
  Events.Link := '';
  Click(0, 150, 610);
  CheckText('https://a.b/c', Events.Link, 'an address');
  Events.Link := '';
  Click(0, 150, 410);
  CheckText('', Events.Link, 'but no file');
  Click(0, 150, 510);
  Check(View.CurrentPage = 2, 'another page');
  Place := Default(TPdfPlace);
  Place.Page := 1;
  Place.Y := 400;
  Place.HasTop := True;
  View.GoTo_(Place);
  Check((View.CurrentPage = 1) and (View.PointAt(1, 0, 400).Y < 40), 'a place on a page');
end;

procedure ThumbDrag(FromPage, ToY: Integer);
var
  Host: THeadlessWidget;
begin
  Host := Thumbs.Widget as THeadlessWidget;
  Host.Host.MouseDown(mbLeft, [ssLeft], 80, FromPage * 188 + 60);
  Host.Host.MouseMove([ssLeft], 80, FromPage * 188 + 80);
  Host.Host.MouseMove([ssLeft], 80, ToY);
  Host.Host.MouseUp(mbLeft, [], 80, ToY);
end;

procedure TestThumbs;
var
  Host: THeadlessWidget;
  Canvas: TSvgCanvas;
  List: TStringList;
begin
  Open;
  Thumbs.ShowView(View);
  Host := Thumbs.Widget as THeadlessWidget;
  Host.Host.MouseDown(mbLeft, [ssLeft], 80, 188 + 60);
  Host.Host.MouseUp(mbLeft, [], 80, 188 + 60);
  Check(View.CurrentPage = 1, 'the page that was clicked');
  Check((Length(Thumbs.Selected) = 1) and (Thumbs.Selected[0] = 1), 'is chosen');
  Host.Host.MouseDown(mbLeft, [ssLeft, ssShift], 80, 2 * 188 + 60);
  Host.Host.MouseUp(mbLeft, [ssShift], 80, 2 * 188 + 60);
  Check(Length(Thumbs.Selected) = 2, 'and the next one too');
  Thumbs.Select(0);
  ThumbDrag(0, 3 * 188 - 5);
  Check((Pos('number 2', PageText(0)) > 0) and (Pos('number 1', PageText(2)) > 0), 'moved');
  Check((Length(Thumbs.Selected) = 1) and (Thumbs.Selected[0] = 2), 'still chosen');
  View.Undo;
  Check(Pos('number 1', PageText(0)) > 0, 'taken back');
  View.PaintVisible;
  Check(Thumbs.Missing < 0, 'all of them are painted');
  if OutFolder <> '' then
  begin
    Canvas := TSvgCanvas.Create(Thumbs.Width, Thumbs.Height);
    List := TStringList.Create;
    Thumbs.Draw(Canvas, nil, Thumbs.Width, Thumbs.Height);
    List.Text := Canvas.Content;
    List.SaveToFile(OutFolder + '/thumbs.svg');
    List.Free;
    Canvas.Free;
  end;
  Thumbs.ShowView(nil);
end;

procedure TestFiles;
var
  Name: string;
  IsRefused: Boolean;
begin
  Open;
  Name := GetTempDir + 'ieum-pdf-view.pdf';
  View.Mark(pmHighlight);
  Drag(0, 70, 760, 300, 760);
  Check(View.Document.Modified, 'changed');
  View.SaveToFile(Name);
  Check(not View.Document.Modified, 'saved');
  View.NewDocument;
  View.LoadFromFile(Name);
  Check((View.PageCount = 3) and (Length(Notes(0)) = 1), 'and read again');
  View.BeginStep('암호');
  View.Document.SetPasswords('열기', '');
  View.EndStep;
  View.SaveToFile(Name);
  IsRefused := False;
  try
    View.LoadFromFile(Name);
  except
    on EPdfPassword do IsRefused := True;
  end;
  Check(IsRefused, 'it asks for the password');
  View.LoadFromFile(Name, '열기');
  Check(Pos('Page number 1', PageText(0)) > 0, 'and opens with it');
  DeleteFile(Name);
end;

procedure TestFile(const Name: string);
var
  I: Integer;
  Time: QWord;
begin
  try
    View.LoadFromFile(Name);
  except
    { Some are broken on purpose, or need a password. }
    on E: EPdfPassword do Exit;
    on E: EPdfFile do Exit;
  end;
  Time := GetTickCount64;
  View.Scale := 1;
  View.CurrentPage := View.PageCount div 2;
  View.PaintVisible;
  Keep(ChangeFileExt(ExtractFileName(Name), ''));
  for I := 1 to 6 do
    Drag(View.CurrentPage, Random(500), Random(700), Random(500), Random(700));
  View.SelectedText;
  WriteLn(ExtractFileName(Name), ': ', View.PageCount, ' pages, ', GetTickCount64 - Time, ' ms');
  Check(True, Name);
end;

var
  I: Integer;
begin
  OutFolder := ParamStr(1);
  Form := TForm.CreateNew(nil);
  Events := TEvents.Create;
  try
    Form.SetBounds(0, 0, 1100, 1200);
    View := TPdfView.Create(Form);
    View.Parent := Form;
    View.SetBounds(0, 0, 900, 1200);
    View.OnChange := Events.Changed;
    View.OnLink := Events.Linked;
    View.OnRefuse := Events.Refused;
    View.OnRect := Events.RectDrawn;
    View.OnField := Events.FieldClicked;
    View.OnNote := Events.NoteOpened;
    Thumbs := TPdfThumbs.Create(Form);
    Thumbs.Parent := Form;
    Thumbs.SetBounds(900, 0, 180, 700);
    Form.Show;
    TestReading;
    TestFinding;
    TestMarks;
    TestText;
    TestForms;
    TestPictures;
    TestLinks;
    TestThumbs;
    TestFiles;
    for I := 2 to ParamCount do
      TestFile(ParamStr(I));
    Check(Events.Changes > 0, 'the events');
  finally
    Form.Free;
    Events.Free;
  end;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
