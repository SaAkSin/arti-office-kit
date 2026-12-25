program SheetApp;

{ A spreadsheet program out of one component on a form. It holds the engine and the editor for
  workbooks, and nothing of the other formats. }
uses
  Vcl.Forms,
  Office.Prompt,
  MainUnit in 'MainUnit.pas' {SheetForm};

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.Title := 'Sheet App';
  UseKoreanDialogs;
  Application.CreateForm(TSheetForm, SheetForm);
  Application.Run;
end.
