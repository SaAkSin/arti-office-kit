{ Shows PDF pages in the print dialog of the system }
unit Office.PdfPrint;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Office.PdfView;

procedure PrintView(View: TPdfView; const Title: string);
{ Prints a file that no tab shows }
procedure PrintPdfFile(const FileName, Title: string);

implementation

uses
  Math, Vcl.Printers;

procedure PrintView(View: TPdfView; const Title: string);
var
  I: Integer;
  Size, W, H: Double;
begin
  Printer.Title := Title;
  Printer.ShowDialog := True;
  View.Document.PageSize(0, W, H);
  if W > H then
    Printer.Orientation := poLandscape
  else
    Printer.Orientation := poPortrait;
  Printer.BeginDoc;
  try
    for I := 0 to View.PageCount - 1 do
    begin
      if I > 0 then
        Printer.NewPage;
      View.Document.PageSize(I, W, H);
      { As large as it is, in the middle of the paper. A larger page is made to fit. }
      Size := Printer.PixelsPerInch / 72;
      if (W * Size > Printer.PageWidth * 1.08) or (H * Size > Printer.PageHeight * 1.08) then
        Size := Min(Printer.PageWidth / W, Printer.PageHeight / H);
      View.PrintPage(Printer.Canvas, I, (Printer.PageWidth - W * Size) / 2,
        (Printer.PageHeight - H * Size) / 2, W * Size, H * Size);
    end;
    Printer.EndDoc;
  except
    if Printer.Printing then
      Printer.Abort;
    raise;
  end;
end;

procedure PrintPdfFile(const FileName, Title: string);
var
  View: TPdfView;
begin
  View := TPdfView.Create(nil);
  try
    View.LoadFromFile(FileName);
    PrintView(View, Title);
  finally
    View.Free;
  end;
end;

end.
