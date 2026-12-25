{ Puts the editors on the palette. Only the IDE uses this unit, programs do not. }
unit Office.EditorsReg;

{$mode delphi}{$H+}

interface

procedure Register;

implementation

{$R Office.EditorsReg.dcr}

uses
  Classes, Office.TextEditor, Office.MindMapEditor, Office.MarkdownEditor, Office.DiagramEditor,
  Office.BoardEditor, Office.ImageEditor, Office.HtmlEditor, Office.SheetEditor,
  Office.WordEditor, Office.HwpEditor, Office.PdfEditor, Office.EpubEditor, Office.SlideEditor,
  Office.Desk, Office.Tabs, Office.Home, Office.Assistant;

procedure Register;
begin
  RegisterComponents('Arti Office Editors', [TOfficeWord, TOfficeSheet, TOfficeSlides, TOfficeHwp,
    TOfficePdf, TOfficeEpub, TOfficeMindMap, TOfficeMarkdown, TOfficeDiagram, TOfficeBoard,
    TOfficeHtml, TOfficeImage, TOfficeText, TOfficeDesk, TOfficeTabs, TOfficeHome,
    TOfficeAssistant]);
end;

end.
