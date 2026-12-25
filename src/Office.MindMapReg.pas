{ Puts the components of this package on the palette. Only the IDE uses this unit,
  programs do not. }
unit Office.MindMapReg;

{$mode delphi}{$H+}

interface

procedure Register;

implementation

{$R Office.MindMapReg.dcr}

uses
  Classes, Office.DiagramView, Office.MarkdownView, Office.MindMapView, Office.SheetView,
  Office.SlideView, Office.WordView, Office.HwpView, Office.PdfView,
  Office.EpubView, Office.BoardView, Office.ImageView, Office.HtmlView;

procedure Register;
begin
  RegisterComponents('Arti Office', [TMindMapView, TOfficeMarkdownView, TOfficeDiagramView, TSheetView,
    TWordView, TSlideView, TSlideStrip, THwpView, TPdfView, TPdfThumbs, TEpubView,
    TBoardView, TImageView, THtmlView]);
end;

end.
