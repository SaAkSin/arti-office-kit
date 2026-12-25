unit MainUnit;

interface

uses
  Classes, Vcl.Controls, Vcl.Forms, Vcl.ExtCtrls, Office.Editor, Office.SheetEditor;

type
  TSheetForm = class(TForm)
    Sheet: TOfficeSheet;
    procedure FormCloseQuery(Sender: TObject; var CanClose: Boolean);
  end;

var
  SheetForm: TSheetForm;

implementation

{$R *.dfm}

{ Asks when there is something that is not saved }
procedure TSheetForm.FormCloseQuery(Sender: TObject; var CanClose: Boolean);
begin
  CanClose := Sheet.MayCloseAll;
end;

end.
