{ The field where the size of a new table is shown }
unit Office.TablePicker;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Vcl.Graphics, Vcl.Controls, Vcl.VectorGraphics, Office.Ui;

type
  TTableSizeEvent = procedure(Sender: TObject; Rows, Cols: Integer) of object;

  { Little cells. The mouse shows on them how large the new table is. }
  TTablePicker = class(TOfficeSurface)
  private
    { Up to which cell the mouse is, or -1 }
    FRow, FCol: Integer;
    FOnMore: TNotifyEvent;
    FOnPick: TTableSizeEvent;
    procedure CellClick(Sender: TObject);
    procedure DrawCell(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure MoreClick(Sender: TObject);
  protected
    procedure Arrange; override;
    procedure DrawBack(ACanvas: TVectorCanvas); override;
  public
    constructor Create(AOwner: TComponent); override;
    procedure Open(X, Y: Integer);
    property OnMore: TNotifyEvent read FOnMore write FOnMore;
    property OnPick: TTableSizeEvent read FOnPick write FOnPick;
  end;

{ Two numbers, such as "3, 4" }
function AskSize(const Title: string; var First, Second: Integer; MostRows,
  MostCols: Integer): Boolean;

implementation

uses
  Math, System.UITypes, Vcl.Dialogs, Office.Prompt;

const
  PickerRows = 8;
  PickerCols = 10;
  PickerCell = 20;

{ TTablePicker }

constructor TTablePicker.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  Visible := False;
end;

procedure TTablePicker.Open(X, Y: Integer);
begin
  if Visible then
  begin
    Visible := False;
    Exit;
  end;
  SetBounds(EnsureRange(X, 4, Max(4, Parent.ClientWidth - 230)), Y, 24 + PickerCols * PickerCell,
    68 + PickerRows * PickerCell);
  Renew;
  Visible := True;
  BringToFront;
end;

procedure TTablePicker.Arrange;
var
  Row, Col: Integer;
  Part: TUiPart;
begin
  for Row := 0 to PickerRows - 1 do
    for Col := 0 to PickerCols - 1 do
    begin
      Part := AddPart(upCustom, 12 + Col * PickerCell, 32 + Row * PickerCell, PickerCell,
        PickerCell);
      Part.Tag := Row * PickerCols + Col;
      Part.Data := Format('%dx%d', [Row + 1, Col + 1]);
      Part.OnClick := CellClick;
      Part.OnDraw := DrawCell;
    end;
  Part := AddPart(upQuick, 8, Height - 30, Width - 16, 24, '행과 열의 수 적기...');
  Part.OnClick := MoreClick;
end;

procedure TTablePicker.DrawBack(ACanvas: TVectorCanvas);
var
  I: Integer;
  Text: string;
begin
  FRow := -1;
  FCol := -1;
  for I := 0 to PartCount - 1 do
    if Parts[I].IsHot and (Parts[I].Data <> '') then
    begin
      FRow := Parts[I].Tag div PickerCols;
      FCol := Parts[I].Tag mod PickerCols;
    end;
  Text := '표 삽입';
  if FRow >= 0 then
    Text := Format('표 %d행 %d열', [FRow + 1, FCol + 1]);
  DrawBox(ACanvas, 0, 0, Width, Height, 0, UiSurface, UiBorderStrong);
  DrawLabel(ACanvas, 12, 18, Text, 12, UiSecondary);
end;

procedure TTablePicker.DrawCell(ACanvas: TVectorCanvas; Part: TUiPart);
begin
  if (Part.Tag div PickerCols <= FRow) and (Part.Tag mod PickerCols <= FCol) then
    DrawBox(ACanvas, Part.X + 1, Part.Y + 1, PickerCell - 3, PickerCell - 3, 2, UiAccentSoft,
      UiAccent)
  else
    DrawBox(ACanvas, Part.X + 1, Part.Y + 1, PickerCell - 3, PickerCell - 3, 2, UiSurface,
      UiBorderStrong);
end;

procedure TTablePicker.CellClick(Sender: TObject);
begin
  Visible := False;
  if Assigned(FOnPick) then
    FOnPick(Self, TUiPart(Sender).Tag div PickerCols + 1, TUiPart(Sender).Tag mod PickerCols + 1);
end;

procedure TTablePicker.MoreClick(Sender: TObject);
begin
  Visible := False;
  if Assigned(FOnMore) then
    FOnMore(Self);
end;

function AskSize(const Title: string; var First, Second: Integer; MostRows,
  MostCols: Integer): Boolean;
var
  Text: string;
  At: Integer;
begin
  Text := Format('%d, %d', [First, Second]);
  Result := AskText(Title, '행의 수와 열의 수를 쉼표로 나누어 적습니다', '', Text);
  if not Result then Exit;
  At := Pos(',', Text);
  Result := TryStrToInt(Trim(Copy(Text, 1, At - 1)), First) and
    TryStrToInt(Trim(Copy(Text, At + 1, MaxInt)), Second) and (First >= 1) and (Second >= 1) and
    (First <= MostRows) and (Second <= MostCols);
  if not Result then
    MessageDlg(Format('행은 1부터 %d, 열은 1부터 %d 사이로 적어 주세요.', [MostRows, MostCols]),
      mtInformation, [mbOK], 0);
end;

end.
