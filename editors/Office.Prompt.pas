{ Small dialogs that ask for one line of text, for several ones, or for a few values at once }
unit Office.Prompt;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Vcl.Controls, Vcl.Forms, Vcl.StdCtrls, Vcl.Menus, Office.Ui;

type
  TPromptForm = class(TForm)
  private
    FHint: string;
    FEdit: TEdit;
    FMemo: TMemo;
    FSurface: TOfficeSurface;
    procedure ButtonClick(Sender: TObject);
    procedure FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
  public
    constructor CreatePrompt(const ATitle, AHint, APlaceholder, Text: string);
    { For several lines. The form is as large as they need. }
    constructor CreateLines(const ATitle, AHint, Text: string);
    property Edit: TEdit read FEdit;
    property Memo: TMemo read FMemo;
    property Surface: TOfficeSurface read FSurface;
  end;

  { Several values, one below the other }
  TValuesForm = class(TForm)
  private type
    TValue = record
      Kind, Caption: string;
      Names: TStringArray;
      Edit: TEdit;
      Choice: Integer;
    end;
  private
    FHint: string;
    FPicking: Integer;
    FPopup: TPopupMenu;
    FSurface: TOfficeSurface;
    FValues: array of TValue;
    procedure ButtonClick(Sender: TObject);
    procedure CheckClick(Sender: TObject);
    procedure FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure ListClick(Sender: TObject);
    procedure ListPick(Sender: TObject);
    function GetValue(Index: Integer): string;
    procedure SetValue(Index: Integer; const Text: string);
  public
    constructor CreateValues(const ATitle, AHint: string; const Fields: array of string;
      const Texts: TStringArray);
    property Surface: TOfficeSurface read FSurface;
    { The number of the chosen one for a list, and 0 or 1 for a switch }
    property Values[Index: Integer]: string read GetValue write SetValue;
  end;

{ Returns False when the user cancels. An empty Hint leaves out its line. }
function AskText(const Title, Hint, Placeholder: string; var Text: string): Boolean;
function AskLines(const Title, Hint: string; var Text: string): Boolean;
{ What is typed cannot be read on the screen. }
function AskPassword(const Title, Hint: string; var Text: string): Boolean;
{ A field is "text:Name", "secret:Password", "check:Bold" or "list:Place|Above|Below". }
function AskValues(const Title, Hint: string; const Fields: array of string;
  var Values: TStringArray): Boolean;

var
  { The dialogs while they are open }
  PromptForm: TPromptForm;
  ValuesForm: TValuesForm;

{ The titles and buttons of the plain message windows, which are English in the VCL }
procedure UseKoreanDialogs;

implementation

uses
  Math, System.UITypes, Vcl.Dialogs, Office.FieldUndo;

type
  TPromptSurface = class(TOfficeSurface)
  protected
    procedure Arrange; override;
  end;

procedure UseKoreanDialogs;
const
  Titles: array[TMsgDlgType] of string = ('주의', '오류', '안내', '확인', '');
  Captions: array[TMsgDlgBtn] of string = ('예', '아니요', '확인', '취소', '중단', '다시 시도', '무시',
    '모두', '모두 아니요', '모두 예', '도움말', '닫기');
var
  Kind: TMsgDlgType;
  Button: TMsgDlgBtn;
begin
  for Kind := Low(Kind) to High(Kind) do
    MsgDlgTitles[Kind] := Titles[Kind];
  for Button := Low(Button) to High(Button) do
    MsgDlgCaptions[Button] := Captions[Button];
end;

procedure TPromptSurface.Arrange;
var
  Form: TPromptForm;
  Part: TUiPart;
begin
  Form := TPromptForm(Owner);
  AddText(24, 20, Width - 48, Form.Caption, 17, UiText, True);
  if Form.FMemo <> nil then
    AddPart(upField, 24, 56, Width - 48, Height - 152)
  else
    AddPart(upField, 24, 56, Width - 48, 32);
  if Form.FHint <> '' then
    AddText(24, Height - 92, Width - 48, Form.FHint, 12, UiSecondary);
  Part := AddPart(upFilled, Width - 24 - 72, Height - 56, 72, 32, '확인');
  Part.Tag := mrOk;
  Part.OnClick := Form.ButtonClick;
  Part := AddPart(upOutline, Width - 24 - 72 - 80, Height - 56, 72, 32, '취소');
  Part.Tag := mrCancel;
  Part.OnClick := Form.ButtonClick;
end;

constructor TPromptForm.CreatePrompt(const ATitle, AHint, APlaceholder, Text: string);
begin
  CreateNew(Application);
  Caption := ATitle;
  FHint := AHint;
  BorderStyle := bsDialog;
  Position := poMainFormCenter;
  ClientWidth := 420;
  ClientHeight := 188;
  if AHint = '' then
    ClientHeight := 164;
  KeyPreview := True;
  OnKeyDown := FormKeyDown;
  FSurface := TPromptSurface.Create(Self);
  FSurface.TakesTab := True;
  FSurface.Parent := Self;
  FSurface.Align := alClient;
  FEdit := TEdit.Create(Self);
  FEdit.Parent := FSurface;
  FEdit.BorderStyle := bsNone;
  FEdit.AutoSize := False;
  FEdit.ParentFont := False;
  FEdit.Font.Height := -13;
  FEdit.SetBounds(34, 63, 352, 18);
  FEdit.AccessibleName := ATitle;
  FEdit.TextHint := APlaceholder;
  SetFieldText(FEdit, Text);
  FEdit.SelectAll;
  ActiveControl := FEdit;
  FSurface.Renew;
end;

constructor TPromptForm.CreateLines(const ATitle, AHint, Text: string);
begin
  CreatePrompt(ATitle, AHint, '', '');
  FreeAndNil(FEdit);
  ClientWidth := 520;
  ClientHeight := 360;
  FMemo := TMemo.Create(Self);
  FMemo.Parent := FSurface;
  FMemo.BorderStyle := bsNone;
  FMemo.ParentFont := False;
  FMemo.Font.Height := -13;
  FMemo.ScrollBars := ssVertical;
  FMemo.SetBounds(32, 62, 520 - 64, 360 - 164);
  FMemo.AccessibleName := ATitle;
  SetFieldText(FMemo, Text);
  ActiveControl := FMemo;
  FSurface.Renew;
end;

procedure TPromptForm.ButtonClick(Sender: TObject);
begin
  ModalResult := TUiPart(Sender).Tag;
end;

procedure TPromptForm.FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  { In several lines Return makes another one. }
  if (Key = vkReturn) and ((FMemo = nil) or (Shift * [ssCtrl, ssMeta] <> [])) then
    ModalResult := mrOk
  else if Key = vkEscape then
    ModalResult := mrCancel
  else
    Exit;
  Key := 0;
end;

{ TValuesForm }

type
  TValuesSurface = class(TOfficeSurface)
  protected
    procedure Arrange; override;
  end;

const
  ValueLeft = 152;
  ValueRow = 40;

procedure TValuesSurface.Arrange;
var
  Form: TValuesForm;
  Part: TUiPart;
  I: Integer;
  Top: Double;
begin
  Form := TValuesForm(Owner);
  AddText(24, 20, Width - 48, Form.Caption, 17, UiText, True);
  Top := 56;
  for I := 0 to High(Form.FValues) do
  begin
    AddText(24, Top + 8, ValueLeft - 32, Form.FValues[I].Caption, 13, UiSecondary);
    if Form.FValues[I].Edit <> nil then
      AddPart(upField, ValueLeft, Top, Width - 24 - ValueLeft, 32)
    else if Form.FValues[I].Kind = 'check' then
    begin
      Part := AddPart(upSwitch, ValueLeft, Top + 2, UiSwitchWidth, 28);
      Part.Checked := Form.FValues[I].Choice = 1;
      Part.Hint := Form.FValues[I].Caption;
      Part.Data := 'value' + IntToStr(I);
      Part.Tag := I;
      Part.OnClick := Form.CheckClick;
    end
    else
    begin
      Part := AddPart(upDrop, ValueLeft, Top, Width - 24 - ValueLeft, 32,
        Form.FValues[I].Names[Form.FValues[I].Choice]);
      Part.Data := 'value' + IntToStr(I);
      Part.Tag := I;
      Part.OnClick := Form.ListClick;
    end;
    Top := Top + ValueRow;
  end;
  if Form.FHint <> '' then
    AddWrapped(24, Top + 4, Width - 48, Form.FHint, 12, UiSecondary);
  Part := AddPart(upFilled, Width - 24 - 72, Height - 56, 72, 32, '확인');
  Part.Tag := mrOk;
  Part.OnClick := Form.ButtonClick;
  Part := AddPart(upOutline, Width - 24 - 72 - 80, Height - 56, 72, 32, '취소');
  Part.Tag := mrCancel;
  Part.OnClick := Form.ButtonClick;
end;

constructor TValuesForm.CreateValues(const ATitle, AHint: string; const Fields: array of string;
  const Texts: TStringArray);
var
  I, At: Integer;
  Names: TStringArray;
  Edit: TEdit;
begin
  CreateNew(Application);
  Caption := ATitle;
  FHint := AHint;
  BorderStyle := bsDialog;
  Position := poMainFormCenter;
  KeyPreview := True;
  OnKeyDown := FormKeyDown;
  FPopup := TPopupMenu.Create(Self);
  FSurface := TValuesSurface.Create(Self);
  FSurface.TakesTab := True;
  SetLength(FValues, Length(Fields));
  for I := 0 to High(Fields) do
  begin
    At := Pos(':', Fields[I]);
    FValues[I].Kind := Copy(Fields[I], 1, At - 1);
    Names := string(Copy(Fields[I], At + 1, MaxInt)).Split(['|']);
    FValues[I].Caption := Names[0];
    FValues[I].Names := Copy(Names, 1, Length(Names));
    if (FValues[I].Kind = 'text') or (FValues[I].Kind = 'secret') then
    begin
      Edit := TEdit.Create(Self);
      Edit.Parent := FSurface;
      Edit.BorderStyle := bsNone;
      Edit.AutoSize := False;
      Edit.ParentFont := False;
      Edit.Font.Height := -13;
      if FValues[I].Kind = 'secret' then
        Edit.PasswordChar := '*';
      Edit.SetBounds(ValueLeft + 10, 63 + I * ValueRow, 460 - ValueLeft - 44, 18);
      Edit.AccessibleName := FValues[I].Caption;
      FValues[I].Edit := Edit;
    end;
  end;
  { The surface shows all of them, so that they must all be there first. }
  for I := 0 to Min(High(Texts), High(FValues)) do
    Values[I] := Texts[I];
  ClientWidth := 460;
  ClientHeight := 56 + ValueRow * Length(Fields) + 76 + 36 * Ord(AHint <> '');
  FSurface.Parent := Self;
  FSurface.Align := alClient;
  for I := High(FValues) downto 0 do
    if FValues[I].Edit <> nil then
      ActiveControl := FValues[I].Edit;
  FSurface.Renew;
end;

function TValuesForm.GetValue(Index: Integer): string;
begin
  if FValues[Index].Edit <> nil then
    Result := FValues[Index].Edit.Text
  else
    Result := IntToStr(FValues[Index].Choice);
end;

procedure TValuesForm.SetValue(Index: Integer; const Text: string);
begin
  if FValues[Index].Edit <> nil then
    SetFieldText(FValues[Index].Edit, Text)
  else
    FValues[Index].Choice := StrToIntDef(Text, 0);
  FSurface.Renew;
end;

procedure TValuesForm.ButtonClick(Sender: TObject);
begin
  ModalResult := TUiPart(Sender).Tag;
end;

procedure TValuesForm.CheckClick(Sender: TObject);
var
  Index: Integer;
begin
  { The part goes when the surface is made anew. }
  Index := TUiPart(Sender).Tag;
  FValues[Index].Choice := 1 - FValues[Index].Choice;
  FSurface.Renew;
end;

procedure TValuesForm.ListClick(Sender: TObject);
var
  Item: TMenuItem;
  I: Integer;
begin
  FPicking := TUiPart(Sender).Tag;
  FPopup.Items.Clear;
  for I := 0 to High(FValues[FPicking].Names) do
  begin
    Item := NewItem(FValues[FPicking].Names[I], scNone, ListPick, FPopup);
    Item.Tag := I;
    Item.RadioItem := True;
    Item.Checked := I = FValues[FPicking].Choice;
    FPopup.Items.Add(Item);
  end;
  FPopup.PopupAt(FSurface, ValueLeft, 56 + FPicking * ValueRow + 34);
end;

procedure TValuesForm.ListPick(Sender: TObject);
begin
  FValues[FPicking].Choice := TMenuItem(Sender).Tag;
  FSurface.Renew;
end;

procedure TValuesForm.FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = vkReturn then
    ModalResult := mrOk
  else if Key = vkEscape then
    ModalResult := mrCancel
  else
    Exit;
  Key := 0;
end;

function AskValues(const Title, Hint: string; const Fields: array of string;
  var Values: TStringArray): Boolean;
var
  I: Integer;
begin
  ValuesForm := TValuesForm.CreateValues(Title, Hint, Fields, Values);
  try
    Result := ValuesForm.ShowModal = mrOk;
    if not Result then Exit;
    SetLength(Values, Length(Fields));
    for I := 0 to High(Fields) do
      Values[I] := ValuesForm.Values[I];
  finally
    FreeAndNil(ValuesForm);
  end;
end;

function AskPassword(const Title, Hint: string; var Text: string): Boolean;
begin
  PromptForm := TPromptForm.CreatePrompt(Title, Hint, '', '');
  try
    PromptForm.FEdit.PasswordChar := '*';
    Result := PromptForm.ShowModal = mrOk;
    if Result then
      Text := PromptForm.FEdit.Text;
  finally
    FreeAndNil(PromptForm);
  end;
end;

function AskText(const Title, Hint, Placeholder: string; var Text: string): Boolean;
begin
  PromptForm := TPromptForm.CreatePrompt(Title, Hint, Placeholder, Text);
  try
    Result := PromptForm.ShowModal = mrOk;
    if Result then
      Text := PromptForm.FEdit.Text;
  finally
    FreeAndNil(PromptForm);
  end;
end;

function AskLines(const Title, Hint: string; var Text: string): Boolean;
begin
  PromptForm := TPromptForm.CreateLines(Title, Hint, Text);
  try
    Result := PromptForm.ShowModal = mrOk;
    if Result then
      Text := PromptForm.FMemo.Lines.Text;
  finally
    FreeAndNil(PromptForm);
  end;
end;

end.
