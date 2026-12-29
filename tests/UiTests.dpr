{ What the parts of a surface do without a document: the keyboard, VoiceOver and the buttons that
  only show under the mouse }
program UiTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, System.UITypes, Vcl.Backend, Vcl.Controls, Vcl.Forms, Vcl.StdCtrls, Vcl.Graphics,
  Vcl.VectorGraphics, Office.Ui, Office.Home;

type
  TProbe = class(TOfficeSurface)
  protected
    procedure Arrange; override;
  public
    IsOn, IsRowDrawn: Boolean;
    Pressed: string;
    Value: Double;
    procedure DrawRow(ACanvas: TVectorCanvas; Part: TUiPart);
    procedure Press(Sender: TObject);
    procedure Slide(Sender: TObject);
    procedure Turn(Sender: TObject);
    procedure Hover(X, Y: Integer);
    procedure Send(Key: Word; Shift: TShiftState);
  end;

var
  Count: Integer;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Count);
  if Condition then Exit;
  WriteLn('Failed: ', What);
  Halt(1);
end;

procedure TProbe.Arrange;
var
  Part, Row: TUiPart;
begin
  AddPart(upLine, 0, 4, Width, 1);
  AddText(10, 10, 100, '이름', 12, UiSecondary);
  { Made in another order than they stand }
  Part := AddPart(upFilled, 200, 200, 72, 32, '확인');
  Part.OnClick := Press;
  Part := AddPart(upOutline, 120, 200, 72, 32, '취소');
  Part.OnClick := Press;
  Part := AddPart(upSwitch, 10, 80, UiSwitchWidth, 28);
  Part.Hint := '자동 저장';
  Part.Checked := IsOn;
  Part.OnClick := Turn;
  Part := AddPart(upDrop, 10, 120, 100, 28, '가운데');
  Part.Hint := '맞춤';
  Part.OnClick := Press;
  Part := AddPart(upOutline, 120, 120, 72, 28, '막힘');
  Part.OnClick := Press;
  Part.Enabled := False;
  Part := AddSlider(10, 160, 100, '밝기', Value, -10, 10, 5, '%');
  Part.OnSlide := Slide;
  Row := AddPart(upCustom, 10, 260, 200, 40, '줄');
  Row.OnClick := Press;
  Row.OnDraw := DrawRow;
  Part := AddPart(upCustom, 180, 266, 28, 28);
  Part.Hint := '제거';
  Part.OnClick := Press;
  Part.OnDraw := DrawRow;
  Part.Host := Row;
end;

procedure TProbe.DrawRow(ACanvas: TVectorCanvas; Part: TUiPart);
begin
  if Part.Host <> nil then
    IsRowDrawn := True;
end;

procedure TProbe.Press(Sender: TObject);
begin
  Pressed := TUiPart(Sender).Caption + TUiPart(Sender).Hint;
end;

procedure TProbe.Slide(Sender: TObject);
begin
  Value := TUiPart(Sender).Value;
end;

procedure TProbe.Turn(Sender: TObject);
begin
  IsOn := not IsOn;
  Renew;
end;

procedure TProbe.Hover(X, Y: Integer);
begin
  MouseMove([], X, Y);
end;

procedure TProbe.Send(Key: Word; Shift: TShiftState);
begin
  if Key = vkTab then
    DialogKey(Self, Key, Shift)
  else
    KeyDown(Key, Shift);
end;

function MakeProbe(Form: TForm): TProbe;
begin
  Result := TProbe.Create(Form);
  Result.Parent := Form;
  Result.Align := alClient;
  Result.Renew;
end;

function Told(Parts: TAccessibleParts; const Name: string): Integer;
begin
  for Result := 0 to High(Parts) do
    if Parts[Result].Name = Name then Exit;
  Result := -1;
end;

procedure TestVoiceOver;
var
  Form: TForm;
  Probe: TProbe;
  Parts: TAccessibleParts;
  I: Integer;
begin
  Form := TForm.CreateNew(nil);
  try
    Form.SetBounds(0, 0, 300, 400);
    Probe := MakeProbe(Form);
    Parts := Probe.AccessibleParts;
    Check(Length(Parts) = 9, 'Lines are not told');
    I := Told(Parts, '이름');
    Check((I >= 0) and (Parts[I].Kind = akText), 'A text');
    I := Told(Parts, '자동 저장');
    Check((I >= 0) and (Parts[I].Kind = akCheck) and not Parts[I].Selected, 'A switch');
    Probe.AccessibleAct(I, aaPress);
    Check(Probe.IsOn and Probe.AccessibleParts[I].Selected, 'VoiceOver turns a switch');
    I := Told(Parts, '맞춤');
    Check((I >= 0) and (Parts[I].Value = '가운데'), 'A list tells what is chosen');
    I := Told(Parts, '막힘');
    Check(not Parts[I].Enabled, 'A button that is off');
    Probe.AccessibleAct(I, aaPress);
    Check(Probe.Pressed = '', 'It is not pressed');
    I := Told(Parts, '밝기');
    Check((I >= 0) and (Parts[I].Kind = akSlider) and (Parts[I].Value = '0%'), 'A slider');
    Probe.AccessibleAct(I, aaIncrease);
    Check(Probe.Value = 5, 'VoiceOver moves a slider');
    I := Told(Parts, '제거');
    Check(I >= 0, 'A hidden button is told too');
    Probe.AccessibleAct(I, aaPress);
    Check(Probe.Pressed = '제거', 'And can be pressed');
  finally
    Form.Free;
  end;
end;

procedure TestKeys;
var
  Form: TForm;
  Probe: TProbe;
  Edit: TEdit;
begin
  Form := TForm.CreateNew(nil);
  try
    Form.SetBounds(0, 0, 300, 400);
    Probe := MakeProbe(Form);
    Probe.TakesTab := True;
    Edit := TEdit.Create(Form);
    Edit.Parent := Probe;
    Edit.SetBounds(10, 40, 100, 20);
    Form.Show;
    Edit.SetFocus;
    Check(Probe.KeyPart = nil, 'A ring only after a key');
    Probe.Send(vkTab, []);
    Check(Probe.Focused and (Probe.KeyPart.Kind = upSwitch), 'From the field to the switch');
    Probe.Send(vkSpace, []);
    Check(Probe.IsOn and (Probe.KeyPart.Kind = upSwitch), 'The space bar turns it, the ring stays');
    Probe.Send(vkTab, []);
    Check(Probe.KeyPart.Caption = '가운데', 'The list');
    Probe.Send(vkTab, []);
    Check(Probe.KeyPart.Caption = '취소', 'Without the button that is off, in reading order');
    Probe.Send(vkTab, []);
    Check(Probe.KeyPart.Caption = '확인', 'The button right of it');
    Probe.Send(vkSpace, []);
    Check(Probe.Pressed = '확인', 'It is pressed');
    Probe.Send(vkTab, [ssShift]);
    Check(Probe.KeyPart.Caption = '취소', 'Back');
    Probe.Send(vkTab, [ssShift]);
    Probe.Send(vkTab, [ssShift]);
    Probe.Send(vkTab, [ssShift]);
    Check(Edit.Focused and (Probe.KeyPart = nil), 'Back into the field');
    Probe.Send(vkTab, [ssShift]);
    Check(Probe.KeyPart.Hint = '제거', 'From the first to the last');
  finally
    Form.Free;
  end;
end;

procedure TestHidden;
var
  Form: TForm;
  Probe: TProbe;

  function IsShown(X, Y: Integer): Boolean;
  var
    Canvas: TSvgCanvas;
  begin
    Probe.Hover(X, Y);
    Probe.IsRowDrawn := False;
    Canvas := TSvgCanvas.Create(300, 400);
    Probe.Draw(Canvas);
    Canvas.Free;
    Result := Probe.IsRowDrawn;
  end;

begin
  Form := TForm.CreateNew(nil);
  try
    Form.SetBounds(0, 0, 300, 400);
    Probe := MakeProbe(Form);
    Check(not IsShown(20, 90), 'The button of a row waits');
    Check(IsShown(20, 280), 'It comes with the mouse on the row');
    Check(IsShown(190, 280), 'It stays when the mouse is on itself');
    Check(not IsShown(20, 320), 'It goes with the mouse');
  finally
    Form.Free;
  end;
end;

{ Only what is in the list can be chosen, and the page does not grow without end. }
procedure TestHome;
var
  Form: TForm;
  Home: TOfficeHome;
  Files: TStringList;

  function Pills: Integer;
  var
    Part: TAccessiblePart;
  begin
    Result := 0;
    for Part in Home.AccessibleParts do
      Inc(Result, Ord(Part.Kind = akRadio));
  end;

begin
  Form := TForm.CreateNew(nil);
  Files := TStringList.Create;
  try
    Form.SetBounds(0, 0, 2000, 900);
    Home := TOfficeHome.Create(Form);
    Home.Parent := Form;
    Home.SetBounds(0, 0, 2000, 900);
    Check(Pills = 0, 'Without files there is nothing to choose');
    Files.Add('/none/a.docx');
    Files.Add('/none/b.docx');
    Home.SetFiles(Files, nil);
    Check(Pills = 0, 'Nor with one kind');
    Files.Add('/none/c.pdf');
    Home.SetFiles(Files, nil);
    Check(Pills = 3, 'All, and the two kinds that are there');
    Check(Home.FindPart('파일 열기').X + 112 < 1700, 'The page stays readable on a wide window');
    Check(Home.FindPart('a.docx').Width <= 1120, 'And its list too');
  finally
    Form.Free;
    Files.Free;
  end;
end;

begin
  TestVoiceOver;
  TestKeys;
  TestHidden;
  TestHome;
  WriteLn('All ', Count, ' checks passed.');
end.
