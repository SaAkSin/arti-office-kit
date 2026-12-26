{ Shows the slides of a presentation one after another, as large as the screen }
unit Office.SlideShow;

{$mode delphi}{$H+}
{$ifdef DARWIN}{$modeswitch objectivec1}{$endif}

interface

uses
  Classes, SysUtils, Types, Vcl.Graphics, Vcl.Controls, Vcl.Forms, Vcl.VectorGraphics,
  Office.Slide.Canvas, Office.Slide.Picture;

type
  TSlideShow = class(TCustomControl)
  private
    FBlank: Boolean;
    { The number that is being typed, to go to a slide }
    FDigits: Integer;
    FDrawer: TSlideDrawer;
    FIndex: Integer;
    FIsOver: Boolean;
    FOnEnd: TNotifyEvent;
    procedure Finish;
  protected
    { What is shown. Others than slides can be shown in the same way. }
    function CountOfPages: Integer; virtual;
    function IsHiddenPage(Page: Integer): Boolean; virtual;
    procedure SizeOfPage(Page: Integer; out Wide, Tall: Double); virtual;
    procedure DrawOnePage(Canvas: TSlideCanvas; Page: Integer); virtual;
    { The text of the black screen after the last one }
    function EndText: string; virtual;
    procedure KeyDown(var Key: Word; Shift: TShiftState); override;
    procedure MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure Paint; override;
    function WantsKey(Key: Word; Shift: TShiftState): Boolean; override;
  public
    constructor Create(AOwner: TComponent); override;
    { Slides that are hidden are left out. After the last one there is a black screen. }
    procedure Next;
    procedure Previous;
    procedure GoToSlide(Value: Integer);
    procedure Draw(ACanvas: TVectorCanvas; ATarget: TCanvas);
    { Belongs to the view of the presentation }
    property Drawer: TSlideDrawer read FDrawer write FDrawer;
    property Index: Integer read FIndex;
    { The screen is black for a while }
    property IsBlank: Boolean read FBlank;
    { All slides were shown. }
    property IsOver: Boolean read FIsOver;
    { The user wants to leave. }
    property OnEnd: TNotifyEvent read FOnEnd write FOnEnd;
  end;

  { A window without a frame over the whole screen }
  TSlideShowForm = class(TForm)
  private
    FShow: TSlideShow;
    procedure ShowEnded(Sender: TObject);
  public
    constructor CreateFor(AOwner: TComponent; ADrawer: TSlideDrawer; First: Integer);
    { Shows something else. The show belongs to the window from now on. }
    constructor CreateShow(AOwner: TComponent; AShow: TSlideShow; First: Integer);
    { Returns when the user has left. }
    procedure Run;
    property Slides: TSlideShow read FShow;
  end;

{ Shows a form over the whole screen until it is left. The program can be quit meanwhile. }
procedure ShowOverScreen(Form: TForm);

implementation

uses
  {$ifdef DARWIN}CocoaAll, uCEFArtiVcl, {$endif}Math, System.UITypes, Office.Ui, Office.Slide.Theme,
  Office.Slide.Shapes, Office.Slide.Document;

{ TSlideShow }

constructor TSlideShow.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  ControlStyle := [csCaptureMouse, csClickEvents];
  TabStop := True;
  Color := clBlack;
end;

procedure TSlideShow.Finish;
begin
  if Assigned(FOnEnd) then
    FOnEnd(Self);
end;

function TSlideShow.CountOfPages: Integer;
begin
  Result := 0;
  if FDrawer <> nil then
    Result := FDrawer.Document.SlideCount;
end;

function TSlideShow.IsHiddenPage(Page: Integer): Boolean;
begin
  Result := FDrawer.Document[Page].IsHidden;
end;

procedure TSlideShow.SizeOfPage(Page: Integer; out Wide, Tall: Double);
begin
  Wide := FDrawer.Document.Width / EmuPerPixel;
  Tall := FDrawer.Document.Height / EmuPerPixel;
end;

procedure TSlideShow.DrawOnePage(Canvas: TSlideCanvas; Page: Integer);
begin
  FDrawer.DrawSlide(Canvas, Page);
end;

function TSlideShow.EndText: string;
begin
  Result := '슬라이드 쇼가 끝났습니다. 끝내려면 클릭하세요.';
end;

procedure TSlideShow.GoToSlide(Value: Integer);
begin
  FIndex := EnsureRange(Value, 0, CountOfPages - 1);
  FIsOver := False;
  FBlank := False;
  Invalidate;
end;

procedure TSlideShow.Next;
var
  Place: Integer;
begin
  if FBlank then
  begin
    FBlank := False;
    Invalidate;
    Exit;
  end;
  if FIsOver then
  begin
    Finish;
    Exit;
  end;
  Place := FIndex + 1;
  while (Place < CountOfPages) and IsHiddenPage(Place) do
    Inc(Place);
  if Place < CountOfPages then
    FIndex := Place
  else
    FIsOver := True;
  Invalidate;
end;

procedure TSlideShow.Previous;
var
  Place: Integer;
begin
  FBlank := False;
  if FIsOver then
    FIsOver := False
  else
  begin
    Place := FIndex - 1;
    while (Place >= 0) and IsHiddenPage(Place) do
      Dec(Place);
    if Place >= 0 then
      FIndex := Place;
  end;
  Invalidate;
end;

function TSlideShow.WantsKey(Key: Word; Shift: TShiftState): Boolean;
begin
  Result := (Key = vkReturn) or (Key = vkTab) or (Key = vkEscape);
end;

procedure TSlideShow.KeyDown(var Key: Word; Shift: TShiftState);
var
  Digits: Integer;
begin
  inherited KeyDown(Key, Shift);
  Digits := FDigits;
  FDigits := 0;
  case Key of
    vkReturn:
      if Digits > 0 then
        GoToSlide(Digits - 1)
      else
        Next;
    vkRight, vkDown, vkSpace, vkNext, Ord('N'): Next;
    vkLeft, vkUp, vkBack, vkPrior, Ord('P'): Previous;
    vkHome: GoToSlide(0);
    vkEnd: GoToSlide(MaxInt);
    vkEscape: Finish;
    Ord('B'), 190:
      begin
        FBlank := not FBlank;
        Invalidate;
      end;
    Ord('0')..Ord('9'):
      if Digits < 10000 then
        FDigits := Digits * 10 + Key - Ord('0');
  else
    Exit;
  end;
  Key := 0;
end;

procedure TSlideShow.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
begin
  inherited MouseDown(Button, Shift, X, Y);
  if Button = mbLeft then
    Next
  else
    Previous;
end;

procedure TSlideShow.Draw(ACanvas: TVectorCanvas; ATarget: TCanvas);
var
  Wide, Tall, Scale: Double;
  Slide: TSlideCanvas;
  Room: TSlidePath;
begin
  DrawBox(ACanvas, 0, 0, ClientWidth, ClientHeight, 0, clBlack);
  if FBlank or (CountOfPages = 0) then Exit;
  if FIsOver then
  begin
    ACanvas.FontSize := 14;
    DrawLabel(ACanvas, (ClientWidth - ACanvas.TextWidth(EndText)) / 2, 24, EndText, 14, clWhite);
    Exit;
  end;
  SizeOfPage(FIndex, Wide, Tall);
  Wide := Max(1, Wide);
  Tall := Max(1, Tall);
  Scale := Min(ClientWidth / Wide, ClientHeight / Tall);
  Slide := NewSlideCanvas(ATarget, ACanvas);
  try
    Slide.Save;
    Slide.Move((ClientWidth - Wide * Scale) / 2, (ClientHeight - Tall * Scale) / 2);
    Slide.Stretch(Scale, Scale);
    { What lies beside of the slide is not shown. }
    Room.Clear;
    Room.Rect(0, 0, Wide, Tall);
    Slide.Clip(Room);
    DrawOnePage(Slide, FIndex);
    Slide.Restore;
  finally
    Slide.Free;
  end;
end;

procedure TSlideShow.Paint;
var
  Drawing: TVectorCanvas;
begin
  Drawing := TVectorCanvas.Create(Canvas);
  try
    Draw(Drawing, Canvas);
  finally
    Drawing.Free;
  end;
end;

{ TSlideShowForm }

constructor TSlideShowForm.CreateFor(AOwner: TComponent; ADrawer: TSlideDrawer; First: Integer);
var
  Show: TSlideShow;
begin
  Show := TSlideShow.Create(nil);
  Show.Drawer := ADrawer;
  CreateShow(AOwner, Show, First);
end;

constructor TSlideShowForm.CreateShow(AOwner: TComponent; AShow: TSlideShow; First: Integer);
begin
  CreateNew(AOwner);
  BorderStyle := bsNone;
  Color := clBlack;
  Caption := '슬라이드 쇼';
  SetBounds(0, 0, Screen.Width, Screen.Height);
  FShow := AShow;
  InsertComponent(FShow);
  FShow.Parent := Self;
  FShow.Align := alClient;
  FShow.OnEnd := ShowEnded;
  FShow.GoToSlide(First);
  { The first one that is not hidden, when it begins with one that is }
  if (FShow.CountOfPages > 0) and FShow.IsHiddenPage(FShow.Index) and (First = 0) then
    FShow.Next;
  ActiveControl := FShow;
end;

procedure TSlideShowForm.ShowEnded(Sender: TObject);
begin
  ModalResult := mrOk;
end;

procedure TSlideShowForm.Run;
begin
  ShowOverScreen(Self);
end;

procedure ShowOverScreen(Form: TForm);
{$ifdef DARWIN}
var
  Old: NSApplicationPresentationOptions;
  View: NSView;
{$endif}
begin
{$ifdef DARWIN}
  { macOS does not even ask the program whether it may quit while a modal window is open, unless
    that window allows it. The VCL does not give the window away, but a control on it has a view. }
  View := NSView(TWinControl(Form.Controls[0]).Handle);
  if View <> nil then
    View.window.setPreventsApplicationTerminationWhenModal(False);
  { Without the menu bar and the Dock, as they would lie over what is shown }
  Old := NSApplication(NSApp).presentationOptions;
  NSApplication(NSApp).setPresentationOptions(NSApplicationPresentationHideDock or
    NSApplicationPresentationHideMenuBar);
  try
    Form.ShowModal;
  finally
    NSApplication(NSApp).setPresentationOptions(Old);
  end;
{$else}
  Form.ShowModal;
{$endif}
end;

end.
