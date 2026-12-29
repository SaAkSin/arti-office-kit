{ The look of Arti Office, as the desktop and the web version have it: its colors, its icons and
  a surface that draws buttons, lists and labels and answers the mouse. The colors are those of
  packages/ui/src/tokens.css, the icons those of the mind map editor. }
unit Office.Ui;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils, Types, Vcl.Backend, Vcl.Graphics, Vcl.Controls, Vcl.Menus,
  Vcl.VectorGraphics;

const
  { $00BBGGRR }
  UiSurface = TColor($FFFFFF);
  UiSubtle = TColor($F9F7F6);
  UiCanvas = TColor($E6E6E6);
  UiText = TColor($252423);
  UiSecondary = TColor($66605C);
  UiTertiary = TColor($79706B);
  UiMuted = TColor($706861);
  UiBorder = TColor($EAE6E3);
  UiBorderSubtle = TColor($F2F0EE);
  UiBorderStrong = TColor($E0DBD7);
  UiHover = TColor($F6F4F3);
  UiHoverStrong = TColor($EEEAE8);
  UiFilled = TColor($252423);
  UiFilledHover = TColor($3B3A39);
  UiAccent = TColor($CA3843);
  UiAccentDark = TColor($A33037);
  UiAccentSoft = TColor($FFF0EE);
  UiDanger = TColor($3834D1);
  { Behind the tabs of the window }
  UiStrip = TColor($EBEBEB);

  { How wide a switch is without its words, and where these begin }
  UiSwitchOff = TColor($99918B);
  UiSwitchWidth = 32;
  UiSwitchText = 40;

type
  { What a part looks like. Those before upFrame are only read. }
  TUiPartKind = (upText, upLine, upFrame, upIcon, upTool, upQuick, upOutline, upFilled, upPill,
    upDrop, upSwitch, upField, upSlider, upCustom);

  TOfficeSurface = class;
  TUiPart = class;

  TUiDrawEvent = procedure(Canvas: TVectorCanvas; Part: TUiPart) of object;

  { Something that is drawn on a surface. The mouse finds it when it has something to do. }
  TUiPart = class
  private
    FSurface: TOfficeSurface;
  public
    Kind: TUiPartKind;
    X, Y, Width, Height: Double;
    Icon, Caption, Hint, Data: string;
    Tag: Integer;
    Size: Double;
    Color: TColor;
    Bold, Center: Boolean;
    { It takes Enabled and Checked, and a click, from this menu item when it has one. }
    Item: TMenuItem;
    Enabled, Checked: Boolean;
    { It stays where it is when the surface scrolls. }
    Fixed: Boolean;
    { It is only drawn while the mouse is over this other part, unless it is checked. A click and
      VoiceOver find it anyway. }
    Host: TUiPart;
    OnClick, OnDblClick, OnMenu: TNotifyEvent;
    OnDraw: TUiDrawEvent;
    { Of a slider. The suffix stands behind the number. }
    Value, Low, High, Step: Double;
    Suffix: string;
    { While the hand moves it, and when the hand lets go }
    OnSlide, OnSlideEnd: TNotifyEvent;
    function ValueText: string;
    function CanClick: Boolean;
    function IsEnabled: Boolean;
    function IsChecked: Boolean;
    function IsHot: Boolean;
    { Under the button of the mouse, which has not been let go yet }
    function IsPressed: Boolean;
    { The mouse is over it, or over another part that lies on it }
    function IsUnder: Boolean;
    function Contains(AX, AY: Double): Boolean;
  end;

  { A control that draws everything itself, from parts. It does not take the keyboard, so that
    this stays in the document. }
  TOfficeSurface = class(TCustomControl)
  private
    FBackground: TColor;
    FDragsWindow: Boolean;
    FKept, FHot, FPressed: TUiPart;
    FMouseX, FMouseY: Integer;
    FParts: TObjectList;
    FScroll, FContentHeight, FFixedHeight, FFixedBottom, FRightGap: Double;
    { A slider under the hand stays until the hand lets go. }
    FIsSliding, FWaitsToRenew: Boolean;
    FTakesTab: Boolean;
    { The part that the keyboard is at, or -1 }
    FKeyPart: Integer;
    function GetPart(Index: Integer): TUiPart;
    function GetPartCount: Integer;
    procedure Point(X, Y: Integer);
    procedure Slide(X: Integer);
    procedure SetScroll(Value: Double);
    procedure SetTakesTab(Value: Boolean);
    { Where the keyboard can go: a part, or a field with letters }
    function StopsOfKeys: TList;
    procedure MoveKeys(Forward: Boolean);
  protected
    procedure DialogKey(Child: TWinControl; var Key: Word; Shift: TShiftState); override;
    procedure DoExit; override;
    procedure FocusInside(Value: Boolean); override;
    procedure KeyDown(var Key: Word; Shift: TShiftState); override;
    { Makes the parts for the size that the surface has now }
    procedure Arrange; virtual;
    procedure DrawBack(ACanvas: TVectorCanvas); virtual;
    { Over what scrolls, and below the parts that do not }
    procedure DrawFixed(ACanvas: TVectorCanvas); virtual;
    procedure DblClick; override;
    function DoMouseWheel(Shift: TShiftState; WheelDelta: Integer; MousePos: TPoint): Boolean; override;
    procedure MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure MouseLeave; override;
    procedure MouseMove(Shift: TShiftState; X, Y: Integer); override;
    procedure MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure Paint; override;
    procedure Resize; override;
    { Text that is cut with an ellipsis where it does not fit }
    function Fit(const Text: string; Room, Size: Double; Bold: Boolean = False): string;
    function WidthOf(const Text: string; Size: Double; Bold: Boolean = False): Double;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    procedure ClearParts;
    function AddPart(Kind: TUiPartKind; X, Y, Width, Height: Double;
      const Caption: string = ''): TUiPart;
    function AddText(X, Y, Width: Double; const Caption: string; Size: Double = 13;
      Color: TColor = UiText; Bold: Boolean = False): TUiPart;
    { 40 pixels high: the caption, the number at the right, and the track below them }
    function AddSlider(X, Y, Width: Double; const Caption: string; Value, Low, High, Step: Double;
      const Suffix: string = ''): TUiPart;
    { As if a slider were pulled to a value }
    procedure SlidePart(Part: TUiPart; Value: Double);
    { Text over as many lines as it needs. Returns the place below it. }
    function AddWrapped(X, Y, Width: Double; const Caption: string; Size: Double;
      Color: TColor): Double;
    { Makes the parts anew }
    procedure Renew;
    { Draws the surface on any canvas, also one for a picture in a file }
    procedure Draw(ACanvas: TVectorCanvas);
    { The part that shows this text, has this hint or this data, or nil }
    function FindPart(const Text: string): TUiPart;
    { As with a click of the mouse }
    procedure ClickPart(Part: TUiPart);
    { For VoiceOver, which reads the parts and presses them }
    function AccessibleParts: TAccessibleParts; override;
    procedure AccessibleAct(Index: Integer; Action: TAccessibleAction); override;
    { Tab goes through the parts and the fields, and the space bar presses the part that has a
      ring. For windows without a document, from which this would take the keys. }
    property TakesTab: Boolean read FTakesTab write SetTakesTab;
    { The part with the ring, or nil }
    function KeyPart: TUiPart;
    property Background: TColor read FBackground write FBackground;
    { An empty place moves the window, as a title bar does. }
    property DragsWindow: Boolean read FDragsWindow write FDragsWindow;
    property ContentHeight: Double read FContentHeight write FContentHeight;
    { The part at the top that does not scroll }
    property FixedHeight: Double read FFixedHeight write FFixedHeight;
    { The same at the bottom. ContentHeight has it, too. }
    property FixedBottom: Double read FFixedBottom write FFixedBottom;
    { What the control leaves free at its right edge }
    property RightGap: Double read FRightGap write FRightGap;
    property Parts[Index: Integer]: TUiPart read GetPart;
    property PartCount: Integer read GetPartCount;
    property Scroll: Double read FScroll write SetScroll;
  end;

{ A path in the notation of SVG. All commands but those for ellipses with two radii are known. }
procedure AddSvgPath(Path: TVectorPath; const Data: string);
function MixColor(First, Second: TColor; Amount: Double): TColor;

{ X and Y are where the icon begins. Its lines are one and a half pixels wide. }
procedure DrawIcon(Canvas: TVectorCanvas; const Name: string; X, Y: Double; Color: TColor);
{ How large an icon is drawn: 20, 14 or 12 }
function IconSize(const Name: string): Integer;
{ The sign of a kind of file: 'mindmap', 'markdown', 'diagram', 'sheet', 'word', 'slide', 'hwp',
  'pdf', 'epub', 'board', 'image', 'html' or 'text' }
procedure DrawFileIcon(Canvas: TVectorCanvas; const Kind: string; X, Y, Size: Double);
procedure DrawAppMark(Canvas: TVectorCanvas; X, Y, Size: Double);
{ clNone leaves out the filling or the line. The line is drawn inside the box. }
procedure DrawBox(Canvas: TVectorCanvas; X, Y, Width, Height, Radius: Double; Fill: TColor;
  Border: TColor = clNone; LineWidth: Double = 1);
{ Makes the corners of a picture that is drawn already round: they get the color from outside }
procedure DrawCorners(Canvas: TVectorCanvas; X, Y, Width, Height, Radius: Double; Outside,
  Border: TColor);
{ Middle is the middle of the line of text. }
procedure DrawLabel(Canvas: TVectorCanvas; X, Middle: Double; const Text: string; Size: Double;
  Color: TColor; Bold: Boolean = False);
procedure DrawLines(Canvas: TVectorCanvas; const Data: string; Color: TColor; Width: Double);

implementation

uses
  Math, System.UITypes, Vcl.Forms;

type
  TIcon = record
    Name: string;
    { The grid that it is drawn on. One of 24 is shown as large as one of 20. }
    Size: Integer;
    Lines, Dots, Dashed: string;
  end;

const
  Icons: array[0..195] of TIcon = (
    (Name: 'Save'; Size: 20;
      Lines: 'M3.75 4.75a1 1 0 0 1 1-1h8.25l3.25 3.25v8.25a1 1 0 0 1-1 1H4.75a1 1 0 0 1-' +
        '1-1zM6.75 3.75v3.5h5.5v-3.5M6.25 16.25v-4.5h7.5v4.5';
      Dots: ''; Dashed: ''),
    (Name: 'Undo'; Size: 20;
      Lines: 'M7.25 4.75 3.75 8.25l3.5 3.5M3.75 8.25h8.5a4 4 0 0 1 0 8h-4';
      Dots: ''; Dashed: ''),
    (Name: 'Redo'; Size: 20;
      Lines: 'M12.75 4.75l3.5 3.5-3.5 3.5M16.25 8.25h-8.5a4 4 0 0 0 0 8h4';
      Dots: ''; Dashed: ''),
    (Name: 'Child'; Size: 20;
      Lines: 'M5 3.75H8.5a2.25 2.25 0 0 1 2.25 2.25V6a2.25 2.25 0 0 1 -2.25 2.25H5a2.25 ' +
        '2.25 0 0 1 -2.25 -2.25V6a2.25 2.25 0 0 1 2.25 -2.25zM6.75 8.25v2.5a3.5 3.5' +
        ' 0 0 0 3.5 3.5M12.5 11.75H15a2.25 2.25 0 0 1 2.25 2.25V14a2.25 2.25 0 0 1 ' +
        '-2.25 2.25H12.5a2.25 2.25 0 0 1 -2.25 -2.25V14a2.25 2.25 0 0 1 2.25 -2.25z';
      Dots: ''; Dashed: ''),
    (Name: 'Sibling'; Size: 20;
      Lines: 'M5 3.75H9a2.25 2.25 0 0 1 2.25 2.25V6a2.25 2.25 0 0 1 -2.25 2.25H5a2.25 2.' +
        '25 0 0 1 -2.25 -2.25V6a2.25 2.25 0 0 1 2.25 -2.25zM5 11.75H9a2.25 2.25 0 0' +
        ' 1 2.25 2.25V14a2.25 2.25 0 0 1 -2.25 2.25H5a2.25 2.25 0 0 1 -2.25 -2.25V1' +
        '4a2.25 2.25 0 0 1 2.25 -2.25zM15.25 11.75v4.5M13 14h4.5';
      Dots: ''; Dashed: ''),
    (Name: 'Relationship'; Size: 20;
      Lines: 'M3.75 14.25c1.75-8.5 10.75-8.5 12.5 0M13.5 12l2.75 2.25 1-3.25';
      Dots: ''; Dashed: ''),
    (Name: 'Summary'; Size: 20;
      Lines: 'M4.75 3.75c1.75 0 2.5 1 2.5 2.5v1.5c0 1.5.75 2.25 2 2.25-1.25 0-2 .75-2 2.' +
        '25v1.5c0 1.5-.75 2.5-2.5 2.5M13.5 7.75H15a2.25 2.25 0 0 1 2.25 2.25V10a2.2' +
        '5 2.25 0 0 1 -2.25 2.25H13.5a2.25 2.25 0 0 1 -2.25 -2.25V10a2.25 2.25 0 0 ' +
        '1 2.25 -2.25z';
      Dots: ''; Dashed: ''),
    (Name: 'Note'; Size: 20;
      Lines: 'M5.75 2.75h5.5l4 4v9.5a1 1 0 0 1-1 1h-8.5a1 1 0 0 1-1-1v-12.5a1 1 0 0 1 1-' +
        '1zM11.25 2.75v4h4M7.75 10.75h4.5M7.75 13.75h2.5';
      Dots: ''; Dashed: ''),
    (Name: 'Label'; Size: 20;
      Lines: 'M3.75 5.75a1 1 0 0 1 1-1h5.5l6 5.25-6 5.25h-5.5a1 1 0 0 1-1-1z';
      Dots: 'M6.25 10a1 1 0 0 1 2 0a1 1 0 0 1 -2 0z'; Dashed: ''),
    (Name: 'Link'; Size: 20;
      Lines: 'M8.5 11.5a3 3 0 0 0 4.25 0l2.5-2.5A3 3 0 0 0 11 4.75l-1 1M11.5 8.5a3 3 0 0' +
        ' 0-4.25 0l-2.5 2.5A3 3 0 0 0 9 15.25l1-1';
      Dots: ''; Dashed: ''),
    (Name: 'Layout'; Size: 20;
      Lines: 'M5 7.75H6a2.25 2.25 0 0 1 2.25 2.25V10a2.25 2.25 0 0 1 -2.25 2.25H5a2.25 2' +
        '.25 0 0 1 -2.25 -2.25V10a2.25 2.25 0 0 1 2.25 -2.25zM8.25 10h1.5c1.75 0 .5' +
        '-4.25 2.5-4.25M9.75 10c1.75 0 .5 4.25 2.5 4.25M14.25 3.75H15.25a2 2 0 0 1 ' +
        '2 2V5.75a2 2 0 0 1 -2 2H14.25a2 2 0 0 1 -2 -2V5.75a2 2 0 0 1 2 -2zM14.25 1' +
        '2.25H15.25a2 2 0 0 1 2 2V14.25a2 2 0 0 1 -2 2H14.25a2 2 0 0 1 -2 -2V14.25a' +
        '2 2 0 0 1 2 -2z';
      Dots: ''; Dashed: ''),
    (Name: 'Theme'; Size: 20;
      Lines: 'M10 2.75c-4 0-7.25 3.25-7.25 7.25s3.25 7.25 7.25 7.25c1 0 1.75-.75 1.75-1.' +
        '75 0-.45-.2-.85-.45-1.15-.3-.3-.45-.7-.45-1.15 0-.95.8-1.7 1.75-1.7h1.9c1.' +
        '5 0 2.75-1.25 2.75-2.75 0-3.3-3.25-6-7.25-6z';
      Dots: 'M5.25 10.25a1 1 0 0 1 2 0a1 1 0 0 1 -2 0zM7 6.75a1 1 0 0 1 2 0a1 1 0 0 1 -' +
        '2 0zM11 6.25a1 1 0 0 1 2 0a1 1 0 0 1 -2 0z'; Dashed: ''),
    (Name: 'FoldAll'; Size: 20;
      Lines: 'M6.25 4.25 10 7.75l3.75-3.5M6.25 15.75 10 12.25l3.75 3.5M3.75 10h12.5';
      Dots: ''; Dashed: ''),
    (Name: 'UnfoldAll'; Size: 20;
      Lines: 'M6.25 7.25 10 3.75l3.75 3.5M6.25 12.75 10 16.25l3.75-3.5M3.75 10h12.5';
      Dots: ''; Dashed: ''),
    (Name: 'ZoomIn'; Size: 20;
      Lines: 'M3.75 8.75a5 5 0 0 1 10 0a5 5 0 0 1 -10 0zM12.5 12.5l3.75 3.75M8.75 6.5v4.' +
        '5M6.5 8.75H11';
      Dots: ''; Dashed: ''),
    (Name: 'ZoomOut'; Size: 20;
      Lines: 'M3.75 8.75a5 5 0 0 1 10 0a5 5 0 0 1 -10 0zM12.5 12.5l3.75 3.75M6.5 8.75H11';
      Dots: ''; Dashed: ''),
    (Name: 'Fit'; Size: 20;
      Lines: 'M3.75 7.25v-2.5a1 1 0 0 1 1-1h2.5M12.75 3.75h2.5a1 1 0 0 1 1 1v2.5M16.25 1' +
        '2.75v2.5a1 1 0 0 1-1 1h-2.5M7.25 16.25h-2.5a1 1 0 0 1-1-1v-2.5M8.5 7.25H11' +
        '.5a1.75 1.75 0 0 1 1.75 1.75V11a1.75 1.75 0 0 1 -1.75 1.75H8.5a1.75 1.75 0' +
        ' 0 1 -1.75 -1.75V9a1.75 1.75 0 0 1 1.75 -1.75z';
      Dots: ''; Dashed: ''),
    (Name: 'Plus'; Size: 14;
      Lines: 'M7 2.75v8.5M2.75 7h8.5';
      Dots: ''; Dashed: ''),
    (Name: 'Close'; Size: 12;
      Lines: 'M3.25 3.25l5.5 5.5M8.75 3.25l-5.5 5.5';
      Dots: ''; Dashed: ''),
    (Name: 'Bold'; Size: 20;
      Lines: 'M6.75 4.75h4a2.5 2.5 0 0 1 0 5h-4zM6.75 9.75h4.75a2.75 2.75 0 0 1 0 5.5h-4.75z';
      Dots: ''; Dashed: ''),
    (Name: 'Italic'; Size: 20;
      Lines: 'M9.25 4.75h5M5.75 15.25h5M11.75 4.75l-3.5 10.5';
      Dots: ''; Dashed: ''),
    (Name: 'Underline'; Size: 20;
      Lines: 'M6.25 3.75v5a3.75 3.75 0 0 0 7.5 0v-5M5.25 16.25h9.5';
      Dots: ''; Dashed: ''),
    (Name: 'Strike'; Size: 20;
      Lines: 'M13.25 6c-.5-.9-1.6-1.25-3.25-1.25-1.9 0-3.25.85-3.25 2.25 0 .8.4 1.35 1.1' +
        '5 1.75M4.75 10h10.5M7 13.25c.5 1.25 1.6 2 3.25 2 2 0 3.5-.9 3.5-2.4 0-.6-.' +
        '2-1.05-.6-1.35';
      Dots: ''; Dashed: ''),
    (Name: 'TextFormat'; Size: 20;
      Lines: 'M3.75 15.25l3.5-10.5 3.5 10.5M5 11.25h4.5M12.25 15.25l2.25-6 2.25 6M12.9 1' +
        '3.25h3.2';
      Dots: ''; Dashed: ''),
    (Name: 'AlignLeft'; Size: 20;
      Lines: 'M3.75 5.25h12.5M3.75 8.5h8M3.75 11.75h12.5M3.75 15h8';
      Dots: ''; Dashed: ''),
    (Name: 'AlignCenter'; Size: 20;
      Lines: 'M3.75 5.25h12.5M6 8.5h8M3.75 11.75h12.5M6 15h8';
      Dots: ''; Dashed: ''),
    (Name: 'AlignRight'; Size: 20;
      Lines: 'M3.75 5.25h12.5M8.25 8.5h8M3.75 11.75h12.5M8.25 15h8';
      Dots: ''; Dashed: ''),
    (Name: 'Minus'; Size: 14;
      Lines: 'M2.75 7h8.5';
      Dots: ''; Dashed: ''),
    (Name: 'LineCurve'; Size: 20;
      Lines: 'M3.75 15.25c6.25 0 6.25-10.5 12.5-10.5';
      Dots: ''; Dashed: ''),
    (Name: 'LineStraight'; Size: 20;
      Lines: 'M3.75 15.25l12.5-10.5';
      Dots: ''; Dashed: ''),
    (Name: 'LineElbow'; Size: 20;
      Lines: 'M3.75 15.25H10V4.75h6.25';
      Dots: ''; Dashed: ''),
    (Name: 'LineRoundedElbow'; Size: 20;
      Lines: 'M3.75 15.25H7.5A2.5 2.5 0 0 0 10 12.75v-5.5a2.5 2.5 0 0 1 2.5-2.5h3.75';
      Dots: ''; Dashed: ''),
    (Name: 'LineArrowedCurve'; Size: 20;
      Lines: 'M3.75 15.25c6.25 0 6.25-10.5 12.5-10.5M13.75 2.5l2.5 2.25-2.5 2.25';
      Dots: ''; Dashed: ''),
    (Name: 'LineNone'; Size: 20;
      Lines: 'M5 12.75H5a2.25 2.25 0 0 1 2.25 2.25V15a2.25 2.25 0 0 1 -2.25 2.25H5a2.25 ' +
        '2.25 0 0 1 -2.25 -2.25V15a2.25 2.25 0 0 1 2.25 -2.25zM15 2.75H15a2.25 2.25' +
        ' 0 0 1 2.25 2.25V5a2.25 2.25 0 0 1 -2.25 2.25H15a2.25 2.25 0 0 1 -2.25 -2.' +
        '25V5a2.25 2.25 0 0 1 2.25 -2.25z'; Dots: '';
      Dashed: 'M8.75 11.25l2.5-2.5'),
    (Name: 'Boundary'; Size: 20;
      Lines: 'M7.25 6.25H12.75a1.5 1.5 0 0 1 1.5 1.5V7.75a1.5 1.5 0 0 1 -1.5 1.5H7.25a1.' +
        '5 1.5 0 0 1 -1.5 -1.5V7.75a1.5 1.5 0 0 1 1.5 -1.5zM7.25 10.75H12.75a1.5 1.' +
        '5 0 0 1 1.5 1.5V12.25a1.5 1.5 0 0 1 -1.5 1.5H7.25a1.5 1.5 0 0 1 -1.5 -1.5V' +
        '12.25a1.5 1.5 0 0 1 1.5 -1.5z'; Dots: '';
      Dashed: 'M5.75 3.25H14.25a3 3 0 0 1 3 3V13.75a3 3 0 0 1 -3 3H5.75a3 3 0 0 1 -3 -3V6' +
        '.25a3 3 0 0 1 3 -3z'),
    (Name: 'Folder'; Size: 20;
      Lines: 'M2.75 5.75a1 1 0 0 1 1-1h4l1.75 2h6.75a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3.75a' +
        '1 1 0 0 1-1-1z';
      Dots: ''; Dashed: ''),
    (Name: 'Home'; Size: 20;
      Lines: 'M3.25 9.25 10 3.5l6.75 5.75M5 8v7.75a.75.75 0 0 0 .75.75h8.5a.75.75 0 0 0 ' +
        '.75-.75V8M8.25 16.25v-4.5h3.5v4.5';
      Dots: ''; Dashed: ''),
    (Name: 'Clock'; Size: 20;
      Lines: 'M3.25 10a6.75 6.75 0 0 1 13.5 0a6.75 6.75 0 0 1 -13.5 0zM10 6.25V10l2.5 1.75';
      Dots: ''; Dashed: ''),
    (Name: 'Star'; Size: 20;
      Lines: 'M10 3.25l2.1 4.25 4.65.7-3.4 3.3.8 4.65L10 13.95l-4.15 2.2.8-4.65-3.4-3.3 ' +
        '4.65-.7z';
      Dots: ''; Dashed: ''),
    (Name: 'StarOn'; Size: 20;
      Lines: 'M10 3.25l2.1 4.25 4.65.7-3.4 3.3.8 4.65L10 13.95l-4.15 2.2.8-4.65-3.4-3.3 ' +
        '4.65-.7z';
      Dots: 'M10 3.25l2.1 4.25 4.65.7-3.4 3.3.8 4.65L10 13.95l-4.15 2.2.8-4.65-3.4-3.3 ' +
        '4.65-.7z';
      Dashed: ''),
    (Name: 'Print'; Size: 20;
      Lines: 'M6 7.25V3.75h8v3.5M6 13.75H4.25a1 1 0 0 1-1-1v-4.5a1 1 0 0 1 1-1h11.5a1 1 0 0 1 1 1' +
        'v4.5a1 1 0 0 1-1 1H14M6 11.5h8v4.75H6z';
      Dots: ''; Dashed: ''),
    (Name: 'Down'; Size: 12;
      Lines: 'M3 4.75 6 7.75l3-3';
      Dots: ''; Dashed: ''),
    (Name: 'Earlier'; Size: 12;
      Lines: 'M7.25 3 4.25 6l3 3';
      Dots: ''; Dashed: ''),
    (Name: 'Later'; Size: 12;
      Lines: 'M4.75 3 7.75 6l-3 3';
      Dots: ''; Dashed: ''),
    (Name: 'More'; Size: 20;
      Lines: 'M5 5.5 9.5 10 5 14.5M10.5 5.5 15 10 10.5 14.5';
      Dots: ''; Dashed: ''),
    (Name: 'Bullets'; Size: 20;
      Lines: 'M8.025 5.387h7.9M8.025 10.263h7.9M8.025 15.137h7.9';
      Dots: 'M3.487 5.387a1.087 1.087 0 0 1 2.175 0a1.087 1.087 0 0 1 -2.175 0zM3.487 1' +
        '0.263a1.087 1.087 0 0 1 2.175 0a1.087 1.087 0 0 1 -2.175 0zM3.487 15.137a1' +
        '.087 1.087 0 0 1 2.175 0a1.087 1.087 0 0 1 -2.175 0z'; Dashed: ''),
    (Name: 'Numbers'; Size: 20;
      Lines: 'M8.125 4.375h10M8.125 10.625h10M8.125 16.875h10M2.5 2.75l1.25-.75v4.5M2.25 ' +
        '9a1.25 1.25 0 0 1 2.4.5c0 .9-2.4 2-2.4 3h2.75M2.25 14.75h2.5l-1.25 1.5a1.4 ' +
        '1.4 0 1 1-1.3 2.1';
      Dots: ''; Dashed: ''),
    (Name: 'Tasks'; Size: 20;
      Lines: 'M3.5 2.75H6.5a1.25 1.25 0 0 1 1.25 1.25V7a1.25 1.25 0 0 1 -1.25 1.25H3.5a1' +
        '.25 1.25 0 0 1 -1.25 -1.25V4a1.25 1.25 0 0 1 1.25 -1.25zM4 5.5l1.25 1.25 2' +
        '.125 -2.375M11 5.5h6.75M3.5 11.75H6.5a1.25 1.25 0 0 1 1.25 1.25V16a1.25 1.' +
        '25 0 0 1 -1.25 1.25H3.5a1.25 1.25 0 0 1 -1.25 -1.25V13a1.25 1.25 0 0 1 1.2' +
        '5 -1.25zM11 14.5h6.75';
      Dots: ''; Dashed: ''),
    (Name: 'Quote'; Size: 20;
      Lines: 'M3.75 5.625v8.75M8 6.25h8.5M8 10h8.5M8 13.75h5.5';
      Dots: ''; Dashed: ''),
    (Name: 'Code'; Size: 20;
      Lines: 'M6.75 5.75L3 10l3.75 4.25M13.25 5.75l3.75 4.25 -3.75 4.25';
      Dots: ''; Dashed: ''),
    (Name: 'Rule'; Size: 20;
      Lines: 'M2.5 10h15M5.625 5.25h8.75M5.625 14.75h8.75';
      Dots: ''; Dashed: ''),
    (Name: 'Table'; Size: 20;
      Lines: 'M4.6 4.3H15.4a0.825 0.825 0 0 1 0.825 0.825V14.887a0.825 0.825 0 0 1 -0.82' +
        '5 0.825H4.6a0.825 0.825 0 0 1 -0.825 -0.825V5.125a0.825 0.825 0 0 1 0.825 ' +
        '-0.825zM3.775 8.137h12.45M3.775 11.975h12.45M7.925 4.3v11.413M12.075 4.3v1' +
        '1.413';
      Dots: ''; Dashed: ''),
    (Name: 'Picture'; Size: 20;
      Lines: 'M4.6 4.812H15.4a0.825 0.825 0 0 1 0.825 0.825V14.363a0.825 0.825 0 0 1 -0.' +
        '825 0.825H4.6a0.825 0.825 0 0 1 -0.825 -0.825V5.637a0.825 0.825 0 0 1 0.82' +
        '5 -0.825zM6.162 8.137a1.137 1.137 0 0 1 2.275 0a1.137 1.137 0 0 1 -2.275 0' +
        'zM4.3 14.15 8.45 10l3.113 3.113 2.075 -2.075 2.075 2.075';
      Dots: ''; Dashed: ''),
    (Name: 'Search'; Size: 20;
      Lines: 'M3.375 8.625a5.25 5.25 0 0 1 10.5 0a5.25 5.25 0 0 1 -10.5 0zM12.5 12.5 16.' +
        '75 16.75';
      Dots: ''; Dashed: ''),
    (Name: 'Source'; Size: 20;
      Lines: 'M2.75 4.25h14.5M2.75 8.25h9M2.75 12.25h14.5M2.75 16.25h6.75M15.5 11.75v4';
      Dots: ''; Dashed: ''),
    (Name: 'Outline'; Size: 20;
      Lines: 'M7.287 5.112h8.7M10 10h5.987M10 14.9h5.987';
      Dots: 'M3.475 5.112a1.087 1.087 0 0 1 2.175 0a1.087 1.087 0 0 1 -2.175 0zM6.2 10a' +
        '1.087 1.087 0 0 1 2.175 0a1.087 1.087 0 0 1 -2.175 0zM6.2 14.9a1.087 1.087' +
        ' 0 0 1 2.175 0a1.087 1.087 0 0 1 -2.175 0z'; Dashed: ''),
    (Name: 'Properties'; Size: 20;
      Lines: 'M2.75 5.75h14.5M2.75 14.25h14.5';
      Dots: 'M10.625 5.75a2.125 2.125 0 0 1 4.25 0a2.125 2.125 0 0 1 -4.25 0zM4.875 14.' +
        '25a2.125 2.125 0 0 1 4.25 0a2.125 2.125 0 0 1 -4.25 0z'; Dashed: ''),
    (Name: 'RowAbove'; Size: 20;
      Lines: 'M10 2.125v5M7.5 4.625h5M3.75 9.75H16.25a1 1 0 0 1 1 1V16.25a1 1 0 0 1 -1 1' +
        'H3.75a1 1 0 0 1 -1 -1V10.75a1 1 0 0 1 1 -1zM2.75 13.5h14.5';
      Dots: ''; Dashed: ''),
    (Name: 'RowBelow'; Size: 20;
      Lines: 'M3.75 2.75H16.25a1 1 0 0 1 1 1V9.25a1 1 0 0 1 -1 1H3.75a1 1 0 0 1 -1 -1V3.' +
        '75a1 1 0 0 1 1 -1zM2.75 6.5h14.5M10 12.875v5M7.5 15.375h5';
      Dots: ''; Dashed: ''),
    (Name: 'ColumnLeft'; Size: 20;
      Lines: 'M2.125 10h5M4.625 7.5v5M10.75 2.75H16.25a1 1 0 0 1 1 1V16.25a1 1 0 0 1 -1 ' +
        '1H10.75a1 1 0 0 1 -1 -1V3.75a1 1 0 0 1 1 -1zM13.5 2.75v14.5';
      Dots: ''; Dashed: ''),
    (Name: 'ColumnRight'; Size: 20;
      Lines: 'M3.75 2.75H9.25a1 1 0 0 1 1 1V16.25a1 1 0 0 1 -1 1H3.75a1 1 0 0 1 -1 -1V3.' +
        '75a1 1 0 0 1 1 -1zM6.5 2.75v14.5M12.875 10h5M15.375 7.5v5';
      Dots: ''; Dashed: ''),
    (Name: 'RowDelete'; Size: 20;
      Lines: 'M4.25 3.25h11.5M4.25 16.75h11.5M3.75 6.25H16.25a1 1 0 0 1 1 1V12.75a1 1 0 ' +
        '0 1 -1 1H3.75a1 1 0 0 1 -1 -1V7.25a1 1 0 0 1 1 -1zM8.5 8.5l3 3M11.5 8.5l-3 3';
      Dots: ''; Dashed: ''),
    (Name: 'ColumnDelete'; Size: 20;
      Lines: 'M3.25 4.25v11.5M16.75 4.25v11.5M7.25 2.75H12.75a1 1 0 0 1 1 1V16.25a1 1 0 ' +
        '0 1 -1 1H7.25a1 1 0 0 1 -1 -1V3.75a1 1 0 0 1 1 -1zM8.5 8.5l3 3M11.5 8.5l-3 3';
      Dots: ''; Dashed: ''),
    (Name: 'TableDelete'; Size: 20;
      Lines: 'M3.5 3.25H12.75a1 1 0 0 1 1 1V12.75a1 1 0 0 1 -1 1H3.5a1 1 0 0 1 -1 -1V4.2' +
        '5a1 1 0 0 1 1 -1zM2.5 6.75h11.25M8.125 3.25v10.5M13.375 13l4 4M17.375 13l-4 4';
      Dots: ''; Dashed: ''),
    (Name: 'Highlight'; Size: 20;
      Lines: 'M4.75 16.25h10.5M7.25 12.5l6-7.75 2.75 2.1-6 7.75-3.2.6z';
      Dots: ''; Dashed: ''),
    (Name: 'Formula'; Size: 20;
      Lines: 'M14.25 6V4.25h-8.5L10.5 10l-4.75 5.75h8.5V14';
      Dots: ''; Dashed: ''),
    (Name: 'Shapes'; Size: 20;
      Lines: 'M3.75 3.75h5.5v5.5h-5.5zM13.75 3.6a2.9 2.9 0 0 1 0 5.8a2.9 2.9 0 0 1 0 -5.8z' +
        'M6.5 11.25l3 5h-6zM11 11.25h5.5v5h-5.5z';
      Dots: ''; Dashed: ''),
    (Name: 'Front'; Size: 20;
      Lines: 'M3.75 3.75h7.5v7.5h-7.5zM13.75 8.75h2.5v7.5h-7.5v-2.5';
      Dots: ''; Dashed: ''),
    (Name: 'Back'; Size: 20;
      Lines: 'M11.25 6.25v-2.5h-7.5v7.5h2.5M8.75 8.75h7.5v7.5h-7.5z';
      Dots: ''; Dashed: ''),
    (Name: 'Group'; Size: 20;
      Lines: 'M5.75 5.75h5v4h-5zM9.25 11.75v2.5h5v-4h-1.5M3 5v-2h2M15 3h2v2M17 15v2h-2M5 1' +
        '7h-2v-2';
      Dots: ''; Dashed: ''),
    (Name: 'Ungroup'; Size: 20;
      Lines: 'M3.75 3.75h6v5h-6zM10.25 11.25h6v5h-6zM12.5 7.5l3.5-3.5M12.75 4h3.25v3.25';
      Dots: ''; Dashed: ''),
    (Name: 'Copy'; Size: 20;
      Lines: 'M7.25 6.25h9v10h-9zM12.75 6.25v-2.5h-9v10h3.5';
      Dots: ''; Dashed: ''),
    (Name: 'Trash'; Size: 20;
      Lines: 'M4 5.75h12M8 5.75v-2h4v2M5.5 5.75l0.75 10.5h7.5l0.75-10.5M8.5 8.75v4.5M11.5 ' +
        '8.75v4.5';
      Dots: ''; Dashed: ''),
    (Name: 'Grid'; Size: 20;
      Lines: 'M3.75 3.75h12.5v12.5h-12.5zM3.75 7.9h12.5M3.75 12.1h12.5M7.9 3.75v12.5M12.1 ' +
        '3.75v12.5';
      Dots: ''; Dashed: ''),
    (Name: 'Turn'; Size: 20;
      Lines: 'M15.75 8.5a6 6 0 1 0 0.25 3M16.25 4.5v4h-4';
      Dots: ''; Dashed: ''),
    (Name: 'TextTop'; Size: 20;
      Lines: 'M3.75 3.75h12.5M6.5 7h7M6.5 10h4.5';
      Dots: ''; Dashed: ''),
    (Name: 'TextMiddle'; Size: 20;
      Lines: 'M3.75 3.75h12.5M3.75 16.25h12.5M6.5 8.5h7M6.5 11.5h4.5';
      Dots: ''; Dashed: ''),
    (Name: 'TextBottom'; Size: 20;
      Lines: 'M3.75 16.25h12.5M6.5 10h7M6.5 13h4.5';
      Dots: ''; Dashed: ''),
    (Name: 'Paste'; Size: 24;
      Lines: 'M 8.14 18.16 H 5.89 C 4.85 18.16 4 17.31 4 16.26 V 6.79 C 4 5.74 4.85 4.89 5' +
        '.89 4.89 H 7.32 M 17.26 7.74 V 6.79 C 17.26 5.74 16.41 4.89 15.37 4.89 H 13.' +
        '95M8.74 3H12.52a0.95 0.95 0 0 1 0.95 0.95V4.89a0.95 0.95 0 0 1 -0.95 0.95H8.' +
        '74a0.95 0.95 0 0 1 -0.95 -0.95V3.95a0.95 0.95 0 0 1 0.95 -0.95zM 18.21 7.74 ' +
        'H 9.68 C 8.64 7.74 7.79 8.59 7.79 9.63 V 19.11 C 7.79 20.15 8.64 21 9.68 21 ' +
        'H 15.49 L 20.11 16.03 V 9.63 C 20.11 8.59 19.26 7.74 18.21 7.74 ZM 10.63 11.' +
        '05 H 17.26 M 10.63 14.37 H 14.42M 15.37 21 V 16.74 C 15.37 16.21 15.79 15.79' +
        ' 16.32 15.79 H 20.11';
      Dots: ''; Dashed: ''),
    (Name: 'Cut'; Size: 24;
      Lines: 'M 7.91 19.27 L 8.92 17.57 L 16.98 3.59 M 7.02 3.5 L 15.08 17.47 L 16.09 19.2' +
        '7M3.46 18.13a2.37 2.37 0 0 1 4.74 0a2.37 2.37 0 0 1 -4.74 0zM15.8 18.13a2.37' +
        ' 2.37 0 0 1 4.74 0a2.37 2.37 0 0 1 -4.74 0z';
      Dots: ''; Dashed: ''),
    (Name: 'Merge'; Size: 24;
      Lines: 'M6 4.75H18a1.5 1.5 0 0 1 1.5 1.5V17.75a1.5 1.5 0 0 1 -1.5 1.5H6a1.5 1.5 0 0 ' +
        '1 -1.5 -1.5V6.25a1.5 1.5 0 0 1 1.5 -1.5zM8 12h8M10.25 9.75 8 12l2.25 2.25M13' +
        '.75 9.75 16 12l-2.25 2.25';
      Dots: ''; Dashed: ''),
    (Name: 'Wrap'; Size: 24;
      Lines: 'M4.75 5.75h14.5M4.75 11.25h10.25a3 3 0 0 1 0 6h-3.25M14 15 11.75 17.25 14 19' +
        '.5';
      Dots: ''; Dashed: ''),
    (Name: 'Borders'; Size: 24;
      Lines: 'M12 4.5v15M4.5 12h15';
      Dots: ''; Dashed: 'M6 4.5H18a1.5 1.5 0 0 1 1.5 1.5V18a1.5 1.5 0 0 1 -1.5 1.5H6a1.5 1.5 0 0 1 -1' +
        '.5 -1.5V6a1.5 1.5 0 0 1 1.5 -1.5z'),
    (Name: 'FillColor'; Size: 24;
      Lines: 'M11.25 4.75 4.6 11.4a1.5 1.5 0 0 0 0 2.1l4.9 4.9a1.5 1.5 0 0 0 2.1 0l6.65-6.' +
        '65zM19.4 13.9c.75 1 1.15 1.85 1.15 2.5a1.45 1.45 0 0 1-2.9 0c0-.65.4-1.5 1.1' +
        '5-2.5Z';
      Dots: ''; Dashed: ''),
    (Name: 'Sum'; Size: 24;
      Lines: 'M17.75 7.5V4.75H6.25L12.25 12l-6 7.25h11.5V16.5';
      Dots: ''; Dashed: ''),
    (Name: 'SortUp'; Size: 24;
      Lines: 'M8 19V5.5M4.75 8.75 8 5.5l3.25 3.25M13.5 9.5h3M13.5 13.5h4.5M13.5 17.5h6';
      Dots: ''; Dashed: ''),
    (Name: 'SortDown'; Size: 24;
      Lines: 'M8 5v13.5M4.75 15.25 8 18.5l3.25-3.25M13.5 6.5h6M13.5 10.5h4.5M13.5 14.5h3';
      Dots: ''; Dashed: ''),
    (Name: 'Freeze'; Size: 24;
      Lines: 'M4.75 4.75H19.25V19.25H4.75ZM9.75 14.5H19.25M14.5 9.75V19.25';
      Dots: 'M4.75 4.75H19.25V9.75H9.75V19.25H4.75Z'; Dashed: ''),
    (Name: 'Larger'; Size: 24;
      Lines: 'M3.25 19 8.5 5.25 13.75 19M5.1 14.25h6.8M18 17.5V6.75M14.9 9.85 18 6.75l3.1 ' +
        '3.1';
      Dots: ''; Dashed: ''),
    (Name: 'Smaller'; Size: 24;
      Lines: 'M3.25 19 8.5 5.25 13.75 19M5.1 14.25h6.8M18 6.75V17.5M14.9 14.4l3.1 3.1 3.1-' +
        '3.1';
      Dots: ''; Dashed: ''),
    (Name: 'IndentLess'; Size: 24;
      Lines: 'M5 5v14M19 12H9.5M13 8.5 9.5 12l3.5 3.5';
      Dots: ''; Dashed: ''),
    (Name: 'IndentMore'; Size: 24;
      Lines: 'M19 5v14M5 12h9.5M11 8.5 14.5 12 11 15.5';
      Dots: ''; Dashed: ''),
    (Name: 'Eraser'; Size: 24;
      Lines: 'M9.25 5.5h9a1.5 1.5 0 0 1 1.5 1.5v10a1.5 1.5 0 0 1-1.5 1.5h-9L4.25 12l5-6.5Z' +
        'M11.75 9.75L16.25 14.25M16.25 9.75L11.75 14.25';
      Dots: ''; Dashed: ''),
    (Name: 'Check'; Size: 24;
      Lines: 'M4.75 13.75l4.75 5L19.25 5.75';
      Dots: ''; Dashed: ''),
    (Name: 'Statistics'; Size: 24;
      Lines: 'M4.5 19.5h15M8 19.5V9.5M12.5 19.5V4.75M17 19.5V12.5';
      Dots: ''; Dashed: ''),
    (Name: 'CellFormat'; Size: 24;
      Lines: 'M6 4.5H18a1.5 1.5 0 0 1 1.5 1.5V18a1.5 1.5 0 0 1 -1.5 1.5H6a1.5 1.5 0 0 1 -1' +
        '.5 -1.5V6a1.5 1.5 0 0 1 1.5 -1.5zM9.5 4.5v15M14.5 4.5v15';
      Dots: ''; Dashed: ''),
    (Name: 'SheetText'; Size: 24;
      Lines: 'M5.75 7V4.75h12.5V7M12 4.75v14.5M9.5 19.25h5';
      Dots: ''; Dashed: ''),
    (Name: 'FillDown'; Size: 24;
      Lines: 'M5 19.25h14M12 4.75v9.75M8.5 11l3.5 3.5 3.5-3.5';
      Dots: ''; Dashed: ''),
    (Name: 'Logic'; Size: 24;
      Lines: 'M 9.36 9.27 A 2.64 2.64 0 0 1 12 6.72 c 1.46 0 2.64 1.1 2.64 2.55 0 0.97 -0.' +
        '53 1.58 -1.32 2.2 -0.79 0.62 -1.32 1.1 -1.32 2.11 v 0.4M4.74 12a7.26 7.26 0 ' +
        '0 1 14.52 0a7.26 7.26 0 0 1 -14.52 0z';
      Dots: 'M11.1 16.84a0.9 0.9 0 0 1 1.8 0a0.9 0.9 0 0 1 -1.8 0z'; Dashed: ''),
    (Name: 'Filter'; Size: 24;
      Lines: 'M 4.17 4.71 h 15.66 l -5.94 6.8 v 7.45 l -3.78 -2.38 v -5.08 l -5.94 -6.8 Z';
      Dots: ''; Dashed: ''),
    (Name: 'TextColor'; Size: 20;
      Lines: 'M5.75 13.5 10 3.5l4.25 10M7.25 10h5.5';
      Dots: ''; Dashed: ''),
    (Name: 'Percent'; Size: 20;
      Lines: 'M15 5 5 15M4.5 6.5a2 2 0 0 1 4 0a2 2 0 0 1 -4 0zM11.5 13.5a2 2 0 0 1 4 0a2 2' +
        ' 0 0 1 -4 0z';
      Dots: ''; Dashed: ''),
    (Name: 'Comma'; Size: 20;
      Lines: 'M10.75 10.5c1 1.75.25 4-2 5';
      Dots: 'M8.5 9.5a1.5 1.5 0 0 1 3 0a1.5 1.5 0 0 1 -3 0z'; Dashed: ''),
    (Name: 'Won'; Size: 20;
      Lines: 'M3.5 5l3 10.5L10 5l3.5 10.5L16.5 5M3 9h14';
      Dots: ''; Dashed: ''),
    (Name: 'DecimalMore'; Size: 20;
      Lines: 'M9.5 5.5h-6M5.5 3.5l-2 2 2 2M7.5 11.5v2.5a1.5 1.5 0 0 0 3 0v-2.5a1.5 1.5 0 0' +
        ' 0-3 0zM13 11.5v2.5a1.5 1.5 0 0 0 3 0v-2.5a1.5 1.5 0 0 0-3 0z';
      Dots: 'M3.5 15.25a.9 .9 0 0 1 1.8 0a.9 .9 0 0 1 -1.8 0z'; Dashed: ''),
    (Name: 'DecimalLess'; Size: 20;
      Lines: 'M10.5 5.5h6M14.5 3.5l2 2-2 2M7.5 11.5v2.5a1.5 1.5 0 0 0 3 0v-2.5a1.5 1.5 0 0' +
        ' 0-3 0z';
      Dots: 'M3.5 15.25a.9 .9 0 0 1 1.8 0a.9 .9 0 0 1 -1.8 0z'; Dashed: ''),
    (Name: 'Function'; Size: 20;
      Lines: 'M9.75 4.5c-2-.6-3 .3-3.3 2l-1.4 7.6c-.25 1.4-1 1.9-2.3 1.6M4 8.75h5M11.25 9.5l4.5 5.75M' +
        '16 9.5l-5 5.75';
      Dots: ''; Dashed: ''),
    (Name: 'AlignJustify'; Size: 20;
      Lines: 'M3.77 4.3h12.45M3.77 8.28h12.45M3.77 12.25h12.45M3.77 16.23h12.45';
      Dots: ''; Dashed: ''),
    (Name: 'LineSpacing'; Size: 20;
      Lines: 'M10 4.3h6.15M10 8.28h6.15M10 12.25h6.15M10 16.23h6.15M5.39 4.69v11.13M3.65 6.74l' +
        '1.74-2.05 1.74 2.05M3.65 13.76l1.74 2.05 1.74-2.05';
      Dots: ''; Dashed: ''),
    (Name: 'Superscript'; Size: 20;
      Lines: 'M3.38 8.25 10.38 16.25M10.38 8.25 3.38 16.25M13.25 5.88a1.88 1.88 0 0 1 3.75 0c0' +
        ' 1.13-1.06 2-3.75 3.88h3.94';
      Dots: ''; Dashed: ''),
    (Name: 'Subscript'; Size: 20;
      Lines: 'M3.38 5.75 10.38 13.75M10.38 5.75 3.38 13.75M13.25 12.38a1.88 1.88 0 0 1 3.75 0c' +
        '0 1.13-1.06 2-3.75 3.88h3.94';
      Dots: ''; Dashed: ''),
    (Name: 'ClearFormat'; Size: 20;
      Lines: 'M2.48 15.63 6.52 5l4.06 10.63M3.88 11.95h5.3M3.06 7.38l1.5-1.5M12.85 10.63L17 14' +
        '.75L13.88 17.88L9.75 13.75zM11 12.44L15.13 16.56';
      Dots: ''; Dashed: ''),
    (Name: 'Shading'; Size: 20;
      Lines: 'M4.31 4.3h11.36a.58 .58 0 0 1 .58 .58v10.77a.58 .58 0 0 1-.58 .58h-11.36a.58 .58' +
        ' 0 0 1-.58-.58v-10.77a.58 .58 0 0 1 .58-.58zM3.74 9.63 9.06 4.3M3.74 14.88 14.31' +
        ' 4.3M6.88 16.23 16.25 6.85M11.5 16.23 16.25 11.47';
      Dots: ''; Dashed: ''),
    (Name: 'PageBreak'; Size: 20;
      Lines: 'M6.15 8.09V3.75h7.7v4.34M6.15 11.94V16.26h7.7v-4.33M3.75 10h1.93M7.11 10h1.93M10' +
        '.49 10h1.93M13.85 10h2.41';
      Dots: ''; Dashed: ''),
    (Name: 'Header'; Size: 20;
      Lines: 'M5.96 3.75h8.07a.78 .78 0 0 1 .78 .78v10.96a.78 .78 0 0 1-.78 .78h-8.07a.78 .78 ' +
        '0 0 1-.78-.78v-10.96a.78 .78 0 0 1 .78-.78zM6.64 6.15h6.74M6.64 7.89h6.74';
      Dots: ''; Dashed: ''),
    (Name: 'Footer'; Size: 20;
      Lines: 'M5.96 3.75h8.07a.78 .78 0 0 1 .78 .78v10.96a.78 .78 0 0 1-.78 .78h-8.07a.78 .78 ' +
        '0 0 1-.78-.78v-10.96a.78 .78 0 0 1 .78-.78zM6.64 12.11h6.74M6.64 13.85h6.74';
      Dots: ''; Dashed: ''),
    (Name: 'PageNumber'; Size: 20;
      Lines: 'M5.96 3.75h8.07a.78 .78 0 0 1 .78 .78v10.96a.78 .78 0 0 1-.78 .78h-8.07a.78 .78 ' +
        '0 0 1-.78-.78v-10.96a.78 .78 0 0 1 .78-.78zM8.5 8.75L10.25 7.5L' +
        '10.25 12.5M8.5 12.5L12 12.5';
      Dots: ''; Dashed: ''),
    (Name: 'Margins'; Size: 20;
      Lines: 'M5.96 3.75h8.07a.78 .78 0 0 1 .78 .78v10.96a.78 .78 0 0 1-.78 .78h-8.07a.78 .78 ' +
        '0 0 1-.78-.78v-10.96a.78 .78 0 0 1 .78-.78z';
      Dots: ''; Dashed: 'M7.31 5.86h5.36a.01 .01 0 0 1 .01 .01v8.25a.01 .01 0 0 1-.01 .01h-5.36a.01 .01 0' +
        ' 0 1-.01-.01v-8.25a.01 .01 0 0 1 .01-.01z'),
    (Name: 'Orientation'; Size: 20;
      Lines: 'M7.5 16H4.8a.8 .8 0 0 1-.8-.8V6.8a.8 .8 0 0 1 .8-.8H10.7a.8 .8 0 0 1 .8 .8V9.5M8' +
        '.3 9.5h7.4a.8 .8 0 0 1 .8 .8v4.9a.8 .8 0 0 1-.8 .8h-7.4a.8 .8 0 0 1-.8-.8v-4.9a.' +
        '8 .8 0 0 1 .8-.8zM13 4.2a5 5 0 0 1 3 2.6M16 4.5v2.5h-2.5';
      Dots: ''; Dashed: ''),
    (Name: 'PageSize'; Size: 20;
      Lines: 'M5.96 3.75h8.07a.78 .78 0 0 1 .78 .78v10.96a.78 .78 0 0 1-.78 .78h-8.07a.78 .78 ' +
        '0 0 1-.78-.78v-10.96a.78 .78 0 0 1 .78-.78zM10 6.25v7.5M8.75 7.5L10 ' +
        '6.25L11.25 7.5M8.75 12.5L10 13.75L11.25 12.5';
      Dots: ''; Dashed: ''),
    (Name: 'Columns'; Size: 20;
      Lines: 'M3.74 4.31h5.13M3.74 7.16h5.13M3.74 10h5.13M3.74 12.84h5.13M3.74 15.69h5.13M11.1' +
        '4 4.31h5.13M11.14 7.16h5.13M11.14 10h5.13M11.14 12.84h5.13M11.14 15.69h5.13';
      Dots: ''; Dashed: ''),
    (Name: 'TrackChanges'; Size: 20;
      Lines: 'M14.34 8.25V6.16L11.92 3.75H6.15V16.27H8.75M7.6 7.6h4.81M7.6 10h2.89M10.48 15 15' +
        '.39 10.1l1.15 1.15-4.91 4.91-1.74 .58z';
      Dots: ''; Dashed: ''),
    (Name: 'Accept'; Size: 20;
      Lines: 'M4.89 11.7 8.86 15.69l8.54-9.1';
      Dots: ''; Dashed: ''),
    (Name: 'Reject'; Size: 20;
      Lines: 'M4.5 4.5l11 11M15.5 4.5l-11 11';
      Dots: ''; Dashed: ''),
    (Name: 'SplitCells'; Size: 20;
      Lines: 'M4.53 5.19h10.96a.78 .78 0 0 1 .78 .78v8.07a.78 .78 0 0 1-.78 .78h-10.96a.78 .78' +
        ' 0 0 1-.78-.78v-8.07a.78 .78 0 0 1 .78-.78zM10 5.19v9.63M8.65 10h-2.89M7.01 8.75' +
        ' 5.76 10l1.25 1.25M11.35 10h2.89M12.99 8.75 14.24 10l-1.25 1.25';
      Dots: ''; Dashed: ''),
    (Name: 'PageWidth'; Size: 20;
      Lines: 'M4.6 3.77h10.8a.83 .83 0 0 1 .83 .83v10.8a.83 .83 0 0 1-.83 .83h-10.8a.83 .83 0 ' +
        '0 1-.83-.83v-10.8a.83 .83 0 0 1 .83-.83zM5.85 10h8.3M7.71 8.14 5.85 10l1.86 1.86' +
        'M12.29 8.14 14.15 10l-1.86 1.86';
      Dots: ''; Dashed: ''),
    (Name: 'Replace'; Size: 20;
      Lines: 'M3.13 7.5 3.13 4.38 8.75 4.38M6.63 2.38 8.75 4.38 6.63 6.38M16.88 12.5 16.88 15.' +
        '63 11.25 15.63M13.38 17.63 11.25 15.63 13.38 13.63M11.63 2.5h4.25a1 1 0 0 1 1 1v' +
        '4.25a1 1 0 0 1-1 1h-4.25a1 1 0 0 1-1-1v-4.25a1 1 0 0 1 1-1zM4.13 11.25h4.25a1 1 ' +
        '0 0 1 1 1v4.25a1 1 0 0 1-1 1h-4.25a1 1 0 0 1-1-1v-4.25a1 1 0 0 1 1-1z';
      Dots: ''; Dashed: ''),
    (Name: 'MarkColor'; Size: 20;
      Lines: 'M5.25 12 13 4.25a1.63 1.63 0 0 1 2.38 0l.5 .5a1.63 1.63 0 0 1 0 2.38L8.13 14.88H' +
        '5.25zM11.38 5.88l2.88 2.88';
      Dots: ''; Dashed: ''),
    (Name: 'RepeatHeader'; Size: 20;
      Lines: 'M14.75 10.5V5.13a.81 .81 0 0 0-.81-.81H4.56a.81 .81 0 0 0-.81 .81v9.75a.81 .81 0' +
        ' 0 0 .81 .81H10.75M3.75 7.75h11M3.75 11.69h8.13M9.25 4.31v11.38M14.19 12.69a2.69' +
        ' 2.69 0 1 1-.63 2.81M12.75 12.69l1.63-.06-.44 1.52';
      Dots: ''; Dashed: ''),
    (Name: 'NewSlide'; Size: 24;
      Lines: 'M5 6.4h14a.5.5 0 0 1 .5.5v10.2a.5.5 0 0 1-.5.5H5a.5.5 0 0 1-.5-.5V6.9a.5.5 0' +
        ' 0 1 .5-.5zM4.5 10.1h15M13.25 10.1v7.5';
      Dots: ''; Dashed: ''),
    (Name: 'SlideLayout'; Size: 24;
      Lines: 'M5.5 5.15h13a1 1 0 0 1 1 1v11.7a1 1 0 0 1-1 1h-13a1 1 0 0 1-1-1V6.15a1 1 0 0' +
        ' 1 1-1zM7.64 8.89h8.72M7.64 11.38h3.74v4.36H7.64zM12.62 11.38h3.74v4.36h-3.7' +
        '4z';
      Dots: ''; Dashed: ''),
    (Name: 'TextBox'; Size: 24;
      Lines: 'M5.6 5.65h12.8a1.1 1.1 0 0 1 1.1 1.1v10.5a1.1 1.1 0 0 1-1.1 1.1H5.6a1.1 1.1 ' +
        '0 0 1-1.1-1.1V6.75a1.1 1.1 0 0 1 1.1-1.1zM8.54 9.11h6.93M12 9.11v6.35';
      Dots: ''; Dashed: ''),
    (Name: 'LineColor'; Size: 24;
      Lines: 'M6.5 4.5h11a2 2 0 0 1 2 2v11a2 2 0 0 1-2 2h-11a2 2 0 0 1-2-2v-11a2 2 0 0 1 2' +
        '-2zM10 9h4a1 1 0 0 1 1 1v4a1 1 0 0 1-1 1h-4a1 1 0 0 1-1-1v-4a1 1 0 0 1 1-1z';
      Dots: ''; Dashed: ''),
    (Name: 'LineWeight'; Size: 24;
      Lines: 'M4.5 6h15M4.5 11h15M4.5 11.8h15M4.5 16.5h15M4.5 17.3h15M4.5 18.1h15';
      Dots: ''; Dashed: ''),
    (Name: 'LineDash'; Size: 24;
      Lines: 'M4.5 7h15M4.5 12h4M10 12h4M15.5 12h4M4.5 17h1.5M8.5 17h1.5M12.5 17h1.5M16.5 ' +
        '17h1.5';
      Dots: ''; Dashed: ''),
    (Name: 'PlayStart'; Size: 24;
      Lines: 'M19.51 11.3V6.57a.92.92 0 0 0-.92-.92H5.41a.92.92 0 0 0-.92.92v8.56a.92.92 0' +
        ' 0 0 .92.92h8.25M10.85 14.2l1.89 1.85-1.89 1.85M15.3 12.7L20.9 16.05L15.3 19' +
        '.4Z';
      Dots: ''; Dashed: ''),
    (Name: 'PlayCurrent'; Size: 24;
      Lines: 'M5.41 5.65h13.18a.92.92 0 0 1 .92.92v8.56a.92.92 0 0 1-.92.92H5.41a.92.92 0 ' +
        '0 1-.92-.92V6.57a.92.92 0 0 1 .92-.92zM12 16.04v2.31M9.11 18.35h5.78';
      Dots: 'M10.27 8.3v5.08l4.39-2.54z'; Dashed: ''),
    (Name: 'HideSlide'; Size: 24;
      Lines: 'M6.57 6.8h10.87a.92.92 0 0 1 .92.92v8.56a.92.92 0 0 1-.92.92H6.57a.92.92 0 0' +
        ' 1-.92-.92V7.72a.92.92 0 0 1 .92-.92zM4.49 19.51L19.51 4.49';
      Dots: ''; Dashed: ''),
    (Name: 'AlignItems'; Size: 24;
      Lines: 'M12 4v16M6.5 6.5h11v4h-11zM8.5 13.5h7v4h-7z';
      Dots: ''; Dashed: ''),
    (Name: 'Slides'; Size: 24;
      Lines: 'M4.5 5h5.5v4H4.5zM4.5 11h5.5v4H4.5zM4.5 17h5.5v2.5H4.5zM13 5h6.5v14.5H13z';
      Dots: ''; Dashed: ''),
    (Name: 'Cursor'; Size: 20;
      Lines: 'M5.25 3.75l4.1 11.5 1.9-4.9 4.9-1.9z';
      Dots: ''; Dashed: ''),
    (Name: 'Pen'; Size: 20;
      Lines: 'M4 16l.9-3.6L13.3 4a1.4 1.4 0 0 1 2 0l.7.7a1.4 1.4 0 0 1 0 2L7.6 15.1zM11.8 5.' +
        '5l2.7 2.7';
      Dots: ''; Dashed: ''),
    (Name: 'Sign'; Size: 20;
      Lines: 'M3.5 12.5c2-5 4.5-8 5.5-7s-2.5 7-1.5 7.5 2.5-3 3.5-2.5-.5 2.5.5 2.5 1.5-1.5 4-' +
        '1.5M3.5 16.25h13';
      Dots: ''; Dashed: ''),
    (Name: 'Redact'; Size: 20;
      Lines: 'M3.75 5h12.5M3.75 15h7';
      Dots: 'M3.75 8h12.5v4h-12.5z'; Dashed: ''),
    (Name: 'TurnLeft'; Size: 20;
      Lines: 'M4.25 8.5a6 6 0 1 1 -0.25 3M3.75 4.5v4h4';
      Dots: ''; Dashed: ''),
    (Name: 'Crop'; Size: 20;
      Lines: 'M6.25 3v10.75H17M3 6.25h10.75V17';
      Dots: ''; Dashed: ''),
    (Name: 'Lock'; Size: 20;
      Lines: 'M5.75 9h8.5a1 1 0 0 1 1 1v5.25a1 1 0 0 1-1 1h-8.5a1 1 0 0 1-1-1V10a1 1 0 0 1 1' +
        '-1zM6.75 9V6.75a3.25 3.25 0 0 1 6.5 0V9';
      Dots: ''; Dashed: ''),
    (Name: 'Squiggly'; Size: 20;
      Lines: 'M6.5 3.75v4.5a3.5 3.5 0 0 0 7 0v-4.5M4 15.5c1-1.5 2-1.5 3 0s2 1.5 3 0 2-1.5 3 ' +
        '0 2 1.5 3 0';
      Dots: ''; Dashed: ''),
    (Name: 'Book'; Size: 20;
      Lines: 'M10 5.25c-1.75-1.2-4-1.5-6.25-1.25v10.75c2.25-.25 4.5 0 6.25 1.25 1.75-1.25 4-' +
        '1.5 6.25-1.25V4c-2.25-.25-4.5 0-6.25 1.25zM10 5.25V16';
      Dots: ''; Dashed: ''),
    (Name: 'EditText'; Size: 20;
      Lines: 'M3.75 5.5V3.75h8V5.5M7.75 3.75v9M6 12.75h3.5M10.5 16.25l.5-2 4-4 1.5 1.5-4 4z';
      Dots: ''; Dashed: ''),
    (Name: 'Convert'; Size: 20;
      Lines: 'M4 6.75h11.5M13 4.25l2.5 2.5-2.5 2.5M16 13.25H4.5M7 10.75l-2.5 2.5 2.5 2.5';
      Dots: ''; Dashed: ''),
    (Name: 'AddPage'; Size: 20;
      Lines: 'M14.25 9.25V6.75l-3-3h-5.5a1 1 0 0 0-1 1v10.5a1 1 0 0 0 1 1h3.5M14 12v4.5M11.7' +
        '5 14.25h4.5';
      Dots: ''; Dashed: ''),
    (Name: 'Watermark'; Size: 20;
      Lines: 'M10 3.5c2.5 3 4.25 5.25 4.25 7.75a4.25 4.25 0 0 1-8.5 0C5.75 8.75 7.5 6.5 10 3' +
        '.5z';
      Dots: ''; Dashed: ''),
    (Name: 'Hand'; Size: 24;
      Lines: 'M18 11V6a1.5 1.5 0 0 0-3 0v4M15 10V5a1.5 1.5 0 0 0-3 0v5M12 10V6a1.5 1.5 0' +
        ' 0 0-3 0v6M9 12v-1a1.5 1.5 0 0 0-3 0v4a6 6 0 0 0 6 6h2a5 5 0 0 0 5-5v-5a1.' +
        '5 1.5 0 0 0-3 0';
      Dots: ''; Dashed: ''),
    (Name: 'Sticky'; Size: 24;
      Lines: 'M4 4h16v10l-6 6H4zM14 20v-6h6';
      Dots: ''; Dashed: ''),
    (Name: 'Connector'; Size: 24;
      Lines: 'M5 19L18 6M10 6h8v8';
      Dots: ''; Dashed: ''),
    (Name: 'Sticker'; Size: 24;
      Lines: 'M12 3.5l2.4 4.9 5.4.8-3.9 3.8.9 5.4-4.8-2.5-4.8 2.5.9-5.4-3.9-3.8 5.4-.8z';
      Dots: ''; Dashed: ''),
    (Name: 'Template'; Size: 24;
      Lines: 'M5.5 4h13a2 2 0 0 1 2 2v12a2 2 0 0 1-2 2h-13a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2' +
        'zM3.5 9.5h17M10 9.5V20';
      Dots: ''; Dashed: ''),
    (Name: 'PdfPage'; Size: 24;
      Lines: 'M6 3h8l4 4v14H6zM14 3v4h4M9 13h6M9 16.5h4';
      Dots: ''; Dashed: ''),
    (Name: 'Minimap'; Size: 24;
      Lines: 'M5.5 4.5h13a2 2 0 0 1 2 2v11a2 2 0 0 1-2 2h-13a2 2 0 0 1-2-2v-11a2 2 0 0 1' +
        ' 2-2zM12 10h4.5a1 1 0 0 1 1 1v4.5a1 1 0 0 1-1 1H12a1 1 0 0 1-1-1V11a1 1 0 ' +
        '0 1 1-1z';
      Dots: ''; Dashed: ''),
    (Name: 'ImageCrop'; Size: 20;
      Lines: 'M6.25 2.75v10a1 1 0 0 0 1 1h10M2.75 6.25h10a1 1 0 0 1 1 1v10';
      Dots: ''; Dashed: ''),
    (Name: 'ImageTurn'; Size: 20;
      Lines: 'M15.75 10a5.75 5.75 0 1 1-1.7-4.05l1.7 1.7M15.75 3.75v4h-4';
      Dots: ''; Dashed: ''),
    (Name: 'ImageResize'; Size: 20;
      Lines: 'M3.75 8.25v-4.5h4.5M16.25 11.75v4.5h-4.5M3.75 3.75l5 5M16.25 16.25l-5-5';
      Dots: ''; Dashed: ''),
    (Name: 'ImageAdjust'; Size: 20;
      Lines: 'M4.25 6.25h5.5M13.75 6.25h2M4.25 13.75h2M10.25 13.75h5.5M11.75 4.5v3.5M8.2' +
        '5 12v3.5';
      Dots: ''; Dashed: ''),
    (Name: 'ImageCutout'; Size: 20;
      Lines: 'M10 10.25a3 3 0 1 0 0-6 3 3 0 0 0 0 6M4.5 16.25a5.5 5.5 0 0 1 11 0M2.75 5.' +
        '5v-2.75H5.5M17.25 5.5v-2.75H14.5';
      Dots: ''; Dashed: ''),
    (Name: 'ImageErase'; Size: 20;
      Lines: 'M8.25 16.25 3.9 11.9a1 1 0 0 1 0-1.4l6.6-6.6a1 1 0 0 1 1.4 0l4.2 4.2a1 1 0' +
        ' 0 1 0 1.4l-6.75 6.75zM7.25 7.25l5.5 5.5M8.25 16.25h8';
      Dots: ''; Dashed: ''),
    (Name: 'ImageText'; Size: 20;
      Lines: 'M4.25 6V4.25h11.5V6M10 4.25v11.5M7.75 15.75h4.5';
      Dots: ''; Dashed: ''),
    (Name: 'ImageArrow'; Size: 20;
      Lines: 'M4.25 15.75 15.75 4.25M9 4.25h6.75V11';
      Dots: ''; Dashed: ''),
    (Name: 'ImageBox'; Size: 20;
      Lines: 'M3.75 5.75h12.5v8.5H3.75z';
      Dots: ''; Dashed: ''),
    (Name: 'ImageNumber'; Size: 20;
      Lines: 'M10 16.75a6.75 6.75 0 1 0 0-13.5 6.75 6.75 0 0 0 0 13.5M8.5 8l1.75-1.25v6.' +
        '5';
      Dots: ''; Dashed: ''),
    (Name: 'ImagePen'; Size: 20;
      Lines: 'M4 16l.75-3.5 8.5-8.5a1.4 1.4 0 0 1 2 0l.75.75a1.4 1.4 0 0 1 0 2L7.5 15.25' +
        'zM11.75 5.5l2.75 2.75';
      Dots: ''; Dashed: ''),
    (Name: 'ImageMarker'; Size: 20;
      Lines: 'M7.5 10.5l5.25-6.75 3.5 3.5-6.75 5.25zM7.5 10.5 5.75 12.25l2 2L9.5 12.5M3.' +
        '75 16.75h12.5';
      Dots: ''; Dashed: ''),
    (Name: 'ImageMosaic'; Size: 20;
      Lines: 'M3.75 3.75h4.25v4.25H3.75zM12 3.75h4.25v4.25H12zM8 8h4v4H8zM3.75 12H8v4.25' +
        'H3.75zM12 12h4.25v4.25H12z';
      Dots: ''; Dashed: ''),
    (Name: 'ImageFaces'; Size: 20;
      Lines: 'M3.75 7V4.75a1 1 0 0 1 1-1H7M13 3.75h2.25a1 1 0 0 1 1 1V7M16.25 13v2.25a1 ' +
        '1 0 0 1-1 1H13M7 16.25H4.75a1 1 0 0 1-1-1V13M8 8.25v.5M12 8.25v.5M7.5 11.7' +
        '5a3.5 3.5 0 0 0 5 0';
      Dots: ''; Dashed: ''),
    (Name: 'ImageMany'; Size: 20;
      Lines: 'M6.75 3.75h9.5v9.5h-9.5zM3.75 6.75v9.5h9.5M6.75 11.25l2.75-2.75 2.25 2.25 ' +
        '1.5-1.5 3 3';
      Dots: ''; Dashed: ''),
    (Name: 'ImageInfo'; Size: 20;
      Lines: 'M10 16.75a6.75 6.75 0 1 0 0-13.5 6.75 6.75 0 0 0 0 13.5M10 9.25v4M10 6.75v' +
        '.01';
      Dots: ''; Dashed: ''),
    (Name: 'Left'; Size: 20;
      Lines: 'M12 4.75 6.75 10 12 15.25';
      Dots: ''; Dashed: ''),
    (Name: 'Right'; Size: 20;
      Lines: 'M8 4.75 13.25 10 8 15.25';
      Dots: ''; Dashed: ''),
    (Name: 'RotateLeft'; Size: 20;
      Lines: 'M4.25 4.25v4h4M4.25 8.25A6 6 0 1 1 4.5 12.5';
      Dots: ''; Dashed: ''),
    (Name: 'RotateRight'; Size: 20;
      Lines: 'M15.75 4.25v4h-4M15.75 8.25A6 6 0 1 0 15.5 12.5';
      Dots: ''; Dashed: ''),
    (Name: 'FlipAcross'; Size: 20;
      Lines: 'M10 3.25v13.5M7.25 5.75v8.5H3.25zM12.75 5.75v8.5h4z';
      Dots: ''; Dashed: ''),
    (Name: 'FlipDown'; Size: 20;
      Lines: 'M3.25 10h13.5M5.75 7.25h8.5V3.25zM5.75 12.75h8.5v4z';
      Dots: ''; Dashed: ''),
    (Name: 'ImageCopy'; Size: 20;
      Lines: 'M7.25 7.25h9v9h-9zM12.75 7.25v-3.5h-9v9h3.5';
      Dots: ''; Dashed: ''),
    (Name: 'ImagePaste'; Size: 20;
      Lines: 'M7.25 4.25h-2a1 1 0 0 0-1 1v10a1 1 0 0 0 1 1h9.5a1 1 0 0 0 1-1v-10a1 1 0 0' +
        ' 0-1-1h-2M7.25 3.25h5.5v2.5h-5.5zM10 8.5v5M7.5 11h5';
      Dots: ''; Dashed: ''),
    (Name: 'HtmlHeading'; Size: 20;
      Lines: 'M5 3.75v12.5M15 3.75v12.5M5 10h10';
      Dots: ''; Dashed: ''),
    (Name: 'HtmlParagraph'; Size: 20;
      Lines: 'M3.75 5h12.5M3.75 9.25h12.5M3.75 13.5h7.5';
      Dots: ''; Dashed: ''),
    (Name: 'HtmlButton'; Size: 20;
      Lines: 'M6.25 6.25h7.5a3.75 3.75 0 0 1 3.75 3.75v0a3.75 3.75 0 0 1 -3.75 3.75h-7.5' +
        'a3.75 3.75 0 0 1 -3.75 -3.75v0a3.75 3.75 0 0 1 3.75 -3.75zM6.88 10h6.25';
      Dots: ''; Dashed: ''),
    (Name: 'HtmlSection'; Size: 20;
      Lines: 'M4.38 3.12h11.25a1.25 1.25 0 0 1 1.25 1.25v11.25a1.25 1.25 0 0 1 -1.25 1.2' +
        '5h-11.25a1.25 1.25 0 0 1 -1.25 -1.25v-11.25a1.25 1.25 0 0 1 1.25 -1.25zM3.' +
        '12 7.5h13.75M6.25 11.25h7.5';
      Dots: ''; Dashed: ''),
    (Name: 'HtmlPreview'; Size: 20;
      Lines: 'M4.5 3.75h11a1.75 1.75 0 0 1 1.75 1.75v9a1.75 1.75 0 0 1 -1.75 1.75h-11a1.' +
        '75 1.75 0 0 1 -1.75 -1.75v-9a1.75 1.75 0 0 1 1.75 -1.75zM2.75 7.5h14.5';
      Dots: ''; Dashed: ''),
    (Name: 'HtmlSplit'; Size: 20;
      Lines: 'M4.5 3.75h11a1.75 1.75 0 0 1 1.75 1.75v9a1.75 1.75 0 0 1 -1.75 1.75h-11a1.' +
        '75 1.75 0 0 1 -1.75 -1.75v-9a1.75 1.75 0 0 1 1.75 -1.75zM10 3.75v12.5';
      Dots: ''; Dashed: ''),
    (Name: 'HtmlSliders'; Size: 20;
      Lines: 'M3.12 5.62h2.62M9.25 5.62h7.62M3.12 10h8.25M14.88 10h2M3.12 14.38h1.38M8 1' +
        '4.38h8.88M5.75 5.62a1.75 1.75 0 1 0 3.5 0a1.75 1.75 0 1 0 -3.5 0zM11.38 10' +
        'a1.75 1.75 0 1 0 3.5 0a1.75 1.75 0 1 0 -3.5 0zM4.5 14.38a1.75 1.75 0 1 0 3' +
        '.5 0a1.75 1.75 0 1 0 -3.5 0z';
      Dots: ''; Dashed: ''),
    (Name: 'HtmlPresent'; Size: 20;
      Lines: 'M5.62 4v12L15.62 10z';
      Dots: ''; Dashed: ''),
    (Name: 'Ai'; Size: 24;
      Lines: 'M7 3.5h10a3.5 3.5 0 0 1 3.5 3.5v7a3.5 3.5 0 0 1-3.5 3.5h-6l-4.2 3.4a.6.6 0 0 ' +
        '1-1-.5v-3.1A3.5 3.5 0 0 1 3.5 14V7A3.5 3.5 0 0 1 7 3.5zM14.6 10.5a2.6 2.6 0 0 1-5.2 ' +
        '0a2.6 2.6 0 0 1 5.2 0z';
      Dots: ''; Dashed: ''),
    (Name: 'Send'; Size: 16;
      Lines: 'M8 13V3M4 7l4-4 4 4';
      Dots: ''; Dashed: ''),
    (Name: 'Stop'; Size: 16;
      Lines: 'M5 4.5h6a.5.5 0 0 1 .5.5v6a.5.5 0 0 1-.5.5H5a.5.5 0 0 1-.5-.5V5a.5.5 0 0 1 .5-.5z';
      Dots: ''; Dashed: ''),
    (Name: 'Attach'; Size: 16;
      Lines: 'M11.8 7.2 6.8 12.2a2.5 2.5 0 0 1-3.5-3.5l5.4-5.4a1.7 1.7 0 0 1 2.4 2.4L6 10.8a.9' +
        '.9 0 0 1-1.3-1.3l4.3-4.3';
      Dots: ''; Dashed: ''));

{ Drawing }

function MixColor(First, Second: TColor; Amount: Double): TColor;

  function Part(Shift: Integer): Integer;
  var
    A, B: Integer;
  begin
    A := (First shr Shift) and $FF;
    B := (Second shr Shift) and $FF;
    Result := Round(A + (B - A) * Amount) shl Shift;
  end;

begin
  Result := TColor(Part(0) or Part(8) or Part(16));
end;

{ A part of an ellipse between two points. SVG gives its radius, and which of the four possible
  ways it takes. }
procedure AddArc(Path: TVectorPath; X1, Y1, Radius: Double; Large, Clockwise: Boolean;
  X2, Y2: Double);
var
  HalfX, HalfY, Half, Rise, CX, CY, Start, Sweep: Double;
begin
  HalfX := (X2 - X1) / 2;
  HalfY := (Y2 - Y1) / 2;
  Half := Sqrt(Sqr(HalfX) + Sqr(HalfY));
  if (Half = 0) or (Radius = 0) then
  begin
    Path.LineTo(X2, Y2);
    Exit;
  end;
  Radius := Max(Radius, Half);
  Rise := Sqrt(Max(0, Sqr(Radius) - Sqr(Half))) / Half;
  if Large = Clockwise then
    Rise := -Rise;
  CX := X1 + HalfX - HalfY * Rise;
  CY := Y1 + HalfY + HalfX * Rise;
  Start := RadToDeg(ArcTan2(Y1 - CY, X1 - CX));
  Sweep := RadToDeg(ArcTan2(Y2 - CY, X2 - CX)) - Start;
  if Clockwise and (Sweep < 0) then
    Sweep := Sweep + 360
  else if not Clockwise and (Sweep > 0) then
    Sweep := Sweep - 360;
  Path.Arc(CX, CY, Radius, Start, Sweep);
end;

procedure AddSvgPath(Path: TVectorPath; const Data: string);
var
  At: Integer;
  Command: Char;
  Relative: Boolean;
  X, Y, StartX, StartY, X1, Y1, X2, Y2, NewX, NewY, Radius: Double;
  { The last point that bends a curve, for the short forms }
  BendX, BendY: Double;
  Large, Clockwise: Boolean;
  Settings: TFormatSettings;

  procedure Skip;
  begin
    while (At <= Length(Data)) and (Data[At] in [' ', ',', #9, #10, #13]) do
      Inc(At);
  end;

  function Number: Double;
  var
    First: Integer;
    Point: Boolean;
  begin
    Skip;
    First := At;
    Point := False;
    if (At <= Length(Data)) and (Data[At] in ['-', '+']) then
      Inc(At);
    while (At <= Length(Data)) and ((Data[At] in ['0'..'9']) or (Data[At] = '.') and not Point) do
    begin
      Point := Point or (Data[At] = '.');
      Inc(At);
    end;
    Result := StrToFloat(Copy(Data, First, At - First), Settings);
  end;

  { Flags may stand without a space after them. }
  function Flag: Boolean;
  begin
    Skip;
    Result := Data[At] = '1';
    Inc(At);
  end;

  procedure Pair(out PX, PY: Double);
  begin
    PX := Number;
    PY := Number;
    if not Relative then Exit;
    PX := PX + X;
    PY := PY + Y;
  end;

begin
  Settings := DefaultFormatSettings;
  Settings.DecimalSeparator := '.';
  At := 1;
  Command := ' ';
  X := 0;
  Y := 0;
  StartX := 0;
  StartY := 0;
  BendX := 0;
  BendY := 0;
  while True do
  begin
    Skip;
    if At > Length(Data) then Break;
    if Data[At] in ['a'..'z', 'A'..'Z'] then
    begin
      Command := Data[At];
      Inc(At);
    end;
    Relative := Command in ['a'..'z'];
    case UpCase(Command) of
      'M':
        begin
          Pair(X, Y);
          Path.MoveTo(X, Y);
          StartX := X;
          StartY := Y;
          { More points after the first one are lines. }
          if Relative then
            Command := 'l'
          else
            Command := 'L';
        end;
      'L', 'H', 'V':
        begin
          NewX := X;
          NewY := Y;
          case UpCase(Command) of
            'L': Pair(NewX, NewY);
            'H': NewX := Number + Ord(Relative) * X;
            'V': NewY := Number + Ord(Relative) * Y;
          end;
          X := NewX;
          Y := NewY;
          Path.LineTo(X, Y);
        end;
      'C', 'S':
        begin
          X1 := 2 * X - BendX;
          Y1 := 2 * Y - BendY;
          if UpCase(Command) = 'C' then
            Pair(X1, Y1);
          Pair(X2, Y2);
          Pair(NewX, NewY);
          Path.CurveTo(X1, Y1, X2, Y2, NewX, NewY);
          X := NewX;
          Y := NewY;
          BendX := X2;
          BendY := Y2;
          Continue;
        end;
      'Q':
        begin
          Pair(X1, Y1);
          Pair(NewX, NewY);
          Path.CurveTo(X + (X1 - X) * 2 / 3, Y + (Y1 - Y) * 2 / 3, NewX + (X1 - NewX) * 2 / 3,
            NewY + (Y1 - NewY) * 2 / 3, NewX, NewY);
          X := NewX;
          Y := NewY;
        end;
      'A':
        begin
          Radius := Number;
          Number;
          Number;
          Large := Flag;
          Clockwise := Flag;
          Pair(NewX, NewY);
          AddArc(Path, X, Y, Radius, Large, Clockwise, NewX, NewY);
          X := NewX;
          Y := NewY;
        end;
      'Z':
        begin
          Path.Close;
          X := StartX;
          Y := StartY;
        end;
    else
      raise EConvertError.CreateFmt('Unknown command in a path: %s', [Command]);
    end;
    BendX := X;
    BendY := Y;
  end;
end;

procedure DrawLines(Canvas: TVectorCanvas; const Data: string; Color: TColor; Width: Double);
var
  Path: TVectorPath;
begin
  Path := TVectorPath.Create;
  try
    AddSvgPath(Path, Data);
    Canvas.FillColor := clNone;
    Canvas.StrokeColor := Color;
    Canvas.StrokeWidth := Width;
    Canvas.DrawPath(Path);
  finally
    Path.Free;
  end;
end;

procedure FillShape(Canvas: TVectorCanvas; const Data: string; Color: TColor;
  Border: TColor = clNone; Width: Double = 0);
var
  Path: TVectorPath;
begin
  Path := TVectorPath.Create;
  try
    AddSvgPath(Path, Data);
    Canvas.FillColor := Color;
    Canvas.StrokeColor := Border;
    Canvas.StrokeWidth := Width;
    Canvas.DrawPath(Path);
  finally
    Path.Free;
  end;
end;

procedure FillCircle(Canvas: TVectorCanvas; X, Y, Radius: Double; Color: TColor);
begin
  DrawBox(Canvas, X - Radius, Y - Radius, 2 * Radius, 2 * Radius, Radius, Color);
end;

procedure DrawBox(Canvas: TVectorCanvas; X, Y, Width, Height, Radius: Double; Fill: TColor;
  Border: TColor; LineWidth: Double);
var
  Path: TVectorPath;
  Half: Double;
begin
  Path := TVectorPath.Create;
  try
    Half := 0;
    if Border <> clNone then
      Half := LineWidth / 2;
    if Radius > 0 then
      Path.RoundRect(X + Half, Y + Half, Width - 2 * Half, Height - 2 * Half,
        Min(Max(0.01, Radius - Half), Min(Width, Height) / 2 - Half))
    else
      Path.Rectangle(X + Half, Y + Half, Width - 2 * Half, Height - 2 * Half);
    Canvas.FillColor := Fill;
    Canvas.StrokeColor := Border;
    Canvas.StrokeWidth := LineWidth;
    Canvas.DrawPath(Path);
  finally
    Path.Free;
  end;
end;

procedure DrawCorners(Canvas: TVectorCanvas; X, Y, Width, Height, Radius: Double; Outside,
  Border: TColor);

  procedure Corner(CX, CY: Double; DX, DY, Angle: Integer);
  var
    Path: TVectorPath;
  begin
    Path := TVectorPath.Create;
    try
      { A little further out, or a line of the picture stays at the edge }
      Path.MoveTo(CX + DX * (Radius + 1), CY + DY * (Radius + 1));
      if DX = DY then
        Path.LineTo(CX + DX * (Radius + 1), CY)
      else
        Path.LineTo(CX, CY + DY * (Radius + 1));
      Path.Arc(CX, CY, Radius, Angle, 90);
      if DX = DY then
        Path.LineTo(CX, CY + DY * (Radius + 1))
      else
        Path.LineTo(CX + DX * (Radius + 1), CY);
      Path.Close;
      Canvas.FillColor := Outside;
      Canvas.StrokeColor := clNone;
      Canvas.DrawPath(Path);
    finally
      Path.Free;
    end;
  end;

begin
  Corner(X + Width - Radius, Y + Height - Radius, 1, 1, 0);
  Corner(X + Radius, Y + Height - Radius, -1, 1, 90);
  Corner(X + Radius, Y + Radius, -1, -1, 180);
  Corner(X + Width - Radius, Y + Radius, 1, -1, 270);
  if Border <> clNone then
    DrawBox(Canvas, X, Y, Width, Height, Radius, clNone, Border);
end;

procedure DrawLabel(Canvas: TVectorCanvas; X, Middle: Double; const Text: string; Size: Double;
  Color: TColor; Bold: Boolean);
begin
  if Text = '' then Exit;
  Canvas.FontSize := Size;
  Canvas.Font.Color := Color;
  Canvas.Font.Style := [];
  if Bold then
    Canvas.Font.Style := [fsBold];
  Canvas.DrawText(X, Middle + Size * 0.36, Text);
end;

{ Draws on a grid of its own at a place of the canvas }
procedure MoveTo(Canvas: TVectorCanvas; X, Y, Scale: Double);
begin
  Canvas.OffsetX := Canvas.MapX(X);
  Canvas.OffsetY := Canvas.MapY(Y);
  Canvas.Scale := Canvas.Scale * Scale;
end;

function FindIcon(const Name: string): Integer;
var
  I: Integer;
begin
  for I := 0 to High(Icons) do
    if Icons[I].Name = Name then Exit(I);
  Result := -1;
end;

function IconSize(const Name: string): Integer;
var
  Index: Integer;
begin
  Index := FindIcon(Name);
  Result := 20;
  if Index >= 0 then
    Result := Min(20, Icons[Index].Size);
end;

procedure DrawIcon(Canvas: TVectorCanvas; const Name: string; X, Y: Double; Color: TColor);
var
  Index: Integer;
  OldX, OldY, OldScale, Wide: Double;
begin
  Index := FindIcon(Name);
  if Index < 0 then Exit;
  OldX := Canvas.OffsetX;
  OldY := Canvas.OffsetY;
  OldScale := Canvas.Scale;
  Wide := 1.5 * Icons[Index].Size / IconSize(Name);
  MoveTo(Canvas, X, Y, 1.5 / Wide);
  DrawLines(Canvas, Icons[Index].Lines, Color, Wide);
  if Icons[Index].Dots <> '' then
    FillShape(Canvas, Icons[Index].Dots, Color);
  if Icons[Index].Dashed <> '' then
  begin
    Canvas.SetDash([2.5, 2]);
    DrawLines(Canvas, Icons[Index].Dashed, Color, Wide);
    Canvas.SetDash([]);
  end;
  Canvas.OffsetX := OldX;
  Canvas.OffsetY := OldY;
  Canvas.Scale := OldScale;
end;

procedure DrawFileIcon(Canvas: TVectorCanvas; const Kind: string; X, Y, Size: Double);
const
  Page = 'M74 16H182A30 30 0 0 1 212 46V210A30 30 0 0 1 182 240H74A30 30 0 0 1 44 210V46' +
    'A30 30 0 0 1 74 16Z';
  Body = 'M44 100H212V210A30 30 0 0 1 182 240H74A30 30 0 0 1 44 210Z';
  Ink = TColor($2A170F);
var
  Color: TColor;
  OldX, OldY, OldScale: Double;
begin
  OldX := Canvas.OffsetX;
  OldY := Canvas.OffsetY;
  OldScale := Canvas.Scale;
  MoveTo(Canvas, X, Y, Size / 256);
  Color := TColor($94847B);
  if Kind = 'mindmap' then
    Color := TColor($863FD2)
  else if Kind = 'markdown' then
    Color := TColor($5E4B3E)
  else if Kind = 'diagram' then
    Color := TColor($129A7A)
  else if Kind = 'sheet' then
    Color := TColor($689B13)
  else if Kind = 'word' then
    Color := TColor($D1534B)
  else if Kind = 'slide' then
    Color := TColor($1C3EC4)
  else if Kind = 'hwp' then
    Color := TColor($C48F0A)
  else if Kind = 'pdf' then
    Color := TColor($3B3BD9)
  else if Kind = 'epub' then
    Color := TColor($2E5B9A)
  else if Kind = 'board' then
    Color := TColor($9AA312)
  else if Kind = 'image' then
    Color := TColor($2C9E5A)
  else if Kind = 'html' then
    Color := TColor($D64B8A);
  FillShape(Canvas, Page, clWhite);
  FillShape(Canvas, Body, Color);
  DrawLines(Canvas, 'M78 58H152', MixColor(clWhite, Color, 0.55), 10);
  { Not so thin that a small sheet loses its upper half on a white ground }
  DrawLines(Canvas, Page, MixColor(clWhite, Ink, 0.22), Max(4, 0.75 * 256 / Size));
  if Kind = 'mindmap' then
  begin
    DrawLines(Canvas, 'M102.8 166C128 166 128 141.68 153.2 141.68M102.8 166C128 166 128 190.32 ' +
      '153.2 190.32', clWhite, 10.4);
    FillCircle(Canvas, 102.8, 166, 14.28, clWhite);
    FillCircle(Canvas, 153.2, 141.68, 10.92, clWhite);
    FillCircle(Canvas, 153.2, 190.32, 10.92, clWhite);
  end
  else if Kind = 'markdown' then
    DrawLines(Canvas, 'M119.6 131.04L111.2 200.96M149.84 131.04L141.44 200.96M92.72 153.08' +
      'H166.64M89.36 178.92H163.28', clWhite, 13)
  else if Kind = 'diagram' then
  begin
    DrawBox(Canvas, 108.68, 129.52, 38.64, 22.8, 6.5, clWhite);
    DrawBox(Canvas, 86, 179.68, 33.6, 22.8, 6.5, clWhite);
    DrawBox(Canvas, 136.4, 179.68, 33.6, 22.8, 6.5, clWhite);
    DrawLines(Canvas, 'M128 152.32V166M102.8 179.68V166H153.2V179.68', clWhite, 9.1);
  end
  else if Kind = 'sheet' then
  begin
    DrawBox(Canvas, 86, 128, 38, 34, 6.5, clWhite);
    DrawBox(Canvas, 86, 170, 38, 34, 6.5, clWhite);
    DrawBox(Canvas, 132, 128, 38, 34, 6.5, clWhite);
    DrawBox(Canvas, 132, 170, 38, 34, 6.5, clWhite);
  end
  else if Kind = 'word' then
  begin
    DrawLines(Canvas, 'M91.04 140.16H138.08', clWhite, 16.25);
    DrawLines(Canvas, 'M91.04 166H164.96M91.04 191.84H151.52', clWhite, 13);
  end
  else if Kind = 'slide' then
  begin
    DrawBox(Canvas, 84, 128, 88, 60, 8, clNone, clWhite, 11);
    DrawLines(Canvas, 'M128 190V206M106 207H150', clWhite, 11);
  end
  else if Kind = 'hwp' then
    { The first letters of "한글" in one, as thick lines }
    DrawLines(Canvas, 'M93.4 137.6H128Q128 176 96 193.6M149.4 124V207M149.4 170.6H167', clWhite,
      11.6)
  else if Kind = 'pdf' then
  begin
    DrawLines(Canvas, 'M91.04 138.64H164.96M91.04 162.96H144.8M91.04 187.28H119.6', clWhite, 13);
    FillCircle(Canvas, 155.72, 189.72, 14.28, clWhite);
  end
  else if Kind = 'epub' then
  begin
    FillShape(Canvas, 'M87.68 143.2Q107 132.56 124.64 140.16V199.44Q107 191.84 87.68 200.96Z',
      clWhite);
    FillShape(Canvas, 'M168.32 143.2Q149 132.56 131.36 140.16V199.44Q149 191.84 168.32 200.96Z',
      clWhite);
    DrawLines(Canvas, 'M96.08 159.92L116.24 156.88M139.76 156.88L159.92 159.92M96.08 175.12' +
      'L116.24 172.08M139.76 172.08L159.92 175.12', Color, 7.8);
  end
  else if Kind = 'board' then
  begin
    DrawBox(Canvas, 89.4, 131, 35.3, 31.9, 7, clWhite);
    DrawBox(Canvas, 133, 135.6, 31.9, 22.8, 7, clWhite);
    DrawLines(Canvas, 'M92.7 191.8C112.9 170.6 138.1 201 165 176.6', clWhite, 11);
  end
  else if Kind = 'image' then
  begin
    DrawBox(Canvas, 86, 135.6, 84, 60.8, 11.7, clWhite);
    FillShape(Canvas, 'M96.1 187.3L121.3 161.4L138.1 176.6L148.2 169L159.9 187.3Z', Color);
    FillCircle(Canvas, 146.5, 150.8, 6.7, Color);
  end
  else if Kind = 'html' then
    DrawLines(Canvas, 'M111.2 143.2L89.4 166L111.2 188.8M144.8 143.2L166.6 166L144.8 188.8' +
      'M134.7 137.1L121.3 194.9', clWhite, 11)
  else
    DrawLines(Canvas, 'M91.04 143.2H164.96M91.04 166H164.96M91.04 188.8H136.4', clWhite, 11);
  Canvas.OffsetX := OldX;
  Canvas.OffsetY := OldY;
  Canvas.Scale := OldScale;
end;

procedure DrawAppMark(Canvas: TVectorCanvas; X, Y, Size: Double);
var
  OldX, OldY, OldScale: Double;
  Roof: TVectorPath;
begin
  OldX := Canvas.OffsetX;
  OldY := Canvas.OffsetY;
  OldScale := Canvas.Scale;
  { studio/brand/app-icon-small.svg of arti-office }
  MoveTo(Canvas, X, Y, Size / 26);
  DrawBox(Canvas, 0, 0, 26, 26, 5.85, UiAccent);
  Roof := TVectorPath.Create;
  try
    Roof.MoveTo(13, 4);
    Roof.LineTo(22, 9);
    Roof.LineTo(4, 9);
    Roof.Close;
    Canvas.FillColor := clWhite;
    Canvas.StrokeColor := clNone;
    Canvas.DrawPath(Roof);
  finally
    Roof.Free;
  end;
  DrawBox(Canvas, 4, 11, 3, 7, 0, clWhite);
  DrawBox(Canvas, 19, 11, 3, 7, 0, clWhite);
  DrawBox(Canvas, 9, 11, 8, 7, 0, TColor($20B0FF));
  DrawBox(Canvas, 4, 20, 18, 2, 0, clWhite);
  Canvas.OffsetX := OldX;
  Canvas.OffsetY := OldY;
  Canvas.Scale := OldScale;
end;

{ TUiPart }

function TUiPart.CanClick: Boolean;
begin
  Result := Assigned(OnClick) or Assigned(OnDblClick) or Assigned(OnMenu) or (Item <> nil) or
    Assigned(OnSlide) or Assigned(OnSlideEnd);
end;

function TUiPart.ValueText: string;
var
  Dot: TFormatSettings;
begin
  Dot := DefaultFormatSettings;
  Dot.DecimalSeparator := '.';
  Result := FloatToStrF(Value, ffGeneral, 6, 0, Dot) + Suffix;
end;

function TUiPart.IsEnabled: Boolean;
begin
  Result := Enabled;
  if Item <> nil then
    Result := Item.Enabled;
end;

function TUiPart.IsChecked: Boolean;
begin
  Result := Checked;
  if Item <> nil then
    Result := Item.Checked;
end;

function TUiPart.IsHot: Boolean;
begin
  Result := (FSurface.FHot = Self) and IsEnabled;
end;

function TUiPart.IsPressed: Boolean;
begin
  Result := IsHot and (FSurface.FPressed = Self);
end;

function TUiPart.IsUnder: Boolean;
begin
  Result := Contains(FSurface.FMouseX, FSurface.FMouseY);
end;

function TUiPart.Contains(AX, AY: Double): Boolean;
begin
  if not Fixed then
  begin
    if (AY < FSurface.FFixedHeight) or (AY >= FSurface.Height - FSurface.FFixedBottom) then
      Exit(False);
    AY := AY + FSurface.FScroll;
  end;
  Result := (AX >= X) and (AX < X + Width) and (AY >= Y) and (AY < Y + Height);
end;

{ TOfficeSurface }

constructor TOfficeSurface.Create(AOwner: TComponent);
begin
  FParts := TObjectList.Create(True);
  inherited Create(AOwner);
  ControlStyle := [csCaptureMouse, csClickEvents, csDoubleClicks];
  FBackground := UiSurface;
  FKeyPart := -1;
  FMouseX := -1;
  FMouseY := -1;
  Font.Color := UiText;
end;

destructor TOfficeSurface.Destroy;
begin
  FParts.Free;
  inherited Destroy;
end;

function TOfficeSurface.GetPart(Index: Integer): TUiPart;
begin
  Result := TUiPart(FParts[Index]);
end;

function TOfficeSurface.GetPartCount: Integer;
begin
  Result := FParts.Count;
end;

procedure TOfficeSurface.ClearParts;
begin
  { The one whose click makes the parts anew is needed until that is done. }
  if (FKept <> nil) and (FParts.IndexOf(FKept) >= 0) then
    FParts.Extract(FKept);
  FHot := nil;
  FPressed := nil;
  FParts.Clear;
end;

function TOfficeSurface.AddPart(Kind: TUiPartKind; X, Y, Width, Height: Double;
  const Caption: string): TUiPart;
begin
  Result := TUiPart.Create;
  FParts.Add(Result);
  Result.FSurface := Self;
  Result.Kind := Kind;
  Result.X := X;
  Result.Y := Y;
  Result.Width := Width;
  Result.Height := Height;
  Result.Caption := Caption;
  Result.Size := 13;
  Result.Color := UiText;
  Result.Enabled := True;
end;

function TOfficeSurface.AddText(X, Y, Width: Double; const Caption: string; Size: Double;
  Color: TColor; Bold: Boolean): TUiPart;
begin
  Result := AddPart(upText, X, Y, Width, Ceil(Size * 1.5), Caption);
  Result.Size := Size;
  Result.Color := Color;
  Result.Bold := Bold;
end;

function TOfficeSurface.AddSlider(X, Y, Width: Double; const Caption: string; Value, Low, High,
  Step: Double; const Suffix: string): TUiPart;
begin
  Result := AddPart(upSlider, X, Y, Width, 40, Caption);
  Result.Value := Value;
  Result.Low := Low;
  Result.High := High;
  Result.Step := Step;
  Result.Suffix := Suffix;
  Result.Size := 12;
  Result.Color := UiSecondary;
end;

function TOfficeSurface.AddWrapped(X, Y, Width: Double; const Caption: string; Size: Double;
  Color: TColor): Double;
var
  Words: TStringList;
  Line: string;
  I: Integer;
begin
  Result := Y;
  Line := '';
  Words := TStringList.Create;
  try
    Words.StrictDelimiter := True;
    Words.Delimiter := ' ';
    Words.DelimitedText := Caption;
    for I := 0 to Words.Count - 1 do
    begin
      if (Line <> '') and (WidthOf(Line + ' ' + Words[I], Size) > Width) then
      begin
        AddText(X, Result, Width, Line, Size, Color);
        Result := Result + Ceil(Size * 1.5);
        Line := '';
      end;
      if Line <> '' then
        Line := Line + ' ';
      Line := Line + Words[I];
    end;
    AddText(X, Result, Width, Line, Size, Color);
    Result := Result + Ceil(Size * 1.5);
  finally
    Words.Free;
  end;
end;

procedure TOfficeSurface.Arrange;
begin
end;

procedure TOfficeSurface.Renew;
var
  I: Integer;
begin
  if csDestroying in ComponentState then Exit;
  if FIsSliding then
  begin
    FWaitsToRenew := True;
    Exit;
  end;
  ClearParts;
  Arrange;
  { What the tip was about may be gone. }
  Hint := '';
  FScroll := EnsureRange(FScroll, 0, Max(0, FContentHeight - Height));
  for I := FParts.Count - 1 downto 0 do
    if Parts[I].CanClick and Parts[I].Contains(FMouseX, FMouseY) then
    begin
      FHot := Parts[I];
      Hint := FHot.Hint;
      Break;
    end;
  ShowHint := Hint <> '';
  Invalidate;
end;

procedure TOfficeSurface.Resize;
begin
  inherited Resize;
  Renew;
end;

procedure TOfficeSurface.SetScroll(Value: Double);
begin
  Value := EnsureRange(Value, 0, Max(0, FContentHeight - Height));
  if Value = FScroll then Exit;
  FScroll := Value;
  Invalidate;
end;

function TOfficeSurface.WidthOf(const Text: string; Size: Double; Bold: Boolean): Double;
var
  Measure: TVectorCanvas;
begin
  Measure := TVectorCanvas.Create(Canvas);
  try
    Measure.Font := Font;
    if Bold then
      Measure.Font.Style := [fsBold];
    Measure.FontSize := Size;
    Result := Measure.TextWidth(Text);
  finally
    Measure.Free;
  end;
end;

function TOfficeSurface.Fit(const Text: string; Room, Size: Double; Bold: Boolean): string;
var
  Low, High, Middle: Integer;
  Wide: UnicodeString;
begin
  Result := Text;
  if (Text = '') or (WidthOf(Text, Size, Bold) <= Room) then Exit;
  Wide := UTF8Decode(Text);
  Low := 0;
  High := Length(Wide) - 1;
  while Low < High do
  begin
    Middle := (Low + High + 1) div 2;
    if WidthOf(UTF8Encode(Copy(Wide, 1, Middle)) + '…', Size, Bold) <= Room then
      Low := Middle
    else
      High := Middle - 1;
  end;
  { Not in the middle of a letter outside the first plane }
  if (Low > 0) and (Wide[Low] >= #$D800) and (Wide[Low] < #$DC00) then
    Dec(Low);
  Result := UTF8Encode(Copy(Wide, 1, Low)) + '…';
end;

procedure TOfficeSurface.DrawBack(ACanvas: TVectorCanvas);
begin
  DrawBox(ACanvas, 0, 0, Width, Height, 0, FBackground);
end;

procedure TOfficeSurface.DrawFixed(ACanvas: TVectorCanvas);
begin
end;

procedure TOfficeSurface.Draw(ACanvas: TVectorCanvas);

  { Whether the field with the letters in this part has the keyboard }
  function HoldsFocus(Part: TUiPart): Boolean;
  var
    I: Integer;
    Field: TControl;
    Top: Double;
  begin
    Result := False;
    Top := Part.Y;
    if not Part.Fixed then
      Top := Top - FScroll;
    for I := 0 to ControlCount - 1 do
    begin
      Field := Controls[I];
      if Field.Visible and (Field is TWinControl) and TWinControl(Field).Focused and
        (Field.Left + 1 >= Part.X) and (Field.Left < Part.X + Part.Width) and
        (Field.Top + 1 >= Top) and (Field.Top < Top + Part.Height) then
        Exit(True);
    end;
  end;

  { Where the keyboard is }
  procedure DrawRing(Part: TUiPart);
  begin
    if Part.Kind = upSwitch then
      DrawBox(ACanvas, Part.X - 3, Part.Y + Part.Height / 2 - 12, UiSwitchWidth + 6, 24, 12,
        clNone, UiAccent, 2)
    else
      DrawBox(ACanvas, Part.X - 1, Part.Y - 1, Part.Width + 2, Part.Height + 2, 8, clNone,
        UiAccent, 2);
  end;

  procedure DrawPart(Part: TUiPart);
  var
    Fill, Border, Ink: TColor;
    Left, Middle, Room, Radius: Double;
    Shown: string;
  begin
    if (Part.Host <> nil) and not Part.IsChecked and not Part.Host.IsUnder and
      (KeyPart <> Part) then Exit;
    if Part.Kind = upCustom then
    begin
      if Assigned(Part.OnDraw) then
        Part.OnDraw(ACanvas, Part);
      Exit;
    end;
    Middle := Part.Y + Part.Height / 2;
    Fill := clNone;
    Border := clNone;
    Ink := Part.Color;
    Radius := 6;
    { The larger buttons of dialogs are rounder. Those in one row are alike. }
    if Part.Height >= 32 then
      Radius := 8;
    case Part.Kind of
      upLine:
        begin
          DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, 0, Part.Color);
          Exit;
        end;
      upFrame, upField:
        begin
          Fill := UiSurface;
          Border := UiBorder;
          if Part.Kind = upField then
            Border := UiBorderStrong
          else
            Radius := 8;
        end;
      upTool, upQuick:
        begin
          Radius := 6;
          if Part.IsChecked then
          begin
            Fill := UiAccentSoft;
            Ink := UiAccentDark;
          end
          else if Part.IsPressed then
            Fill := UiHoverStrong
          else if Part.IsHot then
            Fill := UiHover;
        end;
      upOutline, upDrop:
        begin
          Fill := UiSurface;
          Border := UiBorderStrong;
          if Part.IsChecked then
          begin
            Fill := UiAccentSoft;
            Border := UiAccentSoft;
            Ink := UiAccentDark;
          end
          else if Part.IsPressed then
            Fill := UiHoverStrong
          else if Part.IsHot then
            Fill := UiHover;
        end;
      upFilled:
        begin
          Fill := UiFilled;
          Ink := clWhite;
          if Part.IsPressed then
            Fill := clBlack
          else if Part.IsHot then
            Fill := UiFilledHover;
        end;
      upPill:
        begin
          Fill := UiSurface;
          Border := UiBorder;
          Ink := UiSecondary;
          Radius := Part.Height / 2;
          if Part.IsChecked then
          begin
            Fill := UiAccentSoft;
            Border := UiAccentSoft;
            Ink := UiAccentDark;
          end
          else if Part.IsPressed then
            Fill := UiHoverStrong
          else if Part.IsHot then
            Fill := UiHover;
        end;
      upIcon:
        if Part.IsPressed then
          Fill := UiBorderStrong
        else if Part.IsHot then
          Fill := UiHoverStrong;
    end;
    if not Part.IsEnabled then
    begin
      { A filled button that waits for something steps back. }
      if Part.Kind = upFilled then
      begin
        Fill := UiHoverStrong;
        Ink := UiTertiary;
      end
      else
        Ink := MixColor(UiSurface, Ink, 0.4);
    end;
    if (Fill <> clNone) or (Border <> clNone) then
      DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, Radius, Fill, Border);
    if (Part.Kind = upField) and HoldsFocus(Part) then
      DrawBox(ACanvas, Part.X, Part.Y, Part.Width, Part.Height, Radius, clNone, UiAccent, 2);
    if Part.Kind = upSlider then
    begin
      Shown := Part.ValueText;
      DrawLabel(ACanvas, Part.X, Part.Y + 9, Part.Caption, Part.Size, Ink);
      DrawLabel(ACanvas, Part.X + Part.Width - WidthOf(Shown, Part.Size), Part.Y + 9, Shown,
        Part.Size, Ink);
      Middle := Part.Y + 28;
      { The knob stays inside. A track with zero in the middle is filled from there. }
      Room := Part.Width - 14;
      Left := Part.X + 7 + Room * (EnsureRange(Part.Value, Part.Low, Part.High) - Part.Low) /
        (Part.High - Part.Low);
      Radius := Part.X + 7;
      if (Part.Low < 0) and (Part.High > 0) then
        Radius := Radius - Room * Part.Low / (Part.High - Part.Low);
      Fill := UiAccent;
      if not Part.IsEnabled then
        Fill := MixColor(UiSurface, Fill, 0.4);
      DrawBox(ACanvas, Part.X, Middle - 2, Part.Width, 4, 2, UiBorderStrong);
      if Left <> Radius then
        DrawBox(ACanvas, Min(Left, Radius), Middle - 2, Abs(Left - Radius), 4, 2, Fill);
      FillCircle(ACanvas, Left, Middle, 7, Fill);
      FillCircle(ACanvas, Left, Middle, 5, UiSurface);
      Exit;
    end;
    if Part.Kind = upSwitch then
    begin
      { Dark enough to be told from the ground when it is off }
      Fill := UiSwitchOff;
      Left := Part.X + 9;
      if Part.IsChecked then
      begin
        Fill := UiAccent;
        Left := Part.X + UiSwitchWidth - 9;
      end;
      if Part.IsPressed then
        Fill := MixColor(Fill, UiText, 0.15);
      if not Part.IsEnabled then
        Fill := MixColor(UiSurface, Fill, 0.4);
      DrawBox(ACanvas, Part.X, Middle - 9, UiSwitchWidth, 18, 9, Fill);
      FillCircle(ACanvas, Left, Middle, 7, UiSurface);
      DrawLabel(ACanvas, Part.X + UiSwitchText, Middle, Part.Caption, Part.Size, Ink);
      Exit;
    end;
    { The sign, the words, or both next to each other in the middle }
    Left := Part.X;
    Room := Part.Width;
    if Part.Kind in [upQuick, upOutline, upFilled, upPill] then
      Room := Room - 16
    else if Part.Kind = upDrop then
    begin
      Left := Left + 8;
      Room := Room - 30;
      DrawIcon(ACanvas, 'Down', Part.X + Part.Width - 20, Middle - 6, Ink);
    end;
    if (Part.Icon <> '') and (Part.Caption <> '') then
      Room := Room - IconSize(Part.Icon) - 6;
    Shown := Fit(Part.Caption, Room, Part.Size, Part.Bold);
    if Part.Center or (Part.Kind in [upIcon, upTool, upQuick, upOutline, upFilled, upPill]) then
    begin
      Room := 0;
      if Shown <> '' then
        Room := WidthOf(Shown, Part.Size, Part.Bold);
      if Part.Icon <> '' then
        Room := Room + IconSize(Part.Icon) + 6 * Ord(Shown <> '');
      Left := Part.X + (Part.Width - Room) / 2;
    end;
    if Part.Icon <> '' then
    begin
      DrawIcon(ACanvas, Part.Icon, Left, Middle - IconSize(Part.Icon) / 2, Ink);
      Left := Left + IconSize(Part.Icon) + 6;
    end;
    DrawLabel(ACanvas, Left, Middle, Shown, Part.Size, Ink, Part.Bold);
  end;

var
  I: Integer;
  OldY, Bar, Room: Double;
begin
  ACanvas.Font := Font;
  DrawBack(ACanvas);
  OldY := ACanvas.OffsetY;
  ACanvas.OffsetY := ACanvas.MapY(-FScroll);
  for I := 0 to FParts.Count - 1 do
    if not Parts[I].Fixed and (Parts[I].Y + Parts[I].Height >= FScroll) and
      (Parts[I].Y <= FScroll + Height) then
      DrawPart(Parts[I]);
  ACanvas.OffsetY := OldY;
  DrawFixed(ACanvas);
  for I := 0 to FParts.Count - 1 do
    if Parts[I].Fixed then
      DrawPart(Parts[I]);
  if Focused and (KeyPart <> nil) then
  begin
    if not KeyPart.Fixed then
      ACanvas.OffsetY := ACanvas.MapY(-FScroll);
    DrawRing(KeyPart);
    ACanvas.OffsetY := OldY;
  end;
  { Shows that there is more }
  Room := Height - FFixedHeight - FFixedBottom;
  if (FContentHeight > Height) and (Room > 30) then
  begin
    Bar := Max(24, Room * Room / (FContentHeight - FFixedHeight - FFixedBottom));
    DrawBox(ACanvas, Width - FRightGap - 7, FFixedHeight + 2 + (Room - Bar - 4) * FScroll /
      (FContentHeight - Height), 4, Bar, 2, UiBorderStrong);
  end;
end;

procedure TOfficeSurface.Paint;
var
  Drawing: TVectorCanvas;
begin
  Drawing := TVectorCanvas.Create(Canvas);
  try
    Draw(Drawing);
  finally
    Drawing.Free;
  end;
end;

procedure TOfficeSurface.Point(X, Y: Integer);
var
  I: Integer;
  Found: TUiPart;
begin
  FMouseX := X;
  FMouseY := Y;
  Found := nil;
  for I := FParts.Count - 1 downto 0 do
    if Parts[I].CanClick and Parts[I].Contains(X, Y) then
    begin
      Found := Parts[I];
      Break;
    end;
  if Found = FHot then Exit;
  FHot := Found;
  if Found <> nil then
    Hint := Found.Hint
  else
    Hint := '';
  ShowHint := Hint <> '';
  Invalidate;
end;

procedure TOfficeSurface.MouseLeave;
begin
  inherited MouseLeave;
  Point(-1, -1);
end;

procedure TOfficeSurface.MouseMove(Shift: TShiftState; X, Y: Integer);
begin
  inherited MouseMove(Shift, X, Y);
  if FIsSliding then
    Slide(X)
  else
    Point(X, Y);
end;

{ The value of the slider under the hand }
procedure TOfficeSurface.Slide(X: Integer);
var
  Part: TUiPart;
  Next: Double;
begin
  Part := FPressed;
  Next := Part.Low + EnsureRange((X - Part.X - 7) / (Part.Width - 14), 0, 1) * (Part.High -
    Part.Low);
  Next := EnsureRange(Part.Low + Round((Next - Part.Low) / Part.Step) * Part.Step, Part.Low,
    Part.High);
  if SameValue(Next, Part.Value, Part.Step / 1000) then Exit;
  Part.Value := Next;
  Invalidate;
  if Assigned(Part.OnSlide) then
    Part.OnSlide(Part);
end;

procedure TOfficeSurface.SlidePart(Part: TUiPart; Value: Double);
begin
  if (Part = nil) or not Part.IsEnabled then Exit;
  FIsSliding := True;
  try
    Part.Value := EnsureRange(Value, Part.Low, Part.High);
    if Assigned(Part.OnSlide) then
      Part.OnSlide(Part);
    if Assigned(Part.OnSlideEnd) then
      Part.OnSlideEnd(Part);
  finally
    FIsSliding := False;
  end;
  if FWaitsToRenew then
  begin
    FWaitsToRenew := False;
    Renew;
  end;
end;

procedure TOfficeSurface.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
begin
  inherited MouseDown(Button, Shift, X, Y);
  Point(X, Y);
  FPressed := FHot;
  if (FHot <> nil) and (FHot.Kind = upSlider) and (Button = mbLeft) then
  begin
    FIsSliding := True;
    Slide(X);
  end;
  { The ring is for the keyboard. }
  FKeyPart := -1;
  if FPressed <> nil then
    Invalidate;
  if (FHot = nil) and FDragsWindow and (Button = mbLeft) and HandleAllocated then
    Widget.PressTitleBar;
end;

procedure TOfficeSurface.ClickPart(Part: TUiPart);
begin
  if (Part = nil) or not Part.IsEnabled then Exit;
  FKept := Part;
  try
    if Part.Item <> nil then
      Part.Item.Click
    else if Assigned(Part.OnClick) then
      Part.OnClick(Part);
  finally
    { No longer in the list when the click has made the parts anew }
    if FParts.IndexOf(Part) < 0 then
      Part.Free;
    FKept := nil;
  end;
  Invalidate;
end;

procedure TOfficeSurface.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  Part: TUiPart;
begin
  inherited MouseUp(Button, Shift, X, Y);
  Part := FPressed;
  FPressed := nil;
  if FIsSliding then
  begin
    try
      if Assigned(Part.OnSlideEnd) then
        Part.OnSlideEnd(Part);
    finally
      FIsSliding := False;
    end;
    if FWaitsToRenew then
    begin
      FWaitsToRenew := False;
      Renew;
    end;
    Exit;
  end;
  Point(X, Y);
  if Part <> nil then
    Invalidate;
  if (Part = nil) or (Part <> FHot) then Exit;
  if Button = mbLeft then
    ClickPart(Part)
  else if (Button = mbRight) and Assigned(Part.OnMenu) then
    Part.OnMenu(Part);
end;

procedure TOfficeSurface.DblClick;
begin
  inherited DblClick;
  if (FHot <> nil) and Assigned(FHot.OnDblClick) then
    FHot.OnDblClick(FHot);
end;

function TOfficeSurface.DoMouseWheel(Shift: TShiftState; WheelDelta: Integer;
  MousePos: TPoint): Boolean;
begin
  Result := FContentHeight > Height;
  if Result then
    Scroll := Scroll - WheelDelta / 2;
end;

function TOfficeSurface.FindPart(const Text: string): TUiPart;
var
  I: Integer;
begin
  for I := 0 to FParts.Count - 1 do
    if (Parts[I].Caption = Text) or (Parts[I].Hint = Text) or (Parts[I].Data = Text) then
      Exit(Parts[I]);
  Result := nil;
end;

{ The keyboard }

procedure TOfficeSurface.SetTakesTab(Value: Boolean);
begin
  FTakesTab := Value;
  TabStop := Value;
end;

function TOfficeSurface.KeyPart: TUiPart;
begin
  Result := nil;
  if FTakesTab and (FKeyPart >= 0) and (FKeyPart < FParts.Count) and Parts[FKeyPart].CanClick then
    Result := Parts[FKeyPart];
end;

{ In the order in which one reads }
function TOfficeSurface.StopsOfKeys: TList;

  function PlaceOf(Item: TObject): TPoint;
  begin
    if Item is TUiPart then
    begin
      Result := Types.Point(Round(TUiPart(Item).X),
        Round(TUiPart(Item).Y + TUiPart(Item).Height / 2));
      { A column at the side comes as a whole, before what scrolls. }
      if TUiPart(Item).Fixed then
        Result.Y := Result.Y - 100000
      else
        Result.Y := Result.Y - Round(FScroll);
    end
    else
      Result := Types.Point(TControl(Item).Left, TControl(Item).Top + TControl(Item).Height div 2);
  end;

  procedure Add(Stops: TList; Item: TObject);
  var
    At: Integer;
    Mine, Other: TPoint;
  begin
    Mine := PlaceOf(Item);
    At := Stops.Count;
    while At > 0 do
    begin
      Other := PlaceOf(TObject(Stops[At - 1]));
      { Within a few pixels it is the same row. }
      if (Other.Y < Mine.Y - 6) or (Abs(Other.Y - Mine.Y) <= 6) and (Other.X <= Mine.X) then Break;
      Dec(At);
    end;
    Stops.Insert(At, Item);
  end;

var
  I: Integer;
begin
  Result := TList.Create;
  for I := 0 to FParts.Count - 1 do
    if Parts[I].CanClick and Parts[I].IsEnabled and (Parts[I].Kind <> upSlider) then
      Add(Result, Parts[I]);
  for I := 0 to ControlCount - 1 do
    if (Controls[I] is TWinControl) and TWinControl(Controls[I]).CanFocus then
      Add(Result, Controls[I]);
end;

procedure TOfficeSurface.MoveKeys(Forward: Boolean);
var
  Stops: TList;
  I, At: Integer;
  Next: TObject;
  Part: TUiPart;
begin
  Stops := StopsOfKeys;
  try
    if Stops.Count = 0 then Exit;
    At := -1;
    for I := 0 to Stops.Count - 1 do
      if (TObject(Stops[I]) is TUiPart) and Focused and (TObject(Stops[I]) = KeyPart) or
        (TObject(Stops[I]) is TWinControl) and TWinControl(Stops[I]).Focused then
        At := I;
    if At < 0 then
      At := Ord(not Forward) * Stops.Count - Ord(Forward);
    if Forward then
      At := (At + 1) mod Stops.Count
    else
      At := (At + Stops.Count - 1) mod Stops.Count;
    Next := TObject(Stops[At]);
  finally
    Stops.Free;
  end;
  if Next is TWinControl then
  begin
    FKeyPart := -1;
    TWinControl(Next).SetFocus;
    Invalidate;
    Exit;
  end;
  Part := TUiPart(Next);
  if not Focused then
    SetFocus;
  { The focus may have made the parts anew, in the same order. }
  if FParts.IndexOf(Part) >= 0 then
    FKeyPart := FParts.IndexOf(Part)
  else
    FKeyPart := -1;
  if (KeyPart <> nil) and not Part.Fixed then
    if Part.Y < FScroll + FFixedHeight + 8 then
      Scroll := Part.Y - FFixedHeight - 8
    else if Part.Y + Part.Height > FScroll + Height - FFixedBottom - 8 then
      Scroll := Part.Y + Part.Height - Height + FFixedBottom + 8;
  Invalidate;
end;

procedure TOfficeSurface.DialogKey(Child: TWinControl; var Key: Word; Shift: TShiftState);
begin
  if FTakesTab and (Key = vkTab) and (Shift * [ssCtrl, ssAlt, ssMeta] = []) then
  begin
    Key := 0;
    MoveKeys(not (ssShift in Shift));
  end
  else
    inherited DialogKey(Child, Key, Shift);
end;

procedure TOfficeSurface.KeyDown(var Key: Word; Shift: TShiftState);
begin
  inherited KeyDown(Key, Shift);
  if (Key <> vkSpace) or (KeyPart = nil) then Exit;
  Key := 0;
  ClickPart(KeyPart);
end;

procedure TOfficeSurface.DoExit;
begin
  inherited DoExit;
  Invalidate;
end;

{ A field shows by its frame that it has the keyboard. }
procedure TOfficeSurface.FocusInside(Value: Boolean);
begin
  inherited FocusInside(Value);
  if not (csDestroying in ComponentState) then
    Invalidate;
end;

{ VoiceOver }

{ Which parts there is something to tell about. The number of one is that of VoiceOver. }
function IsTold(Part: TUiPart): Boolean;
begin
  Result := not (Part.Kind in [upLine, upFrame, upField]) and
    ((Part.Caption <> '') or (Part.Hint <> '')) and
    (Part.CanClick or (Part.Kind = upText) and (Part.Caption <> ''));
end;

function TOfficeSurface.AccessibleParts: TAccessibleParts;
var
  I, Count: Integer;
  Part: TUiPart;
  Told: TAccessiblePart;
  Top: Double;
begin
  Result := nil;
  SetLength(Result, FParts.Count);
  Count := 0;
  for I := 0 to FParts.Count - 1 do
  begin
    Part := Parts[I];
    if not IsTold(Part) then Continue;
    Told := Default(TAccessiblePart);
    Told.Kind := akButton;
    Told.Name := Part.Caption;
    if Told.Name = '' then
      Told.Name := Part.Hint;
    case Part.Kind of
      upSwitch: Told.Kind := akCheck;
      upPill: Told.Kind := akRadio;
      upSlider:
        begin
          Told.Kind := akSlider;
          Told.Value := Part.ValueText;
        end;
      upDrop:
        if Part.Hint <> '' then
        begin
          { What the list is for, and what is chosen in it }
          Told.Name := Part.Hint;
          Told.Value := Part.Caption;
        end;
    end;
    if not Part.CanClick then
      Told.Kind := akText;
    Told.Selected := Part.IsChecked;
    if (Told.Kind = akButton) and Told.Selected and (Told.Value = '') then
      Told.Value := '선택됨';
    Told.Enabled := Part.IsEnabled;
    Told.HasMenu := Assigned(Part.OnMenu);
    Top := Part.Y;
    if not Part.Fixed then
      Top := Top - FScroll;
    Told.Place := Rect(Round(Part.X), Round(Top), Round(Part.X + Part.Width),
      Round(Top + Part.Height));
    Result[Count] := Told;
    Inc(Count);
  end;
  SetLength(Result, Count);
end;

procedure TOfficeSurface.AccessibleAct(Index: Integer; Action: TAccessibleAction);
var
  I: Integer;
  Part: TUiPart;
begin
  Part := nil;
  for I := 0 to FParts.Count - 1 do
    if IsTold(Parts[I]) then
    begin
      if Index = 0 then
      begin
        Part := Parts[I];
        Break;
      end;
      Dec(Index);
    end;
  if (Part = nil) or not Part.IsEnabled then Exit;
  case Action of
    aaPress:
      if (Part.Item = nil) and not Assigned(Part.OnClick) and Assigned(Part.OnDblClick) then
        Part.OnDblClick(Part)
      else
        ClickPart(Part);
    aaMenu:
      if Assigned(Part.OnMenu) then
        Part.OnMenu(Part);
    aaIncrease:
      if Part.Kind = upSlider then
        SlidePart(Part, Part.Value + Part.Step);
    aaDecrease:
      if Part.Kind = upSlider then
        SlidePart(Part, Part.Value - Part.Step);
  end;
end;

end.
