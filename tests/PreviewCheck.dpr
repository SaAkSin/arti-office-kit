{ A window with the preview of HTML alone, to look at on a Mac, or to run by itself:
  PreviewCheck <file.pdf> loads a page, waits for the inspector, prints and says what it saw.
  Not a part of run.sh, because it needs the browser in its bundle; see preview-check.sh. }
program PreviewCheck;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Vcl.Controls, Vcl.Forms, Vcl.ExtCtrls, Office.Json, Office.Cef,
  Office.Html.Inspector, Office.HtmlPreview;

type
  TWatcher = class(TComponent)
  public
    Preview: THtmlPreview;
    Pdf: TPdfMaker;
    Timer: TTimer;
    Ticks: Integer;
    procedure Got(Sender: TObject; Message_: TJson);
    procedure Tick(Sender: TObject);
    procedure Printed(Sender: TObject; const FileName: string; Done: Boolean);
    procedure Failed(Sender: TObject; E: Exception);
  end;

const
  Page = '<!DOCTYPE html><html data-gx-sid="0"><head data-gx-sid="1"><title data-gx-sid="2">' +
    '시험</title><style>body{font-family:sans-serif;background:linear-gradient(#fff,#cde)}' +
    '.g{display:grid;grid-template-columns:1fr 1fr;gap:12px}</style></head>' +
    '<body data-gx-sid="3"><h1 data-gx-sid="4">안녕하세요, 크롬</h1><div class="g" ' +
    'data-gx-sid="5"><p data-gx-sid="6">하나</p><p data-gx-sid="7">둘</p></div>' +
    '<input data-gx-sid="8"><script>document.body.append("1/0 = " + 1/0)</script>';

var
  Form: TForm;
  Watcher: TWatcher;

procedure Say(const Text: string);
begin
  WriteLn(StdErr, Text);
  Flush(StdErr);
end;

procedure TWatcher.Got(Sender: TObject; Message_: TJson);
var
  Order: TJson;
  Paper: TCefPaper;
begin
  Say('message ' + Message_.ToText);
  if TextOf(Member(Message_, 'type')) = 'gx:ready' then
  begin
    Order := TJson.CreateObject;
    Order.Put('type', 'gx:select');
    Order.Put('sid', 4.0);
    Preview.Send(Order);
    if ParamCount = 0 then
      Exit;
    Paper := Default(TCefPaper);
    Paper.Width := 8.27;
    Paper.Height := 11.69;
    Paper.Footer := '<div style="font-size:9px;width:100%;text-align:center">' +
      '<span class="pageNumber"></span></div>';
    Say('print ' + BoolToStr(Pdf.Start(Page, '', ExpandFileName(ParamStr(1)), Paper), True));
  end;
end;

procedure TWatcher.Printed(Sender: TObject; const FileName: string; Done: Boolean);
begin
  Say('printed ' + BoolToStr(Done, True));
end;

{ A window with the error would wait for somebody. }
procedure TWatcher.Failed(Sender: TObject; E: Exception);
begin
  Say('failed ' + E.ClassName + ': ' + E.Message);
  Say(BackTraceStrFunc(ExceptAddr));
end;

procedure TWatcher.Tick(Sender: TObject);
begin
  Inc(Ticks);
  if Ticks = 1 then
    Say('problem "' + CefProblem + '" live ' + BoolToStr(Preview.IsLive, True));
  if (Ticks = 15) and (ParamCount > 0) then
  begin
    Say('end');
    Application.Terminate;
  end;
end;

begin
  Application.Initialize;
  Application.CreateForm(TForm, Form);
  Form.Caption := '미리 보기 시험';
  Form.SetBounds(200, 200, 900, 600);
  Watcher := TWatcher.Create(Form);
  Application.OnException := Watcher.Failed;
  Watcher.Pdf := TPdfMaker.Create(Watcher);
  Watcher.Pdf.OnDone := Watcher.Printed;
  Watcher.Preview := THtmlPreview.Create(Form);
  Watcher.Preview.Parent := Form;
  Watcher.Preview.Align := alClient;
  Watcher.Preview.OnMessage := Watcher.Got;
  Watcher.Preview.ShowPage(Page + '<script>' + InspectorScript(1) + '</script></body></html>');
  Watcher.Timer := TTimer.Create(Watcher);
  Watcher.Timer.OnTimer := Watcher.Tick;
  Application.Run;
end.
