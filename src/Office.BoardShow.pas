{ Shows the pages of a whiteboard one after another, as large as the screen. From the presentation
  of WhiteboardEditor.tsx of apps/whiteboard. }
unit Office.BoardShow;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Office.Board.Model, Office.Slide.Canvas, Office.SlideShow, Office.BoardView;

type
  TBoardShow = class(TSlideShow)
  private
    FBoard: TBoardView;
  protected
    function CountOfPages: Integer; override;
    function IsHiddenPage(Page: Integer): Boolean; override;
    procedure SizeOfPage(Page: Integer; out Wide, Tall: Double); override;
    procedure DrawOnePage(Canvas: TSlideCanvas; Page: Integer); override;
    function EndText: string; override;
  public
    constructor CreateFor(ABoard: TBoardView);
  end;

implementation

constructor TBoardShow.CreateFor(ABoard: TBoardView);
begin
  Create(nil);
  FBoard := ABoard;
end;

function TBoardShow.CountOfPages: Integer;
begin
  Result := FBoard.Session.PageCount;
end;

function TBoardShow.IsHiddenPage(Page: Integer): Boolean;
begin
  Result := False;
end;

procedure TBoardShow.SizeOfPage(Page: Integer; out Wide, Tall: Double);
var
  Box: TBoardRect;
begin
  Box := FBoard.PageBox(Page);
  Wide := Box.W;
  Tall := Box.H;
end;

procedure TBoardShow.DrawOnePage(Canvas: TSlideCanvas; Page: Integer);
begin
  FBoard.DrawPageOn(Canvas, Page);
end;

function TBoardShow.EndText: string;
begin
  Result := '발표가 끝났습니다. 끝내려면 클릭하세요.';
end;

end.
