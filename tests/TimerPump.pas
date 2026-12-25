{ Lets time pass for the timers of a program without a screen }
unit TimerPump;

{$mode delphi}{$H+}

interface

{ Runs the timers that are due }
procedure PumpTimers;

implementation

uses
  SysUtils, Classes, Vcl.Backend.Headless;

var
  { Since when each of them waits }
  Seen: TFPList;
  Since: array of QWord;

procedure PumpTimers;
var
  Now_: QWord;
  All: TFPList;
  I, J: Integer;
begin
  Now_ := GetTickCount64;
  for I := Seen.Count - 1 downto 0 do
    if Headless.Timers.IndexOf(Seen[I]) < 0 then
    begin
      Seen.Delete(I);
      Delete(Since, I, 1);
    end;
  for I := 0 to Headless.Timers.Count - 1 do
    if Seen.IndexOf(Headless.Timers[I]) < 0 then
    begin
      Seen.Add(Headless.Timers[I]);
      SetLength(Since, Seen.Count);
      Since[Seen.Count - 1] := Now_;
    end;
  All := TFPList.Create;
  try
    All.Assign(Headless.Timers);
    for I := 0 to All.Count - 1 do
    begin
      if Headless.Timers.IndexOf(All[I]) < 0 then Continue;
      J := Seen.IndexOf(All[I]);
      if (J < 0) or (Now_ - Since[J] < THeadlessTimer(All[I]).Interval) then Continue;
      Since[J] := Now_;
      THeadlessTimer(All[I]).Method();
    end;
  finally
    All.Free;
  end;
  CheckSynchronize;
  Sleep(1);
end;

initialization
  Seen := TFPList.Create;
finalization
  Seen.Free;
end.
