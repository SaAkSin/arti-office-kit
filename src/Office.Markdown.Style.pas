{ How the author of a file writes Markdown: which sign begins a list, how strong text is marked.
  A block that is changed is written again in the same way. }
unit Office.Markdown.Style;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils;

type
  TMdHabit = (
    { -, * or + }
    mhBullet,
    { . or ) }
    mhDelimiter,
    { All items have the number of the first one: '1' or '0' }
    mhRepeat,
    { * or _ }
    mhItalic,
    { ** or __ }
    mhBold,
    { The two largest headings are underlined: '1' or '0' }
    mhUnderline,
    { ` or ~ }
    mhFence,
    { The line of a rule }
    mhRule,
    { spaces, backslash or html }
    mhBreak,
    { The columns of a table are filled up with spaces: '1' or '0' }
    mhAligned);

  { '' is not known. }
  TMdHabits = array[TMdHabit] of string;

  { Counts how often each habit is seen }
  TMdVotes = class
  private
    FValues: array[TMdHabit] of TStringList;
    function GetHabits: TMdHabits;
  public
    destructor Destroy; override;
    procedure Vote(Habit: TMdHabit; const Value: string; Count: Integer = 1);
    procedure VoteFlag(Habit: TMdHabit; Value: Boolean);
    procedure AddVotes(Other: TMdVotes);
    { What is seen most. Of two that are seen equally often it is the first one. }
    property Habits: TMdHabits read GetHabits;
  end;

const
  StandardHabits: TMdHabits = ('-', '.', '0', '*', '**', '0', '`', '---', 'spaces', '1');

{ Takes from Second what First does not know }
function JoinHabits(const First, Second: TMdHabits): TMdHabits;

implementation

destructor TMdVotes.Destroy;
var
  Habit: TMdHabit;
begin
  for Habit := Low(TMdHabit) to High(TMdHabit) do
    FValues[Habit].Free;
  inherited Destroy;
end;

procedure TMdVotes.Vote(Habit: TMdHabit; const Value: string; Count: Integer);
var
  Index: Integer;
begin
  if FValues[Habit] = nil then
    FValues[Habit] := TStringList.Create;
  Index := FValues[Habit].IndexOf(Value);
  if Index < 0 then
    Index := FValues[Habit].Add(Value);
  FValues[Habit].Objects[Index] := TObject(PtrInt(FValues[Habit].Objects[Index]) + Count);
end;

procedure TMdVotes.VoteFlag(Habit: TMdHabit; Value: Boolean);
begin
  if Value then
    Vote(Habit, '1')
  else
    Vote(Habit, '0');
end;

procedure TMdVotes.AddVotes(Other: TMdVotes);
var
  Habit: TMdHabit;
  I: Integer;
begin
  for Habit := Low(TMdHabit) to High(TMdHabit) do
    if Other.FValues[Habit] <> nil then
      for I := 0 to Other.FValues[Habit].Count - 1 do
        Vote(Habit, Other.FValues[Habit][I], PtrInt(Other.FValues[Habit].Objects[I]));
end;

function TMdVotes.GetHabits: TMdHabits;
var
  Habit: TMdHabit;
  I, Best: Integer;
begin
  for Habit := Low(TMdHabit) to High(TMdHabit) do
  begin
    Result[Habit] := '';
    Best := 0;
    if FValues[Habit] <> nil then
      for I := 0 to FValues[Habit].Count - 1 do
        if PtrInt(FValues[Habit].Objects[I]) > Best then
        begin
          Best := PtrInt(FValues[Habit].Objects[I]);
          Result[Habit] := FValues[Habit][I];
        end;
  end;
end;

function JoinHabits(const First, Second: TMdHabits): TMdHabits;
var
  Habit: TMdHabit;
begin
  Result := First;
  for Habit := Low(TMdHabit) to High(TMdHabit) do
    if Result[Habit] = '' then
      Result[Habit] := Second[Habit];
end;

end.
