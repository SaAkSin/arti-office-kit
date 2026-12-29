{ Undo and redo in the text fields of the system. On the Mac the order `undo:` belongs to the window
  and not to the text, so TCustomEdit.Undo, which sends it to the text, ends the program there. The
  undo manager does it instead. All fields of a window share it, and it does not notice when a
  program changes a text: a step that no longer fits then ends the program, too. So the steps last
  only while a field keeps the keyboard and its text is the one that the user has typed. }
unit Office.FieldUndo;

{$mode delphi}{$H+}
{$ifdef DARWIN}{$modeswitch objectivec1}{$endif}

interface

uses
  Vcl.Controls, Vcl.StdCtrls;

{ Text from the program, not from the user }
procedure SetFieldText(Field: TCustomEdit; const Text: string);
{ To be called often with the control that has the keyboard. True when it is another one. }
function FieldTurn(Active: TWinControl): Boolean;
{ The field has the keyboard. }
procedure UndoField(Field: TCustomEdit);
{ Only the Mac keeps steps to do again. }
procedure RedoField(Field: TCustomEdit);

implementation

{$ifdef DARWIN}
uses
  CocoaAll;
{$endif}

var
  { Only compared, for they may be gone }
  LastActive: TWinControl = nil;
  LastSet: TWinControl = nil;

{$ifdef DARWIN}
procedure ForgetSteps;
var
  I: Integer;
  Windows: NSArray;
  Manager: NSUndoManager;
begin
  Windows := NSApplication(NSApp).windows;
  for I := 0 to Integer(Windows.count) - 1 do
  begin
    Manager := NSWindow(Windows.objectAtIndex(I)).undoManager;
    if Manager = nil then
      Continue;
    { Not from under a step that is being undone }
    if Manager.isUndoing or Manager.isRedoing then
      Manager.performSelector_withObject_afterDelay(objcselector('removeAllActions'), nil, 0)
    else
      Manager.removeAllActions;
  end;
end;

{ The manager of the text that is being typed into, or nil }
function TypingManager: NSUndoManager;
var
  Window: NSWindow;
begin
  Result := nil;
  Window := NSApplication(NSApp).keyWindow;
  if (Window <> nil) and (Window.firstResponder <> nil) and
    Window.firstResponder.isKindOfClass(NSTextView.classClass) then
    Result := Window.firstResponder.undoManager;
end;
{$else}
procedure ForgetSteps;
begin
end;
{$endif}

type
  TFontField = class(TCustomEdit);

procedure SetFieldText(Field: TCustomEdit; const Text: string);
begin
  Field.Text := Text;
  { On the Mac an empty field of several lines forgets its font, and what is typed next would be in
    another one. }
  if Text = '' then
    TFontField(Field).FontChanged;
  if Field.Focused then
    ForgetSteps
  else
    LastSet := Field;
end;

function FieldTurn(Active: TWinControl): Boolean;
begin
  Result := Active <> LastActive;
  if Result or (Active <> nil) and (Active = LastSet) then
  begin
    LastSet := nil;
    ForgetSteps;
  end;
  LastActive := Active;
end;

procedure UndoField(Field: TCustomEdit);
{$ifdef DARWIN}
var
  Manager: NSUndoManager;
{$endif}
begin
  FieldTurn(Field);
{$ifdef DARWIN}
  Manager := TypingManager;
  if (Manager <> nil) and Manager.canUndo then
    Manager.undo;
{$else}
  Field.Undo;
{$endif}
end;

procedure RedoField(Field: TCustomEdit);
{$ifdef DARWIN}
var
  Manager: NSUndoManager;
{$endif}
begin
  FieldTurn(Field);
{$ifdef DARWIN}
  Manager := TypingManager;
  if (Manager <> nil) and Manager.canRedo then
    Manager.redo;
{$endif}
end;

end.
