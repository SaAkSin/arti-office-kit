{ Keys and tokens of the user, in the keychain of the system. They are in no file of this
  program. }
unit Office.Ai.Secrets;

{$mode delphi}{$H+}

interface

type
  TReadSecret = function(const Name: string): string;
  TWriteSecret = procedure(const Name, Value: string);

var
  { '' when there is none, or the user does not let the program read it. Tests put others here. }
  ReadSecret: TReadSecret;
  { '' takes it away. }
  WriteSecret: TWriteSecret;

implementation

uses
  SysUtils, Vcl.PasswordStore;

const
  Service = 'Arti Office AI';

function ReadFromKeychain(const Name: string): string;
begin
  Result := '';
  try
    if not FindPassword(Service, Name, Result) then
      Result := '';
  except
    on EPasswordStore do Result := '';
  end;
end;

procedure WriteToKeychain(const Name, Value: string);
begin
  if Value = '' then
    DeletePassword(Service, Name)
  else
    SavePassword(Service, Name, Value);
end;

initialization
  ReadSecret := ReadFromKeychain;
  WriteSecret := WriteToKeychain;
end.
