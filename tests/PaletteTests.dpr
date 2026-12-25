{ Tests that every component has its picture on the palette of the IDE, as the IDE reads it.
  Build with VCL_HEADLESS defined; see run.sh. scripts/icons.mjs draws the pictures. }
program PaletteTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Vcl.Backend, Vcl.Backend.Headless, Vcl.Graphics, Vcl.Imaging.pngimage,
  Ide.Icons, Office.MindMapReg, Office.EditorsReg;

var
  Checks, Failures: Integer;
  Names: TStringList;
  Root: string;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Checks);
  if Condition then Exit;
  Inc(Failures);
  WriteLn('FAILED ', What);
end;

procedure Add(const Page: string; const Classes: array of TComponentClass);
var
  I: Integer;
begin
  for I := 0 to High(Classes) do
    Names.Add(Classes[I].ClassName);
end;

procedure TestUnit(const FileName: string; Registers: TProcedure);
var
  Source, Files: TStringList;
  Icon: TGraphic;
  Name: string;
begin
  Source := TStringList.Create;
  Files := TStringList.Create;
  try
    Source.LoadFromFile(Root + FileName);
    FindResourceFiles(Root + FileName, Source.Text, Files);
    Check(Trim(Files.Text) = ChangeFileExt(Root + FileName, '.dcr'), FileName + ': one file');
    if Files.Count > 0 then
      LoadIcons(Files[0]);
  finally
    Files.Free;
    Source.Free;
  end;
  Names.Clear;
  Registers;
  Check(Names.Count > 0, FileName + ': components');
  for Name in Names do
  begin
    Icon := FindIcon(Name);
    Check((Icon is TPngImage) and (Icon.Width = 48) and (Icon.Height = 48), Name);
  end;
end;

begin
  Root := IncludeTrailingPathDelimiter(ParamStr(1));
  Names := TStringList.Create;
  RegisterComponentsProc := @Add;
  TestUnit('src/Office.MindMapReg.pas', @Office.MindMapReg.Register);
  TestUnit('editors/Office.EditorsReg.pas', @Office.EditorsReg.Register);
  Names.Free;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
