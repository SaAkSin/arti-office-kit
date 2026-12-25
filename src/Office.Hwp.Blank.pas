{ The document that a new one starts from: blank.hwp of the renderer of apps/hwp, packed. }
unit Office.Hwp.Blank;

{$mode delphi}{$H+}

interface

uses
  SysUtils;

{ The bytes of a .hwp file with one empty paragraph }
function BlankHwp: TBytes;

implementation

uses
  Classes, Base64, ZStream;

const
  Blank_: array[0..46] of string = (
    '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');

function BlankHwp: TBytes;
var
  Text: string;
  I: Integer;
  Packed_: TStringStream;
  Unpacked: TDecompressionStream;
begin
  Text := '';
  for I := 0 to High(Blank_) do
    Text := Text + Blank_[I];
  Packed_ := TStringStream.Create(DecodeStringBase64(Text));
  try
    Unpacked := TDecompressionStream.Create(Packed_);
    try
      SetLength(Result, 12800);
      Unpacked.ReadBuffer(Result[0], Length(Result));
    finally
      Unpacked.Free;
    end;
  finally
    Packed_.Free;
  end;
end;

end.
