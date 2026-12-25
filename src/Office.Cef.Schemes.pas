{ The addresses that documents are shown at. The program and its helper both have to tell Chromium
  about them, and the helper has nothing of the VCL. }
unit Office.Cef.Schemes;

{$mode delphi}{$H+}

interface

uses
  uCEFSchemeRegistrar;

const
  { The document that is shown, and the files next to it }
  PreviewScheme = 'html-preview';
  AssetScheme = 'html-asset';

{ For OnRegCustomSchemes }
procedure RegisterCefSchemes(const Registrar: TCefSchemeRegistrarRef);

implementation

uses
  uCEFConstants;

procedure RegisterCefSchemes(const Registrar: TCefSchemeRegistrarRef);
const
  Kind = CEF_SCHEME_OPTION_STANDARD or CEF_SCHEME_OPTION_SECURE or
    CEF_SCHEME_OPTION_CORS_ENABLED or CEF_SCHEME_OPTION_FETCH_ENABLED;
begin
  Registrar.AddCustomScheme(PreviewScheme, Kind);
  Registrar.AddCustomScheme(AssetScheme, Kind);
end;

end.
