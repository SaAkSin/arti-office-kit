object SheetForm: TSheetForm
  Left = 0
  Top = 0
  Caption = 'Sheet App'
  ClientHeight = 640
  ClientWidth = 960
  Color = clWhite
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -12
  Font.Name = 'Segoe UI'
  Font.Style = []
  Position = poScreenCenter
  OnCloseQuery = FormCloseQuery
  TextHeight = 15
  object Sheet: TOfficeSheet
    Left = 0
    Top = 0
    Width = 960
    Height = 640
    Align = alClient
    TabOrder = 0
  end
end
