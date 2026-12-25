{ The tabs for the documents of an editor }
unit Office.Tabs;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Vcl.Controls, Vcl.Menus, Office.Ui, Office.Editor, Office.Chrome;

type
  { Goes above the editor that it is given. The button at the left leaves the documents, which is
    for a TOfficeHome. }
  TOfficeTabs = class(TTabStrip)
  private
    FEditor: TOfficeEditor;
    FPopup: TPopupMenu;
    procedure CloseTab(Sender: TObject; Index: Integer);
    procedure EditorChanged(Sender: TObject);
    procedure NewClick(Sender: TObject);
    procedure SelectTab(Sender: TObject; Index: Integer);
    procedure SetEditor(Value: TOfficeEditor);
  protected
    procedure Notification(AComponent: TComponent; Operation: TOperation); override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
  published
    property Align;
    property Anchors;
    property Editor: TOfficeEditor read FEditor write SetEditor;
    property Visible;
  end;

implementation

constructor TOfficeTabs.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FPopup := TPopupMenu.Create(Self);
  OnSelect := SelectTab;
  OnCloseTab := CloseTab;
  OnNew := NewClick;
end;

destructor TOfficeTabs.Destroy;
begin
  Editor := nil;
  inherited Destroy;
end;

procedure TOfficeTabs.Notification(AComponent: TComponent; Operation: TOperation);
begin
  inherited Notification(AComponent, Operation);
  if (Operation = opRemove) and (AComponent = FEditor) then
    FEditor := nil;
end;

procedure TOfficeTabs.SetEditor(Value: TOfficeEditor);
begin
  if Value = FEditor then Exit;
  if FEditor <> nil then
    FEditor.Unlisten(EditorChanged);
  FEditor := Value;
  if Value = nil then Exit;
  Value.FreeNotification(Self);
  Value.Listen(EditorChanged);
  EditorChanged(Value);
end;

procedure TOfficeTabs.EditorChanged(Sender: TObject);
var
  Titles, Kinds: TStringList;
  Modified: TBits;
  I: Integer;
begin
  Titles := TStringList.Create;
  Kinds := TStringList.Create;
  Modified := TBits.Create(FEditor.PageCount);
  try
    for I := 0 to FEditor.PageCount - 1 do
    begin
      Titles.Add(FEditor.PageAt[I].Title);
      Kinds.Add(FEditor.PageAt[I].Kind);
      Modified[I] := FEditor.PageAt[I].Modified;
    end;
    I := -1;
    if FEditor.Active then
      I := FEditor.Pages.ActivePageIndex;
    SetTabs(Titles, Kinds, Modified, I);
  finally
    Titles.Free;
    Kinds.Free;
    Modified.Free;
  end;
end;

procedure TOfficeTabs.SelectTab(Sender: TObject; Index: Integer);
begin
  if FEditor = nil then Exit;
  if Index < 0 then
    FEditor.Active := False
  else
    FEditor.ShowPage(FEditor.PageAt[Index]);
end;

procedure TOfficeTabs.CloseTab(Sender: TObject; Index: Integer);
begin
  FEditor.ClosePage(FEditor.PageAt[Index]);
end;

procedure TOfficeTabs.NewClick(Sender: TObject);
var
  I: Integer;
  Item: TMenuItem;
begin
  if FEditor = nil then Exit;
  FPopup.Items.Clear;
  { What the menu "파일" has for new documents, and the item after them, which opens a file }
  for I := 0 to FEditor.FileMenu.IndexOf(FEditor.OpenItem) do
  begin
    Item := FEditor.FileMenu.Items[I];
    if FEditor.IsNewItem(Item) or (Item = FEditor.OpenItem) then
    begin
      FPopup.Items.Add(NewItem(Item.Caption, scNone, Item.OnClick, FPopup));
      FPopup.Items[FPopup.Items.Count - 1].Tag := Item.Tag;
    end;
  end;
  FPopup.PopupAt(Self, Round(TUiPart(Sender).X), Height - 2);
end;

end.
