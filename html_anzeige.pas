unit html_anzeige;

{$mode ObjFPC}{$H+}

interface

uses
  Classes,
  SysUtils,
  Forms,
  Controls,
  Graphics,
  Dialogs,
  ExtCtrls,
  StdCtrls,
  Buttons,
  IpHtml;

type

  { TfrmHtmlAnzeige }

  TfrmHtmlAnzeige = class(TForm)
    BitBtn1: TBitBtn;
    BitBtn2: TBitBtn;
    HtmlPanel: TIpHtmlPanel;
    Panel1: TPanel;
    Panel2: TPanel;
    procedure FormCreate(Sender: TObject);
  private

  public

  end;

var
  frmHtmlAnzeige: TfrmHtmlAnzeige;

implementation

{$R *.lfm}

{ TfrmHtmlAnzeige }

procedure TfrmHtmlAnzeige.FormCreate(Sender: TObject);
begin
  HTMLPanel.DefaultTypeFace := Screen.SystemFont.Name;
  HTMLPanel.DefaultFontSize := Screen.SystemFont.Size;
  HTMLPanel.FixedTypeface := 'Consolas';
end;

end.

