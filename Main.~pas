unit Main;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, Mask, JvExMask, JvToolEdit, JvGradientHeaderPanel,
  Grids, DBGrids, JvExDBGrids, JvDBGrid, JvPageList, JvNavigationPane,
  JvExControls, JvComponent, DB, JvMemoryDataset, JvAppStorage,
  JvAppDBStorage, JvBalloonHint, HTMLPopup, HTMLabel;

type
  TForm1 = class(TForm)
    Popup: THTMLPopup;
    Dica: TJvBalloonHint;
    MemoryLinhaDeComando: TJvMemoryData;
    JvNavigationPane1: TJvNavigationPane;
    PageOpcoes: TJvNavPanelPage;
    PageLinhaComando: TJvNavPanelPage;
    GridLinhaDeComando: TJvDBGrid;
    Label1: TLabel;
    Label2: TLabel;
    EditUsuario: TEdit;
    Label3: TLabel;
    EditSenha: TEdit;
    Label4: TLabel;
    Label5: TLabel;
    Label6: TLabel;
    Label7: TLabel;
    Label8: TLabel;
    EditMacro: TEdit;
    EditBancoAccess: TJvFilenameEdit;
    EditPerfil: TJvFilenameEdit;
    EditDestCompactacao: TJvFilenameEdit;
    EditDestConversao: TJvFilenameEdit;
    EditGrpTrabalho: TJvFilenameEdit;
    MemoryLinhaDeComandoLinhaDeComando: TStringField;
    dsLinhaDeComando: TDataSource;
    PageCreditos: TJvNavPanelPage;
    MemoryLinhaDeComandoDescricao: TMemoField;
    Label9: TLabel;
    EditExeDoAccess: TJvFilenameEdit;
    HTMLabel1: THTMLabel;
    procedure PageLinhaComandoClick(Sender: TObject);
    procedure MemoryLinhaDeComandoBeforeInsert(DataSet: TDataSet);
    procedure GridLinhaDeComandoEditButtonClick(Sender: TObject);
  private
    ExeDoAccess: String;
  public
    { Public declarations }
  end;

var
  Form1: TForm1;

implementation

uses
  ShellApi;

{$R *.dfm}

procedure TForm1.PageLinhaComandoClick(Sender: TObject);
var
  Linhas, MemoDicas: array of String;
  BancoAccess, Usuario, Senha: String;
  Perfil, DestCompactacao: String;
  DestConversao, Macro, GrupoTrab: String;
  i: Integer;
const
  Sp: String = ' ';
begin
  ExeDoAccess := Trim(EditExeDoAccess.Text);
  BancoAccess := Trim(EditBancoAccess.Text);
  Usuario := Trim(EditUsuario.Text);
  Senha := Trim(EditSenha.Text);
  Perfil := Trim(EditPerfil.Text);
  DestCompactacao := Trim(EditDestCompactacao.Text);
  DestConversao := Trim(EditDestConversao.Text);
  Macro := Trim(EditMacro.Text);
  GrupoTrab := Trim(EditGrpTrabalho.Text);

  if not FileExists(BancoAccess) then begin
    ShowMessage('O arquivo executável do Access não existe ou não foi informado.');
    JvNavigationPane1.ActivePage := PageOpcoes;
    EditExeDoAccess.SetFocus;
    Exit;
  end;

  if not FileExists(BancoAccess) then begin
    ShowMessage('O banco Access não existe ou não foi informado.');
    JvNavigationPane1.ActivePage := PageOpcoes;
    EditBancoAccess.SetFocus;
    Exit;
  end;

  if FileExists(DestCompactacao) then begin
    ShowMessage('O arquivo de destino da compactação já existe e não poderá ser substituído');
    JvNavigationPane1.ActivePage := PageOpcoes;
    EditDestCompactacao.SetFocus;
    Exit;
  end;

  if FileExists(DestConversao) then begin
    ShowMessage('O arquivo de destino da conversão já existe e não poderá ser substituído');
    JvNavigationPane1.ActivePage := PageOpcoes;
    EditDestConversao.SetFocus;
    Exit;
  end;

  ExeDoAccess := AnsiQuotedStr(ExeDoAccess,'"');
  BancoAccess := AnsiQuotedStr(BancoAccess,'"');

  Usuario := StringReplace(Usuario,'\','\\',[rfReplaceAll]);
  Senha := StringReplace(Senha,'\','\\',[rfReplaceAll]);
  Macro := StringReplace(Macro,'\','\\',[rfReplaceAll]);

  Usuario := StringReplace(Usuario,';',';;',[rfReplaceAll]);
  Senha := StringReplace(Senha,';',';;',[rfReplaceAll]);
  Macro := StringReplace(Macro,';',';;',[rfReplaceAll]);

  Linhas := nil;
  MemoDicas := nil;

  i := 0;
  SetLength(Linhas,i+1);
  SetLength(MemoDicas,i+1);
  Linhas[i] := BancoAccess + Sp + '/excl';
  MemoDicas[i] := 'Abre o banco de dados do Access especificado para acesso ' +
    'exclusivo. Para abrir o banco de dados para acesso compartilhado em um ' +
    'ambiente multiusuário, omita essa opção.';

  Inc(i);
  SetLength(Linhas,i+1);
  SetLength(MemoDicas,i+1);
  Linhas[i] := BancoAccess + Sp + '/ro';
  MemoDicas[i] := 'Abre o banco de dados ou projeto do Access especificados, ' +
    'com acesso somente para leitura.';

  if (Usuario <> '') and (Senha <> '') then begin
    Inc(i);
    SetLength(Linhas,i+1);
    SetLength(MemoDicas,i+1);
    Linhas[i] := BancoAccess + Sp + '/user' + Sp + Usuario + Sp +
      '/pwd' + Sp + Senha;
    MemoDicas[i] := 'Inicia o Microsoft Access utilizando o nome de usuário ' +
      'especificado e utilizando a senha especificada.';
  end;

  if FileExists(Perfil) then begin
    Inc(i);
    SetLength(Linhas,i+1);
    SetLength(MemoDicas,i+1);
    Linhas[i] := BancoAccess + Sp + '/profile' + Sp + AnsiQuotedStr(Perfil, '"');
    MemoDicas[i] := 'Inicia o Microsoft Access, utilizando as opções do perfil ' +
      'de usuário especificado em vez das definições padrão do Registro do ' +
      'Windows, criadas durante a instalação do Microsoft Access. Substitui a' +
      ' opção /ini, utilizada em versões do Microsoft Access anteriores ao ' +
      'Access 97, para especificar um arquivo de inicialização.';
  end;

  Inc(i);
  SetLength(Linhas,i+1);
  SetLength(MemoDicas,i+1);
  if DestCompactacao <> '' then
    Linhas[i] := BancoAccess + Sp + '/compact' + Sp +
      AnsiQuotedStr(DestCompactacao, '"')
  else
    Linhas[i] := BancoAccess + Sp + '/compact';
  MemoDicas[i] := 'Compacta e corrige o banco de dados do Access ou compacta ' +
    'o projeto do Access especificado antes da opção /compact e, em seguida, ' +
    'fecha o Microsoft Access. Se você omitir o nome de um arquivo de destino' +
    ' depois da opção /compact, o arquivo será compactado com o nome e pasta ' +
    'originais. Para compactar com outro nome, especifique um arquivo de ' +
    'destino. Se você não incluir um caminho no banco de dados de destino ou ' +
    'projeto de destino do Access, o arquivo de destino será criado, por ' +
    'padrão, na pasta Meus Documentos.'#13#10#13#10 +
    'Em um projeto do Access, essa opção compacta o arquivo de projeto (.adp)' +
    ' do Access mas não o banco de dados do Microsoft SQL Server.';

  Inc(i);
  SetLength(Linhas,i+1);
  SetLength(MemoDicas,i+1);
  Linhas[i] := BancoAccess + Sp + '/repair';
  MemoDicas[i] := 'Corrige o banco de dados do Access, especificado antes da' +
    ' opção /repair, e fecha o Microsoft Access.'#13#10#13#10 +
    'No Microsoft Access 2000, a funcionalidade de compactar e corrigir está' +
    ' combinada em /compact. A opção /repair tem suporte para manter a ' +
    'compatibilidade com versões anteriores.';

  if DestConversao <> '' then begin
    Inc(i);
    SetLength(Linhas,i+1);
    SetLength(MemoDicas,i+1);
    Linhas[i] := BancoAccess + Sp + '/convert' + Sp +
      AnsiQuotedStr(DestConversao, '"');
    MemoDicas[i] := 'Converte um banco de dados de versão anterior do Access' +
      ' em um banco de dados do Access 2000, com um novo nome, e depois fecha' +
      ' o Microsoft Access. Especifique o banco de dados de origem antes de ' +
      'usar a opção /convert.';
  end;

  if Macro <> '' then begin
    Inc(i);
    SetLength(Linhas,i+1);
    SetLength(MemoDicas,i+1);
    Linhas[i] := BancoAccess + Sp + '/x' + Sp + Macro;
    MemoDicas[i] := 'Inicia o Microsoft Access e executa a macro ' +
    'especificada. Uma outra maneira de executar uma macro ao abrir um banco ' +
    'de dados é utilizar uma macro AutoExec.';
  end;

  Inc(i);
  SetLength(Linhas,i+1);
  SetLength(MemoDicas,i+1);
  Linhas[i] := BancoAccess + Sp + '/nostartup';
  MemoDicas[i] := 'Inicia o Microsoft Access sem exibir a caixa de diálogo ' +
  'de inicialização (a segunda caixa de diálogo que você vê quando inicia ' +
  'o Microsoft Access).';

  if GrupoTrab <> '' then begin
    Inc(i);
    SetLength(Linhas,i+1);
    SetLength(MemoDicas,i+1);
    Linhas[i] := BancoAccess + Sp + '/wrkgrp' + Sp + AnsiQuotedStr(GrupoTrab, '"');
    MemoDicas[i] := 'Inicia o Microsoft Access, utilizando o arquivo de ' +
    'informação do grupo de trabalho especificado.';
  end;

  with MemoryLinhaDeComando do begin
    Open;
    while not Eof do
      Delete;

    BeforeInsert := nil;

    for i := low(Linhas) to High(Linhas) do begin
      Append;
      MemoryLinhaDeComandoLinhaDeComando.Value := Linhas[i];
      MemoryLinhaDeComandoDescricao.Value := MemoDicas[i];
      Post;
    end;

    First;

    BeforeInsert := MemoryLinhaDeComandoBeforeInsert;
  end;

end;

procedure TForm1.MemoryLinhaDeComandoBeforeInsert(DataSet: TDataSet);
begin
  Abort;
end;

procedure TForm1.GridLinhaDeComandoEditButtonClick(Sender: TObject);
begin
  if (MemoryLinhaDeComando.Active) and
    (MemoryLinhaDeComando.RecordCount > 0) and
    (not MemoryLinhaDeComandoLinhaDeComando.IsNull) then begin
    Popup.Text.Clear;
    Popup.Text.Add(MemoryLinhaDeComandoDescricao.AsString);
    Popup.RollUp;
    ShellExecute(Handle,'open', PChar(ExeDoAccess),
      PChar(MemoryLinhaDeComandoLinhaDeComando.AsString),
      PChar(ExtractFileDir(ExeDoAccess)), SW_SHOWNORMAL);
  end;
end;

end.
