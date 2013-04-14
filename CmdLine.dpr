program CmdLine;

uses
  Forms,
  Main in 'Main.pas' {Form1};

{$R *.res}

begin
  Application.Initialize;
  Application.Title := 'TESTE DAS OPÇÕES DE LINHA DE COMANDO DO ACCESS ';
  Application.CreateForm(TForm1, Form1);
  Application.Run;
end.
