unit uMigraDados;

interface

uses Classes, SysUtils, StrUtils, ActiveX, Forms, DateUtils, FireDAC.Comp.BatchMove, Math;

type
  TMigraDados = class(TThread)
  private
    vSucesso, vPularTabela: Boolean;
    vErro: String;
    vTotRegTab: Integer;
    procedure FinalizaThread;
    procedure GetData;
    procedure DesativarTriggers;
    procedure AtivarTriggers;
    procedure CopiarDados;
    procedure ExcluirChavesEstrangeiras;
    procedure AddChavesEstrangeiras;
    procedure SetarGenerators;
    procedure SetaValorGaugeItemChaveEstrangeira;
    procedure SetaValorGaugeItemTriggers;
    procedure SetaValorGaugeItemGenerators;
    procedure SetaValorGaugeItemTotRegTab;
    procedure AddMappings;
    procedure ProgressoBatch(ASender: TObject; APhase: TFDBatchMovePhase);
    procedure ProgressoBatchSync;
    procedure RecalculaIndices;
    procedure SetaValorGaugeItemRecalcIndices;
  protected
    procedure Execute; override;
  public
    constructor Create; reintroduce;
  end;

implementation

{ TMigraDados }

uses uDM1, uFrmPrincipal;

procedure TMigraDados.AddChavesEstrangeiras;
begin
  Synchronize(FrmPrincipal.GaugeTotal_Progresso);
  Synchronize(SetaValorGaugeItemChaveEstrangeira);

  FrmPrincipal.Log('TMigraDados - AddChavesEstrangeiras', 'Adicionando Chaves Estrangeiras...');
  DM1.FQ_Script_Destino.SQLScripts.Clear;
  DM1.FQ_Script_Destino.ExecuteScript(FrmPrincipal.ScriptAddChaveEstrangeira);
  FrmPrincipal.Log('TMigraDados - AddChavesEstrangeiras', 'Chaves Estrangeiras adicionadas.');

  Synchronize(FrmPrincipal.GaugeItem_Progresso);
  Synchronize(FrmPrincipal.SalvaLog);
end;

procedure TMigraDados.AtivarTriggers;
begin
  Synchronize(FrmPrincipal.GaugeTotal_Progresso);
  Synchronize(SetaValorGaugeItemTriggers);

  FrmPrincipal.Log('TMigraDados - AtivarTriggers', 'Ativando Triggers...');
  DM1.FQ_AtivarTrigger_Destino.Close;
  DM1.FQ_AtivarTrigger_Destino.ExecSQL;
  FrmPrincipal.Log('TMigraDados - AtivarTriggers', 'Triggers ativadas.');

  Synchronize(FrmPrincipal.GaugeItem_Progresso);
  Synchronize(FrmPrincipal.SalvaLog);
end;

procedure TMigraDados.CopiarDados;
var
  vTotReg: Integer;
begin
  DM1.FQ_ListaTabelas_Origem.First;
  while not DM1.FQ_ListaTabelas_Origem.Eof do
  begin
    FrmPrincipal.FNomeTabelaCopiando := DM1.FQ_ListaTabelas_OrigemNM_TAB.AsString.Trim;

    DM1.FQ_Execute_Origem.Close;
    DM1.FQ_Execute_Origem.SQL.Text := 'SELECT COUNT(*) NR_QTD_TOT_REG FROM ' + FrmPrincipal.FNomeTabelaCopiando + ';'; // Quantidade de registros a serem inseridos
    DM1.FQ_Execute_Origem.Open;
    vTotReg := DM1.FQ_Execute_Origem.FieldByName('NR_QTD_TOT_REG').AsInteger;

    FrmPrincipal.Log('TMigraDados - CopiarDados', 'Tabela ' + FrmPrincipal.FNomeTabelaCopiando + ', ' + IntToStr(vTotReg) + ' registros.');
    Synchronize(FrmPrincipal.GaugeTotal_Progresso);

    vTotRegTab := vTotReg + 1;
    Synchronize(SetaValorGaugeItemTotRegTab);

    DM1.BatMovReader.TableName := FrmPrincipal.FNomeTabelaCopiando;
    DM1.BatMovWriter.TableName := FrmPrincipal.FNomeTabelaCopiando;
    vPularTabela := False;
    AddMappings;

    if not vPularTabela then
    begin
      FrmPrincipal.Log('TMigraDados - CopiarDados', 'Deletando dados da tabela ' + FrmPrincipal.FNomeTabelaCopiando + ' do banco de destino.');
      DM1.FQ_Execute_Destino.Close;
      DM1.FQ_Execute_Destino.SQL.Text := 'DELETE FROM ' + FrmPrincipal.FNomeTabelaCopiando + ';';
      DM1.FQ_Execute_Destino.ExecSQL;

      if vTotReg > 0 then
        FrmPrincipal.Log('TMigraDados - CopiarDados', 'Copiando ' + IntToStr(vTotReg) + ' registros da tabela ' + FrmPrincipal.FNomeTabelaCopiando + '...')
      else
        FrmPrincipal.Log('TMigraDados - Origem vazia', 'A tabela ' + FrmPrincipal.FNomeTabelaCopiando + ' está vazia na origem; destino limpo.');

      DM1.BatMov.Execute;
      FrmPrincipal.Log('TMigraDados - CopiarDados', 'Tabela ' + FrmPrincipal.FNomeTabelaCopiando + ' processada com sucesso.');
    end
    else
      FrmPrincipal.Log('TMigraDados - CopiarDados', 'A tabela ' + FrmPrincipal.FNomeTabelaCopiando + ' foi preservada por estar na lista de exceção.');

    vPularTabela := False;

    Synchronize(FrmPrincipal.SalvaLog);
    Synchronize(FrmPrincipal.ProcessarMensagens);
    DM1.FQ_ListaTabelas_Origem.Next;
  end;
end;

procedure TMigraDados.AddMappings;
var
  I: Integer;
  NomeTabela: String;
  NomeCampoOrigem, NomeCampoDestino: String;
begin
  DM1.BatMov.Mappings.Clear;
  vPularTabela := False;

  if DM1.CDS_Mappings.RecordCount = 0 then
    Exit;

  NomeTabela := UpperCase(DM1.BatMovReader.TableName.Trim);
  DM1.CDS_Mappings.First;
  while not DM1.CDS_Mappings.Eof do
  begin
    if UpperCase(DM1.CDS_MappingsNM_TAB.AsString.Trim) = NomeTabela then
    begin
      NomeCampoOrigem := DM1.CDS_MappingsNM_CMP_ORG.AsString.Trim;
      NomeCampoDestino := DM1.CDS_MappingsNM_CMP_DST.AsString.Trim;

      if NomeCampoOrigem = '' then
      begin
        vPularTabela := True;
        FrmPrincipal.Log('TMigraDados - AddMappings', 'Tabela ' + NomeTabela + ' marcada para exceção; nenhum dado será alterado no destino.');
      end
      else
      begin
        I := DM1.BatMov.Mappings.Count;
        DM1.BatMov.Mappings.Add;
        DM1.BatMov.Mappings.Items[I].SourceFieldName := NomeCampoOrigem;
        if NomeCampoDestino = '' then
          NomeCampoDestino := NomeCampoOrigem;
        DM1.BatMov.Mappings.Items[I].DestinationFieldName := NomeCampoDestino;

        FrmPrincipal.Log('TMigraDados - AddMappings', 'Tabela: ' + NomeTabela + '. Campo origem: ' + NomeCampoOrigem + ' > Campo destino: ' + NomeCampoDestino);
      end;
    end;

    DM1.CDS_Mappings.Next;
  end;
end;

constructor TMigraDados.Create;
begin
  inherited Create(True);

  FreeOnTerminate := False;
  vSucesso := False;
  DM1.BatMov.OnProgress := ProgressoBatch;
end;

procedure TMigraDados.DesativarTriggers;
begin
  Synchronize(FrmPrincipal.GaugeTotal_Progresso);
  Synchronize(SetaValorGaugeItemTriggers);

  FrmPrincipal.Log('TMigraDados - DesativarTriggers', 'Desativando Triggers...');
  DM1.FQ_DesativarTrigger_Destino.Close;
  DM1.FQ_DesativarTrigger_Destino.ExecSQL;
  FrmPrincipal.Log('TMigraDados - DesativarTriggers', 'Triggers desativadas.');

  Synchronize(FrmPrincipal.GaugeItem_Progresso);
  Synchronize(FrmPrincipal.SalvaLog);
end;

procedure TMigraDados.ExcluirChavesEstrangeiras;
begin
  Synchronize(FrmPrincipal.GaugeTotal_Progresso);
  Synchronize(SetaValorGaugeItemChaveEstrangeira);

  FrmPrincipal.Log('TMigraDados - ExcluirChavesEstrangeiras', 'Excluindo Chaves Estrangeiras...');
  DM1.FQ_Script_Destino.SQLScripts.Clear;
  DM1.FQ_Script_Destino.ExecuteScript(FrmPrincipal.ScriptDropChaveEstrangeira);
  FrmPrincipal.Log('TMigraDados - ExcluirChavesEstrangeiras', 'Chaves Estrangeiras excluídas.');

  Synchronize(FrmPrincipal.GaugeItem_Progresso);
  Synchronize(FrmPrincipal.SalvaLog);
end;

procedure TMigraDados.Execute;
begin
  CoInitialize(nil);
  try
    try
      Synchronize(GetData);

      if Terminated then
        raise EAbort.Create('Processo cancelado pelo usuário.');

      DesativarTriggers;
      if Terminated then
        raise EAbort.Create('Processo cancelado pelo usuário.');

      ExcluirChavesEstrangeiras;
      if Terminated then
        raise EAbort.Create('Processo cancelado pelo usuário.');

      CopiarDados;
      if Terminated then
        raise EAbort.Create('Processo cancelado pelo usuário.');

      AtivarTriggers;
      AddChavesEstrangeiras;
      SetarGenerators;
      RecalculaIndices;
      vSucesso := True;
    except
      on E: Exception do
      begin
        if Terminated then
          vErro := 'Processo cancelado pelo usuário.'
        else
          vErro := E.Message.Trim;
      end;
    end;
  finally
    CoUnInitialize;

    // Finaliza uma única vez, inclusive em cancelamentos e exceções.
    Synchronize(FinalizaThread);
  end;
end;

procedure TMigraDados.FinalizaThread;
begin
  FrmPrincipal.TempoFim := Now;
  if not vSucesso then
    FrmPrincipal.Erro := vErro
  else
    FrmPrincipal.Erro := '';

  FrmPrincipal.FinalizaProcesso;
end;

procedure TMigraDados.GetData;
begin
  FrmPrincipal.TempoInicio := Now;
  DM1.AbreTabelas;
  FrmPrincipal.SetaValorGaugeTotal;
  Synchronize(FrmPrincipal.SalvaLog);
end;

procedure TMigraDados.ProgressoBatch(ASender: TObject; APhase: TFDBatchMovePhase);
begin
  FrmPrincipal.Log('TMigraDados - ProgressoBatch', 'Tabela: ' + FrmPrincipal.FNomeTabelaCopiando + '. Total Inserido: ' + DM1.BatMov.WriteCount.ToString);
  Synchronize(ProgressoBatchSync);
end;

procedure TMigraDados.ProgressoBatchSync;
begin
  FrmPrincipal.GaugeItem_ProgressoGeral(DM1.BatMov.WriteCount);
end;

procedure TMigraDados.RecalculaIndices;
begin
  Synchronize(FrmPrincipal.GaugeTotal_Progresso);
  Synchronize(SetaValorGaugeItemRecalcIndices);

  FrmPrincipal.Log('TMigraDados - RecalculaIndices', 'Recalculando indices...');
  DM1.FQ_Script_Destino.SQLScripts.Clear;
  DM1.FQ_Script_Destino.ExecuteScript(FrmPrincipal.ScriptRecalculoIndices);
  FrmPrincipal.Log('TMigraDados - RecalculaIndices', 'Indices recalculados.');

  Synchronize(FrmPrincipal.GaugeItem_Progresso);
  Synchronize(FrmPrincipal.SalvaLog);
end;

procedure TMigraDados.SetarGenerators;
var
  vScript: TStringList;
begin
  FrmPrincipal.Log('TMigraDados - SetarGenerators', 'Gerando script dos generators...');
  vScript := TStringList.Create;
  Synchronize(FrmPrincipal.GaugeTotal_Progresso);
  Synchronize(SetaValorGaugeItemGenerators);

  DM1.FQ_Generators_Origem.First;
  while not DM1.FQ_Generators_Origem.Eof do
  begin
    DM1.FQ_Execute_Origem.Close;
    DM1.FQ_Execute_Origem.SQL.Text := 'SELECT GEN_ID(' + DM1.FQ_Generators_OrigemNM_GEN.AsString.Trim + ', 0) NR_VLR_GEN FROM RDB$DATABASE';
    DM1.FQ_Execute_Origem.Open;

    vScript.Add('ALTER SEQUENCE ' + DM1.FQ_Generators_OrigemNM_GEN.AsString.Trim + ' RESTART WITH ' + DM1.FQ_Execute_Origem.FieldByName('NR_VLR_GEN').AsString + ';');
    DM1.FQ_Generators_Origem.Next;
    Synchronize(FrmPrincipal.GaugeItem_Progresso);
  end;
  DM1.FQ_Execute_Origem.Close;

  FrmPrincipal.Log('TMigraDados - SetarGenerators', 'Executando script dos generators...');
  DM1.FQ_Script_Destino.SQLScripts.Clear;
  DM1.FQ_Script_Destino.ExecuteScript(vScript);
  FrmPrincipal.Log('TMigraDados - SetarGenerators', 'Generators setados.');

  Synchronize(FrmPrincipal.GaugeItem_Progresso);
  Synchronize(FrmPrincipal.SalvaLog);
end;

procedure TMigraDados.SetaValorGaugeItemChaveEstrangeira;
begin
  FrmPrincipal.SetaValorGaugeItem(1);
end;

procedure TMigraDados.SetaValorGaugeItemRecalcIndices;
begin
  FrmPrincipal.SetaValorGaugeItem(1);
end;

procedure TMigraDados.SetaValorGaugeItemTriggers;
begin
  FrmPrincipal.SetaValorGaugeItem(1);
end;

procedure TMigraDados.SetaValorGaugeItemGenerators;
begin
  FrmPrincipal.SetaValorGaugeItem(FrmPrincipal.QuantGenerators + 1);
end;

procedure TMigraDados.SetaValorGaugeItemTotRegTab;
begin
  FrmPrincipal.SetaValorGaugeItem(vTotRegTab); // O mais 1, é em relação a exclusão dos registros da tabela destino.
end;

end.
