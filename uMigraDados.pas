unit uMigraDados;

interface

uses Classes, SysUtils, StrUtils, ActiveX, Forms, DateUtils, FireDAC.Comp.BatchMove, Math;

type
  TMigraDados = class(TThread)
  private
    vSucesso, vPularTabela: Boolean;
    vErro: String;
    vTotRegTab: Integer;
    FTriggersAtivas: TStringList;
    FTriggersDesativadas: Boolean;
    procedure FinalizaThread;
    procedure GetData;
    procedure DesativarTriggers;
    procedure AtivarTriggers;
    procedure RestaurarTriggers;
    procedure RestaurarChavesEstrangeiras;
    procedure CopiarDados;
    procedure ExcluirChavesEstrangeiras;
    procedure AddChavesEstrangeiras;
    procedure SetarGenerators;
    function PodeSincronizarGenerators: Boolean;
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

  FrmPrincipal.Log('TMigraDados - AtivarTriggers',
    'Restaurando o estado original das triggers...');
  RestaurarTriggers;
  FrmPrincipal.Log('TMigraDados - AtivarTriggers',
    'Estado original das triggers restaurado.');

  Synchronize(FrmPrincipal.GaugeItem_Progresso);
  Synchronize(FrmPrincipal.SalvaLog);
end;

procedure TMigraDados.RestaurarChavesEstrangeiras;
var
  I, P: Integer;
  SQL, NomeTabela, NomeConstraint: string;
  ErrosRestauracao: TStringList;

  function IdentificadorSQL(const Valor: string): string;
  begin
    Result := '"' + StringReplace(Valor.Trim, '"', '""', [rfReplaceAll]) + '"';
  end;

  function DiagnosticarRegistrosOrfaos(const ATabela,
    AConstraint: string): string;
  var
    CamposFilhos, CamposPais: TStringList;
    TabelaPai, CondicaoJoin, CondicaoNulos, SQLDiagnostico: string;
    J, Quantidade: Integer;
  begin
    Result := 'Diagnóstico de órfãos indisponível.';
    CamposFilhos := TStringList.Create;
    CamposPais := TStringList.Create;
    try
      DM1.FQ_Execute_Destino.Close;
      DM1.FQ_Execute_Destino.SQL.Text :=
        'SELECT TRIM(RC2.RDB$RELATION_NAME) AS NM_TABELA_PAI, ' +
        'TRIM(IS1.RDB$FIELD_NAME) AS NM_CAMPO_FILHO, ' +
        'TRIM(IS2.RDB$FIELD_NAME) AS NM_CAMPO_PAI ' +
        'FROM RDB$RELATION_CONSTRAINTS RC ' +
        'JOIN RDB$REF_CONSTRAINTS RFC ' +
        'ON RFC.RDB$CONSTRAINT_NAME = RC.RDB$CONSTRAINT_NAME ' +
        'JOIN RDB$INDICES I ON I.RDB$INDEX_NAME = RC.RDB$INDEX_NAME ' +
        'JOIN RDB$INDICES I2 ON I2.RDB$INDEX_NAME = I.RDB$FOREIGN_KEY ' +
        'JOIN RDB$RELATION_CONSTRAINTS RC2 ' +
        'ON RC2.RDB$INDEX_NAME = I2.RDB$INDEX_NAME ' +
        'AND RC2.RDB$CONSTRAINT_TYPE IN (''PRIMARY KEY'', ''UNIQUE'') ' +
        'JOIN RDB$INDEX_SEGMENTS IS1 ' +
        'ON IS1.RDB$INDEX_NAME = I.RDB$INDEX_NAME ' +
        'JOIN RDB$INDEX_SEGMENTS IS2 ' +
        'ON IS2.RDB$INDEX_NAME = I2.RDB$INDEX_NAME ' +
        'AND IS2.RDB$FIELD_POSITION = IS1.RDB$FIELD_POSITION ' +
        'WHERE RC.RDB$CONSTRAINT_TYPE = ''FOREIGN KEY'' ' +
        'AND RC.RDB$RELATION_NAME = :NM_TABELA ' +
        'AND RC.RDB$CONSTRAINT_NAME = :NM_CONSTRAINT ' +
        'ORDER BY IS1.RDB$FIELD_POSITION';
      DM1.FQ_Execute_Destino.ParamByName('NM_TABELA').AsString := ATabela;
      DM1.FQ_Execute_Destino.ParamByName('NM_CONSTRAINT').AsString := AConstraint;
      DM1.FQ_Execute_Destino.Open;

      TabelaPai := '';
      while not DM1.FQ_Execute_Destino.Eof do
      begin
        TabelaPai := DM1.FQ_Execute_Destino.FieldByName('NM_TABELA_PAI').AsString.Trim;
        CamposFilhos.Add(DM1.FQ_Execute_Destino.FieldByName('NM_CAMPO_FILHO').AsString.Trim);
        CamposPais.Add(DM1.FQ_Execute_Destino.FieldByName('NM_CAMPO_PAI').AsString.Trim);
        DM1.FQ_Execute_Destino.Next;
      end;
      DM1.FQ_Execute_Destino.Close;

      if (TabelaPai = '') or (CamposFilhos.Count = 0) or
        (CamposFilhos.Count <> CamposPais.Count) then
      begin
        Result := 'Não foi possível recuperar os metadados dos campos da FK.';
        Exit;
      end;

      CondicaoJoin := '';
      CondicaoNulos := '';
      for J := 0 to CamposFilhos.Count - 1 do
      begin
        if J > 0 then
        begin
          CondicaoJoin := CondicaoJoin + ' AND ';
          CondicaoNulos := CondicaoNulos + ' AND ';
        end;
        CondicaoJoin := CondicaoJoin + 'C.' +
          IdentificadorSQL(CamposFilhos[J]) + ' = P.' +
          IdentificadorSQL(CamposPais[J]);
        CondicaoNulos := CondicaoNulos + 'C.' +
          IdentificadorSQL(CamposFilhos[J]) + ' IS NOT NULL';
      end;

      SQLDiagnostico := 'SELECT COUNT(*) AS NR_ORFAOS FROM ' +
        IdentificadorSQL(ATabela) + ' C LEFT JOIN ' +
        IdentificadorSQL(TabelaPai) + ' P ON ' + CondicaoJoin +
        ' WHERE ' + CondicaoNulos + ' AND P.' +
        IdentificadorSQL(CamposPais[0]) + ' IS NULL';

      DM1.FQ_Execute_Destino.SQL.Text := SQLDiagnostico;
      DM1.FQ_Execute_Destino.Open;
      Quantidade := DM1.FQ_Execute_Destino.FieldByName('NR_ORFAOS').AsInteger;
      DM1.FQ_Execute_Destino.Close;

      Result := 'Registros filhos sem pai correspondente: ' +
        Quantidade.ToString + '.';
    finally
      DM1.FQ_Execute_Destino.Close;
      CamposFilhos.Free;
      CamposPais.Free;
    end;
  end;

  function LerIdentificador(const Texto: string; var Posicao: Integer): string;
  begin
    Result := '';
    while (Posicao <= Length(Texto)) and (Texto[Posicao] <> '"') do
      Inc(Posicao);
    if Posicao > Length(Texto) then
      raise Exception.Create('Identificador SQL não encontrado no script de FK.');
    Inc(Posicao);
    while Posicao <= Length(Texto) do
    begin
      if Texto[Posicao] = '"' then
      begin
        if (Posicao < Length(Texto)) and (Texto[Posicao + 1] = '"') then
        begin
          Result := Result + '"';
          Inc(Posicao, 2);
        end
        else
        begin
          Inc(Posicao);
          Exit;
        end;
      end
      else
      begin
        Result := Result + Texto[Posicao];
        Inc(Posicao);
      end;
    end;
    raise Exception.Create('Identificador SQL com aspas não finalizadas no script de FK.');
  end;

begin
  if FrmPrincipal.ScriptAddChaveEstrangeira.Count = 0 then
    Exit;

  ErrosRestauracao := TStringList.Create;
  try
    FrmPrincipal.Log('TMigraDados - RestaurarChavesEstrangeiras',
      'Verificando e restaurando as chaves estrangeiras ausentes...');

    for I := 0 to FrmPrincipal.ScriptAddChaveEstrangeira.Count - 1 do
  begin
    SQL := FrmPrincipal.ScriptAddChaveEstrangeira[I];
    P := Pos('ALTER TABLE ', SQL);
    if P = 0 then
      raise Exception.Create('Script de FK inválido: ALTER TABLE não encontrado.');
    Inc(P, Length('ALTER TABLE '));
    NomeTabela := LerIdentificador(SQL, P);

    P := Pos('ADD CONSTRAINT ', SQL);
    if P = 0 then
      raise Exception.Create('Script de FK inválido: ADD CONSTRAINT não encontrado.');
    Inc(P, Length('ADD CONSTRAINT '));
    NomeConstraint := LerIdentificador(SQL, P);

    DM1.FQ_Execute_Destino.Close;
    DM1.FQ_Execute_Destino.SQL.Text :=
      'SELECT COUNT(*) AS NR_QTD ' +
      'FROM RDB$RELATION_CONSTRAINTS ' +
      'WHERE RDB$CONSTRAINT_TYPE = ''FOREIGN KEY'' ' +
      'AND RDB$RELATION_NAME = :NM_TABELA ' +
      'AND RDB$CONSTRAINT_NAME = :NM_CONSTRAINT';
    DM1.FQ_Execute_Destino.ParamByName('NM_TABELA').AsString := NomeTabela;
    DM1.FQ_Execute_Destino.ParamByName('NM_CONSTRAINT').AsString := NomeConstraint;
    DM1.FQ_Execute_Destino.Open;

    if DM1.FQ_Execute_Destino.FieldByName('NR_QTD').AsInteger = 0 then
    begin
      DM1.FQ_Execute_Destino.Close;
      DM1.FQ_Execute_Destino.SQL.Text := SQL;
      try
        DM1.FQ_Execute_Destino.ExecSQL;
        FrmPrincipal.Log('TMigraDados - RestaurarChavesEstrangeiras',
          'Constraint restaurada: ' + NomeTabela + '.' + NomeConstraint);
      except
        on E: Exception do
        begin
          try
            SQL := DiagnosticarRegistrosOrfaos(NomeTabela, NomeConstraint);
          except
            on EDiagnostico: Exception do
              SQL := 'Falha no diagnóstico de integridade: ' + EDiagnostico.Message;
          end;
          ErrosRestauracao.Add('FK ' + NomeTabela + '.' +
            NomeConstraint + ': ' + E.Message + ' ' + SQL);
          FrmPrincipal.Log('TMigraDados - RestaurarChavesEstrangeiras',
            'ERRO: FK ' + NomeTabela + '.' + NomeConstraint + ': ' +
            E.Message + ' ' + SQL);
        end;
      end;
    end
    else
      DM1.FQ_Execute_Destino.Close;
    end;

    DM1.FQ_Execute_Destino.Close;
    if ErrosRestauracao.Count > 0 then
      raise Exception.Create('Não foi possível restaurar ' +
        ErrosRestauracao.Count.ToString + ' chave(s) estrangeira(s): ' +
        ErrosRestauracao.Text);

    FrmPrincipal.Log('TMigraDados - RestaurarChavesEstrangeiras',
      'Verificação e restauração das chaves estrangeiras concluídas.');
  finally
    ErrosRestauracao.Free;
  end;
end;

procedure TMigraDados.RestaurarTriggers;
var
  I: Integer;
begin
  if not FTriggersDesativadas then
    Exit;

  DM1.FQ_Execute_Destino.Close;
  DM1.FQ_Execute_Destino.SQL.Text :=
    'UPDATE RDB$TRIGGERS SET RDB$TRIGGER_INACTIVE = 0 ' +
    'WHERE RDB$TRIGGER_NAME = :NM_TRIGGER ' +
    'AND (RDB$SYSTEM_FLAG = 0 OR RDB$SYSTEM_FLAG IS NULL)';

  for I := 0 to FTriggersAtivas.Count - 1 do
  begin
    DM1.FQ_Execute_Destino.ParamByName('NM_TRIGGER').AsString :=
      FTriggersAtivas[I];
    DM1.FQ_Execute_Destino.ExecSQL;
  end;

  DM1.FQ_Execute_Destino.Close;
  FTriggersDesativadas := False;
end;

procedure TMigraDados.CopiarDados;
var
  vTotReg: Integer;

  function IdentificadorFirebird(const Nome: string): string;
  begin
    // Escapa identificadores delimitados, preservando nomes com espaços,
    // palavras reservadas e letras minúsculas/maiúsculas sensíveis.
    Result := '"' + StringReplace(Nome.Trim, '"', '""', [rfReplaceAll]) + '"';
  end;

begin
  DM1.FQ_ListaTabelas_Origem.First;
  while not DM1.FQ_ListaTabelas_Origem.Eof do
  begin
    if Terminated then
      raise EAbort.Create('Processo cancelado pelo usuário.');

    FrmPrincipal.FNomeTabelaCopiando := DM1.FQ_ListaTabelas_OrigemNM_TAB.AsString.Trim;

    DM1.FQ_Execute_Origem.Close;
    DM1.FQ_Execute_Origem.SQL.Text :=
      'SELECT COUNT(*) NR_QTD_TOT_REG FROM ' +
      IdentificadorFirebird(FrmPrincipal.FNomeTabelaCopiando) + ';';
    DM1.FQ_Execute_Origem.Open;
    vTotReg := DM1.FQ_Execute_Origem.FieldByName('NR_QTD_TOT_REG').AsInteger;

    FrmPrincipal.Log('TMigraDados - CopiarDados', 'Tabela ' + FrmPrincipal.FNomeTabelaCopiando + ', ' + IntToStr(vTotReg) + ' registros.');
    Synchronize(FrmPrincipal.GaugeTotal_Progresso);

    vTotRegTab := vTotReg + 1;
    Synchronize(SetaValorGaugeItemTotRegTab);

    DM1.BatMovReader.TableName :=
      IdentificadorFirebird(FrmPrincipal.FNomeTabelaCopiando);
    DM1.BatMovWriter.TableName :=
      IdentificadorFirebird(FrmPrincipal.FNomeTabelaCopiando);
    vPularTabela := False;
    AddMappings;

    if not vPularTabela then
    begin
      // DELETE e BatchMove usam a mesma conexão/transação do destino.
      // Se qualquer etapa falhar ou houver cancelamento, toda a tabela
      // retorna ao estado anterior ao início desta cópia.
      if DM1.FDCon_Destino.InTransaction then
        raise Exception.Create(
          'Já existe uma transação ativa na conexão de destino antes de processar a tabela ' +
          FrmPrincipal.FNomeTabelaCopiando + '.');

      DM1.FDCon_Destino.StartTransaction;
      try
        FrmPrincipal.Log('TMigraDados - CopiarDados',
          'Deletando dados da tabela ' + FrmPrincipal.FNomeTabelaCopiando +
          ' do banco de destino.');

        DM1.FQ_Execute_Destino.Close;
        DM1.FQ_Execute_Destino.SQL.Text :=
          'DELETE FROM ' +
          IdentificadorFirebird(FrmPrincipal.FNomeTabelaCopiando) + ';';
        DM1.FQ_Execute_Destino.ExecSQL;

        if vTotReg > 0 then
          FrmPrincipal.Log('TMigraDados - CopiarDados',
            'Copiando ' + IntToStr(vTotReg) + ' registros da tabela ' +
            FrmPrincipal.FNomeTabelaCopiando + '...')
        else
          FrmPrincipal.Log('TMigraDados - Origem vazia',
            'A tabela ' + FrmPrincipal.FNomeTabelaCopiando +
            ' está vazia na origem; destino limpo.');

        DM1.BatMov.Execute;

        if Terminated then
          raise EAbort.Create('Processo cancelado pelo usuário.');

        DM1.FDCon_Destino.Commit;
      except
        on E: Exception do
        begin
          if DM1.FDCon_Destino.InTransaction then
          begin
            try
              DM1.FDCon_Destino.Rollback;
            except
              on ERollback: Exception do
                FrmPrincipal.Log('TMigraDados - CopiarDados',
                  'ERRO ao reverter a tabela ' +
                  FrmPrincipal.FNomeTabelaCopiando + ': ' +
                  ERollback.Message);
            end;
          end;
          raise;
        end;
      end;

      FrmPrincipal.Log('TMigraDados - CopiarDados',
        'Tabela ' + FrmPrincipal.FNomeTabelaCopiando +
        ' processada e confirmada com sucesso.');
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
  FTriggersAtivas := TStringList.Create;
  FTriggersDesativadas := False;

  // A transação será controlada explicitamente por tabela, incluindo DELETE
  // e INSERT. Mantém CommitCount para o tamanho do Array DML, mas impede
  // que o BatchMove confirme lotes antes da conclusão da tabela.
  DM1.BatMov.Options := DM1.BatMov.Options - [poUseTransactions];
  DM1.BatMov.OnProgress := ProgressoBatch;
end;

procedure TMigraDados.DesativarTriggers;
begin
  Synchronize(FrmPrincipal.GaugeTotal_Progresso);
  Synchronize(SetaValorGaugeItemTriggers);

  // Guarda somente as triggers de usuário que estavam ativas antes da migração.
  // A restauração posterior não deve ativar triggers que já estavam inativas.
  FTriggersAtivas.Clear;
  DM1.FQ_Execute_Destino.Close;
  DM1.FQ_Execute_Destino.SQL.Text :=
    'SELECT TRIM(RDB$TRIGGER_NAME) AS NM_TRIGGER ' +
    'FROM RDB$TRIGGERS ' +
    'WHERE (RDB$SYSTEM_FLAG = 0 OR RDB$SYSTEM_FLAG IS NULL) ' +
    'AND RDB$TRIGGER_INACTIVE = 0';
  DM1.FQ_Execute_Destino.Open;
  while not DM1.FQ_Execute_Destino.Eof do
  begin
    FTriggersAtivas.Add(DM1.FQ_Execute_Destino.FieldByName('NM_TRIGGER').AsString.Trim);
    DM1.FQ_Execute_Destino.Next;
  end;
  DM1.FQ_Execute_Destino.Close;

  FrmPrincipal.Log('TMigraDados - DesativarTriggers',
    'Triggers ativas originais identificadas: ' + FTriggersAtivas.Count.ToString);

  DM1.FQ_DesativarTrigger_Destino.Close;
  DM1.FQ_DesativarTrigger_Destino.ExecSQL;
  FTriggersDesativadas := True;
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
    try
      // Restaura somente FKs ausentes: cobre falha parcial no DROP/ADD e cancelamento.
      try
        RestaurarChavesEstrangeiras;
      except
        on E: Exception do
        begin
          vSucesso := False;
          if vErro <> '' then
            vErro := vErro + ' | ';
          vErro := vErro + 'Falha ao restaurar chaves estrangeiras: ' + E.Message;
        end;
      end;

      // Restaura triggers mesmo quando uma etapa falha ou o usuário cancela.
      try
        RestaurarTriggers;
      except
        on E: Exception do
        begin
          vSucesso := False;
          if vErro <> '' then
            vErro := vErro + ' | ';
          vErro := vErro + 'Falha ao restaurar triggers: ' + E.Message;
        end;
      end;
    finally
      CoUnInitialize;
      FreeAndNil(FTriggersAtivas);

      // Finaliza uma única vez, inclusive em cancelamentos e exceções.
      Synchronize(FinalizaThread);
    end;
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
  // Permite que o cancelamento interrompa a tabela em andamento.
  // A exceção propaga até CopiarDados, que reverte a transação da tabela.
  if Terminated then
    raise EAbort.Create('Processo cancelado pelo usuário.');

  FrmPrincipal.Log('TMigraDados - ProgressoBatch',
    'Tabela: ' + FrmPrincipal.FNomeTabelaCopiando +
    '. Total Inserido: ' + DM1.BatMov.WriteCount.ToString);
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

function TMigraDados.PodeSincronizarGenerators: Boolean;
begin
  Result := True;

  if DM1.CDS_Mappings.RecordCount = 0 then
    Exit;

  DM1.CDS_Mappings.First;
  while not DM1.CDS_Mappings.Eof do
  begin
    // Uma linha sem campo de origem representa tabela preservada.
    if DM1.CDS_MappingsNM_CMP_ORG.AsString.Trim = '' then
    begin
      Result := False;
      Exit;
    end;

    // Um mapeamento diferente pode alterar o campo alimentado pelo generator.
    if (DM1.CDS_MappingsNM_CMP_DST.AsString.Trim <> '') and
      (not SameText(
        DM1.CDS_MappingsNM_CMP_ORG.AsString.Trim,
        DM1.CDS_MappingsNM_CMP_DST.AsString.Trim)) then
    begin
      Result := False;
      Exit;
    end;

    DM1.CDS_Mappings.Next;
  end;
end;

procedure TMigraDados.SetarGenerators;
var
  vScript: TStringList;
  NomeGenerator, ValorGenerator: string;

  function IdentificadorSQL(const Valor: string): string;
  begin
    Result := '"' + StringReplace(Valor.Trim, '"', '""', [rfReplaceAll]) + '"';
  end;

begin
  // Não reposiciona generators quando há tabelas preservadas ou campos renomeados.
  // O projeto não mantém metadados que relacionem generator, tabela e campo.
  if not PodeSincronizarGenerators then
  begin
    FrmPrincipal.Log('TMigraDados - SetarGenerators',
      'Sincronização automática ignorada: há exceções de tabelas ou mapeamentos de campos. ' +
      'Os generators do destino devem ser validados manualmente.');
    Synchronize(FrmPrincipal.GaugeTotal_Progresso);
    Synchronize(SetaValorGaugeItemGenerators);
    Synchronize(FrmPrincipal.GaugeItem_Progresso);
    Synchronize(FrmPrincipal.SalvaLog);
    Exit;
  end;

  vScript := TStringList.Create;
  try
    FrmPrincipal.Log('TMigraDados - SetarGenerators',
      'Lendo valores dos generators na origem...');
    Synchronize(FrmPrincipal.GaugeTotal_Progresso);
    Synchronize(SetaValorGaugeItemGenerators);

    DM1.FQ_Generators_Origem.First;
    while not DM1.FQ_Generators_Origem.Eof do
    begin
      if Terminated then
        raise EAbort.Create('Processo cancelado pelo usuário.');

      NomeGenerator := DM1.FQ_Generators_OrigemNM_GEN.AsString.Trim;
      DM1.FQ_Execute_Origem.Close;
      DM1.FQ_Execute_Origem.SQL.Text :=
        'SELECT GEN_ID(' + IdentificadorSQL(NomeGenerator) +
        ', 0) AS NR_VLR_GEN FROM RDB$DATABASE';
      DM1.FQ_Execute_Origem.Open;
      ValorGenerator := DM1.FQ_Execute_Origem.FieldByName('NR_VLR_GEN').AsString;
      DM1.FQ_Execute_Origem.Close;

      // SET GENERATOR é compatível com Firebird 2.5 e continua aceito
      // nas versões atuais; ALTER SEQUENCE RESTART não atende ao FB 2.5.
      vScript.Add('SET GENERATOR ' + IdentificadorSQL(NomeGenerator) +
        ' TO ' + ValorGenerator + ';');

      DM1.FQ_Generators_Origem.Next;
      Synchronize(FrmPrincipal.GaugeItem_Progresso);
    end;

    if Terminated then
      raise EAbort.Create('Processo cancelado pelo usuário.');

    FrmPrincipal.Log('TMigraDados - SetarGenerators',
      'Aplicando valores dos generators no destino...');
    DM1.FQ_Script_Destino.SQLScripts.Clear;
    if vScript.Count > 0 then
      DM1.FQ_Script_Destino.ExecuteScript(vScript);
    FrmPrincipal.Log('TMigraDados - SetarGenerators',
      'Generators atualizados.');
    Synchronize(FrmPrincipal.GaugeItem_Progresso);
    Synchronize(FrmPrincipal.SalvaLog);
  finally
    DM1.FQ_Execute_Origem.Close;
    vScript.Free;
  end;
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
