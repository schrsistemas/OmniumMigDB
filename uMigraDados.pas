unit uMigraDados;

interface

uses Classes, SysUtils, StrUtils, ActiveX, Forms, DateUtils, FireDAC.Comp.BatchMove, Math, Variants, uDM1;

type
  TMigraDados = class(TThread)
  private
    vSucesso, vPularTabela: Boolean;
    vErro: String;
    vTotRegTab: Integer;
    FTriggersAtivas: TStringList;
    FTriggersDesativadas: Boolean;
    FDM: TDM1;
    FParamsOrigem: TStringList;
    FParamsDestino: TStringList;
    FMappingData: OleVariant;
    FLogOrigem: string;
    FLogMensagem: string;
    FNomeTabela: string;
    procedure AtualizarTabelaAtualSync;
    procedure Log(const AOrigem, AMensagem: string);
    procedure LogSync;
    procedure PublicarMetadadosSync;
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

procedure TMigraDados.AtualizarTabelaAtualSync;
begin
  FrmPrincipal.FNomeTabelaCopiando := FNomeTabela;
end;

procedure TMigraDados.Log(const AOrigem, AMensagem: string);
begin
  FLogOrigem := AOrigem;
  FLogMensagem := AMensagem;
  Synchronize(LogSync);
end;

procedure TMigraDados.LogSync;
begin
  FrmPrincipal.Log(FLogOrigem, FLogMensagem);
end;

uses uFrmPrincipal;

procedure TMigraDados.AddChavesEstrangeiras;
begin
  Synchronize(FrmPrincipal.GaugeTotal_Progresso);
  Synchronize(SetaValorGaugeItemChaveEstrangeira);

  Log('TMigraDados - AddChavesEstrangeiras', 'Adicionando Chaves Estrangeiras...');
  FDM.FQ_Script_Destino.SQLScripts.Clear;
  FDM.FQ_Script_Destino.ExecuteScript(FDM.ScriptAddChaveEstrangeira);
  Log('TMigraDados - AddChavesEstrangeiras', 'Chaves Estrangeiras adicionadas.');

  Synchronize(FrmPrincipal.GaugeItem_Progresso);
  Synchronize(FrmPrincipal.SalvaLog);
end;

procedure TMigraDados.AtivarTriggers;
begin
  Synchronize(FrmPrincipal.GaugeTotal_Progresso);
  Synchronize(SetaValorGaugeItemTriggers);

  Log('TMigraDados - AtivarTriggers',
    'Restaurando o estado original das triggers...');
  RestaurarTriggers;
  Log('TMigraDados - AtivarTriggers',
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
      FDM.FQ_Execute_Destino.Close;
      FDM.FQ_Execute_Destino.SQL.Text :=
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
      FDM.FQ_Execute_Destino.ParamByName('NM_TABELA').AsString := ATabela;
      FDM.FQ_Execute_Destino.ParamByName('NM_CONSTRAINT').AsString := AConstraint;
      FDM.FQ_Execute_Destino.Open;

      TabelaPai := '';
      while not FDM.FQ_Execute_Destino.Eof do
      begin
        TabelaPai := FDM.FQ_Execute_Destino.FieldByName('NM_TABELA_PAI').AsString.Trim;
        CamposFilhos.Add(FDM.FQ_Execute_Destino.FieldByName('NM_CAMPO_FILHO').AsString.Trim);
        CamposPais.Add(FDM.FQ_Execute_Destino.FieldByName('NM_CAMPO_PAI').AsString.Trim);
        FDM.FQ_Execute_Destino.Next;
      end;
      FDM.FQ_Execute_Destino.Close;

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

      FDM.FQ_Execute_Destino.SQL.Text := SQLDiagnostico;
      FDM.FQ_Execute_Destino.Open;
      Quantidade := FDM.FQ_Execute_Destino.FieldByName('NR_ORFAOS').AsInteger;
      FDM.FQ_Execute_Destino.Close;

      Result := 'Registros filhos sem pai correspondente: ' +
        Quantidade.ToString + '.';
    finally
      FDM.FQ_Execute_Destino.Close;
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
  if FDM.ScriptAddChaveEstrangeira.Count = 0 then
    Exit;

  ErrosRestauracao := TStringList.Create;
  try
    Log('TMigraDados - RestaurarChavesEstrangeiras',
      'Verificando e restaurando as chaves estrangeiras ausentes...');

    for I := 0 to FDM.ScriptAddChaveEstrangeira.Count - 1 do
  begin
    SQL := FDM.ScriptAddChaveEstrangeira[I];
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

    FDM.FQ_Execute_Destino.Close;
    FDM.FQ_Execute_Destino.SQL.Text :=
      'SELECT COUNT(*) AS NR_QTD ' +
      'FROM RDB$RELATION_CONSTRAINTS ' +
      'WHERE RDB$CONSTRAINT_TYPE = ''FOREIGN KEY'' ' +
      'AND RDB$RELATION_NAME = :NM_TABELA ' +
      'AND RDB$CONSTRAINT_NAME = :NM_CONSTRAINT';
    FDM.FQ_Execute_Destino.ParamByName('NM_TABELA').AsString := NomeTabela;
    FDM.FQ_Execute_Destino.ParamByName('NM_CONSTRAINT').AsString := NomeConstraint;
    FDM.FQ_Execute_Destino.Open;

    if FDM.FQ_Execute_Destino.FieldByName('NR_QTD').AsInteger = 0 then
    begin
      FDM.FQ_Execute_Destino.Close;
      FDM.FQ_Execute_Destino.SQL.Text := SQL;
      try
        FDM.FQ_Execute_Destino.ExecSQL;
        Log('TMigraDados - RestaurarChavesEstrangeiras',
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
          Log('TMigraDados - RestaurarChavesEstrangeiras',
            'ERRO: FK ' + NomeTabela + '.' + NomeConstraint + ': ' +
            E.Message + ' ' + SQL);
        end;
      end;
    end
    else
      FDM.FQ_Execute_Destino.Close;
    end;

    FDM.FQ_Execute_Destino.Close;
    if ErrosRestauracao.Count > 0 then
      raise Exception.Create('Não foi possível restaurar ' +
        ErrosRestauracao.Count.ToString + ' chave(s) estrangeira(s): ' +
        ErrosRestauracao.Text);

    Log('TMigraDados - RestaurarChavesEstrangeiras',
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

  FDM.FQ_Execute_Destino.Close;
  FDM.FQ_Execute_Destino.SQL.Text :=
    'UPDATE RDB$TRIGGERS SET RDB$TRIGGER_INACTIVE = 0 ' +
    'WHERE RDB$TRIGGER_NAME = :NM_TRIGGER ' +
    'AND (RDB$SYSTEM_FLAG = 0 OR RDB$SYSTEM_FLAG IS NULL)';

  for I := 0 to FTriggersAtivas.Count - 1 do
  begin
    FDM.FQ_Execute_Destino.ParamByName('NM_TRIGGER').AsString :=
      FTriggersAtivas[I];
    FDM.FQ_Execute_Destino.ExecSQL;
  end;

  FDM.FQ_Execute_Destino.Close;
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
  FDM.FQ_ListaTabelas_Origem.First;
  while not FDM.FQ_ListaTabelas_Origem.Eof do
  begin
    if Terminated then
      raise EAbort.Create('Processo cancelado pelo usuário.');

    FNomeTabela := FDM.FQ_ListaTabelas_OrigemNM_TAB.AsString.Trim;
    Synchronize(AtualizarTabelaAtualSync);

    FDM.FQ_Execute_Origem.Close;
    FDM.FQ_Execute_Origem.SQL.Text :=
      'SELECT COUNT(*) NR_QTD_TOT_REG FROM ' +
      IdentificadorFirebird(FNomeTabela) + ';';
    FDM.FQ_Execute_Origem.Open;
    vTotReg := FDM.FQ_Execute_Origem.FieldByName('NR_QTD_TOT_REG').AsInteger;

    Log('TMigraDados - CopiarDados', 'Tabela ' + FNomeTabela + ', ' + IntToStr(vTotReg) + ' registros.');
    Synchronize(FrmPrincipal.GaugeTotal_Progresso);

    vTotRegTab := vTotReg + 1;
    Synchronize(SetaValorGaugeItemTotRegTab);

    FDM.BatMovReader.TableName :=
      IdentificadorFirebird(FNomeTabela);
    FDM.BatMovWriter.TableName :=
      IdentificadorFirebird(FNomeTabela);
    vPularTabela := False;
    AddMappings;

    if not vPularTabela then
    begin
      // DELETE e BatchMove usam a mesma conexão/transação do destino.
      // Se qualquer etapa falhar ou houver cancelamento, toda a tabela
      // retorna ao estado anterior ao início desta cópia.
      if FDM.FDCon_Destino.InTransaction then
        raise Exception.Create(
          'Já existe uma transação ativa na conexão de destino antes de processar a tabela ' +
          FNomeTabela + '.');

      FDM.FDCon_Destino.StartTransaction;
      try
        Log('TMigraDados - CopiarDados',
          'Deletando dados da tabela ' + FNomeTabela +
          ' do banco de destino.');

        FDM.FQ_Execute_Destino.Close;
        FDM.FQ_Execute_Destino.SQL.Text :=
          'DELETE FROM ' +
          IdentificadorFirebird(FNomeTabela) + ';';
        FDM.FQ_Execute_Destino.ExecSQL;

        if vTotReg > 0 then
          Log('TMigraDados - CopiarDados',
            'Copiando ' + IntToStr(vTotReg) + ' registros da tabela ' +
            FNomeTabela + '...')
        else
          Log('TMigraDados - Origem vazia',
            'A tabela ' + FNomeTabela +
            ' está vazia na origem; destino limpo.');

        FDM.BatMov.Execute;

        if Terminated then
          raise EAbort.Create('Processo cancelado pelo usuário.');

        FDM.FDCon_Destino.Commit;
      except
        on E: Exception do
        begin
          if FDM.FDCon_Destino.InTransaction then
          begin
            try
              FDM.FDCon_Destino.Rollback;
            except
              on ERollback: Exception do
                Log('TMigraDados - CopiarDados',
                  'ERRO ao reverter a tabela ' +
                  FNomeTabela + ': ' +
                  ERollback.Message);
            end;
          end;
          raise;
        end;
      end;

      Log('TMigraDados - CopiarDados',
        'Tabela ' + FNomeTabela +
        ' processada e confirmada com sucesso.');
    end
    else
      Log('TMigraDados - CopiarDados', 'A tabela ' + FNomeTabela + ' foi preservada por estar na lista de exceção.');

    vPularTabela := False;

    Synchronize(FrmPrincipal.SalvaLog);
    Synchronize(FrmPrincipal.ProcessarMensagens);
    FDM.FQ_ListaTabelas_Origem.Next;
  end;
end;

procedure TMigraDados.AddMappings;
var
  I: Integer;
  NomeTabela: String;
  NomeCampoOrigem, NomeCampoDestino: String;
begin
  FDM.BatMov.Mappings.Clear;
  vPularTabela := False;

  if FDM.CDS_Mappings.RecordCount = 0 then
    Exit;

  NomeTabela := UpperCase(FDM.BatMovReader.TableName.Trim);
  FDM.CDS_Mappings.First;
  while not FDM.CDS_Mappings.Eof do
  begin
    if UpperCase(FDM.CDS_MappingsNM_TAB.AsString.Trim) = NomeTabela then
    begin
      NomeCampoOrigem := FDM.CDS_MappingsNM_CMP_ORG.AsString.Trim;
      NomeCampoDestino := FDM.CDS_MappingsNM_CMP_DST.AsString.Trim;

      if NomeCampoOrigem = '' then
      begin
        vPularTabela := True;
        Log('TMigraDados - AddMappings', 'Tabela ' + NomeTabela + ' marcada para exceção; nenhum dado será alterado no destino.');
      end
      else
      begin
        I := FDM.BatMov.Mappings.Count;
        FDM.BatMov.Mappings.Add;
        FDM.BatMov.Mappings.Items[I].SourceFieldName := NomeCampoOrigem;
        if NomeCampoDestino = '' then
          NomeCampoDestino := NomeCampoOrigem;
        FDM.BatMov.Mappings.Items[I].DestinationFieldName := NomeCampoDestino;

        Log('TMigraDados - AddMappings', 'Tabela: ' + NomeTabela + '. Campo origem: ' + NomeCampoOrigem + ' > Campo destino: ' + NomeCampoDestino);
      end;
    end;

    FDM.CDS_Mappings.Next;
  end;
end;

constructor TMigraDados.Create;
begin
  inherited Create(True);

  FreeOnTerminate := False;
  vSucesso := False;
  FTriggersAtivas := TStringList.Create;
  FTriggersDesativadas := False;
  FDM := nil;

  // Captura apenas valores/configuração no contexto da UI. Os componentes
  // FireDAC efetivamente usados pela thread serão instanciados dentro dela.
  FParamsOrigem := TStringList.Create;
  FParamsDestino := TStringList.Create;
  FParamsOrigem.Assign(DM1.FDCon_Origem.Params);
  FParamsDestino.Assign(DM1.FDCon_Destino.Params);

  if DM1.CDS_Mappings.Active then
    FMappingData := DM1.CDS_Mappings.Data
  else
    FMappingData := Null;
end;

procedure TMigraDados.DesativarTriggers;
begin
  Synchronize(FrmPrincipal.GaugeTotal_Progresso);
  Synchronize(SetaValorGaugeItemTriggers);

  // Guarda somente as triggers de usuário que estavam ativas antes da migração.
  // A restauração posterior não deve ativar triggers que já estavam inativas.
  FTriggersAtivas.Clear;
  FDM.FQ_Execute_Destino.Close;
  FDM.FQ_Execute_Destino.SQL.Text :=
    'SELECT TRIM(RDB$TRIGGER_NAME) AS NM_TRIGGER ' +
    'FROM RDB$TRIGGERS ' +
    'WHERE (RDB$SYSTEM_FLAG = 0 OR RDB$SYSTEM_FLAG IS NULL) ' +
    'AND RDB$TRIGGER_INACTIVE = 0';
  FDM.FQ_Execute_Destino.Open;
  while not FDM.FQ_Execute_Destino.Eof do
  begin
    FTriggersAtivas.Add(FDM.FQ_Execute_Destino.FieldByName('NM_TRIGGER').AsString.Trim);
    FDM.FQ_Execute_Destino.Next;
  end;
  FDM.FQ_Execute_Destino.Close;

  Log('TMigraDados - DesativarTriggers',
    'Triggers ativas originais identificadas: ' + FTriggersAtivas.Count.ToString);

  FDM.FQ_DesativarTrigger_Destino.Close;
  FDM.FQ_DesativarTrigger_Destino.ExecSQL;
  FTriggersDesativadas := True;
  Log('TMigraDados - DesativarTriggers', 'Triggers desativadas.');

  Synchronize(FrmPrincipal.GaugeItem_Progresso);
  Synchronize(FrmPrincipal.SalvaLog);
end;

procedure TMigraDados.ExcluirChavesEstrangeiras;
begin
  Synchronize(FrmPrincipal.GaugeTotal_Progresso);
  Synchronize(SetaValorGaugeItemChaveEstrangeira);

  Log('TMigraDados - ExcluirChavesEstrangeiras', 'Excluindo Chaves Estrangeiras...');
  FDM.FQ_Script_Destino.SQLScripts.Clear;
  FDM.FQ_Script_Destino.ExecuteScript(FDM.ScriptDropChaveEstrangeira);
  Log('TMigraDados - ExcluirChavesEstrangeiras', 'Chaves Estrangeiras excluídas.');

  Synchronize(FrmPrincipal.GaugeItem_Progresso);
  Synchronize(FrmPrincipal.SalvaLog);
end;

procedure TMigraDados.Execute;
begin
  CoInitialize(nil);
  try
    try
      // Cada thread possui seu próprio DataModule e, portanto, suas próprias
      // conexões, queries, scripts e componentes Batch Move.
      FDM := TDM1.Create(nil);

      // O DataModule da worker não deve manipular o cursor VCL a partir
      // da thread secundária. O progresso visual é atualizado via Synchronize.
      FDM.FDGUIxWaitCursor1.ScreenCursor := gcrNone;

      FDM.FDCon_Origem.Params.Assign(FParamsOrigem);
      FDM.FDCon_Destino.Params.Assign(FParamsDestino);
      if not VarIsNull(FMappingData) then
        FDM.CDS_Mappings.Data := FMappingData;

      // As conexões do DataModule dedicado não herdam o estado Connected
      // do DataModule visual; precisam ser abertas explicitamente na worker.
      FDM.FDCon_Origem.Open;
      FDM.FDCon_Destino.Open;

      FDM.BatMov.Options := FDM.BatMov.Options - [poUseTransactions];
      FDM.BatMov.OnProgress := ProgressoBatch;

      GetData;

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
      if Assigned(FDM) and FDM.FDCon_Destino.Connected then
      begin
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
      end
      else if FTriggersDesativadas then
      begin
        vSucesso := False;
        if vErro <> '' then
          vErro := vErro + ' | ';
        vErro := vErro +
          'Não foi possível restaurar triggers: conexão de destino indisponível.';
      end;
    finally
      FreeAndNil(FDM);
      FreeAndNil(FParamsOrigem);
      FreeAndNil(FParamsDestino);
      FMappingData := Null;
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
  Log('TMigraDados - GetData', 'Abrindo metadados de origem e destino...');
  FDM.AbreTabelas;
  Synchronize(PublicarMetadadosSync);
  Log('TMigraDados - GetData', 'Metadados carregados.');
  Synchronize(FrmPrincipal.SalvaLog);
end;

procedure TMigraDados.PublicarMetadadosSync;
begin
  // Somente a publicação de valores e listas para a UI ocorre na thread principal.
  FrmPrincipal.QuantTatelas := FDM.QuantidadeTabelas;
  FrmPrincipal.QuantGenerators := FDM.QuantidadeGenerators;
  FrmPrincipal.ScriptAddChaveEstrangeira.Assign(FDM.ScriptAddChaveEstrangeira);
  FrmPrincipal.ScriptDropChaveEstrangeira.Assign(FDM.ScriptDropChaveEstrangeira);
  FrmPrincipal.ScriptRecalculoIndices.Assign(FDM.ScriptRecalculoIndices);
  FrmPrincipal.SetaValorGaugeTotal;
  FrmPrincipal.SalvaScripts;
end;

procedure TMigraDados.ProgressoBatch(ASender: TObject; APhase: TFDBatchMovePhase);
begin
  // Permite que o cancelamento interrompa a tabela em andamento.
  // A exceção propaga até CopiarDados, que reverte a transação da tabela.
  if Terminated then
    raise EAbort.Create('Processo cancelado pelo usuário.');

  Log('TMigraDados - ProgressoBatch',
    'Tabela: ' + FNomeTabela +
    '. Total Inserido: ' + FDM.BatMov.WriteCount.ToString);
  Synchronize(ProgressoBatchSync);
end;

procedure TMigraDados.ProgressoBatchSync;
begin
  FrmPrincipal.GaugeItem_ProgressoGeral(FDM.BatMov.WriteCount);
end;

procedure TMigraDados.RecalculaIndices;
begin
  Synchronize(FrmPrincipal.GaugeTotal_Progresso);
  Synchronize(SetaValorGaugeItemRecalcIndices);

  Log('TMigraDados - RecalculaIndices', 'Recalculando indices...');
  FDM.FQ_Script_Destino.SQLScripts.Clear;
  FDM.FQ_Script_Destino.ExecuteScript(FDM.ScriptRecalculoIndices);
  Log('TMigraDados - RecalculaIndices', 'Indices recalculados.');

  Synchronize(FrmPrincipal.GaugeItem_Progresso);
  Synchronize(FrmPrincipal.SalvaLog);
end;

function TMigraDados.PodeSincronizarGenerators: Boolean;
begin
  Result := True;

  if FDM.CDS_Mappings.RecordCount = 0 then
    Exit;

  FDM.CDS_Mappings.First;
  while not FDM.CDS_Mappings.Eof do
  begin
    // Uma linha sem campo de origem representa tabela preservada.
    if FDM.CDS_MappingsNM_CMP_ORG.AsString.Trim = '' then
    begin
      Result := False;
      Exit;
    end;

    // Um mapeamento diferente pode alterar o campo alimentado pelo generator.
    if (FDM.CDS_MappingsNM_CMP_DST.AsString.Trim <> '') and
      (not SameText(
        FDM.CDS_MappingsNM_CMP_ORG.AsString.Trim,
        FDM.CDS_MappingsNM_CMP_DST.AsString.Trim)) then
    begin
      Result := False;
      Exit;
    end;

    FDM.CDS_Mappings.Next;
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
    Log('TMigraDados - SetarGenerators',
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
    Log('TMigraDados - SetarGenerators',
      'Lendo valores dos generators na origem...');
    Synchronize(FrmPrincipal.GaugeTotal_Progresso);
    Synchronize(SetaValorGaugeItemGenerators);

    FDM.FQ_Generators_Origem.First;
    while not FDM.FQ_Generators_Origem.Eof do
    begin
      if Terminated then
        raise EAbort.Create('Processo cancelado pelo usuário.');

      NomeGenerator := FDM.FQ_Generators_OrigemNM_GEN.AsString.Trim;
      FDM.FQ_Execute_Origem.Close;
      FDM.FQ_Execute_Origem.SQL.Text :=
        'SELECT GEN_ID(' + IdentificadorSQL(NomeGenerator) +
        ', 0) AS NR_VLR_GEN FROM RDB$DATABASE';
      FDM.FQ_Execute_Origem.Open;
      ValorGenerator := FDM.FQ_Execute_Origem.FieldByName('NR_VLR_GEN').AsString;
      FDM.FQ_Execute_Origem.Close;

      // SET GENERATOR é compatível com Firebird 2.5 e continua aceito
      // nas versões atuais; ALTER SEQUENCE RESTART não atende ao FB 2.5.
      vScript.Add('SET GENERATOR ' + IdentificadorSQL(NomeGenerator) +
        ' TO ' + ValorGenerator + ';');

      FDM.FQ_Generators_Origem.Next;
      Synchronize(FrmPrincipal.GaugeItem_Progresso);
    end;

    if Terminated then
      raise EAbort.Create('Processo cancelado pelo usuário.');

    Log('TMigraDados - SetarGenerators',
      'Aplicando valores dos generators no destino...');
    FDM.FQ_Script_Destino.SQLScripts.Clear;
    if vScript.Count > 0 then
      FDM.FQ_Script_Destino.ExecuteScript(vScript);
    Log('TMigraDados - SetarGenerators',
      'Generators atualizados.');
    Synchronize(FrmPrincipal.GaugeItem_Progresso);
    Synchronize(FrmPrincipal.SalvaLog);
  finally
    FDM.FQ_Execute_Origem.Close;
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
