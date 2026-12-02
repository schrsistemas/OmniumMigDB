unit uDM1;

interface

uses
  System.SysUtils, System.Classes, FireDAC.Stan.Intf, FireDAC.Stan.Option, FireDAC.Stan.Error, FireDAC.UI.Intf, FireDAC.Phys.Intf, FireDAC.Stan.Def, FireDAC.Stan.Pool, FireDAC.Stan.Async, FireDAC.Phys, FireDAC.Phys.FB, FireDAC.Phys.FBDef,
  FireDAC.VCLUI.Wait, FireDAC.Comp.UI, FireDAC.Phys.IBBase, Data.DB, FireDAC.Comp.Client, FireDAC.Stan.Param, FireDAC.DatS, FireDAC.DApt.Intf, FireDAC.DApt, FireDAC.Comp.DataSet, FireDAC.Comp.ScriptCommands, FireDAC.Stan.Util, FireDAC.Comp.Script,
  FireDAC.Comp.BatchMove.SQL, FireDAC.Comp.BatchMove, FireDAC.Comp.BatchMove.DataSet, Math, Datasnap.DBClient;

type
  TDM1 = class(TDataModule)
    FDCon_Destino: TFDConnection;
    FDPhysFBDriverLink1: TFDPhysFBDriverLink;
    FDGUIxWaitCursor1: TFDGUIxWaitCursor;
    FDCon_Origem: TFDConnection;
    FQ_ListaTabelas_Origem: TFDQuery;
    FQ_AddChavesEstrangeiras_Destino: TFDQuery;
    FQ_DropChavesEstrangeiras_Destino: TFDQuery;
    FQ_Generators_Origem: TFDQuery;
    FQ_Execute_Destino: TFDQuery;
    FQ_Execute_Origem: TFDQuery;
    FQ_DesativarTrigger_Destino: TFDQuery;
    FQ_AtivarTrigger_Destino: TFDQuery;
    FQ_ListaTabelas_OrigemNM_TAB: TWideStringField;
    FQ_AddChavesEstrangeiras_DestinoTX_ADD_CHV_ETG: TMemoField;
    FQ_DropChavesEstrangeiras_DestinoTX_DRP_CHV_ETG: TWideStringField;
    FQ_Script_Destino: TFDScript;
    FQ_Generators_OrigemNM_GEN: TWideStringField;
    BatMov: TFDBatchMove;
    BatMovReader: TFDBatchMoveSQLReader;
    BatMovWriter: TFDBatchMoveSQLWriter;
    CDS_Mappings: TClientDataSet;
    CDS_MappingsNM_TAB: TStringField;
    CDS_MappingsNM_CMP_ORG: TStringField;
    CDS_MappingsNM_CMP_DST: TStringField;
    FQ_ListaIndices_Destino: TFDQuery;
    FQ_ListaIndices_DestinoNM_IND: TWideStringField;
  private
  public
    procedure AbreTabelas;
  end;

var
  DM1: TDM1;

implementation

{%CLASSGROUP 'Vcl.Controls.TControl'}


uses uFrmPrincipal;

{$R *.dfm}


constructor TDM1.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FScriptAddChaveEstrangeira := TStringList.Create;
  FScriptDropChaveEstrangeira := TStringList.Create;
  FScriptRecalculoIndices := TStringList.Create;
end;

destructor TDM1.Destroy;
begin
  FreeAndNil(FScriptAddChaveEstrangeira);
  FreeAndNil(FScriptDropChaveEstrangeira);
  FreeAndNil(FScriptRecalculoIndices);
  inherited Destroy;
end;

procedure TDM1.AbreTabelas;
var
  NomeConstraint, NomeTabela, NomeTabelaRef: string;
  CamposFK, CamposRef: TStringList;
  RegraUpdate, RegraDelete: string;

  function IdentificadorSQL(const Valor: string): string;
  begin
    Result := '"' + StringReplace(Valor.Trim, '"', '""', [rfReplaceAll]) + '"';
  end;

  function ListaIdentificadores(const Lista: TStringList): string;
  var
    I: Integer;
  begin
    Result := '';
    for I := 0 to Lista.Count - 1 do
    begin
      if Result <> '' then
        Result := Result + ', ';
      Result := Result + IdentificadorSQL(Lista[I]);
    end;
  end;

  procedure FinalizaConstraint;
  var
    SQL: string;
  begin
    if NomeConstraint = '' then
      Exit;
    SQL := 'ALTER TABLE ' + IdentificadorSQL(NomeTabela) +
      ' ADD CONSTRAINT ' + IdentificadorSQL(NomeConstraint) +
      ' FOREIGN KEY (' + ListaIdentificadores(CamposFK) + ')' +
      ' REFERENCES ' + IdentificadorSQL(NomeTabelaRef) +
      ' (' + ListaIdentificadores(CamposRef) + ')';
    // A gramática do Firebird 2.5 exige ON DELETE antes de ON UPDATE.
    if (RegraDelete <> '') and (not SameText(RegraDelete, 'NO ACTION')) then
      SQL := SQL + ' ON DELETE ' + RegraDelete;
    if (RegraUpdate <> '') and (not SameText(RegraUpdate, 'NO ACTION')) then
      SQL := SQL + ' ON UPDATE ' + RegraUpdate;
    FScriptAddChaveEstrangeira.Add(SQL + ';');
  end;

begin
  CamposFK := TStringList.Create;
  CamposRef := TStringList.Create;
  try
    try
      FScriptAddChaveEstrangeira.Clear;
      FScriptDropChaveEstrangeira.Clear;
      FScriptRecalculoIndices.Clear;

      FQ_ListaTabelas_Origem.Close;
      FQ_ListaTabelas_Origem.Open;
      FQ_ListaTabelas_Origem.FetchAll;
      QuantidadeTabelas := FQ_ListaTabelas_Origem.RecordCount;
      FQ_ListaTabelas_Origem.First;

      FQ_Generators_Origem.Close;
      FQ_Generators_Origem.Open;
      FQ_Generators_Origem.FetchAll;
      QuantidadeGenerators := FQ_Generators_Origem.RecordCount;
      FQ_Generators_Origem.First;

      FQ_ListaIndices_Destino.Close;
      FQ_ListaIndices_Destino.Open;
      FQ_ListaIndices_Destino.FetchAll;
      FQ_ListaIndices_Destino.First;
      while not FQ_ListaIndices_Destino.Eof do
      begin
        FScriptRecalculoIndices.Add(
          FQ_ListaIndices_Destino.FieldByName('NM_IND').AsString.Trim);
        FQ_ListaIndices_Destino.Next;
      end;
      FQ_ListaIndices_Destino.Close;

      // Usa o nome real da constraint, não presume que seja igual ao índice.
      FQ_DropChavesEstrangeiras_Destino.Close;
      FQ_DropChavesEstrangeiras_Destino.SQL.Text :=
        'SELECT ''ALTER TABLE '' || ''"'' || ' +
        'REPLACE(TRIM(RC.RDB$RELATION_NAME), ''"'', ''""'') || ''"'' || ' +
        ''' DROP CONSTRAINT '' || ''"'' || ' +
        'REPLACE(TRIM(RC.RDB$CONSTRAINT_NAME), ''"'', ''""'') || ''";'' AS TX_DRP_CHV_ETG ' +
        'FROM RDB$RELATION_CONSTRAINTS RC ' +
        'WHERE RC.RDB$CONSTRAINT_TYPE = ''FOREIGN KEY'' ' +
        'ORDER BY RC.RDB$RELATION_NAME, RC.RDB$CONSTRAINT_NAME';
      FQ_DropChavesEstrangeiras_Destino.Open;
      FQ_DropChavesEstrangeiras_Destino.FetchAll;
      while not FQ_DropChavesEstrangeiras_Destino.Eof do
      begin
        FScriptDropChaveEstrangeira.Add(
          FQ_DropChavesEstrangeiras_Destino.FieldByName('TX_DRP_CHV_ETG').AsString.Trim);
        FQ_DropChavesEstrangeiras_Destino.Next;
      end;
      FQ_DropChavesEstrangeiras_Destino.Close;

      // Uma linha por segmento, ordenada pela posição. LIST() não garante
      // a ordem dos campos e podia reconstruir incorretamente FKs compostas.
      FQ_AddChavesEstrangeiras_Destino.Close;
      FQ_AddChavesEstrangeiras_Destino.SQL.Text :=
        'SELECT TRIM(RC.RDB$CONSTRAINT_NAME) AS NM_CONSTRAINT, ' +
        'TRIM(RC.RDB$RELATION_NAME) AS NM_TABLE, ' +
        'TRIM(RC2.RDB$RELATION_NAME) AS NM_REF_TABLE, ' +
        'TRIM(IS1.RDB$FIELD_NAME) AS NM_FIELD, ' +
        'TRIM(IS2.RDB$FIELD_NAME) AS NM_REF_FIELD, ' +
        'IS1.RDB$FIELD_POSITION AS NR_POSITION, ' +
        'TRIM(RFC.RDB$UPDATE_RULE) AS TX_UPDATE_RULE, ' +
        'TRIM(RFC.RDB$DELETE_RULE) AS TX_DELETE_RULE ' +
        'FROM RDB$RELATION_CONSTRAINTS RC ' +
        'JOIN RDB$REF_CONSTRAINTS RFC ' +
        'ON RFC.RDB$CONSTRAINT_NAME = RC.RDB$CONSTRAINT_NAME ' +
        'JOIN RDB$INDICES I ON I.RDB$INDEX_NAME = RC.RDB$INDEX_NAME ' +
        'JOIN RDB$INDICES I2 ON I2.RDB$INDEX_NAME = I.RDB$FOREIGN_KEY ' +
        'JOIN RDB$RELATION_CONSTRAINTS RC2 ' +
        'ON RC2.RDB$INDEX_NAME = I2.RDB$INDEX_NAME ' +
        'AND RC2.RDB$CONSTRAINT_TYPE IN (''PRIMARY KEY'', ''UNIQUE'') ' +
        'JOIN RDB$INDEX_SEGMENTS IS1 ON IS1.RDB$INDEX_NAME = I.RDB$INDEX_NAME ' +
        'JOIN RDB$INDEX_SEGMENTS IS2 ' +
        'ON IS2.RDB$INDEX_NAME = I2.RDB$INDEX_NAME ' +
        'AND IS2.RDB$FIELD_POSITION = IS1.RDB$FIELD_POSITION ' +
        'WHERE RC.RDB$CONSTRAINT_TYPE = ''FOREIGN KEY'' ' +
        'ORDER BY RC.RDB$CONSTRAINT_NAME, IS1.RDB$FIELD_POSITION';
      FQ_AddChavesEstrangeiras_Destino.Open;
      FQ_AddChavesEstrangeiras_Destino.FetchAll;

      NomeConstraint := '';
      CamposFK.Clear;
      CamposRef.Clear;
      while not FQ_AddChavesEstrangeiras_Destino.Eof do
      begin
        if NomeConstraint <> FQ_AddChavesEstrangeiras_Destino.FieldByName('NM_CONSTRAINT').AsString then
        begin
          FinalizaConstraint;
          CamposFK.Clear;
          CamposRef.Clear;
          NomeConstraint := FQ_AddChavesEstrangeiras_Destino.FieldByName('NM_CONSTRAINT').AsString;
          NomeTabela := FQ_AddChavesEstrangeiras_Destino.FieldByName('NM_TABLE').AsString;
          NomeTabelaRef := FQ_AddChavesEstrangeiras_Destino.FieldByName('NM_REF_TABLE').AsString;
          RegraUpdate := FQ_AddChavesEstrangeiras_Destino.FieldByName('TX_UPDATE_RULE').AsString;
          RegraDelete := FQ_AddChavesEstrangeiras_Destino.FieldByName('TX_DELETE_RULE').AsString;
        end;
        CamposFK.Add(FQ_AddChavesEstrangeiras_Destino.FieldByName('NM_FIELD').AsString);
        CamposRef.Add(FQ_AddChavesEstrangeiras_Destino.FieldByName('NM_REF_FIELD').AsString);
        FQ_AddChavesEstrangeiras_Destino.Next;
      end;
      FinalizaConstraint;
      FQ_AddChavesEstrangeiras_Destino.Close;

      Self.BatMov.LogFileAction := laNone;
      Self.BatMov.Reader := Self.BatMovReader;
      Self.BatMov.Writer := Self.BatMovWriter;

    except
      on E: Exception do
      begin
        raise Exception.Create('Erro ao abrir as tabelas: ' + E.Message);
      end;
    end;
  finally
    CamposFK.Free;
    CamposRef.Free;
  end;
end;

end.
