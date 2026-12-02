# OmniumMigDB

Aplicativo desktop VCL desenvolvido em Delphi para migração de dados entre bancos Firebird, utilizando FireDAC Batch Move.

O projeto foi criado para copiar dados de uma base de origem para uma base de destino, com tratamento de relacionamentos, triggers, generators, índices e mapeamentos de campos.

## Funcionalidades identificadas no código

- Conexão independente com banco de origem e banco de destino.
- Leitura da lista de tabelas e generators da origem.
- Migração de dados com `TFDBatchMove`, `TFDBatchMoveSQLReader` e `TFDBatchMoveSQLWriter`.
- Mapeamento de campos e exclusão de tabelas por configuração.
- Tratamento de chaves estrangeiras e triggers no destino durante a migração.
- Recalculo de índices e atualização de generators ao final do processo.
- Progresso por tabela e progresso geral.
- Log operacional opcional.
- DataModule FireDAC dedicado à execução da thread de migração, com cópia dos parâmetros de conexão e dos mapeamentos antes do início do processamento.
- Carregamento de metadados, montagem de scripts de FKs e índices e execução do Batch Move realizados no DataModule da própria thread; somente a publicação de progresso, logs e scripts para a interface é sincronizada com a thread principal.

**Escopo atual:** o código consulta metadados específicos do Firebird. Migrar para outro SGBD não é apenas alterar um arquivo INI; exige adaptar consultas de catálogo, DDL e operações específicas do banco.

## Requisitos

- Windows.
- IDE Delphi compatível com o projeto VCL fornecido.
- FireDAC e driver Firebird disponíveis na instalação Delphi.
- Acesso de leitura ao banco de origem e permissões suficientes no banco de destino para as operações de migração.

O projeto está configurado inicialmente para a plataforma Win32. A disponibilidade de outras plataformas depende da configuração e das dependências da instalação Delphi utilizada.

## Compilação

1. Clone o repositório.
2. Abra `OmniumMigDB.dproj` na IDE Delphi compatível.
3. Confira a configuração e a plataforma selecionada.
4. Compile em ambiente de desenvolvimento.
5. Execute o aplicativo e configure as conexões de origem e destino pela janela de conexão.

Não há pipeline de build Delphi automatizado identificado nesta auditoria. A compilação deve ser validada na IDE e versão Delphi efetivamente utilizadas.

## Configuração dos bancos

Na primeira conexão, se os arquivos locais não existirem, o aplicativo solicita os parâmetros por meio do editor de conexão FireDAC e grava os arquivos ao lado do executável:

- `DBConfig_Origem.ini`
- `DBConfig_Destino.ini`

Esses arquivos contêm parâmetros de conexão e podem incluir usuário, senha e caminhos de banco. Eles são configurações locais e **não devem ser versionados**.

O arquivo `Mapping.ini` armazena exceções de tabelas e mapeamentos de campos. O repositório fornece `Mapping.example.ini` como referência. O aplicativo utiliza `Mapping.ini` ao lado do executável.

## Formato de mapeamento

O arquivo usa seções por tabela e pares campo de origem/campo de destino:

```ini
[NOME_TABELA]
NOME_CAMPO_ORIGEM=NOME_CAMPO_DESTINO
```

Uma seção sem campos pode ser usada como exceção para ignorar uma tabela, conforme a lógica atual de `AddMappings`.

## Atenção: operação destrutiva no destino

A implementação executa `DELETE FROM <tabela>` no destino antes de copiar os registros da origem. O `DELETE` e o `TFDBatchMove` são executados dentro de uma transação explícita por tabela. O gerenciamento transacional interno do Batch Move (`poUseTransactions`) é desabilitado para impedir commits intermediários dos lotes.

Se a cópia de uma tabela falhar ou for cancelada durante o Batch Move, a transação daquela tabela é revertida. O destino mantém, para essa tabela, os dados que existiam antes do início da tentativa. Cada tabela concluída é confirmada individualmente.

**Limite de atomicidade:** a migração inteira não é uma única transação. Se uma tabela posterior falhar, as tabelas anteriores que já foram confirmadas permanecem migradas. As alterações de estrutura (remoção/restauração de FKs, triggers, generators e índices) também não fazem parte de uma transação global única.

Portanto:

1. Faça backup verificável do banco de destino.
2. Teste primeiro em uma cópia isolada das bases.
3. Confirme que o destino é realmente a base que pode ser sobrescrita.
4. Valide contagens, integridade referencial, generators e índices após a execução.
5. Em caso de falha, identifique a última tabela confirmada e avalie também o estado das FKs e triggers.
6. Não trate o rollback por tabela como substituto de backup ou como garantia de reversão integral da migração.

O aplicativo não deve ser tratado como uma ferramenta de sincronização incremental ou de merge: o comportamento substitui os dados das tabelas processadas.

## Estrutura principal

- `OmniumMigDB.dpr` — ponto de entrada da aplicação.
- `OmniumMigDB.dproj` — configuração do projeto Delphi.
- `uFrmPrincipal.pas/.dfm` — interface e coordenação da migração.
- `uDM1.pas/.dfm` — conexões, consultas e componentes FireDAC.
- `uMigraDados.pas` — execução da migração em thread.
- `uFrmMapping.pas/.dfm` — interface de mapeamento.
- `Mapping.example.ini` — exemplo de configuração de mapeamento.

## Licença

Este projeto contém uma licença GNU General Public License v3.0 no arquivo [LICENSE](LICENSE).

## Contribuição e segurança

- [CONTRIBUTING.md](CONTRIBUTING.md) — ambiente, validação e orientações de contribuição.
- [SECURITY.md](SECURITY.md) — comunicação privada de vulnerabilidades.
- [AGENTS.md](AGENTS.md) — instruções de engenharia do repositório.

## Limitações conhecidas

- A thread de migração instancia seu próprio `TDM1` e seus componentes FireDAC; os parâmetros e os mapeamentos são capturados antes de iniciar a thread. O `FDManager` é ativado antes da criação da thread e as conexões privadas são abertas dentro da worker.
- O cursor VCL do FireDAC é desabilitado no DataModule da worker; o progresso visual é publicado pela sincronização com a interface.
- A leitura de metadados e a montagem dos scripts de FKs/índices também ocorrem no DataModule dedicado. As listas são copiadas para a interface apenas para exibição e gravação opcional.
- O DataModule dedicado é usado exclusivamente pela execução da migração, sem compartilhar conexões, queries, scripts ou Batch Move com o DataModule visual principal.
- A validação de compilação depende de uma instalação Delphi compatível; não foi executada nesta alteração.
- Não foram identificados testes automatizados no repositório durante esta auditoria.
- A estratégia atual de exclusão e cópia no destino requer backup e validação operacional.
- A sincronização de generators é suspensa quando há tabelas preservadas por exceção ou mapeamentos que renomeiam campos, pois o aplicativo não mantém uma relação explícita entre generator, tabela e campo. Nesses casos, os generators do destino devem ser validados manualmente.
- Quando a recriação de uma chave estrangeira falha, o aplicativo tenta contar registros filhos sem correspondência na tabela referenciada. A contagem é um diagnóstico; outras causas de falha de DDL ou metadados também podem impedir a recriação.
