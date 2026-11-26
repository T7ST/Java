USE signal_db;

TRUNCATE TABLE dados_tratados;

ALTER TABLE dados_tratados
    DROP INDEX uqDadosHash,
    DROP COLUMN hashLinha;

ALTER TABLE importacao_planilha
    DROP COLUMN linhasDuplicadas;
