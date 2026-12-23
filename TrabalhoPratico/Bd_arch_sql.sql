-- ============================================================================
-- Trabalho Pratico de Base de Dados (2026/2027) - UBI / DI
-- Sistema de rastreabilidade dos produtos vendidos numa rede de supermercados
-- Script completo de criacao e configuracao da base de dados (SQL Server)
--
-- Estrutura do script:
--   1. Criacao da base de dados
--   2. Tabelas e restricoes (fiel ao esquema relacional, 3FN + BookLedger)
--   3. Indices justificados pelas consultas mais frequentes
--   4. Funcoes definidas pelo utilizador (UDFs)
--   5. Triggers (BookLedger imutavel, alertas automaticos, bloqueio de vendas)
--   6. Stored Procedures (selagem, vendas, validacao, alertas, CSV, gestao)
--   7. Vistas (obrigatorias da seccao 8 + estatisticas da seccao 12)
--   8. Controlo de acessos (roles, logins, users, GRANT / DENY)
--   9. Povoamento base (utilizadores iniciais + procedure de povoamento final)
-- ============================================================================

SET NOCOUNT ON;
GO

-- ============================================================================
-- 1. CRIACAO DA BASE DE DADOS
-- ============================================================================

IF DB_ID(N'RastreabilidadeSupermercados') IS NULL
BEGIN
    CREATE DATABASE RastreabilidadeSupermercados;
END;
GO

USE RastreabilidadeSupermercados;
GO

-- Limpeza segura para permitir reexecucao limpa (RNF06 - reprodutibilidade)
DROP VIEW IF EXISTS dbo.vw_EstatisticasPorLoja;
DROP VIEW IF EXISTS dbo.vw_EvolucaoQuebrasFrio;
DROP VIEW IF EXISTS dbo.vw_NovosLotesUltimoMes;
DROP VIEW IF EXISTS dbo.vw_EstatisticasGlobais;
DROP VIEW IF EXISTS dbo.vw_EstadoCadeias;
DROP VIEW IF EXISTS dbo.vw_RastreabilidadeLote;
DROP VIEW IF EXISTS dbo.vw_ClassificacaoFornecedores;
DROP VIEW IF EXISTS dbo.vw_AlertasAtivos;
DROP VIEW IF EXISTS dbo.vw_ProdutosPorLoja;
DROP VIEW IF EXISTS dbo.vw_Ultimos5Lotes;
GO

DROP PROCEDURE IF EXISTS dbo.sp_CarregarTodosCSV;
DROP PROCEDURE IF EXISTS dbo.sp_PovoarDadosBase;
DROP PROCEDURE IF EXISTS dbo.sp_InicializarStockLojas;
DROP PROCEDURE IF EXISTS dbo.sp_ImportarVendasCSV;
DROP PROCEDURE IF EXISTS dbo.sp_ImportarEventosCSV;
DROP PROCEDURE IF EXISTS dbo.sp_ImportarLotesCSV;
DROP PROCEDURE IF EXISTS dbo.sp_ImportarLojasCSV;
DROP PROCEDURE IF EXISTS dbo.sp_ImportarCertificacoesCSV;
DROP PROCEDURE IF EXISTS dbo.sp_ImportarEmpresasCSV;
DROP PROCEDURE IF EXISTS dbo.sp_ImportarProdutosCSV;
DROP PROCEDURE IF EXISTS dbo.sp_ImportarEventoLinha;
DROP PROCEDURE IF EXISTS dbo.sp_ReverterFraudeEvento;
DROP PROCEDURE IF EXISTS dbo.sp_SimularFraudeEvento;
DROP PROCEDURE IF EXISTS dbo.sp_AlterarNotificacoes;
DROP PROCEDURE IF EXISTS dbo.sp_AutenticarUtilizador;
DROP PROCEDURE IF EXISTS dbo.sp_CriarUtilizador;
DROP PROCEDURE IF EXISTS dbo.sp_ResolverAlerta;
DROP PROCEDURE IF EXISTS dbo.sp_GerarAlertas;
DROP PROCEDURE IF EXISTS dbo.sp_ValidarTodasCadeias;
DROP PROCEDURE IF EXISTS dbo.sp_ValidarCadeiaLote;
DROP PROCEDURE IF EXISTS dbo.sp_VerificarCadeiaConsumidor;
DROP PROCEDURE IF EXISTS dbo.sp_RegistarVenda;
DROP PROCEDURE IF EXISTS dbo.sp_RegistarRecepcaoLoja;
DROP PROCEDURE IF EXISTS dbo.sp_AssociarDocumentoEvento;
DROP PROCEDURE IF EXISTS dbo.sp_RegistarEvento;
GO

DROP FUNCTION IF EXISTS dbo.fn_ClassificarAlerta;
DROP FUNCTION IF EXISTS dbo.fn_DesignacaoNivelAlerta;
DROP FUNCTION IF EXISTS dbo.fn_CalcularHashPalavraPasse;
DROP FUNCTION IF EXISTS dbo.fn_CalcularHashBloco;
GO

DROP TABLE IF EXISTS dbo.DISPONIVEL_EM;
DROP TABLE IF EXISTS dbo.ACOMPANHA;
DROP TABLE IF EXISTS dbo.CERTIFICACAO_EMPRESA;
DROP TABLE IF EXISTS dbo.VALIDACAO;
DROP TABLE IF EXISTS dbo.ALERTA;
DROP TABLE IF EXISTS dbo.VENDA;
DROP TABLE IF EXISTS dbo.BLOCOBOOKLEDGER;
DROP TABLE IF EXISTS dbo.EVENTO;
DROP TABLE IF EXISTS dbo.LOTE;
DROP TABLE IF EXISTS dbo.UTILIZADOR;
DROP TABLE IF EXISTS dbo.LOJA;
DROP TABLE IF EXISTS dbo.DOCUMENTO;
DROP TABLE IF EXISTS dbo.CERTIFICACAO;
DROP TABLE IF EXISTS dbo.EMPRESA;
DROP TABLE IF EXISTS dbo.PRODUTO;
GO

-- ============================================================================
-- 2. TABELAS E RESTRICOES (FIEL AO DIAGRAMA RELACIONAL)
-- ============================================================================

CREATE TABLE dbo.PRODUTO (
    EAN                   VARCHAR(20)    NOT NULL,
    nome                  NVARCHAR(150)  NOT NULL,
    categoria             NVARCHAR(50)   NOT NULL,
    descricao             NVARCHAR(500)  NOT NULL,
    unidade_venda         NVARCHAR(30)   NOT NULL,
    prazo_validade        INT            NOT NULL,
    temp_min              NUMERIC(5,2)   NOT NULL,
    temp_max              NUMERIC(5,2)   NOT NULL,
    condicoes_conservacao NVARCHAR(255)  NOT NULL,
    perecivel             BIT            NOT NULL CONSTRAINT DF_PRODUTO_perecivel DEFAULT (1),

    CONSTRAINT PK_PRODUTO PRIMARY KEY (EAN),
    CONSTRAINT CK_PRODUTO_unidade CHECK (unidade_venda IN (N'quilograma', N'kg', N'unidade', N'un', N'embalagem', N'emb')),
    CONSTRAINT CK_PRODUTO_prazo   CHECK (prazo_validade > 0),
    CONSTRAINT CK_PRODUTO_temp    CHECK (temp_min <= temp_max)
);
GO

CREATE TABLE dbo.EMPRESA (
    GLN    VARCHAR(20)   NOT NULL,
    nome   NVARCHAR(150) NOT NULL,
    pais   NVARCHAR(80)  NOT NULL,
    morada NVARCHAR(255) NOT NULL,
    nipc   VARCHAR(30)   NOT NULL,
    tipo   NVARCHAR(30)  NOT NULL,

    CONSTRAINT PK_EMPRESA PRIMARY KEY (GLN),
    CONSTRAINT UQ_EMPRESA_pais_nipc UNIQUE (pais, nipc),
    CONSTRAINT CK_EMPRESA_tipo CHECK (tipo IN (N'produtor', N'transformador', N'transportadora', N'distribuidor', N'loja'))
);
GO

CREATE TABLE dbo.CERTIFICACAO (
    id_certificado INT IDENTITY(1,1) NOT NULL,
    nome           NVARCHAR(100)     NOT NULL,
    tipo           NVARCHAR(50)      NOT NULL CONSTRAINT DF_CERTIFICACAO_tipo DEFAULT (N'Qualidade'),

    CONSTRAINT PK_CERTIFICACAO PRIMARY KEY (id_certificado),
    CONSTRAINT UQ_CERTIFICACAO_nome UNIQUE (nome)
);
GO

CREATE TABLE dbo.DOCUMENTO (
    id_documento      INT IDENTITY(1,1) NOT NULL,
    tipo              NVARCHAR(50)      NOT NULL,
    referencia        NVARCHAR(100)     NOT NULL,
    data_emissao      DATE              NOT NULL,
    entidade_emissora NVARCHAR(150)     NOT NULL,
    hash_ficheiro     CHAR(64)          NOT NULL,

    CONSTRAINT PK_DOCUMENTO PRIMARY KEY (id_documento),
    CONSTRAINT UQ_DOCUMENTO_tipo_ref UNIQUE (tipo, referencia),
    CONSTRAINT CK_DOCUMENTO_hash CHECK (LEN(hash_ficheiro) = 64)
);
GO

CREATE TABLE dbo.LOJA (
    id_loja          INT IDENTITY(1,1) NOT NULL,
    cidade           NVARCHAR(100)     NOT NULL,
    nome_responsavel NVARCHAR(150)     NOT NULL,
    codigo_interno   VARCHAR(30)       NOT NULL,
    GLN              VARCHAR(20)       NOT NULL,

    CONSTRAINT PK_LOJA PRIMARY KEY (id_loja),
    CONSTRAINT FK_LOJA_EMPRESA FOREIGN KEY (GLN) REFERENCES dbo.EMPRESA(GLN),
    CONSTRAINT UQ_LOJA_codigo_interno UNIQUE (codigo_interno),
    CONSTRAINT UQ_LOJA_GLN UNIQUE (GLN)
);
GO

CREATE TABLE dbo.UTILIZADOR (
    id_utilizador       INT IDENTITY(1,1) NOT NULL,
    nome_utilizador     NVARCHAR(80)      NOT NULL,
    hash_palavra_passe  VARCHAR(255)      NOT NULL,
    perfil              VARCHAR(30)       NOT NULL,
    notificacoes_ativas BIT               NOT NULL CONSTRAINT DF_UTILIZADOR_notif DEFAULT (1),
    id_loja             INT               NULL,
    GLN                 VARCHAR(20)       NULL,

    CONSTRAINT PK_UTILIZADOR PRIMARY KEY (id_utilizador),
    CONSTRAINT FK_UTILIZADOR_LOJA    FOREIGN KEY (id_loja) REFERENCES dbo.LOJA(id_loja),
    CONSTRAINT FK_UTILIZADOR_EMPRESA FOREIGN KEY (GLN)     REFERENCES dbo.EMPRESA(GLN),
    CONSTRAINT UQ_UTILIZADOR_nome UNIQUE (nome_utilizador),
    CONSTRAINT CK_UTILIZADOR_perfil CHECK (perfil IN ('administrador', 'operador', 'gestor_loja', 'consumidor')),
    CONSTRAINT CK_UTILIZADOR_associacao CHECK (
        (perfil = 'operador'    AND GLN IS NOT NULL AND id_loja IS NULL) OR
        (perfil = 'gestor_loja' AND id_loja IS NOT NULL AND GLN IS NULL) OR
        (perfil IN ('administrador', 'consumidor') AND GLN IS NULL AND id_loja IS NULL)
    )
);
GO

CREATE TABLE dbo.LOTE (
    id_lote       INT IDENTITY(1,1) NOT NULL,
    data_producao DATE              NOT NULL,
    data_validade DATE              NOT NULL,
    quantidade    NUMERIC(12,3)     NOT NULL,
    pais_origem   NVARCHAR(80)      NOT NULL,
    estado_atual  VARCHAR(30)       NOT NULL CONSTRAINT DF_LOTE_estado DEFAULT ('disponivel'),
    codigo_lote   VARCHAR(50)       NOT NULL,
    EAN           VARCHAR(20)       NOT NULL,
    GLN           VARCHAR(20)       NOT NULL,

    CONSTRAINT PK_LOTE PRIMARY KEY (id_lote),
    CONSTRAINT FK_LOTE_PRODUTO FOREIGN KEY (EAN) REFERENCES dbo.PRODUTO(EAN),
    CONSTRAINT FK_LOTE_EMPRESA FOREIGN KEY (GLN) REFERENCES dbo.EMPRESA(GLN),
    CONSTRAINT UQ_LOTE_codigo UNIQUE (codigo_lote),
    CONSTRAINT CK_LOTE_datas  CHECK (data_validade >= data_producao),
    CONSTRAINT CK_LOTE_qtd    CHECK (quantidade > 0),
    CONSTRAINT CK_LOTE_estado CHECK (estado_atual IN ('disponivel', 'esgotado', 'recolhido'))
);
GO

CREATE TABLE dbo.EVENTO (
    id_evento           INT IDENTITY(1,1) NOT NULL,
    tipo                NVARCHAR(50)      NOT NULL,
    data_hora           DATETIME          NOT NULL CONSTRAINT DF_EVENTO_data DEFAULT (GETDATE()),
    descricao_local     NVARCHAR(200)     NOT NULL,
    coordenadas         VARCHAR(60)       NOT NULL,
    temperatura         NUMERIC(5,2)      NULL,
    origem              NVARCHAR(200)     NULL,
    destino             NVARCHAR(200)     NULL,
    motivo_correcao     NVARCHAR(255)     NULL,
    id_lote             INT               NOT NULL,
    GLN                 VARCHAR(20)       NOT NULL,
    id_utilizador       INT               NOT NULL,
    id_evento_corrigido INT               NULL,

    CONSTRAINT PK_EVENTO PRIMARY KEY (id_evento),
    CONSTRAINT FK_EVENTO_LOTE       FOREIGN KEY (id_lote)             REFERENCES dbo.LOTE(id_lote),
    CONSTRAINT FK_EVENTO_EMPRESA    FOREIGN KEY (GLN)                 REFERENCES dbo.EMPRESA(GLN),
    CONSTRAINT FK_EVENTO_UTILIZADOR FOREIGN KEY (id_utilizador)       REFERENCES dbo.UTILIZADOR(id_utilizador),
    CONSTRAINT FK_EVENTO_CORRIGIDO  FOREIGN KEY (id_evento_corrigido) REFERENCES dbo.EVENTO(id_evento),
    CONSTRAINT CK_EVENTO_tipo CHECK (
        tipo IN (
            N'captura', N'producao', N'captura_producao', N'transformacao',
            N'transporte', N'recepcao', N'recepcao_armazem', N'recepcao_loja',
            N'armazenamento', N'embalamento', N'expedicao', N'venda',
            N'recolha', N'correcao'
        )
    ),
    CONSTRAINT CK_EVENTO_correcao CHECK (
        (id_evento_corrigido IS NULL OR id_evento_corrigido <> id_evento) AND
        (
            (tipo = N'correcao'  AND id_evento_corrigido IS NOT NULL AND motivo_correcao IS NOT NULL) OR
            (tipo <> N'correcao' AND id_evento_corrigido IS NULL)
        )
    )
);
GO

CREATE TABLE dbo.BLOCOBOOKLEDGER (
    id_bloco          INT IDENTITY(1,1) NOT NULL,
    hash_anterior     CHAR(64)          NOT NULL,
    hash_atual        CHAR(64)          NOT NULL,
    valor_aleatorio   BIGINT            NOT NULL,
    data_hora_registo DATETIME          NOT NULL CONSTRAINT DF_BLOCO_data DEFAULT (GETDATE()),
    id_evento         INT               NOT NULL,
    id_lote           INT               NOT NULL,

    CONSTRAINT PK_BLOCOBOOKLEDGER PRIMARY KEY (id_bloco),
    CONSTRAINT FK_BLOCO_EVENTO FOREIGN KEY (id_evento) REFERENCES dbo.EVENTO(id_evento),
    CONSTRAINT FK_BLOCO_LOTE   FOREIGN KEY (id_lote)   REFERENCES dbo.LOTE(id_lote),
    CONSTRAINT UQ_BLOCO_hash_atual        UNIQUE (hash_atual),
    CONSTRAINT UQ_BLOCO_id_evento         UNIQUE (id_evento),
    -- Garante que dois eventos simultaneos do mesmo lote nunca ficam ligados ao mesmo bloco anterior
    CONSTRAINT UQ_BLOCO_lote_hash_anterior UNIQUE (id_lote, hash_anterior),
    CONSTRAINT CK_BLOCO_hashes CHECK (LEN(hash_anterior) = 64 AND LEN(hash_atual) = 64)
);
GO

CREATE TABLE dbo.VENDA (
    id_venda       INT IDENTITY(1,1) NOT NULL,
    data_hora      DATETIME          NOT NULL CONSTRAINT DF_VENDA_data DEFAULT (GETDATE()),
    quantidade     NUMERIC(12,3)     NOT NULL,
    preco_unitario NUMERIC(10,2)     NOT NULL,
    id_lote        INT               NOT NULL,
    id_loja        INT               NOT NULL,

    CONSTRAINT PK_VENDA PRIMARY KEY (id_venda),
    CONSTRAINT FK_VENDA_LOTE FOREIGN KEY (id_lote) REFERENCES dbo.LOTE(id_lote),
    CONSTRAINT FK_VENDA_LOJA FOREIGN KEY (id_loja) REFERENCES dbo.LOJA(id_loja),
    CONSTRAINT CK_VENDA_qtd   CHECK (quantidade > 0),
    CONSTRAINT CK_VENDA_preco CHECK (preco_unitario >= 0)
);
GO

CREATE TABLE dbo.ALERTA (
    id_alerta              INT IDENTITY(1,1) NOT NULL,
    data_hora_geracao      DATETIME          NOT NULL CONSTRAINT DF_ALERTA_data DEFAULT (GETDATE()),
    prioridade             VARCHAR(20)       NOT NULL,
    nivel                  INT               NOT NULL,
    motivo                 NVARCHAR(255)     NOT NULL,
    estado                 VARCHAR(30)       NOT NULL CONSTRAINT DF_ALERTA_estado DEFAULT ('ativo'),
    data_hora_resolucao    DATETIME          NULL,
    id_utilizador_resolveu INT               NULL,
    id_lote                INT               NOT NULL,

    CONSTRAINT PK_ALERTA PRIMARY KEY (id_alerta),
    CONSTRAINT FK_ALERTA_UTILIZADOR FOREIGN KEY (id_utilizador_resolveu) REFERENCES dbo.UTILIZADOR(id_utilizador),
    CONSTRAINT FK_ALERTA_LOTE       FOREIGN KEY (id_lote)                REFERENCES dbo.LOTE(id_lote),
    CONSTRAINT CK_ALERTA_prioridade CHECK (prioridade IN ('baixa', 'media', 'alta')),
    CONSTRAINT CK_ALERTA_nivel      CHECK (nivel BETWEEN 1 AND 4),
    CONSTRAINT CK_ALERTA_estado     CHECK (estado IN ('ativo', 'resolvido')),
    CONSTRAINT CK_ALERTA_resolucao  CHECK (
        (estado = 'ativo'     AND data_hora_resolucao IS NULL     AND id_utilizador_resolveu IS NULL) OR
        (estado = 'resolvido' AND data_hora_resolucao IS NOT NULL AND id_utilizador_resolveu IS NOT NULL AND data_hora_resolucao >= data_hora_geracao)
    )
);
GO

CREATE TABLE dbo.VALIDACAO (
    id_validacao   INT IDENTITY(1,1) NOT NULL,
    data_hora      DATETIME          NOT NULL CONSTRAINT DF_VALIDACAO_data DEFAULT (GETDATE()),
    resultado      VARCHAR(30)       NOT NULL,
    ponto_de_falha NVARCHAR(255)     NULL,
    id_utilizador  INT               NOT NULL,
    id_lote        INT               NULL,

    CONSTRAINT PK_VALIDACAO PRIMARY KEY (id_validacao),
    CONSTRAINT FK_VALIDACAO_UTILIZADOR FOREIGN KEY (id_utilizador) REFERENCES dbo.UTILIZADOR(id_utilizador),
    CONSTRAINT FK_VALIDACAO_LOTE       FOREIGN KEY (id_lote)       REFERENCES dbo.LOTE(id_lote),
    CONSTRAINT CK_VALIDACAO_resultado  CHECK (resultado IN ('valida', 'encadeamento_quebrado', 'cadeia_comprometida')),
    CONSTRAINT CK_VALIDACAO_falha      CHECK (
        (resultado = 'valida'  AND ponto_de_falha IS NULL) OR
        (resultado <> 'valida' AND ponto_de_falha IS NOT NULL)
    )
);
GO

CREATE TABLE dbo.CERTIFICACAO_EMPRESA (
    GLN                VARCHAR(20)   NOT NULL,
    id_certificado     INT           NOT NULL,
    organismo_emissor  NVARCHAR(150) NOT NULL,
    data_validade      DATE          NOT NULL,
    numero_certificado NVARCHAR(80)  NOT NULL,

    CONSTRAINT PK_CERTIFICACAO_EMPRESA PRIMARY KEY (GLN, id_certificado),
    CONSTRAINT FK_CERT_EMP_EMPRESA      FOREIGN KEY (GLN)            REFERENCES dbo.EMPRESA(GLN),
    CONSTRAINT FK_CERT_EMP_CERTIFICACAO FOREIGN KEY (id_certificado) REFERENCES dbo.CERTIFICACAO(id_certificado),
    CONSTRAINT UQ_CERT_EMP_numero UNIQUE (organismo_emissor, numero_certificado)
);
GO

CREATE TABLE dbo.ACOMPANHA (
    id_documento INT NOT NULL,
    id_evento    INT NOT NULL,

    CONSTRAINT PK_ACOMPANHA PRIMARY KEY (id_documento, id_evento),
    CONSTRAINT FK_ACOMPANHA_DOCUMENTO FOREIGN KEY (id_documento) REFERENCES dbo.DOCUMENTO(id_documento),
    CONSTRAINT FK_ACOMPANHA_EVENTO    FOREIGN KEY (id_evento)    REFERENCES dbo.EVENTO(id_evento)
);
GO

CREATE TABLE dbo.DISPONIVEL_EM (
    id_lote               INT           NOT NULL,
    id_loja               INT           NOT NULL,
    quantidade_disponivel NUMERIC(12,3) NOT NULL,

    CONSTRAINT PK_DISPONIVEL_EM PRIMARY KEY (id_lote, id_loja),
    CONSTRAINT FK_DISP_LOTE FOREIGN KEY (id_lote) REFERENCES dbo.LOTE(id_lote),
    CONSTRAINT FK_DISP_LOJA FOREIGN KEY (id_loja) REFERENCES dbo.LOJA(id_loja),
    CONSTRAINT CK_DISP_qtd  CHECK (quantidade_disponivel >= 0)
);
GO

-- ============================================================================
-- 3. INDICES (RNF05 / SECCAO 8 / TAREFA 12)
-- ============================================================================

-- Linha cronologica de eventos por lote, atrasos e detecao de quebras de frio
CREATE NONCLUSTERED INDEX IX_EVENTO_lote_data
    ON dbo.EVENTO (id_lote, data_hora, id_evento)
    INCLUDE (tipo, temperatura, GLN, descricao_local);

-- Consulta de eventos por empresa/operador (App A)
CREATE NONCLUSTERED INDEX IX_EVENTO_gln_data
    ON dbo.EVENTO (GLN, data_hora DESC)
    INCLUDE (id_lote, tipo);

-- Percurso sequencial da cadeia na validacao e obtencao rapida do ultimo bloco
CREATE NONCLUSTERED INDEX IX_BLOCO_lote_bloco
    ON dbo.BLOCOBOOKLEDGER (id_lote, id_bloco)
    INCLUDE (hash_anterior, hash_atual, valor_aleatorio, id_evento);

-- Pesquisa de lotes por EAN (App C - consumidor)
CREATE NONCLUSTERED INDEX IX_LOTE_ean
    ON dbo.LOTE (EAN)
    INCLUDE (codigo_lote, estado_atual, data_producao, data_validade);

-- Consulta de lotes por fornecedor/empresa (App A) e estatisticas por fornecedor
CREATE NONCLUSTERED INDEX IX_LOTE_gln
    ON dbo.LOTE (GLN)
    INCLUDE (codigo_lote, estado_atual, data_producao, pais_origem);

-- Alertas de validade e filtros por estado (disponivel / recolhido / esgotado)
CREATE NONCLUSTERED INDEX IX_LOTE_estado_validade
    ON dbo.LOTE (estado_atual, data_validade)
    INCLUDE (codigo_lote, EAN, GLN);

-- Consulta e filtragem de alertas ativos por prioridade e nivel (App A e B)
CREATE NONCLUSTERED INDEX IX_ALERTA_estado_prio_nivel
    ON dbo.ALERTA (estado, prioridade, nivel)
    INCLUDE (id_lote, data_hora_geracao, motivo);

-- Historico de alertas por lote e contagem mensal por fornecedor
CREATE NONCLUSTERED INDEX IX_ALERTA_lote_data
    ON dbo.ALERTA (id_lote, data_hora_geracao DESC)
    INCLUDE (prioridade, nivel, estado);

-- Estatisticas e historico de vendas por loja (App B)
CREATE NONCLUSTERED INDEX IX_VENDA_loja_data
    ON dbo.VENDA (id_loja, data_hora DESC)
    INCLUDE (id_lote, quantidade, preco_unitario);

-- Total vendido por lote
CREATE NONCLUSTERED INDEX IX_VENDA_lote
    ON dbo.VENDA (id_lote)
    INCLUDE (id_loja, quantidade, preco_unitario);

-- Ultima validacao de cada lote (vw_EstadoCadeias e auditoria App C)
CREATE NONCLUSTERED INDEX IX_VALIDACAO_lote_data
    ON dbo.VALIDACAO (id_lote, data_hora DESC)
    INCLUDE (resultado, ponto_de_falha, id_utilizador);

-- Consulta rapida de existencias por loja (App B)
CREATE NONCLUSTERED INDEX IX_DISPONIVEL_loja
    ON dbo.DISPONIVEL_EM (id_loja)
    INCLUDE (id_lote, quantidade_disponivel);
GO

-- ============================================================================
-- 4. FUNCOES DEFINIDAS PELO UTILIZADOR (UDFs - SECCOES 6, 7.1, 8 E 11)
-- ============================================================================

-- 4.1 Calculo deterministico do hash SHA-256 de um bloco do BookLedger
-- Formula (Seccao 6):
--   SHA-256( id_lote | id_evento | tipo_evento | id_entidade | localizacao |
--            data_hora | temperatura | hash_anterior | valor_aleatorio )
-- Usa sempre NVARCHAR(MAX) e formato ISO-8601 (126) para garantir o mesmo hash
-- ao selar e ao validar (Seccao 7.1).
CREATE FUNCTION dbo.fn_CalcularHashBloco (
    @id_lote         INT,
    @id_evento       INT,
    @tipo_evento     NVARCHAR(50),
    @gln_entidade    VARCHAR(20),
    @localizacao     NVARCHAR(200),
    @data_hora       DATETIME,
    @temperatura     NUMERIC(5,2),
    @hash_anterior   CHAR(64),
    @valor_aleatorio BIGINT
)
RETURNS CHAR(64)
AS
BEGIN
    DECLARE @payload NVARCHAR(MAX);

    SET @payload =
        CAST(@id_lote AS NVARCHAR(20)) + N'|' +
        CAST(@id_evento AS NVARCHAR(20)) + N'|' +
        LOWER(LTRIM(RTRIM(@tipo_evento))) + N'|' +
        LTRIM(RTRIM(CAST(@gln_entidade AS NVARCHAR(20)))) + N'|' +
        LTRIM(RTRIM(@localizacao)) + N'|' +
        CONVERT(NVARCHAR(19), @data_hora, 126) + N'|' +
        ISNULL(CONVERT(NVARCHAR(20), @temperatura), N'NULL') + N'|' +
        UPPER(LTRIM(RTRIM(CAST(@hash_anterior AS NVARCHAR(64))))) + N'|' +
        CAST(@valor_aleatorio AS NVARCHAR(30));

    RETURN CONVERT(CHAR(64), HASHBYTES('SHA2_256', @payload), 2);
END;
GO

-- 4.2 Calculo deterministico do hash SHA-256 de palavra-passe (com salt por utilizador)
CREATE FUNCTION dbo.fn_CalcularHashPalavraPasse (
    @nome_utilizador NVARCHAR(80),
    @palavra_passe   NVARCHAR(200)
)
RETURNS CHAR(64)
AS
BEGIN
    DECLARE @salted NVARCHAR(MAX);
    SET @salted = LOWER(LTRIM(RTRIM(@nome_utilizador))) + N'|BD2627_SALT|' + @palavra_passe;
    RETURN CONVERT(CHAR(64), HASHBYTES('SHA2_256', @salted), 2);
END;
GO

-- 4.3 Designacao textual do nivel de alerta (Tabela 6)
CREATE FUNCTION dbo.fn_DesignacaoNivelAlerta (
    @nivel INT
)
RETURNS NVARCHAR(20)
AS
BEGIN
    RETURN CASE @nivel
        WHEN 1 THEN N'Conforme'
        WHEN 2 THEN N'Atenção'
        WHEN 3 THEN N'Grave'
        WHEN 4 THEN N'Crítico'
        ELSE N'Desconhecido'
    END;
END;
GO

-- 4.4 Classificacao de alertas (prioridade, nivel e designacao - Seccao 11 e Tabela 6)
-- @tipo_anomalia: 'quebra_frio', 'recolha', 'cadeia_comprometida', 'atraso',
--                 'validade', 'excesso_alertas_fornecedor', 'transito_longo'
-- @valor_metrica:
--   quebra_frio -> duracao em minutos fora do intervalo
--   atraso      -> duracao em horas entre eventos
--   validade    -> dias restantes ate a data de validade
--   excesso_alertas_fornecedor -> numero de alertas no mes
--   transito_longo -> racio face a media historica (ex: 1.50)
CREATE FUNCTION dbo.fn_ClassificarAlerta (
    @tipo_anomalia NVARCHAR(50),
    @valor_metrica NUMERIC(12,2)
)
RETURNS TABLE
AS
RETURN (
    SELECT
        v.prioridade,
        v.nivel,
        dbo.fn_DesignacaoNivelAlerta(v.nivel) AS designacao
    FROM (
        SELECT
            CASE
                WHEN @tipo_anomalia IN (N'recolha', N'cadeia_comprometida') THEN 'alta'
                WHEN @tipo_anomalia = N'quebra_frio' AND ISNULL(@valor_metrica, 0) > 30 THEN 'alta'
                WHEN @tipo_anomalia = N'quebra_frio' THEN 'media'
                WHEN @tipo_anomalia = N'atraso' AND ISNULL(@valor_metrica, 0) > 24 THEN 'media'
                WHEN @tipo_anomalia = N'atraso' THEN 'baixa'
                WHEN @tipo_anomalia = N'validade' AND ISNULL(@valor_metrica, 0) <= 0 THEN 'alta'
                WHEN @tipo_anomalia = N'validade' AND ISNULL(@valor_metrica, 0) < 7 THEN 'media'
                WHEN @tipo_anomalia = N'validade' AND ISNULL(@valor_metrica, 0) < 30 THEN 'baixa'
                WHEN @tipo_anomalia IN (N'excesso_alertas_fornecedor', N'transito_longo') THEN 'baixa'
                ELSE 'baixa'
            END AS prioridade,
            CASE
                WHEN @tipo_anomalia IN (N'recolha', N'cadeia_comprometida') THEN 4
                WHEN @tipo_anomalia = N'quebra_frio' AND ISNULL(@valor_metrica, 0) > 30 THEN 4
                WHEN @tipo_anomalia = N'quebra_frio' THEN 3
                WHEN @tipo_anomalia = N'atraso' AND ISNULL(@valor_metrica, 0) > 24 THEN 3
                WHEN @tipo_anomalia = N'atraso' AND ISNULL(@valor_metrica, 0) > 12 THEN 2
                WHEN @tipo_anomalia = N'validade' AND ISNULL(@valor_metrica, 0) <= 0 THEN 4
                WHEN @tipo_anomalia = N'validade' AND ISNULL(@valor_metrica, 0) < 30 THEN 2
                WHEN @tipo_anomalia IN (N'excesso_alertas_fornecedor', N'transito_longo') THEN 2
                ELSE 1
            END AS nivel
    ) AS v
);
GO

-- ============================================================================
-- 5. TRIGGERS (SECCOES 8, 11, RNF02 E TAREFA 9)
-- ============================================================================

-- 5.1 Imutabilidade do BookLedger: impede qualquer UPDATE ou DELETE de blocos
CREATE TRIGGER dbo.trg_BLOCOBOOKLEDGER_Imutavel
ON dbo.BLOCOBOOKLEDGER
AFTER UPDATE, DELETE
AS
BEGIN
    SET NOCOUNT ON;
    ROLLBACK TRANSACTION;
    THROW 51001, N'Operacao recusada: os blocos do BookLedger sao imutaveis e nao podem ser alterados nem eliminados.', 1;
END;
GO

-- 5.2 Geracao automatica de alertas e atualizacao de recolha ao inserir EVENTO
CREATE TRIGGER dbo.trg_EVENTO_AlertasEEstado
ON dbo.EVENTO
AFTER INSERT
AS
BEGIN
    SET NOCOUNT ON;

    -- (a) Eventos de Recolha: marca o lote como 'recolhido' e gera alerta Critico (nivel 4, prioridade alta)
    IF EXISTS (SELECT 1 FROM inserted WHERE LOWER(tipo) = N'recolha')
    BEGIN
        UPDATE l
        SET l.estado_atual = 'recolhido'
        FROM dbo.LOTE l
        INNER JOIN inserted i ON i.id_lote = l.id_lote
        WHERE LOWER(i.tipo) = N'recolha'
          AND l.estado_atual <> 'recolhido';

        INSERT INTO dbo.ALERTA (data_hora_geracao, prioridade, nivel, motivo, estado, id_lote)
        SELECT DISTINCT
            MIN(i.data_hora),
            c.prioridade,
            c.nivel,
            N'Lote recolhido do mercado (evento de recolha registado).',
            'ativo',
            i.id_lote
        FROM inserted i
        CROSS APPLY dbo.fn_ClassificarAlerta(N'recolha', 1) c
        WHERE LOWER(i.tipo) = N'recolha'
          AND NOT EXISTS (
              SELECT 1
              FROM dbo.ALERTA a
              WHERE a.id_lote = i.id_lote
                AND a.estado = 'ativo'
                AND a.motivo LIKE N'Lote recolhido%'
          )
        GROUP BY i.id_lote, c.prioridade, c.nivel;
    END;

    -- (b) Quebra da cadeia de frio: temperatura fora de [temp_min, temp_max]
    --     Se a leitura anterior de temperatura do lote tambem estava fora do intervalo
    --     e passaram > 30 minutos => Prioridade alta / Nivel 4 (Critico).
    --     Caso contrario => Prioridade media / Nivel 3 (Grave).
    INSERT INTO dbo.ALERTA (data_hora_geracao, prioridade, nivel, motivo, estado, id_lote)
    SELECT
        i.data_hora,
        c.prioridade,
        c.nivel,
        CASE
            WHEN dur.minutos_fora > 30 THEN
                CONCAT(
                    N'Quebra grave da cadeia de frio (> 30 min): ',
                    CONVERT(NVARCHAR(10), i.temperatura), N' °C (intervalo ',
                    CONVERT(NVARCHAR(10), p.temp_min), N' a ',
                    CONVERT(NVARCHAR(10), p.temp_max), N' °C; duracao ',
                    CAST(dur.minutos_fora AS NVARCHAR(10)), N' min).'
                )
            ELSE
                CONCAT(
                    N'Quebra moderada da cadeia de frio: ',
                    CONVERT(NVARCHAR(10), i.temperatura), N' °C (intervalo ',
                    CONVERT(NVARCHAR(10), p.temp_min), N' a ',
                    CONVERT(NVARCHAR(10), p.temp_max), N' °C).'
                )
        END,
        'ativo',
        i.id_lote
    FROM inserted i
    INNER JOIN dbo.LOTE l    ON l.id_lote = i.id_lote
    INNER JOIN dbo.PRODUTO p ON p.EAN     = l.EAN
    OUTER APPLY (
        SELECT TOP (1) e_prev.data_hora, e_prev.temperatura
        FROM dbo.EVENTO e_prev
        WHERE e_prev.id_lote = i.id_lote
          AND e_prev.id_evento <> i.id_evento
          AND e_prev.temperatura IS NOT NULL
          AND e_prev.data_hora <= i.data_hora
        ORDER BY e_prev.data_hora DESC, e_prev.id_evento DESC
    ) prev_t
    CROSS APPLY (
        SELECT CASE
            WHEN prev_t.temperatura IS NOT NULL
             AND (prev_t.temperatura < p.temp_min OR prev_t.temperatura > p.temp_max)
            THEN DATEDIFF(MINUTE, prev_t.data_hora, i.data_hora)
            ELSE 0
        END AS minutos_fora
    ) dur
    CROSS APPLY dbo.fn_ClassificarAlerta(N'quebra_frio', dur.minutos_fora) c
    WHERE i.temperatura IS NOT NULL
      AND (i.temperatura < p.temp_min OR i.temperatura > p.temp_max);

    -- (c) Atraso superior a 24 horas entre eventos de um produto perecivel
    --     (exclui eventos de Venda, Correcao e Recolha)
    INSERT INTO dbo.ALERTA (data_hora_geracao, prioridade, nivel, motivo, estado, id_lote)
    SELECT
        i.data_hora,
        c.prioridade,
        c.nivel,
        CONCAT(
            N'Atraso superior a 24h entre eventos de produto perecivel (',
            CAST(DATEDIFF(HOUR, prev_e.data_hora, i.data_hora) AS NVARCHAR(10)),
            N'h entre ', prev_e.tipo, N' e ', i.tipo, N').'
        ),
        'ativo',
        i.id_lote
    FROM inserted i
    INNER JOIN dbo.LOTE l    ON l.id_lote = i.id_lote
    INNER JOIN dbo.PRODUTO p ON p.EAN     = l.EAN
    OUTER APPLY (
        SELECT TOP (1) e_prev.data_hora, e_prev.tipo
        FROM dbo.EVENTO e_prev
        WHERE e_prev.id_lote = i.id_lote
          AND e_prev.id_evento <> i.id_evento
          AND LOWER(e_prev.tipo) NOT IN (N'venda', N'correcao', N'recolha')
          AND e_prev.data_hora <= i.data_hora
        ORDER BY e_prev.data_hora DESC, e_prev.id_evento DESC
    ) prev_e
    CROSS APPLY dbo.fn_ClassificarAlerta(
        N'atraso',
        CAST(DATEDIFF(MINUTE, prev_e.data_hora, i.data_hora) AS NUMERIC(12,2)) / 60.0
    ) c
    WHERE p.perecivel = 1
      AND LOWER(i.tipo) NOT IN (N'venda', N'correcao', N'recolha')
      AND prev_e.data_hora IS NOT NULL
      AND DATEDIFF(MINUTE, prev_e.data_hora, i.data_hora) > 24 * 60;

    -- (d) Mais de 5 alertas do mesmo fornecedor no mesmo mes (Prioridade baixa / Nivel 2)
    INSERT INTO dbo.ALERTA (data_hora_geracao, prioridade, nivel, motivo, estado, id_lote)
    SELECT
        MAX(i.data_hora),
        c.prioridade,
        c.nivel,
        CONCAT(
            N'Fornecedor ', l.GLN, N' ultrapassou 5 alertas no mes ',
            CONVERT(NVARCHAR(7), MAX(i.data_hora), 120), N'.'
        ),
        'ativo',
        MAX(i.id_lote)
    FROM inserted i
    INNER JOIN dbo.LOTE l ON l.id_lote = i.id_lote
    CROSS APPLY dbo.fn_ClassificarAlerta(N'excesso_alertas_fornecedor', 6) c
    WHERE (
        SELECT COUNT(*)
        FROM dbo.ALERTA a2
        INNER JOIN dbo.LOTE l2 ON l2.id_lote = a2.id_lote
        WHERE l2.GLN = l.GLN
          AND YEAR(a2.data_hora_geracao)  = YEAR(i.data_hora)
          AND MONTH(a2.data_hora_geracao) = MONTH(i.data_hora)
          AND a2.motivo NOT LIKE N'Fornecedor % ultrapassou 5 alertas%'
    ) > 5
      AND NOT EXISTS (
          SELECT 1
          FROM dbo.ALERTA a3
          INNER JOIN dbo.LOTE l3 ON l3.id_lote = a3.id_lote
          WHERE l3.GLN = l.GLN
            AND YEAR(a3.data_hora_geracao)  = YEAR(i.data_hora)
            AND MONTH(a3.data_hora_geracao) = MONTH(i.data_hora)
            AND a3.motivo LIKE N'Fornecedor % ultrapassou 5 alertas%'
      )
    GROUP BY l.GLN, c.prioridade, c.nivel;
END;
GO

-- 5.3 Protecao de vendas: impede venda de lotes recolhidos ou sem stock suficiente
--     e atualiza automaticamente DISPONIVEL_EM e estado_atual ('esgotado')
CREATE TRIGGER dbo.trg_VENDA_ValidarRecolhaEStock
ON dbo.VENDA
AFTER INSERT
AS
BEGIN
    SET NOCOUNT ON;

    -- 1) Recusa venda de lote recolhido (Teste 6 / RF06)
    IF EXISTS (
        SELECT 1
        FROM inserted i
        INNER JOIN dbo.LOTE l ON l.id_lote = i.id_lote
        WHERE l.estado_atual = 'recolhido'
    )
    BEGIN
        ROLLBACK TRANSACTION;
        THROW 51002, N'Venda recusada: nao e permitido vender um lote recolhido do mercado.', 1;
    END;

    -- 2) Verifica disponibilidade em stock na loja (DISPONIVEL_EM)
    ;WITH VendasAgregadas AS (
        SELECT id_lote, id_loja, SUM(quantidade) AS qtd_vendida
        FROM inserted
        GROUP BY id_lote, id_loja
    )
    SELECT 1
    FROM VendasAgregadas va
    LEFT JOIN dbo.DISPONIVEL_EM d
        ON d.id_lote = va.id_lote AND d.id_loja = va.id_loja
    WHERE d.id_lote IS NULL
       OR va.qtd_vendida > d.quantidade_disponivel;

    IF @@ROWCOUNT > 0
    BEGIN
        ROLLBACK TRANSACTION;
        THROW 51003, N'Venda recusada: quantidade superior a quantidade disponivel na loja.', 1;
    END;

    -- 3) Abate a quantidade vendida em DISPONIVEL_EM
    ;WITH VendasAgregadas AS (
        SELECT id_lote, id_loja, SUM(quantidade) AS qtd_vendida
        FROM inserted
        GROUP BY id_lote, id_loja
    )
    UPDATE d
    SET d.quantidade_disponivel = d.quantidade_disponivel - va.qtd_vendida
    FROM dbo.DISPONIVEL_EM d
    INNER JOIN VendasAgregadas va
        ON va.id_lote = d.id_lote AND va.id_loja = d.id_loja;

    -- 4) Marca o lote como 'esgotado' se a quantidade disponivel total chegar a zero
    UPDATE l
    SET l.estado_atual = 'esgotado'
    FROM dbo.LOTE l
    WHERE l.id_lote IN (SELECT DISTINCT id_lote FROM inserted)
      AND l.estado_atual = 'disponivel'
      AND (
          SELECT ISNULL(SUM(d.quantidade_disponivel), 0)
          FROM dbo.DISPONIVEL_EM d
          WHERE d.id_lote = l.id_lote
      ) <= 0;
END;
GO

-- ============================================================================
-- 6. STORED PROCEDURES (SECCOES 6, 7, 8, 9, 11 E 13)
-- ============================================================================

-- 6.1 Registo atomico de evento + selagem no BookLedger (RF03 / RNF04 / Seccao 6)
CREATE PROCEDURE dbo.sp_RegistarEvento
    @id_lote             INT,
    @tipo                NVARCHAR(50),
    @data_hora           DATETIME       = NULL,
    @descricao_local     NVARCHAR(200),
    @coordenadas         VARCHAR(60),
    @temperatura         NUMERIC(5,2)   = NULL,
    @origem              NVARCHAR(200)  = NULL,
    @destino             NVARCHAR(200)  = NULL,
    @GLN                 VARCHAR(20),
    @id_utilizador       INT,
    @id_evento_corrigido INT            = NULL,
    @motivo_correcao     NVARCHAR(255)  = NULL,
    @id_evento_out       INT            = NULL OUTPUT,
    @id_bloco_out        INT            = NULL OUTPUT,
    @hash_atual_out      CHAR(64)       = NULL OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    DECLARE @iniciou_transacao BIT = 0;
    DECLARE @data_producao     DATE;
    DECLARE @perfil_user       VARCHAR(30);
    DECLARE @gln_user          VARCHAR(20);
    DECLARE @id_loja_user      INT;
    DECLARE @gln_loja_user     VARCHAR(20);
    DECLARE @hash_anterior     CHAR(64);
    DECLARE @hash_atual        CHAR(64);
    DECLARE @valor_aleatorio   BIGINT;
    DECLARE @id_evento         INT;
    DECLARE @id_bloco          INT;
    DECLARE @virgula_pos       INT;
    DECLARE @lat_val           FLOAT;
    DECLARE @lon_val           FLOAT;

    SET @data_hora = ISNULL(@data_hora, GETDATE());

    BEGIN TRY
        IF @@TRANCOUNT = 0
        BEGIN
            BEGIN TRANSACTION;
            SET @iniciou_transacao = 1;
        END;

        -- Bloqueia o lote durante a transacao para serializar eventos simultaneos (Seccao 6)
        SELECT @data_producao = data_producao
        FROM dbo.LOTE WITH (UPDLOCK, HOLDLOCK)
        WHERE id_lote = @id_lote;

        IF @data_producao IS NULL
            THROW 52001, N'Lote inexistente.', 1;

        IF CAST(@data_hora AS DATE) < @data_producao
            THROW 52002, N'Data do evento anterior a data de producao do lote.', 1;

        IF NOT EXISTS (SELECT 1 FROM dbo.EMPRESA WHERE GLN = @GLN)
            THROW 52003, N'Empresa responsavel (GLN) inexistente.', 1;

        SELECT @perfil_user = perfil, @gln_user = GLN, @id_loja_user = id_loja
        FROM dbo.UTILIZADOR
        WHERE id_utilizador = @id_utilizador;

        IF @perfil_user IS NULL
            THROW 52004, N'Utilizador inexistente.', 1;

        IF @perfil_user = 'consumidor'
            THROW 52005, N'Consumidores nao tem permissao para registar eventos.', 1;

        IF @perfil_user = 'operador' AND @gln_user <> @GLN
            THROW 52006, N'Operador so pode registar eventos em nome da sua propria empresa.', 1;

        IF @perfil_user = 'gestor_loja'
        BEGIN
            SELECT @gln_loja_user = GLN FROM dbo.LOJA WHERE id_loja = @id_loja_user;
            IF @gln_loja_user <> @GLN
                THROW 52007, N'Gestor de loja so pode registar eventos em nome da sua propria loja.', 1;
        END;

        -- Validacao de coordenadas no formato 'lat,lon' quando aplicavel
        SET @virgula_pos = CHARINDEX(',', @coordenadas);
        IF @virgula_pos > 1
        BEGIN
            SET @lat_val = TRY_CAST(LTRIM(RTRIM(LEFT(@coordenadas, @virgula_pos - 1))) AS FLOAT);
            SET @lon_val = TRY_CAST(LTRIM(RTRIM(SUBSTRING(@coordenadas, @virgula_pos + 1, LEN(@coordenadas)))) AS FLOAT);

            IF @lat_val IS NULL OR @lon_val IS NULL
               OR @lat_val < -90.0 OR @lat_val > 90.0
               OR @lon_val < -180.0 OR @lon_val > 180.0
                THROW 52008, N'Coordenadas geograficas invalidas (latitude deve estar em [-90, 90] e longitude em [-180, 180]).', 1;
        END;

        -- Validacao adicional de evento de correcao
        IF LOWER(@tipo) = N'correcao'
        BEGIN
            IF @id_evento_corrigido IS NULL OR LTRIM(RTRIM(ISNULL(@motivo_correcao, N''))) = N''
                THROW 52009, N'Evento de correcao exige id_evento_corrigido e motivo_correcao.', 1;

            IF NOT EXISTS (
                SELECT 1
                FROM dbo.EVENTO
                WHERE id_evento = @id_evento_corrigido
                  AND id_lote = @id_lote
            )
                THROW 52010, N'O evento a corrigir nao existe ou pertence a outro lote.', 1;
        END;

        -- 1. Insere o evento
        INSERT INTO dbo.EVENTO (
            tipo, data_hora, descricao_local, coordenadas, temperatura,
            origem, destino, motivo_correcao, id_lote, GLN, id_utilizador, id_evento_corrigido
        )
        VALUES (
            @tipo, @data_hora, @descricao_local, @coordenadas, @temperatura,
            @origem, @destino, @motivo_correcao, @id_lote, @GLN, @id_utilizador, @id_evento_corrigido
        );

        SET @id_evento = SCOPE_IDENTITY();

        -- 2. Obtem o hash do bloco anterior do mesmo lote (ou 64 zeros para bloco genese)
        SELECT TOP (1) @hash_anterior = hash_atual
        FROM dbo.BLOCOBOOKLEDGER WITH (UPDLOCK, HOLDLOCK)
        WHERE id_lote = @id_lote
        ORDER BY id_bloco DESC;

        IF @hash_anterior IS NULL
            SET @hash_anterior = REPLICATE('0', 64);

        -- 3. Gera valor aleatorio (nonce positivo de 63 bits)
        SET @valor_aleatorio = CAST(CRYPT_GEN_RANDOM(8) AS BIGINT) & 9223372036854775807;

        -- 4. Calcula SHA-256 do bloco
        SET @hash_atual = dbo.fn_CalcularHashBloco(
            @id_lote, @id_evento, @tipo, @GLN, @descricao_local,
            @data_hora, @temperatura, @hash_anterior, @valor_aleatorio
        );

        -- 5. Insere o bloco selado no BookLedger
        INSERT INTO dbo.BLOCOBOOKLEDGER (
            hash_anterior, hash_atual, valor_aleatorio, data_hora_registo, id_evento, id_lote
        )
        VALUES (
            @hash_anterior, @hash_atual, @valor_aleatorio, GETDATE(), @id_evento, @id_lote
        );

        SET @id_bloco = SCOPE_IDENTITY();

        IF @iniciou_transacao = 1
            COMMIT TRANSACTION;

        SET @id_evento_out  = @id_evento;
        SET @id_bloco_out   = @id_bloco;
        SET @hash_atual_out = @hash_atual;
    END TRY
    BEGIN CATCH
        IF @iniciou_transacao = 1 AND @@TRANCOUNT > 0
            ROLLBACK TRANSACTION;
        THROW;
    END CATCH;
END;
GO

-- 6.2 Associar documento a um evento (RF04 - App A)
CREATE PROCEDURE dbo.sp_AssociarDocumentoEvento
    @id_evento         INT,
    @tipo              NVARCHAR(50),
    @referencia        NVARCHAR(100),
    @data_emissao      DATE,
    @entidade_emissora NVARCHAR(150),
    @hash_ficheiro     CHAR(64),
    @id_documento_out  INT = NULL OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    DECLARE @id_documento INT;

    IF NOT EXISTS (SELECT 1 FROM dbo.EVENTO WHERE id_evento = @id_evento)
        THROW 52020, N'Evento inexistente.', 1;

    SELECT @id_documento = id_documento
    FROM dbo.DOCUMENTO
    WHERE tipo = @tipo AND referencia = @referencia;

    IF @id_documento IS NULL
    BEGIN
        INSERT INTO dbo.DOCUMENTO (tipo, referencia, data_emissao, entidade_emissora, hash_ficheiro)
        VALUES (@tipo, @referencia, @data_emissao, @entidade_emissora, UPPER(@hash_ficheiro));

        SET @id_documento = SCOPE_IDENTITY();
    END;

    IF NOT EXISTS (
        SELECT 1 FROM dbo.ACOMPANHA
        WHERE id_documento = @id_documento AND id_evento = @id_evento
    )
    BEGIN
        INSERT INTO dbo.ACOMPANHA (id_documento, id_evento)
        VALUES (@id_documento, @id_evento);
    END;

    SET @id_documento_out = @id_documento;
END;
GO

-- 6.3 Registar recepcao de lote em loja (RF06 - App B)
CREATE PROCEDURE dbo.sp_RegistarRecepcaoLoja
    @id_lote              INT,
    @id_loja              INT,
    @quantidade_recebida  NUMERIC(12,3),
    @temperatura          NUMERIC(5,2) = NULL,
    @coordenadas          VARCHAR(60)  = '0.0000,0.0000',
    @id_utilizador        INT,
    @data_hora            DATETIME     = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    DECLARE @iniciou_transacao BIT = 0;
    DECLARE @gln_loja          VARCHAR(20);
    DECLARE @cidade_loja       NVARCHAR(100);
    DECLARE @estado_lote       VARCHAR(30);
    DECLARE @local_desc        NVARCHAR(200);

    IF @quantidade_recebida <= 0
        THROW 52030, N'A quantidade recebida deve ser positiva.', 1;

    SELECT @gln_loja = GLN, @cidade_loja = cidade
    FROM dbo.LOJA
    WHERE id_loja = @id_loja;

    IF @gln_loja IS NULL
        THROW 52031, N'Loja inexistente.', 1;

    SELECT @estado_lote = estado_atual
    FROM dbo.LOTE
    WHERE id_lote = @id_lote;

    IF @estado_lote IS NULL
        THROW 52032, N'Lote inexistente.', 1;

    IF @estado_lote = 'recolhido'
        THROW 52033, N'Nao e permitido rececionar para venda um lote recolhido.', 1;

    SET @local_desc = N'Loja ' + @cidade_loja;

    BEGIN TRY
        IF @@TRANCOUNT = 0
        BEGIN
            BEGIN TRANSACTION;
            SET @iniciou_transacao = 1;
        END;

        EXEC dbo.sp_RegistarEvento
            @id_lote         = @id_lote,
            @tipo            = N'Recepcao',
            @data_hora       = @data_hora,
            @descricao_local = @local_desc,
            @coordenadas     = @coordenadas,
            @temperatura     = @temperatura,
            @GLN             = @gln_loja,
            @id_utilizador   = @id_utilizador;

        IF EXISTS (SELECT 1 FROM dbo.DISPONIVEL_EM WHERE id_lote = @id_lote AND id_loja = @id_loja)
        BEGIN
            UPDATE dbo.DISPONIVEL_EM
            SET quantidade_disponivel = quantidade_disponivel + @quantidade_recebida
            WHERE id_lote = @id_lote AND id_loja = @id_loja;
        END
        ELSE
        BEGIN
            INSERT INTO dbo.DISPONIVEL_EM (id_lote, id_loja, quantidade_disponivel)
            VALUES (@id_lote, @id_loja, @quantidade_recebida);
        END;

        IF @iniciou_transacao = 1
            COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @iniciou_transacao = 1 AND @@TRANCOUNT > 0
            ROLLBACK TRANSACTION;
        THROW;
    END CATCH;
END;
GO

-- 6.4 Registo de venda em loja (RF06 / Teste 6 - App B)
CREATE PROCEDURE dbo.sp_RegistarVenda
    @id_lote         INT,
    @id_loja         INT,
    @quantidade      NUMERIC(12,3),
    @preco_unitario  NUMERIC(10,2),
    @id_utilizador   INT,
    @data_hora       DATETIME = NULL,
    @registar_evento BIT      = 1,
    @id_venda_out    INT      = NULL OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    DECLARE @iniciou_transacao BIT = 0;
    DECLARE @estado_lote       VARCHAR(30);
    DECLARE @codigo_lote       VARCHAR(50);
    DECLARE @gln_loja          VARCHAR(20);
    DECLARE @cidade_loja       NVARCHAR(100);
    DECLARE @perfil_user       VARCHAR(30);
    DECLARE @id_loja_user      INT;
    DECLARE @local_desc        NVARCHAR(200);

    SET @data_hora = ISNULL(@data_hora, GETDATE());

    SELECT @estado_lote = estado_atual, @codigo_lote = codigo_lote
    FROM dbo.LOTE
    WHERE id_lote = @id_lote;

    IF @estado_lote IS NULL
        THROW 52040, N'Lote inexistente.', 1;

    SELECT @gln_loja = GLN, @cidade_loja = cidade
    FROM dbo.LOJA
    WHERE id_loja = @id_loja;

    IF @gln_loja IS NULL
        THROW 52041, N'Loja inexistente.', 1;

    SELECT @perfil_user = perfil, @id_loja_user = id_loja
    FROM dbo.UTILIZADOR
    WHERE id_utilizador = @id_utilizador;

    IF @perfil_user IS NULL
        THROW 52042, N'Utilizador inexistente.', 1;

    IF @perfil_user = 'gestor_loja' AND @id_loja_user <> @id_loja
        THROW 52043, N'Gestor de loja so pode registar vendas na sua propria loja.', 1;

    IF @perfil_user NOT IN ('gestor_loja', 'administrador')
        THROW 52044, N'Perfil sem permissao para registar vendas.', 1;

    -- Se o lote estiver recolhido, regista alerta de prioridade alta (Seccao 11) e recusa a venda (Teste 6)
    IF @estado_lote = 'recolhido'
    BEGIN
        INSERT INTO dbo.ALERTA (data_hora_geracao, prioridade, nivel, motivo, estado, id_lote)
        VALUES (
            GETDATE(),
            'alta',
            4,
            CONCAT(N'Tentativa de venda do lote recolhido ', @codigo_lote, N' na loja ', @cidade_loja, N'.'),
            'ativo',
            @id_lote
        );

        THROW 51002, N'Venda recusada: nao e permitido vender um lote recolhido do mercado.', 1;
    END;

    SET @local_desc = N'Loja ' + @cidade_loja;

    BEGIN TRY
        IF @@TRANCOUNT = 0
        BEGIN
            BEGIN TRANSACTION;
            SET @iniciou_transacao = 1;
        END;

        -- O trigger trg_VENDA_ValidarRecolhaEStock valida stock/recolha, abate DISPONIVEL_EM
        -- e atualiza o estado para 'esgotado' se aplicavel
        INSERT INTO dbo.VENDA (data_hora, quantidade, preco_unitario, id_lote, id_loja)
        VALUES (@data_hora, @quantidade, @preco_unitario, @id_lote, @id_loja);

        SET @id_venda_out = SCOPE_IDENTITY();

        IF @registar_evento = 1
        BEGIN
            EXEC dbo.sp_RegistarEvento
                @id_lote         = @id_lote,
                @tipo            = N'Venda',
                @data_hora       = @data_hora,
                @descricao_local = @local_desc,
                @coordenadas     = '0.0000,0.0000',
                @temperatura     = NULL,
                @GLN             = @gln_loja,
                @id_utilizador   = @id_utilizador;
        END;

        IF @iniciou_transacao = 1
            COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @iniciou_transacao = 1 AND @@TRANCOUNT > 0
            ROLLBACK TRANSACTION;
        THROW;
    END CATCH;
END;
GO

-- 6.5 Verificacao somente-leitura da cadeia de um lote (para perfil Consumidor - Tabela 4)
--     Nao escreve em nenhuma tabela.
CREATE PROCEDURE dbo.sp_VerificarCadeiaConsumidor
    @id_lote INT
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @codigo_lote     VARCHAR(50);
    DECLARE @resultado       VARCHAR(30)   = 'valida';
    DECLARE @ponto_de_falha  NVARCHAR(255) = NULL;
    DECLARE @hash_esperado   CHAR(64)      = REPLICATE('0', 64);
    DECLARE @total_blocos    INT           = 0;

    DECLARE @id_bloco        INT;
    DECLARE @hash_anterior   CHAR(64);
    DECLARE @hash_atual      CHAR(64);
    DECLARE @valor_aleatorio BIGINT;
    DECLARE @id_evento       INT;
    DECLARE @tipo            NVARCHAR(50);
    DECLARE @gln             VARCHAR(20);
    DECLARE @descricao_local NVARCHAR(200);
    DECLARE @data_hora       DATETIME;
    DECLARE @temperatura     NUMERIC(5,2);
    DECLARE @hash_recalc     CHAR(64);

    SELECT @codigo_lote = codigo_lote
    FROM dbo.LOTE
    WHERE id_lote = @id_lote;

    IF @codigo_lote IS NULL
        THROW 52050, N'Lote inexistente.', 1;

    DECLARE cur_blocos CURSOR LOCAL FAST_FORWARD FOR
        SELECT
            b.id_bloco, b.hash_anterior, b.hash_atual, b.valor_aleatorio, b.id_evento,
            e.tipo, e.GLN, e.descricao_local, e.data_hora, e.temperatura
        FROM dbo.BLOCOBOOKLEDGER b
        LEFT JOIN dbo.EVENTO e ON e.id_evento = b.id_evento
        WHERE b.id_lote = @id_lote
        ORDER BY b.id_bloco ASC;

    OPEN cur_blocos;
    FETCH NEXT FROM cur_blocos INTO
        @id_bloco, @hash_anterior, @hash_atual, @valor_aleatorio, @id_evento,
        @tipo, @gln, @descricao_local, @data_hora, @temperatura;

    WHILE @@FETCH_STATUS = 0
    BEGIN
        SET @total_blocos = @total_blocos + 1;

        IF @hash_anterior <> @hash_esperado
        BEGIN
            SET @resultado = 'encadeamento_quebrado';
            SET @ponto_de_falha = CONCAT(
                N'Bloco ', @id_bloco, N' (evento ', @id_evento,
                N'): hash_anterior divergente do bloco anterior.'
            );
            BREAK;
        END;

        SET @hash_recalc = dbo.fn_CalcularHashBloco(
            @id_lote, @id_evento, @tipo, @gln, @descricao_local,
            @data_hora, @temperatura, @hash_anterior, @valor_aleatorio
        );

        IF @hash_recalc IS NULL OR @hash_recalc <> @hash_atual
        BEGIN
            SET @resultado = 'cadeia_comprometida';
            SET @ponto_de_falha = CONCAT(
                N'Bloco ', @id_bloco, N' (evento ', @id_evento,
                N'): hash recalculado nao coincide com o hash guardado (dados do evento alterados).'
            );
            BREAK;
        END;

        SET @hash_esperado = @hash_atual;

        FETCH NEXT FROM cur_blocos INTO
            @id_bloco, @hash_anterior, @hash_atual, @valor_aleatorio, @id_evento,
            @tipo, @gln, @descricao_local, @data_hora, @temperatura;
    END;

    CLOSE cur_blocos;
    DEALLOCATE cur_blocos;

    SELECT
        @id_lote        AS id_lote,
        @codigo_lote    AS codigo_lote,
        @total_blocos   AS total_blocos,
        @resultado      AS resultado,
        @ponto_de_falha AS ponto_de_falha;
END;
GO

-- 6.6 Validacao da cadeia de um lote com registo em auditoria (RF10 / Seccao 7)
CREATE PROCEDURE dbo.sp_ValidarCadeiaLote
    @id_lote            INT,
    @id_utilizador      INT,
    @retornar_resultado BIT           = 1,
    @resultado_out      VARCHAR(30)   = NULL OUTPUT,
    @ponto_falha_out    NVARCHAR(255) = NULL OUTPUT
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @codigo_lote     VARCHAR(50);
    DECLARE @resultado       VARCHAR(30)   = 'valida';
    DECLARE @ponto_de_falha  NVARCHAR(255) = NULL;
    DECLARE @hash_esperado   CHAR(64)      = REPLICATE('0', 64);
    DECLARE @total_blocos    INT           = 0;

    DECLARE @id_bloco        INT;
    DECLARE @hash_anterior   CHAR(64);
    DECLARE @hash_atual      CHAR(64);
    DECLARE @valor_aleatorio BIGINT;
    DECLARE @id_evento       INT;
    DECLARE @tipo            NVARCHAR(50);
    DECLARE @gln             VARCHAR(20);
    DECLARE @descricao_local NVARCHAR(200);
    DECLARE @data_hora       DATETIME;
    DECLARE @temperatura     NUMERIC(5,2);
    DECLARE @hash_recalc     CHAR(64);

    SELECT @codigo_lote = codigo_lote
    FROM dbo.LOTE
    WHERE id_lote = @id_lote;

    IF @codigo_lote IS NULL
        THROW 52050, N'Lote inexistente.', 1;

    IF NOT EXISTS (SELECT 1 FROM dbo.UTILIZADOR WHERE id_utilizador = @id_utilizador)
        THROW 52051, N'Utilizador inexistente.', 1;

    DECLARE cur_blocos CURSOR LOCAL FAST_FORWARD FOR
        SELECT
            b.id_bloco, b.hash_anterior, b.hash_atual, b.valor_aleatorio, b.id_evento,
            e.tipo, e.GLN, e.descricao_local, e.data_hora, e.temperatura
        FROM dbo.BLOCOBOOKLEDGER b
        LEFT JOIN dbo.EVENTO e ON e.id_evento = b.id_evento
        WHERE b.id_lote = @id_lote
        ORDER BY b.id_bloco ASC;

    OPEN cur_blocos;
    FETCH NEXT FROM cur_blocos INTO
        @id_bloco, @hash_anterior, @hash_atual, @valor_aleatorio, @id_evento,
        @tipo, @gln, @descricao_local, @data_hora, @temperatura;

    WHILE @@FETCH_STATUS = 0
    BEGIN
        SET @total_blocos = @total_blocos + 1;

        IF @hash_anterior <> @hash_esperado
        BEGIN
            SET @resultado = 'encadeamento_quebrado';
            SET @ponto_de_falha = CONCAT(
                N'Bloco ', @id_bloco, N' (evento ', @id_evento,
                N'): hash_anterior divergente do bloco anterior.'
            );
            BREAK;
        END;

        SET @hash_recalc = dbo.fn_CalcularHashBloco(
            @id_lote, @id_evento, @tipo, @gln, @descricao_local,
            @data_hora, @temperatura, @hash_anterior, @valor_aleatorio
        );

        IF @hash_recalc IS NULL OR @hash_recalc <> @hash_atual
        BEGIN
            SET @resultado = 'cadeia_comprometida';
            SET @ponto_de_falha = CONCAT(
                N'Bloco ', @id_bloco, N' (evento ', @id_evento,
                N'): hash recalculado nao coincide com o hash guardado (dados do evento alterados).'
            );
            BREAK;
        END;

        SET @hash_esperado = @hash_atual;

        FETCH NEXT FROM cur_blocos INTO
            @id_bloco, @hash_anterior, @hash_atual, @valor_aleatorio, @id_evento,
            @tipo, @gln, @descricao_local, @data_hora, @temperatura;
    END;

    CLOSE cur_blocos;
    DEALLOCATE cur_blocos;

    -- Regista a validacao na tabela de auditoria
    INSERT INTO dbo.VALIDACAO (data_hora, resultado, ponto_de_falha, id_utilizador, id_lote)
    VALUES (GETDATE(), @resultado, @ponto_de_falha, @id_utilizador, @id_lote);

    -- Se a cadeia falhou, gera alerta Critico (nivel 4, prioridade alta)
    IF @resultado <> 'valida'
    BEGIN
        IF NOT EXISTS (
            SELECT 1 FROM dbo.ALERTA
            WHERE id_lote = @id_lote
              AND estado = 'ativo'
              AND motivo LIKE N'Cadeia comprometida%'
        )
        BEGIN
            INSERT INTO dbo.ALERTA (data_hora_geracao, prioridade, nivel, motivo, estado, id_lote)
            SELECT
                GETDATE(),
                c.prioridade,
                c.nivel,
                LEFT(CONCAT(N'Cadeia comprometida na validacao: ', @ponto_de_falha), 255),
                'ativo',
                @id_lote
            FROM dbo.fn_ClassificarAlerta(N'cadeia_comprometida', 1) c;
        END;
    END;

    SET @resultado_out   = @resultado;
    SET @ponto_falha_out = @ponto_de_falha;

    IF @retornar_resultado = 1
    BEGIN
        SELECT
            @id_lote        AS id_lote,
            @codigo_lote    AS codigo_lote,
            @total_blocos   AS total_blocos,
            @resultado      AS resultado,
            @ponto_de_falha AS ponto_de_falha;
    END;
END;
GO

-- 6.7 Validacao global de todas as cadeias (RF10 / Seccao 7 - App C Admin)
CREATE PROCEDURE dbo.sp_ValidarTodasCadeias
    @id_utilizador INT
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @id_lote           INT;
    DECLARE @codigo_lote       VARCHAR(50);
    DECLARE @res               VARCHAR(30);
    DECLARE @falha             NVARCHAR(255);
    DECLARE @resultado_global  VARCHAR(30)   = 'valida';
    DECLARE @falha_global      NVARCHAR(255) = NULL;

    CREATE TABLE #ResumoValidacao (
        id_lote        INT,
        codigo_lote    VARCHAR(50),
        resultado      VARCHAR(30),
        ponto_de_falha NVARCHAR(255)
    );

    DECLARE cur_lotes CURSOR LOCAL FAST_FORWARD FOR
        SELECT id_lote, codigo_lote
        FROM dbo.LOTE
        ORDER BY id_lote ASC;

    OPEN cur_lotes;
    FETCH NEXT FROM cur_lotes INTO @id_lote, @codigo_lote;

    WHILE @@FETCH_STATUS = 0
    BEGIN
        EXEC dbo.sp_ValidarCadeiaLote
            @id_lote            = @id_lote,
            @id_utilizador      = @id_utilizador,
            @retornar_resultado = 0,
            @resultado_out      = @res OUTPUT,
            @ponto_falha_out    = @falha OUTPUT;

        INSERT INTO #ResumoValidacao (id_lote, codigo_lote, resultado, ponto_de_falha)
        VALUES (@id_lote, @codigo_lote, @res, @falha);

        IF @res <> 'valida' AND @resultado_global = 'valida'
        BEGIN
            SET @resultado_global = @res;
            SET @falha_global = LEFT(CONCAT(N'Lote ', @codigo_lote, N': ', @falha), 255);
        END;

        FETCH NEXT FROM cur_lotes INTO @id_lote, @codigo_lote;
    END;

    CLOSE cur_lotes;
    DEALLOCATE cur_lotes;

    -- Regista a validacao global (id_lote = NULL) na auditoria
    INSERT INTO dbo.VALIDACAO (data_hora, resultado, ponto_de_falha, id_utilizador, id_lote)
    VALUES (GETDATE(), @resultado_global, @falha_global, @id_utilizador, NULL);

    SELECT id_lote, codigo_lote, resultado, ponto_de_falha
    FROM #ResumoValidacao
    ORDER BY id_lote;
END;
GO

-- 6.8 Geracao periodica / sob pedido de alertas (Seccao 11 e Tabela 6)
CREATE PROCEDURE dbo.sp_GerarAlertas
    @data_referencia DATETIME = NULL
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @ref      DATETIME = ISNULL(@data_referencia, GETDATE());
    DECLARE @gerados  INT      = 0;

    -- 1. Lote recolhido ainda com stock disponivel em loja (Prioridade alta / Nivel 4)
    INSERT INTO dbo.ALERTA (data_hora_geracao, prioridade, nivel, motivo, estado, id_lote)
    SELECT
        @ref,
        c.prioridade,
        c.nivel,
        CONCAT(N'Lote recolhido ', l.codigo_lote, N' ainda apresenta stock em loja.'),
        'ativo',
        l.id_lote
    FROM dbo.LOTE l
    CROSS APPLY dbo.fn_ClassificarAlerta(N'recolha', 1) c
    WHERE l.estado_atual = 'recolhido'
      AND EXISTS (
          SELECT 1 FROM dbo.DISPONIVEL_EM d
          WHERE d.id_lote = l.id_lote AND d.quantidade_disponivel > 0
      )
      AND NOT EXISTS (
          SELECT 1 FROM dbo.ALERTA a
          WHERE a.id_lote = l.id_lote
            AND a.estado = 'ativo'
            AND a.motivo LIKE N'Lote recolhido % ainda apresenta stock%'
      );
    SET @gerados = @gerados + @@ROWCOUNT;

    -- 2. Validade expirada ou inferior a 7 dias em armazem/prateleira (Prioridade media / alta)
    INSERT INTO dbo.ALERTA (data_hora_geracao, prioridade, nivel, motivo, estado, id_lote)
    SELECT
        @ref,
        c.prioridade,
        c.nivel,
        CASE
            WHEN DATEDIFF(DAY, CAST(@ref AS DATE), l.data_validade) <= 0
                THEN CONCAT(N'Lote ', l.codigo_lote, N' com prazo de validade expirado (', CONVERT(NVARCHAR(10), l.data_validade, 120), N').')
            ELSE
                CONCAT(N'Validade inferior a 7 dias para o lote ', l.codigo_lote, N' (faltam ',
                       CAST(DATEDIFF(DAY, CAST(@ref AS DATE), l.data_validade) AS NVARCHAR(10)), N' dias).')
        END,
        'ativo',
        l.id_lote
    FROM dbo.LOTE l
    CROSS APPLY dbo.fn_ClassificarAlerta(N'validade', DATEDIFF(DAY, CAST(@ref AS DATE), l.data_validade)) c
    WHERE l.estado_atual = 'disponivel'
      AND DATEDIFF(DAY, CAST(@ref AS DATE), l.data_validade) < 7
      AND NOT EXISTS (
          SELECT 1 FROM dbo.ALERTA a
          WHERE a.id_lote = l.id_lote
            AND a.estado = 'ativo'
            AND (a.motivo LIKE N'Validade inferior a 7 dias%' OR a.motivo LIKE N'Lote % prazo de validade expirado%')
      );
    SET @gerados = @gerados + @@ROWCOUNT;

    -- 3. Validade entre 7 e 30 dias (Nivel 2 - Atencao, Tabela 6)
    INSERT INTO dbo.ALERTA (data_hora_geracao, prioridade, nivel, motivo, estado, id_lote)
    SELECT
        @ref,
        c.prioridade,
        c.nivel,
        CONCAT(
            N'Validade inferior a 30 dias para o lote ', l.codigo_lote, N' (faltam ',
            CAST(DATEDIFF(DAY, CAST(@ref AS DATE), l.data_validade) AS NVARCHAR(10)), N' dias).'
        ),
        'ativo',
        l.id_lote
    FROM dbo.LOTE l
    CROSS APPLY dbo.fn_ClassificarAlerta(N'validade', DATEDIFF(DAY, CAST(@ref AS DATE), l.data_validade)) c
    WHERE l.estado_atual = 'disponivel'
      AND DATEDIFF(DAY, CAST(@ref AS DATE), l.data_validade) >= 7
      AND DATEDIFF(DAY, CAST(@ref AS DATE), l.data_validade) < 30
      AND NOT EXISTS (
          SELECT 1 FROM dbo.ALERTA a
          WHERE a.id_lote = l.id_lote
            AND a.estado = 'ativo'
            AND a.motivo LIKE N'Validade inferior a 30 dias%'
      );
    SET @gerados = @gerados + @@ROWCOUNT;

    -- 4. Tempo de transito do lote muito acima da media historica do produto (Prioridade baixa / Nivel 2)
    ;WITH TransitoLote AS (
        SELECT
            l.id_lote,
            l.codigo_lote,
            l.EAN,
            DATEDIFF(HOUR, MIN(e.data_hora), MAX(e.data_hora)) AS horas_transito
        FROM dbo.LOTE l
        INNER JOIN dbo.EVENTO e ON e.id_lote = l.id_lote
        WHERE LOWER(e.tipo) = N'transporte'
        GROUP BY l.id_lote, l.codigo_lote, l.EAN
    ),
    MediaProduto AS (
        SELECT
            EAN,
            AVG(CAST(horas_transito AS FLOAT)) AS media_horas,
            COUNT(*) AS n_lotes
        FROM TransitoLote
        GROUP BY EAN
    )
    INSERT INTO dbo.ALERTA (data_hora_geracao, prioridade, nivel, motivo, estado, id_lote)
    SELECT
        @ref,
        c.prioridade,
        c.nivel,
        CONCAT(
            N'Tempo de transito do lote ', t.codigo_lote, N' (', CAST(t.horas_transito AS NVARCHAR(10)),
            N'h) muito acima da media historica do produto.'
        ),
        'ativo',
        t.id_lote
    FROM TransitoLote t
    INNER JOIN MediaProduto m ON m.EAN = t.EAN
    CROSS APPLY dbo.fn_ClassificarAlerta(N'transito_longo', 1.50) c
    WHERE (
        (m.n_lotes >= 2 AND t.horas_transito > m.media_horas * 1.5)
        OR (m.n_lotes = 1 AND t.horas_transito > 72)
    )
      AND NOT EXISTS (
          SELECT 1 FROM dbo.ALERTA a
          WHERE a.id_lote = t.id_lote
            AND a.estado = 'ativo'
            AND a.motivo LIKE N'Tempo de transito do lote%'
      );
    SET @gerados = @gerados + @@ROWCOUNT;

    SELECT @gerados AS alertas_gerados;
END;
GO

-- 6.9 Resolver alerta (RF08 - App A e B)
CREATE PROCEDURE dbo.sp_ResolverAlerta
    @id_alerta     INT,
    @id_utilizador INT
AS
BEGIN
    SET NOCOUNT ON;

    IF NOT EXISTS (SELECT 1 FROM dbo.UTILIZADOR WHERE id_utilizador = @id_utilizador)
        THROW 52060, N'Utilizador inexistente.', 1;

    IF NOT EXISTS (SELECT 1 FROM dbo.ALERTA WHERE id_alerta = @id_alerta)
        THROW 52061, N'Alerta inexistente.', 1;

    UPDATE dbo.ALERTA
    SET estado                 = 'resolvido',
        data_hora_resolucao    = CASE WHEN GETDATE() >= data_hora_geracao THEN GETDATE() ELSE data_hora_geracao END,
        id_utilizador_resolveu = @id_utilizador
    WHERE id_alerta = @id_alerta
      AND estado = 'ativo';

    IF @@ROWCOUNT = 0
        THROW 52062, N'O alerta ja se encontrava resolvido.', 1;
END;
GO

-- 6.10 Gestao de utilizadores e autenticacao (RF12 / RNF03)
CREATE PROCEDURE dbo.sp_CriarUtilizador
    @nome_utilizador     NVARCHAR(80),
    @palavra_passe       NVARCHAR(200),
    @perfil              VARCHAR(30),
    @notificacoes_ativas BIT          = 1,
    @id_loja             INT          = NULL,
    @GLN                 VARCHAR(20)  = NULL,
    @id_utilizador_out   INT          = NULL OUTPUT
AS
BEGIN
    SET NOCOUNT ON;

    IF LEN(LTRIM(RTRIM(ISNULL(@palavra_passe, N'')))) < 4
        THROW 52070, N'A palavra-passe deve ter pelo menos 4 caracteres.', 1;

    INSERT INTO dbo.UTILIZADOR (
        nome_utilizador, hash_palavra_passe, perfil, notificacoes_ativas, id_loja, GLN
    )
    VALUES (
        LTRIM(RTRIM(@nome_utilizador)),
        dbo.fn_CalcularHashPalavraPasse(@nome_utilizador, @palavra_passe),
        @perfil,
        @notificacoes_ativas,
        @id_loja,
        @GLN
    );

    SET @id_utilizador_out = SCOPE_IDENTITY();
END;
GO

CREATE PROCEDURE dbo.sp_AutenticarUtilizador
    @nome_utilizador NVARCHAR(80),
    @palavra_passe   NVARCHAR(200)
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @hash CHAR(64) = dbo.fn_CalcularHashPalavraPasse(@nome_utilizador, @palavra_passe);

    SELECT
        u.id_utilizador,
        u.nome_utilizador,
        u.perfil,
        u.notificacoes_ativas,
        u.id_loja,
        l.codigo_interno AS codigo_loja,
        l.cidade         AS cidade_loja,
        u.GLN,
        e.nome           AS nome_empresa
    FROM dbo.UTILIZADOR u
    LEFT JOIN dbo.LOJA l    ON l.id_loja = u.id_loja
    LEFT JOIN dbo.EMPRESA e ON e.GLN     = COALESCE(u.GLN, l.GLN)
    WHERE u.nome_utilizador    = LTRIM(RTRIM(@nome_utilizador))
      AND u.hash_palavra_passe = @hash;
END;
GO

CREATE PROCEDURE dbo.sp_AlterarNotificacoes
    @id_utilizador       INT,
    @notificacoes_ativas BIT
AS
BEGIN
    SET NOCOUNT ON;

    UPDATE dbo.UTILIZADOR
    SET notificacoes_ativas = @notificacoes_ativas
    WHERE id_utilizador = @id_utilizador;

    IF @@ROWCOUNT = 0
        THROW 52071, N'Utilizador inexistente.', 1;
END;
GO

-- 6.11 Demonstracao controlada de fraude (Teste 4 / App C - Administrador)
--      Simula um ataque privilegiado (DBA) que altera diretamente um evento na BD
--      sem alterar o BookLedger, para demonstrar a detecao por sp_ValidarCadeiaLote.
CREATE PROCEDURE dbo.sp_SimularFraudeEvento
    @id_evento        INT,
    @nova_temperatura NUMERIC(5,2)  = NULL,
    @novo_local       NVARCHAR(200) = NULL
WITH EXECUTE AS OWNER
AS
BEGIN
    SET NOCOUNT ON;

    IF NOT EXISTS (SELECT 1 FROM dbo.EVENTO WHERE id_evento = @id_evento)
        THROW 52080, N'Evento inexistente.', 1;

    IF @nova_temperatura IS NULL AND @novo_local IS NULL
        THROW 52081, N'Indique pelo menos @nova_temperatura ou @novo_local para simular a fraude.', 1;

    -- Devolve os valores originais antes da adulteracao (para consulta/reversao na demo)
    SELECT
        id_evento,
        id_lote,
        temperatura     AS temperatura_original,
        descricao_local AS local_original
    FROM dbo.EVENTO
    WHERE id_evento = @id_evento;

    UPDATE dbo.EVENTO
    SET temperatura     = COALESCE(@nova_temperatura, temperatura),
        descricao_local = COALESCE(@novo_local, descricao_local)
    WHERE id_evento = @id_evento;
END;
GO

CREATE PROCEDURE dbo.sp_ReverterFraudeEvento
    @id_evento            INT,
    @temperatura_original NUMERIC(5,2)  = NULL,
    @local_original       NVARCHAR(200) = NULL
WITH EXECUTE AS OWNER
AS
BEGIN
    SET NOCOUNT ON;

    UPDATE dbo.EVENTO
    SET temperatura     = COALESCE(@temperatura_original, temperatura),
        descricao_local = COALESCE(@local_original, descricao_local)
    WHERE id_evento = @id_evento;
END;
GO

-- 6.12 Importacao validada de uma linha de evento CSV (RF05 / Teste 1 - App A)
CREATE PROCEDURE dbo.sp_ImportarEventoLinha
    @codigo_lote         VARCHAR(50),
    @tipo_evento         NVARCHAR(50),
    @data_hora_txt       VARCHAR(50),
    @gln_entidade        VARCHAR(20),
    @localizacao         NVARCHAR(200),
    @latitude_txt        VARCHAR(30),
    @longitude_txt       VARCHAR(30),
    @temperatura_txt     VARCHAR(30)   = NULL,
    @documento_tipo      NVARCHAR(50)  = NULL,
    @documento_ref       NVARCHAR(100) = NULL,
    @id_evento_corrigido INT           = NULL,
    @observacoes         NVARCHAR(255) = NULL,
    @id_utilizador       INT,
    @id_evento_out       INT           = NULL OUTPUT
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @id_lote     INT;
    DECLARE @data_hora   DATETIME;
    DECLARE @lat         FLOAT;
    DECLARE @lon         FLOAT;
    DECLARE @temp        NUMERIC(5,2) = NULL;
    DECLARE @coords      VARCHAR(60);
    DECLARE @motivo      NVARCHAR(255) = NULL;
    DECLARE @doc_hash    CHAR(64);
    DECLARE @nome_emp    NVARCHAR(150);

    SELECT @id_lote = id_lote FROM dbo.LOTE WHERE codigo_lote = LTRIM(RTRIM(@codigo_lote));
    IF @id_lote IS NULL
        THROW 53001, N'Codigo de lote inexistente na base de dados.', 1;

    SET @data_hora = TRY_CONVERT(DATETIME, LTRIM(RTRIM(@data_hora_txt)), 126);
    IF @data_hora IS NULL
        THROW 53002, N'Data/hora invalida (formato esperado: AAAA-MM-DDTHH:MM:SS).', 1;

    SET @lat = TRY_CAST(LTRIM(RTRIM(@latitude_txt)) AS FLOAT);
    SET @lon = TRY_CAST(LTRIM(RTRIM(@longitude_txt)) AS FLOAT);
    IF @lat IS NULL OR @lon IS NULL OR @lat < -90.0 OR @lat > 90.0 OR @lon < -180.0 OR @lon > 180.0
        THROW 53003, N'Latitude ou longitude fora dos limites validos.', 1;

    IF LTRIM(RTRIM(ISNULL(@temperatura_txt, ''))) <> ''
    BEGIN
        SET @temp = TRY_CAST(LTRIM(RTRIM(@temperatura_txt)) AS NUMERIC(5,2));
        IF @temp IS NULL
            THROW 53004, N'Valor de temperatura invalido (nao numerico).', 1;
    END;

    IF LOWER(LTRIM(RTRIM(@tipo_evento))) NOT IN (
        N'captura', N'producao', N'captura_producao', N'transformacao',
        N'transporte', N'recepcao', N'recepcao_armazem', N'recepcao_loja',
        N'armazenamento', N'embalamento', N'expedicao', N'venda',
        N'recolha', N'correcao'
    )
        THROW 53005, N'Tipo de evento desconhecido/invalido.', 1;

    IF LOWER(LTRIM(RTRIM(@tipo_evento))) = N'correcao'
    BEGIN
        SET @motivo = NULLIF(LTRIM(RTRIM(@observacoes)), N'');
        IF @id_evento_corrigido IS NULL OR @motivo IS NULL
            THROW 53006, N'Evento de correcao sem referencia ao evento corrigido ou sem motivo.', 1;
    END;

    SET @coords = CONCAT(LTRIM(RTRIM(@latitude_txt)), ',', LTRIM(RTRIM(@longitude_txt)));

    EXEC dbo.sp_RegistarEvento
        @id_lote             = @id_lote,
        @tipo                = @tipo_evento,
        @data_hora           = @data_hora,
        @descricao_local     = @localizacao,
        @coordenadas         = @coords,
        @temperatura         = @temp,
        @origem              = NULL,
        @destino             = NULL,
        @GLN                 = @gln_entidade,
        @id_utilizador       = @id_utilizador,
        @id_evento_corrigido = @id_evento_corrigido,
        @motivo_correcao     = @motivo,
        @id_evento_out       = @id_evento_out OUTPUT;

    -- Associa documento caso exista referencia no CSV
    IF LTRIM(RTRIM(ISNULL(@documento_tipo, N''))) <> N''
       AND LTRIM(RTRIM(ISNULL(@documento_ref, N''))) <> N''
    BEGIN
        SELECT @nome_emp = nome FROM dbo.EMPRESA WHERE GLN = @gln_entidade;
        SET @doc_hash = CONVERT(
            CHAR(64),
            HASHBYTES('SHA2_256', LTRIM(RTRIM(@documento_tipo)) + N'|' + LTRIM(RTRIM(@documento_ref))),
            2
        );

        EXEC dbo.sp_AssociarDocumentoEvento
            @id_evento         = @id_evento_out,
            @tipo              = @documento_tipo,
            @referencia        = @documento_ref,
            @data_emissao      = @data_hora,
            @entidade_emissora = @nome_emp,
            @hash_ficheiro     = @doc_hash;
    END;
END;
GO

-- 6.13 Stored Procedures de importacao em lote dos ficheiros CSV (Seccao 8 / RF01)
--      Nota: o caminho deve ser acessivel ao servico SQL Server (ex.: '/var/opt/mssql/csv/').

CREATE PROCEDURE dbo.sp_ImportarEmpresasCSV
    @caminho_ficheiro NVARCHAR(500)
AS
BEGIN
    SET NOCOUNT ON;

    CREATE TABLE #stg_fornecedores (
        gln       VARCHAR(50),
        id_fiscal VARCHAR(50),
        nome      NVARCHAR(200),
        tipo      NVARCHAR(50),
        pais      NVARCHAR(80),
        morada    NVARCHAR(255),
        cidade    NVARCHAR(100)
    );

    DECLARE @sql NVARCHAR(MAX) = N'BULK INSERT #stg_fornecedores FROM ''' + REPLACE(@caminho_ficheiro, N'''', N'''''') + N''' '
        + N'WITH (FIRSTROW = 2, FIELDTERMINATOR = '';'', ROWTERMINATOR = ''0x0a'', CODEPAGE = ''65001'');';
    EXEC sp_executesql @sql;

    INSERT INTO dbo.EMPRESA (GLN, nome, pais, morada, nipc, tipo)
    SELECT
        LTRIM(RTRIM(s.gln)),
        LTRIM(RTRIM(s.nome)),
        LTRIM(RTRIM(s.pais)),
        LTRIM(RTRIM(s.morada)) + CASE WHEN NULLIF(LTRIM(RTRIM(REPLACE(s.cidade, CHAR(13), ''))), N'') IS NOT NULL
                                      THEN N', ' + LTRIM(RTRIM(REPLACE(s.cidade, CHAR(13), '')))
                                      ELSE N'' END,
        LTRIM(RTRIM(s.id_fiscal)),
        LOWER(LTRIM(RTRIM(s.tipo)))
    FROM #stg_fornecedores s
    WHERE NOT EXISTS (SELECT 1 FROM dbo.EMPRESA e WHERE e.GLN = LTRIM(RTRIM(s.gln)));
END;
GO

CREATE PROCEDURE dbo.sp_ImportarCertificacoesCSV
    @caminho_ficheiro NVARCHAR(500)
AS
BEGIN
    SET NOCOUNT ON;

    CREATE TABLE #stg_cert (
        gln          VARCHAR(50),
        certificacao NVARCHAR(150),
        organismo    NVARCHAR(150),
        numero       NVARCHAR(100),
        validade     VARCHAR(30)
    );

    DECLARE @sql NVARCHAR(MAX) = N'BULK INSERT #stg_cert FROM ''' + REPLACE(@caminho_ficheiro, N'''', N'''''') + N''' '
        + N'WITH (FIRSTROW = 2, FIELDTERMINATOR = '';'', ROWTERMINATOR = ''0x0a'', CODEPAGE = ''65001'');';
    EXEC sp_executesql @sql;

    INSERT INTO dbo.CERTIFICACAO (nome, tipo)
    SELECT DISTINCT LTRIM(RTRIM(s.certificacao)), N'Qualidade'
    FROM #stg_cert s
    WHERE NOT EXISTS (SELECT 1 FROM dbo.CERTIFICACAO c WHERE c.nome = LTRIM(RTRIM(s.certificacao)));

    INSERT INTO dbo.CERTIFICACAO_EMPRESA (GLN, id_certificado, organismo_emissor, data_validade, numero_certificado)
    SELECT
        LTRIM(RTRIM(s.gln)),
        c.id_certificado,
        LTRIM(RTRIM(s.organismo)),
        CAST(LTRIM(RTRIM(REPLACE(s.validade, CHAR(13), ''))) AS DATE),
        LTRIM(RTRIM(s.numero))
    FROM #stg_cert s
    INNER JOIN dbo.CERTIFICACAO c ON c.nome = LTRIM(RTRIM(s.certificacao))
    WHERE NOT EXISTS (
        SELECT 1 FROM dbo.CERTIFICACAO_EMPRESA ce
        WHERE ce.GLN = LTRIM(RTRIM(s.gln)) AND ce.id_certificado = c.id_certificado
    );
END;
GO

CREATE PROCEDURE dbo.sp_ImportarLojasCSV
    @caminho_ficheiro NVARCHAR(500)
AS
BEGIN
    SET NOCOUNT ON;

    CREATE TABLE #stg_lojas (
        codigo_loja VARCHAR(50),
        gln         VARCHAR(50),
        cidade      NVARCHAR(100),
        responsavel NVARCHAR(150)
    );

    DECLARE @sql NVARCHAR(MAX) = N'BULK INSERT #stg_lojas FROM ''' + REPLACE(@caminho_ficheiro, N'''', N'''''') + N''' '
        + N'WITH (FIRSTROW = 2, FIELDTERMINATOR = '';'', ROWTERMINATOR = ''0x0a'', CODEPAGE = ''65001'');';
    EXEC sp_executesql @sql;

    INSERT INTO dbo.LOJA (cidade, nome_responsavel, codigo_interno, GLN)
    SELECT
        LTRIM(RTRIM(s.cidade)),
        LTRIM(RTRIM(REPLACE(s.responsavel, CHAR(13), ''))),
        LTRIM(RTRIM(s.codigo_loja)),
        LTRIM(RTRIM(s.gln))
    FROM #stg_lojas s
    WHERE NOT EXISTS (SELECT 1 FROM dbo.LOJA l WHERE l.codigo_interno = LTRIM(RTRIM(s.codigo_loja)));
END;
GO

CREATE PROCEDURE dbo.sp_ImportarProdutosCSV
    @caminho_ficheiro NVARCHAR(500)
AS
BEGIN
    SET NOCOUNT ON;

    CREATE TABLE #stg_produtos (
        codigo_ean    VARCHAR(50),
        nome          NVARCHAR(150),
        categoria     NVARCHAR(50),
        descricao     NVARCHAR(500),
        unidade       NVARCHAR(30),
        validade_dias VARCHAR(20),
        temp_min      VARCHAR(20),
        temp_max      VARCHAR(20),
        conservacao   NVARCHAR(255)
    );

    DECLARE @sql NVARCHAR(MAX) = N'BULK INSERT #stg_produtos FROM ''' + REPLACE(@caminho_ficheiro, N'''', N'''''') + N''' '
        + N'WITH (FIRSTROW = 2, FIELDTERMINATOR = '';'', ROWTERMINATOR = ''0x0a'', CODEPAGE = ''65001'');';
    EXEC sp_executesql @sql;

    INSERT INTO dbo.PRODUTO (
        EAN, nome, categoria, descricao, unidade_venda,
        prazo_validade, temp_min, temp_max, condicoes_conservacao, perecivel
    )
    SELECT
        LTRIM(RTRIM(s.codigo_ean)),
        LTRIM(RTRIM(s.nome)),
        LTRIM(RTRIM(s.categoria)),
        LTRIM(RTRIM(s.descricao)),
        LOWER(LTRIM(RTRIM(s.unidade))),
        CAST(LTRIM(RTRIM(s.validade_dias)) AS INT),
        CAST(LTRIM(RTRIM(s.temp_min)) AS NUMERIC(5,2)),
        CAST(LTRIM(RTRIM(s.temp_max)) AS NUMERIC(5,2)),
        LTRIM(RTRIM(REPLACE(s.conservacao, CHAR(13), ''))),
        CASE WHEN CAST(LTRIM(RTRIM(s.validade_dias)) AS INT) <= 60 THEN 1 ELSE 0 END
    FROM #stg_produtos s
    WHERE NOT EXISTS (SELECT 1 FROM dbo.PRODUTO p WHERE p.EAN = LTRIM(RTRIM(s.codigo_ean)));
END;
GO

CREATE PROCEDURE dbo.sp_ImportarLotesCSV
    @caminho_ficheiro NVARCHAR(500)
AS
BEGIN
    SET NOCOUNT ON;

    CREATE TABLE #stg_lotes (
        codigo_lote   VARCHAR(50),
        codigo_ean    VARCHAR(50),
        data_producao VARCHAR(30),
        data_validade VARCHAR(30),
        quantidade    VARCHAR(30),
        pais_origem   NVARCHAR(80),
        gln_produtor  VARCHAR(50)
    );

    DECLARE @sql NVARCHAR(MAX) = N'BULK INSERT #stg_lotes FROM ''' + REPLACE(@caminho_ficheiro, N'''', N'''''') + N''' '
        + N'WITH (FIRSTROW = 2, FIELDTERMINATOR = '';'', ROWTERMINATOR = ''0x0a'', CODEPAGE = ''65001'');';
    EXEC sp_executesql @sql;

    INSERT INTO dbo.LOTE (
        data_producao, data_validade, quantidade, pais_origem,
        estado_atual, codigo_lote, EAN, GLN
    )
    SELECT
        CAST(LTRIM(RTRIM(s.data_producao)) AS DATE),
        CAST(LTRIM(RTRIM(s.data_validade)) AS DATE),
        CAST(LTRIM(RTRIM(s.quantidade)) AS NUMERIC(12,3)),
        LTRIM(RTRIM(s.pais_origem)),
        'disponivel',
        LTRIM(RTRIM(s.codigo_lote)),
        LTRIM(RTRIM(s.codigo_ean)),
        LTRIM(RTRIM(REPLACE(s.gln_produtor, CHAR(13), '')))
    FROM #stg_lotes s
    WHERE NOT EXISTS (SELECT 1 FROM dbo.LOTE l WHERE l.codigo_lote = LTRIM(RTRIM(s.codigo_lote)));
END;
GO

CREATE PROCEDURE dbo.sp_ImportarEventosCSV
    @caminho_ficheiro NVARCHAR(500),
    @id_utilizador    INT
AS
BEGIN
    SET NOCOUNT ON;

    CREATE TABLE #stg_eventos (
        linha           INT IDENTITY(1,1),
        codigo_lote     VARCHAR(50),
        ordem           VARCHAR(20),
        tipo_evento     NVARCHAR(50),
        data_hora       VARCHAR(50),
        gln_entidade    VARCHAR(50),
        localizacao     NVARCHAR(200),
        latitude        VARCHAR(30),
        longitude       VARCHAR(30),
        temperatura     VARCHAR(30),
        documento_tipo  NVARCHAR(50),
        documento_ref   NVARCHAR(100),
        ordem_corrigida VARCHAR(20),
        observacoes     NVARCHAR(255)
    );

    -- Tabela auxiliar sem coluna IDENTITY para BULK INSERT
    CREATE TABLE #stg_eventos_raw (
        codigo_lote     VARCHAR(50),
        ordem           VARCHAR(20),
        tipo_evento     NVARCHAR(50),
        data_hora       VARCHAR(50),
        gln_entidade    VARCHAR(50),
        localizacao     NVARCHAR(200),
        latitude        VARCHAR(30),
        longitude       VARCHAR(30),
        temperatura     VARCHAR(30),
        documento_tipo  NVARCHAR(50),
        documento_ref   NVARCHAR(100),
        ordem_corrigida VARCHAR(20),
        observacoes     NVARCHAR(255)
    );

    DECLARE @sql NVARCHAR(MAX) = N'BULK INSERT #stg_eventos_raw FROM ''' + REPLACE(@caminho_ficheiro, N'''', N'''''') + N''' '
        + N'WITH (FIRSTROW = 2, FIELDTERMINATOR = '';'', ROWTERMINATOR = ''0x0a'', CODEPAGE = ''65001'');';
    EXEC sp_executesql @sql;

    INSERT INTO #stg_eventos (
        codigo_lote, ordem, tipo_evento, data_hora, gln_entidade, localizacao,
        latitude, longitude, temperatura, documento_tipo, documento_ref, ordem_corrigida, observacoes
    )
    SELECT
        codigo_lote, ordem, tipo_evento, data_hora, gln_entidade, localizacao,
        latitude, longitude, temperatura, documento_tipo, documento_ref, ordem_corrigida,
        REPLACE(observacoes, CHAR(13), '')
    FROM #stg_eventos_raw;

    CREATE TABLE #mapa_ordem (
        codigo_lote VARCHAR(50),
        ordem       INT,
        id_evento   INT
    );

    CREATE TABLE #relatorio_erros (
        linha       INT,
        codigo_lote VARCHAR(50),
        erro        NVARCHAR(400)
    );

    DECLARE
        @linha INT, @cod VARCHAR(50), @ord_txt VARCHAR(20), @tipo NVARCHAR(50),
        @dh VARCHAR(50), @gln VARCHAR(50), @loc NVARCHAR(200), @lat VARCHAR(30),
        @lon VARCHAR(30), @temp VARCHAR(30), @dtipo NVARCHAR(50), @dref NVARCHAR(100),
        @ord_corr_txt VARCHAR(20), @obs NVARCHAR(255),
        @id_ev_corr INT, @id_ev_novo INT, @ord_int INT;

    DECLARE cur_ev CURSOR LOCAL FAST_FORWARD FOR
        SELECT linha, codigo_lote, ordem, tipo_evento, data_hora, gln_entidade,
               localizacao, latitude, longitude, temperatura, documento_tipo,
               documento_ref, ordem_corrigida, observacoes
        FROM #stg_eventos
        ORDER BY codigo_lote, TRY_CAST(ordem AS INT), linha;

    OPEN cur_ev;
    FETCH NEXT FROM cur_ev INTO
        @linha, @cod, @ord_txt, @tipo, @dh, @gln, @loc, @lat, @lon,
        @temp, @dtipo, @dref, @ord_corr_txt, @obs;

    WHILE @@FETCH_STATUS = 0
    BEGIN
        BEGIN TRY
            SET @id_ev_corr = NULL;
            IF NULLIF(LTRIM(RTRIM(@ord_corr_txt)), '') IS NOT NULL
            BEGIN
                SELECT @id_ev_corr = id_evento
                FROM #mapa_ordem
                WHERE codigo_lote = LTRIM(RTRIM(@cod))
                  AND ordem = TRY_CAST(@ord_corr_txt AS INT);
            END;

            EXEC dbo.sp_ImportarEventoLinha
                @codigo_lote         = @cod,
                @tipo_evento         = @tipo,
                @data_hora_txt       = @dh,
                @gln_entidade        = @gln,
                @localizacao         = @loc,
                @latitude_txt        = @lat,
                @longitude_txt       = @lon,
                @temperatura_txt     = @temp,
                @documento_tipo      = @dtipo,
                @documento_ref       = @dref,
                @id_evento_corrigido = @id_ev_corr,
                @observacoes         = @obs,
                @id_utilizador       = @id_utilizador,
                @id_evento_out       = @id_ev_novo OUTPUT;

            SET @ord_int = TRY_CAST(@ord_txt AS INT);
            IF @ord_int IS NOT NULL AND @id_ev_novo IS NOT NULL
                INSERT INTO #mapa_ordem (codigo_lote, ordem, id_evento)
                VALUES (LTRIM(RTRIM(@cod)), @ord_int, @id_ev_novo);
        END TRY
        BEGIN CATCH
            INSERT INTO #relatorio_erros (linha, codigo_lote, erro)
            VALUES (@linha, @cod, ERROR_MESSAGE());
        END CATCH;

        FETCH NEXT FROM cur_ev INTO
            @linha, @cod, @ord_txt, @tipo, @dh, @gln, @loc, @lat, @lon,
            @temp, @dtipo, @dref, @ord_corr_txt, @obs;
    END;

    CLOSE cur_ev;
    DEALLOCATE cur_ev;

    SELECT linha, codigo_lote, erro FROM #relatorio_erros ORDER BY linha;
END;
GO

-- Distribui a quantidade inicial de cada lote pelas lojas que registaram Recepcao
CREATE PROCEDURE dbo.sp_InicializarStockLojas
AS
BEGIN
    SET NOCOUNT ON;

    ;WITH RecepcoesLoja AS (
        SELECT DISTINCT
            e.id_lote,
            lj.id_loja,
            l.quantidade AS qtd_lote,
            ROW_NUMBER() OVER (PARTITION BY e.id_lote ORDER BY lj.id_loja) AS rn,
            COUNT(*) OVER (PARTITION BY e.id_lote) AS num_lojas
        FROM dbo.EVENTO e
        INNER JOIN dbo.LOJA lj ON lj.GLN = e.GLN
        INNER JOIN dbo.LOTE l  ON l.id_lote = e.id_lote
        WHERE LOWER(e.tipo) IN (N'recepcao', N'recepcao_loja')
    )
    INSERT INTO dbo.DISPONIVEL_EM (id_lote, id_loja, quantidade_disponivel)
    SELECT
        r.id_lote,
        r.id_loja,
        CASE
            WHEN r.rn = 1 THEN r.qtd_lote - (FLOOR((r.qtd_lote / r.num_lojas) * 1000.0) / 1000.0) * (r.num_lojas - 1)
            ELSE FLOOR((r.qtd_lote / r.num_lojas) * 1000.0) / 1000.0
        END
    FROM RecepcoesLoja r
    WHERE NOT EXISTS (
        SELECT 1 FROM dbo.DISPONIVEL_EM d
        WHERE d.id_lote = r.id_lote AND d.id_loja = r.id_loja
    );
END;
GO

CREATE PROCEDURE dbo.sp_ImportarVendasCSV
    @caminho_ficheiro NVARCHAR(500)
AS
BEGIN
    SET NOCOUNT ON;

    CREATE TABLE #stg_vendas (
        codigo_lote    VARCHAR(50),
        codigo_loja    VARCHAR(50),
        data_hora      VARCHAR(50),
        quantidade     VARCHAR(30),
        preco_unitario VARCHAR(30)
    );

    DECLARE @sql NVARCHAR(MAX) = N'BULK INSERT #stg_vendas FROM ''' + REPLACE(@caminho_ficheiro, N'''', N'''''') + N''' '
        + N'WITH (FIRSTROW = 2, FIELDTERMINATOR = '';'', ROWTERMINATOR = ''0x0a'', CODEPAGE = ''65001'');';
    EXEC sp_executesql @sql;

    INSERT INTO dbo.VENDA (data_hora, quantidade, preco_unitario, id_lote, id_loja)
    SELECT
        CONVERT(DATETIME, LTRIM(RTRIM(s.data_hora)), 126),
        CAST(LTRIM(RTRIM(s.quantidade)) AS NUMERIC(12,3)),
        CAST(LTRIM(RTRIM(REPLACE(s.preco_unitario, CHAR(13), ''))) AS NUMERIC(10,2)),
        lt.id_lote,
        lj.id_loja
    FROM #stg_vendas s
    INNER JOIN dbo.LOTE lt ON lt.codigo_lote    = LTRIM(RTRIM(s.codigo_lote))
    INNER JOIN dbo.LOJA lj ON lj.codigo_interno = LTRIM(RTRIM(s.codigo_loja));
END;
GO

-- ============================================================================
-- 7. VISTAS (SECCAO 8 E SECCAO 12)
-- ============================================================================

-- 7.1 Os cinco ultimos lotes registados (Seccao 8)
CREATE VIEW dbo.vw_Ultimos5Lotes
AS
SELECT TOP (5)
    l.id_lote,
    l.codigo_lote,
    l.EAN,
    p.nome          AS nome_produto,
    p.categoria,
    l.GLN           AS gln_produtor,
    e.nome          AS nome_produtor,
    l.pais_origem,
    l.data_producao,
    l.data_validade,
    l.quantidade,
    p.unidade_venda,
    l.estado_atual
FROM dbo.LOTE l
INNER JOIN dbo.PRODUTO p ON p.EAN = l.EAN
INNER JOIN dbo.EMPRESA e ON e.GLN = l.GLN
ORDER BY l.id_lote DESC;
GO

-- 7.2 Produtos por loja (Seccao 8)
CREATE VIEW dbo.vw_ProdutosPorLoja
AS
SELECT
    lj.id_loja,
    lj.codigo_interno       AS codigo_loja,
    lj.cidade,
    lj.nome_responsavel,
    l.id_lote,
    l.codigo_lote,
    p.EAN,
    p.nome                  AS nome_produto,
    p.categoria,
    p.unidade_venda,
    d.quantidade_disponivel,
    l.data_validade,
    l.estado_atual,
    DATEDIFF(DAY, CAST(GETDATE() AS DATE), l.data_validade) AS dias_ate_validade
FROM dbo.DISPONIVEL_EM d
INNER JOIN dbo.LOJA lj   ON lj.id_loja = d.id_loja
INNER JOIN dbo.LOTE l    ON l.id_lote  = d.id_lote
INNER JOIN dbo.PRODUTO p ON p.EAN      = l.EAN;
GO

-- 7.3 Alertas ativos (Seccao 8)
CREATE VIEW dbo.vw_AlertasAtivos
AS
SELECT
    a.id_alerta,
    a.data_hora_geracao,
    a.prioridade,
    a.nivel,
    dbo.fn_DesignacaoNivelAlerta(a.nivel) AS designacao_nivel,
    a.motivo,
    a.estado,
    l.id_lote,
    l.codigo_lote,
    l.estado_atual                        AS estado_lote,
    p.EAN,
    p.nome                                AS nome_produto,
    e.GLN                                 AS gln_fornecedor,
    e.nome                                AS nome_fornecedor
FROM dbo.ALERTA a
INNER JOIN dbo.LOTE l    ON l.id_lote = a.id_lote
INNER JOIN dbo.PRODUTO p ON p.EAN     = l.EAN
INNER JOIN dbo.EMPRESA e ON e.GLN     = l.GLN
WHERE a.estado = 'ativo';
GO

-- 7.4 Classificacao dos fornecedores (Seccao 8)
CREATE VIEW dbo.vw_ClassificacaoFornecedores
AS
SELECT
    e.GLN,
    e.nome,
    e.tipo,
    e.pais,
    ISNULL(lt.total_lotes, 0)         AS total_lotes,
    ISNULL(ct.certificacoes_ativas, 0) AS certificacoes_validas,
    ISNULL(al.total_alertas, 0)       AS total_alertas,
    ISNULL(al.alertas_graves, 0)      AS alertas_nivel_3_4,
    CASE
        WHEN ISNULL(al.alertas_criticos, 0) > 0 THEN N'Crítico'
        WHEN ISNULL(al.alertas_graves, 0)   >= 2 THEN N'Atenção'
        WHEN ISNULL(al.total_alertas, 0)    = 0 AND ISNULL(ct.certificacoes_ativas, 0) > 0 THEN N'Excelente'
        ELSE N'Conforme'
    END AS classificacao
FROM dbo.EMPRESA e
LEFT JOIN (
    SELECT GLN, COUNT(*) AS total_lotes
    FROM dbo.LOTE
    GROUP BY GLN
) lt ON lt.GLN = e.GLN
LEFT JOIN (
    SELECT GLN, COUNT(*) AS certificacoes_ativas
    FROM dbo.CERTIFICACAO_EMPRESA
    WHERE data_validade >= CAST(GETDATE() AS DATE)
    GROUP BY GLN
) ct ON ct.GLN = e.GLN
LEFT JOIN (
    SELECT
        l.GLN,
        COUNT(*) AS total_alertas,
        SUM(CASE WHEN a.nivel IN (3, 4) THEN 1 ELSE 0 END) AS alertas_graves,
        SUM(CASE WHEN a.nivel = 4       THEN 1 ELSE 0 END) AS alertas_criticos
    FROM dbo.ALERTA a
    INNER JOIN dbo.LOTE l ON l.id_lote = a.id_lote
    GROUP BY l.GLN
) al ON al.GLN = e.GLN
WHERE e.tipo <> N'loja';
GO

-- 7.5 Rastreabilidade completa de um lote (Seccao 8 / RF09)
CREATE VIEW dbo.vw_RastreabilidadeLote
AS
SELECT
    l.id_lote,
    l.codigo_lote,
    l.EAN,
    p.nome                AS nome_produto,
    p.categoria,
    p.condicoes_conservacao,
    p.temp_min,
    p.temp_max,
    l.pais_origem,
    l.data_producao,
    l.data_validade,
    l.estado_atual        AS estado_lote,
    ev.id_evento,
    ev.tipo               AS tipo_evento,
    ev.data_hora,
    ev.descricao_local,
    ev.coordenadas,
    ev.temperatura,
    ev.origem,
    ev.destino,
    ev.id_evento_corrigido,
    ev.motivo_correcao,
    emp.GLN               AS gln_entidade,
    emp.nome              AS nome_entidade,
    emp.tipo              AS tipo_entidade,
    emp.pais              AS pais_entidade,
    u.nome_utilizador     AS registado_por,
    b.id_bloco,
    b.hash_anterior,
    b.hash_atual,
    docs.documentos,
    certs.certificacoes
FROM dbo.LOTE l
INNER JOIN dbo.PRODUTO p          ON p.EAN       = l.EAN
INNER JOIN dbo.EVENTO ev          ON ev.id_lote  = l.id_lote
INNER JOIN dbo.EMPRESA emp        ON emp.GLN     = ev.GLN
INNER JOIN dbo.UTILIZADOR u       ON u.id_utilizador = ev.id_utilizador
LEFT JOIN dbo.BLOCOBOOKLEDGER b   ON b.id_evento = ev.id_evento
OUTER APPLY (
    SELECT STRING_AGG(CONCAT(d.tipo, N': ', d.referencia), N'; ') AS documentos
    FROM dbo.ACOMPANHA ac
    INNER JOIN dbo.DOCUMENTO d ON d.id_documento = ac.id_documento
    WHERE ac.id_evento = ev.id_evento
) docs
OUTER APPLY (
    SELECT STRING_AGG(
        CONCAT(c.nome, N' (', ce.organismo_emissor, N', val. ', CONVERT(NVARCHAR(10), ce.data_validade, 120), N')'),
        N'; '
    ) AS certificacoes
    FROM dbo.CERTIFICACAO_EMPRESA ce
    INNER JOIN dbo.CERTIFICACAO c ON c.id_certificado = ce.id_certificado
    WHERE ce.GLN = emp.GLN
) certs;
GO

-- 7.6 Estado das cadeias (Seccao 8)
CREATE VIEW dbo.vw_EstadoCadeias
AS
SELECT
    l.id_lote,
    l.codigo_lote,
    l.EAN,
    p.nome                                     AS nome_produto,
    l.estado_atual                             AS estado_lote,
    ISNULL(blk.total_blocos, 0)                AS total_blocos,
    blk.ultima_selagem,
    ISNULL(uv.resultado, 'nao_validada')       AS estado_cadeia,
    uv.data_hora                               AS data_ultima_validacao,
    uv.ponto_de_falha,
    uv.validado_por
FROM dbo.LOTE l
INNER JOIN dbo.PRODUTO p ON p.EAN = l.EAN
LEFT JOIN (
    SELECT id_lote, COUNT(*) AS total_blocos, MAX(data_hora_registo) AS ultima_selagem
    FROM dbo.BLOCOBOOKLEDGER
    GROUP BY id_lote
) blk ON blk.id_lote = l.id_lote
OUTER APPLY (
    SELECT TOP (1)
        v.resultado,
        v.data_hora,
        v.ponto_de_falha,
        u.nome_utilizador AS validado_por
    FROM dbo.VALIDACAO v
    INNER JOIN dbo.UTILIZADOR u ON u.id_utilizador = v.id_utilizador
    WHERE v.id_lote = l.id_lote
    ORDER BY v.data_hora DESC, v.id_validacao DESC
) uv;
GO

-- 7.7 Vistas de estatisticas globais e por loja (Seccao 12)
CREATE VIEW dbo.vw_EstatisticasGlobais
AS
SELECT
    (SELECT COUNT(*) FROM dbo.ALERTA WHERE nivel IN (3, 4)) AS alertas_nivel_3_4,
    (SELECT COUNT(*) FROM dbo.ALERTA WHERE estado = 'ativo' AND nivel IN (3, 4)) AS alertas_ativos_nivel_3_4,
    (SELECT COUNT(*) FROM dbo.LOTE) AS total_lotes,
    (SELECT COUNT(*) FROM dbo.LOTE
     WHERE estado_atual = 'disponivel'
       AND DATEDIFF(DAY, CAST(GETDATE() AS DATE), data_validade) < 7) AS lotes_validade_inferior_7d,
    (SELECT COUNT(*) FROM (
        SELECT e.id_lote
        FROM dbo.EVENTO e
        INNER JOIN (
            SELECT id_lote, MAX(data_hora) AS ult_data
            FROM dbo.EVENTO
            GROUP BY id_lote
        ) u ON u.id_lote = e.id_lote AND u.ult_data = e.data_hora
        WHERE LOWER(e.tipo) = N'transporte'
          AND DATEDIFF(HOUR, e.data_hora, GETDATE()) > 48
     ) t) AS lotes_transporte_mais_48h,
    (SELECT COUNT(*) FROM dbo.vw_EstadoCadeias WHERE estado_cadeia = 'valida') AS cadeias_validas,
    (SELECT COUNT(*) FROM dbo.vw_EstadoCadeias
     WHERE estado_cadeia IN ('cadeia_comprometida', 'encadeamento_quebrado')) AS cadeias_comprometidas;
GO

CREATE VIEW dbo.vw_NovosLotesUltimoMes
AS
SELECT
    e.GLN            AS gln_fornecedor,
    e.nome           AS nome_fornecedor,
    l.pais_origem,
    COUNT(*)         AS total_novos_lotes
FROM dbo.LOTE l
INNER JOIN dbo.EMPRESA e ON e.GLN = l.GLN
WHERE l.data_producao >= DATEADD(MONTH, -1, CAST(GETDATE() AS DATE))
GROUP BY e.GLN, e.nome, l.pais_origem;
GO

CREATE VIEW dbo.vw_EvolucaoQuebrasFrio
AS
SELECT
    CAST(a.data_hora_geracao AS DATE) AS data_ocorrencia,
    YEAR(a.data_hora_geracao)         AS ano,
    MONTH(a.data_hora_geracao)        AS mes,
    COUNT(*)                          AS total_quebras,
    SUM(CASE WHEN a.nivel = 4 THEN 1 ELSE 0 END) AS quebras_criticas,
    SUM(CASE WHEN a.nivel = 3 THEN 1 ELSE 0 END) AS quebras_graves
FROM dbo.ALERTA a
WHERE a.motivo LIKE N'Quebra % da cadeia de frio%'
GROUP BY CAST(a.data_hora_geracao AS DATE), YEAR(a.data_hora_geracao), MONTH(a.data_hora_geracao);
GO

CREATE VIEW dbo.vw_EstatisticasPorLoja
AS
SELECT
    lj.id_loja,
    lj.codigo_interno                        AS codigo_loja,
    lj.cidade,
    lj.nome_responsavel,
    COUNT(DISTINCT d.id_lote)                AS lotes_em_loja,
    ISNULL(SUM(d.quantidade_disponivel), 0)  AS stock_total_disponivel,
    ISNULL(vd.num_vendas, 0)                 AS total_transacoes_venda,
    ISNULL(vd.qtd_vendida, 0)                AS quantidade_total_vendida,
    ISNULL(vd.receita_total, 0)              AS receita_total,
    ISNULL(al.alertas_ativos, 0)             AS alertas_ativos_loja
FROM dbo.LOJA lj
LEFT JOIN dbo.DISPONIVEL_EM d ON d.id_loja = lj.id_loja
LEFT JOIN (
    SELECT
        id_loja,
        COUNT(*) AS num_vendas,
        SUM(quantidade) AS qtd_vendida,
        SUM(quantidade * preco_unitario) AS receita_total
    FROM dbo.VENDA
    GROUP BY id_loja
) vd ON vd.id_loja = lj.id_loja
LEFT JOIN (
    SELECT
        d2.id_loja,
        COUNT(DISTINCT a.id_alerta) AS alertas_ativos
    FROM dbo.DISPONIVEL_EM d2
    INNER JOIN dbo.ALERTA a ON a.id_lote = d2.id_lote
    WHERE a.estado = 'ativo'
    GROUP BY d2.id_loja
) al ON al.id_loja = lj.id_loja
GROUP BY lj.id_loja, lj.codigo_interno, lj.cidade, lj.nome_responsavel,
         vd.num_vendas, vd.qtd_vendida, vd.receita_total, al.alertas_ativos;
GO

-- ============================================================================
-- 8. CONTROLO DE ACESSOS: ROLES, LOGINS, USERS E PRIVILEGIOS (SECCAO 9 / RNF03)
-- ============================================================================

-- Criacao das roles da base de dados (uma por perfil da Tabela 4)
IF DATABASE_PRINCIPAL_ID(N'role_administrador') IS NULL CREATE ROLE role_administrador;
IF DATABASE_PRINCIPAL_ID(N'role_operador')      IS NULL CREATE ROLE role_operador;
IF DATABASE_PRINCIPAL_ID(N'role_gestor_loja')   IS NULL CREATE ROLE role_gestor_loja;
IF DATABASE_PRINCIPAL_ID(N'role_consumidor')    IS NULL CREATE ROLE role_consumidor;
GO

-- Logins de servidor e utilizadores de BD para as aplicacoes Python (Tkinter)
-- NOTA: Em producao/defesa, alterar as palavras-passe e nao expor no relatorio.
IF SUSER_ID(N'login_admin') IS NULL
    CREATE LOGIN login_admin WITH PASSWORD = N'Admin#BD2627!', CHECK_POLICY = OFF;
IF SUSER_ID(N'login_operador') IS NULL
    CREATE LOGIN login_operador WITH PASSWORD = N'Operador#BD2627!', CHECK_POLICY = OFF;
IF SUSER_ID(N'login_gestor_loja') IS NULL
    CREATE LOGIN login_gestor_loja WITH PASSWORD = N'Gestor#BD2627!', CHECK_POLICY = OFF;
IF SUSER_ID(N'login_consumidor') IS NULL
    CREATE LOGIN login_consumidor WITH PASSWORD = N'Consumidor#BD2627!', CHECK_POLICY = OFF;
GO

IF DATABASE_PRINCIPAL_ID(N'user_admin') IS NULL
    CREATE USER user_admin FOR LOGIN login_admin;
IF DATABASE_PRINCIPAL_ID(N'user_operador') IS NULL
    CREATE USER user_operador FOR LOGIN login_operador;
IF DATABASE_PRINCIPAL_ID(N'user_gestor_loja') IS NULL
    CREATE USER user_gestor_loja FOR LOGIN login_gestor_loja;
IF DATABASE_PRINCIPAL_ID(N'user_consumidor') IS NULL
    CREATE USER user_consumidor FOR LOGIN login_consumidor;
GO

ALTER ROLE role_administrador ADD MEMBER user_admin;
ALTER ROLE role_operador      ADD MEMBER user_operador;
ALTER ROLE role_gestor_loja   ADD MEMBER user_gestor_loja;
ALTER ROLE role_consumidor    ADD MEMBER user_consumidor;
GO

-- 8.1 Regra comum: NENHUM perfil aplicacional pode alterar ou apagar blocos ou eventos
DENY UPDATE, DELETE ON dbo.BLOCOBOOKLEDGER TO role_administrador, role_operador, role_gestor_loja, role_consumidor;
DENY UPDATE, DELETE ON dbo.EVENTO          TO role_administrador, role_operador, role_gestor_loja, role_consumidor;
GO

-- 8.2 Perfil: CONSUMIDOR (apenas leitura e verificacao read-only da cadeia)
GRANT SELECT ON dbo.PRODUTO                     TO role_consumidor;
GRANT SELECT ON dbo.EMPRESA                     TO role_consumidor;
GRANT SELECT ON dbo.CERTIFICACAO                TO role_consumidor;
GRANT SELECT ON dbo.CERTIFICACAO_EMPRESA        TO role_consumidor;
GRANT SELECT ON dbo.LOJA                        TO role_consumidor;
GRANT SELECT ON dbo.LOTE                        TO role_consumidor;
GRANT SELECT ON dbo.EVENTO                      TO role_consumidor;
GRANT SELECT ON dbo.DOCUMENTO                   TO role_consumidor;
GRANT SELECT ON dbo.ACOMPANHA                   TO role_consumidor;
GRANT SELECT ON dbo.BLOCOBOOKLEDGER             TO role_consumidor;
GRANT SELECT ON dbo.VALIDACAO                   TO role_consumidor;
GRANT SELECT ON dbo.vw_Ultimos5Lotes            TO role_consumidor;
GRANT SELECT ON dbo.vw_ProdutosPorLoja          TO role_consumidor;
GRANT SELECT ON dbo.vw_RastreabilidadeLote      TO role_consumidor;
GRANT SELECT ON dbo.vw_EstadoCadeias            TO role_consumidor;
GRANT SELECT ON dbo.vw_ClassificacaoFornecedores TO role_consumidor;
GRANT EXECUTE ON dbo.sp_AutenticarUtilizador    TO role_consumidor;
GRANT EXECUTE ON dbo.sp_VerificarCadeiaConsumidor TO role_consumidor;
-- Garante que o consumidor nao escreve em nenhuma tabela (Tabela 4)
DENY INSERT, UPDATE, DELETE ON SCHEMA::dbo      TO role_consumidor;
GO

-- 8.3 Perfil: OPERADOR / FORNECEDOR (App A)
GRANT SELECT ON dbo.PRODUTO                     TO role_operador;
GRANT SELECT ON dbo.EMPRESA                     TO role_operador;
GRANT SELECT ON dbo.CERTIFICACAO                TO role_operador;
GRANT SELECT ON dbo.CERTIFICACAO_EMPRESA        TO role_operador;
GRANT SELECT ON dbo.LOJA                        TO role_operador;
GRANT SELECT ON dbo.LOTE                        TO role_operador;
GRANT SELECT ON dbo.EVENTO                      TO role_operador;
GRANT SELECT ON dbo.DOCUMENTO                   TO role_operador;
GRANT SELECT ON dbo.ACOMPANHA                   TO role_operador;
GRANT SELECT ON dbo.BLOCOBOOKLEDGER             TO role_operador;
GRANT SELECT ON dbo.ALERTA                      TO role_operador;
GRANT SELECT ON dbo.vw_Ultimos5Lotes            TO role_operador;
GRANT SELECT ON dbo.vw_AlertasAtivos            TO role_operador;
GRANT SELECT ON dbo.vw_RastreabilidadeLote      TO role_operador;
GRANT SELECT ON dbo.vw_EstadoCadeias            TO role_operador;
GRANT INSERT ON dbo.LOTE                        TO role_operador;
GRANT EXECUTE ON dbo.sp_AutenticarUtilizador    TO role_operador;
GRANT EXECUTE ON dbo.sp_RegistarEvento          TO role_operador;
GRANT EXECUTE ON dbo.sp_AssociarDocumentoEvento TO role_operador;
GRANT EXECUTE ON dbo.sp_ImportarEventoLinha     TO role_operador;
GRANT EXECUTE ON dbo.sp_ResolverAlerta          TO role_operador;
GRANT EXECUTE ON dbo.sp_AlterarNotificacoes     TO role_operador;
DENY INSERT, UPDATE, DELETE ON dbo.VENDA        TO role_operador;
DENY INSERT, UPDATE, DELETE ON dbo.UTILIZADOR   TO role_operador;
GO

-- 8.4 Perfil: GESTOR DE LOJA (App B)
GRANT SELECT ON dbo.PRODUTO                     TO role_gestor_loja;
GRANT SELECT ON dbo.EMPRESA                     TO role_gestor_loja;
GRANT SELECT ON dbo.LOJA                        TO role_gestor_loja;
GRANT SELECT ON dbo.LOTE                        TO role_gestor_loja;
GRANT SELECT ON dbo.EVENTO                      TO role_gestor_loja;
GRANT SELECT ON dbo.BLOCOBOOKLEDGER             TO role_gestor_loja;
GRANT SELECT ON dbo.DISPONIVEL_EM               TO role_gestor_loja;
GRANT SELECT ON dbo.VENDA                       TO role_gestor_loja;
GRANT SELECT ON dbo.ALERTA                      TO role_gestor_loja;
GRANT SELECT ON dbo.vw_ProdutosPorLoja          TO role_gestor_loja;
GRANT SELECT ON dbo.vw_AlertasAtivos            TO role_gestor_loja;
GRANT SELECT ON dbo.vw_RastreabilidadeLote      TO role_gestor_loja;
GRANT SELECT ON dbo.vw_EstatisticasPorLoja      TO role_gestor_loja;
GRANT EXECUTE ON dbo.sp_AutenticarUtilizador    TO role_gestor_loja;
GRANT EXECUTE ON dbo.sp_RegistarRecepcaoLoja    TO role_gestor_loja;
GRANT EXECUTE ON dbo.sp_RegistarVenda           TO role_gestor_loja;
GRANT EXECUTE ON dbo.sp_RegistarEvento          TO role_gestor_loja;
GRANT EXECUTE ON dbo.sp_ResolverAlerta          TO role_gestor_loja;
GRANT EXECUTE ON dbo.sp_AlterarNotificacoes     TO role_gestor_loja;
GRANT EXECUTE ON dbo.sp_GerarAlertas            TO role_gestor_loja;
DENY INSERT, UPDATE, DELETE ON dbo.LOTE         TO role_gestor_loja;
DENY INSERT, UPDATE, DELETE ON dbo.UTILIZADOR   TO role_gestor_loja;
GO

-- 8.5 Perfil: ADMINISTRADOR (App C - auditoria, validacao, estatisticas, utilizadores)
GRANT SELECT ON SCHEMA::dbo                     TO role_administrador;
GRANT UPDATE ON dbo.UTILIZADOR                  TO role_administrador;
GRANT EXECUTE ON dbo.sp_AutenticarUtilizador    TO role_administrador;
GRANT EXECUTE ON dbo.sp_CriarUtilizador         TO role_administrador;
GRANT EXECUTE ON dbo.sp_AlterarNotificacoes     TO role_administrador;
GRANT EXECUTE ON dbo.sp_ValidarCadeiaLote       TO role_administrador;
GRANT EXECUTE ON dbo.sp_ValidarTodasCadeias     TO role_administrador;
GRANT EXECUTE ON dbo.sp_GerarAlertas            TO role_administrador;
GRANT EXECUTE ON dbo.sp_ResolverAlerta          TO role_administrador;
GRANT EXECUTE ON dbo.sp_SimularFraudeEvento     TO role_administrador;
GRANT EXECUTE ON dbo.sp_ReverterFraudeEvento    TO role_administrador;
DENY INSERT ON dbo.BLOCOBOOKLEDGER              TO role_administrador;
GO

-- ============================================================================
-- 9. POVOAMENTO BASE E ORQUESTRACAO DOS CSVs (RNF06 / SECCAO 13)
-- ============================================================================

-- 9.1 Utilizadores independentes de empresa/loja (admins + consumidores)
--     Garantem execucao limpa mesmo antes do carregamento dos CSVs.
EXEC dbo.sp_CriarUtilizador N'admin',       N'admin123',  'administrador', 1, NULL, NULL;
EXEC dbo.sp_CriarUtilizador N'auditor',     N'audit123',  'administrador', 1, NULL, NULL;
EXEC dbo.sp_CriarUtilizador N'consumidor1', N'cons123',   'consumidor',    0, NULL, NULL;
EXEC dbo.sp_CriarUtilizador N'consumidor2', N'cons123',   'consumidor',    0, NULL, NULL;
EXEC dbo.sp_CriarUtilizador N'consumidor3', N'cons123',   'consumidor',    0, NULL, NULL;
GO

-- 9.2 Procedure para completar os >= 10 registos nas tabelas sem CSV
--     (UTILIZADOR, VALIDACAO e ALERTA) apos o carregamento dos CSVs.
CREATE PROCEDURE dbo.sp_PovoarDadosBase
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @id_admin INT;
    SELECT TOP (1) @id_admin = id_utilizador
    FROM dbo.UTILIZADOR
    WHERE perfil = 'administrador'
    ORDER BY id_utilizador;

    -- Cria os 5 gestores de loja (um por cada loja carregada de lojas.csv)
    DECLARE @id_loja INT, @cod_loja VARCHAR(30), @user_loja NVARCHAR(80);
    DECLARE cur_lojas CURSOR LOCAL FAST_FORWARD FOR
        SELECT id_loja, codigo_interno FROM dbo.LOJA ORDER BY id_loja;

    OPEN cur_lojas;
    FETCH NEXT FROM cur_lojas INTO @id_loja, @cod_loja;
    WHILE @@FETCH_STATUS = 0
    BEGIN
        SET @user_loja = N'gestor_' + LOWER(@cod_loja);
        IF NOT EXISTS (SELECT 1 FROM dbo.UTILIZADOR WHERE nome_utilizador = @user_loja)
            EXEC dbo.sp_CriarUtilizador @user_loja, N'loja123', 'gestor_loja', 1, @id_loja, NULL;

        FETCH NEXT FROM cur_lojas INTO @id_loja, @cod_loja;
    END;
    CLOSE cur_lojas;
    DEALLOCATE cur_lojas;

    -- Cria operadores para empresas fornecedoras/intermediarias (pelo menos 8 operadores)
    DECLARE @gln VARCHAR(20), @rn INT, @user_op NVARCHAR(80);
    DECLARE cur_ops CURSOR LOCAL FAST_FORWARD FOR
        SELECT TOP (10)
            GLN,
            ROW_NUMBER() OVER (ORDER BY GLN) AS rn
        FROM dbo.EMPRESA
        WHERE tipo <> N'loja'
        ORDER BY GLN;

    OPEN cur_ops;
    FETCH NEXT FROM cur_ops INTO @gln, @rn;
    WHILE @@FETCH_STATUS = 0
    BEGIN
        SET @user_op = N'operador_' + RIGHT(N'00' + CAST(@rn AS NVARCHAR(5)), 2);
        IF NOT EXISTS (SELECT 1 FROM dbo.UTILIZADOR WHERE nome_utilizador = @user_op)
            EXEC dbo.sp_CriarUtilizador @user_op, N'oper123', 'operador', 1, NULL, @gln;

        FETCH NEXT FROM cur_ops INTO @gln, @rn;
    END;
    CLOSE cur_ops;
    DEALLOCATE cur_ops;

    -- Valida todas as cadeias (gera >= 14 registos em VALIDACAO, um por lote + 1 global)
    IF EXISTS (SELECT 1 FROM dbo.LOTE)
        EXEC dbo.sp_ValidarTodasCadeias @id_utilizador = @id_admin;

    -- Executa verificacao de alertas (completa alertas de validade, recolha em stock, transito)
    IF EXISTS (SELECT 1 FROM dbo.LOTE)
        EXEC dbo.sp_GerarAlertas;

    -- Garante pelo menos 10 registos em ALERTA (RNF06), adicionando alertas de atencao/historico se necessario
    IF (SELECT COUNT(*) FROM dbo.ALERTA) < 10 AND EXISTS (SELECT 1 FROM dbo.LOTE)
    BEGIN
        DECLARE @em_falta INT = 10 - (SELECT COUNT(*) FROM dbo.ALERTA);

        INSERT INTO dbo.ALERTA (data_hora_geracao, prioridade, nivel, motivo, estado, data_hora_resolucao, id_utilizador_resolveu, id_lote)
        SELECT TOP (@em_falta)
            DATEADD(DAY, -1, GETDATE()),
            'baixa',
            2,
            CONCAT(N'Verificacao preventiva de rotina concluida para o lote ', l.codigo_lote, N'.'),
            'resolvido',
            GETDATE(),
            @id_admin,
            l.id_lote
        FROM dbo.LOTE l
        ORDER BY l.id_lote;
    END;
END;
GO

-- 9.3 Orquestrador completo de carregamento via CSV no SQL Server
--     Exemplo de uso:
--       EXEC dbo.sp_CarregarTodosCSV N'/var/opt/mssql/csv/';
CREATE PROCEDURE dbo.sp_CarregarTodosCSV
    @pasta_csv NVARCHAR(500)
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @sep NVARCHAR(1) = CASE WHEN RIGHT(@pasta_csv, 1) IN (N'/', N'\') THEN N'' ELSE N'/' END;
    DECLARE @base NVARCHAR(505) = @pasta_csv + @sep;
    DECLARE @id_admin INT;

    SELECT TOP (1) @id_admin = id_utilizador
    FROM dbo.UTILIZADOR
    WHERE perfil = 'administrador'
    ORDER BY id_utilizador;

    DECLARE @f_forn  NVARCHAR(600) = @base + N'fornecedores.csv';
    DECLARE @f_cert  NVARCHAR(600) = @base + N'certificacoes.csv';
    DECLARE @f_lojas NVARCHAR(600) = @base + N'lojas.csv';
    DECLARE @f_prod  NVARCHAR(600) = @base + N'produtos.csv';
    DECLARE @f_lotes NVARCHAR(600) = @base + N'lotes.csv';
    DECLARE @f_ev    NVARCHAR(600) = @base + N'eventos.csv';
    DECLARE @f_vend  NVARCHAR(600) = @base + N'vendas.csv';

    EXEC dbo.sp_ImportarEmpresasCSV      @caminho_ficheiro = @f_forn;
    EXEC dbo.sp_ImportarCertificacoesCSV @caminho_ficheiro = @f_cert;
    EXEC dbo.sp_ImportarLojasCSV         @caminho_ficheiro = @f_lojas;
    EXEC dbo.sp_ImportarProdutosCSV      @caminho_ficheiro = @f_prod;
    EXEC dbo.sp_ImportarLotesCSV         @caminho_ficheiro = @f_lotes;
    EXEC dbo.sp_ImportarEventosCSV       @caminho_ficheiro = @f_ev, @id_utilizador = @id_admin;
    EXEC dbo.sp_InicializarStockLojas;
    EXEC dbo.sp_ImportarVendasCSV        @caminho_ficheiro = @f_vend;
    EXEC dbo.sp_PovoarDadosBase;
END;
GO
