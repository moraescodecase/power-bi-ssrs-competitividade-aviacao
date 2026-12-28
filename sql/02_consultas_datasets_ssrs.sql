/* =====================================================================
   Relatório paginado: Competitividade por Rota Aérea (DW_XPTO_Aviacao)
   Consultas T-SQL extraidas dos datasets do arquivo .rdl, para leitura e
   teste direto no SSMS (os parametros @... devem ser declarados antes).
   ===================================================================== */

-- ---------------------------------------------------------------------
-- Dataset: CompetitividadeRotas
-- ---------------------------------------------------------------------
WITH Base AS (
    SELECT
        f.EMPRESA,
        f.ORIGEM,
        f.DESTINO,
        SUM(CAST(f.ASSENTOS AS BIGINT))                   AS Quantidade_Clientes,
        SUM(CAST(f.TARIFA * f.ASSENTOS AS DECIMAL(18,2))) AS Valor_Faturado
    FROM dbo.Fato_Tarifas_202405 AS f
    WHERE f.ORIGEM  IN (@NomeAeroportoOrigem)
      AND f.DESTINO IN (@NomeAeroportoDestino)
    GROUP BY f.EMPRESA, f.ORIGEM, f.DESTINO
)
SELECT
    b.EMPRESA                                                     AS Codigo_Empresa,
    COALESCE(e.EMPRESA_NOME, b.EMPRESA)                           AS Nome_Empresa_Aerea,
    COALESCE(ao.Nome, N'Aeródromo ' + b.ORIGEM)                   AS Nome_Aeroporto_Origem,
    COALESCE(NULLIF(LTRIM(RTRIM(ao.UF)), N''), N'Não Cadastrado') AS Estado_Aeroporto_Origem,
    COALESCE(ad.Nome, N'Aeródromo ' + b.DESTINO)                  AS Nome_Aeroporto_Destino,
    COALESCE(NULLIF(LTRIM(RTRIM(ad.UF)), N''), N'Não Cadastrado') AS Estado_Aeroporto_Destino,
    b.Quantidade_Clientes,
    b.Valor_Faturado
FROM Base AS b
LEFT JOIN dbo.Dim_Empresas_Aereas     AS e  ON b.EMPRESA = e.EMPRESA_SIGLA
LEFT JOIN dbo.Dim_Aerodromos_Publicos AS ao ON b.ORIGEM  = ao.Codigo_OACI
LEFT JOIN dbo.Dim_Aerodromos_Publicos AS ad ON b.DESTINO = ad.Codigo_OACI
WHERE COALESCE(e.EMPRESA_NOME, b.EMPRESA) IN (@NomeEmpresaAerea)
ORDER BY b.Valor_Faturado DESC;
GO

-- ---------------------------------------------------------------------
-- Dataset: ListaEmpresas
-- ---------------------------------------------------------------------
SELECT DISTINCT COALESCE(e.EMPRESA_NOME, f.EMPRESA) AS Nome_Empresa_Aerea
FROM dbo.Fato_Tarifas_202405 AS f
LEFT JOIN dbo.Dim_Empresas_Aereas AS e ON f.EMPRESA = e.EMPRESA_SIGLA
ORDER BY Nome_Empresa_Aerea;
GO

-- ---------------------------------------------------------------------
-- Dataset: ListaAeroportosOrigem
-- ---------------------------------------------------------------------
SELECT DISTINCT
    f.ORIGEM AS Codigo_OACI,
    COALESCE(ao.Nome, N'Aeródromo ' + f.ORIGEM) AS Nome_Aeroporto_Origem
FROM dbo.Fato_Tarifas_202405 AS f
LEFT JOIN dbo.Dim_Aerodromos_Publicos AS ao ON f.ORIGEM = ao.Codigo_OACI
ORDER BY Nome_Aeroporto_Origem;
GO

-- ---------------------------------------------------------------------
-- Dataset: ListaAeroportosDestino
-- ---------------------------------------------------------------------
SELECT DISTINCT
    f.DESTINO AS Codigo_OACI,
    COALESCE(ad.Nome, N'Aeródromo ' + f.DESTINO) AS Nome_Aeroporto_Destino
FROM dbo.Fato_Tarifas_202405 AS f
LEFT JOIN dbo.Dim_Aerodromos_Publicos AS ad ON f.DESTINO = ad.Codigo_OACI
ORDER BY Nome_Aeroporto_Destino;
GO
