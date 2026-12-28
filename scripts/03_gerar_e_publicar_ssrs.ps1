$ErrorActionPreference = "Stop"

$root = "."
$rdlName = "Relatorio_Competitividade_Rotas"
$rdlPath = Join-Path $root "$rdlName.rdl"
$logoBytes = [System.IO.File]::ReadAllBytes((Join-Path $root "assets\logo_infnet_ssrs.png"))
$logoB64   = [System.Convert]::ToBase64String($logoBytes)

function New-HeaderCell {
  param([string]$Name, [string]$Text, [string]$Align = "Left")
@"
                    <TablixCell>
                      <CellContents>
                        <Textbox Name="$Name">
                          <CanGrow>true</CanGrow>
                          <KeepTogether>true</KeepTogether>
                          <Paragraphs>
                            <Paragraph>
                              <TextRuns>
                                <TextRun>
                                  <Value>$Text</Value>
                                  <Style>
                                    <FontFamily>Segoe UI</FontFamily>
                                    <FontSize>9pt</FontSize>
                                    <FontWeight>Bold</FontWeight>
                                    <Color>#FFFFFF</Color>
                                  </Style>
                                </TextRun>
                              </TextRuns>
                              <Style>
                                <TextAlign>$Align</TextAlign>
                              </Style>
                            </Paragraph>
                          </Paragraphs>
                          <Style>
                            <Border>
                              <Color>#173865</Color>
                              <Style>Solid</Style>
                            </Border>
                            <BackgroundColor>#213664</BackgroundColor>
                            <VerticalAlign>Middle</VerticalAlign>
                            <PaddingLeft>5pt</PaddingLeft>
                            <PaddingRight>5pt</PaddingRight>
                            <PaddingTop>4pt</PaddingTop>
                            <PaddingBottom>4pt</PaddingBottom>
                          </Style>
                        </Textbox>
                      </CellContents>
                    </TablixCell>
"@
}

function New-TotalCell {
  param([string]$Name, [string]$Expr, [string]$Align = "Right", [string]$Format = "")
  $fmtXml = if ($Format) { "<Format>$Format</Format>" } else { "" }
  $cultXml = if ($Format -match 'R\$') { "<rd:FormatSymbolCulture>pt-BR</rd:FormatSymbolCulture>" } else { "<rd:FormatSymbolCulture>pt-BR</rd:FormatSymbolCulture>" }
@"
                    <TablixCell>
                      <CellContents>
                        <Textbox Name="$Name">
                          <CanGrow>true</CanGrow>
                          <KeepTogether>true</KeepTogether>
                          <Paragraphs>
                            <Paragraph>
                              <TextRuns>
                                <TextRun>
                                  <Value>$Expr</Value>
                                  <Style>
                                    <FontFamily>Segoe UI</FontFamily>
                                    <FontSize>8.5pt</FontSize>
                                    <FontWeight>Bold</FontWeight>
                                    <Color>#213664</Color>
                                    $fmtXml
                                  </Style>
                                </TextRun>
                              </TextRuns>
                              <Style>
                                <TextAlign>$Align</TextAlign>
                              </Style>
                            </Paragraph>
                          </Paragraphs>
                          <Style>
                            <Border>
                              <Color>#8FA7D6</Color>
                              <Style>Solid</Style>
                            </Border>
                            <BottomBorder>
                              <Color>#156EB7</Color>
                              <Style>Solid</Style>
                              <Width>1.5pt</Width>
                            </BottomBorder>
                            <BackgroundColor>#D9E4F4</BackgroundColor>
                            <VerticalAlign>Middle</VerticalAlign>
                            <PaddingLeft>5pt</PaddingLeft>
                            <PaddingRight>5pt</PaddingRight>
                            <PaddingTop>3pt</PaddingTop>
                            <PaddingBottom>3pt</PaddingBottom>
                            $cultXml
                          </Style>
                        </Textbox>
                      </CellContents>
                    </TablixCell>
"@
}

function New-DetailCell {
  param([string]$Name, [string]$Expr, [string]$Align = "Left", [string]$Format = "", [bool]$Bold = $false)
  $fmtXml  = if ($Format) { "<Format>$Format</Format>" } else { "" }
  $boldXml = if ($Bold) { "<FontWeight>SemiBold</FontWeight><Color>#213664</Color>" } else { "<Color>#202020</Color>" }
  $cultXml = "<rd:FormatSymbolCulture>pt-BR</rd:FormatSymbolCulture>"
@"
                    <TablixCell>
                      <CellContents>
                        <Textbox Name="$Name">
                          <CanGrow>true</CanGrow>
                          <KeepTogether>true</KeepTogether>
                          <Paragraphs>
                            <Paragraph>
                              <TextRuns>
                                <TextRun>
                                  <Value>$Expr</Value>
                                  <Style>
                                    <FontFamily>Segoe UI</FontFamily>
                                    <FontSize>8.5pt</FontSize>
                                    $boldXml
                                    $fmtXml
                                  </Style>
                                </TextRun>
                              </TextRuns>
                              <Style>
                                <TextAlign>$Align</TextAlign>
                              </Style>
                            </Paragraph>
                          </Paragraphs>
                          <Style>
                            <Border>
                              <Color>#D9E2EC</Color>
                              <Style>Solid</Style>
                            </Border>
                            <BackgroundColor>=IIf(RowNumber(Nothing) Mod 2 = 0, "#F4F7FC", "#FFFFFF")</BackgroundColor>
                            <VerticalAlign>Middle</VerticalAlign>
                            <PaddingLeft>5pt</PaddingLeft>
                            <PaddingRight>5pt</PaddingRight>
                            <PaddingTop>3pt</PaddingTop>
                            <PaddingBottom>3pt</PaddingBottom>
                            $cultXml
                          </Style>
                        </Textbox>
                      </CellContents>
                    </TablixCell>
"@
}

$hdrCells = @(
  (New-HeaderCell "HdrEmpresa" "Nome da Empresa Aérea" "Left"),
  (New-HeaderCell "HdrOrigem"  "Nome do Aeroporto de Origem" "Left"),
  (New-HeaderCell "HdrDestino" "Nome do Aeroporto de Destino" "Left"),
  (New-HeaderCell "HdrCli"     "Quantidade de Clientes" "Right"),
  (New-HeaderCell "HdrFat"     "Valor Faturado" "Right")
) -join "`n"

$totCells = @(
  (New-TotalCell "TotLabel"   "Total Geral (Filtro Aplicado):" "Left"),
  (New-TotalCell "TotRotas"   "=CountRows() &amp; &quot; rotas exibidas&quot;" "Left"),
  (New-TotalCell "TotBlank"   "" "Left"),
  (New-TotalCell "TotCli"     "=Sum(Fields!Quantidade_Clientes.Value)" "Right" "#,0"),
  (New-TotalCell "TotFat"     "=Sum(Fields!Valor_Faturado.Value)" "Right" "'R$ '#,0.00;('R$ '#,0.00)")
) -join "`n"

$detCells = @(
  (New-DetailCell "Nome_Empresa_Aerea"     "=Fields!Nome_Empresa_Aerea.Value" "Left"),
  (New-DetailCell "Nome_Aeroporto_Origem"  "=Fields!Nome_Aeroporto_Origem.Value" "Left"),
  (New-DetailCell "Nome_Aeroporto_Destino" "=Fields!Nome_Aeroporto_Destino.Value" "Left"),
  (New-DetailCell "Quantidade_Clientes"    "=Fields!Quantidade_Clientes.Value" "Right" "#,0"),
  (New-DetailCell "Valor_Faturado"         "=Fields!Valor_Faturado.Value" "Right" "'R$ '#,0.00;('R$ '#,0.00)" $true)
) -join "`n"

$rdlXml = @"
<?xml version="1.0" encoding="utf-8"?>
<Report MustUnderstand="df" xmlns="http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition" xmlns:rd="http://schemas.microsoft.com/SQLServer/reporting/reportdesigner" xmlns:df="http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition/defaultfontfamily">
  <df:DefaultFontFamily>Segoe UI</df:DefaultFontFamily>
  <AutoRefresh>0</AutoRefresh>
  <DataSources>
    <DataSource Name="DW_XPTO_Aviacao">
      <ConnectionProperties>
        <DataProvider>SQL</DataProvider>
        <ConnectString>Data Source=localhost;Initial Catalog=DW_XPTO_Aviacao</ConnectString>
        <IntegratedSecurity>true</IntegratedSecurity>
      </ConnectionProperties>
      <rd:SecurityType>Integrated</rd:SecurityType>
      <rd:DataSourceID>8f40d2a1-2e4d-4f6b-9a21-6c8b7e024501</rd:DataSourceID>
    </DataSource>
  </DataSources>
  <DataSets>
    <DataSet Name="CompetitividadeRotas">
      <Query>
        <DataSourceName>DW_XPTO_Aviacao</DataSourceName>
        <QueryParameters>
          <QueryParameter Name="@NomeEmpresaAerea">
            <Value>=Parameters!NomeEmpresaAerea.Value</Value>
          </QueryParameter>
          <QueryParameter Name="@NomeAeroportoOrigem">
            <Value>=Parameters!NomeAeroportoOrigem.Value</Value>
          </QueryParameter>
          <QueryParameter Name="@NomeAeroportoDestino">
            <Value>=Parameters!NomeAeroportoDestino.Value</Value>
          </QueryParameter>
        </QueryParameters>
        <CommandText>WITH Base AS (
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
ORDER BY b.Valor_Faturado DESC;</CommandText>
      </Query>
      <Fields>
        <Field Name="Codigo_Empresa"><DataField>Codigo_Empresa</DataField><rd:TypeName>System.String</rd:TypeName></Field>
        <Field Name="Nome_Empresa_Aerea"><DataField>Nome_Empresa_Aerea</DataField><rd:TypeName>System.String</rd:TypeName></Field>
        <Field Name="Nome_Aeroporto_Origem"><DataField>Nome_Aeroporto_Origem</DataField><rd:TypeName>System.String</rd:TypeName></Field>
        <Field Name="Estado_Aeroporto_Origem"><DataField>Estado_Aeroporto_Origem</DataField><rd:TypeName>System.String</rd:TypeName></Field>
        <Field Name="Nome_Aeroporto_Destino"><DataField>Nome_Aeroporto_Destino</DataField><rd:TypeName>System.String</rd:TypeName></Field>
        <Field Name="Estado_Aeroporto_Destino"><DataField>Estado_Aeroporto_Destino</DataField><rd:TypeName>System.String</rd:TypeName></Field>
        <Field Name="Quantidade_Clientes"><DataField>Quantidade_Clientes</DataField><rd:TypeName>System.Int64</rd:TypeName></Field>
        <Field Name="Valor_Faturado"><DataField>Valor_Faturado</DataField><rd:TypeName>System.Decimal</rd:TypeName></Field>
      </Fields>
    </DataSet>
    <DataSet Name="ListaEmpresas">
      <Query>
        <DataSourceName>DW_XPTO_Aviacao</DataSourceName>
        <CommandText>SELECT DISTINCT COALESCE(e.EMPRESA_NOME, f.EMPRESA) AS Nome_Empresa_Aerea
FROM dbo.Fato_Tarifas_202405 AS f
LEFT JOIN dbo.Dim_Empresas_Aereas AS e ON f.EMPRESA = e.EMPRESA_SIGLA
ORDER BY Nome_Empresa_Aerea;</CommandText>
      </Query>
      <Fields>
        <Field Name="Nome_Empresa_Aerea"><DataField>Nome_Empresa_Aerea</DataField><rd:TypeName>System.String</rd:TypeName></Field>
      </Fields>
    </DataSet>
    <DataSet Name="ListaAeroportosOrigem">
      <Query>
        <DataSourceName>DW_XPTO_Aviacao</DataSourceName>
        <CommandText>SELECT DISTINCT
    f.ORIGEM AS Codigo_OACI,
    COALESCE(ao.Nome, N'Aeródromo ' + f.ORIGEM) AS Nome_Aeroporto_Origem
FROM dbo.Fato_Tarifas_202405 AS f
LEFT JOIN dbo.Dim_Aerodromos_Publicos AS ao ON f.ORIGEM = ao.Codigo_OACI
ORDER BY Nome_Aeroporto_Origem;</CommandText>
      </Query>
      <Fields>
        <Field Name="Codigo_OACI"><DataField>Codigo_OACI</DataField><rd:TypeName>System.String</rd:TypeName></Field>
        <Field Name="Nome_Aeroporto_Origem"><DataField>Nome_Aeroporto_Origem</DataField><rd:TypeName>System.String</rd:TypeName></Field>
      </Fields>
    </DataSet>
    <DataSet Name="ListaAeroportosDestino">
      <Query>
        <DataSourceName>DW_XPTO_Aviacao</DataSourceName>
        <CommandText>SELECT DISTINCT
    f.DESTINO AS Codigo_OACI,
    COALESCE(ad.Nome, N'Aeródromo ' + f.DESTINO) AS Nome_Aeroporto_Destino
FROM dbo.Fato_Tarifas_202405 AS f
LEFT JOIN dbo.Dim_Aerodromos_Publicos AS ad ON f.DESTINO = ad.Codigo_OACI
ORDER BY Nome_Aeroporto_Destino;</CommandText>
      </Query>
      <Fields>
        <Field Name="Codigo_OACI"><DataField>Codigo_OACI</DataField><rd:TypeName>System.String</rd:TypeName></Field>
        <Field Name="Nome_Aeroporto_Destino"><DataField>Nome_Aeroporto_Destino</DataField><rd:TypeName>System.String</rd:TypeName></Field>
      </Fields>
    </DataSet>
  </DataSets>
  <ReportSections>
    <ReportSection>
      <Body>
        <ReportItems>
          <Rectangle Name="RectTopAccent">
            <KeepTogether>true</KeepTogether>
            <Top>0in</Top>
            <Left>0in</Left>
            <Height>0.06in</Height>
            <Width>10.1in</Width>
            <Style>
              <Border><Style>None</Style></Border>
              <BackgroundColor>#156EB7</BackgroundColor>
            </Style>
          </Rectangle>
          <Image Name="ImgLogoInfnet">
            <Source>Embedded</Source>
            <Value>LogoInfnet</Value>
            <Sizing>FitProportional</Sizing>
            <Top>0.14in</Top>
            <Left>0in</Left>
            <Height>0.62in</Height>
            <Width>2.45in</Width>
            <ZIndex>1</ZIndex>
            <Style><Border><Style>None</Style></Border></Style>
          </Image>
          <Textbox Name="TxtTitulo">
            <CanGrow>true</CanGrow>
            <KeepTogether>true</KeepTogether>
            <Paragraphs>
              <Paragraph>
                <TextRuns>
                  <TextRun>
                    <Value>Competitividade por Rota Aérea — Visão Granular</Value>
                    <Style>
                      <FontFamily>Segoe UI</FontFamily>
                      <FontSize>19pt</FontSize>
                      <FontWeight>Bold</FontWeight>
                      <Color>#213664</Color>
                    </Style>
                  </TextRun>
                </TextRuns>
                <Style><TextAlign>Right</TextAlign></Style>
              </Paragraph>
            </Paragraphs>
            <Top>0.12in</Top>
            <Left>2.6in</Left>
            <Height>0.38in</Height>
            <Width>7.5in</Width>
            <ZIndex>2</ZIndex>
            <Style><Border><Style>None</Style></Border><PaddingLeft>2pt</PaddingLeft><PaddingRight>2pt</PaddingRight></Style>
          </Textbox>
          <Textbox Name="TxtSubtitulo">
            <CanGrow>true</CanGrow>
            <KeepTogether>true</KeepTogether>
            <Paragraphs>
              <Paragraph>
                <TextRuns>
                  <TextRun>
                    <Value>="XPTO Aviação Ltda. • Base Maio/2024 • Empresa(s): " &amp; IIf(Parameters!NomeEmpresaAerea.Count = 1, Parameters!NomeEmpresaAerea.Label(0), Parameters!NomeEmpresaAerea.Count &amp; " selecionadas") &amp; "  |  Origens: " &amp; Parameters!NomeAeroportoOrigem.Count &amp; "  |  Destinos: " &amp; Parameters!NomeAeroportoDestino.Count</Value>
                    <Style>
                      <FontFamily>Segoe UI</FontFamily>
                      <FontSize>8.5pt</FontSize>
                      <FontWeight>SemiBold</FontWeight>
                      <Color>#5C5C61</Color>
                    </Style>
                  </TextRun>
                </TextRuns>
                <Style><TextAlign>Right</TextAlign></Style>
              </Paragraph>
            </Paragraphs>
            <Top>0.50in</Top>
            <Left>2.45in</Left>
            <Height>0.26in</Height>
            <Width>7.65in</Width>
            <ZIndex>3</ZIndex>
            <Style><Border><Style>None</Style></Border><PaddingLeft>2pt</PaddingLeft><PaddingRight>2pt</PaddingRight></Style>
          </Textbox>
          <Line Name="LineHeaderDivider">
            <Top>0.85in</Top>
            <Left>0in</Left>
            <Height>0in</Height>
            <Width>10.1in</Width>
            <ZIndex>4</ZIndex>
            <Style>
              <Border><Color>#156EB7</Color><Style>Solid</Style><Width>2pt</Width></Border>
            </Style>
          </Line>
          <Tablix Name="TablixRotas">
            <TablixBody>
              <TablixColumns>
                <TablixColumn><Width>2.65in</Width></TablixColumn>
                <TablixColumn><Width>2.55in</Width></TablixColumn>
                <TablixColumn><Width>2.55in</Width></TablixColumn>
                <TablixColumn><Width>1.10in</Width></TablixColumn>
                <TablixColumn><Width>1.25in</Width></TablixColumn>
              </TablixColumns>
              <TablixRows>
                <TablixRow>
                  <Height>0.34in</Height>
                  <TablixCells>
$hdrCells
                  </TablixCells>
                </TablixRow>
                <TablixRow>
                  <Height>0.28in</Height>
                  <TablixCells>
$totCells
                  </TablixCells>
                </TablixRow>
                <TablixRow>
                  <Height>0.26in</Height>
                  <TablixCells>
$detCells
                  </TablixCells>
                </TablixRow>
              </TablixRows>
            </TablixBody>
            <TablixColumnHierarchy>
              <TablixMembers>
                <TablixMember /><TablixMember /><TablixMember /><TablixMember /><TablixMember />
              </TablixMembers>
            </TablixColumnHierarchy>
            <TablixRowHierarchy>
              <TablixMembers>
                <TablixMember>
                  <KeepWithGroup>After</KeepWithGroup>
                  <RepeatOnNewPage>true</RepeatOnNewPage>
                  <FixedData>true</FixedData>
                </TablixMember>
                <TablixMember>
                  <KeepWithGroup>After</KeepWithGroup>
                  <RepeatOnNewPage>true</RepeatOnNewPage>
                  <FixedData>true</FixedData>
                </TablixMember>
                <TablixMember>
                  <Group Name="Details" />
                </TablixMember>
              </TablixMembers>
            </TablixRowHierarchy>
            <RepeatColumnHeaders>true</RepeatColumnHeaders>
            <DataSetName>CompetitividadeRotas</DataSetName>
            <Top>0.98in</Top>
            <Left>0in</Left>
            <Height>0.88in</Height>
            <Width>10.1in</Width>
            <ZIndex>5</ZIndex>
            <Style><Border><Style>None</Style></Border></Style>
          </Tablix>
        </ReportItems>
        <Height>1.98in</Height>
        <Style />
      </Body>
      <Width>10.1in</Width>
      <Page>
        <PageFooter>
          <Height>0.35in</Height>
          <PrintOnFirstPage>true</PrintOnFirstPage>
          <PrintOnLastPage>true</PrintOnLastPage>
          <ReportItems>
            <Line Name="LineFooter">
              <Top>0.03in</Top><Left>0in</Left><Height>0in</Height><Width>10.1in</Width>
              <Style><Border><Color>#CBD5E1</Color><Style>Solid</Style><Width>1pt</Width></Border></Style>
            </Line>
            <Textbox Name="TxtFooterLeft">
              <CanGrow>true</CanGrow><KeepTogether>true</KeepTogether>
              <Paragraphs><Paragraph><TextRuns><TextRun>
                <Value>Instituto Infnet • Engenharia de Dados</Value>
                <Style><FontFamily>Segoe UI</FontFamily><FontSize>8pt</FontSize><Color>#5C5C61</Color></Style>
              </TextRun></TextRuns></Paragraph></Paragraphs>
              <Top>0.08in</Top><Left>0in</Left><Height>0.22in</Height><Width>6.8in</Width><ZIndex>1</ZIndex>
              <Style><Border><Style>None</Style></Border></Style>
            </Textbox>
            <Textbox Name="TxtFooterRight">
              <CanGrow>true</CanGrow><KeepTogether>true</KeepTogether>
              <Paragraphs><Paragraph><TextRuns><TextRun>
                <Value>="Emitido em " &amp; Format(Globals!ExecutionTime, "dd/MM/yyyy HH:mm") &amp; "  |  Página " &amp; Globals!PageNumber &amp; " de " &amp; Globals!TotalPages</Value>
                <Style><FontFamily>Segoe UI</FontFamily><FontSize>8pt</FontSize><FontWeight>SemiBold</FontWeight><Color>#213664</Color></Style>
              </TextRun></TextRuns><Style><TextAlign>Right</TextAlign></Style></Paragraph></Paragraphs>
              <Top>0.08in</Top><Left>6.9in</Left><Height>0.22in</Height><Width>3.2in</Width><ZIndex>2</ZIndex>
              <Style><Border><Style>None</Style></Border></Style>
            </Textbox>
          </ReportItems>
          <Style />
        </PageFooter>
        <PageHeight>8.5in</PageHeight>
        <PageWidth>11in</PageWidth>
        <LeftMargin>0.45in</LeftMargin>
        <RightMargin>0.45in</RightMargin>
        <TopMargin>0.4in</TopMargin>
        <BottomMargin>0.4in</BottomMargin>
        <Style />
      </Page>
    </ReportSection>
  </ReportSections>
  <ReportParameters>
    <ReportParameter Name="NomeEmpresaAerea">
      <DataType>String</DataType>
      <DefaultValue>
        <DataSetReference>
          <DataSetName>ListaEmpresas</DataSetName>
          <ValueField>Nome_Empresa_Aerea</ValueField>
        </DataSetReference>
      </DefaultValue>
      <Prompt>Nome da Empresa Aérea</Prompt>
      <ValidValues>
        <DataSetReference>
          <DataSetName>ListaEmpresas</DataSetName>
          <ValueField>Nome_Empresa_Aerea</ValueField>
          <LabelField>Nome_Empresa_Aerea</LabelField>
        </DataSetReference>
      </ValidValues>
      <MultiValue>true</MultiValue>
    </ReportParameter>
    <ReportParameter Name="NomeAeroportoOrigem">
      <DataType>String</DataType>
      <DefaultValue>
        <DataSetReference>
          <DataSetName>ListaAeroportosOrigem</DataSetName>
          <ValueField>Codigo_OACI</ValueField>
        </DataSetReference>
      </DefaultValue>
      <Prompt>Nome do Aeroporto de Origem</Prompt>
      <ValidValues>
        <DataSetReference>
          <DataSetName>ListaAeroportosOrigem</DataSetName>
          <ValueField>Codigo_OACI</ValueField>
          <LabelField>Nome_Aeroporto_Origem</LabelField>
        </DataSetReference>
      </ValidValues>
      <MultiValue>true</MultiValue>
    </ReportParameter>
    <ReportParameter Name="NomeAeroportoDestino">
      <DataType>String</DataType>
      <DefaultValue>
        <DataSetReference>
          <DataSetName>ListaAeroportosDestino</DataSetName>
          <ValueField>Codigo_OACI</ValueField>
        </DataSetReference>
      </DefaultValue>
      <Prompt>Nome do Aeroporto de Destino</Prompt>
      <ValidValues>
        <DataSetReference>
          <DataSetName>ListaAeroportosDestino</DataSetName>
          <ValueField>Codigo_OACI</ValueField>
          <LabelField>Nome_Aeroporto_Destino</LabelField>
        </DataSetReference>
      </ValidValues>
      <MultiValue>true</MultiValue>
    </ReportParameter>
  </ReportParameters>
  <ReportParametersLayout>
    <GridLayoutDefinition>
      <NumberOfColumns>3</NumberOfColumns>
      <NumberOfRows>1</NumberOfRows>
      <CellDefinitions>
        <CellDefinition><ColumnIndex>0</ColumnIndex><RowIndex>0</RowIndex><ParameterName>NomeEmpresaAerea</ParameterName></CellDefinition>
        <CellDefinition><ColumnIndex>1</ColumnIndex><RowIndex>0</RowIndex><ParameterName>NomeAeroportoOrigem</ParameterName></CellDefinition>
        <CellDefinition><ColumnIndex>2</ColumnIndex><RowIndex>0</RowIndex><ParameterName>NomeAeroportoDestino</ParameterName></CellDefinition>
      </CellDefinitions>
    </GridLayoutDefinition>
  </ReportParametersLayout>
  <EmbeddedImages>
    <EmbeddedImage Name="LogoInfnet">
      <MIMEType>image/png</MIMEType>
      <ImageData>$logoB64</ImageData>
    </EmbeddedImage>
  </EmbeddedImages>
  <Language>pt-BR</Language>
  <rd:ReportUnitType>Inch</rd:ReportUnitType>
  <rd:ReportID>d41b3922-7c90-4a12-903a-7b1f098e1204</rd:ReportID>
</Report>
"@

# 1. Salvar RDL UTF-8 com BOM e validar XML
[System.IO.File]::WriteAllText($rdlPath, $rdlXml, (New-Object System.Text.UTF8Encoding($true)))
[xml]$xmlCheck = Get-Content $rdlPath -Raw -Encoding UTF8
Write-Host ("RDL salvo e validado: {0} ({1:N0} bytes)" -f $rdlPath, (Get-Item $rdlPath).Length)

# 2. Publicar no Servidor SSRS via REST API v2.0
$baseApi = "http://localhost/Reports/api/v2.0"
$existing = (Invoke-RestMethod "$baseApi/Reports" -UseDefaultCredentials).value | Where-Object { $_.Name -eq $rdlName }
if ($existing) {
    Write-Host "Removendo versao anterior no SSRS: $($existing.Id)"
    Invoke-RestMethod -Method Delete -Uri "$baseApi/Reports($($existing.Id))" -UseDefaultCredentials | Out-Null
}

$rdlBytes = [System.IO.File]::ReadAllBytes($rdlPath)
$rdlB64   = [System.Convert]::ToBase64String($rdlBytes)
$payload  = @{
    "@odata.type" = "#Model.Report"
    Name          = $rdlName
    Path          = "/$rdlName"
    Content       = $rdlB64
    ContentType   = "application/xml"
} | ConvertTo-Json -Depth 4

$pub = Invoke-RestMethod -Method Post -Uri "$baseApi/Reports" -Body ([System.Text.Encoding]::UTF8.GetBytes($payload)) -ContentType "application/json; charset=utf-8" -UseDefaultCredentials
Write-Host "Publicado no SSRS: Id=$($pub.Id) | Path=$($pub.Path)"

# 3. Renderizacao direta via ReportServer (Pagina 1 Completa + Visao Filtrada AZUL)
$urlBase = "http://localhost/ReportServer?/$rdlName"
$pngFull = Join-Path $root "prints\p3_02_ssrs_render_pagina1.png"
$pngFilt = Join-Path $root "prints\p3_03_ssrs_filtrado.png"

Invoke-WebRequest -Uri "$urlBase&rs:Command=Render&rs:Format=IMAGE&rc:OutputFormat=PNG&rc:DpiX=150&rc:DpiY=150&rc:StartPage=1&rc:EndPage=1" -UseDefaultCredentials -OutFile $pngFull
Write-Host ("SSRS Pagina 1 renderizada: {0:N0} bytes" -f (Get-Item $pngFull).Length)

Add-Type -AssemblyName System.Web
$azEnc = [System.Web.HttpUtility]::UrlEncode("AZUL LINHAS AÉREAS BRASILEIRAS S/A")
Invoke-WebRequest -Uri "$urlBase&NomeEmpresaAerea=$azEnc&rs:Command=Render&rs:Format=IMAGE&rc:OutputFormat=PNG&rc:DpiX=150&rc:DpiY=150&rc:StartPage=1&rc:EndPage=1" -UseDefaultCredentials -OutFile $pngFilt
Write-Host ("SSRS Filtrado AZUL renderizado: {0:N0} bytes" -f (Get-Item $pngFilt).Length)

# 4. Captura ao vivo do Portal Web SSRS (Catalogo + ReportViewer com filtros e painel)
$chrome = "C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
$targets = @(
    @{ File = "p3_04_ssrs_portal_live.png";     Url = "http://localhost/ReportServer/Pages/ReportViewer.aspx?%2F$rdlName"; W = "1440,940"; Budget = 7000; WaitMs = 45000 },
    @{ File = "p3_05_ssrs_portal_catalogo.png"; Url = "http://localhost/Reports/browse/"; W = "1366,780"; Budget = 12000; WaitMs = 45000 }
)
foreach ($t in $targets) {
    $out = Join-Path $root "prints\$($t.File)"
    if (Test-Path $out) { Remove-Item $out -Force -ErrorAction SilentlyContinue }
    $ErrorActionPreference = "Continue"
    $p = Start-Process -FilePath $chrome -ArgumentList @(
        "--headless=new",
        "--disable-gpu",
        "--hide-scrollbars",
        "--auth-server-allowlist=localhost",
        "--auth-negotiate-delegate-allowlist=localhost",
        "--virtual-time-budget=$($t.Budget)",
        "--window-size=$($t.W)",
        "--screenshot=$out",
        $t.Url
    ) -PassThru -NoNewWindow
    $done = $p.WaitForExit($t.WaitMs)
    if (-not $done) {
        try { $p.Kill() } catch {}
    }
    $ErrorActionPreference = "Stop"
    if (-not (Test-Path $out)) { throw "Falha ao capturar print ao vivo SSRS em $out" }
    Write-Host ("SSRS Portal capturado ({0}): {1:N0} bytes" -f $t.File, (Get-Item $out).Length)
}
