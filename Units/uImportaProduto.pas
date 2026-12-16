unit uImportaProduto;

interface

uses
  System.SysUtils, System.StrUtils, Vcl.Grids, Vcl.Dialogs, Data.SqlExpr,
  uUtil;

type
  cImportaProduto = class
    private
      colProd, dadosProd, condUpdateProd, dadosUpdateProd: String;
      colProdTrib, dadosProdTrib, condUpdateProdTrib, dadosUpdateProdTrib, colRegistroProdTrib, dadosRegistroProdTrib: String;
      colProdAdic, dadosProdAdic, condUpdateProdAdic, dadosUpdateProdAdic, colRegistroProdAdic, dadosRegistroProdAdic: String;
      colProdCust, dadosProdCust, condUpdateProdCust, dadosUpdateProdCust, colRegistroProdCust, dadosRegistroProdCust: String;
      colItens, dadosItens, condUpdateItens: String;
      //Movimentações de estoque: uma linha na ITENS para cada coluna QTD/EST/MAX
      qtdItens, tipoItens, sqlUpdateItens: array of String;
      colMVA, dadosMVA, colRegistroMVA, dadosRegistroMVA: String;
      colProdForn, dadosProdForn: String;
      prodCod, prodEmpr: string;
      //Linha com MARGEM preenchida (e sem PRECO_PRAZO): calcula o preço a prazo deste produto
      precoPelaMargem: Boolean;

    public
      k: Integer;
      StringGrid1: TStringGrid;
      constructor ImportaRegistro(numReg: Integer; Grid: TStringGrid);
      procedure CarregaColunas;
      procedure Gravar;
      procedure AdicionaItem(qtd, tipo: String);
      procedure AdicionaItemUpdate(sql: String);
      function CodigoCadastro(valor, tabela, campoDescr, generator, colsExtras, valoresExtras: string): string;
      function SQLPrecoPelaMargem: string;
      function SQLGenerator(antes: Boolean): string;
      function SQLCbenef: TArray<string>;
      class procedure Inicia(Grid: TStringGrid; inicio: Integer);
      class function AjustaMilhar(Grid: TStringGrid): Boolean;
      procedure ValidaLinha;
      procedure TributoCampo(i: Integer; coluna, campo, padrao: string);
      procedure PercentualCampos(i: Integer; coluna: string; campos: array of string);
  end;

implementation

uses
  System.RegularExpressions, System.UITypes, importa_excel, importando;

var
  //Generator de produtos: usado quando a linha não tem CODI
  usaGenerator, generatorSincronizado: Boolean;
  //Base sem a PROD_CBENEFICIO_FISCAL (versão antiga do ERP): não grava o benefício fiscal
  tabelaCbenef: Boolean;

//Início da importação: verifica se alguma linha usa o generator (sem a coluna CODI ou CODI vazio)
class procedure cImportaProduto.Inicia(Grid: TStringGrid; inicio: Integer);
var
  i, c: Integer;
begin
  generatorSincronizado := False;
  usaGenerator := False;
  tabelaCbenef := (UpperCase(ExtractFileExt(frmPrinc.DBPath.Text)) <> '.FDB') or
                  (querySelect('SELECT 1 FROM rdb$relations WHERE rdb$relation_name = ''PROD_CBENEFICIO_FISCAL''') <> '');
  if colUpdateCount > 0 then Exit;
  c := BuscaColuna(Grid, 'codi');
  if c = -1 then
    usaGenerator := True
  else
    for i := inicio to Grid.RowCount-1 do
      if Trim(Grid.Cells[c,i]) = '' then
      begin
        usaGenerator := True;
        Break;
      end;
end;

//Mantém o generator à frente dos códigos já cadastrados (base e planilha) para não repetir código:
//antes do primeiro produto sem CODI acerta pelo maior código da tabela;
//depois de um produto com CODI maior que o generator, avança o generator até ele
function cImportaProduto.SQLGenerator(antes: Boolean): string;
begin
  Result := '';
  if (not usaGenerator) or (colUpdateCount > 0) then Exit;
  if antes then
  begin
    if generatorSincronizado then Exit;
    generatorSincronizado := True;
    Result := 'SELECT gen_id(gen_prod_id, MAXVALUE(0, (SELECT COALESCE(MAX(codi),0) FROM prod) - gen_id(gen_prod_id,0))) FROM RDB$DATABASE';
  end
  else if IsNumeric(prodCod) then
    Result := 'SELECT gen_id(gen_prod_id, MAXVALUE(0, ' + prodCod + ' - gen_id(gen_prod_id,0))) FROM RDB$DATABASE';
end;

//Benefício fiscal (PROD_CBENEFICIO_FISCAL): uma linha por produto e empresa da base
//CBENEF: o código vale para todos os estados / CBF_<UF>: só para o estado da coluna (não usar as duas formas juntas)
//Com a coluna EMPR o código vai só na linha da empresa informada (as outras empresas ficam em branco);
//sem a coluna EMPR vai em todas as empresas
//Inclusão: cria as linhas do produto (com o código, se houver) / Update: cria as linhas que faltarem e
//atualiza os estados preenchidos (célula vazia não apaga o código existente)
function cImportaProduto.SQLCbenef: TArray<string>;
var
  u, c: Integer;
  colEmpr, temColuna: Boolean;
  valor, cols, vals, sets, cod, empr: string;
begin
  SetLength(Result, 0);
  if not tabelaCbenef then Exit;

  colEmpr := BuscaColuna(StringGrid1, 'empr') <> -1;
  empr := prodEmpr;
  if Trim(empr) = '' then empr := '1';
  temColuna := BuscaColuna(StringGrid1, 'cbenef') <> -1;
  cols := '';
  vals := '';
  sets := '';
  for u := 0 to High(UFS_CBENEF) do
  begin
    c := BuscaColuna(StringGrid1, 'cbenef');
    if c = -1 then c := BuscaColuna(StringGrid1, 'cbf_' + UFS_CBENEF[u]);
    if c = -1 then Continue;
    temColuna := True;
    valor := UpperCase(Trim(StringGrid1.Cells[c,k]));
    if valor = '' then Continue;
    valor := QuotedStr(valor);
    cols := cols + ',cbf_' + LowerCase(UFS_CBENEF[u]);
    if colEmpr then
      //TRIM: o CASE devolve CHAR do tamanho do maior texto e o '' viraria espaços nas outras empresas
      vals := vals + ',TRIM(CASE WHEN e.codi = ' + empr + ' THEN ' + valor + ' ELSE '''' END)'
    else
      vals := vals + ',' + valor;
    if sets <> '' then sets := sets + ', ';
    sets := sets + 'cbf_' + LowerCase(UFS_CBENEF[u]) + ' = ' + valor;
  end;

  //Inclusão: o produto é sempre criado na PROD_CBENEFICIO_FISCAL, com ou sem código
  if colUpdateCount <= 0 then
  begin
    if prodCod <> '' then cod := QuotedStr(prodCod)
    else cod := 'gen_id(gen_prod_id,0)';
    SetLength(Result, 1);
    Result[0] := 'INSERT INTO prod_cbeneficio_fiscal (cbf_codi,cbf_prod_codi,cbf_prod_empr,cbf_empr' + cols + ') ' +
                 'SELECT gen_id(gen_prod_cbeneficio_fiscal_id,1),' + cod + ',' + empr + ',e.codi' + vals + ' FROM dados_empre e ' +
                 'WHERE NOT EXISTS (SELECT 1 FROM prod_cbeneficio_fiscal c WHERE c.cbf_prod_codi = ' + cod +
                 ' AND c.cbf_prod_empr = ' + empr + ' AND c.cbf_empr = e.codi);';
  end
  //Update: somente com a coluna CBENEF ou CBF_<UF> na planilha
  else if temColuna then
  begin
    SetLength(Result, 1);
    Result[0] := 'INSERT INTO prod_cbeneficio_fiscal (cbf_codi,cbf_prod_codi,cbf_prod_empr,cbf_empr) ' +
                 'SELECT gen_id(gen_prod_cbeneficio_fiscal_id,1),p.codi,p.empr,e.codi ' +
                 'FROM (SELECT codi, empr FROM prod WHERE ' + condUpdateProd + ') p CROSS JOIN dados_empre e ' +
                 'WHERE NOT EXISTS (SELECT 1 FROM prod_cbeneficio_fiscal c WHERE c.cbf_prod_codi = p.codi ' +
                 'AND c.cbf_prod_empr = p.empr AND c.cbf_empr = e.codi);';
    if sets <> '' then
    begin
      SetLength(Result, 2);
      Result[1] := 'UPDATE prod_cbeneficio_fiscal c SET ' + sets +
                   ' WHERE EXISTS (SELECT 1 FROM prod WHERE (' + condUpdateProd + ') AND prod.codi = c.cbf_prod_codi AND prod.empr = c.cbf_prod_empr)';
      if colEmpr then Result[1] := Result[1] + ' AND c.cbf_empr = ' + empr;
      Result[1] := Result[1] + ';';
    end;
  end;
end;

//Preços e custos com ponto: "5.000" pode ser milhar (5000) ou decimal (5,000)
//Pela coluna: se algum valor tem vírgula (466,984), o ponto é milhar; se algum valor tem ponto decimal (169.99), é decimal;
//sem pista (ou com as duas) pergunta antes de importar. O valor da grade é reescrito sem o ponto de milhar
//Retorna False se o usuário cancelar
class function cImportaProduto.AjustaMilhar(Grid: TStringGrid): Boolean;
const
  COLUNAS: array[0..4] of string = ('custo','custo_real','custo_medio','preco_prazo','preco_vista');
var
  c, i, j, resp, qtd: Integer;
  valor, exemplo: string;
  temVirgula, temDecimal, milhar: Boolean;
begin
  Result := True;
  for j := Low(COLUNAS) to High(COLUNAS) do
  begin
    c := BuscaColuna(Grid, COLUNAS[j]);
    if c = -1 then Continue;
    temVirgula := False;
    temDecimal := False;
    qtd := 0;
    exemplo := '';
    for i := 1 to Grid.RowCount-1 do
    begin
      valor := StringReplace(LimpaNumero(Grid.Cells[c,i]), ' ', '', [rfReplaceAll]);
      if Pos(',', valor) > 0 then temVirgula := True
      //Ponto seguido de 3 dígitos (5.000, 1.250.000): milhar ou decimal
      else if TRegEx.IsMatch(valor, '^-?\d{1,3}(\.\d{3})+$') then
      begin
        Inc(qtd);
        if exemplo = '' then exemplo := Grid.Cells[c,i] + ' (linha ' + IntToStr(i) + ')';
      end
      //Ponto com 1, 2 ou 4 ou mais casas (169.99, 0.5): ponto decimal
      else if TRegEx.IsMatch(valor, '^-?\d*\.\d+$') then temDecimal := True;
    end;
    if qtd = 0 then Continue;

    if temVirgula and not temDecimal then milhar := True
    else if temDecimal and not temVirgula then milhar := False
    else begin
      resp := Mensagem('A coluna ' + UpperCase(COLUNAS[j]) + ' tem ' + IntToStr(qtd) + ' valor(es) com ponto e 3 casas, ex.: ' + exemplo + '.' + sLineBreak + sLineBreak +
                       'Milhar: 5.000 = cinco mil (5000,00).' + sLineBreak +
                       'Decimal: 5.000 = cinco (5,000).',
                       mtConfirmation, [mbYes, mbNo, mbCancel], ['Milhar', 'Decimal', 'Cancelar'], 'Ponto nos valores');
      if resp = mrCancel then Exit(False);
      milhar := resp = mrYes;
    end;

    //Milhar: tira o ponto para o valor não ser lido como decimal (5.000 -> 5000)
    if milhar then
      for i := 1 to Grid.RowCount-1 do
      begin
        valor := StringReplace(LimpaNumero(Grid.Cells[c,i]), ' ', '', [rfReplaceAll]);
        if TRegEx.IsMatch(valor, '^-?\d{1,3}(\.\d{3})+$') then
          Grid.Cells[c,i] := StringReplace(Grid.Cells[c,i], '.', '', [rfReplaceAll]);
      end;
  end;
end;

constructor cImportaProduto.ImportaRegistro(numReg: Integer; Grid: TStringGrid);
begin
  k := numReg;
  StringGrid1 := Grid;

  CarregaColunas;
  Gravar;
end;

//Adiciona uma movimentação de estoque (INSERT na ITENS)
procedure cImportaProduto.AdicionaItem(qtd, tipo: String);
begin
  SetLength(qtdItens, Length(qtdItens)+1);
  SetLength(tipoItens, Length(tipoItens)+1);
  qtdItens[High(qtdItens)] := qtd;
  tipoItens[High(tipoItens)] := tipo;
end;

//Adiciona um comando de movimentação de estoque para o UPDATE
//Sem condição no WHERE, pois irá usar condUpdateItens concatenado
//PRODCOD e EMPR vêm da própria PROD_ESTO (pe.cod_prod, pe.cod_empr): cada produto/empresa
//é ajustado pelo seu estoque. Funciona também quando a chave (ex.: REFE) encontra mais de um produto.
//Com coluna EMPR: condUpdateItens filtra a empresa informada.
//Sem coluna EMPR: ajusta o estoque em todas as empresas.
procedure cImportaProduto.AdicionaItemUpdate(sql: String);
begin
  SetLength(sqlUpdateItens, Length(sqlUpdateItens)+1);
  sqlUpdateItens[High(sqlUpdateItens)] := sql;
end;

//Preço a prazo calculado pela MARGEM informada na linha (somente deste produto)
//Inclusão: o preço a vista recebe o preço a prazo somente se não foi informado (produto novo sem preço a vista)
//Update: o preço a vista mantém o mesmo desconto que tinha sobre o preço a prazo
//         (se o PRECO_VISTA veio na planilha, fica exatamente o da planilha)
function cImportaProduto.SQLPrecoPelaMargem: string;
const
  PRAZO = 'cust_custo_real + (cust_custo_real * cust_margem1 / 100)';
var
  cod: string;
begin
  if colUpdateCount <= 0 then
  begin
    if IsNumeric(prodCod) then
      cod := QuotedStr(prodCod)
    else
      cod := 'gen_id(gen_prod_id,0)';
    Result := 'UPDATE prod_custos SET cust_preco_prazo = ' + PRAZO + ', ' +
              'cust_preco_vista = CASE WHEN cust_preco_vista > 0 THEN cust_preco_vista ELSE ' + PRAZO + ' END ' +
              'WHERE cust_prod_codi = ' + cod + ' AND cust_empr = ' + prodEmpr + ' AND cust_custo_real > 0;';
  end
  else if BuscaColuna(StringGrid1,'preco_vista') <> -1 then
    Result := 'UPDATE prod_custos SET cust_preco_prazo = ' + PRAZO + ' WHERE ' + condUpdateProdCust + ' AND cust_custo_real > 0;'
  else
    //Valores antigos no SET: o desconto é a proporção vista/prazo anterior
    Result := 'UPDATE prod_custos SET cust_preco_prazo = ' + PRAZO + ', ' +
              'cust_preco_vista = CASE WHEN cust_preco_prazo > 0 THEN (' + PRAZO + ') * cust_preco_vista / cust_preco_prazo ELSE ' + PRAZO + ' END ' +
              'WHERE ' + condUpdateProdCust + ' AND cust_custo_real > 0;';
end;

//CST ou CSOSN de ICMS de um único campo (ex.: CST_ESTA_CF, CSOSN_INTER_CF)
//Vazio grava o padrão (CST 90 / CSOSN 900), igual às colunas que aplicam a vários campos; no Update pode ser usada como chave
procedure cImportaProduto.TributoCampo(i: Integer; coluna, campo, padrao: string);
var
  temp: string;
begin
  if StringGrid1.Cells[i,k]='' then
    temp := padrao
  else
    temp := StringGrid1.Cells[i,k];
  colProdTrib := colProdTrib + ',' + campo;
  dadosProdTrib := dadosProdTrib + ',''' + temp + '''';

  //Testa se é Update
  if VerificaUpdate(coluna) = 1 then begin
    if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
    condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE ' + campo + ' = '+''''+temp+''')';
    if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
    condUpdateProdTrib := condUpdateProdTrib + campo + '='+''''+temp+'''';
    if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
    condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE ' + campo + ' = '+''''+temp+''')';
    if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
    condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE ' + campo + ' = '+''''+temp+''')';
    if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
    condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE ' + campo + ' = '+''''+temp+''')';
  end
  else begin
    if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
    dadosUpdateProdTrib := dadosUpdateProdTrib + campo + '=' + '''' + temp + '''';
  end;
end;

//Percentual (redução ou alíquota de ICMS) gravado em um ou mais campos: REDU e ALIQ_ICMS = os 3 estaduais;
//as colunas avulsas (ex.: REDU_ESTA_CF, ALIQ_ICMS_ESTA_PRODUTOR) = só o seu campo
//Vazio grava 0; aceita % e vírgula; no Update pode ser usada como chave (pelo primeiro campo)
procedure cImportaProduto.PercentualCampos(i: Integer; coluna: string; campos: array of string);
var
  temp: string;
  j: Integer;
begin
  if StringGrid1.Cells[i,k]='' then
    temp := '0'
  else begin
    temp := stringreplace(StringGrid1.Cells[i,k], '%', '',[rfReplaceAll, rfIgnoreCase]);
    temp := corrigeFloat(LimpaNumero(temp));
  end;
  for j := Low(campos) to High(campos) do
  begin
    colProdTrib := colProdTrib + ',' + campos[j];
    dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
  end;

  //Testa se é Update
  if VerificaUpdate(coluna) = 1 then begin
    if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
    condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE ' + campos[0] + ' = '+''''+temp+''')';
    if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
    condUpdateProdTrib := condUpdateProdTrib + campos[0] + '='+''''+temp+'''';
    if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
    condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE ' + campos[0] + ' = '+''''+temp+''')';
    if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
    condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE ' + campos[0] + ' = '+''''+temp+''')';
    if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
    condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE ' + campos[0] + ' = '+''''+temp+''')';
  end
  else begin
    for j := Low(campos) to High(campos) do
    begin
      if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
      dadosUpdateProdTrib := dadosUpdateProdTrib + campos[j] + '=' + '''' + temp + '''';
    end;
  end;
end;

//Valida os valores da linha antes de montar o SQL: números, códigos e tamanho dos textos
//Os erros são registrados em errosLinha e a importação para nesta linha para corrigir
procedure cImportaProduto.ValidaLinha;
const
  NUMEROS: array[0..29] of string = ('qtd','est','max','pesl','pesb','fator_conv','qtd_minima',
    'custo','custo_medio','ipi','pis','cofins','icms','frete','custo_real','preco_prazo','preco_vista',
    'margem','aliq_icms','aliq_icms_esta','aliq_icms_esta_cf','aliq_icms_esta_produtor','redu','redu_esta','redu_esta_cf','redu_esta_produtor','aliq_ipi','aliq_pis','aliq_cofins','pdiff');
  INTEIROS: array[0..22] of string = ('codi','empr','forn','tipo','csosn','csosn_esta','csosn_inter',
    'cst','cst_esta','cst_inter','cst_estadual','cst_interestadual','cst_esta_cf','cst_inter_cf','cst_esta_produtor',
    'cst_ipi','cst_pis','cst_cofins',
    'csosn_estadual','csosn_interestadual','csosn_esta_cf','csosn_inter_cf','csosn_esta_produtor');
  TEXTOS: array[0..14] of string = ('descr','descr2','refe','refe_original','localizacao','codi_barra',
    'codi_barra_com','unid','ncm','cest','grup','sub_grup','departamento','marca','colecao');
  TAMANHOS: array[0..14] of Integer = (120,255,30,255,30,30,30,12,10,8,30,30,30,50,30);
  ATIVOS: array[0..12] of string = ('ATIVO','ATIVAR','1','SIM','S','OK','INATIVO','INATIVAR','0','2','NAO','N','NÃO');
var
  c, j: Integer;
  nome, valor: string;
  bancoFDB: Boolean;
begin
  bancoFDB := UpperCase( ExtractFileExt(frmPrinc.DBPath.Text) ) = '.FDB';
  for c := 1 to StringGrid1.ColCount-1 do
  begin
    nome := LowerCase(StringGrid1.Cells[c,0]);
    valor := Trim(StringGrid1.Cells[c,k]);
    //Vazio não é validado (cada coluna usa o seu padrão)
    if valor = '' then Continue;

    //Números com decimais (aceita R$, % e 2.500,50 / 2500.50)
    if MatchStr(nome, NUMEROS) then
    begin
      valor := stringreplace(valor, 'R$', '',[rfReplaceAll, rfIgnoreCase]);
      valor := stringreplace(valor, '%', '',[rfReplaceAll, rfIgnoreCase]);
      if NumeroSQL(valor) = '' then
        RegistraErro(nome, StringGrid1.Cells[c,k], 'valor numérico inválido');
    end
    //Códigos (números inteiros)
    else if MatchStr(nome, INTEIROS) then
    begin
      if nome = 'codi' then valor := stringreplace(valor, '.', '',[rfReplaceAll]);
      if not IsNumeric(valor) then
        RegistraErro(nome, StringGrid1.Cells[c,k], 'código numérico inválido')
      //Banco FDB: valida se o cadastro existe
      else if bancoFDB and (nome = 'empr') and (querySelect('SELECT codi FROM dados_empre WHERE codi = ' + valor) = '') then
        RegistraErro(nome, StringGrid1.Cells[c,k], 'empresa não encontrada')
      else if bancoFDB and (nome = 'forn') and (querySelect('SELECT codi FROM clieforn WHERE codi = ' + valor) = '') then
        RegistraErro(nome, StringGrid1.Cells[c,k], 'fornecedor não encontrado')
      else if bancoFDB and (nome = 'tipo') and (querySelect('SELECT codi FROM prod_tipo WHERE codi = ' + valor) = '') then
        RegistraErro(nome, StringGrid1.Cells[c,k], 'tipo de produto não encontrado');
    end
    //Benefício fiscal (cBenef): campo de 10 caracteres
    else if (nome = 'cbenef') or ((Length(nome) = 6) and (Copy(nome,1,4) = 'cbf_') and MatchStr(UpperCase(Copy(nome,5,2)), UFS_CBENEF)) then
    begin
      if Length(valor) > 10 then
        RegistraErro(nome, StringGrid1.Cells[c,k], 'máximo de 10 caracteres');
    end
    //Ativo
    else if nome = 'ativo' then
    begin
      if not MatchStr(UpperCase(valor), ATIVOS) then
        RegistraErro(nome, StringGrid1.Cells[c,k], 'valor não reconhecido (use S ou N)');
    end
    //Textos: tamanho do campo
    else begin
      j := IndexStr(nome, TEXTOS);
      if j <> -1 then
      begin
        //NCM e CEST são gravados sem pontuação
        if (nome = 'ncm') or (nome = 'cest') then
        begin
          valor := stringreplace(valor, '.', '',[rfReplaceAll]);
          valor := stringreplace(valor, ',', '',[rfReplaceAll]);
          valor := stringreplace(valor, '''', '',[rfReplaceAll]);
        end;
        Corta(valor, TAMANHOS[j], nome);
      end;
    end;
  end;
end;

//Retorna o código de um cadastro auxiliar (grupo, subgrupo, departamento, marca, coleção)
//Descrição: busca o código e cadastra se não existir / Número: considera como código
//Banco FDB: retorna o código ('' se o código informado não existir)
//Arquivo TXT/SQL: cadastra no script somente se não existir e retorna a subconsulta do código
function cImportaProduto.CodigoCadastro(valor, tabela, campoDescr, generator, colsExtras, valoresExtras: string): string;
var
  fileTXT: TextFile;
  novoCodigo: string;
begin
  //Código do novo cadastro: generator ou próximo código (tabela sem generator, ex.: departamento)
  if generator <> '' then
    novoCodigo := 'gen_id(' + generator + ',1)'
  else
    novoCodigo := '(SELECT COALESCE(MAX(codi),0)+1 FROM ' + tabela + ')';

  //Arquivo TXT/SQL: não há banco para consultar, o código é resolvido na execução do script
  if (UpperCase( ExtractFileExt(frmPrinc.DBPath.Text) ) = '.TXT') or
     (UpperCase( ExtractFileExt(frmPrinc.DBPath.Text) ) = '.SQL') then
  begin
    if IsNumeric(valor) then
      Result := valor
    else begin
      AssignFile(fileTXT, frmPrinc.DBPath.Text);
      if not FileExists(frmPrinc.DBPath.Text) then ReWrite(fileTXT)
      else append(fileTXT);
      WriteLn(fileTXT, 'INSERT INTO ' + tabela + ' (CODI,' + campoDescr + colsExtras + ') SELECT ' + novoCodigo + ',''' + valor + '''' + valoresExtras +
                       ' FROM RDB$DATABASE WHERE NOT EXISTS (SELECT 1 FROM ' + tabela + ' WHERE ' + campoDescr + ' = ''' + valor + ''');');
      WriteLn(fileTXT, 'COMMIT WORK;');
      CloseFile(fileTXT);
      Result := '(SELECT FIRST 1 codi FROM ' + tabela + ' WHERE ' + campoDescr + ' = ''' + valor + ''')';
    end;
  end
  //Banco FDB
  else begin
    if IsNumeric(valor) then
      Result := querySelect('SELECT codi FROM ' + tabela + ' WHERE codi = ' + valor)
    else begin
      Result := querySelect('SELECT FIRST 1 codi FROM ' + tabela + ' WHERE ' + campoDescr + ' = ''' + valor + '''');
      //Não encontrou: cadastra e busca o código cadastrado
      if Result = '' then
      begin
        queryInsert('INSERT INTO ' + tabela + ' (CODI,' + campoDescr + colsExtras + ') SELECT ' + novoCodigo + ',''' + valor + '''' + valoresExtras + ' FROM RDB$DATABASE;');
        Result := querySelect('SELECT FIRST 1 codi FROM ' + tabela + ' WHERE ' + campoDescr + ' = ''' + valor + '''');
      end;
    end;
  end;
end;

procedure cImportaProduto.CarregaColunas;
var
  i, count: Integer;
  temp, temp2: string;
  but: Integer;
begin
  frmImportando.atualizaStatus('Produto '+IntToStr(k));

  //Erros de valores da linha (a importação para na linha para corrigir e continuar)
  errosLinha.Clear;
  precoPelaMargem := False;

  //Validar os valores da linha (se houver erro, para nesta linha)
  ValidaLinha;
  if errosLinha.Count > 0 then
    Exit;

  colProd := '';
  dadosProd := '';
  colProdTrib := '';
  dadosProdTrib := '';
  colProdAdic := '';
  dadosProdAdic := '';
  colProdCust := '';
  dadosProdCust := '';
  colMVA := '';
  dadosMVA := '';
  colItens := '';
  dadosItens := '';
  colProdForn := '';
  dadosProdForn := '';

  colRegistroProdTrib := '';
  colRegistroProdAdic := '';
  colRegistroProdCust := '';
  colRegistroMVA := '';
  dadosRegistroProdTrib := '';
  dadosRegistroProdAdic := '';
  dadosRegistroProdCust := '';
  dadosRegistroMVA := '';

  dadosUpdateProd := '';
  dadosUpdateProdTrib := '';
  dadosUpdateProdAdic := '';
  dadosUpdateProdCust := '';
  SetLength(qtdItens, 0);
  SetLength(tipoItens, 0);
  SetLength(sqlUpdateItens, 0);
  condUpdateProd := '';
  condUpdateProdTrib := '';
  condUpdateProdAdic := '';
  condUpdateProdCust := '';

  //Será a condição da PROD_ESTO
  condUpdateItens := '';

  prodCod := '';
  prodEmpr := '';

  //Carregar informações para importar
  //-------------------------------------------------------

  //Empresa é obrigatório, se não tiver preenche com 1
  //EMPR (EMPRESA)
  i:=BuscaColuna(StringGrid1,'empr');
  //Vazio assume a empresa 1
  if (i<>-1) and (Trim(StringGrid1.Cells[i,k])<>'') then
  begin
    prodEmpr := StringGrid1.Cells[i,k];
    colProd := colProd + 'empr';
    dadosProd := dadosProd + '''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    colProdTrib := colProdTrib + 'trib_prod_empr';
    dadosProdTrib := dadosProdTrib + '''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    colProdAdic := colProdAdic + 'adic_prod_empr';
    dadosProdAdic := dadosProdAdic + '''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    colProdCust := colProdCust + 'cust_prod_empr';
    dadosProdCust := dadosProdCust + '''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    colProdTrib := colProdTrib + ',trib_empr';
    dadosProdTrib := dadosProdTrib + ',''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    colProdAdic := colProdAdic + ',adic_empr';
    dadosProdAdic := dadosProdAdic + ',''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    colProdCust := colProdCust + ',cust_empr';
    dadosProdCust := dadosProdCust + ',''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    colMVA := colMVA + 'empr';
    dadosMVA := dadosMVA + '''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    colMVA := colMVA + ',mva_empr';
    dadosMVA := dadosMVA + ',''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    colProdForn := colProdForn + 'empr';
    dadosProdForn := dadosProdForn + '''' + prodEmpr + '''';
    colItens := colItens + 'empr';
    dadosItens := dadosItens + '''' + prodEmpr + '''';

    //Registros para outras empresas
    colRegistroProdTrib := colRegistroProdTrib + 'trib_prod_empr';
    dadosRegistroProdTrib := dadosRegistroProdTrib + '''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    colRegistroProdAdic := colRegistroProdAdic + 'adic_prod_empr';
    dadosRegistroProdAdic := dadosRegistroProdAdic + '''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    colRegistroProdCust := colRegistroProdCust + 'cust_prod_empr';
    dadosRegistroProdCust := dadosRegistroProdCust + '''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    colRegistroMVA := colRegistroMVA + 'empr';
    dadosRegistroMVA := dadosRegistroMVA + '''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
//            colRegistroMVA := colRegistroMVA + ',mva_empr';
//            dadosRegistroMVA := dadosRegistroMVA + ',''' + UpperCase(RemoveAcento(prodEmpr)) + '''';

    //No Update a empresa é sempre condição (mesmo sem marcar como Update),
    //para alterar somente os registros da empresa informada e não trocar a empresa dos registros
    if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
    condUpdateProd := condUpdateProd + 'empr=' + '''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
    condUpdateProdTrib := condUpdateProdTrib + 'trib_empr=' + '''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
    condUpdateProdAdic := condUpdateProdAdic + 'adic_empr=' + '''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
    condUpdateProdCust := condUpdateProdCust + 'cust_empr=' + '''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
    if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
    condUpdateItens := condUpdateItens + 'cod_empr=' + '''' + UpperCase(RemoveAcento(prodEmpr)) + '''';
  end
  else begin
    prodEmpr := '1';
    colProd := colProd + 'empr';
    dadosProd := dadosProd + '''' + '1' + '''';
    colProdTrib := colProdTrib + 'trib_prod_empr';
    dadosProdTrib := dadosProdTrib + '''' + '1' + '''';
    colProdAdic := colProdAdic + 'adic_prod_empr';
    dadosProdAdic := dadosProdAdic + '''' + '1' + '''';
    colProdCust := colProdCust + 'cust_prod_empr';
    dadosProdCust := dadosProdCust + '''' + '1' + '''';
    colProdTrib := colProdTrib + ',trib_empr';
    dadosProdTrib := dadosProdTrib + ',''' + '1' + '''';
    colProdAdic := colProdAdic + ',adic_empr';
    dadosProdAdic := dadosProdAdic + ',''' + '1' + '''';
    colProdCust := colProdCust + ',cust_empr';
    dadosProdCust := dadosProdCust + ',''' + '1' + '''';
    colMVA := colMVA + 'empr';
    dadosMVA := dadosMVA + '''' + '1' + '''';
    colMVA := colMVA + ',mva_empr';
    dadosMVA := dadosMVA + ',''' + '1' + '''';
    colProdForn := colProdForn + 'empr';
    dadosProdForn := dadosProdForn + '''' + '1' + '''';
    colItens := colItens + 'empr';
    dadosItens := dadosItens + '''' + '1' + '''';

    //Registros para outras empresas
    colRegistroProdTrib := colRegistroProdTrib + 'trib_prod_empr';
    dadosRegistroProdTrib := dadosRegistroProdTrib + '''' + '1' + '''';
    colRegistroProdAdic := colRegistroProdAdic + 'adic_prod_empr';
    dadosRegistroProdAdic := dadosRegistroProdAdic + '''' + '1' + '''';
    colRegistroProdCust := colRegistroProdCust + 'cust_prod_empr';
    dadosRegistroProdCust := dadosRegistroProdCust + '''' + '1' + '''';
    colRegistroMVA := colRegistroMVA + 'empr';
    dadosRegistroMVA := dadosRegistroMVA + '''' + '1' + '''';
//            colRegistroMVA := colRegistroMVA + ',mva_empr';
//            dadosRegistroMVA := dadosRegistroMVA + ',''' + '1' + '''';
  end;

  //Codigo é obrigatório, se não tiver preenche com o generator
  //CODI (CODIGO)
  i:=BuscaColuna(StringGrid1,'Codi');
  //Vazio assume o generator
  if (i<>-1) and (Trim(StringGrid1.Cells[i,k])<>'') then
  begin
    prodCod := stringreplace(StringGrid1.Cells[i,k], '.', '',[rfReplaceAll, rfIgnoreCase]);
    StringGrid1.Cells[i,k] := prodCod;
    colProd := colProd + ',codi';
    dadosProd := dadosProd + ',''' + prodCod + '''';
    colProd := colProd + ',cod_mestre';
    dadosProd := dadosProd + ',''' + prodCod + '''';
    colProdTrib := colProdTrib + ',trib_id';
    dadosProdTrib := dadosProdTrib + ',' + 'gen_id(gen_prod_tributos_id,1)';
    colProdTrib := colProdTrib + ',trib_prod_codi';
    dadosProdTrib := dadosProdTrib + ',''' + prodCod + '''';
    colProdAdic := colProdAdic + ',adic_id';
    dadosProdAdic := dadosProdAdic + ',' + 'gen_id(gen_prod_adicionais_id,1)';
    colProdAdic := colProdAdic + ',adic_prod_codi';
    dadosProdAdic := dadosProdAdic + ',''' + prodCod + '''';
    colProdCust := colProdCust + ',cust_id';
    dadosProdCust := dadosProdCust + ',' + 'gen_id(gen_prod_custos_id,1)';
    colProdCust := colProdCust + ',cust_prod_codi';
    dadosProdCust := dadosProdCust + ',''' + prodCod + '''';
    colMVA := colMVA + ',id';
    dadosMVA := dadosMVA + ',' + 'gen_id(gen_mva_id,1)';
    colMVA := colMVA + ',codi_prod';
    dadosMVA := dadosMVA + ',''' + prodCod + '''';
    colItens := colItens + ',codi';
    dadosItens := dadosItens + ',gen_id(gen_itens_id,1)';
    colItens := colItens + ',prodcod';
    dadosItens := dadosItens + ',''' + prodCod + '''';
    colProdForn := colProdForn + ',prod';
    dadosProdForn := dadosProdForn + ',''' + prodCod + '''';
    colProdForn := colProdForn + ',id';
    dadosProdForn := dadosProdForn + ',' + 'gen_id(gen_prod_forn_id,1)';

    //Registros para outras empresas
    colRegistroProdTrib := colRegistroProdTrib + ',trib_id';
    dadosRegistroProdTrib := dadosRegistroProdTrib + ',' + 'gen_id(gen_prod_tributos_id,1)';
    colRegistroProdTrib := colRegistroProdTrib + ',trib_prod_codi';
    dadosRegistroProdTrib := dadosRegistroProdTrib + ',''' + prodCod + '''';
    colRegistroProdAdic := colRegistroProdAdic + ',adic_id';
    dadosRegistroProdAdic := dadosRegistroProdAdic + ',' + 'gen_id(gen_prod_adicionais_id,1)';
    colRegistroProdAdic := colRegistroProdAdic + ',adic_prod_codi';
    dadosRegistroProdAdic := dadosRegistroProdAdic + ',''' + prodCod + '''';
    colRegistroProdCust := colRegistroProdCust + ',cust_id';
    dadosRegistroProdCust := dadosRegistroProdCust + ',' + 'gen_id(gen_prod_custos_id,1)';
    colRegistroProdCust := colRegistroProdCust + ',cust_prod_codi';
    dadosRegistroProdCust := dadosRegistroProdCust + ',''' + prodCod + '''';
    colRegistroMVA := colRegistroMVA + ',id';
    dadosRegistroMVA := dadosRegistroMVA + ',' + 'gen_id(gen_mva_id,1)';
    colRegistroMVA := colRegistroMVA + ',codi_prod';
    dadosRegistroMVA := dadosRegistroMVA + ',''' + prodCod + '''';

    //Testa se é Update
    if VerificaUpdate('codi') = 1 then begin
      if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
      condUpdateProd := condUpdateProd + 'codi=' + '''' + UpperCase(RemoveAcento(prodCod)) + '''';
      if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
      condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi=' + '''' + UpperCase(RemoveAcento(prodCod)) + '''';
      if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
      condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi=' + '''' + UpperCase(RemoveAcento(prodCod)) + '''';
      if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
      condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi=' + '''' + UpperCase(RemoveAcento(prodCod)) + '''';
      if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
      condUpdateItens := condUpdateItens + 'cod_prod=' + '''' + UpperCase(RemoveAcento(prodCod)) + '''';
    end;
    //No Update o CODI é usado somente como chave, nunca é alterado (igual aos clientes)
  end
  else begin
    colProd := colProd + ',codi';
    dadosProd := dadosProd + ',' + 'gen_id(gen_prod_id,1)';
    colProd := colProd + ',cod_mestre';
    dadosProd := dadosProd + ',' + 'gen_id(gen_prod_id,0)';
    colProdTrib := colProdTrib + ',trib_prod_codi';
    dadosProdTrib := dadosProdTrib + ',' + 'gen_id(gen_prod_id,0)';
    colProdTrib := colProdTrib + ',trib_id';
    dadosProdTrib := dadosProdTrib + ',' + 'gen_id(gen_prod_tributos_id,1)';
    colProdAdic := colProdAdic + ',adic_prod_codi';
    dadosProdAdic := dadosProdAdic + ',' + 'gen_id(gen_prod_id,0)';
    colProdAdic := colProdAdic + ',adic_id';
    dadosProdAdic := dadosProdAdic + ',' + 'gen_id(gen_prod_adicionais_id,1)';
    colProdCust := colProdCust + ',cust_prod_codi';
    dadosProdCust := dadosProdCust + ',' + 'gen_id(gen_prod_id,0)';
    colProdCust := colProdCust + ',cust_id';
    dadosProdCust := dadosProdCust + ',' + 'gen_id(gen_prod_custos_id,1)';
    colMVA := colMVA + ',codi_prod';
    dadosMVA := dadosMVA + ',' + 'gen_id(gen_prod_id,0)';
    colMVA := colMVA + ',id';
    dadosMVA := dadosMVA + ',' + 'gen_id(gen_mva_id,1)';
    colItens := colItens + ',codi';
    dadosItens := dadosItens + ',gen_id(gen_itens_id,1)';
    colItens := colItens + ',prodcod';
    dadosItens := dadosItens + ',' + 'gen_id(gen_prod_id,0)';
    colProdForn := colProdForn + ',prod';
    dadosProdForn := dadosProdForn + ',gen_id(gen_prod_id,0)';
    colProdForn := colProdForn + ',id';
    dadosProdForn := dadosProdForn + ',' + 'gen_id(gen_prod_forn_id,1)';

    //Registros para outras empresas
    colRegistroProdTrib := colRegistroProdTrib + ',trib_id';
    dadosRegistroProdTrib := dadosRegistroProdTrib + ',' + 'gen_id(gen_prod_tributos_id,1)';
    colRegistroProdTrib := colRegistroProdTrib + ',trib_prod_codi';
    dadosRegistroProdTrib := dadosRegistroProdTrib + ',' + 'gen_id(gen_prod_id,0)';
    colRegistroProdAdic := colRegistroProdAdic + ',adic_id';
    dadosRegistroProdAdic := dadosRegistroProdAdic + ',' + 'gen_id(gen_prod_adicionais_id,1)';
    colRegistroProdAdic := colRegistroProdAdic + ',adic_prod_codi';
    dadosRegistroProdAdic := dadosRegistroProdAdic + ',' + 'gen_id(gen_prod_id,0)';
    colRegistroProdCust := colRegistroProdCust + ',cust_id';
    dadosRegistroProdCust := dadosRegistroProdCust + ',' + 'gen_id(gen_prod_custos_id,1)';
    colRegistroProdCust := colRegistroProdCust + ',cust_prod_codi';
    dadosRegistroProdCust := dadosRegistroProdCust + ',' + 'gen_id(gen_prod_id,0)';
    colRegistroMVA := colRegistroMVA + ',id';
    dadosRegistroMVA := dadosRegistroMVA + ',' + 'gen_id(gen_mva_id,1)';
    colRegistroMVA := colRegistroMVA + ',codi_prod';
    dadosRegistroMVA := dadosRegistroMVA + ',' + 'gen_id(gen_prod_id,0)';

    prodCod := frmPrinc.getProdCodUpdate(k);
    //Sem CODI: o aviso só aparece se a planilha não tiver nenhuma outra coluna de identificação
    if (prodCod = '') and (butContinue = 0) and
       (BuscaColuna(StringGrid1,'refe') = -1) and (BuscaColuna(StringGrid1,'refe_original') = -1) and
       (BuscaColuna(StringGrid1,'codi_barra') = -1) and (BuscaColuna(StringGrid1,'codi_barra_com') = -1) then begin
      but := Mensagem('Recomenda-se utilizar ao menos uma das seguintes colunas: CODI, REFE, REFE_ORIGINAL, CODI_BARRA, CODI_BARRA_COM',mtCustom,[mbYes, mbNo],['Continuar','Parar'],'Precisa mais informações');
      if (but = 6) then begin
        butContinue := 1;
      end
      else if (but = 7) then begin
        status := 0;
        Exit;
      end;
    end;
  end;

  //Grupo, subgrupo, departamento, marca e tipo são obrigatórios, se não tiver colocar padroes
  //GRUP
  ///-----------------------------------------------------------------}
  i:=BuscaColuna(StringGrid1,'grup');
  //Vazio é ignorado (usa o padrão na inclusão)
  if (i<>-1) and (Trim(StringGrid1.Cells[i,k])<>'') then
  begin
    temp := AnsiUpperCase(StringGrid1.Cells[i,k]); //Maiúsculas com acento (padrão do ERP)
    temp := stringreplace(temp, '''', ' ',[rfReplaceAll, rfIgnoreCase]);
    temp := (Copy(temp,1,30));
    //Código: pela descrição (cadastra se não existir) ou valida o código informado
    temp2 := CodigoCadastro(temp, 'grup_prod', 'descr', 'gen_grup_prod_id', ',EMPR', ',1');
    if temp2 = '' then
    begin
      RegistraErro('grup', StringGrid1.Cells[i,k], 'código de grupo não encontrado');
      temp2 := 'NULL';
    end;
    colProd := colProd + ',grup';
    dadosProd := dadosProd + ',' + temp2;
    //Testa se é Update
    if VerificaUpdate('grup') = 1 then begin
      if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
      condUpdateProd := condUpdateProd + 'grup=' + temp2;
      if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
      condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE grup = ' + temp2 + ')';
      if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
      condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE grup = ' + temp2 + ')';
      if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
      condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE grup = ' + temp2 + ')';
      if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
      condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE grup = ' + temp2 + ')';
    end
    else begin
      if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
      dadosUpdateProd := dadosUpdateProd + 'grup=' + temp2;
    end;
  end
  else begin
    colProd := colProd + ',grup';
    dadosProd := dadosProd + ',''' + '1' + '''';
  end;
  //SUB_GRUP
  i:=BuscaColuna(StringGrid1,'sub_grup');
  //Vazio é ignorado (usa o padrão na inclusão)
  if (i<>-1) and (Trim(StringGrid1.Cells[i,k])<>'') then
  begin
    temp := AnsiUpperCase(StringGrid1.Cells[i,k]); //Maiúsculas com acento (padrão do ERP)
    temp := stringreplace(temp, '''', ' ',[rfReplaceAll, rfIgnoreCase]);
    temp := (Copy(temp,1,30));
    //Código: pela descrição (cadastra se não existir) ou valida o código informado
    temp2 := CodigoCadastro(temp, 'sub_grup_prod', 'descr', 'gen_sub_grup_prod_id', ',EMPR', ',1');
    if temp2 = '' then
    begin
      RegistraErro('sub_grup', StringGrid1.Cells[i,k], 'código de subgrupo não encontrado');
      temp2 := 'NULL';
    end;
    colProd := colProd + ',sub_grup';
    dadosProd := dadosProd + ',' + temp2;
    //Testa se é Update
    if VerificaUpdate('sub_grup') = 1 then begin
      if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
      condUpdateProd := condUpdateProd + 'sub_grup=' + temp2;
      if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
      condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE sub_grup = ' + temp2 + ')';
      if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
      condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE sub_grup = ' + temp2 + ')';
      if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
      condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE sub_grup = ' + temp2 + ')';
      if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
      condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE sub_grup = ' + temp2 + ')';
    end
    else begin
      if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
      dadosUpdateProd := dadosUpdateProd + 'sub_grup=' + temp2;
    end;
  end
  else begin
    colProd := colProd + ',sub_grup';
    dadosProd := dadosProd + ',''' + '1' + '''';
  end;
  //DEPARTAMENTO
  i:=BuscaColuna(StringGrid1,'departamento');
  //Vazio é ignorado (usa o padrão na inclusão)
  if (i<>-1) and (Trim(StringGrid1.Cells[i,k])<>'') then
  begin
    temp := AnsiUpperCase(StringGrid1.Cells[i,k]); //Maiúsculas com acento (padrão do ERP)
    temp := stringreplace(temp, '''', ' ',[rfReplaceAll, rfIgnoreCase]);
    temp := (Copy(temp,1,30));
    //Código: pela descrição (cadastra se não existir) ou valida o código informado
    temp2 := CodigoCadastro(temp, 'departamento', 'descr', '', '', '');
    if temp2 = '' then
    begin
      RegistraErro('departamento', StringGrid1.Cells[i,k], 'código de departamento não encontrado');
      temp2 := 'NULL';
    end;
    colProd := colProd + ',codi_departamento';
    dadosProd := dadosProd + ',' + temp2;
    //Testa se é Update
    if VerificaUpdate('departamento') = 1 then begin
      if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
      condUpdateProd := condUpdateProd + 'codi_departamento=' + temp2;
      if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
      condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE codi_departamento = ' + temp2 + ')';
      if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
      condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE codi_departamento = ' + temp2 + ')';
      if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
      condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE codi_departamento = ' + temp2 + ')';
      if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
      condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE codi_departamento = ' + temp2 + ')';
    end
    else begin
      if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
      dadosUpdateProd := dadosUpdateProd + 'codi_departamento=' + temp2;
    end;
  end
  else begin
    colProd := colProd + ',codi_departamento';
    dadosProd := dadosProd + ',''' + '0' + '''';
  end;
  //MARCA
  i:=BuscaColuna(StringGrid1,'marca');
  //Vazio é ignorado (usa o padrão na inclusão)
  if (i<>-1) and (Trim(StringGrid1.Cells[i,k])<>'') then
  begin
    temp := AnsiUpperCase(StringGrid1.Cells[i,k]); //Maiúsculas com acento (padrão do ERP)
    temp := stringreplace(temp, '''', ' ',[rfReplaceAll, rfIgnoreCase]);
    temp := (Copy(temp,1,50));
    //Código: pela descrição (cadastra se não existir) ou valida o código informado
    temp2 := CodigoCadastro(temp, 'marca', 'descr', 'gen_marca_id', '', '');
    if temp2 = '' then
    begin
      RegistraErro('marca', StringGrid1.Cells[i,k], 'código de marca não encontrado');
      temp2 := 'NULL';
    end;
    colProd := colProd + ',marca';
    dadosProd := dadosProd + ',' + temp2;
    //Testa se é Update
    if VerificaUpdate('marca') = 1 then begin
      if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
      condUpdateProd := condUpdateProd + 'marca=' + temp2;
      if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
      condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE marca = ' + temp2 + ')';
      if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
      condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE marca = ' + temp2 + ')';
      if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
      condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE marca = ' + temp2 + ')';
      if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
      condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE marca = ' + temp2 + ')';
    end
    else begin
      if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
      dadosUpdateProd := dadosUpdateProd + 'marca=' + temp2;
    end;
  end;
  //TIPO
  i:=BuscaColuna(StringGrid1,'tipo');
  if (i<>-1) then
  begin
    colProd := colProd + ',codi_tipo';
    if StringGrid1.Cells[i,k] <> '' then begin
      dadosProd := dadosProd + ',''' + UpperCase(RemoveAcento(StringGrid1.Cells[i,k])) + '''';
      //Testa se é Update
      if VerificaUpdate('tipo') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi_tipo='+''''+UpperCase(RemoveAcento(StringGrid1.Cells[i,k]))+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE codi_tipo = '+''''+UpperCase(RemoveAcento(StringGrid1.Cells[i,k]))+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE codi_tipo = '+''''+UpperCase(RemoveAcento(StringGrid1.Cells[i,k]))+''')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE codi_tipo = '+''''+UpperCase(RemoveAcento(StringGrid1.Cells[i,k]))+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE codi_tipo = '+''''+UpperCase(RemoveAcento(StringGrid1.Cells[i,k]))+''')';
      end
      else begin
        if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
        dadosUpdateProd := dadosUpdateProd + 'codi_tipo=' + '''' + UpperCase(RemoveAcento(StringGrid1.Cells[i,k])) + '''';
      end;
    end else begin
      dadosProd := dadosProd + ',''' + '0' + '''';
    end;
  end
  else begin
    colProd := colProd + ',codi_tipo';
    dadosProd := dadosProd + ',''' + '0' + '''';
  end;

  //PS (Produto ou serviço) Padrão deixar 'P' pois sempre importamos produtos
  colProd := colProd + ',ps';
  dadosProd := dadosProd + ',''' + 'P' + '''';

  //Quantidade é obrigatório, se não tiver põe 0
  //QTD
  i:=BuscaColuna(StringGrid1,'qtd');
  if (i<>-1) then
  begin
    if StringGrid1.Cells[i,k]='' then
    begin
      temp := '0';
    end
    else begin
      temp := StringGrid1.Cells[i,k];
    end;
    temp := corrigeFloat(LimpaNumero(temp));
    //Movimentação de estoque .6 (QTD e QTD_MAX)
    AdicionaItem(temp, '6');
    //Testa se é Update
    if VerificaUpdate('qtd') = 1 then begin
      if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
      condUpdateProd := condUpdateProd + 'codi in (SELECT cod_prod FROM prod_esto WHERE qtd = '+temp+')';
      if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
      condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT cod_prod FROM prod_esto WHERE qtd = '+temp+')';
      if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
      condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT cod_prod FROM prod_esto WHERE qtd = '+temp+')';
      if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
      condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT cod_prod FROM prod_esto WHERE qtd = '+temp+')';
      if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
      condUpdateItens := condUpdateItens + 'cod_prod in (SELECT cod_prod FROM prod_esto WHERE qtd = '+temp+')';
    end
    else begin
      {
       Comando para inserir na ITENS quando a diferenca de estoque for diferente de 0
      }
      //Comando Insert na itens - Ainda nao tem condição no WHERE, pois irá usar condUpdateItens concatenado
      //NUME: PROD_AJUS já foi criada no inicio da importação
      //QTD no Update: igual ao ajuste do ERP, calcula fiscal (QTD .5/.2) e físico (QTD_MAX .4/.1) separados
      AdicionaItemUpdate('INSERT INTO ITENS (CODI,PRODCOD,NUME,TIPO,EPV,QTD,EMPR) '+
          '    SELECT '+
          '        gen_id(gen_itens_id,1) CODI, '+
          '        pe.cod_prod PRODCOD, '+
          '        gen_id(gen_prod_ajus_id,0) NUME, '+
          '        CASE '+
          '            WHEN ('+temp+'-pe.qtd) > 0 THEN 5 '+
          '            WHEN ('+temp+'-pe.qtd) < 0 THEN 2 '+
          '        END TIPO, '+
          '        ''A'' EPV, '+
          '        ABS('+temp+'-pe.qtd) QTD, '+
          '        pe.cod_empr EMPR '+
          '    FROM prod_esto pe '+
          '    WHERE ('+temp+'-pe.qtd) <> 0 ');
      AdicionaItemUpdate('INSERT INTO ITENS (CODI,PRODCOD,NUME,TIPO,EPV,QTD,EMPR) '+
          '    SELECT '+
          '        gen_id(gen_itens_id,1) CODI, '+
          '        pe.cod_prod PRODCOD, '+
          '        gen_id(gen_prod_ajus_id,0) NUME, '+
          '        CASE '+
          '            WHEN ('+temp+'-pe.qtd_max) > 0 THEN 4 '+
          '            WHEN ('+temp+'-pe.qtd_max) < 0 THEN 1 '+
          '        END TIPO, '+
          '        ''A'' EPV, '+
          '        ABS('+temp+'-pe.qtd_max) QTD, '+
          '        pe.cod_empr EMPR '+
          '    FROM prod_esto pe '+
          '    WHERE ('+temp+'-pe.qtd_max) <> 0 ');
    end;
  end;

  //EST
  i:=BuscaColuna(StringGrid1,'est');
  if (i<>-1) then
  begin
    if StringGrid1.Cells[i,k]='' then
    begin
      temp := '0';
    end
    else begin
      temp := StringGrid1.Cells[i,k];
    end;
    temp := corrigeFloat(LimpaNumero(temp));
    //Movimentação de estoque .5 (somente QTD)
    AdicionaItem(temp, '5');
    //Testa se é Update
    if VerificaUpdate('est') = 1 then begin
      if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
      condUpdateProd := condUpdateProd + 'codi in (SELECT cod_prod FROM prod_esto WHERE qtd = '+temp+')';
      if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
      condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT cod_prod FROM prod_esto WHERE qtd = '+temp+')';
      if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
      condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT cod_prod FROM prod_esto WHERE qtd = '+temp+')';
      if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
      condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT cod_prod FROM prod_esto WHERE qtd = '+temp+')';
      if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
      condUpdateItens := condUpdateItens + 'cod_prod in (SELECT cod_prod FROM prod_esto WHERE qtd = '+temp+')';
    end
    else begin
      {
       Comando para inserir na ITENS quando a diferenca de estoque for diferente de 0
      }
      //Comando Insert na itens - Ainda nao tem condição no WHERE, pois irá usar condUpdateItens concatenado
      //NUME: PROD_AJUS já foi criada no inicio da importação
      AdicionaItemUpdate('INSERT INTO ITENS (CODI,PRODCOD,NUME,TIPO,EPV,QTD,EMPR) '+
          '    SELECT '+
          '        gen_id(gen_itens_id,1) CODI, '+
          '        pe.cod_prod PRODCOD, '+
          '        gen_id(gen_prod_ajus_id,0) NUME, '+
          '        CASE '+
          '            WHEN ('+temp+'-pe.qtd) > 0 THEN 5 '+
          '            WHEN ('+temp+'-pe.qtd) < 0 THEN 2 '+
          '        END TIPO, '+
          '        ''A'' EPV, '+
          '        ABS('+temp+'-pe.qtd) QTD, '+
          '        pe.cod_empr EMPR '+
          '    FROM prod_esto pe '+
          '    WHERE ('+temp+'-pe.qtd) <> 0 ');
    end;
  end;

  //MAX
  i:=BuscaColuna(StringGrid1,'max');
  if (i<>-1) then
  begin
    if StringGrid1.Cells[i,k]='' then
    begin
      temp := '0';
    end
    else begin
      temp := StringGrid1.Cells[i,k];
    end;
    temp := corrigeFloat(LimpaNumero(temp));
    //Movimentação de estoque .4 (somente QTD_MAX)
    AdicionaItem(temp, '4');
    //Testa se é Update
    if VerificaUpdate('max') = 1 then begin
      if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
      condUpdateProd := condUpdateProd + 'codi in (SELECT cod_prod FROM prod_esto WHERE qtd_max = '+temp+')';
      if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
      condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT cod_prod FROM prod_esto WHERE qtd_max = '+temp+')';
      if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
      condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT cod_prod FROM prod_esto WHERE qtd_max = '+temp+')';
      if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
      condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT cod_prod FROM prod_esto WHERE qtd_max = '+temp+')';
      if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
      condUpdateItens := condUpdateItens + 'cod_prod in (SELECT cod_prod FROM prod_esto WHERE qtd_max = '+temp+')';
    end
    else begin
      {
       Comando para inserir na ITENS quando a diferenca de estoque for diferente de 0
      }
      //Comando Insert na itens - Ainda nao tem condição no WHERE, pois irá usar condUpdateItens concatenado
      //NUME: PROD_AJUS já foi criada no inicio da importação
      AdicionaItemUpdate('INSERT INTO ITENS (CODI,PRODCOD,NUME,TIPO,EPV,QTD,EMPR) '+
          '    SELECT '+
          '        gen_id(gen_itens_id,1) CODI, '+
          '        pe.cod_prod PRODCOD, '+
          '        gen_id(gen_prod_ajus_id,0) NUME, '+
          '        CASE '+
          '            WHEN ('+temp+'-pe.qtd_max) > 0 THEN 4 '+
          '            WHEN ('+temp+'-pe.qtd_max) < 0 THEN 1 '+
          '        END TIPO, '+
          '        ''A'' EPV, '+
          '        ABS('+temp+'-pe.qtd_max) QTD, '+
          '        pe.cod_empr EMPR '+
          '    FROM prod_esto pe '+
          '    WHERE ('+temp+'-pe.qtd_max) <> 0 ');
    end;
  end;

  //Se não tiver informação de estoque, coloca padrões
  if (BuscaColuna(StringGrid1,'qtd')=-1) and (BuscaColuna(StringGrid1,'est')=-1) and (BuscaColuna(StringGrid1,'max')=-1) then begin
    AdicionaItem('0', '6');
  end;
  //Campos adicionais para a itens (qtd e tipo são adicionados por movimentação no Gravar)
  colItens := colItens + ',epv';
  dadosItens := dadosItens + ',''' + 'A' + '''';
  //NUME: código da PROD_AJUS criada no inicio da importação
  colItens := colItens + ',nume';
  dadosItens := dadosItens + ',' + 'gen_id(gen_prod_ajus_id,0)';

  //Fornecedor é obrigatório, se não tiver põe 1
  //FORN
  i:=BuscaColuna(StringGrid1,'forn');
  //Vazio assume o fornecedor 1
  if (i<>-1) and (Trim(StringGrid1.Cells[i,k])<>'') then
  begin
    colProdForn := colProdForn + ',forn';
    dadosProdForn := dadosProdForn + ',''' + StringGrid1.Cells[i,k] + '''';
    //Testa se é Update (FORN como chave: produtos deste fornecedor)
    if VerificaUpdate('forn') = 1 then begin
      if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
      condUpdateProd := condUpdateProd + 'codi in (SELECT prod FROM prod_forn WHERE forn = ' + Trim(StringGrid1.Cells[i,k]) + ')';
      if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
      condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT prod FROM prod_forn WHERE forn = ' + Trim(StringGrid1.Cells[i,k]) + ')';
      if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
      condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT prod FROM prod_forn WHERE forn = ' + Trim(StringGrid1.Cells[i,k]) + ')';
      if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
      condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT prod FROM prod_forn WHERE forn = ' + Trim(StringGrid1.Cells[i,k]) + ')';
      if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
      condUpdateItens := condUpdateItens + 'cod_prod in (SELECT prod FROM prod_forn WHERE forn = ' + Trim(StringGrid1.Cells[i,k]) + ')';
    end;
  end
  else begin
    colProdForn := colProdForn + ',forn';
    dadosProdForn := dadosProdForn + ',''' + '1' + '''';
  end;



  for i := 0 to StringGrid1.ColCount-1 do
  begin
    //COLEÇÃO
    ///-----------------------------------------------------------------}
    if (LowerCase(StringGrid1.Cells[i,0])='colecao') then
    begin
      //Vazio é ignorado
      if Trim(StringGrid1.Cells[i,k]) <> '' then
      begin
        temp := AnsiUpperCase(StringGrid1.Cells[i,k]); //Maiúsculas com acento (padrão do ERP)
        temp := stringreplace(temp, '''', ' ',[rfReplaceAll, rfIgnoreCase]);
        temp := (Copy(temp,1,30));
        //Código: pela descrição (cadastra se não existir) ou valida o código informado
        temp2 := CodigoCadastro(temp, 'prod_colecao', 'descri', 'gen_prod_colecao_id', '', '');
        if temp2 = '' then
        begin
          RegistraErro('colecao', StringGrid1.Cells[i,k], 'código de coleção não encontrado');
          temp2 := 'NULL';
        end;
        colProd := colProd + ',codi_colecao';
        dadosProd := dadosProd + ',' + temp2;
        //Testa se é Update
        if VerificaUpdate('colecao') = 1 then begin
          if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
          condUpdateProd := condUpdateProd + 'codi_colecao=' + temp2;
          if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
          condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE codi_colecao = ' + temp2 + ')';
          if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
          condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE codi_colecao = ' + temp2 + ')';
          if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
          condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE codi_colecao = ' + temp2 + ')';
          if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
          condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE codi_colecao = ' + temp2 + ')';
        end
        else begin
          if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
          dadosUpdateProd := dadosUpdateProd + 'codi_colecao=' + temp2;
        end;
      end;
    end
    //DESCR
    else if (LowerCase(StringGrid1.Cells[i,0])='descr') then
    begin
      colProd := colProd + ',descr';
      temp := AnsiUpperCase(StringGrid1.Cells[i,k]); //Maiúsculas com acento (padrão do ERP)
      temp := TextoSQL(temp,120); //Apóstrofo e tamanho do campo
      dadosProd := dadosProd + ',''' + temp + '''';
      //Testa se é Update
      if VerificaUpdate('descr') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'descr='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE descr = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE descr = '+''''+temp+''')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE descr = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE descr = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
        dadosUpdateProd := dadosUpdateProd + 'descr=' + '''' + temp + '''';
      end;
    end
    //DESCR2 (DESCRIÇÃO COMPLEMENTAR)
    else if (LowerCase(StringGrid1.Cells[i,0])='descr2') then
    begin
      colProd := colProd + ',descr2';
      temp := AnsiUpperCase(StringGrid1.Cells[i,k]); //Maiúsculas com acento (padrão do ERP)
      temp := TextoSQL(temp,255); //Apóstrofo e tamanho do campo
      dadosProd := dadosProd + ',''' + temp + '''';
      //Testa se é Update
      if VerificaUpdate('descr2') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'descr2='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE descr2 = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE descr2 = '+''''+temp+''')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE descr2 = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE descr2 = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
        dadosUpdateProd := dadosUpdateProd + 'descr2=' + '''' + temp + '''';
      end;
    end
    //REFE (Referencia)
    else if (LowerCase(StringGrid1.Cells[i,0])='refe') then
    begin
      temp := UpperCase(RemoveAcento(StringGrid1.Cells[i,k]));
      temp := stringreplace(temp, ',', '.',[rfReplaceAll, rfIgnoreCase]);
      temp := TextoSQL(temp,MaxInt); //Apóstrofo para o SQL
      colProd := colProd + ',refe';
      dadosProd := dadosProd + ',''' + temp + '''';

      //Testa se é Update
      if VerificaUpdate('refe') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'refe='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE refe = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE refe = '+''''+temp+''')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE refe = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE refe = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
        dadosUpdateProd := dadosUpdateProd + 'refe=' + '''' + temp + '''';
      end;
    end
    //REFE_ORIGINAL (Referencia Original)
    else if (LowerCase(StringGrid1.Cells[i,0])='refe_original') then
    begin
      temp := UpperCase(RemoveAcento(StringGrid1.Cells[i,k]));
      temp := stringreplace(temp, ',', '.',[rfReplaceAll, rfIgnoreCase]);
      temp := TextoSQL(temp,MaxInt); //Apóstrofo para o SQL
      colProd := colProd + ',refe_original';
      dadosProd := dadosProd + ',''' + temp + '''';

      //Testa se é Update
      if VerificaUpdate('refe_original') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'refe_original='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE refe_original = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE refe_original = '+''''+temp+''')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE refe_original = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE refe_original = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
        dadosUpdateProd := dadosUpdateProd + 'refe_original=' + '''' + temp + '''';
      end;
    end
    //LOCALIZACAO (Localização)
    else if (LowerCase(StringGrid1.Cells[i,0])='localizacao') then
    begin
      temp := AnsiUpperCase(StringGrid1.Cells[i,k]); //Maiúsculas com acento (padrão do ERP)
      temp := stringreplace(temp, ',', '.',[rfReplaceAll, rfIgnoreCase]);
      temp := TextoSQL(temp,MaxInt); //Apóstrofo para o SQL
      colProdAdic := colProdAdic + ',adic_localizacao';
      dadosProdAdic := dadosProdAdic + ',''' + temp + '''';
      //Testa se é Update
      if VerificaUpdate('localizacao') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT adic_prod_codi FROM prod_adicionais WHERE adic_localizacao = '+''''+temp+''')';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT adic_prod_codi FROM prod_adicionais WHERE adic_localizacao = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT adic_prod_codi FROM prod_adicionais WHERE adic_localizacao = '+''''+temp+''')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT adic_prod_codi FROM prod_adicionais WHERE adic_localizacao = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT adic_prod_codi FROM prod_adicionais WHERE adic_localizacao = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdAdic <> '' then dadosUpdateProdAdic := dadosUpdateProdAdic + ', ';
        dadosUpdateProdAdic := dadosUpdateProdAdic + 'adic_localizacao=' + '''' + temp + '''';
      end;
    end
    //CODI_BARRA (Codigo de barras unitario)
    else if (LowerCase(StringGrid1.Cells[i,0])='codi_barra') then
    begin
      temp := UpperCase(RemoveAcento(StringGrid1.Cells[i,k]));
      temp := stringreplace(temp, ',', ' ',[rfReplaceAll, rfIgnoreCase]);
      temp := TextoSQL(temp,MaxInt); //Apóstrofo para o SQL
      colProd := colProd + ',codi_barra';
      dadosProd := dadosProd + ',''' + temp + '''';

      //Testa se é Update
      if VerificaUpdate('codi_barra') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi_barra='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE codi_barra = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE codi_barra = '+''''+temp+''')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE codi_barra = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE codi_barra = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
        dadosUpdateProd := dadosUpdateProd + 'codi_barra=' + '''' + temp + '''';
      end;
    end
    //CODI_BARRA_COM (Codigo de barras embalagem)
    else if (LowerCase(StringGrid1.Cells[i,0])='codi_barra_com') then
    begin
      temp := UpperCase(RemoveAcento(StringGrid1.Cells[i,k]));
      temp := stringreplace(temp, ',', ' ',[rfReplaceAll, rfIgnoreCase]);
      temp := TextoSQL(temp,MaxInt); //Apóstrofo para o SQL
      colProd := colProd + ',codi_barra_com';
      dadosProd := dadosProd + ',''' + temp + '''';

      //Testa se é Update
      if VerificaUpdate('codi_barra_com') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi_barra_com='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE codi_barra_com = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE codi_barra_com = '+''''+temp+''')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE codi_barra_com = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE codi_barra_com = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
        dadosUpdateProd := dadosUpdateProd + 'codi_barra_com=' + '''' + temp + '''';
      end;
    end
    //OBS (Observação)
    else if (LowerCase(StringGrid1.Cells[i,0])='obs') then
    begin
      colProd := colProd + ',obs';
      temp := StringGrid1.Cells[i,k];
      temp := TextoSQL(temp,MaxInt); //Apóstrofo para o SQL
      dadosProd := dadosProd + ',''' + temp + '''';
      //Testa se é Update
      if VerificaUpdate('obs') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'obs='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE obs = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE obs = '+''''+temp+''')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE obs = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE obs = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
        dadosUpdateProd := dadosUpdateProd + 'obs=' + '''' + temp + '''';
      end;
    end
    //NCM
    else if (LowerCase(StringGrid1.Cells[i,0])='ncm') then
    begin
      colProd := colProd + ',ncm';
      temp := stringreplace(StringGrid1.Cells[i,k], '''', '',[rfReplaceAll, rfIgnoreCase]);
      temp := stringreplace(temp, ',', '',[rfReplaceAll, rfIgnoreCase]);
      temp := stringreplace(temp, '.', '',[rfReplaceAll, rfIgnoreCase]);
      temp := (Copy(temp,1,10));
      dadosProd := dadosProd + ',''' + UpperCase(RemoveAcento(temp)) + '''';
      //Testa se é Update
      if VerificaUpdate('ncm') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'ncm='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE ncm = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE ncm = '+''''+temp+''')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE ncm = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE ncm = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
        dadosUpdateProd := dadosUpdateProd + 'ncm=' + '''' + temp + '''';
      end;
    end
    //CEST
    else if (LowerCase(StringGrid1.Cells[i,0])='cest') then
    begin
      colProd := colProd + ',cest';
      temp := stringreplace(StringGrid1.Cells[i,k], '''', '',[rfReplaceAll, rfIgnoreCase]);
      temp := stringreplace(temp, ',', '',[rfReplaceAll, rfIgnoreCase]);
      temp := stringreplace(temp, '.', '',[rfReplaceAll, rfIgnoreCase]);
      temp := (Copy(temp,1,8));
      dadosProd := dadosProd + ',''' + UpperCase(RemoveAcento(temp)) + '''';
      //Testa se é Update
      if VerificaUpdate('cest') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'cest='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE cest = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE cest = '+''''+temp+''')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE cest = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE cest = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
        dadosUpdateProd := dadosUpdateProd + 'cest=' + '''' + temp + '''';
      end;
    end
    //UNID (Unidade de medida)
    else if (LowerCase(StringGrid1.Cells[i,0])='unid') then
    begin
      temp := UpperCase(RemoveAcento(StringGrid1.Cells[i,k]));
      temp := stringreplace(temp, '''', ' ',[rfReplaceAll, rfIgnoreCase]);
      temp := (Copy(temp,1,12));
      colProd := colProd + ',unid';
      dadosProd := dadosProd + ',''' + temp + '''';
      //Testa se é Update
      if VerificaUpdate('unid') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'unid='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE unid = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE unid = '+''''+temp+''')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE unid = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE unid = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
        dadosUpdateProd := dadosUpdateProd + 'unid=' + '''' + temp + '''';
      end;
    end
    //PESL (Peso Líquido)
    else if (LowerCase(StringGrid1.Cells[i,0])='pesl') then
    begin
      colProd := colProd + ',pesl';
      if StringGrid1.Cells[i,k]='' then
      begin
        temp := '0';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      temp := corrigeFloat(LimpaNumero(temp));
      dadosProd := dadosProd + ',' + temp;
      //Testa se é Update
      if VerificaUpdate('pesl') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'pesl='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE pesl = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE pesl = '+''''+temp+''')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE pesl = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE pesl = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
        dadosUpdateProd := dadosUpdateProd + 'pesl=' + '''' + temp + '''';
      end;
    end
    //PESB (Peso Bruto)
    else if (LowerCase(StringGrid1.Cells[i,0])='pesb') then
    begin
      colProd := colProd + ',pesb';
      if StringGrid1.Cells[i,k]='' then
      begin
        temp := '0';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      temp := corrigeFloat(LimpaNumero(temp));
      dadosProd := dadosProd + ',' + temp;
      //Testa se é Update
      if VerificaUpdate('pesb') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'pesb='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE pesb = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE pesb = '+''''+temp+''')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE pesb = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE pesb = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
        dadosUpdateProd := dadosUpdateProd + 'pesb=' + '''' + temp + '''';
      end;
    end
    //FATOR_CONV (Fator de Conversão)
    else if (LowerCase(StringGrid1.Cells[i,0])='fator_conv') then
    begin
      colProd := colProd + ',fator_conv';
      if StringGrid1.Cells[i,k]='' then
      begin
        temp := '0';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      temp := corrigeFloat(LimpaNumero(temp));
      dadosProd := dadosProd + ',' + temp;
      //Testa se é Update
      if VerificaUpdate('fator_conv') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'fator_conv=' + temp;
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE fator_conv = ' + temp + ')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE fator_conv = ' + temp + ')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE fator_conv = ' + temp + ')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE fator_conv = ' + temp + ')';
      end
      else begin
        if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
        dadosUpdateProd := dadosUpdateProd + 'fator_conv=' + temp;
      end;
    end
    //QTD_MINIMA (Quantidade Mínima)
    else if (LowerCase(StringGrid1.Cells[i,0])='qtd_minima') then
    begin
      colProdAdic := colProdAdic + ',adic_qtd_minima';
      if StringGrid1.Cells[i,k]='' then
      begin
        temp := '0';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      temp := corrigeFloat(LimpaNumero(temp));
      dadosProdAdic := dadosProdAdic + ',' + temp;
      //Testa se é Update
      if VerificaUpdate('qtd_minima') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT adic_prod_codi FROM prod_adicionais WHERE adic_qtd_minima = ' + temp + ')';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT adic_prod_codi FROM prod_adicionais WHERE adic_qtd_minima = ' + temp + ')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT adic_prod_codi FROM prod_adicionais WHERE adic_qtd_minima = ' + temp + ')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT adic_prod_codi FROM prod_adicionais WHERE adic_qtd_minima = ' + temp + ')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT adic_prod_codi FROM prod_adicionais WHERE adic_qtd_minima = ' + temp + ')';
      end
      else begin
        if dadosUpdateProdAdic <> '' then dadosUpdateProdAdic := dadosUpdateProdAdic + ', ';
        dadosUpdateProdAdic := dadosUpdateProdAdic + 'adic_qtd_minima=' + temp;
      end;
    end
    //CUSTO (Custo)
    else if (LowerCase(StringGrid1.Cells[i,0])='custo') then
    begin
      colProdCust := colProdCust + ',cust_custo';
      if StringGrid1.Cells[i,k]='' then
      begin
        temp := '0';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      temp := stringreplace(temp, 'R', '',[rfReplaceAll, rfIgnoreCase]);
      temp := stringreplace(temp, '$', '',[rfReplaceAll, rfIgnoreCase]);
      temp := Trim(temp);
      temp := corrigeFloat(LimpaNumero(temp));
      dadosProdCust := dadosProdCust + ',' + temp;
      //Testar se existe o custo_real, se não joga o custo mesmo
      if (BuscaColuna(StringGrid1,'custo_real')=-1) then
      begin
        colProdCust := colProdCust + ',cust_custo_real';
        dadosProdCust := dadosProdCust + ',' + temp;
      end;
      //Testa se é Update
      if VerificaUpdate('custo') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_custo='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_custo = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_custo = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_custo = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT cust_prod_codi FROM prod_custos WHERE cust_custo = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdCust <> '' then dadosUpdateProdCust := dadosUpdateProdCust + ', ';
        dadosUpdateProdCust := dadosUpdateProdCust + 'cust_custo=' + '''' + temp + '''';
      end;
    end
    //CUSTO_MEDIO (Custo Medio)
    else if (LowerCase(StringGrid1.Cells[i,0])='custo_medio') then
    begin
      colProdCust := colProdCust + ',cust_custo_medio';
      if StringGrid1.Cells[i,k]='' then
      begin
        temp := '0';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      temp := corrigeFloat(LimpaNumero(temp));
      dadosProdCust := dadosProdCust + ',' + temp;
      //Testa se é Update
      if VerificaUpdate('custo_medio') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_custo_medio='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_custo_medio = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_custo_medio = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_custo_medio = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT cust_prod_codi FROM prod_custos WHERE cust_custo_medio = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdCust <> '' then dadosUpdateProdCust := dadosUpdateProdCust + ', ';
        dadosUpdateProdCust := dadosUpdateProdCust + 'cust_custo_medio=' + '''' + temp + '''';
      end;
    end
    //IPI (IPI agregado ao custo)
    else if (LowerCase(StringGrid1.Cells[i,0])='ipi') then
    begin
      colProdCust := colProdCust + ',cust_ipi';
      if StringGrid1.Cells[i,k]='' then
      begin
        temp := '0';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      temp := stringreplace(temp, '%', '',[rfReplaceAll, rfIgnoreCase]);
      temp := corrigeFloat(LimpaNumero(temp));
      dadosProdCust := dadosProdCust + ',' + temp;
      //Testa se é Update
      if VerificaUpdate('ipi') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_ipi='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_ipi = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_ipi = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_ipi = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT cust_prod_codi FROM prod_custos WHERE cust_ipi = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdCust <> '' then dadosUpdateProdCust := dadosUpdateProdCust + ', ';
        dadosUpdateProdCust := dadosUpdateProdCust + 'cust_ipi=' + '''' + temp + '''';
      end;
    end
    //PIS (PIS agregado ao custo)
    else if (LowerCase(StringGrid1.Cells[i,0])='pis') then
    begin
      colProdCust := colProdCust + ',cust_pis';
      if StringGrid1.Cells[i,k]='' then
      begin
        temp := '0';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      temp := stringreplace(temp, '%', '',[rfReplaceAll, rfIgnoreCase]);
      temp := corrigeFloat(LimpaNumero(temp));
      dadosProdCust := dadosProdCust + ',' + temp;
      //Testa se é Update
      if VerificaUpdate('pis') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_pis='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_pis = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_pis = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_pis = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT cust_prod_codi FROM prod_custos WHERE cust_pis = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdCust <> '' then dadosUpdateProdCust := dadosUpdateProdCust + ', ';
        dadosUpdateProdCust := dadosUpdateProdCust + 'cust_pis=' + '''' + temp + '''';
      end;
    end
    //COFINS (COFINS agregado ao custo)
    else if (LowerCase(StringGrid1.Cells[i,0])='cofins') then
    begin
      colProdCust := colProdCust + ',cust_cofins';
      if StringGrid1.Cells[i,k]='' then
      begin
        temp := '0';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      temp := stringreplace(temp, '%', '',[rfReplaceAll, rfIgnoreCase]);
      temp := corrigeFloat(LimpaNumero(temp));
      dadosProdCust := dadosProdCust + ',' + temp;
      //Testa se é Update
      if VerificaUpdate('cofins') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_cofins='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_cofins = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_cofins = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_cofins = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT cust_prod_codi FROM prod_custos WHERE cust_cofins = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdCust <> '' then dadosUpdateProdCust := dadosUpdateProdCust + ', ';
        dadosUpdateProdCust := dadosUpdateProdCust + 'cust_cofins=' + '''' + temp + '''';
      end;
    end
    //ICMS (ICMS agregado ao custo)
    else if (LowerCase(StringGrid1.Cells[i,0])='icms') then
    begin
      colProdCust := colProdCust + ',cust_icms';
      if StringGrid1.Cells[i,k]='' then
      begin
        temp := '0';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      temp := stringreplace(temp, '%', '',[rfReplaceAll, rfIgnoreCase]);
      temp := corrigeFloat(LimpaNumero(temp));
      dadosProdCust := dadosProdCust + ',' + temp;
      //Testa se é Update
      if VerificaUpdate('icms') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_icms='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_icms = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_icms = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_icms = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT cust_prod_codi FROM prod_custos WHERE cust_icms = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdCust <> '' then dadosUpdateProdCust := dadosUpdateProdCust + ', ';
        dadosUpdateProdCust := dadosUpdateProdCust + 'cust_icms=' + '''' + temp + '''';
      end;
    end
    //FRETE
    else if (LowerCase(StringGrid1.Cells[i,0])='frete') then
    begin
      colProdCust := colProdCust + ',cust_frete';
      if StringGrid1.Cells[i,k]='' then
      begin
        temp := '0';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      temp := stringreplace(temp, '%', '',[rfReplaceAll, rfIgnoreCase]);
      temp := corrigeFloat(LimpaNumero(temp));
      dadosProdCust := dadosProdCust + ',' + temp;
      //Testa se é Update
      if VerificaUpdate('frete') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_frete='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_frete = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_frete = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_frete = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT cust_prod_codi FROM prod_custos WHERE cust_frete = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdCust <> '' then dadosUpdateProdCust := dadosUpdateProdCust + ', ';
        dadosUpdateProdCust := dadosUpdateProdCust + 'cust_frete=' + '''' + temp + '''';
      end;
    end
    //CUSTO_REAL (Custo Real)
    else if (LowerCase(StringGrid1.Cells[i,0])='custo_real') then
    begin
      colProdCust := colProdCust + ',cust_custo_real';
      if StringGrid1.Cells[i,k]='' then
      begin
        temp := '0';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      temp := corrigeFloat(LimpaNumero(temp));
      dadosProdCust := dadosProdCust + ',' + temp;
      //Testa se é Update
      if VerificaUpdate('custo_real') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_custo_real='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_custo_real = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_custo_real = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_custo_real = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT cust_prod_codi FROM prod_custos WHERE cust_custo_real = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdCust <> '' then dadosUpdateProdCust := dadosUpdateProdCust + ', ';
        dadosUpdateProdCust := dadosUpdateProdCust + 'cust_custo_real=' + '''' + temp + '''';
      end;
    end
    //PRECO_PRAZO (Preço a Prazo)
    else if (LowerCase(StringGrid1.Cells[i,0])='preco_prazo') then
    begin
      colProdCust := colProdCust + ',cust_preco_prazo';
      if StringGrid1.Cells[i,k]='' then
      begin
        temp := '0';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      temp := corrigeFloat(LimpaNumero(temp));
      dadosProdCust := dadosProdCust + ',' + temp;
      //Testar se existe o preco a vista, se não joga o a prazo mesmo
      if (BuscaColuna(StringGrid1,'preco_vista')=-1) then
      begin
        colProdCust := colProdCust + ',cust_preco_vista';
        dadosProdCust := dadosProdCust + ',' + temp;
      end;
      //Testa se é Update
      if VerificaUpdate('preco_prazo') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_preco_prazo='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_preco_prazo = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_preco_prazo = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_preco_prazo = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT cust_prod_codi FROM prod_custos WHERE cust_preco_prazo = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdCust <> '' then dadosUpdateProdCust := dadosUpdateProdCust + ', ';
        dadosUpdateProdCust := dadosUpdateProdCust + 'cust_preco_prazo=' + '''' + temp + '''';
      end;
    end
    //PRECO_VISTA (Preço a Vista)
    else if (LowerCase(StringGrid1.Cells[i,0])='preco_vista') then
    begin
      colProdCust := colProdCust + ',cust_preco_vista';
      if StringGrid1.Cells[i,k]='' then
      begin
        temp := '0';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      temp := corrigeFloat(LimpaNumero(temp));
      dadosProdCust := dadosProdCust + ',' + temp;
      //Testar se existe o preco a prazo, se não joga o a vista mesmo
      if (BuscaColuna(StringGrid1,'preco_prazo')=-1) then
      begin
        colProdCust := colProdCust + ',cust_preco_prazo';
        dadosProdCust := dadosProdCust + ',' + temp;
      end;
      //Testa se é Update
      if VerificaUpdate('preco_vista') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_preco_vista='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_preco_vista = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_preco_vista = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_preco_vista = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT cust_prod_codi FROM prod_custos WHERE cust_preco_vista = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdCust <> '' then dadosUpdateProdCust := dadosUpdateProdCust + ', ';
        dadosUpdateProdCust := dadosUpdateProdCust + 'cust_preco_vista=' + '''' + temp + '''';
      end;
    end
    //MARGEM (Margem de Valor)
    else if (LowerCase(StringGrid1.Cells[i,0])='margem') then
    begin
      colProdCust := colProdCust + ',cust_margem1';
      if StringGrid1.Cells[i,k]='' then
      begin
        temp := '0';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      temp := stringreplace(temp, '%', '',[rfReplaceAll, rfIgnoreCase]);
      temp := corrigeFloat(LimpaNumero(temp));
      temp := stringreplace(temp, '.', ',',[rfReplaceAll, rfIgnoreCase]);

      //Testar se precisa multiplicar por 100
      if StrToFloat(temp) < 1 then
        temp := FloatToStr( StrToFloat(temp) * 100 );

      temp := corrigeFloat(LimpaNumero(temp));
      dadosProdCust := dadosProdCust + ',' + temp;

      //MARGEM preenchida e sem PRECO_PRAZO na planilha: calcula o preço a prazo somente deste produto
      precoPelaMargem := (Trim(StringGrid1.Cells[i,k]) <> '') and (BuscaColuna(StringGrid1,'preco_prazo') = -1);

      //Testa se é Update
      if VerificaUpdate('margem') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_margem1='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_margem1 = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_margem1 = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT cust_prod_codi FROM prod_custos WHERE cust_margem1 = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT cust_prod_codi FROM prod_custos WHERE cust_margem1 = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdCust <> '' then dadosUpdateProdCust := dadosUpdateProdCust + ', ';
        dadosUpdateProdCust := dadosUpdateProdCust + 'cust_margem1=' + '''' + temp + '''';
      end;
    end
    //CSOSN
    else if (LowerCase(StringGrid1.Cells[i,0])='csosn') then
    begin
      if StringGrid1.Cells[i,k]='' then begin
        temp := '900';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      colProdTrib := colProdTrib + ',TRIB_SN_CSOSN_ESTADUAL';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      colProdTrib := colProdTrib + ',TRIB_SN_CSOSN_INTERESTADUAL';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      colProdTrib := colProdTrib + ',TRIB_SN_CSOSN_ESTA_CF';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      colProdTrib := colProdTrib + ',TRIB_SN_CSOSN_INTER_CF';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      colProdTrib := colProdTrib + ',TRIB_SN_CSOSN_ESTA_PRODUTOR';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';

      //Testa se é Update
      if VerificaUpdate('csosn') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_SN_CSOSN_ESTADUAL = '+''''+temp+''')';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'TRIB_SN_CSOSN_ESTADUAL='+''''+temp+'''';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_SN_CSOSN_ESTADUAL = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_SN_CSOSN_ESTADUAL = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_SN_CSOSN_ESTADUAL = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
        dadosUpdateProdTrib := dadosUpdateProdTrib + 'TRIB_SN_CSOSN_ESTADUAL=' + '''' + temp + '''';
        dadosUpdateProdTrib := dadosUpdateProdTrib + ',TRIB_SN_CSOSN_INTERESTADUAL=' + '''' + temp + '''';
        dadosUpdateProdTrib := dadosUpdateProdTrib + ',TRIB_SN_CSOSN_ESTA_CF=' + '''' + temp + '''';
        dadosUpdateProdTrib := dadosUpdateProdTrib + ',TRIB_SN_CSOSN_INTER_CF=' + '''' + temp + '''';
        dadosUpdateProdTrib := dadosUpdateProdTrib + ',TRIB_SN_CSOSN_ESTA_PRODUTOR=' + '''' + temp + '''';
      end;
    end
    //CSOSN ESTADUAL
    else if (LowerCase(StringGrid1.Cells[i,0])='csosn_esta') then
    begin
      if StringGrid1.Cells[i,k]='' then begin
        temp := '900';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      colProdTrib := colProdTrib + ',TRIB_SN_CSOSN_ESTADUAL';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      colProdTrib := colProdTrib + ',TRIB_SN_CSOSN_ESTA_CF';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      colProdTrib := colProdTrib + ',TRIB_SN_CSOSN_ESTA_PRODUTOR';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';

      //Testa se é Update
      if VerificaUpdate('csosn_esta') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_SN_CSOSN_ESTADUAL = '+''''+temp+''')';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'TRIB_SN_CSOSN_ESTADUAL='+''''+temp+'''';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_SN_CSOSN_ESTADUAL = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_SN_CSOSN_ESTADUAL = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_SN_CSOSN_ESTADUAL = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
        dadosUpdateProdTrib := dadosUpdateProdTrib + 'TRIB_SN_CSOSN_ESTADUAL=' + '''' + temp + '''';
        dadosUpdateProdTrib := dadosUpdateProdTrib + ',TRIB_SN_CSOSN_ESTA_CF=' + '''' + temp + '''';
        dadosUpdateProdTrib := dadosUpdateProdTrib + ',TRIB_SN_CSOSN_ESTA_PRODUTOR=' + '''' + temp + '''';
      end;
    end
    //CSOSN INTERESTADUAL
    else if (LowerCase(StringGrid1.Cells[i,0])='csosn_inter') then
    begin
      if StringGrid1.Cells[i,k]='' then begin
        temp := '900';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      colProdTrib := colProdTrib + ',TRIB_SN_CSOSN_INTERESTADUAL';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      colProdTrib := colProdTrib + ',TRIB_SN_CSOSN_INTER_CF';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';

      //Testa se é Update
      if VerificaUpdate('csosn_inter') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_SN_CSOSN_INTERESTADUAL = '+''''+temp+''')';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'TRIB_SN_CSOSN_INTERESTADUAL='+''''+temp+'''';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_SN_CSOSN_INTERESTADUAL = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_SN_CSOSN_INTERESTADUAL = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_SN_CSOSN_INTERESTADUAL = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
        dadosUpdateProdTrib := dadosUpdateProdTrib + 'TRIB_SN_CSOSN_INTERESTADUAL=' + '''' + temp + '''';
        dadosUpdateProdTrib := dadosUpdateProdTrib + ',TRIB_SN_CSOSN_INTER_CF=' + '''' + temp + '''';
      end;
    end
    //CSOSN de cada campo separadamente (somente o seu campo)
    else if (LowerCase(StringGrid1.Cells[i,0])='csosn_estadual') then TributoCampo(i, 'csosn_estadual', 'TRIB_SN_CSOSN_ESTADUAL', '900')
    else if (LowerCase(StringGrid1.Cells[i,0])='csosn_interestadual') then TributoCampo(i, 'csosn_interestadual', 'TRIB_SN_CSOSN_INTERESTADUAL', '900')
    else if (LowerCase(StringGrid1.Cells[i,0])='csosn_esta_cf') then TributoCampo(i, 'csosn_esta_cf', 'TRIB_SN_CSOSN_ESTA_CF', '900')
    else if (LowerCase(StringGrid1.Cells[i,0])='csosn_inter_cf') then TributoCampo(i, 'csosn_inter_cf', 'TRIB_SN_CSOSN_INTER_CF', '900')
    else if (LowerCase(StringGrid1.Cells[i,0])='csosn_esta_produtor') then TributoCampo(i, 'csosn_esta_produtor', 'TRIB_SN_CSOSN_ESTA_PRODUTOR', '900')
    //CST
    else if (LowerCase(StringGrid1.Cells[i,0])='cst') then
    begin
      if StringGrid1.Cells[i,k]='' then begin
        temp := '90';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      colProdTrib := colProdTrib + ',TRIB_CST_ICMS_ESTADUAL';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      colProdTrib := colProdTrib + ',TRIB_CST_ICMS_INTERESTADUAL';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      colProdTrib := colProdTrib + ',TRIB_CST_ICMS_ESTA_CF';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      colProdTrib := colProdTrib + ',TRIB_CST_ICMS_INTER_CF';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      colProdTrib := colProdTrib + ',TRIB_CST_ICMS_ESTA_PRODUTOR';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';

      //Testa se é Update
      if VerificaUpdate('cst') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_ICMS_ESTADUAL = '+''''+temp+''')';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'TRIB_CST_ICMS_ESTADUAL='+''''+temp+'''';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_ICMS_ESTADUAL = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_ICMS_ESTADUAL = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_ICMS_ESTADUAL = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
        dadosUpdateProdTrib := dadosUpdateProdTrib + 'TRIB_CST_ICMS_ESTADUAL=' + '''' + temp + '''';
        dadosUpdateProdTrib := dadosUpdateProdTrib + ',TRIB_CST_ICMS_INTERESTADUAL=' + '''' + temp + '''';
        dadosUpdateProdTrib := dadosUpdateProdTrib + ',TRIB_CST_ICMS_ESTA_CF=' + '''' + temp + '''';
        dadosUpdateProdTrib := dadosUpdateProdTrib + ',TRIB_CST_ICMS_INTER_CF=' + '''' + temp + '''';
        dadosUpdateProdTrib := dadosUpdateProdTrib + ',TRIB_CST_ICMS_ESTA_PRODUTOR=' + '''' + temp + '''';
      end;
    end
    //CST ESTADUAL
    else if (LowerCase(StringGrid1.Cells[i,0])='cst_esta') then
    begin
      if StringGrid1.Cells[i,k]='' then begin
        temp := '90';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      colProdTrib := colProdTrib + ',TRIB_CST_ICMS_ESTADUAL';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      colProdTrib := colProdTrib + ',TRIB_CST_ICMS_ESTA_CF';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      colProdTrib := colProdTrib + ',TRIB_CST_ICMS_ESTA_PRODUTOR';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';


      //Testa se é Update
      if VerificaUpdate('cst_esta') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_ICMS_ESTADUAL = '+''''+temp+''')';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'TRIB_CST_ICMS_ESTADUAL='+''''+temp+'''';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_ICMS_ESTADUAL = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_ICMS_ESTADUAL = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_ICMS_ESTADUAL = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
        dadosUpdateProdTrib := dadosUpdateProdTrib + 'TRIB_CST_ICMS_ESTADUAL=' + '''' + temp + '''';
        dadosUpdateProdTrib := dadosUpdateProdTrib + ',TRIB_CST_ICMS_ESTA_CF=' + '''' + temp + '''';
        dadosUpdateProdTrib := dadosUpdateProdTrib + ',TRIB_CST_ICMS_ESTA_PRODUTOR=' + '''' + temp + '''';
      end;
    end
    //CST INTERESTADUAL
    else if (LowerCase(StringGrid1.Cells[i,0])='cst_inter') then
    begin
      if StringGrid1.Cells[i,k]='' then begin
        temp := '90';
      end
      else begin
        temp := StringGrid1.Cells[i,k];
      end;
      colProdTrib := colProdTrib + ',TRIB_CST_ICMS_INTERESTADUAL';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      colProdTrib := colProdTrib + ',TRIB_CST_ICMS_INTER_CF';
      dadosProdTrib := dadosProdTrib + ',''' + temp + '''';

      //Testa se é Update
      if VerificaUpdate('cst_inter') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_ICMS_INTERESTADUAL = '+''''+temp+''')';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'TRIB_CST_ICMS_INTERESTADUAL='+''''+temp+'''';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_ICMS_INTERESTADUAL = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_ICMS_INTERESTADUAL = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_ICMS_INTERESTADUAL = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
        dadosUpdateProdTrib := dadosUpdateProdTrib + 'TRIB_CST_ICMS_INTERESTADUAL=' + '''' + temp + '''';
        dadosUpdateProdTrib := dadosUpdateProdTrib + ',TRIB_CST_ICMS_INTER_CF=' + '''' + temp + '''';
      end;
    end
    //CST de cada campo separadamente (somente o seu campo)
    else if (LowerCase(StringGrid1.Cells[i,0])='cst_estadual') then TributoCampo(i, 'cst_estadual', 'TRIB_CST_ICMS_ESTADUAL', '90')
    else if (LowerCase(StringGrid1.Cells[i,0])='cst_interestadual') then TributoCampo(i, 'cst_interestadual', 'TRIB_CST_ICMS_INTERESTADUAL', '90')
    else if (LowerCase(StringGrid1.Cells[i,0])='cst_esta_cf') then TributoCampo(i, 'cst_esta_cf', 'TRIB_CST_ICMS_ESTA_CF', '90')
    else if (LowerCase(StringGrid1.Cells[i,0])='cst_inter_cf') then TributoCampo(i, 'cst_inter_cf', 'TRIB_CST_ICMS_INTER_CF', '90')
    else if (LowerCase(StringGrid1.Cells[i,0])='cst_esta_produtor') then TributoCampo(i, 'cst_esta_produtor', 'TRIB_CST_ICMS_ESTA_PRODUTOR', '90')
    //ALIQ_ICMS (os 3 campos estaduais) e as alíquotas de um único campo
    else if (LowerCase(StringGrid1.Cells[i,0])='aliq_icms') then PercentualCampos(i, 'aliq_icms', ['TRIB_ALIQ_ICMS_ESTADUAL', 'TRIB_ALIQ_ICMS_ESTADUAL_CF', 'TRIB_ALIQ_ICMS_ESTA_PRODUTOR'])
    else if (LowerCase(StringGrid1.Cells[i,0])='aliq_icms_esta') then PercentualCampos(i, 'aliq_icms_esta', ['TRIB_ALIQ_ICMS_ESTADUAL'])
    else if (LowerCase(StringGrid1.Cells[i,0])='aliq_icms_esta_cf') then PercentualCampos(i, 'aliq_icms_esta_cf', ['TRIB_ALIQ_ICMS_ESTADUAL_CF'])
    else if (LowerCase(StringGrid1.Cells[i,0])='aliq_icms_esta_produtor') then PercentualCampos(i, 'aliq_icms_esta_produtor', ['TRIB_ALIQ_ICMS_ESTA_PRODUTOR'])
    //REDU (os 3 campos estaduais) e as reduções de um único campo (o interestadual não é mais usado)
    else if (LowerCase(StringGrid1.Cells[i,0])='redu') then PercentualCampos(i, 'redu', ['TRIB_REDU_ICMS_ESTADUAL', 'TRIB_REDU_ICMS_ESTADUAL_CF', 'TRIB_REDU_ICMS_ESTA_PRODUTOR'])
    else if (LowerCase(StringGrid1.Cells[i,0])='redu_esta_cf') then PercentualCampos(i, 'redu_esta_cf', ['TRIB_REDU_ICMS_ESTADUAL_CF'])
    else if (LowerCase(StringGrid1.Cells[i,0])='redu_esta_produtor') then PercentualCampos(i, 'redu_esta_produtor', ['TRIB_REDU_ICMS_ESTA_PRODUTOR'])
    //PDIFF: percentual do diferimento do ICMS (um campo; vazio grava 0, aceita % e vírgula)
    else if (LowerCase(StringGrid1.Cells[i,0])='pdiff') then PercentualCampos(i, 'pdiff', ['TRIB_PDIF'])
    //REDU_ESTA (Redução da Alíquota de ICMS Estadual)
    else if (LowerCase(StringGrid1.Cells[i,0])='redu_esta') then
    begin
      if StringGrid1.Cells[i,k]='' then begin
        colProdTrib := colProdTrib + ',TRIB_REDU_ICMS_ESTADUAL';
        dadosProdTrib := dadosProdTrib + ',''' + '0' + '''';
        temp := '0';
      end
      else begin
        temp := stringreplace(StringGrid1.Cells[i,k], '%', '',[rfReplaceAll, rfIgnoreCase]);
        temp := corrigeFloat(LimpaNumero(temp));
        colProdTrib := colProdTrib + ',TRIB_REDU_ICMS_ESTADUAL';
        dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      end;
      //Testa se é Update
      if VerificaUpdate('redu_esta') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_REDU_ICMS_ESTADUAL = '+''''+temp+''')';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'TRIB_REDU_ICMS_ESTADUAL='+''''+temp+'''';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_REDU_ICMS_ESTADUAL = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_REDU_ICMS_ESTADUAL = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_REDU_ICMS_ESTADUAL = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
        dadosUpdateProdTrib := dadosUpdateProdTrib + 'TRIB_REDU_ICMS_ESTADUAL=' + '''' + temp + '''';
      end;
    end
    //REDU_INTER desativada: o campo TRIB_REDU_ICMS_INTERESTADUAL não é mais usado (a coluna cai no aviso de não reconhecida)
//    //REDU_INTER (Redução da Alíquota de ICMS Interestadual)
//    else if (LowerCase(StringGrid1.Cells[i,0])='redu_inter') then
//    begin
//      if StringGrid1.Cells[i,k]='' then begin
//        colProdTrib := colProdTrib + ',TRIB_REDU_ICMS_INTERESTADUAL';
//        dadosProdTrib := dadosProdTrib + ',''' + '0' + '''';
//        temp := '0';
//      end
//      else begin
//        temp := stringreplace(StringGrid1.Cells[i,k], '%', '',[rfReplaceAll, rfIgnoreCase]);
//        temp := corrigeFloat(LimpaNumero(temp));
//        colProdTrib := colProdTrib + ',TRIB_REDU_ICMS_INTERESTADUAL';
//        dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
//      end;
//      //Testa se é Update
//      if VerificaUpdate('redu_inter') = 1 then begin
//        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
//        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_REDU_ICMS_INTERESTADUAL = '+''''+temp+''')';
//        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
//        condUpdateProdTrib := condUpdateProdTrib + 'TRIB_REDU_ICMS_INTERESTADUAL='+''''+temp+'''';
//        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
//        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_REDU_ICMS_INTERESTADUAL = '+''''+temp+''')';
//        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
//        condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_REDU_ICMS_INTERESTADUAL = '+''''+temp+''')';
//        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
//        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_REDU_ICMS_INTERESTADUAL = '+''''+temp+''')';
//      end
//      else begin
//        if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
//        dadosUpdateProdTrib := dadosUpdateProdTrib + 'TRIB_REDU_ICMS_INTERESTADUAL=' + '''' + temp + '''';
//      end;
//    end
    //CST_IPI (Código de CST IPI)
    else if (LowerCase(StringGrid1.Cells[i,0])='cst_ipi') then
    begin
      if StringGrid1.Cells[i,k]='' then begin
        colProdTrib := colProdTrib + ',TRIB_CST_IPI';
        dadosProdTrib := dadosProdTrib + ',' + 'null';
      end
      else begin
        colProdTrib := colProdTrib + ',TRIB_CST_IPI';
        dadosProdTrib := dadosProdTrib + ',''' + StringGrid1.Cells[i,k] + '''';
      end;
      //Testa se é Update
      if VerificaUpdate('cst_ipi') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_IPI = '+''''+StringGrid1.Cells[i,k]+''')';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'TRIB_CST_IPI='+''''+StringGrid1.Cells[i,k]+'''';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_IPI = '+''''+StringGrid1.Cells[i,k]+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_IPI = '+''''+StringGrid1.Cells[i,k]+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_IPI = '+''''+StringGrid1.Cells[i,k]+''')';
      end
      else begin
        if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
        dadosUpdateProdTrib := dadosUpdateProdTrib + 'TRIB_CST_IPI=' + IfThen(StringGrid1.Cells[i,k]='', 'null', '''' + StringGrid1.Cells[i,k] + '''');
      end;
    end
    //ALIQ_IPI (Alíquota de IPI)
    else if (LowerCase(StringGrid1.Cells[i,0])='aliq_ipi') then
    begin
      if StringGrid1.Cells[i,k]='' then begin
        colProdTrib := colProdTrib + ',TRIB_ALIQ_IPI';
        dadosProdTrib := dadosProdTrib + ',''' + '0' + '''';
        temp := '0';
      end
      else begin
        temp := stringreplace(StringGrid1.Cells[i,k], '%', '',[rfReplaceAll, rfIgnoreCase]);
        temp := corrigeFloat(LimpaNumero(temp));
        colProdTrib := colProdTrib + ',TRIB_ALIQ_IPI';
        dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      end;
      //Testa se é Update
      if VerificaUpdate('aliq_ipi') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_ALIQ_IPI = '+''''+temp+''')';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'TRIB_ALIQ_IPI='+''''+temp+'''';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_ALIQ_IPI = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_ALIQ_IPI = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_ALIQ_IPI = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
        dadosUpdateProdTrib := dadosUpdateProdTrib + 'TRIB_ALIQ_IPI=' + '''' + temp + '''';
      end;
    end
    //CST_PIS (Código de CST PIS)
    else if (LowerCase(StringGrid1.Cells[i,0])='cst_pis') then
    begin
      if StringGrid1.Cells[i,k]='' then begin
        colProdTrib := colProdTrib + ',TRIB_CST_PIS';
        dadosProdTrib := dadosProdTrib + ',''' + '0' + '''';
      end
      else begin
        colProdTrib := colProdTrib + ',TRIB_CST_PIS';
        dadosProdTrib := dadosProdTrib + ',''' + StringGrid1.Cells[i,k] + '''';
      end;
      //Testa se é Update
      if VerificaUpdate('cst_pis') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_PIS = '+''''+StringGrid1.Cells[i,k]+''')';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'TRIB_CST_PIS='+''''+StringGrid1.Cells[i,k]+'''';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_PIS = '+''''+StringGrid1.Cells[i,k]+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_PIS = '+''''+StringGrid1.Cells[i,k]+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_PIS = '+''''+StringGrid1.Cells[i,k]+''')';
      end
      else begin
        if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
        dadosUpdateProdTrib := dadosUpdateProdTrib + 'TRIB_CST_PIS=' + IfThen(StringGrid1.Cells[i,k]='', '''0''', '''' + StringGrid1.Cells[i,k] + '''');
      end;
    end
    //ALIQ_PIS (Alíquota de PIS)
    else if (LowerCase(StringGrid1.Cells[i,0])='aliq_pis') then
    begin
      if StringGrid1.Cells[i,k]='' then begin
        colProdTrib := colProdTrib + ',TRIB_ALIQ_PIS';
        dadosProdTrib := dadosProdTrib + ',''' + '0' + '''';
        temp := '0';
      end
      else begin
        temp := stringreplace(StringGrid1.Cells[i,k], '%', '',[rfReplaceAll, rfIgnoreCase]);
        temp := corrigeFloat(LimpaNumero(temp));
        colProdTrib := colProdTrib + ',TRIB_ALIQ_PIS';
        dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      end;
      //Testa se é Update
      if VerificaUpdate('aliq_pis') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_ALIQ_PIS = '+''''+temp+''')';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'TRIB_ALIQ_PIS='+''''+temp+'''';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_ALIQ_PIS = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_ALIQ_PIS = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_ALIQ_PIS = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
        dadosUpdateProdTrib := dadosUpdateProdTrib + 'TRIB_ALIQ_PIS=' + '''' + temp + '''';
      end;
    end
    //CST_COFINS (Código de CST COFINS)
    else if (LowerCase(StringGrid1.Cells[i,0])='cst_cofins') then
    begin
      if StringGrid1.Cells[i,k]='' then begin
        colProdTrib := colProdTrib + ',TRIB_CST_COFINS';
        dadosProdTrib := dadosProdTrib + ',''' + '0' + '''';
      end
      else begin
        colProdTrib := colProdTrib + ',TRIB_CST_COFINS';
        dadosProdTrib := dadosProdTrib + ',''' + StringGrid1.Cells[i,k] + '''';
      end;
      //Testa se é Update
      if VerificaUpdate('cst_cofins') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_COFINS = '+''''+StringGrid1.Cells[i,k]+''')';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'TRIB_CST_COFINS='+''''+StringGrid1.Cells[i,k]+'''';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_COFINS = '+''''+StringGrid1.Cells[i,k]+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_COFINS = '+''''+StringGrid1.Cells[i,k]+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_CST_COFINS = '+''''+StringGrid1.Cells[i,k]+''')';
      end
      else begin
        if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
        dadosUpdateProdTrib := dadosUpdateProdTrib + 'TRIB_CST_COFINS=' + IfThen(StringGrid1.Cells[i,k]='', '''0''', '''' + StringGrid1.Cells[i,k] + '''');
      end;
    end
    //ALIQ_COFINS (Alíquota de COFINS)
    else if (LowerCase(StringGrid1.Cells[i,0])='aliq_cofins') then
    begin
      if StringGrid1.Cells[i,k]='' then begin
        colProdTrib := colProdTrib + ',TRIB_ALIQ_COFINS';
        dadosProdTrib := dadosProdTrib + ',''' + '0' + '''';
        temp := '0';
      end
      else begin
        temp := stringreplace(StringGrid1.Cells[i,k], '%', '',[rfReplaceAll, rfIgnoreCase]);
        temp := corrigeFloat(LimpaNumero(temp));
        colProdTrib := colProdTrib + ',TRIB_ALIQ_COFINS';
        dadosProdTrib := dadosProdTrib + ',''' + temp + '''';
      end;
      //Testa se é Update
      if VerificaUpdate('aliq_cofins') = 1 then begin
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_ALIQ_COFINS = '+''''+temp+''')';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'TRIB_ALIQ_COFINS='+''''+temp+'''';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_ALIQ_COFINS = '+''''+temp+''')';
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'codi in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_ALIQ_COFINS = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT trib_prod_codi FROM prod_tributos WHERE TRIB_ALIQ_COFINS = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProdTrib <> '' then dadosUpdateProdTrib := dadosUpdateProdTrib + ', ';
        dadosUpdateProdTrib := dadosUpdateProdTrib + 'TRIB_ALIQ_COFINS=' + '''' + temp + '''';
      end;
    end
    //ATIVO
    else if (LowerCase(StringGrid1.Cells[i,0])='ativo') then
    begin
      if StringGrid1.Cells[i,k]='' then begin
        colProd := colProd + ',ATIVO';
        temp := 'S';
        dadosProd := dadosProd + ',''' + temp + '''';
      end
      else begin
        colProd := colProd + ',ATIVO';
        temp := UpperCase(StringGrid1.Cells[i,k]);
        if (temp='ATIVO') or
           (temp='ATIVAR') or
           (temp='1') or
           (temp='SIM') or
           (temp='S') or
           (temp='OK')
        then begin
          temp := 'S';
        end
        else if (temp='INATIVO') or
                (temp='INATIVAR') or
                (temp='0') or
                (temp='2') or
                (temp='NAO') or
                (temp='N') or
                (temp='NÃO')
        then begin
          temp := 'N';
        end
        else begin
          ShowMessage('Tratar valor da coluna ATIVO: '+temp);
          status := 0;
          Exit; //Quebra o for
        end;

        dadosProd := dadosProd + ',''' + temp + '''';
      end;
      //Testa se é Update
      if VerificaUpdate('ativo') = 1 then begin
        if condUpdateProd <> '' then condUpdateProd := condUpdateProd + ' AND ';
        condUpdateProd := condUpdateProd + 'ATIVO='+''''+temp+'''';
        if condUpdateProdTrib <> '' then condUpdateProdTrib := condUpdateProdTrib + ' AND ';
        condUpdateProdTrib := condUpdateProdTrib + 'trib_prod_codi in (SELECT codi FROM prod WHERE ATIVO = '+''''+temp+''')';
        if condUpdateProdAdic <> '' then condUpdateProdAdic := condUpdateProdAdic + ' AND ';
        condUpdateProdAdic := condUpdateProdAdic + 'adic_prod_codi in (SELECT codi FROM prod WHERE ATIVO = '+''''+temp+''')';
        if condUpdateProdCust <> '' then condUpdateProdCust := condUpdateProdCust + ' AND ';
        condUpdateProdCust := condUpdateProdCust + 'cust_prod_codi in (SELECT codi FROM prod WHERE ATIVO = '+''''+temp+''')';
        if condUpdateItens <> '' then condUpdateItens := condUpdateItens + ' AND ';
        condUpdateItens := condUpdateItens + 'cod_prod in (SELECT codi FROM prod WHERE ATIVO = '+''''+temp+''')';
      end
      else begin
        if dadosUpdateProd <> '' then dadosUpdateProd := dadosUpdateProd + ', ';
        dadosUpdateProd := dadosUpdateProd + 'ATIVO=' + '''' + temp + '''';
      end;
    end
    ;

  //Fim do for
  end;
end;

procedure cImportaProduto.Gravar;
var
  fileTXT: TextFile;
  SQL: TSQLDataSet;
  i, j, m: Integer;
  temp, cbf: string;
begin
  //Sair se estiver em erro
  if status = 0 then
    Exit;

  //Update: todas as colunas chave precisam estar preenchidas (chave vazia, ex.: refe='', alteraria vários produtos)
  for j := 0 to colUpdateCount-1 do
    if (BuscaColuna(StringGrid1, colUpdate[j]) <> -1) and (Trim(StringGrid1.Cells[BuscaColuna(StringGrid1, colUpdate[j]), k]) = '') then
      RegistraErro(colUpdate[j], '', 'coluna chave (Update) em branco');

  //Valores inválidos na linha: para a importação para corrigir e continuar desta linha
  if errosLinha.Count > 0 then
  begin
    if not LinhaInvalidaValidacao(k) then
    begin
      ShowMessage('Linha ' + IntToStr(k) + ' com valores inválidos:' + sLineBreak + sLineBreak +
                  errosLinha.Text + sLineBreak +
                  'Corrija na planilha e clique em Importar para continuar a partir desta linha.');
      status := 0;
    end;
    Exit;
  end;

  //----------------------------------------
  //Gravar no banco de dados
  if UpperCase( ExtractFileExt(frmPrinc.DBPath.Text) ) = '.FDB' then begin
    //Generator à frente dos códigos existentes (somente na inclusão de produtos sem CODI)
    temp := SQLGenerator(True);
    if temp <> '' then querySelect(temp);

    try
      try
        //Abrir conexoes
        SQL := TSQLDataSet.Create(Nil);
        frmPrinc.conDestino.Open;
        SQL.SQLConnection := frmPrinc.conDestino;

        //Se for INSERT
        if colUpdateCount <= 0 then begin

          //Executar INSERTs
          frmImportando.atualizaStatus('Inserindo dados na tabela PROD.');
          SQL.CommandText := 'INSERT INTO prod ('+ colProd +') VALUES ' + '(' + dadosProd + ');';
          SQL.ExecSQL;

          //Criar registros em todas as empresas
          {
            CUST_PROD_EMPR: Empresa onde foi criado
            CUST_EMPR: Empresa que irá aparecer, por isso tem esse FOR
          }
          j := BuscaColuna(StringGrid1,'empr');
          //Se nao achar seta padrão
          if j = -1 then temp := '1'
          //Se achar recebe valor no temp
          else temp := Trim(StringGrid1.Cells[j,k]);
          //Vazio assume a empresa 1
          if temp = '' then temp := '1';

          //Criar registros em todas as empresas
          {
            CUST_PROD_EMPR: Empresa onde foi criado
            CUST_EMPR: Empresa que irá aparecer, por isso tem esse FOR
          }

          for i := 1 to qtdEmpr do begin
            //Testa se é a empresa onde o produto foi cadastrado
            if i = StrToInt(temp) then begin
              frmImportando.atualizaStatus('Inserindo dados na tabela PROD_TRIBUTOS.');
              SQL.CommandText := 'INSERT INTO prod_tributos ('+ colProdTrib +') VALUES ' + '(' + dadosProdTrib + ');';
              SQL.ExecSQL;
              frmImportando.atualizaStatus('Inserindo dados na tabela PROD_ADICIONAIS.');
              SQL.CommandText := 'INSERT INTO prod_adicionais ('+ colProdAdic +') VALUES ' + '(' + dadosProdAdic + ');';
              SQL.ExecSQL;
              frmImportando.atualizaStatus('Inserindo dados na tabela PROD_CUSTOS.');
              SQL.CommandText := 'INSERT INTO prod_custos ('+ colProdCust +') VALUES ' + '(' + dadosProdCust + ');';
              SQL.ExecSQL;
              if precoPelaMargem then begin
                SQL.CommandText := SQLPrecoPelaMargem;
                SQL.ExecSQL;
              end;
              frmImportando.atualizaStatus('Inserindo dados na tabela MVA.');
              SQL.CommandText := 'INSERT INTO mva ('+ colMVA +') VALUES ' + '(' + dadosMVA + ');';
              SQL.ExecSQL;
              frmImportando.atualizaStatus('Inserindo dados na tabela ITENS.');
              //Uma linha na ITENS para cada movimentação (QTD .6, EST .5, MAX .4)
              for m := 0 to High(qtdItens) do begin
                SQL.CommandText := 'INSERT INTO itens ('+ colItens +',qtd,tipo) VALUES ' + '(' + dadosItens + ',' + qtdItens[m] + ',''' + tipoItens[m] + ''');';
                SQL.ExecSQL;
              end;
              frmImportando.atualizaStatus('Inserindo dados na tabela PROD_FORN.');
              SQL.CommandText := 'INSERT INTO prod_forn ('+ colProdForn +') VALUES ' + '(' + dadosProdForn + ');';
              SQL.ExecSQL;
            end
            //Se não, cria registro em branco na outra empresa
            else begin
              frmImportando.atualizaStatus('Inserindo registro na tabela PROD_TRIBUTOS para Empresa '+IntToStr(i));
              SQL.CommandText := 'INSERT INTO prod_tributos ('+ colRegistroProdTrib + ',trib_empr) VALUES ' + '(' + dadosRegistroProdTrib + ','+IntToStr(i)+');';
              SQL.ExecSQL;
              frmImportando.atualizaStatus('Inserindo registro na tabela PROD_ADICIONAIS para Empresa '+IntToStr(i));
              SQL.CommandText := 'INSERT INTO prod_adicionais ('+ colRegistroProdAdic +',adic_empr) VALUES ' + '(' + dadosRegistroProdAdic + ','+IntToStr(i)+ ');';
              SQL.ExecSQL;
              frmImportando.atualizaStatus('Inserindo registro na tabela PROD_CUSTOS para Empresa '+IntToStr(i));
              SQL.CommandText := 'INSERT INTO prod_custos ('+ colRegistroProdCust +',cust_empr) VALUES ' + '(' + dadosRegistroProdCust + ','+IntToStr(i)+ ');';
              SQL.ExecSQL;
              frmImportando.atualizaStatus('Inserindo registro na tabela MVA para Empresa '+IntToStr(i));
              SQL.CommandText := 'INSERT INTO mva ('+ colRegistroMVA +',mva_empr) VALUES ' + '(' + dadosRegistroMVA + ','+IntToStr(i)+ ');';
              SQL.ExecSQL;
            end;
          end;

          //Benefício fiscal: uma linha para cada empresa da base
          frmImportando.atualizaStatus('Inserindo dados na tabela PROD_CBENEFICIO_FISCAL.');
          for cbf in SQLCbenef do begin
            SQL.CommandText := cbf;
            SQL.ExecSQL;
          end;

        end
        //Se for UPDATE
        else begin
          //Executar UPDATE
          if dadosUpdateProd <> '' then begin
            SQL.CommandText := 'UPDATE prod SET '+ dadosUpdateProd +' WHERE ' + condUpdateProd + ';';
            SQL.ExecSQL;
          end;
          if dadosUpdateProdTrib <> '' then begin
            SQL.CommandText := 'UPDATE prod_tributos SET '+ dadosUpdateProdTrib +' WHERE ' + condUpdateProdTrib + ';';
            SQL.ExecSQL;
          end;
          if dadosUpdateProdAdic <> '' then begin
            SQL.CommandText := 'UPDATE prod_adicionais SET '+ dadosUpdateProdAdic +' WHERE ' + condUpdateProdAdic + ';';
            SQL.ExecSQL;
          end;
          if dadosUpdateProdCust <> '' then begin
            SQL.CommandText := 'UPDATE prod_custos SET '+ dadosUpdateProdCust +' WHERE ' + condUpdateProdCust + ';';
            SQL.ExecSQL;
          end;
          if precoPelaMargem then begin
            SQL.CommandText := SQLPrecoPelaMargem;
            SQL.ExecSQL;
          end;
          //Um comando para cada movimentação de estoque
          for m := 0 to High(sqlUpdateItens) do begin
            SQL.CommandText := sqlUpdateItens[m] +' AND ' + condUpdateItens + ';';
            SQL.ExecSQL;
          end;
          //Benefício fiscal (CBENEF / CBF_<UF>)
          for cbf in SQLCbenef do begin
            SQL.CommandText := cbf;
            SQL.ExecSQL;
          end;
        end;
      except
        on e: exception do
        begin
          //Mensagem com botão OK (a anterior não tinha botões)
          ShowMessage('Erro SQL: '+e.message+sLineBreak+SQL.CommandText);
          status := 0;
          Exit;
        end;
      end;

    finally
      SQL.Free;
      frmPrinc.conDestino.Close;
    end;

    //Produto com CODI: o generator não pode ficar atrás dele
    temp := SQLGenerator(False);
    if temp <> '' then querySelect(temp);
  end
  //Gravar comandos em TXT
  else if (UpperCase( ExtractFileExt(frmPrinc.DBPath.Text) ) = '.TXT') or
          (UpperCase( ExtractFileExt(frmPrinc.DBPath.Text) ) = '.SQL')
  then begin
    try
      try
        //Carregar arquivo TXT
        AssignFile(fileTXT, frmPrinc.DBPath.Text);
        if not FileExists(frmPrinc.DBPath.Text) then ReWrite(fileTXT)
        else append(fileTXT);

        frmImportando.atualizaStatus('Comandos da PROD.');
        WriteLn(fileTXT, '----------Comandos da PROD----------');

        //Se for INSERT
        if colUpdateCount <= 0 then begin

          frmImportando.atualizaStatus('Inserindo dados na tabela PROD.');
          //Generator à frente dos códigos existentes (produtos sem CODI)
          temp := SQLGenerator(True);
          if temp <> '' then WriteLn(fileTXT, temp + ';');
          WriteLn(fileTXT, 'INSERT INTO prod ('+ colProd +') VALUES ' + '(' + dadosProd + ');');
          WriteLn(fileTXT, 'COMMIT WORK;');
          //Produto com CODI: o generator não pode ficar atrás dele
          temp := SQLGenerator(False);
          if temp <> '' then
          begin
            WriteLn(fileTXT, temp + ';');
            WriteLn(fileTXT, 'COMMIT WORK;');
          end;

          //Criar registros em todas as empresas
          {
            CUST_PROD_EMPR: Empresa onde foi criado
            CUST_EMPR: Empresa que irá aparecer, por isso tem esse FOR
          }
          j := BuscaColuna(StringGrid1,'empr');
          //Se nao achar seta padrão
          if j = -1 then temp := '1'
          //Se achar recebe valor no temp
          else temp := Trim(StringGrid1.Cells[j,k]);
          //Vazio assume a empresa 1
          if temp = '' then temp := '1';

          //Criar registros em todas as empresas
          {
            CUST_PROD_EMPR: Empresa onde foi criado
            CUST_EMPR: Empresa que irá aparecer, por isso tem esse FOR
          }

          for i := 1 to qtdEmpr do begin
            //Testa se é a empresa onde o produto foi cadastrado
            if i = StrToInt(temp) then begin
              frmImportando.atualizaStatus('Inserindo dados na tabela PROD_TRIBUTOS.');
              WriteLn(fileTXT, 'INSERT INTO prod_tributos ('+ colProdTrib +') VALUES ' + '(' + dadosProdTrib + ');');
              WriteLn(fileTXT, 'COMMIT WORK;');
              frmImportando.atualizaStatus('Inserindo dados na tabela PROD_ADICIONAIS.');
              WriteLn(fileTXT, 'INSERT INTO prod_adicionais ('+ colProdAdic +') VALUES ' + '(' + dadosProdAdic + ');');
              WriteLn(fileTXT, 'COMMIT WORK;');
              frmImportando.atualizaStatus('Inserindo dados na tabela PROD_CUSTOS.');
              WriteLn(fileTXT, 'INSERT INTO prod_custos ('+ colProdCust +') VALUES ' + '(' + dadosProdCust + ');');
              WriteLn(fileTXT, 'COMMIT WORK;');
              if precoPelaMargem then begin
                WriteLn(fileTXT, SQLPrecoPelaMargem);
                WriteLn(fileTXT, 'COMMIT WORK;');
              end;
              frmImportando.atualizaStatus('Inserindo dados na tabela MVA.');
              WriteLn(fileTXT, 'INSERT INTO mva ('+ colMVA +') VALUES ' + '(' + dadosMVA + ');');
              WriteLn(fileTXT, 'COMMIT WORK;');
              frmImportando.atualizaStatus('Inserindo dados na tabela ITENS.');
              //Uma linha na ITENS para cada movimentação (QTD .6, EST .5, MAX .4)
              for m := 0 to High(qtdItens) do begin
                WriteLn(fileTXT, 'INSERT INTO itens ('+ colItens +',qtd,tipo) VALUES ' + '(' + dadosItens + ',' + qtdItens[m] + ',''' + tipoItens[m] + ''');');
                WriteLn(fileTXT, 'COMMIT WORK;');
              end;
              frmImportando.atualizaStatus('Inserindo dados na tabela PROD_FORN.');
              WriteLn(fileTXT, 'INSERT INTO prod_forn ('+ colProdForn +') VALUES ' + '(' + dadosProdForn + ');');
              WriteLn(fileTXT, 'COMMIT WORK;');
            end
            //Se não, cria registro em branco na outra empresa
            else begin
              frmImportando.atualizaStatus('Inserindo registro na tabela PROD_TRIBUTOS para Empresa '+IntToStr(i));
              WriteLn(fileTXT, 'INSERT INTO prod_tributos ('+ colRegistroProdTrib + ',trib_empr) VALUES ' + '(' + dadosRegistroProdTrib + ','+IntToStr(i)+');');
              WriteLn(fileTXT, 'COMMIT WORK;');
              frmImportando.atualizaStatus('Inserindo registro na tabela PROD_ADICIONAIS para Empresa '+IntToStr(i));
              WriteLn(fileTXT, 'INSERT INTO prod_adicionais ('+ colRegistroProdAdic +',adic_empr) VALUES ' + '(' + dadosRegistroProdAdic + ','+IntToStr(i)+ ');');
              WriteLn(fileTXT, 'COMMIT WORK;');
              frmImportando.atualizaStatus('Inserindo registro na tabela PROD_CUSTOS para Empresa '+IntToStr(i));
              WriteLn(fileTXT, 'INSERT INTO prod_custos ('+ colRegistroProdCust +',cust_empr) VALUES ' + '(' + dadosRegistroProdCust + ','+IntToStr(i)+ ');');
              WriteLn(fileTXT, 'COMMIT WORK;');
              frmImportando.atualizaStatus('Inserindo registro na tabela MVA para Empresa '+IntToStr(i));
              WriteLn(fileTXT, 'INSERT INTO mva ('+ colRegistroMVA +',mva_empr) VALUES ' + '(' + dadosRegistroMVA + ','+IntToStr(i)+ ');');
              WriteLn(fileTXT, 'COMMIT WORK;');
            end;
          end;

          //Benefício fiscal: uma linha para cada empresa da base
          frmImportando.atualizaStatus('Inserindo dados na tabela PROD_CBENEFICIO_FISCAL.');
          for cbf in SQLCbenef do begin
            WriteLn(fileTXT, cbf);
            WriteLn(fileTXT, 'COMMIT WORK;');
          end;
        end

        //Se for UPDATE
        else begin
          frmImportando.atualizaStatus('Atualizando dados na tabela PROD.');

          //Executar UPDATE
          if dadosUpdateProd <> '' then begin
            WriteLn(fileTXT, 'UPDATE prod SET '+ dadosUpdateProd +' WHERE ' + condUpdateProd + ';');
            WriteLn(fileTXT, 'COMMIT WORK;');
          end;
          if dadosUpdateProdTrib <> '' then begin
            WriteLn(fileTXT, 'UPDATE prod_tributos SET '+ dadosUpdateProdTrib +' WHERE ' + condUpdateProdTrib + ';');
            WriteLn(fileTXT, 'COMMIT WORK;');
          end;
          if dadosUpdateProdAdic <> '' then begin
            WriteLn(fileTXT, 'UPDATE prod_adicionais SET '+ dadosUpdateProdAdic +' WHERE ' + condUpdateProdAdic + ';');
            WriteLn(fileTXT, 'COMMIT WORK;');
          end;
          if dadosUpdateProdCust <> '' then begin
            WriteLn(fileTXT, 'UPDATE prod_custos SET '+ dadosUpdateProdCust +' WHERE ' + condUpdateProdCust + ';');
            WriteLn(fileTXT, 'COMMIT WORK;');
          end;
          if precoPelaMargem then begin
            WriteLn(fileTXT, SQLPrecoPelaMargem);
            WriteLn(fileTXT, 'COMMIT WORK;');
          end;
          //Um comando para cada movimentação de estoque
          for m := 0 to High(sqlUpdateItens) do begin
            WriteLn(fileTXT, sqlUpdateItens[m] +' AND ' + condUpdateItens + ';');
            WriteLn(fileTXT, 'COMMIT WORK;');
          end;
          //Benefício fiscal (CBENEF / CBF_<UF>)
          for cbf in SQLCbenef do begin
            WriteLn(fileTXT, cbf);
            WriteLn(fileTXT, 'COMMIT WORK;');
          end;
        end;
      except
        on e: exception do
        begin
          ShowMessage('Erro TXT: '+e.message);
          status := 0;
          //Arquivo é fechado no finally
          Exit;
        end;
      end;
    finally
      CloseFile(fileTXT);
    end;
  end;
end;

end.
