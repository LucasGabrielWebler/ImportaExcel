unit uFacilitadores;

//Facilitadores da tela principal, criados em tempo de execução (menus, atalhos, barra de status):
//  - Validar planilha (F9): confere todas as linhas sem gravar e lista todos os erros de uma vez
//  - Reconhecer nomes das colunas (Ctrl+R): troca nomes comuns (DESCRICAO, EAN, CIDADE...) pelo nome aceito e sugere os parecidos
//  - Coluna atual: maiúsculas, espaços, acentos, só números, notação científica, preencher vazias, ordenar
//  - Localizar duplicados na coluna atual
//  - Abrir planilha (Ctrl+O), Salvar (Ctrl+S), Ir para a linha (Ctrl+G), arrastar arquivo para a tela
//  - Cabeçalho em vermelho para coluna não reconhecida no tipo de importação

interface

uses
  Winapi.Windows, Winapi.Messages, Winapi.ShellAPI, System.SysUtils, System.Classes, System.IOUtils,
  System.Generics.Collections, System.Generics.Defaults, Vcl.Forms, Vcl.Controls, Vcl.StdCtrls,
  Vcl.ExtCtrls, Vcl.ComCtrls, Vcl.Menus, Vcl.Grids, Vcl.Dialogs, Vcl.Graphics;

procedure InstalaFacilitadores;
//Validação de todas as linhas; mostrar = False só preenche relatorioValidacao (testes)
function ValidarPlanilha(mostrar: Boolean = True): Boolean;
//Cabeçalho reconhecido para o tipo de importação (CUSTOM e sem tipo: sempre reconhecido)
function ColunaReconhecida(tipo, coluna: string): Boolean;
//Nome aceito para um cabeçalho (sinônimo ou nome normalizado); '' se não souber
function NomeSugerido(tipo, coluna: string): string;
function ReconhecerNomesColunas(perguntar: Boolean = True): Integer;
//Ferramentas da coluna (públicas para os testes)
procedure AplicaNaColuna(col, operacao: Integer; valor: string = '');
procedure OrdenaPorColuna(col: Integer; crescente: Boolean);
function LocalizaDuplicados(col: Integer; mostrar: Boolean = True): Integer;

const
  OP_MAIUSCULAS = 1;
  OP_ESPACOS = 2;
  OP_ACENTOS = 3;
  OP_NUMEROS = 4;
  OP_CIENTIFICA = 5;
  OP_PREENCHER = 6;

var
  validacaoConcluida: Boolean;

implementation

uses
  importa_excel, importando, Colunas, uUtil;

type
  TFacilitadores = class(TComponent)
  private
    FStatus: TStatusBar;
    FTimer: TTimer;
    FWndProcOriginal: TWndMethod;
    FHandleArrastar: HWND;
    procedure NovoWndProc(var Msg: TMessage);
    procedure TimerStatus(Sender: TObject);
  public
    procedure ValidarClick(Sender: TObject);
    procedure ReconhecerClick(Sender: TObject);
    procedure AbrirClick(Sender: TObject);
    procedure CaminhoKeyPress(Sender: TObject; var Key: Char);
    procedure SalvarClick(Sender: TObject);
    procedure IrLinhaClick(Sender: TObject);
    procedure ColunaClick(Sender: TObject);
    procedure OrdenarClick(Sender: TObject);
    procedure DuplicadosClick(Sender: TObject);
    procedure LimparDestaqueClick(Sender: TObject);
  end;

var
  fac: TFacilitadores;
  cacheTipo: string;
  cacheColunas: TStringList;

//----------------------------------------------------------------------------
//Relatório (validação e duplicados): lista com "Ir para a linha" e "Salvar"
//----------------------------------------------------------------------------
type
  TFormRelatorio = class(TForm)
  public
    Memo: TMemo;
    procedure IrClick(Sender: TObject);
    procedure SalvarClick(Sender: TObject);
    procedure FecharClick(Sender: TObject);
  end;

procedure TFormRelatorio.IrClick(Sender: TObject);
var
  i, n: Integer;
  s: string;
begin
  //Linha do relatório onde está o cursor; sobe até achar "Linha N"
  i := Memo.Perform(EM_LINEFROMCHAR, Memo.SelStart, 0);
  n := -1;
  while (i >= 0) and (n = -1) do
  begin
    s := Trim(Memo.Lines[i]);
    if Copy(s, 1, 6) = 'Linha ' then
      n := StrToIntDef(Trim(StringReplace(Copy(s, 7, 10), ':', '', [])), -1)
    else if Pos('linhas ', s) > 0 then
    begin
      s := Copy(s, Pos('linhas ', s) + 7, MaxInt);
      if Pos(',', s) > 0 then s := Copy(s, 1, Pos(',', s) - 1);
      n := StrToIntDef(Trim(s), -1);
    end;
    Dec(i);
  end;
  if (n > 0) and (n < frmPrinc.StringGrid1.RowCount) then
  begin
    frmPrinc.StringGrid1.Row := n;
    frmPrinc.StringGrid1.SetFocus;
  end;
end;

procedure TFormRelatorio.SalvarClick(Sender: TObject);
var
  dlg: TSaveDialog;
begin
  dlg := TSaveDialog.Create(Self);
  try
    dlg.Filter := 'Texto (*.txt)|*.txt';
    dlg.DefaultExt := 'txt';
    dlg.FileName := 'relatorio_importaexcel.txt';
    if dlg.Execute then
      Memo.Lines.SaveToFile(dlg.FileName);
  finally
    dlg.Free;
  end;
end;

procedure TFormRelatorio.FecharClick(Sender: TObject);
begin
  Close;
end;

procedure MostraRelatorio(titulo: string; linhas: TStrings);
var
  f: TFormRelatorio;
  p: TPanel;
  b: TButton;
  procedure Botao(caption: string; evento: TNotifyEvent; esquerda: Integer);
  begin
    b := TButton.Create(f);
    b.Parent := p;
    b.Caption := caption;
    b.Width := 130;
    b.Left := esquerda;
    b.Top := 8;
    b.OnClick := evento;
  end;
begin
  f := TFormRelatorio.CreateNew(Application);
  try
    f.Caption := titulo;
    f.Width := 760;
    f.Height := 480;
    f.Position := poOwnerFormCenter;
    p := TPanel.Create(f);
    p.Parent := f;
    p.Align := alBottom;
    p.Height := 42;
    p.BevelOuter := bvNone;
    f.Memo := TMemo.Create(f);
    f.Memo.Parent := f;
    f.Memo.Align := alClient;
    f.Memo.ReadOnly := True;
    f.Memo.ScrollBars := ssBoth;
    f.Memo.WordWrap := False;
    f.Memo.Font.Name := 'Consolas';
    f.Memo.Font.Size := 10;
    f.Memo.Lines.Assign(linhas);
    f.Memo.OnDblClick := f.IrClick;
    Botao('Ir para a linha', f.IrClick, 8);
    Botao('Salvar relatório...', f.SalvarClick, 146);
    Botao('Fechar', f.FecharClick, 284);
    f.ShowModal;
  finally
    f.Free;
  end;
end;

//----------------------------------------------------------------------------
//Colunas reconhecidas e sinônimos
//----------------------------------------------------------------------------
function TipoValido(tipo: string): Boolean;
begin
  Result := (tipo <> '') and (tipo <> 'Tipo de Importação') and (tipo <> 'CUSTOM');
end;

function ColunaReconhecida(tipo, coluna: string): Boolean;
var
  lista: TStringList;
begin
  Result := True;
  if (not TipoValido(tipo)) or (Trim(coluna) = '') then Exit;
  if tipo <> cacheTipo then
  begin
    lista := ColunasAceitas(tipo);
    try
      cacheColunas.Assign(lista);
    finally
      lista.Free;
    end;
    cacheTipo := tipo;
  end;
  Result := cacheColunas.IndexOf(UpperCase(Trim(coluna))) <> -1;
end;

//Maiúsculas, sem acento, espaços/pontos/hífens viram "_"
function Normaliza(s: string): string;
var
  i: Integer;
begin
  s := UpperCase(RemoveAcento(Trim(s)));
  for i := 1 to Length(s) do
    if not CharInSet(s[i], ['A'..'Z', '0'..'9', '_', '<', '>']) then
      s[i] := '_';
  while Pos('__', s) > 0 do
    s := StringReplace(s, '__', '_', [rfReplaceAll]);
  while (s <> '') and (s[1] = '_') do Delete(s, 1, 1);
  while (s <> '') and (s[Length(s)] = '_') do Delete(s, Length(s), 1);
  Result := s;
end;

function Sinonimos(tipo: string): TStringList;
  procedure A(nomes, alvo: string);
  var
    p: TStringList;
    i: Integer;
  begin
    p := TStringList.Create;
    try
      p.Delimiter := ',';
      p.StrictDelimiter := True;
      p.DelimitedText := nomes;
      for i := 0 to p.Count-1 do
        Result.Values[p[i]] := alvo;
    finally
      p.Free;
    end;
  end;
begin
  Result := TStringList.Create;
  //Comuns
  A('CODIGO,COD,ID,CODIGO_INTERNO,COD_INTERNO', 'CODI');
  A('OBSERVACAO,OBSERVACOES,OBSERVACOES_GERAIS', 'OBS');
  A('EMPRESA_CODIGO,COD_EMPRESA,CODIGO_EMPRESA,LOJA', 'EMPR');
  if tipo = 'Produtos' then
  begin
    A('DESCRICAO,PRODUTO,NOME,NOME_PRODUTO,DESCRICAO_PRODUTO,DESC', 'DESCR');
    A('DESCRICAO2,DESCRICAO_2,DESCRICAO_COMPLEMENTAR,DESCRICAO_REDUZIDA,COMPLEMENTO', 'DESCR2');
    A('REFERENCIA,REF,COD_REFERENCIA', 'REFE');
    A('REFERENCIA_ORIGINAL,REF_ORIGINAL,COD_FABRICANTE,CODIGO_FABRICANTE', 'REFE_ORIGINAL');
    A('EAN,GTIN,EAN13,CODIGO_BARRAS,CODIGO_DE_BARRAS,COD_BARRAS,CODBARRAS,BARRAS,COD_BARRA', 'CODI_BARRA');
    A('EAN_TRIBUTAVEL,GTIN_TRIBUTAVEL,CODIGO_BARRAS_COMERCIAL,EAN_COMERCIAL', 'CODI_BARRA_COM');
    A('UNIDADE,UN,UND,UNIDADE_MEDIDA', 'UNID');
    A('GRUPO,GRUPO_PRODUTO', 'GRUP');
    A('SUBGRUPO,SUB_GRUPO_PRODUTO', 'SUB_GRUP');
    A('DEPTO', 'DEPARTAMENTO');
    A('FABRICANTE', 'MARCA');
    A('ESTOQUE,QUANTIDADE,SALDO,ESTOQUE_ATUAL,QTDE,SALDO_ESTOQUE', 'QTD');
    A('ESTOQUE_MINIMO,MINIMO,QTD_MIN,ESTOQUE_MIN', 'QTD_MINIMA');
    A('LOCAL,LOCALIZACAO_ESTOQUE,PRATELEIRA', 'LOCALIZACAO');
    A('FORNECEDOR,COD_FORNECEDOR,CODIGO_FORNECEDOR', 'FORN');
    A('PRECO_CUSTO,CUSTO_COMPRA,VALOR_CUSTO,PRECO_COMPRA', 'CUSTO');
    A('PRECO,PRECO_VENDA,VENDA,VALOR_VENDA,PRECO_VENDA_PRAZO', 'PRECO_PRAZO');
    A('PRECO_A_VISTA,PRECO_VENDA_VISTA,VALOR_VISTA', 'PRECO_VISTA');
    A('MARGEM_LUCRO,MARKUP,LUCRO', 'MARGEM');
    A('PESO_LIQUIDO,PESO', 'PESL');
    A('PESO_BRUTO', 'PESB');
    A('CODIGO_NCM,NCM_SH,CLASSIFICACAO_FISCAL', 'NCM');
    A('CODIGO_CEST', 'CEST');
    A('FATOR,FATOR_CONVERSAO', 'FATOR_CONV');
    A('SITUACAO,STATUS', 'ATIVO');
    A('ALIQUOTA_ICMS,ICMS_ALIQ,ALIQ', 'ALIQ_ICMS');
    A('CODIGO_BENEFICIO,BENEFICIO_FISCAL,CBENEF_SC,COD_BENEF', 'CBENEF');
  end
  else if (tipo = 'Clie/Forn') or (tipo = 'Transportadoras') then
  begin
    A('RAZAO_SOCIAL,RAZAO,NOME_RAZAO,NOME_RAZAO_SOCIAL,CLIENTE,FORNECEDOR,TRANSPORTADORA', 'NOME');
    A('CNPJ_CPF,CPFCNPJ,CNPJCPF,DOCUMENTO,CPF_CGC,CGC_CPF', 'CPF_CNPJ');
    A('CGC', 'CNPJ');
    A('IE,INSCRICAO_ESTADUAL,INSC_ESTADUAL,INSCRICAO,RG_IE,IE_RG', 'INSC');
    A('ENDERECO,LOGRADOURO,RUA,ENDERECO_COMPLETO', 'ENDE');
    A('CIDADE,MUNICIPIO,NOME_CIDADE', 'CIDA');
    A('ESTADO,SIGLA_UF', 'UF');
    A('TELEFONE,FONE1,TELEFONE1,TEL', 'FONE');
    if tipo = 'Clie/Forn' then
    begin
      A('FANTASIA,NOME_FANTASIA', 'NOME_FANT');
      A('COMPLEMENTO', 'COMP');
      A('BAIRRO', 'BAIR');
      A('CELULAR,TELEFONE2,FONE_2,WHATSAPP', 'FONE2');
      A('EMAIL,E_MAIL', 'MAIL');
      A('NASCIMENTO,DATA_NASCIMENTO,DT_NASC,DATA_DE_NASCIMENTO', 'DATA_NASC');
      A('INSCRICAO_PRODUTOR,IE_PRODUTOR', 'INSCR_PRODUTOR');
      A('PONTO_REFERENCIA,REFERENCIA', 'PROX');
      A('TIPO,TIPO_CADASTRO', 'TIPOCAD');
      A('SITUACAO,STATUS', 'ATIVO');
    end
    else begin
      A('E_MAIL,MAIL', 'EMAIL');
      A('CODIGO_CIDADE,COD_CIDADE,CODIGO_IBGE,IBGE', 'CODI_CIDA');
      A('SITUACAO,STATUS', 'ATIVO');
    end;
  end
  else if (tipo = 'Títulos a Pagar') or (tipo = 'Títulos a Receber') then
  begin
    if tipo = 'Títulos a Pagar' then
      A('FORNECEDOR,COD_FORNECEDOR,CODIGO_FORNECEDOR', 'FORN')
    else
      A('CLIENTE,COD_CLIENTE,CODIGO_CLIENTE', 'CLIE');
    A('EMISSAO,DATA_EMISSAO,DT_EMISSAO', 'DATA');
    A('VENCIMENTO,DATA_VENCIMENTO,DT_VENCIMENTO,DT_VENC', 'VENC');
    A('VALOR,VALOR_ORIGINAL,VALOR_TITULO', 'VALO');
    A('SALDO,VALOR_ABERTO,SALDO_DEVEDOR,VALOR_EM_ABERTO', 'SALD');
    A('HISTORICO,DESCRICAO', 'HIST');
    A('PAGAMENTO,DATA_PAGAMENTO,DT_PAGAMENTO,RECEBIMENTO,DATA_RECEBIMENTO', 'DATA_BAIXA');
  end
  else if (tipo = 'Grupos') or (tipo = 'SubGrupos') or (tipo = 'Marcas') then
    A('DESCRICAO,NOME,GRUPO,SUBGRUPO,MARCA', 'DESCR')
  else if tipo = 'Grades' then
  begin
    A('PRODUTO,COD_PRODUTO,CODIGO_PRODUTO', 'PROD');
    A('TAMANHO,TAM', 'LINHA');
    A('COR', 'COLUNA');
    A('ESTOQUE,QUANTIDADE,QTDE,SALDO', 'QTD');
  end;
end;

function NomeSugerido(tipo, coluna: string): string;
var
  s: TStringList;
  n: string;
begin
  Result := '';
  if not TipoValido(tipo) then Exit;
  n := Normaliza(coluna);
  if n = '' then Exit;
  if ColunaReconhecida(tipo, n) then
  begin
    if n <> UpperCase(Trim(coluna)) then Result := n;
    Exit;
  end;
  s := Sinonimos(tipo);
  try
    n := s.Values[n];
    if (n <> '') and ColunaReconhecida(tipo, n) then Result := n;
  finally
    s.Free;
  end;
end;

//Quantidade de letras diferentes entre dois nomes (Levenshtein)
function Distancia(a, b: string): Integer;
var
  ant, atu: array of Integer;
  i, j, custo: Integer;
begin
  SetLength(ant, Length(b)+1);
  SetLength(atu, Length(b)+1);
  for j := 0 to Length(b) do ant[j] := j;
  for i := 1 to Length(a) do
  begin
    atu[0] := i;
    for j := 1 to Length(b) do
    begin
      if a[i] = b[j] then custo := 0 else custo := 1;
      atu[j] := ant[j-1] + custo;
      if ant[j] + 1 < atu[j] then atu[j] := ant[j] + 1;
      if atu[j-1] + 1 < atu[j] then atu[j] := atu[j-1] + 1;
    end;
    for j := 0 to Length(b) do ant[j] := atu[j];
  end;
  Result := ant[Length(b)];
end;

//Nome aceito parecido com o digitado (CODI_BARRA67, DESCRI, CODIGO_BARAS); '' se não achar ou se houver dúvida
function NomeParecido(tipo, coluna: string): string;
var
  s: TStringList;
  n, semNumero: string;
  i, menor: Integer;
  empate: Boolean;

  procedure Compara(nome, alvo: string);
  var
    d: Integer;
  begin
    if (Length(nome) < 4) or (Pos('CBF_', nome) = 1) then Exit;
    d := Distancia(n, nome);
    if d < menor then
    begin
      menor := d;
      Result := alvo;
      empate := False;
    end
    else if (d = menor) and (Result <> alvo) then
      empate := True;
  end;
begin
  Result := '';
  if not TipoValido(tipo) then Exit;
  n := Normaliza(coluna);
  //Números sobrando no fim do nome
  semNumero := n;
  while (semNumero <> '') and CharInSet(semNumero[Length(semNumero)], ['0'..'9', '_']) do
    Delete(semNumero, Length(semNumero), 1);
  if (semNumero <> n) and (Length(semNumero) >= 3) then
  begin
    if ColunaReconhecida(tipo, semNumero) then Exit(semNumero);
    Result := NomeSugerido(tipo, semNumero);
    if Result <> '' then Exit;
  end;
  if Length(n) < 4 then Exit;
  //Erro de digitação: 1 letra de diferença (2 nos nomes com 9 letras ou mais)
  if Length(n) >= 9 then menor := 3 else menor := 2;
  empate := False;
  ColunaReconhecida(tipo, n); //atualiza cacheColunas para o tipo
  for i := 0 to cacheColunas.Count-1 do
    Compara(cacheColunas[i], cacheColunas[i]);
  s := Sinonimos(tipo);
  try
    for i := 0 to s.Count-1 do
      if ColunaReconhecida(tipo, s.ValueFromIndex[i]) then
        Compara(s.Names[i], s.ValueFromIndex[i]);
  finally
    s.Free;
  end;
  if empate then Result := '';
end;

//perguntar = False troca só os nomes certos, sem os parecidos (testes)
function ReconhecerNomesColunas(perguntar: Boolean): Integer;
var
  i, resp: Integer;
  tipo, nome, novo, certos, parecidos, semNome, msg: string;
  novos, incertos: TStringList;

  //Não repete uma coluna que já existe na planilha ou que outra coluna já recebeu
  function Livre(n: string): Boolean;
  begin
    Result := (BuscaColuna(frmPrinc.StringGrid1, n) = -1) and (novos.IndexOf(n) = -1) and (incertos.IndexOf(n) = -1);
  end;
begin
  Result := 0;
  tipo := frmPrinc.SelectImport.Text;
  if not TipoValido(tipo) then
  begin
    ShowMessage('Selecione um tipo de importação (exceto CUSTOM) para reconhecer os nomes das colunas.');
    Exit;
  end;
  novos := TStringList.Create;
  incertos := TStringList.Create;
  try
    certos := '';
    parecidos := '';
    semNome := '';
    //Nomes conhecidos (EAN, Descrição, Razão Social...)
    for i := 1 to frmPrinc.StringGrid1.ColCount-1 do
    begin
      novos.Add('');
      incertos.Add('');
      nome := frmPrinc.StringGrid1.Cells[i,0];
      if ColunaReconhecida(tipo, nome) then Continue;
      novo := NomeSugerido(tipo, nome);
      if (novo = '') or (not Livre(novo)) then Continue;
      novos[i-1] := novo;
      certos := certos + '   ' + nome + '  ->  ' + novo + sLineBreak;
    end;
    //Nomes parecidos e colunas sem sugestão
    for i := 1 to frmPrinc.StringGrid1.ColCount-1 do
    begin
      nome := frmPrinc.StringGrid1.Cells[i,0];
      if ColunaReconhecida(tipo, nome) or (novos[i-1] <> '') then Continue;
      novo := NomeSugerido(tipo, nome);
      if novo = '' then
      begin
        novo := NomeParecido(tipo, nome);
        if (novo <> '') and Livre(novo) then
        begin
          incertos[i-1] := novo;
          parecidos := parecidos + '   ' + nome + '  ->  ' + novo + sLineBreak;
          Continue;
        end;
      end;
      semNome := semNome + '   ' + nome;
      if novo <> '' then semNome := semNome + '  (seria ' + novo + ', que já existe na planilha)';
      semNome := semNome + sLineBreak;
    end;

    if perguntar and (certos = '') and (parecidos = '') then
    begin
      if semNome = '' then
        ShowMessage('Todas as colunas da planilha já estão com o nome certo para ' + tipo + '.')
      else
        ShowMessage('Não encontrei o nome certo para estas colunas:' + sLineBreak + sLineBreak + semNome + sLineBreak +
                    'Elas não serão importadas. Para corrigir, dê dois cliques no nome da coluna e digite o nome certo.' + sLineBreak +
                    'Os nomes aceitos estão em Carregar > Colunas.');
      Exit;
    end;

    if perguntar then
    begin
      msg := '';
      if certos <> '' then
        msg := msg + 'Nomes encontrados:' + sLineBreak + certos + sLineBreak;
      if parecidos <> '' then
        msg := msg + 'Nomes parecidos (confira antes de trocar):' + sLineBreak + parecidos + sLineBreak;
      if semNome <> '' then
        msg := msg + 'Sem sugestão (não serão importadas):' + sLineBreak + semNome + sLineBreak;
      msg := msg + 'Trocar os nomes? Ctrl+Z desfaz.';
      if (certos <> '') and (parecidos <> '') then
      begin
        resp := Mensagem(msg, mtConfirmation, [mbYes, mbNo, mbCancel], ['Trocar todos', 'Sem os parecidos', 'Cancelar'], 'Reconhecer nomes das colunas');
        if (resp <> mrYes) and (resp <> mrNo) then Exit;
      end
      else begin
        resp := Mensagem(msg, mtConfirmation, [mbYes, mbCancel], ['Trocar', 'Cancelar'], 'Reconhecer nomes das colunas');
        if resp <> mrYes then Exit;
      end;
      if resp = mrYes then
        for i := 0 to novos.Count-1 do
          if incertos[i] <> '' then novos[i] := incertos[i];
    end
    else if certos = '' then
      Exit;

    frmPrinc.StringGridToArray(frmPrinc.StringGrid1);
    for i := 1 to frmPrinc.StringGrid1.ColCount-1 do
      if novos[i-1] <> '' then
      begin
        frmPrinc.StringGrid1.Cells[i,0] := novos[i-1];
        Inc(Result);
      end;
    for i := 0 to frmPrinc.StringGrid1.ColCount-1 do
      AutoSizeCol(frmPrinc.StringGrid1, i);
  finally
    novos.Free;
    incertos.Free;
  end;
end;

//----------------------------------------------------------------------------
//Validação de todas as linhas
//----------------------------------------------------------------------------
function ValidarPlanilha(mostrar: Boolean): Boolean;
var
  destino, arq, tipo, linhaInicial: string;
  txt: TStringList;
  inicio, total: Integer;
begin
  Result := False;
  tipo := frmPrinc.SelectImport.Text;
  if tipo = 'Tipo de Importação' then
  begin
    ShowMessage('Selecione um tipo de Importação.');
    Exit;
  end;
  if tipo = 'CUSTOM' then
  begin
    ShowMessage('A validação não está disponível para a importação CUSTOM.');
    Exit;
  end;
  if frmPrinc.StringGrid1.RowCount < 2 then
  begin
    ShowMessage('Carregue uma planilha para validar.');
    Exit;
  end;

  //A importação roda em modo script num arquivo temporário: nada é gravado na base
  arq := TPath.Combine(TPath.GetTempPath, 'ImportaExcel_validacao_' + IntToStr(GetCurrentProcessId) + '.sql');
  if FileExists(arq) then DeleteFile(arq);
  destino := frmPrinc.DBPath.Text;
  //A importação muda a linha inicial (linha do erro); a validação não
  linhaInicial := frmPrinc.StartLine.Text;
  relatorioValidacao.Clear;
  linhasInvalidas.Clear;
  validacaoConcluida := False;
  validando := True;
  frmPrinc.DBPath.Text := arq;
  try
    frmPrinc.ButImportClick(nil);
  finally
    validando := False;
    frmPrinc.DBPath.Text := destino;
    frmPrinc.StartLine.Text := linhaInicial;
    if FileExists(arq) then DeleteFile(arq);
    frmImportando.Encerra;
  end;
  frmPrinc.StringGrid1.Invalidate;

  inicio := StrToIntDef(frmPrinc.StartLine.Text, 1);
  total := frmPrinc.StringGrid1.RowCount - inicio;
  txt := TStringList.Create;
  try
    if not validacaoConcluida then
    begin
      txt.Add('A validação não foi concluída (cancelada ou interrompida por um aviso).');
      if linhasInvalidas.Count > 0 then
        txt.Add('Até o ponto em que parou, ' + IntToStr(linhasInvalidas.Count) + ' linha(s) com erro:');
    end
    else if linhasInvalidas.Count = 0 then
      txt.Add('Nenhum erro encontrado em ' + IntToStr(total) + ' linha(s) de ' + tipo + '.')
    else
      txt.Add(IntToStr(linhasInvalidas.Count) + ' de ' + IntToStr(total) + ' linha(s) com erro (' + tipo + ').' +
              ' As linhas ficam destacadas na planilha.');
    txt.Add('');
    txt.AddStrings(relatorioValidacao);
    if mostrar then
    begin
      if (linhasInvalidas.Count = 0) and validacaoConcluida then
        Mensagem(txt[0] + sLineBreak + sLineBreak + 'Nada foi gravado: esta foi apenas a validação.',
                 mtInformation, [mbOK], ['OK'], 'Validar planilha')
      else
        MostraRelatorio('Validar planilha - ' + tipo, txt);
    end;
    relatorioValidacao.Assign(txt);
  finally
    txt.Free;
  end;
  Result := validacaoConcluida and (linhasInvalidas.Count = 0);
end;

//----------------------------------------------------------------------------
//Ferramentas da coluna
//----------------------------------------------------------------------------
function SoDigitos(s: string): string;
var
  i: Integer;
begin
  Result := '';
  for i := 1 to Length(s) do
    if CharInSet(s[i], ['0'..'9']) then Result := Result + s[i];
end;

//"7,89123456789E+12" / "7.89E12" -> "7891234567890" (só quando é número em notação científica)
function SemCientifica(s: string): string;
var
  t: string;
  v: Extended;
  fs: TFormatSettings;
begin
  Result := s;
  t := UpperCase(Trim(s));
  if (Pos('E', t) < 2) or (t = '') then Exit;
  t := StringReplace(t, ',', '.', [rfReplaceAll]);
  fs := TFormatSettings.Create;
  fs.DecimalSeparator := '.';
  fs.ThousandSeparator := #0;
  if TryStrToFloat(t, v, fs) then
    Result := FormatFloat('0', v, fs);
end;

procedure AplicaNaColuna(col, operacao: Integer; valor: string);
var
  i: Integer;
  s: string;
  g: TStringGrid;
begin
  g := frmPrinc.StringGrid1;
  if (col < 1) or (col >= g.ColCount) then Exit;
  frmPrinc.StringGridToArray(g);
  for i := 1 to g.RowCount-1 do
  begin
    s := g.Cells[col,i];
    case operacao of
      OP_MAIUSCULAS: s := AnsiUpperCase(s);
      OP_ESPACOS:
        begin
          s := Trim(StringReplace(s, #9, ' ', [rfReplaceAll]));
          while Pos('  ', s) > 0 do s := StringReplace(s, '  ', ' ', [rfReplaceAll]);
        end;
      OP_ACENTOS: s := RemoveAcento(s);
      OP_NUMEROS: s := SoDigitos(s);
      OP_CIENTIFICA: s := SemCientifica(s);
      OP_PREENCHER: if Trim(s) = '' then s := valor;
    end;
    g.Cells[col,i] := s;
  end;
  AutoSizeCol(g, col);
end;

//Número simples (inteiro ou com uma vírgula/ponto decimal)
function ComoNumero(s: string; out v: Extended): Boolean;
var
  fs: TFormatSettings;
begin
  fs := TFormatSettings.Create;
  fs.DecimalSeparator := '.';
  fs.ThousandSeparator := #0;
  s := StringReplace(Trim(s), ',', '.', [rfReplaceAll]);
  Result := (s <> '') and TryStrToFloat(s, v, fs);
end;

function ComparaValores(a, b: string): Integer;
var
  x, y: Extended;
begin
  a := Trim(a);
  b := Trim(b);
  //Vazias por último
  if (a = '') or (b = '') then
  begin
    if a = b then Result := 0 else if a = '' then Result := 1 else Result := -1;
    Exit;
  end;
  if ComoNumero(a, x) and ComoNumero(b, y) then
  begin
    if x < y then Result := -1 else if x > y then Result := 1 else Result := 0;
  end
  else
    Result := AnsiCompareText(a, b);
end;

//> 0 quando a deve ficar depois de b (vazias sempre no fim)
function Ordem(a, b: string; crescente: Boolean): Integer;
begin
  if (Trim(a) = '') or (Trim(b) = '') then
    Result := ComparaValores(a, b)
  else if crescente then
    Result := ComparaValores(a, b)
  else
    Result := ComparaValores(b, a);
end;

procedure OrdenaPorColuna(col: Integer; crescente: Boolean);
var
  g: TStringGrid;
  linhas: TList<TArray<string>>;
  i, j: Integer;
  r: TArray<string>;
begin
  g := frmPrinc.StringGrid1;
  if (col < 1) or (col >= g.ColCount) or (g.RowCount < 3) then Exit;
  frmPrinc.StringGridToArray(g);
  linhas := TList<TArray<string>>.Create;
  try
    for i := 1 to g.RowCount-1 do
    begin
      SetLength(r, g.ColCount);
      for j := 0 to g.ColCount-1 do r[j] := g.Cells[j,i];
      linhas.Add(r);
    end;
    //Ordenação estável (inserção) para manter a ordem das linhas iguais
    for i := 1 to linhas.Count-1 do
    begin
      r := linhas[i];
      j := i - 1;
      while (j >= 0) and (Ordem(linhas[j][col], r[col], crescente) > 0) do
      begin
        linhas[j+1] := linhas[j];
        Dec(j);
      end;
      linhas[j+1] := r;
    end;
    for i := 0 to linhas.Count-1 do
    begin
      for j := 1 to g.ColCount-1 do g.Cells[j,i+1] := linhas[i][j];
      g.Cells[0,i+1] := IntToStr(i+1);
    end;
  finally
    linhas.Free;
  end;
  linhasInvalidas.Clear;
  g.Invalidate;
end;

function LocalizaDuplicados(col: Integer; mostrar: Boolean): Integer;
var
  g: TStringGrid;
  mapa: TDictionary<string, string>;
  ordem: TStringList;
  i, j: Integer;
  v, lin: string;
  txt, nums: TStringList;
begin
  Result := 0;
  g := frmPrinc.StringGrid1;
  if (col < 1) or (col >= g.ColCount) then Exit;
  mapa := TDictionary<string, string>.Create;
  ordem := TStringList.Create;
  txt := TStringList.Create;
  try
    for i := 1 to g.RowCount-1 do
    begin
      v := AnsiUpperCase(Trim(g.Cells[col,i]));
      if v = '' then Continue;
      if mapa.TryGetValue(v, lin) then
        mapa[v] := lin + ', ' + IntToStr(i)
      else begin
        mapa.Add(v, IntToStr(i));
        ordem.Add(v);
      end;
    end;
    linhasInvalidas.Clear;
    for i := 0 to ordem.Count-1 do
    begin
      lin := mapa[ordem[i]];
      if Pos(',', lin) = 0 then Continue;
      Inc(Result);
      txt.Add(ordem[i] + '  ->  linhas ' + lin);
      nums := TStringList.Create;
      try
        nums.CommaText := StringReplace(lin, ' ', '', [rfReplaceAll]);
        for j := 0 to nums.Count-1 do linhasInvalidas.Add(nums[j]);
      finally
        nums.Free;
      end;
    end;
    g.Invalidate;
    if not mostrar then Exit;
    if Result = 0 then
      ShowMessage('Nenhum valor repetido na coluna ' + g.Cells[col,0] + '.')
    else begin
      txt.Insert(0, IntToStr(Result) + ' valor(es) repetido(s) na coluna ' + g.Cells[col,0] +
                 ' (' + IntToStr(linhasInvalidas.Count) + ' linhas destacadas na planilha):');
      txt.Insert(1, '');
      MostraRelatorio('Duplicados - ' + g.Cells[col,0], txt);
    end;
  finally
    mapa.Free;
    ordem.Free;
    txt.Free;
  end;
end;

//----------------------------------------------------------------------------
//Eventos dos menus
//----------------------------------------------------------------------------
procedure TFacilitadores.ValidarClick(Sender: TObject);
begin
  ValidarPlanilha(True);
end;

procedure TFacilitadores.ReconhecerClick(Sender: TObject);
begin
  ReconhecerNomesColunas(True);
end;

procedure TFacilitadores.AbrirClick(Sender: TObject);
begin
  if frmPrinc.opnDadosOrigem.Execute then
    frmPrinc.CarregaOrigem(frmPrinc.opnDadosOrigem.FileName);
end;

//Enter no caminho da planilha (digitado ou colado) carrega o arquivo
procedure TFacilitadores.CaminhoKeyPress(Sender: TObject; var Key: Char);
var
  arq: string;
begin
  if Key <> #13 then Exit;
  Key := #0;
  //"Copiar como caminho" do Windows vem entre aspas
  arq := Trim(StringReplace(frmPrinc.FilePath.Text, '"', '', [rfReplaceAll]));
  if not FileExists(arq) then
  begin
    ShowMessage('Arquivo não encontrado: ' + arq);
    Exit;
  end;
  frmPrinc.CarregaOrigem(arq);
end;

procedure TFacilitadores.SalvarClick(Sender: TObject);
begin
  frmPrinc.btnSalvarClick(nil);
end;

procedure TFacilitadores.IrLinhaClick(Sender: TObject);
var
  s: string;
  n: Integer;
begin
  s := '';
  if not InputQuery('Ir para a linha', 'Número da linha (1 a ' + IntToStr(frmPrinc.StringGrid1.RowCount-1) + '):', s) then Exit;
  n := StrToIntDef(Trim(s), -1);
  if (n < 1) or (n >= frmPrinc.StringGrid1.RowCount) then
  begin
    ShowMessage('Linha inválida.');
    Exit;
  end;
  frmPrinc.StringGrid1.Row := n;
  frmPrinc.StringGrid1.SetFocus;
end;

procedure TFacilitadores.ColunaClick(Sender: TObject);
var
  col: Integer;
  v: string;
begin
  col := frmPrinc.StringGrid1.Col;
  if col < 1 then
  begin
    ShowMessage('Selecione uma célula da coluna.');
    Exit;
  end;
  v := '';
  if TMenuItem(Sender).Tag = OP_PREENCHER then
    if not InputQuery('Preencher vazias', 'Valor para as células vazias da coluna ' + frmPrinc.StringGrid1.Cells[col,0] + ':', v) then
      Exit;
  AplicaNaColuna(col, TMenuItem(Sender).Tag, v);
end;

procedure TFacilitadores.OrdenarClick(Sender: TObject);
begin
  if frmPrinc.StringGrid1.Col < 1 then
  begin
    ShowMessage('Selecione uma célula da coluna.');
    Exit;
  end;
  OrdenaPorColuna(frmPrinc.StringGrid1.Col, TMenuItem(Sender).Tag = 1);
end;

procedure TFacilitadores.DuplicadosClick(Sender: TObject);
begin
  if frmPrinc.StringGrid1.Col < 1 then
  begin
    ShowMessage('Selecione uma célula da coluna.');
    Exit;
  end;
  LocalizaDuplicados(frmPrinc.StringGrid1.Col);
end;

procedure TFacilitadores.LimparDestaqueClick(Sender: TObject);
begin
  linhasInvalidas.Clear;
  frmPrinc.StringGrid1.Invalidate;
end;

//Arquivo arrastado para a tela: planilha (xls, xlsx, csv) carrega; base (fdb) ou script (sql, txt) vira destino
procedure TFacilitadores.NovoWndProc(var Msg: TMessage);
var
  buf: array[0..MAX_PATH] of Char;
  arq, ext: string;
begin
  if Msg.Msg = WM_DROPFILES then
  begin
    DragQueryFile(HDROP(Msg.WParam), 0, buf, MAX_PATH);
    DragFinish(HDROP(Msg.WParam));
    arq := buf;
    ext := LowerCase(ExtractFileExt(arq));
    if (ext = '.xls') or (ext = '.xlsx') or (ext = '.csv') then
      frmPrinc.CarregaOrigem(arq)
    else if (ext = '.fdb') or (ext = '.sql') or (ext = '.txt') then
    begin
      frmPrinc.conDestino.Connected := False;
      frmPrinc.DBPath.Text := arq;
      frmPrinc.conDestino.Params.Values['DataBase'] := arq;
    end
    else
      ShowMessage('Arraste uma planilha (.xls, .xlsx, .csv) ou o destino (.fdb, .sql, .txt).');
    Msg.Result := 0;
    Exit;
  end;
  FWndProcOriginal(Msg);
end;

//Barra de status e registro do arrastar (a janela pode ser recriada ao trocar o tema)
procedure TFacilitadores.TimerStatus(Sender: TObject);
var
  g: TStringGrid;
  s: string;
  i: Integer;
begin
  if frmPrinc.HandleAllocated and (frmPrinc.Handle <> FHandleArrastar) then
  begin
    FHandleArrastar := frmPrinc.Handle;
    DragAcceptFiles(FHandleArrastar, True);
  end;
  g := frmPrinc.StringGrid1;
  FStatus.Panels[0].Text := 'Linhas: ' + IntToStr(g.RowCount-1);
  FStatus.Panels[1].Text := 'Colunas: ' + IntToStr(g.ColCount-1);
  if (g.Col >= 1) and (g.Row >= 1) then
    FStatus.Panels[2].Text := 'Linha ' + IntToStr(g.Row) + ' / ' + g.Cells[g.Col,0]
  else
    FStatus.Panels[2].Text := '';
  s := '';
  if TipoValido(frmPrinc.SelectImport.Text) then
  begin
    for i := 1 to g.ColCount-1 do
      if (Trim(g.Cells[i,0]) <> '') and not ColunaReconhecida(frmPrinc.SelectImport.Text, g.Cells[i,0]) then
        s := s + ' ' + g.Cells[i,0];
    if s <> '' then s := 'Não reconhecidas:' + s + '  (Ctrl+R)';
  end;
  if linhasInvalidas.Count > 0 then
    s := IntToStr(linhasInvalidas.Count) + ' linha(s) destacada(s)   ' + s;
  FStatus.Panels[3].Text := s;
end;

//----------------------------------------------------------------------------
//Instalação dos menus, atalhos e barra de status
//----------------------------------------------------------------------------
procedure InstalaFacilitadores;
var
  editar, carregar, coluna, item: TMenuItem;
  function Novo(pai: TMenuItem; caption: string; evento: TNotifyEvent; atalho: TShortCut = 0; tag: Integer = 0): TMenuItem;
  begin
    Result := TMenuItem.Create(frmPrinc);
    Result.Caption := caption;
    Result.OnClick := evento;
    Result.Tag := tag;
    Result.ShortCut := atalho;
    pai.Add(Result);
  end;
  procedure Separador(pai: TMenuItem);
  begin
    Novo(pai, '-', nil);
  end;
begin
  if fac <> nil then Exit;
  fac := TFacilitadores.Create(frmPrinc);
  carregar := frmPrinc.mnuCabecalho.Parent;
  editar := frmPrinc.mnuProcurar.Parent;

  //Carregar
  Separador(carregar);
  Novo(carregar, 'Abrir planilha...', fac.AbrirClick, ShortCut(Ord('O'), [ssCtrl]));
  Novo(carregar, 'Salvar planilha...', fac.SalvarClick, ShortCut(Ord('S'), [ssCtrl]));
  Novo(carregar, 'Reconhecer nomes das colunas', fac.ReconhecerClick, ShortCut(Ord('R'), [ssCtrl]));

  //Editar
  Separador(editar);
  Novo(editar, 'Validar planilha (sem gravar)', fac.ValidarClick, ShortCut(VK_F9, []));
  Novo(editar, 'Ir para a linha...', fac.IrLinhaClick, ShortCut(Ord('G'), [ssCtrl]));
  coluna := Novo(editar, 'Coluna atual', nil);
  Novo(coluna, 'MAIÚSCULAS', fac.ColunaClick, 0, OP_MAIUSCULAS);
  Novo(coluna, 'Tirar espaços extras', fac.ColunaClick, 0, OP_ESPACOS);
  Novo(coluna, 'Remover acentos', fac.ColunaClick, 0, OP_ACENTOS);
  Novo(coluna, 'Somente números (CPF, CNPJ, CEP, fone, NCM)', fac.ColunaClick, 0, OP_NUMEROS);
  Novo(coluna, 'Corrigir notação científica (7,89E+12)', fac.ColunaClick, 0, OP_CIENTIFICA);
  Novo(coluna, 'Preencher células vazias...', fac.ColunaClick, 0, OP_PREENCHER);
  Separador(coluna);
  Novo(coluna, 'Ordenar planilha por esta coluna (A-Z / 0-9)', fac.OrdenarClick, 0, 1);
  Novo(coluna, 'Ordenar planilha por esta coluna (Z-A / 9-0)', fac.OrdenarClick, 0, 2);
  Separador(coluna);
  Novo(coluna, 'Localizar valores duplicados', fac.DuplicadosClick, ShortCut(Ord('U'), [ssCtrl]));
  item := Novo(editar, 'Limpar destaque das linhas', fac.LimparDestaqueClick);
  item.Hint := 'Remove o destaque das linhas com erro ou duplicadas';

  //Barra de status
  fac.FStatus := TStatusBar.Create(frmPrinc);
  fac.FStatus.Parent := frmPrinc;
  fac.FStatus.Align := alBottom;
  with fac.FStatus.Panels.Add do Width := 110;
  with fac.FStatus.Panels.Add do Width := 110;
  with fac.FStatus.Panels.Add do Width := 220;
  fac.FStatus.Panels.Add;
  fac.FTimer := TTimer.Create(fac);
  fac.FTimer.Interval := 400;
  fac.FTimer.OnTimer := fac.TimerStatus;

  frmPrinc.FilePath.OnKeyPress := fac.CaminhoKeyPress;

  //Arrastar arquivo para a tela
  fac.FWndProcOriginal := frmPrinc.WindowProc;
  frmPrinc.WindowProc := fac.NovoWndProc;
end;

initialization
  cacheColunas := TStringList.Create;

finalization
  cacheColunas.Free;

end.
