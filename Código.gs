/**
 * BACKEND DA LOJA VIRTUAL INTEGRADA AO APPSHEET
 * Lê/Grava: tbCliente, tbProduto, tbVia, tbPedido, tbCarrinho, tbVendedor
 */

const PASTA_IMAGENS_ID = '15Nm3azetXJZKFNmvJclOL9fucw9qYG08';

function responderJson(dados) {
  return ContentService
    .createTextOutput(JSON.stringify(dados))
    .setMimeType(ContentService.MimeType.JSON);
}

function executarAcaoApi(acao, params) {
  switch (acao) {
    case 'autenticarCliente':
      return autenticarCliente(params.cnpj, params.senha);
    case 'carregarDadosLoja':
      return carregarDadosLoja();
    case 'finalizarPedidoLoja':
      return finalizarPedidoLoja(params.payload);
    case 'buscarPedidosCliente':
      return buscarPedidosCliente(params.idCliente);
    default:
      return { sucesso: false, mensagem: 'Ação inválida: ' + acao };
  }
}

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  if (!params.acao) {
    return responderJson({ online: true, servico: 'Portal de Pedidos B2B API' });
  }
  return responderJson(executarAcaoApi(params.acao, params));
}

function doPost(e) {
  try {
    const corpo = (e && e.postData && e.postData.contents) ? JSON.parse(e.postData.contents) : {};
    return responderJson(executarAcaoApi(corpo.acao, corpo));
  } catch (err) {
    return responderJson({ sucesso: false, mensagem: 'Erro na requisição: ' + err.message });
  }
}

function limparCNPJ(cnpj) {
  return String(cnpj || '').replace(/\D/g, '');
}

/**
 * Converte valores numéricos vindos da planilha/frontend (ex.: "5,5%" ou "12,50") com segurança
 */
function paraNumero(valor) {
  if (typeof valor === 'number') return isNaN(valor) ? 0 : valor;
  const limpo = String(valor || '')
    .replace('%', '')
    .replace('R$', '')
    .replace(/\s+/g, '')
    .replace(',', '.');
  const num = parseFloat(limpo);
  return isNaN(num) ? 0 : num;
}

/**
 * Retorna o próximo número sequencial (último número + 1) para a aba informada
 * Ex.: tbCliente -> idCliente, tbPedido -> idPedido, tbCarrinho -> idCarrinho
 */
function proximoIdSequencial(nomeAba, colunaId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(nomeAba);
  if (!sheet) return 1;

  const dados = sheet.getDataRange().getValues();
  if (dados.length < 2) return 1;

  const cabecalhos = dados[0].map(h => String(h).trim());
  const idxCol = cabecalhos.indexOf(colunaId);
  if (idxCol === -1) return 1;

  let maiorNumero = 0;
  for (let i = 1; i < dados.length; i++) {
    const val = String(dados[i][idxCol] || '').trim();
    const num = parseInt(val.replace(/\D/g, ''), 10);
    if (!isNaN(num) && num > maiorNumero) {
      maiorNumero = num;
    }
  }
  return maiorNumero + 1;
}

/**
 * Converte índice de coluna (base 1) para letra da planilha (ex.: 5 -> E, 8 -> H)
 */
function indiceParaLetraColuna(indiceBase1) {
  let letra = '';
  let temp = indiceBase1;
  while (temp > 0) {
    const resto = (temp - 1) % 26;
    letra = String.fromCharCode(65 + resto) + letra;
    temp = Math.floor((temp - 1) / 26);
  }
  return letra;
}

/**
 * Busca o nome do vendedor na aba tbVendedor (quando existir)
 */
function buscarNomeVendedor(idOuNomeVendedor) {
  const ref = String(idOuNomeVendedor || '').trim();
  if (!ref) return '';

  try {
    const vendedores = lerTabela('tbVendedor');
    const encontrado = vendedores.find(v =>
      String(v.idVendedor || v.ID || v.codigo || '').trim() === ref ||
      String(v.vendedor || v.nome || v.Nome || '').trim().toLowerCase() === ref.toLowerCase()
    );
    if (encontrado) {
      return encontrado.vendedor || encontrado.nome || encontrado.Nome || ref;
    }
  } catch (e) {
    // Se não houver aba tbVendedor, mantém o valor do campo do cliente
  }
  return ref;
}

function lerTabela(nomeAba) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(nomeAba);
  if (!sheet) throw new Error('Aba não encontrada: ' + nomeAba);

  const dados = sheet.getDataRange().getValues();
  if (dados.length < 2) return [];

  const cabecalhos = dados[0].map(h => String(h).trim());
  const linhas = [];

  for (let i = 1; i < dados.length; i++) {
    const obj = {};
    for (let j = 0; j < cabecalhos.length; j++) {
      obj[cabecalhos[j]] = dados[i][j];
    }
    linhas.push(obj);
  }
  return linhas;
}

function mapearPastaProdutoImages() {
  const mapaExato = {};
  const arquivosLista = [];

  function lerArquivosDaPasta(pasta) {
    const files = pasta.getFiles();
    while (files.hasNext()) {
      const f = files.next();
      const nomeLower = f.getName().toLowerCase().trim();
      if (!mapaExato[nomeLower]) {
        mapaExato[nomeLower] = f;
      }
      arquivosLista.push({
        nome: nomeLower,
        arquivo: f
      });
    }

    const subFolders = pasta.getFolders();
    while (subFolders.hasNext()) {
      lerArquivosDaPasta(subFolders.next());
    }
  }

  try {
    const pastaAlvo = DriveApp.getFolderById(PASTA_IMAGENS_ID);
    lerArquivosDaPasta(pastaAlvo);
  } catch (e) {
    Logger.log('Erro ao abrir a pasta de imagens: ' + e.message);
  }

  return { mapaExato: mapaExato, arquivosLista: arquivosLista };
}

function blobParaDataUrl(arquivo) {
  const blob = arquivo.getBlob();
  const mime = blob.getContentType() || 'image/jpeg';
  const base64 = Utilities.base64Encode(blob.getBytes());
  return 'data:' + mime + ';base64,' + base64;
}

function resolverImagemProduto(produto, indicePasta, cache) {
  const raw = String(produto.imagem || '').trim();
  if (!raw) return '';

  if (/^https?:\/\//i.test(raw)) {
    return raw;
  }

  const nomeArquivo = raw.split('/').pop().split('\\').pop().trim().toLowerCase();
  if (!nomeArquivo) return '';

  const chaveCache = 'img_pasta_v1_' + String(produto.idProduto || '') + '_' + nomeArquivo;
  const emCache = cache.get(chaveCache);
  if (emCache) return emCache;

  let arquivoEncontrado = indicePasta.mapaExato[nomeArquivo] || null;

  if (!arquivoEncontrado && produto.idProduto) {
    const prefixo = String(produto.idProduto).trim().toLowerCase() + '.imagem.';
    const matchPrefixo = indicePasta.arquivosLista.find(item => item.nome.startsWith(prefixo));
    if (matchPrefixo) {
      arquivoEncontrado = matchPrefixo.arquivo;
    }
  }

  if (!arquivoEncontrado) return '';

  try {
    const dataUrl = blobParaDataUrl(arquivoEncontrado);
    if (dataUrl.length < 95000) {
      cache.put(chaveCache, dataUrl, 21600);
    }
    return dataUrl;
  } catch (e) {
    Logger.log('Erro ao converter imagem ' + nomeArquivo + ': ' + e.message);
    return '';
  }
}

/**
 * 1. AUTENTICAÇÃO DO CLIENTE (CNPJ + senhaLoja)
 */
function autenticarCliente(cnpjInput, senhaInput) {
  const cnpjLimpo = limparCNPJ(cnpjInput);
  const senha = String(senhaInput || '').trim();

  if (!cnpjLimpo || !senha) {
    return { sucesso: false, mensagem: 'Informe o CNPJ e a senha.' };
  }

  const clientes = lerTabela('tbCliente');
  const cliente = clientes.find(c => limparCNPJ(c.CNPJ) === cnpjLimpo);

  if (!cliente) {
    return { sucesso: false, mensagem: 'CNPJ não encontrado no cadastro.' };
  }

  if (String(cliente.senhaLoja || '').trim() !== senha) {
    return { sucesso: false, mensagem: 'Senha incorreta.' };
  }

  const statusCli = String(cliente.status || '').toUpperCase();
  if (statusCli === 'INATIVO' || statusCli === 'BLOQUEADO') {
    return { sucesso: false, mensagem: 'Cadastro inativo ou bloqueado. Entre em contato com seu representante.' };
  }

  const refVendedor = cliente.TbVendedor || cliente.tbVendedor || '';
  const nomeVend = buscarNomeVendedor(refVendedor);

  return {
    sucesso: true,
    cliente: {
      idCliente: cliente.idCliente,
      razaoSocial: cliente.razaoSocial || cliente['Razão Social'] || cliente.NomeFantasia || '',
      nomeFantasia: cliente.NomeFantasia || cliente['Nome Fantasia'] || cliente.razaoSocial || '',
      cnpj: cliente.CNPJ || '',
      inscricaoEstadual: cliente.InscricaoEstadual || cliente['Inscricao Estadual'] || cliente['Inscrição Estadual'] || '',
      endereco: cliente.Endereco || cliente.Endereço || cliente.endereco || '',
      telefoneCelular: cliente.TelefoneCelular || cliente['Telefone Celular'] || cliente.telefone || cliente.Telefone || '',
      email: cliente['E-mail'] || cliente.Email || cliente.email || '',
      tbVendedor: refVendedor,
      nomeVendedor: nomeVend
    }
  };
}

/**
 * 2. CARREGA PRODUTOS (COM IMAGENS) E CONDIÇÕES DE PAGAMENTO (tbVia)
 */
function carregarDadosLoja() {
  const produtosRaw = lerTabela('tbProduto');
  const indicePasta = mapearPastaProdutoImages();
  const cache = CacheService.getScriptCache();

  const produtos = produtosRaw.filter(p => {
    if (!p.idProduto || !p.descricaoProduto) return false;
    const qtd = p.quantidadeDisponivel !== undefined ? p.quantidadeDisponivel : p.quantidade;
    return qtd === '' || qtd === null || qtd === undefined || Number(qtd) > 0;
  }).map(p => {
    const qtdDisp = p.quantidadeDisponivel !== undefined ? p.quantidadeDisponivel : p.quantidade;
    const qtdMinEmbalagem = parseInt(String(p.embalagem || '').replace(/\D/g, ''), 10) || 1;
    return {
      idProduto: p.idProduto,
      codigoItem: p.codigoItem || p.EAN || '',
      descricaoProduto: p.descricaoProduto,
      categoria: p.categoria || 'Geral',
      embalagem: p.embalagem || '',
      qtdMinEmbalagem: qtdMinEmbalagem,
      caixaFardo: p.caixaFardo || '',
      precoVenda: paraNumero(p.precoVenda),
      quantidadeDisponivel: (qtdDisp !== '' && qtdDisp !== undefined) ? paraNumero(qtdDisp) : 9999,
      procentagemComissao: paraNumero(p.procentagemComissao),
      valorComissao: paraNumero(p.valorComissao),
      observacao: p.observacao || '',
      imagem: resolverImagemProduto(p, indicePasta, cache)
    };
  });

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetVia = ss.getSheetByName('tbVia');
  const condicoesPagamento = [];
  if (sheetVia) {
    const dadosVia = sheetVia.getDataRange().getValues();
    for (let i = 1; i < dadosVia.length; i++) {
      if (dadosVia[i][0] !== '') {
        condicoesPagamento.push({
          id: dadosVia[i][0],
          descricao: dadosVia[i][1] || dadosVia[i][0]
        });
      }
    }
  }

  return {
    produtos: produtos,
    condicoesPagamento: condicoesPagamento
  };
}

/**
 * Calcula a comissão de cada item exclusivamente pela coluna procentagemComissao da tbProduto
 */
function calcularComissaoPorPercentualProduto(produtoCadastro, subtotal) {
  const prod = produtoCadastro || {};
  const perc = paraNumero(prod.procentagemComissao);

  if (perc <= 0 || subtotal <= 0) {
    return 0;
  }

  const fator = (perc > 0 && perc < 1) ? perc : (perc / 100);
  return subtotal * fator;
}

/**
 * 3. GRAVA PEDIDO (tbPedido) E ITENS (tbCarrinho) SEGUINDO A SEQUÊNCIA DE ID
 */
function finalizarPedidoLoja(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetPedido = ss.getSheetByName('tbPedido');
    const sheetCarrinho = ss.getSheetByName('tbCarrinho');

    const cabPedido = sheetPedido.getRange(1, 1, 1, sheetPedido.getLastColumn()).getValues()[0].map(h => String(h).trim());
    const cabCarrinho = sheetCarrinho.getRange(1, 1, 1, sheetCarrinho.getLastColumn()).getValues()[0].map(h => String(h).trim());

    const produtosCadastro = lerTabela('tbProduto');
    const mapaProdutos = {};
    produtosCadastro.forEach(p => {
      if (p.idProduto !== undefined && p.idProduto !== '') {
        mapaProdutos[String(p.idProduto).trim()] = p;
      }
    });

    let idPedidoGerado = proximoIdSequencial('tbPedido', 'idPedido');
    const idsPedidosExistentes = new Set(lerTabela('tbPedido').map(r => String(r.idPedido).trim()));
    while (idsPedidosExistentes.has(String(idPedidoGerado))) {
      idPedidoGerado++;
    }

    let seqCarrinho = proximoIdSequencial('tbCarrinho', 'idCarrinho');
    const idsCarrinhoExistentes = new Set(lerTabela('tbCarrinho').map(r => String(r.idCarrinho).trim()));

    const dataAtual = new Date();
    let totalPedido = 0;
    let somaComissaoItens = 0;
    const linhasCarrinhoParaInserir = [];

    (payload.itens || []).forEach(item => {
      const idProdStr = String(item.idProduto || '').trim();
      const prodCadastro = mapaProdutos[idProdStr] || {};
      const quantidade = paraNumero(item.quantidade);
      const precoUnitario = prodCadastro.precoVenda !== undefined && prodCadastro.precoVenda !== ''
        ? paraNumero(prodCadastro.precoVenda)
        : paraNumero(item.precoVenda);

      const subtotal = precoUnitario * quantidade;
      const comissaoItem = calcularComissaoPorPercentualProduto(prodCadastro, subtotal);

      totalPedido += subtotal;
      somaComissaoItens += comissaoItem;

      while (idsCarrinhoExistentes.has(String(seqCarrinho))) {
        seqCarrinho++;
      }
      const idItemCarrinho = seqCarrinho++;
      idsCarrinhoExistentes.add(String(idItemCarrinho));

      const objCarrinho = {
        idCarrinho: idItemCarrinho,
        tbPedido: idPedidoGerado,
        tbProduto: item.idProduto,
        categoria: prodCadastro.categoria || item.categoria || '',
        quantidade: quantidade,
        total: subtotal,
        comissaoCarrinho: comissaoItem
      };

      const novaLinhaC = cabCarrinho.map(col => objCarrinho[col] !== undefined ? objCarrinho[col] : '');
      linhasCarrinhoParaInserir.push(novaLinhaC);
    });

    const nomeVendedorVinculado = payload.cliente.nomeVendedor || buscarNomeVendedor(payload.cliente.tbVendedor);

    const objPedido = {
      idPedido: idPedidoGerado,
      tbCliente: payload.cliente.idCliente,
      tbVendedor: payload.cliente.tbVendedor,
      vendedor: nomeVendedorVinculado,
      tbVia: payload.tbVia,
      status: 'EM ANALISE DE CREDITO',
      data: dataAtual,
      total: totalPedido,
      comissaoPedido: somaComissaoItens,
      observacao: payload.observacao || 'PEDIDO VIA LOJA VIRTUAL',
      ArquivoPDF: ''
    };

    const novaLinhaP = cabPedido.map(col => objPedido[col] !== undefined ? objPedido[col] : '');
    sheetPedido.appendRow(novaLinhaP);

    // Insere a fórmula por linha em comissaoFinal na nova linha adicionada
    const linhaInserida = sheetPedido.getLastRow();
    const idxStatus = cabPedido.indexOf('status');
    const idxComissaoPedido = cabPedido.indexOf('comissaoPedido');
    const idxComissaoFinal = cabPedido.indexOf('comissaoFinal');

    if (idxStatus !== -1 && idxComissaoPedido !== -1 && idxComissaoFinal !== -1) {
      const colStatus = indiceParaLetraColuna(idxStatus + 1);
      const colComissaoPedido = indiceParaLetraColuna(idxComissaoPedido + 1);
      const formulaLinha = `=IF(${colStatus}${linhaInserida}=""; ""; IF(UPPER(TRIM(${colStatus}${linhaInserida}))="CANCELADO"; 0; ${colComissaoPedido}${linhaInserida}))`;
      sheetPedido.getRange(linhaInserida, idxComissaoFinal + 1).setFormula(formulaLinha);
    }

    if (linhasCarrinhoParaInserir.length > 0) {
      const ultimaLinhaC = sheetCarrinho.getLastRow();
      sheetCarrinho.getRange(ultimaLinhaC + 1, 1, linhasCarrinhoParaInserir.length, cabCarrinho.length)
        .setValues(linhasCarrinhoParaInserir);
    }

    return {
      sucesso: true,
      idPedido: idPedidoGerado,
      mensagem: 'Pedido enviado com sucesso!'
    };
  } catch (err) {
    return {
      sucesso: false,
      mensagem: 'Erro ao registrar pedido: ' + err.message
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 4. CONSULTA HISTÓRICO E STATUS DOS PEDIDOS DO CLIENTE
 */
function buscarPedidosCliente(idCliente) {
  const pedidosRaw = lerTabela('tbPedido');
  const carrinhosRaw = lerTabela('tbCarrinho');
  const produtosRaw = lerTabela('tbProduto');

  const mapaProdutos = {};
  produtosRaw.forEach(p => {
    mapaProdutos[p.idProduto] = p.descricaoProduto;
  });

  const meusPedidos = pedidosRaw
    .filter(p => String(p.tbCliente) === String(idCliente))
    .map(p => {
      const itens = carrinhosRaw
        .filter(c => String(c.tbPedido) === String(p.idPedido))
        .map(c => ({
          descricao: mapaProdutos[c.tbProduto] || c.tbProduto,
          quantidade: c.quantidade,
          total: Number(c.total || 0)
        }));

      let dataFormatada = '';
      if (p.data instanceof Date) {
        dataFormatada = Utilities.formatDate(p.data, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
      } else {
        dataFormatada = String(p.data || '');
      }

      return {
        idPedido: p.idPedido,
        data: dataFormatada,
        status: p.status || 'EM ANALISE DE CREDITO',
        vendedor: p.vendedor || buscarNomeVendedor(p.tbVendedor) || '',
        total: Number(p.total || 0),
        observacao: p.observacao || '',
        itens: itens
      };
    })
    .reverse();

  return meusPedidos;
}
