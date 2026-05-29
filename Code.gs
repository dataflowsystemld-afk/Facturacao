// ╔══════════════════════════════════════════════════════════════╗
// ║  FACTURAMZ — Backend (Code.gs)                              ║
// ║  Colocar ESTE ficheiro no Google Apps Script do seu Sheet.  ║
// ║  Depois: Implementar → Nova implementação → Aplicação Web   ║
// ║  Executar como: Eu  |  Acesso: Qualquer pessoa              ║
// ╚══════════════════════════════════════════════════════════════╝

var SS = SpreadsheetApp.getActiveSpreadsheet();

var SHEETS = {
  CONFIG:   'Configuracao',
  CLIENTES: 'Clientes',
  PRODUTOS: 'Produtos',
  FACTURAS: 'Facturas',
  ITENS:    'ItensFactura'
};

// ─── Endpoints HTTP ──────────────────────────────────────────────

function doGet(e) {
  var acao  = e.parameter.acao  || '';
  var dados = e.parameter.dados ? JSON.parse(e.parameter.dados) : {};
  return _resposta(router(acao, dados));
}

function doPost(e) {
  var body  = JSON.parse(e.postData.contents);
  var acao  = body.acao  || '';
  var dados = body.dados || {};
  return _resposta(router(acao, dados));
}

function _resposta(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ─── Router ──────────────────────────────────────────────────────

function router(acao, dados) {
  try {
    _inicializar();
    switch (acao) {
      case 'getConfig':            return getConfig();
      case 'salvarConfig':         return salvarConfig(dados);
      case 'getDashboard':         return getDashboard();
      case 'getClientes':          return getClientes();
      case 'salvarCliente':        return salvarCliente(dados);
      case 'excluirCliente':       return excluirCliente(dados.id);
      case 'getProdutos':          return getProdutos();
      case 'salvarProduto':        return salvarProduto(dados);
      case 'excluirProduto':       return excluirProduto(dados.id);
      case 'getFacturas':          return getFacturas();
      case 'getItensFactura':      return getItensFactura(dados.facturaId);
      case 'salvarFactura':        return salvarFactura(dados);
      case 'alterarEstado':        return alterarEstado(dados.id, dados.estado);
      case 'excluirFactura':       return excluirFactura(dados.id);
      default: return { erro: 'Acção desconhecida: ' + acao };
    }
  } catch (err) {
    return { erro: err.message };
  }
}

// ─── Inicialização automática das sheets ─────────────────────────

function _inicializar() {
  _criarSheet(SHEETS.CONFIG,   ['chave', 'valor']);
  _criarSheet(SHEETS.CLIENTES, ['id','nome','nuit','email','telefone','endereco','cidade','pais','dataCriacao','activo']);
  _criarSheet(SHEETS.PRODUTOS, ['id','codigo','nome','descricao','preco','iva','unidade','categoria','stock','dataCriacao','activo']);
  _criarSheet(SHEETS.FACTURAS, ['id','numero','clienteId','clienteNome','data','vencimento','subtotal','descIva','total','desconto','estado','notas','dataCriacao']);
  _criarSheet(SHEETS.ITENS,    ['id','facturaId','produtoId','produtoNome','quantidade','precoUnit','iva','desconto','subtotal']);

  var cfg = SS.getSheetByName(SHEETS.CONFIG);
  if (cfg.getLastRow() <= 1) {
    [
      ['empresa_nome',     'Minha Empresa, Lda'],
      ['empresa_nuit',     ''],
      ['empresa_endereco', ''],
      ['empresa_cidade',   'Maputo'],
      ['empresa_telefone', ''],
      ['empresa_email',    ''],
      ['moeda',            'MZN'],
      ['iva_padrao',       '16'],
      ['proximo_numero',   '1'],
      ['prefixo_factura',  'FT']
    ].forEach(function(r) { cfg.appendRow(r); });
  }
}

function _criarSheet(nome, cabecalhos) {
  var s = SS.getSheetByName(nome);
  if (!s) {
    s = SS.insertSheet(nome);
    s.appendRow(cabecalhos);
    s.getRange(1, 1, 1, cabecalhos.length)
      .setBackground('#0c5a6e').setFontColor('#ffffff').setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}

// ─── Utilitários ─────────────────────────────────────────────────

function _novoId() {
  return Utilities.getUuid().replace(/-/g, '').substring(0, 16);
}

function _lerSheet(nome) {
  var s = SS.getSheetByName(nome);
  if (!s || s.getLastRow() <= 1) return [];
  var dados = s.getDataRange().getValues();
  var cabs  = dados[0];
  return dados.slice(1).map(function(linha) {
    var obj = {};
    cabs.forEach(function(k, i) { obj[k] = linha[i]; });
    return obj;
  });
}

function _encontrarLinha(sheet, id) {
  var dados = sheet.getDataRange().getValues();
  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][0]) === String(id)) return i + 1;
  }
  return -1;
}

// ─── Configuração ────────────────────────────────────────────────

function getConfig() {
  var cfg = {};
  _lerSheet(SHEETS.CONFIG).forEach(function(r) { cfg[r.chave] = r.valor; });
  return cfg;
}

function salvarConfig(dados) {
  var sheet   = SS.getSheetByName(SHEETS.CONFIG);
  var existem = _lerSheet(SHEETS.CONFIG);
  Object.keys(dados).forEach(function(chave) {
    var idx = -1;
    for (var i = 0; i < existem.length; i++) {
      if (existem[i].chave === chave) { idx = i; break; }
    }
    if (idx >= 0) {
      sheet.getRange(idx + 2, 2).setValue(dados[chave]);
    } else {
      sheet.appendRow([chave, dados[chave]]);
    }
  });
  return { sucesso: true };
}

// ─── Clientes ────────────────────────────────────────────────────

function getClientes() {
  return _lerSheet(SHEETS.CLIENTES).filter(function(c) {
    return c.activo !== false && c.activo !== 'false';
  });
}

function salvarCliente(d) {
  var sheet = SS.getSheetByName(SHEETS.CLIENTES);
  var agora = new Date().toISOString();
  if (d.id) {
    var ln = _encontrarLinha(sheet, d.id);
    if (ln > 0) {
      sheet.getRange(ln, 1, 1, 10).setValues([[
        d.id, d.nome, d.nuit||'', d.email||'', d.telefone||'',
        d.endereco||'', d.cidade||'', d.pais||'Moçambique',
        d.dataCriacao||agora, true
      ]]);
    }
  } else {
    d.id = _novoId();
    sheet.appendRow([
      d.id, d.nome, d.nuit||'', d.email||'', d.telefone||'',
      d.endereco||'', d.cidade||'', d.pais||'Moçambique', agora, true
    ]);
  }
  return { sucesso: true, id: d.id };
}

function excluirCliente(id) {
  var sheet = SS.getSheetByName(SHEETS.CLIENTES);
  var ln = _encontrarLinha(sheet, id);
  if (ln > 0) sheet.getRange(ln, 10).setValue(false);
  return { sucesso: true };
}

// ─── Produtos ────────────────────────────────────────────────────

function getProdutos() {
  return _lerSheet(SHEETS.PRODUTOS).filter(function(p) {
    return p.activo !== false && p.activo !== 'false';
  });
}

function salvarProduto(d) {
  var sheet = SS.getSheetByName(SHEETS.PRODUTOS);
  var agora = new Date().toISOString();
  if (d.id) {
    var ln = _encontrarLinha(sheet, d.id);
    if (ln > 0) {
      sheet.getRange(ln, 1, 1, 11).setValues([[
        d.id, d.codigo||'', d.nome, d.descricao||'',
        parseFloat(d.preco)||0, parseFloat(d.iva)||16,
        d.unidade||'UN', d.categoria||'',
        parseInt(d.stock)||0, d.dataCriacao||agora, true
      ]]);
    }
  } else {
    d.id = _novoId();
    sheet.appendRow([
      d.id, d.codigo||'', d.nome, d.descricao||'',
      parseFloat(d.preco)||0, parseFloat(d.iva)||16,
      d.unidade||'UN', d.categoria||'',
      parseInt(d.stock)||0, agora, true
    ]);
  }
  return { sucesso: true, id: d.id };
}

function excluirProduto(id) {
  var sheet = SS.getSheetByName(SHEETS.PRODUTOS);
  var ln = _encontrarLinha(sheet, id);
  if (ln > 0) sheet.getRange(ln, 11).setValue(false);
  return { sucesso: true };
}

// ─── Facturas ────────────────────────────────────────────────────

function getFacturas() {
  return _lerSheet(SHEETS.FACTURAS).sort(function(a, b) {
    return new Date(b.dataCriacao) - new Date(a.dataCriacao);
  });
}

function getItensFactura(facturaId) {
  return _lerSheet(SHEETS.ITENS).filter(function(i) {
    return String(i.facturaId) === String(facturaId);
  });
}

function _gerarNumero() {
  var cfg     = getConfig();
  var num     = parseInt(cfg.proximo_numero) || 1;
  var prefixo = cfg.prefixo_factura || 'FT';
  var ano     = new Date().getFullYear();
  var numero  = prefixo + '/' + ano + '/' + ('000' + num).slice(-4);

  // Incrementar contador
  var sheet = SS.getSheetByName(SHEETS.CONFIG);
  var dados = sheet.getDataRange().getValues();
  for (var i = 1; i < dados.length; i++) {
    if (dados[i][0] === 'proximo_numero') {
      sheet.getRange(i + 1, 2).setValue(num + 1);
      break;
    }
  }
  return numero;
}

function salvarFactura(d) {
  var sheetF = SS.getSheetByName(SHEETS.FACTURAS);
  var sheetI = SS.getSheetByName(SHEETS.ITENS);
  var agora  = new Date().toISOString();
  var fid    = d.id;

  if (fid) {
    // Actualizar factura existente
    var ln = _encontrarLinha(sheetF, fid);
    if (ln > 0) {
      sheetF.getRange(ln, 1, 1, 13).setValues([[
        fid, d.numero, d.clienteId, d.clienteNome,
        d.data, d.vencimento||'', d.subtotal, d.descIva, d.total,
        d.desconto||0, d.estado||'Pendente', d.notas||'', d.dataCriacao||agora
      ]]);
    }
    // Apagar itens antigos
    var todos = sheetI.getDataRange().getValues();
    for (var i = todos.length - 1; i >= 1; i--) {
      if (String(todos[i][1]) === String(fid)) sheetI.deleteRow(i + 1);
    }
  } else {
    fid = _novoId();
    d.numero = _gerarNumero();
    sheetF.appendRow([
      fid, d.numero, d.clienteId, d.clienteNome,
      d.data, d.vencimento||'', d.subtotal, d.descIva, d.total,
      d.desconto||0, d.estado||'Pendente', d.notas||'', agora
    ]);
  }

  // Inserir itens novos
  (d.itens || []).forEach(function(item) {
    sheetI.appendRow([
      _novoId(), fid, item.produtoId||'', item.produtoNome,
      item.quantidade, item.precoUnit, item.iva||16,
      item.desconto||0, item.subtotal
    ]);
  });

  return { sucesso: true, id: fid, numero: d.numero };
}

function alterarEstado(id, estado) {
  var sheet = SS.getSheetByName(SHEETS.FACTURAS);
  var ln    = _encontrarLinha(sheet, id);
  if (ln > 0) sheet.getRange(ln, 11).setValue(estado);
  return { sucesso: true };
}

function excluirFactura(id) {
  var sheetF = SS.getSheetByName(SHEETS.FACTURAS);
  var sheetI = SS.getSheetByName(SHEETS.ITENS);

  var ln = _encontrarLinha(sheetF, id);
  if (ln > 0) sheetF.deleteRow(ln);

  var itens = sheetI.getDataRange().getValues();
  for (var i = itens.length - 1; i >= 1; i--) {
    if (String(itens[i][1]) === String(id)) sheetI.deleteRow(i + 1);
  }
  return { sucesso: true };
}

// ─── Dashboard ───────────────────────────────────────────────────

function getDashboard() {
  var facturas = getFacturas();
  var clientes = getClientes();
  var produtos = getProdutos();
  var hoje     = new Date();
  var mesAtual = hoje.getMonth();
  var anoAtual = hoje.getFullYear();

  var fMes = facturas.filter(function(f) {
    var dt = new Date(f.dataCriacao);
    return dt.getMonth() === mesAtual && dt.getFullYear() === anoAtual;
  });

  // Receita dos últimos 6 meses
  var grafico = [];
  for (var j = 5; j >= 0; j--) {
    var dt    = new Date(anoAtual, mesAtual - j, 1);
    var m     = dt.getMonth();
    var a     = dt.getFullYear();
    var total = facturas.filter(function(f) {
      var fd = new Date(f.dataCriacao);
      return fd.getMonth() === m && fd.getFullYear() === a;
    }).reduce(function(s, f) { return s + (parseFloat(f.total) || 0); }, 0);
    grafico.push({
      mes: dt.toLocaleDateString('pt', { month: 'short', year: '2-digit' }),
      total: total
    });
  }

  return {
    totalMes:      fMes.reduce(function(s, f) { return s + (parseFloat(f.total) || 0); }, 0),
    totalGeral:    facturas.reduce(function(s, f) { return s + (parseFloat(f.total) || 0); }, 0),
    pagas:         facturas.filter(function(f) { return f.estado === 'Paga'; }).length,
    pendentes:     facturas.filter(function(f) { return f.estado === 'Pendente'; }).length,
    vencidas:      facturas.filter(function(f) {
      return f.estado === 'Pendente' && f.vencimento && new Date(f.vencimento) < hoje;
    }).length,
    totalClientes: clientes.length,
    totalProdutos: produtos.length,
    totalFacturas: facturas.length,
    ultimas:       facturas.slice(0, 5),
    grafico:       grafico
  };
}
