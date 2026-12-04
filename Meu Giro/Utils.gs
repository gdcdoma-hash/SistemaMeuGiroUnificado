function onlyDigits_(value) {
  return String(value || '').replace(/\D/g, '');
}

function normalizeCell_(value) {
  return String(value === null || value === undefined ? '' : value).trim();
}

function getSpreadsheet_() {
  var spreadsheetId = dgmbMeuGiroSpreadsheetId_();

  if (!spreadsheetId) {
    throw new Error('ID da planilha do Meu Giro não informado.');
  }

  try {
    return SpreadsheetApp.openById(spreadsheetId);
  } catch (e) {
    throw new Error('Não foi possível abrir a planilha configurada para o Meu Giro.');
  }
}

function getSheetByName_(name) {
  var sh = getSpreadsheet_().getSheetByName(name);
  if (!sh) {
    throw new Error('Aba não encontrada: ' + name);
  }
  return sh;
}

function getSheetByNameOrThrow_(name) {
  return getSheetByName_(name);
}

var DGMB_DESAFIOS_CACHE_EXECUCAO_ = null;
var DGMB_DESAFIOS_CACHE_CHAMADAS_EXECUCAO_ = 0;
var DGMB_DESAFIOS_CACHE_HITS_EXECUCAO_ = 0;
var DGMB_DESAFIOS_CACHE_MISSES_EXECUCAO_ = 0;
var MEU_GIRO_PERIODO_DESAFIO_ALIASES_ = [
  'periodo_desafio',
  'período_desafio',
  'periodo desafio',
  'período desafio',
  'Periodo_Desafio',
  'PERIODO_DESAFIO'
];

function obterDgmbDesafiosCacheExecucao_(origemChamada) {
  var perfInicio = meuGiroPerfNow_();
  var origem = String(origemChamada || 'nao_informada').trim() || 'nao_informada';
  var operacao = String(MEU_GIRO_PERF_OPERACAO_ATUAL_ || 'nao_informada');
  DGMB_DESAFIOS_CACHE_CHAMADAS_EXECUCAO_++;

  meuGiroPerfLog_('cache-dgmb-desafios', 'dgmbDesafios_cache_chamada', perfInicio, {
    numero_chamada: DGMB_DESAFIOS_CACHE_CHAMADAS_EXECUCAO_,
    operacao: operacao,
    origem_chamada: origem,
    quantidade_hits: DGMB_DESAFIOS_CACHE_HITS_EXECUCAO_,
    quantidade_misses: DGMB_DESAFIOS_CACHE_MISSES_EXECUCAO_
  });

  if (DGMB_DESAFIOS_CACHE_EXECUCAO_ !== null) {
    DGMB_DESAFIOS_CACHE_HITS_EXECUCAO_++;
    meuGiroPerfLog_('cache-dgmb-desafios', 'cache_hit_dgmbDesafios', perfInicio, {
      usou_cache_dgmbDesafios: true,
      quantidade_linhas_dgmbDesafios: Math.max(DGMB_DESAFIOS_CACHE_EXECUCAO_.values.length - 1, 0),
      numero_chamada: DGMB_DESAFIOS_CACHE_CHAMADAS_EXECUCAO_,
      quantidade_hits: DGMB_DESAFIOS_CACHE_HITS_EXECUCAO_,
      quantidade_misses: DGMB_DESAFIOS_CACHE_MISSES_EXECUCAO_,
      operacao: operacao,
      origem_chamada: origem
    });
    DGMB_DESAFIOS_CACHE_EXECUCAO_.usouCache = true;
    return DGMB_DESAFIOS_CACHE_EXECUCAO_;
  }

  DGMB_DESAFIOS_CACHE_MISSES_EXECUCAO_++;
  var abaDesafio = SHEETS.DESAFIO || 'dgmbDesafios';
  var perfEtapaInicio = meuGiroPerfNow_();
  var sh = getSheetByName_(abaDesafio);
  meuGiroPerfLog_('cache-dgmb-desafios', 'dgmbDesafios_cache_getSheet', perfEtapaInicio, {
    operacao: operacao,
    origem_chamada: origem
  });

  perfEtapaInicio = meuGiroPerfNow_();
  var lastRow = sh.getLastRow();
  var lastColumn = sh.getLastColumn();
  meuGiroPerfLog_('cache-dgmb-desafios', 'dgmbDesafios_cache_dimensoes', perfEtapaInicio, {
    operacao: operacao,
    origem_chamada: origem,
    last_row: lastRow,
    last_column: lastColumn
  });

  var range = null;
  perfEtapaInicio = meuGiroPerfNow_();
  if (lastRow > 0 && lastColumn > 0) {
    range = sh.getRange(1, 1, lastRow, lastColumn);
  }
  meuGiroPerfLog_('cache-dgmb-desafios', 'dgmbDesafios_cache_getRange', perfEtapaInicio, {
    operacao: operacao,
    origem_chamada: origem,
    quantidade_linhas: lastRow,
    quantidade_colunas: lastColumn,
    range_criado: !!range
  });

  perfEtapaInicio = meuGiroPerfNow_();
  var values = range ? range.getValues() : [];
  meuGiroPerfLog_('cache-dgmb-desafios', 'dgmbDesafios_cache_getValues', perfEtapaInicio, {
    operacao: operacao,
    origem_chamada: origem,
    quantidade_linhas_dgmbDesafios: Math.max(values.length - 1, 0)
  });
  var header = values.length ? values[0] : [];

  perfEtapaInicio = meuGiroPerfNow_();
  var map = buildHeaderMap_(header);
  meuGiroPerfLog_('cache-dgmb-desafios', 'dgmbDesafios_cache_buildHeaderMap', perfEtapaInicio, {
    operacao: operacao,
    origem_chamada: origem,
    quantidade_colunas: header.length
  });

  DGMB_DESAFIOS_CACHE_EXECUCAO_ = {
    aba: abaDesafio,
    sheet: sh,
    values: values,
    header: header,
    map: map,
    lastRow: lastRow,
    lastColumn: lastColumn,
    usouCache: false
  };

  if (typeof painelMG_incrementarAuditoriaCarregamentoInicial_ === 'function') {
    painelMG_incrementarAuditoriaCarregamentoInicial_('leituras_dgmbDesafios');
  }
  meuGiroPerfLog_('cache-dgmb-desafios', 'cache_miss_dgmbDesafios', perfInicio, {
    usou_cache_dgmbDesafios: false,
    quantidade_linhas_dgmbDesafios: Math.max(values.length - 1, 0),
    numero_chamada: DGMB_DESAFIOS_CACHE_CHAMADAS_EXECUCAO_,
    quantidade_hits: DGMB_DESAFIOS_CACHE_HITS_EXECUCAO_,
    quantidade_misses: DGMB_DESAFIOS_CACHE_MISSES_EXECUCAO_,
    operacao: operacao,
    origem_chamada: origem
  });
  meuGiroPerfLog_('cache-dgmb-desafios', 'leitura_dgmbDesafios_cache', perfInicio, {
    usou_cache_dgmbDesafios: false,
    quantidade_linhas_dgmbDesafios: Math.max(values.length - 1, 0)
  });
  return DGMB_DESAFIOS_CACHE_EXECUCAO_;
}

function localizarAbaDesafioUsuario_(idDgmb) {
  var id = normalizeText_(idDgmb);
  if (!id) {
    return {
      abaDesafio: SHEETS.DESAFIO,
      fallback: true
    };
  }

  var ss = getSpreadsheet_();
  var lista = ss.getSheetByName(SHEETS.LISTA_DESAFIOS || 'ListaDesafios');

  if (!lista) {
    return {
      abaDesafio: SHEETS.DESAFIO,
      fallback: true
    };
  }

  var desafios = lista.getDataRange().getDisplayValues();
  if (!desafios || desafios.length < 2) {
    return {
      abaDesafio: SHEETS.DESAFIO,
      fallback: true
    };
  }

  var mapLista = buildHeaderMap_(desafios[0]);
  var idxAba = getOptionalColumnIndex_(mapLista, ['aba', 'aba desafio', 'abadesafio']);
  var idxStatus = getOptionalColumnIndex_(mapLista, ['status', 'situacao', 'situação']);

  if (idxAba === -1) idxAba = 1;
  if (idxStatus === -1) idxStatus = 3;

  for (var i = 1; i < desafios.length; i++) {
    var row = desafios[i];
    var abaOriginal = String(row[idxAba] || '').trim();
    var status = normalizeText_(row[idxStatus]).toLowerCase();

    if (!abaOriginal || status !== 'ativo') {
      continue;
    }

    var sheetDesafio = ss.getSheetByName(abaOriginal);
    if (!sheetDesafio) {
      continue;
    }

    var values = sheetDesafio.getDataRange().getValues();
    if (!values || values.length < 2) {
      continue;
    }

    var map = buildHeaderMap_(values[0]);
    var idxId = getOptionalColumnIndex_(map, ['id_dgmb']);
    if (idxId === -1) {
      continue;
    }

    for (var j = 1; j < values.length; j++) {
      var rowId = normalizeText_(values[j][idxId]);
      if (rowId === id) {
        return {
          abaDesafio: abaOriginal,
          fallback: false
        };
      }
    }
  }

  return {
    abaDesafio: SHEETS.DESAFIO,
    fallback: true
  };
}

function buildHeaderMap_(headerRow) {
  var map = {};
  for (var i = 0; i < headerRow.length; i++) {
    var key = normalizeHeaderKey_(headerRow[i]);
    if (key) {
      map[key] = i;
    }
  }
  return map;
}

function normalizeHeaderKey_(value) {
  return normalizeCell_(value)
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

function getRequiredColumnIndex_(map, candidates, sheetName) {
  var idx = getOptionalColumnIndex_(map, candidates);
  if (idx === -1) {
    throw new Error(
      'Coluna obrigatória não encontrada na aba ' +
      sheetName +
      ': ' +
      candidates.join(' / ')
    );
  }
  return idx;
}

function getOptionalColumnIndex_(map, candidates) {
  for (var i = 0; i < candidates.length; i++) {
    var key = normalizeHeaderKey_(candidates[i]);
    if (Object.prototype.hasOwnProperty.call(map, key)) {
      return map[key];
    }
  }
  return -1;
}

function formatDateToYMD_(value) {
  if (!value) return '';
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(value).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  return s;
}

function normalizarTimestampEdicao_(valor) {
  if (!valor) return '';

  if (Object.prototype.toString.call(valor) === '[object Date]' && !isNaN(valor.getTime())) {
    return Utilities.formatDate(valor, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }

  var s = String(valor).trim();

  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;

  if (/^\d{2}\/\d{2}\/\d{4}/.test(s)) {
    return s.slice(6, 10) + '-' + s.slice(3, 5) + '-' + s.slice(0, 2);
  }

  var d = new Date(s);
  if (!isNaN(d.getTime())) {
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }

  return '';
}

/**
 * Lê uma aba inteira e devolve um array de objetos
 * usando a primeira linha como cabeçalho.
 */
function getAllObjects_(sheetName) {
  var sh = getSheetByName_(sheetName);
  var values = sh.getDataRange().getValues();

  if (!values || values.length < 2) {
    return [];
  }

  var headers = values[0].map(function(h) {
    return normalizeCell_(h);
  });

  var items = [];

  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var obj = {};

    for (var j = 0; j < headers.length; j++) {
      obj[headers[j]] = row[j];
    }

    items.push(obj);
  }

  return items;
}

function converterValoresRegistroKmEmObjetos_(values) {
  if (!values || values.length < 2 || !values[0] || !values[0].length) return [];

  var headers = values[0].map(function(h) {
    return normalizeCell_(h);
  });

  return values.slice(1).map(function(row) {
    var obj = {};
    for (var i = 0; i < headers.length; i++) {
      obj[headers[i]] = row[i];
    }
    return obj;
  });
}

function obterRegistrosKmObjetosReaproveitados_(idDgmb, opcoes) {
  var id = normalizeText_(idDgmb);
  var contextoId = normalizeText_(opcoes && opcoes.idDgmb);
  var objetos = opcoes && opcoes.registrosKmObjetos;
  var valores = opcoes && opcoes.registrosKmValores;
  var layout = opcoes && opcoes.layoutRegistroKm;
  var contextoValido = !!id && contextoId === id &&
    Array.isArray(objetos) && Array.isArray(valores) &&
    valores.length === objetos.length + 1 &&
    valores.length > 0 && Array.isArray(valores[0]) &&
    layout && typeof layout.idxId === 'number' &&
    layout.idxId > -1 && layout.idxId < valores[0].length;

  if (contextoValido) {
    return { valores: objetos, reaproveitados: true };
  }

  return { valores: getAllObjects_(SHEETS.REGISTRO_KM), reaproveitados: false };
}

function normalizeText_(value) {
  if (value === null || value === undefined) return '';
  return String(value)
    .replace(/\s+/g, ' ')
    .trim();
}

function obterDadosInscricaoUsuario_(idDgmb, contextoDesafios) {
  var id = normalizeText_(idDgmb);
  if (!id) return null;

  // A inscrição do atleta é identificada diretamente na base consolidada.
  // ListaDesafios é catálogo operacional e não deve autorizar ou bloquear o login.
  var abaDesafio = contextoDesafios && contextoDesafios.abaDesafio
    ? contextoDesafios.abaDesafio
    : SHEETS.DESAFIO || 'dgmbDesafios';
  var cacheDesafios = contextoDesafios && contextoDesafios.cache
    ? contextoDesafios.cache
    : null;
  if (!cacheDesafios && (!contextoDesafios || !Array.isArray(contextoDesafios.values)) &&
      abaDesafio === (SHEETS.DESAFIO || 'dgmbDesafios')) {
    cacheDesafios = obterDgmbDesafiosCacheExecucao_('obterDadosInscricaoUsuario_');
  }
  var values = contextoDesafios && Array.isArray(contextoDesafios.values)
    ? contextoDesafios.values
    : cacheDesafios
      ? cacheDesafios.values
      : getSheetByName_(abaDesafio).getDataRange().getValues();

  if (!values || values.length < 2) {
    return null;
  }

  var header = values[0];
  var map = buildHeaderMap_(header);
  var idxId = getRequiredColumnIndex_(map, ['id_dgmb'], abaDesafio);
  var idxMeta = getOptionalColumnIndex_(map, ['distancia_km', 'distancia km']);
  var idxRealizado = getOptionalColumnIndex_(map, ['distancia_realizada', 'distancia realizada']);
  var idxFrase = getOptionalColumnIndex_(map, ['frase_incentivo']);
  var idxStatus = getOptionalColumnIndex_(map, ['status_inscricao', 'status inscrição', 'status', 'situacao', 'situação']);
  var idxStatusUsuarioDesafio = getOptionalColumnIndex_(map, ['status_usuario_desafio', 'status usuário desafio', 'status usuario desafio']);
  var idxConfirmacao = getOptionalColumnIndex_(map, ['confirmacao', 'confirmação', 'confirmado', 'inscricao_confirmada']);
  var idxPagamento = getOptionalColumnIndex_(map, ['status_pagamento', 'pagamento_status', 'pagto_status', 'pagamento', 'pix_status']);
  var primeiraInscricaoInvalida = null;

  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var rowId = normalizeText_(row[idxId]);

    if (rowId === id) {
      var statusInscricao = idxStatus > -1 ? normalizeText_(row[idxStatus]) : '';
      if (!statusInscricao && idxStatusUsuarioDesafio > -1) {
        statusInscricao = normalizeText_(row[idxStatusUsuarioDesafio]);
      }
      var statusConfirmacao = idxConfirmacao > -1 ? normalizeText_(row[idxConfirmacao]) : '';
      var statusPagamento = idxPagamento > -1 ? normalizeText_(row[idxPagamento]) : '';
      var validacao = validarInscricaoMinima_({
        status_inscricao: statusInscricao,
        status_confirmacao: statusConfirmacao,
        status_pagamento: statusPagamento
      });
      var inscricao = {
        id_dgmb: rowId,
        aba_desafio: abaDesafio,
        status_inscricao: statusInscricao || 'inscrito',
        status_confirmacao: statusConfirmacao,
        status_pagamento: statusPagamento,
        inscricao_valida: validacao.valida,
        criterio_validacao: validacao.criterio,
        meta: idxMeta > -1 ? row[idxMeta] : '',
        distancia_realizada: idxRealizado > -1 ? row[idxRealizado] : '',
        frase_incentivo: idxFrase > -1 ? normalizeText_(row[idxFrase]) : ''
      };

      if (validacao.valida) {
        return inscricao;
      }

      if (!primeiraInscricaoInvalida) {
        primeiraInscricaoInvalida = inscricao;
      }
    }
  }

  return primeiraInscricaoInvalida;
}

function montarErroInscricaoInvalida_(inscricao) {
  if (!inscricao) {
    return {
      code: 'NAO_INSCRITO',
      motivo: 'inscricao_nao_localizada',
      msg: 'Seu cadastro foi localizado, mas não há inscrição válida registrada para acesso ao Meu Giro.'
    };
  }

  return {
    code: 'INSCRICAO_INVALIDA',
    motivo: normalizeText_(inscricao.criterio_validacao) || 'criterio_minimo_inscricao',
    msg: 'Seu cadastro foi localizado, mas a inscrição está bloqueada pelos critérios mínimos do desafio.'
  };
}

function validarInscricaoMinima_(dadosInscricao) {
  var dados = dadosInscricao || {};
  var marcadores = [
    { campo: 'status_inscricao', valor: normalizeText_(dados.status_inscricao) },
    { campo: 'status_confirmacao', valor: normalizeText_(dados.status_confirmacao) },
    { campo: 'status_pagamento', valor: normalizeText_(dados.status_pagamento) }
  ];

  var possuiMarcador = false;

  for (var i = 0; i < marcadores.length; i++) {
    var marcador = marcadores[i];
    if (marcador.valor) {
      possuiMarcador = true;
    }

    if (inscricaoTemBloqueioMinimo_(marcador.valor)) {
      return {
        valida: false,
        criterio: 'bloqueio_em_' + marcador.campo
      };
    }
  }

  return {
    valida: true,
    criterio: possuiMarcador ? 'marcadores_sem_bloqueio' : 'presenca_id_dgmb'
  };
}

function inscricaoTemBloqueioMinimo_(valor) {
  var texto = normalizeText_(valor).toLowerCase();
  if (!texto) return false;

  var textoSemAcento = texto.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  var bloqueios = [
    'cancelad',
    'desist',
    'inativ',
    'exclu',
    'remov',
    'indefer',
    'recus',
    'nao confirmado',
    'nao conf',
    'nao pago',
    'estorn'
  ];

  for (var i = 0; i < bloqueios.length; i++) {
    if (textoSemAcento.indexOf(bloqueios[i]) !== -1) {
      return true;
    }
  }

  return false;
}

function parseLocalizedNumber_(value) {
  if (value === null || value === undefined || value === '') return 0;

  var text = String(value).trim();

  text = text.replace(/\s/g, '');

  if (text.indexOf(',') > -1 && text.indexOf('.') > -1) {
    text = text.replace(/\./g, '').replace(',', '.');
  } else if (text.indexOf(',') > -1) {
    text = text.replace(',', '.');
  }

  var n = Number(text);
  return isNaN(n) ? 0 : n;
}
function toNumber_(value) {
  return parseLocalizedNumber_(value);
}

function firstFilledValue_(obj, keys) {
  for (var i = 0; i < keys.length; i++) {
    if (Object.prototype.hasOwnProperty.call(obj, keys[i])) {
      var value = obj[keys[i]];
      if (value !== '' && value !== null && value !== undefined) {
        return value;
      }
    }
  }
  return '';
}

function extrairIdDesafioObservacao_(observacao) {
  var texto = String(observacao || '');
  var match = texto.match(/\[\s*ID_DESAFIO\s*:\s*([0-9]+)\s*\]/i);
  return match ? String(match[1]).trim() : '';
}

function getIdDesafioColumnIndex_(map) {
  return getOptionalColumnIndex_(map, ['id_desafio', 'id desafio']);
}

function obterIdDesafioRegistro_(row, idxIdDesafio, idxObservacao) {
  if (idxIdDesafio > -1) {
    return normalizeText_(row[idxIdDesafio]);
  }

  return idxObservacao > -1
    ? extrairIdDesafioObservacao_(row[idxObservacao])
    : '';
}

function normalizarDataISO_(value) {
  if (!value) return '';
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(value).trim();
  if (!s) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  if (/^\d{2}\/\d{2}\/\d{4}$/.test(s)) {
    return s.slice(6, 10) + '-' + s.slice(3, 5) + '-' + s.slice(0, 2);
  }
  if (/^\d{2}\/\d{2}\/\d{4}\s+\d{2}:\d{2}(?::\d{2})?$/.test(s)) {
    return s.slice(6, 10) + '-' + s.slice(3, 5) + '-' + s.slice(0, 2);
  }
  var d = new Date(s);
  if (!isNaN(d.getTime())) {
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return '';
}

function isDataIsoValida_(value) {
  var texto = String(value || '').trim();
  var match = texto.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return false;

  var ano = Number(match[1]);
  var mes = Number(match[2]);
  var dia = Number(match[3]);
  if (mes < 1 || mes > 12 || dia < 1) return false;

  var ultimoDiaMes = new Date(ano, mes, 0).getDate();
  return dia <= ultimoDiaMes;
}

function atividadeDentroPeriodoOficial_(dataAtividadeIso, periodoInicioIso, periodoFimIso) {
  var dataAtividade = String(dataAtividadeIso || '').trim();
  var inicio = String(periodoInicioIso || '').trim();
  var fim = String(periodoFimIso || '').trim();

  if (!isDataIsoValida_(dataAtividade) || !isDataIsoValida_(inicio) || !isDataIsoValida_(fim)) {
    return false;
  }

  return dataAtividade >= inicio && dataAtividade <= fim;
}

function normalizarPeriodoMensal_(value) {
  if (!value) return { inicio: '', fim: '' };

  var ano = 0;
  var mes = 0;

  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    ano = Number(Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy'));
    mes = Number(Utilities.formatDate(value, Session.getScriptTimeZone(), 'MM'));
  } else {
    var texto = normalizeText_(value).toLowerCase();
    var numerico = texto.match(/^(\d{2})\/(\d{4})$/);
    var iso = texto.match(/^(\d{4})-(\d{2})$/);

    if (numerico) {
      mes = Number(numerico[1]);
      ano = Number(numerico[2]);
    } else if (iso) {
      ano = Number(iso[1]);
      mes = Number(iso[2]);
    } else {
      var porExtenso = texto.match(/^([a-zçãáàâéêíóôõú]+)\s*\/\s*(\d{4})$/i);
      if (porExtenso) {
        var nomeMes = porExtenso[1]
          .replace(/[áàâã]/g, 'a')
          .replace(/[éê]/g, 'e')
          .replace(/í/g, 'i')
          .replace(/[óôõ]/g, 'o')
          .replace(/ú/g, 'u')
          .replace(/ç/g, 'c');
        var meses = {
          janeiro: 1,
          fevereiro: 2,
          marco: 3,
          abril: 4,
          maio: 5,
          junho: 6,
          julho: 7,
          agosto: 8,
          setembro: 9,
          outubro: 10,
          novembro: 11,
          dezembro: 12
        };
        mes = meses[nomeMes] || 0;
        ano = Number(porExtenso[2]);
      }
    }
  }

  if (!ano || mes < 1 || mes > 12) return { inicio: '', fim: '' };

  var bissexto = ano % 4 === 0 && (ano % 100 !== 0 || ano % 400 === 0);
  var diasPorMes = [31, bissexto ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
  var mesTexto = String(mes).padStart(2, '0');

  return {
    inicio: String(ano) + '-' + mesTexto + '-01',
    fim: String(ano) + '-' + mesTexto + '-' + String(diasPorMes[mes - 1]).padStart(2, '0')
  };
}

function meuGiroPerfDebugAtivo_() {
  try {
    return typeof PERFORMANCE_DEBUG !== 'undefined' && !!PERFORMANCE_DEBUG;
  } catch (e) {
    return false;
  }
}

function meuGiroPerfNow_() {
  try {
    return Date.now();
  } catch (e) {
    return new Date().getTime();
  }
}

var MEU_GIRO_PERF_OPERACAO_ATUAL_ = '';

function meuGiroPerfLog_(escopo, etapa, inicio, extras) {
  if (!meuGiroPerfDebugAtivo_()) return;

  try {
    var payload = {
      etapa: etapa,
      duracao_ms: meuGiroPerfNow_() - inicio
    };
    if (MEU_GIRO_PERF_OPERACAO_ATUAL_) {
      payload.operacao = MEU_GIRO_PERF_OPERACAO_ATUAL_;
    }
    Object.keys(extras || {}).forEach(function(chave) {
      payload[chave] = extras[chave];
    });
    Logger.log('[Meu Giro][performance][' + escopo + '] ' + JSON.stringify(payload));
  } catch (e) {}
}

var MEU_GIRO_DIAGNOSTICO_LOGS_EXECUCAO_ = 0;
var LISTA_DESAFIOS_CACHE_EXECUCAO_ = null;

function buildListaDesafiosContexto_(ss) {
  var perfTotalInicio = meuGiroPerfNow_();
  if (LISTA_DESAFIOS_CACHE_EXECUCAO_ !== null) {
    meuGiroPerfLog_('obter-vinculos-desafio-usuario', 'cache_hit_lista_desafios', perfTotalInicio);
    meuGiroPerfLog_('obter-vinculos-desafio-usuario', 'buildListaDesafiosContexto_total', perfTotalInicio, {
      cache_lista_desafios: 'hit'
    });
    return LISTA_DESAFIOS_CACHE_EXECUCAO_;
  }

  meuGiroPerfLog_('obter-vinculos-desafio-usuario', 'cache_miss_lista_desafios', perfTotalInicio);
  var contexto = {
    periodos: { byAba: {}, byId: {}, byIdPeriodo: {} },
    status: { byId: {}, byIdPeriodo: {}, possuiColunaId: false },
    tipoMeta: { byId: {}, byIdPeriodo: {} },
    modalidade: { byId: {}, byIdPeriodo: {} },
    estadoOperacional: {configurado:false,estados:Object.create(null)}
  };
  var lista = ss.getSheetByName(SHEETS.LISTA_DESAFIOS || 'ListaDesafios');
  if (!lista) {
    LISTA_DESAFIOS_CACHE_EXECUCAO_ = contexto;
    meuGiroPerfLog_('obter-vinculos-desafio-usuario', 'buildListaDesafiosContexto_total', perfTotalInicio, {
      cache_lista_desafios: 'miss',
      quantidade_linhas_lista_desafios: 0
    });
    return contexto;
  }

  var perfLeituraInicio = meuGiroPerfNow_();
  if (typeof painelMG_incrementarAuditoriaCarregamentoInicial_ === 'function') {
    painelMG_incrementarAuditoriaCarregamentoInicial_('leituras_ListaDesafios');
  }
  var rows = lista.getDataRange().getValues();
  meuGiroPerfLog_('obter-vinculos-desafio-usuario', 'leitura_ListaDesafios_contexto', perfLeituraInicio, {
    quantidade_linhas_lista_desafios: rows && rows.length ? rows.length - 1 : 0
  });
  if (!rows || rows.length < 2) {
    LISTA_DESAFIOS_CACHE_EXECUCAO_ = contexto;
    meuGiroPerfLog_('obter-vinculos-desafio-usuario', 'buildListaDesafiosContexto_total', perfTotalInicio, {
      cache_lista_desafios: 'miss',
      quantidade_linhas_lista_desafios: rows && rows.length ? rows.length - 1 : 0
    });
    return contexto;
  }

  var map = buildHeaderMap_(rows[0]);
  contexto.estadoOperacional=meuGiroMapaEstadoOperacional_(rows);
  var idxAba = getOptionalColumnIndex_(map, ['aba', 'aba desafio', 'abadesafio']);
  var idxIdPeriodo = getOptionalColumnIndex_(map, [
    'id',
    'id_desafio',
    'id desafio',
    'id_desafio_lista',
    'id desafio lista',
    'id_desafio_base',
    'id desafio base'
  ]);
  var idxPeriodo = getOptionalColumnIndex_(map, ['periodo', 'período']);
  var idxNome = getOptionalColumnIndex_(map, [
    'nome_desafio',
    'nome desafio',
    'nome_desafio_lista',
    'nome desafio lista',
    'desafio',
    'nome'
  ]);
  var idxIdStatus = getOptionalColumnIndex_(map, [
    'id_desafio_lista',
    'id desafio lista',
    'id_desafio',
    'id desafio',
    'id'
  ]);
  var idxStatus = getOptionalColumnIndex_(map, [
    'status',
    'status_desafio',
    'status desafio',
    'status_lista',
    'situacao',
    'situação'
  ]);
  var idxTipoMeta = getOptionalColumnIndex_(map, [
    'tipo_meta',
    'tipo meta',
    'tipometa'
  ]);
  var idxModalidadeLista = getOptionalColumnIndex_(map, [
    'modalidade_esportiva', 'modalidade esportiva', 'modalidade'
  ]);

  if (idxAba === -1) idxAba = 1;
  if (idxIdStatus > -1 && idxStatus > -1) contexto.status.possuiColunaId = true;

  for (var i = 1; i < rows.length; i++) {
    var row = rows[i];
    var aba = normalizeText_(row[idxAba]);
    var idDesafioPeriodo = idxIdPeriodo > -1 ? normalizeText_(row[idxIdPeriodo]) : '';
    var nomeDesafio = idxNome > -1 ? normalizeText_(row[idxNome]) : '';
    var periodoTexto = idxPeriodo > -1 ? normalizeText_(row[idxPeriodo]) : '';
    var periodoMensal = idxPeriodo > -1
      ? normalizarPeriodoMensal_(row[idxPeriodo])
      : { inicio: '', fim: '' };
    var tipoMeta = idxTipoMeta > -1 ? normalizeText_(row[idxTipoMeta]).toUpperCase() : '';
    var modalidadeLista = meuGiroModalidadeCanonica_(idxModalidadeLista > -1 ? row[idxModalidadeLista] : '');
    var periodo = {
      inicio: periodoMensal.inicio,
      fim: periodoMensal.fim,
      periodo_desafio: periodoTexto,
      nome_desafio: nomeDesafio || aba,
      tipo_meta: tipoMeta
    };

    if (aba) {
      contexto.periodos.byAba[aba] = periodo;
    }

    if (idDesafioPeriodo) {
      contexto.periodos.byId[idDesafioPeriodo] = periodo;
      contexto.tipoMeta.byId[idDesafioPeriodo] = tipoMeta;
      contexto.modalidade.byId[idDesafioPeriodo] = modalidadeLista;

      var chaveIdPeriodo = chaveListaDesafioIdPeriodo_(idDesafioPeriodo, periodoTexto, periodo.inicio);
      if (chaveIdPeriodo) {
        contexto.periodos.byIdPeriodo[chaveIdPeriodo] = periodo;
        contexto.tipoMeta.byIdPeriodo[chaveIdPeriodo] = tipoMeta;
        contexto.modalidade.byIdPeriodo[chaveIdPeriodo] = modalidadeLista;
      }
    }

    if (contexto.status.possuiColunaId) {
      var idDesafioStatus = normalizeText_(row[idxIdStatus]);
      if (idDesafioStatus) {
        var statusLinha = normalizeText_(row[idxStatus]).toLowerCase();
        contexto.status.byId[idDesafioStatus] = statusLinha;
        var chaveStatusPeriodo = chaveListaDesafioIdPeriodo_(idDesafioStatus, periodoTexto, periodo.inicio);
        if (chaveStatusPeriodo) contexto.status.byIdPeriodo[chaveStatusPeriodo] = statusLinha;
      }
    }

    if (idDesafioPeriodo === '127' || idDesafioPeriodo === '128' || idDesafioPeriodo === '129') {
      if (typeof bug03PeriodoDesafioLogBackend_ === 'function') bug03PeriodoDesafioLogBackend_('buildListaDesafiosContexto_', {
        id_desafio: idDesafioPeriodo,
        nome_desafio: nomeDesafio || aba,
        periodo_desafio: periodoTexto,
        periodo_inicio: periodo.inicio,
        periodo_fim: periodo.fim,
        origem: 'ListaDesafios.Periodo -> periodos.byId[' + idDesafioPeriodo + ']'
      });
    }
  }

  LISTA_DESAFIOS_CACHE_EXECUCAO_ = contexto;
  meuGiroPerfLog_('obter-vinculos-desafio-usuario', 'buildListaDesafiosContexto_total', perfTotalInicio, {
    cache_lista_desafios: 'miss',
    quantidade_linhas_lista_desafios: rows.length - 1
  });
  return contexto;
}

function buildPeriodoOficialPorAbaEId_(ss) {
  return buildListaDesafiosContexto_(ss).periodos;
}

function buildMapaStatusDesafioListaPorId_(ss) {
  return buildListaDesafiosContexto_(ss).status;
}

function obterNomeDesafioListaPorId_(periodos, idDesafio, nomeAtual) {
  var atual = normalizeText_(nomeAtual);
  var id = normalizeText_(idDesafio);
  var periodoLista = id && periodos && periodos.byId ? periodos.byId[id] : null;
  var nomeLista = normalizeText_(periodoLista && periodoLista.nome_desafio);
  return nomeLista || atual;
}

function logMeuGiroDiagnostico_(mensagem, dados) {
  MEU_GIRO_DIAGNOSTICO_LOGS_EXECUCAO_++;
  if (!meuGiroPerfDebugAtivo_()) return;

  try {
    Logger.log('[Meu Giro][diagnostico] ' + mensagem + (dados ? ' ' + JSON.stringify(dados) : ''));
  } catch (e) {}
}

function extrairPeriodoDesafioTexto_(texto) {
  var bruto = normalizeText_(texto);
  if (!bruto) return { inicio: '', fim: '' };

  var iso = bruto.match(/(\d{4}-\d{2}-\d{2}).*?(\d{4}-\d{2}-\d{2})/);
  if (iso) return { inicio: normalizarDataISO_(iso[1]), fim: normalizarDataISO_(iso[2]) };

  var br = bruto.match(/(\d{2}\/\d{2}\/\d{4}).*?(\d{2}\/\d{2}\/\d{4})/);
  if (br) return { inicio: normalizarDataISO_(br[1]), fim: normalizarDataISO_(br[2]) };

  return normalizarPeriodoMensal_(bruto);
}

function periodoCompletoValido_(periodo) {
  return !!periodo &&
    isDataIsoValida_(periodo.inicio) &&
    isDataIsoValida_(periodo.fim) &&
    periodo.inicio <= periodo.fim;
}

function bug03PeriodoDesafioLogBackend_(etapa, dados) {
  if (!meuGiroPerfDebugAtivo_()) return;

  try {
    var payload = dados || {};
    Logger.log('[BUG03][periodo_desafio][' + etapa + '] ' + JSON.stringify({
      etapa: etapa,
      id_dgmb: normalizeText_(payload.id_dgmb),
      id_desafio: normalizeText_(payload.id_desafio),
      id_inscricao: normalizeText_(payload.id_inscricao),
      id_item_estoque: normalizeText_(payload.id_item_estoque),
      nome_desafio: normalizeText_(payload.nome_desafio || payload.nome),
      periodo_desafio: normalizeText_(payload.periodo_desafio),
      periodo_inicio: normalizeText_(payload.periodo_inicio),
      periodo_fim: normalizeText_(payload.periodo_fim),
      origem: normalizeText_(payload.origem)
    }));
  } catch (e) {}
}

function debugPeriodoDesafioBackend_(etapa, recebido, enviado, extra) {
  if (!meuGiroPerfDebugAtivo_()) return;

  try {
    var dados = extra || {};
    bug03PeriodoDesafioLogBackend_(etapa, {
      id_dgmb: dados.id_dgmb,
      id_desafio: dados.id_desafio,
      id_inscricao: dados.id_inscricao,
      id_item_estoque: dados.id_item_estoque,
      nome_desafio: dados.nome || dados.nome_desafio,
      periodo_desafio: enviado || recebido,
      periodo_inicio: dados.periodo_inicio,
      periodo_fim: dados.periodo_fim,
      origem: dados.origem || 'debugPeriodoDesafioBackend_'
    });
  } catch (e) {}
}

function chaveListaDesafioIdPeriodo_(idDesafio, periodoValor, inicioFallback) {
  var id = normalizeText_(idDesafio);
  if (!id) return '';

  var periodo = normalizarPeriodoMensal_(periodoValor);
  if (!periodoCompletoValido_(periodo)) {
    var inicio = normalizarDataISO_(inicioFallback);
    if (inicio) periodo = normalizarPeriodoMensal_(inicio.slice(0, 7));
  }
  if (!periodoCompletoValido_(periodo)) return '';

  return [id, periodo.inicio, periodo.fim].join('|');
}

function resolverPeriodoListaDesafio_(periodos, idDesafio, periodoValor, inicioFallback) {
  var mapa = periodos || {};
  var id = normalizeText_(idDesafio);
  var chave = chaveListaDesafioIdPeriodo_(id, periodoValor, inicioFallback);
  return (chave && mapa.byIdPeriodo && mapa.byIdPeriodo[chave]) ||
    (id && mapa.byId && mapa.byId[id]) ||
    { inicio: '', fim: '', periodo_desafio: '', nome_desafio: '', tipo_meta: '' };
}

function resolverTipoMetaListaDesafio_(tipoMetaCtx, idDesafio, periodoValor, inicioFallback) {
  var mapa = tipoMetaCtx || {};
  var id = normalizeText_(idDesafio);
  var chave = chaveListaDesafioIdPeriodo_(id, periodoValor, inicioFallback);
  if (chave && mapa.byIdPeriodo && Object.prototype.hasOwnProperty.call(mapa.byIdPeriodo, chave)) {
    return normalizeText_(mapa.byIdPeriodo[chave]).toUpperCase();
  }
  return id && mapa.byId ? normalizeText_(mapa.byId[id]).toUpperCase() : '';
}

function ehTipoMetaPrazoDias_(tipoMeta) {
  return normalizeText_(tipoMeta).toUpperCase() === 'PRAZO_DIAS';
}

function montarPeriodoHistoricoVinculo_(row, indices, periodoLista, contextoLog, tipoMeta) {
  var periodoTexto = indices.periodo > -1 ? normalizeText_(row[indices.periodo]) : '';
  var periodoDatasEspecificas = {
    inicio: indices.inicio > -1 ? normalizarDataISO_(row[indices.inicio]) : '',
    fim: indices.fim > -1 ? normalizarDataISO_(row[indices.fim]) : ''
  };
  var periodoTextoEspecifico = extrairPeriodoDesafioTexto_(periodoTexto);
  var periodo = { inicio: '', fim: '' };
  var origemPeriodo = '';
  var prazoDias = ehTipoMetaPrazoDias_(tipoMeta);

  // PRAZO_DIAS tem janela individual persistida na inscrição.
  // Sem consolidação/datas individuais completas, não usar a janela operacional da ListaDesafios.
  if (prazoDias) {
    if (periodoCompletoValido_(periodoDatasEspecificas)) {
      periodo = periodoDatasEspecificas;
      origemPeriodo = 'dgmbDesafios.data_inicio_desafio/data_fim_desafio[PRAZO_DIAS]';
    }
  } else if (periodoCompletoValido_(periodoTextoEspecifico)) {
    periodo = periodoTextoEspecifico;
    origemPeriodo = 'dgmbDesafios.periodo_desafio';
  } else if (periodoCompletoValido_(periodoLista)) {
    periodo = periodoLista;
    origemPeriodo = 'ListaDesafios.Periodo';
    logMeuGiroDiagnostico_('Fallback de período via ListaDesafios.Periodo usado.', contextoLog);
  } else if (periodoCompletoValido_(periodoDatasEspecificas)) {
    periodo = periodoDatasEspecificas;
    origemPeriodo = 'dgmbDesafios.data_inicio_desafio/data_fim_desafio';
  }

  if (!periodoCompletoValido_(periodo)) {
    logMeuGiroDiagnostico_('Desafio sem período de apuração válido para filtro histórico.', contextoLog);
  }

  var periodoDesafioEnviado = periodoTexto || normalizeText_(periodoLista && periodoLista.periodo_desafio) || '';
  debugPeriodoDesafioBackend_('obterVinculosDesafioUsuario_/montarPeriodoHistoricoVinculo_', periodoTexto, periodoDesafioEnviado, {
    id_dgmb: contextoLog && contextoLog.id_dgmb,
    id_desafio: contextoLog && contextoLog.id_desafio,
    id_inscricao: contextoLog && contextoLog.id_inscricao,
    id_item_estoque: contextoLog && contextoLog.id_item_estoque,
    nome: periodoLista && periodoLista.nome_desafio,
    periodo_inicio: periodo.inicio || '',
    periodo_fim: periodo.fim || '',
    origem: origemPeriodo + '; dgmbDesafios.periodo_desafio=' + periodoTexto + '; ListaDesafios.Periodo=' + normalizeText_(periodoLista && periodoLista.periodo_desafio)
  });

  return {
    inicio: periodo.inicio || '',
    fim: periodo.fim || '',
    periodo_desafio: periodoDesafioEnviado,
    nome_desafio: (periodoLista && periodoLista.nome_desafio) || ''
  };
}

function obterLinhasDgmbDesafiosUsuario_(cacheDesafios, idDgmb) {
  var perfIndiceInicio = meuGiroPerfNow_();
  var id = normalizeText_(idDgmb);
  var values = cacheDesafios.values || [];
  var cabecalho = cacheDesafios.header || [];
  var idxId = getOptionalColumnIndex_(cacheDesafios.map || {}, ['id_dgmb']);
  var linhasUsuario = [];

  if (id && idxId > -1) {
    for (var i = 1; i < values.length; i++) {
      if (normalizeText_(values[i][idxId]) === id) {
        linhasUsuario.push({
          numeroLinha: i + 1,
          valores: values[i]
        });
      }
    }
  }

  meuGiroPerfLog_('obter-vinculos-desafio-usuario', 'indice_dgmbDesafios_usuario', perfIndiceInicio, {
    quantidade_linhas_total: Math.max(values.length - 1, 0),
    quantidade_linhas_usuario: linhasUsuario.length,
    quantidade_blocos_lidos: 0,
    usou_cache_dgmbDesafios: cacheDesafios.usouCache
  });

  return {
    cabecalho: cabecalho,
    linhas: linhasUsuario,
    quantidadeLinhasTotal: Math.max(values.length - 1, 0)
  };
}

// Contrato compartilhado com Portal Giro: Estado_Operacional, não Status do catálogo.
function meuGiroMapaEstadoOperacional_(rows) {
  var map = buildHeaderMap_((rows||[])[0]||[]);
  var idxEstado=getOptionalColumnIndex_(map,['estado_operacional','estado operacional']);
  var idxId=getOptionalColumnIndex_(map,['id_desafio_lista','id desafio lista']);
  var estados=Object.create(null);
  if(idxEstado<0)return {configurado:false,estados:estados};
  (rows||[]).slice(1).forEach(function(row){
    var id=idxId>=0?normalizeText_(row[idxId]):'';
    if(!id)return;
    var estado=normalizeText_(row[idxEstado]).toUpperCase()||'EM_OPERACAO';
    estados[id]=Object.prototype.hasOwnProperty.call(estados,id)||['EM_OPERACAO','FECHADO_OPERACIONALMENTE','ARQUIVADO'].indexOf(estado)<0?'INDETERMINADO':estado;
  });
  return {configurado:true,estados:estados};
}
function meuGiroEstadoOperacional_(mapa,id) {
  if(!mapa||!mapa.configurado)return 'EM_OPERACAO';
  return mapa.estados[normalizeText_(id)]||'INDETERMINADO';
}
function meuGiroEstadoOperacionalAtual_(id) {
  var sh=getSpreadsheet_().getSheetByName(SHEETS.LISTA_DESAFIOS||'ListaDesafios');
  if(!sh)throw new Error('Catálogo indisponível para confirmar estado operacional.');
  return meuGiroEstadoOperacional_(meuGiroMapaEstadoOperacional_(sh.getDataRange().getValues()),id);
}
function meuGiroVinculoProtegido_(vinculo) {
  return !!(vinculo&&vinculo.estado_operacional&&vinculo.estado_operacional!=='EM_OPERACAO');
}

function obterVinculosDesafioUsuario_(idDgmb) {
  if (typeof painelMG_incrementarAuditoriaCarregamentoInicial_ === 'function') {
    painelMG_incrementarAuditoriaCarregamentoInicial_('obterVinculosDesafioUsuario_chamadas');
  }
  var perfTotalInicio = meuGiroPerfNow_();
  var perfEtapaInicio = perfTotalInicio;
  var logsDiagnosticoInicio = MEU_GIRO_DIAGNOSTICO_LOGS_EXECUCAO_ || 0;
  var id = normalizeText_(idDgmb);
  if (!id) return [];

  var ss = getSpreadsheet_();
  var contextoLista = buildListaDesafiosContexto_(ss);
  var periodos = contextoLista.periodos;
  var statusListaDesafios = contextoLista.status;
  var tipoMetaListaDesafios = contextoLista.tipoMeta || { byId: {}, byIdPeriodo: {} };
  perfEtapaInicio = meuGiroPerfNow_();
  var cacheDesafios = obterDgmbDesafiosCacheExecucao_('obterVinculosDesafioUsuario_');
  var abaDesafio = cacheDesafios.aba;
  var dadosUsuario = obterLinhasDgmbDesafiosUsuario_(cacheDesafios, id);
  meuGiroPerfLog_('obter-vinculos-desafio-usuario', 'leitura_dgmbDesafios', perfEtapaInicio, {
    quantidade_linhas_dgmbDesafios: dadosUsuario.quantidadeLinhasTotal,
    quantidade_linhas_dgmbDesafios_usuario: dadosUsuario.linhas.length,
    usou_cache_dgmbDesafios: cacheDesafios.usouCache
  });
  if (!dadosUsuario.cabecalho.length || !dadosUsuario.linhas.length) return [];

  var map = buildHeaderMap_(dadosUsuario.cabecalho);
  var idxId = getOptionalColumnIndex_(map, ['id_dgmb']);
  if (idxId === -1) return [];

  var idxMeta = getOptionalColumnIndex_(map, ['distancia_km', 'distancia km']);
  var idxInscricao = getOptionalColumnIndex_(map, ['id_inscricao', 'id inscrição', 'id inscricao']);
  var idxIdDesafio = getIdDesafioColumnIndex_(map);
  var idxObs = getOptionalColumnIndex_(map, ['observacao', 'observação']);
  var idxItem = getOptionalColumnIndex_(map, ['id_item_estoque', 'id item estoque']);
  var idxTipoDesafio = getOptionalColumnIndex_(map, ['tipo_do_desafio', 'tipo do desafio', 'tipo_desafio', 'tipo desafio']);
  var idxStatusDesafio = getOptionalColumnIndex_(map, ['status_desafio', 'status desafio']);
  var idxStatusUsuarioDesafio = getOptionalColumnIndex_(map, ['status_usuario_desafio', 'status usuário desafio', 'status usuario desafio']);
  var idxStatusValidacaoCertificado = getOptionalColumnIndex_(map, ['status_validacao_certificado']);
  var idxStatusPag = getOptionalColumnIndex_(map, ['status_pagamento', 'pagamento_status', 'pagamento', 'pix_status']);
  var idxStatusInscricao = getOptionalColumnIndex_(map, ['status_inscricao', 'status inscrição']);
  var idxConfirmacao = getOptionalColumnIndex_(map, ['confirmacao', 'confirmação', 'confirmado', 'inscricao_confirmada']);
  var idxPeriodoHistorico = getOptionalColumnIndex_(map, MEU_GIRO_PERIODO_DESAFIO_ALIASES_);
  var idxInicioHistorico = getOptionalColumnIndex_(map, ['data_inicio_desafio', 'data inicio desafio', 'data início desafio']);
  var idxFimHistorico = getOptionalColumnIndex_(map, ['data_fim_desafio', 'data fim desafio']);
  var idxPrazoDias = getOptionalColumnIndex_(map, ['prazo_dias', 'prazo dias']);
  var idxModalidadeInscricao = getOptionalColumnIndex_(map, [
    'modalidade_esportiva', 'modalidade esportiva', 'modalidade'
  ]);

  var vinculos = [];
  var chaves = {};

  perfEtapaInicio = meuGiroPerfNow_();
  for (var i = 0; i < dadosUsuario.linhas.length; i++) {
    var linhaUsuario = dadosUsuario.linhas[i];
    var row = linhaUsuario.valores;
    var numeroLinha = linhaUsuario.numeroLinha;

    var idDesafio = obterIdDesafioRegistro_(row, idxIdDesafio, idxObs);
    var idInscricao = idxInscricao > -1 ? normalizeText_(row[idxInscricao]) : '';
    var idItem = idxItem > -1 ? normalizeText_(row[idxItem]) : '';
    var tipoDesafio = idxTipoDesafio > -1 ? normalizeText_(row[idxTipoDesafio]) : '';
    var tipoSemAcento = tipoDesafio.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    var ehNormal = tipoSemAcento === 'normal';
    var metaKm = idxMeta > -1 ? parseLocalizedNumber_(row[idxMeta]) : 0;

    var statusInscricao = idxStatusInscricao > -1 ? normalizeText_(row[idxStatusInscricao]) : '';
    var statusConfirmacao = idxConfirmacao > -1 ? normalizeText_(row[idxConfirmacao]) : '';
    var statusPagamento = idxStatusPag > -1 ? normalizeText_(row[idxStatusPag]) : '';
    var statusDesafio = idxStatusDesafio > -1 ? normalizeText_(row[idxStatusDesafio]) : '';
    var statusUsuarioDesafio = idxStatusUsuarioDesafio > -1 ? normalizeText_(row[idxStatusUsuarioDesafio]) : '';
    var statusValidacaoCertificado = idxStatusValidacaoCertificado > -1 ? normalizeText_(row[idxStatusValidacaoCertificado]) : '';

    if (!idDesafio) {
      logMeuGiroDiagnostico_('Vínculo sem ID_DESAFIO identificável.', {
        id_dgmb: id,
        linha: numeroLinha,
        id_item_estoque: idItem || ''
      });
    }

    var validacao = validarInscricaoMinima_({
      status_inscricao: statusInscricao || statusUsuarioDesafio,
      status_confirmacao: statusConfirmacao,
      status_pagamento: statusPagamento
    });
    var aptoBase = validacao.valida && !inscricaoTemBloqueioMinimo_(statusUsuarioDesafio);
    var statusLista = idDesafio ? (statusListaDesafios.byId[idDesafio] || '') : '';

    if (ehNormal && idDesafio && statusLista && statusLista !== 'ativo') {
      logMeuGiroDiagnostico_('Desafio histórico preservado mesmo com ListaDesafios.Status inativo.', {
        id_dgmb: id,
        id_desafio: idDesafio,
        status_lista: statusLista
      });
    }

    var apto = ehNormal
      ? aptoBase && !!idDesafio && metaKm > 0
      : aptoBase;

    var periodoTextoHistorico = idxPeriodoHistorico > -1 ? normalizeText_(row[idxPeriodoHistorico]) : '';
    var inicioHistorico = idxInicioHistorico > -1 ? row[idxInicioHistorico] : '';
    var periodoLista = (idDesafio && periodos.byId[idDesafio]) || (!ehNormal && periodos.byAba[abaDesafio]) || { inicio: '', fim: '', nome_desafio: '' };
    // A modalidade gravada na inscrição é a fonte primária. A lista é fallback;
    // dados legados anteriores à coluna permanecem classificados como Ciclismo.
    var modalidadeVinculo = meuGiroModalidadeCanonica_(
      idxModalidadeInscricao > -1 && normalizeText_(row[idxModalidadeInscricao])
        ? row[idxModalidadeInscricao]
        : ((contextoLista.modalidade && contextoLista.modalidade.byId[idDesafio]) || '')
    );
    periodoLista.nome_desafio = obterNomeDesafioListaPorId_(periodos, idDesafio, periodoLista.nome_desafio);

    var tipoMeta = resolverTipoMetaListaDesafio_(tipoMetaListaDesafios, idDesafio, periodoTextoHistorico, inicioHistorico) ||
      normalizeText_(periodoLista && periodoLista.tipo_meta).toUpperCase();
    var prazoDias = idxPrazoDias > -1 ? parseInt(row[idxPrazoDias], 10) || 0 : 0;
    if (prazoDias > 0) tipoMeta = 'PRAZO_DIAS';

    var periodo = montarPeriodoHistoricoVinculo_(row, {
      periodo: idxPeriodoHistorico,
      inicio: idxInicioHistorico,
      fim: idxFimHistorico
    }, periodoLista, {
      id_dgmb: id,
      id_desafio: idDesafio || '',
      id_inscricao: idInscricao || '',
      id_item_estoque: idItem || '',
      linha: numeroLinha
    }, tipoMeta);

    var chave = [id, idInscricao, idDesafio, idItem || ('META_' + Math.round((metaKm + Number.EPSILON) * 10) / 10)].join('|');
    if (chaves[chave]) continue;
    chaves[chave] = true;

    var vinculoPeriodoDesafio = periodo.periodo_desafio || '';
    debugPeriodoDesafioBackend_('obterVinculosDesafioUsuario_', periodo.periodo_desafio, vinculoPeriodoDesafio, {
      id_dgmb: id,
      id_desafio: idDesafio || '',
      id_inscricao: idInscricao || '',
      id_item_estoque: idItem || '',
      nome: periodo.nome_desafio || abaDesafio || '',
      periodo_inicio: periodo.inicio || '',
      periodo_fim: periodo.fim || '',
      origem: 'vinculo final; dgmbDesafios ou ListaDesafios'
    });

    vinculos.push({
      id_dgmb: id,
      id_inscricao: idInscricao,
      linha_inscricao: numeroLinha,
      id_desafio: idDesafio,
      id_item_estoque: idItem,
      meta_km: metaKm,
      modalidade_esportiva: modalidadeVinculo,
      status_desafio: statusDesafio,
      status_usuario_desafio: statusUsuarioDesafio,
      status_pagamento: statusPagamento,
      status_lista_desafios: statusLista,
      estado_operacional: meuGiroEstadoOperacional_(contextoLista.estadoOperacional,idDesafio),
      status_validacao_certificado: statusValidacaoCertificado,
      apto: apto,
      periodo_inicio: periodo.inicio || '',
      periodo_fim: periodo.fim || '',
      periodo_desafio: vinculoPeriodoDesafio,
      nome_desafio: periodo.nome_desafio || abaDesafio || '',
      aba_desafio: abaDesafio
    });
  }

  meuGiroPerfLog_('obter-vinculos-desafio-usuario', 'montagem_vinculos', perfEtapaInicio, {
    quantidade_linhas_dgmbDesafios: dadosUsuario.quantidadeLinhasTotal,
    quantidade_linhas_dgmbDesafios_usuario: dadosUsuario.linhas.length,
    quantidade_vinculos_do_usuario: vinculos.length,
    quantidade_logs_diagnostico: (MEU_GIRO_DIAGNOSTICO_LOGS_EXECUCAO_ || 0) - logsDiagnosticoInicio
  });
  meuGiroPerfLog_('obter-vinculos-desafio-usuario', 'obterVinculosDesafioUsuario_otimizado', perfTotalInicio, {
    quantidade_vinculos: vinculos.length
  });
  meuGiroPerfLog_('obter-vinculos-desafio-usuario', 'obterVinculosDesafioUsuario_total', perfTotalInicio, {
    quantidade_linhas_dgmbDesafios: dadosUsuario.quantidadeLinhasTotal,
    quantidade_linhas_dgmbDesafios_usuario: dadosUsuario.linhas.length,
    quantidade_vinculos_do_usuario: vinculos.length,
    quantidade_logs_diagnostico: (MEU_GIRO_DIAGNOSTICO_LOGS_EXECUCAO_ || 0) - logsDiagnosticoInicio
  });

  return vinculos;
}

function obterActivityIdRegistroKm_(registro) {
  return normalizeText_(firstFilledValue_(registro || {}, [
    'activity_id', 'Activity_ID', 'activity id', 'id_atividade', 'ID_Atividade'
  ]));
}

function obterRegistrosKmUsuario_(idDgmb, opcoes) {
  var perfTotalInicio = meuGiroPerfNow_();
  var id = normalizeText_(idDgmb);
  if (!id) return [];

  var perfEtapaInicio = meuGiroPerfNow_();
  var registrosContexto = obterRegistrosKmObjetosReaproveitados_(id, opcoes);
  var registros = registrosContexto.valores;
  meuGiroPerfLog_('obter-registros-km-usuario', registrosContexto.reaproveitados ? 'leitura_REGISTRO_KM_reaproveitada' : 'leitura_REGISTRO_KM', perfEtapaInicio, {
    quantidade_linhas_registro_km: registros.length
  });
  var out = [];
  var activityIdsIncluidos = {};

  for (var i = 0; i < registros.length; i++) {
    var r = registros[i];
    var rowId = normalizeText_(firstFilledValue_(r, ['ID_DGMB', 'id_dgmb']));
    if (rowId !== id) continue;

    var activityId = obterActivityIdRegistroKm_(r);
    if (activityId) {
      if (activityIdsIncluidos[activityId]) continue;
      activityIdsIncluidos[activityId] = true;
    }

    out.push({
      data_atividade: normalizarDataISO_(firstFilledValue_(r, ['Data_Atividade', 'Data', 'data_atividade', 'data'])),
      km: parseLocalizedNumber_(firstFilledValue_(r, ['KM', 'km'])),
      modalidade_esportiva: meuGiroModalidadeRegistro_(r)
    });
  }

  meuGiroPerfLog_('obter-registros-km-usuario', 'obterRegistrosKmUsuario_total', perfTotalInicio, {
    quantidade_registros_usuario: out.length
  });
  return out;
}

function meuGiroResumoHeaders_() {
  return [
    'Timestamp_Atualizacao',
    'ID_INSCRICAO',
    'ID_DGMB',
    'ID_DESAFIO',
    'id_item_estoque',
    'Meta_KM',
    'Distancia_Realizada',
    'Percentual_Concluido',
    'Status_Apuracao'
  ];
}

function meuGiroResumoObterLayout_(headerRow, sheetName) {
  var map = buildHeaderMap_(headerRow || []);
  var camposObrigatorios = [
    ['timestamp_atualizacao'],
    ['id_dgmb'],
    ['id_desafio'],
    ['id_item_estoque', 'id item estoque'],
    ['meta_km', 'meta km'],
    ['distancia_realizada', 'distancia realizada'],
    ['percentual_concluido', 'percentual concluido', 'percentual concluído'],
    ['status_apuracao', 'status apuracao', 'status apuração']
  ];

  for (var i = 0; i < camposObrigatorios.length; i++) {
    if (getOptionalColumnIndex_(map, camposObrigatorios[i]) === -1) {
      throw new Error(
        'Estrutura inválida na aba ' + sheetName +
        '. Cabeçalho obrigatório não encontrado: ' + camposObrigatorios[i][0]
      );
    }
  }

  return {
    map: map,
    possuiIdInscricao: getOptionalColumnIndex_(map, ['id_inscricao', 'id inscrição', 'id inscricao']) > -1
  };
}

function ensureMeuGiroResumoSheet_() {
  var ss = getSpreadsheet_();
  var sheetName = SHEETS.MEU_GIRO_RESUMO || 'MEU_GIRO_RESUMO';
  var sh = ss.getSheetByName(sheetName);
  var headers = meuGiroResumoHeaders_();

  if (!sh) {
    sh = ss.insertSheet(sheetName);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    return sh;
  }

  var ultimaColuna = Math.max(sh.getLastColumn(), 1);
  var atual = sh.getRange(1, 1, 1, ultimaColuna).getValues()[0];
  var possuiCabecalho = false;
  for (var i = 0; i < atual.length; i++) {
    if (normalizeText_(atual[i])) {
      possuiCabecalho = true;
      break;
    }
  }

  if (!possuiCabecalho) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    return sh;
  }

  meuGiroResumoObterLayout_(atual, sheetName);
  return sh;
}

function meuGiroResumoBuildChave_(idDgmb, idDesafio, idItemEstoque, metaKm, idInscricao) {
  var inscricao = normalizeText_(idInscricao);
  if (inscricao) return 'INSCRICAO|' + inscricao;

  var id = normalizeText_(idDgmb);
  var desafio = normalizeText_(idDesafio);
  var item = normalizeText_(idItemEstoque);
  var meta = Math.round((parseLocalizedNumber_(metaKm) + Number.EPSILON) * 10) / 10;

  return [id, desafio, item || ('META_' + meta)].join('|');
}

function calcularStatusMeuGiroPorPercentual_(percentualConcluido) {
  return parseLocalizedNumber_(percentualConcluido) >= 100
    ? 'CONCLUIDO'
    : 'STATUS_EM_ANALISE';
}

function obterMeuGiroResumoAtualizado_(idDgmb) {
  var id = normalizeText_(idDgmb);
  if (!id) return [];

  var ss = getSpreadsheet_();
  var sheetName = SHEETS.MEU_GIRO_RESUMO || 'MEU_GIRO_RESUMO';
  var shResumo = ss.getSheetByName(sheetName);
  if (!shResumo) return [];

  var valoresResumo = shResumo.getDataRange().getValues();
  if (!valoresResumo || valoresResumo.length < 2) return [];

  var layoutResumo = meuGiroResumoObterLayout_(valoresResumo[0] || [], sheetName);
  var mapResumo = layoutResumo.map;
  var idxInscricaoResumo = getOptionalColumnIndex_(mapResumo, ['id_inscricao', 'id inscrição', 'id inscricao']);
  var idxId = getOptionalColumnIndex_(mapResumo, ['id_dgmb']);
  var idxDesafio = getOptionalColumnIndex_(mapResumo, ['id_desafio']);
  var idxItem = getOptionalColumnIndex_(mapResumo, ['id_item_estoque', 'id item estoque']);
  var idxMetaResumo = getOptionalColumnIndex_(mapResumo, ['meta_km', 'meta km']);
  var idxDistanciaResumo = getOptionalColumnIndex_(mapResumo, ['distancia_realizada', 'distancia realizada']);
  var idxPercentualResumo = getOptionalColumnIndex_(mapResumo, ['percentual_concluido', 'percentual concluido', 'percentual concluído']);
  var idxStatusResumo = getOptionalColumnIndex_(mapResumo, ['status_apuracao', 'status apuracao', 'status apuração']);

  var vinculos = obterVinculosDesafioUsuario_(id) || [];
  var vinculosPorChave = {};
  for (var v = 0; v < vinculos.length; v++) {
    var vinculo = vinculos[v] || {};
    var chaveVinculo = meuGiroResumoBuildChave_(
      id,
      vinculo.id_desafio,
      vinculo.id_item_estoque,
      vinculo.meta_km,
      idxInscricaoResumo > -1 ? vinculo.id_inscricao : ''
    );
    vinculosPorChave[chaveVinculo] = vinculo;
  }

  var saida = [];
  for (var i = 1; i < valoresResumo.length; i++) {
    var row = valoresResumo[i] || [];
    if (normalizeText_(row[idxId]) !== id) continue;

    var idInscricao = idxInscricaoResumo > -1 ? normalizeText_(row[idxInscricaoResumo]) : '';
    var meta = parseLocalizedNumber_(row[idxMetaResumo]);
    var chave = meuGiroResumoBuildChave_(
      row[idxId],
      row[idxDesafio],
      row[idxItem],
      meta,
      idxInscricaoResumo > -1 ? idInscricao : ''
    );
    var vinculoAtual = vinculosPorChave[chave] || {};

    var resumoPeriodoDesafio = normalizeText_(vinculoAtual.periodo_desafio);
    debugPeriodoDesafioBackend_('obterMeuGiroResumoAtualizado_', vinculoAtual.periodo_desafio, resumoPeriodoDesafio, {
      id_dgmb: id,
      id_desafio: normalizeText_(row[idxDesafio]),
      id_inscricao: idInscricao,
      id_item_estoque: normalizeText_(row[idxItem]),
      nome: vinculoAtual.nome_desafio,
      periodo_inicio: vinculoAtual.periodo_inicio,
      periodo_fim: vinculoAtual.periodo_fim,
      origem: 'obterVinculosDesafioUsuario_ -> objeto de saída pesado'
    });

    saida.push({
      id_inscricao: idInscricao,
      id_dgmb: id,
      id_desafio: normalizeText_(row[idxDesafio]),
      id_item_estoque: normalizeText_(row[idxItem]),
      nome_desafio: normalizeText_(vinculoAtual.nome_desafio),
      meta_km: Math.round((meta + Number.EPSILON) * 10) / 10,
      distancia_realizada: Math.round((parseLocalizedNumber_(row[idxDistanciaResumo]) + Number.EPSILON) * 10) / 10,
      percentual_concluido: Math.round((parseLocalizedNumber_(row[idxPercentualResumo]) + Number.EPSILON) * 10) / 10,
      status_apuracao: normalizeText_(row[idxStatusResumo]),
      modalidade_esportiva: meuGiroModalidadeCanonica_(vinculoAtual.modalidade_esportiva || ''),
      status_validacao_certificado: normalizeText_(vinculoAtual.status_validacao_certificado).toUpperCase(),
      status_desafio: normalizeText_(vinculoAtual.status_desafio),
      status_usuario_desafio: normalizeText_(vinculoAtual.status_usuario_desafio),
      status_pagamento: normalizeText_(vinculoAtual.status_pagamento),
      status_lista_desafios: normalizeText_(vinculoAtual.status_lista_desafios),
      periodo_inicio: normalizarDataISO_(vinculoAtual.periodo_inicio) || '',
      periodo_fim: normalizarDataISO_(vinculoAtual.periodo_fim) || '',
      periodo_desafio: resumoPeriodoDesafio
    });
  }

  return saida;
}

function buildPeriodosDgmbDesafiosPorChave_(cacheDesafios, idDgmb, contextoLista) {
  var id = normalizeText_(idDgmb);
  var values = cacheDesafios && cacheDesafios.values ? cacheDesafios.values : [];
  var map = cacheDesafios && cacheDesafios.map ? cacheDesafios.map : {};
  var periodos = {
    byResumoKey: {},
    byDesafio: {},
    detalhePorResumoKey: {},
    detalhePorDesafio: {},
    statusPorResumoKey: {},
    statusPorDesafio: {},
    prazoIndividualPorResumoKey: {},
    prazoIndividualPorDesafio: {},
    inscricoesAptas: {}
  };

  if (!id || !values || values.length < 2) return periodos;

  contextoLista = contextoLista || {};
  var periodosLista = contextoLista.periodos || { byId: {}, byIdPeriodo: {} };
  var tipoMetaLista = contextoLista.tipoMeta || { byId: {}, byIdPeriodo: {} };

  var idxId = getOptionalColumnIndex_(map, ['id_dgmb']);
  var idxPeriodo = getOptionalColumnIndex_(map, MEU_GIRO_PERIODO_DESAFIO_ALIASES_);
  var idxInicio = getOptionalColumnIndex_(map, ['data_inicio_desafio', 'data inicio desafio', 'data início desafio']);
  var idxFim = getOptionalColumnIndex_(map, ['data_fim_desafio', 'data fim desafio']);
  var idxInscricao = getOptionalColumnIndex_(map, ['id_inscricao', 'id inscrição', 'id inscricao']);
  var idxIdDesafio = getIdDesafioColumnIndex_(map);
  var idxObs = getOptionalColumnIndex_(map, ['observacao', 'observação']);
  var idxItem = getOptionalColumnIndex_(map, ['id_item_estoque', 'id item estoque']);
  var idxMeta = getOptionalColumnIndex_(map, ['distancia_km', 'distancia km', 'meta_km', 'meta km']);
  var idxTipo = getOptionalColumnIndex_(map, ['tipo_do_desafio', 'tipo do desafio', 'tipo_desafio', 'tipo desafio']);
  var idxStatusUsuarioDesafio = getOptionalColumnIndex_(map, ['status_usuario_desafio', 'status usuário desafio', 'status usuario desafio']);
  var idxStatusValidacaoCertificado = getOptionalColumnIndex_(map, ['status_validacao_certificado']);
  var idxStatusDesafio = getOptionalColumnIndex_(map, ['status_desafio', 'status desafio']);
  var idxStatusPag = getOptionalColumnIndex_(map, ['status_pagamento', 'pagamento_status', 'pagamento', 'pix_status']);
  var idxStatusInscricao = getOptionalColumnIndex_(map, ['status_inscricao', 'status inscrição']);
  var idxConfirmacao = getOptionalColumnIndex_(map, ['confirmacao', 'confirmação', 'confirmado', 'inscricao_confirmada']);
  var idxPrazoDias = getOptionalColumnIndex_(map, ['prazo_dias', 'prazo dias']);
  var idxConsolidacao = getOptionalColumnIndex_(map, ['data_consolidacao', 'data consolidação', 'data consolidacao']);
  var idxModalidadeInscricao = getOptionalColumnIndex_(map, [
    'modalidade_esportiva', 'modalidade esportiva', 'modalidade'
  ]);

  if (idxId === -1) return periodos;

  // Compatibilidade: quando MEU_GIRO_RESUMO ainda não possui ID_INSCRICAO,
  // o leitor leve monta a chave composta legada. Criamos esse alias somente
  // quando ele identifica um único vínculo moderno, evitando contaminação
  // entre duas inscrições equivalentes do mesmo desafio.
  var aliasLegadoVinculos = {};
  for (var aliasIdx = 1; aliasIdx < values.length; aliasIdx++) {
    var rowAlias = values[aliasIdx] || [];
    if (normalizeText_(rowAlias[idxId]) !== id) continue;

    var idInscricaoAlias = idxInscricao > -1 ? normalizeText_(rowAlias[idxInscricao]) : '';
    var idDesafioAlias = obterIdDesafioRegistro_(rowAlias, idxIdDesafio, idxObs);
    var idItemAlias = idxItem > -1 ? normalizeText_(rowAlias[idxItem]) : '';
    var metaAlias = idxMeta > -1 ? parseLocalizedNumber_(rowAlias[idxMeta]) : 0;
    var chaveAlias = meuGiroResumoBuildChave_(id, idDesafioAlias, idItemAlias, metaAlias, '');
    if (!chaveAlias) continue;

    var assinaturaAlias = idInscricaoAlias
      ? 'INSCRICAO|' + idInscricaoAlias
      : [
          'LEGADO',
          idDesafioAlias,
          idItemAlias,
          Math.round((metaAlias + Number.EPSILON) * 10) / 10,
          idxPeriodo > -1 ? normalizeText_(rowAlias[idxPeriodo]) : '',
          idxInicio > -1 ? normalizarDataISO_(rowAlias[idxInicio]) : '',
          idxFim > -1 ? normalizarDataISO_(rowAlias[idxFim]) : '',
          idxStatusUsuarioDesafio > -1 ? normalizeText_(rowAlias[idxStatusUsuarioDesafio]) : '',
          idxStatusDesafio > -1 ? normalizeText_(rowAlias[idxStatusDesafio]) : '',
          idxStatusPag > -1 ? normalizeText_(rowAlias[idxStatusPag]) : ''
        ].join('|');

    if (!aliasLegadoVinculos[chaveAlias]) aliasLegadoVinculos[chaveAlias] = {};
    aliasLegadoVinculos[chaveAlias][assinaturaAlias] = true;
  }

  var aliasLegadoContagem = {};
  for (var chaveAliasContagem in aliasLegadoVinculos) {
    if (!Object.prototype.hasOwnProperty.call(aliasLegadoVinculos, chaveAliasContagem)) continue;
    aliasLegadoContagem[chaveAliasContagem] = Object.keys(aliasLegadoVinculos[chaveAliasContagem]).length;
  }

  for (var i = 1; i < values.length; i++) {
    var row = values[i] || [];
    if (normalizeText_(row[idxId]) !== id) continue;

    var periodoTexto = idxPeriodo > -1 ? normalizeText_(row[idxPeriodo]) : '';
    var periodoDatas = {
      inicio: idxInicio > -1 ? normalizarDataISO_(row[idxInicio]) : '',
      fim: idxFim > -1 ? normalizarDataISO_(row[idxFim]) : ''
    };
    var periodoTextoNormalizado = extrairPeriodoDesafioTexto_(periodoTexto);
    var idDesafio = obterIdDesafioRegistro_(row, idxIdDesafio, idxObs);
    var periodoLista = resolverPeriodoListaDesafio_(periodosLista, idDesafio, periodoTexto, periodoDatas.inicio);
    var tipoMeta = resolverTipoMetaListaDesafio_(tipoMetaLista, idDesafio, periodoTexto, periodoDatas.inicio) ||
      normalizeText_(periodoLista && periodoLista.tipo_meta).toUpperCase();
    var prazoDias = idxPrazoDias > -1 ? parseInt(row[idxPrazoDias], 10) || 0 : 0;
    if (prazoDias > 0) tipoMeta = 'PRAZO_DIAS';
    var ehPrazoIndividual = ehTipoMetaPrazoDias_(tipoMeta);
    var consolidadoPrazo = ehPrazoIndividual && idxConsolidacao > -1 && !!row[idxConsolidacao];

    var periodoDetalhe;
    if (ehPrazoIndividual) {
      // Regra oficial do Portal Giro: PRAZO_DIAS usa exclusivamente a janela
      // individual persistida após consolidação. Nunca herda o fim mensal.
      periodoDetalhe = consolidadoPrazo && periodoCompletoValido_(periodoDatas)
        ? { inicio: periodoDatas.inicio, fim: periodoDatas.fim, periodo_desafio: periodoTexto }
        : { inicio: '', fim: '', periodo_desafio: periodoTexto };
    } else {
      periodoDetalhe = periodoCompletoValido_(periodoTextoNormalizado)
        ? { inicio: periodoTextoNormalizado.inicio, fim: periodoTextoNormalizado.fim, periodo_desafio: periodoTexto }
        : periodoCompletoValido_(periodoLista)
          ? { inicio: periodoLista.inicio, fim: periodoLista.fim, periodo_desafio: periodoTexto || normalizeText_(periodoLista.periodo_desafio) }
          : periodoCompletoValido_(periodoDatas)
            ? { inicio: periodoDatas.inicio, fim: periodoDatas.fim, periodo_desafio: periodoTexto }
            : { inicio: '', fim: '', periodo_desafio: periodoTexto };
    }


    var idItem = idxItem > -1 ? normalizeText_(row[idxItem]) : '';
    var meta = idxMeta > -1 ? parseLocalizedNumber_(row[idxMeta]) : 0;
    var idInscricao = idxInscricao > -1 ? normalizeText_(row[idxInscricao]) : '';
    var chave = meuGiroResumoBuildChave_(id, idDesafio, idItem, meta, idInscricao);
    var chaveLegadaUnica = idInscricao
      ? meuGiroResumoBuildChave_(id, idDesafio, idItem, meta, '')
      : '';

    var statusUsuarioDesafio = idxStatusUsuarioDesafio > -1 ? normalizeText_(row[idxStatusUsuarioDesafio]) : '';
    var statusDgmb = {
      modalidade_esportiva: meuGiroModalidadeCanonica_(
        idxModalidadeInscricao > -1 && normalizeText_(row[idxModalidadeInscricao])
          ? row[idxModalidadeInscricao]
          : ((contextoLista.modalidade &&
              contextoLista.modalidade.byId[idDesafio]) || '')
      ),
      status_usuario_desafio: statusUsuarioDesafio,
      status_validacao_certificado: idxStatusValidacaoCertificado > -1 ? normalizeText_(row[idxStatusValidacaoCertificado]).toUpperCase() : '',
      status_desafio: idxStatusDesafio > -1 ? normalizeText_(row[idxStatusDesafio]) : '',
      status_pagamento: idxStatusPag > -1 ? normalizeText_(row[idxStatusPag]) : '',
      tipo_meta: tipoMeta || '',
      prazo_dias: prazoDias || 0
    };

    var tipoDesafio = idxTipo > -1 ? normalizeText_(row[idxTipo]) : '';
    var tipoSemAcento = tipoDesafio.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    var ehNormal = tipoSemAcento === 'normal';
    var validacao = validarInscricaoMinima_({
      status_inscricao: idxStatusInscricao > -1 ? normalizeText_(row[idxStatusInscricao]) || statusUsuarioDesafio : statusUsuarioDesafio,
      status_confirmacao: idxConfirmacao > -1 ? normalizeText_(row[idxConfirmacao]) : '',
      status_pagamento: idxStatusPag > -1 ? normalizeText_(row[idxStatusPag]) : ''
    });
    var aptoBase = validacao.valida && !inscricaoTemBloqueioMinimo_(statusUsuarioDesafio);
    var apto = ehNormal ? aptoBase && !!idDesafio && meta > 0 : aptoBase;
    if (idInscricao && apto && meuGiroEstadoOperacional_(contextoLista.estadoOperacional,idDesafio)==='EM_OPERACAO') periodos.inscricoesAptas[idInscricao] = true;

    if (chave) {
      if (periodoTexto && !periodos.byResumoKey[chave]) periodos.byResumoKey[chave] = periodoTexto;
      if (!periodos.detalhePorResumoKey[chave]) periodos.detalhePorResumoKey[chave] = periodoDetalhe;
      if (ehPrazoIndividual) periodos.prazoIndividualPorResumoKey[chave] = true;
      if (!periodos.statusPorResumoKey[chave]) periodos.statusPorResumoKey[chave] = statusDgmb;
    }

    if (chaveLegadaUnica && aliasLegadoContagem[chaveLegadaUnica] === 1) {
      if (periodoTexto && !periodos.byResumoKey[chaveLegadaUnica]) periodos.byResumoKey[chaveLegadaUnica] = periodoTexto;
      if (!periodos.detalhePorResumoKey[chaveLegadaUnica]) periodos.detalhePorResumoKey[chaveLegadaUnica] = periodoDetalhe;
      if (ehPrazoIndividual) periodos.prazoIndividualPorResumoKey[chaveLegadaUnica] = true;
      if (!periodos.statusPorResumoKey[chaveLegadaUnica]) periodos.statusPorResumoKey[chaveLegadaUnica] = statusDgmb;
    }

    if (idDesafio && !idInscricao) {
      if (periodoTexto && !periodos.byDesafio[idDesafio]) periodos.byDesafio[idDesafio] = periodoTexto;
      if (!periodos.detalhePorDesafio[idDesafio]) periodos.detalhePorDesafio[idDesafio] = periodoDetalhe;
      if (ehPrazoIndividual) periodos.prazoIndividualPorDesafio[idDesafio] = true;
      if (!periodos.statusPorDesafio[idDesafio]) periodos.statusPorDesafio[idDesafio] = statusDgmb;
    }
  }

  return periodos;
}

function meuGiroResumoPossuiInscricaoAusente_(valoresResumo, idxId, idxInscricaoResumo, idDgmb, inscricoesAptas) {
  if (idxInscricaoResumo < 0 || !inscricoesAptas) return false;

  var existentes = {};
  for (var i = 1; i < (valoresResumo || []).length; i++) {
    var row = valoresResumo[i] || [];
    if (normalizeText_(row[idxId]) !== idDgmb) continue;
    var idInscricao = normalizeText_(row[idxInscricaoResumo]);
    if (idInscricao) existentes[idInscricao] = true;
  }

  var ids = Object.keys(inscricoesAptas);
  for (var j = 0; j < ids.length; j++) {
    if (!existentes[ids[j]]) return true;
  }
  return false;
}

function meuGiroResumoReconciliarPrazoDiasUmaVez_(idDgmb, periodosDgmbDesafios) {
  var id = normalizeText_(idDgmb);
  if (!id || !periodosDgmbDesafios) return false;

  var porResumo = periodosDgmbDesafios.prazoIndividualPorResumoKey || {};
  var porDesafio = periodosDgmbDesafios.prazoIndividualPorDesafio || {};
  if (!Object.keys(porResumo).length && !Object.keys(porDesafio).length) return false;

  var propriedades = PropertiesService.getScriptProperties();
  var chave = 'MEU_GIRO_FIX_PRAZO_ATRAVESSA_MESES_20261003_' + id;
  if (propriedades.getProperty(chave) === '1') return false;

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return false;

  try {
    if (propriedades.getProperty(chave) === '1') return false;
    atualizarMeuGiroResumoComLockAdquirido_(id);
    propriedades.setProperty(chave, '1');
    return true;
  } finally {
    lock.releaseLock();
  }
}

function obterMeuGiroResumoAtualizadoLeve_(idDgmb, opcoes) {
  var id = normalizeText_(idDgmb);
  var reconciliarAusentes = !(opcoes && opcoes.reconciliar === false);
  if (!id) return [];

  var ss = getSpreadsheet_();
  var sheetName = SHEETS.MEU_GIRO_RESUMO || 'MEU_GIRO_RESUMO';
  var shResumo = ss.getSheetByName(sheetName);
  if (!shResumo) return [];

  var valoresResumo = shResumo.getDataRange().getValues();
  if (!valoresResumo || valoresResumo.length < 2) return [];

  var layoutResumo = meuGiroResumoObterLayout_(valoresResumo[0] || [], sheetName);
  var mapResumo = layoutResumo.map;
  var contextoListaDesafios = buildListaDesafiosContexto_(ss);
  var periodosListaDesafios = contextoListaDesafios.periodos;
  var periodosDgmbDesafios = buildPeriodosDgmbDesafiosPorChave_(
    obterDgmbDesafiosCacheExecucao_('obterMeuGiroResumoAtualizadoLeve_'),
    id,
    contextoListaDesafios
  );
  if (reconciliarAusentes && meuGiroResumoReconciliarPrazoDiasUmaVez_(id, periodosDgmbDesafios)) {
    return obterMeuGiroResumoAtualizadoLeve_(id, { reconciliar: false });
  }

  var idxInscricaoResumo = getOptionalColumnIndex_(mapResumo, ['id_inscricao', 'id inscrição', 'id inscricao']);
  var idxId = getOptionalColumnIndex_(mapResumo, ['id_dgmb']);
  var idxDesafio = getOptionalColumnIndex_(mapResumo, ['id_desafio']);
  var idxItem = getOptionalColumnIndex_(mapResumo, ['id_item_estoque', 'id item estoque']);
  var idxMetaResumo = getOptionalColumnIndex_(mapResumo, ['meta_km', 'meta km']);
  var idxDistanciaResumo = getOptionalColumnIndex_(mapResumo, ['distancia_realizada', 'distancia realizada']);
  var idxPercentualResumo = getOptionalColumnIndex_(mapResumo, ['percentual_concluido', 'percentual concluido', 'percentual concluído']);
  var idxStatusResumo = getOptionalColumnIndex_(mapResumo, ['status_apuracao', 'status apuracao', 'status apuração']);
  var idxPeriodoResumo = getOptionalColumnIndex_(mapResumo, MEU_GIRO_PERIODO_DESAFIO_ALIASES_);

  if (idxId === -1 || idxDesafio === -1 || idxItem === -1 || idxMetaResumo === -1 || idxDistanciaResumo === -1 || idxPercentualResumo === -1 || idxStatusResumo === -1) {
    return obterMeuGiroResumoAtualizado_(id);
  }

  if (reconciliarAusentes && meuGiroResumoPossuiInscricaoAusente_(valoresResumo, idxId, idxInscricaoResumo, id, periodosDgmbDesafios.inscricoesAptas)) {
    var lock = LockService.getScriptLock();
    if (lock.tryLock(5000)) {
      try {
        var resumoSobLock = shResumo.getDataRange().getValues();
        if (meuGiroResumoPossuiInscricaoAusente_(resumoSobLock, idxId, idxInscricaoResumo, id, periodosDgmbDesafios.inscricoesAptas)) {
          atualizarMeuGiroResumoComLockAdquirido_(id);
          return obterMeuGiroResumoAtualizadoLeve_(id, { reconciliar: false });
        }
        valoresResumo = resumoSobLock;
      } finally {
        lock.releaseLock();
      }
    }
  }

  var saida = [];
  for (var i = 1; i < valoresResumo.length; i++) {
    var row = valoresResumo[i] || [];
    if (normalizeText_(row[idxId]) !== id) continue;

    var meta = parseLocalizedNumber_(row[idxMetaResumo]);
    var idDesafioResumo = normalizeText_(row[idxDesafio]);
    var periodoListaResumo = (idDesafioResumo && periodosListaDesafios.byId[idDesafioResumo]) || { inicio: '', fim: '', periodo_desafio: '' };
    var idInscricaoResumo = idxInscricaoResumo > -1 ? normalizeText_(row[idxInscricaoResumo]) : '';
    var chaveResumo = meuGiroResumoBuildChave_(id, idDesafioResumo, row[idxItem], meta, idInscricaoResumo);
    var periodoResumoPlanilha = idxPeriodoResumo > -1 ? normalizeText_(row[idxPeriodoResumo]) : '';
    var usarFallbackDesafio = !idInscricaoResumo;
    var periodoDgmbResumo = periodosDgmbDesafios.byResumoKey[chaveResumo] || (usarFallbackDesafio ? periodosDgmbDesafios.byDesafio[idDesafioResumo] : '') || '';
    var detalhePeriodoDgmb = periodosDgmbDesafios.detalhePorResumoKey[chaveResumo] || (usarFallbackDesafio ? periodosDgmbDesafios.detalhePorDesafio[idDesafioResumo] : null) || null;
    var statusDgmbResumo = periodosDgmbDesafios.statusPorResumoKey[chaveResumo] || (usarFallbackDesafio ? periodosDgmbDesafios.statusPorDesafio[idDesafioResumo] : null) || {};
    var ehPrazoIndividualResumo = !!periodosDgmbDesafios.prazoIndividualPorResumoKey[chaveResumo] ||
      !!(usarFallbackDesafio && periodosDgmbDesafios.prazoIndividualPorDesafio[idDesafioResumo]);
    var periodoInicioLeve = periodoCompletoValido_(detalhePeriodoDgmb)
      ? detalhePeriodoDgmb.inicio
      : (ehPrazoIndividualResumo ? '' : periodoListaResumo.inicio || '');
    var periodoFimLeve = periodoCompletoValido_(detalhePeriodoDgmb)
      ? detalhePeriodoDgmb.fim
      : (ehPrazoIndividualResumo ? '' : periodoListaResumo.fim || '');
    var periodoLeveEnviado = periodoDgmbResumo || periodoListaResumo.periodo_desafio || '';

    debugPeriodoDesafioBackend_('obterMeuGiroResumoAtualizadoLeve_', periodoDgmbResumo || periodoListaResumo.periodo_desafio, periodoLeveEnviado, {
      id_dgmb: id,
      id_desafio: idDesafioResumo,
      id_inscricao: idInscricaoResumo,
      id_item_estoque: normalizeText_(row[idxItem]),
      nome: obterNomeDesafioListaPorId_(periodosListaDesafios, idDesafioResumo, ''),
      periodo_inicio: periodoInicioLeve,
      periodo_fim: periodoFimLeve,
      origem: 'MEU_GIRO_RESUMO.periodo_desafio=' + periodoResumoPlanilha + '; possui_coluna_MEU_GIRO_RESUMO=' + (idxPeriodoResumo > -1) + '; dgmbDesafios.periodo_desafio=' + periodoDgmbResumo + '; ListaDesafios.Periodo=' + normalizeText_(periodoListaResumo.periodo_desafio)
    });

    saida.push({
      id_inscricao: idInscricaoResumo,
      id_dgmb: id,
      id_desafio: idDesafioResumo,
      id_item_estoque: normalizeText_(row[idxItem]),
      nome_desafio: obterNomeDesafioListaPorId_(periodosListaDesafios, idDesafioResumo, ''),
      meta_km: Math.round((meta + Number.EPSILON) * 10) / 10,
      distancia_realizada: Math.round((parseLocalizedNumber_(row[idxDistanciaResumo]) + Number.EPSILON) * 10) / 10,
      percentual_concluido: Math.round((parseLocalizedNumber_(row[idxPercentualResumo]) + Number.EPSILON) * 10) / 10,
      status_apuracao: normalizeText_(row[idxStatusResumo]),
      modalidade_esportiva: meuGiroModalidadeCanonica_(
        statusDgmbResumo.modalidade_esportiva ||
        ((contextoListaDesafios.modalidade && contextoListaDesafios.modalidade.byId[idDesafioResumo]) || '')
      ),
      status_validacao_certificado: normalizeText_(statusDgmbResumo.status_validacao_certificado).toUpperCase(),
      status_desafio: normalizeText_(statusDgmbResumo.status_desafio),
      status_usuario_desafio: normalizeText_(statusDgmbResumo.status_usuario_desafio),
      status_pagamento: normalizeText_(statusDgmbResumo.status_pagamento),
      status_lista_desafios: '',
      tipo_meta: normalizeText_(statusDgmbResumo.tipo_meta).toUpperCase(),
      prazo_dias: parseInt(statusDgmbResumo.prazo_dias, 10) || 0,
      periodo_inicio: periodoInicioLeve,
      periodo_fim: periodoFimLeve,
      periodo_desafio: periodoLeveEnviado
    });
  }

  return saida;
}

function meuGiroResumoAgruparLinhasContiguas_(linhas) {
  var blocos = [];
  for (var i = 0; i < linhas.length; i++) {
    var numeroLinha = linhas[i];
    var blocoAtual = blocos.length ? blocos[blocos.length - 1] : null;
    if (blocoAtual && numeroLinha === blocoAtual.linhaFinal + 1) {
      blocoAtual.linhaFinal = numeroLinha;
      blocoAtual.quantidadeLinhas++;
    } else {
      blocos.push({
        linhaInicial: numeroLinha,
        linhaFinal: numeroLinha,
        quantidadeLinhas: 1
      });
    }
  }
  return blocos;
}

function meuGiroResumoLeituraIntegralFallback_(shResumo) {
  return shResumo.getDataRange().getValues();
}

function meuGiroResumoLerLinhasAlvo_(shResumo, cabecalho, totalColunasResumo, id, vinculos, idxId, idxInscricaoResumo) {
  var perfIndicesInicio = meuGiroPerfNow_();
  var ultimaLinha = shResumo.getLastRow();
  var valoresResumo = [];
  valoresResumo[0] = cabecalho;
  var linhasCandidatas = [];
  var quantidadeLinhasConsultadas = Math.max(ultimaLinha - 1, 0);
  var usouIdInscricao = idxInscricaoResumo > -1;

  if (quantidadeLinhasConsultadas > 0) {
    var idsDgmb = shResumo.getRange(2, idxId + 1, quantidadeLinhasConsultadas, 1).getValues();
    var idsInscricao = usouIdInscricao
      ? shResumo.getRange(2, idxInscricaoResumo + 1, quantidadeLinhasConsultadas, 1).getValues()
      : [];
    var inscricoesDoAtleta = {};

    if (usouIdInscricao) {
      for (var v = 0; v < vinculos.length; v++) {
        var idInscricaoVinculo = normalizeText_((vinculos[v] || {}).id_inscricao);
        if (idInscricaoVinculo) inscricoesDoAtleta[idInscricaoVinculo] = true;
      }
    }

    for (var i = 0; i < quantidadeLinhasConsultadas; i++) {
      var pertenceAoId = normalizeText_((idsDgmb[i] || [])[0]) === id;
      var idInscricaoLinha = usouIdInscricao ? normalizeText_((idsInscricao[i] || [])[0]) : '';
      if (pertenceAoId || (idInscricaoLinha && inscricoesDoAtleta[idInscricaoLinha])) {
        linhasCandidatas.push(i + 2);
      }
    }
  }

  meuGiroPerfLog_('atualizar-meu-giro-resumo', 'leitura_MEU_GIRO_RESUMO_indices', perfIndicesInicio, {
    quantidade_linhas_consultadas: quantidadeLinhasConsultadas,
    usou_id_inscricao: usouIdInscricao
  });

  var perfLinhasAlvoInicio = meuGiroPerfNow_();
  linhasCandidatas.sort(function(a, b) { return a - b; });
  var blocos = meuGiroResumoAgruparLinhasContiguas_(linhasCandidatas);
  for (var b = 0; b < blocos.length; b++) {
    var bloco = blocos[b];
    var valoresBloco = shResumo.getRange(bloco.linhaInicial, 1, bloco.quantidadeLinhas, totalColunasResumo).getValues();
    for (var linhaBloco = 0; linhaBloco < valoresBloco.length; linhaBloco++) {
      valoresResumo[bloco.linhaInicial + linhaBloco - 1] = valoresBloco[linhaBloco];
    }
  }

  meuGiroPerfLog_('atualizar-meu-giro-resumo', 'leitura_MEU_GIRO_RESUMO_linhas_alvo', perfLinhasAlvoInicio, {
    quantidade_linhas_completas_lidas: linhasCandidatas.length,
    quantidade_blocos_lidos: blocos.length,
    quantidade_celulas_estimadas: (quantidadeLinhasConsultadas * (usouIdInscricao ? 2 : 1)) + (linhasCandidatas.length * totalColunasResumo)
  });

  return {
    valores: valoresResumo,
    linhasCandidatas: linhasCandidatas,
    fallbackIntegral: false
  };
}

function atualizarMeuGiroResumo_(idDgmb, opcoes) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    return atualizarMeuGiroResumoComLockAdquirido_(idDgmb, opcoes);
  } finally {
    lock.releaseLock();
  }
}

function atualizarMeuGiroResumoComLockAdquirido_(idDgmb, opcoes) {
  var perfTotalInicio = meuGiroPerfNow_();
  var id = normalizeText_(idDgmb);
  if (!id) return [];

  var perfEtapaInicio = meuGiroPerfNow_();
  var vinculos = obterVinculosDesafioUsuario_(id);
  meuGiroPerfLog_('atualizar-meu-giro-resumo', 'obterVinculosDesafioUsuario_', perfEtapaInicio, {
    quantidade_vinculos: vinculos.length
  });
  perfEtapaInicio = meuGiroPerfNow_();
  var registros = obterRegistrosKmUsuario_(id, opcoes);
  meuGiroPerfLog_('atualizar-meu-giro-resumo', 'obterRegistrosKmUsuario_', perfEtapaInicio, {
    quantidade_registros_usuario: registros.length
  });
  perfEtapaInicio = meuGiroPerfNow_();
  var shResumo = ensureMeuGiroResumoSheet_();
  var totalColunasResumo = Math.max(shResumo.getLastColumn(), 1);
  var cabecalhoResumo = shResumo.getRange(1, 1, 1, totalColunasResumo).getValues()[0] || [];
  var layoutResumo = meuGiroResumoObterLayout_(cabecalhoResumo, SHEETS.MEU_GIRO_RESUMO || 'MEU_GIRO_RESUMO');
  var mapResumo = layoutResumo.map;
  var idxTimestamp = getOptionalColumnIndex_(mapResumo, ['timestamp_atualizacao']);
  var idxInscricaoResumo = getOptionalColumnIndex_(mapResumo, ['id_inscricao', 'id inscrição', 'id inscricao']);
  var idxId = getOptionalColumnIndex_(mapResumo, ['id_dgmb']);
  var idxDesafio = getOptionalColumnIndex_(mapResumo, ['id_desafio']);
  var idxItem = getOptionalColumnIndex_(mapResumo, ['id_item_estoque', 'id item estoque']);
  var idxMetaResumo = getOptionalColumnIndex_(mapResumo, ['meta_km', 'meta km']);
  var idxDistanciaResumo = getOptionalColumnIndex_(mapResumo, ['distancia_realizada', 'distancia realizada']);
  var idxPercentualResumo = getOptionalColumnIndex_(mapResumo, ['percentual_concluido', 'percentual concluido', 'percentual concluído']);
  var idxStatusResumo = getOptionalColumnIndex_(mapResumo, ['status_apuracao', 'status apuracao', 'status apuração']);
  var leituraResumo;
  try {
    leituraResumo = meuGiroResumoLerLinhasAlvo_(shResumo, cabecalhoResumo, totalColunasResumo, id, vinculos, idxId, idxInscricaoResumo);
  } catch (erroLeituraCirurgica) {
    leituraResumo = {
      valores: meuGiroResumoLeituraIntegralFallback_(shResumo),
      linhasCandidatas: null,
      fallbackIntegral: true
    };
    meuGiroPerfLog_('atualizar-meu-giro-resumo', 'leitura_MEU_GIRO_RESUMO_fallback_integral', perfEtapaInicio, {
      erro: String(erroLeituraCirurgica)
    });
  }
  var valoresResumo = leituraResumo.valores;
  meuGiroPerfLog_('atualizar-meu-giro-resumo', 'leitura_MEU_GIRO_RESUMO', perfEtapaInicio, {
    quantidade_linhas_meu_giro_resumo: Math.max(shResumo.getLastRow() - 1, 0),
    leitura_integral_fallback: leituraResumo.fallbackIntegral
  });
  var linhasPorChave = {};
  var quantidadeLinhasPorChave = {};
  var linhasParaIndexar = leituraResumo.linhasCandidatas;
  if (!linhasParaIndexar) {
    linhasParaIndexar = [];
    for (var linhaIntegral = 2; linhaIntegral <= valoresResumo.length; linhaIntegral++) linhasParaIndexar.push(linhaIntegral);
  }

  for (var i = 0; i < linhasParaIndexar.length; i++) {
    var numeroLinhaExistente = linhasParaIndexar[i];
    var row = valoresResumo[numeroLinhaExistente - 1] || [];
    var idInscricaoExistente = idxInscricaoResumo > -1 ? normalizeText_(row[idxInscricaoResumo]) : '';
    if (!idInscricaoExistente && normalizeText_(row[idxId]) !== id) continue;

    var chaveExistente = meuGiroResumoBuildChave_(row[idxId], row[idxDesafio], row[idxItem], row[idxMetaResumo], idInscricaoExistente);
    linhasPorChave[chaveExistente] = numeroLinhaExistente;
    quantidadeLinhasPorChave[chaveExistente] = (quantidadeLinhasPorChave[chaveExistente] || 0) + 1;
  }

  // Uma linha legada só pode ser promovida para ID_INSCRICAO quando o vínculo
  // composto for inequívoco. Isso evita append duplicado sem arriscar associar
  // a linha antiga à inscrição errada.
  var quantidadeVinculosPorChaveLegada = {};
  for (var indiceVinculo = 0; indiceVinculo < vinculos.length; indiceVinculo++) {
    var vinculoIndice = vinculos[indiceVinculo] || {};
    var chaveLegadaIndice = meuGiroResumoBuildChave_(
      id,
      vinculoIndice.id_desafio,
      vinculoIndice.id_item_estoque,
      vinculoIndice.meta_km,
      ''
    );
    if (chaveLegadaIndice) {
      quantidadeVinculosPorChaveLegada[chaveLegadaIndice] =
        (quantidadeVinculosPorChaveLegada[chaveLegadaIndice] || 0) + 1;
    }
  }

  var saida = [];
  var quantidadeEscritasResumo = 0;
  var duracaoEscritasResumoMs = 0;

  for (var v = 0; v < vinculos.length; v++) {
    var vinculo = vinculos[v];
    var idInscricao = normalizeText_(vinculo.id_inscricao);
    var meta = Number(vinculo.meta_km || 0);
    var metaArredondada = Math.round((meta + Number.EPSILON) * 10) / 10;
    var chave = meuGiroResumoBuildChave_(id, vinculo.id_desafio, vinculo.id_item_estoque, metaArredondada, idxInscricaoResumo > -1 ? idInscricao : '');
    var inicio = normalizarDataISO_(vinculo.periodo_inicio);
    var fim = normalizarDataISO_(vinculo.periodo_fim);
    var protegido = (!!vinculo.estado_operacional && vinculo.estado_operacional !== 'EM_OPERACAO')||
      (typeof meuGiroCoordenacaoBloqueia_==='function'&&meuGiroCoordenacaoBloqueia_(vinculo.id_desafio,false));
    var apto = !!vinculo.apto && !!inicio && !!fim && !!vinculo.id_desafio;
    var distancia = 0;

    if (apto && !protegido) {
      for (var r = 0; r < registros.length; r++) {
        var reg = registros[r];
        if (meuGiroAtividadeNoVinculo_(reg, vinculo)) {
          distancia += Number(reg.km || 0);
        }
      }
    }

    var percentual = meta > 0 ? (distancia / meta) * 100 : 0;
    var distanciaArredondada = Math.round((distancia + Number.EPSILON) * 10) / 10;
    var percentualArredondado = Math.round((percentual + Number.EPSILON) * 10) / 10;
    var status = calcularStatusMeuGiroPorPercentual_(percentualArredondado);
    var numeroLinha = linhasPorChave[chave] || 0;

    if (!protegido && !numeroLinha && idxInscricaoResumo > -1 && idInscricao) {
      var chaveLegadaVinculo = meuGiroResumoBuildChave_(
        id,
        vinculo.id_desafio,
        vinculo.id_item_estoque,
        metaArredondada,
        ''
      );
      var linhaLegadaUnica =
        quantidadeVinculosPorChaveLegada[chaveLegadaVinculo] === 1 &&
        quantidadeLinhasPorChave[chaveLegadaVinculo] === 1;
      if (linhaLegadaUnica) numeroLinha = linhasPorChave[chaveLegadaVinculo] || 0;
    }

    var rowAtual = numeroLinha ? (valoresResumo[numeroLinha - 1] || []) : [];
    if(protegido){
      // Não recalcular, criar, migrar ou escolher arbitrariamente resumo histórico.
      if(!idInscricao||idxInscricaoResumo<0||quantidadeLinhasPorChave[chave]!==1||
        normalizeText_(rowAtual[idxInscricaoResumo])!==idInscricao||normalizeText_(rowAtual[idxId])!==id||
        normalizeText_(rowAtual[idxDesafio])!==normalizeText_(vinculo.id_desafio)||
        normalizeText_(rowAtual[idxItem])!==normalizeText_(vinculo.id_item_estoque)||
        [idxMetaResumo,idxDistanciaResumo,idxPercentualResumo,idxStatusResumo].some(function(i){return i<0||String(rowAtual[i]==null?'':rowAtual[i]).trim()==='';})){
        logMeuGiroDiagnostico_('Resumo histórico indisponível ou ambíguo; nenhuma gravação.',{id_inscricao:idInscricao,id_desafio:vinculo.id_desafio});
        continue;
      }
      metaArredondada=parseLocalizedNumber_(rowAtual[idxMetaResumo]);
      distanciaArredondada=parseLocalizedNumber_(rowAtual[idxDistanciaResumo]);
      percentualArredondado=parseLocalizedNumber_(rowAtual[idxPercentualResumo]);
      status=normalizeText_(rowAtual[idxStatusResumo]);
    }
    var houveMudanca = !protegido && (!numeroLinha ||
      (idxInscricaoResumo > -1 && normalizeText_(rowAtual[idxInscricaoResumo]) !== idInscricao) ||
      parseLocalizedNumber_(rowAtual[idxMetaResumo]) !== metaArredondada ||
      parseLocalizedNumber_(rowAtual[idxDistanciaResumo]) !== distanciaArredondada ||
      parseLocalizedNumber_(rowAtual[idxPercentualResumo]) !== percentualArredondado ||
      normalizeText_(rowAtual[idxStatusResumo]) !== status);

    if (houveMudanca) {
      var linha = [];
      for (var c = 0; c < totalColunasResumo; c++) linha[c] = numeroLinha ? rowAtual[c] : '';
      linha[idxTimestamp] = new Date();
      if (idxInscricaoResumo > -1) linha[idxInscricaoResumo] = idInscricao;
      linha[idxId] = id;
      linha[idxDesafio] = vinculo.id_desafio;
      linha[idxItem] = vinculo.id_item_estoque;
      linha[idxMetaResumo] = metaArredondada;
      linha[idxDistanciaResumo] = distanciaArredondada;
      linha[idxPercentualResumo] = percentualArredondado;
      linha[idxStatusResumo] = status;

      var perfEscritaResumoInicio = meuGiroPerfNow_();
      if (numeroLinha) {
        shResumo.getRange(numeroLinha, 1, 1, totalColunasResumo).setValues([linha]);
      } else {
        shResumo.appendRow(linha);
      }
      duracaoEscritasResumoMs += meuGiroPerfNow_() - perfEscritaResumoInicio;
      quantidadeEscritasResumo++;
    }

    var resumoAtualizadoPeriodoDesafio = normalizeText_(vinculo.periodo_desafio);
    debugPeriodoDesafioBackend_('atualizarMeuGiroResumo_', vinculo.periodo_desafio, resumoAtualizadoPeriodoDesafio, {
      id_desafio: vinculo.id_desafio,
      nome: vinculo.nome_desafio
    });

    saida.push({
      id_inscricao: idInscricao,
      id_dgmb: id,
      id_desafio: vinculo.id_desafio,
      id_item_estoque: vinculo.id_item_estoque,
      nome_desafio: vinculo.nome_desafio || '',
      meta_km: metaArredondada,
      distancia_realizada: distanciaArredondada,
      percentual_concluido: percentualArredondado,
      status_apuracao: status,
      modalidade_esportiva: meuGiroModalidadeCanonica_(vinculo.modalidade_esportiva),
      status_validacao_certificado: normalizeText_(vinculo.status_validacao_certificado).toUpperCase(),
      status_desafio: normalizeText_(vinculo.status_desafio),
      status_usuario_desafio: normalizeText_(vinculo.status_usuario_desafio),
      status_pagamento: normalizeText_(vinculo.status_pagamento),
      status_lista_desafios: normalizeText_(vinculo.status_lista_desafios),
      periodo_inicio: inicio || '',
      periodo_fim: fim || '',
      periodo_desafio: resumoAtualizadoPeriodoDesafio
    });
  }

  meuGiroPerfLog_('atualizar-meu-giro-resumo', 'escrita_MEU_GIRO_RESUMO', meuGiroPerfNow_() - duracaoEscritasResumoMs, {
    quantidade_linhas_escritas: quantidadeEscritasResumo,
    quantidade_vinculos_processados: vinculos.length
  });
  meuGiroPerfLog_('atualizar-meu-giro-resumo', 'atualizarMeuGiroResumo_total', perfTotalInicio, {
    quantidade_vinculos: vinculos.length,
    quantidade_registros_usuario: registros.length,
    quantidade_linhas_escritas: quantidadeEscritasResumo
  });
  return saida;
}

function atualizarMeuGiroResumoEmLote_() {
  var cacheDesafios = obterDgmbDesafiosCacheExecucao_('atualizarMeuGiroResumoEmLote_');
  var values = cacheDesafios.values;
  if (!values || values.length < 2) {
    return { total_ids: 0, atualizados: 0, ids: [] };
  }

  var map = buildHeaderMap_(values[0]);
  var idxId = getOptionalColumnIndex_(map, ['id_dgmb']);
  if (idxId === -1) {
    return { total_ids: 0, atualizados: 0, ids: [] };
  }

  var idxStatusUsuarioDesafio = getOptionalColumnIndex_(map, ['status_usuario_desafio', 'status usuário desafio', 'status usuario desafio']);
  var idxStatusPag = getOptionalColumnIndex_(map, ['status_pagamento', 'pagamento_status', 'pagamento', 'pix_status']);
  var idxStatusInscricao = getOptionalColumnIndex_(map, ['status_inscricao', 'status inscrição']);
  var idxConfirmacao = getOptionalColumnIndex_(map, ['confirmacao', 'confirmação', 'confirmado', 'inscricao_confirmada']);
  var ids = [];
  var idsMap = {};

  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var id = normalizeText_(row[idxId]);
    if (!id || idsMap[id]) continue;

    var statusInscricao = idxStatusInscricao > -1 ? normalizeText_(row[idxStatusInscricao]) : '';
    var statusConfirmacao = idxConfirmacao > -1 ? normalizeText_(row[idxConfirmacao]) : '';
    var statusPagamento = idxStatusPag > -1 ? normalizeText_(row[idxStatusPag]) : '';
    var statusUsuarioDesafio = idxStatusUsuarioDesafio > -1 ? normalizeText_(row[idxStatusUsuarioDesafio]) : '';
    var validacao = validarInscricaoMinima_({
      status_inscricao: statusInscricao || statusUsuarioDesafio,
      status_confirmacao: statusConfirmacao,
      status_pagamento: statusPagamento
    });
    var apto = validacao.valida && !inscricaoTemBloqueioMinimo_(statusUsuarioDesafio);
    if (!apto) continue;

    idsMap[id] = true;
    ids.push(id);
  }

  for (var j = 0; j < ids.length; j++) {
    atualizarMeuGiroResumo_(ids[j]);
  }

  return {
    total_ids: ids.length,
    atualizados: ids.length,
    ids: ids
  };
}

function atualizarMeuGiroResumoEmLote() {
  return atualizarMeuGiroResumoEmLote_();
}


function atualizarMeuGiroResumoPrazoDiasEmLote_() {
  var cacheDesafios = obterDgmbDesafiosCacheExecucao_('atualizarMeuGiroResumoPrazoDiasEmLote_');
  var values = cacheDesafios.values;
  if (!values || values.length < 2) {
    return { total_ids: 0, atualizados: 0, ids: [] };
  }

  var map = buildHeaderMap_(values[0]);
  var idxId = getOptionalColumnIndex_(map, ['id_dgmb']);
  var idxPrazoDias = getOptionalColumnIndex_(map, ['prazo_dias', 'prazo dias']);
  if (idxId === -1 || idxPrazoDias === -1) {
    return { total_ids: 0, atualizados: 0, ids: [] };
  }

  var idxStatusUsuarioDesafio = getOptionalColumnIndex_(map, ['status_usuario_desafio', 'status usuário desafio', 'status usuario desafio']);
  var idxStatusPag = getOptionalColumnIndex_(map, ['status_pagamento', 'pagamento_status', 'pagamento', 'pix_status']);
  var idxStatusInscricao = getOptionalColumnIndex_(map, ['status_inscricao', 'status inscrição']);
  var idxConfirmacao = getOptionalColumnIndex_(map, ['confirmacao', 'confirmação', 'confirmado', 'inscricao_confirmada']);
  var ids = [];
  var idsMap = {};

  for (var i = 1; i < values.length; i++) {
    var row = values[i] || [];
    var prazoDias = parseInt(row[idxPrazoDias], 10) || 0;
    if (prazoDias <= 0) continue;

    var id = normalizeText_(row[idxId]);
    if (!id || idsMap[id]) continue;

    var statusInscricao = idxStatusInscricao > -1 ? normalizeText_(row[idxStatusInscricao]) : '';
    var statusConfirmacao = idxConfirmacao > -1 ? normalizeText_(row[idxConfirmacao]) : '';
    var statusPagamento = idxStatusPag > -1 ? normalizeText_(row[idxStatusPag]) : '';
    var statusUsuarioDesafio = idxStatusUsuarioDesafio > -1 ? normalizeText_(row[idxStatusUsuarioDesafio]) : '';
    var validacao = validarInscricaoMinima_({
      status_inscricao: statusInscricao || statusUsuarioDesafio,
      status_confirmacao: statusConfirmacao,
      status_pagamento: statusPagamento
    });
    var apto = validacao.valida && !inscricaoTemBloqueioMinimo_(statusUsuarioDesafio);
    if (!apto) continue;

    idsMap[id] = true;
    ids.push(id);
  }

  for (var j = 0; j < ids.length; j++) {
    atualizarMeuGiroResumo_(ids[j]);
  }

  return {
    total_ids: ids.length,
    atualizados: ids.length,
    ids: ids
  };
}

function atualizarMeuGiroResumoPrazoDiasEmLote() {
  return atualizarMeuGiroResumoPrazoDiasEmLote_();
}

