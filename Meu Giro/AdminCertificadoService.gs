var ADMIN_VALIDACAO_CERTIFICADO_ID = '1133';

function isAdminValidacaoCertificado_(idDgmb) {
  return normalizeText_(idDgmb) === ADMIN_VALIDACAO_CERTIFICADO_ID;
}

function validarAcessoAdminCertificado_(adminIdDgmb) {
  if (isAdminValidacaoCertificado_(adminIdDgmb)) {
    return { ok: true };
  }

  return {
    ok: false,
    code: 'ACESSO_NEGADO_ADMIN_CERTIFICADO',
    msg: 'Acesso negado. Esta área é restrita ao administrador de validação.'
  };
}

function adminCertificadoNormalizarStatusValidacao_(valor) {
  return String(valor || '').trim().toUpperCase().replace(/\s+/g, '_');
}

function listarPendenciasValidacaoCertificado(adminIdDgmb) {
  try {
    var acesso = validarAcessoAdminCertificado_(adminIdDgmb);
    if (!acesso.ok) return acesso;

    var ss = getSpreadsheet_();
    var sheetName = SHEETS.DESAFIO || 'dgmbDesafios';
    var sh = ss.getSheetByName(sheetName);
    if (!sh) {
      return { ok: false, code: 'ABA_DESAFIO_NAO_ENCONTRADA', msg: 'Aba dgmbDesafios não encontrada.' };
    }

    var values = sh.getDataRange().getValues();
    if (!values || values.length < 2) {
      return { ok: true, data: [] };
    }

    var map = buildHeaderMap_(values[0]);
    var idxIdDgmb = getRequiredColumnIndex_(map, ['id_dgmb'], sheetName);
    var idxIdInscricao = getOptionalColumnIndex_(map, ['id_inscricao', 'id inscrição', 'id inscricao']);
    var idxIdDesafio = getIdDesafioColumnIndex_(map);
    var idxIdItem = getOptionalColumnIndex_(map, ['id_item_estoque', 'id item estoque']);
    var idxObsRegistro = getOptionalColumnIndex_(map, ['observacao', 'observação']);
    var idxMeta = getOptionalColumnIndex_(map, ['distancia_km', 'distancia km', 'meta_km', 'meta km']);
    var idxRealizado = getOptionalColumnIndex_(map, ['distancia_realizada', 'distancia realizada']);
    var idxStatusApuracao = getOptionalColumnIndex_(map, ['status_apuracao', 'status apuracao', 'status apuração', 'status_desafio', 'status desafio']);
    var idxStatusValidacao = getOptionalColumnIndex_(map, ['status_validacao_certificado']);
    var idxPrint = getOptionalColumnIndex_(map, ['print_strava_certificado']);
    var idxLinkPrint = getRequiredColumnIndex_(map, ['link_print_strava'], sheetName);
    var idxDataEnvio = getOptionalColumnIndex_(map, ['data_envio_print_strava']);
    var idxDataAprovacao = getOptionalColumnIndex_(map, ['data_aprovacao_certificado']);
    var idxObsValidacao = getOptionalColumnIndex_(map, ['obs_validacao_certificado']);

    var nomesPorId = adminCertificadoBuildMapaNomesPessoas_();
    var nomesDesafiosPorId = adminCertificadoBuildMapaNomesDesafios_();
    var resumoPorChave = adminCertificadoBuildResumoPorChave_();

    var statusVisiveisLista = {
      PENDENTE: true,
      EM_ANALISE: true,
      REPROVADO: true
    };

    var out = [];
    for (var i = 1; i < values.length; i++) {
      var row = values[i];
      var rowNumber = i + 1;
      var statusValidacao = idxStatusValidacao > -1 ? adminCertificadoNormalizarStatusValidacao_(row[idxStatusValidacao]) : '';
      if (!statusValidacao) statusValidacao = 'PENDENTE';

      var idDgmb = normalizeText_(row[idxIdDgmb]);
      var idInscricao = idxIdInscricao > -1 ? normalizeText_(row[idxIdInscricao]) : '';
      var idDesafio = obterIdDesafioRegistro_(row, idxIdDesafio, idxObsRegistro);
      var idItem = idxIdItem > -1 ? normalizeText_(row[idxIdItem]) : '';

      if (!statusVisiveisLista[statusValidacao]) {
        Logger.log('[ADMIN_CERT_LISTAR][EXCLUIDO][STATUS] row=%s id_dgmb=%s id_desafio=%s id_item_estoque=%s status=%s', rowNumber, idDgmb, idDesafio, idItem, statusValidacao);
        continue;
      }

      if (!idDgmb) {
        Logger.log('[ADMIN_CERT_LISTAR][EXCLUIDO][SEM_ID_DGMB] row=%s id_desafio=%s id_item_estoque=%s status=%s', rowNumber, idDesafio, idItem, statusValidacao);
        continue;
      }

      var chaveInscricao = idInscricao ? ('INSCRICAO|' + idInscricao + '|' + idDgmb) : '';
      var chaveExata = [idDgmb, idDesafio, idItem].join('|');
      var chaveSemItem = [idDgmb, idDesafio, ''].join('|');
      var resumo = (chaveInscricao && resumoPorChave[chaveInscricao]) ||
        resumoPorChave[chaveExata] ||
        (!idInscricao ? resumoPorChave[chaveSemItem] : null) || null;

      var metaKmPlanilha = idxMeta > -1 ? parseLocalizedNumber_(row[idxMeta]) : 0;
      var kmRealizadoPlanilha = idxRealizado > -1 ? parseLocalizedNumber_(row[idxRealizado]) : 0;
      var metaKmResumo = resumo ? Number(resumo.meta_km || 0) : NaN;
      var kmRealizadoResumo = resumo ? Number(resumo.distancia_realizada || 0) : NaN;

      var metaKm = isFinite(metaKmResumo) && metaKmResumo > 0
        ? metaKmResumo
        : metaKmPlanilha;
      var kmRealizado = isFinite(kmRealizadoResumo) && kmRealizadoResumo > 0
        ? kmRealizadoResumo
        : kmRealizadoPlanilha;
      var metaValida = isFinite(metaKm) && metaKm > 0;
      var metaAtingida = metaValida && isFinite(kmRealizado) && kmRealizado >= metaKm;
      if (!metaAtingida && statusValidacao === 'PENDENTE') {
        Logger.log('[ADMIN_CERT_LISTAR][EXCLUIDO][META_NAO_ATINGIDA] row=%s id_dgmb=%s id_desafio=%s id_item_estoque=%s status=%s meta_km=%s km_realizado=%s', rowNumber, idDgmb, idDesafio, idItem, statusValidacao, metaKm, kmRealizado);
        continue;
      }

      Logger.log('[ADMIN_CERT_LISTAR][INCLUIDO] row=%s id_dgmb=%s id_desafio=%s id_item_estoque=%s status=%s meta_km=%s km_realizado=%s', rowNumber, idDgmb, idDesafio, idItem, statusValidacao, metaKm, kmRealizado);

      out.push({
        row_number: rowNumber,
        id_inscricao: idInscricao,
        id_dgmb: idDgmb,
        nome_participante: nomesPorId[idDgmb] || '',
        id_desafio: idDesafio,
        id_item_estoque: idItem,
        nome_desafio: nomesDesafiosPorId[idDesafio] || '',
        meta_km: metaKm,
        km_realizado: kmRealizado,
        status_apuracao: resumo ? normalizeText_(resumo.status_apuracao).toUpperCase() : (idxStatusApuracao > -1 ? normalizeText_(row[idxStatusApuracao]).toUpperCase() : ''),
        status_validacao_certificado: statusValidacao,
        print_strava_certificado: idxPrint > -1 ? normalizeText_(row[idxPrint]) : '',
        link_print_strava: normalizeText_(row[idxLinkPrint]),
        data_envio_print_strava: idxDataEnvio > -1 ? row[idxDataEnvio] || '' : '',
        data_aprovacao_certificado: idxDataAprovacao > -1 ? row[idxDataAprovacao] || '' : '',
        obs_validacao_certificado: idxObsValidacao > -1 ? normalizeText_(row[idxObsValidacao]) : ''
      });
    }

    out.sort(function(a, b) {
      var ordemStatus = { PENDENTE: 1, EM_ANALISE: 2, REPROVADO: 3 };
      var ordemA = ordemStatus[adminCertificadoNormalizarStatusValidacao_(a.status_validacao_certificado)] || 99;
      var ordemB = ordemStatus[adminCertificadoNormalizarStatusValidacao_(b.status_validacao_certificado)] || 99;

      return ordemA - ordemB ||
        String(a.nome_participante || '').localeCompare(String(b.nome_participante || ''));
    });

    return { ok: true, data: out };
  } catch (err) {
    return {
      ok: false,
      code: 'ADMIN_CERTIFICADO_LISTAR_ERROR',
      msg: err && err.message ? err.message : 'Erro interno ao listar pendências de certificado.'
    };
  }
}

function atualizarStatusValidacaoCertificadoAdmin(payload) {
  var lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    var data = payload || {};
    var acesso = validarAcessoAdminCertificado_(data.admin_id_dgmb);
    if (!acesso.ok) return acesso;

    var idInscricao = normalizeText_(data.id_inscricao);
    var idDgmb = normalizeText_(data.id_dgmb);
    var idDesafio = normalizeText_(data.id_desafio);
    var idItem = normalizeText_(data.id_item_estoque);
    var rowNumberPayload = Number(data.row_number || 0);
    var novoStatus = adminCertificadoNormalizarStatusValidacao_(data.novo_status);
    var observacao = normalizeText_(data.observacao);
    Logger.log('[ADMIN_CERT_ATUALIZAR][INPUT] row_number=%s id_inscricao=%s id_dgmb=%s id_desafio=%s id_item_estoque=%s novo_status=%s', rowNumberPayload, idInscricao, idDgmb, idDesafio, idItem, novoStatus);

    if (!idDgmb || (!idInscricao && !idDesafio)) {
      return { ok: false, code: 'PARAMETROS_INVALIDOS', msg: 'ID_DGMB e ID_INSCRICAO são obrigatórios; registros legados também exigem ID_DESAFIO.' };
    }

    var statusPermitidos = { PENDENTE: true, EM_ANALISE: true, APROVADO: true, REPROVADO: true };
    if (!statusPermitidos[novoStatus]) {
      return { ok: false, code: 'STATUS_INVALIDO', msg: 'Status de validação inválido.' };
    }
    if (novoStatus === 'REPROVADO' && !observacao) {
      return { ok: false, code: 'OBS_OBRIGATORIA_REPROVACAO', msg: 'Informe uma observação ao reprovar o certificado.' };
    }

    var ss = getSpreadsheet_();
    var sheetName = SHEETS.DESAFIO || 'dgmbDesafios';
    var sh = ss.getSheetByName(sheetName);
    if (!sh) return { ok: false, code: 'ABA_DESAFIO_NAO_ENCONTRADA', msg: 'Aba dgmbDesafios não encontrada.' };

    var values = sh.getDataRange().getValues();
    if (!values || values.length < 2) return { ok: false, code: 'DESAFIOS_VAZIO', msg: 'Não há dados para atualização.' };

    var map = buildHeaderMap_(values[0]);
    var idxIdDgmb = getRequiredColumnIndex_(map, ['id_dgmb'], sheetName);
    var idxIdInscricao = getOptionalColumnIndex_(map, ['id_inscricao', 'id inscrição', 'id inscricao']);
    var idxIdDesafio = getIdDesafioColumnIndex_(map);
    var idxIdItem = getOptionalColumnIndex_(map, ['id_item_estoque', 'id item estoque']);
    var idxObsRegistro = getOptionalColumnIndex_(map, ['observacao', 'observação']);
    var idxStatusValidacao = getRequiredColumnIndex_(map, ['status_validacao_certificado'], sheetName);
    var idxDataAprovacao = getRequiredColumnIndex_(map, ['data_aprovacao_certificado'], sheetName);
    var idxObsValidacao = getRequiredColumnIndex_(map, ['obs_validacao_certificado'], sheetName);

    var linhaAtualizacao = -1;
    if (idInscricao && idxIdInscricao > -1) {
      if (rowNumberPayload > 1 && rowNumberPayload <= values.length) {
        var rowNumero = values[rowNumberPayload - 1] || [];
        if (normalizeText_(rowNumero[idxIdDgmb]) === idDgmb && normalizeText_(rowNumero[idxIdInscricao]) === idInscricao) {
          linhaAtualizacao = rowNumberPayload;
        }
      }
      if (linhaAtualizacao === -1) {
        var candidatasInscricao = [];
        for (var i = 1; i < values.length; i++) {
          if (normalizeText_(values[i][idxIdDgmb]) !== idDgmb) continue;
          if (normalizeText_(values[i][idxIdInscricao]) !== idInscricao) continue;
          candidatasInscricao.push(i + 1);
        }
        if (candidatasInscricao.length > 1) {
          return { ok: false, code: 'CERTIFICADO_INSCRICAO_AMBIGUA', msg: 'Mais de uma linha possui o mesmo ID_INSCRICAO para este participante.' };
        }
        if (candidatasInscricao.length === 1) linhaAtualizacao = candidatasInscricao[0];
      }
    }

    if (linhaAtualizacao === -1) {
      var candidatasLegadas = [];
      for (var j = 1; j < values.length; j++) {
        var row = values[j] || [];
        if (normalizeText_(row[idxIdDgmb]) !== idDgmb) continue;
        if (idInscricao && idxIdInscricao > -1 && normalizeText_(row[idxIdInscricao])) continue;
        if (obterIdDesafioRegistro_(row, idxIdDesafio, idxObsRegistro) !== idDesafio) continue;
        var rowItem = idxIdItem > -1 ? normalizeText_(row[idxIdItem]) : '';
        if (rowItem !== idItem) continue;
        candidatasLegadas.push(j + 1);
      }
      if (candidatasLegadas.length > 1) {
        return { ok: false, code: 'CERTIFICADO_INSCRICAO_AMBIGUA', msg: 'Mais de uma inscrição corresponde aos identificadores legados informados.' };
      }
      if (candidatasLegadas.length === 1) linhaAtualizacao = candidatasLegadas[0];
    }

    if (linhaAtualizacao === -1) {
      return { ok: false, code: 'LINHA_NAO_ENCONTRADA', msg: 'Registro do desafio não encontrado para atualização.' };
    }

    var rowConfirmacao = values[linhaAtualizacao - 1] || [];
    var inscricaoConfirmada = idxIdInscricao > -1 ? normalizeText_(rowConfirmacao[idxIdInscricao]) : '';
    if (normalizeText_(rowConfirmacao[idxIdDgmb]) !== idDgmb || (idInscricao && inscricaoConfirmada !== idInscricao)) {
      return { ok: false, code: 'CERTIFICADO_INSCRICAO_ALTERADA', msg: 'A inscrição foi alterada antes da atualização administrativa.' };
    }

    var desafioConfirmado=obterIdDesafioRegistro_(rowConfirmacao,idxIdDesafio,idxObsRegistro);
    if((typeof meuGiroCoordenacaoBloqueia_==='function'&&meuGiroCoordenacaoBloqueia_(desafioConfirmado,true))||meuGiroEstadoOperacionalAtual_(desafioConfirmado)!=='EM_OPERACAO')return {ok:false,code:'DESAFIO_PROTEGIDO',msg:'Desafio protegido. Validação do certificado somente consulta.'};
    sh.getRange(linhaAtualizacao, idxStatusValidacao + 1).setValue(novoStatus);
    SpreadsheetApp.flush();
    var statusFinalSalvo = adminCertificadoNormalizarStatusValidacao_(sh.getRange(linhaAtualizacao, idxStatusValidacao + 1).getValue());
    Logger.log('[ADMIN_CERT_ATUALIZAR][WRITE] row_number_payload=%s linha_atualizada=%s id_inscricao=%s id_dgmb=%s id_desafio=%s id_item_estoque=%s novo_status=%s status_salvo_final=%s', rowNumberPayload, linhaAtualizacao, inscricaoConfirmada, idDgmb, idDesafio, idItem, novoStatus, statusFinalSalvo);

    if (novoStatus === 'APROVADO') sh.getRange(linhaAtualizacao, idxDataAprovacao + 1).setValue(new Date());
    if (novoStatus === 'REPROVADO' || observacao) sh.getRange(linhaAtualizacao, idxObsValidacao + 1).setValue(observacao);

    return {
      ok: true,
      data: {
        id_inscricao: inscricaoConfirmada,
        id_dgmb: idDgmb,
        id_desafio: idDesafio,
        id_item_estoque: idItem,
        status_validacao_certificado: statusFinalSalvo,
        observacao: observacao,
        row_number: linhaAtualizacao
      }
    };
  } catch (err) {
    return { ok: false, code: 'ADMIN_CERTIFICADO_ATUALIZAR_ERROR', msg: err && err.message ? err.message : 'Erro interno ao atualizar validação de certificado.' };
  } finally { try{SpreadsheetApp.flush();}finally{lock.releaseLock();} }
}

function adminCertificadoBuildMapaNomesPessoas_() {
  var out = {};
  var pessoas = [];

  try {
    pessoas = getAllObjects_(SHEETS.PESSOAS) || [];
  } catch (e) {
    return out;
  }

  for (var i = 0; i < pessoas.length; i++) {
    var row = pessoas[i] || {};
    var id = normalizeText_(firstFilledValue_(row, ['ID_DGMB', 'id_dgmb']));
    if (!id) continue;
    out[id] = normalizeText_(firstFilledValue_(row, ['nome', 'Nome']));
  }

  return out;
}

function adminCertificadoBuildMapaNomesDesafios_() {
  var out = {};
  var itens = [];

  try {
    itens = getAllObjects_(SHEETS.LISTA_DESAFIOS) || [];
  } catch (e) {
    return out;
  }

  for (var i = 0; i < itens.length; i++) {
    var row = itens[i] || {};
    var id = normalizeText_(firstFilledValue_(row, ['ID_DESAFIO', 'id_desafio', 'id desafio']));
    if (!id) continue;
    out[id] = normalizeText_(firstFilledValue_(row, ['Nome_Desafio', 'nome_desafio', 'nome desafio', 'desafio', 'nome']));
  }

  return out;
}

function adminCertificadoBuildResumoPorChave_() {
  var out = {};
  var itens = [];

  try {
    itens = getAllObjects_(SHEETS.MEU_GIRO_RESUMO) || [];
  } catch (e) {
    return out;
  }

  for (var i = 0; i < itens.length; i++) {
    var row = itens[i] || {};
    var idInscricao = normalizeText_(firstFilledValue_(row, ['ID_INSCRICAO', 'id_inscricao', 'id inscrição', 'id inscricao']));
    var id = normalizeText_(firstFilledValue_(row, ['ID_DGMB', 'id_dgmb']));
    var idDesafio = normalizeText_(firstFilledValue_(row, ['ID_DESAFIO', 'id_desafio']));
    var idItem = normalizeText_(firstFilledValue_(row, ['id_item_estoque', 'ID_ITEM_ESTOQUE', 'id item estoque']));
    if (!id || (!idInscricao && !idDesafio)) continue;

    var dados = {
      meta_km: parseLocalizedNumber_(firstFilledValue_(row, ['Meta_KM', 'meta_km', 'meta km'])),
      distancia_realizada: parseLocalizedNumber_(firstFilledValue_(row, ['Distancia_Realizada', 'distancia_realizada', 'distancia realizada'])),
      status_apuracao: normalizeText_(firstFilledValue_(row, ['Status_Apuracao', 'status_apuracao', 'status apuração']))
    };
    if (idInscricao) out['INSCRICAO|' + idInscricao + '|' + id] = dados;
    else out[[id, idDesafio, idItem].join('|')] = dados;
  }

  return out;
}
