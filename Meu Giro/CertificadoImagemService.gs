function gerarCertificadoImagem_(contexto) {
  var ctx = contexto || {};
  var protegido=(ctx.estado_operacional && ctx.estado_operacional!=='EM_OPERACAO')||(typeof meuGiroCoordenacaoBloqueia_==='function'&&meuGiroCoordenacaoBloqueia_(ctx.id_desafio,true));
  var dadosVisuais = certificadoBuscarDadosVisuais_(ctx);
  // Consulta histórica não cria pasta nem altera permissões do arquivo existente.
  var pastaDestino;
  if(protegido){
    var pastaBase=DriveApp.getFolderById(dgmbMeuGiroCertificadosFolderId_());
    var pastas=pastaBase.getFoldersByName('ID_DESAFIO_'+String(ctx.id_desafio||'sem-id').trim());
    if(!pastas.hasNext())return {ok:false,code:'DESAFIO_PROTEGIDO',msg:'Imagem histórica não localizada.'};
    pastaDestino=pastas.next();
    if(pastas.hasNext())return {ok:false,code:'DESAFIO_PROTEGIDO',msg:'Pasta histórica ambígua.'};
  }else pastaDestino = certificadoGetOuCriarPastaDesafio_(ctx.id_desafio);
  var nomeArquivoPartes = [
    'certificado_imagem',
    ctx.id_dgmb || 'sem-id',
    ctx.id_desafio || 'desafio'
  ];
  if (ctx.id_inscricao) nomeArquivoPartes.push(ctx.id_inscricao);
  var nomeArquivo = nomeArquivoPartes.join('_') + '.png';

  var arquivoExistente = certificadoBuscarArquivoExistente_(pastaDestino, nomeArquivo);
  if (arquivoExistente) {
    if(!protegido)arquivoExistente.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    var urlPublicaExistente = montarUrlPublicaImagemCertificado_(arquivoExistente.getId());
    return {
      ok: true,
      reused: true,
      imageUrl: urlPublicaExistente,
      downloadImageUrl: montarUrlDownloadImagemCertificado_(arquivoExistente.getId()),
      whatsAppUrl: montarLinkWhatsAppCertificado_(dadosVisuais.nome_participante, urlPublicaExistente)
    };
  }

  if(protegido)return {ok:false,code:'DESAFIO_PROTEGIDO',msg:'Emissão de imagem bloqueada para desafio protegido.'};
  var templatePadraoId = String(dgmbMeuGiroCertificadoTemplateId_() || '').trim();
  if (!templatePadraoId) {
    return {
      ok: false,
      code: 'CERTIFICADO_TEMPLATE_SLIDES_NAO_CONFIGURADO',
      msg: 'Template do certificado em Google Slides não configurado.'
    };
  }

  var resolucao = certificadoResolverTemplateImagem_(ctx, templatePadraoId);
  var resultado = gerarCertificadoImagemComTemplate_(ctx, dadosVisuais, pastaDestino, nomeArquivo, resolucao.templateId);
  if ((!resultado || resultado.ok !== true) && resolucao.permiteFallbackPadrao) {
    return gerarCertificadoImagemComTemplate_(ctx, dadosVisuais, pastaDestino, nomeArquivo, templatePadraoId);
  }
  return resultado;
}

function certificadoResolverTemplateImagem_(ctx, templatePadraoId) {
  var templateGeradoPdf = String((ctx || {})._certificado_template_slides_id_ || '').trim();
  if (templateGeradoPdf) {
    return { templateId: templateGeradoPdf, permiteFallbackPadrao: false, source: 'PDF_GERADO' };
  }

  var resolucao = certificadoResolverTemplateSlides_(
    (ctx || {}).id_desafio,
    (ctx || {}).id_item_estoque
  );
  var templateResolvido = String(resolucao.templateId || templatePadraoId || '').trim();
  return {
    templateId: templateResolvido,
    permiteFallbackPadrao: resolucao.source !== 'PADRAO' && templateResolvido !== String(templatePadraoId || '').trim(),
    source: resolucao.source
  };
}

function gerarCertificadoImagemComTemplate_(ctx, dadosVisuais, pastaDestino, nomeArquivo, templateId) {
  var arquivoTemporario = null;
  var arquivoImagem = null;
  try {
    var templateFile = DriveApp.getFileById(templateId);
    arquivoTemporario = templateFile.makeCopy('tmp_img_' + nomeArquivo.replace(/\.png$/i, '') + '_' + new Date().getTime(), pastaDestino);
    var apresentacao = SlidesApp.openById(arquivoTemporario.getId());
    var slides = apresentacao.getSlides();
    if (!slides || !slides.length) {
      return {
        ok: false,
        code: 'CERTIFICADO_IMAGEM_TEMPLATE_SEM_SLIDE',
        msg: 'Template de certificado em imagem sem slide válido.'
      };
    }

    var slide = slides[0];
    var frase = 'Você não apenas concluiu o desafio. Você provou que é capaz de ir além.';
    var dataGeracao = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy');
    var placeholders = {
      '{{NOME}}': dadosVisuais.nome_participante || ('Participante ' + (ctx.id_dgmb || '')),
      '{{DESAFIO}}': dadosVisuais.nome_desafio || ('ID ' + (ctx.id_desafio || '')),
      '{{META}}': dadosVisuais.meta_km || '-',
      '{{KM_REALIZADO}}': dadosVisuais.km_realizado || '-',
      '{{STATUS}}': dadosVisuais.status_desafio || 'CONCLUÍDO',
      '{{PERIODO}}': dadosVisuais.periodo || '-',
      '{{FRASE}}': frase,
      '{{DATA_EMISSAO}}': dataGeracao,
      '{{ID_DGMB}}': String(ctx.id_dgmb || ''),
      '{{ID_DESAFIO}}': String(ctx.id_desafio || '')
    };

    Object.keys(placeholders).forEach(function(chave) {
      slide.replaceAllText(chave, String(placeholders[chave] || ''));
    });

    apresentacao.saveAndClose();

    var blob = exportarSlideComoImagem_(arquivoTemporario.getId(), slide.getObjectId());
    arquivoImagem = salvarImagemCertificadoNoDrive_(blob, nomeArquivo, pastaDestino);
  } catch (e) {
    return {
      ok: false,
      code: 'CERTIFICADO_IMAGEM_GERACAO_ERROR',
      msg: e && e.message ? e.message : 'Erro ao gerar imagem do certificado.'
    };
  } finally {
    if (arquivoTemporario) {
      try {
        arquivoTemporario.setTrashed(true);
      } catch (trashErr) {}
    }
  }

  if (!arquivoImagem) {
    return {
      ok: false,
      code: 'CERTIFICADO_IMAGEM_ARQUIVO_INVALIDO',
      msg: 'Não foi possível salvar a imagem do certificado.'
    };
  }

  arquivoImagem.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  var imageUrl = montarUrlPublicaImagemCertificado_(arquivoImagem.getId());
  return {
    ok: true,
    reused: false,
    imageUrl: imageUrl,
    downloadImageUrl: montarUrlDownloadImagemCertificado_(arquivoImagem.getId()),
    whatsAppUrl: montarLinkWhatsAppCertificado_(dadosVisuais.nome_participante, imageUrl)
  };
}

function exportarSlideComoImagem_(presentationId, slideId) {
  var presId = String(presentationId || '').trim();
  var slId = String(slideId || '').trim();
  if (!presId || !slId) {
    throw new Error('PresentationId e slideId são obrigatórios para exportar imagem do certificado.');
  }
  var url = 'https://docs.google.com/presentation/d/' + encodeURIComponent(presId) + '/export/png?pageid=' + encodeURIComponent(slId);
  var response = UrlFetchApp.fetch(url, {
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken()
    },
    muteHttpExceptions: true
  });
  var status = response.getResponseCode();
  if (status < 200 || status >= 300) {
    throw new Error('Falha ao exportar slide em imagem. HTTP ' + status);
  }
  return response.getBlob().setContentType(MimeType.PNG);
}

function salvarImagemCertificadoNoDrive_(blob, nomeArquivo, pasta) {
  if (!blob) throw new Error('Blob da imagem do certificado é obrigatório.');
  if (!pasta) throw new Error('Pasta de destino da imagem do certificado é obrigatória.');
  var nome = String(nomeArquivo || 'certificado.png').trim();
  return pasta.createFile(blob.setName(nome));
}

function montarLinkWhatsAppCertificado_(nomePessoa, url) {
  var link = String(url || '').trim();
  if (!link) return '';
  var nome = String(nomePessoa || '').trim();
  var saudacao = nome ? ('Olá! Eu sou ' + nome + '.') : 'Olá!';
  var mensagem = '🚴‍♂️ Conquistei meu certificado de conclusão!\nConfira aqui:\n' + link + '\n\n' + saudacao;
  return 'https://wa.me/?text=' + encodeURIComponent(mensagem);
}

function montarUrlPublicaImagemCertificado_(fileId) {
  return 'https://drive.google.com/uc?export=view&id=' + encodeURIComponent(String(fileId || '').trim());
}

function montarUrlDownloadImagemCertificado_(fileId) {
  return 'https://drive.google.com/uc?export=download&id=' + encodeURIComponent(String(fileId || '').trim());
}
