/**
 * Fotografia histórica v1. Preparação privada, exclusivamente fixture DEV/LAB.
 * Nenhuma coluna, aba ou gatilho é criado automaticamente.
 * Não ativar em produção antes da coordenação entre projetos.
 */
const MG_HIST_ABA_='MEU_GIRO_HISTORICO_INSCRICAO';
const MG_HIST_HEADERS_=['ID_DESAFIO_LISTA','ID_INSCRICAO','ID_DGMB','LOTE','TOTAL_LOTE','CAPTURADO_EM','HASH','PAYLOAD_JSON'];
function meuGiroHistoricoHash_(s){
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(s),Utilities.Charset.UTF_8)
    .map(function(b){return ('0'+((b+256)%256).toString(16)).slice(-2);}).join('');
}
function meuGiroHistoricoNumero_(v,campo){
  if(v===null||v===undefined||String(v).trim()==='')throw new Error('Valor histórico ausente: '+campo);
  var n=Number(String(v).trim().replace(',','.'));
  if(!Number.isFinite(n)||n<0)throw new Error('Valor histórico inválido: '+campo);
  return n;
}
function meuGiroHistoricoRound1_(n){return Math.round((n+Number.EPSILON)*10)/10;}
function meuGiroHistoricoMontar_(vinculo,resumo,registros,realizadoInscricao){
  var v=vinculo||{},r=resumo||{},id=normalizeText_(v.id_inscricao);
  if(!id||!normalizeText_(v.id_dgmb)||!normalizeText_(v.id_desafio)||
    normalizeText_(r.id_inscricao)!==id||normalizeText_(r.id_dgmb)!==normalizeText_(v.id_dgmb)||
    normalizeText_(r.id_desafio)!==normalizeText_(v.id_desafio)||
    normalizeText_(r.id_item_estoque)!==normalizeText_(v.id_item_estoque))throw new Error('Identidade de resumo divergente.');
  var inicio=normalizarDataISO_(v.periodo_inicio),fim=normalizarDataISO_(v.periodo_fim);
  if(!isDataIsoValida_(inicio)||!isDataIsoValida_(fim)||inicio>fim||fim>=meuGiroHojeBrasilISO_())throw new Error('Período histórico inválido ou ainda não encerrado.');
  var meta=meuGiroHistoricoNumero_(r.meta_km,'meta'),distancia=meuGiroHistoricoNumero_(r.distancia_realizada,'distância'),percentual=meuGiroHistoricoNumero_(r.percentual_concluido,'percentual');
  var status=normalizeText_(r.status_apuracao).toUpperCase();
  if(!status||meuGiroHistoricoRound1_(meuGiroHistoricoNumero_(v.meta_km,'meta inscrição'))!==meta||
    meuGiroHistoricoRound1_(meuGiroHistoricoNumero_(realizadoInscricao,'distância inscrição'))!==distancia)throw new Error('Resumo e inscrição não conciliados.');
  var metaBruta=meuGiroHistoricoNumero_(v.meta_km,'meta inscrição');
  var modalidade=meuGiroModalidadeCanonica_(v.modalidade_esportiva);
  var atividades=(v.apto?(registros||[]).filter(function(a){return meuGiroAtividadeNoVinculo_(a,v);}):[]).map(function(a){
    return {data:normalizarDataISO_(a.data_atividade||a.data),km:meuGiroHistoricoNumero_(a.km,'atividade'),modalidade_esportiva:modalidade};
  }).sort(function(a,b){return a.data.localeCompare(b.data)||a.km-b.km;});
  var bruto=atividades.reduce(function(s,a){return s+a.km;},0);
  if(meuGiroHistoricoRound1_(bruto)!==distancia||
    meuGiroHistoricoRound1_(metaBruta>0?bruto/metaBruta*100:0)!==percentual||
    calcularStatusMeuGiroPorPercentual_(percentual)!==status)throw new Error('Atividades, distância e apuração não conciliadas.');
  return {versao:1,id_inscricao:id,id_dgmb:normalizeText_(v.id_dgmb),id_desafio:normalizeText_(v.id_desafio),
    id_item_estoque:normalizeText_(v.id_item_estoque),nome_desafio:normalizeText_(v.nome_desafio),
    periodo_inicio:inicio,periodo_fim:fim,periodo_desafio:normalizeText_(v.periodo_desafio),
    modalidade_esportiva:modalidade,meta_km:meta,distancia_realizada:distancia,percentual_concluido:percentual,
    status_apuracao:status,status_usuario_no_fechamento:normalizeText_(v.status_usuario_desafio),atividades:atividades};
}
function meuGiroHistoricoPlanejar_(ss,idDesafio){
  var id=normalizeText_(idDesafio);
  var catalogo=ss.getSheetByName(SHEETS.LISTA_DESAFIOS),sh=ss.getSheetByName(SHEETS.DESAFIO),sr=ss.getSheetByName(SHEETS.MEU_GIRO_RESUMO),sk=ss.getSheetByName(SHEETS.REGISTRO_KM);
  if(!id||!catalogo||!sh||!sr||!sk)throw new Error('Bases históricas indisponíveis.');
  var cat=meuGiroMapaEstadoOperacional_(catalogo.getDataRange().getValues());
  if(!cat.configurado||meuGiroEstadoOperacional_(cat,id)!=='EM_OPERACAO')throw new Error('Fotografia exige edição em operação e identidade confirmada.');
  var rows=sh.getDataRange().getValues(),m=buildHeaderMap_(rows[0]||[]);
  var ii=getOptionalColumnIndex_(m,['id_inscricao']),ia=getOptionalColumnIndex_(m,['id_dgmb']),ir=getOptionalColumnIndex_(m,['distancia_realizada','distancia realizada']),
    ide=getIdDesafioColumnIndex_(m),io=getOptionalColumnIndex_(m,['observacao','observação']);
  if(ii<0||ia<0||ir<0||(ide<0&&io<0))throw new Error('Cabeçalhos de inscrição indisponíveis.');
  var ids=Object.create(null),alvos=[];
  rows.slice(1).forEach(function(row){
    if(!row.some(function(x){return String(x==null?'':x).trim()!=='';}))return;
    var d=obterIdDesafioRegistro_(row,ide,io),i=normalizeText_(row[ii]),a=normalizeText_(row[ia]);
    if(!d)throw new Error('Inscrição sem desafio identificado.');
    if(i)ids[i]=(ids[i]||0)+1;
    if(d===id)alvos.push({id:i,atleta:a,realizado:row[ir]});
  });
  if(!alvos.length)throw new Error('Nenhuma inscrição para fotografar.');
  var resumo=sr.getDataRange().getValues(),rm=buildHeaderMap_(resumo[0]||[]);
  var campos=['id_inscricao','id_dgmb','id_desafio','id_item_estoque','meta_km','distancia_realizada','percentual_concluido','status_apuracao'];
  var indices=campos.map(function(k){return getOptionalColumnIndex_(rm,[k]);});
  if(indices.some(function(i){return i<0;}))throw new Error('Cabeçalhos do resumo indisponíveis.');
  var porInscricao=Object.create(null),resumoObjetos=[];
  resumo.slice(1).forEach(function(row){
    var o={};campos.forEach(function(k,j){o[k]=row[indices[j]];});
    resumoObjetos.push(o);
    var chave=normalizeText_(o.id_inscricao);if(chave)(porInscricao[chave]||(porInscricao[chave]=[])).push(o);
  });
  var valoresKm=sk.getDataRange().getValues(),layoutKm=getRegistroKmColumnIndexes_(valoresKm),vinculos=Object.create(null),atividades=Object.create(null);
  var mapaKm=buildHeaderMap_(valoresKm[0]||[]);
  if(getOptionalColumnIndex_(mapaKm,['id_dgmb'])<0||getOptionalColumnIndex_(mapaKm,['data_atividade','data atividade','data'])<0||getOptionalColumnIndex_(mapaKm,['km','distancia_km','distancia km'])<0)throw new Error('Cabeçalhos de atividades indisponíveis.');
  var pendencias=[],fotografias=[];
  var ranking;
  try{
    var idsAlvo=Object.create(null);alvos.forEach(function(a){if(a.id)idsAlvo[a.id]=a.atleta;});
    resumoObjetos.filter(function(r){return normalizeText_(r.id_desafio)===id;}).forEach(function(r){if(!idsAlvo[normalizeText_(r.id_inscricao)]||idsAlvo[normalizeText_(r.id_inscricao)]!==normalizeText_(r.id_dgmb))throw new Error('Resumo sem inscrição correspondente na edição.');});
    ranking=meuGiroHistoricoRankingContexto_(ss,resumoObjetos,id);
  }catch(e){return {id_desafio:id,total:alvos.length,pronto:false,pendencias:[{motivo:String(e.message||e)}],fotografias:[],hashLote:''};}
  // Usar somente o mesmo cálculo canônico do resumo, sem arredondar atividade individual.
  alvos.forEach(function(alvo){
    try{
      if(!alvo.id||!alvo.atleta||ids[alvo.id]!==1)throw new Error('Identidade ausente ou duplicada.');
      if(!porInscricao[alvo.id]||porInscricao[alvo.id].length!==1)throw new Error('Resumo ausente ou duplicado.');
      if(!Object.prototype.hasOwnProperty.call(vinculos,alvo.atleta)){
        vinculos[alvo.atleta]=obterVinculosDesafioUsuario_(alvo.atleta)||[];
        atividades[alvo.atleta]=obterRegistrosKmUsuario_(alvo.atleta,criarOpcoesRegistroKmReaproveitado_(alvo.atleta,valoresKm,layoutKm));
      }
      var vs=vinculos[alvo.atleta].filter(function(v){return normalizeText_(v.id_inscricao)===alvo.id&&normalizeText_(v.id_desafio)===id;});
      if(vs.length!==1)throw new Error('Vínculo esportivo não confirmado.');
      if(!['CONCLUIDO','NAO_CONCLUIDO','DESISTENTE','CANCELADO','EXPIRADO'].includes(normalizeText_(vs[0].status_usuario_desafio).toUpperCase()))throw new Error('Situação administrativa pendente.');
      var foto=meuGiroHistoricoMontar_(vs[0],porInscricao[alvo.id][0],atividades[alvo.atleta],alvo.realizado);
      foto.ranking=meuGiroHistoricoRankingMontar_(ranking,foto);
      var json=JSON.stringify(foto);if(json.length>45000)throw new Error('Histórico excede limite seguro por inscrição.');
      fotografias.push({id:alvo.id,atleta:alvo.atleta,json:json,hash:meuGiroHistoricoHash_(json)});
    }catch(e){pendencias.push({id_inscricao:alvo.id,motivo:String(e.message||e)});}
  });
  fotografias.sort(function(a,b){return a.id.localeCompare(b.id);});
  return {id_desafio:id,total:alvos.length,pronto:pendencias.length===0&&fotografias.length===alvos.length,pendencias:pendencias,
    fotografias:fotografias,hashLote:meuGiroHistoricoHash_(JSON.stringify(fotografias.map(function(f){return [f.id,f.hash];})))};
}
function meuGiroHistoricoLerLote_(rows,id){
  var h=(rows[0]||[]).map(String);
  if(JSON.stringify(h)!==JSON.stringify(MG_HIST_HEADERS_))throw new Error('Layout da fotografia histórica incompatível.');
  var linhas=rows.slice(1).filter(function(r){return String(r[0])===id;});
  if(!linhas.length)return null;
  var lote=String(linhas[0][3]),total=Number(linhas[0][4]),data=String(linhas[0][5]),mapa=Object.create(null);
  if(!lote||!data||total!==linhas.length)throw new Error('Lote histórico incompleto.');
  var hashes=[];
  linhas.forEach(function(r){
    var ins=String(r[1]),atleta=String(r[2]),json=String(r[7]),hash=String(r[6]);
    if(!ins||!atleta||mapa[ins]||String(r[3])!==lote||Number(r[4])!==total||String(r[5])!==data||meuGiroHistoricoHash_(json)!==hash)throw new Error('Fotografia histórica inconsistente.');
    var v=JSON.parse(json);
    if(v.versao!==1||v.id_inscricao!==ins||v.id_dgmb!==atleta||v.id_desafio!==id||!Array.isArray(v.atividades))throw new Error('Identidade histórica divergente.');
    mapa[ins]=v;hashes.push([ins,hash]);
  });
  hashes.sort(function(a,b){return a[0].localeCompare(b[0]);});
  if(meuGiroHistoricoHash_(JSON.stringify(hashes))!==lote)throw new Error('Hash do lote histórico divergente.');
  return {lote:lote,total:total,mapa:mapa};
}
function meuGiroHistoricoConsulta_(ss,desafio){
  var sh=ss.getSheetByName(MG_HIST_ABA_);
  return sh?meuGiroHistoricoLerLote_(sh.getDataRange().getValues(),normalizeText_(desafio)):null;
}
// Somente execução privada no editor DEV, com base e ID fictícios explicitamente autorizados.
// Não é mecanismo de fechamento coordenado nem autoriza mudança de Estado_Operacional.
function meuGiroHistoricoGravarFixture_(idDesafio,hashEsperado,operacao){
  var props=PropertiesService.getScriptProperties(),id=normalizeText_(idDesafio);
  if(String(ScriptApp.getScriptId())!=='1N-10MQMYaq_91O75W_TFF837vPR6KfSDpJwVQJNS7776IwGo56NuppzG'||
     dgmbMeuGiroSpreadsheetId_()!=='1ivfrue_toKUiopYq1Xlx4UR_yFrKHFpyIgVn19xqEUA'||
     !id||props.getProperty('DGMB_LAB_FECHAMENTO_TESTE_ID')!==id||!hashEsperado||!operacao)throw new Error('Gravação histórica restrita à fixture DEV autorizada.');
  var lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    var ss=getSpreadsheet_(),sh=ss.getSheetByName(MG_HIST_ABA_);
    if(!sh)throw new Error('Aba histórica não configurada.');
    var coord=meuGiroCoordenacaoLer_(ss,id);
    if(!coord||coord.portal!=='PREPARANDO'||coord.operacao!==operacao)throw new Error('Preparação do Portal não confirmada.');
    var anterior=meuGiroHistoricoConsulta_(ss,id);
    if(anterior){
      if(coord.meuGiro==='PRONTO'&&coord.hashLote===anterior.lote&&coord.total===anterior.total&&hashEsperado===anterior.lote)return {status:'OK',lote:anterior.lote,total:anterior.total,reutilizada:true};
      throw new Error('Fotografia já existente; não sobrescrever. Conciliação obrigatória.');
    }
    if(coord.meuGiro!=='')throw new Error('Captura anterior pendente de conciliação.');
    // Recarregar caches locais: uma prévia anterior pode ter lido dados antes do lock.
    if(typeof DGMB_DESAFIOS_CACHE_EXECUCAO_!=='undefined')DGMB_DESAFIOS_CACHE_EXECUCAO_=null;
    if(typeof LISTA_DESAFIOS_CACHE_EXECUCAO_!=='undefined')LISTA_DESAFIOS_CACHE_EXECUCAO_=null;
    var plano=meuGiroHistoricoPlanejar_(ss,id);
    if(!plano.pronto||plano.hashLote!==hashEsperado)throw new Error('Fotografia alterada ou pendente; confira novamente.');
    var data=new Date().toISOString();
    var linhas=plano.fotografias.map(function(f){return [id,f.id,f.atleta,plano.hashLote,plano.total,data,f.hash,f.json];});
    if(sh.getLastRow()+linhas.length>sh.getMaxRows())throw new Error('Espaço insuficiente na aba histórica.');
    // Rejeitar IDs que seriam interpretados como fórmula na planilha.
    if(linhas.some(function(r){return r.slice(0,3).some(function(v){return /^[=+\-@]/.test(String(v));});}))throw new Error('Identidade incompatível com armazenamento seguro.');
    meuGiroCoordenacaoCapturar_(ss,id,operacao);
    var destino=sh.getRange(sh.getLastRow()+1,1,linhas.length,MG_HIST_HEADERS_.length);
    destino.setNumberFormat('@');destino.setValues(linhas);
    SpreadsheetApp.flush();
    var salvo=meuGiroHistoricoConsulta_(ss,id);
    if(!salvo||salvo.lote!==plano.hashLote)throw new Error('Fotografia não confirmada. Não repetir antes de conciliar.');
    meuGiroCoordenacaoAceitar_(ss,id,operacao,salvo);
    return {status:'OK',lote:salvo.lote,total:salvo.total};
  }finally{lock.releaseLock();}
}

// Dados históricos nunca são substituídos por atividades atuais. O erro de
// leitura de um lote não impede os demais desafios nem a lista pessoal.
function meuGiroHistoricoAplicarPainel_(itens,idDgmb){
  var ss=getSpreadsheet_(),ctx=buildListaDesafiosContexto_(ss),mapa=ctx.estadoOperacional;
  if(!mapa||!mapa.configurado)return itens;
  var lotes=Object.create(null),id=normalizeText_(idDgmb);
  return (itens||[]).map(function(item){
    var d=Object.assign({},item),desafio=normalizeText_(d.id_desafio),ins=normalizeText_(d.id_inscricao);
    d.estado_operacional=meuGiroEstadoOperacional_(mapa,desafio);
    if(d.estado_operacional==='EM_OPERACAO')return d;
    d.historico_atividades_disponivel=false;
    d.historico_atividades=[];
    if(d.estado_operacional==='INDETERMINADO')return d;
    try{
      if(!Object.prototype.hasOwnProperty.call(lotes,desafio))lotes[desafio]=meuGiroHistoricoConsulta_(ss,desafio);
      var lote=lotes[desafio],v=lote&&lote.mapa[ins];
      if(!v||v.id_dgmb!==id||normalizeText_(d.id_dgmb)!==id||v.id_item_estoque!==normalizeText_(d.id_item_estoque))return d;
      ['nome_desafio','periodo_inicio','periodo_fim','periodo_desafio','modalidade_esportiva','meta_km','distancia_realizada','percentual_concluido','status_apuracao'].forEach(function(k){d[k]=v[k];});
      d.historico_atividades_disponivel=true;
      d.historico_atividades=v.atividades;
      d.historico_lote=lote.lote;
      d.status_usuario_no_fechamento=v.status_usuario_no_fechamento;
      // Situação administrativa atual permanece separada para exceção auditada.
    }catch(e){
      Logger.log('[MEU_GIRO][HISTORICO] Lote histórico não confirmado: '+desafio);
    }
    return d;
  });
}

// Entrada privada de teste no editor DEV: revalidação sob lock no gravador.
function meuGiroHistoricoPrepararFixtureEditor_(){
  var id=normalizeText_(PropertiesService.getScriptProperties().getProperty('DGMB_LAB_FECHAMENTO_TESTE_ID'));
  if(!meuGiroCoordenacaoFixture_(id))throw new Error('Fixture DEV não autorizada.');
  var ss=getSpreadsheet_(),r=meuGiroCoordenacaoLer_(ss,id);
  if(!r||r.portal!=='PREPARANDO')throw new Error('Preparação do Portal ausente.');
  if(r.meuGiro==='PRONTO')return meuGiroHistoricoGravarFixture_(id,r.hashLote,r.operacao);
  if(r.meuGiro!=='')throw new Error('Captura pendente de conciliação.');
  var plano=meuGiroHistoricoPlanejar_(ss,id);
  if(!plano.pronto)return {status:'PENDENTE',pendencias:plano.pendencias};
  return meuGiroHistoricoGravarFixture_(id,plano.hashLote,r.operacao);
}
