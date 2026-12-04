/**
 * Classificação congelada usa exatamente a seleção/ordenação competitiva vigente.
 * Não recalcula classificação a partir de dados atuais de uma edição protegida.
 */
function meuGiroHistoricoRankingContexto_(ss,rows,id){
  var resumo=rows.filter(function(r){return normalizeText_(r.id_desafio)===id;});
  var indice=rankingMG_criarIndiceCompetitivo_(),pessoas=rankingMG_buildPessoasMap_(getAllObjects_(SHEETS.PESSOAS)||[]);
  var porId=Object.create(null),grupos=Object.create(null);
  resumo.forEach(function(r){
    var ins=normalizeText_(r.id_inscricao);
    if(!ins||porId[ins])throw new Error('Identidade do ranking ausente ou duplicada.');
    porId[ins]=r;
  });
  return {resumo:resumo,indice:indice,pessoas:pessoas,porId:porId,grupos:grupos};
}
function meuGiroHistoricoRankingMontar_(ctx,foto){
  var ref=ctx.porId[foto.id_inscricao];
  if(!ref||normalizeText_(ref.id_dgmb)!==foto.id_dgmb)throw new Error('Inscrição de ranking não confirmada.');
  var atributos=rankingMG_resolverAtributosCompetitivos_(ref,ctx.indice);
  if(!atributos||atributos.id_desafio!==foto.id_desafio||atributos.periodo_inicio!==foto.periodo_inicio||
    atributos.periodo_fim!==foto.periodo_fim||atributos.modalidade_esportiva!==foto.modalidade_esportiva||
    rankingMG_round1_(atributos.meta_km)!==foto.meta_km)throw new Error('Atributos competitivos divergentes.');
  var chave=rankingMG_montarChaveCompetitiva_(atributos);
  if(!chave)throw new Error('Grupo competitivo não confirmado.');
  var status=rankingMG_obterStatusElegiveis_(rankingMG_obterStatus_(ref));
  var chaveGrupo=JSON.stringify([chave,Object.keys(status).sort()]);
  if(!Object.prototype.hasOwnProperty.call(ctx.grupos,chaveGrupo)){
    var diag=rankingMG_criarDiagnosticos_(foto.id_inscricao);
    var selecao=rankingMG_selecionarGrupoCompetitivo_(ctx.resumo,atributos,ctx.indice,status,diag);
    var data=selecao.rows.map(function(r){return rankingMG_montarParticipante_(r,ctx.pessoas);});
    data.sort(rankingMG_compararRanking_);
    data.forEach(function(r,i){r.posicao=i+1;r.posicao_ranking=i+1;});
    ctx.grupos[chaveGrupo]=data;
  }
  var data=ctx.grupos[chaveGrupo],posicao=0;
  data.forEach(function(r){if(r.id_dgmb===foto.id_dgmb)posicao=r.posicao;});
  return {versao:'COMPETICAO_V1',grupo:chaveGrupo,total:data.length,posicao_usuario:posicao,data:data};
}
function meuGiroHistoricoRankingValidar_(r){
  if(!r||r.versao!=='COMPETICAO_V1'||!r.grupo||!Array.isArray(r.data)||r.total!==r.data.length||
    !Number.isInteger(r.posicao_usuario)||r.posicao_usuario<0||r.posicao_usuario>r.total)return false;
  var vistos=Object.create(null);
  return r.data.every(function(p,i){
    if(!p.id_dgmb||!p.id_inscricao||vistos[p.id_dgmb]||p.posicao!==i+1||p.posicao_ranking!==i+1||
       !Number.isFinite(p.distancia_realizada)||p.distancia_realizada<0||
       !Number.isFinite(p.percentual_concluido)||p.percentual_concluido<0)return false;
    vistos[p.id_dgmb]=true;return true;
  });
}
function meuGiroHistoricoRankingConsultar_(idUsuario,desafio,inscricao,item){
  var ss=getSpreadsheet_(),lote=meuGiroHistoricoConsulta_(ss,desafio),v=lote&&lote.mapa[inscricao];
  if(!v||v.id_dgmb!==idUsuario||(item&&v.id_item_estoque!==item)||!meuGiroHistoricoRankingValidar_(v.ranking))return null;
  var r=v.ranking;
  var p=r.data.find(function(x){return x.id_dgmb===idUsuario;});
  if((p?p.posicao:0)!==r.posicao_usuario)return null;
  return {ok:true,data:r.data,total:r.total,posicao_usuario:r.posicao_usuario,id_inscricao_referencia:inscricao,
    historico:true,lote:lote.lote,msg:'Classificação consolidada no fechamento.'};
}
