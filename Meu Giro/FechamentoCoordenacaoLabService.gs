/**
 * Barreira experimental entre projetos. Somente fixture explicitamente
 * autorizada. Nenhuma mudança de Estado_Operacional neste projeto.
 * PREPARANDO: Portal já bloqueado. CAPTURANDO/PRONTO: apuração Meu Giro
 * congelada. Sem timeout que libere automaticamente; conciliação manual.
 */
const MG_COORD_ABA_='FECHAMENTO_COORDENACAO_LAB';
const MG_COORD_HEADERS_=['ID_DESAFIO_LISTA','OPERACAO','PORTAL_ESTADO','MEU_GIRO_ESTADO','HASH_LOTE','TOTAL','INICIO','ACEITE_EM'];
function meuGiroCoordenacaoLer_(ss,id){
  var sh=ss.getSheetByName(MG_COORD_ABA_);
  if(!sh)throw new Error('Aba de coordenação LAB não configurada.');
  var rows=sh.getDataRange().getValues();
  if(JSON.stringify((rows[0]||[]).map(String))!==JSON.stringify(MG_COORD_HEADERS_))throw new Error('Layout de coordenação divergente.');
  var achadas=[];
  rows.slice(1).forEach(function(r,i){if(normalizeText_(r[0])===id)achadas.push({r:r,linha:i+2});});
  if(!achadas.length)return null;
  if(achadas.length!==1)throw new Error('Coordenação duplicada.');
  var x=achadas[0],r=x.r,portal=String(r[2]),mg=String(r[3]||''),hash=String(r[4]||'');
  if(!String(r[1]||'')||!String(r[6]||'')||['PREPARANDO','CONFIRMADO'].indexOf(portal)<0||
     ['','CAPTURANDO','PRONTO'].indexOf(mg)<0||(mg==='PRONTO'&&(!/^[0-9a-f]{64}$/.test(hash)||!Number.isInteger(Number(r[5]))||Number(r[5])<1||!String(r[7]||'')))||
     (portal==='CONFIRMADO'&&mg!=='PRONTO'))throw new Error('Coordenação inconsistente.');
  return {linha:x.linha,operacao:String(r[1]),portal:portal,meuGiro:mg,hashLote:hash,total:Number(r[5]||0)};
}
function meuGiroCoordenacaoFixture_(id){
  return String(ScriptApp.getScriptId())==='1N-10MQMYaq_91O75W_TFF837vPR6KfSDpJwVQJNS7776IwGo56NuppzG'&&
    dgmbMeuGiroSpreadsheetId_()==='1ivfrue_toKUiopYq1Xlx4UR_yFrKHFpyIgVn19xqEUA'&&
    !!id&&PropertiesService.getScriptProperties().getProperty('DGMB_LAB_FECHAMENTO_TESTE_ID')===id;
}
function meuGiroCoordenacaoBloqueia_(id,certificado){
  id=normalizeText_(id);
  // A barreira persistente não é desativada pela retirada da propriedade.
  if(String(ScriptApp.getScriptId())!=='1N-10MQMYaq_91O75W_TFF837vPR6KfSDpJwVQJNS7776IwGo56NuppzG'||dgmbMeuGiroSpreadsheetId_()!=='1ivfrue_toKUiopYq1Xlx4UR_yFrKHFpyIgVn19xqEUA')return false;
  var ss=getSpreadsheet_();
  if(!ss.getSheetByName(MG_COORD_ABA_)){if(meuGiroCoordenacaoFixture_(id))throw new Error('Aba de coordenação LAB não configurada.');return false;}
  var r=meuGiroCoordenacaoLer_(ss,id);
  if(!r)return false;
  return !!certificado||r.meuGiro==='CAPTURANDO'||r.meuGiro==='PRONTO';
}
// Chamadas somente sob ScriptLock Meu Giro, que drena escritores locais
// cobertos. Portal não altera as colunas do aceite.
function meuGiroCoordenacaoCapturar_(ss,id,operacao){
  var r=meuGiroCoordenacaoLer_(ss,id);
  if(!r||r.portal!=='PREPARANDO'||r.operacao!==operacao||r.meuGiro!=='')throw new Error('Preparação do Portal ausente, usada ou divergente.');
  ss.getSheetByName(MG_COORD_ABA_).getRange(r.linha,4).setValue('CAPTURANDO');
  SpreadsheetApp.flush();
  var atual=meuGiroCoordenacaoLer_(ss,id);
  if(!atual||atual.operacao!==operacao||atual.meuGiro!=='CAPTURANDO')throw new Error('Barreira de captura não confirmada.');
  return atual;
}
function meuGiroCoordenacaoAceitar_(ss,id,operacao,lote){
  var r=meuGiroCoordenacaoLer_(ss,id);
  if(!r||r.portal!=='PREPARANDO'||r.operacao!==operacao||r.meuGiro!=='CAPTURANDO')throw new Error('Coordenação mudou durante captura.');
  // Colunas 4–6 e 8 são exclusivas do Meu Giro; INICIO (7) pertence ao Portal.
  var sh=ss.getSheetByName(MG_COORD_ABA_);
  sh.getRange(r.linha,8).setValue(new Date().toISOString());
  sh.getRange(r.linha,4,1,3).setValues([['PRONTO',lote.lote,lote.total]]);
  SpreadsheetApp.flush();
  var salvo=meuGiroCoordenacaoLer_(ss,id);
  if(!salvo||salvo.operacao!==operacao||salvo.meuGiro!=='PRONTO'||salvo.hashLote!==lote.lote||salvo.total!==lote.total)throw new Error('Aceite Meu Giro não confirmado; conciliar.');
}
