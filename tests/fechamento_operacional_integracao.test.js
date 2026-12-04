'use strict';
const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
const read=p=>fs.readFileSync('Meu Giro/'+p,'utf8');
const utils=read('Utils.gs'),registro=read('RegistroService.gs'),cert=read('CertificadoService.gs');
const extract=(s,n)=>{const a=s.indexOf('function '+n+'(');assert.ok(a>=0,n);const b=s.indexOf('\nfunction ',a+1);return s.slice(a,b<0?undefined:b)};
const normalizeText_=v=>String(v==null?'':v).trim();
const buildHeaderMap_=h=>Object.fromEntries(h.map((v,i)=>[normalizeText_(v).toLowerCase(),i]));
const getOptionalColumnIndex_=(m,a)=>{for(const k of a)if(m[k]!==undefined)return m[k];return -1};
const helper=['meuGiroMapaEstadoOperacional_','meuGiroEstadoOperacional_','meuGiroVinculoProtegido_'].map(n=>extract(utils,n)).join('\n');
const helpers=new Function('normalizeText_','buildHeaderMap_','getOptionalColumnIndex_',helper+'\nreturn {map:meuGiroMapaEstadoOperacional_,state:meuGiroEstadoOperacional_,protected:meuGiroVinculoProtegido_}') (normalizeText_,buildHeaderMap_,getOptionalColumnIndex_);
test('estados canônicos, duplicados e desconhecidos; compatibilidade sem coluna',()=>{
 const map=helpers.map([['id_Desafio_lista','Estado_Operacional','Status'],['A','ARQUIVADO','Ativo'],['B','FECHADO_OPERACIONALMENTE','Ativo'],['C','','Inativo'],['D','INVALIDO','Ativo'],['E','EM_OPERACAO','Ativo'],['E','ARQUIVADO','Ativo']]);
 assert.equal(helpers.state(map,'A'),'ARQUIVADO');assert.equal(helpers.state(map,'B'),'FECHADO_OPERACIONALMENTE');assert.equal(helpers.state(map,'C'),'EM_OPERACAO');
 for(const id of ['D','E','X'])assert.equal(helpers.state(map,id),'INDETERMINADO');
 assert.equal(helpers.state(helpers.map([['id_Desafio_lista','Status'],['A','Inativo']]),'A'),'EM_OPERACAO');
});
function fixture(opt={}){
 const base={id_dgmb:'A1',apto:true,periodo_inicio:'2026-11-01',periodo_fim:'2026-11-30',periodo_desafio:'2026-11',meta_km:100,modalidade_esportiva:'CICLISMO',status_usuario_desafio:'CONCLUIDO',id_item_estoque:''};
 const vinculos=[{...base,id_inscricao:'I1',id_desafio:'D1',estado_operacional:'ARQUIVADO'},{...base,id_inscricao:'I2',id_desafio:'D2',estado_operacional:'EM_OPERACAO',status_usuario_desafio:'EM_ANDAMENTO'}];
 const registros=[{km:150,modalidade_esportiva:'CICLISMO',data_atividade:'2026-11-15'}];
 const h=['timestamp_atualizacao','id_inscricao','id_dgmb','id_desafio','id_item_estoque','meta_km','distancia_realizada','percentual_concluido','status_apuracao'];
 const historico=['original','I1','A1','D1','',100,100,100,'CONCLUIDO'];
 const resumo=[h,...(opt.ausente?[]:[historico.slice()]),['original','I2','A1','D2','',100,80,80,'STATUS_EM_ANALISE']];
 if(opt.duplicado)resumo.push(historico.slice());
 if(opt.divergente)resumo[1][2]='OUTRO';
 const inscr=[['id_dgmb','distancia_realizada'],['A1',100],['A1',80]];
 vinculos.forEach((v,i)=>v.linha_inscricao=i+2);
 const writes=[],diagnosticos=[];
 const sh={getLastColumn:()=>h.length,getLastRow:()=>resumo.length,getRange(r,c,n,m){return {getValues:()=>resumo.slice(r-1,r-1+n).map(x=>x.slice(c-1,c-1+m)),setValues(v){writes.push(['resumo',r]);resumo[r-1]=v[0].slice()}}},appendRow(v){writes.push(['append']);resumo.push(v.slice())}};
 const deps={normalizeText_,buildHeaderMap_,getOptionalColumnIndex_,getRequiredColumnIndex_:(m,a)=>getOptionalColumnIndex_(m,a),meuGiroPerfNow_:()=>0,meuGiroPerfLog_:()=>{},logMeuGiroDiagnostico_:(...a)=>diagnosticos.push(a),obterVinculosDesafioUsuario_:()=>vinculos,obterRegistrosKmUsuario_:()=>registros,ensureMeuGiroResumoSheet_:()=>sh,meuGiroResumoObterLayout_:h=>({map:buildHeaderMap_(h)}),SHEETS:{MEU_GIRO_RESUMO:'MEU_GIRO_RESUMO'},meuGiroResumoLerLinhasAlvo_:()=>({valores:resumo,linhasCandidatas:null,fallbackIntegral:true}),meuGiroResumoBuildChave_:(a,b,c,d,i)=>i?'INSCRICAO|'+i:[a,b,c,d].join('|'),normalizarDataISO_:normalizeText_,parseLocalizedNumber_:v=>Number(v)||0,meuGiroAtividadeNoVinculo_:(r,v)=>r.modalidade_esportiva===v.modalidade_esportiva,calcularStatusMeuGiroPorPercentual_:v=>v>=100?'CONCLUIDO':'STATUS_EM_ANALISE',debugPeriodoDesafioBackend_:()=>{},meuGiroModalidadeCanonica_:v=>v||'CICLISMO',meuGiroSomarKmPorVinculo_:(rs,v)=>rs.filter(r=>r.modalidade_esportiva===v.modalidade_esportiva).reduce((s,r)=>s+r.km,0),obterDgmbDesafiosCacheExecucao_:()=>({values:inscr,aba:'dgmbDesafios',sheet:{getRange(r,c){return {setValue(v){writes.push(['distancia',r]);inscr[r-1][c-1]=v}}}}})};
 const api=new Function(...Object.keys(deps),extract(utils,'atualizarMeuGiroResumoComLockAdquirido_')+'\n'+extract(registro,'atualizarDistanciaRealizada_')+'\nreturn {summary:atualizarMeuGiroResumoComLockAdquirido_,distance:atualizarDistanciaRealizada_}')(...Object.values(deps));
 return {api,resumo,inscr,writes,diagnosticos,registros,historico,vinculos};
}
test('atividade compartilhada atualiza aberto sem alterar distância ou resumo arquivado',()=>{
 const e=fixture();e.api.distance('A1');let r=e.api.summary('A1');
 assert.deepEqual(e.inscr.slice(1),[['A1',100],['A1',150]]);
 assert.deepEqual(e.resumo[1],e.historico);
 assert.equal(r.find(x=>x.id_inscricao==='I1').distancia_realizada,100);
 assert.equal(r.find(x=>x.id_inscricao==='I2').distancia_realizada,150);
 assert.deepEqual(e.writes,[['distancia',3],['resumo',3]]);
 e.registros[0].km=40;e.api.distance('A1');r=e.api.summary('A1');
 assert.equal(e.resumo[1][6],100);assert.equal(e.resumo[2][6],40);assert.equal(r[0].percentual_concluido,100);
 e.registros.length=0;e.api.distance('A1');e.api.summary('A1');assert.equal(e.resumo[1][6],100);assert.equal(e.resumo[2][6],0);
});
test('histórico ausente, duplicado ou divergente não ganha resumo inventado',()=>{
 for(const opt of [{ausente:true},{duplicado:true},{divergente:true}]){
  const e=fixture(opt),r=e.api.summary('A1');
  assert.equal(r.some(x=>x.id_inscricao==='I1'),false);assert.equal(r.find(x=>x.id_inscricao==='I2').distancia_realizada,150);
  assert.equal(e.writes.length,1);assert.equal(e.diagnosticos.length,1);
 }
});
test('estado indeterminado ou fechado também preserva distância e resumo',()=>{
 for(const estado of ['FECHADO_OPERACIONALMENTE','INDETERMINADO']){
  const e=fixture();e.vinculos[0].estado_operacional=estado;
  e.api.distance('A1');e.api.summary('A1');assert.deepEqual(e.resumo[1],e.historico);assert.equal(e.inscr[1][1],100);
 }
});
test('certificado existente pode ser consultado, emissão nova em protegido bloqueada',()=>{
 let gerados=0;
 function run(estado,url){
  const deps={certificadoBuscarContextoDesafio_:()=>({ok:true,status_usuario_desafio:'CONCLUIDO',meta_atingida:true,estado_operacional:estado,link_certificado_existente:url}),certificadoLerLinkPlanilha_:()=>url,certLinkValido_:v=>!!v,certificadoMontarExtrasImagem_:()=>({}),montarUrlDownloadPdfCertificado_:v=>v,gerarCertificadoDesafio_:()=>{gerados++;return {ok:true,url:'novo'}}};
  return new Function(...Object.keys(deps),extract(cert,'gerarOuObterCertificadoDesafio')+'\nreturn gerarOuObterCertificadoDesafio')(...Object.values(deps))({});
 }
 assert.equal(run('ARQUIVADO','existente').reused,true);assert.equal(run('ARQUIVADO','').code,'DESAFIO_PROTEGIDO');assert.equal(run('INDETERMINADO','').code,'DESAFIO_PROTEGIDO');assert.equal(gerados,0);
 assert.equal(run('EM_OPERACAO','').ok,true);assert.equal(gerados,1);
});
test('compilação dos serviços e proteções administrativas',()=>{
 for(const p of ['Utils.gs','RegistroService.gs','CertificadoService.gs','AdminCertificadoService.gs','CertificadoImagemService.gs'])new vm.Script(read(p),{filename:p});
 assert.match(read('AdminCertificadoService.gs'),/meuGiroEstadoOperacionalAtual_\(desafioConfirmado\)!=='EM_OPERACAO'/);
 assert.match(cert,/meuGiroEstadoOperacionalAtual_\(ctx.id_desafio\)!=='EM_OPERACAO'/);
 assert.match(read('CertificadoImagemService.gs'),/ctx.estado_operacional !== 'EM_OPERACAO'|ctx.estado_operacional!=='EM_OPERACAO'/);
 assert.match(read('CorteControladoMeuGiroResumo.gs'),/if\(mapaOperacional.configurado\)throw/);
});

test('imagem histórica só consulta pasta e arquivo existentes, sem criação ou mudança de compartilhamento',()=>{
 const source=read('CertificadoImagemService.gs');let writes=0,exists=true,folderExists=true;
 const deps={certificadoBuscarDadosVisuais_:()=>({nome_participante:'Teste'}),DriveApp:{getFolderById:()=>({getFoldersByName:()=>({hasNext:()=>folderExists,next:()=>{folderExists=false;return{}}})})},dgmbMeuGiroCertificadosFolderId_:()=> 'base',certificadoGetOuCriarPastaDesafio_:()=>{writes++;throw Error('escrita')},certificadoBuscarArquivoExistente_:()=>exists?{getId:()=> 'img',setSharing:()=>{writes++}}:null,montarUrlPublicaImagemCertificado_:v=>v,montarUrlDownloadImagemCertificado_:v=>v,montarLinkWhatsAppCertificado_:()=> 'link',dgmbMeuGiroCertificadoTemplateId_:()=>{writes++;throw Error('geração')}};
 const fn=new Function(...Object.keys(deps),extract(source,'gerarCertificadoImagem_')+'\nreturn gerarCertificadoImagem_')(...Object.values(deps));
 const ctx={id_desafio:'D1',id_inscricao:'I1',id_dgmb:'A1',estado_operacional:'ARQUIVADO'};
 assert.equal(fn(ctx).reused,true);folderExists=true;exists=false;assert.equal(fn(ctx).code,'DESAFIO_PROTEGIDO');
 assert.equal(fn(ctx).code,'DESAFIO_PROTEGIDO');assert.equal(writes,0);
});
test('reconciliação leve não tenta criar resumo arquivado ausente nem repetir recursivamente',()=>{
 assert.match(utils,/idInscricao && apto && meuGiroEstadoOperacional_\(contextoLista.estadoOperacional,idDesafio\)==='EM_OPERACAO'/);
 const s=extract(utils,'obterMeuGiroResumoAtualizadoLeve_');
 assert.doesNotMatch(s,/return obterMeuGiroResumoAtualizadoLeve_\(id\);/);
});
