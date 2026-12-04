'use strict';
const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm'),crypto=require('node:crypto');
const read=p=>fs.readFileSync('Meu Giro/'+p,'utf8'),source=read('HistoricoInscricaoService.gs')+'\n'+read('HistoricoRankingService.gs')+'\n'+read('RankingService.gs')+'\n'+read('FechamentoCoordenacaoLabService.gs');
const norm=v=>String(v==null?'':v).trim();
const headers=['ID_DESAFIO_LISTA','ID_INSCRICAO','ID_DGMB','LOTE','TOTAL_LOTE','CAPTURADO_EM','HASH','PAYLOAD_JSON'];
function env(){
 const cat=[['id_desafio_lista','Estado_Operacional'],['D1','EM_OPERACAO'],['D2','EM_OPERACAO']];
 const ins=[['id_inscricao','id_dgmb','id_desafio','distancia_realizada'],['I1','A1','D1',100],['I2','A2','D1',20],['I3','A1','D2',40]];
 const resumo=[['id_inscricao','id_dgmb','id_desafio','id_item_estoque','meta_km','distancia_realizada','percentual_concluido','status_apuracao'],['I1','A1','D1','',100,100,100,'CONCLUIDO'],['I2','A2','D1','',100,20,20,'STATUS_EM_ANALISE']];
 const km=[['id_dgmb','data_atividade','km','modalidade_esportiva'],['A1','2026-11-15',60,'CICLISMO'],['A1','2026-11-16',40,'CICLISMO'],['A1','2026-11-16',8,'CAMINHADA_CORRIDA'],['A1','2026-12-01',60,'CICLISMO'],['A2','2026-11-15',20,'CICLISMO']];
 const coord=[['ID_DESAFIO_LISTA','OPERACAO','PORTAL_ESTADO','MEU_GIRO_ESTADO','HASH_LOTE','TOTAL','INICIO','ACEITE_EM'],['D1','OP1','PREPARANDO','','','','2026-12-04T09:00:00Z','']];
 const hist=[headers.slice()],data={FECHAMENTO_COORDENACAO_LAB:coord,ListaDesafios:cat,dgmbDesafios:ins,MEU_GIRO_RESUMO:resumo,REGISTRO_KM:km,MEU_GIRO_HISTORICO_INSCRICAO:hist};
 let writes=0,locked=false,fixture=false,prod=false;
 const sheets=Object.fromEntries(Object.entries(data).map(([k,rows])=>[k,{getDataRange:()=>({getValues:()=>rows.map(r=>r.slice())}),getLastRow:()=>rows.length,getMaxRows:()=>100,getRange:(r,c,n,m)=>({setNumberFormat(){assert.equal(locked,true)},setValue(v){assert.equal(locked,true);if(k==='MEU_GIRO_HISTORICO_INSCRICAO')writes++;rows[r-1][c-1]=v;},setValues(v){assert.equal(locked,true);if(k==='MEU_GIRO_HISTORICO_INSCRICAO')writes++;v.forEach((x,i)=>{const target=rows[r-1+i]||(rows[r-1+i]=[]);x.forEach((y,j)=>target[c-1+j]=y)})}})}]));
 const ss={getSheetByName:n=>sheets[n]||null};
 const mapa=rows=>({configurado:true,estados:Object.fromEntries(rows.slice(1).map(r=>[r[0],r[1]]))});
 const deps={normalizarDataISO_:norm,parseLocalizedNumber_:v=>Number(v)||0,SHEETS:{LISTA_DESAFIOS:'ListaDesafios',DESAFIO:'dgmbDesafios',MEU_GIRO_RESUMO:'MEU_GIRO_RESUMO',REGISTRO_KM:'REGISTRO_KM'},normalizeText_:norm,normalizarDataISO_:norm,isDataIsoValida_:s=>/^\d{4}-\d{2}-\d{2}$/.test(s),meuGiroHojeBrasilISO_:()=> '2026-12-04',meuGiroModalidadeCanonica_:v=>v||'CICLISMO',meuGiroAtividadeNoVinculo_:(a,v)=>a.data_atividade>=v.periodo_inicio&&a.data_atividade<=v.periodo_fim&&a.modalidade_esportiva===v.modalidade_esportiva,calcularStatusMeuGiroPorPercentual_:p=>p>=100?'CONCLUIDO':'STATUS_EM_ANALISE',
 buildHeaderMap_:h=>Object.fromEntries(h.map((v,i)=>[v.toLowerCase(),i])),getOptionalColumnIndex_:(m,a)=>a.reduce((x,k)=>x>=0?x:(m[k]===undefined?-1:m[k]),-1),getIdDesafioColumnIndex_:m=>m.id_desafio,obterIdDesafioRegistro_:(r,i)=>r[i],meuGiroMapaEstadoOperacional_:mapa,meuGiroEstadoOperacional_:(m,i)=>m.estados[i]||'INDETERMINADO',
 obterVinculosDesafioUsuario_:a=>ins.slice(1).filter(r=>r[1]===a).map(r=>({id_inscricao:r[0],id_dgmb:a,id_desafio:r[2],id_item_estoque:'',nome_desafio:'Teste',periodo_inicio:'2026-11-01',periodo_fim:'2026-11-30',periodo_desafio:'2026-11',modalidade_esportiva:'CICLISMO',meta_km:100,status_usuario_desafio:a==='A1'?'CONCLUIDO':'NAO_CONCLUIDO',apto:true})),
 getRegistroKmColumnIndexes_:()=>({idxId:0,idxData:1,idxKm:2}),criarOpcoesRegistroKmReaproveitado_:(a,r)=>r,obterRegistrosKmUsuario_:(a,r)=>r.slice(1).filter(x=>x[0]===a).map(x=>({data_atividade:x[1],km:x[2],modalidade_esportiva:x[3]})),
 Utilities:{DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},computeDigest:(a,s)=>Array.from(crypto.createHash(a).update(s).digest())},
 getAllObjects_:()=>[{ID_DGMB:'A1',Nome:'Atleta 1'},{ID_DGMB:'A2',Nome:'Atleta 2'}],getSpreadsheet_:()=>ss,buildListaDesafiosContexto_:()=>({estadoOperacional:mapa(cat)}),Logger:{log(){}},
 PropertiesService:{getScriptProperties:()=>({getProperty:()=>fixture?'D1':null})},ScriptApp:{getScriptId:()=>prod?'PROD':'1N-10MQMYaq_91O75W_TFF837vPR6KfSDpJwVQJNS7776IwGo56NuppzG'},dgmbMeuGiroSpreadsheetId_:()=> '1ivfrue_toKUiopYq1Xlx4UR_yFrKHFpyIgVn19xqEUA',
 LockService:{getScriptLock:()=>({waitLock(){assert.equal(locked,false);locked=true},releaseLock(){locked=false}})},SpreadsheetApp:{flush(){}}};
 const ctx=vm.createContext(deps);vm.runInContext(source,ctx);
 ctx.rankingMG_criarIndiceCompetitivo_=()=>({por_inscricao:Object.fromEntries(ins.slice(1).map(r=>[r[1]+'|'+r[0],{id_inscricao:r[0],id_dgmb:r[1],id_desafio:r[2],tipo_desafio:'NORMAL',modalidade_esportiva:'CICLISMO',periodo_inicio:'2026-11-01',periodo_fim:'2026-11-30',meta_km:100,id_item_estoque:''}]))});
 return {ctx,ss,cat,ins,resumo,km,hist,coord,setFixture:v=>fixture=v,setProd:v=>prod=v,writes:()=>writes,locked:()=>locked};
}
test('fotografia confere resumo e separa inscrição, modalidade, janela e precisão',()=>{
 const e=env(),p=e.ctx.meuGiroHistoricoPlanejar_(e.ss,'D1');
 assert.equal(p.pronto,true);assert.equal(p.total,2);assert.equal(e.writes(),0);
 const a=JSON.parse(p.fotografias[0].json);assert.equal(a.distancia_realizada,100);assert.equal(a.ranking.total,1);assert.equal(a.ranking.posicao_usuario,1);assert.equal(a.atividades.length,2);assert.equal(a.atividades.some(r=>r.activity_id||r.chave_edicao),false);assert.equal(p.hashLote.length,64);
 e.km[1][2]=61;assert.equal(e.ctx.meuGiroHistoricoPlanejar_(e.ss,'D1').pronto,false);
});
test('ausência ou duplicidade de resumo/identidade impede fotografia integral',()=>{
 for(const mudar of [e=>e.resumo.splice(1,1),e=>e.resumo.push(e.resumo[1].slice()),e=>e.ins.push(e.ins[1].slice()),e=>e.ins[1][3]=99]){
  const e=env();mudar(e);assert.equal(e.ctx.meuGiroHistoricoPlanejar_(e.ss,'D1').pronto,false);assert.equal(e.writes(),0);
 }
});
test('gravação privada exige fixture, hash vigente e não sobrescreve fotografia',()=>{
 const e=env(),p=e.ctx.meuGiroHistoricoPlanejar_(e.ss,'D1');
 assert.throws(()=>e.ctx.meuGiroHistoricoGravarFixture_('D1',p.hashLote,'OP1'),/restrita/);
 e.setFixture(true);e.setProd(true);assert.throws(()=>e.ctx.meuGiroHistoricoGravarFixture_('D1',p.hashLote,'OP1'),/restrita/);e.setProd(false);
 assert.throws(()=>e.ctx.meuGiroHistoricoGravarFixture_('D1','stale','OP1'),/alterada/);assert.equal(e.writes(),0);
 assert.equal(e.ctx.meuGiroHistoricoGravarFixture_('D1',p.hashLote,'OP1').total,2);assert.equal(e.writes(),1);
 assert.equal(e.ctx.meuGiroHistoricoGravarFixture_('D1',p.hashLote,'OP1').reutilizada,true);assert.equal(e.writes(),1);assert.equal(e.locked(),false);
});
test('lote incompleto, adulterado ou de identidade divergente não é aceito',()=>{
 for(const mudar of [e=>e.hist.pop(),e=>e.hist[1][7]+=' ',e=>e.hist[1][2]='A9',e=>e.hist[2][1]=e.hist[1][1]]){
  const e=env();e.setFixture(true);const p=e.ctx.meuGiroHistoricoPlanejar_(e.ss,'D1');e.ctx.meuGiroHistoricoGravarFixture_('D1',p.hashLote,'OP1');mudar(e);
  assert.throws(()=>e.ctx.meuGiroHistoricoConsulta_(e.ss,'D1'));assert.equal(e.writes(),1);
 }
});
test('painel protegido usa fotografia; aberto usa dados atuais; foto não se converte em atividade editável',()=>{
 const e=env(),item={id_inscricao:'I1',id_dgmb:'A1',id_desafio:'D1',id_item_estoque:'',distancia_realizada:999,status_usuario_desafio:'NAO_CONCLUIDO'};
 e.setFixture(true);const p=e.ctx.meuGiroHistoricoPlanejar_(e.ss,'D1');e.ctx.meuGiroHistoricoGravarFixture_('D1',p.hashLote,'OP1');
 e.cat[1][1]='ARQUIVADO';e.km[1][2]=5;
 const out=e.ctx.meuGiroHistoricoAplicarPainel_([item,{...item,id_inscricao:'I3',id_desafio:'D2'}],'A1');
 assert.equal(out[0].distancia_realizada,100);assert.equal(out[0].historico_atividades[0].km,60);assert.equal(out[0].status_usuario_desafio,'NAO_CONCLUIDO');
 assert.equal(out[1].distancia_realizada,999);assert.equal(out[1].estado_operacional,'EM_OPERACAO');
 const script=read('Script.html');const f=script.slice(script.indexOf('function filtrarAtividadesPorPeriodoDesafio('),script.indexOf('\nfunction getDesafioPainelPorChave'));
 const filter=new Function(f+'\nreturn filtrarAtividadesPorPeriodoDesafio')();
 assert.equal(filter([{data:'2026-11-15',km:5}],out[0]).items[0].km,60);
 const a=script.indexOf('function obterAtividadesReaisUltimaPainel_('),b=script.indexOf('\nfunction renderUltimaAtividadePainel',a);
 const personal=new Function(script.slice(a,b)+'\nreturn obterAtividadesReaisUltimaPainel_')();
 assert.deepEqual(personal({atividades_historicas:true,atividades:out[0].historico_atividades},{atividades:[]}),[]);
});
test('fotografia ausente não usa atividades atuais como se fossem históricas',()=>{
 const e=env();e.cat[1][1]='FECHADO_OPERACIONALMENTE';
 const out=e.ctx.meuGiroHistoricoAplicarPainel_([{id_inscricao:'I1',id_dgmb:'A1',id_desafio:'D1'}],'A1')[0];
 assert.equal(out.historico_atividades_disponivel,false);
 const script=read('Script.html'),a=script.indexOf('function filtrarAtividadesPorPeriodoDesafio('),b=script.indexOf('\nfunction getDesafioPainelPorChave',a);
 const filter=new Function(script.slice(a,b)+'\nreturn filtrarAtividadesPorPeriodoDesafio')();
 const r=filter([{data:'2026-11-15',km:100}],out);assert.equal(r.items.length,0);assert.equal(r.erro_periodo,true);
});
test('serviços e interface compilam e painel inicial e leve usam a mesma fotografia',()=>{
 new vm.Script(source);new vm.Script(read('PainelService.gs'));new vm.Script(read('Script.html').replace(/^\s*<script>\s*/,'').replace(/\s*<\/script>\s*$/,''));
 assert.equal((read('PainelService.gs').match(/meuGiroHistoricoAplicarPainel_\(desafio.desafios \|\| \[\],id\)/g)||[]).length,2);
});

test('ranking histórico mantém classificação, inclusive quando resumo atual e nomes mudam',()=>{
 const e=env();e.setFixture(true);const p=e.ctx.meuGiroHistoricoPlanejar_(e.ss,'D1');assert.equal(p.pronto,true);
 e.ctx.meuGiroHistoricoGravarFixture_('D1',p.hashLote,'OP1');e.cat[1][1]='ARQUIVADO';e.resumo[1][5]=5;
 e.ctx.meuGiroEstadoOperacionalAtual_=id=>e.cat.find(x=>x[0]===id)[1];
 const r=e.ctx.getRanking('A1','D1','','I1');assert.equal(r.historico,true);assert.equal(r.data[0].distancia_realizada,100);assert.equal(r.posicao_usuario,1);
 assert.equal(e.ctx.getRanking('A2','D1','','I1').ok,false);assert.equal(e.ctx.getRanking('A1','D1','','').ok,false);
 const nao=e.ctx.getRanking('A2','D1','','I2');assert.equal(nao.historico,true);assert.equal(nao.posicao_usuario,0);
 e.hist[1][7]+=' ';assert.equal(e.ctx.getRanking('A1','D1','','I1').ok,false);
});

test('coordenação exige operação, bloqueia gravações depois de aceite e não reabre na falha',()=>{
 const e=env();e.setFixture(true);const p=e.ctx.meuGiroHistoricoPlanejar_(e.ss,'D1');
 assert.equal(e.ctx.meuGiroCoordenacaoBloqueia_('D1',false),false);
 assert.equal(e.ctx.meuGiroCoordenacaoBloqueia_('D1',true),true);
 assert.throws(()=>e.ctx.meuGiroHistoricoGravarFixture_('D1',p.hashLote,'ERRADA'),/não confirmada/);
 assert.equal(e.coord[1][3],'');assert.equal(e.writes(),0);
 e.ctx.meuGiroHistoricoGravarFixture_('D1',p.hashLote,'OP1');
 assert.equal(e.coord[1][3],'PRONTO');assert.equal(e.coord[1][4],p.hashLote);assert.equal(e.ctx.meuGiroCoordenacaoBloqueia_('D1',false),true);
 assert.equal(e.ctx.meuGiroCoordenacaoBloqueia_('D2',false),false);
 e.setFixture(false);assert.equal(e.ctx.meuGiroCoordenacaoBloqueia_('D1',false),true);
 const f=env();f.setFixture(true);f.coord[1][3]='CAPTURANDO';
 assert.throws(()=>f.ctx.meuGiroHistoricoGravarFixture_('D1',p.hashLote,'OP1'),/conciliação/);
 assert.equal(f.ctx.meuGiroCoordenacaoBloqueia_('D1',false),true);assert.equal(f.writes(),0);
});

test('entrada privada de editor usa operação persistida e repete sem sobrescrever',()=>{
 const e=env();e.setFixture(true);const r=e.ctx.meuGiroHistoricoPrepararFixtureEditor_();assert.equal(r.status,'OK');assert.equal(e.coord[1][3],'PRONTO');
 assert.equal(e.ctx.meuGiroHistoricoPrepararFixtureEditor_().reutilizada,true);assert.equal(e.writes(),1);
});
