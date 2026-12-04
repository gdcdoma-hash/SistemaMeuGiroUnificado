# Contrato de fechamento coordenado — Portal Giro / Meu Giro

Checkpoint 04/12/2026. Experimental. Não autoriza deploy, ativação de coluna em base real, nem gatilho.

## Implementado
- Portal PR #505 / Meu Giro PR #313, rascunhos.
- Estado_Operacional é separado de Status e da janela de inscrição. ID_DESAFIO_LISTA precisa ser único; duplicidade é indeterminada.
- Fotografia v1 por ID_INSCRICAO em MEU_GIRO_HISTORICO_INSCRICAO: ID_DESAFIO_LISTA, ID_INSCRICAO, ID_DGMB, LOTE, TOTAL_LOTE, CAPTURADO_EM, HASH, PAYLOAD_JSON. JSON contém identidade, período, modalidade, meta, distância, percentual, apuração, situação administrativa no momento, atividades (data/KM/modalidade sem chave editável). SHA-256 do JSON e do conjunto ordenado de pares ID_INSCRICAO/hash. Hash detecta divergências acidentais; não prova autenticidade contra edição privilegiada da planilha.
- Preparação usa as rotinas canônicas de vínculo e atividade. Recusa identidade ambígua, resumo inexistente/duplicado, período não encerrado e divergências de soma, meta, distância, apuração. Não cria coluna ou aba; limite de 45.000 caracteres por payload; limite excedido requer armazenamento alternativo, nunca truncamento.
- Gravação experimental privada exclusivamente no script DEV e base LAB identificados, com ID de fixture autorizado explicitamente, hash esperado e ScriptLock do Meu Giro. Não sobrescrever fotografia existente; retorno incerto exige conciliação. Não foi executada contra planilha real.
- Portal confere lote, identidade/cobertura e valores da inscrição e resumo no fechamento experimental. Hash informado na prévia e revalidado. Arquivamento posterior preserva a fotografia original mesmo depois de correção excepcional auditada de situação; não substitui a situação administrativa corrente. Não reabre desafio.
- Painel inicial e leve consultam fotografia de inscrição protegida, sem fallback para atividades pessoais atuais. Fotografia ausente/ambígua mostra indisponibilidade do histórico detalhado. A lista pessoal vazia permanece vazia. Sem alteração do formato do registro pessoal.
- CI selecionada Meu Giro: 49/49, run 47308603468; Portal: 73/73, run 47308723912.

## Protocolo definitivo proposto — ainda não implementado
O ScriptLock de um GAS não protege o outro. Uma fotografia pronta e a conferência de totais no Portal não impedem uma edição concorrente de atividade com o mesmo total e datas distintas. Não habilitar o fechamento real com a solução experimental.

1. Identificar a autoridade de fechamento e todos os escritores da base compartilhada (inclusive manutenção, certificados, expiração legada, importações e edições diretas). A arquitetura proposta é uma preparação cercada por uma barreira persistente, reconhecida por cada escritor e registrada com ID de operação/versão; não depender de cache, TTL ou apenas de verificações da tela.
2. Sob o lock local do Portal, bloquear novas mutações daquela edição após conferir pendências e registrar PREPARANDO em registro de coordenação separado do Estado_Operacional. Não bloquear indiscriminadamente o histórico pessoal e as demais inscrições.
3. Sob o lock do Meu Giro, confirmar a barreira, drenar operações em trânsito, conferir identidade, reconciliar resultados e capturar fotografia das atividades + ranking. Os escritores de resultados derivados devem reconhecer a barreira antes de gravar. Atividades compartilhadas de outro desafio podem continuar após captura se não alterarem a fotografia, não a lista pessoal. Certificados precisam de regra de consulta/geração consistente durante preparação.
4. Registrar aceite dos dois sistemas com o mesmo ID de operação e digest do lote. Validar em leitura fresca a versão, cobertura, contagem, ausência de novas pendências, entrega de medalhas e consistência. O Portal confirma Estado_Operacional somente após os aceites; repetir a mesma confirmação deve ser idempotente.
5. Se falhar ou houver expiração, não fechar nem reabrir automaticamente. Conciliação explícita do estado, com motivo, auditoria e autorização antes de liberar barreira. Uma fotografia preparada que não foi publicada deve ficar identificada como tentativa, não como versão oficial. A v1 experimental não possui gestão de tentativas/revisões; isso precisa ser desenvolvido antes de produção.
6. Arquivamento posterior consulta somente a versão publicada e preserva exceções administrativas registradas separadamente. Backups, proteção de planilhas e restauração testada obrigatórios.

## Ranking e certificados
O ranking competitivo atual usa atributos da inscrição e do catálogo e pode abranger desafios compatíveis de períodos/modalidades sobrepostos. Preservar MEU_GIRO_RESUMO não congela a classificação. Antes de fechar uma edição, capturar a classificação conforme algoritmo existente, identificando grupo competitivo, inscrições, posição, métricas e versão, e usar a classificação publicada no histórico. Não presumir que um grupo de uma edição é o grupo competitivo inteiro. Não misturar dados atuais e históricos nem alterar a visibilidade/autorização vigente. Conferir acesso a PDFs/imagens emitidos e política de emissão antes do fechamento.

## Homologação
Fixtures isoladas: mesma atividade conta em dois desafios, depois edição ou exclusão; inscrição por prazo atravessando meses; modalidades distintas; ausência/duplicidade de resumo; hash divergente; alteração de dados depois da captura; falta de aceite; corrida entre projetos; timeout e recuperação; ranking competitivo com grupos sobrepostos; correção excepcional após fechamento; reabertura não autorizada. Nenhum caso deve modificar dados reais. Confirmar e comparar editor GAS LAB/PROD com Git antes de integração seletiva. Ambos os PRs ficam rascunhos até validação e cobertura integral.
