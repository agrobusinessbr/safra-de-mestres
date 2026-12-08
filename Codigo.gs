/** @OnlyCurrentDoc */
/* SAFRA DE MESTRES: servidor na Planilha Google
   1. Na planilha: Extensões > Apps Script. Apague o que estiver lá e cole este arquivo inteiro.
   2. Escolha a função "instalar" e clique em Executar. Autorize. As abas são criadas sozinhas.
   3. Implantar > Nova implantação > App da Web. Executar como: Eu. Quem pode acessar: Qualquer pessoa.
   4. Copie a URL que termina em /exec e cole em API_URL no index.html.
   Não compartilhe a planilha. */

var ABAS = {
  JOGADORES: ['ID', 'Apelido', 'Chave', 'Criado em', 'Ocultar (x)', 'Pontos', 'Título', 'Medalhas', 'Progresso'],
  RANKING: ['Posição', 'Apelido', 'Pontos', 'Título', 'Medalhas'],
  PARTIDAS: ['Data', 'ID', 'Apelido', 'Tipo', 'Fase', 'Nível', 'Acertos', 'Pontos da partida', 'Total'],
  FASES: ['n', 'nome', 'cultura'],
  CARTAS: ['id', 'nome', 'cat', 'icone', 'e', 'c', 'i', 'v', 'alvo', 'desc'],
  DESAFIOS: ['id', 'fase', 'cultura', 'classe', 'nome', 'agente', 'estadio', 'gravidade', 'sintomas', 'condicoes', 'certa', 'parcial', 'erradas', 'dica', 'exp', 'arte']
};

function aba(n) { return SpreadsheetApp.getActive().getSheetByName(n); }

function instalar() {
  var ss = SpreadsheetApp.getActive(), props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SEGREDO')) props.setProperty('SEGREDO', Utilities.getUuid() + Utilities.getUuid());
  Object.keys(ABAS).forEach(function (n) {
    var s = ss.getSheetByName(n), cab = ABAS[n];
    if (s) return; // nunca apaga o que já existe
    s = ss.insertSheet(n);
    if (n === 'JOGADORES') s.getRange('A:C').setNumberFormat('@');
    if (n === 'RANKING') s.getRange('B:B').setNumberFormat('@');
    if (n === 'PARTIDAS') s.getRange('B:C').setNumberFormat('@');
    if (n === 'CARTAS' || n === 'DESAFIOS') s.getRange(1, 1, s.getMaxRows(), cab.length).setNumberFormat('@');
    s.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#263D2D').setFontColor('#E4B83F');
    s.setFrozenRows(1);
    var dados = SEMENTE[n.toLowerCase()];
    if (dados) s.getRange(2, 1, dados.length, cab.length).setValues(dados.map(function (o) { return cab.map(function (k) { return o[k]; }); }));
  });
}

function ler(n) {
  var v = aba(n).getDataRange().getValues(), cab = v.shift();
  return v.filter(function (l) { return String(l[0]).trim() !== ''; }).map(function (l) {
    var o = {}; cab.forEach(function (k, i) { o[k] = String(l[i]).trim(); }); return o;
  });
}
function conteudo() {
  var c = { fases: ler('FASES'), cartas: ler('CARTAS'), desafios: ler('DESAFIOS') };
  c.fases.forEach(function (f) { f.n = Number(f.n); });
  c.cartas.forEach(function (x) { ['e', 'c', 'i', 'v'].forEach(function (k) { x[k] = Number(x[k]); }); });
  c.desafios.forEach(function (d) { d.fase = Number(d.fase); });
  return c;
}
function hoje() { return Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd'); }
function assinar(t) {
  var b = Utilities.computeHmacSha256Signature(t, PropertiesService.getScriptProperties().getProperty('SEGREDO'), Utilities.Charset.UTF_8);
  return Utilities.base64EncodeWebSafe(b);
}
function jogadores() { return aba('JOGADORES').getDataRange().getValues(); }
function achar(v, col, valor) {
  for (var i = 1; i < v.length; i++) if (String(v[i][col]).toLowerCase() === String(valor).toLowerCase()) return i;
  return -1;
}
function gravarLinha(s, linha) {
  var n = s.getLastRow() + 1;
  if (n > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 500);
  s.getRange(n, 1, 1, linha.length).setValues([linha]);
}
function classificar(v) {
  return v.slice(1).filter(function (l) { return l[0] && !String(l[4]).trim() && Number(l[5]) > 0; })
    .sort(function (a, b) { return b[5] - a[5]; })
    .map(function (l, i) { return { pos: i + 1, apelido: String(l[1]), pontos: Number(l[5]), titulo: String(l[6]), medalhas: Number(l[7]) }; });
}

function entrar(q) {
  var ap = String(q.apelido || '').trim(), nasc = String(q.nascimento || '');
  if (!/^[A-Za-zÀ-ÿ0-9][A-Za-zÀ-ÿ0-9 _.-]{2,15}$/.test(ap) || !/^\d{4}-\d\d-\d\d$/.test(nasc)) return { erro: 'Confira o apelido e a data.' };
  var cache = CacheService.getScriptCache(), k = 'f' + assinar(ap.toLowerCase()).slice(0, 40), falhas = Number(cache.get(k) || 0);
  if (falhas >= 6) return { erro: 'Muitas tentativas. Espere 15 minutos.' };
  // A data não é gravada: só este código, que depende do segredo guardado fora da planilha
  var chave = assinar('chave|' + ap.toLowerCase() + '|' + nasc), v = jogadores(), i = achar(v, 1, ap), s = aba('JOGADORES');
  if (i < 0) {
    if (!q.criar) return { novo: true };
    var id = Utilities.getUuid().slice(0, 13), p = novoProgresso();
    gravarLinha(s, [id, ap, chave, new Date(), '', 0, TITULOS[0][1], 0, JSON.stringify(p)]);
    return { token: id + '.' + assinar('token|' + id + '|' + chave), apelido: ap, p: p };
  }
  // Chave vazia: você apagou a célula para o jogador cadastrar outra data
  if (!v[i][2]) s.getRange(i + 1, 3).setValue(chave);
  else if (String(v[i][2]) !== chave) { cache.put(k, String(falhas + 1), 900); return { erro: 'Esse apelido já tem dono e a data não confere.' }; }
  return { token: v[i][0] + '.' + assinar('token|' + v[i][0] + '|' + chave), apelido: String(v[i][1]), p: JSON.parse(v[i][8]) };
}
function autenticar(v, token) {
  var id = String(token || '').split('.')[0], i = achar(v, 0, id);
  return i > 0 && v[i][2] && token === id + '.' + assinar('token|' + id + '|' + v[i][2]) ? i : -1;
}
function partida(q) {
  var v = jogadores(), i = autenticar(v, q.token);
  if (i < 0) return { erro: 'Entre de novo.', sair: true };
  var cont = conteudo(), p = JSON.parse(v[i][8]), r = aplicar(p, q.sub || {}, cont, hoje());
  if (r.erro) return { recusada: r.erro, p: p };
  var t = total(p), tit = titulos(t).pop(), med = medalhas(p, cont).filter(function (m) { return m.ok; }).length;
  aba('JOGADORES').getRange(i + 1, 6, 1, 4).setValues([[t, tit, med, JSON.stringify(p)]]);
  v[i][5] = t; v[i][6] = tit; v[i][7] = med;
  gravarLinha(aba('PARTIDAS'), [new Date(), v[i][0], v[i][1], q.sub.tipo === 'dia' ? 'dia' : 'fase', Number(q.sub.fase) || '', q.sub.tipo === 'dia' ? '' : Number(q.sub.nivel) + 1, r.ok, r.pts, t]);
  var rk = classificar(v).slice(0, 500).map(function (x) { return [x.pos, x.apelido, x.pontos, x.titulo, x.medalhas]; }), s = aba('RANKING');
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 5).clearContent();
  if (rk.length) s.getRange(2, 1, rk.length, 5).setValues(rk);
  return { p: p };
}

function doPost(e) {
  var r, trava = null;
  try {
    var q = JSON.parse(e.postData.contents);
    if (q.acao === 'conteudo') r = { conteudo: conteudo(), hoje: hoje() };
    else if (q.acao === 'ranking') r = { ranking: classificar(jogadores()).slice(0, 500) };
    else {
      trava = LockService.getScriptLock(); trava.waitLock(20000);
      r = q.acao === 'entrar' ? entrar(q) : q.acao === 'partida' ? partida(q) : { erro: 'Ação desconhecida.' };
      SpreadsheetApp.flush();
    }
  } catch (x) { console.error(x); r = { erro: 'O servidor está ocupado. Tente de novo.', falha: true }; }
  finally { if (trava) trava.releaseLock(); }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() { return ContentService.createTextOutput('Safra de Mestres: servidor no ar.'); }

// Regras do jogo: o mesmo código roda no navegador e no Apps Script
var TITULOS = [[0, 'Aprendiz do Agro'], [501, 'Técnico de Campo'], [1501, 'Especialista Agro'], [3001, 'Mestre da Lavoura'], [5001, 'Lenda do Agro']];
function lista(s) { return String(s || '').split(',').map(function (x) { return x.trim(); }).filter(String); }
function novoProgresso() { return { d: {}, s: {}, u: {}, dia: { ult: '', n: 0, seq: 0, pts: 0 } }; }
function nota(des, carta, dica) {
  if (lista(des.certa).indexOf(carta) >= 0) return dica ? 70 : 100;
  return lista(des.parcial).indexOf(carta) >= 0 ? 40 : 0;
}
function desafioDoDia(cont, hoje) {
  var n = Math.floor(Date.parse(hoje + 'T12:00:00Z') / 864e5), t = cont.desafios.length;
  return cont.desafios[(n * 17) % t];
}
function daFase(cont, f) { return cont.desafios.filter(function (d) { return d.fase == f; }); }
function acertos(p, cont, f, nv) { return daFase(cont, f).filter(function (d) { return ((p.d[d.id] || [])[nv] || 0) >= 70; }).length; }
function minimo(cont, f) { return Math.min(3, daFase(cont, f).length); }
function liberada(p, cont, f, nv) {
  if (nv > 0) return liberada(p, cont, f, 0) && acertos(p, cont, f, nv - 1) >= minimo(cont, f);
  var i = cont.fases.map(function (x) { return x.n; }).indexOf(f);
  return i === 0 || (i > 0 && acertos(p, cont, cont.fases[i - 1].n, 0) >= minimo(cont, cont.fases[i - 1].n));
}
// Aplica uma partida. Repetir a fase só melhora a melhor nota, nunca soma de novo.
function aplicar(p, sub, cont, hoje) {
  var pts = 0, ok = 0, vistos = {};
  if (sub.tipo === 'dia') {
    var dd = desafioDoDia(cont, hoje), r = (sub.respostas || [])[0];
    if (!r || r.p !== dd.id || p.dia.ult === hoje) return { erro: 'Desafio do dia já respondido ou vencido.' };
    pts = nota(dd, r.c, r.d);
    var ontem = new Date(Date.parse(hoje + 'T12:00:00Z') - 864e5).toISOString().slice(0, 10);
    p.dia = { ult: hoje, n: p.dia.n + 1, seq: p.dia.ult === ontem ? p.dia.seq + 1 : 1, pts: p.dia.pts + pts };
    revelar(p, dd, r.c, pts);
    return { pts: pts, ok: pts >= 70 ? 1 : 0 };
  }
  var f = Number(sub.fase), nv = Number(sub.nivel);
  if ([0, 1, 2].indexOf(nv) < 0 || !liberada(p, cont, f, nv)) return { erro: 'Fase ainda bloqueada.' };
  var fase = daFase(cont, f), rs = (sub.respostas || []).slice(0, 5);
  rs.forEach(function (r) {
    var des = fase.filter(function (d) { return d.id === r.p; })[0];
    if (!des || vistos[r.p]) return;
    vistos[r.p] = 1;
    var n = nota(des, r.c, r.d), b = p.d[r.p] || [0, 0, 0];
    pts += n; if (n >= 70) ok++; revelar(p, des, r.c, n);
    b[nv] = Math.max(b[nv] || 0, n); p.d[r.p] = b;
  });
  if (ok === 5) { p.s[f + '-' + nv] = 1; pts += 100; }
  return { pts: pts, ok: ok };
}
function total(p) {
  var t = p.dia.pts + 100 * Object.keys(p.s).length;
  Object.keys(p.d).forEach(function (k) { p.d[k].forEach(function (n) { t += n; }); });
  return t;
}
function titulos(pts) { return TITULOS.filter(function (t) { return pts >= t[0]; }).map(function (t) { return t[1]; }); }
function medalhas(p, cont) {
  function ac(filtro, nv) {
    var l = cont.desafios.filter(filtro), n = l.filter(function (d) { var b = p.d[d.id] || []; return nv == null ? Math.max(b[0] || 0, b[1] || 0, b[2] || 0) >= 70 : (b[nv] || 0) >= 70; }).length;
    return [n, l.length];
  }
  var cat = {}; cont.cartas.forEach(function (c) { cat[c.id] = c.cat; });
  var usadas = Object.keys(p.u), bio = usadas.filter(function (c) { return cat[c] === 'Biológico'; }).length;
  function campo(k, v) { return function (d) { return v.indexOf(d[k]) >= 0; }; }
  var todos = function () { return true; }, seqs = Object.keys(p.s);
  return [
    ['Primeiros passos', 'Acerte o primeiro desafio', ac(todos)[0], 1],
    ['Sequência de ouro', 'Acerte 5 de 5 em uma fase', seqs.length, 1],
    ['Mestre da Soja', 'Acerte todos os desafios de soja'].concat(ac(campo('cultura', ['soja']))),
    ['Especialista em Milho', 'Acerte todos os desafios de milho'].concat(ac(campo('cultura', ['milho']))),
    ['Doutor das Doenças', 'Acerte todas as doenças'].concat(ac(campo('classe', ['Doença']))),
    ['Caçador de Pragas', 'Acerte todas as pragas'].concat(ac(campo('classe', ['Praga']))),
    ['Lavoura no Limpo', 'Acerte todas as plantas daninhas'].concat(ac(campo('classe', ['Planta daninha']))),
    ['Pé no Chão', 'Acerte nutrição, solo e nematoides'].concat(ac(campo('classe', ['Nutrição', 'Solo', 'Nematoide']))),
    ['Guardião do Biológico', 'Desbloqueie 8 cartas biológicas', bio, 8],
    ['Colecionador', 'Desbloqueie 20 cartas', usadas.length, 20],
    ['Olho Clínico', 'Acerte 15 no nível intermediário', ac(todos, 1)[0], 15],
    ['Diagnóstico Fino', 'Acerte 15 no nível especialista', ac(todos, 2)[0], 15],
    ['Colheita Cheia', 'Faça 5 de 5 em 12 etapas', seqs.length, 12],
    ['Presença no Campo', 'Responda 7 desafios do dia', p.dia.n, 7],
    ['Safra Completa', 'Acerte tudo no nível especialista'].concat(ac(todos, 2))
  ].map(function (m) { return { nome: m[0], como: m[1], tem: Math.min(m[2], m[3]), meta: m[3], ok: m[3] > 0 && m[2] >= m[3] }; });
}
// Acerto revela a carta certa e a que ajuda; resposta parcial revela só a escolhida
function revelar(p, des, carta, n) {
  if (n >= 40) p.u[carta] = 1;
  if (n >= 70) lista(des.parcial).forEach(function (c) { p.u[c] = 1; });
}

// Conteúdo inicial: usado só na instalação. Depois, edite direto nas abas da planilha.
var SEMENTE = {"fases":[{"n":1,"nome":"Primeiros passos na soja","cultura":"soja"},
{"n":2,"nome":"Milho em desenvolvimento","cultura":"milho"},
{"n":3,"nome":"Soja protegida","cultura":"soja"},
{"n":4,"nome":"Milho protegido","cultura":"milho"},
{"n":5,"nome":"Raiz e solo","cultura":"soja"},
{"n":6,"nome":"Mato e resistência","cultura":"milho"},
{"n":7,"nome":"Manejo integrado","cultura":"soja"},
{"n":8,"nome":"Especialista agro","cultura":"milho"}],"cartas":[{"id":"F1","nome":"Fungicida em mistura com multissítio","cat":"Químico","icone":"frasco","e":92,"c":70,"i":45,"v":80,"alvo":"Ferrugem e doenças foliares da soja","desc":"Junta fungicidas de sítio específico com um protetor multissítio. Serve para doenças de folha da soja e ajuda a segurar a resistência."},
{"id":"F2","nome":"Fungicida específico para mofo-branco","cat":"Químico","icone":"frasco","e":85,"c":88,"i":45,"v":70,"alvo":"Mofo na floração da soja","desc":"Age sobre Sclerotinia e precisa chegar às flores e ao baixeiro, do início da floração em diante."},
{"id":"F3","nome":"Fungicida foliar para milho","cat":"Químico","icone":"frasco","e":86,"c":60,"i":45,"v":75,"alvo":"Manchas e ferrugens do milho","desc":"Protege as folhas do milho contra fungos. Rende mais antes ou logo no início dos sintomas."},
{"id":"F4","nome":"Fungicida no tratamento de sementes","cat":"Químico","icone":"semente","e":78,"c":25,"i":25,"v":70,"alvo":"Fungos da semente e do solo","desc":"Protege a semente e a plântula nos primeiros dias. Não alcança doença de folha em planta adulta."},
{"id":"F5","nome":"Tratamento de sementes para oomicetos","cat":"Químico","icone":"semente","e":74,"c":35,"i":25,"v":70,"alvo":"Phytophthora e Pythium","desc":"Princípio ativo próprio para oomicetos, que não são fungos verdadeiros. Protege só a fase inicial."},
{"id":"I1","nome":"Inseticida para percevejos","cat":"Químico","icone":"frasco","e":85,"c":50,"i":65,"v":88,"alvo":"Percevejos sugadores","desc":"Combina ação de contato e sistêmica contra sugadores. Só compensa quando o nível de controle é atingido."},
{"id":"I2","nome":"Inseticida seletivo para lagartas","cat":"Químico","icone":"frasco","e":90,"c":65,"i":30,"v":75,"alvo":"Lagartas em folhas e cartucho","desc":"Mira nas lagartas e poupa boa parte dos inimigos naturais. Funciona melhor em lagartas pequenas."},
{"id":"I3","nome":"Inseticida para cigarrinha","cat":"Químico","icone":"frasco","e":72,"c":55,"i":60,"v":88,"alvo":"Cigarrinha no milho novo","desc":"Reduz a população do inseto nos estádios iniciais, quando a infecção causa mais prejuízo. Não cura planta doente."},
{"id":"I4","nome":"Inseticida no tratamento de sementes","cat":"Químico","icone":"semente","e":80,"c":40,"i":40,"v":80,"alvo":"Sugadores e pragas iniciais","desc":"Protege a plântula nas primeiras semanas. Depois disso o efeito acaba."},
{"id":"I5","nome":"Inseticida para ninfas de mosca-branca","cat":"Químico","icone":"frasco","e":84,"c":72,"i":40,"v":60,"alvo":"Ninfas no baixeiro","desc":"Regulador de crescimento que interrompe o ciclo das ninfas. Precisa chegar à face de baixo da folha."},
{"id":"I6","nome":"Acaricida","cat":"Químico","icone":"frasco","e":86,"c":60,"i":45,"v":75,"alvo":"Ácaros","desc":"Ácaro não é inseto: pede produto próprio e boa cobertura na face de baixo da folha."},
{"id":"I8","nome":"Inseticida no sulco de semeadura","cat":"Químico","icone":"solo","e":80,"c":60,"i":60,"v":75,"alvo":"Pragas de solo","desc":"Protege a região da raiz desde o plantio. Depois da lavoura formada, não há como posicionar."},
{"id":"I9","nome":"Piretroide de amplo espectro","cat":"Químico","icone":"frasco","e":60,"c":20,"i":85,"v":92,"alvo":"Vários insetos","desc":"Barato e de choque, mas elimina inimigos naturais e pode favorecer surtos de ácaros e de outras pragas."},
{"id":"H1","nome":"Herbicida pré-emergente","cat":"Químico","icone":"herbicida","e":86,"c":50,"i":50,"v":60,"alvo":"Sementes de mato germinando","desc":"Forma uma barreira no solo contra o mato que ainda vai nascer. Não controla planta já estabelecida."},
{"id":"H2","nome":"Graminicida pós-emergente","cat":"Químico","icone":"herbicida","e":88,"c":48,"i":40,"v":65,"alvo":"Gramíneas dentro da soja","desc":"Controla gramíneas e é seletivo para a soja. Milho também é gramínea, então não resiste."},
{"id":"H3","nome":"Dessecação antecipada para folhas largas","cat":"Químico","icone":"herbicida","e":85,"c":60,"i":55,"v":70,"alvo":"Folhas largas antes do plantio","desc":"Aplicações sequenciais na entressafra, com mecanismos de ação diferentes e mato ainda pequeno."},
{"id":"H4","nome":"Herbicida seletivo para milho","cat":"Químico","icone":"herbicida","e":88,"c":50,"i":55,"v":75,"alvo":"Mato pequeno dentro do milho","desc":"Mistura de mecanismos seletiva para o milho. Aplicada sobre a soja, causa dano grave."},
{"id":"B1","nome":"Baculovírus da lagarta-da-soja","cat":"Biológico","icone":"virus","e":82,"c":22,"i":5,"v":40,"alvo":"Lagarta-da-soja pequena","desc":"Vírus específico de Anticarsia gemmatalis. A lagarta precisa comer a folha tratada e ainda ser pequena."},
{"id":"B3","nome":"Vespinha Trichogramma","cat":"Biológico","icone":"vespa","e":78,"c":40,"i":3,"v":45,"alvo":"Ovos de mariposas","desc":"Parasita os ovos antes de a lagarta nascer. Solta-se quando a armadilha acusa a chegada das mariposas."},
{"id":"B4","nome":"Vespinha Telenomus podisi","cat":"Biológico","icone":"vespa","e":76,"c":42,"i":3,"v":40,"alvo":"Ovos de percevejo","desc":"Parasita ovos de percevejo. É ferramenta para o início da infestação e não mata adultos."},
{"id":"B5","nome":"Trichoderma no solo","cat":"Biológico","icone":"fungo","e":72,"c":35,"i":5,"v":30,"alvo":"Fungos e escleródios no solo","desc":"Fungo benéfico que parasita escleródios e reduz o inóculo com o tempo. Age de forma preventiva."},
{"id":"B6","nome":"Fungo contra insetos sugadores","cat":"Biológico","icone":"fungo","e":70,"c":40,"i":6,"v":40,"alvo":"Cigarrinha e mosca-branca","desc":"Infecta o inseto por contato. Depende de umidade alta e temperatura amena, no fim da tarde."},
{"id":"B7","nome":"Nematicida biológico","cat":"Biológico","icone":"bacteria","e":70,"c":45,"i":5,"v":35,"alvo":"Nematoides na raiz","desc":"Microrganismos que colonizam a raiz e atrapalham o nematoide. Trabalham junto com rotação e cultivar."},
{"id":"B8","nome":"Inoculante com Bradyrhizobium","cat":"Biológico","icone":"bacteria","e":95,"c":8,"i":2,"v":60,"alvo":"Nitrogênio da soja","desc":"Bactérias que formam nódulos na raiz da soja e fixam o nitrogênio do ar."},
{"id":"B9","nome":"Inoculante com Azospirillum","cat":"Biológico","icone":"bacteria","e":60,"c":10,"i":2,"v":45,"alvo":"Raiz do milho","desc":"Estimula a raiz do milho e contribui com parte do nitrogênio. Não substitui a adubação."},
{"id":"B10","nome":"Biofungicida com Bacillus","cat":"Biológico","icone":"bacteria","e":65,"c":40,"i":5,"v":50,"alvo":"Doenças foliares, preventivo","desc":"Protege a superfície da folha e reforça o programa de fungicidas. Sozinho, segura menos sob alta pressão."},
{"id":"B11","nome":"Metarhizium no solo","cat":"Biológico","icone":"fungo","e":66,"c":42,"i":5,"v":30,"alvo":"Pragas de solo","desc":"Fungo que infecta pragas no solo úmido. Reduz a população aos poucos."},
{"id":"M1","nome":"Rotação de culturas","cat":"Manejo","icone":"planta","e":80,"c":30,"i":5,"v":25,"alvo":"Doenças que ficam na palha","desc":"Quebra o ciclo de fungos que sobrevivem nos restos da mesma cultura. Vale para a próxima safra."},
{"id":"M15","nome":"Rotação com milho","cat":"Manejo","icone":"planta","e":84,"c":25,"i":5,"v":30,"alvo":"Áreas de soja","desc":"O milho não hospeda o nematoide de cisto, mas multiplica o nematoide das lesões."},
{"id":"M2","nome":"Palhada de braquiária","cat":"Manejo","icone":"palha","e":75,"c":28,"i":3,"v":30,"alvo":"Cobertura do solo","desc":"Sombreia o solo, reduz a germinação do mato e melhora a estrutura. É prevenção, não controle imediato."},
{"id":"M3","nome":"Cultivar de soja resistente","cat":"Manejo","icone":"planta","e":88,"c":20,"i":2,"v":50,"alvo":"Doença ou raça específica","desc":"A genética faz o trabalho. Precisa combinar com a raça do patógeno presente na área."},
{"id":"M4","nome":"Vazio sanitário sem soja guaxa","cat":"Manejo","icone":"calendario","e":90,"c":20,"i":5,"v":40,"alvo":"Fungo entre safras","desc":"Sem planta viva de soja no período definido pelo estado, o fungo da ferrugem perde a ponte entre safras."},
{"id":"M5","nome":"Híbrido de milho tolerante","cat":"Manejo","icone":"planta","e":86,"c":30,"i":2,"v":50,"alvo":"Enfezamentos","desc":"Tolera melhor os enfezamentos transmitidos pela cigarrinha. A escolha é feita antes do plantio."},
{"id":"M6","nome":"Monitoramento com pano de batida","cat":"Manejo","icone":"lupa","e":90,"c":8,"i":0,"v":60,"alvo":"Contagem de pragas","desc":"Mostra quantos insetos há por metro e se já vale aplicar. Evita aplicação sem necessidade."},
{"id":"M7","nome":"Crotalária na rotação","cat":"Manejo","icone":"planta","e":84,"c":35,"i":2,"v":30,"alvo":"Nematoides na área","desc":"Espécies como a Crotalaria spectabilis reduzem o nematoide das lesões e o de galhas, além de fixar nitrogênio."},
{"id":"M8","nome":"Área de refúgio","cat":"Manejo","icone":"planta","e":88,"c":20,"i":5,"v":30,"alvo":"Lagartas resistentes","desc":"Parte da área com planta sem Bt mantém insetos suscetíveis e atrasa a resistência."},
{"id":"M9","nome":"Limpeza de máquinas","cat":"Manejo","icone":"trator","e":80,"c":15,"i":2,"v":60,"alvo":"Entrada de sementes e solo","desc":"Impede que a colhedora leve semente de mato e nematoide de um talhão para outro."},
{"id":"M10","nome":"Descompactação do solo","cat":"Manejo","icone":"trator","e":84,"c":65,"i":25,"v":70,"alvo":"Camada compactada","desc":"Rompe a camada que trava a raiz. Deve vir depois do diagnóstico e com raízes de cobertura em seguida."},
{"id":"M12","nome":"Antecipar a colheita","cat":"Manejo","icone":"trator","e":86,"c":40,"i":5,"v":90,"alvo":"Lavoura madura em risco","desc":"Tira o grão do campo antes que o acamamento aumente. Pode exigir mais secagem."},
{"id":"M13","nome":"Arranquio e aviso à defesa agropecuária","cat":"Manejo","icone":"mao","e":92,"c":20,"i":2,"v":85,"alvo":"Primeiras plantas suspeitas","desc":"Retira a planta antes de produzir semente e aciona o órgão que confirma a espécie."},
{"id":"M14","nome":"Secagem e aeração dos grãos","cat":"Manejo","icone":"silo","e":93,"c":45,"i":15,"v":80,"alvo":"Grão úmido no armazém","desc":"Baixa a umidade e a temperatura da massa, travando os fungos de armazenamento."},
{"id":"N1","nome":"Calagem","cat":"Nutrição","icone":"saco","e":92,"c":30,"i":10,"v":30,"alvo":"Acidez na camada de cima","desc":"O calcário corrige o pH e fornece cálcio e magnésio. Reage devagar e age mais perto de onde foi aplicado."},
{"id":"N2","nome":"Gessagem","cat":"Nutrição","icone":"saco","e":88,"c":30,"i":8,"v":40,"alvo":"Subsolo com alumínio","desc":"O gesso leva cálcio e enxofre para baixo e reduz o efeito do alumínio. Não corrige o pH."},
{"id":"N3","nome":"Nitrogênio em cobertura","cat":"Nutrição","icone":"saco","e":93,"c":60,"i":45,"v":80,"alvo":"Nitrogênio do milho","desc":"Alimenta o milho na fase de maior demanda. Na soja bem nodulada não compensa e atrapalha os nódulos."},
{"id":"N4","nome":"Adubação com potássio","cat":"Nutrição","icone":"saco","e":90,"c":50,"i":20,"v":60,"alvo":"Falta de potássio","desc":"Potássio regula a água, enche o grão e fortalece o colmo."},
{"id":"N5","nome":"Fósforo no sulco","cat":"Nutrição","icone":"saco","e":90,"c":55,"i":20,"v":55,"alvo":"Arranque da raiz","desc":"O fósforo quase não anda no solo, por isso precisa ficar perto da raiz desde o plantio."},
{"id":"N6","nome":"Manganês foliar","cat":"Nutrição","icone":"gota","e":86,"c":18,"i":8,"v":85,"alvo":"Falta de manganês","desc":"Corrige rápido a falta de manganês, comum em solo com pH elevado."},
{"id":"N7","nome":"Zinco","cat":"Nutrição","icone":"gota","e":86,"c":18,"i":8,"v":75,"alvo":"Falta de zinco","desc":"Micronutriente ligado ao crescimento. Vai na semente, no solo ou na folha ainda no início."},
{"id":"N9","nome":"Cobalto e molibdênio","cat":"Nutrição","icone":"gota","e":70,"c":10,"i":5,"v":60,"alvo":"Apoio aos nódulos","desc":"Ajudam a bactéria a fixar nitrogênio, mas não fazem nada se ela não estiver na raiz."},
{"id":"T1","nome":"Análise química do solo","cat":"Tecnologia","icone":"lupa","e":88,"c":12,"i":0,"v":40,"alvo":"Fertilidade","desc":"Mostra pH, alumínio e nutrientes por camada. Não identifica nematoides."},
{"id":"T2","nome":"Análise de nematoides","cat":"Tecnologia","icone":"lupa","e":94,"c":15,"i":0,"v":40,"alvo":"Solo e raízes no laboratório","desc":"Identifica a espécie e a quantidade de nematoides. Sem isso, a escolha da cultivar é um chute."},
{"id":"T5","nome":"Ajuste da aplicação","cat":"Tecnologia","icone":"gota","e":90,"c":10,"i":0,"v":85,"alvo":"Gotas, horário e clima","desc":"Ponta, volume, horário, vento e umidade certos fazem o produto chegar ao alvo."},
{"id":"T6","nome":"Milho com tecnologia Bt","cat":"Tecnologia","icone":"planta","e":80,"c":50,"i":5,"v":60,"alvo":"Lagartas, escolhido no plantio","desc":"A planta produz proteínas que controlam lagartas. É decisão de plantio e precisa de refúgio."}],
"desafios":[{"id":"p01","fase":1,"cultura":"soja","classe":"Doença","nome":"Ferrugem-asiática","agente":"Phakopsora pachyrhizi","estadio":"R1, início da floração","gravidade":"Alta","sintomas":"Pontinhos castanhos nas folhas de baixo, com pequenas saliências na face inferior.","condicoes":"Chuvas frequentes, folha molhada por muitas horas e focos na região.","certa":"F1","parcial":"B10","erradas":"I1,H2,B8","dica":"É um fungo e avança rápido. Pense em proteção reforçada contra resistência.","exp":"A ferrugem é um fungo agressivo. O manejo pede fungicida registrado em mistura, com multissítio, aplicado cedo e com rotação de mecanismos. O biofungicida ajuda, mas sozinho segura pouco sob alta pressão.","arte":"ferrugem"},
{"id":"p02","fase":1,"cultura":"soja","classe":"Praga","nome":"Percevejo-marrom","agente":"Euschistus heros","estadio":"R5, enchimento de grãos","gravidade":"Alta","sintomas":"Vagens chochas e grãos murchos. O pano de batida passou do nível de controle, com muitos adultos.","condicoes":"Lavoura vizinha recém-colhida.","certa":"I1","parcial":"B4","erradas":"I2,F1,B1","dica":"O inseto suga a vagem e já está adulto.","exp":"Com adultos acima do nível de controle no enchimento, o dano é direto no grão e pede inseticida para sugadores. A vespinha Telenomus ataca ovos, então é ótima mais cedo.","arte":"percevejo"},
{"id":"p03","fase":1,"cultura":"soja","classe":"Praga","nome":"Lagarta-da-soja","agente":"Anticarsia gemmatalis","estadio":"V6, vegetativo","gravidade":"Média","sintomas":"Folhas raspadas e lagartas verdes com listras, quase todas com menos de 1,5 cm.","condicoes":"Infestação no começo e muitos inimigos naturais na área.","certa":"B1","parcial":"","erradas":"B4,I9,F4,H1","dica":"As lagartas são pequenas e vale preservar os inimigos naturais.","exp":"Lagarta-da-soja pequena é a situação ideal para o baculovírus: específico, barato e seguro para os inimigos naturais. O piretroide derruba também quem está ajudando você.","arte":"lagarta"},
{"id":"p04","fase":1,"cultura":"soja","classe":"Planta daninha","nome":"Buva resistente","agente":"Conyza spp.","estadio":"Entressafra, antes do plantio","gravidade":"Alta","sintomas":"Mato de folhas estreitas e peludas, ainda com menos de 10 cm, que sobreviveu ao glifosato.","condicoes":"Faltam várias semanas para semear.","certa":"H3","parcial":"M2","erradas":"H2,I2,F1","dica":"É folha larga, está pequena e ainda há tempo antes do plantio.","exp":"A buva é controlada pequena, na dessecação antecipada, com aplicações sequenciais e mecanismos diferentes. A palhada evita novas plantas, mas não elimina as que já nasceram.","arte":"buva"},
{"id":"p05","fase":1,"cultura":"soja","classe":"Nutrição","nome":"Falta de nódulos na raiz","agente":"Ausência de Bradyrhizobium","estadio":"Antes do plantio","gravidade":"Alta","sintomas":"Na faixa de teste, a soja ficou verde-clara e as raízes saíram sem nenhum nódulo.","condicoes":"Área nova, que nunca recebeu soja.","certa":"B8","parcial":"N9","erradas":"N3,B9,N7","dica":"Quem fornece nitrogênio para a soja é um ser vivo.","exp":"Em área nova não existe Bradyrhizobium suficiente no solo. A inoculação é obrigatória para a soja fixar nitrogênio. Cobalto e molibdênio ajudam, mas só com a bactéria presente.","arte":"soja_n"},
{"id":"p06","fase":2,"cultura":"milho","classe":"Praga","nome":"Lagarta-do-cartucho","agente":"Spodoptera frugiperda","estadio":"V4, vegetativo","gravidade":"Alta","sintomas":"Folhas raspadas e furadas, com fezes frescas no cartucho. Lagartas ainda pequenas.","condicoes":"Mais de 20% das plantas com folhas raspadas.","certa":"I2","parcial":"T6","erradas":"F3,I1,H4","dica":"A praga já está comendo e ainda é pequena.","exp":"Com nível de controle atingido e lagarta pequena, o inseticida seletivo funciona bem, com jato dirigido ao cartucho. O milho Bt é decisão de plantio e não resolve a infestação de agora.","arte":"cartucho"},
{"id":"p07","fase":2,"cultura":"milho","classe":"Nutrição","nome":"Deficiência de nitrogênio","agente":"Falta de N","estadio":"V6, vegetativo","gravidade":"Alta","sintomas":"Amarelo em forma de V, da ponta para o meio da folha, começando pelas folhas de baixo.","condicoes":"Solo arenoso, com chuva forte depois do plantio.","certa":"N3","parcial":"B9","erradas":"N4,N7,F3","dica":"O V amarelo no centro da folha velha é uma assinatura.","exp":"O V invertido nas folhas velhas indica falta de nitrogênio, que a planta transfere para as folhas novas. A cobertura resolve. O Azospirillum contribui, mas não substitui o adubo.","arte":"milho_n"},
{"id":"p08","fase":2,"cultura":"milho","classe":"Planta daninha","nome":"Mato misturado no início","agente":"Folhas largas e gramíneas","estadio":"V3, vegetativo","gravidade":"Média","sintomas":"Folhas largas e capins com 2 a 4 folhas nas entrelinhas.","condicoes":"Solo úmido e milho sem estresse.","certa":"H4","parcial":"M2","erradas":"H2,F3,N3","dica":"Precisa matar o mato e poupar uma gramínea.","exp":"O milho é sensível à competição no começo. A mistura seletiva controla o mato pequeno e poupa a cultura. O graminicida mataria o milho junto.","arte":"mato_milho"},
{"id":"p09","fase":2,"cultura":"milho","classe":"Praga","nome":"Percevejo-barriga-verde","agente":"Diceraeus melacanthus","estadio":"Antes do plantio","gravidade":"Alta","sintomas":"Na safra passada, plântulas com furos em linha nas folhas e perfilhos. Há muitos percevejos na palha.","condicoes":"Milho safrinha logo depois da soja.","certa":"I4","parcial":"I1","erradas":"I2,F4,B3","dica":"O ataque vem nos primeiros dias da planta.","exp":"O dano acontece logo na emergência. Por isso o tratamento de sementes é a base, e a pulverização logo após emergir entra como complemento quando a população é alta.","arte":"percevejo_milho"},
{"id":"p10","fase":2,"cultura":"milho","classe":"Nutrição","nome":"Deficiência de zinco","agente":"Falta de Zn","estadio":"V4, vegetativo","gravidade":"Média","sintomas":"Faixas esbranquiçadas ao lado da nervura central nas folhas novas, com planta baixinha.","condicoes":"Solo arenoso que recebeu muito calcário e fósforo.","certa":"N7","parcial":"","erradas":"N3,N4,F3,N6","dica":"O sintoma está na folha nova, então é nutriente que quase não anda na planta.","exp":"Faixas claras nas folhas novas do milho apontam zinco. Excesso de calcário e de fósforo reduz a absorção. Corrige-se cedo, na folha, e depois no solo ou na semente.","arte":"milho_zn"},
{"id":"p11","fase":3,"cultura":"soja","classe":"Doença","nome":"Mofo-branco","agente":"Sclerotinia sclerotiorum","estadio":"R1, início da floração","gravidade":"Crítica","sintomas":"Algodão branco nas hastes e flores de algumas plantas, com grãos pretos e duros.","condicoes":"Clima ameno, úmido e lavoura fechada.","certa":"F2","parcial":"B5","erradas":"F4,I2,N4","dica":"A flor é a porta de entrada.","exp":"O fungo entra pelas pétalas, por isso o fungicida específico deve proteger a floração. O Trichoderma reduz os escleródios no solo, mas leva tempo e não segura o surto de agora.","arte":"mofo"},
{"id":"p12","fase":3,"cultura":"soja","classe":"Nematoide","nome":"Nematoide de cisto","agente":"Heterodera glycines","estadio":"Planejando a próxima safra","gravidade":"Alta","sintomas":"Reboleiras amarelas e raízes com bolinhas brancas e amareladas, menores que os nódulos.","condicoes":"Soja depois de soja há vários anos.","certa":"M15","parcial":"B7","erradas":"N3,F1,M10","dica":"Ele morre de fome sem a planta preferida.","exp":"O nematoide de cisto depende da soja e de poucas hospedeiras. O milho quebra o ciclo. O nematicida biológico ajuda, mas rotação e cultivar resistente são a base.","arte":"cisto"},
{"id":"p13","fase":3,"cultura":"soja","classe":"Doença","nome":"Podridão de Phytophthora","agente":"Phytophthora sojae","estadio":"Planejando a próxima safra","gravidade":"Alta","sintomas":"Haste marrom-escura que sobe do solo, com folhas murchas que continuam presas à planta.","condicoes":"Baixada argilosa que encharca todo ano.","certa":"M3","parcial":"F5","erradas":"F1,N3,I4","dica":"O solo continuará encharcando. Pense na genética.","exp":"Em área com histórico, a cultivar com resistência adequada protege o ciclo todo. O tratamento de sementes para oomicetos cobre só o começo. Melhorar a drenagem completa o manejo.","arte":"murcha"},
{"id":"p14","fase":3,"cultura":"soja","classe":"Doença","nome":"Oídio","agente":"Erysiphe diffusa","estadio":"R2, floração plena","gravidade":"Média","sintomas":"Pó branco e fino na parte de cima das folhas.","condicoes":"Temperatura amena e ar seco.","certa":"F1","parcial":"B10","erradas":"F5,I6,N6","dica":"É um fungo que cresce por fora da folha.","exp":"O oídio prefere clima ameno e seco. Um fungicida foliar com triazol ou carboxamida eficaz sobre o alvo controla bem. Produto para oomiceto não funciona, porque oídio é fungo verdadeiro.","arte":"oidio"},
{"id":"p15","fase":3,"cultura":"soja","classe":"Doença","nome":"Ferrugem na entressafra","agente":"Phakopsora pachyrhizi","estadio":"Entressafra","gravidade":"Alta","sintomas":"Plantas de soja guaxa verdes na beira da estrada, com lesões castanhas.","condicoes":"Faltam dois meses para o novo plantio.","certa":"M4","parcial":"","erradas":"F1,B8,N4,M12","dica":"O fungo só vive em planta viva.","exp":"O fungo da ferrugem precisa de hospedeiro vivo. Eliminar a soja guaxa e cumprir o vazio sanitário derruba o inóculo da região. Pulverizar guaxa só gasta produto e seleciona resistência.","arte":"ferrugem"},
{"id":"p16","fase":4,"cultura":"milho","classe":"Doença","nome":"Enfezamento, antes do plantio","agente":"Espiroplasma e fitoplasma","estadio":"Planejando a safrinha","gravidade":"Crítica","sintomas":"Na safra passada, folhas avermelhadas, plantas baixas e muitas espigas pequenas.","condicoes":"Milho o ano todo na região e muita cigarrinha.","certa":"M5","parcial":"I3","erradas":"F3,N3,I2","dica":"Depois que a planta adoece, não há cura.","exp":"O enfezamento não tem cura. A decisão que mais pesa é o híbrido tolerante, junto com a eliminação do milho tiguera. O inseticida reduz a cigarrinha, mas não impede toda a transmissão.","arte":"enfezamento"},
{"id":"p17","fase":4,"cultura":"milho","classe":"Praga","nome":"Cigarrinha-do-milho","agente":"Dalbulus maidis","estadio":"V2, plântula","gravidade":"Crítica","sintomas":"Insetos palha, de 4 mm, com dois pontos escuros na cabeça, dentro do cartucho.","condicoes":"Dias quentes e secos, com milho velho ao lado.","certa":"I3","parcial":"B6","erradas":"F3,I2,M5","dica":"O milho já nasceu e o inseto já está nele.","exp":"Nos estádios iniciais, cada dia conta: o inseticida reduz a transmissão. O fungo biológico soma ao programa, mas é lento e pede umidade. Trocar de híbrido agora não dá mais.","arte":"cigarrinha"},
{"id":"p18","fase":4,"cultura":"milho","classe":"Doença","nome":"Cercosporiose","agente":"Cercospora zeae-maydis","estadio":"VT, pendoamento","gravidade":"Alta","sintomas":"Lesões cinza, compridas e retangulares, limitadas pelas nervuras, subindo do baixeiro.","condicoes":"Milho sobre palha de milho, com noites úmidas.","certa":"F3","parcial":"M1","erradas":"I3,N3,F4","dica":"A folha da espiga ainda pode ser protegida.","exp":"Lesão retangular entre as nervuras é típica da cercosporiose. O fungicida foliar protege as folhas que enchem a espiga. A rotação reduz o inóculo da próxima safra.","arte":"cercospora"},
{"id":"p19","fase":4,"cultura":"milho","classe":"Doença","nome":"Podridão de colmo","agente":"Complexo de fungos","estadio":"R6, maturidade","gravidade":"Alta","sintomas":"Colmos que cedem quando apertados e plantas começando a tombar.","condicoes":"Grão maduro e previsão de vento forte.","certa":"M12","parcial":"N4","erradas":"F3,N3,I3","dica":"O grão já está pronto. O que ainda dá para salvar?","exp":"Com o milho maduro e o colmo fraco, a saída é colher logo esse talhão. Equilibrar nitrogênio e potássio previne na próxima safra, mas não levanta planta caída.","arte":"colmo"},
{"id":"p20","fase":4,"cultura":"milho","classe":"Pós-colheita","nome":"Grão úmido no armazém","agente":"Fungos de armazenamento","estadio":"Pós-colheita","gravidade":"Crítica","sintomas":"Massa de grãos esquentando, com cheiro de mofo.","condicoes":"Milho recebido com 20% de umidade.","certa":"M14","parcial":"","erradas":"F3,F4,B6,T1","dica":"Fungo de armazém gosta de água e calor.","exp":"Grão úmido respira, esquenta e favorece fungos que podem produzir micotoxinas. Secar e aerar resolve a causa. Fungicida de lavoura ou de semente nunca vai em grão para consumo.","arte":"graos"},
{"id":"p21","fase":5,"cultura":"soja","classe":"Solo","nome":"Solo compactado","agente":"Camada adensada","estadio":"Entressafra","gravidade":"Alta","sintomas":"Raízes que entortam a uns 15 cm e crescem de lado.","condicoes":"Penetrômetro com pico forte nessa camada. Fertilidade em dia.","certa":"M10","parcial":"M2","erradas":"N3,F4,B8","dica":"A barreira é física.","exp":"Com a compactação confirmada e severa, rompe-se a camada no teor de umidade certo e logo se implanta cobertura. As raízes da braquiária ajudam e mantêm o resultado, porém são mais lentas.","arte":"raiz_torta"},
{"id":"p22","fase":5,"cultura":"milho","classe":"Solo","nome":"Acidez na superfície","agente":"pH baixo","estadio":"Seis meses antes do plantio","gravidade":"Alta","sintomas":"Crescimento fraco e desuniforme. Análise de 0 a 20 cm com pH e saturação por bases baixos.","condicoes":"Há tempo e chuva até o plantio.","certa":"N1","parcial":"N2","erradas":"N4,N3,B9","dica":"Um corrige o pH, o outro não.","exp":"O calcário corrige o pH, neutraliza o alumínio e fornece cálcio e magnésio. O gesso leva cálcio, mas não corrige a acidez. A dose sai da análise de solo.","arte":"solo_acido"},
{"id":"p23","fase":5,"cultura":"soja","classe":"Solo","nome":"Alumínio no subsolo","agente":"Al tóxico de 20 a 40 cm","estadio":"Entressafra","gravidade":"Média","sintomas":"Raízes curtas e grossas, que param a 20 cm. A lavoura murcha em qualquer veranico.","condicoes":"Superfície já corrigida. Muito alumínio e pouco cálcio abaixo.","certa":"N2","parcial":"N1","erradas":"N5,N3,M10","dica":"O problema está embaixo. O que desce mais fácil?","exp":"Com a superfície corrigida, o gesso desce com a água, leva cálcio e reduz o efeito do alumínio. O calcário na superfície demora muito para chegar lá.","arte":"raiz_curta"},
{"id":"p24","fase":5,"cultura":"soja","classe":"Nematoide","nome":"Nematoide das lesões","agente":"Pratylenchus brachyurus","estadio":"Planejando a próxima safra","gravidade":"Alta","sintomas":"Reboleiras com plantas baixas e raízes escurecidas e finas, sem galhas nem cistos.","condicoes":"Área de soja e milho todo ano. Laudo do laboratório em mãos.","certa":"M7","parcial":"B7","erradas":"M15,N3,F1","dica":"O milho também alimenta este.","exp":"O Pratylenchus se multiplica na soja, no milho e em várias braquiárias. A crotalária certa reduz a população. O nematicida biológico complementa.","arte":"raiz_escura"},
{"id":"p25","fase":5,"cultura":"milho","classe":"Praga","nome":"Corós","agente":"Larvas de besouros no solo","estadio":"No plantio","gravidade":"Alta","sintomas":"Larvas brancas em forma de C no solo. Na safra passada, plântulas murcharam por falta de raiz.","condicoes":"Amostragem acima do nível de controle.","certa":"I8","parcial":"B11","erradas":"I2,F4,H1","dica":"A praga está embaixo da terra e a hora é agora.","exp":"Com população alta confirmada, a proteção vai no sulco, junto da semente. O Metarhizium reduz a praga ao longo do tempo. Inseticida foliar não chega nela.","arte":"coro"},
{"id":"p26","fase":6,"cultura":"soja","classe":"Planta daninha","nome":"Capim-amargoso","agente":"Digitaria insularis","estadio":"V4, vegetativo","gravidade":"Alta","sintomas":"Capim em touceiras pequenas, vindo de semente, que o glifosato não controlou.","condicoes":"Plantas novas e solo úmido.","certa":"H2","parcial":"M2","erradas":"H3,H4,F1","dica":"É gramínea dentro de uma folha larga.","exp":"Capim pequeno dentro da soja é trabalho para graminicida. Se entouceirar, pede sequenciais. A palhada previne novos fluxos. O herbicida do milho danificaria a soja.","arte":"capim"},
{"id":"p27","fase":6,"cultura":"soja","classe":"Planta daninha","nome":"Suspeita de caruru-palmeri","agente":"Amaranthus palmeri","estadio":"V5, vegetativo","gravidade":"Crítica","sintomas":"Três plantas de caruru crescendo muito rápido, com cabo da folha maior que a própria folha.","condicoes":"Colhedora alugada de outro estado passou pela área.","certa":"M13","parcial":"M9","erradas":"H2,N3,I2","dica":"São só três plantas. Não deixe virar três mil.","exp":"É praga de grande impacto e cada planta produz centenas de milhares de sementes. Arranque, retire da área e avise a defesa agropecuária. A limpeza de máquinas evita novas entradas.","arte":"caruru"},
{"id":"p28","fase":6,"cultura":"soja","classe":"Planta daninha","nome":"Banco de sementes cheio","agente":"Várias espécies","estadio":"No plantio","gravidade":"Média","sintomas":"Solo limpo agora, mas todo ano nascem vários fluxos de mato junto com a soja.","condicoes":"Dessecação bem feita e chuva prevista.","certa":"H1","parcial":"M2","erradas":"F4,I4,H4","dica":"O mato ainda não nasceu.","exp":"O pré-emergente segura os primeiros fluxos e deixa a soja fechar no limpo. Escolha conforme solo, cultivar e cultura seguinte. A palhada soma, mas sozinha não basta com banco alto.","arte":"semente_mato"},
{"id":"p29","fase":6,"cultura":"soja","classe":"Planta daninha","nome":"Milho tiguera na soja","agente":"Zea mays voluntário","estadio":"V3, vegetativo","gravidade":"Alta","sintomas":"Plantas de milho nascidas de grãos perdidos na colheita, no meio da soja.","condicoes":"O milho tolera glifosato.","certa":"H2","parcial":"","erradas":"H4,H3,H1,I3","dica":"Qual herbicida poupa a soja e não poupa o milho?","exp":"O graminicida elimina o milho e poupa a soja. Além de competir, a tiguera abriga a cigarrinha. O herbicida seletivo do milho faria o contrário: pouparia o alvo e danificaria a soja.","arte":"tiguera"},
{"id":"p30","fase":6,"cultura":"milho","classe":"Praga","nome":"Lagarta que sobrevive ao Bt","agente":"Spodoptera frugiperda","estadio":"Planejando a próxima safra","gravidade":"Alta","sintomas":"Folhas raspadas em milho com tecnologia Bt, cada ano com mais lagartas vivas.","condicoes":"Vizinhança inteira plantando 100% Bt.","certa":"M8","parcial":"I2","erradas":"F3,N3,I3","dica":"É preciso manter insetos suscetíveis na região.","exp":"Sem refúgio, só os resistentes cruzam entre si. A área sem Bt mantém insetos suscetíveis e preserva a tecnologia. O inseticida controla o surto, mas não resolve a causa.","arte":"cartucho"},
{"id":"p31","fase":7,"cultura":"soja","classe":"Praga","nome":"Percevejo fora de hora","agente":"Euschistus heros","estadio":"V5, vegetativo","gravidade":"Baixa","sintomas":"Alguém viu dois percevejos na beira do talhão. Nenhum dano na lavoura.","condicoes":"Ninguém contou a população ainda.","certa":"M6","parcial":"","erradas":"I1,I9,F1,B1","dica":"Antes de agir, é preciso um número.","exp":"No vegetativo o percevejo quase não causa dano à soja. Primeiro se conta com o pano de batida e se acompanha a entrada no reprodutivo. Aplicar sem nível gasta dinheiro e seleciona resistência.","arte":"percevejo"},
{"id":"p32","fase":7,"cultura":"milho","classe":"Praga","nome":"Ovos de mariposa","agente":"Spodoptera frugiperda","estadio":"V3, vegetativo","gravidade":"Média","sintomas":"Massas de ovos nas folhas e nenhuma folha raspada.","condicoes":"A armadilha começou a capturar mariposas nesta semana.","certa":"B3","parcial":"I2","erradas":"B1,F3,I3","dica":"A lagarta ainda nem nasceu.","exp":"Armadilha capturando e ovos frescos são o sinal para soltar Trichogramma, que parasita o ovo. O inseticida para lagartas espera a eclosão e o nível de controle. O baculovírus desta carta é de outra lagarta.","arte":"ovos"},
{"id":"p33","fase":7,"cultura":"soja","classe":"Praga","nome":"Mosca-branca","agente":"Bemisia tabaci","estadio":"R3, formação de vagens","gravidade":"Alta","sintomas":"Muitas ninfas na face de baixo e folhas com uma camada preta e pegajosa.","condicoes":"Tempo quente e seco, com algodão e feijão por perto.","certa":"I5","parcial":"B6","erradas":"B1,F1,I2","dica":"A camada preta é consequência. Olhe embaixo da folha.","exp":"O preto é a fumagina, que cresce sobre o açúcar que a praga solta. O alvo são as ninfas, com regulador de crescimento bem aplicado no baixeiro. O fungo biológico sofre no tempo seco.","arte":"mosca"},
{"id":"p34","fase":7,"cultura":"soja","classe":"Praga","nome":"Ácaro-rajado","agente":"Tetranychus urticae","estadio":"R4, vagens formadas","gravidade":"Alta","sintomas":"Folhas com pontinhos claros que ficam bronzeadas, com teias finas embaixo.","condicoes":"Veranico longo e aplicação recente de piretroide.","certa":"I6","parcial":"","erradas":"I9,F1,I2,N6","dica":"Teia e oito patas: não é inseto.","exp":"Seca e morte dos inimigos naturais abrem caminho para o ácaro. O controle é com acaricida e boa cobertura. Repetir o piretroide tende a piorar o surto.","arte":"acaro"},
{"id":"p35","fase":7,"cultura":"soja","classe":"Aplicação","nome":"Fungicida que não funcionou","agente":"Falha de aplicação","estadio":"R2, antes da próxima aplicação","gravidade":"Alta","sintomas":"Baixeiro com lesões e papel sensível quase sem gotas.","condicoes":"A última aplicação foi às 14 h, com 34 °C, ar seco e vento forte.","certa":"T5","parcial":"","erradas":"I1,N3,M12,F4","dica":"O produto era bom. Ele chegou lá?","exp":"Calor, ar seco e vento fazem a gota evaporar ou derivar. Antes de aplicar de novo, ajuste ponta, volume e horário. O produto certo no lugar errado não controla.","arte":"ferrugem"},
{"id":"p36","fase":8,"cultura":"soja","classe":"Nutrição","nome":"Deficiência de manganês","agente":"Falta de Mn","estadio":"V5, vegetativo","gravidade":"Média","sintomas":"Folhas novas amarelas entre as nervuras, que continuam verdes.","condicoes":"Mancha do talhão onde o calcário foi descarregado.","certa":"N6","parcial":"","erradas":"N1,N4,N3,F1","dica":"Onde o pH sobe demais, este micronutriente some.","exp":"Com pH alto, o manganês fica indisponível e o sintoma surge nas folhas novas. A aplicação foliar corrige rápido. Mais calcário pioraria.","arte":"soja_mn"},
{"id":"p37","fase":8,"cultura":"soja","classe":"Nutrição","nome":"Deficiência de potássio","agente":"Falta de K","estadio":"R3, formação de vagens","gravidade":"Alta","sintomas":"Bordas amarelas que depois secam, começando pelas folhas de baixo.","condicoes":"Solo arenoso, com potássio baixo na análise.","certa":"N4","parcial":"","erradas":"N6,N3,F1,N2","dica":"Borda da folha velha é a pista.","exp":"O potássio anda na planta, então falta primeiro nas folhas velhas, pela borda. Em solo arenoso, parcelar a adubação reduz a perda por lixiviação.","arte":"soja_k"},
{"id":"p38","fase":8,"cultura":"milho","classe":"Nutrição","nome":"Deficiência de fósforo","agente":"Falta de P","estadio":"Planejando o próximo plantio","gravidade":"Alta","sintomas":"Na última safra, milho em V3 com folhas arroxeadas nas bordas e crescimento lento.","condicoes":"Fósforo muito baixo na análise e nenhuma cigarrinha na área.","certa":"N5","parcial":"","erradas":"N3,N7,I3,F3","dica":"Roxo na planta nova, sem cigarrinha.","exp":"O roxo em milho novo com fósforo baixo aponta deficiência. O fósforo quase não se move, por isso vai no sulco. Frio e alguns híbridos também arroxeiam, então confirme pela análise.","arte":"milho_p"},
{"id":"p39","fase":8,"cultura":"soja","classe":"Nematoide","nome":"Reboleira sem diagnóstico","agente":"Nematoide ainda não identificado","estadio":"R1, início da floração","gravidade":"Alta","sintomas":"Manchas com plantas baixas e raízes com engrossamentos. Ninguém sabe qual espécie é.","condicoes":"A próxima cultivar precisa ser escolhida neste mês.","certa":"T2","parcial":"T1","erradas":"B7,N3,F4","dica":"Cada espécie pede uma cultivar diferente.","exp":"A resistência da cultivar é específica para espécie e raça. Colete solo e raízes na borda da reboleira e mande ao laboratório. A análise química é útil, mas não responde a essa pergunta.","arte":"galhas"},
{"id":"p40","fase":8,"cultura":"soja","classe":"Praga","nome":"Lagarta-falsa-medideira","agente":"Chrysodeixis includens","estadio":"R4, vagens formadas","gravidade":"Alta","sintomas":"Folhas rendilhadas, só com as nervuras, no meio e embaixo da planta. Lagartas que andam medindo palmo.","condicoes":"Dossel fechado e nível de controle atingido.","certa":"I2","parcial":"T5","erradas":"B1,I9,F1","dica":"Não é a lagarta-da-soja.","exp":"A falsa-medideira fica protegida no baixeiro e pede inseticida seletivo eficaz sobre ela. Ajustar a aplicação é essencial, mas precisa do produto certo. O baculovírus desta carta é específico da lagarta-da-soja.","arte":"medideira"}]};
