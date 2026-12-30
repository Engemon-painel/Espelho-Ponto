// =====================================================================
// ESPELHO DE PONTO INDIVIDUAL (NOVO 21/12/2026)
// Tudo vem do bh.xlsx (planilha "Controle de Ponto - HE - BH", no Painel-dados privado):
//   aba "Espelho de ponto"  → batidas de todos
//   aba "Organograma"       → função, CPF e data de nascimento (só para o PRIMEIRO acesso)
//   aba "ACESSOS_ESPELHO"   → senha criada pelo próprio colaborador no painel
//                              (gravada pelo fluxo "BH - Gravar justificativa"; a planilha
//                              guarda só a chave embaralhada — a senha nunca é gravada)
// Grava (pasta pública): espelho/<código>.json, um por pessoa, CRIPTOGRAFADO:
//   - os dados vão trancados com uma chave da pessoa (K), que só existe aqui no gerador
//     (vem do segredo ESPELHO_CHAVE do GitHub) e dentro do arquivo, embrulhada:
//       w2 = K trancada com a SENHA que a pessoa criou   (se ela já criou)
//       w1 = K trancada com CPF + data de nascimento     (só enquanto ela não criou a senha)
//   Sem a senha (ou, no 1º acesso, sem CPF + nascimento) o arquivo não abre.
// Guarda até 6 folhas por pessoa.
// ALTERADO (21/12/2026): o colaborador entra com CPF (1º acesso: CPF + nascimento; depois: CPF + senha).
// Uso: ESPELHO_CHAVE=... node gerador/espelho.js --entrada /tmp/bases --saida espelho
// =====================================================================
"use strict";
const fs = require("fs"), path = require("path"), crypto = require("crypto");
const { abrirPasta } = require("./excel");

const arg = (n, p) => { const i = process.argv.indexOf("--" + n); return i >= 0 ? process.argv[i + 1] : p; };
const ENTRADA = arg("entrada", "/tmp/bases"), SAIDA = arg("saida", "espelho");
const SEGREDO = process.env.ESPELHO_CHAVE || "";
const ITER = 200000, MAX_FOLHAS = 6;

const sem = v => String(v == null ? "" : v).normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/\s+/g, " ").trim().toLowerCase();
function mat6(v) {
  // no Espelho de ponto a matrícula "02 - 3050" virou data (01/02/3050): o ano é a matrícula
  if (typeof v === "number" && v > 73051) {
    const dt = new Date(Math.round((v - 25569) * 86400000));
    if (dt.getUTCDate() === 1) return ("000000" + dt.getUTCFullYear()).slice(-6);
  }
  const t = String(v == null ? "" : v).trim(), p = t.match(/^\d{1,2}\s*-\s*(\d+)$/);
  const dig = (p ? p[1] : t).replace(/\D/g, "");
  return dig ? ("000000" + dig).slice(-6) : "";
}
const idDe = cpf => crypto.createHash("sha256").update("espelho-cpf|" + cpf).digest("hex").slice(0, 32);   // ALTERADO: o arquivo é achado pelo CPF
const dataIso = v => {
  if (typeof v === "number" && v > 20000) return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
  const b = /^(\d{2})\/(\d{2})\/(\d{4})/.exec(String(v || "")); if (b) return `${b[3]}-${b[2]}-${b[1]}`;
  const a = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(v || "")); return a ? a[0] : "";
};
const hora = v => {
  if (v === "" || v == null) return "";
  if (typeof v === "number") { const m = Math.round((v % 1) * 1440); return String(Math.floor(m / 60)).padStart(2, "0") + ":" + String(m % 60).padStart(2, "0"); }
  const t = /(\d{1,2}):(\d{2})/.exec(String(v)); return t ? t[1].padStart(2, "0") + ":" + t[2] : String(v).trim();
};
const txt = v => (v == null ? "" : String(v)).trim();
const cpfDig = v => { const d = String(v == null ? "" : v).replace(/\D/g, ""); return d ? d.padStart(11, "0").slice(-11) : ""; };
const nascTxt = v => { const i = dataIso(v); return i ? i.slice(8, 10) + i.slice(5, 7) + i.slice(0, 4) : ""; };   // ddmmaaaa

async function abas(arq) {
  const wb = await abrirPasta(fs.readFileSync(arq), path.basename(arq));
  const r = {};
  for (const ws of wb.getWorksheets()) { const u = ws.getUsedRange(true); r[sem(ws.getName())] = u ? u.getValues() : []; }
  return r;
}
function tabela(v, obrig) {
  const h = (v || []).findIndex(l => obrig.every(o => l.some(c => sem(c) === o)));
  if (h < 0) return null;
  const cab = v[h].map(sem);
  return { col: (...ns) => { for (const n of ns) { const i = cab.indexOf(n); if (i >= 0) return i; } return -1; }, linhas: v.slice(h + 1) };
}

// ---------- criptografia (mesmo formato do WebCrypto: AES-GCM com a etiqueta no fim) ----------
const b64 = b => Buffer.from(b).toString("base64");
function trancar(chave, dados, iv = crypto.randomBytes(12)) {
  const c = crypto.createCipheriv("aes-256-gcm", chave, iv);
  return { iv: b64(iv), ct: b64(Buffer.concat([c.update(dados), c.final(), c.getAuthTag()])) };
}
function abrir(chave, ivB64, ctB64) {
  try {
    const b = Buffer.from(ctB64, "base64"), d = crypto.createDecipheriv("aes-256-gcm", chave, Buffer.from(ivB64, "base64"));
    d.setAuthTag(b.subarray(b.length - 16));
    return Buffer.concat([d.update(b.subarray(0, b.length - 16)), d.final()]);
  } catch (x) { return null; }
}
const chaveDe = m => crypto.createHmac("sha256", SEGREDO).update("espelho|" + m).digest();         // K da pessoa (32 bytes)
const prova = (K, m, ct) => crypto.createHmac("sha256", K).update(m + "|" + ct).digest("base64");   // a página prova que tinha a K

(async () => {
  if (!SEGREDO || SEGREDO.length < 16) { console.log("Espelho: falta o segredo ESPELHO_CHAVE (mín. 16 caracteres) no GitHub — nada feito."); process.exitCode = 1; return; }
  const arqBH = path.join(ENTRADA, "bh.xlsx");
  if (!fs.existsSync(arqBH)) { console.log("Espelho: sem bh.xlsx — nada a fazer."); return; }
  const A = await abas(arqBH);

  // ---- organograma: função + CPF + nascimento ----
  const info = {};
  const O = tabela(A["organograma"], ["matricula", "nome"]);
  if (O) {
    const cf = O.col("desc.funcao", "funcao", "cargo"), cc = O.col("c.p.f.", "cpf"), cn = O.col("data nasc.", "data nascimento", "nascimento");
    // ALTERADO: só Matrícula / Espelho Matricula (a Matricula_ponto aponta para outra pessoa em vários casos)
    const cms = [O.col("matricula"), O.col("espelho matricula")].filter(i => i >= 0), cnome = O.col("nome");
    O.linhas.forEach(l => {
      const x = { funcao: cf >= 0 ? txt(l[cf]) : "", cpf: cc >= 0 ? cpfDig(l[cc]) : "", nasc: cn >= 0 ? nascTxt(l[cn]) : "", nome: cnome >= 0 ? sem(l[cnome]) : "",
        chefes: ["supervisor", "coordenador", "gerente"].map(n => O.col(n)).map(i => i >= 0 ? sem(l[i]) : ""),
        contrato: [O.col("contrato", "cliente", "operacao", "operação", "projeto"), O.col("centro de custo", "c.custo", "c. custo", "cc", "desc. c.custo", "desc.c.custo")].filter(i => i >= 0).map(i => txt(l[i])).filter(Boolean).join(" · ") };
      cms.forEach(c => { const m = mat6(l[c]); if (m && !info[m]) info[m] = x; });
    });
  }

  // ---- gestor de cada colaborador: aba "Controle_de_Ponto - HE - BH" (a mesma do painel de pendências do BH) ----
  // (NOVO 21/12/2026) Supervisor por Matricula_6; se a pessoa não estiver lá, vale o Organograma.
  const chefesBH = {};
  const B = tabela(A["controle_de_ponto - he - bh"], ["matricula_6", "supervisor"]);
  if (B) {
    const col3 = ["supervisor", "coordenador", "gerente"].map(n => B.col(n));
    B.linhas.forEach(l => { const m = mat6(l[B.col("matricula_6")]); if (m) chefesBH[m] = col3.map(i => i >= 0 ? sem(l[i]) : ""); });   // [sup, coord, ger]
  }

  // ---- senhas criadas pelos colaboradores (aba ACESSOS_ESPELHO) ----
  const senhas = {};
  const S = tabela(A["acessos_espelho"], ["matricula_6", "chave"]);
  if (S) {
    const c = n => S.col(n);
    S.linhas.forEach(l => {
      const m = mat6(l[c("matricula_6")]); if (!m) return;
      const w = { sal: txt(l[c("sal")]), iv: txt(l[c("iv")]), ct: txt(l[c("chave")]), prova: txt(l[c("prova")]), data: txt(l[c("data_alteracao")]) };
      if (!w.sal || !w.iv || !w.ct) return;
      if (w.prova !== prova(chaveDe(m), m, w.ct)) { console.log("Espelho: senha ignorada (prova inválida) de uma matrícula."); return; }
      // ALTERADO (30/12/2026): ">=" — se definiu 2 vezes no mesmo minuto, vale a ÚLTIMA linha (antes ficava a primeira)
      if (!senhas[m] || w.data >= senhas[m].data) senhas[m] = w;
    });
  }

  // ---- espelho (batidas) ----
  const E = tabela(A["espelho de ponto"], ["matricula", "data"]);
  if (!E) { console.log("Espelho: bh.xlsx sem a aba Espelho de ponto."); process.exitCode = 1; return; }
  const c = n => E.col(n);
  const K_ = { nome: c("nome"), mat: c("matricula"), cc: c("cc"), turno: c("turno"), turnoDia: c("turno_dia"), sit: c("situacao"), adm: c("admissao"),
    ini: c("periodo_ini"), fim: c("periodo_fim"), bh: c("banco_horas"), data: c("data"), dia: c("dia_semana"), dia2: c("dia"),
    m: ["e1", "s1", "e2", "s2", "e3", "s3", "e4", "s4"].map(c), abono: c("abono"), he: c("he"), aus: c("ausencia"), jor: c("jornada"), obs: c("observacao") };
  const pessoas = {};
  for (const l of E.linhas) {
    const m = mat6(l[K_.mat]), d = dataIso(l[K_.data]); if (!m || !d) continue;
    const ini = dataIso(l[K_.ini]);
    const p = pessoas[m] = pessoas[m] || {};
    const f = p[ini] = p[ini] || {
      cab: { nome: txt(l[K_.nome]), mat: "02 - " + m, funcao: (info[m] || {}).funcao || "", cc: txt(l[K_.cc]), turno: txt(l[K_.turno]), situacao: txt(l[K_.sit]),
        admissao: dataIso(l[K_.adm]), ini, fim: dataIso(l[K_.fim]), bh: l[K_.bh] === "" || l[K_.bh] == null ? "" : Number(l[K_.bh]) },
      dias: [] };
    f.dias.push({ d, dia: txt(K_.dia >= 0 ? l[K_.dia] : l[K_.dia2]), m: K_.m.map(i => i >= 0 ? hora(l[i]) : ""),
      abono: hora(l[K_.abono]), he: hora(l[K_.he]), t: K_.turnoDia >= 0 ? txt(l[K_.turnoDia]) : "", aus: hora(l[K_.aus]), jor: hora(l[K_.jor]), obs: txt(l[K_.obs]) });
  }

  fs.mkdirSync(SAIDA, { recursive: true });
  const feitos = new Set(), porCpf = {}, membros = {}; let gravados = 0, comSenha = 0, primeiro = 0, semAcesso = 0, nomeDif = 0, duplicado = 0;
  const todas = new Set(Object.keys(pessoas));
  for (const m of todas) {
    let inf = info[m] || {};
    // segurança: o nome do Organograma tem que bater com o do espelho (senão não libera)
    const nomeEsp = sem(Object.values(pessoas[m] || {})[0] ? Object.values(pessoas[m])[0].cab.nome : "");
    if (inf.nome && nomeEsp && inf.nome.slice(0, 18) !== nomeEsp.slice(0, 18)) { nomeDif++; inf = {}; }
    if (!inf.cpf) { semAcesso++; continue; }
    if (porCpf[inf.cpf]) { duplicado++; continue; }   // mesmo CPF em duas matrículas: fica a primeira
    porCpf[inf.cpf] = m;   // sem CPF no Organograma: não tem como entrar
    const K = chaveDe(m), arq = path.join(SAIDA, idDe(inf.cpf) + ".json");
    // histórico: folhas que já estavam no arquivo (abre com a K)
    let velho = null;
    if (fs.existsSync(arq)) { try { const e = JSON.parse(fs.readFileSync(arq, "utf8")); const b = abrir(K, e.iv, e.ct); if (b) { velho = { e, d: JSON.parse(b.toString("utf8")) }; if (velho.d.mat !== m) velho = null; } } catch (x) {} }
    const folhas = Object.assign({}, velho ? velho.d.folhas : {}, pessoas[m] || {});
    const ks = Object.keys(folhas).sort().slice(-MAX_FOLHAS);
    if (!ks.length) continue;
    ks.forEach(k => folhas[k].dias.sort((a, b) => a.d.localeCompare(b.d)));
    const novas = Object.fromEntries(ks.map(k => [k, folhas[k]]));

    // como a pessoa entra
    const w2 = senhas[m] ? { sal: senhas[m].sal, iv: senhas[m].iv, ct: senhas[m].ct } : null;
    let w1 = null;
    if (!w2 && inf.nasc) {
      // mantém o mesmo embrulho do arquivo anterior se CPF/nascimento não mudaram (evita regravar à toa)
      const ant = velho && velho.e.w1;
      if (ant && abrir(crypto.pbkdf2Sync(inf.cpf + "|" + inf.nasc, Buffer.from(ant.sal, "base64"), ITER, 32, "sha256"), ant.iv, ant.ct)) w1 = ant;
      else { const sal = crypto.randomBytes(16); w1 = Object.assign({ sal: b64(sal) }, trancar(crypto.pbkdf2Sync(inf.cpf + "|" + inf.nasc, sal, ITER, 32, "sha256"), K)); }
    }
    if (!w1 && !w2) { semAcesso++; continue; }
    w2 ? comSenha++ : primeiro++;
    feitos.add(path.basename(arq));
    membros[m] = { id: idDe(inf.cpf), nome: (Object.values(novas).slice(-1)[0] || {}).cab ? Object.values(novas).slice(-1)[0].cab.nome : "", chefes: chefesBH[m] || inf.chefes || [], k: K.toString("base64"), cpf: inf.cpf,
      grupo: [inf.contrato, ((Object.values(novas).slice(-1)[0] || {}).cab || {}).cc].filter(Boolean).join(" · ") };
    if (velho && JSON.stringify(velho.d.folhas) === JSON.stringify(novas) && JSON.stringify(velho.e.w1 || null) === JSON.stringify(w1)
        && JSON.stringify(velho.e.w2 || null) === JSON.stringify(w2)) continue;   // nada mudou
    const dados = trancar(K, Buffer.from(JSON.stringify({ geradoEm: new Date().toISOString(), mat: m, folhas: novas }), "utf8"));
    const saida = { v: 2, it: ITER, iv: dados.iv, ct: dados.ct };
    if (w2) saida.w2 = w2;
    if (w1) saida.w1 = w1;
    fs.writeFileSync(arq, JSON.stringify(saida));
    gravados++;
  }
  // ================= GESTORES (ALTERADO 21/12/2026: sem planilha extra) =================
  // Gestores = nomes da coluna Supervisor da aba Controle_de_Ponto - HE - BH (cada supervisor vê a equipe dele).
  // Cada gestor tem um CÓDIGO (9xxxxx) e entra com código + senha. A senha inicial quem define é o ADM, na página.
  // ADM: segredo ESPELHO_ADM do GitHub = "CPF|ddmmaaaa" (1º acesso com CPF + nascimento; depois cria a senha).
  // Os pacotes (equipe) ficam trancados com a chave de quem pode abrir.
  const idCod = c => crypto.createHash("sha256").update("espelho-cod|" + c).digest("hex").slice(0, 32);
  const idEq = m => crypto.createHash("sha256").update("espelho-equipe|" + m).digest("hex").slice(0, 32);
  const usados = new Set(Object.keys(pessoas));
  const codigoDe = (txtBase) => { let n = parseInt(crypto.createHash("sha256").update("gestor|" + txtBase).digest("hex").slice(0, 8), 16) % 100000;
    let c; do { c = "9" + String(n).padStart(5, "0"); n = (n + 1) % 100000; } while (usados.has(c)); usados.add(c); return c; };
  const gravarSeMudou = (arq, K, corpoObj, extras) => {
    const corpo = JSON.stringify(corpoObj);
    try { const e = JSON.parse(fs.readFileSync(arq, "utf8")); const bb = abrir(K, e.iv, e.ct);
      if (bb && bb.toString("utf8") === corpo && JSON.stringify(e.w1 || null) === JSON.stringify(extras.w1 || null) && JSON.stringify(e.w2 || null) === JSON.stringify(extras.w2 || null)) return; } catch (x) {}
    const d = trancar(K, Buffer.from(corpo, "utf8")); const o = { v: 2, it: ITER, iv: d.iv, ct: d.ct };
    if (extras.w2) o.w2 = extras.w2; if (extras.w1) o.w1 = extras.w1;
    fs.writeFileSync(arq, JSON.stringify(o));
  };
  const w2De = c => senhas[c] ? { sal: senhas[c].sal, iv: senhas[c].iv, ct: senhas[c].ct } : null;
  // Supervisor vê quem tem o nome dele como SUPERVISOR. Os nomes em AMPLIAR veem também onde aparecem como coordenador ou gerente.
  const AMPLIAR = ["clayton claudio de lima"];
  // (NOVO 23/12/2026) VER_TUDO: nomes que veem TODOS os colaboradores, igual ao ADM (ex.: a coordenadora).
  //   Escreva o nome como está no BH (coluna Supervisor, Coordenador ou Gerente), entre aspas, separado por vírgula.
  const VER_TUDO = ["Damares de Oliveira Penillo"].map(sem).filter(n => n && n !== "nome da coordenadora");
  const igual = (a, b) => !!a && !!b && a.slice(0, 18) === b.slice(0, 18);
  // item da lista: g = contrato / centro de custo (filtro "Equipe Claro"); meu = a pessoa tem o gestor como supervisor, coordenador ou gerente
  const entrada = (x, nomeG) => { const mb = membros[x], o = { nome: mb.nome, mat: "02 - " + x, id: mb.id, k: mb.k, g: mb.grupo || "" };
    if (nomeG && (mb.chefes || []).some(c => igual(c, nomeG))) o.meu = 1; return o; };
  const equipeDe = nomeG => Object.keys(membros).filter(x => { const ch = membros[x].chefes || [];
      if (VER_TUDO.some(a => igual(a, nomeG))) return true;   // vê todos
      return igual(ch[0], nomeG) || (AMPLIAR.some(a => igual(a, nomeG)) && (igual(ch[1], nomeG) || igual(ch[2], nomeG))); })
    .map(x => entrada(x, nomeG)).sort((a, b) => a.nome.localeCompare(b.nome));

  // nomes dos gestores (como aparecem no painel do BH)
  const nomesG = {};
  if (B) { const cs = ["supervisor"].map(n => B.col(n)).filter(i => i >= 0);
    B.linhas.forEach(l => cs.forEach(i => { const t = txt(l[i]).replace(/\s+/g, " "); if (t && !nomesG[sem(t)]) nomesG[sem(t)] = t; }));
    // quem está em VER_TUDO entra na lista de gestores mesmo sendo coordenador/gerente (ganha código e senha)
    const cs2 = ["coordenador", "gerente"].map(n => B.col(n)).filter(i => i >= 0);
    B.linhas.forEach(l => cs2.forEach(i => { const t = txt(l[i]).replace(/\s+/g, " ");
      if (t && VER_TUDO.some(a => igual(a, sem(t))) && !Object.keys(nomesG).some(k => igual(k, sem(t)))) nomesG[sem(t)] = t; })); }
  VER_TUDO.forEach(a => { if (!Object.keys(nomesG).some(k => igual(k, a))) console.log("Espelho: VER_TUDO \"" + a + "\" não foi achado no BH (Supervisor/Coordenador/Gerente)."); });
  const gestores = Object.keys(nomesG).sort().map(k => {
    const cod = codigoDe(k), K = chaveDe(cod), equipe = equipeDe(k);
    const w2 = w2De(cod);
    if (w2) {   // login do gestor (código + senha) só existe depois que o ADM define a senha
      gravarSeMudou(path.join(SAIDA, idCod(cod) + ".json"), K, { mat: cod, nome: nomesG[k], folhas: {} }, { w2 });
      feitos.add(idCod(cod) + ".json");
    }
    gravarSeMudou(path.join(SAIDA, idEq(cod) + ".json"), K, { perfil: "GESTOR", equipe }, {});
    feitos.add(idEq(cod) + ".json");
    return { nome: nomesG[k], cod, k: K.toString("base64"), qtd: equipe.length, ativo: !!w2 };
  });

  // NOVO (30/12/2026): o SUPERVISOR ENTRA COM O PRÓPRIO CPF (igual a qualquer colaborador: 1º acesso CPF + nascimento,
  //   depois a senha que ele mesmo cria). A equipe dele fica trancada com a chave da MATRÍCULA dele — a página já
  //   procura "espelho-equipe|<matrícula>" ao entrar. Não precisa mais o ADM definir senha nem usar código.
  //   (o login por código + senha continua funcionando para quem já usa)
  let gestCpf = 0; const gestSemCpf = [];
  Object.keys(nomesG).forEach(k => {
    const ms = Object.keys(membros).filter(x => igual(sem(membros[x].nome), k));
    if (ms.length !== 1) { gestSemCpf.push(nomesG[k] + (ms.length > 1 ? " (nome repetido)" : "")); return; }
    const m = ms[0];
    gravarSeMudou(path.join(SAIDA, idEq(m) + ".json"), chaveDe(m), { perfil: "GESTOR", equipe: equipeDe(k) }, {});
    feitos.add(idEq(m) + ".json");
    gestCpf++;
  });
  console.log(`Espelho: ${gestCpf} supervisor(es) entram com o próprio CPF.` + (gestSemCpf.length ? ` Sem espelho/CPF próprio (só pelo código): ${gestSemCpf.join(", ")}.` : ""));

  // ADM
  let nGest = gestores.length;
  const ADM = String(process.env.ESPELHO_ADM || "").split("|").map(x => x.trim());
  const admCpf = cpfDig(ADM[0]), admNasc = String(ADM[1] || "").replace(/\D/g, "");
  if (admCpf && admNasc.length === 8) {
    const cod = codigoDe("adm|" + admCpf), K = chaveDe(cod), w2 = w2De(cod);
    const arqL = path.join(SAIDA, idDe(admCpf) + ".json");
    let w1 = null;
    if (!w2) { let ant = null; try { ant = JSON.parse(fs.readFileSync(arqL, "utf8")).w1; } catch (x) {}
      if (ant && abrir(crypto.pbkdf2Sync(admCpf + "|" + admNasc, Buffer.from(ant.sal, "base64"), ITER, 32, "sha256"), ant.iv, ant.ct)) w1 = ant;
      else { const sal = crypto.randomBytes(16); w1 = Object.assign({ sal: b64(sal) }, trancar(crypto.pbkdf2Sync(admCpf + "|" + admNasc, sal, ITER, 32, "sha256"), K)); } }
    gravarSeMudou(arqL, K, { mat: cod, nome: "Administrador", folhas: {} }, { w1, w2 });
    feitos.add(idDe(admCpf) + ".json");
    const todos = Object.keys(membros).map(x => entrada(x, "")).sort((a, b) => a.nome.localeCompare(b.nome));
    gravarSeMudou(path.join(SAIDA, idEq(cod) + ".json"), K, { perfil: "ADM", equipe: todos, gestores }, {});
    feitos.add(idEq(cod) + ".json");
    console.log(`Espelho: ADM ok (${todos.length} pessoas, ${gestores.length} gestores, ${gestores.filter(g => g.ativo).length} com senha).`);
  } else console.log("Espelho: segredo ESPELHO_ADM não configurado (CPF|ddmmaaaa) — sem acesso de ADM.");

  let apagados = 0;
  for (const f of fs.readdirSync(SAIDA)) if (/^[0-9a-f]{32}\.json$/.test(f) && !feitos.has(f)) { fs.unlinkSync(path.join(SAIDA, f)); apagados++; }
  console.log(`Espelho: ${feitos.size} espelhos (${comSenha} com senha criada, ${primeiro} aguardando 1º acesso), ${gravados} regravados, ${apagados} apagados, ${semAcesso} sem CPF/nascimento no Organograma (não conseguem entrar), ${nomeDif} com nome diferente no Organograma, ${duplicado} com CPF repetido, ${nGest} gestores.`);
})().catch(e => { console.error("Espelho: erro", e); process.exitCode = 1; });
