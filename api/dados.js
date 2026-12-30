// Banco do painel na Vercel.
//
// Guarda ajustes, fechamentos e vistos num Redis (Upstash, via Vercel
// Marketplace) e serve o painel em painel/index.html. Sem dependências:
// fala com o Redis pela API REST.
//
// Variáveis de ambiente (criadas ao conectar o banco ao projeto na Vercel):
//   REDIS_URL                                   "Redis" do Marketplace (Redis Cloud, plano Free)
//   ou KV_REST_API_URL / KV_REST_API_TOKEN     Upstash pelo Marketplace
//   ou UPSTASH_REDIS_REST_URL / UPSTASH_REDIS_REST_TOKEN   Upstash direto
//   PAINEL_SENHA                                (opcional) senha que o painel pede
//
// Rotas:
//   GET    /api/dados                 → {ajustes:{id:doc}, fechamentos:{}, vistos:{}, ver}
//   GET    /api/dados?ver=N           → {same:true} se nada mudou desde a versão N
//   PUT    /api/dados?c=<col>&id=<id> → grava o documento (corpo JSON)
//   DELETE /api/dados?c=<col>&id=<id> → apaga o documento
//
// Na primeira leitura com o banco vazio, importa ajustes/seed_painel.json
// (o que já tinha sido gravado no painel do Claude).

const COLS = ["ajustes", "fechamentos", "vistos"];
const KEY = c => `painel:${c}`;

// ---- acesso ao Redis: REDIS_URL (Redis Cloud, "Redis" no Marketplace da Vercel) ou REST (Upstash) ----

function redisCfg(){
  if(process.env.REDIS_URL) return { tipo: "url", url: process.env.REDIS_URL };
  const url = process.env.KV_REST_API_URL || process.env.UPSTASH_REDIS_REST_URL;
  const token = process.env.KV_REST_API_TOKEN || process.env.UPSTASH_REDIS_REST_TOKEN;
  if(url && token) return { tipo: "rest", url: url.replace(/\/$/, ""), token };
  return null;
}

async function clienteUrl(cfg){
  // reaproveita a conexão enquanto a função fica "quente" na Vercel
  if(globalThis.__redisCliente && globalThis.__redisCliente.isOpen) return globalThis.__redisCliente;
  const { createClient } = require("redis");
  const c = createClient({ url: cfg.url, socket: { connectTimeout: 8000, reconnectStrategy: false } });
  c.on("error", () => {});
  await c.connect();
  globalThis.__redisCliente = c;
  return c;
}

async function redis(cfg, cmd){
  if(cfg.tipo === "url"){
    const c = await clienteUrl(cfg);
    return c.sendCommand(cmd.map(String));
  }
  const r = await fetch(cfg.url, {
    method: "POST",
    headers: { Authorization: `Bearer ${cfg.token}`, "Content-Type": "application/json" },
    body: JSON.stringify(cmd),
  });
  const j = await r.json();
  if(!r.ok || j.error) throw new Error(`redis ${cmd[0]}: ${j.error || r.status}`);
  return j.result;
}

async function redisPipeline(cfg, cmds){
  if(cfg.tipo === "url"){
    const c = await clienteUrl(cfg);
    for(let i = 0; i < cmds.length; i += 100){
      const m = c.multi();
      for(const cmd of cmds.slice(i, i + 100)) m.addCommand(cmd.map(String));
      await m.exec();
    }
    return;
  }
  for(let i = 0; i < cmds.length; i += 100){
    const lote = cmds.slice(i, i + 100);
    const r = await fetch(`${cfg.url}/pipeline`, {
      method: "POST",
      headers: { Authorization: `Bearer ${cfg.token}`, "Content-Type": "application/json" },
      body: JSON.stringify(lote),
    });
    const j = await r.json();
    if(!r.ok) throw new Error(`redis pipeline: ${r.status}`);
    const erro = (Array.isArray(j) ? j : []).find(x => x && x.error);
    if(erro) throw new Error(`redis pipeline: ${erro.error}`);
  }
}

function hashParaObjeto(flat){
  const o = {};
  if(!Array.isArray(flat)) return o;
  for(let i = 0; i + 1 < flat.length; i += 2){
    try{ o[flat[i]] = JSON.parse(flat[i + 1]); }catch(e){ /* ignora valor corrompido */ }
  }
  return o;
}

async function lerTudo(cfg){
  const out = {};
  for(const c of COLS) out[c] = hashParaObjeto(await redis(cfg, ["HGETALL", KEY(c)]));
  return out;
}

async function semearSePreciso(cfg){
  const feito = await redis(cfg, ["GET", "painel:seeded"]);
  if(feito) return false;
  let seed;
  try{ seed = require("../ajustes/seed_painel.json"); }catch(e){ seed = null; }
  const cmds = [];
  if(seed){
    for(const c of COLS){
      for(const [id, doc] of Object.entries(seed[c] || {})) cmds.push(["HSET", KEY(c), id, JSON.stringify(doc)]);
    }
  }
  cmds.push(["SET", "painel:seeded", new Date().toISOString()]);
  await redisPipeline(cfg, cmds);
  return true;
}

// Registros gravados no repositório (ajustes/importar.json) entram no banco uma vez, por conteúdo do arquivo.
// É o caminho para o Claude lançar transferências e fechamentos sem acesso direto ao banco: ele faz o push,
// a Vercel publica, e na próxima leitura o painel importa. HSETNX: nunca sobrescreve o que já está gravado
// (o que o Financeiro fez no painel vence); "atualizar" substitui; "remover" apaga ids listados. Cada versão do arquivo é aplicada uma vez.
async function importarRepositorio(cfg){
  let imp, texto;
  try{ imp = require("../ajustes/importar.json"); texto = JSON.stringify(imp); }catch(e){ return false; }
  const hash = require("crypto").createHash("sha1").update(texto).digest("hex").slice(0, 16);
  const chave = `painel:import:${hash}`;
  if(await redis(cfg, ["GET", chave])) return false;
  // Só grava o que falta ou mudou: lê o banco (3 comandos) e compara. Antes, cada versão do arquivo regravava
  // todos os registros (milhares de comandos por publicação) e estourou o limite mensal do plano grátis da Upstash.
  const atual = {};
  for(const c of COLS){
    const flat = await redis(cfg, ["HGETALL", KEY(c)]);
    const m = {}; if(Array.isArray(flat)) for(let i = 0; i + 1 < flat.length; i += 2) m[flat[i]] = flat[i + 1];
    atual[c] = m;
  }
  const cmds = [];
  for(const c of COLS){
    for(const [id, doc] of Object.entries(imp[c] || {})) if(!(id in atual[c]) && !travado(c, id, doc, hash)) cmds.push(["HSETNX", KEY(c), id, JSON.stringify(doc)]);
    for(const [id, doc] of Object.entries((imp.atualizar && imp.atualizar[c]) || {})){   // "atualizar": substitui mesmo se já existir
      const s = JSON.stringify(doc);
      if(atual[c][id] !== s && !travado(c, id, doc, hash)) cmds.push(["HSET", KEY(c), id, s]);
    }
    for(const id of (imp.remover && imp.remover[c]) || []) if((id in atual[c] || (imp[c] && id in imp[c])) && !travado(c, id, null, hash)) cmds.push(["HDEL", KEY(c), id]);
  }
  cmds.push(["SET", chave, new Date().toISOString()], ["INCR", "painel:ver"]);
  await redisPipeline(cfg, cmds);
  return true;
}

// Semeadura e importação rodam uma vez por instância "quente" da função: a consulta de versão (a cada 5 s
// em cada painel aberto) fica em um único comando no Redis.
async function preparar(cfg){
  if(globalThis.__painelPronto) return;
  await semearSePreciso(cfg);
  await importarRepositorio(cfg);
  globalThis.__painelPronto = true;
}

// Meses fechados (ajustes/meses_fechados.json) e dias fechados (ajustes/dias_fechados.json): nenhum ajuste ou fechamento
// desse mês/dia entra, muda ou sai do banco
// pelo painel nem pela importação do repositório. Para alterar algo, o mês sai do arquivo (com autorização) e volta depois.
function mesesFechados(){
  try{ return require("../ajustes/meses_fechados.json") || {}; }catch(e){ return {}; }
}
function mesDe(c, id, doc){
  if(c === "vistos") return null;                                   // "visto" é só marcação de leitura, não altera valor
  const m = doc && typeof doc.data === "string" && doc.data.match(/^\d{4}-\d{2}/);
  if(m) return m[0];
  const i = String(id || "").match(/(\d{4}-\d{2})-\d{2}/);             // ids: <loja>_<data>_<cupom>_... e <loja>_<mod>_<data>
  return i ? i[1] : null;
}
// Dias fechados (ajustes/dias_fechados.json): mesma trava, por dia de movimento. Vale para qualquer ajuste ou
// fechamento cujo "data" (ou a data embutida no id) seja um dia conferido e travado.
function diasFechados(){
  try{ return require("../ajustes/dias_fechados.json") || {}; }catch(e){ return {}; }
}
function diaDe(c, id, doc){
  if(c === "vistos") return null;
  const m = doc && typeof doc.data === "string" && doc.data.match(/^\d{4}-\d{2}-\d{2}/);
  if(m) return m[0];
  const i = String(id || "").match(/(\d{4}-\d{2}-\d{2})/);
  return i ? i[1] : null;
}
function travado(c, id, doc, hashImport){
  const mes = mesDe(c, id, doc);
  let t = mes && mesesFechados()[mes], rotulo = `mês ${mes}`, dia = null;
  if(!t){
    dia = diaDe(c, id, doc);
    t = dia && diasFechados()[dia];
    if(!t) return null;
    rotulo = `dia ${dia.slice(8, 10)}/${dia.slice(5, 7)}`;
  }
  if(hashImport && t.importar_hash === hashImport) return null;   // a versão do importar.json selada junto com a trava ainda entra
  const { snapshot, ...resto } = t;                                // o retrato dos números não precisa viajar na resposta
  return { mes, dia, rotulo, ...resto };
}

// Mesmo resultado que a importação produz no banco, lido direto dos arquivos (seed + importar.json).
function dadosDoRepositorio(){
  const out = { ajustes: {}, fechamentos: {}, vistos: {} };
  let seed = null, imp = null;
  try{ seed = require("../ajustes/seed_painel.json"); }catch(e){}
  try{ imp = require("../ajustes/importar.json"); }catch(e){}
  for(const c of COLS){
    Object.assign(out[c], (seed && seed[c]) || {});
    for(const [id, doc] of Object.entries((imp && imp[c]) || {})) if(!(id in out[c])) out[c][id] = doc;
    Object.assign(out[c], (imp && imp.atualizar && imp.atualizar[c]) || {});
    for(const id of (imp && imp.remover && imp.remover[c]) || []) delete out[c][id];
  }
  return out;
}

function corpo(req){
  if(req.body === undefined || req.body === null) return null;
  if(typeof req.body === "string"){ try{ return JSON.parse(req.body); }catch(e){ return null; } }
  if(Buffer.isBuffer(req.body)){ try{ return JSON.parse(req.body.toString("utf8")); }catch(e){ return null; } }
  return req.body;
}

function idValido(id){ return typeof id === "string" && id.length > 0 && id.length <= 300 && !/[\s\/]/.test(id); }

module.exports = async (req, res) => {
  res.setHeader("Cache-Control", "no-store");
  res.setHeader("Content-Type", "application/json; charset=utf-8");

  const cfg = redisCfg();
  if(!cfg){
    res.statusCode = 503;
    return res.end(JSON.stringify({ erro: "Falta o banco: em Storage, crie um Redis (plano Free) e conecte ao projeto; depois Redeploy." }));
  }
  // Senha é opcional: só é exigida se PAINEL_SENHA estiver definida na Vercel.
  const senha = process.env.PAINEL_SENHA;
  if(senha && req.headers["x-senha"] !== senha){
    res.statusCode = 401;
    return res.end(JSON.stringify({ erro: "senha" }));
  }

  const q = req.query || {};
  try{
    if(req.method === "GET"){
      try{ await preparar(cfg); }
      catch(e){
        // Banco fora (ex.: limite mensal da Upstash, 30/12): monta o painel com o que está no repositório, só leitura.
        if(q.ver === "repo") return res.end(JSON.stringify({ same: true, ver: "repo" }));
        const dados = dadosDoRepositorio();
        dados.pode_escrever = false; dados.ver = "repo";
        dados.aviso = `Banco indisponível (${String(e && e.message || e).slice(0, 120)}): painel em modo consulta, com as transferências e os fechamentos gravados no repositório. Nada pode ser gravado até o banco voltar.`;
        return res.end(JSON.stringify(dados));
      }
      // ?ver=N: o painel pergunta se mudou algo desde a versão N; se não, resposta curta
      const ver = Number(await redis(cfg, ["GET", "painel:ver"])) || 0;
      if(q.ver !== undefined && Number(q.ver) === ver) return res.end(JSON.stringify({ same: true, ver }));
      const dados = await lerTudo(cfg);
      dados.pode_escrever = true;
      dados.ver = ver;
      return res.end(JSON.stringify(dados));
    }
    const c = q.c, id = q.id;
    if(!COLS.includes(c) || !idValido(id)){
      res.statusCode = 400;
      return res.end(JSON.stringify({ erro: "coleção ou id inválido" }));
    }
    if(req.method === "PUT"){
      const doc = corpo(req);
      if(!doc || typeof doc !== "object" || Array.isArray(doc)){
        res.statusCode = 400;
        return res.end(JSON.stringify({ erro: "corpo precisa ser um objeto JSON" }));
      }
      const t = travado(c, id, doc);
      if(t){
        res.statusCode = 423;
        return res.end(JSON.stringify({ erro: `${t.rotulo} fechado em ${t.fechado_em}: valores travados, nada é gravado sem autorização`, fechado: t }));
      }
      await redis(cfg, ["HSET", KEY(c), id, JSON.stringify(doc)]);
      const ver = await redis(cfg, ["INCR", "painel:ver"]);
      return res.end(JSON.stringify({ ok: true, ver }));
    }
    if(req.method === "DELETE"){
      const t = travado(c, id);
      if(t){
        res.statusCode = 423;
        return res.end(JSON.stringify({ erro: `${t.rotulo} fechado em ${t.fechado_em}: valores travados, nada é apagado sem autorização`, fechado: t }));
      }
      await redis(cfg, ["HDEL", KEY(c), id]);
      const ver = await redis(cfg, ["INCR", "painel:ver"]);
      return res.end(JSON.stringify({ ok: true, ver }));
    }
    res.statusCode = 405;
    return res.end(JSON.stringify({ erro: "método" }));
  }catch(e){
    res.statusCode = 500;
    return res.end(JSON.stringify({ erro: String(e && e.message || e) }));
  }
};
