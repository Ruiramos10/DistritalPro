// Ligação da DistritalPro à base de dados (Supabase).
//
// Os dados de cada associação ficam em registos separados (uma linha por
// equipa, por perfil de clube, por código…), por isso dois clubes a inscrever
// ao mesmo tempo já não se apagam um ao outro. As regras de acesso são
// verificadas no servidor:
//   · qualquer pessoa vê o que é público (equipas inscritas, quadros);
//   · um clube só grava com o seu código, verificado no servidor;
//   · só o Gabinete da associação (com conta própria) lê e grava o resto.
import { createClient } from "@supabase/supabase-js";
import { SUPABASE_URL, SUPABASE_ANON_KEY } from "./supabase-config.js";

const sb = createClient(SUPABASE_URL, SUPABASE_ANON_KEY, {
  auth: { persistSession: false, autoRefreshToken: true },
});

const LIMITE = 5000;
const emailDoId = (id) => `${String(id || "").trim().toLowerCase()}@gabinete.distritalpro.pt`;
const falhou = (r) => { if (r.error) throw new Error(r.error.message || String(r.error)); return r.data; };

// O que foi gravado/lido pela última vez — para só enviar o que mudou e só
// apagar o que o Gabinete retirou (nunca o que outro clube acabou de inscrever).
const cache = { equipas: new Map(), perfis: new Map(), codigos: new Map(), pedidos: new Map(), apagadas: new Set() };
const json = (o) => JSON.stringify(o);

function lembrar(mapa, entradas) {
  mapa.clear();
  entradas.forEach(([k, v]) => mapa.set(k, json(v)));
}

async function sincronizarTabela({ tabela, assoc, mapa, atuais, linha, chave = "id", apagar }) {
  const mudadas = [];
  for (const [k, v] of atuais) if (mapa.get(k) !== json(v)) mudadas.push([k, v]);
  const removidas = [...mapa.keys()].filter((k) => !atuais.has(k));
  for (let i = 0; i < mudadas.length; i += 200) {
    falhou(await sb.from(tabela).upsert(mudadas.slice(i, i + 200).map(([k, v]) => linha(k, v)), { onConflict: chave }));
  }
  for (let i = 0; i < removidas.length; i += 200) {
    falhou(await apagar(removidas.slice(i, i + 200)));
  }
  mudadas.forEach(([k, v]) => mapa.set(k, json(v)));
  removidas.forEach((k) => mapa.delete(k));
  return mudadas.length + removidas.length;
}

const linhaParaResultado = (r) => ({
  id: r.id, compId: r.comp_id, casaId: r.casa_id, foraId: r.fora_id, casaClube: r.casa_clube, foraClube: r.fora_clube,
  gc: r.gc, gf: r.gf, data: r.data_jogo, estado: r.estado, motivo: r.motivo, registadoEm: r.registado_em, respondidoEm: r.respondido_em,
});

const dp = {
  emailDoId,

  // ---------- leitura pública ----------
  async carregar(assoc) {
    const [p, e, pd, cc] = await Promise.all([
      sb.from("dp_publico").select("dados").eq("assoc", assoc).maybeSingle(),
      sb.from("dp_equipas").select("dados").eq("assoc", assoc).order("ordem").range(0, LIMITE - 1),
      sb.from("dp_pedidos").select("id,dados").eq("assoc", assoc).order("criado_em").range(0, LIMITE - 1),
      sb.rpc("dp_clubes_com_codigo", { p_assoc: assoc }),
    ]);
    const publico = falhou(p);
    const equipas = falhou(e).map((r) => r.dados);
    const pedidos = falhou(pd).map((r) => ({ ...r.dados, id: r.id }));
    lembrar(cache.equipas, equipas.map((t) => [t.id, t]));
    lembrar(cache.pedidos, pedidos.map((x) => [x.id, x]));
    return { publico: publico ? publico.dados : null, equipas, pedidos, comCodigo: falhou(cc) || [] };
  },

  // Equipas e pedidos atuais (para ir buscando as inscrições de outros clubes).
  async atualizar(assoc) {
    const [e, pd] = await Promise.all([
      sb.from("dp_equipas").select("dados").eq("assoc", assoc).order("ordem").range(0, LIMITE - 1),
      sb.from("dp_pedidos").select("id,dados").eq("assoc", assoc).order("criado_em").range(0, LIMITE - 1),
    ]);
    const equipas = falhou(e).map((r) => r.dados).filter((t) => !cache.apagadas.has(t.id));
    const pedidos = falhou(pd).map((r) => ({ ...r.dados, id: r.id }));
    // As que já existiam no servidor passam a ser "conhecidas".
    equipas.forEach((t) => { if (!cache.equipas.has(t.id)) cache.equipas.set(t.id, json(t)); });
    pedidos.forEach((x) => { if (!cache.pedidos.has(x.id)) cache.pedidos.set(x.id, json(x)); });
    return { equipas, pedidos };
  },

  // ---------- Gabinete ----------
  async entrar(id, password) {
    const r = await sb.auth.signInWithPassword({ email: emailDoId(id), password });
    if (r.error) return { ok: false, motivo: r.error.message };
    const g = await sb.from("dp_gabinetes").select("assoc").eq("user_id", r.data.user.id).maybeSingle();
    if (g.error || !g.data) { await sb.auth.signOut(); return { ok: false, motivo: "Esta conta não está ligada a nenhuma associação." }; }
    return { ok: true, assoc: g.data.assoc };
  },
  async sair() { await sb.auth.signOut(); },
  async mudarPassword(nova) { falhou(await sb.auth.updateUser({ password: nova })); },

  async carregarGabinete(assoc) {
    const [pv, pf, cd] = await Promise.all([
      sb.from("dp_privado").select("dados").eq("assoc", assoc).maybeSingle(),
      sb.from("dp_perfis").select("clube_id,dados").eq("assoc", assoc).range(0, LIMITE - 1),
      sb.from("dp_codigos").select("clube_id,hash").eq("assoc", assoc).range(0, LIMITE - 1),
    ]);
    const privado = falhou(pv);
    const perfis = Object.fromEntries(falhou(pf).map((r) => [r.clube_id, r.dados]));
    const codigos = Object.fromEntries(falhou(cd).map((r) => [r.clube_id, r.hash]));
    lembrar(cache.perfis, Object.entries(perfis));
    lembrar(cache.codigos, Object.entries(codigos));
    return { privado: privado ? privado.dados : null, perfis, codigos };
  },

  // Grava tudo o que o Gabinete mudou. Devolve o nº de registos enviados.
  async guardarGabinete(assoc, { publico, privado, equipas, perfis, codigos, pedidos }) {
    let n = 0;
    falhou(await sb.from("dp_publico").upsert({ assoc, dados: publico, atualizado: new Date().toISOString() }));
    falhou(await sb.from("dp_privado").upsert({ assoc, dados: privado, atualizado: new Date().toISOString() }));
    n += 2;
    n += await sincronizarTabela({
      tabela: "dp_equipas", assoc, mapa: cache.equipas,
      atuais: new Map(equipas.map((t) => [t.id, t])),
      linha: (id, t) => ({ id, assoc, clube_id: t.clubeId, competicao_id: t.competicaoId, dados: t }),
      apagar: (ids) => { ids.forEach((id) => cache.apagadas.add(id)); return sb.from("dp_equipas").delete().eq("assoc", assoc).in("id", ids); },
    });
    n += await sincronizarTabela({
      tabela: "dp_perfis", assoc, mapa: cache.perfis, chave: "assoc,clube_id",
      atuais: new Map(Object.entries(perfis || {})),
      linha: (k, v) => ({ assoc, clube_id: k, dados: v, atualizado: new Date().toISOString() }),
      apagar: (ids) => sb.from("dp_perfis").delete().eq("assoc", assoc).in("clube_id", ids),
    });
    n += await sincronizarTabela({
      tabela: "dp_codigos", assoc, mapa: cache.codigos, chave: "assoc,clube_id",
      atuais: new Map(Object.entries(codigos || {})),
      linha: (k, v) => ({ assoc, clube_id: k, hash: v }),
      apagar: (ids) => sb.from("dp_codigos").delete().eq("assoc", assoc).in("clube_id", ids),
    });
    n += await sincronizarTabela({
      tabela: "dp_pedidos", assoc, mapa: cache.pedidos,
      atuais: new Map((pedidos || []).map((x) => [x.id, x])),
      linha: (id, x) => ({ id, assoc, clube_id: x.clubeId || "", dados: x }),
      apagar: (ids) => sb.from("dp_pedidos").delete().eq("assoc", assoc).in("id", ids),
    });
    return n;
  },

  async arquivar(assoc, epoca, dados) {
    falhou(await sb.from("dp_arquivo").insert({ assoc, epoca, dados }));
  },

  // ---------- Clubes (o código é verificado no servidor) ----------
  async entrarClube(assoc, clubeId, codigo) {
    return falhou(await sb.rpc("dp_entrar_clube", { p_assoc: assoc, p_clube: clubeId, p_codigo: codigo }));
  },
  async guardarPerfil(assoc, clubeId, codigo, perfil) {
    falhou(await sb.rpc("dp_guardar_perfil", { p_assoc: assoc, p_clube: clubeId, p_codigo: codigo, p_perfil: perfil }));
  },
  async inscrever(assoc, clubeId, codigo, equipas) {
    falhou(await sb.rpc("dp_inscrever", { p_assoc: assoc, p_clube: clubeId, p_codigo: codigo, p_equipas: equipas }));
    equipas.forEach((t) => cache.equipas.set(t.id, json(t)));
  },
  async adicionarPedido(assoc, clubeId, codigo, pedido) {
    falhou(await sb.rpc("dp_pedido_adicionar", { p_assoc: assoc, p_clube: clubeId, p_codigo: codigo, p_pedido: pedido }));
    cache.pedidos.set(pedido.id, json(pedido));
  },
  async removerPedido(assoc, clubeId, codigo, id) {
    falhou(await sb.rpc("dp_pedido_remover", { p_assoc: assoc, p_clube: clubeId, p_codigo: codigo, p_id: id }));
    cache.pedidos.delete(id);
  },


  // ---------- Resultados do 1.º momento (Sub-11 e Sub-13) ----------
  async resultadosClube(assoc, clubeId, codigo) {
    return falhou(await sb.rpc("dp_resultados_clube", { p_assoc: assoc, p_clube: clubeId, p_codigo: codigo })).map(linhaParaResultado);
  },
  async registarResultado(assoc, clubeId, codigo, r) {
    falhou(await sb.rpc("dp_resultado_registar", { p_assoc: assoc, p_clube: clubeId, p_codigo: codigo, p_comp: r.compId, p_casa: r.casaId, p_fora: r.foraId, p_gc: r.gc, p_gf: r.gf, p_data: r.data || null }));
  },
  async responderResultado(assoc, clubeId, codigo, id, aceita, motivo) {
    falhou(await sb.rpc("dp_resultado_responder", { p_assoc: assoc, p_clube: clubeId, p_codigo: codigo, p_id: id, p_aceita: aceita, p_motivo: motivo || null }));
  },
  async resultadosGabinete(assoc) {
    return falhou(await sb.from("dp_resultados").select("*").eq("assoc", assoc).range(0, LIMITE - 1)).map(linhaParaResultado);
  },
  async guardarResultadoGabinete(assoc, r) {
    falhou(await sb.from("dp_resultados").upsert({
      id: r.id, assoc, comp_id: r.compId, casa_id: r.casaId, fora_id: r.foraId, casa_clube: r.casaClube, fora_clube: r.foraClube,
      gc: r.gc, gf: r.gf, data_jogo: r.data || null, estado: r.estado, motivo: r.motivo || null, respondido_em: new Date().toISOString(),
    }));
  },
  async apagarResultadoGabinete(assoc, id) { falhou(await sb.from("dp_resultados").delete().eq("assoc", assoc).eq("id", id)); },

  // ---------- Erros e diagnóstico ----------
  async registarErros(assoc, lista) {
    if (!lista.length) return;
    falhou(await sb.from("dp_erros").insert(lista.map((dados) => ({ assoc, dados }))));
  },
  async lerErros(assoc) {
    return falhou(await sb.from("dp_erros").select("dados,em").eq("assoc", assoc).order("em", { ascending: false }).limit(50))
      .map((r) => ({ ...r.dados, t: r.dados.t || r.em }));
  },
  async limparErros(assoc) { falhou(await sb.from("dp_erros").delete().eq("assoc", assoc)); },
  async testar() { return falhou(await sb.rpc("dp_ping")); },
};

if (typeof window !== "undefined") window.dp = dp;
export default dp;
