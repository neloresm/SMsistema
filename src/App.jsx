/* SM-BUILD: entrada-em-toda-compra-2026-12-04 */
import React, { useState, useMemo, useEffect, useRef } from "react";
import { createPortal } from "react-dom";
import {
  BarChart, Bar, PieChart, Pie, Cell, XAxis, YAxis, Tooltip,
  ResponsiveContainer, CartesianGrid, Legend, LineChart, Line, LabelList,
} from "recharts";
import { supabase } from "./supabase";
import * as XLSX from "xlsx-js-style";

/* =========================================================================
   SM SISTEMA — Gestão de Gado de Elite  (compra por cotas)
   ========================================================================= */

/* ------------------------------ utilidades ----------------------------- */
const BRL = new Intl.NumberFormat("pt-BR", { style: "currency", currency: "BRL" });
const fmt = (n) => BRL.format(Number(n || 0));
const uid = () => Math.random().toString(36).slice(2, 9);
const today = () => new Date().toISOString().slice(0, 10);
function num(v) {
  if (v == null || v === "") return 0;
  if (typeof v === "string") v = v.replace(/\s/g, "").replace(/%/g, "").replace(",", ".");
  const n = parseFloat(v);
  return isNaN(n) ? 0 : n;
}
const lc = (v) => (v ?? "").toString().toLowerCase();
const norm = (v) => (v ?? "").toString().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
const dataBR = (s) => (s ? new Date(s + "T00:00:00").toLocaleDateString("pt-BR") : "—");

/* Tradução de erros comuns do Supabase Auth */
function traduzErro(msg) {
  const m = lc(msg);
  if (m.includes("invalid login credentials")) return "E-mail ou senha incorretos.";
  if (m.includes("already registered") || m.includes("already been registered")) return "Este e-mail já possui cadastro. Use 'Entrar'.";
  if (m.includes("password should be at least")) return "A senha deve ter ao menos 6 caracteres.";
  if (m.includes("invalid email") || m.includes("validate email")) return "Informe um e-mail válido.";
  if (m.includes("email not confirmed")) return "E-mail ainda não confirmado. Confira sua caixa de entrada (ou peça ao administrador para desativar a confirmação de e-mail no Supabase).";
  if (m.includes("rate limit") || m.includes("too many")) return "Muitas tentativas. Aguarde um minuto e tente de novo.";
  if (m.includes("network") || m.includes("fetch")) return "Falha de conexão. Verifique sua internet.";
  return msg || "Erro inesperado. Tente novamente.";
}
function addMonths(s, n) {
  if (!s) return "";
  const d = new Date(s + "T00:00:00");
  d.setMonth(d.getMonth() + n);
  return d.toISOString().slice(0, 10);
}
/* regra única: 1º vencimento = dia 15 do mês seguinte à data da compra (vazio se a data estiver vazia) */
function primeiroVencDaCompra(data) {
  const m = /^(\d{4})-(\d{2})-\d{2}$/.exec(data || "");
  if (!m) return "";
  let y = +m[1], mo = +m[2] + 1;
  if (mo > 12) { mo = 1; y += 1; }
  return `${String(y).padStart(4, "0")}-${String(mo).padStart(2, "0")}-15`;
}
function idade(nasc) {
  if (!nasc) return "—";
  const d = new Date(nasc), h = new Date();
  let a = h.getFullYear() - d.getFullYear(), m = h.getMonth() - d.getMonth();
  if (h.getDate() < d.getDate()) m--;
  if (m < 0) { a--; m += 12; }
  if (a < 0) return "—";
  return a > 0 ? `${a}a ${m}m` : `${m} meses`;
}
function mesesDe(nasc) {
  if (!nasc) return null;
  const d = new Date(nasc), h = new Date();
  let m = (h.getFullYear() - d.getFullYear()) * 12 + (h.getMonth() - d.getMonth());
  if (h.getDate() < d.getDate()) m--;
  return m < 0 ? null : m;
}
// idade em anos e meses completos, calculada na data de geração (sem arredondar).
// Lê a data por partes (aaaa-mm-dd) para não sofrer com fuso horário.
function idadeTexto(nasc) {
  if (!nasc) return "";
  const p = String(nasc).slice(0, 10).split("-").map(Number);
  const [y, mo, da] = p;
  if (!y || !mo || !da) return "";
  const h = new Date();
  let m = (h.getFullYear() - y) * 12 + (h.getMonth() + 1 - mo);
  if (h.getDate() < da) m--;
  if (m < 0) return "";
  const anos = Math.floor(m / 12), meses = m % 12;
  const ya = anos === 1 ? "1 ano" : `${anos} anos`;
  const ma = meses === 1 ? "1 mês" : `${meses} meses`;
  if (anos > 0 && meses > 0) return `${ya} e ${ma}`;
  if (anos > 0) return ya;        // anos exatos → só anos
  return ma;                      // menos de 1 ano → só meses
}
// dias entre duas datas ISO (aaaa-mm-dd)
function diasEntre(a, b) {
  if (!a || !b) return null;
  const d1 = new Date(a + "T00:00:00"), d2 = new Date(b + "T00:00:00");
  return Math.round((d2 - d1) / 86400000);
}
// pesagens ordenadas por data, com GMD (kg/dia) entre pesagens consecutivas
function pesagensCalc(a) {
  const lista = (a && a.pesagens || []).filter((p) => p && p.data && num(p.peso) > 0)
    .slice().sort((x, y) => (x.data || "").localeCompare(y.data || ""));
  return lista.map((p, i) => {
    let gmd = null, dias = null;
    if (i > 0) {
      const ant = lista[i - 1];
      dias = diasEntre(ant.data, p.data);
      if (dias && dias > 0) gmd = Math.round(((num(p.peso) - num(ant.peso)) / dias) * 1000) / 1000;
    }
    return { ...p, peso: num(p.peso), gmd, dias, ordem: i + 1 };
  });
}
/* Fase automática da fêmea: Bezerra (0–12m), Novilha (13–35m), Matriz (36m+ ou após 1º parto registrado) */
function faseAnimal(a, ativos) {
  if (!a || a.tipo !== "animal") return null;
  if ((a.sexo || "").toLowerCase() !== "fêmea") return null;
  const parida = (ativos || []).some((x) => x && x.tipo === "prenhez" && lc(x.status) === "parida" && x.doadora && a.nome && lc(x.doadora) === lc(a.nome));
  if (parida) return "Matriz";
  const m = mesesDe(a.nascimento);
  if (m == null) return null;
  if (m <= 12) return "Bezerra";
  if (m <= 35) return "Novilha";
  return "Matriz";
}

/* ------------------------ motor financeiro (cotas) --------------------- */
function comissaoCalc(a) {
  a = a || {};
  const valor = num(a.valorParcela);
  const qtd = Math.max(0, Math.round(num(a.parcelas)));
  const pct = a.comissaoPct === "" || a.comissaoPct == null ? 8 : num(a.comissaoPct);
  const cota = valor * qtd + num(a.entradaValor); // valor total da minha compra = entrada + parcela × quantidade
  // A comissão incide SEMPRE sobre o valor total da minha compra, nunca sobre o valor total estimado do animal.
  return { pct, base: "Valor total da minha compra", total: cota * pct / 100 };
}
/* pagamentos de comissão registrados na ficha (ou no pacote). O valor guardado é SEMPRE a parte da SM:
   quando o usuário informa o total pago pela sociedade, o sistema já grava total × % da SM. */
const comissaoPagamentosDe = (a) => ((a && a.comissaoPagamentos) || []).filter((p) => p && num(p.valor) > 0);
// regra da SM: a comissão é paga na hora da compra. Sem pagamentos lançados na ficha, ela conta como paga
// integralmente na data da compra — a não ser que a ficha marque "ainda não paga" (comissaoNaCompra = false).
// Quando há pagamentos lançados (ex.: pagamento parcial), valem só eles.
const comissaoNaCompra = (a) => !!a && !comissaoPagamentosDe(a).length && a.comissaoNaCompra !== false && (!a.dataCompra || a.dataCompra <= today());
const comissaoPaga = (a) => { const l = comissaoPagamentosDe(a); return l.length ? l.reduce((s, p) => s + num(p.valor), 0) : comissaoNaCompra(a) ? comissaoCalc(a).total : 0; };
// quantidade de pagamentos considerados (o automático da compra conta como 1)
const comissaoQtdPag = (a) => { const n = comissaoPagamentosDe(a).length; return n || (comissaoNaCompra(a) && comissaoCalc(a).total > 0 ? 1 : 0); };

/* ------------------------ pacotes (várias doadoras) --------------------- *
 * O pacote é UM registro (tipo "pacote") com os dados da compra: leilão, lotes, sociedade,
 * parcelas e comissão — por isso entra uma única vez nos totais. Cada doadora continua sendo
 * uma ficha própria de aspiração/prenhez (pacoteId aponta para o pacote), sem valores de compra,
 * e mantém todo o acompanhamento individual (status, diagnóstico, nascimento, vínculos). */
const ehPacote = (a) => !!a && a.tipo === "pacote";
const TIPO_PAC_TXT = { aspiracao: "Pacote de aspirações", prenhez: "Pacote de prenhezes" };
const doPacote = (ativos, id) => (id ? (ativos || []).filter((x) => x && x.pacoteId === id && x.tipo !== "pacote").sort((x, y) => (num(x.pacoteOrdem) || 999) - (num(y.pacoteOrdem) || 999)) : []);
const pacoteDe = (ativos, a) => (a && a.pacoteId ? (ativos || []).find((x) => x && x.id === a.pacoteId) || null : null);
function rotuloPacote(p) {
  p = p || {};
  return `${TIPO_PAC_TXT[p.subtipo] || "Pacote"}${p.leilao ? `: ${p.leilao}` : ""}${p.lote ? ` · lote ${p.lote}` : ""}`;
}
/* campos de compra que ficam SÓ no pacote (as doadoras não carregam valores) */
const CAMPOS_COMPRA_PACOTE = ["leilao", "dataCompra", "vendedor", "lote", "obsCompra", "porcentagemComprada", "entradaValor", "valorParcela", "parcelas", "primeiroVenc", "comissaoPct", "frete", "outros"];
/* situação do pacote para a fila de aprovação */
function statusPacotePref(d) {
  if (!(num(d.porcentagemComprada) > 0)) return { status: "conferir", motivo: "% da SM não informado" };
  const soc = (d.socios || []).filter((s) => s && (s.nome || "").trim());
  if (soc.length) { const tot = num(d.porcentagemComprada) + soc.reduce((s, x) => s + num(x.pct), 0); if (Math.abs(tot - 100) > 0.5) return { status: "conferir", motivo: `SM + sócios somam ${Math.round(tot * 100) / 100}%` }; }
  if (!(d.doadoras || []).some((x) => x && (x.doadora || "").trim())) return { status: "conferir", motivo: "nenhuma doadora informada" };
  return { status: "ok", motivo: "" };
}
/* gera/atualiza parcelas preservando pagamentos; auto-paga vencidas se marcado */
function ensureParcelas(a) {
  a = a || {};
  const qtd = Math.max(0, Math.round(num(a.parcelas)));
  const valor = num(a.valorParcela);
  const entrada = num(a.entradaValor);           // 1ª parcela com valor próprio (opcional); 0 = parcelas todas iguais
  const temEntrada = entrada > 0;
  const prev = a.parcelasList || [];
  const hoje = today();
  const list = [];
  const nTotal = (temEntrada ? 1 : 0) + qtd;     // entrada (quando houver) + parcelas iguais
  for (let i = 0; i < nTotal; i++) {
    const p = prev[i] || {};
    const ehEntrada = temEntrada && i === 0;
    const vParc = ehEntrada ? entrada : valor;   // 1ª é a entrada; as demais, o valor da parcela
    const venc = addMonths(a.primeiroVenc, i);   // entrada no 1º vencimento; parcelas nos meses seguintes
    let valorPago = p.valorPago != null ? num(p.valorPago) : (p.pago ? vParc : 0);
    let isAuto = false;
    let dataPagamento = p.dataPagamento || "";
    // toda parcela com vencimento já ocorrido (ou hoje) é considerada paga automaticamente pela data atual
    if (venc && venc <= hoje) { valorPago = vParc; isAuto = true; dataPagamento = venc; }
    if (valorPago === 0) dataPagamento = "";
    list.push({ numero: i + 1, venc, valor: vParc, valorPago, auto: isAuto, dataPagamento, socio: p.socio || "", comprovante: p.comprovante || "", obs: p.obs || "", ehEntrada });
  }
  return list;
}
const parcStatus = (p) => (num(p.valorPago) >= p.valor && p.valor > 0 ? "pago" : num(p.valorPago) > 0 ? "parcial" : p.venc && p.venc < today() ? "vencido" : "aberto");
/* parcelas de uma compra de participação adicional (não mexe nas parcelas originais) */
function parcelasCompraAdic(c) {
  c = c || {};
  const qtd = Math.max(0, Math.round(num(c.parcelas)));
  const valor = num(c.valorParcela);
  const entrada = num(c.entradaValor);             // 1ª parcela da compra adicional com valor próprio (opcional)
  const temEntrada = entrada > 0;
  const prev = c.parcelasList || [];
  const hoje = today();
  const list = [];
  const nTotal = (temEntrada ? 1 : 0) + qtd;
  for (let i = 0; i < nTotal; i++) {
    const p = prev[i] || {};
    const ehEntrada = temEntrada && i === 0;
    const vParc = ehEntrada ? entrada : valor;
    const venc = addMonths(c.dataInicial, i);
    let valorPago = p.valorPago != null ? num(p.valorPago) : 0;
    let isAuto = false; let dataPagamento = p.dataPagamento || "";
    if (venc && venc <= hoje) { valorPago = vParc; isAuto = true; dataPagamento = venc; }
    if (valorPago === 0) dataPagamento = "";
    list.push({ numero: i + 1, venc, valor: vParc, valorPago, auto: isAuto, dataPagamento, obs: p.obs || "", origem: "adicional", ehEntrada });
  }
  return list;
}
/* #2 VALORIZAÇÃO: % total negociado numa venda de participação (soma das linhas; retrocompat pctVendida) */
function pctNegociado(v) {
  if (!v) return 0;
  if (Array.isArray(v.linhas) && v.linhas.length) return v.linhas.reduce((s, l) => s + num(l.pct), 0);
  return num(v.pctVendida);
}
/* valor INTEGRAL (100%) do animal pela venda de participação VÁLIDA mais recente (por data efetiva).
   Fórmula: valor bruto negociado ÷ (% negociado ÷ 100). Null se não houver venda de participação.
   Só vale para animais — aspiração/embrião/prenhez são operações diferentes. */
function valorIntegralMercado(a) {
  if (!a || a.tipo !== "animal") return null;
  const vendas = ((a.vendas) || []).filter((v) => v && v.tipo === "Venda de participação" && num(v.valor) > 0 && pctNegociado(v) > 0);
  if (!vendas.length) return null;
  // a MAIS RECENTE por data vence (uma venda retroativa não substitui uma negociação posterior)
  const v = vendas.slice().sort((x, y) => (y.data || "").localeCompare(x.data || ""))[0];
  return num(v.valor) / (pctNegociado(v) / 100);
}
/* histórico de valorização, do mais antigo ao mais recente, com variação % em relação ao anterior */
function valorizacaoHist(a) {
  if (!a || a.tipo !== "animal") return [];
  const vendas = ((a.vendas) || []).filter((v) => v && v.tipo === "Venda de participação" && num(v.valor) > 0 && pctNegociado(v) > 0)
    .slice().sort((x, y) => (x.data || "").localeCompare(y.data || ""));
  let anterior = null;
  return vendas.map((v) => {
    const nova = num(v.valor) / (pctNegociado(v) / 100);
    const variacao = anterior ? ((nova - anterior) / anterior) * 100 : null;
    const reg = { data: v.data, pctNeg: pctNegociado(v), valorVenda: num(v.valor), valorIntegral: nova, anterior, variacao };
    anterior = nova;
    return reg;
  });
}
function finance(a) {
  a = a || {};
  const valor = num(a.valorParcela);
  const qtd = Math.max(0, Math.round(num(a.parcelas)));
  const entrada = num(a.entradaValor);                          // 1ª parcela diferente (entrada), quando houver
  const pct = num(a.porcentagemComprada);
  const cota = valor * qtd + entrada;                           // valor pago pela cota (entrada + parcelas iguais)
  const estCompra = pct > 0 ? (cota / pct) * 100 : 0;           // valor integral estimado pela COMPRA
  const vMerc = valorIntegralMercado(a);                        // valor integral pela VENDA (mercado), se houver
  const totalEstimado = vMerc != null ? vMerc : estCompra;     // valorização integral atual (mercado > compra)
  const com = comissaoCalc(a);
  const custos = com.total + num(a.frete) + num(a.outros);
  const finalEstimado = totalEstimado + custos;                // total estimado + comissão + frete + outros
  const list = ensureParcelas(a);
  const nParc = list.length;                                    // total de parcelas exibidas (inclui a entrada)
  const hoje = today();
  const pagas = list.filter((p) => num(p.valorPago) >= p.valor && p.valor > 0).length;
  const jaPago = list.reduce((s, p) => s + Math.min(num(p.valorPago), p.valor), 0);
  const emAberto = cota - jaPago;
  const restantes = nParc - pagas;
  const devidas = list.filter((p) => p.venc && p.venc <= hoje).length;                 // parcelas que já deveriam ter sido pagas
  const ultimoVenc = nParc > 0 ? list[nParc - 1].venc : "";
  const prox = list.find((p) => num(p.valorPago) < p.valor);
  const vencidas = list.filter((p) => num(p.valorPago) < p.valor && p.venc && p.venc < hoje);
  // compras de participação adicional: geram novas parcelas e somam ao investido, sem tocar nas parcelas originais
  const adic = (a.comprasAdic || []).filter(Boolean);
  let adicList = []; let adicTotal = 0; let adicPago = 0;
  adic.forEach((c) => {
    const l = parcelasCompraAdic(c);
    const cQtd = Math.max(0, Math.round(num(c.parcelas)));
    const cVal = (num(c.valorParcela) * cQtd + num(c.entradaValor)) || num(c.valor);
    adicTotal += cVal;
    adicPago += l.reduce((s, p) => s + Math.min(num(p.valorPago), p.valor), 0);
    adicList = adicList.concat(l.map((p) => ({ ...p, compraId: c.id, compraData: c.data, origem: "adicional", origemLabel: "Compra adicional" + (c.data ? ` (${dataBR(c.data)})` : "") })));
  });
  const comPaga = comissaoPaga(a);
  return {
    valor, qtd, entrada, nParc, pct, cota, totalEstimado, com, custos, finalEstimado, list, adicList, comPaga, comSaldo: Math.max(0, com.total - comPaga),
    pagas, restantes, jaPago, emAberto, devidas, ultimoVenc, proxima: prox ? prox.venc : "", vencidas,
    total: cota + custos + adicTotal, pago: jaPago + adicPago, aberto: emAberto + (adicTotal - adicPago), patrimonio: totalEstimado,
    estCompra, mercado: vMerc, patrimonioSM: totalEstimado * (participacaoAtual(a) / 100),
  };
}
// mesma estrutura do finance(), com os valores multiplicados por s (usado no rateio de pacote / custo de origem nos relatórios)
const escalaFin = (f, s) => ({ ...f, valor: f.valor * s, cota: f.cota * s, totalEstimado: f.totalEstimado * s, custos: f.custos * s, finalEstimado: f.finalEstimado * s, jaPago: f.jaPago * s, emAberto: f.emAberto * s, comPaga: f.comPaga * s, comSaldo: f.comSaldo * s,
  total: f.total * s, pago: f.pago * s, aberto: f.aberto * s, patrimonio: f.patrimonio * s, estCompra: (f.estCompra || 0) * s, patrimonioSM: (f.patrimonioSM || 0) * s, com: { ...f.com, total: f.com.total * s } });
function cronograma(a) {
  a = a || {};
  const f = finance(a);
  const base = f.list.map((p) => ({ ativoId: a.id, tipo: a.tipo, ativoNome: a.nome, origem: "original", origemLabel: "Compra original", ...p, status: parcStatus(p) }));
  const adic = (f.adicList || []).map((p) => ({ ativoId: a.id, tipo: a.tipo, ativoNome: a.nome, ...p, status: parcStatus(p) }));
  return base.concat(adic);
}
/* agrupa todas as parcelas do animal (original + adicionais) por mês de vencimento */
function parcelasPorMes(a) {
  const byMonth = {};
  cronograma(a).forEach((p) => {
    const ym = (p.venc || "").slice(0, 7);
    if (!ym) return;
    if (!byMonth[ym]) byMonth[ym] = { ym, total: 0, pago: 0, fontes: {} };
    const v = num(p.valor);
    byMonth[ym].total += v;
    byMonth[ym].pago += Math.min(num(p.valorPago), v);
    const key = p.origemLabel || (p.origem === "adicional" ? "Compra adicional" : "Compra original");
    byMonth[ym].fontes[key] = (byMonth[ym].fontes[key] || 0) + v;
  });
  return Object.values(byMonth).sort((x, y) => x.ym.localeCompare(y.ym));
}
const mesLabel = (ym) => { const [y, m] = (ym || "").split("-"); return m ? `${m}/${y}` : ym; };
/* unifica parcelas da compra original + adicionais em UMA lista, somando por mês */
function parcelasUnificadas(a) {
  a = a || {};
  const meses = {};
  const garante = (ym) => (meses[ym] = meses[ym] || { ym, venc: "", baseIdx: -1, valorBase: 0, valorPagoBase: 0, autoBase: false, valorAdic: 0, valorPagoAdic: 0, autoAdic: false, obs: "" });
  // base (compra original) — mantém índice para permitir pagar/estornar manualmente
  ensureParcelas(a).forEach((p, idx) => {
    const ym = (p.venc || "").slice(0, 7); if (!ym) return;
    const m = garante(ym); m.baseIdx = idx; m.venc = p.venc;
    m.valorBase += num(p.valor); m.valorPagoBase += num(p.valorPago);
    m.autoBase = p.auto; if (p.obs) m.obs = p.obs;
  });
  // compras adicionais — pagas automaticamente pela data
  (a.comprasAdic || []).filter(Boolean).forEach((c) => {
    parcelasCompraAdic(c).forEach((p) => {
      const ym = (p.venc || "").slice(0, 7); if (!ym) return;
      const m = garante(ym); if (!m.venc || p.venc < m.venc) m.venc = m.venc || p.venc;
      if (!m.venc) m.venc = p.venc;
      m.valorAdic += num(p.valor); m.valorPagoAdic += num(p.valorPago);
      if (p.auto) m.autoAdic = true;
    });
  });
  const rows = Object.values(meses).sort((x, y) => (x.venc || "").localeCompare(y.venc || ""));
  rows.forEach((r, i) => { r.numero = i + 1; r.valor = r.valorBase + r.valorAdic; r.valorPago = r.valorPagoBase + r.valorPagoAdic; });
  return rows;
}

/* ----------------------------- motor de vendas ------------------------- */
const TIPOS_VENDA = ["Venda de participação", "Venda de aspiração", "Venda de prenhez", "Outro"];
/* cronograma previsto das parcelas de uma venda (apenas registro, sem baixa) */
function parcelasVenda(v) {
  v = v || {};
  const n = Math.max(0, Math.round(num(v.parcelas)));
  const valor = num(v.valorParcela);
  const out = [];
  for (let i = 0; i < n; i++) out.push({ numero: i + 1, venc: addMonths(v.dataInicial, i), valor });
  return out;
}
/* participação atual = porcentagem comprada − soma das participações vendidas */
function vendasDo(a) { return ((a && a.vendas) || []).filter(Boolean); }
function pctVendida(a) {
  return vendasDo(a).filter((v) => v.tipo === "Venda de participação").reduce((s, v) => {
    // soma das linhas onde EU (dono) sou o vendedor; retrocompat: venda antiga usa v.pctVendida
    if (Array.isArray(v.linhas) && v.linhas.length) {
      return s + v.linhas.filter((l) => lc(l.vendedor) === "eu" || lc(l.vendedor) === "eu (dono)").reduce((x, l) => x + num(l.pct), 0);
    }
    return s + num(v.pctVendida);
  }, 0);
}
function participacaoAtual(a) {
  const base = num(a && a.porcentagemComprada);
  const adic = ((a && a.comprasAdic) || []).reduce((s, c) => s + num(c && c.pctAdicional), 0);
  return Math.max(0, Math.round((base + adic - pctVendida(a)) * 100) / 100);
}
/* ATIVO/INATIVO — regra: participação 0% => sempre inativo; senão respeita o status manual.
   situacao: "Ativo" | "Inativo" (inativadoMotivo, inativadoEm opcionais). */
function ehAtivo(a) {
  if (!a || a.tipo !== "animal" || a.origem === "genealogia" || a.arquivada) return false;
  if (participacaoAtual(a) <= 0) return false;         // 0% => inativo automático (regra obrigatória)
  if (a.situacao === "Inativo") return false;          // inativado manualmente
  return true;
}
// motivo "efetivo" da inatividade, para exibição
function motivoInativo(a) {
  if (participacaoAtual(a) <= 0) return a.inativadoMotivo || "Venda total da participação";
  if (a.situacao === "Inativo") return a.inativadoMotivo || "Inativado manualmente";
  return "";
}
/* normaliza uma lista de sócios em mapa {nomeLower: {nome, pct}} preservando nome original */
function socMap(lista) {
  const m = {};
  (lista || []).filter(Boolean).forEach((s) => {
    const k = lc(s.nome); if (!k) return;
    if (!m[k]) m[k] = { nome: s.nome, pct: 0, obs: s.obs || "" };
    m[k].pct += num(s.pct);
  });
  return m;
}
/* aplica as linhas de venda (vendedor→comprador) sobre a sociedade atual e devolve a nova */
function aplicarVendaSociedade(socAtual, linhas) {
  const m = socMap(socAtual);
  (linhas || []).forEach((l) => {
    const kv = lc(l.vendedor), kc = lc(l.comprador), p = num(l.pct);
    if (!kv || !kc || p <= 0) return;
    if (m[kv]) m[kv].pct = Math.round((m[kv].pct - p) * 100) / 100;
    if (!m[kc]) m[kc] = { nome: (l.comprador || "").trim(), pct: 0, obs: "" };
    m[kc].pct = Math.round((m[kc].pct + p) * 100) / 100;
  });
  return Object.values(m).filter((s) => num(s.pct) > 0.0001).map((s) => ({ id: uid(), nome: s.nome, pct: s.pct, obs: s.obs || "" }));
}
/* valida linhas contra a sociedade atual; retorna string de erro ou "" */
function validarVendaLinhas(socAtual, linhas) {
  const m = socMap(socAtual);
  const vendidoPor = {};
  for (const l of linhas || []) {
    const kv = lc(l.vendedor), p = num(l.pct);
    if (!kv && !p && !l.comprador) continue;               // linha vazia, ignora
    if (!kv) return "Selecione o sócio vendedor em todas as linhas.";
    if (!l.comprador || !l.comprador.trim()) return "Informe o comprador em todas as linhas.";
    if (p <= 0) return "A porcentagem vendida deve ser maior que zero.";
    vendidoPor[kv] = (vendidoPor[kv] || 0) + p;
  }
  for (const kv in vendidoPor) {
    const tem = m[kv] ? m[kv].pct : 0;
    if (vendidoPor[kv] > tem + 0.0001) {
      const nome = m[kv] ? m[kv].nome : kv;
      return `${nome} está vendendo ${vendidoPor[kv]}%, mas possui apenas ${tem}%.`;
    }
  }
  return "";
}
/* sociedade usada na venda: inclui a SM AGROPECUÁRIA (dono) como participante,
   com a participação atual dela, se ainda não estiver listada por nome */
const EH_SM = (nome) => { const n = lc(nome); return n === "eu" || n === "eu (dono)" || n === "sm" || n === "sm agropecuária" || n === "sm agropecuaria"; };
function sociedadeComDono(a) {
  const soc = ((a && (a.sociedadeAtual || a.socios)) || []).filter(Boolean).map((s) => ({ ...s }));
  const temSM = soc.some((s) => EH_SM(s.nome));
  if (temSM) return soc;
  return [{ id: "sm", nome: "SM Agropecuária", pct: participacaoAtual(a), obs: "" }, ...soc];
}
/* resumo financeiro do animal (investido x vendido) */
function resumoAnimal(a) {
  const f = finance(a);
  const vendas = vendasDo(a);
  const totalVendido = vendas.reduce((s, v) => s + num(v.valor), 0);
  return {
    participacao: participacaoAtual(a),
    investido: f.total,
    vendido: totalVendido,
    qtdVendas: vendas.length,
    zerado: num(a && a.porcentagemComprada) > 0 && participacaoAtual(a) <= 0,
  };
}

/* --------------------------------- vídeo ------------------------------- */
function toEmbed(url) {
  if (!url) return null;
  try {
    const yt = url.match(/(?:youtu\.be\/|youtube\.com\/(?:watch\?v=|embed\/))([\w-]{11})/);
    if (yt) return `https://www.youtube.com/embed/${yt[1]}`;
    const vm = url.match(/vimeo\.com\/(\d+)/);
    if (vm) return `https://player.vimeo.com/video/${vm[1]}`;
  } catch (e) {}
  return null;
}

/* ------------------------------- opções -------------------------------- */
const RACAS = ["Nelore", "Brahman", "Gir", "Guzerá", "Angus", "Senepol", "Tabapuã", "Girolando"];
const STATUS_ANIMAL = ["Pista", "Doadora", "Aposentada"];
const STATUS_PRENHEZ = ["Aguardando confirmação", "Confirmada", "Gestação em andamento", "Próxima do parto", "Parto previsto ultrapassado", "Nascimento informado", "Perda gestacional", "Não confirmada", "Parida", "Concluída", "Vendida", "Cancelada"];
const STATUS_ASP = ["Realizada", "Em laboratório", "Embriões produzidos", "Transferida", "Finalizada", "Cancelada"];

/* --------------------------- esquemas de ficha ------------------------- */
/* tipos: text|number|date|money|pct|select|textarea|link|leilao|local|vendedor|simnao */
const COMPRA = [
  ["leilao", "Nome do leilão", "leilao"], ["dataCompra", "Data da compra", "date"],
  ["vendedor", "Vendedor", "vendedor"], ["obsCompra", "Observações da compra", "textarea"],
];
const PAGAMENTO = [
  ["porcentagemComprada", "Participação da SM (%)", "pct"],
  ["entradaValor", "Entrada / 1ª parcela (opcional, se diferente)", "money"],
  ["valorParcela", "Valor da parcela", "money"],
  ["parcelas", "Quantidade de parcelas", "number"],
  ["primeiroVenc", "Primeiro vencimento", "date"],
  ["comissaoPct", "Percentual da comissão (%)", "pct"],
  ["frete", "Frete", "money"], ["outros", "Outros custos", "money"],
];

const SCHEMAS = {
  animal: [
    { g: "Identificação", f: [
      ["nome", "Nome do animal", "text"], ["registro", "Número de registro", "text"],
      ["raca", "Raça", "select", RACAS], ["sexo", "Sexo", "select", ["Fêmea", "Macho"]],
      ["nascimento", "Data de nascimento", "date"],
      ["categoria", "Categoria", "select", ["", "Pista", "Doadora", "Reprodutor", "Matriz", "Aposentada"]],
      ["origemAnimal", "Origem do animal", "select", ["", "Compra direta", "Nascimento de aspiração", "Nascimento de prenhez", "Outra origem"]],
      ["ondeEsta", "Criatório responsável", "local"],
      ["foto", "Foto do animal (link da imagem, opcional)", "text"],
    ]},
    { g: "Genealogia", gen: true, f: [
      ["pai", "Pai", "link"], ["mae", "Mãe", "link"],
      ["avoPaterno", "Avô paterno", "link"], ["avoPaterna", "Avó paterna", "link"],
      ["avoMaterno", "Avô materno", "link"], ["avoMaterna", "Avó materna", "link"],
      ["obsGen", "Observações sobre a genética", "textarea"],
    ]},
    { g: "Bisavós (opcional)", f: [
      ["bis_pp_p", "Pai do avô paterno", "link"], ["bis_pp_m", "Mãe do avô paterno", "link"],
      ["bis_pm_p", "Pai da avó paterna", "link"], ["bis_pm_m", "Mãe da avó paterna", "link"],
      ["bis_mp_p", "Pai do avô materno", "link"], ["bis_mp_m", "Mãe do avô materno", "link"],
      ["bis_mm_p", "Pai da avó materna", "link"], ["bis_mm_m", "Mãe da avó materna", "link"],
    ]},
    { g: "Compra", f: COMPRA },
    { g: "Pagamento", pay: true, f: PAGAMENTO },
    { g: "Observações", f: [["obs", "Observações gerais", "textarea"]] },
  ],
  prenhez: [
    { g: "Identificação", f: [
      ["doadora", "Mãe doadora", "link"], ["regDoadora", "Registro da mãe doadora", "text"],
      ["pai", "Pai", "link"],
      ["qtd", "Quantidade de prenhezes", "number"],
      ["status", "Situação manual (opcional)", "select", STATUS_PRENHEZ], ["ondeEsta", "Criatório responsável", "local"],
    ]},
    { g: "Acompanhamento reprodutivo", f: [
      ["responsavel", "Responsável pelo acompanhamento", "text"],
      ["receptora", "Receptora (identificação)", "text"],
      ["dataTE", "Data da transferência do embrião", "date"], ["idadeEmbriao", "Idade do embrião na TE (dias)", "number"],
      ["dataConfirmacao", "Data do diagnóstico positivo", "date"],
      ["previsaoParto", "Previsão de parto", "date"], ["dataParto", "Data real do parto", "date"],
      ["sexagem", "Sexagem", "select", ["Fêmea", "Macho"]],
    ]},
    { g: "Genealogia", gen: true, f: [
      ["avoMaterno", "Avô materno", "link"], ["avoMaterna", "Avó materna", "link"],
      ["avoPaterno", "Avô paterno", "link"], ["avoPaterna", "Avó paterna", "link"],
      ["obsGen", "Observações genealógicas", "textarea"],
    ]},
    { g: "Compra", f: COMPRA },
    { g: "Pagamento", pay: true, f: PAGAMENTO },
    { g: "Observações", f: [["obs", "Observações", "textarea"]] },
  ],
  aspiracao: [
    { g: "Identificação", f: [
      ["doadora", "Mãe doadora", "link"], ["regDoadora", "Registro da mãe doadora", "text"],
      ["pai", "Pai (se houver)", "link"],
      ["qtd", "Quantidade", "number"],
      ["status", "Situação manual (opcional)", "select", STATUS_ASP], ["ondeEsta", "Criatório responsável", "local"],
    ]},
    { g: "Acompanhamento reprodutivo", f: [
      ["responsavel", "Responsável pelo acompanhamento", "text"],
      ["dataAspiracao", "Data realizada da aspiração", "date"],
      ["dataTE", "Data da transferência do embrião", "date"],
      ["dataConfirmacao", "Data do diagnóstico positivo", "date"], ["previsaoParto", "Previsão de parto", "date"],
      ["oocitos", "Oócitos coletados", "number"], ["embrioes", "Embriões produzidos", "number"],
      ["embrioesTransf", "Embriões transferidos", "number"], ["embrioesArmaz", "Embriões armazenados", "number"],
      ["prenhezesConf", "Prenhezes confirmadas", "number"],
    ]},
    { g: "Genealogia", gen: true, f: [
      ["avoMaterno", "Avô materno", "link"], ["avoMaterna", "Avó materna", "link"],
      ["avoPaterno", "Avô paterno", "link"], ["avoPaterna", "Avó paterna", "link"],
      ["obsGen", "Observações genealógicas", "textarea"],
    ]},
    { g: "Compra", f: COMPRA },
    { g: "Pagamento", pay: true, f: PAGAMENTO },
    { g: "Observações", f: [["obs", "Observações", "textarea"]] },
  ],
};
const linkKeysOf = (tipo) => (SCHEMAS[tipo] || []).flatMap((s) => s.f).filter(([, , t]) => t === "link").map(([k]) => k);
/* identificação automática de prenhez/aspiração: "Tipo: Doadora x Pai" */
function rotuloReprod(a) {
  a = a || {};
  const pre = a.tipo === "prenhez" ? "Prenhez" : a.tipo === "aspiracao" ? "Aspiração" : "";
  const d = (a.doadora || "").trim();
  const p = (a.pai || a.touro || "").trim();
  if (!pre) return a.nome || "";
  if (!d && !p) return a.nome || pre;
  return `${pre}: ${d}${p ? ` x ${p}` : ""}`;
}
// quantidade da ficha: vazia conta 1; 0 só quando informado de propósito (ex.: não deu nenhuma prenhez)
const qtdZero = (a) => !!a && (a.qtd === 0 || a.qtd === "0");
const qtdTotal = (a) => (qtdZero(a) ? 0 : Math.max(1, Math.round(num(a && a.qtd) || 1)));
const qtdConvertidos = (a) => Math.max(0, Math.round(num(a && a.convertidos) || 0));
const qtdPerdas = (a) => Math.max(0, Math.round(num(a && a.perdas) || 0));   // perdas gestacionais registradas na ficha
const qtdRest = (a) => Math.max(0, qtdTotal(a) - qtdConvertidos(a) - qtdPerdas(a));
function qtdRestante(a) {
  const t = qtdTotal(a), c = qtdConvertidos(a), r = qtdRest(a);
  return `${r} de ${t}${c ? ` (${c} nascida${c > 1 ? "s" : ""})` : ""}`;
}

/* ---- Acompanhamento reprodutivo: alertas de parto e pendências (só dados reais) ---- */
// dias até a previsão de parto (negativo = já passou). null se sem data.
function diasAteParto(a) {
  if (!a || !a.previsaoParto || a.dataParto) return null;   // sem previsão, ou já pariu
  const hoje = new Date(today() + "T00:00:00");
  const prev = new Date(a.previsaoParto + "T00:00:00");
  return Math.round((prev - hoje) / 86400000);
}
// a prenhez ainda está "em andamento" (não pariu, não perdeu, não concluiu/vendeu)?
function prenhezAtiva(a) {
  if (!a || a.tipo !== "prenhez" || a.arquivada) return false;
  const g = statusPrenhez(a).grupo; if (g === "concluido" || g === "cancelado" || g === "sem") return false;
  const s = lc(a.status);
  if (s.includes("perda") || s.includes("perdida") || s.includes("vendida") || s.includes("concluída") || s.includes("concluida") || s.includes("parida")) return false;
  if (s.includes("não confirmada") || s.includes("nao confirmada") || a.diagnostico === "negativo") return false;   // diagnóstico negativo
  if (qtdPerdas(a) > 0 && qtdRest(a) === 0) return false;
  return true;
}
// nível de alerta de parto: 'atrasado' | 'hoje' | '7' | '15' | '30' | null
function alertaParto(a) {
  if (!prenhezAtiva(a)) return null;
  const d = diasAteParto(a);
  if (d == null) return null;
  if (d < 0) return "atrasado";
  if (d === 0) return "hoje";
  if (d <= 7) return "7";
  if (d <= 15) return "15";
  if (d <= 30) return "30";
  return null;
}
/* situação padronizada dos registros reprodutivos (aspirações e prenhezes):
   pendente = ainda não realizada (neutro) · andamento = realizada, aguardando resultado/próxima etapa (amarelo-claro)
   concluido = concluída com sucesso (verde-claro) · sem = encerrada sem sucesso (vermelho-claro). "cancelado" = grupo antigo, tratado como "sem". */
const COR_GRUPO = { pendente: "st-neutro", andamento: "st-aguarda", concluido: "st-ok", sem: "st-falha", cancelado: "st-falha" };
const GRUPO_TXT = { pendente: "A realizar", andamento: "Em andamento", concluido: "Concluído", sem: "Encerrado sem sucesso", cancelado: "Encerrado sem sucesso" };
const grupoAtivo = (g) => g === "pendente" || g === "andamento";
// aspiração em andamento (não finalizada/cancelada)
function aspAtiva(a) {
  if (!a || a.tipo !== "aspiracao" || a.arquivada) return false;
  if (a.statusGrupo === "concluido" || a.statusGrupo === "cancelado" || a.statusGrupo === "sem" || a.concluidaManual) return false;
  const s = lc(a.status);
  return !(s.includes("finalizada") || s.includes("cancelada") || s.includes("concluída") || s.includes("concluida"));
}

/* ---- Reprodução: Aspiração → Embriões → Prenhez → Animal, e Banco de Embriões ----
   Tudo é calculado a partir dos registros (fichas vinculadas e movimentações do banco):
   nenhum contador é digitado. Fichas antigas continuam valendo como estão. */
function somaDias(iso, n) { if (!iso) return ""; const d = new Date(iso + "T12:00:00"); if (isNaN(d)) return ""; d.setDate(d.getDate() + n); return d.toISOString().slice(0, 10); }

/* ---- Datas reprodutivas: diagnóstico positivo × previsão de parto ----
   Parâmetros configuráveis (db.paramsRepro). A gestação conta da fecundação; na TE o embrião já tem
   alguns dias de vida (D7 é o comum). Por isso: parto = TE + (gestação − idade do embrião)
   e, sem TE, diagnóstico ≈ TE + intervalo → parto = diagnóstico + (gestação − idade − intervalo).
   Estimativas saem SÓ de datas de origem (TE, diagnóstico registrado, previsão informada), nunca de outra estimativa. */
const PARAMS_REPRO_PADRAO = { gestacaoDias: 292, idadeEmbriaoDias: 7, diagDiasAposTE: 30 };
let PR = { ...PARAMS_REPRO_PADRAO };   // atualizado pelo App a cada render com os parâmetros salvos
const paramsRepro = (db) => { const s = (db && db.paramsRepro) || {}; const v = (k, min, max) => { if (s[k] === "" || s[k] == null) return PARAMS_REPRO_PADRAO[k]; const n = Math.round(num(s[k])); return n >= min && n <= max ? n : PARAMS_REPRO_PADRAO[k]; };
  return { gestacaoDias: v("gestacaoDias", 250, 330), idadeEmbriaoDias: v("idadeEmbriaoDias", 0, 15), diagDiasAposTE: v("diagDiasAposTE", 10, 120) }; };
const idadeEmb = (p) => { const v = p && p.idadeEmbriao !== "" && p.idadeEmbriao != null ? Math.round(num(p.idadeEmbriao)) : NaN; return v >= 0 && v <= 15 ? v : PR.idadeEmbriaoDias; };
const partoPorTE = (te, p) => somaDias(te, PR.gestacaoDias - idadeEmb(p));
const partoPorDiag = (dg, p) => somaDias(dg, PR.gestacaoDias - idadeEmb(p) - PR.diagDiasAposTE);
const diagPorTE = (te) => somaDias(te, PR.diagDiasAposTE);
const diagPorParto = (pp, p) => somaDias(pp, -(PR.gestacaoDias - idadeEmb(p) - PR.diagDiasAposTE));
// aspiração: a fecundação (FIV) é no dia da aspiração → parto = aspiração + gestação; a TE é aspiração + idade do embrião.
// Só conta como base a data da aspiração informada (uma estimada nunca serve de base).
const dataAspDe = (p) => (p && p.tipo === "aspiracao" && p.dataAspiracaoOrigem !== "estimada" ? p.dataAspiracao || p.dataAsp || "" : "");
// previsão calculada: a TE tem preferência (na aspiração, a data da aspiração); sem ela, usa o diagnóstico positivo registrado
// datas que servem de BASE (informadas, confirmadas ou antigas): nunca uma estimada
const teFonte = (p) => !!(p && p.dataTE && p.dataTEOrigem !== "estimada");
const diagFonte = (p) => !!(p && p.dataConfirmacao && p.dataConfirmacaoOrigem !== "estimada");
function previsaoEstimada(p) {
  if (!p) return "";
  if (p.tipo === "aspiracao") {   // só há gestação depois de TE ou diagnóstico
    if (!diagFonte(p) && !teFonte(p)) return "";
    return dataAspDe(p) ? somaDias(dataAspDe(p), PR.gestacaoDias) : teFonte(p) ? partoPorTE(p.dataTE, p) : partoPorDiag(p.dataConfirmacao, p);
  }
  if (teFonte(p)) return partoPorTE(p.dataTE, p); if (diagFonte(p)) return partoPorDiag(p.dataConfirmacao, p); return "";
}
const baseEstimativa = (p) => (dataAspDe(p) && (diagFonte(p) || teFonte(p)) ? `da aspiração de ${dataBR(dataAspDe(p))}` : teFonte(p) ? `da TE de ${dataBR(p.dataTE)}` : diagFonte(p) ? `do diagnóstico positivo de ${dataBR(p.dataConfirmacao)}` : "");
/* origem da previsão: a gravada; registros antigos sem origem cuja data é exatamente a regra automática
   antiga (TE + 285) foram calculados pelo sistema → contam como estimadas. Outras antigas ficam como estão. */
const origemPrev = (p) => (!p || !p.previsaoParto ? "" : p.previsaoPartoOrigem ? p.previsaoPartoOrigem : p.dataTE && p.previsaoParto === somaDias(p.dataTE, 285) ? "estimada" : "");
const prevEhEstimada = (p) => origemPrev(p) === "estimada";
// diagnóstico estimado (só exibido, nunca gravado como diagnóstico): TE + intervalo; sem TE, a partir da previsão informada
function diagEstimado(p) {
  if (!p || p.dataConfirmacao) return "";
  if (p.tipo === "aspiracao") { if (teFonte(p)) return diagPorTE(p.dataTE); if (!p.previsaoParto || prevEhEstimada(p)) return ""; return dataAspDe(p) ? somaDias(dataAspDe(p), idadeEmb(p) + PR.diagDiasAposTE) : diagPorParto(p.previsaoParto, p); }
  if (teFonte(p)) return diagPorTE(p.dataTE); if (p.previsaoParto && !prevEhEstimada(p)) return diagPorParto(p.previsaoParto, p); return "";
}
/* Recalcula TODAS as datas estimadas a partir das datas-base (informadas/confirmadas), sem laço:
   1) data da fecundação: TE − idade do embrião; senão previsão informada − gestação; senão diagnóstico − intervalo − idade
      (na aspiração, a própria data da aspiração quando já há diagnóstico ou previsão);
   2) cada campo que NÃO é base recebe a estimativa: TE = fecundação + idade; diagnóstico = TE + intervalo
      (só quando a previsão foi informada, pois aí já se sabe que há gestação); previsão = fecundação + gestação.
   Datas-base nunca são alteradas. */
function recalcDatas(r0) {
  const r = { ...r0 }, asp = r.tipo === "aspiracao";
  const aspD = dataAspDe(r);   // data da aspiração informada (fecundação)
  const src = { te: teFonte(r), dg: diagFonte(r), pp: !!r.previsaoParto && !prevEhEstimada(r) };
  const gest = src.pp || src.dg;   // há gestação conhecida
  const id = idadeEmb(r), G = PR.gestacaoDias, DD = PR.diagDiasAposTE;
  let fec = "";
  if (asp && aspD) fec = aspD;
  else if (src.te) fec = somaDias(r.dataTE, -id);
  else if (src.pp) fec = somaDias(r.previsaoParto, -G);
  else if (src.dg) fec = somaDias(r.dataConfirmacao, -(DD + id));
  const put = (k, ok, v) => { r[k] = v || ""; r[ok] = v ? "estimada" : ""; };
  // aspiração sem data: estimada a partir da TE, do diagnóstico ou da previsão (nunca apaga uma data informada)
  if (asp && !aspD && (r.dataAspiracaoOrigem === "estimada" || !r.dataAspiracao)) put("dataAspiracao", "dataAspiracaoOrigem", fec && (gest || src.te) ? fec : "");
  if (!src.te) put("dataTE", "dataTEOrigem", fec && gest ? somaDias(fec, id) : "");
  if (!src.dg) put("dataConfirmacao", "dataConfirmacaoOrigem", fec && src.pp ? somaDias(fec, id + DD) : "");
  if (!src.pp) put("previsaoParto", "previsaoPartoOrigem", fec && (src.te || src.dg) ? somaDias(fec, G) : "");
  return r;
}
// origem de uma data: informada (digitada / do criatório), estimada (calculada) ou confirmada (diagnóstico lançado / parto real)
const ORIGEM_DATA = { informada: ["informada", "gold"], estimada: ["estimada", "info"], confirmada: ["confirmada", "green"] };
function TagOrigem({ o }) { const x = ORIGEM_DATA[o]; return x ? <em className={`dt-orig ${o}`} title={o === "estimada" ? "Calculada pelo sistema — não é informação do criatório" : o === "informada" ? "Data informada (digitada ou recebida do criatório)" : "Data confirmada por lançamento"}>{x[0]}</em> : null; }
/* o usuário mexeu numa data: ela passa a ser "informada" (base) e as estimadas são recalculadas */
const MARCA_ORIGEM = { previsaoParto: "previsaoPartoOrigem", dataTE: "dataTEOrigem", dataConfirmacao: "dataConfirmacaoOrigem", dataAspiracao: "dataAspiracaoOrigem" };
function sincronizaDatas(np, k) {
  if (!["previsaoParto", "dataTE", "dataConfirmacao", "idadeEmbriao", "dataAspiracao"].includes(k)) return np;
  const r = { ...np };
  if (MARCA_ORIGEM[k]) r[MARCA_ORIGEM[k]] = r[k] ? "informada" : "";
  return recalcDatas(r);
}
function ParamsReproEditor({ onSalvar, onFechar }) {
  const [v, setV] = useState({ ...PR });
  const campo = (k, rot, dica) => <label className="field"><span>{rot} <em className="new-hint">· {dica}</em></span><input type="number" value={v[k]} onChange={(e) => setV((x) => ({ ...x, [k]: e.target.value }))} /></label>;
  return (
    <div className="field wide dt-params">
      <span>Parâmetros do cálculo reprodutivo <em className="new-hint">· valem para todas as fichas e só afetam datas estimadas (as já salvas são recalculadas quando a ficha é editada); datas informadas nunca mudam</em></span>
      <div className="grid">
        {campo("gestacaoDias", "Duração da gestação (dias)", "da fecundação ao parto · Nelore ≈ 290–295")}
        {campo("idadeEmbriaoDias", "Idade do embrião na TE (dias)", "padrão quando a ficha não informa · D7 é o comum")}
        {campo("diagDiasAposTE", "Diagnóstico positivo após a TE (dias)", "intervalo usual do ultrassom")}
      </div>
      <div className="dt-params-acts"><button type="button" className="btn btn-ghost btn-mini" onClick={() => setV({ ...PARAMS_REPRO_PADRAO })}>Restaurar padrão</button>
        <button type="button" className="btn btn-mini" onClick={onFechar}>Cancelar</button>
        <button type="button" className="btn btn-gold btn-mini" onClick={() => onSalvar(paramsRepro({ paramsRepro: v }))}>Salvar parâmetros</button></div>
    </div>
  );
}
const origemDe = (p) => (p && (p.origemId || p.aspiracaoOrigemId)) || "";
// rateio/herança de valor (relatórios E ficha): resolve o custo de uma prenhez/doadora até a origem
// (aspiração ou pacote) e devolve a fração que cabe a este registro, sem duplicar — o valor fica na
// origem e cada derivado mostra só a sua parte. Global (recebe `ativos`) para servir aos dois lugares.
function finRelDe(a, ativos, prof = 0) {
  const f = finance(a);
  if (f.total > 0.004 || prof > 3) return { f, root: a, s: 1, origem: f.total > 0.004 ? "valor próprio" : "", aspOrig: "" };
  if (a.pacoteId) {
    const pac = (ativos || []).find((x) => x && x.id === a.pacoteId);
    const nD = doPacote(ativos, a.pacoteId).length || 1;
    if (pac && finance(pac).total > 0.004) { const fp = finance(pac); return { f: escalaFin(fp, 1 / nD), root: pac, s: 1 / nD, origem: `rateio do ${rotuloPacote(pac)}: ${fmt(fp.total)} ÷ ${nD} doadora(s)`, aspOrig: "" }; }
  }
  if (a.tipo === "prenhez" && origemDe(a)) {
    const A = (ativos || []).find((x) => x && x.id === origemDe(a));
    if (A) {
      const nP = (ativos || []).filter((x) => x && x.tipo === "prenhez" && x.origem !== "genealogia" && origemDe(x) === A.id).reduce((s, x) => s + Math.max(1, qtdTotal(x)), 0) || 1;
      const pq = Math.max(1, qtdTotal(a)) / nP, b = finRelDe(A, ativos, prof + 1);
      if (b.f.total > 0.004) return { f: escalaFin(b.f, pq), root: b.root, s: b.s * pq, origem: `custo da ${A.nome} ÷ ${nP} prenhez(es)${b.origem && b.origem !== "valor próprio" ? ` (${b.origem})` : ""}`, aspOrig: A.id };
    }
  }
  // animal nascido de uma prenhez/aspiração: herda a sua fração do custo da origem (÷ quantidade de nascimentos
  // previstos na prenhez), sem copiar nada — o valor continua lançado na origem, então o total não duplica.
  if (a.tipo === "animal" && origemDe(a)) {
    const P = (ativos || []).find((x) => x && x.id === origemDe(a));
    if (P) {
      const nU = Math.max(1, qtdTotal(P)), b = finRelDe(P, ativos, prof + 1);
      if (b.f.total > 0.004) return { f: escalaFin(b.f, 1 / nU), root: b.root, s: b.s / nU, origem: `custo de ${P.nome} ÷ ${nU} ${nU > 1 ? "nascimentos" : "nascimento"}${b.origem && b.origem !== "valor próprio" ? ` (${b.origem})` : ""}`, aspOrig: b.aspOrig || P.id };
    }
  }
  return { f, root: a, s: 1, origem: "", aspOrig: "" };
}
// valor BASE que uma cria nascida herda da sua prenhez/aspiração de origem (fração do custo da origem),
// calculado mesmo quando a cria já tem compra própria (ex.: compra adicional). Só informativo: essa base
// já está contabilizada na origem, então NÃO entra de novo nos totais.
function baseNascimento(a, ativos) {
  if (!a || a.tipo !== "animal" || !origemDe(a)) return null;
  const P = (ativos || []).find((x) => x && x.id === origemDe(a));
  if (!P) return null;
  const nU = Math.max(1, qtdTotal(P)), b = finRelDe(P, ativos, 1);
  if (!b || b.f.total <= 0.004) return null;
  return { f: escalaFin(b.f, 1 / nU), origemNome: P.nome, nU, origem: b.origem };
}
// fase de uma prenhez, derivada dos fatos registrados (status antigos continuam reconhecidos)
function faseReprod(p) {
  const s = lc(p && p.status);
  const nasc = qtdConvertidos(p);
  if (s.includes("cancel")) return { k: "enc", txt: "Cancelada", tone: "red", cancel: true };
  if (qtdZero(p)) return { k: "enc", txt: "Sem prenhez", tone: "red" };   // quantidade 0: não deu prenhez
  if (p.arquivada || (nasc > 0 && qtdRest(p) === 0)) return { k: "enc", txt: nasc > 1 ? `${nasc} nascidos` : nasc ? "Nascida" : "Encerrada", tone: "gold" };
  if (s.includes("vendida")) return { k: "enc", txt: "Vendida", tone: "gold" };
  if (s.includes("concluída") || s.includes("concluida") || s.includes("parida")) return { k: "enc", txt: p.status, tone: "gold" };
  if (s.includes("perda") || s.includes("perdida") || (qtdPerdas(p) > 0 && qtdRest(p) === 0)) return { k: "enc", txt: "Perda gestacional", tone: "red" };
  if (s.includes("não confirmada") || s.includes("nao confirmada") || p.diagnostico === "negativo") return { k: "enc", txt: "Não confirmada", tone: "red" };
  if (s.includes("nascimento informado")) return { k: "parto", txt: "Nascimento a cadastrar", tone: "amber" };
  const conf = p.diagnostico === "positivo" || !!p.dataConfirmacao || ["confirmada", "gesta", "próxima", "proxima", "ultrapassado"].some((x) => s.includes(x));
  if (!conf) return { k: "diag", txt: p.dataTE && diagPorTE(p.dataTE) >= today() ? "Aguardando diagnóstico" : "Diagnóstico não informado", tone: "info" };
  const d = diasAteParto(p);
  if (d == null) return { k: "conf", txt: "Confirmada", tone: "green" };
  if (d < 0) return { k: "parto", txt: `Parto atrasado ${-d} dia(s)`, tone: "red", d };
  if (d <= 30) return { k: "parto", txt: d === 0 ? "Parto previsto hoje" : `Parto em ${d} dia(s)`, tone: "amber", d };
  return { k: "conf", txt: "Confirmada", tone: "green", d };
}
const prenhezPositiva = (p) => { const f = faseReprod(p); return f.k === "conf" || f.k === "parto" || qtdConvertidos(p) > 0 || f.txt === "Perda gestacional"; };

/* Banco de Embriões: cada lote reúne embriões iguais; o saldo é a soma das movimentações */
const MOV_TIPOS = {
  entrada: ["Entrada", "green", 1], uso: ["Usado em transferência", "info", -1], venda: ["Venda", "gold", -1],
  terceiro: ["Destinado a terceiros", "gold", -1], descarte: ["Descarte", "red", -1], ajuste: ["Ajuste de inventário", "amber", 0], local: ["Mudança de local", "gold", 0],
};
const sinalMov = (m) => (m.tipo === "ajuste" ? (m.sinal < 0 ? -1 : 1) : (MOV_TIPOS[m.tipo] || [0, 0, 0])[2]);
function resumoLote(l) {
  const r = { entrada: 0, uso: 0, venda: 0, terceiro: 0, descarte: 0, ajuste: 0 };
  ((l && l.movs) || []).filter(Boolean).forEach((m) => { const q = Math.max(0, Math.round(num(m.qtd))); if (m.tipo === "ajuste") r.ajuste += sinalMov(m) * q; else if (m.tipo in r) r[m.tipo] += q; });
  r.saida = r.uso + r.venda + r.terceiro + r.descarte;
  r.saldo = r.entrada + r.ajuste - r.saida;
  return r;
}
const saldoLote = (l) => resumoLote(l).saldo;
const ORIGEM_LOTE = { aspiracao: "Produção própria — Aspiração", compra: "Compra de embriões", parceiro: "Recebimento de sócio ou parceiro", outra: "Outra origem", existente: "Estoque existente" };
const ORIGEM_CURTA = { aspiracao: "Produção própria", compra: "Compra", parceiro: "Sócio / parceiro", outra: "Outra origem", existente: "Estoque existente" };
const rgdTxt = (v) => { const t = String(v || "").trim(); return !t ? "" : t.toLowerCase().startsWith("rg") ? t : `RGD ${t}`; };
const rotuloLote = (l) => `${l.doadora || "Doadora não informada"}${l.pai ? ` × ${l.pai}` : ""}`;

/* Embriões individuais: cada registro de db.embrioes é UM embrião (saldo 0 ou 1).
   loteId / loteCod ligam o embrião ao lote em que foi cadastrado; seq é a posição dele no lote. */
const grupoDe = (u) => (u && (u.loteId || u.id)) || "";
const codLote = (u) => (u && (u.loteCod || u.cod)) || "";
const doGrupo = (lista, gid) => (lista || []).filter((x) => x && grupoDe(x) === gid).sort((a, b) => (a.seq || 0) - (b.seq || 0));
const noEstoque = (u) => !!u && !u.arquivado && saldoLote(u) > 0;
const estoqueDoLote = (lista, u) => (u ? doGrupo(lista, grupoDe(u)).filter(noEstoque).length : 0);
// n embriões em estoque do mesmo lote, começando pelo escolhido
const pegaEmbrioes = (lista, u, n) => { const g = doGrupo(lista, grupoDe(u)).filter(noEstoque); const prim = g.find((x) => x.id === u.id); return [...(prim ? [prim] : []), ...g.filter((x) => x.id !== u.id)].slice(0, n); };
const codEmb = (loteCod, seq, total) => `${loteCod}-${String(seq).padStart(total > 99 ? 3 : 2, "0")}`;
function statusEmb(u) {
  if (saldoLote(u) > 0) return ["Em estoque", "info"];
  const ult = [...((u && u.movs) || [])].filter((m) => m && sinalMov(m) < 0).pop();
  if (!ult) return ["Sem saldo", "amber"];
  if (ult.tipo === "ajuste") return ["Baixa de inventário", "amber"];
  return [(MOV_TIPOS[ult.tipo] || [ult.tipo])[0], (MOV_TIPOS[ult.tipo] || ["", "gold"])[1]];
}
// cor do card do embrião: em estoque = ativo (neutro) · destino concluído (transferido, vendido, destinado a terceiros) = verde · descarte = vermelho · outras baixas = cinza
function corEmb(u) {
  if (!u || saldoLote(u) > 0) return "st-neutro";
  const ult = [...(u.movs || [])].filter((m) => m && sinalMov(m) < 0).pop();
  if (ult && ["uso", "venda", "terceiro"].includes(ult.tipo)) return "st-ok";
  if (ult && ult.tipo === "descarte") return "st-falha";
  return "st-outro";
}

/* Migração segura: lote antigo (um registro com quantidade) -> um registro por embrião.
   - não toca em registros que já são individuais (têm loteId) — rodar de novo não duplica nada;
   - ids determinísticos (lote-e1, lote-e2…), então a conversão dá sempre o mesmo resultado;
   - cada movimentação antiga é repartida entre os embriões, preservando data, referência e responsável;
   - o registro original fica guardado em db.embrioesOriginais. */
function individualizarEmbrioes(lista) {
  const info = { lotes: 0, embrioes: 0, inconsist: [], originais: [] };
  const arr = (lista || []).filter(Boolean);
  const jaInd = new Set(arr.filter((x) => x.loteId).map((x) => x.loteId));
  const out = [];
  arr.forEach((L) => {
    if (L.loteId) { out.push(L); return; }
    const cod = L.cod || "EMB";
    if (jaInd.has(L.id)) { info.originais.push(L); info.inconsist.push(`Cadastro ${cod}: já havia embriões individuais deste cadastro; o registro antigo não foi convertido de novo (guardado no backup).`); return; }
    const movs = (L.movs || []).filter(Boolean).map((m, i) => (m.id ? m : { ...m, id: `${L.id}-m${i}` }));
    const base = { ...L }; delete base.movs; delete base.id; delete base.cod;
    const units = [], estoque = [], pend = [];
    let seq = 0;
    const cria = (m) => {
      seq += 1;
      const u = { ...base, socios: (L.socios || []).map((s) => ({ ...s })), compra: L.compra ? { ...L.compra } : L.compra,
        id: `${L.id}-e${seq}`, loteId: L.id, loteCod: cod, seq, migradoDe: L.id, movs: [{ ...m, id: `${m.id}-${seq}`, qtd: 1, grupo: m.id }] };
      units.push(u); estoque.push(u);
    };
    const baixa = (m, k) => { const u = estoque.shift(); const mm = { ...m, id: `${m.id}-${u.seq}`, qtd: 1, grupo: m.id }; if (Array.isArray(m.prenhezIds)) mm.prenhezIds = m.prenhezIds[k] ? [m.prenhezIds[k]] : []; u.movs.push(mm); };
    movs.forEach((m) => {
      const q = Math.max(0, Math.round(num(m.qtd)));
      if (m.tipo === "local") { estoque.forEach((u) => u.movs.push({ ...m, id: `${m.id}-${u.seq}`, grupo: m.id })); return; }
      const s = sinalMov(m);
      if (s > 0) { for (let i = 0; i < q; i++) cria(m); }
      else if (s < 0) { for (let k = 0; k < q; k++) { if (estoque.length) baixa(m, k); else pend.push([m, k]); } }
    });
    let falta = 0;
    pend.forEach(([m, k]) => { if (estoque.length) baixa(m, k); else falta += 1; });
    if (!units.length) { out.push(L); info.inconsist.push(`Cadastro ${cod}: não tem entradas de embriões; mantido como estava.`); return; }
    units.forEach((u) => { u.cod = codEmb(cod, u.seq, units.length); });
    const antes = resumoLote(L).saldo, depois = units.filter((u) => saldoLote(u) > 0).length;
    if (falta) info.inconsist.push(`Cadastro ${cod}: as saídas registradas eram ${falta} a mais que as entradas; o saldo ficou em ${depois} (antes aparecia ${antes}).`);
    else if (antes !== depois) info.inconsist.push(`Cadastro ${cod}: saldo ${antes} antes e ${depois} depois da conversão.`);
    info.lotes += 1; info.embrioes += units.length; info.originais.push(L);
    out.push(...units);
  });
  return { lista: out, info };
}
let ultimaIndividualizacao = null;   // resultado da última conversão feita ao carregar os dados (para o aviso)

// números da aspiração: das prenhezes e lotes vinculados (ou dos campos antigos, se ainda não houver vínculo)
function dadosAsp(a, ativos, embrioes) {
  const lotes = (embrioes || []).filter((l) => l && l.aspiracaoId === a.id);
  const idsLote = new Set(lotes.map(grupoDe));
  const ps = (ativos || []).filter((x) => x && x.tipo === "prenhez" && x.origem !== "genealogia" && (origemDe(x) === a.id || (x.loteOrigemId && idsLote.has(x.loteOrigemId))));
  const manual = ps.length === 0;
  const E = a.embrioes === "" || a.embrioes == null ? null : Math.round(num(a.embrioes));
  const oocitos = Math.round(num(a.oocitos)) || 0;
  const unid = (l) => l.reduce((s, x) => s + qtdTotal(x), 0);
  const frescas = manual ? Math.round(num(a.embrioesTransf)) : unid(ps.filter((x) => !x.loteOrigemId));
  const transf = manual ? frescas : unid(ps);
  const congelados = lotes.length ? lotes.reduce((s, l) => s + resumoLote(l).entrada, 0) : Math.round(num(a.embrioesArmaz));
  const disp = E == null ? 0 : Math.max(0, E - frescas - congelados);
  const conf = manual ? Math.round(num(a.prenhezesConf || a.prenhezes)) : unid(ps.filter(prenhezPositiva));
  const diag = manual ? conf : unid(ps.filter((x) => faseReprod(x).k !== "diag"));
  const nasc = ps.reduce((s, x) => s + qtdConvertidos(x), 0) + qtdConvertidos(a);
  const saldoBanco = lotes.reduce((s, l) => s + saldoLote(l), 0);
  const andamento = ps.filter((x) => faseReprod(x).k !== "enc").length;
  const sa = lc(a.status), dA = a.dataAspiracao || a.dataAsp || "", hoje = today();
  const gest = ps.filter((x) => ["conf", "parto"].includes(faseReprod(x).k)).length, nascidas = ps.filter((x) => qtdConvertidos(x) > 0).length;
  const aguardDiag = ps.filter((x) => faseReprod(x).k === "diag").length;
  const resto = [disp ? `${disp} embrião(ões) a transferir` : "", saldoBanco ? `${saldoBanco} no Banco` : ""].filter(Boolean).join(" · ");
  let st, prox, grupo;
  // regra: a aspiração fica ATIVA até todos os embriões produzidos terem destino registrado (prenhez/TE ou Banco).
  // Com tudo encaminhado ela é CONCLUÍDA — as prenhezes seguem o próprio acompanhamento e os congelados ficam no Banco.
  const encaminhados = frescas + congelados;
  if (sa.includes("cancel")) { st = ["Cancelada", "red"]; prox = "Registro cancelado"; grupo = "sem"; }
  else if (a.concluidaManual) { st = ["Concluída", "green"]; grupo = "concluido"; prox = [`Concluída manualmente${a.concluidaManual.data ? ` em ${dataBR(a.concluidaManual.data)}` : ""}`, saldoBanco ? `${saldoBanco} embrião(ões) continuam no Banco` : ""].filter(Boolean).join(" · "); }
  else if (sa.includes("finalizada") || sa.includes("concluída") || sa.includes("concluida")) { st = ["Concluída", "green"]; grupo = "concluido"; prox = "Marcada como concluída no cadastro"; }
  else if (E === 0 && !ps.length && !lotes.length && !encaminhados) { st = ["Sem embriões viáveis", "red"]; grupo = "sem"; prox = `Laboratório informou 0 embrião${oocitos ? ` (${oocitos} oócito(s))` : ""}`; }
  else if (E != null && disp === 0) { st = ["Concluída", "green"]; grupo = "concluido"; prox = [transf ? `${transf} transferido(s)` : "", gest ? `${gest} em gestação (acompanhe em Prenhezes)` : "", aguardDiag ? `${aguardDiag} aguardando diagnóstico (em Prenhezes)` : "", nasc ? `${nasc} nascimento(s)` : "", saldoBanco ? `${saldoBanco} no Banco de Embriões` : ""].filter(Boolean).join(" · ") || "Todos os embriões encaminhados"; }
  else if (disp > 0) { st = ["Aguardando encaminhamento", "amber"]; grupo = "andamento"; prox = [`${disp} embrião(ões) sem destino: gerar prenhez ou enviar ao Banco`, transf ? `${transf} já transferido(s)` : "", saldoBanco ? `${saldoBanco} no Banco` : ""].filter(Boolean).join(" · "); }
  else if ((ps.length || lotes.length || encaminhados || (manual && conf > 0)) && !a.mantidaAtiva) { st = ["Concluída", "green"]; grupo = "concluido"; prox = [ps.length || transf ? `${ps.length || transf} prenhez(es) gerada(s)/vinculada(s)` : "", gest ? `${gest} em gestação (acompanhe em Prenhezes)` : "", nasc ? `${nasc} nascimento(s)` : "", saldoBanco ? `${saldoBanco} no Banco de Embriões` : ""].filter(Boolean).join(" · ") || "Embriões encaminhados"; }
  else if (ps.length || lotes.length || encaminhados || (manual && conf > 0)) { st = ["Aguardando resultado", "amber"]; grupo = "andamento"; prox = [transf ? `${transf} transferido(s)` : "", saldoBanco ? `${saldoBanco} no Banco` : "", "reaberta manualmente: conclua quando quiser"].filter(Boolean).join(" · "); }
  else if (dA && dA <= hoje) { st = ["Realizada · aguardando resultado", "amber"]; grupo = "andamento"; prox = "Próxima ação: lançar o resultado do laboratório (editar a ficha)"; }
  else { st = ["A realizar", "gold"]; grupo = "pendente"; prox = dA ? `Aspiração prevista para ${dataBR(dA)}` : "Próxima ação: informar a data e o resultado da aspiração"; }
  const cor = COR_GRUPO[grupo] || "";
  const destaque = cor;   // compatibilidade
  return { lotes, ps, manual, E, oocitos, frescas, transf, congelados, disp, conf, diag, nasc, saldoBanco, andamento, st, prox, grupo, cor, destaque };
}

/* -------------------------------- seed --------------------------------- */
function markPaid(list, n) { return list.map((p, i) => (i < n ? { ...p, valorPago: p.valor, dataPagamento: p.venc } : p)); }
function build(a, pagas) {
  const w = { comissaoTipo: "Sobre o valor da parcela", comissaoPct: 8, considerarVencidasPagas: false, ...a, socios: a.socios || [], videos: a.videos || [], historico: a.historico || [] };
  w.parcelasList = markPaid(ensureParcelas(w), pagas || 0);
  return w;
}
const SEED = {
  ativos: [
    build({
      id: "a1", tipo: "animal", nome: "Imperatriz FIV da Serra", registro: "NEL-884213",
      raca: "Nelore", sexo: "Fêmea", nascimento: "2021-03-12", status: "Doadora",
      ondeEsta: "Central Alta Genetics",
      pai: "Rei do Vale FIV", mae: "Duquesa TE da Serra",
      avoPaterno: "Sultão FIV", avoPaterna: "Estrela do Vale", avoMaterno: "Barão TE", avoMaterna: "Princesa da Serra",
      obsGen: "Doadora de altíssima demanda genética.",
      leilao: "Elite Genética 2024", dataCompra: "2024-06-15", vendedor: "Cabanha Vale Verde", obsCompra: "Arrematada por cota.",
      porcentagemComprada: 100, valorParcela: 35000, parcelas: 12, primeiroVenc: "2024-07-15",
      comissaoTipo: "Sobre o valor da parcela", comissaoPct: 8, frete: 3500, outros: 1200, considerarVencidasPagas: true,
      videos: [{ id: uid(), tipo: "Pista/Leilão", url: "https://www.youtube.com/watch?v=aqz-KE-bpKQ", obs: "Apresentação no leilão" }],
      socios: [{ id: uid(), nome: "Serra Dourada Agro", pct: 60 }, { id: uid(), nome: "Haras Boa Vista", pct: 40 }],
      historico: [{ id: uid(), data: "2024-06-15", tipo: "Compra", desc: "Arrematada no leilão Elite Genética", responsavel: "Diretoria" }],
    }, 0),
    build({
      id: "a2", tipo: "animal", nome: "Titã FIV do Horizonte", registro: "NEL-773540",
      raca: "Nelore", sexo: "Macho", nascimento: "2020-08-01", status: "Pista",
      ondeEsta: "Fazenda Santa Maria", pai: "Colosso FIV", mae: "Joia do Horizonte", obsGen: "Touro central do programa.",
      leilao: "Compra particular", dataCompra: "2023-11-02", vendedor: "Fazenda Horizonte",
      porcentagemComprada: 100, valorParcela: 68000, parcelas: 10, primeiroVenc: "2023-12-02",
      comissaoTipo: "Sobre o valor total estimado", comissaoPct: 8, frete: 5000, outros: 0, considerarVencidasPagas: true,
      socios: [{ id: uid(), nome: "Serra Dourada Agro", pct: 100 }],
      historico: [{ id: uid(), data: "2023-11-02", tipo: "Compra", desc: "Compra direta finalizada", responsavel: "Diretoria" }],
    }, 0),
    build({
      id: "p1", tipo: "prenhez", nome: "Prenhez Imperatriz × Titã #01",
      doadora: "Imperatriz FIV da Serra", receptora: "Receptora RC-220", touro: "Titã FIV do Horizonte",
      dataInsem: "2025-02-10", dataParto: "2025-11-17", sexoPrev: "Fêmea", status: "Confirmada",
      raca: "Nelore", ondeEsta: "Fazenda São João", veterinario: "Dr. Almeida", laboratorio: "In Vitro Brasil",
      avoPaterno: "Colosso FIV", avoPaterna: "Joia do Horizonte", avoMaterno: "Rei do Vale FIV", avoMaterna: "Duquesa TE da Serra",
      leilao: "Venda particular", dataCompra: "2025-02-12", vendedor: "Serra Dourada Agro",
      porcentagemComprada: 100, valorParcela: 15833.33, parcelas: 6, primeiroVenc: "2025-03-01",
      comissaoTipo: "Sobre o valor da parcela", comissaoPct: 8, frete: 0, outros: 18500, considerarVencidasPagas: true,
      socios: [{ id: uid(), nome: "Grupo Investidores", pct: 50 }, { id: uid(), nome: "Serra Dourada Agro", pct: 50 }],
      historico: [{ id: uid(), data: "2025-02-10", tipo: "Transferência de embrião", desc: "TE na receptora RC-220", responsavel: "Dr. Almeida" }],
    }, 0),
    build({
      id: "s1", tipo: "aspiracao", nome: "Aspiração Imperatriz — Fev/2025", doadora: "Imperatriz FIV da Serra",
      dataAsp: "2025-02-01", touro: "Titã FIV do Horizonte", laboratorio: "In Vitro Brasil", veterinario: "Dra. Souza",
      status: "Embriões produzidos", ondeEsta: "In Vitro Brasil",
      oocitos: 28, embrioes: 14, viaveis: 11, congelados: 6, transferidos: 5, prenhezes: 3,
      paiDoadora: "Rei do Vale FIV", maeDoadora: "Duquesa TE da Serra", paiTouro: "Colosso FIV", maeTouro: "Joia do Horizonte",
      leilao: "Programa próprio", dataCompra: "2025-02-01", vendedor: "Serra Dourada Agro",
      porcentagemComprada: 100, valorParcela: 38000, parcelas: 1, primeiroVenc: "2025-02-05",
      comissaoTipo: "Sobre o valor da parcela", comissaoPct: 8, frete: 0, outros: 0, considerarVencidasPagas: true,
      socios: [{ id: uid(), nome: "Serra Dourada Agro", pct: 70 }, { id: uid(), nome: "Haras Boa Vista", pct: 30 }],
      historico: [{ id: uid(), data: "2025-02-01", tipo: "Aspiração realizada", desc: "28 oócitos coletados", responsavel: "Dra. Souza" }],
    }, 0),
  ],
  socios: [
    { id: "sc1", nome: "Serra Dourada Agro", doc: "12.345.678/0001-90", tel: "(17) 99000-0000", email: "contato@serradourada.com", endereco: "Rod. BR-153, km 42", obs: "Sócio majoritário." },
    { id: "sc2", nome: "Haras Boa Vista", doc: "98.765.432/0001-10", tel: "(11) 98888-1111", email: "financeiro@boavista.com", endereco: "São Paulo, SP", obs: "" },
    { id: "sc3", nome: "Grupo Investidores", doc: "45.111.222/0001-33", tel: "(62) 97777-2222", email: "grupo@invest.com", endereco: "Goiânia, GO", obs: "" },
  ],
  leiloes: [{ id: "l1", nome: "Elite Genética 2024" }, { id: "l2", nome: "Expozebu Elite" }, { id: "l3", nome: "Venda particular" }, { id: "l4", nome: "Compra particular" }],
  locais: ["Fazenda Santa Maria", "Fazenda São João", "Central Alta Genetics", "In Vitro Brasil", "Fazenda Serra Dourada"],
  vendedores: [
    { id: "v1", nome: "Cabanha Vale Verde", tipo: "Criatório", doc: "", tel: "", email: "", obs: "" },
    { id: "v2", nome: "Fazenda Horizonte", tipo: "Fazenda", doc: "", tel: "", email: "", obs: "" },
    { id: "v3", nome: "Serra Dourada Agro", tipo: "Empresa", doc: "12.345.678/0001-90", tel: "", email: "", obs: "" },
  ],
  users: [],
};
const stubAnimal = (nm, role) => build({
  id: uid(), tipo: "animal", nome: nm, origem: "genealogia", status: "",
  historico: [{ id: uid(), data: today(), tipo: "Cadastro criado", desc: "Cadastrado via genealogia", responsavel: role || "Sistema" }],
}, 0);

/* ------------------------------ componentes ---------------------------- */
/* Logomarca oficial (PNG com fundo transparente) — nunca recebe fundo, moldura ou placa */
const LOGO_SRC = "/brand/sm-logo.png";        // 720 px — login e telas de abertura
const LOGO_SRC_SM = "/brand/sm-logo-260.png"; // 260 px — menu e cabeçalho
function Logo({ className = "", alt = "SM Agropecuária", small = false }) { return <img className={`sm-logo ${className}`} src={small ? LOGO_SRC_SM : LOGO_SRC} alt={alt} draggable="false" />; }
/* moldura das telas de acesso: logo protagonista + cartão de formulário */
function AuthShell({ children }) {
  return (
    <div className="auth-bg">
      <style>{CSS}</style>
      <div className="auth-stage">
        <div className="auth-hero">
          <Logo className="auth-logo" />
          <div className="auth-name">SM Agropecuária</div>
          <div className="auth-tag">Nelore de elite · Gestão patrimonial</div>
        </div>
        <div className="auth-card">{children}</div>
      </div>
    </div>
  );
}

/* Ícones em linha (um único conjunto, traço 1.6) */
const ICONS = {
  dashboard: "M3 3h7v9H3zM14 3h7v5h-7zM14 12h7v9h-7zM3 16h7v5H3z",
  animal: "M4 4.5h11a3 3 0 0 1 3 3v12H7a3 3 0 0 1-3-3zM18 7.5h2v12M8 9h6M8 12.5h6",
  prenhez: "M12 3a9 9 0 1 0 0 18 9 9 0 0 0 0-18zM12 8a4 4 0 1 0 0 8 4 4 0 0 0 0-8z",
  aspiracao: "M9 3h6M10 3v6.5L4.8 18.4A1.8 1.8 0 0 0 6.4 21h11.2a1.8 1.8 0 0 0 1.6-2.6L14 9.5V3M7.5 15h9",
  importar: "M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M17 8l-5-5-5 5M12 3v12",
  pendencias: "M10.3 3.9 1.9 18a2 2 0 0 0 1.7 3h16.8a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0zM12 9.5v4M12 17h.01",
  criatorios: "M3 10.5 12 4l9 6.5V20a1 1 0 0 1-1 1h-5v-6H9v6H4a1 1 0 0 1-1-1z",
  socios: "M9 4.4a3.6 3.6 0 1 0 0 7.2 3.6 3.6 0 0 0 0-7.2zM2.5 20.5v-1a5 5 0 0 1 5-5h3a5 5 0 0 1 5 5v1M16 4.4a3.6 3.6 0 0 1 0 7.1M21.5 20.5v-1a5 5 0 0 0-3.4-4.7",
  parcelas: "M5 2.5v19l2.3-1.5 2.3 1.5 2.4-1.5 2.4 1.5 2.3-1.5 2.3 1.5v-19l-2.3 1.5-2.3-1.5-2.4 1.5-2.4-1.5-2.3 1.5zM9 9h6M9 13h6",
  leiloes: "m14 4 6 6M11.5 6.5l6 6M13 5l-5.5 5.5 6 6L19 11M9.5 13.5l-6 6M13 21h8",
  relatorios: "M3.5 3.5v17h17M7.5 15.5l4-4.5 3 3 5-6",
  lixeira: "M4 7h16M10 11v6M14 11v6M5.5 7l1 13h11l1-13M9 7V4h6v3",
  usuarios: "M12 3.5 4.5 6.5v5c0 4.6 3.2 8 7.5 9.5 4.3-1.5 7.5-4.9 7.5-9.5v-5zM9 12l2 2 4-4",
  menu: "M4 7h16M4 12h16M4 17h16",
  fechar: "M6 6l12 12M18 6 6 18",
  local: "M12 21s-7-6.2-7-11.5A7 7 0 0 1 19 9.5C19 14.8 12 21 12 21zM12 7a2.5 2.5 0 1 0 0 5 2.5 2.5 0 0 0 0-5z",
  play: "M7 5v14l12-7z",
  som: "M4 9.5h3.5L12 6v12l-4.5-3.5H4zM16 9.5l5 5M21 9.5l-5 5",
  expandir: "M14 4h6v6M10 20H4v-6M20 4l-7 7M4 20l7-7",
  zoomMais: "M11 4a7 7 0 1 0 0 14 7 7 0 0 0 0-14zM20.5 20.5 16 16M8 11h6M11 8v6",
  zoomMenos: "M11 4a7 7 0 1 0 0 14 7 7 0 0 0 0-14zM20.5 20.5 16 16M8 11h6",
  nascer: "M12 3c-3.5 0-6 4.5-6 9a6 6 0 0 0 12 0c0-4.5-2.5-9-6-9zM9 13l2 2 4-4",
  embriao: "M12 3.5a8.5 8.5 0 1 0 0 17 8.5 8.5 0 0 0 0-17zM9.3 8.6a2 2 0 1 0 0 4 2 2 0 0 0 0-4zM14.7 11.4a2 2 0 1 0 0 4 2 2 0 0 0 0-4z",
  recebimentos: "M12 3v18M16.5 7.2c-.6-1.4-2.3-2.2-4.5-2.2-2.6 0-4.5 1.3-4.5 3.1 0 4.1 9 2.3 9 6.4 0 1.8-1.9 3.1-4.5 3.1-2.3 0-4.1-.9-4.6-2.4",
};
function Ico({ n, size = 18, className = "" }) {
  const d = ICONS[n]; if (!d) return null;
  return <svg className={`ico ${className}`} width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d={d} /></svg>;
}
/* tema dos gráficos (Recharts) — cores da identidade SM */
const CH = {
  grid: "rgba(28,40,33,.08)", tick: { fontSize: 11.5, fill: "#8A938E" },
  ouro: "#B89A5E", esmeralda: "#176B46", luz: "#1F8A52", sage: "#7FA592", areia: "#D9D5CB",
  tip: { contentStyle: { background: "rgba(255,255,255,.96)", border: "1px solid rgba(28,40,33,.1)", borderRadius: 10, color: "#1C2621", fontSize: 12.5, boxShadow: "0 10px 30px rgba(20,30,25,.14)" }, labelStyle: { color: "#58635D", fontWeight: 600, marginBottom: 4 }, itemStyle: { color: "#1C2621" }, cursor: { fill: "rgba(23,107,70,.05)" } },
};
/* valor em reais com tipografia financeira: "R$" e centavos menores */
function MoneyBig({ v, money, className = "" }) {
  const s = (money ? money(v) : fmt(v)) || "";
  const m = s.match(/^(-?\s*R\$)\s*(.*?)(,\d{2})?$/);
  if (!m) return <b className={`money ${className}`}>{s}</b>;
  return <b className={`money ${className}`}><small className="cur">{m[1].replace(/\s/g, "")}</small>{m[2]}{m[3] && <small className="cents">{m[3]}</small>}</b>;
}
function Badge({ children, tone = "gold" }) { return <span className={`badge badge-${tone}`}>{children}</span>; }
function statusTone(s) {
  const v = (s || "").toLowerCase();
  if (["pago", "confirmada", "ativo", "matriz", "reprodutor", "finalizada", "doadora"].some((x) => v.includes(x))) return "green";
  if (["vencido", "perdida", "cancelada", "descartado", "falecido"].some((x) => v.includes(x))) return "red";
  if (["parcial", "aberto", "aguardando", "avaliação", "aposentada"].some((x) => v.includes(x))) return "amber";
  return "gold";
}
const KPI = ({ label, value, sub, tone, icon, onClick }) => (
  <div className={`kpi ${onClick ? "clk" : ""}`} onClick={onClick} role={onClick ? "button" : undefined} tabIndex={onClick ? 0 : undefined} onKeyDown={onClick ? (e) => { if (e.key === "Enter") onClick(); } : undefined}>
    <div className="kpi-top">{icon && <span className="kpi-ic">{icon}</span>}<div className="kpi-label">{label}</div></div>
    <div className={`kpi-value ${tone || ""}`}>{value}</div>{sub && <div className="kpi-sub">{sub}</div>}</div>
);

/* autocomplete genérico */
function AutoField({ value, onChange, suggestions, onCreate, placeholder, regMap }) {
  const [open, setOpen] = useState(false);
  const [q, setQ] = useState(value || "");
  const [hi, setHi] = useState(-1);
  useEffect(() => setQ(value || ""), [value]);
  const nrm = (s) => chaveNome(s);
  const ql = nrm(q);
  const sugs = (suggestions || []).filter((s) => typeof s === "string" && s);
  const matches = sugs.filter((s) => nrm(s).includes(ql)).slice(0, 6);
  const rgDe = (m) => (regMap && regMap[lc(m)]) || "";
  const exact = sugs.some((s) => nrm(s) === ql);
  const podeCriar = q && !exact && onCreate;
  const opts = [...matches, ...(podeCriar ? ["__create__"] : [])];
  const escolher = (m) => { if (m === "__create__") { onCreate(q); setQ(q); onChange(q); } else { setQ(m); onChange(m); } setOpen(false); setHi(-1); };
  const onKey = (e) => {
    if (!open && (e.key === "ArrowDown" || e.key === "ArrowUp")) { setOpen(true); return; }
    if (e.key === "ArrowDown") { e.preventDefault(); setHi((h) => Math.min(opts.length - 1, h + 1)); }
    else if (e.key === "ArrowUp") { e.preventDefault(); setHi((h) => Math.max(0, h - 1)); }
    else if (e.key === "Enter") { if (open && hi >= 0 && opts[hi]) { e.preventDefault(); escolher(opts[hi]); } }
    else if (e.key === "Escape") { if (open) { e.stopPropagation(); setOpen(false); setHi(-1); } }
  };
  return (
    <div className="auto">
      <input value={q} placeholder={placeholder || "digite para buscar…"}
        onChange={(e) => { setQ(e.target.value); onChange(e.target.value); setOpen(true); setHi(-1); }}
        onKeyDown={onKey}
        onFocus={() => setOpen(true)} onBlur={() => setTimeout(() => setOpen(false), 160)} />
      {open && opts.length > 0 && (
        <div className="auto-menu">
          {matches.map((m, i) => <button type="button" key={m} className={`auto-item ${hi === i ? "hi" : ""}`} onMouseDown={() => escolher(m)} onMouseEnter={() => setHi(i)}>{m}{rgDe(m) && <span className="auto-rg">RG {rgDe(m)}</span>}</button>)}
          {podeCriar && (
            <button type="button" className={`auto-item create ${hi === matches.length ? "hi" : ""}`} onMouseDown={() => escolher("__create__")} onMouseEnter={() => setHi(matches.length)}>＋ Cadastrar “{q}”</button>
          )}
        </div>
      )}
    </div>
  );
}

/* ------------------------- mídia dos cartões (vídeo / foto) ------------------------- */
/* Interpreta o link de vídeo cadastrado. Só reproduz no cartão o que pode ser incorporado. */
function videoInfo(url) {
  const u = (url || "").trim();
  if (!u) return null;
  const yt = u.match(/(?:youtu\.be\/|youtube(?:-nocookie)?\.com\/(?:watch\?(?:[^#]*&)?v=|embed\/|shorts\/|live\/|v\/))([\w-]{11})/);
  if (yt) {
    const id = yt[1], vertical = /\/shorts\//.test(u);
    const base = `https://www.youtube-nocookie.com/embed/${id}`;
    return { kind: "yt", id, vertical, thumb: `https://i.ytimg.com/vi/${id}/hqdefault.jpg`,
      muted: `${base}?autoplay=1&mute=1&loop=1&playlist=${id}&controls=0&playsinline=1&modestbranding=1&rel=0&disablekb=1&iv_load_policy=3`,
      full: `${base}?autoplay=1&playsinline=1&rel=0&modestbranding=1` };
  }
  const vm = u.match(/vimeo\.com\/(?:video\/)?(\d+)/);
  if (vm) {
    const id = vm[1];
    return { kind: "vimeo", id, vertical: false, thumb: "", oembed: `https://vimeo.com/api/oembed.json?url=${encodeURIComponent("https://vimeo.com/" + id)}`,
      muted: `https://player.vimeo.com/video/${id}?background=1&muted=1&loop=1&autoplay=1&playsinline=1`,
      full: `https://player.vimeo.com/video/${id}?autoplay=1&playsinline=1` };
  }
  if (/\.(mp4|webm|mov|m4v)(\?|#|$)/i.test(u)) return { kind: "file", src: u, vertical: false, thumb: "" };
  return { kind: "ext", url: u };
}
const midiaDoAnimal = (a) => {
  const vids = ((a && a.videos) || []).filter((v) => v && v.url).map((v) => ({ ...videoInfo(v.url), url: v.url, tipo: v.tipo }));
  const tocavel = vids.find((v) => v.kind === "yt" || v.kind === "vimeo" || v.kind === "file");
  return { video: tocavel || null, externo: !tocavel && vids.length ? vids[0] : null, foto: (a && a.foto && /^https?:\/\//i.test(a.foto)) ? a.foto : "" };
};

/* Reprodução automática controlada: só os cartões mais visíveis tocam
   (até 3 no computador, 1 no celular); fora da tela o player é removido. */
const autoplay = (() => {
  const itens = new Map(); let io = null; let suspensos = 0;
  const bloqueado = () => {
    try {
      if (window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches) return true;
      const c = navigator.connection; if (c && c.saveData) return true;
    } catch (e) {}
    return false;
  };
  const limite = () => (window.matchMedia && window.matchMedia("(max-width: 860px)").matches ? 1 : 3);
  const recalcula = () => {
    const vis = [...itens.entries()].filter(([, s]) => s.ratio >= 0.6).sort((x, y) => y[1].ratio - x[1].ratio);
    const max = bloqueado() || suspensos > 0 ? 0 : limite();
    const tocam = new Set(vis.slice(0, max).map(([el]) => el));
    itens.forEach((s, el) => { const p = tocam.has(el); if (s.playing !== p) { s.playing = p; s.set(p); } });
  };
  const obs = () => {
    if (!io && typeof IntersectionObserver !== "undefined") {
      io = new IntersectionObserver((ents) => { ents.forEach((e) => { const s = itens.get(e.target); if (s) s.ratio = e.isIntersecting ? e.intersectionRatio : 0; }); recalcula(); }, { threshold: [0, 0.3, 0.6, 0.8, 1] });
    }
    return io;
  };
  return {
    add(el, set) { itens.set(el, { ratio: 0, playing: false, set }); const o = obs(); if (o) o.observe(el); },
    del(el) { const o = obs(); if (o) o.unobserve(el); itens.delete(el); recalcula(); },
    // janela aberta por cima (ficha): para todos os vídeos e libera o player
    suspender(sim) { suspensos = Math.max(0, suspensos + (sim ? 1 : -1)); recalcula(); },
  };
})();
function useAutoplay(ref, ativo) {
  const [tocando, setTocando] = useState(false);
  useEffect(() => {
    const el = ref.current; if (!el || !ativo) return;
    autoplay.add(el, setTocando);
    return () => autoplay.del(el);
  }, [ativo]);
  return tocando;
}

function VideoCompleto({ v, titulo, onClose }) {
  useEffect(() => {
    const k = (e) => { if (e.key === "Escape") onClose(); };
    window.addEventListener("keydown", k); const antes = document.body.style.overflow; document.body.style.overflow = "hidden";
    return () => { window.removeEventListener("keydown", k); document.body.style.overflow = antes; };
  }, []);
  return createPortal(
    <div className="vfull-bg" onClick={(e) => { e.stopPropagation(); onClose(); }}>
      <div className={`vfull ${v.vertical ? "vert" : ""}`} onClick={(e) => e.stopPropagation()}>
        <div className="vfull-h"><b>{titulo}</b><button className="x" onClick={onClose} aria-label="Fechar vídeo"><Ico n="fechar" size={16} /></button></div>
        <div className="vfull-frame">
          {v.kind === "file"
            ? <video src={v.src} controls autoPlay playsInline />
            : <iframe src={v.full} title={titulo} allow="autoplay; fullscreen; picture-in-picture; encrypted-media" allowFullScreen />}
        </div>
      </div>
    </div>, document.body);
}

function MidiaAnimal({ a, chips }) {
  const ref = useRef(null);
  const { video, externo, foto } = useMemo(() => midiaDoAnimal(a), [a]);
  const tocando = useAutoplay(ref, !!video);
  const [thumb, setThumb] = useState(video && video.thumb ? video.thumb : "");
  const [carregou, setCarregou] = useState(false);
  const [full, setFull] = useState(false);
  useEffect(() => { setThumb(video && video.thumb ? video.thumb : ""); }, [video && video.url]);
  useEffect(() => { setCarregou(false); }, [tocando]);
  // miniatura do Vimeo: busca uma única vez, só quando o cartão chega perto da tela
  useEffect(() => {
    if (!video || video.kind !== "vimeo" || thumb) return;
    const el = ref.current; if (!el || typeof IntersectionObserver === "undefined") return;
    const o = new IntersectionObserver((es) => {
      if (es.some((e) => e.isIntersecting)) { o.disconnect(); fetch(video.oembed).then((r) => r.json()).then((j) => j && j.thumbnail_url && setThumb(j.thumbnail_url)).catch(() => {}); }
    }, { rootMargin: "200px" });
    o.observe(el); return () => o.disconnect();
  }, [video]);
  const imagem = thumb || foto;
  const abrirVideo = (e) => { e.stopPropagation(); if (video) setFull(true); else if (externo) window.open(externo.url, "_blank", "noopener"); };
  return (
    <div ref={ref} className={`ac-media ${video && video.vertical ? "vert" : ""} ${imagem || video ? "" : "vazio"}`}>
      {imagem && <img className="ac-blur" src={imagem} alt="" loading="lazy" aria-hidden="true" />}
      {imagem ? <div className="ac-fg"><img src={imagem} alt={video ? `Quadro do vídeo de ${a.nome}` : `Foto de ${a.nome}`} loading="lazy" decoding="async" /></div>
        : !video && <div className="ac-ph"><img src={LOGO_SRC_SM} alt="" aria-hidden="true" /></div>}
      {video && tocando && (
        <div className={`ac-fg ac-player ${carregou ? "on" : ""}`}>
          {video.kind === "file"
            ? <video src={video.src} muted loop playsInline autoPlay preload="metadata" onLoadedData={() => setCarregou(true)} />
            : <iframe src={video.muted} title={`Vídeo de ${a.nome}`} allow="autoplay; encrypted-media; picture-in-picture" tabIndex={-1} onLoad={() => setTimeout(() => setCarregou(true), 350)} />}
        </div>
      )}
      <div className="ac-chips">{chips}</div>
      {video && <button type="button" className="ac-vbtn" onClick={abrirVideo} aria-label={`Abrir vídeo completo de ${a.nome}`}>
        {tocando ? <><Ico n="som" size={13} />Sem som</> : <><Ico n="play" size={12} />Vídeo</>}<span className="ac-exp"><Ico n="expandir" size={12} /></span></button>}
      {!video && externo && <button type="button" className="ac-vbtn" onClick={abrirVideo} aria-label={`Abrir vídeo externo de ${a.nome}`}><Ico n="play" size={12} />Vídeo externo</button>}
      {video && tocando && <span className="ac-prog" aria-hidden="true"><i /></span>}
      {full && video && <VideoCompleto v={video} titulo={a.nome} onClose={() => setFull(false)} />}
    </div>
  );
}

/* ------------------ árvore genealógica (pedigree horizontal) ----------- */
const NW = 150, NH = 46, COL = 178, ROW = 64;
const sexNorm = (s) => { const v = (s || "").toLowerCase(); if (v.startsWith("m")) return "M"; if (v.startsWith("f")) return "F"; return "N"; };
const sexFill = (x) => (x === "M" ? "#e8f0fb" : x === "F" ? "#fbe9f1" : "#f4efe4");
const sexStroke = (x) => (x === "M" ? "#5b86cf" : x === "F" ? "#cf7aa3" : "#d0c4a4");
const sexText = (x) => (x === "M" ? "#274a86" : x === "F" ? "#8a3a66" : "#5a5346");
const truncNome = (s, n = 18) => (!s ? "—" : s.length > n ? s.slice(0, n - 1) + "…" : s);
function ladoLayout(gens, sign) {
  const d = gens.length, leaves = gens[d - 1].length;
  const ys = gens.map((g) => g.map(() => 0));
  gens[d - 1].forEach((_, i) => { ys[d - 1][i] = (i - (leaves - 1) / 2) * ROW; });
  for (let g = d - 2; g >= 0; g--) gens[g].forEach((_, j) => { ys[g][j] = (ys[g + 1][2 * j] + ys[g + 1][2 * j + 1]) / 2; });
  const nodes = [], links = [];
  gens.forEach((arr, g) => arr.forEach((n, j) => {
    const x = sign * (g + 1) * COL, y = ys[g][j];
    nodes.push({ ...n, x, y });
    if (g < d - 1) [2 * j, 2 * j + 1].forEach((cj) => links.push({ x1: x, y1: y, x2: sign * (g + 2) * COL, y2: ys[g + 1][cj], sign }));
  }));
  return { nodes, links, d, leaves };
}
const linkD = (l) => { const pe = l.x1 + l.sign * NW / 2, ce = l.x2 - l.sign * NW / 2, mid = (pe + ce) / 2; return `M ${pe} ${l.y1} H ${mid} V ${l.y2} H ${ce}`; };

function Genealogia({ a }) {
  let center, leftGens, rightGens;
  if (a.tipo === "aspiracao" || a.tipo === "prenhez") {
    const isPren = a.tipo === "prenhez";
    center = { label: isPren ? "Prenhez" : "Aspiração", name: a.nome, sex: isPren ? "F" : "N" };
    leftGens = [[{ label: "Pai", name: a.pai || a.touro, sex: "M" }],
      [{ label: "Avô paterno", name: a.avoPaterno, sex: "M" }, { label: "Avó paterna", name: a.avoPaterna, sex: "F" }]];
    rightGens = [[{ label: "Mãe doadora", name: a.doadora, sex: "F" }],
      [{ label: "Avô materno", name: a.avoMaterno, sex: "M" }, { label: "Avó materna", name: a.avoMaterna, sex: "F" }]];
  } else {
    const isPren = false;
    center = { label: "Animal", name: a.nome, sex: sexNorm(a.sexo) };
    leftGens = [[{ label: isPren ? "Pai (touro)" : "Pai", name: isPren ? a.touro : a.pai, sex: "M" }],
      [{ label: "Avô paterno", name: a.avoPaterno, sex: "M" }, { label: "Avó paterna", name: a.avoPaterna, sex: "F" }]];
    rightGens = [[{ label: isPren ? "Mãe (doadora)" : "Mãe", name: isPren ? a.doadora : a.mae, sex: "F" }],
      [{ label: "Avô materno", name: a.avoMaterno, sex: "M" }, { label: "Avó materna", name: a.avoMaterna, sex: "F" }]];
    const bis = ["bis_pp_p", "bis_pp_m", "bis_pm_p", "bis_pm_m", "bis_mp_p", "bis_mp_m", "bis_mm_p", "bis_mm_m"];
    if (!isPren && bis.some((k) => a[k])) {
      leftGens.push([{ label: "Bisavô", name: a.bis_pp_p, sex: "M" }, { label: "Bisavó", name: a.bis_pp_m, sex: "F" },
        { label: "Bisavô", name: a.bis_pm_p, sex: "M" }, { label: "Bisavó", name: a.bis_pm_m, sex: "F" }]);
      rightGens.push([{ label: "Bisavô", name: a.bis_mp_p, sex: "M" }, { label: "Bisavó", name: a.bis_mp_m, sex: "F" },
        { label: "Bisavô", name: a.bis_mm_p, sex: "M" }, { label: "Bisavó", name: a.bis_mm_m, sex: "F" }]);
    }
  }
  // Pedigree tradicional: animal ao centro, família MATERNA à esquerda e PATERNA à direita.
  // (mesmos dados e relações; só muda a apresentação)
  const GW = 178, GH = 54, GCOL = 212, GROW = 70;
  const lado = (gens, sign) => {
    const dd = gens.length, folhas = gens[dd - 1].length;
    const ys = gens.map((g) => g.map(() => 0));
    gens[dd - 1].forEach((_, i) => { ys[dd - 1][i] = (i - (folhas - 1) / 2) * GROW; });
    for (let g = dd - 2; g >= 0; g--) gens[g].forEach((_, j) => { ys[g][j] = (ys[g + 1][2 * j] + ys[g + 1][2 * j + 1]) / 2; });
    const ns = [], ls = [];
    gens.forEach((arr, g) => arr.forEach((n, j) => {
      const x = sign * (g + 1) * GCOL, y = ys[g][j];
      ns.push({ ...n, x, y });
      if (g < dd - 1) [2 * j, 2 * j + 1].forEach((cj) => ls.push({ x1: x, y1: y, x2: sign * (g + 2) * GCOL, y2: ys[g + 1][cj], sign }));
    }));
    return { ns, ls, dd, folhas };
  };
  const materna = rightGens, paterna = leftGens;
  const LM = lado(materna, -1), LP = lado(paterna, 1);
  const prof = Math.max(LM.dd, LP.dd);
  const nodes = [{ ...center, x: 0, y: 0, side: "C" }, ...LM.ns.map((n) => ({ ...n, side: "M" })), ...LP.ns.map((n) => ({ ...n, side: "P" }))];
  const links = [...LM.ls, ...LP.ls, { x1: 0, y1: 0, x2: -GCOL, y2: 0, sign: -1 }, { x1: 0, y1: 0, x2: GCOL, y2: 0, sign: 1 }];
  const caminho = (l) => { const pe = l.x1 + l.sign * GW / 2, ce = l.x2 - l.sign * GW / 2, mid = (pe + ce) / 2; return `M ${pe} ${l.y1} H ${mid} V ${l.y2} H ${ce}`; };
  const maxX = prof * GCOL + GW / 2 + 12;
  const maxY = (Math.max(LM.folhas, LP.folhas) / 2) * GROW + GH / 2 + 34;
  const natW = 2 * maxX, natH = 2 * maxY;
  const vb = `${-maxX} ${-maxY} ${natW} ${natH}`;
  const sym = (s) => (s === "M" ? "♂" : s === "F" ? "♀" : "");
  // ---- navegação da árvore (mesmo componente no notebook e no celular) ----
  // Auto Fit: ao abrir (ou ao pedir "Ajustar") calcula a maior escala em que a árvore
  // inteira cabe na área disponível. Durante a pinça o zoom é aplicado só como
  // transformação visual (GPU) e confirmado uma única vez ao soltar os dedos.
  const viewRef = useRef(null), svgRef = useRef(null), canvasRef = useRef(null);
  const [esc, setEsc] = useState(null);            // escala confirmada (null = ainda medindo)
  const [altura, setAltura] = useState(null);      // altura da janela da árvore
  const foco = useRef(null);                       // ponto a manter fixo após mudar o zoom
  const MIN = 0.12, MAX = 2.4, MARGEM = 12;
  const limita = (v) => Math.max(MIN, Math.min(MAX, v));
  const escRef = useRef(esc); escRef.current = esc;
  // área máxima que a árvore pode ocupar na ficha (orientação e tamanho atuais)
  const alturaMax = () => {
    const vh = window.innerHeight || 800;
    return Math.round(Math.max(220, Math.min(vh * (vh < 560 ? 0.78 : 0.62), 640)));
  };
  // maior escala em que toda a árvore cabe, com margem de segurança
  const calculaAjuste = () => {
    const v = viewRef.current; if (!v) return null;
    const w = Math.max(120, v.clientWidth - MARGEM * 2), hMax = alturaMax();
    const sL = w / natW, sA = (hMax - MARGEM * 2) / natH;
    const s1 = limita(Math.min(sL, sA));
    return { s: s1, h: Math.round(Math.min(hMax, natH * s1 + MARGEM * 2)) };
  };
  const autoFit = () => {
    const r = calculaAjuste(); if (!r) return;
    setAltura(r.h); foco.current = { centro: true }; setEsc(r.s);
  };
  // posição do desenho dentro da janela rolável (SVG não tem offsetLeft)
  const origem = () => { const v = viewRef.current, svg = svgRef.current; const a = v.getBoundingClientRect(), b = svg.getBoundingClientRect(); return { x: b.left - a.left + v.scrollLeft, y: b.top - a.top + v.scrollTop }; };
  // abre com Auto Fit; reabrir a ficha ou trocar de animal enquadra de novo
  useEffect(() => { autoFit(); }, [a && a.id, natW, natH]);
  // mudança real de orientação/largura: reenquadra uma vez, depois que a tela estabiliza
  useEffect(() => {
    let w0 = window.innerWidth, h0 = window.innerHeight, t = null;
    const onResize = () => {
      clearTimeout(t);
      t = setTimeout(() => {
        const w = window.innerWidth, h = window.innerHeight;
        const girou = (w > h) !== (w0 > h0);
        if (girou || Math.abs(w - w0) > 60) { w0 = w; h0 = h; autoFit(); }
      }, 320);
    };
    window.addEventListener("resize", onResize);
    window.addEventListener("orientationchange", onResize);
    return () => { clearTimeout(t); window.removeEventListener("resize", onResize); window.removeEventListener("orientationchange", onResize); };
  }, [natW, natH]);
  // depois de confirmar uma escala, posiciona a rolagem (uma medição só)
  React.useLayoutEffect(() => {
    const f = foco.current; foco.current = null;
    const v = viewRef.current; if (!f || !v || !svgRef.current || esc == null) return;
    const o = origem();
    if (f.centro) {
      v.scrollLeft = o.x + (natW / 2) * esc - v.clientWidth / 2;
      v.scrollTop = o.y + (natH / 2) * esc - v.clientHeight / 2;
      return;
    }
    v.scrollLeft = o.x + f.cx * esc - f.fx;
    v.scrollTop = o.y + f.cy * esc - f.fy;
  }, [esc]);
  // ponto do desenho (em coordenadas da árvore) sob um ponto da janela
  const pontoEm = (fx, fy) => {
    const v = viewRef.current, s0 = escRef.current; const o = origem();
    return { fx, fy, cx: (v.scrollLeft + fx - o.x) / s0, cy: (v.scrollTop + fy - o.y) / s0 };
  };
  const confirma = (novo, f) => {
    const s1 = limita(novo);
    if (esc != null && Math.abs(s1 - esc) < 0.001) return;
    foco.current = f; setEsc(s1);
  };
  const zoomEm = (novo, fx, fy) => {   // botões + e −: zoom em torno do centro da janela
    const v = viewRef.current; if (!v || esc == null) return;
    confirma(novo, pontoEm(fx == null ? v.clientWidth / 2 : fx, fy == null ? v.clientHeight / 2 : fy));
  };
  const zoomRef = useRef(zoomEm); zoomRef.current = zoomEm;
  const confirmaRef = useRef(confirma); confirmaRef.current = confirma;
  // gestos: pinça e Ctrl+roda (trackpad) aplicam só transform durante o movimento
  useEffect(() => {
    const v = viewRef.current, cv = canvasRef.current; if (!v || !cv) return;
    let g = null, raf = 0, fimRoda = 0;
    const desenha = () => {
      raf = 0; if (!g) return;
      const k = g.s / g.s0;
      cv.style.transformOrigin = `${g.ox}px ${g.oy}px`;
      cv.style.transform = `translate3d(${g.dx}px, ${g.dy}px, 0) scale(${k})`;
    };
    const agenda = () => { if (!raf) raf = requestAnimationFrame(desenha); };
    const inicia = (fx, fy) => {
      const s0 = escRef.current; if (s0 == null) return null;
      const p0 = pontoEm(fx, fy);
      cv.style.willChange = "transform";
      // origem da transformação no sistema do canvas (que começa no canto da área rolável)
      return { s0, s: s0, fx0: fx, fy0: fy, dx: 0, dy: 0, ox: v.scrollLeft + fx, oy: v.scrollTop + fy, p0 };
    };
    const termina = () => {
      if (!g) return;
      const fim = g; g = null;
      if (raf) { cancelAnimationFrame(raf); raf = 0; }
      cv.style.transform = ""; cv.style.transformOrigin = ""; cv.style.willChange = "";
      const fx = fim.fx0 + fim.dx, fy = fim.fy0 + fim.dy;
      confirmaRef.current(fim.s, { fx, fy, cx: fim.p0.cx, cy: fim.p0.cy });
    };
    const dist = (t) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
    const meio = (t, r) => ({ x: (t[0].clientX + t[1].clientX) / 2 - r.left, y: (t[0].clientY + t[1].clientY) / 2 - r.top });
    let rect = null, d0 = 0;
    const ts = (e) => {
      if (e.touches.length !== 2) return;
      e.preventDefault();
      rect = v.getBoundingClientRect(); d0 = dist(e.touches) || 1;
      const m = meio(e.touches, rect); g = inicia(m.x, m.y);
    };
    const tm = (e) => {
      if (!g || e.touches.length !== 2) return;
      e.preventDefault();
      const m = meio(e.touches, rect);
      g.s = limita(g.s0 * dist(e.touches) / d0); g.dx = m.x - g.fx0; g.dy = m.y - g.fy0;
      agenda();
    };
    const te = (e) => { if (g && e.touches.length < 2) termina(); };
    const wh = (e) => {
      if (!e.ctrlKey) return;            // pinça no trackpad chega como Ctrl+roda
      e.preventDefault();
      if (!g) { const r = v.getBoundingClientRect(); g = inicia(e.clientX - r.left, e.clientY - r.top); if (!g) return; }
      g.s = limita(g.s * Math.exp(-e.deltaY / 200)); agenda();
      clearTimeout(fimRoda); fimRoda = setTimeout(termina, 160);
    };
    const gs = (e) => e.preventDefault(); // Safari: impede o zoom da página inteira dentro da árvore
    v.addEventListener("touchstart", ts, { passive: false });
    v.addEventListener("touchmove", tm, { passive: false });
    v.addEventListener("touchend", te); v.addEventListener("touchcancel", te);
    v.addEventListener("wheel", wh, { passive: false });
    v.addEventListener("gesturestart", gs); v.addEventListener("gesturechange", gs);
    return () => {
      clearTimeout(fimRoda); if (raf) cancelAnimationFrame(raf);
      v.removeEventListener("touchstart", ts); v.removeEventListener("touchmove", tm);
      v.removeEventListener("touchend", te); v.removeEventListener("touchcancel", te);
      v.removeEventListener("wheel", wh); v.removeEventListener("gesturestart", gs); v.removeEventListener("gesturechange", gs);
    };
  }, [esc == null]);
  // arrastar com o mouse (no notebook); no celular o arraste é a rolagem nativa
  const arrasto = useRef(null);
  const pd = (e) => { if (e.pointerType !== "mouse" || e.button !== 0) return; const v = viewRef.current; arrasto.current = { x: e.clientX, y: e.clientY, l: v.scrollLeft, t: v.scrollTop }; v.classList.add("arrastando"); };
  const pm = (e) => { const a = arrasto.current; if (!a) return; const v = viewRef.current; v.scrollLeft = a.l - (e.clientX - a.x); v.scrollTop = a.t - (e.clientY - a.y); };
  const pu = () => { if (!arrasto.current) return; arrasto.current = null; viewRef.current && viewRef.current.classList.remove("arrastando"); };
  const s = esc || 1;
  const pct = Math.round(s * 100);
  return (
    <div className="geneal ped">
      <div className="ped-bar">
        <div className="ped-legend">
          <span><i className="sw sw-m" /> Família materna</span>
          <span><i className="sw sw-c" /> {center.label}</span>
          <span><i className="sw sw-p" /> Família paterna</span>
        </div>
        <div className="ped-zoom" role="group" aria-label="Zoom da genealogia">
          <button type="button" onClick={autoFit} title="Enquadrar a árvore inteira">Ajustar</button>
          <button type="button" onClick={() => zoomEm(s / 1.25)} aria-label="Diminuir"><Ico n="zoomMenos" size={15} /></button>
          <span className="ped-zv" aria-live="polite">{pct}%</span>
          <button type="button" onClick={() => zoomEm(s * 1.25)} aria-label="Aumentar"><Ico n="zoomMais" size={15} /></button>
        </div>
      </div>
      <div className="ped-view" ref={viewRef} style={altura ? { height: altura } : undefined}
        onPointerDown={pd} onPointerMove={pm} onPointerUp={pu} onPointerLeave={pu} onPointerCancel={pu}>
        <div className="ped-canvas" ref={canvasRef}>
          <svg ref={svgRef} className="ped-svg" viewBox={vb} width={Math.round(natW * s)} height={Math.round(natH * s)} style={{ visibility: esc == null ? "hidden" : "visible" }}>
            <text x={-maxX + 4} y={-maxY + 16} className="ph-m" fontSize="12" fontWeight="600">FAMÍLIA MATERNA</text>
            <text x={maxX - 4} y={-maxY + 16} textAnchor="end" className="ph-p" fontSize="12" fontWeight="600">FAMÍLIA PATERNA</text>
            {links.map((l, i) => <path key={i} d={caminho(l)} fill="none" className={l.sign < 0 ? "pl-m" : "pl-p"} strokeWidth="1.5" vectorEffect="non-scaling-stroke" />)}
            {nodes.map((n, i) => {
              const main = n.side === "C";
              const h = main ? GH + 8 : GH;
              return (
                <g key={i} className={`pn pn-${n.side}${n.name ? "" : " vazio"}`}>
                  <rect x={n.x - GW / 2} y={n.y - h / 2} width={GW} height={h} rx="12" className="pn-box" />
                  <text x={n.x - GW / 2 + 13} y={n.y - h / 2 + 20} fontSize="11.5" fontWeight="600" className="pn-l">{n.label} {sym(n.sex)}</text>
                  <text x={n.x - GW / 2 + 13} y={n.y + h / 2 - 14} fontSize={main ? 15.5 : 14.5} fontWeight="600" className="pn-v">{truncNome(n.name, 21)}</text>
                  <title>{n.name || "—"}</title>
                </g>
              );
            })}
          </svg>
        </div>
      </div>
      <div className="ped-dica">Pinça ou botões para aproximar · arraste para navegar · "Ajustar" enquadra a árvore inteira</div>
    </div>
  );
}

function VideoBlock({ v }) {
  const emb = toEmbed(v.url);
  if (!v.url) return null;
  return (
    <div className="video-item">
      {emb ? (
        <div className="video-frame"><iframe src={emb} title={v.tipo || "vídeo"} frameBorder="0" allowFullScreen loading="lazy" /></div>
      ) : (
        <a className="btn btn-ghost btn-video" href={v.url} target="_blank" rel="noreferrer"><Ico n="play" size={13} /> Abrir vídeo{v.tipo ? ` — ${v.tipo}` : ""}</a>
      )}
      {v.obs && <span className="video-obs">{v.obs}</span>}
    </div>
  );
}

/* --------------------------- formulário de ficha ----------------------- */
function FichaForm({ tipo, initial, animalNames, animalReg, genIndex, leilaoNames, localNames, vendedorNames, socioNames,
  onQuickAnimal, onQuickLeilao, onQuickLocal, onQuickVendedor, onQuickSocio, onSave, onApprove, onClose, onPacote, pacoteNome, ativos, onVincularClone, onParamsRepro }) {
  const ehPref = !!(initial && initial.__pref);
  const doPac = !!(initial && initial.pacoteId);   // doadora de um pacote: compra, parcelas, comissão e sociedade ficam no pacote
  const [d, setD] = useState(() => initial || { id: uid(), tipo, raca: tipo === "animal" ? "Nelore" : undefined, sexo: tipo === "animal" ? "Fêmea" : undefined, socios: [], videos: [], historico: [], comissaoPct: 8 });
  useEffect(() => {
    const h = (e) => { if (e.key === "Escape") onClose(); };
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  }, [onClose]);
  // editar um campo tira a marca de "sugerido" dele
  const set = (k, v) => setD((p) => { let np = { ...p, [k]: v }; if (k === "dataCompra") np.primeiroVenc = primeiroVencDaCompra(v); if (tipo === "prenhez" || tipo === "aspiracao") { if (!np.previsaoPartoOrigem && origemPrev(p)) np.previsaoPartoOrigem = origemPrev(p); np = sincronizaDatas(np, k); } /* origem avaliada ANTES da mudança */ if (np.__genSug && np.__genSug.includes(k)) np.__genSug = np.__genSug.filter((x) => x !== k); return np; });
  // parâmetros mudaram: a previsão ESTIMADA acompanha (a informada fica como está)
  const prKey = `${PR.gestacaoDias}|${PR.idadeEmbriaoDias}|${PR.diagDiasAposTE}`;
  const prAnt = useRef(prKey);
  useEffect(() => { if (prAnt.current === prKey) return; prAnt.current = prKey; if (tipo === "prenhez" || tipo === "aspiracao") setD((p) => sincronizaDatas(p, "idadeEmbriao")); }, [prKey]);
  const [verParams, setVerParams] = useState(false);
  // aspiração que já gerou prenhezes: as datas ficam em cada prenhez (nunca uma previsão única)
  const prenhezesDaAsp = tipo === "aspiracao" ? (ativos || []).filter((x) => x && x.tipo === "prenhez" && x.origem !== "genealogia" && origemDe(x) === d.id) : [];
  // clone: original confirmado (a genealogia vem dele) e sugestão pelo nome (TN, TN1, TN2…)
  const origClone = tipo === "animal" && d.cloneDeId ? originalDoClone({ ...d, tipo: "animal" }, (ativos || []).filter((x) => x && x.id !== d.id)) : null;
  // confirmou que o pai/mãe/doadora é clone: grava o vínculo e, com a base atualizada, refaz os avós daquele lado
  const [refazGen, setRefazGen] = useState(null);
  const vincularNoForm = (id, origId, campo) => { onVincularClone(id, origId); setRefazGen(campo); };
  useEffect(() => { if (!refazGen) return; const c = refazGen; setRefazGen(null); setComGen(c, d[c] || ""); }, [genIndex]);
  const [cloneManual, setCloneManual] = useState(false);
  const [cloneBusca, setCloneBusca] = useState("");
  const ligaClone = (o) => setD((p) => ({ ...p, cloneDeId: o.id, cloneDe: o.nome, cloneRecusado: "" }));
  const BlocoClone = () => {
    if (tipo !== "animal") return null;
    if (origClone) return (
      <div className="field wide clone-box"><span>🧬 Animal clonado de <b>{origClone.nome}</b>{origClone.registro ? ` (${origClone.registro})` : ""} · RGD, dono, sociedade, local e histórico continuam próprios deste animal; a genealogia é a do original.</span>
        <button type="button" className="rp-infolink" onClick={() => setD((p) => ({ ...p, cloneDeId: "", cloneDe: "" }))}>desfazer vínculo</button></div>);
    const sug = sugerirOriginal(d.nome, d.sexo, ativos, d.id);
    const recusou = d.cloneRecusado && gnorm(d.cloneRecusado) === gnorm(d.nome);
    if (sug.length && !recusou) return (
      <div className="field wide clone-box sug"><span>🧬 Possível clone de {sug.map((o, i) => <React.Fragment key={o.id}>{i ? " ou " : ""}<b>{o.nome}</b>{o.registro ? ` (${o.registro})` : ""}</React.Fragment>)}. Deseja vincular a genealogia?</span>
        <div className="clone-acts">{sug.map((o) => <button type="button" key={o.id} className="btn btn-gold btn-mini" onClick={() => ligaClone(o)}>{sug.length > 1 ? `Clone de ${o.nome}` : "Vincular genealogia"}</button>)}
          <button type="button" className="btn btn-ghost btn-mini" onClick={() => setD((p) => ({ ...p, cloneRecusado: p.nome }))}>Não é clone</button></div></div>);
    if (!cloneManual) return <div className="field wide"><button type="button" className="rp-infolink clone-link" onClick={() => setCloneManual(true)}>Este animal é um clone?</button></div>;
    const achado = animalPorNome(cloneBusca, (ativos || []).filter((x) => x && x.id !== d.id));
    return (
      <div className="field wide clone-box"><span>Animal clonado de <em className="new-hint">· escolha o original já cadastrado</em></span>
        <AutoField value={cloneBusca} onChange={setCloneBusca} suggestions={animalNames} regMap={animalReg} placeholder="buscar o animal original" />
        <div className="clone-acts"><button type="button" className="btn btn-gold btn-mini" disabled={!achado || achado.id === d.id} onClick={() => { ligaClone(achado); setCloneManual(false); }}>{achado ? `Vincular a ${achado.nome}` : "Escolha um animal cadastrado"}</button>
          <button type="button" className="btn btn-ghost btn-mini" onClick={() => setCloneManual(false)}>Cancelar</button></div></div>);
  };
  // qual campo é a "mãe" neste tipo (animal: mae; prenhez/aspiração: doadora)
  const maeKey = tipo === "animal" ? "mae" : "doadora";
  const sugerido = (k) => (d.__genSug || []).includes(k);
  /* ao informar pai/mãe conhecidos, sugere avós E bisavós (só campos vazios, marca como sugestão) */
  const setComGen = (campo, valor) => setD((p) => {
    let np = { ...p, [campo]: valor };
    if (np.__genSug) np.__genSug = np.__genSug.filter((x) => x !== campo);
    if (campo === "doadora") { const reg = (animalReg || {})[lc(valor)]; if (reg && (!p.regDoadora || p.__regAuto)) { np.regDoadora = reg; np.__regAuto = true; } }
    const lado = campo === "pai" ? "pat" : (campo === maeKey ? "mat" : null);
    const sug = new Set(np.__genSug || []);
    if (lado && valor && valor.trim()) {
      const rg = campo === "doadora" ? (np.regDoadora || (animalReg || {})[lc(valor)]) : "";
      fillArvore(np, lado, valor, rg, genIndex, sug, tipo === "animal");
    } else if (AVO_BIS[campo] && tipo === "animal" && valor && valor.trim()) {
      // informou um avô/avó conhecido → puxa os bisavós (os pais dele), mesmo sem o pai/mãe
      fillBisDeAvo(np, campo, valor, genIndex, sug);
    }
    np.__genSug = [...sug];
    return np;
  });
  /* ao ABRIR a ficha: preenche a árvore que der, a partir de pai/mãe E de
     qualquer avô/avó já informado (uma vez). */
  const genInit = useRef(false);
  useEffect(() => {
    if (genInit.current || !genIndex) return;
    genInit.current = true;
    setD((p) => {
      let np = { ...p }; const sug = new Set(np.__genSug || []);
      fillArvore(np, "pat", np.pai, "", genIndex, sug, tipo === "animal");
      fillArvore(np, "mat", np[maeKey], np.regDoadora, genIndex, sug, tipo === "animal");
      if (tipo === "animal") Object.keys(AVO_BIS).forEach((k) => { if (np[k] && np[k].toString().trim()) fillBisDeAvo(np, k, np[k], genIndex, sug); });
      if (sug.size) np.__genSug = [...sug];
      return np;
    });
  }, [genIndex]);
  const f = finance(d);
  const pctSocios = (d.socios || []).filter(Boolean).reduce((s, x) => s + num(x.pct), 0);
  // prenhez/aspiração: genealogia, compra e pagamento ficam recolhidos quando vazios (abrem com um toque)
  const [secAberta, setSecAberta] = useState({});
  const RECOLHE = tipo !== "animal" ? { Genealogia: "preenchida a partir da doadora e do pai", Compra: "só quando for adquirida", Pagamento: "só quando for adquirida" } : {};
  const secTemDados = (sec) => sec.f.some(([k]) => k !== "comissaoPct" && d[k] != null && String(d[k]).trim() !== "");

  const addSocio = () => setD((p) => ({ ...p, socios: [...(p.socios || []), { id: uid(), nome: "", pct: 0 }] }));
  const setSocio = (id, k, v) => setD((p) => ({ ...p, socios: p.socios.map((s) => (s.id === id ? { ...s, [k]: v } : s)) }));
  const delSocio = (id) => setD((p) => ({ ...p, socios: p.socios.filter((s) => s.id !== id) }));
  const addVideo = () => setD((p) => ({ ...p, videos: [...(p.videos || []), { id: uid(), tipo: "Apresentação", url: "", obs: "" }] }));
  const setVideo = (id, k, v) => setD((p) => ({ ...p, videos: p.videos.map((s) => (s.id === id ? { ...s, [k]: v } : s)) }));
  const delVideo = (id) => setD((p) => ({ ...p, videos: p.videos.filter((s) => s.id !== id) }));

  const titulo = { animal: "Animal", prenhez: "Prenhez", aspiracao: "Aspiração" }[tipo];
  const autoSrc = { link: [animalNames, onQuickAnimal, "buscar ou cadastrar animal"], leilao: [leilaoNames, onQuickLeilao, "buscar ou cadastrar leilão"],
    local: [localNames, onQuickLocal, "buscar ou cadastrar local"], vendedor: [vendedorNames, onQuickVendedor, "buscar ou cadastrar vendedor"] };

  const renderField = ([k, label, type, opt]) => {
    if (k === "doadora") {
      return (
        <label className="field" key={k}><span>{label}<em className="new-hint"> · busca em todo o sistema</em></span>
          <AutoField value={d.doadora || ""} suggestions={animalNames} regMap={animalReg} onCreate={onQuickAnimal}
            onChange={(v) => setComGen("doadora", v)}
            placeholder="mãe doadora (busca em Animais, Prenhez, Aspiração, Genealogia)" />
          <DicaClone nome={d.doadora} ativos={ativos} onVincular={onVincularClone && ((id, o) => vincularNoForm(id, o, "doadora"))} /></label>
      );
    }
    if (k === "pai" || (k === "mae" && tipo === "animal") || (AVO_BIS[k] && tipo === "animal")) {
      const dica = (k === "pai" || k === "mae") ? " · puxa avós e bisavós" : " · puxa os bisavós";
      return (
        <label className="field" key={k}><span>{label}<em className="new-hint">{dica}</em>{sugerido(k) && <em className="new-hint gen-sug"> · sugerido</em>}</span>
          <AutoField value={d[k] || ""} suggestions={animalNames} regMap={animalReg} onCreate={onQuickAnimal}
            onChange={(v) => setComGen(k, v)} placeholder="buscar ou cadastrar animal" />
          {(k === "pai" || k === "mae") && <DicaClone nome={d[k]} ativos={ativos} onVincular={onVincularClone && ((id, o) => vincularNoForm(id, o, k))} />}</label>
      );
    }
    if (k === "regDoadora") {
      const auto = d.__regAuto && d.regDoadora;
      return (
        <label className="field" key={k}><span>{label}{auto ? <em className="new-hint"> · preenchido automaticamente</em> : ""}</span>
          <input value={d.regDoadora || ""} onChange={(e) => setD((p) => ({ ...p, regDoadora: e.target.value, __regAuto: false }))} placeholder="registro da mãe (auto se já cadastrada)" /></label>
      );
    }
    if ((tipo === "prenhez" || tipo === "aspiracao") && (k === "dataConfirmacao" || k === "previsaoParto" || k === "dataTE") && prenhezesDaAsp.length) {
      if (k !== "dataConfirmacao") return null;
      return (
        <div className="field wide" key={k}><span>Diagnóstico e previsão de parto <em className="new-hint">· cada prenhez desta aspiração tem as suas datas</em></span>
          <div className="dt-lista">{prenhezesDaAsp.map((p) => { const pv = p.previsaoParto || previsaoEstimada(p); return <div key={p.id}><b>{p.receptora ? `Receptora ${p.receptora}` : p.nome}</b><span>{p.dataConfirmacao ? <>diag. positivo {dataBR(p.dataConfirmacao)} <TagOrigem o={p.dataConfirmacaoOrigem || (p.diagnostico === "positivo" ? "confirmada" : "")} /></> : "sem diagnóstico"}{p.dataParto ? ` · nasceu ${dataBR(p.dataParto)}` : pv ? <> · parto prev. {dataBR(pv)} <TagOrigem o={p.previsaoParto ? origemPrev(p) : "estimada"} /></> : ""}</span></div>; })}</div>
          <small className="dt-hint">Para mudar, abra a prenhez. A aspiração não tem uma previsão única quando gera prenhezes.</small></div>);
    }
    if ((tipo === "prenhez" || tipo === "aspiracao") && k === "dataConfirmacao") {
      const est = diagEstimado(d);
      return (
        <label className="field" key={k}><span>{label} {d.dataConfirmacao && <TagOrigem o={d.dataConfirmacaoOrigem || (d.diagnostico === "positivo" ? "confirmada" : "")} />}</span>
          <input type="date" value={d.dataConfirmacao || ""} onChange={(e) => set(k, e.target.value)} />
          {!d.dataConfirmacao && est && <small className="dt-hint"><TagOrigem o="estimada" /> {dataBR(est)} — pela TE (+{PR.diagDiasAposTE} dias). Informe a data quando o diagnóstico for feito.</small>}
          {d.dataConfirmacaoOrigem === "estimada" && <small className="dt-hint">Calculada a partir da previsão de parto informada (TE + {PR.diagDiasAposTE} dias). Digite a data real quando souber: ela passa a valer.</small>}
        </label>);
    }
    if ((tipo === "prenhez" || tipo === "aspiracao") && k === "dataTE") {
      return (
        <label className="field" key={k}><span>{label} {d.dataTE && <TagOrigem o={d.dataTEOrigem || ""} />}</span>
          <input type="date" value={d.dataTE || ""} onChange={(e) => set(k, e.target.value)} />
          {d.dataTEOrigem === "estimada" && <small className="dt-hint">Calculada {dataAspDe(d) ? `pela data da aspiração (+ ${idadeEmb(d)} dias de embrião)` : d.previsaoParto && !prevEhEstimada(d) ? `pela previsão de parto informada (parto − ${PR.gestacaoDias - idadeEmb(d)} dias)` : `pelo diagnóstico positivo (diagnóstico − ${PR.diagDiasAposTE} dias)`}. Digite a data real da transferência quando souber.</small>}
          {!d.dataTE && <small className="dt-hint">Informe a TE, o diagnóstico positivo ou a previsão de parto — o sistema calcula as outras datas.</small>}
        </label>);
    }
    if (tipo === "aspiracao" && k === "dataAspiracao") {
      return (
        <label className="field" key={k}><span>{label} {d.dataAspiracao && d.dataAspiracaoOrigem === "estimada" && <TagOrigem o="estimada" />}</span>
          <input type="date" value={d.dataAspiracao || ""} onChange={(e) => set(k, e.target.value)} />
          {d.dataAspiracaoOrigem === "estimada" && <small className="dt-hint">Calculada pelas outras datas (a fecundação in vitro é no dia da aspiração). Digite a data real quando souber.</small>}
        </label>);
    }
    if ((tipo === "prenhez" || tipo === "aspiracao") && k === "previsaoParto") {
      const est = previsaoEstimada(d), orig = origemPrev(d);
      return (<React.Fragment key={k}>
        <label className="field"><span>{label} {orig && <TagOrigem o={orig} />}</span>
          <input type="date" value={d.previsaoParto || ""} onChange={(e) => set(k, e.target.value)} />
          {orig === "estimada" && <small className="dt-hint">Calculada a partir {baseEstimativa(d)}. Se o criatório informar outra data, digite-a: ela passa a valer e não é recalculada.</small>}
          {orig === "informada" && est && est !== d.previsaoParto && <small className="dt-hint">Informada — preservada. Pelo cálculo seria {dataBR(est)}. <button type="button" className="rp-infolink" onClick={() => setD((p) => recalcDatas({ ...p, previsaoPartoOrigem: "estimada" }))}>usar a estimativa</button></small>}
          {!d.previsaoParto && !est && <small className="dt-hint">Informe a TE ou o diagnóstico positivo para calcular, ou digite a data recebida do criatório.</small>}
          {d.previsaoParto && !orig && <small className="dt-hint">Registro anterior (origem não identificada).</small>}
          <button type="button" className="rp-infolink dt-par" onClick={() => setVerParams((v) => !v)}>Parâmetros do cálculo: gestação {PR.gestacaoDias} d · embrião D{PR.idadeEmbriaoDias} · diagnóstico TE+{PR.diagDiasAposTE} d</button>
        </label>
        {verParams && <ParamsReproEditor onSalvar={(v) => { onParamsRepro && onParamsRepro(v); setVerParams(false); }} onFechar={() => setVerParams(false)} />}
      </React.Fragment>);
    }
    if (type === "simnao") return (
      <label className="field wide" key={k}><span>{label}</span>
        <div className="segmented"><button type="button" className={`seg ${d[k] ? "on" : ""}`} onClick={() => set(k, true)}>Sim</button>
          <button type="button" className={`seg ${!d[k] ? "on" : ""}`} onClick={() => set(k, false)}>Não</button></div></label>
    );
    const isAuto = autoSrc[type];
    const isNewAnimal = type === "link" && d[k] && !(animalNames || []).some((n) => lc(n) === lc(d[k]));
    return (
      <label className={`field ${type === "textarea" ? "wide" : ""}`} key={k}>
        <span>{label}{isNewAnimal && <em className="new-hint"> · novo, será salvo</em>}{sugerido(k) && <em className="new-hint gen-sug"> · sugerido pela genealogia</em>}</span>
        {type === "textarea" ? <textarea value={d[k] || ""} onChange={(e) => set(k, e.target.value)} rows={2} />
          : type === "select" ? <select value={d[k] || ""} onChange={(e) => set(k, e.target.value)}><option value="">—</option>{opt.map((o) => <option key={o} value={o}>{o}</option>)}</select>
          : isAuto ? <AutoField value={d[k] || ""} onChange={(v) => set(k, v)} suggestions={isAuto[0]} regMap={type === "link" ? animalReg : undefined} onCreate={isAuto[1]} placeholder={isAuto[2]} />
          : <input type={type === "money" || type === "number" ? "number" : type === "date" ? "date" : "text"} step="any"
              value={d[k] ?? ""} onChange={(e) => set(k, e.target.value)} placeholder={type === "money" ? "R$ 0" : type === "pct" ? "ex.: 33,33" : ""} />}
      </label>
    );
  };

  return (
    <div className="modal-bg" onClick={onClose}>
      <div className="modal" onClick={(e) => e.stopPropagation()}>
        <div className="modal-head"><h2>{ehPref ? "Conferir pré-cadastro" : initial && !initial.__fromOrigem ? "Editar" : "Novo cadastro"} — <span className="serif">{titulo}</span></h2><button className="x" onClick={onClose}>✕</button></div>
        <div className="modal-body">
          {initial && initial.__fromOrigem && (tipo === "animal"
            ? <div className="aviso" style={{ margin: "0 0 14px" }}>Nascimento de <b>{initial.origemLabel}</b> — genealogia e sociedade já preenchidas. Complete os dados do animal e confira o sexo.</div>
            : <div className="aviso" style={{ margin: "0 0 14px" }}>Prenhez gerada a partir de <b>{initial.origemLabel}</b> — doadora, pai, genealogia e sociedade já preenchidos.</div>)}
          {onPacote && (tipo === "prenhez" || tipo === "aspiracao") && !doPac && !(initial && (initial.__fromOrigem || initial.origemId || initial.loteOrigemId)) && (
            <div className="pac-modo" role="radiogroup" aria-label="Tipo de compra">
              <span className="pac-modo-t">Tipo de compra</span>
              <div className="segmented">
                <button type="button" role="radio" aria-checked="true" className="seg on">Individual</button>
                <button type="button" role="radio" aria-checked="false" className="seg" onClick={() => onPacote(tipo, d)}>Pacote (várias doadoras)</button>
              </div>
              {initial && <span className="muted small">{ehPref ? "Transforma este pré-cadastro num pacote: a doadora (ou as doadoras escritas juntas, como “A / B / C”) vira a primeira linha e você acrescenta as outras." : "Transforma esta compra num pacote: esta ficha vira a primeira doadora (mantendo o histórico) e você acrescenta as outras. Os valores passam para o pacote, sem duplicar."}</span>}
            </div>
          )}
          {doPac && <div className="aviso aviso-info" style={{ margin: "0 0 14px" }}>Esta doadora faz parte do <b>{pacoteNome || "pacote"}</b>. Compra, parcelas, comissão e sociedade ficam no pacote — aqui você edita só os dados desta doadora.</div>}
          {tipo === "prenhez" && !initial && <div className="aviso aviso-info" style={{ margin: "0 0 14px" }}>Prenhez de aspiração da SM? Use “Gerar prenhez” na ficha da aspiração. Embrião congelado? Use “Usar em transferência” no Banco de Embriões. Este formulário é para prenhez adquirida ou cadastro direto.</div>}
          {SCHEMAS[tipo].filter((sec) => !(doPac && (sec.g === "Compra" || sec.g === "Pagamento"))).filter((sec) => !(tipo === "animal" && origClone && sec.g.startsWith("Bisavós"))).map((sec) => tipo === "animal" && origClone && sec.gen ? (
            <div className="fsec" key={sec.g}><div className="fsec-h">Genealogia <span className="muted small hint">— compartilhada com o original</span></div>
              <GenHerdada o={origClone} ativos={ativos} />
              <div className="grid">{renderField(["obsGen", "Observações sobre a genética", "textarea"])}</div>
            </div>
          ) : RECOLHE[sec.g] && !secAberta[sec.g] && !secTemDados(sec) ? (
            <div className="fsec" key={sec.g}><button type="button" className="fsec-abrir" onClick={() => setSecAberta((x) => ({ ...x, [sec.g]: true }))}>+ {sec.g} <span>· opcional, {RECOLHE[sec.g]}</span></button></div>
          ) : (
            <div className="fsec" key={sec.g}>
              <div className="fsec-h">{sec.g}{sec.gen && <span className="muted small hint">— digite para buscar animais já cadastrados</span>}</div>
              <div className="grid">{sec.f.map(renderField)}{tipo === "animal" && sec.g === "Identificação" && BlocoClone()}</div>
              {sec.pay && (
                <div className="fin-live">
                  <span>Valor pago pela cota <b>{fmt(f.cota)}</b></span>
                  <span>Valor total estimado <b>{fmt(f.totalEstimado)}</b></span>
                  <span>Comissão ({f.com.pct}% · {f.com.base}) <b>{fmt(f.com.total)}</b></span>
                  <span>Valor final c/ custos <b>{fmt(f.finalEstimado)}</b></span>
                  <span>Último vencimento <b>{dataBR(f.ultimoVenc)}</b></span>
                  <span>Parcelas pagas <b>{f.pagas}/{f.nParc}</b></span>
                  <span>Já venceram <b>{f.devidas}</b></span>
                  <span>Já pago <b className="pos">{fmt(f.jaPago)}</b></span>
                  <span>Em aberto <b className="neg">{fmt(f.emAberto)}</b></span>
                  <span>Próxima <b>{dataBR(f.proxima)}</b></span>
                </div>
              )}
            </div>
          ))}

          {/* sociedade simplificada */}
          {!doPac && <div className="fsec">
            <div className="fsec-h">Sociedade <span className="muted small hint">— apenas informativo (não afeta seus valores)</span>{(d.socios || []).length > 0 && pctSocios !== 100 && <span className="warn">⚠ soma {pctSocios}% (deve fechar 100%)</span>}</div>
            {(d.socios || []).map((s) => (
              <div className="socio-row" key={s.id}>
                <div className="socio-auto"><AutoField value={s.nome} onChange={(v) => setSocio(s.id, "nome", v)} suggestions={socioNames} onCreate={onQuickSocio} placeholder="buscar ou cadastrar sócio" /></div>
                <input type="number" step="any" placeholder="%" value={s.pct} onChange={(e) => setSocio(s.id, "pct", e.target.value)} style={{ maxWidth: 80 }} />
                <input placeholder="observações (opcional)" value={s.obs || ""} onChange={(e) => setSocio(s.id, "obs", e.target.value)} style={{ flex: 1, minWidth: 120 }} />
                <button className="btn btn-mini" onClick={() => delSocio(s.id)}>remover</button>
              </div>
            ))}
            <button className="btn btn-ghost" onClick={addSocio}>+ Adicionar sócio</button>
          </div>}

          {/* vídeos */}
          <div className="fsec">
            <div className="fsec-h">Vídeos</div>
            {(d.videos || []).map((v) => (
              <div className="socio-row" key={v.id}>
                <input placeholder="Tipo (pista, apresentação, avaliação…)" value={v.tipo} onChange={(e) => setVideo(v.id, "tipo", e.target.value)} />
                <input placeholder="Link YouTube/Vimeo/Drive" value={v.url} onChange={(e) => setVideo(v.id, "url", e.target.value)} />
                <button className="btn btn-mini" onClick={() => delVideo(v.id)}>remover</button>
              </div>
            ))}
            <button className="btn btn-ghost" onClick={addVideo}>+ Adicionar vídeo</button>
          </div>
        </div>
        <div className="modal-foot"><button className="btn btn-ghost" onClick={onClose}>Cancelar</button>
          {ehPref ? (<>
            <button className="btn btn-ghost" onClick={() => onSave(d)}>Salvar rascunho</button>
            <button className="btn btn-gold" onClick={() => onApprove(d)}>✓ Aprovar e cadastrar</button>
          </>) : (
            <button className="btn btn-gold" onClick={() => onSave(d)}>Salvar ficha</button>
          )}</div>
      </div>
    </div>
  );
}

/* ------------- pacote: cadastro / conferência / edição com várias doadoras ------------- */
const novaLinhaDoadora = () => ({ id: uid(), doadora: "", regDoadora: "", qtd: 1, pai: "", status: "", receptora: "", previsaoParto: "", dataAspiracao: "", obs: "" });
// modo: "novo" (vai para a fila de aprovação) · "pref" (conferir na fila) · "editar" (pacote já aprovado)
function PacoteForm({ initial, modo, animalNames, animalReg, leilaoNames, vendedorNames, socioNames, onQuickLeilao, onQuickVendedor, onQuickSocio, onEnviar, onApprove, onSalvar, onIndividual, onClose }) {
  const [d, setD] = useState(() => {
    const base = initial || {};
    const linhas = base.doadoras && base.doadoras.length ? base.doadoras : [novaLinhaDoadora(), novaLinhaDoadora()];
    return { tipo: "pacote", subtipo: "aspiracao", comissaoPct: 8, socios: [], historico: [], ...base, id: base.id || uid(), doadoras: linhas.map((x) => ({ ...novaLinhaDoadora(), ...x })) };
  });
  const [erro, setErro] = useState("");
  useEffect(() => {
    const h = (e) => { if (e.key === "Escape") onClose(); };
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  }, [onClose]);
  const set = (k, v) => setD((p) => ({ ...p, [k]: v, ...(k === "dataCompra" ? { primeiroVenc: primeiroVencDaCompra(v) } : {}) }));
  const setLinha = (id, k, v) => setD((p) => ({ ...p, doadoras: p.doadoras.map((x) => {
    if (x.id !== id) return x;
    const n = { ...x, [k]: v };
    if (k === "doadora") { const reg = (animalReg || {})[lc(v)]; if (reg && (!x.regDoadora || x.__regAuto)) { n.regDoadora = reg; n.__regAuto = true; } }
    if (k === "regDoadora") n.__regAuto = false;
    if (k === "previsaoParto") n.previsaoPartoOrigem = v ? "informada" : "";
    return n;
  }) }));
  const addLinha = () => setD((p) => ({ ...p, doadoras: [...p.doadoras, novaLinhaDoadora()] }));
  const delLinha = (id) => setD((p) => ({ ...p, doadoras: p.doadoras.filter((x) => x.id !== id) }));
  const addSocio = () => setD((p) => ({ ...p, socios: [...(p.socios || []), { id: uid(), nome: "", pct: "" }] }));
  const setSocio = (id, k, v) => setD((p) => ({ ...p, socios: (p.socios || []).map((s) => (s.id === id ? { ...s, [k]: v } : s)) }));
  const delSocio = (id) => setD((p) => ({ ...p, socios: (p.socios || []).filter((s) => s.id !== id) }));
  const f = finance(d);
  const pren = d.subtipo === "prenhez";
  const soc = (d.socios || []).filter((s) => s && (s.nome || "").trim());
  const pctTot = num(d.porcentagemComprada) + soc.reduce((s, x) => s + num(x.pct), 0);
  const limpo = () => ({ ...d, socios: soc.map((s) => ({ ...s, nome: s.nome.replace(/\s+/g, " ").trim() })),
    doadoras: d.doadoras.filter((x) => (x.doadora || "").trim()).map((x) => ({ ...x, doadora: x.doadora.replace(/\s+/g, " ").trim(), regDoadora: (x.regDoadora || "").trim(), pai: (x.pai || "").replace(/\s+/g, " ").trim() })) });
  const agir = (fn) => {
    const x = limpo();
    if (!x.doadoras.length) { setErro("Informe o nome de pelo menos uma mãe doadora."); return; }
    setErro(""); fn(x);
  };
  const editando = modo === "editar" || modo === "converter";   // pacote já cadastrado (ou cadastro existente virando pacote): grava direto
  const campo = (k, label, type, extra) => (
    <label className={`field ${type === "textarea" ? "wide" : ""}`} key={k}><span>{label}</span>
      {type === "textarea" ? <textarea rows={2} value={d[k] || ""} onChange={(e) => set(k, e.target.value)} />
        : <input type={type === "money" || type === "number" || type === "pct" ? "number" : type === "date" ? "date" : "text"} step="any" value={d[k] ?? ""} onChange={(e) => set(k, e.target.value)} placeholder={type === "money" ? "R$ 0" : type === "pct" ? "ex.: 33,33" : extra || ""} />}
    </label>
  );
  const titulo = modo === "pref" ? "Conferir pacote" : modo === "editar" ? "Editar pacote" : modo === "converter" ? "Transformar em pacote" : "Novo cadastro";
  return (
    <div className="modal-bg" onClick={onClose}>
      <div className="modal pac-form" onClick={(e) => e.stopPropagation()}>
        <div className="modal-head"><h2>{titulo} — <span className="serif">{TIPO_PAC_TXT[d.subtipo]}</span></h2><button className="x" onClick={onClose} aria-label="Fechar">✕</button></div>
        <div className="modal-body">
          {modo === "novo" && (
            <div className="pac-modo" role="radiogroup" aria-label="Tipo de compra">
              <span className="pac-modo-t">Tipo de compra</span>
              <div className="segmented">
                <button type="button" role="radio" aria-checked="false" className="seg" onClick={() => onIndividual && onIndividual(d.subtipo)}>Individual</button>
                <button type="button" role="radio" aria-checked="true" className="seg on">Pacote (várias doadoras)</button>
              </div>
            </div>
          )}
          {!editando && (
            <div className="pac-modo" role="radiogroup" aria-label="O pacote é de">
              <span className="pac-modo-t">O pacote é de</span>
              <div className="segmented">
                {[["aspiracao", "Aspirações"], ["prenhez", "Prenhezes"]].map(([k, l]) => <button type="button" key={k} role="radio" aria-checked={d.subtipo === k} className={`seg ${d.subtipo === k ? "on" : ""}`} onClick={() => set("subtipo", k)}>{l}</button>)}
              </div>
            </div>
          )}
          <div className="aviso aviso-info" style={{ margin: "0 0 14px" }}>
            {modo === "novo" ? "O pacote vai para a fila de aprovação (Importar). Ao aprovar, ele aparece como um único card, e cada doadora ganha a própria ficha para acompanhamento."
              : modo === "converter" ? "A ficha atual vira a primeira doadora do pacote (com o histórico e os vínculos dela). A compra, as parcelas e a comissão passam para o pacote — os totais não mudam. Acrescente as outras mães doadoras abaixo."
              : "Compra, parcelas e comissão são do pacote e entram uma única vez nos totais. Cada doadora tem acompanhamento próprio."}
          </div>

          <div className="fsec"><div className="fsec-h">Dados do pacote</div>
            <div className="grid">
              <label className="field"><span>Nome do leilão</span><AutoField value={d.leilao || ""} onChange={(v) => set("leilao", v)} suggestions={leilaoNames} onCreate={onQuickLeilao} placeholder="buscar ou cadastrar leilão" /></label>
              {campo("dataCompra", "Data da compra", "date")}
              {campo("lote", "Lote(s)", "text", "ex.: 21A, 21B, 21C")}
              <label className="field"><span>Vendedor</span><AutoField value={d.vendedor || ""} onChange={(v) => set("vendedor", v)} suggestions={vendedorNames} onCreate={onQuickVendedor} placeholder="buscar ou cadastrar vendedor" /></label>
              {campo("obsCompra", "Observações da compra", "textarea")}
              {campo("obs", "Observações do pacote", "textarea")}
            </div>
          </div>

          <div className="fsec"><div className="fsec-h">Valor da compra e parcelamento <span className="muted small hint">— valores da parte da SM</span></div>
            <div className="grid">
              {campo("porcentagemComprada", "Participação da SM (%)", "pct")}
              {campo("entradaValor", "Entrada / 1ª parcela (opcional, se diferente)", "money")}
              {campo("valorParcela", "Valor da parcela", "money")}
              {campo("parcelas", "Quantidade de parcelas", "number")}
              {campo("primeiroVenc", "Primeiro vencimento", "date")}
              {campo("comissaoPct", "Percentual da comissão (%)", "pct")}
              {campo("frete", "Frete", "money")}
              {campo("outros", "Outros custos", "money")}
            </div>
            <div className="fin-live">
              <span>Valor da compra (SM) <b>{fmt(f.cota)}</b></span>
              <span>Comissão ({f.com.pct}%) <b>{fmt(f.com.total)}</b></span>
              <span>Valor final c/ custos <b>{fmt(f.cota + f.custos)}</b></span>
              <span>Último vencimento <b>{dataBR(f.ultimoVenc)}</b></span>
            </div>
          </div>

          <div className="fsec">
            <div className="fsec-h">Sociedade <span className="muted small hint">— outros sócios do pacote</span>{soc.length > 0 && Math.abs(pctTot - 100) > 0.5 && <span className="warn">⚠ SM + sócios = {Math.round(pctTot * 100) / 100}% (deve fechar 100%)</span>}</div>
            {(d.socios || []).map((s) => (
              <div className="socio-row" key={s.id}>
                <div className="socio-auto"><AutoField value={s.nome} onChange={(v) => setSocio(s.id, "nome", v)} suggestions={socioNames} onCreate={onQuickSocio} placeholder="buscar ou cadastrar sócio" /></div>
                <input type="number" step="any" placeholder="%" value={s.pct} onChange={(e) => setSocio(s.id, "pct", e.target.value)} style={{ maxWidth: 80 }} aria-label="Porcentagem do sócio" />
                <button type="button" className="btn btn-mini" onClick={() => delSocio(s.id)}>remover</button>
              </div>
            ))}
            <button type="button" className="btn btn-ghost" onClick={addSocio}>+ Adicionar sócio</button>
          </div>

          <div className="fsec">
            <div className="fsec-h">Doadoras <span className="muted small hint">— {d.doadoras.filter((x) => (x.doadora || "").trim()).length} informada(s); cada uma terá ficha própria</span></div>
            {d.doadoras.map((x, i) => (
              <div className="pac-linha" key={x.id}>
                <div className="pac-linha-h"><b>Doadora {i + 1}</b>{x.__existe ? <span className="muted small">cadastrada · para tirar do pacote, use “Excluir doadora” no card do pacote</span> : <button type="button" className="btn btn-mini" onClick={() => delLinha(x.id)}>remover</button>}</div>
                <div className="grid">
                  <label className="field"><span>Mãe doadora</span><AutoField value={x.doadora} onChange={(v) => setLinha(x.id, "doadora", v)} suggestions={animalNames} regMap={animalReg} placeholder="nome da doadora" /></label>
                  <label className="field"><span>Registro{x.__regAuto ? <em className="new-hint"> · preenchido automaticamente</em> : ""}</span><input value={x.regDoadora || ""} onChange={(e) => setLinha(x.id, "regDoadora", e.target.value)} placeholder="RGD / série e número" /></label>
                  <label className="field"><span>{pren ? "Quantidade de prenhezes" : "Quantidade de aspirações"}</span><input type="number" min="0" step="1" value={x.qtd ?? ""} onChange={(e) => setLinha(x.id, "qtd", e.target.value)} /></label>
                  <label className="field"><span>{pren ? "Touro" : "Pai (se houver)"}</span><AutoField value={x.pai || ""} onChange={(v) => setLinha(x.id, "pai", v)} suggestions={animalNames} regMap={animalReg} placeholder="buscar animal" /></label>
                  <label className="field"><span>Situação manual (opcional)</span><select value={x.status || ""} onChange={(e) => setLinha(x.id, "status", e.target.value)}><option value="">—</option>{(pren ? STATUS_PRENHEZ : STATUS_ASP).map((o) => <option key={o} value={o}>{o}</option>)}</select></label>
                  {pren ? <>
                    <label className="field"><span>Receptora</span><input value={x.receptora || ""} onChange={(e) => setLinha(x.id, "receptora", e.target.value)} /></label>
                    <label className="field"><span>Previsão de parto</span><input type="date" value={x.previsaoParto || ""} onChange={(e) => setLinha(x.id, "previsaoParto", e.target.value)} /></label>
                  </> : <label className="field"><span>Data da aspiração</span><input type="date" value={x.dataAspiracao || ""} onChange={(e) => setLinha(x.id, "dataAspiracao", e.target.value)} /></label>}
                  <label className="field wide"><span>Observações</span><input value={x.obs || ""} onChange={(e) => setLinha(x.id, "obs", e.target.value)} /></label>
                </div>
              </div>
            ))}
            <button type="button" className="btn btn-ghost" onClick={addLinha}>+ Adicionar doadora</button>
          </div>
        </div>
        <div className="modal-foot">{erro && <span className="pac-erro" role="alert">{erro}</span>}<button type="button" className="btn btn-ghost" onClick={onClose}>Cancelar</button>
          {modo === "pref" ? (<>
            <button type="button" className="btn btn-ghost" onClick={() => agir(onEnviar)}>Salvar rascunho</button>
            <button type="button" className="btn btn-gold" onClick={() => agir(onApprove)}>✓ Aprovar e cadastrar</button>
          </>) : editando ? <button type="button" className="btn btn-gold" onClick={() => agir(onSalvar)}>Salvar pacote</button>
            : <button type="button" className="btn btn-gold" onClick={() => agir(onEnviar)}>Enviar para aprovação</button>}
        </div>
      </div>
    </div>
  );
}

/* doadoras dentro da ficha do pacote: cada uma com situação e ações próprias */
function SecaoPacote({ p, ativos, embrioes, onAbrir, onRepro, onAtualizar, onEditar, onExcluirDoadora }) {
  const filhos = doPacote(ativos, p.id);
  const [realiz, setRealiz] = useState(null);   // { id, data } — aspiração sendo marcada como realizada
  const pren = p.subtipo === "prenhez";
  const sit = (x) => { if (x.tipo === "prenhez") return statusPrenhez(x); const D = dadosAsp(x, ativos, embrioes); return { txt: D.st[0], tone: D.st[1] }; };
  const marcar = (x) => {
    if (!realiz || !realiz.data) return;
    onAtualizar({ ...x, dataAspiracao: realiz.data, historico: [...(x.historico || []), { id: uid(), data: realiz.data, tipo: "Aspiração realizada", desc: "Marcada como realizada no card do pacote", responsavel: "" }] });
    setRealiz(null);
  };
  return (
    <div className="fsec" id="fx-pac"><div className="fsec-h">Doadoras do pacote <span className="muted small">— {filhos.length} · acompanhamento individual</span></div>
      <div className="pac-lista">
        {filhos.map((x) => {
          const s = sit(x);
          const nasc = (ativos || []).filter((an) => an && an.tipo === "animal" && an.origemId === x.id);
          return (
            <div className="pac-item" key={x.id}>
              <div className="pac-item-h">
                <div><b>{x.doadora || "Doadora não informada"}</b>{x.pai ? <span className="muted"> × {x.pai}</span> : null}
                  <div className="muted small">{[x.regDoadora && `RG ${x.regDoadora}`, `${qtdTotal(x)} ${pren ? (qtdTotal(x) > 1 ? "prenhezes" : "prenhez") : (qtdTotal(x) > 1 ? "aspirações" : "aspiração")}`, x.receptora && `receptora ${x.receptora}`,
                    (x.dataAspiracao || x.dataAsp) && `aspirada em ${dataBR(x.dataAspiracao || x.dataAsp)}`, x.previsaoParto && !x.dataParto && `parto previsto ${dataBR(x.previsaoParto)}`].filter(Boolean).join(" · ")}</div>
                </div>
                <Badge tone={s.tone}>{s.txt}</Badge>
              </div>
              {x.tipo === "aspiracao" && (() => { const Dx = dadosAsp(x, ativos, embrioes); return Dx.lotes.length > 0 ? <div className="pac-nasc">Banco de Embriões: {Dx.congelados} enviado(s) · {Dx.saldoBanco} em estoque</div> : null; })()}
              {nasc.length > 0 && <div className="pac-nasc">Nascimento vinculado: {nasc.map((an) => <button type="button" key={an.id} className="rp-infolink" onClick={() => onAbrir(an)}>{an.nome || "animal"} ↗</button>)}</div>}
              <div className="pac-acts">
                <button type="button" className="btn btn-mini" onClick={() => onAbrir(x)}>Abrir ficha</button>
                {onExcluirDoadora && <button type="button" className="btn btn-mini" onClick={() => onExcluirDoadora(x)}>Excluir doadora</button>}
                {x.tipo === "aspiracao" && !(x.dataAspiracao || x.dataAsp) && (realiz && realiz.id === x.id
                  ? <span className="pac-inline"><input type="date" value={realiz.data} onChange={(e) => setRealiz({ id: x.id, data: e.target.value })} aria-label="Data da aspiração" />
                      <button type="button" className="btn btn-mini btn-gold" disabled={!realiz.data} onClick={() => marcar(x)}>Confirmar</button>
                      <button type="button" className="btn btn-mini" onClick={() => setRealiz(null)}>Cancelar</button></span>
                  : <button type="button" className="btn btn-mini" onClick={() => setRealiz({ id: x.id, data: today() })}>Marcar como realizada</button>)}
                {x.tipo === "aspiracao" && <button type="button" className="btn btn-mini" onClick={() => onRepro("transf", x)}>Gerar prenhez</button>}
                {x.tipo === "aspiracao" && <button type="button" className="btn btn-mini" onClick={() => onRepro("banco", x)}>Enviar ao Banco de Embriões</button>}
                {x.tipo === "prenhez" && qtdRest(x) > 0 && !faseReprod(x).cancel && <>
                  <button type="button" className="btn btn-mini btn-gold" onClick={() => onRepro("nascVinc", x)}>Vincular a nascimento existente</button>
                  <button type="button" className="btn btn-mini" onClick={() => onRepro("nasc", x)}>Registrar nascimento</button>
                </>}
              </div>
            </div>
          );
        })}
        {filhos.length === 0 && <p className="muted small">Nenhuma doadora neste pacote.</p>}
      </div>
      <button type="button" className="btn btn-ghost" onClick={onEditar}>+ Adicionar ou editar doadoras</button>
    </div>
  );
}

/* comissão: prevista (parte da SM) × pagamentos registrados (valor e data de cada um) */
function ComissaoSecao({ a, onUpdate, onConfirm }) {
  const f = finance(a);
  const pctSM = num(a.porcentagemComprada);
  const pags = comissaoPagamentosDe(a).slice().sort((x, y) => (x.data || "").localeCompare(y.data || ""));
  const [nv, setNv] = useState(null);   // { data, valor, modo: "sm" | "total", obs }
  const valorSM = nv ? Math.round((nv.modo === "total" ? (num(nv.valor) * pctSM) / 100 : num(nv.valor)) * 100) / 100 : 0;
  const salvar = () => {
    if (!nv || !nv.data || !(valorSM > 0)) return;
    const pag = { id: uid(), data: nv.data, valor: valorSM, obs: (nv.obs || "").trim(), ...(nv.modo === "total" ? { valorTotalInformado: num(nv.valor), pctSM } : {}) };
    onUpdate({ ...a, comissaoPagamentos: [...(a.comissaoPagamentos || []), pag],
      historico: [...(a.historico || []), { id: uid(), data: nv.data, tipo: "Comissão paga", desc: `${fmt(valorSM)} (parte da SM)${nv.modo === "total" ? ` — ${pctTxt(pctSM)} de ${fmt(num(nv.valor))} pagos pela sociedade` : ""}`, responsavel: "" }] });
    setNv(null);
  };
  const remover = (p) => {
    const exec = () => onUpdate({ ...a, comissaoPagamentos: (a.comissaoPagamentos || []).filter((x) => x && x.id !== p.id),
      historico: [...(a.historico || []), { id: uid(), data: today(), tipo: "Comissão", desc: `Pagamento de ${fmt(p.valor)} (${dataBR(p.data)}) removido`, responsavel: "" }] });
    if (!onConfirm) return exec();
    onConfirm({ titulo: "Remover este pagamento de comissão?", mensagem: `O pagamento de ${fmt(p.valor)} em ${dataBR(p.data)} deixa de contar em Comissões pagas.`, usos: [], botoes: [{ label: "Remover", tone: "danger", onClick: () => { exec(); onConfirm(null); } }] });
  };
  const situacao = f.com.total <= 0 ? "" : f.comPaga <= 0 ? "não paga" : f.comPaga + 0.005 < f.com.total ? "paga parcialmente" : "quitada";
  const auto = comissaoNaCompra(a) && f.com.total > 0;   // paga na hora da compra (regra padrão)
  const marcarNaCompra = (v) => onUpdate({ ...a, comissaoNaCompra: v,
    historico: [...(a.historico || []), { id: uid(), data: today(), tipo: "Comissão", desc: v ? "Comissão marcada como paga na compra" : "Comissão marcada como ainda não paga (lançar os pagamentos)", responsavel: "" }] });
  return (
    <div className="fsec" id="fx-com"><div className="fsec-h">Comissão <span className="muted small">— parte da SM{situacao ? ` · ${situacao}` : ""}</span></div>
      <div className="fin-cards">
        <KPI label="Comissão prevista (SM)" value={fmt(f.com.total)} sub={`${f.com.pct}% sobre ${fmt(f.cota)}`} />
        <KPI label="Comissão paga" value={fmt(f.comPaga)} tone="pos" sub={auto ? `na compra${a.dataCompra ? ` · ${dataBR(a.dataCompra)}` : ""}` : `${pags.length} pagamento(s)`} />
        <KPI label="Saldo da comissão" value={fmt(f.comSaldo)} tone={f.comSaldo > 0.004 ? "neg" : ""} />
      </div>
      {auto && <p className="muted small com-auto">Paga na hora da compra{a.dataCompra ? `, em ${dataBR(a.dataCompra)}` : ""}: {fmt(f.com.total)}. Se foi diferente, lance os pagamentos abaixo (eles substituem este valor) ou <button type="button" className="rp-infolink" onClick={() => marcarNaCompra(false)}>marque como ainda não paga</button>.</p>}
      {!auto && !pags.length && f.com.total > 0 && a.comissaoNaCompra === false && <p className="muted small com-auto">Marcada como ainda não paga. <button type="button" className="rp-infolink" onClick={() => marcarNaCompra(true)}>Foi paga na compra</button></p>}
      {pags.length > 0 && (
        <div className="tbl-wrap"><table className="tbl">
          <thead><tr><th>Data</th><th>Valor pago (SM)</th><th>Como foi informado</th><th>Observações</th><th></th></tr></thead>
          <tbody>{pags.map((p) => (
            <tr key={p.id}><td>{dataBR(p.data)}</td><td>{fmt(p.valor)}</td>
              <td className="muted small">{p.valorTotalInformado ? `${pctTxt(p.pctSM)} de ${fmt(p.valorTotalInformado)} (total da sociedade)` : "parte da SM"}</td>
              <td className="muted small">{p.obs || "—"}</td>
              <td><button type="button" className="btn btn-mini" onClick={() => remover(p)}>remover</button></td></tr>
          ))}</tbody>
        </table></div>
      )}
      {nv ? (
        <div className="com-novo">
          <div className="grid">
            <label className="field"><span>Data do pagamento</span><input type="date" value={nv.data} onChange={(e) => setNv({ ...nv, data: e.target.value })} /></label>
            <label className="field"><span>O valor informado é</span><select value={nv.modo} onChange={(e) => setNv({ ...nv, modo: e.target.value })}>
              <option value="sm">a parte da SM</option>
              <option value="total" disabled={!(pctSM > 0)}>o total pago pela sociedade{pctSM > 0 ? ` (SM ${pctTxt(pctSM)})` : " (informe a % da SM)"}</option></select></label>
            <label className="field"><span>Valor pago</span><input type="number" step="any" min="0" value={nv.valor} onChange={(e) => setNv({ ...nv, valor: e.target.value })} placeholder="R$ 0" /></label>
            <label className="field"><span>Observações</span><input value={nv.obs} onChange={(e) => setNv({ ...nv, obs: e.target.value })} placeholder="opcional" /></label>
          </div>
          <div className="com-novo-acts">
            <span className="muted small">Entra em Comissões pagas: <b>{fmt(valorSM)}</b>{nv.modo === "total" && pctSM > 0 ? ` (${pctTxt(pctSM)} de ${fmt(num(nv.valor))})` : ""}</span>
            <button type="button" className="btn btn-ghost" onClick={() => setNv(null)}>Cancelar</button>
            <button type="button" className="btn btn-gold" disabled={!nv.data || !(valorSM > 0)} onClick={salvar}>Registrar pagamento</button>
          </div>
        </div>
      ) : <button type="button" className="btn btn-ghost" onClick={() => setNv({ data: today(), valor: "", modo: "sm", obs: "" })}>+ Registrar pagamento de comissão</button>}
    </div>
  );
}

/* --------- editor reutilizável de linhas de sócios (nome/%/obs) -------- */
function LinhasSocios({ linhas, setLinhas, socioNames, onQuickSocio }) {
  const set = (id, k, v) => setLinhas(linhas.map((l) => (l.id === id ? { ...l, [k]: v } : l)));
  const add = () => setLinhas([...linhas, { id: uid(), nome: "", pct: "", obs: "" }]);
  const del = (id) => setLinhas(linhas.filter((l) => l.id !== id));
  const soma = linhas.reduce((s, l) => s + num(l.pct), 0);
  return (
    <div>
      {linhas.map((l) => (
        <div className="socio-row" key={l.id}>
          <div className="socio-auto"><AutoField value={l.nome} onChange={(v) => set(l.id, "nome", v)} suggestions={socioNames} onCreate={onQuickSocio} placeholder="nome do sócio" /></div>
          <input type="number" step="any" placeholder="%" value={l.pct} onChange={(e) => set(l.id, "pct", e.target.value)} style={{ maxWidth: 90 }} />
          <input placeholder="observações (opcional)" value={l.obs || ""} onChange={(e) => set(l.id, "obs", e.target.value)} style={{ flex: 1, minWidth: 120 }} />
          <button className="btn btn-mini" onClick={() => del(l.id)}>remover</button>
        </div>
      ))}
      <div className="rep-tools" style={{ marginBottom: 4 }}>
        <button className="btn btn-ghost" onClick={add}>+ Adicionar sócio</button>
        {linhas.length > 0 && <span className="muted small" style={{ alignSelf: "center" }}>soma: <b style={{ color: soma === 100 ? "var(--pos)" : "var(--muted)" }}>{soma}%</b></span>}
      </div>
    </div>
  );
}

/* ---------------- área "Sociedade atual" (editável) + histórico -------- */
function SociedadeAtual({ socios, hist, socioNames, onQuickSocio, onSave, canDelete }) {
  const [editando, setEditando] = useState(false);
  const [linhas, setLinhas] = useState([]);
  const [verHist, setVerHist] = useState(false);
  const abrir = () => { setLinhas((socios || []).map((s) => ({ id: s.id || uid(), nome: s.nome || "", pct: s.pct ?? "", obs: s.obs || "" }))); setEditando(true); };
  const salvar = () => { onSave(linhas); setEditando(false); };

  return (
    <div className="fsec">
      <div className="fsec-h">Sociedade atual <span className="muted small hint">— informativo (composição societária do animal)</span></div>

      {!editando ? (
        <>
          {(socios || []).length > 0 ? (
            <table className="tbl">
              <thead><tr><th>Sócio</th><th>Porcentagem</th><th>Observações</th></tr></thead>
              <tbody>{socios.map((s, i) => (<tr key={s.id || i}><td>{s.nome}</td><td>{num(s.pct)}%</td><td className="muted">{s.obs || "—"}</td></tr>))}</tbody>
              <tfoot><tr><td><b>Total</b></td><td colSpan={2}><b>{socios.reduce((x, s) => x + num(s.pct), 0)}%</b></td></tr></tfoot>
            </table>
          ) : <p className="muted small">Nenhuma sociedade registrada ainda.</p>}
          <div className="rep-tools" style={{ marginTop: 12 }}>
            <button className="btn btn-ghost" onClick={abrir}>{(socios || []).length ? "Editar sociedade atual" : "Registrar sociedade atual"}</button>
            {(hist || []).length > 0 && <button className="btn btn-ghost" onClick={() => setVerHist((v) => !v)}>{verHist ? "Ocultar histórico" : `Histórico de sociedade (${hist.length})`}</button>}
          </div>
        </>
      ) : (
        <div className="venda-form">
          <LinhasSocios linhas={linhas} setLinhas={setLinhas} socioNames={socioNames} onQuickSocio={onQuickSocio} />
          <div className="rep-tools">
            <button className="btn btn-gold" onClick={salvar}>Salvar sociedade</button>
            <button className="btn btn-ghost" onClick={() => setEditando(false)}>Cancelar</button>
          </div>
          <p className="muted small">Edição informativa: não gera boletos nem cobranças. A composição anterior permanece no histórico.</p>
        </div>
      )}

      {verHist && (hist || []).length > 0 && (
        <div className="timeline" style={{ marginTop: 14 }}>
          {hist.slice().reverse().map((h) => (
            <div className="tl-item" key={h.id}><div className="tl-dot" /><div className="tl-body">
              <div className="tl-top"><Badge tone="gold">Alteração de sociedade</Badge><span className="tl-date">{dataBR(h.data)}</span></div>
              {h.vendaDesc && <div className="small">Venda: {h.vendaDesc}</div>}
              <div className="soc-hist">
                <div><div className="muted small">Antes</div>{(h.antes || []).length ? (h.antes || []).map((s, i) => <div key={i} className="small">{s.nome} — {num(s.pct)}%</div>) : <div className="small muted">—</div>}</div>
                <div><div className="muted small">Depois</div>{(h.depois || []).length ? (h.depois || []).map((s, i) => <div key={i} className="small">{s.nome} — {num(s.pct)}%</div>) : <div className="small muted">—</div>}</div>
              </div>
              {h.obs && <div className="muted small">Obs.: {h.obs}</div>}
            </div></div>
          ))}
        </div>
      )}
    </div>
  );
}

/* ------------------------------ seção Vendas --------------------------- */
function VendasSecao({ a, vendas, partAtual, socAtual, socioNames, onQuickSocio, onAdd, onDel, canDelete }) {
  const vazio = { tipo: TIPOS_VENDA[0], comprador: "", data: today(), valor: "", valorParcela: "", parcelas: "", dataInicial: primeiroVencDaCompra(today()), vencManual: false, obs: "" };
  const [f, setF] = useState(vazio);
  const [aberto, setAberto] = useState(false);
  const [linhas, setLinhas] = useState([]);
  // 1º vencimento = dia 15 do mês seguinte à data da venda; recalcula ao mudar a data,
  // a menos que o usuário já tenha editado o vencimento manualmente.
  const set = (k, v) => setF((p) => ({ ...p, [k]: v, ...(k === "data" && !p.vencManual ? { dataInicial: primeiroVencDaCompra(v) } : {}), ...(k === "dataInicial" ? { vencManual: true } : {}) }));
  const ehPart = f.tipo === "Venda de participação";

  // nomes para autocomplete: vendedores = sócios da sociedade atual + banco global; compradores = banco global
  const nomesSociedade = (socAtual || []).map((s) => s.nome).filter(Boolean);
  const nomesVendedor = [...new Set([...nomesSociedade, ...(socioNames || [])])];
  const nomesComprador = [...new Set(socioNames || [])];

  const setLinha = (id, k, v) => setLinhas(linhas.map((l) => (l.id === id ? { ...l, [k]: v } : l)));
  const addLinha = () => setLinhas([...linhas, { id: uid(), vendedor: "", pct: "", comprador: "" }]);
  const delLinha = (id) => setLinhas(linhas.filter((l) => l.id !== id));

  const previa = ehPart ? aplicarVendaSociedade(socAtual, linhas) : [];
  const erroLinhas = ehPart ? validarVendaLinhas(socAtual, linhas) : "";
  const somaPrevia = previa.reduce((s, x) => s + num(x.pct), 0);

  const abrirForm = () => {
    setF(vazio);
    setLinhas([{ id: uid(), vendedor: nomesSociedade[0] || "", pct: "", comprador: "" }]);
    setAberto(true);
  };
  const salvar = () => {
    if (!num(f.valor) && !num(f.valorParcela)) return;
    if (ehPart && erroLinhas) return;
    const linhasLimpa = ehPart ? linhas.filter((l) => l.vendedor && l.comprador && num(l.pct) > 0)
      .map((l) => ({ vendedor: l.vendedor.trim(), pct: num(l.pct), comprador: l.comprador.trim() })) : [];
    const totalPct = linhasLimpa.reduce((s, l) => s + l.pct, 0);
    const v = {
      id: uid(), tipo: f.tipo, data: f.data,
      comprador: ehPart ? [...new Set(linhasLimpa.map((l) => l.comprador))].join(", ") : (f.comprador || "").trim(),
      valor: num(f.valor) || num(f.valorParcela) * num(f.parcelas),
      pctVendida: ehPart ? totalPct : 0,
      linhas: linhasLimpa,
      valorParcela: num(f.valorParcela), parcelas: Math.max(0, Math.round(num(f.parcelas))),
      dataInicial: f.dataInicial, obs: (f.obs || "").trim(),
    };
    onAdd(v);
    setF(vazio); setLinhas([]); setAberto(false);
  };

  return (
    <div className="fsec">
      <div className="fsec-h">Vendas
        <span className="muted small hint">— participação atual: <b style={{ color: partAtual <= 0 ? "var(--neg)" : "var(--ink)" }}>{partAtual}%</b>{partAtual <= 0 && num(a.porcentagemComprada) > 0 ? " (100% vendido)" : ""}</span>
      </div>

      {vendas.length > 0 && (
        <div className="tbl-wrap"><table className="tbl">
          <thead><tr><th>Data</th><th>Tipo</th><th>Comprador</th><th>%</th><th>Valor</th><th>Parcelas</th><th></th></tr></thead>
          <tbody>{vendas.slice().sort((x, y) => (y.data || "").localeCompare(x.data || "")).map((v) => {
            const pv = parcelasVenda(v);
            return (
              <tr key={v.id}>
                <td>{dataBR(v.data)}</td><td>{v.tipo}</td><td>{v.comprador || "—"}</td>
                <td>{v.pctVendida ? v.pctVendida + "%" : "—"}</td>
                <td className="pos">{fmt(v.valor)}</td>
                <td>{pv.length ? `${pv.length}× ${fmt(v.valorParcela)}` : "à vista"}{pv.length ? ` (1º ${dataBR(v.dataInicial)})` : ""}</td>
                <td>{canDelete && <button className="btn btn-mini" onClick={() => onDel(v.id)}>excluir</button>}</td>
              </tr>
            );
          })}</tbody>
          <tfoot><tr><td colSpan={4}><b>Total vendido</b></td><td className="pos"><b>{fmt(vendas.reduce((s, v) => s + num(v.valor), 0))}</b></td><td colSpan={2}></td></tr></tfoot>
        </table></div>
      )}
      {vendas.length === 0 && <p className="muted small">Nenhuma venda registrada.</p>}

      {!aberto ? (
        <button className="btn btn-ghost" style={{ marginTop: 12 }} onClick={abrirForm}>+ Registrar venda</button>
      ) : (
        <div className="venda-form">
          <div className="grid">
            <label className="field"><span>Tipo de venda</span>
              <select value={f.tipo} onChange={(e) => set("tipo", e.target.value)}>{TIPOS_VENDA.map((t) => <option key={t}>{t}</option>)}</select></label>
            {!ehPart && <label className="field"><span>Comprador</span><input value={f.comprador} onChange={(e) => set("comprador", e.target.value)} /></label>}
            <label className="field"><span>Data da venda</span><input type="date" value={f.data} onChange={(e) => set("data", e.target.value)} /></label>
            <label className="field"><span>Valor total da venda</span><input type="number" step="any" placeholder="R$ 0" value={f.valor} onChange={(e) => set("valor", e.target.value)} /></label>
            <label className="field"><span>Valor da parcela (se parcelado)</span><input type="number" step="any" placeholder="R$ 0" value={f.valorParcela} onChange={(e) => set("valorParcela", e.target.value)} /></label>
            <label className="field"><span>Qtd. de parcelas</span><input type="number" step="any" placeholder="0" value={f.parcelas} onChange={(e) => set("parcelas", e.target.value)} /></label>
            <label className="field"><span>1º vencimento</span><input type="date" value={f.dataInicial} onChange={(e) => set("dataInicial", e.target.value)} /></label>
            <label className="field wide"><span>Observações</span><textarea rows={2} value={f.obs} onChange={(e) => set("obs", e.target.value)} /></label>
          </div>

          {ehPart && (
            <div style={{ marginTop: 8 }}>
              <div className="fsec-h" style={{ fontSize: 14 }}>Participação vendida por sócio <span className="muted small hint">— quem vende, quanto, e para quem</span></div>
              {linhas.map((l) => (
                <div className="socio-row venda-linha" key={l.id}>
                  <div className="socio-auto"><AutoField value={l.vendedor} onChange={(v) => setLinha(l.id, "vendedor", v)} suggestions={nomesVendedor} onCreate={onQuickSocio} placeholder="sócio vendedor" /></div>
                  <input type="number" step="any" placeholder="%" value={l.pct} onChange={(e) => setLinha(l.id, "pct", e.target.value)} style={{ maxWidth: 80 }} />
                  <div className="socio-auto"><AutoField value={l.comprador} onChange={(v) => setLinha(l.id, "comprador", v)} suggestions={nomesComprador} onCreate={onQuickSocio} placeholder="comprador" /></div>
                  <button className="btn btn-mini" onClick={() => delLinha(l.id)}>remover</button>
                </div>
              ))}
              <div className="rep-tools" style={{ marginBottom: 4 }}>
                <button className="btn btn-ghost" onClick={addLinha}>+ Adicionar linha</button>
              </div>

              {erroLinhas && <div className="auth-erro">{erroLinhas}</div>}

              <div className="previa-soc">
                <div className="muted small" style={{ marginBottom: 4 }}>Sociedade após a venda (calculada automaticamente):</div>
                {previa.length ? previa.map((s, i) => (
                  <div key={i} className="small">• {s.nome} — <b>{num(s.pct)}%</b></div>
                )) : <div className="small muted">— preencha as linhas acima —</div>}
                {previa.length > 0 && <div className="small" style={{ marginTop: 4 }}>Total: <b style={{ color: somaPrevia === 100 ? "var(--pos)" : "var(--muted)" }}>{somaPrevia}%</b></div>}
              </div>
            </div>
          )}

          <div className="rep-tools">
            <button className="btn btn-gold" onClick={salvar} disabled={ehPart && !!erroLinhas}>Salvar venda</button>
            <button className="btn btn-ghost" onClick={() => { setF(vazio); setLinhas([]); setAberto(false); }}>Cancelar</button>
          </div>
          <p className="muted small">Dica: preencha "valor total" para venda à vista, ou "valor da parcela" + "qtd" para parcelado. A sociedade é recalculada sozinha a partir das linhas.</p>
        </div>
      )}
    </div>
  );
}

/* -------------------- seção Compra de participação adicional ----------- */
function ComprasAdicSecao({ a, compras, partAtual, socAtual, socioNames, onQuickSocio, onAdd, onDel, canDelete }) {
  const vazio = { data: today(), partFinal: "", valor: "", entradaValor: "", valorParcela: "", parcelas: "", dataInicial: primeiroVencDaCompra(today()), obs: "" };
  const [f, setF] = useState(vazio);
  const [aberto, setAberto] = useState(false);
  const [socLinhas, setSocLinhas] = useState([]);
  const set = (k, v) => setF((p) => ({ ...p, [k]: v, ...(k === "data" ? { dataInicial: primeiroVencDaCompra(v) } : {}) }));

  // participação adquirida = participação final informada − participação atual
  const adquirida = Math.round((num(f.partFinal) - partAtual) * 100) / 100;
  const partInvalida = f.partFinal !== "" && adquirida <= 0;

  const abrirForm = () => {
    setF(vazio);
    setSocLinhas((socAtual || []).map((s) => ({ id: uid(), nome: s.nome || "", pct: s.pct ?? "", obs: s.obs || "" })));
    setAberto(true);
  };
  const salvar = () => {
    if (adquirida <= 0) return;
    const c = {
      id: uid(), data: f.data, pctAdicional: adquirida, partFinal: num(f.partFinal),
      valor: num(f.valor) || (num(f.valorParcela) * Math.max(0, Math.round(num(f.parcelas))) + num(f.entradaValor)),
      entradaValor: num(f.entradaValor), valorParcela: num(f.valorParcela), parcelas: Math.max(0, Math.round(num(f.parcelas))),
      dataInicial: f.dataInicial, obs: (f.obs || "").trim(),
    };
    onAdd(c, socLinhas);
    setF(vazio); setSocLinhas([]); setAberto(false);
  };

  return (
    <div className="fsec">
      <div className="fsec-h">Compras de participação adicional <span className="muted small hint">— quando você adquire mais uma parte do animal</span></div>

      {compras.length > 0 && (
        <div className="tbl-wrap"><table className="tbl">
          <thead><tr><th>Data</th><th>% adquirida</th><th>Valor</th><th>Parcelas</th><th></th></tr></thead>
          <tbody>{compras.slice().sort((x, y) => (y.data || "").localeCompare(x.data || "")).map((c) => {
            const pv = parcelasCompraAdic(c);
            return (
              <tr key={c.id}>
                <td>{dataBR(c.data)}</td><td>+{num(c.pctAdicional)}%{c.partFinal ? ` → ${num(c.partFinal)}%` : ""}</td>
                <td className="neg">{fmt(num(c.valor) || num(c.valorParcela) * num(c.parcelas))}</td>
                <td>{pv.length ? `${pv.length}× ${fmt(c.valorParcela)}` : "à vista"}{pv.length ? ` (1º ${dataBR(c.dataInicial)})` : ""}</td>
                <td>{canDelete && <button className="btn btn-mini" onClick={() => onDel(c.id)}>excluir</button>}</td>
              </tr>
            );
          })}</tbody>
        </table></div>
      )}
      {compras.length === 0 && <p className="muted small">Nenhuma compra adicional registrada.</p>}

      {!aberto ? (
        <button className="btn btn-ghost" style={{ marginTop: 12 }} onClick={abrirForm}>+ Registrar compra adicional</button>
      ) : (
        <div className="venda-form">
          <div className="grid">
            <label className="field"><span>Data da compra</span><input type="date" value={f.data} onChange={(e) => set("data", e.target.value)} /></label>
            <label className="field"><span>Participação atual após a compra (%)</span><input type="number" step="any" placeholder="ex.: 33,33" value={f.partFinal} onChange={(e) => set("partFinal", e.target.value)} /></label>
            <label className="field"><span>Valor negociado</span><input type="number" step="any" placeholder="R$ 0" value={f.valor} onChange={(e) => set("valor", e.target.value)} /></label>
            <label className="field"><span>Entrada / 1ª parcela (opcional)</span><input type="number" step="any" placeholder="R$ 0" value={f.entradaValor} onChange={(e) => set("entradaValor", e.target.value)} /></label>
            <label className="field"><span>Valor da parcela</span><input type="number" step="any" placeholder="R$ 0" value={f.valorParcela} onChange={(e) => set("valorParcela", e.target.value)} /></label>
            <label className="field"><span>Qtd. de parcelas</span><input type="number" step="any" placeholder="0" value={f.parcelas} onChange={(e) => set("parcelas", e.target.value)} /></label>
            <label className="field"><span>1º vencimento</span><input type="date" value={f.dataInicial} onChange={(e) => set("dataInicial", e.target.value)} /></label>
            <label className="field wide"><span>Observações</span><textarea rows={2} value={f.obs} onChange={(e) => set("obs", e.target.value)} /></label>
          </div>

          <div className="previa-soc" style={{ marginBottom: 10 }}>
            Participação anterior: <b>{partAtual}%</b>
            {f.partFinal !== "" && !partInvalida && <> · adquirida nesta compra: <b className="pos">{adquirida}%</b> · final: <b>{num(f.partFinal)}%</b></>}
          </div>
          {partInvalida && <div className="auth-erro">A participação final ({num(f.partFinal)}%) deve ser maior que a atual ({partAtual}%).</div>}

          <div style={{ marginTop: 4 }}>
            <div className="fsec-h" style={{ fontSize: 14 }}>Sociedade atual após a compra <span className="muted small hint">— preencha como ficou (informativo)</span></div>
            <LinhasSocios linhas={socLinhas} setLinhas={setSocLinhas} socioNames={socioNames} onQuickSocio={onQuickSocio} />
          </div>

          <div className="rep-tools">
            <button className="btn btn-gold" onClick={salvar} disabled={partInvalida || adquirida <= 0}>Salvar compra</button>
            <button className="btn btn-ghost" onClick={() => { setF(vazio); setSocLinhas([]); setAberto(false); }}>Cancelar</button>
          </div>
          <p className="muted small">Você informa só a participação final; o sistema calcula quanto foi adquirido. As parcelas antigas não mudam — esta compra gera apenas novas parcelas, e o total investido, as parcelas do mês e o resumo são atualizados automaticamente.</p>
        </div>
      )}
    </div>
  );
}

/* -------------------------- seção Pesagens / GMD ----------------------- */
function PesagensSecao({ a, onAdd, onDel, canDelete }) {
  const vazio = { data: today(), peso: "", marco: "", obs: "" };
  const [f, setF] = useState(vazio);
  const [aberto, setAberto] = useState(false);
  const set = (k, v) => setF((p) => ({ ...p, [k]: v }));

  const lista = pesagensCalc(a);
  const ultima = lista[lista.length - 1] || null;
  const primeira = lista[0] || null;
  // GMD geral (da 1ª à última pesagem)
  let gmdGeral = null;
  if (primeira && ultima && ultima !== primeira) {
    const d = diasEntre(primeira.data, ultima.data);
    if (d > 0) gmdGeral = Math.round(((ultima.peso - primeira.peso) / d) * 1000) / 1000;
  }
  // marcos: peso ao nascer e à desmama
  const nascer = lista.find((p) => p.marco === "nascer") || null;
  const desmama = lista.find((p) => p.marco === "desmama") || null;
  let gmdPreDesmama = null;
  if (nascer && desmama) {
    const d = diasEntre(nascer.data, desmama.data);
    if (d > 0) gmdPreDesmama = Math.round(((desmama.peso - nascer.peso) / d) * 1000) / 1000;
  }
  const chart = lista.map((p) => ({ data: dataBR(p.data).slice(0, 5), peso: p.peso }));

  const salvar = () => {
    if (!(num(f.peso) > 0) || !f.data) return;
    onAdd({ id: uid(), data: f.data, peso: num(f.peso), marco: f.marco || "", obs: (f.obs || "").trim() });
    setF(vazio); setAberto(false);
  };

  return (
    <div className="fsec">
      <div className="fsec-h">Pesagens & desempenho <span className="muted small hint">— peso em kg, marcos (nascer/desmama) e GMD</span></div>

      {(nascer || desmama) && (
        <div className="pes-marcos">
          {nascer && <span className="marco-tag nasc">Ao nascer: <b>{nascer.peso} kg</b> ({dataBR(nascer.data)})</span>}
          {desmama && <span className="marco-tag desm">À desmama: <b>{desmama.peso} kg</b> ({dataBR(desmama.data)})</span>}
          {gmdPreDesmama != null && <span className="marco-tag gmd">GMD nascer→desmama: <b>{gmdPreDesmama} kg/dia</b></span>}
        </div>
      )}

      {lista.length > 0 && (
        <div className="pes-kpis">
          <div><span>Peso atual</span><b>{ultima.peso} kg</b></div>
          {ultima.gmd != null && <div><span>Último GMD</span><b className={ultima.gmd >= 0 ? "pos" : "neg"}>{ultima.gmd} kg/dia</b></div>}
          {gmdGeral != null && <div><span>GMD geral</span><b>{gmdGeral} kg/dia</b></div>}
          <div><span>Pesagens</span><b>{lista.length}</b></div>
        </div>
      )}

      {lista.length >= 2 && (
        <div style={{ marginTop: 10 }}>
          <ResponsiveContainer width="100%" height={190}><LineChart data={chart} margin={{ left: 4, right: 12, top: 6 }}>
            <CartesianGrid strokeDasharray="0" stroke={CH.grid} vertical={false} /><XAxis dataKey="data" tick={CH.tick} /><YAxis tick={CH.tick} width={40} />
            <Tooltip {...CH.tip} formatter={(v) => [`${v} kg`, "Peso"]} /><Line type="monotone" dataKey="peso" stroke="#176B46" strokeWidth={2.2} dot={{ r: 3.5, fill: "#fff", stroke: "#176B46" }} /></LineChart></ResponsiveContainer>
        </div>
      )}

      {lista.length > 0 && (
        <div className="tbl-wrap" style={{ marginTop: 10 }}><table className="tbl">
          <thead><tr><th>Data</th><th>Peso (kg)</th><th>Marco</th><th>GMD (kg/dia)</th><th>Intervalo</th><th>Obs.</th><th></th></tr></thead>
          <tbody>{lista.slice().reverse().map((p) => (
            <tr key={p.id}>
              <td>{dataBR(p.data)}</td><td><b>{p.peso}</b></td>
              <td>{p.marco === "nascer" ? <span className="tag tag-video">nascer</span> : p.marco === "desmama" ? <span className="tag tag-video">desmama</span> : "—"}</td>
              <td>{p.gmd != null ? <span className={p.gmd >= 0 ? "pos" : "neg"}>{p.gmd}</span> : "—"}</td>
              <td>{p.dias != null ? `${p.dias} dias` : "1ª pesagem"}</td>
              <td className="muted small">{p.obs || "—"}</td>
              <td>{canDelete && <button className="btn btn-mini" onClick={() => onDel(p.id)}>excluir</button>}</td>
            </tr>
          ))}</tbody>
        </table></div>
      )}
      {lista.length === 0 && <p className="muted small">Nenhuma pesagem registrada.</p>}

      {!aberto ? (
        <button className="btn btn-ghost" style={{ marginTop: 12 }} onClick={() => { setF(vazio); setAberto(true); }}>+ Registrar pesagem</button>
      ) : (
        <div className="venda-form">
          <div className="grid">
            <label className="field"><span>Data da pesagem</span><input type="date" value={f.data} onChange={(e) => set("data", e.target.value)} /></label>
            <label className="field"><span>Peso (kg)</span><input type="number" step="any" placeholder="ex.: 480" value={f.peso} onChange={(e) => set("peso", e.target.value)} /></label>
            <label className="field"><span>Marco</span>
              <select value={f.marco} onChange={(e) => set("marco", e.target.value)}>
                <option value="">Pesagem comum</option>
                <option value="nascer">Peso ao nascer</option>
                <option value="desmama">Peso à desmama</option>
              </select></label>
            <label className="field wide"><span>Observações</span><input value={f.obs} onChange={(e) => set("obs", e.target.value)} placeholder="opcional" /></label>
          </div>
          <div className="rep-tools">
            <button className="btn btn-gold" onClick={salvar} disabled={!(num(f.peso) > 0)}>Salvar pesagem</button>
            <button className="btn btn-ghost" onClick={() => setAberto(false)}>Cancelar</button>
          </div>
          <p className="muted small">O GMD é calculado automaticamente entre pesagens. Marque "ao nascer" e "à desmama" para ver o ganho pré-desmama.</p>
        </div>
      )}
    </div>
  );
}

/* ------------------------- seção Descendência ------------------------- */
function DescendenciaSecao({ a, ativos, onAbrir }) {
  const nome = norm(a.nome);
  if (!nome) return null;
  // crias: registros onde este animal é mãe/doadora ou pai
  const comoMae = (ativos || []).filter((x) => x && x.id !== a.id && (norm(x.mae) === nome || norm(x.doadora) === nome));
  const comoPai = (ativos || []).filter((x) => x && x.id !== a.id && (norm(x.pai) === nome || norm(x.touro) === nome));
  const total = comoMae.length + comoPai.length;
  if (total === 0) return null;

  const linha = (x) => (
    <div className="desc-item" key={x.id} onClick={() => onAbrir(x)}>
      <div><b>{x.nome}</b> <span className="tag">{x.tipo}</span>{x.origem === "genealogia" && <span className="tag">ancestral</span>}</div>
      <div className="muted small">{x.registro ? `Reg. ${x.registro} · ` : ""}{x.sexo || ""}{x.nascimento ? ` · ${dataBR(x.nascimento)}` : ""}</div>
    </div>
  );

  return (
    <div className="fsec">
      <div className="fsec-h">Descendência <span className="muted small hint">— crias vinculadas a este animal ({total})</span></div>
      {comoMae.length > 0 && <>
        <div className="desc-sub">Como mãe / doadora ({comoMae.length})</div>
        <div className="desc-lista">{comoMae.map(linha)}</div>
      </>}
      {comoPai.length > 0 && <>
        <div className="desc-sub" style={{ marginTop: 10 }}>Como pai ({comoPai.length})</div>
        <div className="desc-lista">{comoPai.map(linha)}</div>
      </>}
    </div>
  );
}

/* -------------------------- seção Situação (Ativo/Inativo) ------------- */
const MOTIVOS_INATIVO = ["Venda total da participação", "Falecimento", "Aposentadoria / fora de uso", "Outro motivo"];
function SituacaoSecao({ a, onInativar, onReativar }) {
  const [form, setForm] = useState(false);
  const [motivo, setMotivo] = useState(MOTIVOS_INATIVO[0]);
  const part = participacaoAtual(a);
  const ativo = ehAtivo(a);
  const part0 = part <= 0;
  const faleceu = lc(a.inativadoMotivo || "").includes("falecimento");

  return (
    <div className="fsec">
      <div className="fsec-h">Situação do animal</div>
      <div className="sit-atual">
        <span>Situação atual:</span> {ativo ? <Badge tone="pos">ATIVO</Badge> : <Badge tone="neg">INATIVO</Badge>}
        {!ativo && <span className="muted small"> · {motivoInativo(a)}{a.inativadoEm ? ` (${dataBR(a.inativadoEm)})` : ""}</span>}
        <span className="muted small"> · Participação da SM: <b className={part0 ? "neg" : "pos"}>{part}%</b></span>
      </div>

      {part0 && (
        <p className="muted small" style={{ marginTop: 6 }}>Participação em 0% → o animal fica <b>inativo automaticamente</b>. Para reativar, registre uma participação maior que 0% (compra/recompra).</p>
      )}

      <div className="rep-tools" style={{ marginTop: 10 }}>
        {ativo && !form && <button className="btn btn-ghost" onClick={() => { setForm(true); setMotivo(MOTIVOS_INATIVO[0]); }}>Inativar animal</button>}
        {!ativo && !part0 && !faleceu && <button className="btn btn-gold" onClick={onReativar}>Reativar animal</button>}
        {!ativo && faleceu && <span className="muted small">Inativado por falecimento — reativação exige correção administrativa (reative mudando o motivo no histórico, se foi engano).</span>}
      </div>

      {form && (
        <div className="venda-form" style={{ marginTop: 8 }}>
          <div className="grid">
            <label className="field"><span>Motivo da inativação</span>
              <select value={motivo} onChange={(e) => setMotivo(e.target.value)}>{MOTIVOS_INATIVO.map((m) => <option key={m}>{m}</option>)}</select></label>
          </div>
          <p className="muted small">Inativar <b>não</b> zera a participação nem apaga o histórico financeiro. O animal sai da contagem de ativos, mas continua consultável em "Inativos / Todos".</p>
          <div className="rep-tools">
            <button className="btn btn-gold" onClick={() => { onInativar(motivo); setForm(false); }}>Confirmar inativação</button>
            <button className="btn btn-ghost" onClick={() => setForm(false)}>Cancelar</button>
          </div>
        </div>
      )}
    </div>
  );
}

/* ======================= PAINEL — análise expandida dos gráficos =======================
   Cada gráfico do Painel abre uma janela de análise com filtros próprios (iniciados com os
   filtros do Painel), tooltips detalhados, seleção de categoria e a lista dos registros reais
   por trás de cada barra. Só leitura: nenhum dado é alterado aqui. */
const FAIXAS_IDADE_PAINEL = [["< 1 ano", 0, 12, "< 1"], ["1 a 2 anos", 12, 24, "1–2"], ["2 a 4 anos", 24, 48, "2–4"], ["4 a 6 anos", 48, 72, "4–6"], ["6 a 8 anos", 72, 96, "6–8"], ["+ 8 anos", 96, Infinity, "8+"]];
const FAIXAS_PART_PAINEL = [["100%", (p) => p >= 100], ["75–99%", (p) => p >= 75 && p < 100], ["50–74%", (p) => p >= 50 && p < 75], ["25–49%", (p) => p >= 25 && p < 50], ["1–24%", (p) => p > 0 && p < 25], ["0% (vendido)", (p) => p <= 0]];
const TIPO_NOME_PAINEL = { animal: "Animais", prenhez: "Prenhezes", aspiracao: "Aspirações", pacote: "Pacotes" };
const TIPO_UM_PAINEL = { animal: "Animal", prenhez: "Prenhez", aspiracao: "Aspiração", pacote: "Pacote" };
const rgTxt = (a) => (a && a.registro ? (/^\s*rg/i.test(a.registro) ? a.registro : `RG ${a.registro}`) : "");
const sexoTxt = (a) => { const s = lc(a && a.sexo); return s.startsWith("f") ? "Fêmea" : s.startsWith("m") ? "Macho" : ""; };
const sociosDe = (a) => (a.sociedadeAtual || a.socios || []).filter((s) => s && s.nome);
const criatorioDe = (a) => (a.ondeEsta || a.criatorio || "").trim();
function mesesTxt(m) {
  if (m == null || isNaN(m)) return "—";
  const anos = Math.floor(m / 12), mes = Math.round(m - anos * 12);
  if (anos <= 0) return `${mes} ${mes === 1 ? "mês" : "meses"}`;
  return `${anos} ${anos === 1 ? "ano" : "anos"}${mes ? ` e ${mes} ${mes === 1 ? "mês" : "meses"}` : ""}`;
}
const pctTxt = (v) => `${(Math.round(v * 10) / 10).toLocaleString("pt-BR")}%`;
// mesmas regras de filtro do Painel (situação, sócio, criatório) + sexo opcional
function filtraPainel(lista, f) {
  return lista.filter((a) => {
    if (f.socio && !sociosDe(a).some((s) => lc(s.nome) === lc(f.socio))) return false;
    if (f.criatorio && lc(criatorioDe(a)) !== lc(f.criatorio)) return false;
    if (f.sit !== "todos" && a.tipo === "animal") { const at = ehAtivo(a); if (f.sit === "ativos" && !at) return false; if (f.sit === "inativos" && at) return false; }
    if (f.sexo && a.tipo === "animal" && sexoTxt(a) !== f.sexo) return false;
    return true;
  });
}
function useEstreito(q = "(max-width: 560px)") {
  const [m, setM] = useState(() => { try { return window.matchMedia(q).matches; } catch (e) { return false; } });
  useEffect(() => {
    let mq; try { mq = window.matchMedia(q); } catch (e) { return; }
    const h = () => setM(mq.matches);
    mq.addEventListener ? mq.addEventListener("change", h) : mq.addListener(h);
    return () => { mq.removeEventListener ? mq.removeEventListener("change", h) : mq.removeListener(h); };
  }, [q]);
  return m;
}
const reduzMovimento = () => { try { return window.matchMedia("(prefers-reduced-motion: reduce)").matches; } catch (e) { return false; } };
const semHover = () => { try { return window.matchMedia("(hover: none), (pointer: coarse)").matches; } catch (e) { return false; } };

/* ---------------- camada de animação reutilizável dos gráficos ----------------
   • useContagem: número que desliza até o novo valor (só quando o valor muda).
   • BarrasVivas: gráfico de barras (Recharts) com estado "vivo" ao passar o mouse/tocar:
     a barra em foco ganha brilho, contorno luminoso desenhado sobre a geometria real e
     as demais recuam. As partículas holográficas são contínuas (canvas + laço único, ver holo)
     e reagem ao cursor. Celular: versão leve, sem luz de cursor. "Reduzir movimento": sem
     partículas e sem animações. */
function useContagem(v, dur = 650) {
  const alvo = Number(v) || 0;
  const [x, setX] = useState(alvo);
  const ant = useRef(alvo);
  useEffect(() => {
    const de = ant.current; ant.current = alvo;
    if (de === alvo || reduzMovimento()) { setX(alvo); return; }
    let raf = 0, t0 = 0;
    const passo = (t) => { if (!t0) t0 = t; const k = Math.min(1, (t - t0) / dur); const e = 1 - Math.pow(1 - k, 3); setX(k >= 1 ? alvo : de + (alvo - de) * e); if (k < 1) raf = requestAnimationFrame(passo); };
    raf = requestAnimationFrame(passo);
    return () => cancelAnimationFrame(raf);
  }, [alvo]);
  return x;
}
function MoneyViva({ v, money, className }) { const x = useContagem(v); return <MoneyBig v={Math.abs(x - v) < 0.005 ? v : x} money={money} className={className} />; }
function ContaViva({ v }) { return <>{Math.round(useContagem(v, 500))}</>; }

/* Animação holográfica contínua. UM laço requestAnimationFrame para todos os gráficos: cada
   gráfico desenha suas partículas num único <canvas> sobreposto (nada de elementos DOM por
   partícula, nada de render do React por quadro). O laço só roda enquanto há algum gráfico
   visível: para com a aba em segundo plano, com o gráfico fora da tela ou coberto por uma janela
   (ficha/análise) e retoma sozinho. O relógio é próprio (soma de dt), então a animação continua de
   onde parou, sem saltos. Celular/aparelhos modestos: 30 quadros/s e menos partículas; se o
   desenho ficar caro no aparelho, passa sozinho para essa versão leve. */
const holo = (() => {
  const itens = new Map();
  let raf = 0, io = null, susp = 0, ult = 0, relogio = 0, custo = 0, quadros = 0;
  const agora = () => (typeof performance !== "undefined" ? performance.now() : Date.now());
  let leve = (() => { try { const n = navigator; return semHover() || (n.hardwareConcurrency > 0 && n.hardwareConcurrency <= 4) || (n.deviceMemory > 0 && n.deviceMemory <= 4) || !!(n.connection && n.connection.saveData); } catch (e) { return false; } })();
  const obs = () => {
    if (io || typeof IntersectionObserver === "undefined") return io;
    io = new IntersectionObserver((es) => { es.forEach((e) => { const it = itens.get(e.target); if (it) it.visivel = e.isIntersecting; }); kick(); }, { threshold: 0 });
    return io;
  };
  const ativo = (it) => !(typeof document !== "undefined" && document.hidden) && it.visivel && !(it.modal ? susp > 1 : susp > 0);
  const algum = () => { for (const it of itens.values()) if (ativo(it)) return true; return false; };
  function quadro(t) {
    raf = 0;
    if (!algum()) { ult = 0; return; }
    raf = requestAnimationFrame(quadro);
    const passo = 1000 / (leve ? 30 : 60);
    if (ult && t - ult < passo - 4) return;
    const dt = ult ? Math.min(0.1, (t - ult) / 1000) : passo / 1000; ult = t; relogio += dt;
    const c0 = agora();
    itens.forEach((it) => { if (ativo(it)) it.desenha(relogio, dt, leve); });
    custo = custo * 0.95 + (agora() - c0) * 0.05; quadros++;
    if (!leve && quadros > 90 && custo > 4) leve = true;   // aparelho sofrendo → versão leve
  }
  function kick() { if (!raf && algum()) { ult = 0; raf = requestAnimationFrame(quadro); } }
  if (typeof document !== "undefined") document.addEventListener("visibilitychange", kick);
  return {
    registrar(el, desenha, info) {
      if (!el) return () => {};
      const it = { desenha, info, visivel: false, modal: !!el.closest(".modal") };
      itens.set(el, it);
      const o = obs(); if (o) o.observe(el); else it.visivel = true;
      kick();
      return () => { if (o) o.unobserve(el); itens.delete(el); };
    },
    suspender(sim) { susp = Math.max(0, susp + (sim ? 1 : -1)); kick(); },
    _estado() {
      const vs = [...itens.values()];
      return { graficos: vs.length, ativos: vs.filter(ativo).length, rodando: !!raf, suspensoes: susp, leve, quadros, custoMs: +custo.toFixed(3),
        particulas: vs.reduce((s, it) => s + (it.info ? it.info() : 0), 0) };
    },
  };
})();
// sprites pré-renderizados (um por cor): desenhar uma partícula é um único drawImage
const HOLO_SPR = new Map();
const rgbaHex = (hex, a) => { const h = hex.replace("#", ""); const n = parseInt(h.length === 3 ? h.replace(/./g, "$&$&") : h, 16); return `rgba(${(n >> 16) & 255},${(n >> 8) & 255},${n & 255},${a})`; };
function spriteHolo(cor, halo) {
  const k = cor + (halo ? "+" : ""); let s = HOLO_SPR.get(k); if (s) return s;
  const R = 16; s = document.createElement("canvas"); s.width = s.height = R * 2;
  const g = s.getContext("2d"), gr = g.createRadialGradient(R, R, 0, R, R, R);
  if (halo) { gr.addColorStop(0, "rgba(255,255,255,1)"); gr.addColorStop(0.14, rgbaHex(cor, 1)); gr.addColorStop(0.25, rgbaHex(cor, 0.85)); gr.addColorStop(0.42, rgbaHex(cor, 0.22)); gr.addColorStop(1, rgbaHex(cor, 0)); }
  else { gr.addColorStop(0, rgbaHex(cor, 1)); gr.addColorStop(0.22, rgbaHex(cor, 1)); gr.addColorStop(0.3, rgbaHex(cor, 0)); gr.addColorStop(1, rgbaHex(cor, 0)); }
  g.fillStyle = gr; g.fillRect(0, 0, R * 2, R * 2); HOLO_SPR.set(k, s); return s;
}
function faixaHolo(horizontal) {
  const k = horizontal ? "fx-h" : "fx-v"; let s = HOLO_SPR.get(k); if (s) return s;
  s = document.createElement("canvas"); s.width = horizontal ? 64 : 2; s.height = horizontal ? 2 : 64;
  const g = s.getContext("2d"), gr = horizontal ? g.createLinearGradient(0, 0, 64, 0) : g.createLinearGradient(0, 64, 0, 0);
  gr.addColorStop(0, "rgba(255,255,255,0)"); gr.addColorStop(0.7, "rgba(255,255,255,.55)"); gr.addColorStop(0.82, "rgba(255,255,255,.9)"); gr.addColorStop(1, "rgba(255,255,255,0)");
  g.fillStyle = gr; g.fillRect(0, 0, s.width, s.height); HOLO_SPR.set(k, s); return s;
}
// ponto do contorno real da barra na posição u (0–1) + normal para fora
function contornoBarra(b, u) {
  const { x, y, w, h } = b; let d = (((u % 1) + 1) % 1) * 2 * (w + h);
  if (!b.horizontal) {
    if (d < h) return [x, y + h - d, -1, 0]; d -= h;
    if (d < w) return [x + d, y, 0, -1]; d -= w;
    if (d < h) return [x + w, y + d, 1, 0]; d -= h;
    return [x + w - d, y + h, 0, 1];
  }
  if (d < w) return [x + d, y, 0, -1]; d -= w;
  if (d < h) return [x + w, y + d, 1, 0]; d -= h;
  if (d < w) return [x + w - d, y + h, 0, 1]; d -= w;
  return [x, y + h - d, -1, 0];
}
/* Motor de um gráfico: partículas que percorrem o contorno de cada barra com velocidade e
   afastamento variando suavemente (somas de senoides com fases próprias, sem repetição evidente),
   uma faixa de luz lenta subindo pelas barras e resposta ao cursor (as partículas próximas são
   atraídas e acendem; a barra em foco ganha energia). Todas as mudanças de estado são suavizadas
   exponencialmente: entrar e sair do foco nunca reinicia o movimento. */
function motorHolo(cv, ler, semente) {
  const ctx = cv.getContext && cv.getContext("2d");
  if (!ctx) return null;
  let sd = (semente * 2654435761) >>> 0 || 1;
  const rnd = () => { sd ^= sd << 13; sd >>>= 0; sd ^= sd >> 17; sd ^= sd << 5; sd >>>= 0; return sd / 4294967296; };
  // identidade própria de cada gráfico: ritmo, sentido, período da luz
  const ritmo = 0.8 + rnd() * 0.45, sentido = rnd() < 0.5 ? 1 : -1, periodoLuz = 6.5 + rnd() * 3.5, defLuz = rnd() * 10;
  const barras = new Map();
  let W = 0, H = 0, dpr = 1, total = 0, medirJa = true;
  const ro = typeof ResizeObserver !== "undefined" ? new ResizeObserver(() => { medirJa = true; }) : null;
  if (ro) ro.observe(cv);
  const ponto = () => ({ u: rnd(), v: (12 + rnd() * 16) * ritmo * (rnd() < 0.28 ? -sentido : sentido), f1: rnd() * 6.283, w1: 0.22 + rnd() * 0.5, f2: rnd() * 6.283, w2: 0.35 + rnd() * 0.6, f3: rnd() * 6.283, r: rnd() < 0.3 ? 2 : 1.25 + rnd() * 0.4, a: 0, x: NaN, y: NaN, sai: false });
  const medir = (leve) => {
    medirJa = false;
    const w = cv.clientWidth, h = cv.clientHeight, d = Math.min(window.devicePixelRatio || 1, leve ? 1.5 : 2);
    if (w !== W || h !== H || d !== dpr) { W = w; H = h; dpr = d; cv.width = Math.round(w * d); cv.height = Math.round(h * d); }
  };
  let nq = 0;
  return {
    info: () => total,
    parar() { if (ro) ro.disconnect(); barras.clear(); },
    desenha(t, dt, leve) {
      if (medirJa || (!ro && ++nq % 60 === 0)) medir(leve);
      if (!W || !H) return;
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      ctx.clearRect(0, 0, W, H);
      const { geo, hov, cur } = ler();
      const ke = 1 - Math.exp(-dt * 6), kp = 1 - Math.exp(-dt * 11), ka = 1 - Math.exp(-dt * 2.4);
      const lista = []; geo.forEach((b, ch) => { if (b.w > 1 && b.h > 1) lista.push([ch, b]); });
      barras.forEach((_, ch) => { if (!geo.has(ch)) barras.delete(ch); });
      const teto = leve ? 14 : 54, porBarra = Math.max(1, Math.floor(teto / Math.max(1, lista.length)));
      const R = leve ? 46 : 64, R2 = R * R, luzOn = !leve;
      total = 0;
      for (const [ch, b] of lista) {
        let st = barras.get(ch); if (!st) barras.set(ch, (st = { ps: [], e: 0, foco: 0 }));
        st.e += ((!b.ok ? 0.28 : hov == null || hov === b.i ? 1 : 0.3) - st.e) * ke;
        st.foco += ((hov === b.i ? 1 : 0) - st.foco) * ke;
        const P = 2 * (b.w + b.h), lado = b.horizontal ? b.w : b.h;
        // faixa de luz lenta, da base até a ponta (cada barra defasada)
        if (luzOn && st.e > 0.5) {
          const q = ((t + defLuz + b.i * 0.55 + b.si * 0.3) / periodoLuz) % 1, banda = Math.max(14, lado * 0.42);
          const pos = -banda + (lado + banda * 2) * (q < 0.5 ? 2 * q * q : 1 - Math.pow(-2 * q + 2, 2) / 2);
          // recorte feito na conta (fatia do sprite), sem clip do canvas
          const ini = Math.max(0, pos - banda), fim = Math.min(lado, pos);
          if (fim - ini > 0.5) {
            const s0 = ((ini - (pos - banda)) / banda) * 64, s1 = ((fim - (pos - banda)) / banda) * 64;
            ctx.globalAlpha = 0.2 * st.e + 0.12 * st.foco;
            if (b.horizontal) ctx.drawImage(faixaHolo(true), s0, 0, s1 - s0, 2, b.x + ini, b.y, fim - ini, b.h);
            else ctx.drawImage(faixaHolo(false), 0, 64 - s1, 2, s1 - s0, b.x, b.y + b.h - fim, b.w, fim - ini);
          }
        }
        // quantidade de partículas proporcional ao contorno, com teto por gráfico
        const n = Math.max(1, Math.min(porBarra, leve ? 3 : 7, Math.round(P / (leve ? 70 : 34))));
        const vivos = st.ps.filter((p) => !p.sai).length;
        if (vivos < n) for (let j = vivos; j < n; j++) st.ps.push(ponto());
        else if (vivos > n) { let tira = vivos - n; for (let j = st.ps.length - 1; j >= 0 && tira > 0; j--) if (!st.ps[j].sai) { st.ps[j].sai = true; tira--; } }
        const spr = spriteHolo(b.ponto || "#C9A961", !leve);
        for (let j = st.ps.length - 1; j >= 0; j--) {
          const p = st.ps[j];
          const vel = p.v * (1 + 0.5 * Math.sin(t * p.w1 + p.f1) + 0.25 * Math.sin(t * p.w2 * 1.7 + p.f3)) * (1 + st.foco * 0.8);
          p.u += (vel * dt) / P;
          const c = contornoBarra(b, p.u);
          const off = 1.3 + 2.1 * Math.sin(t * p.w2 + p.f2) + 1.1 * Math.sin(t * p.w1 * 2.3 + p.f3);
          let tx = c[0] + c[2] * off, ty = c[1] + c[3] * off, perto = 0;
          if (cur.on) {
            const dx = cur.x - tx, dy = cur.y - ty, d2 = dx * dx + dy * dy;
            if (d2 < R2) { const q = 1 - Math.sqrt(d2) / R; perto = q; const f = q * q * 0.45; tx += dx * f; ty += dy * f; }
          }
          if (p.x !== p.x) { p.x = tx; p.y = ty; } else { p.x += (tx - p.x) * kp; p.y += (ty - p.y) * kp; }
          p.a += ((p.sai ? 0 : 1) - p.a) * ka;
          if (p.sai && p.a < 0.03) { st.ps.splice(j, 1); continue; }
          const brilho = 0.6 + 0.4 * Math.sin(t * (p.w2 * 2.2 + 0.4) + p.f1);
          const al = Math.min(1, p.a * st.e * brilho * 0.9 + perto * 0.45 * p.a);
          if (al < 0.02) continue;
          const r = p.r * (1 + st.foco * 0.3 + perto * 0.55), s = r * 8;
          ctx.globalAlpha = al; ctx.drawImage(spr, p.x - s / 2, p.y - s / 2, s, s);
          total++;
        }
      }
      ctx.globalAlpha = 1;
    },
  };
}
if (typeof window !== "undefined") window.__holo = holo; // diagnóstico (somente leitura)
let bvSeq = 0;
// contorno da barra com a ponta de dados arredondada (base reta, ancorada no eixo)
function caminhoBarra(x, y, w, h, r, horizontal) {
  r = Math.max(0, Math.min(r, horizontal ? h / 2 : w / 2, horizontal ? w : h));
  if (!horizontal) return `M${x},${y + h}L${x},${y + r}Q${x},${y} ${x + r},${y}L${x + w - r},${y}Q${x + w},${y} ${x + w},${y + r}L${x + w},${y + h}Z`;
  return `M${x},${y}L${x + w - r},${y}Q${x + w},${y} ${x + w},${y + r}L${x + w},${y + h - r}Q${x + w},${y + h} ${x + w - r},${y + h}L${x},${y + h}Z`;
}
function BarraViva(p) {
  const { x, y, width: w, height: h, index: i, payload, viva: v } = p;
  if (!(w > 0.5) || !(h > 0.5)) return null;
  const ativo = v.hov === i;
  const k = v.chave(payload);
  const fora = (v.hov != null && !ativo) || (v.sel != null && v.sel !== k && !ativo);
  const marcado = v.sel != null && v.sel === k;
  const d = caminhoBarra(x, y, w, h, 4, v.horizontal);
  const cid = `${v.uid}-c${i}-${v.serie}`;
  const rot = ativo && v.rotulo ? v.rotulo(payload) : null;
  // geometria real da barra para a camada holográfica contínua (canvas, fora do SVG)
  if (v.geo) v.geo.set(`${v.serie}-${i}`, { x, y, w, h, i, si: v.si, ok: !(v.sel != null && v.sel !== k), horizontal: v.horizontal, ponto: v.ponto, brilho: v.brilho });
  return (
    <g className={`bv${fora ? " apaga" : ""}${ativo ? " ativo" : ""}${marcado ? " marcado" : ""}`}>
      <path d={d} fill={v.cor} className="bv-corpo" />
      {ativo && (
        <g className="bv-fx" style={{ transformOrigin: `${x + w / 2}px ${y + h / 2}px` }}>
          <clipPath id={cid}><path d={d} /></clipPath>
          <g clipPath={`url(#${cid})`}>
            <rect x={x} y={y} width={w} height={h} fill={`url(#${v.uid}-brilho${v.horizontal ? "h" : ""})`} />
            {v.luz && <circle className="bv-luz" r={Math.max(26, Math.min(64, Math.max(w, h) * 0.55))} fill={`url(#${v.uid}-luz)`} />}
          </g>
          <path d={d} className="bv-traco" fill="none" stroke={v.brilho} pathLength="100" />
        </g>
      )}
      {rot != null && (v.horizontal
        ? <text className="bv-rot" x={x + w + 7} y={y + h / 2} dominantBaseline="central">{rot}</text>
        : <text className="bv-rot" x={x + w / 2} y={y - 7} textAnchor="middle">{rot}</text>)}
    </g>
  );
}
// faixa de luz que acompanha a categoria em foco (cursor do tooltip)
function FeixeCursor({ x, y, width, height, uid, horizontal }) {
  if (!(width > 0) || !(height > 0)) return null;
  return <rect className="bv-feixe" x={x} y={y} width={width} height={height} rx={8} fill={`url(#${uid}-feixe${horizontal ? "h" : ""})`} />;
}
// tooltip próprio: aparece suavemente e mostra o detalhe da barra
function AnTip({ active, payload, label, linhas, dica = "Toque ou clique para ver os registros" }) {
  if (!active || !payload || !payload.length) return null;
  const d = payload[0].payload;
  return (
    <div className="an-tip">
      <div className="an-tip-t">{d.tit || d.name || label}</div>
      {linhas(d).map(([k, v, cor]) => <div className="an-tip-l" key={k}>{cor && <i style={{ background: cor }} />}<span>{k}</span><b>{v}</b></div>)}
      {dica && <div className="an-tip-h">{dica}</div>}
    </div>
  );
}
function BarrasVivas({ dados, series, horizontal = false, altura, xKey = "name", chave = (d) => d.name, sel = null, onEscolher, tip, dica, eixoValor, eixoCat, yLargura, margem, legenda, maxBarra = 56, rotulo, rotulosFixos, contagem, animDur = 650 }) {
  const uid = useMemo(() => "bv" + ++bvSeq, []);
  const [hov, setHov] = useState(null);
  const hovRef = useRef(null);
  const wrap = useRef(null), caixa = useRef(null);
  const toque = useMemo(semHover, []);
  const reduz = useMemo(reduzMovimento, []);
  const foco = (i) => { if (i !== hovRef.current) { hovRef.current = i; setHov(i); } };
  const mm = (s) => foco(s && s.isTooltipActive && s.activeTooltipIndex != null ? s.activeTooltipIndex : null);
  const ck = (s) => {
    const i = s && s.activeTooltipIndex != null ? s.activeTooltipIndex : null;
    if (i == null || !dados[i]) return;
    foco(i);
    onEscolher && onEscolher(dados[i]);
  };
  // luz que segue o cursor: só variáveis CSS (sem render do React)
  const medir = () => { const s = wrap.current && wrap.current.querySelector("svg.recharts-surface"); caixa.current = s ? s.getBoundingClientRect() : null; };
  const luz = (e) => { if (toque || !wrap.current) return; if (!caixa.current) medir(); const r = caixa.current; if (!r) return; wrap.current.style.setProperty("--mx", `${e.clientX - r.left}px`); wrap.current.style.setProperty("--my", `${e.clientY - r.top}px`); };
  // Camada holográfica contínua: um canvas por gráfico, desenhado pelo laço único (holo).
  // O motor lê a geometria real das barras, o foco e o cursor por referência — o React não
  // re-renderiza nada por quadro, e passar o mouse não reinicia o movimento.
  const geo = useRef(new Map()); geo.current = new Map();
  const tela = useRef(null), cur = useRef({ x: 0, y: 0, on: false });
  useEffect(() => {
    if (reduz || !tela.current || !wrap.current) return undefined;
    const m = motorHolo(tela.current, () => ({ geo: geo.current, hov: hovRef.current, cur: cur.current }), Number(uid.slice(2)) * 7919 + 13);
    if (!m) return undefined;
    const sai = holo.registrar(wrap.current, m.desenha, m.info);
    return () => { sai(); m.parar(); };
  }, []);
  const cursor = (e) => { const w = wrap.current; if (!w) return; const r = w.getBoundingClientRect(); const c = cur.current; c.x = e.clientX - r.left; c.y = e.clientY - r.top; c.on = true; };
  const semCursor = () => { cur.current.on = false; };
  const viva = (s, si) => ({ hov, sel, chave, uid, horizontal, si, geo: geo.current, serie: s.key, cor: s.cor, ponto: s.ponto || "#C9A961", brilho: s.brilho || "rgba(255,255,255,.95)", luz: !toque && !reduz, rotulo: s.rotulo === false ? null : rotulo });
  const eixos = horizontal
    ? [<XAxis key="x" type="number" tick={CH.tick} tickFormatter={eixoValor} tickLine={false} axisLine={false} allowDecimals={!contagem} />,
       <YAxis key="y" type="category" dataKey={xKey} width={yLargura || 100} tick={CH.tick} tickFormatter={eixoCat} tickLine={false} axisLine={false} interval={0} />]
    : [<XAxis key="x" dataKey={xKey} tick={CH.tick} interval={0} tickLine={false} axisLine={{ stroke: CH.grid }} tickFormatter={eixoCat} />,
       <YAxis key="y" tick={CH.tick} width={yLargura || 34} tickFormatter={eixoValor} allowDecimals={!contagem} tickLine={false} axisLine={false} />];
  return (
    <div className={`bv-wrap${hov != null ? " em-foco" : ""}`} ref={wrap} onMouseEnter={medir} onMouseMove={luz} onMouseLeave={() => { caixa.current = null; semCursor(); foco(null); }}
      onPointerMove={cursor} onPointerDown={cursor} onPointerLeave={semCursor} onPointerCancel={semCursor}>
      <ResponsiveContainer width="100%" height={altura}>
        <BarChart data={dados} layout={horizontal ? "vertical" : "horizontal"} margin={margem || (horizontal ? { left: 4, right: 52, top: 4, bottom: 4 } : { left: 0, right: 8, top: rotulosFixos || rotulo ? 22 : 8, bottom: 0 })} barGap={3} onMouseMove={mm} onMouseLeave={() => foco(null)} onClick={ck}>
          <defs>
            <linearGradient id={`${uid}-brilho`} x1="0" y1="0" x2="0" y2="1"><stop offset="0" stopColor="#fff" stopOpacity=".42" /><stop offset=".35" stopColor="#fff" stopOpacity=".08" /><stop offset="1" stopColor="#fff" stopOpacity="0" /></linearGradient>
            <linearGradient id={`${uid}-brilhoh`} x1="1" y1="0" x2="0" y2="0"><stop offset="0" stopColor="#fff" stopOpacity=".42" /><stop offset=".35" stopColor="#fff" stopOpacity=".08" /><stop offset="1" stopColor="#fff" stopOpacity="0" /></linearGradient>
            <radialGradient id={`${uid}-luz`}><stop offset="0" stopColor="#fff" stopOpacity=".55" /><stop offset=".45" stopColor="#F4E7C4" stopOpacity=".22" /><stop offset="1" stopColor="#fff" stopOpacity="0" /></radialGradient>
            <linearGradient id={`${uid}-feixe`} x1="0" y1="0" x2="0" y2="1"><stop offset="0" stopColor="#176B46" stopOpacity="0" /><stop offset=".7" stopColor="#176B46" stopOpacity=".05" /><stop offset="1" stopColor="#B89A5E" stopOpacity=".16" /></linearGradient>
            <linearGradient id={`${uid}-feixeh`} x1="0" y1="0" x2="1" y2="0"><stop offset="0" stopColor="#B89A5E" stopOpacity=".14" /><stop offset=".4" stopColor="#176B46" stopOpacity=".05" /><stop offset="1" stopColor="#176B46" stopOpacity="0" /></linearGradient>
          </defs>
          <CartesianGrid stroke={CH.grid} vertical={horizontal} horizontal={!horizontal} />
          {eixos}
          <Tooltip cursor={<FeixeCursor uid={uid} horizontal={horizontal} />} animationDuration={180} wrapperStyle={{ outline: "none", zIndex: 5 }} position={toque && !horizontal ? { y: 0 } : undefined} offset={toque ? 8 : 14} content={<AnTip linhas={tip} dica={dica} />} />
          {legenda && <Legend wrapperStyle={{ fontSize: 12, color: "#58635D" }} formatter={legenda} />}
          {series.map((s, si) => (
            <Bar key={s.key} dataKey={s.key} name={s.key} fill={s.cor} maxBarSize={maxBarra} isAnimationActive={!reduz} animationDuration={animDur} animationEasing="ease-out" cursor="pointer"
              shape={(pp) => <BarraViva {...pp} viva={viva(s, si)} />}>
              {rotulosFixos && si === 0 ? <LabelList dataKey={s.key} position={horizontal ? "right" : "top"} offset={6} formatter={(x) => (x ? x : "")} style={{ fontSize: 11.5, fill: "#58635D", fontWeight: 600 }} /> : null}
            </Bar>
          ))}
        </BarChart>
      </ResponsiveContainer>
      {!reduz && <canvas className="bv-tela" ref={tela} aria-hidden="true" />}
    </div>
  );
}
const SERIE_ESMERALDA = { cor: "#176B46", ponto: "#D9BC72", brilho: "rgba(255,255,255,.95)" };
const SERIE_SALVIA = { cor: "#7FA592", ponto: "#176B46", brilho: "rgba(255,255,255,.95)" };
const SERIE_OURO = { cor: "#B89A5E", ponto: "#176B46", brilho: "rgba(255,255,255,.95)" };
const SERIE_PREVISTO = { cor: "#D9D4C7", ponto: "#176B46", brilho: "#176B46" };

function AnKpi({ k, v, d, onClick, on }) {
  const C = onClick ? "button" : "div";
  return <C className={`an-kpi ${onClick ? "clk" : ""} ${on ? "on" : ""}`} onClick={onClick} type={onClick ? "button" : undefined}><span>{k}</span><b key={typeof v === "object" ? "n" : String(v)}>{v}</b>{d && <small>{d}</small>}</C>;
}
// barras de resumo (tabela visual) — mesma seleção do gráfico; ótima no celular
function AnFaixas({ dados, sel, onSel, fmtV, cor }) {
  const max = Math.max(1, ...dados.map((d) => d.value));
  return (
    <div className="an-faixas" role="list">
      {dados.map((d) => (
        <button type="button" role="listitem" key={d.key} className={`an-fx ${sel === d.key ? "on" : ""} ${sel != null && sel !== d.key ? "apaga" : ""}`} onClick={() => onSel(d.key)} disabled={!d.value}>
          <span className="an-fx-n">{d.name}</span>
          <span className="an-fx-bar"><i style={{ width: `${(d.value / max) * 100}%`, background: cor }} /></span>
          <span className="an-fx-v"><b>{fmtV ? fmtV(d) : d.value}</b>{d.pct != null && <small>{pctTxt(d.pct)}</small>}</span>
        </button>
      ))}
    </div>
  );
}
// lista de registros da categoria selecionada; cada linha abre a ficha
function AnLista({ titulo, sub, itens, render, onAbrir, rowClick, ordem, setOrdem, ordens, extra, vazio }) {
  const [n, setN] = useState(60);
  useEffect(() => setN(60), [titulo, itens.length]);
  return (
    <div className="an-lista" key={titulo}>
      <div className="an-lista-h">
        <div><b>{titulo}</b>{sub && <span>{sub}</span>}</div>
        <div className="an-lista-tools">
          {extra}
          {ordens && <select className="df-sel" value={ordem} onChange={(e) => setOrdem(e.target.value)} aria-label="Ordenar">{ordens.map(([k, l]) => <option key={k} value={k}>{l}</option>)}</select>}
        </div>
      </div>
      {itens.length === 0 ? <p className="muted small an-vazio">{vazio || "Nenhum registro."}</p> : (
        <div className="an-rows">
          {itens.slice(0, n).map((it, i) => { const r = render(it); return (
            <button type="button" key={r.key || i} className="an-row" onClick={() => (r.a ? onAbrir(r.a) : rowClick && rowClick(r.key))} title={r.a ? "Abrir a ficha" : undefined}>
              <span className="an-row-main"><b>{r.nome}</b><small>{r.meta || "—"}</small></span>
              <span className="an-row-vals">{r.vals.map(([l, v, cls]) => <span key={l} className={cls || ""}><small>{l}</small><b>{v}</b></span>)}</span>
              <span className="an-row-go" aria-hidden="true">›</span>
            </button>
          ); })}
          {itens.length > n && <button type="button" className="btn btn-mini an-mais" onClick={() => setN((x) => x + 120)}>Mostrar mais {Math.min(120, itens.length - n)} de {itens.length - n}</button>}
        </div>
      )}
    </div>
  );
}

const AN_TITULOS = { idade: "Idade do plantel", evolucao: "Evolução financeira", socio: "Investimentos por sociedade", criatorio: "Investimentos por criatório", participacao: "Participação da SM",
  "ind-patrimonio": "Patrimônio estimado", "ind-total": "Total investido", "ind-pago": "Já pago", "ind-aberto": "Saldo a pagar", "ind-comissao": "Comissões pagas" };

/* Janela de análise. A abertura é uma transição de continuidade: um "cartão fantasma"
   parte da posição exata do cartão clicado e se expande até a janela; o conteúdo surge em
   etapas. O fechamento faz o caminho inverso, de volta ao cartão. Tudo com transform/opacity
   (Web Animations API), sem recalcular layout a cada quadro. */
function AnaliseGrafico({ tipo, inicial, reais, money, privado, onAbrir, bloqueado, onClose, onVerLista }) {
  useTravaFundo();
  const estreito = useEstreito();
  const [saindo, setSaindo] = useState("");
  const modalRef = useRef(null), fantRef = useRef(null);
  const bloqRef = useRef(bloqueado); bloqRef.current = bloqueado;
  const comOrigem = !!inicial.origem && !reduzMovimento();
  const rectDoCartao = () => {
    const el = inicial.alvo && document.querySelector(`[data-an="${inicial.alvo}"]`);
    if (!el) return null; const r = el.getBoundingClientRect();
    return r.bottom > 0 && r.top < window.innerHeight && r.width > 0 ? r : null;
  };
  const caixaVisivel = (m) => { const r = m.getBoundingClientRect(); const top = Math.max(r.top, 0), bot = Math.min(r.bottom, window.innerHeight); return { left: r.left, top, width: r.width, height: Math.max(80, bot - top) }; };
  const transf = (o, f) => `translate(${o.left - f.left}px, ${o.top - f.top}px) scale(${o.width / f.width}, ${o.height / f.height})`;
  React.useLayoutEffect(() => {
    const m = modalRef.current, g = fantRef.current, o = inicial.origem;
    if (!comOrigem || !m || !g || !o || !g.animate) return;
    const f = caixaVisivel(m);
    Object.assign(g.style, { display: "block", left: f.left + "px", top: f.top + "px", width: f.width + "px", height: f.height + "px" });
    const dur = estreito ? 300 : 380;
    const a = g.animate([{ transform: transf(o, f), opacity: 1 }, { transform: "none", opacity: 1, offset: 0.72 }, { transform: "none", opacity: 0 }], { duration: dur + 140, easing: "cubic-bezier(.2,.75,.2,1)", fill: "forwards" });
    const b = m.animate([{ opacity: 0 }, { opacity: 0, offset: 0.5 }, { opacity: 1 }], { duration: dur + 80, easing: "ease-out" });
    a.onfinish = () => { g.style.display = "none"; };
    return () => { a.cancel(); b.cancel(); };
  }, []);
  const fechar = () => {
    if (saindo) return;
    if (reduzMovimento()) { onClose(); return; }
    const m = modalRef.current, g = fantRef.current, alvo = rectDoCartao();
    if (m && g && g.animate && alvo) {
      setSaindo("fantasma");
      const f = caixaVisivel(m);
      Object.assign(g.style, { display: "block", left: f.left + "px", top: f.top + "px", width: f.width + "px", height: f.height + "px" });
      m.animate([{ opacity: 1 }, { opacity: 0 }], { duration: 140, easing: "ease-in", fill: "forwards" });
      g.animate([{ transform: "none", opacity: 0 }, { transform: "none", opacity: 1, offset: 0.25 }, { transform: transf(alvo, f), opacity: 1, offset: 0.85 }, { transform: transf(alvo, f), opacity: 0 }], { duration: estreito ? 300 : 340, easing: "cubic-bezier(.4,0,.2,1)", fill: "forwards" });
      setTimeout(onClose, estreito ? 290 : 330);
      return;
    }
    setSaindo("simples"); setTimeout(onClose, 210);
  };
  const fecharRef = useRef(fechar); fecharRef.current = fechar;
  useEffect(() => {
    const h = (e) => { if (e.key === "Escape" && !bloqRef.current) fecharRef.current(); };
    window.addEventListener("keydown", h); return () => window.removeEventListener("keydown", h);
  }, []);
  const [f, setF] = useState(() => ({ sit: "ativos", socio: "", criatorio: "", periodo: "12m", sexo: "", ...inicial.filtros }));
  const [sel, setSel] = useState(inicial.sel ?? null);
  const alterna = (k) => setSel((s) => (s === k ? null : k));
  const muda = (campo, v) => { setF((p) => ({ ...p, [campo]: v })); setSel(null); };
  // opções dos seletores a partir dos registros reais
  const opSocios = useMemo(() => { const s = new Set(); reais.forEach((a) => sociosDe(a).forEach((x) => s.add(x.nome))); return [...s].sort((x, y) => lc(x).localeCompare(lc(y))); }, [reais]);
  const opCriat = useMemo(() => { const s = new Set(); reais.forEach((a) => { const c = criatorioDe(a); if (c) s.add(c); }); return [...s].sort((x, y) => lc(x).localeCompare(lc(y))); }, [reais]);
  const indicador = tipo.startsWith("ind-");
  const animal = tipo !== "evolucao" && !indicador;
  const base = useMemo(() => filtraPainel(reais, animal ? f : { ...f, sexo: "" }), [reais, f, animal]);
  const animais = useMemo(() => base.filter((a) => a.tipo === "animal"), [base]);
  const filtrosAtivos = f.sit !== "ativos" || f.socio || f.criatorio || f.sexo;

  const titulo = AN_TITULOS[tipo] || "Análise";
  const corpo = tipo === "idade" ? <AnIdade animais={animais.filter((a) => !a.arquivada)} sel={sel} alterna={alterna} setSel={setSel} estreito={estreito} onAbrir={onAbrir} />
    : tipo === "evolucao" ? <AnEvolucao base={base} periodo={f.periodo} setPeriodo={(v) => muda("periodo", v)} sel={sel} alterna={alterna} estreito={estreito} money={money} privado={privado} onAbrir={onAbrir} />
    : tipo === "socio" || tipo === "criatorio" ? <AnInvest modo={tipo} animais={animais} sel={sel} alterna={alterna} estreito={estreito} money={money} privado={privado} onAbrir={onAbrir} onVerLista={onVerLista} />
    : tipo === "participacao" ? <AnPart animais={animais.filter((a) => !a.arquivada)} sel={sel} alterna={alterna} estreito={estreito} onAbrir={onAbrir} />
    : indicador ? <AnIndicador campo={tipo.slice(4)} base={base} sel={sel} alterna={alterna} estreito={estreito} money={money} privado={privado} onAbrir={onAbrir} />
    : null;

  return (
    <div className={`modal-bg an-bg ${saindo === "simples" ? "saindo" : ""} ${saindo === "fantasma" ? "saindo-fantasma" : ""}`} onClick={fechar}>
      <div className="an-fantasma" ref={fantRef} aria-hidden="true" />
      <div className={`modal an-modal ${comOrigem ? "com-origem" : ""}`} ref={modalRef} role="dialog" aria-modal="true" aria-label={titulo} onClick={(e) => e.stopPropagation()}>
        <div className="an-head">
          <div><div className="eyebrow">Painel · análise detalhada</div><h2>{titulo}</h2></div>
          <button type="button" className="x" onClick={fechar} aria-label="Fechar"><Ico n="fechar" size={16} /></button>
        </div>
        <div className="an-filtros">
          <div className="seg-group sm">{[["ativos", "Ativos"], ["inativos", "Inativos"], ["todos", "Todos"]].map(([k, l]) => <button type="button" key={k} className={`seg ${f.sit === k ? "on" : ""}`} onClick={() => muda("sit", k)}>{l}</button>)}</div>
          {animal && <div className="seg-group sm">{[["", "Ambos"], ["Fêmea", "Fêmeas"], ["Macho", "Machos"]].map(([k, l]) => <button type="button" key={l} className={`seg ${f.sexo === k ? "on" : ""}`} onClick={() => muda("sexo", k)}>{l}</button>)}</div>}
          <select className="df-sel" value={f.socio} onChange={(e) => muda("socio", e.target.value)} aria-label="Sócio"><option value="">Todos os sócios</option>{opSocios.map((s) => <option key={s} value={s}>{s}</option>)}</select>
          <select className="df-sel" value={f.criatorio} onChange={(e) => muda("criatorio", e.target.value)} aria-label="Criatório"><option value="">Todos os criatórios</option>{opCriat.map((c) => <option key={c} value={c}>{c}</option>)}</select>
          {filtrosAtivos && <button type="button" className="btn btn-mini" onClick={() => { setF((p) => ({ ...p, sit: "ativos", socio: "", criatorio: "", sexo: "" })); setSel(null); }}>Limpar</button>}
          {!animal && <span className="an-filtro-nota">Situação vale para animais; prenhezes e aspirações entram sempre.</span>}
        </div>
        <div className="an-body">{corpo}</div>
      </div>
    </div>
  );
}

/* ---------- idade do plantel ---------- */
function AnIdade({ animais, sel, alterna, setSel, estreito, onAbrir }) {
  const [modo, setModo] = useState("faixas");
  const [ordem, setOrdem] = useState("novo");
  const d = useMemo(() => {
    const com = [], sem = [];
    animais.forEach((a) => { const m = mesesDe(a.nascimento); if (m == null || m < 0) sem.push({ a, meses: null }); else com.push({ a, meses: m }); });
    const total = com.length;
    let grupos;
    if (modo === "faixas") {
      grupos = FAIXAS_IDADE_PAINEL.map(([name, lo, hi, curto]) => ({ key: "f" + lo, name, curto, tit: name, lo, hi }));
    } else {
      const maxA = com.reduce((m, x) => Math.max(m, Math.floor(x.meses / 12)), 0);
      grupos = Array.from({ length: maxA + 1 }, (_, y) => ({ key: "a" + y, name: y === 0 ? "< 1" : String(y), curto: y === 0 ? "< 1" : String(y), tit: y === 0 ? "Menos de 1 ano" : `${y} ${y === 1 ? "ano" : "anos"}`, lo: y * 12, hi: (y + 1) * 12 }));
    }
    grupos.forEach((g) => { g.itens = com.filter((x) => x.meses >= g.lo && x.meses < g.hi); g.value = g.itens.length; g.pct = total ? (g.value / total) * 100 : 0; g.media = g.value ? g.itens.reduce((s, x) => s + x.meses, 0) / g.value : null; g.femeas = g.itens.filter((x) => sexoTxt(x.a) === "Fêmea").length; g.machos = g.itens.filter((x) => sexoTxt(x.a) === "Macho").length; });
    const media = total ? com.reduce((s, x) => s + x.meses, 0) / total : null;
    const ord = com.slice().sort((x, y) => x.meses - y.meses);
    const femeas = com.filter((x) => sexoTxt(x.a) === "Fêmea").length, machos = com.filter((x) => sexoTxt(x.a) === "Macho").length;
    // concentração: faixa com mais animais (só quando há uma única maior)
    const maxV = Math.max(0, ...grupos.map((g) => g.value));
    const picos = grupos.filter((g) => g.value === maxV && maxV > 0);
    const mediana = total ? (total % 2 ? ord[(total - 1) / 2].meses : (ord[total / 2 - 1].meses + ord[total / 2].meses) / 2) : null;
    return { com, sem, total, grupos, media, mediana, novo: ord[0], velho: ord[ord.length - 1], femeas, machos, pico: picos.length === 1 ? picos[0] : null };
  }, [animais, modo]);
  // a seleção deixa de valer se o grupo sumiu ao trocar filtro/modo
  useEffect(() => { if (sel && sel !== "semdata" && !d.grupos.some((g) => g.key === sel && g.value)) setSel(null); }, [d]);
  const g = sel && sel !== "semdata" ? d.grupos.find((x) => x.key === sel) : null;
  const itens = useMemo(() => {
    const l = (sel === "semdata" ? d.sem : g ? g.itens : d.com).slice();
    const cmpN = (x, y) => lc(x.a.nome).localeCompare(lc(y.a.nome));
    if (ordem === "novo") l.sort((x, y) => (x.meses ?? 1e9) - (y.meses ?? 1e9) || cmpN(x, y));
    else if (ordem === "velho") l.sort((x, y) => (y.meses ?? -1) - (x.meses ?? -1) || cmpN(x, y));
    else if (ordem === "part") l.sort((x, y) => participacaoAtual(y.a) - participacaoAtual(x.a) || cmpN(x, y));
    else l.sort(cmpN);
    return l;
  }, [d, sel, ordem]);
  return (
    <>
      <div className="an-kpis">
        <AnKpi k="Idade média" v={mesesTxt(d.media)} d={d.mediana != null ? `mediana ${mesesTxt(d.mediana)} · ${d.total} animal(is)` : "sem animais com nascimento"} />
        <AnKpi k="Maior concentração" v={d.pico ? d.pico.tit : "—"} d={d.pico ? `${d.pico.value} animal(is) · ${pctTxt(d.pico.pct)}` : d.total ? "faixas empatadas" : ""} onClick={d.pico ? () => alterna(d.pico.key) : undefined} on={d.pico && sel === d.pico.key} />
        <AnKpi k="Mais novo" v={d.novo ? mesesTxt(d.novo.meses) : "—"} d={d.novo ? d.novo.a.nome : ""} onClick={d.novo ? () => onAbrir(d.novo.a) : undefined} />
        <AnKpi k="Mais velho" v={d.velho ? mesesTxt(d.velho.meses) : "—"} d={d.velho ? d.velho.a.nome : ""} onClick={d.velho ? () => onAbrir(d.velho.a) : undefined} />
        <AnKpi k="Sem data de nascimento" v={d.sem.length} d={d.sem.length ? "toque para ver quais" : "todos com data"} onClick={d.sem.length ? () => alterna("semdata") : undefined} on={sel === "semdata"} />
      </div>
      <div className="an-card">
        <div className="an-card-h">
          <span>Distribuição {modo === "faixas" ? "por faixa etária" : "por idade"} <small className="an-un">(em anos{modo === "anos" ? " completos" : ""})</small></span>
          <span className="seg-group sm">{[["faixas", "Faixas"], ["anos", "Idade individual"]].map(([k, l]) => <button type="button" key={k} className={`seg ${modo === k ? "on" : ""}`} onClick={() => { setModo(k); setSel(null); }}>{l}</button>)}</span>
        </div>
        {d.total > 0 ? (
          <div className="an-chart" key={modo}>
            <BarrasVivas dados={d.grupos} series={[{ key: "value", ...SERIE_ESMERALDA }]} altura={estreito ? 230 : 300} xKey={estreito ? "curto" : "name"} chave={(x) => x.key} sel={sel}
              onEscolher={(x) => x.value && alterna(x.key)} contagem maxBarra={modo === "anos" ? 34 : 64} rotulosFixos={!estreito || modo === "faixas"} yLargura={30}
              tip={(x) => [["Animais", x.value, "#176B46"], ["Do plantel filtrado", pctTxt(x.pct)], ["Idade média da faixa", x.media != null ? mesesTxt(x.media) : "—"], ["Fêmeas · machos", `${x.femeas} · ${x.machos}`]]} />
          </div>
        ) : <p className="muted small">Nenhum animal com data de nascimento no conjunto filtrado.</p>}
        {modo === "faixas" && d.total > 0 && <AnFaixas dados={d.grupos} sel={sel} onSel={alterna} cor="#176B46" />}
        {d.total > 0 && <p className="muted small an-nota">{d.femeas} fêmea(s) · {d.machos} macho(s){d.total - d.femeas - d.machos > 0 ? ` · ${d.total - d.femeas - d.machos} sem sexo informado` : ""}. Idades calculadas hoje a partir das datas de nascimento cadastradas.</p>}
      </div>
      <AnLista
        titulo={sel === "semdata" ? "Animais sem data de nascimento" : g ? g.tit : "Todos os animais do conjunto"}
        sub={sel === "semdata" ? `${d.sem.length} animal(is)` : g ? `${g.value} animal(is) · ${pctTxt(g.pct)} · idade média ${mesesTxt(g.media)}` : `${d.total} animal(is) com nascimento · toque em uma barra para filtrar`}
        itens={itens} ordem={ordem} setOrdem={setOrdem}
        ordens={[["novo", "Mais novos primeiro"], ["velho", "Mais velhos primeiro"], ["nome", "Nome (A–Z)"], ["part", "Participação da SM"]]}
        extra={sel ? <button type="button" className="btn btn-mini" onClick={() => setSel(null)}>Ver todos</button> : null}
        onAbrir={onAbrir}
        render={({ a, meses }) => ({ key: a.id, a, nome: a.nome || "(sem nome)", meta: [rgTxt(a), sexoTxt(a), a.nascimento ? `nasc. ${dataBR(a.nascimento)}` : ""].filter(Boolean).join(" · "),
          vals: [["Idade", meses == null ? "—" : idadeTexto(a.nascimento) || mesesTxt(meses)], ["SM", pctTxt(participacaoAtual(a))], ["Situação", ehAtivo(a) ? "Ativo" : "Inativo", ehAtivo(a) ? "pos" : "muted"]] })}
      />
    </>
  );
}

/* ---------- evolução financeira ---------- */
function AnEvolucao({ base, periodo, setPeriodo, sel, alterna, estreito, money, privado, onAbrir }) {
  const [ordem, setOrdem] = useState("venc");
  const meses = useMemo(() => {
    const by = {};
    base.forEach((a) => cronograma(a).forEach((p) => {
      const ym = (p.venc || "").slice(0, 7); if (!ym) return;
      if (!by[ym]) by[ym] = { key: ym, ym, previsto: 0, pago: 0, itens: [] };
      const v = num(p.valor); by[ym].previsto += v; by[ym].pago += Math.min(num(p.valorPago), v); by[ym].itens.push({ a, p });
    }));
    let arr = Object.values(by).sort((x, y) => x.ym.localeCompare(y.ym));
    const now = new Date(); const ymNow = now.getFullYear() + "-" + String(now.getMonth() + 1).padStart(2, "0");
    if (periodo === "6m" || periodo === "12m") {
      const n = periodo === "6m" ? 6 : 12; const lim = new Date(now.getFullYear(), now.getMonth() - (n - 1), 1);
      const ymLim = lim.getFullYear() + "-" + String(lim.getMonth() + 1).padStart(2, "0");
      arr = arr.filter((x) => x.ym >= ymLim && x.ym <= ymNow);
    } else if (periodo === "ano") arr = arr.filter((x) => x.ym.startsWith(String(now.getFullYear())));
    return arr.map((x) => ({ ...x, name: mesLabel(x.ym), tit: mesLabel(x.ym), value: x.previsto }));
  }, [base, periodo]);
  const tot = meses.reduce((s, x) => ({ previsto: s.previsto + x.previsto, pago: s.pago + x.pago }), { previsto: 0, pago: 0 });
  const m = sel ? meses.find((x) => x.ym === sel) : null;
  const itens = useMemo(() => {
    if (!m) return [];
    const l = m.itens.slice();
    if (ordem === "valor") l.sort((x, y) => num(y.p.valor) - num(x.p.valor));
    else if (ordem === "nome") l.sort((x, y) => lc(x.a.nome).localeCompare(lc(y.a.nome)));
    else if (ordem === "status") { const o = { vencido: 0, parcial: 1, aberto: 2, pago: 3 }; l.sort((x, y) => (o[x.p.status] ?? 9) - (o[y.p.status] ?? 9)); }
    else l.sort((x, y) => (x.p.venc || "").localeCompare(y.p.venc || ""));
    return l;
  }, [m, ordem]);
  const STATUS = { pago: ["Pago", "pos"], parcial: ["Parcial", "gold"], vencido: ["Vencido", "neg"], aberto: ["A vencer", "muted"] };
  const k = (v) => (privado ? "•••" : `${(v / 1000).toFixed(0)}k`);
  return (
    <>
      <div className="an-kpis">
        <AnKpi k="Previsto no período" v={<MoneyViva v={tot.previsto} money={money} />} d={`${meses.length} mês(es) com parcelas`} />
        <AnKpi k="Realizado (pago)" v={<MoneyViva v={tot.pago} money={money} />} d={tot.previsto ? `${Math.round((tot.pago / tot.previsto) * 100)}% do previsto` : ""} />
        <AnKpi k="Previsto ainda não pago" v={<MoneyViva v={Math.max(0, tot.previsto - tot.pago)} money={money} />} d="no período selecionado" />
      </div>
      <div className="an-card">
        <div className="an-card-h"><span>Previsto × realizado por mês</span>
          <span className="seg-group sm">{[["6m", "6 meses"], ["12m", "12 meses"], ["ano", "Ano atual"], ["tudo", "Tudo"]].map(([kk, l]) => <button type="button" key={kk} className={`seg ${periodo === kk ? "on" : ""}`} onClick={() => setPeriodo(kk)}>{l}</button>)}</span>
        </div>
        {meses.length > 0 ? (
          <div className="an-chart">
            <BarrasVivas dados={meses} series={[{ key: "previsto", ...SERIE_PREVISTO }, { key: "pago", ...SERIE_ESMERALDA }]} altura={estreito ? 240 : 320} chave={(x) => x.ym} sel={sel}
              onEscolher={(x) => alterna(x.ym)} eixoValor={k} yLargura={40} maxBarra={28} legenda={(v) => (v === "previsto" ? "Previsto" : "Realizado")}
              tip={(x) => [["Previsto", money(x.previsto), "#D9D4C7"], ["Realizado", money(x.pago), "#176B46"], ["Não pago", money(Math.max(0, x.previsto - x.pago))], ["Parcelas", x.itens.length]]} />
          </div>
        ) : <p className="muted small">Nenhuma parcela no período selecionado.</p>}
        <p className="muted small an-nota">Previsto = parcelas com vencimento no mês (compra original + compras adicionais). Realizado = valor registrado como pago.</p>
      </div>
      {m ? (
        <AnLista titulo={`Parcelas de ${m.tit}`} sub={`${m.itens.length} parcela(s) · previsto ${money(m.previsto)} · pago ${money(m.pago)}`}
          itens={itens} ordem={ordem} setOrdem={setOrdem} ordens={[["venc", "Vencimento"], ["valor", "Maior valor"], ["status", "Situação"], ["nome", "Nome (A–Z)"]]}
          extra={<button type="button" className="btn btn-mini" onClick={() => alterna(m.ym)}>Ver meses</button>} onAbrir={onAbrir}
          render={({ a, p }) => { const st = STATUS[p.status] || [p.status, ""]; return { key: `${a.id}-${p.origem}-${p.compraId || ""}-${p.numero}`, a, nome: a.nome || "(sem nome)",
            meta: [p.origemLabel || "Compra original", `parcela ${p.numero}`, `venc. ${dataBR(p.venc)}`].join(" · "),
            vals: [["Valor", money(p.valor)], ["Pago", money(Math.min(num(p.valorPago), num(p.valor)))], ["Situação", st[0], st[1]]] }; }} />
      ) : (
        <AnLista titulo="Meses do período" sub="toque em um mês (ou numa barra) para ver as parcelas" itens={meses.slice().reverse()} onAbrir={() => {}}
          render={(x) => ({ key: x.ym, a: null, nome: x.tit, meta: `${x.itens.length} parcela(s)`, vals: [["Previsto", money(x.previsto)], ["Realizado", money(x.pago), "pos"], ["%", x.previsto ? `${Math.round((x.pago / x.previsto) * 100)}%` : "—"]] })}
          rowClick={alterna} />
      )}
    </>
  );
}

/* ---------- investimentos por sociedade / criatório ---------- */
function AnInvest({ modo, animais, sel, alterna, estreito, money, privado, onAbrir, onVerLista }) {
  const [met, setMet] = useState("total");
  const [ordem, setOrdem] = useState("valor");
  const SEM = "Sem criatório informado";
  const grupos = useMemo(() => {
    const m = new Map();
    animais.forEach((a) => {
      const f = finance(a);
      const chaves = modo === "socio" ? [...new Set(sociosDe(a).map((s) => s.nome))] : [criatorioDe(a) || SEM];
      chaves.forEach((c) => { if (!m.has(c)) m.set(c, { key: c, name: c, tit: c, qtd: 0, total: 0, pago: 0, aberto: 0, itens: [] }); const o = m.get(c); o.qtd += 1; o.total += f.total; o.pago += f.pago; o.aberto += f.aberto; o.itens.push({ a, f }); });
    });
    return [...m.values()].map((o) => ({ ...o, value: o[met] })).sort((x, y) => y.value - x.value || lc(x.name).localeCompare(lc(y.name)));
  }, [animais, modo, met]);
  const g = sel ? grupos.find((x) => x.key === sel) : null;
  const unicos = animais.length, investTot = useMemo(() => animais.reduce((s, a) => s + finance(a).total, 0), [animais]);
  const itens = useMemo(() => {
    if (!g) return [];
    const l = g.itens.slice();
    if (ordem === "nome") l.sort((x, y) => lc(x.a.nome).localeCompare(lc(y.a.nome)));
    else if (ordem === "aberto") l.sort((x, y) => y.f.aberto - x.f.aberto);
    else if (ordem === "part") l.sort((x, y) => participacaoAtual(y.a) - participacaoAtual(x.a));
    else l.sort((x, y) => y.f.total - x.f.total);
    return l;
  }, [g, ordem]);
  const serie = modo === "socio" ? SERIE_ESMERALDA : SERIE_SALVIA;
  const metNome = { total: "Investido", pago: "Pago", aberto: "Em aberto" }[met];
  const k = (v) => (privado ? "•••" : `${(v / 1000).toFixed(0)}k`);
  const kk = (v) => (privado ? "•••" : v >= 1e6 ? `${(v / 1e6).toLocaleString("pt-BR", { maximumFractionDigits: 2 })} mi` : `${Math.round(v / 1000).toLocaleString("pt-BR")} mil`);
  const corta = (s) => (s.length > (estreito ? 13 : 22) ? s.slice(0, estreito ? 12 : 21) + "…" : s);
  return (
    <>
      <div className="an-kpis">
        <AnKpi k={modo === "socio" ? "Sócios no conjunto" : "Criatórios no conjunto"} v={grupos.filter((x) => x.key !== SEM).length} d={`${unicos} animal(is) único(s)`} />
        <AnKpi k="Investido nos animais do conjunto" v={<MoneyViva v={investTot} money={money} />} d={modo === "socio" ? "total sem dupla contagem" : "cada animal em um criatório"} />
        <AnKpi k={`Maior ${metNome.toLowerCase()}`} v={grupos[0] ? <MoneyViva v={grupos[0].value} money={money} /> : "—"} d={grupos[0] ? grupos[0].name : ""} onClick={grupos[0] ? () => alterna(grupos[0].key) : undefined} on={grupos[0] && sel === grupos[0].key} />
      </div>
      <div className="an-card">
        <div className="an-card-h"><span>{metNome} por {modo === "socio" ? "sócio" : "criatório"}</span>
          <span className="seg-group sm">{[["total", "Investido"], ["pago", "Pago"], ["aberto", "Em aberto"]].map(([m2, l]) => <button type="button" key={m2} className={`seg ${met === m2 ? "on" : ""}`} onClick={() => setMet(m2)}>{l}</button>)}</span>
        </div>
        {grupos.length > 0 ? (
          <div className="an-chart">
            <BarrasVivas horizontal dados={grupos} series={[{ key: "value", ...serie }]} altura={Math.max(200, grupos.length * (estreito ? 34 : 38) + 30)} chave={(x) => x.key} sel={sel}
              onEscolher={(x) => alterna(x.key)} eixoValor={k} eixoCat={corta} yLargura={estreito ? 96 : 150} maxBarra={22} rotulo={(x) => kk(x.value)}
              margem={{ left: 4, right: estreito ? 46 : 64, top: 4, bottom: 4 }}
              tip={(x) => [["Investido", money(x.total), serie.cor], ["Pago", money(x.pago)], ["Em aberto", money(x.aberto)], ["Animais", x.qtd]]} />
          </div>
        ) : <p className="muted small">Nenhum registro no conjunto filtrado.</p>}
        <p className="muted small an-nota">{modo === "socio" ? "Valores da SM associados a cada sócio. Um animal com vários sócios aparece em cada um — a soma entre sócios não é o total investido." : "Cada animal entra em um criatório só (sem dupla contagem)."}</p>
      </div>
      {g ? (
        <AnLista titulo={g.tit} sub={`${g.qtd} animal(is) · investido ${money(g.total)} · em aberto ${money(g.aberto)}`}
          itens={itens} ordem={ordem} setOrdem={setOrdem} ordens={[["valor", "Maior investimento"], ["aberto", "Maior saldo em aberto"], ["part", "Participação da SM"], ["nome", "Nome (A–Z)"]]}
          extra={<>{g.key !== SEM && <button type="button" className="btn btn-mini" onClick={() => onVerLista(g.key)}>Abrir em Animais</button>}<button type="button" className="btn btn-mini" onClick={() => alterna(g.key)}>Ver todos</button></>}
          onAbrir={onAbrir}
          render={({ a, f }) => ({ key: a.id, a, nome: a.nome || "(sem nome)", meta: [rgTxt(a), modo === "socio" ? criatorioDe(a) : sociosDe(a).map((s) => s.nome).join(", ")].filter(Boolean).join(" · "),
            vals: [["SM", pctTxt(participacaoAtual(a))], ["Investido", money(f.total)], ["Em aberto", money(f.aberto), f.aberto > 0 ? "" : "pos"]] })} />
      ) : (
        <AnLista titulo={modo === "socio" ? "Todos os sócios" : "Todos os criatórios"} sub="toque em um nome (ou numa barra) para ver os animais" itens={grupos} onAbrir={() => {}}
          render={(x) => ({ key: x.key, a: null, nome: x.name, meta: `${x.qtd} animal(is)`, vals: [["Investido", money(x.total)], ["Pago", money(x.pago), "pos"], ["Em aberto", money(x.aberto)]] })}
          rowClick={(x) => alterna(x)} />
      )}
    </>
  );
}

/* ---------- participação da SM ---------- */
function AnPart({ animais, sel, alterna, estreito, onAbrir }) {
  const [ordem, setOrdem] = useState("part");
  const grupos = useMemo(() => {
    const total = animais.length;
    return FAIXAS_PART_PAINEL.map(([name, fn]) => { const itens = animais.filter((a) => fn(participacaoAtual(a))); return { key: name, name, tit: `Participação ${name}`, value: itens.length, pct: total ? (itens.length / total) * 100 : 0, itens }; })
      .filter((x) => x.value > 0);
  }, [animais]);
  const g = sel ? grupos.find((x) => x.key === sel) : null;
  const itens = useMemo(() => {
    const l = (g ? g.itens : animais).slice();
    if (ordem === "nome") l.sort((x, y) => lc(x.nome).localeCompare(lc(y.nome)));
    else if (ordem === "idade") l.sort((x, y) => (mesesDe(x.nascimento) ?? 1e9) - (mesesDe(y.nascimento) ?? 1e9));
    else l.sort((x, y) => participacaoAtual(y) - participacaoAtual(x) || lc(x.nome).localeCompare(lc(y.nome)));
    return l;
  }, [g, animais, ordem]);
  const integral = animais.filter((a) => participacaoAtual(a) >= 100).length;
  const soc = animais.filter((a) => { const p = participacaoAtual(a); return p > 0 && p < 100; }).length;
  return (
    <>
      <div className="an-kpis">
        <AnKpi k="Animais no conjunto" v={animais.length} />
        <AnKpi k="100% da SM" v={integral} d={animais.length ? pctTxt((integral / animais.length) * 100) : ""} onClick={integral ? () => alterna("100%") : undefined} on={sel === "100%"} />
        <AnKpi k="Em sociedade" v={soc} d="participação entre 1% e 99%" />
      </div>
      <div className="an-card">
        <div className="an-card-h"><span>Animais por faixa de participação da SM</span></div>
        {grupos.length > 0 ? (
          <div className="an-chart">
            <BarrasVivas dados={grupos} series={[{ key: "value", ...SERIE_OURO }]} altura={estreito ? 220 : 280} chave={(x) => x.key} sel={sel} onEscolher={(x) => alterna(x.key)}
              contagem rotulosFixos maxBarra={64} yLargura={30} tip={(x) => [["Animais", x.value, "#B89A5E"], ["Do conjunto", pctTxt(x.pct)]]} />
          </div>
        ) : <p className="muted small">Nenhum animal no conjunto filtrado.</p>}
        {grupos.length > 0 && <AnFaixas dados={grupos} sel={sel} onSel={alterna} cor="#B89A5E" />}
      </div>
      <AnLista titulo={g ? g.tit : "Todos os animais do conjunto"} sub={g ? `${g.value} animal(is) · ${pctTxt(g.pct)}` : `${animais.length} animal(is) · toque em uma barra para filtrar`}
        itens={itens} ordem={ordem} setOrdem={setOrdem} ordens={[["part", "Maior participação"], ["idade", "Mais novos primeiro"], ["nome", "Nome (A–Z)"]]}
        extra={g ? <button type="button" className="btn btn-mini" onClick={() => alterna(g.key)}>Ver todos</button> : null} onAbrir={onAbrir}
        render={(a) => ({ key: a.id, a, nome: a.nome || "(sem nome)", meta: [rgTxt(a), sociosDe(a).length ? `sócios: ${sociosDe(a).map((s) => s.nome).join(", ")}` : "sem sócios"].filter(Boolean).join(" · "),
          vals: [["SM", pctTxt(participacaoAtual(a))], ["Idade", a.nascimento ? idadeTexto(a.nascimento) || "—" : "—"], ["Situação", ehAtivo(a) ? "Ativo" : "Inativo", ehAtivo(a) ? "pos" : "muted"]] })} />
    </>
  );
}

/* ---------- indicadores financeiros: quais registros compõem o valor ---------- */
const IND_CAMPO = { patrimonio: ["totalEstimado", "Patrimônio estimado"], total: ["total", "Total investido"], pago: ["pago", "Já pago"], aberto: ["aberto", "Saldo a pagar"], comissao: ["comPaga", "Comissões pagas"] };
function AnIndicador({ campo, base, sel, alterna, estreito, money, privado, onAbrir }) {
  const [ordem, setOrdem] = useState("valor");
  const [chave, nome] = IND_CAMPO[campo] || IND_CAMPO.total;
  // mesmo cálculo do cartão do Painel: soma de finance(a)[campo] nos registros filtrados
  const regs = useMemo(() => base.map((a) => { const f = finance(a); return { a, f, v: num(f[chave]) }; }), [base, chave]);
  const total = regs.reduce((s, r) => s + r.v, 0);
  const comValor = useMemo(() => regs.filter((r) => Math.abs(r.v) > 0.004).sort((x, y) => y.v - x.v), [regs]);
  const porTipo = useMemo(() => ["animal", "prenhez", "aspiracao", "pacote"].map((t) => { const l = comValor.filter((r) => r.a.tipo === t); const v = l.reduce((s, r) => s + r.v, 0); return { key: t, name: TIPO_NOME_PAINEL[t], value: v, qtd: l.length, pct: total ? (v / total) * 100 : 0 }; }).filter((x) => x.qtd), [comValor, total]);
  const lista = useMemo(() => {
    const l = (sel ? comValor.filter((r) => r.a.tipo === sel) : comValor).slice();
    if (ordem === "nome") l.sort((x, y) => lc(x.a.nome).localeCompare(lc(y.a.nome)));
    else if (ordem === "menor") l.sort((x, y) => x.v - y.v);
    return l;
  }, [comValor, sel, ordem]);
  const top = (sel ? comValor.filter((r) => r.a.tipo === sel) : comValor).slice(0, 10).map((r) => ({ key: r.a.id, name: r.a.nome || "(sem nome)", tit: r.a.nome || "(sem nome)", value: r.v, pct: total ? (r.v / total) * 100 : 0, a: r.a, tipo: r.a.tipo }));
  const k = (v) => (privado ? "•••" : `${(v / 1000).toFixed(0)}k`);
  const corta = (s) => (s.length > (estreito ? 13 : 24) ? s.slice(0, estreito ? 12 : 23) + "…" : s);
  const serie = campo === "pago" ? SERIE_ESMERALDA : campo === "aberto" ? SERIE_OURO : campo === "patrimonio" ? SERIE_ESMERALDA : SERIE_SALVIA;
  return (
    <>
      <div className="an-kpis">
        <AnKpi k={nome} v={<MoneyViva v={total} money={money} />} d="mesmo valor do cartão, com os filtros acima" />
        <AnKpi k="Registros que compõem" v={comValor.length} d={porTipo.map((t) => `${t.qtd} ${t.name.toLowerCase()}`).join(" · ") || "—"} />
        <AnKpi k="Maior contribuição" v={top[0] ? pctTxt(top[0].pct) : "—"} d={top[0] ? top[0].name : ""} onClick={top[0] ? () => onAbrir(top[0].a) : undefined} />
      </div>
      <div className="an-card">
        <div className="an-card-h"><span>Composição por tipo de registro</span></div>
        {porTipo.length > 0 ? <AnFaixas dados={porTipo} sel={sel} onSel={alterna} cor={serie.cor} fmtV={(x) => money(x.value)} /> : <p className="muted small">Nenhum registro com valor no conjunto filtrado.</p>}
      </div>
      {top.length > 0 && (
        <div className="an-card">
          <div className="an-card-h"><span>Maiores contribuições{sel ? ` · ${TIPO_NOME_PAINEL[sel]}` : ""}</span><small className="an-un">toque numa barra para abrir a ficha</small></div>
          <div className="an-chart">
            <BarrasVivas horizontal dados={top} series={[{ key: "value", ...serie }]} altura={Math.max(180, top.length * (estreito ? 32 : 36) + 30)} chave={(x) => x.key}
              onEscolher={(x) => onAbrir(x.a)} eixoValor={k} eixoCat={corta} yLargura={estreito ? 100 : 170} maxBarra={20} rotulo={(x) => pctTxt(x.pct)}
              margem={{ left: 4, right: 48, top: 4, bottom: 4 }} dica="Toque ou clique para abrir a ficha"
              tip={(x) => [[nome, money(x.value), serie.cor], ["Do total", pctTxt(x.pct)], ["Tipo", TIPO_UM_PAINEL[x.tipo] || x.tipo]]} />
          </div>
        </div>
      )}
      <AnLista titulo={sel ? `${TIPO_NOME_PAINEL[sel]} que compõem o valor` : "Todos os registros que compõem o valor"} sub={`${lista.length} registro(s)`}
        itens={lista} ordem={ordem} setOrdem={setOrdem} ordens={[["valor", "Maior valor"], ["menor", "Menor valor"], ["nome", "Nome (A–Z)"]]}
        extra={sel ? <button type="button" className="btn btn-mini" onClick={() => alterna(sel)}>Ver todos</button> : null} onAbrir={onAbrir}
        render={({ a, v, f }) => ({ key: a.id, a, nome: a.nome || "(sem nome)", meta: [TIPO_UM_PAINEL[a.tipo] || a.tipo, rgTxt(a), a.tipo === "animal" ? `SM ${pctTxt(participacaoAtual(a))}` : a.status].filter(Boolean).join(" · "),
          vals: campo === "comissao"
            ? [[nome, money(v)], ["Comissão prevista (SM)", money(f.com.total)], ["Pagamentos", comissaoNaCompra(a) ? `na compra${a.dataCompra ? ` (${dataBR(a.dataCompra)})` : ""}` : comissaoPagamentosDe(a).length]]
            : [[nome, money(v)], ["Do total", total ? pctTxt((v / total) * 100) : "—"]] })} />
    </>
  );
}

/* ------------------------------ ficha detalhe -------------------------- */
/* Trava a página de trás enquanto uma janela está aberta, sem impedir a rolagem
   dentro da janela. No iPhone, overflow:hidden no body não basta: fixamos o body
   na posição atual e devolvemos a rolagem exata ao fechar. */
let travasFundo = 0, travaY = 0;
function useTravaFundo() {
  useEffect(() => {
    const b = document.body;
    if (travasFundo++ === 0) {
      travaY = window.scrollY || window.pageYOffset || 0;
      b.style.position = "fixed"; b.style.top = `-${travaY}px`; b.style.left = "0"; b.style.right = "0"; b.style.width = "100%";
    }
    autoplay.suspender(true); holo.suspender(true);
    return () => {
      autoplay.suspender(false); holo.suspender(false);
      if (--travasFundo === 0) {
        b.style.position = ""; b.style.top = ""; b.style.left = ""; b.style.right = ""; b.style.width = "";
        window.scrollTo(0, travaY);
      }
    };
  }, []);
}

/* ============== REPRODUÇÃO: seção da ficha, páginas, folhas de ação e Banco de Embriões ============== */
const InfoR = ({ l, v }) => (v || v === 0 ? <div className="info"><span>{l}</span><b>{v}</b></div> : null);
const origemPrenhez = (p) => (p.loteOrigemId ? "banco" : origemDe(p) ? "aspiracao" : "compra");
const ORIGEM_PREN_TXT = { banco: "Banco de Embriões", aspiracao: "Aspiração da SM", compra: "Adquirida / direta" };

// janela de ação (abre por cima da ficha); Esc fecha só ela
function Folha({ eyebrow, titulo, sub, onClose, children, rodape }) {
  useTravaFundo();
  useEffect(() => {
    const h = (e) => { if (e.key === "Escape") { e.stopPropagation(); onClose(); } };
    window.addEventListener("keydown", h, true);
    return () => window.removeEventListener("keydown", h, true);
  }, [onClose]);
  return (
    <div className="modal-bg folha-bg" onClick={onClose}>
      <div className="modal folha" role="dialog" aria-modal="true" aria-label={titulo} onClick={(e) => e.stopPropagation()}>
        <div className="folha-h">{eyebrow && <div className="folha-eb">{eyebrow}</div>}<h2>{titulo}</h2>{sub && <p>{sub}</p>}
          <button className="x abs" onClick={onClose} aria-label="Fechar"><Ico n="fechar" size={18} /></button></div>
        <div className="folha-b">{children}</div>
        <div className="folha-f">{rodape}</div>
      </div>
    </div>
  );
}
function Passo({ v, set, min = 1, max = 99, rotulo }) {
  return (
    <div className="rp-step" role="group" aria-label={rotulo}>
      <button type="button" onClick={() => set(Math.max(min, v - 1))} disabled={v <= min} aria-label="Diminuir">−</button>
      <b>{v}</b>
      <button type="button" onClick={() => set(Math.min(max, v + 1))} disabled={v >= max} aria-label="Aumentar">+</button>
    </div>
  );
}
function CadeiaRepro({ itens }) {
  return (
    <div className="rp-cadeia">{itens.map((it, i) => (
      <React.Fragment key={i}>
        {i > 0 && <span className="rp-seta" aria-hidden="true">→</span>}
        {it.onClick
          ? <button type="button" className="rp-elo" onClick={it.onClick}><span>{it.rot} ↗</span><b>{it.nome}</b></button>
          : <div className={`rp-elo ${it.atual ? "atual" : ""} ${it.vazio ? "vazio" : ""}`}><span>{it.rot}</span><b>{it.nome}</b></div>}
      </React.Fragment>
    ))}</div>
  );
}
function BarraGestacao({ p }) {
  const prev = p.previsaoParto || previsaoEstimada(p);
  const g = diasEntre(p.dataTE, today());
  if (!p.dataTE || g == null || !prev) return null;
  const tot = Math.max(1, diasEntre(p.dataTE, prev) || (PR.gestacaoDias - idadeEmb(p)));
  const atras = diasEntre(prev, today()) > 0;
  return (
    <div className="rp-gest">
      <div className="rp-gest-t"><span>{Math.max(0, Math.min(g, tot))} de ~{tot} dias</span><b>parto {dataBR(prev)}</b></div>
      <div className="rp-gest-b"><i className={atras ? "late" : ""} style={{ width: `${Math.max(0, Math.min(100, (g / tot) * 100))}%` }} /></div>
    </div>
  );
}

/* ---------- vínculos entre registros reprodutivos (inclusive retroativos) ---------- */
const mesmoNome = (x, y) => !!x && !!y && chaveNome(x) === chaveNome(y);
const sociedadeTxt = (l) => (l || []).filter((s) => s && s.nome).map((s) => `${s.nome}${s.pct ? ` ${s.pct}%` : ""}`).join(" · ");
// confere, antes de ligar um animal já cadastrado a uma prenhez, o que impede e o que merece atenção
function conferirVinculoAnimal(p, an, ativos) {
  const bloq = [], avisos = [];
  if (!p || !an) return { bloq, avisos };
  if (an.origemId === p.id || (p.animaisIds || []).includes(an.id)) bloq.push(`${an.nome} já está ligado a esta prenhez.`);
  else if (an.origemId) { const o = (ativos || []).find((x) => x && x.id === an.origemId); bloq.push(`${an.nome} já consta como nascido de ${o ? rotuloReprod(o) : an.origemLabel || "outro registro"}. Desfaça esse vínculo na ficha do animal antes de ligar a outra prenhez.`); }
  if (qtdRest(p) < 1) bloq.push("Esta prenhez já tem todos os nascimentos registrados.");
  const pai = p.pai || p.touro;
  if (an.mae && p.doadora && !mesmoNome(an.mae, p.doadora)) avisos.push(`Mãe na ficha do animal: ${an.mae} · doadora da prenhez: ${p.doadora}.`);
  if (an.pai && pai && !mesmoNome(an.pai, pai)) avisos.push(`Pai na ficha do animal: ${an.pai} · touro da prenhez: ${pai}.`);
  if (an.sexo && p.sexagem && an.sexo !== p.sexagem) avisos.push(`Sexo do animal (${an.sexo}) diferente da sexagem da prenhez (${p.sexagem}).`);
  if (an.nascimento && p.dataTE && an.nascimento < p.dataTE) avisos.push(`O animal nasceu em ${dataBR(an.nascimento)}, antes da TE desta prenhez (${dataBR(p.dataTE)}).`);
  if (an.nascimento && p.dataParto && an.nascimento !== p.dataParto) avisos.push(`Data de parto na prenhez (${dataBR(p.dataParto)}) diferente do nascimento do animal (${dataBR(an.nascimento)}).`);
  return { bloq, avisos };
}
// conferência e opções do vínculo animal ↔ prenhez (o cadastro do animal só muda no que for marcado)
function PainelVinculoAnimal({ p, an, ativos, opc, setOpc }) {
  if (!p || !an) return null;
  const c = conferirVinculoAnimal(p, an, ativos);
  const pai = p.pai || p.touro;
  const marca = (k) => (e) => setOpc((o) => ({ ...o, [k]: e.target.checked }));
  const socP = sociedadeTxt(p.socios), socA = sociedadeTxt(an.socios);
  const pctP = participacaoAtual(p), pctA = participacaoAtual(an);
  return (
    <div className="rp-vincbox">
      <div className="rp-vinc-res">
        <div><span>Animal</span><b>{an.nome}</b><em>{[an.registro && rgdTxt(an.registro), an.sexo, an.nascimento && `nasc. ${dataBR(an.nascimento)}`, an.mae && `mãe ${an.mae}`, an.pai && `pai ${an.pai}`].filter(Boolean).join(" · ") || "sem dados de nascimento"}</em></div>
        <div><span>Prenhez</span><b>{p.doadora || "Doadora não informada"}{pai ? ` × ${pai}` : ""}</b><em>{[p.receptora && `receptora ${p.receptora}`, p.dataTE && `TE ${dataBR(p.dataTE)}`, p.ondeEsta].filter(Boolean).join(" · ") || "—"}</em></div>
      </div>
      {c.bloq.length > 0 && <div className="rp-conflito" role="alert"><b>Não é possível vincular</b>{c.bloq.map((t, i) => <div key={i} className="rp-conf-i"><span>{t}</span></div>)}</div>}
      {!c.bloq.length && c.avisos.length > 0 && <div className="rp-conflito" role="alert"><b>Confira antes de vincular</b>{c.avisos.map((t, i) => <div key={i} className="rp-conf-i"><span>{t}</span></div>)}
        <label className="rp-todos"><input type="checkbox" checked={!!opc.conferi} onChange={marca("conferi")} /> Conferi: este animal nasceu desta prenhez</label></div>}
      {!c.bloq.length && <>
        {(!an.mae && p.doadora) || (!an.pai && pai) ? <label className="rp-todos"><input type="checkbox" checked={!!opc.completarGen} onChange={marca("completarGen")} /> Preencher a genealogia que está vazia no animal com a da prenhez</label> : null}
        {!socA && socP ? <label className="rp-todos"><input type="checkbox" checked={!!opc.copiarSocios} onChange={marca("copiarSocios")} /> Copiar a sociedade da prenhez para o animal ({socP})</label>
          : socA && socP && socA !== socP ? <p className="muted small">Sociedade diferente — animal: {socA} · prenhez: {socP}. O cadastro do animal é mantido; ajuste na ficha se precisar.</p> : null}
        {pctA <= 0 && pctP > 0 ? <label className="rp-todos"><input type="checkbox" checked={!!opc.herdarPct} onChange={marca("herdarPct")} /> Registrar no animal a participação da SM na prenhez ({pctTxt(pctP)}) — sem lançar valor</label>
          : pctA > 0 && pctP > 0 && pctA !== pctP ? <p className="muted small">Participação da SM — animal: {pctTxt(pctA)} · prenhez: {pctTxt(pctP)}. O valor do animal é mantido.</p> : null}
        <p className="muted small">O animal mantém o cadastro dele (valores, parcelas e sociedade só mudam no que você marcar). A compra e as parcelas continuam na ficha da prenhez — nada é lançado duas vezes.</p>
      </>}
    </div>
  );
}
// lista pesquisável de prenhezes (para ligar a um animal ou a uma aspiração)
function ListaPrenhezes({ itens, sel, setSel, q, setQ, vazio }) {
  return (
    <>
      <label className="field wide"><span>Buscar prenhez</span><input value={q} onChange={(e) => setQ(e.target.value)} placeholder="doadora, touro ou receptora" /></label>
      <div className="rp-opcoes" role="listbox" aria-label="Prenhezes">
        {itens.map(({ x, s }) => { const sp = statusPrenhez(x); return (
          <button type="button" role="option" aria-selected={sel === x.id} key={x.id} className={`rp-opcao ${sel === x.id ? "on" : ""}`} onClick={() => setSel(x.id)}>
            <b>{x.doadora || "Doadora não informada"}{x.pai || x.touro ? ` × ${x.pai || x.touro}` : ""}</b>
            <span>{[x.receptora ? `Receptora ${x.receptora}` : "Receptora não informada", x.dataTE && `TE ${dataBR(x.dataTE)}`, x.ondeEsta, sp.txt].filter(Boolean).join(" · ")}</span>
            {s >= 2 && <i className="rp-compat">mesma doadora{s >= 3 ? " e touro" : ""}</i>}
          </button>); })}
        {itens.length === 0 && <p className="muted small">{vazio}</p>}
      </div>
    </>
  );
}
/* animal → prenhez de origem (vínculo retroativo, sem recriar o animal) */
function FolhaVincularOrigem({ an, ativos, onConfirm, onClose }) {
  const [q, setQ] = useState(""), [pid, setPid] = useState(""), [opc, setOpc] = useState({});
  const itens = (ativos || []).filter((x) => x && x.tipo === "prenhez" && x.origem !== "genealogia" && qtdRest(x) > 0 && !faseReprod(x).cancel)
    .map((x) => ({ x, s: (mesmoNome(x.doadora, an.mae) ? 2 : 0) + (mesmoNome(x.pai || x.touro, an.pai) ? 1 : 0) }))
    .filter(({ x }) => !q.trim() || chaveNome(`${x.doadora || ""} ${x.pai || x.touro || ""} ${x.receptora || ""} ${x.nome || ""}`).includes(chaveNome(q)))
    .sort((a, b) => b.s - a.s || (b.x.dataTE || "").localeCompare(a.x.dataTE || "")).slice(0, 40);
  const p = pid ? (ativos || []).find((x) => x && x.id === pid) : null;
  const c = conferirVinculoAnimal(p, an, ativos);
  const pode = p && !c.bloq.length && (!c.avisos.length || opc.conferi);
  return (
    <Folha eyebrow={an.nome} titulo="Vincular à prenhez de origem" sub="Informe de qual prenhez este animal nasceu. O cadastro do animal é mantido; a prenhez é concluída e passa a mostrar este nascimento." onClose={onClose}
      rodape={<><button className="btn btn-ghost" onClick={onClose}>Cancelar</button><button className="btn btn-gold" disabled={!pode} onClick={() => onConfirm({ pid, anId: an.id, ...opc })}>Vincular</button></>}>
      <ListaPrenhezes itens={itens} sel={pid} setSel={(v) => { setPid(v); setOpc({}); }} q={q} setQ={setQ} vazio="Nenhuma prenhez aguardando nascimento encontrada." />
      <PainelVinculoAnimal p={p} an={an} ativos={ativos} opc={opc} setOpc={setOpc} />
    </Folha>
  );
}
/* aspiração → prenhez já cadastrada (vínculo retroativo) */
function FolhaVincularPrenhez({ asp, ativos, onConfirm, onClose }) {
  const [q, setQ] = useState(""), [pid, setPid] = useState(""), [ok, setOk] = useState(false);
  const pai = asp.pai || asp.touro, dA = asp.dataAspiracao || asp.dataAsp || "";
  const itens = (ativos || []).filter((x) => x && x.tipo === "prenhez" && x.origem !== "genealogia" && !origemDe(x))
    .map((x) => ({ x, s: (mesmoNome(x.doadora, asp.doadora) ? 2 : 0) + (mesmoNome(x.pai || x.touro, pai) ? 1 : 0) }))
    .filter(({ x }) => !q.trim() || chaveNome(`${x.doadora || ""} ${x.pai || x.touro || ""} ${x.receptora || ""} ${x.nome || ""}`).includes(chaveNome(q)))
    .sort((a, b) => b.s - a.s || (b.x.dataTE || "").localeCompare(a.x.dataTE || "")).slice(0, 40);
  const p = pid ? (ativos || []).find((x) => x && x.id === pid) : null;
  const avisos = !p ? [] : [
    p.doadora && asp.doadora && !mesmoNome(p.doadora, asp.doadora) ? `Doadora da prenhez: ${p.doadora} · da aspiração: ${asp.doadora}.` : "",
    (p.pai || p.touro) && pai && !mesmoNome(p.pai || p.touro, pai) ? `Touro da prenhez: ${p.pai || p.touro} · da aspiração: ${pai}.` : "",
    p.dataTE && dA && p.dataTE < dA ? `A TE (${dataBR(p.dataTE)}) é anterior à aspiração (${dataBR(dA)}).` : "",
  ].filter(Boolean);
  const pode = p && (!avisos.length || ok);
  return (
    <Folha eyebrow={asp.doadora || asp.nome} titulo="Vincular prenhez existente" sub="Liga a esta aspiração uma prenhez que já está cadastrada. Nenhum registro é criado ou duplicado; valores e parcelas continuam onde estão." onClose={onClose}
      rodape={<><button className="btn btn-ghost" onClick={onClose}>Cancelar</button><button className="btn btn-gold" disabled={!pode} onClick={() => onConfirm({ pid, aspId: asp.id })}>Vincular</button></>}>
      <ListaPrenhezes itens={itens} sel={pid} setSel={(v) => { setPid(v); setOk(false); }} q={q} setQ={setQ} vazio="Nenhuma prenhez sem aspiração de origem encontrada." />
      {avisos.length > 0 && <div className="rp-conflito" role="alert"><b>Confira antes de vincular</b>{avisos.map((t, i) => <div key={i} className="rp-conf-i"><span>{t}</span></div>)}
        <label className="rp-todos"><input type="checkbox" checked={ok} onChange={(e) => setOk(e.target.checked)} /> Conferi: esta prenhez veio desta aspiração</label></div>}
    </Folha>
  );
}
/* ficha do animal: origem reprodutiva (aspiração → embrião → prenhez → animal) e investimento de origem */
const InfoLink = ({ l, v, onClick }) => (v ? <div className="info"><span>{l}</span>{onClick ? <button type="button" className="rp-infolink" onClick={onClick}>{v} ↗</button> : <b>{v}</b>}</div> : null);
function SecaoOrigem({ a, ativos, embrioes, onAbrir, onIrLote, onAcao }) {
  const org = a.origemId ? (ativos || []).find((x) => x && x.id === a.origemId) : null;
  if (!org) return (
    <div className="fsec rp-sec rp-orig" id="fx-origem"><div className="fsec-h">Origem reprodutiva</div>
      <p className="muted small">{a.origemLabel ? `Origem informada: ${a.origemLabel} (registro não encontrado no sistema). ` : "Não ligada a uma prenhez do sistema. "}
        <button type="button" className="rp-link" onClick={() => onAcao("vincOrigem", a)}>Vincular à prenhez de origem</button></p>
    </div>);
  const pren = org.tipo === "prenhez" ? org : null;
  const asp = pren ? (origemDe(pren) ? (ativos || []).find((x) => x && x.id === origemDe(pren)) : null) : org.tipo === "aspiracao" ? org : null;
  const emb = pren && pren.embriaoId ? (embrioes || []).find((u) => u && u.id === pren.embriaoId) : null;
  const acha = (nm) => (nm ? (ativos || []).find((x) => x && x.tipo === "animal" && mesmoNome(x.nome, nm) && x.origem !== "genealogia") || (ativos || []).find((x) => x && x.tipo === "animal" && mesmoNome(x.nome, nm)) : null);
  const mae = a.mae || (pren || asp || {}).doadora, pai = a.pai || (pren || asp || {}).pai || (pren || asp || {}).touro;
  const doa = acha(mae), tou = acha(pai);
  const fin = pren ? finance(pren) : asp ? finance(asp) : null;
  const src = pren || asp;
  const socS = sociedadeTxt(src && src.socios), socA = sociedadeTxt(a.socios);
  return (
    <div className="fsec rp-sec rp-orig" id="fx-origem"><div className="fsec-h">Origem reprodutiva</div>
      <div className="info-grid">
        <InfoLink l="Doadora" v={mae} onClick={doa ? () => onAbrir(doa) : null} />
        <InfoLink l="Touro" v={pai} onClick={tou ? () => onAbrir(tou) : null} />
        <InfoLink l="Aspiração de origem" v={asp ? `${(asp.dataAspiracao || asp.dataAsp) ? dataBR(asp.dataAspiracao || asp.dataAsp) + " · " : ""}${asp.doadora || asp.nome}` : ""} onClick={asp ? () => onAbrir(asp) : null} />
        <InfoLink l="Embrião" v={emb ? `${emb.cod} (congelado)` : pren && pren.loteOrigemId ? "do Banco de Embriões" : ""} onClick={emb ? () => onIrLote(emb.id) : null} />
        <InfoLink l="Prenhez de origem" v={pren ? `${pren.receptora ? `Receptora ${pren.receptora}` : "Receptora não informada"}${pren.dataTE ? ` · TE ${dataBR(pren.dataTE)}` : ""}` : ""} onClick={pren ? () => onAbrir(pren) : null} />
        <InfoLink l="Data de nascimento" v={a.nascimento ? dataBR(a.nascimento) : ""} />
        <InfoLink l="Criatório responsável" v={a.ondeEsta} />
      </div>
      {src && (fin.cota > 0 || src.leilao || socS || participacaoAtual(src) > 0) && <>
        <div className="rp-sub">Investimento de origem <em className="muted small">· registrado na ficha {pren ? "da prenhez" : "da aspiração"}</em></div>
        <div className="info-grid">
          <InfoR l="Valor da compra" v={fin.cota > 0 ? fmt(fin.cota) : ""} />
          <InfoR l="Pago / em aberto" v={fin.cota > 0 ? `${fmt(fin.pago || 0)} · ${fmt(Math.max(0, fin.aberto || 0))}` : ""} />
          <InfoR l="Participação da SM" v={participacaoAtual(src) > 0 ? pctTxt(participacaoAtual(src)) : ""} />
          <InfoR l="Leilão de origem" v={src.leilao} />
          <InfoR l="Sociedade" v={socS} />
        </div>
        <p className="muted small">Compra e parcelas ficam na ficha {pren ? "da prenhez" : "da aspiração"} e não são lançadas de novo no animal.{socA && socS && socA !== socS ? ` A sociedade do animal (${socA}) é diferente da registrada na origem.` : ""}</p>
      </>}
      <button type="button" className="rp-link" onClick={() => onAcao("desvOrigem", a)}>Desfazer vínculo de origem</button>
    </div>
  );
}

/* seção "Reprodução" dentro da ficha da prenhez / aspiração */
function SecaoRepro({ a, ativos, embrioes, onAbrir, onIrLote, onAcao }) {
  if (a.tipo === "prenhez") {
    const f = faseReprod(a);
    const asp = origemDe(a) ? (ativos || []).find((x) => x && x.id === origemDe(a)) : null;
    const lote = a.loteOrigemId ? ((a.embriaoId && (embrioes || []).find((l) => l && l.id === a.embriaoId)) || (embrioes || []).find((l) => l && grupoDe(l) === a.loteOrigemId)) : null;
    const filhos = (ativos || []).filter((x) => x && x.tipo === "animal" && x.origemId === a.id);
    const itens = [];
    const doaL = lote && lote.doadoraId ? (ativos || []).find((x) => x && x.id === lote.doadoraId) : null;
    if (doaL) itens.push({ rot: "Doadora", nome: doaL.nome, onClick: () => onAbrir(doaL) });
    if (asp) itens.push({ rot: "Aspiração", nome: `${(asp.dataAspiracao || asp.dataAsp) ? dataBR((asp.dataAspiracao || asp.dataAsp)) + " · " : ""}${asp.doadora || asp.nome}`, onClick: () => onAbrir(asp) });
    else if (!lote) itens.push({ rot: "Origem", nome: a.leilao ? `Compra · ${a.leilao}` : (a.origemLabel || "Cadastro direto") });
    if (lote) itens.push({ rot: "Banco", nome: a.embriaoId ? `Embrião ${lote.cod}` : `Cadastro ${codLote(lote)}`, onClick: () => onIrLote(a.embriaoId ? lote.id : grupoDe(lote)) });
    itens.push({ rot: "Esta prenhez", nome: a.receptora ? `Receptora ${a.receptora}` : "Receptora não informada", atual: true });
    if (filhos.length) filhos.forEach((x) => itens.push({ rot: "Animal", nome: x.nome || "animal", onClick: () => onAbrir(x) }));
    else itens.push({ rot: "Animal", nome: f.k === "enc" ? "não houve" : "após o nascimento", vazio: true });
    const prevSug = !a.previsaoParto ? previsaoEstimada(a) : "";
    const diagTxt = a.diagnostico === "positivo" || a.dataConfirmacao ? <>positivo{a.dataConfirmacao ? " · " + dataBR(a.dataConfirmacao) : ""} <TagOrigem o={a.dataConfirmacaoOrigem || (a.diagnostico === "positivo" ? "confirmada" : "")} /></>
      : a.diagnostico === "negativo" ? `negativo${a.dataDiagnostico ? " · " + dataBR(a.dataDiagnostico) : ""}`
      : diagEstimado(a) ? `não informado · estimado ${dataBR(diagEstimado(a))}` : "não informado (opcional)";
    return (
      <div className="fsec rp-sec" id="fx-repro"><div className="fsec-h">Reprodução</div>
        <div className="rp-linha">{(() => { const sp = statusPrenhez(a); return <Badge tone={sp.tone}>{sp.grupo === "concluido" ? "✓ " : ""}{sp.txt}</Badge>; })()}{qtdTotal(a) > 1 && <Badge tone="gold">Ficha com {qtdTotal(a)} prenhezes · restam {qtdRest(a)}</Badge>}</div>
        <CadeiaRepro itens={itens} />
        <div className="info-grid">
          <InfoR l="Receptora" v={a.receptora} />
          <InfoR l="Data da TE" v={a.dataTE ? <>{dataBR(a.dataTE)} <TagOrigem o={a.dataTEOrigem || ""} /></> : ""} />
          <InfoR l="Embrião" v={lote ? `Congelado · ${a.embriaoId ? lote.cod : "cadastro " + codLote(lote)}` : asp ? "Fresco" : ""} />
          <InfoR l="Diagnóstico" v={diagTxt} />
          <InfoR l="Sexagem" v={a.sexagem} />
          <InfoR l="Previsão de parto" v={a.previsaoParto ? <>{dataBR(a.previsaoParto)} <TagOrigem o={origemPrev(a)} /></> : prevSug ? <>{dataBR(prevSug)} <TagOrigem o="estimada" /></> : ""} />
          <InfoR l="Data do parto" v={a.dataParto ? dataBR(a.dataParto) : ""} />
          <InfoR l="Perda gestacional" v={a.perda ? `${dataBR(a.perda.data)} · ${a.perda.motivo}` : ""} />
        </div>
        {(f.k === "conf" || f.k === "parto") && <BarraGestacao p={a} />}
        {onAcao && <div className="rp-acoes-l">
          {qtdRest(a) > 0 && !f.cancel && <button type="button" className="rp-link" onClick={() => onAcao("nascVinc", a)}>Vincular animal já cadastrado</button>}
          {asp && <button type="button" className="rp-link" onClick={() => onAcao("desvAsp", a)}>Desfazer vínculo com a aspiração</button>}
        </div>}
        <div className="rp-sub">Linha do tempo</div>
        <LinhaTempo eventos={linhaTempoPrenhez(a, ativos, embrioes)} onAbrir={onAbrir} onIrLote={onIrLote} />
      </div>
    );
  }
  if (a.tipo !== "aspiracao") return null;
  const D = dadosAsp(a, ativos, embrioes);
  const fun = [["Oócitos", D.oocitos], ["Embriões produzidos", D.E || 0], ["Transferidos", D.transf], ["Prenhezes confirmadas", D.conf], ["Nascidos", D.nasc]];
  const topo = Math.max(1, D.oocitos, D.E || 0);
  return (
    <div className="fsec rp-sec" id="fx-repro"><div className="fsec-h">Reprodução</div>
      <div className="rp-linha"><Badge tone={D.st[1]}>{D.st[0]}</Badge>{D.prox && <span className="muted small">{D.prox}</span>}</div>
      {D.ps.length === 0 && (a.dataConfirmacao || a.previsaoParto || a.dataTE) && <div className="info-grid">
        {a.dataAspiracaoOrigem === "estimada" && <InfoR l="Data da aspiração" v={<>{dataBR(a.dataAspiracao)} <TagOrigem o="estimada" /></>} />}
        <InfoR l="Transferência do embrião" v={a.dataTE ? <>{dataBR(a.dataTE)} <TagOrigem o={a.dataTEOrigem || "informada"} /></> : ""} />
        <InfoR l="Diagnóstico positivo" v={a.dataConfirmacao ? <>{dataBR(a.dataConfirmacao)} <TagOrigem o={a.dataConfirmacaoOrigem || "informada"} /></> : diagEstimado(a) ? <>não informado · estimado {dataBR(diagEstimado(a))}</> : ""} />
        <InfoR l="Previsão de parto" v={a.previsaoParto ? <>{dataBR(a.previsaoParto)} <TagOrigem o={origemPrev(a)} /></> : previsaoEstimada(a) ? <>{dataBR(previsaoEstimada(a))} <TagOrigem o="estimada" /></> : ""} />
      </div>}
      {D.E == null ? <div className="aviso">Resultado do laboratório ainda não lançado. Use “Editar” e informe oócitos coletados e embriões produzidos.</div> : (
        <>
          <div className="rp-funil">{fun.map(([l, v]) => (
            <div className="rp-fl" key={l}><span>{l}</span><span className="rp-fl-b"><i style={{ width: `${(v / topo) * 100}%` }} /></span><b>{v}</b></div>
          ))}</div>
          <p className="muted small">Destino dos {D.E} embriões: {D.transf} transferido(s) · {D.congelados} congelado(s){D.lotes.length ? ` (saldo atual no banco: ${D.saldoBanco})` : ""} · {D.disp} a transferir.
            {D.manual && (num(a.embrioesTransf) || num(a.prenhezesConf)) ? " Números informados manualmente na ficha (ainda não há prenhezes vinculadas)." : ""}</p>
          <div className="rp-ind">
            <div><span>Aproveitamento</span><b>{D.oocitos ? Math.round((D.E / D.oocitos) * 100) + "%" : "—"}</b><small>embriões ÷ oócitos</small></div>
            <div><span>Taxa de prenhez</span><b>{D.diag ? Math.round((D.conf / D.diag) * 100) + "%" : "—"}</b><small>confirmadas ÷ diagnosticadas</small></div>
          </div>
        </>
      )}
      <div className="rp-sub">Prenhezes geradas ({D.ps.length})</div>
      {D.ps.length ? D.ps.map((p) => { const f = statusPrenhez(p); return (
        <button type="button" className="rp-prow" key={p.id} onClick={() => onAbrir(p)}>
          <span><b>{p.receptora ? `Receptora ${p.receptora}` : p.nome}</b><small>{p.dataTE ? `TE ${dataBR(p.dataTE)}` : ""}{p.loteOrigemId ? " · embrião congelado" : ""}
            {p.dataConfirmacao ? <> · diag. positivo {dataBR(p.dataConfirmacao)} <TagOrigem o={p.dataConfirmacaoOrigem || (p.diagnostico === "positivo" ? "confirmada" : "")} /></> : diagEstimado(p) && !p.dataParto && faseReprod(p).k === "diag" ? <> · diag. {dataBR(diagEstimado(p))} <TagOrigem o="estimada" /></> : null}
            {p.dataParto ? <> · nasceu {dataBR(p.dataParto)}</> : (p.previsaoParto || previsaoEstimada(p)) && faseReprod(p).k !== "enc" ? <> · parto prev. {dataBR(p.previsaoParto || previsaoEstimada(p))} <TagOrigem o={p.previsaoParto ? origemPrev(p) : "estimada"} /></> : null}</small></span>
          <Badge tone={f.tone}>{f.txt}</Badge>
        </button>); }) : <p className="muted small">Nenhuma prenhez vinculada ainda. Use “Gerar prenhez” ou vincule uma já cadastrada.</p>}
      {onAcao && <button type="button" className="rp-link" onClick={() => onAcao("vincPren", a)}>Vincular prenhez existente</button>}
      {D.lotes.length > 0 && <>
        <div className="rp-sub">No Banco de Embriões</div>
        {[...new Set(D.lotes.map(grupoDe))].map((gid) => { const g = doGrupo(D.lotes, gid), l = g[0]; return (
          <button type="button" className="rp-prow" key={gid} onClick={() => onIrLote(gid)}>
            <span><b>{g.length} embrião(ões) · cadastro {codLote(l)}</b><small>{[l.propriedade, l.local].filter(Boolean).join(" · ") || "local não informado"}</small></span><Badge tone="green">{g.filter(noEstoque).length} em estoque</Badge>
          </button>); })}
      </>}
      <div className="rp-sub">Linha do tempo</div>
      <LinhaTempo eventos={linhaTempoAsp(a, ativos, embrioes)} onAbrir={onAbrir} onIrLote={onIrLote} />
    </div>
  );
}

/* ---------- situação dos registros reprodutivos (calculada pelos fatos e gravada em statusAuto) ---------- */
// grupos: pendente · andamento · concluido · sem (encerrada sem sucesso)   |   cor: COR_GRUPO[grupo]   |   atraso: parto previsto já passou
function statusPrenhez(p) {
  const f = faseReprod(p), nasc = qtdConvertidos(p);
  const R = (txt, tone, grupo, extra) => ({ txt, tone, grupo, cor: COR_GRUPO[grupo], destaque: COR_GRUPO[grupo], ...(extra || {}) });
  if (f.cancel) return R("Cancelada", "red", "sem", { sub: "cancel", motivo: "registro cancelado" });
  if (f.k === "enc") {
    if (nasc > 0) return R(nasc > 1 ? `Nascimentos registrados (${nasc})` : "Nascimento registrado", "green", "concluido", { sub: "nasc" });
    if (f.txt === "Vendida") return R("Vendida", "green", "concluido", { sub: "vend" });
    if (f.txt === "Sem prenhez") return R("Sem prenhez", "red", "sem", { sub: "zero", motivo: "quantidade 0 (não deu prenhez)" });
    if (f.txt === "Perda gestacional") return R("Perda gestacional", "red", "sem", { sub: "perda", motivo: "perda gestacional" });
    if (f.txt === "Não confirmada") return R("Diagnóstico negativo", "red", "sem", { sub: "neg", motivo: "diagnóstico negativo" });
    if (f.txt === "Encerrada") return R("Encerrada sem nascimento", "red", "sem", { sub: "enc" });
    return R(f.txt, "green", "concluido", { sub: "conc" });   // "Concluída"/"Parida" informados no cadastro
  }
  if (f.k === "diag") return R(f.txt, "amber", "pendente", { cor: COR_GRUPO.andamento, destaque: COR_GRUPO.andamento });   // TE feita: já aguarda resultado
  if (nasc > 0) return R(`${f.txt} · ${nasc} nascido(s)`, f.tone, "andamento");
  return R(f.txt, f.tone, "andamento", { atraso: f.d != null && f.d < 0 });
}
// inativar não é esconder: a visualização padrão mostra TODOS os registros (ativos e inativos, cada um com a sua cor);
// "Inativos" reúne os concluídos (verde) e os encerrados sem sucesso (vermelho) — como nos Animais
const ESCOPOS = [["todos", "Todos"], ["ativos", "Ativos"], ["inativos", "Inativos"]];
const ABAS_SIT = {
  ativos: (tipo) => (tipo === "pren" ? [["todos", "Todas as ativas"], ["pendente", "Aguardando diagnóstico"], ["andamento", "Em gestação"]] : [["todos", "Todas as ativas"], ["pendente", "A realizar"], ["andamento", "Aguardando resultado"]]),
  inativos: (tipo) => (tipo === "pren" ? [["todos", "Todos os inativos"], ["nasc", "Nascimento registrado"], ["vend", "Vendidas / outras"], ["perda", "Perda gestacional"], ["neg", "Diagnóstico negativo"], ["zero", "Sem prenhez"], ["cancel", "Canceladas"], ["enc", "Outros encerramentos"]]
    : [["todos", "Todos os inativos"], ["concluido", "Concluídas"], ["semg", "Encerradas sem sucesso"]]),
  todos: () => [],
};
const grupoSem = (g) => g === "sem" || g === "cancelado";
const grupoAtivoEsc = (e) => e === "ativos" || e === "todos";
const ESC_TXT_F = { ativos: "ativa ", inativos: "inativa " };
const noEscopo = (x, e) => (e === "todos" ? true : e === "inativos" ? !grupoAtivo(x.grupo) : grupoAtivo(x.grupo));
const naAba = (x, v) => (v === "todos" ? true : v === "pendente" || v === "andamento" || v === "concluido" ? x.grupo === v : v === "semg" ? grupoSem(x.grupo) : v === "vend" ? x.grupo === "concluido" && x.sub !== "nasc" : x.sub === v);
function FiltroSituacao({ itens, escopo, setEscopo, valor, setValor, tipo }) {
  const doEsc = (e) => itens.filter((x) => noEscopo(x, e));
  const base = doEsc(escopo);
  const abas = ABAS_SIT[escopo](tipo).filter(([k]) => k === "todos" || k === valor || base.some((x) => naAba(x, k)));
  return (
    <div className="rp-sitbar">
      <div className="seg-group rp-escopo" role="tablist" aria-label="Situação: todos, ativos ou inativos">{ESCOPOS.map(([k, l]) => (
        <button key={k} type="button" role="tab" aria-selected={escopo === k} className={`seg ${escopo === k ? "on" : ""}`} onClick={() => { setEscopo(k); setValor("todos"); }}><i className={`rp-dot e-${k}`} aria-hidden="true" />{l} <b>{doEsc(k).length}</b></button>))}</div>
      {abas.length > 1 && <div className="rp-tabs" role="tablist" aria-label="Detalhe da situação">{abas.map(([k, l]) => (
        <button key={k} type="button" role="tab" aria-selected={valor === k} className={valor === k ? "on" : ""} onClick={() => setValor(k)}>{l}<b>{base.filter((x) => naAba(x, k)).length}</b></button>))}</div>}
    </div>
  );
}
const filtraSituacao = (lista, escopo, valor) => lista.filter((x) => noEscopo(x, escopo) && naAba(x, valor));

/* ---------- linha do tempo: só eventos com registro que os comprove ---------- */
// cada evento: { data, titulo, desc, futuro, links: [{ txt, abrir | lote }] }
function ordenaEventos(ev) {
  let ult = "";
  const k = ev.map((e, i) => { if (e.data) ult = e.data; return { e, i, chave: e.data || ult }; });
  return k.sort((a, b) => a.chave.localeCompare(b.chave) || a.i - b.i).map((x) => x.e);
}
function eventoCadastro(r) {
  const h = (r.historico || []).find((x) => x && /cadastro criado/i.test(x.tipo || ""));
  return h ? { data: h.data, titulo: "Cadastro no sistema", desc: h.responsavel ? `por ${h.responsavel}` : "" } : null;
}
function linhaTempoAsp(a, ativos, embrioes) {
  const D = dadosAsp(a, ativos, embrioes), hoje = today(), ev = [];
  const cad = eventoCadastro(a); if (cad) ev.push(cad);
  const dA = a.dataAspiracao || a.dataAsp;
  if (dA) ev.push({ data: dA, titulo: dA > hoje ? "Aspiração prevista" : "Aspiração", futuro: dA > hoje, desc: [a.ondeEsta, a.leilao && `leilão ${a.leilao}`].filter(Boolean).join(" · ") });
  if (D.E != null) ev.push({ data: "", titulo: "Resultado do laboratório", desc: `${D.oocitos || 0} oócito(s) · ${D.E} embrião(ões) produzido(s)`, semData: true });
  // congelamentos e outras saídas do Banco (por cadastro de embriões)
  const porCad = {}; D.lotes.forEach((u) => { const g = grupoDe(u); (porCad[g] || (porCad[g] = [])).push(u); });
  Object.entries(porCad).forEach(([gid, us]) => {
    const ent = us.flatMap((u) => (u.movs || []).filter((m) => m && m.tipo === "entrada")).sort((x, y) => (x.data || "").localeCompare(y.data || ""))[0];
    ev.push({ data: (ent && ent.data) || us[0].dataCongelamento || "", titulo: "Embriões congelados", desc: `${us.length} embrião(ões) no Banco · cadastro ${codLote(us[0])}`, links: [{ txt: `Abrir no Banco`, lote: gid }] });
    const saidas = {};
    us.forEach((u) => (u.movs || []).filter((m) => m && ["venda", "terceiro", "descarte"].includes(m.tipo)).forEach((m) => { const k = (m.grupo || m.id) + m.tipo; (saidas[k] || (saidas[k] = { m, q: 0 })).q += Math.round(num(m.qtd)); }));
    Object.values(saidas).forEach(({ m, q }) => ev.push({ data: m.data, titulo: `${(MOV_TIPOS[m.tipo] || [m.tipo])[0]} de embrião congelado`, desc: `${q} embrião(ões)${m.ref ? ` · ${m.ref}` : ""}`, links: [{ txt: "Abrir no Banco", lote: gid }] }));
  });
  // transferências (frescas e com embrião do banco), agrupadas por data
  const porTE = {}; D.ps.forEach((p) => { const k = p.dataTE || ""; (porTE[k] || (porTE[k] = [])).push(p); });
  Object.entries(porTE).forEach(([dt, ps]) => {
    const cong = ps.filter((p) => p.loteOrigemId).length;
    ev.push({ data: dt, titulo: "Transferência de embriões", semData: !dt, desc: `${ps.reduce((s, p) => s + qtdTotal(p), 0)} receptora(s)${cong ? ` · ${cong} com embrião congelado` : ""}`, links: ps.map((p) => ({ txt: p.receptora ? `Receptora ${p.receptora}` : p.nome, abrir: p })) });
  });
  ev.push(...eventosDiagENasc(D.ps, ativos, a));
  return ordenaEventos(ev);
}
function eventosDiagENasc(ps, ativos, extraOrigem) {
  const ev = [];
  const diag = {};
  ps.forEach((p) => {
    const pos = p.diagnostico === "positivo" || !!p.dataConfirmacao, neg = p.diagnostico === "negativo";
    if (!pos && !neg) return;
    const dt = (pos ? p.dataConfirmacao || p.dataDiagnostico : p.dataDiagnostico) || "";
    const est = pos && p.dataConfirmacaoOrigem === "estimada" && p.diagnostico !== "positivo"; const k = dt + (pos ? "+" : "-") + (est ? "e" : ""); (diag[k] || (diag[k] = { dt, pos, est, ps: [] })).ps.push(p);
  });
  Object.values(diag).forEach(({ dt, pos, est, ps: l }) => ev.push({ data: dt, semData: !dt, futuro: est && dt > today(), titulo: est ? "Diagnóstico positivo (estimado)" : pos ? "Prenhez confirmada" : "Diagnóstico negativo", desc: `${l.length} receptora(s)`, links: l.map((p) => ({ txt: p.receptora ? `Receptora ${p.receptora}` : p.nome, abrir: p })) }));
  ps.filter((p) => p.perda && p.perda.data).forEach((p) => ev.push({ data: p.perda.data, titulo: "Perda gestacional", desc: p.perda.motivo || "", links: [{ txt: p.receptora ? `Receptora ${p.receptora}` : p.nome, abrir: p }] }));
  const ids = new Set(ps.map((p) => p.id)); if (extraOrigem) ids.add(extraOrigem.id);
  (ativos || []).filter((x) => x && x.tipo === "animal" && ids.has(x.origemId)).forEach((an) => ev.push({ data: an.nascimento || "", semData: !an.nascimento, titulo: "Nascimento", desc: [an.sexo, an.registro && rgdTxt(an.registro)].filter(Boolean).join(" · "), links: [{ txt: an.nome || "animal", abrir: an }] }));
  return ev;
}
function linhaTempoPrenhez(p, ativos, embrioes) {
  const ev = [], hoje = today();
  const cad = eventoCadastro(p); if (cad) ev.push(cad);
  const asp = origemDe(p) ? (ativos || []).find((x) => x && x.id === origemDe(p)) : null;
  const emb = p.embriaoId ? (embrioes || []).find((u) => u && u.id === p.embriaoId) : null;
  if (asp) ev.push({ data: asp.dataAspiracao || asp.dataAsp || "", semData: !(asp.dataAspiracao || asp.dataAsp), titulo: "Aspiração de origem", desc: asp.doadora || asp.nome, links: [{ txt: "Abrir aspiração", abrir: asp }] });
  const dCong = emb ? emb.dataCongelamento || ((emb.movs || []).find((m) => m && m.tipo === "entrada") || {}).data || "" : "";
  if (p.loteOrigemId) ev.push({ data: dCong, semData: !dCong, titulo: "Embrião congelado", desc: emb ? `Embrião ${emb.cod}` : "do Banco de Embriões", links: [{ txt: "Abrir no Banco", lote: emb ? emb.id : p.loteOrigemId }] });
  if (p.dataTE) ev.push({ data: p.dataTE, titulo: p.dataTEOrigem === "estimada" ? "Transferência de embrião (estimada)" : "Transferência de embrião", futuro: p.dataTEOrigem === "estimada" && p.dataTE > today(), desc: p.receptora ? `Receptora ${p.receptora}` : "" });
  ev.push(...eventosDiagENasc([p], ativos, null).map((e) => ({ ...e, links: e.titulo === "Nascimento" ? e.links : [] })));
  if (qtdConvertidos(p) === 0 && !p.perda && p.diagnostico !== "negativo") {
    const prev = p.previsaoParto || previsaoEstimada(p);
    if (prev && prev >= hoje) ev.push({ data: prev, titulo: p.previsaoParto ? "Parto previsto" : "Parto previsto (sugerido)", futuro: true, desc: "" });
  }
  if (lc(p.status).includes("cancel")) ev.push({ data: "", semData: true, titulo: "Cancelada", desc: "registro marcado como cancelado" });
  return ordenaEventos(ev);
}
function LinhaTempo({ eventos, onAbrir, onIrLote }) {
  if (!eventos.length) return <p className="muted small">Ainda não há eventos com data registrada.</p>;
  return (
    <ol className="rp-tl rp-tl-reg">{eventos.map((e, i) => (
      <li key={i} className={e.futuro ? "futuro" : e.titulo === "Nascimento" || e.titulo === "Prenhez confirmada" ? "prod" : /Perda|negativo|Cancel|Descarte/.test(e.titulo) ? "saida" : ""}>
        <div className="rp-tl-h"><b>{e.data ? dataBR(e.data) : "sem data"}</b> — {e.titulo}{e.futuro && <span className="muted"> · previsão</span>}</div>
        {e.desc && <div className="muted small">{e.desc}</div>}
        {e.links && e.links.length > 0 && <div className="rp-tl-links">{e.links.slice(0, 40).map((l, j) => (
          <button type="button" key={j} onClick={() => (l.lote ? onIrLote(l.lote) : onAbrir(l.abrir))}>{l.txt} ↗</button>))}{e.links.length > 40 && <span className="muted small">+{e.links.length - 40}</span>}</div>}
      </li>))}</ol>
  );
}

/* ---------------- pacotes na listagem: um card por pacote ---------------- */
// junta as doadoras de um mesmo pacote num único item, na posição da primeira que aparece na lista filtrada
function agrupaPacotes(lst, rec) {
  const vistos = new Set(), out = [];
  lst.forEach((it) => { const r = rec(it); if (r && r.pacoteId) { if (vistos.has(r.pacoteId)) return; vistos.add(r.pacoteId); out.push({ pacoteId: r.pacoteId, it }); } else out.push({ it }); });
  return out;
}
function CardPacote({ pacoteId, ativos, embrioes, onAbrir, desab }) {
  const pac = (ativos || []).find((x) => x && x.id === pacoteId);
  const filhos = doPacote(ativos, pacoteId);
  const sit = (x) => { if (x.tipo === "prenhez") return statusPrenhez(x); const D = dadosAsp(x, ativos, embrioes); return { txt: D.st[0], tone: D.st[1], grupo: D.grupo }; };
  const gs = filhos.map((x) => sit(x).grupo);
  const gPac = gs.some((g) => g === "andamento") ? "andamento" : gs.some((g) => g === "pendente") ? "pendente" : gs.some((g) => g === "concluido") ? "concluido" : gs.length ? "sem" : "pendente";
  const noBanco = (x) => (x.tipo === "aspiracao" ? dadosAsp(x, ativos, embrioes).saldoBanco : 0);
  const totBanco = filhos.reduce((s, x) => s + noBanco(x), 0);
  return (
    <button type="button" className={`rp-card rp-pac ${COR_GRUPO[gPac]} ${totBanco > 0 ? "banco-faixa" : ""} ${desab ? "rp-desab" : ""}`} disabled={!!desab} title={desab ? "Já é um pacote" : ""} onClick={() => onAbrir(pac || filhos[0])}>
      <div className="rp-card-h"><span className="rp-t">{pac ? rotuloPacote(pac) : "Pacote"}</span><Badge tone="gold">{filhos.length} doadora(s)</Badge></div>
      <span className="rp-meta">{[pac && pac.dataCompra ? `compra em ${dataBR(pac.dataCompra)}` : "", pac && num(pac.porcentagemComprada) ? `SM ${pctTxt(num(pac.porcentagemComprada))}` : ""].filter(Boolean).join(" · ") || "pacote"}</span>
      <ul className="rp-pac-lista">
        {filhos.slice(0, 6).map((x) => { const s = sit(x), nb = noBanco(x); return <li key={x.id}><span>{x.doadora || "Doadora não informada"}{nb > 0 && <span className="rp-banco-selo mini">🧊 {nb}</span>}</span><Badge tone={s.tone}>{s.txt}</Badge></li>; })}
        {filhos.length > 6 && <li className="muted small">+ {filhos.length - 6} doadora(s)</li>}
      </ul>
    </button>
  );
}

/* agrupa prenhezes SOLTAS (sem pacote) por doadora, pra tela ficar compacta: um card por animal
 * com as prenhezes dele dentro. Pacotes continuam pelo pacoteId; doadora com 1 prenhez fica individual. */
function agrupaPrenhezDoadora(lst, rec) {
  const vistosPac = new Set(), idxDoad = new Map(), out = [];
  lst.forEach((it) => {
    const r = rec(it);
    if (r && r.pacoteId) { if (vistosPac.has(r.pacoteId)) return; vistosPac.add(r.pacoteId); out.push({ pacoteId: r.pacoteId, it }); return; }
    const d = ((r && r.doadora) || "").trim().toLowerCase();
    if (!d) { out.push({ it }); return; }
    if (idxDoad.has(d)) { out[idxDoad.get(d)].its.push(it); return; }
    idxDoad.set(d, out.length); out.push({ doadoraGrupo: ((r && r.doadora) || "").trim(), its: [it] });
  });
  return out.map((e) => (e.doadoraGrupo && e.its.length < 2 ? { it: e.its[0] } : e));
}
/* card de uma doadora com as prenhezes dela dentro (cada linha abre a prenhez) */
function CardDoadora({ doadora, itens, onAbrir }) {
  const gs = itens.map((x) => statusPrenhez(x).grupo);
  const gD = gs.some((g) => g === "andamento") ? "andamento" : gs.some((g) => g === "pendente") ? "pendente" : gs.some((g) => g === "concluido") ? "concluido" : "sem";
  const touros = [...new Set(itens.map((x) => (x.pai || x.touro || "").trim()).filter(Boolean))];
  const ativas = itens.filter((x) => grupoAtivo(statusPrenhez(x).grupo)).length;
  return (
    <div className={`rp-card rp-pac ${COR_GRUPO[gD]}`}>
      <div className="rp-card-h"><span className="rp-t">{doadora || "Doadora não informada"}{touros.length === 1 ? ` × ${touros[0]}` : ""}</span><Badge tone="gold">{itens.length} prenhez(es)</Badge></div>
      <span className="rp-meta">{[ativas ? `${ativas} ativa(s)` : "", touros.length > 1 ? `${touros.length} touros` : "", "toque numa linha para abrir"].filter(Boolean).join(" · ")}</span>
      <ul className="rp-pac-lista">
        {itens.map((x) => { const s = statusPrenhez(x); return (
          <li key={x.id}><button type="button" className="rp-li-btn" onClick={() => onAbrir(x)}>
            <span>{(x.pai || x.touro) ? `× ${x.pai || x.touro}` : "touro não informado"}{x.receptora ? ` · Rec. ${x.receptora}` : ""}{qtdTotal(x) > 1 ? ` · ficha com ${qtdTotal(x)}` : ""}</span>
            <Badge tone={s.tone}>{s.grupo === "concluido" ? "✓ " : ""}{s.txt}</Badge>
          </button></li>
        ); })}
      </ul>
    </div>
  );
}

/* ---------- agrupar fichas já cadastradas num pacote (correção de cadastro) ---------- */
const marcaAgr = (setAgr, id) => setAgr((s) => { const n = new Set(s || []); if (n.has(id)) n.delete(id); else n.add(id); return n; });
function BarraAgrupar({ agr, setAgr, onAgrupar, regs }) {
  if (!onAgrupar) return null;
  if (!agr) return <button type="button" className="btn btn-ghost btn-mini" onClick={() => setAgr(new Set())} title="Juntar num único pacote fichas que eram da mesma compra">Agrupar em pacote</button>;
  return (
    <div className="rp-agr-bar" role="status">
      <span>Toque nas fichas da mesma compra · <b>{agr.size}</b> marcada(s)</span>
      <button type="button" className="btn btn-gold btn-mini" disabled={agr.size < 2} onClick={() => { onAgrupar((regs || []).filter((x) => x && agr.has(x.id))); setAgr(null); }}>Agrupar {agr.size >= 2 ? agr.size : ""} em pacote</button>
      <button type="button" className="btn btn-mini" onClick={() => setAgr(null)}>Cancelar</button>
    </div>
  );
}
function AgruparPacote({ regs, onConfirm, onClose }) {
  const comValor = (r) => finance(r).total;
  const [base, setBase] = useState(() => (regs.slice().sort((a, b) => comValor(b) - comValor(a))[0] || {}).id);
  useEffect(() => { const h = (e) => { if (e.key === "Escape") onClose(); }; window.addEventListener("keydown", h); return () => window.removeEventListener("keydown", h); }, [onClose]);
  const descarte = regs.filter((r) => r.id !== base).reduce((s, r) => s + comValor(r), 0);
  const pren = regs[0] && regs[0].tipo === "prenhez";
  return (
    <div className="modal-bg" onClick={onClose}>
      <div className="modal pac-form" onClick={(e) => e.stopPropagation()}>
        <div className="modal-head"><h2>Agrupar em pacote — <span className="serif">{regs.length} {pren ? "prenhezes" : "aspirações"}</span></h2><button className="x" onClick={onClose} aria-label="Fechar">✕</button></div>
        <div className="modal-body">
          <p className="muted small" style={{ marginTop: 0 }}>As fichas viram um único card. Cada doadora continua com a própria ficha (histórico, diagnósticos e nascimentos). Escolha <b>qual ficha tem a compra certa</b> — leilão, parcelas e comissão dela passam para o pacote.</p>
          <div className="pac-lista" role="radiogroup" aria-label="Compra que fica no pacote">
            {regs.map((r) => { const f = finance(r); return (
              <label className={`pac-item agr-op ${base === r.id ? "on" : ""}`} key={r.id}>
                <input type="radio" name="agr-base" checked={base === r.id} onChange={() => setBase(r.id)} />
                <span><b>{r.doadora || r.nome}</b>{r.pai ? <span className="muted"> × {r.pai}</span> : null}
                  <span className="muted small" style={{ display: "block" }}>{[r.leilao, r.dataCompra && dataBR(r.dataCompra), f.qtd ? `${fmt(f.valor)} × ${f.qtd}` : "sem valores de compra", f.total ? `total ${fmt(f.total)}` : ""].filter(Boolean).join(" · ")}</span></span>
              </label>); })}
          </div>
          {descarte > 0.004
            ? <div className="aviso" style={{ marginTop: 12 }}>Os valores das outras fichas (<b>{fmt(descarte)}</b>) deixam de contar nos totais, por estarem repetidos. Eles ficam anotados no histórico de cada ficha.</div>
            : <div className="aviso aviso-info" style={{ marginTop: 12 }}>As outras fichas não têm valores de compra: os totais não mudam.</div>}
        </div>
        <div className="modal-foot"><button type="button" className="btn btn-ghost" onClick={onClose}>Cancelar</button>
          <button type="button" className="btn btn-gold" disabled={!base} onClick={() => onConfirm(regs.map((r) => r.id), base)}>Agrupar em pacote</button></div>
      </div>
    </div>
  );
}

/* ---------------- página: Prenhezes ---------------- */
function PaginaPrenhezes({ lista, ativos, embrioes, onAbrir, onAgrupar }) {
  const [agr, setAgr] = useState(null);   // fichas marcadas para agrupar em pacote (null = fora do modo de seleção)
  const [sit, setSit] = useState("todos");
  const [escopo, setEscopo] = useState("todos");
  const [origem, setOrigem] = useState("");
  const [cri, setCri] = useState("");
  const [ordem, setOrdem] = useState("parto");
  const base = (lista || []).filter((p) => p && p.tipo === "prenhez" && p.origem !== "genealogia").map((p) => { const s = statusPrenhez(p); return { p, f: faseReprod(p), s, grupo: s.grupo, sub: s.sub || "" }; });
  const criatorios = [...new Set(base.map(({ p }) => p.ondeEsta).filter(Boolean))].sort();
  const filt = base.filter(({ p }) => (!origem || origemPrenhez(p) === origem) && (!cri || p.ondeEsta === cri));
  const prevDe = (p) => p.previsaoParto || previsaoEstimada(p) || "9999";
  const ord = escopo === "inativos" ? (a, b) => (b.p.dataParto || b.p.dataTE || "").localeCompare(a.p.dataParto || a.p.dataTE || "")
    : ordem === "te" ? (a, b) => (b.p.dataTE || "").localeCompare(a.p.dataTE || "") : (a, b) => !grupoAtivo(a.grupo) - !grupoAtivo(b.grupo) || prevDe(a.p).localeCompare(prevDe(b.p));
  const lst = filtraSituacao(filt, escopo, sit).sort(ord);
  const ativas = base.filter((x) => grupoAtivo(x.grupo));
  const geradas = base.reduce((s, { p }) => s + (qtdZero(p) ? 0 : qtdTotal(p)), 0), nConc = base.filter((x) => x.grupo === "concluido").length, nSem = base.filter((x) => grupoSem(x.grupo)).length;
  return (
    <section className="wrap rp-pag">
      <div className="rp-kpis">
        <KPI label="Prenhezes ativas" value={ativas.length} sub={`aguardando nascimento · ${ativas.filter(({ p }) => p.loteOrigemId).length} de embrião congelado · ${ativas.filter(({ p }) => origemPrenhez(p) === "compra").length} adquirida(s)/direta(s)`} />
        <KPI label="Aguardando diagnóstico" value={base.filter((x) => x.f.k === "diag").length} sub="sugerido 30 dias após a TE" />
        <KPI label="Partos em até 30 dias" value={base.filter((x) => x.f.k === "parto" && x.f.d >= 0).length} sub="pela previsão de parto" />
        <KPI label="Partos atrasados" value={base.filter((x) => x.f.d < 0).length} tone={base.some((x) => x.f.d < 0) ? "neg" : ""} sub="previsão já passou" />
        <KPI label="Nascimentos registrados" value={base.reduce((s, { p }) => s + qtdConvertidos(p), 0)} sub="animais cadastrados a partir de prenhezes" />
        <KPI label="Histórico" value={geradas} sub={`prenhez(es) geradas · ${nConc} concluída(s) · ${nSem} encerrada(s) sem sucesso`} />
      </div>
      <FiltroSituacao itens={filt} escopo={escopo} setEscopo={setEscopo} valor={sit} setValor={setSit} tipo="pren" />
      <div className="rp-filtros">
        <select value={origem} onChange={(e) => setOrigem(e.target.value)} aria-label="Origem"><option value="">Todas as origens</option><option value="aspiracao">Aspiração da SM</option><option value="banco">Banco de Embriões</option><option value="compra">Adquirida / direta</option></select>
        <select value={cri} onChange={(e) => setCri(e.target.value)} aria-label="Criatório"><option value="">Todos os criatórios</option>{criatorios.map((c) => <option key={c} value={c}>{c}</option>)}</select>
        {grupoAtivoEsc(escopo) && <select value={ordem} onChange={(e) => setOrdem(e.target.value)} aria-label="Ordenar"><option value="parto">Ordenar por previsão de parto</option><option value="te">Ordenar pela TE mais recente</option></select>}
        <BarraAgrupar agr={agr} setAgr={setAgr} onAgrupar={onAgrupar} regs={base.map((x) => x.p)} />
      </div>
      <div className="cards-grid rp-grid">
        {(agr ? agrupaPacotes(lst, (x) => x.p) : agrupaPrenhezDoadora(lst, (x) => x.p)).map((e) => e.pacoteId ? <CardPacote key={"pac-" + e.pacoteId} pacoteId={e.pacoteId} ativos={ativos || lista} embrioes={embrioes} onAbrir={onAbrir} desab={!!agr} /> : e.doadoraGrupo ? <CardDoadora key={"doad-" + e.doadoraGrupo} doadora={e.doadoraGrupo} itens={e.its.map((x) => x.p)} onAbrir={onAbrir} /> : (() => { const { p, f, s } = e.it; return (
          <button type="button" className={`rp-card ${s.cor}${s.atraso ? " atraso" : ""} ${agr && agr.has(p.id) ? "rp-sel" : ""}`} key={p.id} aria-pressed={agr ? agr.has(p.id) : undefined} onClick={() => (agr ? marcaAgr(setAgr, p.id) : onAbrir(p))}>
            {agr && <span className="rp-check" aria-hidden="true">{agr.has(p.id) ? "✓" : ""}</span>}
            <div className="rp-card-h"><span className="rp-t">{p.doadora || "Doadora não informada"}{p.pai || p.touro ? ` × ${p.pai || p.touro}` : ""}</span><Badge tone={s.tone}>{s.grupo === "concluido" ? "✓ " : ""}{s.txt}</Badge></div>
            <span className="rp-meta">{[p.receptora ? `Receptora ${p.receptora}` : "Receptora não informada", p.ondeEsta].filter(Boolean).join(" · ")}</span>
            <div className="rp-chips">
              <span className={`rp-chip o-${origemPrenhez(p)}`}>{ORIGEM_PREN_TXT[origemPrenhez(p)]}</span>
              {p.sexagem && <span className="rp-chip">{p.sexagem === "Fêmea" ? "♀" : "♂"} {p.sexagem}</span>}
              {qtdTotal(p) > 1 && <span className="rp-chip">ficha com {qtdTotal(p)} · restam {qtdRest(p)}</span>}
            </div>
            {grupoAtivo(s.grupo) && (() => { const pos = p.diagnostico === "positivo" || (p.dataConfirmacao && p.dataConfirmacaoOrigem !== "estimada"); const prev = p.previsaoParto || previsaoEstimada(p);
              const t = [pos ? `Diagnóstico positivo${p.dataConfirmacao ? ` em ${dataBR(p.dataConfirmacao)}` : ""}` : "Diagnóstico ainda não informado", !p.dataTE && prev ? `previsão de parto ${dataBR(prev)}` : "", "aguardando nascimento"].filter(Boolean).join(" · ");
              return <span className="rp-meta">{t}</span>; })()}
            {(f.k === "conf" || f.k === "parto") ? <BarraGestacao p={p} />
              : f.k === "diag" ? <span className="rp-prox">{p.dataTE ? `Próxima ação: lançar diagnóstico (estimado ${dataBR(diagPorTE(p.dataTE))})` : "Próxima ação: lançar diagnóstico"}</span>
              : <span className="rp-meta">{p.dataParto ? `Nascimento em ${dataBR(p.dataParto)}` : p.perda ? `Perda em ${dataBR(p.perda.data)} · ${p.perda.motivo}` : s.motivo ? `Motivo: ${s.motivo}` : p.dataTE ? `TE em ${dataBR(p.dataTE)}` : ""}</span>}
          </button>
        ); })())}
        {lst.length === 0 && <div className="empty">Nenhuma prenhez {ESC_TXT_F[escopo] || ""}nesta situação{origem || cri ? " com esses filtros" : ""}.</div>}
      </div>
    </section>
  );
}

/* ---------------- página: Aspirações ---------------- */
function PaginaAspiracoes({ lista, ativos, embrioes, onAbrir, onAgrupar }) {
  const [agr, setAgr] = useState(null);
  const [sit, setSit] = useState("todos");
  const [escopo, setEscopo] = useState("todos");
  const base = (lista || []).filter((a) => a && a.tipo === "aspiracao" && a.origem !== "genealogia").map((a) => { const D = dadosAsp(a, ativos, embrioes); return { a, D, grupo: D.grupo }; });
  const lst = filtraSituacao(base, escopo, sit).sort((x, y) => (y.a.dataAspiracao || y.a.dataAsp || "").localeCompare(x.a.dataAspiracao || x.a.dataAsp || ""));
  const soma = (k) => base.reduce((s, x) => s + (x.D[k] || 0), 0);
  const ooComE = base.filter((x) => x.D.E != null).reduce((s, x) => s + x.D.oocitos, 0);
  return (
    <section className="wrap rp-pag">
      <div className="rp-kpis">
        <KPI label="Aspirações ativas" value={base.filter((x) => grupoAtivo(x.grupo)).length} sub={`${base.filter((x) => x.grupo === "andamento").length} aguardando resultado · ${base.filter((x) => x.grupo === "pendente").length} a realizar`} />
        <KPI label="Histórico" value={base.filter((x) => x.grupo !== "pendente" && !lc(x.a.status).includes("cancel")).length} sub={`aspiração(ões) realizadas · ${base.filter((x) => x.grupo === "concluido").length} concluída(s) · ${base.filter((x) => grupoSem(x.grupo)).length} sem sucesso`} />
        <KPI label="Embriões produzidos" value={soma("E")} sub={ooComE ? `aproveitamento ${Math.round((soma("E") / ooComE) * 100)}%` : "embriões ÷ oócitos"} />
        <KPI label="Embriões a transferir" value={soma("disp")} sub="frescos, aguardando TE" />
        <KPI label="No Banco de Embriões" value={soma("saldoBanco")} sub="congelados destas aspirações" />
        <KPI label="Taxa de prenhez" value={soma("diag") ? Math.round((soma("conf") / soma("diag")) * 100) + "%" : "—"} sub="confirmadas ÷ diagnosticadas" />
      </div>
      <FiltroSituacao itens={base} escopo={escopo} setEscopo={setEscopo} valor={sit} setValor={setSit} tipo="asp" />
      {onAgrupar && <div className="rp-filtros"><BarraAgrupar agr={agr} setAgr={setAgr} onAgrupar={onAgrupar} regs={base.map((x) => x.a)} /></div>}
      <div className="cards-grid rp-grid">
        {agrupaPacotes(lst, (x) => x.a).map(({ pacoteId, it: { a, D } }) => {
          if (pacoteId) return <CardPacote key={"pac-" + pacoteId} pacoteId={pacoteId} ativos={ativos} embrioes={embrioes} onAbrir={onAbrir} desab={!!agr} />;
          const w = (v) => `${D.E ? (v / D.E) * 100 : 0}%`;
          return (
            <button type="button" className={`rp-card ${D.cor} ${D.saldoBanco > 0 ? "banco-faixa" : ""} ${agr && agr.has(a.id) ? "rp-sel" : ""}`} key={a.id} aria-pressed={agr ? agr.has(a.id) : undefined} onClick={() => (agr ? marcaAgr(setAgr, a.id) : onAbrir(a))}>
              {agr && <span className="rp-check" aria-hidden="true">{agr.has(a.id) ? "✓" : ""}</span>}
              <div className="rp-card-h"><span className="rp-t">{a.doadora || a.nome}{a.pai || a.touro ? ` × ${a.pai || a.touro}` : ""}</span><Badge tone={D.st[1]}>{D.grupo === "concluido" ? "✓ " : ""}{D.st[0]}</Badge></div>
              <span className="rp-meta">{[a.dataAspiracao || a.dataAsp ? dataBR(a.dataAspiracao || a.dataAsp) : "data não informada", a.ondeEsta].filter(Boolean).join(" · ")}</span>
              {D.saldoBanco > 0 && <span className="rp-banco-selo">🧊 {D.saldoBanco} {D.saldoBanco > 1 ? "embriões" : "embrião"} no banco</span>}
              {D.E != null && <div className="rp-dest" aria-hidden="true"><i style={{ width: w(D.transf), background: "var(--em)" }} /><i style={{ width: w(D.congelados), background: "#C9AE74" }} /><i style={{ width: w(D.disp), background: "#9CC5AF" }} /></div>}
              <span className="rp-meta tab-num">{D.E == null ? `${D.oocitos || "—"} oócitos · resultado do laboratório não lançado${D.ps.length ? ` · ${D.transf} transferido(s) · ${D.conf} prenhez(es)` : ""}` : `${D.oocitos} oócitos · ${D.E} embriões · ${D.transf} transferidos · ${D.conf} prenhez(es) · ${D.nasc} nascido(s)`}</span>
              {D.prox && <span className="rp-prox">{D.prox}</span>}
            </button>
          );
        })}
        {lst.length === 0 && <div className="empty">Nenhuma aspiração {ESC_TXT_F[escopo] || ""}nesta situação.</div>}
      </div>
      {base.some((x) => x.D.E != null) && <div className="rp-legenda"><span><i style={{ background: "var(--em)" }} />transferidos</span><span><i style={{ background: "#C9AE74" }} />congelados</span><span><i style={{ background: "#9CC5AF" }} />a transferir</span></div>}
    </section>
  );
}

/* ---------------- página: Banco de Embriões ---------------- */
function PaginaBanco({ embrioes, ativos, busca, sel, setSel, onAcao, onAbrir, filtroDoadora, onLimparDoadora, aviso, onFecharAviso, migracoes }) {
  const [filtro, setFiltro] = useState("todos");
  const q = norm(busca || "").trim();
  const todos = (embrioes || []).filter(Boolean);
  const casa = (l) => !q || norm([l.cod, l.loteCod, l.doadora, l.regDoadora, l.pai, l.regPai, l.local, l.propriedade, l.criatorioOrigem, ...(l.socios || []).map((s) => s && s.nome)].join(" ")).includes(q);
  const vivosF = todos.filter(casa).filter((l) => !l.arquivado && (!filtroDoadora || l.doadoraId === filtroDoadora.id));
  const lst = todos.filter(casa).filter((l) => !filtroDoadora || l.doadoraId === filtroDoadora.id)
    .filter((l) => (filtro === "arquivados" ? l.arquivado : !l.arquivado && (filtro === "todos" || (filtro === "saldo") === saldoLote(l) > 0)));
  // agrupados só para leitura, pelo cruzamento (doadora × touro); cada embrião é um registro próprio
  const cx = (u) => `${u.doadoraId || norm(u.doadora || "")}|${u.touroId || norm(u.pai || "")}`;
  const grupos = {};
  lst.forEach((u) => { (grupos[cx(u)] || (grupos[cx(u)] = [])).push(u); });
  const ordem = Object.values(grupos).map((us) => us.sort((a, b) => codLote(a).localeCompare(codLote(b)) || (a.seq || 0) - (b.seq || 0)))
    .sort((a, b) => (a[0].doadora || "").localeCompare(b[0].doadora || "") || (a[0].pai || "").localeCompare(b[0].pai || ""));
  const doSel = sel ? (todos.find((l) => l.id === sel) || (() => { const g = doGrupo(todos, sel); return g.find(noEstoque) || g[0]; })()) : null;
  const atual = doSel || (ordem[0] && ordem[0][0]) || null;
  const vivos = todos.filter((l) => !l.arquivado);
  const saldoT = vivos.reduce((s, l) => s + saldoLote(l), 0);
  const ano = String(new Date().getFullYear());
  const doAno = (t) => vivos.reduce((s, l) => s + (l.movs || []).filter((m) => m && m.tipo === t && (m.data || "").startsWith(ano)).reduce((x, m) => x + Math.round(num(m.qtd)), 0), 0);
  const psBanco = (ativos || []).filter((p) => p && p.tipo === "prenhez" && p.loteOrigemId);
  const conf = psBanco.filter(prenhezPositiva).length, diag = psBanco.filter((p) => faseReprod(p).k !== "diag").length;
  const porDoadora = {}; vivos.forEach((l) => { const k = l.doadora || "Doadora não informada"; porDoadora[k] = (porDoadora[k] || 0) + saldoLote(l); });
  const topo = Math.max(1, ...Object.values(porDoadora));
  const cruzEst = new Set(vivos.filter((l) => saldoLote(l) > 0).map(cx)).size;
  const antigos = todos.filter((l) => !l.loteId).length;
  const conv = (migracoes || []).filter((m) => m && String(m.id || "").startsWith("embrioes-individuais"));
  return (
    <section className="wrap rp-pag">
      <div className="rp-topo"><p className="muted">Cada embrião é um registro próprio, com código, status e histórico. O estoque é calculado pelas movimentações e nunca é digitado.</p>
        <button className="btn btn-gold" onClick={() => onAcao("novoLote")}>+ Cadastrar embriões</button></div>
      {aviso && <div className="aviso aviso-info rp-aviso-mig"><div><b>Embriões individualizados.</b> {aviso.lotes} cadastro(s) antigo(s) com quantidade viraram {aviso.embrioes} registros individuais. Estoque e históricos foram preservados, e o registro original ficou guardado como cópia de segurança.
        {aviso.inconsist.length ? <ul>{aviso.inconsist.map((t, i) => <li key={i}>{t}</li>)}</ul> : " Nenhuma inconsistência encontrada."}</div>
        <button type="button" className="btn btn-ghost btn-mini" onClick={onFecharAviso}>Entendi</button></div>}
      <div className="rp-kpis">
        <KPI label="Embriões disponíveis" value={saldoT} tone="pos" sub={`ativos: congelados e em estoque · ${vivos.length} registro(s) no total`} />
        <KPI label="Cruzamentos em estoque" value={cruzEst} sub={`${Object.keys(porDoadora).length} doadora(s)`} />
        <KPI label={`Entradas em ${ano}`} value={doAno("entrada")} sub="congelados, comprados ou recebidos" />
        <KPI label={`Saídas em ${ano}`} value={doAno("uso") + doAno("venda") + doAno("terceiro") + doAno("descarte")} sub={`${doAno("uso")} usados · ${doAno("venda") + doAno("terceiro")} vendidos/terceiros · ${doAno("descarte")} descartados`} />
        <KPI label="Taxa de prenhez dos congelados" value={diag ? Math.round((conf / diag) * 100) + "%" : "—"} sub={diag ? `${conf} de ${diag} transferências diagnosticadas` : "sem diagnósticos ainda"} />
      </div>
      {Object.keys(porDoadora).length > 0 && (
        <div className="card rp-pordoa"><div className="rp-sub" style={{ marginTop: 0 }}>Embriões em estoque por doadora</div>
          {Object.entries(porDoadora).sort((a, b) => b[1] - a[1]).map(([d, v]) => (
            <div className="rp-fl" key={d}><span>{d}</span><span className="rp-fl-b"><i style={{ width: `${(v / topo) * 100}%` }} /></span><b>{v}</b></div>
          ))}
        </div>
      )}
      <div className="rp-filtros">
        <div className="seg-group" role="group" aria-label="Mostrar">{[["todos", "Todos", vivosF.length], ["saldo", "Ativos (em estoque)", vivosF.filter((l) => saldoLote(l) > 0).length], ["fora", "Inativos (com destino)", vivosF.filter((l) => !(saldoLote(l) > 0)).length], ["arquivados", "Arquivados", todos.filter((l) => l.arquivado).length]].map(([k, l, n]) => (
          <button key={k} type="button" className={`seg ${filtro === k ? "on" : ""}`} onClick={() => setFiltro(k)}>{l} <b>{n}</b></button>))}</div>
        {filtroDoadora && <span className="rp-chip o-aspiracao">Doadora: {filtroDoadora.nome}<button type="button" className="rp-chip-x" onClick={onLimparDoadora} aria-label="Mostrar todos os embriões">×</button></span>}
        {q && <span className="muted small">Filtrando pela busca: “{busca}”</span>}
      </div>
      {todos.length === 0 ? (
        <div className="card rp-vazio"><b>Nenhum embrião cadastrado ainda.</b><p className="muted">Use “+ Cadastrar embriões” para registrar embriões congelados de uma aspiração, comprados ou recebidos de um sócio.</p></div>
      ) : (
        <div className="rp-cols">
          <div className="rp-lista">
            {ordem.map((us) => { const l0 = us[0], est = us.filter(noEstoque).length; return (
              <div className="rp-grupo" key={cx(l0)}>
                <div className="rp-grupo-h">
                  <div><span className="rp-t">{rotuloLote(l0)}</span>
                    <span className="rp-meta">{[l0.regDoadora && rgdTxt(l0.regDoadora), l0.regPai && `× ${rgdTxt(l0.regPai)}`].filter(Boolean).join(" ") || "RGD não informado"}</span></div>
                  <span className="rp-saldo"><b className={est ? "" : "zero"}>{est}</b><small>{est === 1 ? "em estoque" : "em estoque"}</small></span>
                </div>
                <div className="rp-ecards">{us.map((u) => { const st = statusEmb(u); return (
                  <button type="button" key={u.id} className={`rp-ecard ${atual && atual.id === u.id ? "on" : ""} ${corEmb(u)}`} onClick={() => setSel(u.id)} aria-label={`Embrião ${u.cod}, ${st[0]}`}>
                    <span className="rp-ecard-l"><b>{u.cod}</b><small>{[ORIGEM_CURTA[u.origem], u.propriedade, u.local].filter(Boolean).join(" · ") || "local não informado"}</small></span>
                    <Badge tone={st[1]}>{st[0]}</Badge>
                  </button>); })}</div>
              </div>); })}
            {ordem.length === 0 && <div className="empty">Nenhum embrião {filtro === "saldo" ? "em estoque" : filtro === "fora" ? "inativo" : filtro === "arquivados" ? "arquivado" : ""}.</div>}
            <p className="muted small rp-diag">{todos.length} registro(s) no banco{antigos ? ` · ${antigos} ainda no formato antigo (sem entradas para converter)` : " · todos individuais"}
              {conv.map((m) => ` · conversão de ${dataBR((m.data || "").slice(0, 10))}: ${m.lotes} cadastro(s) antigo(s) → ${m.embrioes} embriões${(m.inconsistencias || []).length ? ` (${m.inconsistencias.length} aviso(s))` : ""}`).join("")}</p>
          </div>
          {atual && <DetalheEmbriao l={atual} embrioes={todos} ativos={ativos} onAcao={onAcao} onAbrir={onAbrir} onSel={setSel} />}
        </div>
      )}
    </section>
  );
}
function DetalheEmbriao({ l, embrioes, ativos, onAcao, onAbrir, onSel }) {
  const st = statusEmb(l);
  const disp = noEstoque(l);
  const juntos = doGrupo(embrioes, grupoDe(l));
  const estJ = juntos.filter(noEstoque).length;
  const asp = l.aspiracaoId ? (ativos || []).find((x) => x && x.id === l.aspiracaoId) : null;
  const doa = l.doadoraId ? (ativos || []).find((x) => x && x.id === l.doadoraId) : null;
  const tou = l.touroId ? (ativos || []).find((x) => x && x.id === l.touroId) : null;
  const pids = new Set((l.movs || []).flatMap((m) => (m && m.prenhezIds) || []));
  const minhas = (ativos || []).filter((p) => p && p.tipo === "prenhez" && (p.embriaoId === l.id || pids.has(p.id)));
  const doCad = (ativos || []).filter((p) => p && p.tipo === "prenhez" && p.loteOrigemId === grupoDe(l));
  const hist = [...(l.movs || [])].filter(Boolean).sort((x, y) => (y.data || "").localeCompare(x.data || "") || (y.criadoEm || "").localeCompare(x.criadoEm || ""));
  const soc = (l.socios || []).filter((s) => s && s.nome);
  const semRgd = (an) => (an && !an.registro ? "não consta na ficha" : "—");
  const linhaP = (p) => { const f = faseReprod(p); return (
    <button type="button" className="rp-prow" key={p.id} onClick={() => onAbrir(p)}>
      <span><b>{p.receptora ? `Receptora ${p.receptora}` : p.nome}</b><small>{p.dataTE ? `TE ${dataBR(p.dataTE)}` : ""}</small></span><Badge tone={f.tone}>{f.txt}</Badge>
    </button>); };
  const abrirAn = (an, rot) => an && <button type="button" className="rp-prow" onClick={() => onAbrir(an)}><span><b>{rot}</b><small>{an.nome}{an.registro ? ` · ${rgdTxt(an.registro)}` : " · RGD não cadastrado"}</small></span><span aria-hidden="true">↗</span></button>;
  return (
    <div className="card rp-det">
      <div className="rp-det-h">
        <div>
          <div className="eyebrow">Embrião {l.cod}</div>
          <h2 className="serif">{rotuloLote(l)}</h2>
          {(l.regDoadora || l.regPai) && <div className="muted small">{[l.regDoadora && `Doadora ${rgdTxt(l.regDoadora)}`, l.regPai && `Touro ${rgdTxt(l.regPai)}`].filter(Boolean).join(" · ")}</div>}
          <div className="chips"><Badge tone={st[1]}>{st[0]}</Badge><Badge tone="gold">{ORIGEM_CURTA[l.origem] || "Origem"}</Badge>{l.metodo && <Badge tone="gold">{l.metodo}</Badge>}{l.sexado && <Badge tone="gold">sexado {lc(l.sexado)}</Badge>}{l.arquivado && <Badge tone="amber">arquivado</Badge>}</div>
        </div>
        <div className="rp-acoes">
          <button className="btn btn-ghost" onClick={() => onAcao("editarLote", l)}>Editar</button>
          <button className="btn btn-ghost" onClick={() => onAcao("mov", l, "venda")} disabled={!disp}>Saída</button>
          <button className="btn btn-gold" onClick={() => onAcao("usar", l)} disabled={!disp}>Usar em transferência</button>
        </div>
      </div>
      <div className="info-grid">
        <InfoR l="Doadora" v={l.doadora || "—"} />
        <InfoR l="RGD da doadora" v={l.regDoadora || semRgd(doa)} />
        <InfoR l="Touro" v={l.pai || "—"} />
        <InfoR l="RGD do touro" v={l.regPai || semRgd(tou)} />
        <InfoR l="Origem" v={origemLoteTxt(l, ativos)} />
        <InfoR l="Criatório de origem" v={l.criatorioOrigem || "—"} />
        <InfoR l="Congelado em" v={l.dataCongelamento ? dataBR(l.dataCongelamento) : "—"} />
        <InfoR l="Armazenamento" v={[l.propriedade, l.local].filter(Boolean).join(" · ") || "—"} />
        <InfoR l="Participação da SM" v={l.partSM !== "" && l.partSM != null ? `${String(l.partSM).replace(".", ",")}%` : "—"} />
        <InfoR l="Sócios" v={soc.length ? soc.map((s) => `${s.nome}${s.pct ? ` ${s.pct}%` : ""}`).join(" · ") : "—"} />
        <InfoR l="Cadastro" v={`${codLote(l)} · ${juntos.length} embrião(ões) cadastrado(s) juntos, ${estJ} em estoque`} />
      </div>
      {abrirAn(doa, "Abrir a ficha da doadora")}
      {abrirAn(tou, "Abrir a ficha do touro")}
      {asp && <button type="button" className="rp-prow" onClick={() => onAbrir(asp)}><span><b>Abrir a aspiração de origem</b><small>{asp.nome}</small></span><span aria-hidden="true">↗</span></button>}
      {l.obs && <p className="obs">{l.obs}</p>}
      {minhas.length > 0 ? <><div className="rp-sub">Transferência deste embrião</div>{minhas.map(linhaP)}</>
        : doCad.length > 0 ? <><div className="rp-sub">Prenhezes com embriões deste cadastro ({doCad.length}) <small className="muted">a transferência baixa o embrião, mesmo se o diagnóstico der negativo</small></div>{doCad.map(linhaP)}</> : null}
      <div className="rp-sub">Histórico deste embrião</div>
      <div className="tbl-wrap"><table className="tbl rp-tbl">
        <thead><tr><th>Data</th><th>Movimento</th><th>Referência</th></tr></thead>
        <tbody>{hist.map((m) => { const s = sinalMov(m); return (
          <tr key={m.id}>
            <td className="tab-num">{dataBR(m.data)}</td>
            <td><Badge tone={(MOV_TIPOS[m.tipo] || ["", "gold"])[1]}>{m.tipo === "ajuste" ? `Ajuste (${s > 0 ? "+" : "−"})` : (MOV_TIPOS[m.tipo] || [m.tipo])[0]}</Badge></td>
            <td>{m.ref}{m.obs ? <><br /><span className="muted small">{m.obs}</span></> : null}{m.responsavel ? <><br /><span className="muted small">{m.responsavel}</span></> : null}</td>
          </tr>); })}</tbody>
      </table></div>
      {juntos.length > 1 && <>
        <div className="rp-sub">Cadastrados junto com este ({juntos.length})</div>
        <div className="rp-embs">{juntos.filter((u) => u.id !== l.id).map((u) => { const s2 = statusEmb(u); return (
          <button type="button" key={u.id} className={`rp-emb ${noEstoque(u) ? "" : "fora"}`} onClick={() => onSel(u.id)} title={`Embrião ${u.cod}`}><b>{u.cod}</b><small>{s2[0]}</small></button>); })}</div>
      </>}
      <div className="rp-rodape">
        <button className="btn btn-ghost btn-mini" onClick={() => onAcao("mov", l, "entrada")}>+ Cadastrar mais embriões iguais</button>
        <button className="btn btn-ghost btn-mini" onClick={() => onAcao("arquivar", l)}>{l.arquivado ? "Desarquivar embrião" : "Arquivar embrião"}</button>
      </div>
    </div>
  );
}

/* ---------------- folhas de ação ---------------- */
function FolhaTransferencia({ asp, lote, ativos, embrioes, localNames, onQuickLocal, onConfirm, onClose, onFormCompleto }) {
  const D = asp ? dadosAsp(asp, ativos, embrioes) : null;
  const loteAsp = D ? D.lotes.find((l) => saldoLote(l) > 0 && !l.arquivado) : null;
  const [fonte, setFonte] = useState(lote ? "l" : D && D.disp > 0 ? "f" : loteAsp ? "c" : "f");
  const semLab = D && D.E == null;
  const max = lote ? (noEstoque(lote) ? estoqueDoLote(embrioes, lote) : 0) : fonte === "c" ? estoqueDoLote(embrioes, loteAsp) : semLab ? 30 : D.disp;
  const [n, setN] = useState(Math.max(1, Math.min(lote ? 1 : 3, max || 1)));
  // datas ligadas: informe a TE, o diagnóstico positivo OU a previsão de parto; as outras são estimadas
  const [dt, setDt] = useState({ tipo: "prenhez", dataTE: "", dataTEOrigem: "", dataConfirmacao: "", dataConfirmacaoOrigem: "", previsaoParto: "", previsaoPartoOrigem: "" });
  const mudaDt = (k, v) => setDt((p) => sincronizaDatas({ ...p, [k]: v }, k));
  const semDatas = !dt.dataTE && !dt.dataConfirmacao && !dt.previsaoParto;
  const conf = !!dt.dataConfirmacao;
  const campoDt = (k, rot, ok) => (
    <label className="field"><span>{rot} {dt[k] && <TagOrigem o={dt[ok]} />}</span>
      <input type="date" value={dt[k] || ""} onChange={(e) => mudaDt(k, e.target.value)} />
      {k === "dataTE" && !dt.dataTE && <button type="button" className="rp-infolink dt-par" onClick={() => mudaDt("dataTE", today())}>usar hoje</button>}</label>);
  const [recs, setRecs] = useState(() => Array.from({ length: 30 }, () => ""));
  const [cri, setCri] = useState((asp && asp.ondeEsta) || (lote && lote.propriedade) || "");
  const q = Math.max(1, Math.min(n, Math.max(1, max)));
  const usaLote = lote || (fonte === "c" ? loteAsp : null);
  const src = lote || asp;
  const pode = max >= 1 && q <= max;
  return (
    <Folha eyebrow={lote ? `Banco de Embriões · embrião ${lote.cod}` : "Aspiração"} titulo={lote ? "Usar embriões em transferência" : "Gerar prenhez (transferência de embriões)"}
      sub={`${src.doadora || src.nome || ""}${src.pai || src.touro ? ` × ${src.pai || src.touro}` : ""}. Cria uma prenhez para cada receptora${usaLote ? ` e baixa 1 embrião por receptora${lote ? `, começando pelo ${lote.cod} e seguindo pelos cadastrados junto com ele` : ` (cadastro ${codLote(usaLote)})`}` : ", já ligada a esta aspiração"}.`}
      onClose={onClose}
      rodape={<>{onFormCompleto && <button className="btn btn-ghost rp-esq" onClick={onFormCompleto}>Formulário completo</button>}<button className="btn btn-ghost" onClick={onClose}>Cancelar</button>
        <button className="btn btn-gold" disabled={!pode} onClick={() => onConfirm({ asp, lote: usaLote, n: q, datas: semDatas ? sincronizaDatas({ ...dt, dataTE: today() }, "dataTE") : dt, receptoras: recs.slice(0, q).map((r) => r.trim()), criatorio: cri.trim() })}>Criar {q} prenhez{q > 1 ? "es" : ""}</button></>}>
      {!lote && (
        <div className="field wide"><span>Embriões usados</span>
          <div className="segmented">
            <button type="button" className={`seg ${fonte === "f" ? "on" : ""}`} onClick={() => setFonte("f")}>Frescos{semLab ? "" : ` (${D.disp} a transferir)`}</button>
            <button type="button" className={`seg ${fonte === "c" ? "on" : ""}`} onClick={() => setFonte("c")} disabled={!loteAsp}>Congelados no banco ({estoqueDoLote(embrioes, loteAsp)})</button>
          </div></div>
      )}
      {semLab && fonte === "f" && <div className="aviso">O resultado do laboratório desta aspiração não foi lançado, então o sistema não consegue conferir quantos embriões existem. Se possível, edite a aspiração e informe os embriões produzidos.</div>}
      {max < 1 && <div className="aviso">{usaLote || lote || fonte === "c" ? "Não há embrião em estoque: nenhum embrião pode ser usado duas vezes." : "Não há embriões frescos a transferir nesta aspiração."}</div>}
      <div className="grid">
        <label className="field"><span>Quantidade de receptoras {lote && <em className="new-hint">· até {max} (embriões em estoque cadastrados junto)</em>}</span><Passo v={q} set={setN} max={Math.max(1, max)} rotulo="Quantidade de receptoras" /></label>
        <label className="field wide"><span>Criatório onde estão as receptoras</span><AutoField value={cri} onChange={setCri} suggestions={localNames} onCreate={onQuickLocal} placeholder="buscar ou cadastrar criatório" /></label>
      </div>
      <div className="field wide"><span>Datas <em className="new-hint">· preencha a que você tem (TE, diagnóstico positivo ou previsão de parto): as outras são calculadas e ficam marcadas como estimadas</em></span>
        <div className="grid">
          {campoDt("dataTE", "Data da transferência (TE)", "dataTEOrigem")}
          {campoDt("dataConfirmacao", "Data do diagnóstico positivo", "dataConfirmacaoOrigem")}
          {campoDt("previsaoParto", "Previsão de parto", "previsaoPartoOrigem")}
        </div>
        {!dt.dataConfirmacao && dt.dataTE && <em className="new-hint">Diagnóstico estimado em {dataBR(diagPorTE(dt.dataTE))} — a prenhez fica “aguardando diagnóstico” até ele ser lançado.</em>}
        {semDatas && <em className="new-hint">Sem nenhuma data, a TE fica como hoje.</em>}
        <em className="new-hint">Cálculo: gestação {PR.gestacaoDias} dias · embrião D{PR.idadeEmbriaoDias} na TE · diagnóstico TE + {PR.diagDiasAposTE} dias (ajustável em “Parâmetros do cálculo”, na ficha da prenhez).</em></div>
      <div className="field wide"><span>Identificação das receptoras <em className="new-hint">· opcional, pode completar depois</em></span>
        <div className="rp-recs">{Array.from({ length: q }, (_, i) => (
          <input key={i} value={recs[i]} onChange={(e) => { const v = e.target.value; setRecs((r) => r.map((x, j) => (j === i ? v : x))); }} placeholder={`Receptora ${i + 1}`} aria-label={`Receptora ${i + 1}`} />
        ))}</div></div>
      <div className="rp-herda">
        <b>Preenchido automaticamente em cada prenhez</b>
        <span>Mãe doadora, pai, genealogia e sociedade {lote ? "do embrião" : "da aspiração"}. Nenhum valor financeiro é copiado: o custo continua na origem.</span>
        <span>Status inicial <b>{conf ? "Confirmada" : "Aguardando diagnóstico"}</b>{dt.previsaoParto ? <> · previsão de parto <b>{dataBR(dt.previsaoParto)}</b> <TagOrigem o={dt.previsaoPartoOrigem} /></> : ""}. As datas podem ser corrigidas depois em cada prenhez.</span>
        {usaLote && <span>O embrião sai do saldo na transferência, mesmo que o diagnóstico dê negativo.</span>}
      </div>
    </Folha>
  );
}
function FolhaDiagnostico({ p, onConfirm, onClose }) {
  const temDiag = p.diagnostico === "positivo" || p.diagnostico === "negativo" || !!p.dataConfirmacao;
  const [res, setRes] = useState("positivo");
  const [data, setData] = useState(today());
  const [sexagem, setSexagem] = useState(p.sexagem || "");
  // previsão informada (criatório) é preservada; a estimada acompanha a data do diagnóstico quando não há TE
  const informada = !!p.previsaoParto && !prevEhEstimada(p);
  const [prev, setPrev] = useState(informada ? p.previsaoParto : previsaoEstimada({ ...p, dataConfirmacao: today() }));
  const [prevOrig, setPrevOrig] = useState(informada ? "informada" : "estimada");
  const mudaData = (v) => { setData(v); if (prevOrig === "estimada") setPrev(previsaoEstimada({ ...p, dataConfirmacao: v || "" })); };
  return (
    <Folha eyebrow={p.receptora ? `Receptora ${p.receptora}` : p.nome} titulo="Lançar diagnóstico" onClose={onClose}
      rodape={<><button className="btn btn-ghost" onClick={onClose}>Cancelar</button><button className="btn btn-gold" disabled={!data && res !== "nao"} onClick={() => onConfirm({ res, data, sexagem, prev, prevOrig: prev ? prevOrig : "" })}>Salvar diagnóstico</button></>}>
      <div className="field wide"><span>Resultado</span><div className="segmented">
        <button type="button" className={`seg ${res === "positivo" ? "on" : ""}`} onClick={() => setRes("positivo")}>Positivo · prenhe</button>
        <button type="button" className={`seg ${res === "negativo" ? "on" : ""}`} onClick={() => setRes("negativo")}>Negativo · vazia</button>
        {temDiag && <button type="button" className={`seg ${res === "nao" ? "on" : ""}`} onClick={() => setRes("nao")}>Não informado</button>}</div></div>
      <p className="muted small">O diagnóstico é opcional: se o nascimento já é conhecido, use “Nasceu” direto na ficha.</p>
      <div className="grid">
        {res !== "nao" && <label className="field"><span>{res === "positivo" ? "Data do diagnóstico positivo" : "Data do diagnóstico"}</span><input type="date" value={data} onChange={(e) => mudaData(e.target.value)} /></label>}
        {res === "positivo" && <label className="field"><span>Sexagem <em className="new-hint">· opcional</em></span><select value={sexagem} onChange={(e) => setSexagem(e.target.value)}><option value="">Não informada</option><option>Fêmea</option><option>Macho</option></select></label>}
        {res === "positivo" && <label className="field"><span>Previsão de parto {prev && <TagOrigem o={prevOrig} />}</span><input type="date" value={prev} onChange={(e) => { setPrev(e.target.value); setPrevOrig("informada"); }} />
          {prev && prevOrig === "estimada" && <small className="dt-hint">Calculada a partir {p.dataTE ? `da TE (${dataBR(p.dataTE)})` : "da data do diagnóstico"}. Se o criatório informou outra data, digite-a aqui.</small>}
          {prevOrig === "informada" && previsaoEstimada({ ...p, dataConfirmacao: data }) && previsaoEstimada({ ...p, dataConfirmacao: data }) !== prev && <small className="dt-hint">Informada — não será recalculada. Pelo cálculo seria {dataBR(previsaoEstimada({ ...p, dataConfirmacao: data }))}. <button type="button" className="rp-infolink" onClick={() => { setPrev(previsaoEstimada({ ...p, dataConfirmacao: data })); setPrevOrig("estimada"); }}>usar a estimativa</button></small>}</label>}
      </div>
      <p className="muted small">{res === "nao" ? "Remove o diagnóstico registrado; a prenhez continua ativa, sem diagnóstico informado." : res === "positivo" ? "A prenhez passa para Confirmadas e entra no acompanhamento de parto." : "A ficha fica como “Encerrada sem nascimento” (diagnóstico negativo) e entra na taxa de prenhez da origem. Os valores financeiros não são alterados."}</p>
    </Folha>
  );
}
function FolhaPerda({ p, onConfirm, onClose }) {
  const [data, setData] = useState(today());
  const [motivo, setMotivo] = useState("Reabsorção");
  const [obs, setObs] = useState("");
  return (
    <Folha eyebrow={p.receptora ? `Receptora ${p.receptora}` : p.nome} titulo="Registrar perda gestacional" onClose={onClose}
      rodape={<><button className="btn btn-ghost" onClick={onClose}>Cancelar</button><button className="btn btn-danger-solid" disabled={!data} onClick={() => onConfirm({ data, motivo, obs })}>Registrar perda</button></>}>
      {qtdTotal(p) > 1 && <div className="aviso">Esta ficha representa {qtdTotal(p)} prenhezes. Será registrada a perda de 1 delas (restam {qtdRest(p)}).</div>}
      <div className="grid">
        <label className="field"><span>Data</span><input type="date" value={data} onChange={(e) => setData(e.target.value)} /></label>
        <label className="field"><span>Motivo</span><select value={motivo} onChange={(e) => setMotivo(e.target.value)}>{["Reabsorção", "Aborto", "Morte da receptora", "Outro"].map((m) => <option key={m}>{m}</option>)}</select></label>
        <label className="field wide"><span>Observação <em className="new-hint">· opcional</em></span><input value={obs} onChange={(e) => setObs(e.target.value)} /></label>
      </div>
      <p className="muted small">A ficha continua no histórico (aba Encerradas) e na taxa de prenhez da origem. Compra e parcelas não são alteradas.</p>
    </Folha>
  );
}
function FolhaNascimento({ p, ativos, animalNames, modoInicial, onConfirm, onVincular, onFull, onClose }) {
  const [modo, setModo] = useState(modoInicial || "novo");
  const [pct, setPct] = useState(participacaoAtual(p) > 0 ? String(participacaoAtual(p)) : "");
  const [busca, setBusca] = useState(""), [anId, setAnId] = useState(""), [opc, setOpc] = useState({});
  const candidatos = (ativos || []).filter((x) => x && x.tipo === "animal" && x.origem !== "genealogia");
  const an = anId ? candidatos.find((x) => x.id === anId) : null;
  const cv = conferirVinculoAnimal(p, an, ativos);
  const podeVinc = an && !cv.bloq.length && (!cv.avisos.length || opc.conferi);
  const somaSoc = (p.socios || []).filter(Boolean).reduce((t, x) => t + num(x.pct), 0);
  const prev = p.previsaoParto || "";
  const [nome, setNome] = useState("");
  const [data, setData] = useState(p.dataParto || (prev && prev < today() ? prev : today()));
  const [sexo, setSexo] = useState(p.sexagem || "");
  const [registro, setRegistro] = useState("");
  const dup = nome.trim() && (animalNames || []).some((x) => lc(x).trim() === lc(nome).trim());
  const soc = (p.socios || []).filter((s) => s && s.nome);
  return (
    <Folha eyebrow={p.receptora ? `Receptora ${p.receptora}` : "Prenhez"} titulo="Nasceu"
      sub={`${p.doadora || ""}${p.pai || p.touro ? ` × ${p.pai || p.touro}` : ""}. A prenhez é concluída e o animal fica ligado a ela. Não é preciso lançar diagnóstico antes.`} onClose={onClose}
      rodape={modo === "novo" ? <><button className="btn btn-ghost rp-esq" onClick={onFull}>Formulário completo</button><button className="btn btn-ghost" onClick={onClose}>Cancelar</button>
        <button className="btn btn-gold" disabled={!nome.trim() || !sexo || !data} onClick={() => onConfirm({ nome: nome.trim(), data, sexo, registro: registro.trim(), pct })}>Cadastrar animal</button></>
        : <><button className="btn btn-ghost" onClick={onClose}>Cancelar</button><button className="btn btn-gold" disabled={!podeVinc} onClick={() => onVincular({ pid: p.id, anId, ...opc })}>Vincular animal</button></>}>
      <div className="segmented rp-modo">
        <button type="button" className={`seg ${modo === "novo" ? "on" : ""}`} onClick={() => setModo("novo")}>Cadastrar novo animal</button>
        <button type="button" className={`seg ${modo === "existente" ? "on" : ""}`} onClick={() => setModo("existente")}>Vincular animal existente</button></div>
      {modo === "existente" ? <>
        <div className="grid"><BuscaAnimal rotulo="Animal já cadastrado" animais={candidatos} nome={busca} id={anId} placeholder="buscar por nome ou RGD" semCriar
          onTexto={(v) => { setBusca(v); setAnId(""); setOpc({}); }} onEscolher={(x) => { setBusca(x.nome); setAnId(x.id); setOpc({}); }} onDesvincular={() => { setAnId(""); setOpc({}); }} /></div>
        <PainelVinculoAnimal p={p} an={an} ativos={ativos} opc={opc} setOpc={setOpc} />
      </> : <>
      <div className="grid">
        <label className="field"><span>Nome do animal</span><input value={nome} onChange={(e) => setNome(e.target.value)} placeholder="ex.: Aurora da SM" autoFocus /></label>
        <label className="field"><span>Data de nascimento</span><input type="date" value={data} onChange={(e) => setData(e.target.value)} /></label>
        <div className="field"><span>Sexo{p.sexagem ? <em className="new-hint"> · veio da sexagem, confira</em> : ""}</span><div className="segmented">
          <button type="button" className={`seg ${sexo === "Fêmea" ? "on" : ""}`} onClick={() => setSexo("Fêmea")}>♀ Fêmea</button>
          <button type="button" className={`seg ${sexo === "Macho" ? "on" : ""}`} onClick={() => setSexo("Macho")}>♂ Macho</button></div></div>
        <label className="field"><span>Registro <em className="new-hint">· opcional</em></span><input value={registro} onChange={(e) => setRegistro(e.target.value)} placeholder="pode preencher depois" /></label>
        <label className="field"><span>Participação da SM (%) <em className="new-hint">· {participacaoAtual(p) > 0 ? "a mesma da prenhez" : "não informada na prenhez"}</em></span><input inputMode="decimal" value={pct} onChange={(e) => setPct(e.target.value)} placeholder="ex.: 50" /></label>
      </div>
      {!(num(pct) > 0) && <p className="muted small">Sem participação da SM informada, o animal entra como inativo (regra dos 0%). Pode ajustar depois na ficha.</p>}
      {num(pct) + somaSoc > 100.001 && <div className="aviso">SM {pctTxt(num(pct))} + sócios {pctTxt(somaSoc)} passa de 100%. Confira a participação.</div>}
      {dup && <div className="aviso">Já existe um animal chamado “{nome.trim()}”. Confira se não é o mesmo nascimento antes de continuar.</div>}
      <div className="rp-herda">
        <b>Herdado automaticamente (pode ser revisado na ficha do animal)</b>
        <span>Pai <b>{p.pai || p.touro || "—"}</b> · Mãe <b>{p.doadora || "—"}</b>{[p.avoPaterno, p.avoPaterna, p.avoMaterno, p.avoMaterna].some(Boolean) ? " · avós da prenhez" : ""}</span>
        <span>Sociedade: {soc.length ? soc.map((s) => `${s.nome}${s.pct ? ` ${s.pct}%` : ""}`).join(" · ") : "não informada"} · criatório {p.ondeEsta || "—"}</span>
        <span>A compra e as parcelas continuam na ficha da prenhez; nada é lançado duas vezes.</span>
      </div>
      </>}
    </Folha>
  );
}
function FolhaMovLote({ lote, embrioes, tipoInicial, onConfirm, onClose }) {
  const [tipo, setTipo] = useState(tipoInicial || "venda");
  const [qtd, setQtd] = useState(1);
  const [data, setData] = useState(today());
  const [quem, setQuem] = useState("");
  const [valor, setValor] = useState("");
  const [motivo, setMotivo] = useState("Palheta danificada");
  const [sinal, setSinal] = useState(-1);
  const est = estoqueDoLote(embrioes, lote);
  const ent = tipo === "entrada";
  const saida = !ent && !(tipo === "ajuste" && sinal > 0);
  const max = saida ? (noEstoque(lote) ? est : 0) : 999;
  const q = Math.max(1, Math.min(qtd, Math.max(1, max)));
  const ok = q >= 1 && (!saida || q <= max) && data;
  const depois = est + (saida ? -q : q);
  const ref = tipo === "venda" ? `Venda${quem ? ` para ${quem}` : ""}${valor ? ` · ${fmt(num(valor))}` : ""}` : tipo === "terceiro" ? `Destinado a ${quem || "terceiros"}` : tipo === "descarte" ? motivo
    : tipo === "ajuste" ? `Ajuste de inventário (${sinal > 0 ? "+" : "−"})${quem ? ` · ${quem}` : ""}` : quem || "Entrada de embriões";
  const acrescenta = ent || (tipo === "ajuste" && sinal > 0);
  return (
    <Folha eyebrow={`Embrião ${lote.cod}`} titulo={ent ? "Cadastrar mais embriões iguais" : "Registrar saída ou ajuste"} onClose={onClose}
      rodape={<><button className="btn btn-ghost" onClick={onClose}>Cancelar</button><button className="btn btn-gold" disabled={!ok} onClick={() => onConfirm({ tipo, qtd: q, data, ref, sinal: tipo === "ajuste" ? sinal : undefined, valor: tipo === "venda" ? valor : undefined })}>Registrar</button></>}>
      {!ent && (
        <div className="field wide"><span>Tipo</span><div className="segmented rp-seg-wrap">
          {[["venda", "Venda"], ["terceiro", "Destinado a terceiros"], ["descarte", "Descarte"], ["ajuste", "Ajuste de inventário"]].map(([k, l]) => (
            <button key={k} type="button" className={`seg ${tipo === k ? "on" : ""}`} onClick={() => setTipo(k)}>{l}</button>))}
        </div><em className="new-hint">O uso em transferência é registrado por “Usar em transferência”, que já cria as prenhezes.</em></div>
      )}
      {tipo === "ajuste" && <div className="field wide"><span>Ajuste</span><div className="segmented">
        <button type="button" className={`seg ${sinal < 0 ? "on" : ""}`} onClick={() => setSinal(-1)}>Baixar do estoque</button>
        <button type="button" className={`seg ${sinal > 0 ? "on" : ""}`} onClick={() => setSinal(1)}>Acrescentar ao lote</button></div>
        <em className="new-hint">Use para corrigir a contagem após conferir o botijão. O lançamento original não é apagado.</em></div>}
      <div className="grid">
        <label className="field"><span>{acrescenta ? "Embriões a acrescentar" : "Quantidade"}</span><Passo v={q} set={setQtd} max={Math.max(1, max)} rotulo="Quantidade" /></label>
        <label className="field"><span>Data</span><input type="date" value={data} onChange={(e) => setData(e.target.value)} /></label>
        {tipo === "venda" && <><label className="field"><span>Comprador</span><input value={quem} onChange={(e) => setQuem(e.target.value)} /></label>
          <label className="field"><span>Valor total <em className="new-hint">· opcional</em></span><input type="number" step="any" value={valor} onChange={(e) => setValor(e.target.value)} placeholder="R$ 0" /></label></>}
        {tipo === "terceiro" && <label className="field wide"><span>Destinatário</span><input value={quem} onChange={(e) => setQuem(e.target.value)} placeholder="ex.: sócio (cota dele)" /></label>}
        {tipo === "descarte" && <label className="field"><span>Motivo</span><select value={motivo} onChange={(e) => setMotivo(e.target.value)}>{["Palheta danificada", "Falha no descongelamento", "Perda no botijão", "Outro"].map((m) => <option key={m}>{m}</option>)}</select></label>}
        {(ent || tipo === "ajuste") && <label className="field wide"><span>{ent ? "Referência" : "Motivo do ajuste"}</span><input value={quem} onChange={(e) => setQuem(e.target.value)} placeholder={ent ? "ex.: congelamento de excedentes" : "ex.: conferência do botijão"} /></label>}
      </div>
      {saida && max < 1 && <div className="aviso">Este embrião não está em estoque.</div>}
      {saida && q > 1 && <div className="aviso aviso-info">Baixa o embrião {lote.cod} e mais {q - 1} embrião(ões) em estoque cadastrados junto com ele, cada um com seu próprio histórico.</div>}
      {acrescenta && <div className="aviso aviso-info">Cria {q} novo(s) registro(s) individual(is) com os mesmos dados deste embrião: origem, doadora, touro, armazenamento e sociedade.</div>}
      <div className="rp-herda"><span>Em estoque (este e os cadastrados junto): <b>{est}</b> → <b>{depois}</b></span><span>A movimentação fica no histórico de cada embrião, com data e responsável.</span></div>
    </Folha>
  );
}
// mesma chave para comparar nomes em todo o sistema: ignora maiúsculas, acentos e espaços repetidos
function chaveNome(s) { return norm(s || "").replace(/\s+/g, " ").trim(); }
// devolve o nome já cadastrado com a mesma chave (mantém a grafia original da base) ou o texto limpo
function nomeCanonico(lista, v) { const t = String(v || "").replace(/\s+/g, " ").trim(); if (!t) return ""; const k = chaveNome(t); return (lista || []).find((x) => chaveNome(x) === k) || t; }
// busca um animal cadastrado por nome ou RGD; escolher da lista liga o registro à ficha do animal
const rgdChave = (s) => norm(s || "").replace(/[^a-z0-9]/g, "").replace(/^rgd?/, "");
function achaAnimal(lista, nome, reg) {
  const r = rgdChave(reg);
  if (r) { const m = (lista || []).filter((x) => x.registro && rgdChave(x.registro) === r); if (m.length === 1) return m[0]; }
  const n = chaveNome(nome);
  if (!n) return null;
  const m = (lista || []).filter((x) => chaveNome(x.nome) === n);
  return m.length === 1 ? m[0] : null;
}
function BuscaAnimal({ rotulo, animais, nome, id, onTexto, onEscolher, onDesvincular, placeholder, semCriar }) {
  const [open, setOpen] = useState(false);
  const [hi, setHi] = useState(-1);
  const q = chaveNome(nome);
  const qr = rgdChave(nome);
  const vinc = id ? (animais || []).find((x) => x.id === id) : null;
  const ms = !q || vinc ? [] : (animais || []).filter((x) => chaveNome(x.nome).includes(q) || (qr.length >= 2 && rgdChave(x.registro).includes(qr))).slice(0, 7);
  const escolher = (x) => { onEscolher(x); setOpen(false); setHi(-1); };
  const onKey = (e) => {
    if (e.key === "ArrowDown") { e.preventDefault(); setOpen(true); setHi((h) => Math.min(ms.length - 1, h + 1)); }
    else if (e.key === "ArrowUp") { e.preventDefault(); setHi((h) => Math.max(0, h - 1)); }
    else if (e.key === "Enter") { if (open && hi >= 0 && ms[hi]) { e.preventDefault(); escolher(ms[hi]); } }
    else if (e.key === "Escape" && open) { e.stopPropagation(); setOpen(false); }
  };
  return (
    <div className="field"><span>{rotulo}</span>
      <div className="auto">
        <input value={nome || ""} placeholder={placeholder} aria-label={rotulo}
          onChange={(e) => { onTexto(e.target.value); setOpen(true); setHi(-1); }} onKeyDown={onKey}
          onFocus={() => setOpen(true)} onBlur={() => setTimeout(() => setOpen(false), 160)} />
        {open && ms.length > 0 && <div className="auto-menu">{ms.map((x, i) => (
          <button type="button" key={x.id} className={`auto-item ${hi === i ? "hi" : ""}`} onMouseDown={(e) => { e.preventDefault(); escolher(x); }} onClick={() => escolher(x)} onMouseEnter={() => setHi(i)}>
            {x.nome}{x.registro ? <span className="auto-rg">{rgdTxt(x.registro)}</span> : <span className="auto-rg">sem RGD</span>}</button>))}</div>}
      </div>
      {vinc ? <span className="rp-vinc"><i aria-hidden="true">✓</i> Ligado à ficha de {vinc.nome}<button type="button" onClick={onDesvincular}>desfazer</button></span>
        : q ? <em className="new-hint">{semCriar ? (ms.length ? "Escolha o animal na lista." : "Nenhum animal cadastrado com esse nome ou RGD.") : ms.length ? "Escolha na lista ou continue: se não existir, será cadastrado ao salvar." : "Novo: será cadastrado na base de animais ao salvar."}</em> : null}
    </div>
  );
}

function FolhaLote({ inicial, envio, onVincularClone, ativos, embrioes, animalReg, localNames, onQuickLocal, leilaoNames, onQuickLeilao, vendedorNames, onQuickVendedor, socioNames, onQuickSocio, onConfirm, onExcluir, onAbrirAnimal, onClose }) {
  const editando = !!(inicial && inicial.id);
  const asps = [...((envio && envio.virtuais) || []), ...(ativos || []).filter((a) => a && a.tipo === "aspiracao" && a.origem !== "genealogia" && (!a.arquivada || (inicial && a.id === inicial.aspiracaoId) || (envio && a.id === envio.aspId)))];
  // embriões já enviados por um pré-cadastro contam para a "aspiração" provisória dele
  const embV = envio && envio.virtuais ? (embrioes || []).map((u) => (u && u.prefRef ? { ...u, aspiracaoId: u.prefRef } : u)) : embrioes;
  const animais = (ativos || []).filter((a) => a && a.tipo === "animal" && a.nome);
  const ehF = (a) => (lc(a.sexo || "").startsWith("f") ? 1 : 0);
  // a mesma base de animais do sistema (plantel e cadastros de referência da genealogia)
  const doadoras = [...animais].sort((x, y) => (x.origem === "genealogia") - (y.origem === "genealogia") || ehF(y) - ehF(x) || x.nome.localeCompare(y.nome));
  const touros = [...animais].sort((x, y) => ehF(x) - ehF(y) || (x.origem === "genealogia") - (y.origem === "genealogia") || x.nome.localeCompare(y.nome));
  // envio direto da ficha: só as aspirações daquela ficha (ou as doadoras do pacote) podem ser a origem
  const opcEnvio = envio ? (envio.opcoes || [envio.aspId]).filter(Boolean) : null;
  const regDe0 = (nome) => (animalReg || {})[lc((nome || "").trim())] || "";
  // preenche doadora, touro, laboratório/criatório e sócios a partir da aspiração (trocar = substitui o que veio de outra aspiração)
  const daAsp = (p, a, trocar) => {
    const doa = a.doadora || "", pai = a.pai || a.touro || "";
    const md = achaAnimal(doadoras, doa, a.regDoadora), mt = achaAnimal(touros, pai, a.regPai);
    const lab = a.laboratorio || a.criatorio || a.ondeEsta || "";
    const pac = a.pacoteId ? (ativos || []).find((x) => x && x.id === a.pacoteId) : null;
    const socs = (a.socios && a.socios.length ? a.socios : pac ? pac.socios || [] : []).filter(Boolean);
    return { ...p, aspiracaoId: a.id,
      doadora: md ? md.nome : doa, regDoadora: md ? md.registro || a.regDoadora || "" : a.regDoadora || regDe0(doa), doadoraId: md ? md.id : "",
      pai: mt ? mt.nome : pai, regPai: mt ? mt.registro || a.regPai || "" : a.regPai || regDe0(pai), touroId: mt ? mt.id : "",
      criatorioOrigem: trocar ? lab : p.criatorioOrigem || lab,
      propriedade: trocar ? p.propriedade || a.ondeEsta || "" : p.propriedade || a.ondeEsta || "",
      partSM: trocar && num(a.porcentagemComprada || (pac && pac.porcentagemComprada)) > 0 ? num(a.porcentagemComprada || pac.porcentagemComprada) : p.partSM,
      socios: trocar || !p.socios.length ? socs.map((s) => ({ id: uid(), nome: s.nome, pct: s.pct })) : p.socios };
  };
  const vazioLote = { origem: "aspiracao", aspiracaoId: "", doadora: "", regDoadora: "", doadoraId: "", pai: "", regPai: "", touroId: "", parceiro: "", origemDesc: "", criatorioOrigem: "", dataCongelamento: "", local: "", propriedade: "", metodo: "", sexado: "", partSM: 100, socios: [], compra: {}, obs: "" };
  const [d, setD] = useState(() => {
    if (inicial) return { regDoadora: "", regPai: "", doadoraId: "", touroId: "", parceiro: "", origemDesc: "", criatorioOrigem: "", ...inicial, socios: (inicial.socios || []).map((s) => ({ ...s })), compra: { ...(inicial.compra || {}) } };
    const a0 = envio && envio.aspId ? asps.find((x) => x.id === envio.aspId) : null;
    return a0 ? daAsp(vazioLote, a0, true) : vazioLote;
  });
  // envio parcial: sugere os embriões da aspiração que ainda não têm destino
  const [qtd, setQtd] = useState(() => { const a0 = envio && envio.aspId ? asps.find((x) => x.id === envio.aspId) : null; const D0 = a0 ? dadosAsp(a0, ativos, embV) : null; return D0 && D0.E != null && D0.disp > 0 ? D0.disp : 1; });
  const enviado = useRef(false);   // trava contra duplo clique: um formulário aberto envia uma vez só
  const [confExc, setConfExc] = useState(false);
  const [todos, setTodos] = useState(false);
  const [concluirAsp, setConcluirAsp] = useState(null);   // null = sugestão automática
  const [conflitos, setConflitos] = useState([]);
  const [decisao, setDecisao] = useState({});   // escolhas do usuário nos conflitos de RGD
  const [reenviar, setReenviar] = useState(false);
  const set = (k, v) => { setD((p) => ({ ...p, [k]: v })); setConflitos([]); };
  const regDe = (nome) => (animalReg || {})[lc((nome || "").trim())] || "";
  const porId = (id) => (id ? animais.find((x) => x.id === id) : null);
  const textoAnimal = (k, rk, idk, lista) => (v) => { setConflitos([]); setDecisao((x) => ({ ...x, [idk]: null })); setD((p) => {
    const m = achaAnimal(lista, v, "");
    if (m) return { ...p, [k]: v, [idk]: m.id, [rk]: m.registro || "" };
    return { ...p, [k]: v, [idk]: "", [rk]: p[idk] ? "" : p[rk] || regDe(v) };
  }); };
  const escolheAnimal = (k, rk, idk) => (x) => { setConflitos([]); setD((p) => ({ ...p, [k]: x.nome, [rk]: x.registro || "", [idk]: x.id })); };
  const asp = d.origem === "aspiracao" ? asps.find((a) => a.id === d.aspiracaoId) : null;
  const D = asp ? dadosAsp(asp, ativos, embV) : null;
  const fechaSozinha = !!(D && !asp.mantidaAtiva && (D.E == null || D.disp - (Number(qtd) || 0) <= 0));
  const concluirEf = !!(D && grupoAtivo(D.grupo) && !fechaSozinha && (concluirAsp == null ? D.E == null : concluirAsp));
  const escolheAsp = (id) => {
    const a = asps.find((x) => x.id === id);
    if (!a) { set("aspiracaoId", ""); return; }
    setConflitos([]); setDecisao({});
    setD((p) => daAsp(p, a, !!envio));
    if (envio) { const Dn = dadosAsp(a, ativos, embV); setQtd(Dn.E != null && Dn.disp > 0 ? Dn.disp : 1); }
  };
  const nd = chaveNome(d.doadora);
  const aspsOrd = [...asps].sort((x, y) => (nd && chaveNome(y.doadora) === nd) - (nd && chaveNome(x.doadora) === nd) || (y.dataAspiracao || "").localeCompare(x.dataAspiracao || ""));
  // RGD: ficha com RGD → só leitura; ficha sem RGD → pode informar aqui e ele é gravado na ficha ao salvar
  const campoReg = (rk, idk, rot) => {
    const an = porId(d[idk]);
    if (an && an.registro) return (
      <div className="field"><span>{rot} <em className="new-hint">· da ficha do animal</em></span><input value={an.registro} readOnly className="rp-ro" aria-label={rot} /></div>);
    return (
      <label className="field"><span>{rot} {an ? <em className="warn">· a ficha de {an.nome} está sem RGD</em> : <em className="new-hint">· {d[rk] && regDe(d[idk === "doadoraId" ? "doadora" : "pai"]) === d[rk] ? "de registros anteriores" : "opcional"}</em>}</span>
        <input value={d[rk] || ""} onChange={(e) => set(rk, e.target.value)} placeholder={an ? "informe: será gravado na ficha do animal" : "RGD, se souber"} />
        {an && onAbrirAnimal && <button type="button" className="rp-link" onClick={() => onAbrirAnimal(an)}>ou corrigir direto na ficha</button>}
      </label>);
  };

  /* Resolve doadora e touro antes de salvar: reaproveita fichas existentes (RGD primeiro, depois nome),
     cadastra o que não existe e nunca sobrescreve um RGD diferente sem perguntar. */
  const resolver = () => {
    const plano = { criar: [], atualizar: [] }, confs = [], nd2 = { ...d };
    [["doadora", "regDoadora", "doadoraId", "doadora", "Fêmea", "Doadora"], ["pai", "regPai", "touroId", "touro", "Macho", "Reprodutor"]].forEach(([k, rk, idk, papel, sexo, categoria]) => {
      const nome = String(d[k] || "").replace(/\s+/g, " ").trim(), reg = String(d[rk] || "").trim(), dec = decisao[idk];
      const usar = (X, novoReg) => { nd2[k] = X.nome; nd2[idk] = X.id; nd2[rk] = novoReg || X.registro || ""; if (novoReg && novoReg !== X.registro) plano.atualizar.push({ id: X.id, registro: novoReg, antes: X.registro || "", papel }); };
      const outroComReg = (exc) => (reg ? animais.filter((x) => x.id !== exc && x.registro && rgdChave(x.registro) === rgdChave(reg)) : []);
      if (!nome && !reg) { nd2[idk] = ""; return; }
      if (dec && dec.tipo === "usar") { const X = porId(dec.id); if (X) { usar(X, dec.gravar ? reg : ""); return; } }
      if (d[idk]) {
        const A = porId(d[idk]);
        if (!A) return;
        if (reg && !A.registro) {
          const o = outroComReg(A.id);
          if (o.length) { confs.push({ papel, msg: `O RGD ${reg} já está na ficha de ${o[0].nome}.`, opcoes: [[`Usar ${o[0].nome}`, { tipo: "usar", id: o[0].id }], ["Corrigir o RGD", { tipo: "limpar" }]] }); return; }
          usar(A, reg); return;
        }
        usar(A, ""); return;
      }
      if (dec && dec.tipo === "novo") { const id = uid(); plano.criar.push({ id, nome, registro: reg, sexo, categoria, papel }); nd2[idk] = id; nd2[k] = nome; return; }
      const porReg = outroComReg(null);
      if (porReg.length === 1) {
        const X = porReg[0];
        if (!nome || chaveNome(X.nome) === chaveNome(nome)) { usar(X, ""); return; }
        confs.push({ papel, msg: `O RGD ${reg} pertence a ${X.nome}, mas o nome informado é “${nome}”.`, opcoes: [[`Usar ${X.nome}`, { tipo: "usar", id: X.id }], ["Corrigir o RGD", { tipo: "limpar" }]] }); return;
      }
      if (porReg.length > 1) { confs.push({ papel, msg: `O RGD ${reg} aparece em ${porReg.length} fichas.`, opcoes: porReg.map((X) => [`Usar ${X.nome}`, { tipo: "usar", id: X.id }]) }); return; }
      const porNome = nome ? animais.filter((x) => chaveNome(x.nome) === chaveNome(nome)) : [];
      if (porNome.length === 1) {
        const X = porNome[0];
        if (!reg || !X.registro) { usar(X, reg && !X.registro ? reg : ""); return; }
        confs.push({ papel, msg: `A ficha de ${X.nome} tem o RGD ${X.registro}, e aqui foi informado ${reg}.`, opcoes: [[`Usar a ficha (RGD ${X.registro})`, { tipo: "usar", id: X.id }], [`Trocar para ${reg} na ficha`, { tipo: "usar", id: X.id, gravar: true }], ["É outro animal: cadastrar", { tipo: "novo" }]] }); return;
      }
      if (porNome.length > 1) { confs.push({ papel, msg: `Há ${porNome.length} fichas com o nome “${nome}”.`, opcoes: porNome.map((X) => [`Usar ${X.nome}${X.registro ? ` (${rgdTxt(X.registro)})` : " (sem RGD)"}`, { tipo: "usar", id: X.id }]) }); return; }
      if (!nome) return;   // só RGD, sem nome: fica no embrião, sem criar ficha
      const id = uid(); plano.criar.push({ id, nome, registro: reg, sexo, categoria, papel }); nd2[idk] = id; nd2[k] = nome;
    });
    return { plano, confs, nd2 };
  };
  const decidir = (papel, op) => {
    const idk = papel === "doadora" ? "doadoraId" : "touroId", rk = papel === "doadora" ? "regDoadora" : "regPai";
    if (op.tipo === "limpar") { setD((p) => ({ ...p, [rk]: "" })); setConflitos([]); return; }
    setDecisao((x) => ({ ...x, [idk]: op })); setConflitos([]); setReenviar(true);
  };
  useEffect(() => { if (reenviar) { setReenviar(false); salvar(); } });   // continua o cadastro depois da escolha no conflito

  const pctSoc = (d.socios || []).reduce((s, x) => s + num(x.pct), 0);
  const ok = (d.doadora || "").trim() && (editando || qtd >= 1) && (!envio || (d.origem === "aspiracao" && d.aspiracaoId));
  const usadoEmTE = editando && ((inicial.movs || []).some((m) => m && m.tipo === "uso") || (ativos || []).some((p) => p && p.embriaoId === inicial.id));
  const nJuntos = editando ? doGrupo(embrioes, grupoDe(inicial)).length : 0;
  const salvar = () => {
    const { plano, confs, nd2 } = resolver();
    if (confs.length) { setConflitos(confs); return; }
    const comp = { ...(nd2.compra || {}) };
    if (nd2.origem === "compra") { comp.leilao = nomeCanonico(leilaoNames, comp.leilao); comp.vendedor = nomeCanonico(vendedorNames, comp.vendedor); }
    if (!editando) { if (enviado.current) return; enviado.current = true; }
    onConfirm({ ...nd2, compra: comp, aspiracaoId: nd2.origem === "aspiracao" ? nd2.aspiracaoId || "" : "",
      criatorioOrigem: nomeCanonico(localNames, nd2.criatorioOrigem), propriedade: nomeCanonico(localNames, nd2.propriedade),
      parceiro: nd2.origem === "parceiro" ? nomeCanonico(socioNames, nd2.parceiro) : nd2.parceiro || "",
      socios: (nd2.socios || []).map((s) => ({ ...s, nome: nomeCanonico(socioNames, s.nome) })) }, qtd, { todos, plano, envioId: envio && !editando ? envio.chave : "", concluirAsp: concluirEf });
  };
  const ORIGENS = [["aspiracao", "Produção própria — Aspiração"], ["compra", "Compra de embriões"], ["parceiro", "Recebimento de sócio ou parceiro"], ["outra", "Outra origem"], ...(d.origem === "existente" ? [["existente", "Estoque existente"]] : [])];
  return (
    <Folha eyebrow="Banco de Embriões" titulo={editando ? `Editar embrião ${inicial.cod}` : envio ? "Enviar ao Banco de Embriões" : "Cadastrar embriões"}
      sub={editando ? "Altera só este embrião, a menos que você marque para aplicar aos que foram cadastrados junto. Entradas e saídas são feitas por movimentação, para manter o histórico." : envio ? "Embriões congelados produzidos nesta aspiração. Os dados da aspiração já vêm preenchidos; complete quantidade, data do congelamento e armazenamento. Pode enviar só parte agora e o restante depois." : "Preencha uma vez: o sistema cria um registro individual para cada embrião e cadastra na base o que ainda não existir (doadora, touro, leilão, criatório)."} onClose={onClose}
      rodape={<>
        {editando && onExcluir && <button className="btn btn-ghost rp-exc" disabled={usadoEmTE} title={usadoEmTE ? "Este embrião já foi usado em transferência e não pode ser excluído. Use “Arquivar”." : ""}
          onClick={() => (confExc ? onExcluir(inicial) : setConfExc(true))}>{confExc ? "Confirmar exclusão" : "Excluir embrião"}</button>}
        <button className="btn btn-ghost" onClick={onClose}>Cancelar</button>
        <button className="btn btn-gold" disabled={!ok} onClick={salvar}>{editando ? "Salvar" : envio ? `Enviar ${qtd} ${qtd > 1 ? "embriões" : "embrião"} ao banco` : qtd > 1 ? `Cadastrar ${qtd} embriões` : "Cadastrar embrião"}</button></>}>
      {!envio && <div className="field wide"><span>Origem dos embriões</span><div className="segmented rp-seg-wrap">
        {ORIGENS.map(([k, l]) => (
          <button key={k} type="button" className={`seg ${d.origem === k ? "on" : ""}`} onClick={() => set("origem", k)}>{l}</button>))}</div></div>}
      {envio && !editando && (() => {
        const opts = asps.filter((a) => opcEnvio.includes(a.id));
        const rot = (a) => `${a.doadora || "Doadora não informada"}${a.pai || a.touro ? ` × ${a.pai || a.touro}` : ""}`;
        return <>
          {opts.length > 1 || (envio.opcoes && !envio.aspId) ? (
            <label className="field wide"><span>Origem dos embriões <em className="new-hint">· doadora × touro do pacote</em></span>
              <select value={d.aspiracaoId || ""} onChange={(e) => escolheAsp(e.target.value)} aria-label="Origem dos embriões">
                <option value="">Escolha a doadora / cruzamento…</option>
                {opts.map((a) => { const x = dadosAsp(a, ativos, embV); return <option key={a.id} value={a.id}>{rot(a)}{a.dataAspiracao ? ` · aspirada ${dataBR(a.dataAspiracao)}` : ""}{x.E != null ? ` · ${x.disp} sem destino` : ""}{x.congelados ? ` · ${x.congelados} já no banco` : ""}</option>; })}
              </select></label>
          ) : null}
          {asp && D ? <div className="aviso aviso-info rp-envio-res"><b>Aspiração de origem: {asp.nome || rot(asp)}</b>
            <span>{[asp.dataAspiracao && `aspirada em ${dataBR(asp.dataAspiracao)}`, D.E != null ? `${D.E} embrião(ões) produzido(s)` : "resultado do laboratório não lançado", `${D.congelados} já enviado(s) ao banco (${D.saldoBanco} em estoque)`, `${D.frescas} transferido(s) a fresco`, D.E != null ? `${D.disp} sem destino` : ""].filter(Boolean).join(" · ")}</span></div>
            : <div className="aviso">Escolha de qual doadora / cruzamento vieram os embriões.</div>}
          {asp && D && !String(asp.id).startsWith("pref:") && grupoAtivo(D.grupo) && (fechaSozinha
            ? <p className="muted small" style={{ margin: "0 0 12px" }}>Com este envio todos os embriões produzidos ficam com destino: a aspiração será <b>concluída automaticamente</b> (card verde, fora da contagem de ativas).</p>
            : <label className="rp-todos"><input type="checkbox" checked={concluirEf} onChange={(e) => setConcluirAsp(e.target.checked)} /> Concluir a aspiração após este envio <span className="muted small">— card verde e fora da contagem de ativas{D.E == null ? "; o resultado do laboratório não foi lançado" : ` · ainda restariam ${Math.max(0, D.disp - qtd)} embrião(ões) sem destino`}. Pode ser reaberta depois.</span></label>)}
        </>;
      })()}
      {d.origem === "existente" && <div className="aviso">Embrião que a SM já possuía antes do sistema, sem aspiração cadastrada.</div>}
      {confExc && <div className="aviso">O embrião {inicial.cod} e o histórico dele serão excluídos. Os outros embriões não são afetados. Clique em “Confirmar exclusão” para continuar.</div>}
      {editando && nJuntos > 1 && <label className="rp-todos"><input type="checkbox" checked={todos} onChange={(e) => setTodos(e.target.checked)} /> Aplicar estas alterações aos {nJuntos} embriões cadastrados junto com este</label>}
      {conflitos.length > 0 && <div className="rp-conflito" role="alert">
        <b>Confira antes de salvar</b>
        {conflitos.map((c, i) => (
          <div key={i} className="rp-conf-i"><span><em>{c.papel === "doadora" ? "Doadora" : "Touro"}:</em> {c.msg}</span>
            <div>{c.opcoes.map(([rot, op]) => <button type="button" key={rot} className="btn btn-ghost btn-mini" onClick={() => decidir(c.papel, op)}>{rot}</button>)}</div></div>))}
      </div>}
      <div className="rp-bloco">Doadora e touro</div>
      <div className="grid">
        <BuscaAnimal rotulo="Doadora" animais={doadoras} nome={d.doadora} id={d.doadoraId} placeholder="buscar por nome ou RGD"
          onTexto={textoAnimal("doadora", "regDoadora", "doadoraId", doadoras)} onEscolher={escolheAnimal("doadora", "regDoadora", "doadoraId")} onDesvincular={() => setD((p) => ({ ...p, doadoraId: "", regDoadora: "" }))} />
        {campoReg("regDoadora", "doadoraId", "RGD da doadora")}
        {d.doadora && <div className="field wide clone-l"><DicaClone nome={d.doadora} ativos={ativos} onVincular={onVincularClone} /></div>}
        <BuscaAnimal rotulo="Touro" animais={touros} nome={d.pai} id={d.touroId} placeholder="buscar por nome ou RGD"
          onTexto={textoAnimal("pai", "regPai", "touroId", touros)} onEscolher={escolheAnimal("pai", "regPai", "touroId")} onDesvincular={() => setD((p) => ({ ...p, touroId: "", regPai: "" }))} />
        {campoReg("regPai", "touroId", "RGD do touro")}
        {d.pai && <div className="field wide clone-l"><DicaClone nome={d.pai} ativos={ativos} onVincular={onVincularClone} /></div>}
      </div>
      <div className="rp-bloco">Origem</div>
      <div className="grid">
        {d.origem === "aspiracao" && !envio && <label className="field wide"><span>Aspiração cadastrada <em className="new-hint">· opcional</em></span>
          <select value={d.aspiracaoId || ""} onChange={(e) => escolheAsp(e.target.value)}><option value="">Nenhuma (aspiração não cadastrada no sistema)</option>
            {aspsOrd.map((a) => { const x = dadosAsp(a, ativos, embV); return <option key={a.id} value={a.id}>{a.nome}{a.dataAspiracao ? ` · ${dataBR(a.dataAspiracao)}` : ""}{x.E != null ? ` · ${x.disp} a transferir` : ""}</option>; })}</select></label>}
        <label className="field"><span>Criatório de origem <em className="new-hint">· onde foram produzidos ou de onde vieram</em></span>
          <AutoField value={d.criatorioOrigem || ""} onChange={(v) => set("criatorioOrigem", v)} suggestions={localNames} onCreate={onQuickLocal} placeholder="buscar ou cadastrar criatório" /></label>
        {d.origem === "parceiro" && <label className="field"><span>Recebido de <em className="new-hint">· sócio ou parceiro</em></span><AutoField value={d.parceiro || ""} onChange={(v) => set("parceiro", v)} suggestions={socioNames} onCreate={onQuickSocio} placeholder="buscar ou cadastrar" /></label>}
        {d.origem === "outra" && <label className="field"><span>Descreva a origem</span><input value={d.origemDesc || ""} onChange={(e) => set("origemDesc", e.target.value)} placeholder="ex.: doação, permuta" /></label>}
        {d.origem === "compra" && <>
          <label className="field"><span>Leilão</span><AutoField value={d.compra.leilao || ""} onChange={(v) => setD((p) => ({ ...p, compra: { ...p.compra, leilao: v } }))} suggestions={leilaoNames} onCreate={onQuickLeilao} placeholder="buscar ou cadastrar leilão" /></label>
          <label className="field"><span>Vendedor <em className="new-hint">· opcional</em></span><AutoField value={d.compra.vendedor || ""} onChange={(v) => setD((p) => ({ ...p, compra: { ...p.compra, vendedor: v } }))} suggestions={vendedorNames} onCreate={onQuickVendedor} placeholder="buscar ou cadastrar vendedor" /></label>
          <label className="field"><span>Data da compra</span><input type="date" value={d.compra.data || ""} onChange={(e) => setD((p) => ({ ...p, compra: { ...p.compra, data: e.target.value } }))} /></label>
          <label className="field"><span>Valor da compra <em className="new-hint">· informativo</em></span><input type="number" step="any" value={d.compra.valor || ""} onChange={(e) => setD((p) => ({ ...p, compra: { ...p.compra, valor: e.target.value } }))} placeholder="R$ 0" /></label>
        </>}
        {!editando && <label className="field"><span>Quantidade de embriões <em className="new-hint">· {qtd > 1 ? `${qtd} registros individuais` : "1 registro"}</em></span><Passo v={qtd} set={setQtd} max={999} rotulo="Quantidade de embriões" /></label>}
        <label className="field"><span>Data do congelamento</span><input type="date" value={d.dataCongelamento || ""} onChange={(e) => set("dataCongelamento", e.target.value)} /></label>
        <label className="field"><span>Método <em className="new-hint">· opcional</em></span><select value={d.metodo || ""} onChange={(e) => set("metodo", e.target.value)}><option value="">—</option>{["Vitrificação", "Direct Transfer (DT)", "Congelamento lento"].map((m) => <option key={m}>{m}</option>)}</select></label>
        <label className="field"><span>Sexado <em className="new-hint">· opcional</em></span><select value={d.sexado || ""} onChange={(e) => set("sexado", e.target.value)}><option value="">Não</option><option>Fêmea</option><option>Macho</option></select></label>
      </div>
      <div className="rp-bloco">Armazenamento</div>
      <div className="grid">
        <label className="field"><span>Fazenda / central de armazenamento</span><AutoField value={d.propriedade || ""} onChange={(v) => set("propriedade", v)} suggestions={localNames} onCreate={onQuickLocal} placeholder="buscar ou cadastrar fazenda" /></label>
        <label className="field"><span>Botijão e caneca</span><input value={d.local || ""} onChange={(e) => set("local", e.target.value)} placeholder="ex.: Botijão 2 · Caneca 4" /></label>
      </div>
      {D && D.E != null && !editando && qtd > D.disp && <div className="aviso">A aspiração tem {D.disp} embrião(ões) ainda sem destino. Confira a quantidade antes de cadastrar.</div>}
      {envio && D && D.E == null && !editando && <div className="aviso">O resultado do laboratório desta aspiração não foi lançado, então o sistema não confere o saldo. Se possível, informe os embriões produzidos na ficha.</div>}
      <div className="rp-bloco">Propriedade</div>
      <div className="grid">
        <label className="field"><span>Participação da SM (%)</span><input type="number" step="any" value={d.partSM ?? ""} onChange={(e) => set("partSM", e.target.value)} /></label>
        <label className="field"><span>Observações <em className="new-hint">· opcional</em></span><input value={d.obs || ""} onChange={(e) => set("obs", e.target.value)} /></label>
      </div>
      <div className="field wide"><span>Sócios {d.socios.length > 0 && pctSoc !== 100 && <em className="warn"> · soma {pctSoc}% (deve fechar 100%)</em>}</span>
        {(d.socios || []).map((s) => (
          <div className="socio-row" key={s.id}>
            <div className="socio-auto"><AutoField value={s.nome} onChange={(v) => setD((p) => ({ ...p, socios: p.socios.map((x) => (x.id === s.id ? { ...x, nome: v } : x)) }))} suggestions={socioNames} onCreate={onQuickSocio} placeholder="buscar ou cadastrar sócio" /></div>
            <input type="number" step="any" placeholder="%" value={s.pct} onChange={(e) => { const v = e.target.value; setD((p) => ({ ...p, socios: p.socios.map((x) => (x.id === s.id ? { ...x, pct: v } : x)) })); }} style={{ maxWidth: 80 }} />
            <button className="btn btn-mini" onClick={() => setD((p) => ({ ...p, socios: p.socios.filter((x) => x.id !== s.id) }))}>remover</button>
          </div>
        ))}
        <button type="button" className="btn btn-ghost btn-mini" style={{ alignSelf: "flex-start" }} onClick={() => setD((p) => ({ ...p, socios: [...p.socios, { id: uid(), nome: "", pct: 0 }] }))}>+ Adicionar sócio</button>
      </div>
    </Folha>
  );
}

/* ficha da doadora: produção de embriões calculada só pelos lotes ligados a ela (doadoraId) */
const lotesDaDoadora = (embrioes, id) => (id ? (embrioes || []).filter((l) => l && l.doadoraId === id) : []);
function producaoDoadora(lotes) {
  const t = { entrada: 0, uso: 0, venda: 0, terceiro: 0, descarte: 0, ajuste: 0, saldo: 0 };
  (lotes || []).forEach((l) => { const r = resumoLote(l); ["entrada", "uso", "venda", "terceiro", "descarte", "ajuste"].forEach((k) => { t[k] += r[k]; }); if (!l.arquivado) t.saldo += r.saldo; });
  return t;
}
function origemLoteTxt(l, ativos) {
  const asp = l.aspiracaoId ? (ativos || []).find((x) => x && x.id === l.aspiracaoId) : null;
  if (asp) return (asp.dataAspiracao || asp.dataAsp) ? `Aspiração de ${dataBR(asp.dataAspiracao || asp.dataAsp)}` : asp.nome;
  if (l.origem === "aspiracao") return "Aspiração própria (não cadastrada no sistema)";
  if (l.origem === "compra") return [l.compra && l.compra.leilao, l.compra && l.compra.vendedor, l.compra && l.compra.valor ? fmt(num(l.compra.valor)) : ""].filter(Boolean).join(" · ") || "Compra";
  if (l.origem === "parceiro") return `Recebido de ${l.parceiro || "sócio ou parceiro"}`;
  if (l.origem === "outra") return l.origemDesc || "Outra origem";
  return "Já existia antes do sistema";
}
function SecaoEmbrioesDoadora({ a, embrioes, ativos, onIrLote }) {
  const lotes = lotesDaDoadora(embrioes, a.id);
  if (!lotes.length) return null;
  const P = producaoDoadora(lotes);
  // embriões individuais agrupados de volta no lote em que foram cadastrados
  const gs = {};
  lotes.forEach((u) => { const g = grupoDe(u); (gs[g] || (gs[g] = [])).push(u); });
  const grupos = Object.entries(gs).map(([gid, us]) => {
    us.sort((x, y) => (x.seq || 0) - (y.seq || 0));
    const t = us.reduce((s, u) => { const r = resumoLote(u); s.entrada += r.entrada + Math.max(0, r.ajuste); if (!u.arquivado) s.saldo += r.saldo; return s; }, { entrada: 0, saldo: 0 });
    return { gid, l: us[0], us, ...t };
  }).sort((x, y) => (x.l.dataCongelamento || "").localeCompare(y.l.dataCongelamento || "") || codLote(x.l).localeCompare(codLote(y.l)));
  const cruz = {};
  grupos.forEach((g) => {
    const l = g.l, k = l.touroId || norm(l.pai || "").trim() || "—";
    const c = cruz[k] || (cruz[k] = { touro: l.pai || "Touro não informado", reg: l.regPai || "", lotes: 0, emb: 0, saldo: 0 });
    c.lotes++; c.emb += g.us.reduce((s, u) => s + resumoLote(u).entrada, 0); c.saldo += g.saldo; if (!c.reg && l.regPai) c.reg = l.regPai;
  });
  // histórico: uma linha por evento (a produção de 10 embriões é UM evento, mesmo com 10 registros individuais)
  const ev = {};
  grupos.forEach((g) => {
    g.us.forEach((u) => (u.movs || []).filter(Boolean).forEach((m) => {
      const k = `${g.gid}:${m.grupo || m.id}`;
      const e = ev[k] || (ev[k] = { k, g, m, qtd: 0, n: 0, refs: [] });
      e.qtd += m.tipo === "local" ? 0 : Math.round(num(m.qtd)); e.n += 1;
      if (m.ref && !e.refs.includes(m.ref)) e.refs.push(m.ref);
    }));
  });
  const evs = Object.values(ev);
  grupos.forEach((g) => {   // a primeira entrada de cada lote é a produção
    const ent = evs.filter((e) => e.g === g && e.m.tipo === "entrada").sort((x, y) => (x.m.data || "").localeCompare(y.m.data || "") || (x.m.criadoEm || "").localeCompare(y.m.criadoEm || ""))[0];
    if (ent) ent.primeira = true;
  });
  evs.sort((x, y) => (y.m.data || "").localeCompare(x.m.data || "") || (y.m.criadoEm || "").localeCompare(x.m.criadoEm || ""));
  const vend = P.venda + P.terceiro;
  return (
    <div className="fsec rp-sec" id="fx-emb"><div className="fsec-h">Produção de Embriões</div>
      <div className="rp-saldos rp-doa">
        <div><span>Produzidos</span><b>{P.entrada}</b></div>
        <div className="final"><span>Congelados disponíveis</span><b>{P.saldo}</b></div>
        <div><span>Utilizados em TE</span><b>{P.uso}</b></div>
        <div><span>Vendidos / terceiros</span><b>{vend}</b></div>
        {P.descarte > 0 && <div><span>Descartados</span><b>{P.descarte}</b></div>}
        {P.ajuste !== 0 && <div><span>Ajustes</span><b>{P.ajuste > 0 ? "+" : "−"} {Math.abs(P.ajuste)}</b></div>}
      </div>
      <p className="muted small">Calculado pelos {lotes.length} embrião(ões) individuais do Banco ligados a esta doadora, em {grupos.length} cadastro(s).</p>
      <div className="rp-sub">Produções e entradas ({grupos.length})</div>
      {grupos.map((g) => (
        <button type="button" className="rp-prow" key={g.gid} onClick={() => onIrLote(g.gid)}>
          <span><b>{g.l.dataCongelamento ? dataBR(g.l.dataCongelamento) : "Sem data"}{g.l.pai ? ` · × ${g.l.pai}` : ""}</b><small>{[ORIGEM_CURTA[g.l.origem] || "Origem", g.l.criatorioOrigem, [g.l.propriedade, g.l.local].filter(Boolean).join(" · "), `cadastro ${codLote(g.l)}`].filter(Boolean).join(" · ")}</small></span>
          <span className="rp-saldo"><b className={g.saldo ? "" : "zero"}>{g.saldo}</b><small>de {g.entrada}</small></span>
        </button>))}
      <div className="rp-sub">Cruzamentos</div>
      <div className="rp-cruz">{Object.values(cruz).sort((x, y) => y.emb - x.emb).map((c) => (
        <div key={c.touro + c.reg}><b>× {c.touro}</b>{c.reg && <small>{rgdTxt(c.reg)}</small>}<span>{c.emb} embrião(ões) · {c.saldo} disponível(is)</span></div>))}</div>
      <div className="rp-sub">Histórico de produção e movimentações</div>
      <ol className="rp-tl">{evs.map(({ k, g, m, qtd, primeira, n, refs }) => {
        const s = sinalMov(m), l = g.l;
        const recs = refs.filter((x) => x.startsWith("TE na receptora ")).map((x) => x.slice(16));
        const refTxt = recs.length > 1 && recs.length === refs.length ? `TE nas receptoras ${recs.join(", ")}` : refs.join(" · ");
        return (
          <li key={k} className={primeira ? "prod" : s < 0 ? "saida" : ""}>
            <div className="rp-tl-h"><b>{dataBR(m.data) || "Sem data"}</b> — {primeira ? (ORIGEM_CURTA[l.origem] || "Entrada") : m.tipo === "ajuste" ? `Ajuste de inventário (${s > 0 ? "+" : "−"})` : (MOV_TIPOS[m.tipo] || [m.tipo])[0]}<span className="muted"> · cadastro {codLote(l)}</span></div>
            {primeira ? (
              <ul>
                <li>Touro: {l.pai || "não informado"}{l.regPai ? ` (${rgdTxt(l.regPai)})` : ""}</li>
                <li>Embriões congelados: {qtd}</li>
                <li>Local de armazenamento: {[l.propriedade, l.local].filter(Boolean).join(" · ") || "não informado"}</li>
                {l.criatorioOrigem && <li>Criatório de origem: {l.criatorioOrigem}</li>}
                <li>Origem: {origemLoteTxt(l, ativos)}</li>
              </ul>
            ) : <div className="muted small">{m.tipo === "local" ? `${refTxt} · ${n} embrião(ões)` : `${s > 0 ? "+" : s < 0 ? "−" : ""}${qtd} embrião(ões)${refTxt ? ` · ${refTxt}` : ""}`}</div>}
          </li>); })}</ol>
    </div>
  );
}

function Detalhe({ a, onVincularClone, onEdit, onClose, onDelete, onUpdate, onAtualizarOutro, onVirarPacote, onDesfazerPacote, onExcluirDoadora, onAbrir, ativos, embrioes, canDelete, socioNamesGlobais, onQuickSocio, onNascer, onGerarPrenhez, onConfirm, onRepro, onIrLote }) {
  useTravaFundo();
  useEffect(() => {
    const h = (e) => { if (e.key === "Escape") onClose(); };
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  }, [onClose]);
  if (!a) return null;
  const f = finance(a);
  const fase = faseAnimal(a, ativos);
  const com = f.com;
  const pctSocios = (a.socios || []).filter(Boolean).reduce((s, x) => s + num(x.pct), 0);
  const titulo = ehPacote(a) ? (TIPO_PAC_TXT[a.subtipo] || "Pacote") : { animal: "Animal", prenhez: "Prenhez", aspiracao: "Aspiração" }[a.tipo];
  const pac = pacoteDe(ativos, a);           // esta ficha é uma doadora de pacote?
  const doPac = !!a.pacoteId;
  const filhosPac = ehPacote(a) ? doPacote(ativos, a.id) : [];
  const mostraCom = !doPac && a.origem !== "genealogia" && (f.com.total > 0 || comissaoPagamentosDe(a).length > 0);
  // Valor herdado por rateio: prenhez/aspiração sem valor próprio que puxa o custo da aspiração de origem
  // (dividido entre as prenhezes geradas). Só para EXIBIR — nada é copiado/gravado, patrimônio não duplica.
  const fr = (!ehPacote(a) && !doPac && a.origem !== "genealogia") ? finRelDe(a, ativos) : null;
  const herdado = !!(fr && fr.root && fr.root.id !== a.id && fr.f && fr.f.total > 0.004);
  const fd = herdado ? fr.f : f;
  const totRoot = herdado ? finance(fr.root).total : 0;
  // cria nascida que JÁ tem valor próprio (ex.: compra adicional): além da própria, mostra o valor base
  // herdado da prenhez. A base já está contada na origem — é só informativa, não soma em dobro no total.
  const nascBase = (a.tipo === "animal" && !herdado) ? baseNascimento(a, ativos) : null;
  const Info = ({ l, v }) => (v || v === 0 ? <div className="info"><span>{l}</span><b>{v}</b></div> : null);
  const socioNames = (a.socios || []).filter(Boolean).map((s) => s.nome).filter(Boolean);

  const setPago = (i, vp) => onUpdate({ ...a, parcelasList: f.list.map((p, idx) => idx === i ? { ...p, valorPago: vp, auto: false, dataPagamento: vp > 0 ? today() : "" } : p) });
  const setParcela = (i, k, v) => onUpdate({ ...a, parcelasList: f.list.map((p, idx) => idx === i ? { ...p, [k]: v } : p) });

  const vendas = vendasDo(a);
  const partAtual = participacaoAtual(a);
  const socAtual = (a.sociedadeAtual || a.socios || []).filter(Boolean);
  const socVenda = sociedadeComDono(a);
  const socBase = (a.sociedadeBase && a.sociedadeBase.length) ? a.sociedadeBase : socVenda;

  const recomputeSoc = (base, lista) => {
    const parts = (lista || []).filter((v) => v.tipo === "Venda de participação" && Array.isArray(v.linhas))
      .slice().sort((x, y) => (x.data || "").localeCompare(y.data || ""));
    let cur = (base || []).map((s) => ({ ...s }));
    parts.forEach((v) => { cur = aplicarVendaSociedade(cur, v.linhas); });
    return cur;
  };

  const addVenda = (v) => {
    const hist = { id: uid(), data: today(), tipo: "Venda registrada", desc: `${v.tipo}${v.pctVendida ? " — " + v.pctVendida + "%" : ""} por ${fmt(v.valor)}`, responsavel: "" };
    const patch = { ...a, vendas: [...vendas, v], historico: [...(a.historico || []), hist] };
    if (v.tipo === "Venda de participação") {
      const antes = socVenda;
      if (!(a.sociedadeBase && a.sociedadeBase.length)) {
        patch.sociedadeBase = antes.map((s) => ({ id: uid(), nome: s.nome, pct: num(s.pct), obs: s.obs || "" }));
      }
      const depois = aplicarVendaSociedade(antes, v.linhas);
      patch.sociedadeAtual = depois;
      const compradores = [...new Set((v.linhas || []).map((l) => (l.comprador || "").trim()).filter(Boolean))];
      patch.sociedadeHist = [...(a.sociedadeHist || []), {
        id: uid(), data: v.data || today(), vendaId: v.id,
        vendaDesc: `Venda de participação · ${fmt(v.valor)}`,
        antes, depois, linhas: v.linhas || [], comprador: compradores.join(", "), obs: v.obs || "",
      }];
      // cria compradores novos no banco global de sócios
      (v.linhas || []).forEach((l) => { if (l.comprador && onQuickSocio) onQuickSocio(l.comprador.trim()); });
    }
    onUpdate(patch);
  };

  const delVendaExec = (id) => {
    const restantes = vendas.filter((v) => v.id !== id);
    const patch = { ...a, vendas: restantes };
    const base = (a.sociedadeBase && a.sociedadeBase.length) ? a.sociedadeBase : socAtual;
    patch.sociedadeAtual = recomputeSoc(base, restantes);
    patch.sociedadeHist = (a.sociedadeHist || []).filter((h) => h.vendaId !== id);
    onUpdate(patch);
  };
  const delVenda = (id) => {
    if (!onConfirm) return delVendaExec(id);
    onConfirm({ titulo: "Excluir esta venda?", mensagem: "A venda será removida e a sociedade será recalculada. Esta ação não pode ser desfeita.", usos: [], botoes: [{ label: "Excluir", tone: "danger", onClick: () => { delVendaExec(id); onConfirm(null); } }] });
  };
  const setSociedadeAtual = (linhas) => onUpdate({ ...a, sociedadeAtual: (linhas || []).filter((s) => s && (s.nome || s.pct)) });
  const inativar = (motivo) => onUpdate({ ...a, situacao: "Inativo", inativadoMotivo: motivo, inativadoEm: today(),
    historico: [...(a.historico || []), { id: uid(), data: today(), tipo: "Inativação", desc: `Inativado: ${motivo}`, responsavel: "" }] });
  const reativar = () => onUpdate({ ...a, situacao: "Ativo", inativadoMotivo: "", inativadoEm: "",
    historico: [...(a.historico || []), { id: uid(), data: today(), tipo: "Reativação", desc: "Reativado", responsavel: "" }] });
  const addPesagem = (p) => onUpdate({ ...a, pesagens: [...(a.pesagens || []), p] });
  const delPesagem = (id) => onUpdate({ ...a, pesagens: (a.pesagens || []).filter((p) => p.id !== id) });

  const addCompraAdic = (c, socLinhas) => {
    const antes = partAtual;
    const depois = Math.round((antes + num(c.pctAdicional)) * 100) / 100;
    const valorTotal = num(c.valor) || num(c.valorParcela) * Math.max(0, Math.round(num(c.parcelas)));
    const hist = { id: uid(), data: c.data || today(), tipo: "Compra adicional", desc: `+${num(c.pctAdicional)}% por ${fmt(valorTotal)}`, responsavel: "" };
    const antesSoc = socAtual;
    const depoisSoc = (socLinhas || []).filter((s) => s && (s.nome || s.pct)).map((s) => ({ id: uid(), nome: (s.nome || "").trim(), pct: num(s.pct), obs: s.obs || "" }));
    const patch = { ...a, comprasAdic: [...(a.comprasAdic || []), c], historico: [...(a.historico || []), hist] };
    if (depoisSoc.length) patch.sociedadeAtual = depoisSoc;
    patch.sociedadeHist = [...(a.sociedadeHist || []), {
      id: uid(), data: c.data || today(), compraId: c.id, tipoMov: "compra",
      vendaDesc: `Compra adicional +${num(c.pctAdicional)}% · ${fmt(valorTotal)}`,
      participacaoAntes: antes, participacaoDepois: depois, pctAdicional: num(c.pctAdicional),
      antes: antesSoc, depois: depoisSoc.length ? depoisSoc : antesSoc, obs: c.obs || "",
    }];
    (socLinhas || []).forEach((s) => { if (s.nome && onQuickSocio) onQuickSocio(s.nome.trim()); });
    onUpdate(patch);
  };
  const delCompraAdicExec = (id) => {
    const patch = { ...a, comprasAdic: (a.comprasAdic || []).filter((c) => c.id !== id) };
    patch.sociedadeHist = (a.sociedadeHist || []).filter((h) => h.compraId !== id);
    onUpdate(patch);
  };
  const delCompraAdic = (id) => {
    if (!onConfirm) return delCompraAdicExec(id);
    onConfirm({ titulo: "Excluir esta compra adicional?", mensagem: "A compra e suas parcelas serão removidas do cálculo. As parcelas originais não são afetadas. Esta ação não pode ser desfeita.", usos: [], botoes: [{ label: "Excluir", tone: "danger", onClick: () => { delCompraAdicExec(id); onConfirm(null); } }] });
  };
  const comprasAdic = (a.comprasAdic || []).filter(Boolean);

  return (
    <div className="modal-bg" onClick={onClose}>
      <div className="modal ficha" onClick={(e) => e.stopPropagation()}>
        <div className="ficha-hero no-media">
          <div className="ficha-hero-info">
            <div className="eyebrow">{titulo}{a.raca ? ` · ${a.raca}` : ""}{a.origem === "genealogia" ? " · ancestral" : ""}</div>
            <h2 className="serif">{a.nome}</h2>
            <div className="chips">
              {fase && <Badge tone="fase">{fase}</Badge>}
              {a.tipo === "prenhez" && a.origem !== "genealogia" ? (() => { const fz = statusPrenhez(a); return <Badge tone={fz.tone}>{fz.txt}</Badge>; })()
                : a.tipo === "aspiracao" && a.origem !== "genealogia" ? (() => { const D = dadosAsp(a, ativos, embrioes); return <Badge tone={D.st[1]}>{D.st[0]}</Badge>; })()
                : a.status && a.tipo !== "animal" && <Badge tone={statusTone(a.status)}>{a.status}</Badge>}
              {a.registro && <Badge tone="gold">Reg. {a.registro}</Badge>}
              {a.tipo === "animal" && a.nascimento && <Badge tone="gold">{idade(a.nascimento)}</Badge>}
              {a.ondeEsta && <Badge tone="gold"><Ico n="local" size={12} /> {a.ondeEsta}</Badge>}
              {((a.tipo === "prenhez" && qtdTotal(a) > 1) || (a.tipo === "aspiracao" && qtdConvertidos(a) > 0)) && <Badge tone="gold">Restam {qtdRest(a)} de {qtdTotal(a)}</Badge>}
              {a.tipo !== "prenhez" && alertaParto(a) === "atrasado" && <Badge tone="neg">Parto atrasado</Badge>}
              {a.tipo !== "prenhez" && ["hoje", "7", "15", "30"].includes(alertaParto(a)) && <Badge tone="gold">Parto em {diasAteParto(a)} dia(s)</Badge>}
              {a.origemLabel && (() => { const org = a.origemId && (ativos || []).find((x) => x.id === a.origemId); return <span onClick={() => org && onAbrir && onAbrir(org)} style={{ cursor: org ? "pointer" : "default" }}><Badge tone="gold">Origem: {a.origemLabel}{org ? " ↗" : ""}</Badge></span>; })()}
              {doPac && <span onClick={() => pac && onAbrir && onAbrir(pac)} style={{ cursor: pac ? "pointer" : "default" }}><Badge tone="gold">{pac ? `${rotuloPacote(pac)} ↗` : "Pacote não encontrado"}</Badge></span>}
              {ehPacote(a) && <Badge tone="gold">{filhosPac.length} doadora(s)</Badge>}
            </div>
            <div className="ficha-actions"><button className={`btn ${a.tipo === "animal" ? "btn-gold" : "btn-ghost"}`} onClick={onEdit}>Editar</button>
              {a.tipo === "aspiracao" && a.origem !== "genealogia" && onRepro && <button className="btn btn-gold" onClick={() => onRepro("transf", a)}>Gerar prenhez</button>}
              {((a.tipo === "aspiracao" && a.origem !== "genealogia") || (ehPacote(a) && a.subtipo !== "prenhez")) && onRepro &&
                <button className="btn btn-ghost" onClick={() => onRepro("banco", a)} title="Registrar no Banco de Embriões os embriões congelados produzidos nesta aspiração">Enviar ao Banco de Embriões</button>}
              {a.tipo === "aspiracao" && a.origem !== "genealogia" && onRepro && (() => { const D = dadosAsp(a, ativos, embrioes);
                return a.concluidaManual || D.grupo === "concluido" ? <button className="btn btn-ghost" onClick={() => onRepro("reabrirAsp", a)}>Reabrir aspiração</button>
                  : D.grupo === "pendente" || D.grupo === "andamento" ? <button className="btn btn-ghost" onClick={() => onRepro("concluirAsp", a)}>Concluir aspiração</button> : null; })()}
              {a.tipo === "prenhez" && a.origem !== "genealogia" && onRepro && (() => {
                const fz = faseReprod(a);
                const filhos = (ativos || []).filter((x) => x && x.tipo === "animal" && x.origemId === a.id);
                const viva = qtdRest(a) > 0 && !fz.cancel && !["Vendida", "Perda gestacional"].includes(fz.txt) && (fz.k !== "enc" || fz.txt === "Não confirmada");
                const temDiag = a.diagnostico === "positivo" || a.diagnostico === "negativo" || !!a.dataConfirmacao;
                return <>
                  {viva && <button className="btn btn-gold" onClick={() => onRepro("nasc", a)}><Ico n="nascer" size={16} /> Nasceu</button>}
                  {viva && <button className="btn btn-ghost" onClick={() => onRepro("diag", a)}>{temDiag ? "Corrigir diagnóstico" : "Lançar diagnóstico"}</button>}
                  {viva && fz.k !== "enc" && <button className="btn btn-ghost" onClick={() => onRepro("perda", a)}>Registrar perda</button>}
                  {filhos.length > 0 && <button className="btn btn-ghost" onClick={() => onAbrir(filhos[filhos.length - 1])}>Ver animal</button>}
                </>;
              })()}
              {onVirarPacote && (a.tipo === "prenhez" || a.tipo === "aspiracao") && !doPac && !a.origemId && !a.loteOrigemId && a.origem !== "genealogia" &&
                <button className="btn btn-ghost" onClick={() => onVirarPacote(a)} title="Transforma esta compra num pacote e acrescenta outras mães doadoras no mesmo card">+ Mais doadoras (pacote)</button>}
              {ehPacote(a) && onDesfazerPacote && <button className="btn btn-ghost" onClick={() => onDesfazerPacote(a)} title="Volta a ser cadastro individual: a compra volta para a ficha de uma doadora">Desfazer pacote</button>}
              {canDelete && <button className="btn btn-ghost" onClick={onDelete}>Excluir</button>}<button className="x abs" onClick={onClose} aria-label="Fechar"><Ico n="fechar" size={18} /></button></div>
          </div>
        </div>

        <nav className="ficha-nav" aria-label="Seções da ficha">
          {[["fx-pac", "Doadoras"], ["fx-repro", "Reprodução"], ["fx-origem", "Origem"], ["fx-emb", "Embriões"], ["fx-fin", "Financeiro"], ["fx-com", "Comissão"], ["fx-gen", "Genealogia"], ["fx-dados", "Dados"], ["fx-parc", "Parcelas"], ["fx-soc", "Sociedade"], ["fx-pes", "Pesagens"], ["fx-vend", "Vendas"], ["fx-hist", "Histórico"]].filter(([id]) => { if (id === "fx-pac") return ehPacote(a); if (id === "fx-fin") return !doPac; if (id === "fx-com") return mostraCom; if (id === "fx-gen") return !ehPacote(a); if (id === "fx-repro") return a.tipo === "prenhez" || a.tipo === "aspiracao"; if (id === "fx-origem") return a.tipo === "animal" && a.origem !== "genealogia"; if (id === "fx-emb") return a.tipo === "animal" && lotesDaDoadora(embrioes, a.id).length > 0; const proprio = a.tipo === "animal" && a.origem !== "genealogia"; if (id === "fx-pes" || id === "fx-vend") return proprio; if (id === "fx-soc") return proprio || (a.socios || []).length > 0; if (id === "fx-parc") return f.nParc > 0 || comprasAdic.length > 0; return true; }).map(([id, t]) => (
            <button key={id} type="button" onClick={() => { const el = document.getElementById(id); if (el) el.scrollIntoView({ behavior: "smooth", block: "start" }); }}>{t}</button>
          ))}
        </nav>
        <div className="modal-body">
          {(a.tipo === "prenhez" || a.tipo === "aspiracao") && a.origem !== "genealogia" && <SecaoRepro a={a} ativos={ativos} embrioes={embrioes} onAbrir={onAbrir} onIrLote={onIrLote || (() => {})} onAcao={onRepro} />}
          {a.tipo === "animal" && a.origem !== "genealogia" && onRepro && <SecaoOrigem a={a} ativos={ativos} embrioes={embrioes} onAbrir={onAbrir} onIrLote={onIrLote || (() => {})} onAcao={onRepro} />}
          {a.tipo === "animal" && <SecaoEmbrioesDoadora a={a} embrioes={embrioes} ativos={ativos} onIrLote={onIrLote || (() => {})} />}
          {ehPacote(a) && <SecaoPacote p={a} ativos={ativos} embrioes={embrioes} onAbrir={(x) => onAbrir && onAbrir(x)} onRepro={onRepro || (() => {})} onAtualizar={onAtualizarOutro || onUpdate} onEditar={onEdit} onExcluirDoadora={onExcluirDoadora} />}
          {doPac && (
            <div className="aviso aviso-info pac-aviso" id="fx-fin">Compra, parcelas e comissão desta doadora estão no <b>{pac ? rotuloPacote(pac) : "pacote"}</b> e entram uma única vez nos totais.
              {pac && <button type="button" className="rp-infolink" onClick={() => onAbrir && onAbrir(pac)}>Abrir o pacote ↗</button>}</div>
          )}
          {!doPac && (herdado ? (
            <><div className="aviso aviso-info" id="fx-fin">💡 Valor <b>rateado</b> — {fr.origem}. Custo total da origem: <b>{fmt(totRoot)}</b> · parte {a.tipo === "prenhez" ? "desta prenhez" : "desta ficha"}: <b>{fmt(fd.total)}</b>. O valor fica lançado só na ficha de origem ({fr.root.nome}), então não duplica no patrimônio; para alterá-lo, abra a ficha de origem.{fr.root && onAbrir && <> <button type="button" className="rp-infolink" onClick={() => onAbrir(fr.root)}>Abrir {fr.root.nome} ↗</button></>}</div>
            <div className="fin-cards">
              <KPI label="Valor (rateado)" value={fmt(fd.cota)} sub={`parte ${a.tipo === "prenhez" ? "desta prenhez" : "desta ficha"}`} />
              <KPI label={fd.mercado != null ? "Valorização (mercado)" : "Valor total estimado"} value={fmt(fd.totalEstimado)} tone="gold" />
              <KPI label="Já pago" value={fmt(fd.jaPago)} tone="pos" />
              <KPI label="Em aberto" value={fmt(fd.emAberto)} tone="neg" />
            </div></>
          ) : (
            <>
            {nascBase && <div className="aviso aviso-info" id="fx-fin">💡 Esta cria tem <b>valor base herdado</b> da {nascBase.origemNome}: <b>{fmt(nascBase.f.total)}</b> ({nascBase.origem}). Abaixo está a <b>compra adicional</b> feita nesta cria ({fmt(f.total)}). Valor total da cria: <b>{fmt(nascBase.f.total + f.total)}</b>. A base já está contabilizada na origem, então não soma em dobro no patrimônio.{nascBase && onAbrir && (() => { const P = (ativos || []).find((x) => x && x.id === origemDe(a)); return P ? <> <button type="button" className="rp-infolink" onClick={() => onAbrir(P)}>Abrir {P.nome} ↗</button></> : null; })()}</div>}
            <div className="fin-cards" {...(nascBase ? {} : { id: "fx-fin" })}>
            <KPI label={nascBase ? "Compra adicional (cota)" : "Valor pago pela cota"} value={fmt(f.cota)} sub={`${f.pct || 0}% comprado`} />
            <KPI label={f.mercado != null ? "Valorização (mercado)" : "Valor total estimado"} value={fmt(f.totalEstimado)} sub={f.mercado != null ? `custo compra ${fmt(f.estCompra)}` : ""} tone="gold" />
            <KPI label="Valor final c/ custos" value={fmt(f.finalEstimado)} sub={`custos ${fmt(f.custos)}`} />
            <KPI label="Parcelas" value={`${f.pagas}/${f.nParc || "—"}`} sub={f.ultimoVenc ? `até ${dataBR(f.ultimoVenc)}` : ""} />
          </div>
          <div className="fin-cards">
            <KPI label="Já pago" value={fmt(f.jaPago)} tone="pos" />
            <KPI label="Em aberto" value={fmt(f.emAberto)} tone="neg" />
            <KPI label="Próxima parcela" value={dataBR(f.proxima)} sub={`${f.devidas} já venceram`} />
            <KPI label="Vencidas em aberto" value={f.vencidas.length} tone={f.vencidas.length ? "neg" : ""} />
          </div>
          <div className="fin-cards">
            <KPI label="Comissão" value={fmt(com.total)} sub={`${com.pct}%`} />
            <KPI label="Base da comissão" value={com.base} />
            <KPI label="Frete" value={fmt(num(a.frete))} />
            <KPI label="Outros custos" value={fmt(num(a.outros))} />
          </div></>
          ))}
          {a.tipo === "animal" && !doPac && !herdado && (() => {
            const hist = valorizacaoHist(a);
            return (<>
              <div className="fin-cards">
                <KPI label="Valorização integral (100%)" value={fmt(f.totalEstimado)} sub={f.mercado != null ? "pela venda de participação" : "estimada pela compra"} tone="gold" />
                <KPI label="Patrimônio da SM" value={fmt(f.patrimonioSM)} sub={`${participacaoAtual(a)}% da SM`} tone="pos" />
              </div>
              {hist.length > 0 && (<>
                <div className="sec" style={{ marginTop: 12 }}>Histórico de valorização</div>
                <div className="tbl-wrap"><table className="tbl">
                  <thead><tr><th>Data</th><th>% neg.</th><th>Valor da venda</th><th>Valorização integral</th><th>Variação</th></tr></thead>
                  <tbody>{hist.map((h, i) => (
                    <tr key={i}><td>{dataBR(h.data)}</td><td>{h.pctNeg}%</td><td>{fmt(h.valorVenda)}</td><td>{fmt(h.valorIntegral)}</td>
                      <td style={{ color: h.variacao == null ? "inherit" : h.variacao >= 0 ? "#176B46" : "#B4232A", fontWeight: 600 }}>{h.variacao == null ? "—" : `${h.variacao >= 0 ? "+" : ""}${h.variacao.toFixed(1)}%`}</td></tr>
                  ))}</tbody>
                </table></div>
              </>)}
            </>);
          })()}
          {mostraCom && <ComissaoSecao a={a} onUpdate={onUpdate} onConfirm={onConfirm} />}

          {a.tipo === "aspiracao" && !doPac && (() => {
            // indicadores corrigidos: usam os campos que o formulário realmente grava e as prenhezes vinculadas
            const D = dadosAsp(a, ativos, embrioes);
            return (
              <div className="fin-cards">
                <KPI label="Custo/embrião produzido" value={D.E ? fmt(f.finalEstimado / D.E) : "—"} />
                <KPI label="Custo/embrião transferido" value={D.transf ? fmt(f.finalEstimado / D.transf) : "—"} />
                <KPI label="Custo/prenhez confirm." value={D.conf ? fmt(f.finalEstimado / D.conf) : "—"} />
                <KPI label="Aproveitamento" value={D.E && D.oocitos ? `${Math.round((D.E / D.oocitos) * 100)}%` : "—"} sub="embriões/oócitos" />
              </div>
            );
          })()}

          {!ehPacote(a) && (() => { let ag = comGenClone(a, ativos);
            // pai / mãe / doadora clone confirmado: avós vazios vêm do original (só na exibição; nada é gravado)
            const maeK = a.tipo === "animal" ? "mae" : "doadora";
            const ladoClone = (nome) => { const r = animalPorNome(nome, ativos); return r && r.cloneDeId && originalDoClone(r, ativos); };
            if (ladoClone(ag.pai) || ladoClone(ag[maeK])) { const gi = buildGenIndex(ativos); ag = { ...ag }; const s = new Set(); if (ladoClone(ag.pai)) fillArvore(ag, "pat", ag.pai, "", gi, s, false); if (ladoClone(ag[maeK])) fillArvore(ag, "mat", ag[maeK], a.regDoadora || "", gi, s, false); }
            const dicas = [["pai", a.pai], [maeK, a[maeK]]].filter(([, n]) => n && (cloneInfoNome(n) || ladoClone(n)));
            return <div className="fsec" id="fx-gen"><div className="fsec-h">Genealogia</div>
            {dicas.length > 0 && <div className="clone-dicas">{dicas.map(([k, n]) => <div key={k}><span className="muted small">{k === "pai" ? "Pai" : k === "mae" ? "Mãe" : "Doadora"} {n}:</span> <DicaClone nome={n} ativos={ativos} onVincular={onVincularClone} /></div>)}</div>}
            {ag.__genDeClone && <p className="clone-dica clone-gen">🧬 Genealogia compartilhada com o original, <button type="button" className="rp-infolink" onClick={() => { const o = (ativos || []).find((x) => x.id === ag.__genDeCloneId); o && onAbrir && onAbrir(o); }}>{ag.__genDeClone} ↗</button>. Correções são feitas na ficha dele e valem para todos os clones.</p>}
            <Genealogia a={ag} />{a.obsGen && <p className="obs">{a.obsGen}</p>}</div>; })()}

          <div className="fsec" id="fx-dados"><div className="fsec-h">Dados</div>
            <div className="info-grid">
              {a.tipo === "animal" && <><Info l="Criatório responsável" v={a.ondeEsta} /><Info l="Sexo" v={a.sexo} /><Info l="Nascimento" v={dataBR(a.nascimento)} />{a.maeRegistro && <Info l="Registro da mãe" v={a.maeRegistro} />}
                {(() => { const o = originalDoClone(a, ativos); return o ? <div className="info"><span>Animal clonado de</span><b><button type="button" className="rp-infolink" onClick={() => onAbrir && onAbrir(o)}>{o.nome}{o.registro ? ` (${o.registro})` : ""} ↗</button></b></div> : null; })()}
                {clonesDe(a, ativos).length > 0 && <div className="info"><span>Clones</span><b>{clonesDe(a, ativos).map((c, i) => <React.Fragment key={c.id}>{i ? ", " : ""}<button type="button" className="rp-infolink" onClick={() => onAbrir && onAbrir(c)}>{c.nome}</button></React.Fragment>)}</b></div>}</>}
              {a.tipo === "prenhez" && <><Info l="Mãe doadora" v={a.doadora} /><Info l="Registro da mãe" v={a.regDoadora} /><Info l="Pai" v={a.pai} />
                <Info l="Quantidade" v={qtdRestante(a)} /><Info l="Criatório responsável" v={a.ondeEsta} /></>}
              {a.tipo === "aspiracao" && <><Info l="Mãe doadora" v={a.doadora} /><Info l="Registro da mãe" v={a.regDoadora} /><Info l="Pai" v={a.pai} />
                <Info l="Quantidade" v={qtdRestante(a)} /><Info l="Criatório responsável" v={a.ondeEsta} /></>}
              {ehPacote(a) && <><Info l="Tipo" v={TIPO_PAC_TXT[a.subtipo]} /><Info l="Lote(s)" v={a.lote} /><Info l="Doadoras" v={filhosPac.map((x) => x.doadora).filter(Boolean).join(", ")} /></>}
              {doPac && <Info l="Pacote" v={pac ? rotuloPacote(pac) : "não encontrado"} />}
              <Info l="Leilão / origem" v={a.leilao} /><Info l="Vendedor" v={a.vendedor} /><Info l="Data da compra" v={a.dataCompra ? dataBR(a.dataCompra) : ""} />
            </div>
            {a.obs && <p className="obs">{a.obs}</p>}
          </div>

          {(f.nParc > 0 || comprasAdic.length > 0) && (() => {
            const linhas = parcelasUnificadas(a);
            const temAdic = comprasAdic.length > 0;
            return (
            <div className="fsec" id="fx-parc"><div className="fsec-h">Parcelas <span className="muted small">— clique no status para pagar/estornar{temAdic ? "; meses com compra adicional aparecem somados" : ""}</span></div>
              <div className="tbl-wrap"><table className="tbl">
                <thead><tr><th>Nº</th><th>Vencimento</th><th>Valor</th><th>Status</th><th>Valor pago</th><th>Pago em</th><th>Observações</th></tr></thead>
                <tbody>
                  {linhas.map((r) => {
                    const st = parcStatus({ valorPago: r.valorPago, valor: r.valor, venc: r.venc });
                    const temBase = r.baseIdx >= 0;
                    const baseQuitada = r.valorPagoBase >= r.valorBase && r.valorBase > 0;
                    return (
                      <tr key={r.ym} className={st === "vencido" ? "row-late" : ""}>
                        <td>{r.numero}</td><td>{dataBR(r.venc)}</td>
                        <td>{fmt(r.valor)}{r.valorAdic > 0 && r.valorBase > 0 ? <div className="muted small">orig {fmt(r.valorBase)} + adic {fmt(r.valorAdic)}</div> : r.valorAdic > 0 ? <div className="muted small">compra adicional</div> : null}</td>
                        <td><button className={`pstatus ${st}`} disabled={!temBase} title={temBase ? "" : "parcela de compra adicional — paga automaticamente pela data"} onClick={() => temBase && setPago(r.baseIdx, baseQuitada ? 0 : r.valorBase)}>{st}</button></td>
                        <td>{temBase
                          ? <input className="mini-inp pay-inp" type="number" step="any" value={r.valorPagoBase || ""} onChange={(e) => setPago(r.baseIdx, num(e.target.value))} title="valor pago da compra original (a adicional é automática)" />
                          : <span className="muted">{fmt(r.valorPago)}</span>}</td>
                        <td>{r.valorPago > 0 ? "pago" : "—"}{(r.autoBase || r.autoAdic) ? " (auto)" : ""}</td>
                        <td>{temBase
                          ? <input className="mini-inp obs-inp" placeholder="observações" value={r.obs || ""} onChange={(e) => setParcela(r.baseIdx, "obs", e.target.value)} />
                          : <span className="muted small">—</span>}</td>
                      </tr>
                    );
                  })}
                </tbody>
                {linhas.length > 0 && <tfoot><tr><td colSpan={2}><b>Total</b></td><td colSpan={5}><b>{fmt(linhas.reduce((s, r) => s + r.valor, 0))}</b> em {linhas.length} parcela(s){temAdic ? " (compra original + adicionais)" : ""}</td></tr></tfoot>}
              </table></div></div>
            );
          })()}

          {a.tipo === "animal" && a.origem !== "genealogia" && (
            <><div id="fx-soc" className="fx-anchor" />
            <SociedadeAtual socios={socAtual} hist={a.sociedadeHist || []} socioNames={socioNamesGlobais || []} onQuickSocio={onQuickSocio} onSave={setSociedadeAtual} canDelete={canDelete} /></>
          )}
          {a.tipo !== "animal" && (a.socios || []).length > 0 && (
            <div className="fsec" id="fx-soc"><div className="fsec-h">Sociedade <span className="muted small hint">— apenas informativo</span></div>
              <table className="tbl">
                <thead><tr><th>Sócio</th><th>Porcentagem</th></tr></thead>
                <tbody>{a.socios.map((s) => (
                  <tr key={s.id}><td>{s.nome}</td><td>{s.pct}%</td></tr>
                ))}</tbody>
              </table>
            </div>
          )}

          {(a.videos || []).some((v) => v && v.url) && (
            <div className="fsec"><div className="fsec-h">Vídeos</div><div className="videos-list">{a.videos.filter((v) => v && v.url).map((v) => <VideoBlock key={v.id} v={v} />)}</div></div>
          )}

          {a.tipo === "animal" && a.origem !== "genealogia" && (
            <SituacaoSecao a={a} onInativar={inativar} onReativar={reativar} />
          )}

          {a.tipo === "animal" && a.origem !== "genealogia" && (
            <><div id="fx-pes" className="fx-anchor" />
            <PesagensSecao a={a} onAdd={addPesagem} onDel={delPesagem} canDelete={canDelete} /></>
          )}

          <DescendenciaSecao a={a} ativos={ativos} onAbrir={(x) => onAbrir && onAbrir(x)} />

          {a.tipo === "animal" && a.origem !== "genealogia" && (
            <><div id="fx-vend" className="fx-anchor" />
            <VendasSecao a={a} vendas={vendas} partAtual={partAtual} socAtual={socVenda} socioNames={socioNamesGlobais || []} onQuickSocio={onQuickSocio} onAdd={addVenda} onDel={delVenda} canDelete={canDelete} /></>
          )}

          {a.tipo === "animal" && a.origem !== "genealogia" && (
            <ComprasAdicSecao a={a} compras={comprasAdic} partAtual={partAtual} socAtual={socAtual} socioNames={socioNamesGlobais || []} onQuickSocio={onQuickSocio} onAdd={addCompraAdic} onDel={delCompraAdic} canDelete={canDelete} />
          )}

          <div className="fsec" id="fx-hist"><div className="fsec-h">Histórico</div>
            <div className="timeline">
              {(a.historico || []).length === 0 && <p className="muted">Sem eventos.</p>}
              {(a.historico || []).slice().reverse().map((h) => (
                <div className="tl-item" key={h.id}><div className="tl-dot" /><div className="tl-body">
                  <div className="tl-top"><Badge tone="gold">{h.tipo}</Badge><span className="tl-date">{dataBR(h.data)}</span></div>
                  <div>{h.desc}</div>{h.responsavel && <div className="muted small">Responsável: {h.responsavel}</div>}</div></div>
              ))}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}

/* ------------------------------ autenticação --------------------------- */
function Auth() {
  const [modo, setModo] = useState("login");
  const [email, setEmail] = useState("");
  const [senha, setSenha] = useState("");
  const [reg, setReg] = useState({ nome: "", email: "", senha: "", confirmar: "" });
  const [erro, setErro] = useState("");
  const [ok, setOk] = useState("");
  const [busy, setBusy] = useState(false);

  const entrar = async () => {
    if (!email || !senha) { setErro("Informe e-mail e senha."); return; }
    setBusy(true); setErro(""); setOk("");
    try {
      const { error } = await supabase.auth.signInWithPassword({ email: email.trim(), password: senha });
      if (error) { setErro(traduzErro(error.message)); setBusy(false); }
      // se der certo, o App detecta a sessão e troca de tela sozinho
    } catch (e) { setErro("Falha de conexão. Verifique sua internet."); setBusy(false); }
  };
  const criar = async () => {
    if (!reg.nome || !reg.email || !reg.senha) { setErro("Preencha nome, e-mail e senha."); return; }
    if (!reg.email.includes("@")) { setErro("Informe um e-mail válido."); return; }
    if (reg.senha.length < 6) { setErro("A senha deve ter ao menos 6 caracteres."); return; }
    if (reg.senha !== reg.confirmar) { setErro("As senhas não coincidem."); return; }
    setBusy(true); setErro(""); setOk("");
    try {
      const { error } = await supabase.auth.signUp({
        email: reg.email.trim(), password: reg.senha,
        options: { data: { nome: reg.nome.trim() } },
      });
      setBusy(false);
      if (error) { setErro(traduzErro(error.message)); return; }
      setOk("Conta criada! Se você for o primeiro usuário do sistema, já entrou como administrador. Caso contrário, aguarde a aprovação do administrador.");
      setModo("login"); setEmail(reg.email); setReg({ nome: "", email: "", senha: "", confirmar: "" });
    } catch (e) { setErro("Falha de conexão. Verifique sua internet."); setBusy(false); }
  };
  const recuperar = async () => {
    if (!email || !email.includes("@")) { setErro("Informe o e-mail da sua conta."); return; }
    setBusy(true); setErro(""); setOk("");
    try {
      const { error } = await supabase.auth.resetPasswordForEmail(email.trim(), { redirectTo: window.location.origin });
      setBusy(false);
      if (error) { setErro(traduzErro(error.message)); return; }
      setOk("Enviamos um link de redefinição para o seu e-mail. Abra-o neste aparelho e defina a nova senha.");
      setModo("login");
    } catch (e) { setErro("Falha de conexão. Verifique sua internet."); setBusy(false); }
  };
  const onKey = (fn) => (ev) => { if (ev.key === "Enter") fn(); };

  return (
    <AuthShell>
        {modo === "login" ? (
          <>
            <div className="auth-eyebrow">Acesso restrito</div>
            <div className="auth-h">Entrar na plataforma</div>
            <label className="auth-field"><span>E-mail</span><input type="email" value={email} onChange={(e) => setEmail(e.target.value)} autoCapitalize="none" onKeyDown={onKey(entrar)} /></label>
            <label className="auth-field"><span>Senha</span><input type="password" value={senha} onChange={(e) => setSenha(e.target.value)} onKeyDown={onKey(entrar)} /></label>
            {erro && <div className="auth-erro">{erro}</div>}
            {ok && <div className="auth-ok">{ok}</div>}
            <button className="btn btn-gold auth-btn" disabled={busy} onClick={entrar}>{busy ? "Entrando…" : "Entrar"}</button>
            <button className="auth-link" onClick={() => { setModo("cadastro"); setErro(""); setOk(""); }}>Novo usuário / Criar conta</button>
            <button className="auth-link" style={{ marginTop: 4, fontWeight: 400 }} onClick={() => { setModo("recuperar"); setErro(""); setOk(""); }}>Esqueci minha senha</button>
          </>
        ) : modo === "recuperar" ? (
          <>
            <div className="auth-h">Recuperar senha</div>
            <label className="auth-field"><span>E-mail da sua conta</span><input type="email" value={email} onChange={(e) => setEmail(e.target.value)} autoCapitalize="none" onKeyDown={onKey(recuperar)} /></label>
            {erro && <div className="auth-erro">{erro}</div>}
            {ok && <div className="auth-ok">{ok}</div>}
            <button className="btn btn-gold auth-btn" disabled={busy} onClick={recuperar}>{busy ? "Enviando…" : "Enviar link de redefinição"}</button>
            <button className="auth-link" onClick={() => { setModo("login"); setErro(""); setOk(""); }}>Voltar para Entrar</button>
          </>
        ) : (
          <>
            <div className="auth-h">Criar conta</div>
            <label className="auth-field"><span>Nome</span><input value={reg.nome} onChange={(e) => setReg({ ...reg, nome: e.target.value })} /></label>
            <label className="auth-field"><span>E-mail</span><input type="email" value={reg.email} onChange={(e) => setReg({ ...reg, email: e.target.value })} autoCapitalize="none" /></label>
            <label className="auth-field"><span>Senha (mín. 6 caracteres)</span><input type="password" value={reg.senha} onChange={(e) => setReg({ ...reg, senha: e.target.value })} /></label>
            <label className="auth-field"><span>Confirmar senha</span><input type="password" value={reg.confirmar} onChange={(e) => setReg({ ...reg, confirmar: e.target.value })} onKeyDown={onKey(criar)} /></label>
            {erro && <div className="auth-erro">{erro}</div>}
            <button className="btn btn-gold auth-btn" disabled={busy} onClick={criar}>{busy ? "Criando…" : "Criar conta"}</button>
            <button className="auth-link" onClick={() => { setModo("login"); setErro(""); setOk(""); }}>Já tenho conta — Entrar</button>
            <div className="auth-note">O primeiro cadastro do sistema vira administrador. Os demais precisam de aprovação.</div>
          </>
        )}
        <div className="auth-sec">Conexão criptografada · acesso aprovado pelo administrador</div>
    </AuthShell>
  );
}

/* Tela para definir nova senha (aberta pelo link do e-mail de recuperação) */
function NovaSenha({ onDone }) {
  const [s1, setS1] = useState(""); const [s2, setS2] = useState("");
  const [erro, setErro] = useState(""); const [busy, setBusy] = useState(false);
  const salvar = async () => {
    if (s1.length < 6) { setErro("A senha deve ter ao menos 6 caracteres."); return; }
    if (s1 !== s2) { setErro("As senhas não coincidem."); return; }
    setBusy(true); setErro("");
    try {
      const { error } = await supabase.auth.updateUser({ password: s1 });
      setBusy(false);
      if (error) { setErro(traduzErro(error.message)); return; }
      onDone();
    } catch (e) { setErro("Falha de conexão."); setBusy(false); }
  };
  return (
    <AuthShell>
        <div className="auth-eyebrow">Segurança</div>
        <div className="auth-h">Defina sua nova senha</div>
        <label className="auth-field"><span>Nova senha (mín. 6 caracteres)</span><input type="password" value={s1} onChange={(e) => setS1(e.target.value)} /></label>
        <label className="auth-field"><span>Confirmar nova senha</span><input type="password" value={s2} onChange={(e) => setS2(e.target.value)} /></label>
        {erro && <div className="auth-erro">{erro}</div>}
        <button className="btn btn-gold auth-btn" disabled={busy} onClick={salvar}>{busy ? "Salvando…" : "Salvar nova senha"}</button>
    </AuthShell>
  );
}

/* Tela para conta pendente/bloqueada */
function Pendente({ nome, onLogout, bloqueado }) {
  return (
    <AuthShell>
        <div className="auth-eyebrow">{bloqueado ? "Acesso" : "Cadastro recebido"}</div>
        <div className="auth-h">{bloqueado ? "Acesso revogado" : "Aguardando aprovação"}</div>
        <div className="auth-note" style={{ textAlign: "left", fontSize: 14 }}>
          {bloqueado
            ? "Seu acesso foi revogado pelo administrador — ou o banco ainda não foi configurado (script SQL). Se você é o administrador, rode o script no Supabase e entre novamente."
            : `Olá${nome ? ", " + nome : ""}! Sua conta foi criada e está aguardando a aprovação do administrador. Assim que ele aprovar, é só entrar novamente.`}
        </div>
        <button className="btn btn-gold auth-btn" onClick={onLogout} style={{ marginTop: 16 }}>Sair</button>
    </AuthShell>
  );
}

/* ------------------------- gestão de usuários -------------------------- */
function UsersView({ meId }) {
  const [list, setList] = useState([]);
  const [loading, setLoading] = useState(true);
  const [erro, setErro] = useState("");
  const [excluir, setExcluir] = useState(null);   // usuário selecionado para exclusão
  const [senha, setSenha] = useState("");
  const [proc, setProc] = useState(false);
  const [msgExcl, setMsgExcl] = useState("");

  const load = async () => {
    setErro("");
    try {
      const { data, error } = await supabase.from("profiles").select("*").order("criado_em", { ascending: true });
      if (error) { setErro(traduzErro(error.message)); }
      setList(data || []);
    } catch (e) { setErro("Falha de conexão."); }
    setLoading(false);
  };
  useEffect(() => { load(); }, []);

  // registra ação no log (best-effort) e aplica a mudança no perfil
  const logAcao = async (acao, alvo, detalhe) => {
    try {
      const { data: me } = await supabase.auth.getUser();
      await supabase.from("admin_log").insert({ acao, alvo_id: alvo.id, alvo_email: alvo.email, alvo_nome: alvo.nome,
        feito_por: me?.user?.id, feito_por_email: me?.user?.email, detalhe: detalhe || "" });
    } catch (e) {}
  };
  const mudar = async (u, campos, acao) => {
    try {
      const { error } = await supabase.from("profiles").update(campos).eq("id", u.id);
      if (error) { setErro(traduzErro(error.message)); return; }
      if (acao) logAcao(acao, u, JSON.stringify(campos));
    } catch (e) {}
    load();
  };

  const confirmarExclusao = async () => {
    if (!excluir || !senha) return;
    setProc(true); setMsgExcl("");
    try {
      // 1) reautentica a SUA senha aqui (usa a sessão atual; se a senha errar, o Supabase recusa)
      const { data: meNow } = await supabase.auth.getUser();
      const meuEmail = meNow?.user?.email;
      if (!meuEmail) { setMsgExcl("Sessão expirada. Saia e entre novamente."); setProc(false); return; }
      const { error: reauthErr } = await supabase.auth.signInWithPassword({ email: meuEmail, password: senha });
      if (reauthErr) { setMsgExcl("Senha incorreta. Exclusão cancelada."); setProc(false); return; }
      // 2) chama a função de exclusão (ela revalida que você é admin e protege a conta principal)
      const { data, error } = await supabase.functions.invoke("excluir-usuario", { body: { alvoId: excluir.id, senhaConfirmada: true } });
      if (error || (data && data.error)) {
        setMsgExcl((data && data.error) || "Não foi possível excluir. Verifique se a função 'excluir-usuario' está publicada.");
        setProc(false); return;
      }
      setExcluir(null); setSenha(""); setProc(false); load();
    } catch (e) { setMsgExcl("Falha ao chamar a função de exclusão."); setProc(false); }
  };

  const pendentes = list.filter((u) => u && u.aprovado === false).length;
  const dataBRc = (v) => { try { return v ? new Date(v).toLocaleDateString("pt-BR") : "—"; } catch { return "—"; } };

  return (
    <section className="wrap">
      {pendentes > 0 && <div className="aviso">{pendentes} cadastro(s) aguardando aprovação.</div>}
      <div className="card">
        <div className="card-h">Usuários ({list.length})</div>
        <p className="muted small" style={{ marginTop: -6, marginBottom: 12 }}>
          Novos usuários criam a própria conta na tela de login e aparecem aqui para você aprovar ou recusar.
        </p>
        {erro && <div className="auth-erro">{erro}</div>}
        {loading ? <p className="muted">Carregando…</p> : (
          <div className="tbl-wrap"><table className="tbl">
            <thead><tr><th>Nome</th><th>E-mail</th><th>Cadastro</th><th>Permissão</th><th>Situação</th><th>Ações</th></tr></thead>
            <tbody>{list.filter(Boolean).map((u) => {
              const ehPrincipal = u.principal === true;
              const souEu = u.id === meId;
              return (
              <tr key={u.id}>
                <td>{u.nome || "—"}{souEu && <span className="muted small"> (você)</span>}{ehPrincipal && <Badge tone="gold">principal</Badge>}</td>
                <td>{u.email || "—"}</td>
                <td>{dataBRc(u.criado_em)}</td>
                <td>
                  {(souEu || ehPrincipal) ? (u.role || "—") : (
                    <select className="mini-sel" value={u.role || "Usuário"} onChange={(e) => mudar(u, { role: e.target.value }, "mudar_papel")}>
                      <option>Usuário</option><option>Administrador</option>
                    </select>
                  )}
                </td>
                <td>{u.aprovado === false ? <Badge tone="amber">pendente</Badge> : <Badge tone="green">aprovado</Badge>}</td>
                <td>
                  <span className="row-inline-mini">
                    {u.aprovado === false && <button className="btn btn-mini aprovar" onClick={() => mudar(u, { aprovado: true }, "aprovar")}>aprovar</button>}
                    {u.aprovado === false && <button className="btn btn-mini" onClick={() => setExcluir(u)}>recusar</button>}
                    {u.aprovado !== false && !souEu && !ehPrincipal && <button className="btn btn-mini" onClick={() => mudar(u, { aprovado: false }, "revogar")}>revogar</button>}
                    {!souEu && !ehPrincipal && <button className="btn-del" onClick={() => setExcluir(u)}><Ico n="lixeira" size={14} />Excluir</button>}
                  </span>
                </td>
              </tr>
            ); })}</tbody>
          </table></div>
        )}
        <p className="muted small" style={{ marginTop: 12 }}>A conta <b>principal</b> não pode ser rebaixada nem excluída — proteção garantida também no banco de dados.</p>
      </div>

      {excluir && (
        <div className="modal-bg" onClick={() => !proc && (setExcluir(null), setSenha(""), setMsgExcl(""))}>
          <div className="modal confirm" onClick={(e) => e.stopPropagation()}>
            <div className="confirm-h">Excluir esta conta?</div>
            <p className="confirm-msg">Você vai excluir <b>{excluir.nome || "(sem nome)"}</b> — <b>{excluir.email}</b>. Esta ação remove a conta e <b>todos os dados criados por ela</b>, e não pode ser desfeita. Seus dados e os de outros usuários não são afetados.</p>
            <label className="field" style={{ marginBottom: 8 }}><span>Confirme com a SUA senha de administrador</span>
              <input type="password" value={senha} onChange={(e) => setSenha(e.target.value)} placeholder="sua senha atual" autoFocus /></label>
            {msgExcl && <div className="auth-erro" style={{ marginBottom: 8 }}>{msgExcl}</div>}
            <div className="confirm-acts">
              <button className="btn btn-ghost" disabled={proc} onClick={() => { setExcluir(null); setSenha(""); setMsgExcl(""); }}>Cancelar</button>
              <button className="btn btn-danger" disabled={proc || !senha} onClick={confirmarExclusao}>{proc ? "Excluindo…" : "Excluir definitivamente"}</button>
            </div>
          </div>
        </div>
      )}
    </section>
  );
}

/* ============================ RELATÓRIOS =============================== */
const INFO_OPTS = [
  ["basico", "Dados básicos do animal"], ["idade", "Idade (anos e meses)"], ["genealogia", "Genealogia"], ["sociedade", "Sociedade / cotas"],
  ["participacao", "Participação atual"], ["estimado", "Valor estimado"], ["investido", "Valor total investido"],
  ["pago", "Valor pago"], ["aberto", "Valor em aberto"], ["parcelas", "Parcelas"], ["comissao", "Comissão"],
  ["compras", "Compras"], ["vendas", "Vendas"], ["prenhezVinc", "Prenhezes vinculadas"],
  ["aspiracaoVinc", "Aspirações vinculadas"], ["historico", "Histórico financeiro"], ["reprodutivo", "Acompanhamento reprodutivo"], ["videos", "Vídeos (links)"], ["obs", "Observações"],
];
// lista de vídeos com URL (para relatório)
const videosLista = (a) => ((a && a.videos) || []).filter((v) => v && v.url);
const videosTexto = (a) => videosLista(a).map((v) => `${v.tipo ? v.tipo + ": " : ""}${v.url}`).join("  |  ");
const socioStr = (a) => ((a.sociedadeAtual || a.socios || []).filter(Boolean)).map((s) => `${s.nome} ${num(s.pct)}%`).join("; ");
const prenhezVinculadas = (a, ativos) => (ativos || []).filter((x) => x && x.tipo === "prenhez" && lc(x.doadora) === lc(a.nome));
const aspVinculadas = (a, ativos) => (ativos || []).filter((x) => x && x.tipo === "aspiracao" && lc(x.doadora) === lc(a.nome));

/* gera o MESMO pedigree da ficha (SVG, 3 gerações + bisavós) como string, para o PDF */
function svgGenealogiaStr(a) {
  let center, leftGens, rightGens;
  if (a.tipo === "aspiracao" || a.tipo === "prenhez") {
    const isPren = a.tipo === "prenhez";
    center = { label: isPren ? "Prenhez" : "Aspiração", name: a.nome, sex: isPren ? "F" : "N" };
    leftGens = [[{ label: "Pai", name: a.pai || a.touro, sex: "M" }],
      [{ label: "Avô paterno", name: a.avoPaterno, sex: "M" }, { label: "Avó paterna", name: a.avoPaterna, sex: "F" }]];
    rightGens = [[{ label: "Mãe doadora", name: a.doadora, sex: "F" }],
      [{ label: "Avô materno", name: a.avoMaterno, sex: "M" }, { label: "Avó materna", name: a.avoMaterna, sex: "F" }]];
  } else {
    center = { label: "Animal", name: a.nome, sex: sexNorm(a.sexo) };
    leftGens = [[{ label: "Pai", name: a.pai, sex: "M" }],
      [{ label: "Avô paterno", name: a.avoPaterno, sex: "M" }, { label: "Avó paterna", name: a.avoPaterna, sex: "F" }]];
    rightGens = [[{ label: "Mãe", name: a.mae, sex: "F" }],
      [{ label: "Avô materno", name: a.avoMaterno, sex: "M" }, { label: "Avó materna", name: a.avoMaterna, sex: "F" }]];
    const bis = ["bis_pp_p", "bis_pp_m", "bis_pm_p", "bis_pm_m", "bis_mp_p", "bis_mp_m", "bis_mm_p", "bis_mm_m"];
    if (bis.some((k) => a[k])) {
      leftGens.push([{ label: "Bisavô", name: a.bis_pp_p, sex: "M" }, { label: "Bisavó", name: a.bis_pp_m, sex: "F" },
        { label: "Bisavô", name: a.bis_pm_p, sex: "M" }, { label: "Bisavó", name: a.bis_pm_m, sex: "F" }]);
      rightGens.push([{ label: "Bisavô", name: a.bis_mp_p, sex: "M" }, { label: "Bisavó", name: a.bis_mp_m, sex: "F" },
        { label: "Bisavô", name: a.bis_mm_p, sex: "M" }, { label: "Bisavó", name: a.bis_mm_m, sex: "F" }]);
    }
  }
  const temAlgo = [...leftGens.flat(), ...rightGens.flat()].some((n) => n.name);
  if (!temAlgo) return "";
  // mesmo padrão da tela: família materna à esquerda, paterna à direita
  const L = ladoLayout(rightGens, -1), R = ladoLayout(leftGens, 1);
  const d = Math.max(L.d, R.d);
  const nodes = [{ ...center, x: 0, y: 0 }, ...L.nodes, ...R.nodes];
  const links = [...L.links, ...R.links, { x1: 0, y1: 0, x2: -COL, y2: 0, sign: -1 }, { x1: 0, y1: 0, x2: COL, y2: 0, sign: 1 }];
  const maxX = d * COL + NW / 2 + 18;
  const maxY = (Math.max(L.leaves, R.leaves) / 2) * ROW + NH / 2 + 18;
  const esc = (v) => String(v ?? "").replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]));
  const paths = links.map((l) => `<path d="${linkD(l)}" fill="none" stroke="#d8cfba" stroke-width="1.6"/>`).join("");
  const gs = nodes.map((n) => {
    const main = n.x === 0 && n.y === 0;
    return `<g><rect x="${n.x - NW / 2}" y="${n.y - NH / 2}" width="${NW}" height="${NH}" rx="9" fill="${sexFill(n.sex)}" stroke="${sexStroke(n.sex)}" stroke-width="${main ? 2.6 : 1.4}"/>`
      + `<text x="${n.x}" y="${n.y - NH / 2 + 15}" text-anchor="middle" font-size="9" font-weight="700" fill="${sexStroke(n.sex)}">${esc((n.label || "").toUpperCase())}</text>`
      + `<text x="${n.x}" y="${n.y + 9}" text-anchor="middle" font-size="13" font-family="Georgia,serif" fill="${sexText(n.sex)}">${esc(truncNome(n.name))}</text></g>`;
  }).join("");
  return `<svg viewBox="${-maxX} ${-maxY} ${2 * maxX} ${2 * maxY}" style="width:100%;height:auto;max-width:${2 * maxX}px" preserveAspectRatio="xMidYMid meet" xmlns="http://www.w3.org/2000/svg">${paths}${gs}</svg>`;
}

const BUSCA_TIPOS = [["geral", "Geral"], ["animal", "Animal"], ["socio", "Sócio"], ["ondeEsta", "Onde Está"], ["leilao", "Leilão"], ["vendedor", "Vendedor"], ["comprador", "Comprador"], ["registro", "Registro"]];
const EYE_ON = <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z" /><circle cx="12" cy="12" r="3" /></svg>;
const EYE_OFF = <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M17.94 17.94A10.07 10.07 0 0 1 12 20c-7 0-11-8-11-8a18.45 18.45 0 0 1 5.06-5.94M9.9 4.24A9.12 9.12 0 0 1 12 4c7 0 11 8 11 8a18.5 18.5 0 0 1-2.16 3.19m-6.72-1.07a3 3 0 1 1-4.24-4.24" /><line x1="1" y1="1" x2="23" y2="23" /></svg>;


/* ======================================================================
   RELATÓRIOS SM — identidade única para PDF e Excel (reutilizável)
   ====================================================================== */
const REL = { em: "176B46", emEsc: "0F4A31", ouro: "B89A5E", ouroClaro: "EFE6D2", tinta: "1C2621", mudo: "5C6761", linha: "E7E2D7", zebra: "FAF8F3", fundoCab: "F4F1EA" };
const REL_FONTE = `-apple-system,BlinkMacSystemFont,"SF Pro Text","Inter","Segoe UI",system-ui,Arial,sans-serif`;
const relEsc = (v) => String(v ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const relAgora = () => { const d = new Date(); return { data: d.toLocaleDateString("pt-BR"), hora: d.toLocaleTimeString("pt-BR", { hour: "2-digit", minute: "2-digit" }), iso: `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}` }; /* data local, não UTC */ };
const relLogoUrl = (grande) => `${typeof location !== "undefined" ? location.origin : ""}${grande ? LOGO_SRC : LOGO_SRC_SM}`;
// carrega uma biblioteca da CDN só quando for usada
function carregarLib(src) {
  return new Promise((resolve, reject) => {
    const ex = [...document.scripts].find((s) => s.src === src);
    if (ex) { if (ex.dataset.pronto) return resolve(); ex.addEventListener("load", () => resolve()); ex.addEventListener("error", reject); return; }
    const s = document.createElement("script"); s.src = src;
    s.onload = () => { s.dataset.pronto = "1"; resolve(); }; s.onerror = reject;
    document.head.appendChild(s);
  });
}
// a mesma logo do site, como dataURL (PNG com transparência)
const _logoCache = {};
async function relLogoDataUrl(grande) {
  const url = relLogoUrl(grande);
  if (_logoCache[url]) return _logoCache[url];
  const blob = await (await fetch(url)).blob();
  const data = await new Promise((ok, ko) => { const fr = new FileReader(); fr.onload = () => ok(fr.result); fr.onerror = ko; fr.readAsDataURL(blob); });
  _logoCache[url] = data; return data;
}
function relBaixar(blob, nome) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a"); a.href = url; a.download = nome; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 4000);
}

/* ---------- PDF: documento HTML com blocos (data-blk) ---------- */
// Cada bloco é colocado inteiro numa página; nada é cortado no meio. data-keep = fica junto do bloco seguinte.
function relHtmlDoc({ titulo, subtitulo, filtros, kpis, blocos }) {
  const ag = relAgora();
  const fil = (filtros || []).filter(Boolean);
  return `<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${relEsc(titulo)} — SM Agropecuária</title>
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');
*{box-sizing:border-box}
html{background:#ECEAE4}
body{margin:0 auto;width:794px;max-width:100%;background:#fff;color:#${REL.tinta};font-family:${REL_FONTE};font-size:12px;line-height:1.45;-webkit-font-smoothing:antialiased;padding:0 56px 28px}
[data-blk]{padding-top:14px}
.capa{padding-top:40px}
.capa-top{display:flex;align-items:center;gap:14px;padding-bottom:16px;border-bottom:1px solid #${REL.ouro}}
.capa-top img{width:58px;height:auto;display:block}
.marca{flex:1;display:flex;flex-direction:column;gap:1px}
.marca b{font-size:15px;font-weight:700;letter-spacing:.01em;color:#${REL.emEsc}}
.marca span{font-size:10.5px;color:#${REL.mudo};letter-spacing:.12em;text-transform:uppercase}
.emitido{text-align:right;font-size:10.5px;color:#${REL.mudo};line-height:1.35}
.emitido b{display:block;font-size:12px;color:#${REL.tinta};font-weight:600}
h1{font-size:25px;font-weight:650;margin:22px 0 4px;color:#${REL.tinta}}
.sub{margin:0;color:#${REL.mudo};font-size:12.5px}
.filtros{display:flex;flex-wrap:wrap;gap:6px;margin-top:14px;align-items:center}
.filtros .fl{font-size:9.5px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:#9A7B3A;margin-right:4px}
.chip{display:inline-block;padding:3px 9px;border-radius:999px;background:#${REL.fundoCab};border:1px solid #${REL.linha};font-size:10.5px;color:#${REL.tinta}}
.sec{font-size:9.5px;font-weight:700;letter-spacing:.14em;text-transform:uppercase;color:#9A7B3A;margin:0 0 8px}
.kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:8px}
.kpi{border:1px solid #${REL.linha};border-radius:10px;padding:10px 12px;background:#fff}
.kpi span{display:block;font-size:9.5px;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:#${REL.mudo}}
.kpi b{display:block;font-size:17px;font-weight:650;margin-top:3px;color:#${REL.tinta}}
.kpi b.pos{color:#${REL.em}} .kpi b.alerta{color:#9A6B1F}
.kpi small{display:block;font-size:10px;color:#${REL.mudo};margin-top:2px}
table.t{width:100%;border-collapse:collapse;font-size:11px}
table.t th{text-align:left;font-size:9.5px;font-weight:700;letter-spacing:.06em;text-transform:uppercase;color:#${REL.mudo};padding:7px 8px;border-bottom:1.5px solid #${REL.ouro};background:#${REL.fundoCab}}
table.t td{padding:6px 8px;border-bottom:1px solid #${REL.linha};vertical-align:top}
table.t tr:nth-child(even) td{background:#${REL.zebra}}
table.t .n{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
table.t td b{font-weight:600}
.grupo{display:flex;align-items:baseline;justify-content:space-between;gap:12px;padding:9px 14px;border-radius:8px;background:#${REL.em};color:#fff;margin-top:10px}
.grupo b{font-size:12.5px;font-weight:650;letter-spacing:.02em}
.grupo span{font-size:10.5px;color:#E9DDBF;white-space:nowrap}
.grupo.plano{background:transparent;color:#${REL.emEsc};border-bottom:1.5px solid #${REL.ouro};border-radius:0;padding:6px 0}
.grupo.plano span{color:#9A7B3A}
.reg{border:1px solid #${REL.linha};border-radius:12px;padding:14px 16px 12px;background:#fff}
.reg-h{display:flex;justify-content:space-between;align-items:flex-start;gap:12px;padding-bottom:10px;margin-bottom:10px;border-bottom:1px solid #${REL.linha}}
.reg h3{margin:0;font-size:15px;font-weight:650;letter-spacing:-.005em;color:#${REL.tinta}}
.reg-sub{font-size:10.5px;color:#${REL.mudo};margin-top:2px}
.pill{font-size:9.5px;font-weight:700;letter-spacing:.06em;text-transform:uppercase;padding:3px 9px;border-radius:999px;background:#E7F1EC;color:#${REL.em};white-space:nowrap}
.pill.off{background:#F4EEE2;color:#9A6B1F}
.kv{display:grid;grid-template-columns:repeat(3,1fr);gap:9px 16px}
.kv div{min-width:0}
.kv span,.kl span{display:block;font-size:9px;font-weight:600;letter-spacing:.07em;text-transform:uppercase;color:#${REL.mudo}}
.kv b{display:block;font-size:11.5px;font-weight:500;color:#${REL.tinta};overflow-wrap:anywhere}
.kv b.fin{font-weight:600;font-variant-numeric:tabular-nums}
.kv b.pos{color:#${REL.em}} .kv b.alerta{color:#9A6B1F}
.kl{margin-top:10px;padding-top:9px;border-top:1px dashed #${REL.linha};display:flex;flex-direction:column;gap:7px}
.kl p{margin:1px 0 0;font-size:11px;color:#${REL.tinta};overflow-wrap:anywhere}
.kl a{color:#${REL.em};text-decoration:none}
.gen{border:1px solid #${REL.linha};border-radius:12px;padding:12px 14px;background:#FFFEFB}
.gen svg{display:block;margin:0 auto;max-width:100%;height:auto}
.gen .leg{display:flex;gap:16px;justify-content:center;flex-wrap:wrap;font-size:10px;color:#${REL.mudo};margin-top:8px}
.gen .sw{display:inline-block;width:10px;height:10px;border-radius:3px;vertical-align:-1px;margin-right:4px;border:1px solid #ccc}
.gen .sw.m{background:#e8f0fb;border-color:#5b86cf} .gen .sw.f{background:#fbe9f1;border-color:#cf7aa3}
.gen .lado{color:#9A7B3A;font-weight:600}
.gen .obs{font-size:10.5px;color:#${REL.mudo};margin-top:8px;text-align:center}
.gen-t{font-size:9.5px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:#9A7B3A;margin-bottom:6px}
.totais{border-top:1.5px solid #${REL.ouro};padding-top:12px;margin-top:6px}
.totais .linhas{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin-top:6px}
.fim{font-size:10px;color:#${REL.mudo};text-align:center;margin-top:18px}
@media screen and (max-width:760px){body{width:auto;padding:0 18px 24px}.kpis,.totais .linhas{grid-template-columns:repeat(2,1fr)}.kv{grid-template-columns:repeat(2,1fr)}}
@media print{html{background:#fff}body{width:auto;padding:0}@page{size:A4;margin:14mm 14mm 16mm}[data-blk]{break-inside:avoid}[data-keep]{break-after:avoid}}
</style></head><body>
<header class="capa" data-blk>
  <div class="capa-top"><img src="${relLogoUrl(true)}" alt="SM Agropecuária"><div class="marca"><b>SM Agropecuária</b><span>Nelore de elite</span></div>
    <div class="emitido">Emitido em<b>${ag.data} · ${ag.hora}</b></div></div>
  <h1>${relEsc(titulo)}</h1>${subtitulo ? `<p class="sub">${relEsc(subtitulo)}</p>` : ""}
  ${fil.length ? `<div class="filtros"><span class="fl">Filtros</span>${fil.map((f) => `<span class="chip">${relEsc(f)}</span>`).join("")}</div>` : ""}
</header>
${kpis && kpis.length ? `<section data-blk><div class="sec">Resumo</div><div class="kpis">${kpis.map(([r, v, sub, tom]) => `<div class="kpi"><span>${relEsc(r)}</span><b class="${tom || ""}">${relEsc(v)}</b>${sub ? `<small>${relEsc(sub)}</small>` : ""}</div>`).join("")}</div></section>` : ""}
${(blocos || []).join("\n")}
<div data-blk class="fim">Documento gerado pelo sistema SM Agropecuária.</div>
</body></html>`;
}

// gera o PDF paginado: cada bloco inteiro numa página, cabeçalho com a logo e rodapé numerado em todas as páginas
async function relPdfDeHtml(html, { titulo }) {
  await carregarLib("https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js");
  await carregarLib("https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js");
  const html2canvas = window.html2canvas, jsPDF = window.jspdf && window.jspdf.jsPDF;
  if (!html2canvas || !jsPDF) throw new Error("bibliotecas de PDF não carregaram");
  const LARG = 794;
  const fr = document.createElement("iframe");
  fr.setAttribute("aria-hidden", "true");
  fr.style.cssText = `position:fixed;left:-12000px;top:0;width:${LARG}px;height:10px;border:0;background:#fff`;
  document.body.appendChild(fr);
  try {
    const td = fr.contentDocument;
    td.open(); td.write(html); td.close();
    await new Promise((r) => setTimeout(r, 300));
    try { if (td.fonts && td.fonts.ready) await Promise.race([td.fonts.ready, new Promise((r) => setTimeout(r, 2500))]); } catch (e) {}
    await Promise.all([...td.images].map((im) => (im.complete ? 1 : new Promise((r) => { im.onload = im.onerror = r; setTimeout(r, 3000); }))));
    td.documentElement.style.background = "#fff";
    const body = td.body;
    const H = Math.max(body.scrollHeight, body.offsetHeight, 200);
    fr.style.height = H + "px";
    const topoBody = body.getBoundingClientRect().top;
    const blocos = [...td.querySelectorAll("[data-blk]")].map((el) => { const r = el.getBoundingClientRect(); return { top: r.top - topoBody, h: r.height, keep: el.hasAttribute("data-keep"), html: el.outerHTML }; });
    // captura por trechos: cada trecho é desenhado num documento pequeno só com os seus blocos
    // (uma imagem única muito alta sai em branco no navegador; copiar o documento inteiro a cada trecho seria lento)
    const ESC = 1.75, TRECHO = 6500;
    let seg = null;
    const trecho = async (y0, h) => {
      if (seg && y0 >= seg.y0 - 0.5 && y0 + h <= seg.y1 + 0.5) return seg;
      let i0 = blocos.findIndex((b, i) => y0 >= b.top - 0.5 && y0 < (blocos[i + 1] ? blocos[i + 1].top : H));
      if (i0 < 0) i0 = blocos.length - 1;
      let i1 = i0;
      while (i1 + 1 < blocos.length && blocos[i1 + 1].top + blocos[i1 + 1].h - blocos[i0].top <= TRECHO) i1++;
      body.innerHTML = blocos.slice(i0, i1 + 1).map((b) => b.html).join("");
      await Promise.all([...td.images].map((im) => (im.complete ? 1 : new Promise((ok) => { im.onload = im.onerror = ok; setTimeout(ok, 3000); }))));
      await new Promise((ok) => setTimeout(ok, 20));
      const hh = Math.max(1, body.scrollHeight);
      fr.style.height = hh + "px";
      const loc0 = body.querySelector("[data-blk]").getBoundingClientRect().top - body.getBoundingClientRect().top;
      const c = await html2canvas(body, { scale: ESC, useCORS: true, backgroundColor: "#ffffff", width: LARG, height: hh, windowWidth: LARG, windowHeight: hh, scrollX: 0, scrollY: 0, logging: false });
      seg = { y0: blocos[i0].top, y1: blocos[i1 + 1] ? blocos[i1 + 1].top : H, base: blocos[i0].top - loc0, c };
      return seg;
    };
    const pdf = new jsPDF({ unit: "pt", format: "a4", compress: true });
    const PW = pdf.internal.pageSize.getWidth(), PH = pdf.internal.pageSize.getHeight(), k = PW / LARG;
    const TOPO1 = 6, TOPO = 60, BASE = PH - 46;
    let logo = null; try { logo = await relLogoDataUrl(false); } catch (e) {}
    const recorte = async (y, h) => {
      const sg = await trecho(y, h);
      const c = document.createElement("canvas"); c.width = sg.c.width; c.height = Math.max(1, Math.round(h * ESC));
      const g = c.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, c.width, c.height);
      g.drawImage(sg.c, 0, Math.round((y - sg.base) * ESC) + 2, sg.c.width, c.height - 2, 0, 2, c.width, c.height - 2);   // 2px de folga: não pega a borda do bloco anterior
      return c.toDataURL("image/jpeg", 0.88);
    };
    let pagina = 1, y = TOPO1;
    const novaPagina = () => { pdf.addPage(); pagina += 1; y = TOPO; };
    const util = () => BASE - TOPO;
    for (let i = 0; i < blocos.length; i++) {
      const b = blocos[i], prox = blocos[i + 1];
      const hPx = prox ? Math.max(b.h, prox.top - b.top) : b.h + 8;
      const hPt = hPx * k;
      const precisa = b.keep && prox ? hPt + Math.min(prox.h * k, util() * 0.5) : hPt;
      if (y + precisa > BASE && y > (pagina === 1 ? TOPO1 : TOPO) + 1) novaPagina();
      if (hPt <= BASE - y) { pdf.addImage(await recorte(b.top, hPx), "JPEG", 0, y, PW, hPt); y += hPt; continue; }
      // bloco maior que uma página: divide em partes (raro: registro com muitos textos longos)
      let ini = b.top, resto = hPx;
      while (resto > 0) {
        const parte = Math.min(resto, (BASE - y) / k);
        pdf.addImage(await recorte(ini, parte), "JPEG", 0, y, PW, parte * k);
        ini += parte; resto -= parte; y += parte * k;
        if (resto > 0) novaPagina();
      }
    }
    // cabeçalho (a partir da 2ª página) e rodapé em todas
    const total = pdf.internal.getNumberOfPages(), ag = relAgora();
    for (let p = 1; p <= total; p++) {
      pdf.setPage(p);
      if (p > 1) {
        if (logo) pdf.addImage(logo, "PNG", 42, 20, 24, 23);
        pdf.setFont("helvetica", "bold"); pdf.setFontSize(9.5); pdf.setTextColor(15, 74, 49); pdf.text("SM Agropecuária", 72, 30);
        pdf.setFont("helvetica", "normal"); pdf.setFontSize(8.5); pdf.setTextColor(92, 103, 97); pdf.text(String(titulo || "Relatório"), 72, 41);
        pdf.text(`Emitido em ${ag.data}`, PW - 42, 30, { align: "right" });
        pdf.setDrawColor(184, 154, 94); pdf.setLineWidth(0.6); pdf.line(42, 50, PW - 42, 50);
      }
      pdf.setDrawColor(231, 226, 215); pdf.setLineWidth(0.6); pdf.line(42, PH - 34, PW - 42, PH - 34);
      pdf.setFont("helvetica", "normal"); pdf.setFontSize(8); pdf.setTextColor(92, 103, 97);
      pdf.text(`SM Agropecuária  ·  Gerado em ${ag.data} às ${ag.hora}`, 42, PH - 21);
      pdf.text(`Página ${p} de ${total}`, PW - 42, PH - 21, { align: "right" });
    }
    pdf.setProperties({ title: `${titulo || "Relatório"} — SM Agropecuária`, author: "SM Agropecuária", creator: "Sistema SM Agropecuária" });
    return pdf.output("blob");
  } finally { fr.remove(); }
}

/* ---------- Excel: mesma identidade em todas as abas ---------- */
// tipos de coluna: texto | longo | moeda | pct | data | num
const relTipoColuna = (k) => {
  if (/^(Valor|Total investido|Parcelas \(total\)|Comissão \(R\$\)|Estimado|Investido|Pago|Em aberto)/i.test(k)) return "moeda";
  if (/\(%\)|^% |Porcentagem/i.test(k)) return "pct";
  if (/^(Nascimento|Previsão parto|Data parto|Vencimento|Data|Data da compra)$/i.test(k)) return "data";
  if (/^(Parcelas \(qtd\)|Nº|Oócitos|Embriões|Embriões transf\.|Prenhezes conf\.|Parcelas|Registros)$/i.test(k)) return "num";
  if (/Histórico|Sociedade|Vendas|Compras adicionais|Observações|Vídeos|Obs\. genealógicas|vinculadas/i.test(k)) return "longo";
  return "texto";
};
const relDataSerial = (v) => { const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(String(v || "").trim()); if (!m) return null; return (Date.UTC(+m[3], +m[2] - 1, +m[1]) - Date.UTC(1899, 11, 30)) / 86400000; };
const relValorCelula = (v, tipo) => {
  if (v == null || v === "") return null;
  if (tipo === "data") { const s = relDataSerial(v); return s == null ? String(v) : s; }
  if (tipo === "moeda" || tipo === "pct" || tipo === "num") { const n = typeof v === "number" ? v : num(v); return Number.isFinite(n) && String(v).trim() !== "" ? n : String(v); }
  return typeof v === "number" ? v : String(v);
};
const REL_FMT = { moeda: '"R$" #,##0.00', pct: '0.0"%"', data: "dd/mm/yyyy", num: "#,##0" };
const relLargura = (k, vals, tipo) => {
  let mx = String(k).length + 2;
  vals.forEach((v) => { if (v == null) return; const l = tipo === "moeda" ? 16 : tipo === "data" ? 12 : String(v).length; if (l > mx) mx = l; });
  return Math.min(Math.max(mx + 2, tipo === "longo" ? 24 : 10), tipo === "longo" ? 60 : 44);
};

// spec: { arquivo, titulo, info, abas: [{ nome, colunas: [nomes], linhas: [obj], totalizar: bool }] }
async function relExcel(spec) {
  try {
    await carregarLib("https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js");
    if (!window.ExcelJS) throw new Error("ExcelJS indisponível");
    await relExcelJS(spec);
  } catch (e) {
    relExcelBasico(spec);   // sem internet para a biblioteca: mesmo conteúdo e formatação, sem a logo
  }
}
async function relExcelJS({ arquivo, titulo, info, abas }) {
  const ExcelJS = window.ExcelJS;
  const wb = new ExcelJS.Workbook(); wb.creator = "SM Agropecuária"; wb.created = new Date();
  let imgId = null; try { imgId = wb.addImage({ base64: await relLogoDataUrl(false), extension: "png" }); } catch (e) {}
  const ag = relAgora();
  const CAB = 5;   // linha do cabeçalho da tabela (1–4: identidade)
  const borda = (rgb) => ({ style: "thin", color: { argb: "FF" + rgb } });
  abas.forEach((aba) => {
    const cols = aba.colunas, tipos = cols.map((c) => aba.tipos && aba.tipos[c] ? aba.tipos[c] : relTipoColuna(c));
    const ws = wb.addWorksheet(aba.nome.slice(0, 31), {
      views: [{ state: "frozen", ySplit: CAB, xSplit: aba.congelarColunas || 0, showGridLines: false }],
      pageSetup: { paperSize: 9, orientation: cols.length > 6 ? "landscape" : "portrait", fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.6, header: 0.2, footer: 0.3 } },
      headerFooter: { oddFooter: `&L&8SM Agropecuária · ${titulo}&R&8Página &P de &N` },
    });
    ws.properties.defaultRowHeight = 18;
    const larg = cols.map((c, i) => relLargura(c, aba.linhas.map((l) => l[c]), tipos[i]));
    ws.columns = cols.map((c, i) => ({ key: "c" + i, width: larg[i] }));
    // identidade: logo + nome + título + data/filtros
    // Cabeçalho limpo: logo à esquerda, com espaço próprio; título/data/registros à direita da logo, sem sobreposição.
    // Apenas a LOGO no topo (a própria logo já traz a marca "SM Agropecuária" — sem texto repetido).
    // Logo sozinha na linha 1; título e data nas linhas abaixo, à esquerda, sem nenhuma sobreposição.
    ws.getRow(1).height = 40; ws.getRow(2).height = 20; ws.getRow(3).height = 15; ws.getRow(4).height = 7;
    if (imgId != null) ws.addImage(imgId, { tl: { col: 0, row: 0.06 }, ext: { width: 40, height: 36 }, editAs: "absolute" });
    const t2 = ws.getCell(2, 1); t2.value = aba.titulo || titulo; t2.font = { name: "Calibri", size: 13, bold: true, color: { argb: "FF" + REL.emEsc } }; t2.alignment = { vertical: "middle", horizontal: "left" };
    const t3 = ws.getCell(3, 1); t3.value = `Emitido em ${ag.data} às ${ag.hora}${info ? "  ·  " + info : ""}`; t3.font = { name: "Calibri", size: 9, italic: true, color: { argb: "FF" + REL.mudo } }; t3.alignment = { vertical: "middle", horizontal: "left" };
    for (let c = 1; c <= Math.max(cols.length, 6); c++) ws.getCell(4, c).border = { bottom: { style: "thin", color: { argb: "FF" + REL.ouro } } };
    // cabeçalho da tabela
    const hr = ws.getRow(CAB); hr.height = 30;
    cols.forEach((c, i) => {
      const cell = hr.getCell(i + 1); cell.value = c;
      cell.font = { name: "Calibri", size: 10, bold: true, color: { argb: "FFFFFFFF" } };
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF" + REL.em } };
      cell.alignment = { vertical: "middle", horizontal: ["moeda", "pct", "num"].includes(tipos[i]) ? "right" : tipos[i] === "data" ? "center" : "left", wrapText: true };
      cell.border = { bottom: { style: "medium", color: { argb: "FF" + REL.ouro } } };
    });
    // dados
    aba.linhas.forEach((l, r) => {
      const row = ws.getRow(CAB + 1 + r);
      const destaque = l.__destaque;
      cols.forEach((c, i) => {
        const cell = row.getCell(i + 1), t = tipos[i], ehNome = c === "Nome";
        const v = relValorCelula(l[c], t); cell.value = v;
        if (typeof v === "number" && REL_FMT[t]) cell.numFmt = REL_FMT[t];
        cell.font = { name: "Calibri", size: ehNome ? 10.5 : 10, bold: !!destaque || ehNome, color: { argb: "FF" + (destaque || ehNome ? REL.emEsc : REL.tinta) } };
        cell.alignment = { vertical: "top", horizontal: ["moeda", "pct", "num"].includes(t) ? "right" : t === "data" ? "center" : "left", wrapText: t === "longo" };
        cell.border = { bottom: borda(REL.linha) };
        if (destaque) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF" + REL.ouroClaro } };
        else if (r % 2 === 1) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF" + REL.zebra } };
      });
    });
    const ult = CAB + aba.linhas.length;
    if (aba.linhas.length && !aba.semFiltro) ws.autoFilter = { from: { row: CAB, column: 1 }, to: { row: ult, column: cols.length } };
    // total (fora do filtro): soma só o que está visível depois de filtrar
    if (aba.totalizar && aba.linhas.length) {
      const tr = ws.getRow(ult + 2);
      cols.forEach((c, i) => {
        const cell = tr.getCell(i + 1), t = tipos[i];
        if (i === 0) cell.value = "Total";
        else if (t === "moeda") { const L = ws.getColumn(i + 1).letter; cell.value = { formula: `SUBTOTAL(109,${L}${CAB + 1}:${L}${ult})` }; cell.numFmt = REL_FMT.moeda; }
        cell.font = { name: "Calibri", size: 10, bold: true, color: { argb: "FF" + REL.emEsc } };
        cell.alignment = { horizontal: t === "moeda" ? "right" : "left" };
        cell.border = { top: { style: "thin", color: { argb: "FF" + REL.ouro } } };
      });
    }
  });
  const buf = await wb.xlsx.writeBuffer();
  relBaixar(new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), arquivo);
}
function relExcelBasico({ arquivo, titulo, info, abas }) {
  const wb = XLSX.utils.book_new(), ag = relAgora();
  abas.forEach((aba) => {
    const cols = aba.colunas, tipos = cols.map((c) => aba.tipos && aba.tipos[c] ? aba.tipos[c] : relTipoColuna(c));
    const aoa = [["SM Agropecuária"], [aba.titulo || titulo], [`Emitido em ${ag.data} às ${ag.hora}${info ? "  ·  " + info : ""}`], [], cols];
    aba.linhas.forEach((l) => aoa.push(cols.map((c, i) => { const v = relValorCelula(l[c], tipos[i]); return v == null ? "" : v; })));
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const st = (r, c, s) => { const a = XLSX.utils.encode_cell({ r, c }); if (ws[a]) ws[a].s = s; };
    st(0, 0, { font: { bold: true, sz: 15, color: { rgb: REL.emEsc } } }); st(1, 0, { font: { sz: 11.5 } }); st(2, 0, { font: { italic: true, sz: 9, color: { rgb: REL.mudo } } });
    cols.forEach((c, i) => st(4, i, { fill: { fgColor: { rgb: REL.em } }, font: { bold: true, color: { rgb: "FFFFFF" } }, alignment: { wrapText: true, vertical: "center" }, border: { bottom: { style: "medium", color: { rgb: REL.ouro } } } }));
    aba.linhas.forEach((l, r) => cols.forEach((c, i) => { const a = XLSX.utils.encode_cell({ r: 5 + r, c: i }); if (!ws[a]) return; const t = tipos[i]; if (ws[a].t === "n" && REL_FMT[t]) ws[a].z = REL_FMT[t];
      ws[a].s = { font: { sz: 10, bold: !!l.__destaque }, alignment: { vertical: "top", wrapText: t === "longo", horizontal: ["moeda", "pct", "num"].includes(t) ? "right" : t === "data" ? "center" : "left" }, border: { bottom: { style: "thin", color: { rgb: REL.linha } } }, ...(r % 2 ? { fill: { fgColor: { rgb: REL.zebra } } } : {}) }; }));
    ws["!cols"] = cols.map((c, i) => ({ wch: relLargura(c, aba.linhas.map((l) => l[c]), tipos[i]) }));
    if (aba.linhas.length && !aba.semFiltro) ws["!autofilter"] = { ref: XLSX.utils.encode_range({ s: { r: 4, c: 0 }, e: { r: 4 + aba.linhas.length, c: cols.length - 1 } }) };
    XLSX.utils.book_append_sheet(wb, ws, aba.nome.slice(0, 31));
  });
  XLSX.writeFile(wb, arquivo);
}

function RelatoriosView({ lista, ativos, db, onRestaurar, isAdmin, usuario }) {
  const [q, setQ] = useState("");
  const [campos, setCampos] = useState({ basico: true, idade: true, genealogia: false, sociedade: true, participacao: true, estimado: true, investido: true, pago: true, aberto: true, parcelas: false, comissao: false, compras: false, vendas: false, prenhezVinc: false, aspiracaoVinc: false, historico: false, reprodutivo: false, videos: false, obs: false });
  const ADV_VAZIO = { tipoReg: "animal", situacao: "ativos", sexo: [], faixas: [], nascDe: "", nascAte: "", socios: [], partMin: "", partMax: "", comSociedade: false, part100: false, leiloes: [], vendedor: "", comprador: "", compraDe: "", compraAte: "", aquisicao: [], ondeEsta: "", estMin: "", estMax: "", pagoMin: "", pagoMax: "", abertoMin: "", abertoMax: "" };
  const [adv, setAdv] = useState(ADV_VAZIO);
  const [painelAberto, setPainelAberto] = useState(false);

  // listas auxiliares para os filtros
  const sociosOpc = useMemo(() => { const s = new Set(); (ativos || []).forEach((a) => (a && (a.sociedadeAtual || a.socios) || []).forEach((x) => x && x.nome && s.add(x.nome))); return [...s].sort(); }, [ativos]);
  const leiloesOpc = useMemo(() => { const s = new Set(); (ativos || []).forEach((a) => a && a.leilao && s.add(a.leilao)); return [...s].sort(); }, [ativos]);
  const FAIXAS_IDADE = [["<1", "< 1 ano", 0, 12], ["1-2", "1 a 2 anos", 12, 24], ["2-4", "2 a 4 anos", 24, 48], ["4-6", "4 a 6 anos", 48, 72], ["6-8", "6 a 8 anos", 72, 96], ["8+", "+ 8 anos", 96, Infinity]];
  const AQUISICOES = ["Compra direta", "Nascimento de aspiração", "Nascimento de prenhez", "Outra origem"];

  // base: apenas registros com cadastro próprio (exclui ancestrais só-genealogia e arquivados)
  // pacote = UM item (a compra inteira); as doadoras dele não aparecem separadas na seleção
  const pacIds = new Set((lista || []).filter((a) => a && ehPacote(a) && !a.arquivada).map((a) => a.id));
  const base = (lista || []).filter((a) => a && a.origem !== "genealogia" && !a.arquivada && !(a.pacoteId && pacIds.has(a.pacoteId)));
  const tipoEf = (a) => (ehPacote(a) ? (a.subtipo === "prenhez" ? "prenhez" : "aspiracao") : a.tipo);
  const doadorasDe = (a) => (ehPacote(a) ? doPacote(lista, a.id) : []);
  const nq = norm(q).trim();
  // pesquisa principal: por Nome OU Registro (RG) — no pacote, também pelo nome das doadoras
  const matchTipo = (a) => {
    if (!nq) return true;
    return norm(a.nome).includes(nq) || norm(a.registro).includes(nq) || doadorasDe(a).some((x) => norm(x.doadora || x.nome).includes(nq));
  };

  // situação conforme o tipo de registro (usa os estados já existentes de cada módulo)
  const estaAtivo = (a) => {
    if (ehPacote(a)) return doadorasDe(a).some((x) => (x.tipo === "prenhez" ? prenhezAtiva(x) : aspAtiva(x)));   // pacote ativo enquanto houver doadora ativa
    if (a.tipo === "prenhez") return prenhezAtiva(a);
    if (a.tipo === "aspiracao") return aspAtiva(a);
    return ehAtivo(a); // animal (e genealogia/arquivada já excluídos da base)
  };

  // filtros: dentro do mesmo campo = OU; entre campos = E. Filtro vazio não restringe.
  const matchAvancado = (a) => {
    // tipo de registro (principal) — não mistura os tipos
    if (adv.tipoReg !== "todos" && tipoEf(a) !== adv.tipoReg) return false;
    // situação (principal) — vale para qualquer tipo, usando os estados de cada módulo
    if (adv.situacao === "ativos" && !estaAtivo(a)) return false;
    if (adv.situacao === "inativos" && estaAtivo(a)) return false;

    // Sócio e "com sociedade" valem para QUALQUER tipo (animal, prenhez e aspiração) —
    // assim filtrar por um sócio traz também as prenhezes/aspirações daquele sócio.
    if (adv.socios.length) { const soc = (a.sociedadeAtual || a.socios || []); if (!adv.socios.some((n) => soc.some((s) => lc(s.nome) === lc(n)))) return false; }
    if (adv.comSociedade && !((a.sociedadeAtual || a.socios || []).filter(Boolean).length > 0)) return false;
    // Os demais filtros avançados abaixo são específicos de animais (sexo, idade, nascimento, compra…).
    if (a.tipo === "animal") {
      if (adv.sexo.length && !adv.sexo.some((x) => lc(a.sexo).startsWith(lc(x).charAt(0)))) return false;
      if (adv.faixas.length) { const m = mesesDe(a.nascimento); const ok = m != null && adv.faixas.some((fk) => { const f = FAIXAS_IDADE.find((z) => z[0] === fk); return f && m >= f[2] && m < f[3]; }); if (!ok) return false; }
      if (adv.nascDe && (!a.nascimento || a.nascimento < adv.nascDe)) return false;
      if (adv.nascAte && (!a.nascimento || a.nascimento > adv.nascAte)) return false;
      const part = participacaoAtual(a);
      if (adv.partMin !== "" && part < num(adv.partMin)) return false;
      if (adv.partMax !== "" && part > num(adv.partMax)) return false;
      if (adv.part100 && part !== 100) return false;
      if (adv.leiloes.length && !adv.leiloes.some((l) => lc(a.leilao) === lc(l))) return false;
      if (adv.vendedor && !norm(a.vendedor).includes(norm(adv.vendedor))) return false;
      if (adv.comprador && !vendasDo(a).some((v) => norm(v.comprador).includes(norm(adv.comprador)))) return false;
      if (adv.compraDe && (!a.dataCompra || a.dataCompra < adv.compraDe)) return false;
      if (adv.compraAte && (!a.dataCompra || a.dataCompra > adv.compraAte)) return false;
      if (adv.aquisicao.length && !adv.aquisicao.some((t) => lc(a.origemAnimal) === lc(t))) return false;
      if (adv.ondeEsta && !norm(a.ondeEsta).includes(norm(adv.ondeEsta))) return false;
      const f = finance(a);
      if (adv.estMin !== "" && f.totalEstimado < num(adv.estMin)) return false;
      if (adv.estMax !== "" && f.totalEstimado > num(adv.estMax)) return false;
      if (adv.pagoMin !== "" && f.pago < num(adv.pagoMin)) return false;
      if (adv.pagoMax !== "" && f.pago > num(adv.pagoMax)) return false;
      if (adv.abertoMin !== "" && f.aberto < num(adv.abertoMin)) return false;
      if (adv.abertoMax !== "" && f.aberto > num(adv.abertoMax)) return false;
    }
    return true;
  };

  // conta filtros ativos (para o resumo e as etiquetas)
  const chipsAtivos = [];
  const TIPOREG_LBL = { animal: "Animais", prenhez: "Prenhezes", aspiracao: "Aspirações", todos: "Todos os tipos" };
  const SIT_LBL = { ativos: "Ativos", inativos: "Inativos", todos: "Todos" };
  if (adv.tipoReg !== "todos") chipsAtivos.push({ k: "tipoReg", label: TIPOREG_LBL[adv.tipoReg], clear: () => setAdv((p) => ({ ...p, tipoReg: "todos" })) });
  if (adv.situacao !== "todos") chipsAtivos.push({ k: "situacao", label: SIT_LBL[adv.situacao], clear: () => setAdv((p) => ({ ...p, situacao: "todos" })) });
  adv.sexo.forEach((x) => chipsAtivos.push({ k: "sexo" + x, label: `Sexo: ${x}`, clear: () => setAdv((p) => ({ ...p, sexo: p.sexo.filter((z) => z !== x) })) }));
  adv.faixas.forEach((x) => { const f = FAIXAS_IDADE.find((z) => z[0] === x); chipsAtivos.push({ k: "faixa" + x, label: `Idade: ${f ? f[1] : x}`, clear: () => setAdv((p) => ({ ...p, faixas: p.faixas.filter((z) => z !== x) })) }); });
  if (adv.nascDe || adv.nascAte) chipsAtivos.push({ k: "nasc", label: `Nasc.: ${adv.nascDe ? dataBR(adv.nascDe) : "…"}–${adv.nascAte ? dataBR(adv.nascAte) : "…"}`, clear: () => setAdv((p) => ({ ...p, nascDe: "", nascAte: "" })) });
  adv.socios.forEach((x) => chipsAtivos.push({ k: "soc" + x, label: `Sócio: ${x}`, clear: () => setAdv((p) => ({ ...p, socios: p.socios.filter((z) => z !== x) })) }));
  if (adv.partMin !== "" || adv.partMax !== "") chipsAtivos.push({ k: "part", label: `Participação: ${adv.partMin || 0}%–${adv.partMax || 100}%`, clear: () => setAdv((p) => ({ ...p, partMin: "", partMax: "" })) });
  if (adv.comSociedade) chipsAtivos.push({ k: "comsoc", label: "Com sociedade", clear: () => setAdv((p) => ({ ...p, comSociedade: false })) });
  if (adv.part100) chipsAtivos.push({ k: "p100", label: "Participação 100%", clear: () => setAdv((p) => ({ ...p, part100: false })) });
  adv.leiloes.forEach((x) => chipsAtivos.push({ k: "lei" + x, label: `Leilão: ${x}`, clear: () => setAdv((p) => ({ ...p, leiloes: p.leiloes.filter((z) => z !== x) })) }));
  if (adv.vendedor) chipsAtivos.push({ k: "vend", label: `Vendedor: ${adv.vendedor}`, clear: () => setAdv((p) => ({ ...p, vendedor: "" })) });
  if (adv.comprador) chipsAtivos.push({ k: "comp", label: `Comprador: ${adv.comprador}`, clear: () => setAdv((p) => ({ ...p, comprador: "" })) });
  if (adv.compraDe || adv.compraAte) chipsAtivos.push({ k: "compra", label: `Compra: ${adv.compraDe ? dataBR(adv.compraDe) : "…"}–${adv.compraAte ? dataBR(adv.compraAte) : "…"}`, clear: () => setAdv((p) => ({ ...p, compraDe: "", compraAte: "" })) });
  adv.aquisicao.forEach((x) => chipsAtivos.push({ k: "aq" + x, label: `Origem: ${x}`, clear: () => setAdv((p) => ({ ...p, aquisicao: p.aquisicao.filter((z) => z !== x) })) }));
  if (adv.ondeEsta) chipsAtivos.push({ k: "onde", label: `Criatório: ${adv.ondeEsta}`, clear: () => setAdv((p) => ({ ...p, ondeEsta: adv.ondeEsta ? "" : "" })) });
  if (adv.estMin !== "" || adv.estMax !== "") chipsAtivos.push({ k: "est", label: `Valor est.: ${fmt(num(adv.estMin))}–${adv.estMax ? fmt(num(adv.estMax)) : "…"}`, clear: () => setAdv((p) => ({ ...p, estMin: "", estMax: "" })) });
  if (adv.pagoMin !== "" || adv.pagoMax !== "") chipsAtivos.push({ k: "pg", label: `Pago: ${fmt(num(adv.pagoMin))}–${adv.pagoMax ? fmt(num(adv.pagoMax)) : "…"}`, clear: () => setAdv((p) => ({ ...p, pagoMin: "", pagoMax: "" })) });
  if (adv.abertoMin !== "" || adv.abertoMax !== "") chipsAtivos.push({ k: "ab", label: `Em aberto: ${fmt(num(adv.abertoMin))}–${adv.abertoMax ? fmt(num(adv.abertoMax)) : "…"}`, clear: () => setAdv((p) => ({ ...p, abertoMin: "", abertoMax: "" })) });

  const listaF = base.filter((a) => matchTipo(a) && matchAvancado(a));
  const limparFiltros = () => { setAdv(ADV_VAZIO); setQ(""); };
  const toggleArr = (campo, valor) => setAdv((p) => ({ ...p, [campo]: p[campo].includes(valor) ? p[campo].filter((z) => z !== valor) : [...p[campo], valor] }));

  // Seleção CUMULATIVA por ID: a busca/filtros só mudam a LISTA VISÍVEL, nunca apagam a seleção.
  // selecionados = os marcados que estão DENTRO dos filtros avançados ativos (sócio, situação, etc.).
  // A busca por TEXTO não restringe (seleção por busca continua acumulando); os filtros sim — assim
  // filtrar por um sócio e exportar traz só o daquele sócio, mesmo que haja seleção antiga de outros.
  const [sel, setSel] = useState(() => new Set());
  const selecionados = base.filter((a) => sel.has(a.id) && matchAvancado(a));
  const toggleAnimal = (id) => setSel((s) => { const n = new Set(s); n.has(id) ? n.delete(id) : n.add(id); return n; });
  const todos = () => setSel((s) => { const n = new Set(s); listaF.forEach((a) => n.add(a.id)); return n; }); // adiciona os visíveis (acumula)
  const nenhum = () => setSel(new Set()); // limpa TODA a seleção
  const toggleCampo = (k) => setCampos((c) => ({ ...c, [k]: !c[k] }));
  const nCampos = Object.values(campos).filter(Boolean).length;

  /* valores no relatório: a compra de um pacote fica UMA vez no pacote, e o custo de uma prenhez gerada
     de aspiração fica na aspiração. Para o relatório mostrar o valor de cada ficha:
     - doadora de pacote → parte igual do pacote (total ÷ nº de doadoras);
     - prenhez gerada de aspiração sem valor próprio → parte igual do custo da aspiração (÷ nº de prenhezes geradas).
     A coluna "Origem do valor" diz de onde veio. Nada é gravado; os totais não contam duas vezes. */
  const finRel = (a, prof = 0) => finRelDe(a, ativos, prof);
  const finR = (a) => finRel(a).f;
  // prenhez cujo custo vem de uma aspiração que também está no relatório: o valor já está na linha da aspiração
  // (o mesmo vale para a doadora quando o próprio pacote também está no relatório)
  const contaNoTotal = (a, ids) => { const r = finRel(a); return !((r.aspOrig && ids.has(r.aspOrig)) || (r.root && r.root.id !== a.id && ids.has(r.root.id))); };
  const parcelasRel = (a) => { const r = finRel(a); if (r.root === a) return parcelasUnificadas(a); return parcelasUnificadas(r.root).map((p) => ({ ...p, valor: num(p.valor) * r.s, valorPago: num(p.valorPago) * r.s, valorBase: num(p.valorBase) * r.s, valorAdic: num(p.valorAdic) * r.s })); };

  // monta uma linha (objeto) para o animal conforme campos marcados
  const linhaDe = (a) => {
    if (a && a.__pac) return linhaPacote(a);
    const fr = finRel(a); const f = fr.f; const row = {};
    if (campos.basico) { row["Tipo"] = a.tipo; row["Nome"] = a.nome; row["Registro"] = a.registro || ""; row["Sexo"] = a.sexo || ""; row["Categoria"] = a.categoria || a.raca || ""; if (a.tipo === "animal") row["Situação"] = ehAtivo(a) ? "Ativo" : "Inativo"; else if (!ehPacote(a) && (a.tipo === "aspiracao" || a.tipo === "prenhez")) { const g = a.tipo === "prenhez" ? statusPrenhez(a).grupo : a.statusGrupo || (aspAtiva(a) ? "andamento" : "concluido"); row["Situação"] = [grupoAtivo(g) ? "Ativo" : GRUPO_TXT[g] || "", a.tipo === "prenhez" ? statusPrenhez(a).txt : a.statusAuto || ""].filter(Boolean).join(" · "); } row["Criatório responsável"] = a.ondeEsta || ""; row["Nascimento"] = a.nascimento ? dataBR(a.nascimento) : ""; }
    else { row["Nome"] = a.nome; }
    if (campos.idade) row["Idade"] = idadeTexto(a.nascimento); // sempre logo após o Nascimento (ou após o Nome, se Básicos estiver off)
    // pacote: uma linha só, com as doadoras (e a situação de cada uma)
    if (ehPacote(a)) {
      const ds = doadorasDe(a);
      row["Doadoras"] = ds.map((x) => `${x.doadora || x.nome}${x.regDoadora ? ` (${x.regDoadora})` : ""}${x.pai ? ` × ${x.pai}` : ""}`).join("; ");
      if (campos.reprodutivo) row["Situação das doadoras"] = ds.map((x) => `${x.doadora || x.nome}: ${x.tipo === "prenhez" ? statusPrenhez(x).txt : dadosAsp(x, lista, (db && db.embrioes) || []).st[0]}`).join("; ");
    }
    if (campos.genealogia) { row["Pai"] = a.pai || a.touro || ""; row["Mãe"] = a.mae || a.doadora || ""; row["Registro da mãe"] = a.maeRegistro || a.regDoadora || ""; row["Avô paterno"] = a.avoPaterno || ""; row["Avó paterna"] = a.avoPaterna || ""; row["Avô materno"] = a.avoMaterno || ""; row["Avó materna"] = a.avoMaterna || ""; row["Obs. genealógicas"] = a.obsGen || ""; }
    if (campos.sociedade) row["Sociedade"] = socioStr(a);
    if (campos.participacao) row["Participação atual (%)"] = participacaoAtual(a);
    if (campos.estimado) row["Valor estimado"] = f.totalEstimado;
    if (campos.investido) row["Total investido"] = f.total;
    if (campos.pago) row["Valor pago"] = f.pago;
    if (campos.aberto) row["Valor em aberto"] = f.aberto;
    if ((campos.estimado || campos.investido || campos.pago || campos.aberto) && a.tipo !== "animal") row["Origem do valor"] = fr.origem;
    if (campos.parcelas) { const uni = parcelasRel(a); row["Parcelas (qtd)"] = uni.length; row["Valor parcela"] = f.valor; row["Parcelas (total)"] = uni.reduce((s, p) => s + num(p.valor), 0); }
    if (campos.comissao) { row["Comissão (%)"] = f.com.pct; row["Comissão (R$)"] = f.com.total; }
    if (campos.compras) row["Compras adicionais"] = (a.comprasAdic || []).map((c) => `+${num(c.pctAdicional)}% ${fmt(num(c.valor) || num(c.valorParcela) * num(c.parcelas))}`).join("; ");
    if (campos.vendas) row["Vendas"] = vendasDo(a).map((v) => `${v.tipo}${v.pctVendida ? " " + v.pctVendida + "%" : ""} ${fmt(v.valor)}`).join("; ");
    if (campos.prenhezVinc) row["Prenhezes vinculadas"] = prenhezVinculadas(a, ativos).map((x) => x.nome).join("; ");
    if (campos.aspiracaoVinc) row["Aspirações vinculadas"] = aspVinculadas(a, ativos).map((x) => x.nome).join("; ");
    if (campos.historico) row["Histórico financeiro"] = (a.historico || []).map((h) => `${dataBR(h.data)}: ${h.desc || h.tipo}`).join(" | ");
    if (campos.reprodutivo) {
      // "Criatório responsável" (localização atual, em Básicos) já cobre a.ondeEsta;
      // aqui só entra o criatório de ORIGEM quando ele existe e é DIFERENTE — sem duplicar.
      if (a.criatorio && lc(a.criatorio) !== lc(a.ondeEsta || "")) row["Criatório de origem"] = a.criatorio;
      if (a.tipo === "prenhez") { row["Previsão parto"] = a.previsaoParto ? dataBR(a.previsaoParto) : ""; row["Data parto"] = a.dataParto ? dataBR(a.dataParto) : ""; row["Receptora"] = a.receptora || ""; row["Responsável"] = a.responsavel || ""; }
      if (a.tipo === "aspiracao") { row["Oócitos"] = a.oocitos || ""; row["Embriões"] = a.embrioes || ""; row["Embriões transf."] = a.embrioesTransf || ""; row["Prenhezes conf."] = a.prenhezesConf || ""; }
    }
    if (campos.videos) row["Vídeos (links)"] = videosTexto(a);
    if (campos.obs) row["Observações"] = a.obs || "";
    return row;
  };

  /* ---- opções de exportação (janela única): agrupamento + ordenação ---- */
  const [showExport, setShowExport] = useState(false);
  const EXP_PADRAO = { formato: "pdf", agrupar: "nenhum", ordenar: "nomeAZ", titulos: true, consolidar: true, abasDetalhe: false };
  // ordem lógica das colunas no Excel (nome primeiro; o resto se adapta aos campos marcados)
  const ORDEM_COL = ["Nome", "Registro", "Tipo", "Sexo", "Categoria", "Situação", "Nascimento", "Idade", "Criatório responsável", "Criatório de origem", "Doadoras", "Situação das doadoras", "Pai", "Mãe", "Registro da mãe", "Avô paterno", "Avó paterna", "Avô materno", "Avó materna", "Obs. genealógicas", "Sociedade", "Participação atual (%)", "Valor estimado", "Total investido", "Valor pago", "Valor em aberto", "Origem do valor", "Parcelas (qtd)", "Valor parcela", "Parcelas (total)", "Comissão (%)", "Comissão (R$)", "Compras adicionais", "Vendas", "Prenhezes vinculadas", "Aspirações vinculadas", "Histórico financeiro", "Previsão parto", "Data parto", "Receptora", "Responsável", "Oócitos", "Embriões", "Embriões transf.", "Prenhezes conf.", "Vídeos (links)", "Observações"];
  const [exp, setExp] = useState(EXP_PADRAO);
  const [pdfDoc, setPdfDoc] = useState(null);   // HTML do relatório em pré-visualização (null = visualizador fechado)
  const pdfFrame = useRef(null);
  const [gerandoPdf, setGerandoPdf] = useState(false);
  // Carrega uma biblioteca pela CDN só quando o usuário clica (não pesa no carregamento do site
  // e não precisa mexer no package.json — continua tudo num arquivo só).
  const carregarScript = (src) => new Promise((resolve, reject) => {
    const existente = [...document.scripts].find((s) => s.src === src);
    if (existente) { if (existente.dataset.pronto) return resolve(); existente.addEventListener("load", () => resolve()); existente.addEventListener("error", reject); return; }
    const s = document.createElement("script"); s.src = src;
    s.onload = () => { s.dataset.pronto = "1"; resolve(); }; s.onerror = reject;
    document.head.appendChild(s);
  });
  // Gera um PDF REAL (não um textinho) a partir do relatório e entrega como arquivo/Blob.
  // O relatório é renderizado numa LARGURA FIXA de folha A4 (fora da tela), pra o PDF sair
  // sempre em layout de página normal — igual no computador — mesmo gerando pelo celular.
  const gerarPdfBlob = async () => {
    if (!pdfDoc) throw new Error("sem conteúdo");
    const t = (pdfDoc.match(/<h1>([^<]*)<\/h1>/) || [])[1] || "Relatório";
    return relPdfDeHtml(pdfDoc, { titulo: t.replace(/&amp;/g, "&") });
  };
  const nomePdf = () => `Relatorio-SM-${relAgora().iso}.pdf`;
  const baixarPdf = async () => {
    setGerandoPdf(true);
    try {
      const blob = await gerarPdfBlob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a"); a.href = url; a.download = nomePdf(); document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 4000);
    } catch (e) { console.warn("Falha ao gerar o PDF:", e && (e.stack || e.message || e)); imprimirPdf(); }
    finally { setGerandoPdf(false); }
  };
  const compartilharPdf = async () => {
    setGerandoPdf(true);
    try {
      const blob = await gerarPdfBlob();
      const file = new File([blob], nomePdf(), { type: "application/pdf" });
      if (navigator.canShare && navigator.canShare({ files: [file] })) {
        await navigator.share({ files: [file], title: "Relatório SM Agropecuária" });
      } else {
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a"); a.href = url; a.download = nomePdf(); document.body.appendChild(a); a.click(); a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 4000);
      }
    } catch (e) { if (!(e && e.name === "AbortError")) imprimirPdf(); }
    finally { setGerandoPdf(false); }
  };
  // último recurso: impressão nativa do navegador (iOS: "Salvar em Arquivos" vira PDF)
  const imprimirPdf = () => {
    try { const f = pdfFrame.current; if (f && f.contentWindow) { f.contentWindow.focus(); f.contentWindow.print(); } }
    catch (e) { alert("Para salvar em PDF, use o menu do navegador (Compartilhar → Imprimir → Salvar em PDF)."); }
  };

  const AGRUPAR_OPC = [["nenhum", "Sem agrupamento"], ["socio", "Sócio"], ["idade", "Faixa de idade"], ["leilao", "Leilão"], ["situacao", "Situação (Ativo/Inativo)"], ["ondeEsta", "Criatório"], ["participacao", "Participação da SM"]];
  const ORDENAR_OPC = [["nomeAZ", "Nome (A–Z)"], ["nomeZA", "Nome (Z–A)"], ["idadeAsc", "Idade crescente"], ["idadeDesc", "Idade decrescente"], ["compraRecente", "Data de compra (mais recente)"], ["compraAntiga", "Data de compra (mais antiga)"], ["partDesc", "Participação da SM (maior → menor)"], ["valorDesc", "Valor (maior → menor)"]];
  const PREFIXO_GRUPO = { socio: "SÓCIO", idade: "FAIXA DE IDADE", leilao: "LEILÃO", situacao: "SITUAÇÃO", ondeEsta: "CRIATÓRIO", participacao: "PARTICIPAÇÃO DA SM" };
  const ORDEM_IDADE = ["Até 12 meses", "13 a 24 meses", "25 a 36 meses", "37 a 48 meses", "49 a 60 meses", "Acima de 60 meses", "Idade não informada"];
  const FAIXAS_PART = [["100%", (p) => p >= 100], ["75% a 99%", (p) => p >= 75 && p < 100], ["50% a 74%", (p) => p >= 50 && p < 75], ["25% a 49%", (p) => p >= 25 && p < 50], ["1% a 24%", (p) => p >= 1 && p < 25], ["0% (sem participação)", (p) => p < 1]];

  // chaves de grupo de um registro (sócio pode gerar várias — aparece em mais de um grupo, sem duplicar no total)
  const grupoKeysDe = (a, modo) => {
    switch (modo) {
      case "socio": { const s = (a.sociedadeAtual || a.socios || []).filter(Boolean).map((x) => x.nome).filter(Boolean); return s.length ? s : ["Sem sócio informado"]; }
      case "idade": { const m = mesesDe(a.nascimento); if (m == null) return ["Idade não informada"]; if (m <= 12) return ["Até 12 meses"]; if (m <= 24) return ["13 a 24 meses"]; if (m <= 36) return ["25 a 36 meses"]; if (m <= 48) return ["37 a 48 meses"]; if (m <= 60) return ["49 a 60 meses"]; return ["Acima de 60 meses"]; }
      case "leilao": return [a.leilao ? a.leilao : "Sem leilão informado"];
      case "situacao": return [(a.__pac ? a.__sit.ativas > 0 : estaAtivo(a)) ? "Ativos" : "Inativos"];
      case "ondeEsta": return [a.ondeEsta ? a.ondeEsta : "Sem criatório informado"];
      case "participacao": { const p = participacaoAtual(a); const f = FAIXAS_PART.find((z) => z[1](p)); return [f ? f[0] : "0% (sem participação)"]; }
      default: return ["Todos os registros"];
    }
  };

  const ordenarLista = (arr, modo) => {
    const c = [...arr];
    const mes = (a) => { const m = mesesDe(a.nascimento); return m == null ? null : m; };
    const est = (a) => (a.__pac ? a.__fin.est : finR(a).totalEstimado);
    const cmpNome = (a, b) => lc(a.nome).localeCompare(lc(b.nome), "pt-BR");
    switch (modo) {
      case "nomeZA": c.sort((a, b) => cmpNome(b, a)); break;
      case "idadeAsc": c.sort((a, b) => { const x = mes(a), y = mes(b); if (x == null && y == null) return cmpNome(a, b); if (x == null) return 1; if (y == null) return -1; return x - y || cmpNome(a, b); }); break;
      case "idadeDesc": c.sort((a, b) => { const x = mes(a), y = mes(b); if (x == null && y == null) return cmpNome(a, b); if (x == null) return 1; if (y == null) return -1; return y - x || cmpNome(a, b); }); break;
      case "compraRecente": c.sort((a, b) => String(b.dataCompra || "").localeCompare(String(a.dataCompra || "")) || cmpNome(a, b)); break;
      case "compraAntiga": c.sort((a, b) => { const av = a.dataCompra || "", bv = b.dataCompra || ""; if (!av && !bv) return cmpNome(a, b); if (!av) return 1; if (!bv) return -1; return av.localeCompare(bv) || cmpNome(a, b); }); break;
      case "partDesc": c.sort((a, b) => participacaoAtual(b) - participacaoAtual(a) || cmpNome(a, b)); break;
      case "valorDesc": c.sort((a, b) => est(b) - est(a) || cmpNome(a, b)); break;
      default: c.sort(cmpNome); // nomeAZ
    }
    return c;
  };

  /* ---- Consolidação por PACOTE DE AQUISIÇÃO (negociação única) ----
   * Prenhezes/aspirações que compartilham o MESMO pacoteId (o registro de compra onde
   * leilão, data, parcelas, comissão e sociedade ficam uma única vez) viram UM bloco só.
   * NUNCA multiplica valores: o financeiro consolidado é a soma dos rateios (finR) com o
   * mesmo dedupe dos totais gerais — a soma dos N rateios volta exatamente ao total do pacote.
   * Quem não tem pacoteId continua individual (não inventa agrupamento). */
  const contagemSitPac = (itens) => {
    let ativas = 0, nascidas = 0, encerradas = 0;
    itens.forEach((p) => {
      if (p.tipo !== "prenhez") return;
      const q = Math.max(1, qtdTotal(p)), nasc = qtdConvertidos(p), s = statusPrenhez(p);
      if (grupoAtivo(s.grupo)) ativas += q;
      else if (s.sub === "nasc" || nasc > 0) nascidas += (nasc || q);
      else encerradas += q;
    });
    return { ativas, nascidas, encerradas };
  };
  const montarPacote = (key, itens) => {
    const pac = pacoteDe(ativos, itens[0]) || {};
    const tipo = itens.every((x) => x.tipo === "aspiracao") ? "aspiracao" : "prenhez";
    const dmap = new Map();
    itens.forEach((x) => { const d = (x.doadora || x.nome || "").trim(); if (d && !dmap.has(d)) dmap.set(d, x.regDoadora || ""); });
    const doadoras = [...dmap.entries()];
    const tmap = new Map();
    itens.forEach((x) => { const t = (x.touro || x.pai || "").trim() || "—"; tmap.set(t, (tmap.get(t) || 0) + Math.max(1, qtdTotal(x))); });
    const qtd = itens.reduce((s, x) => s + Math.max(1, qtdTotal(x)), 0);
    const ids = new Set(itens.map((x) => x.id));
    let total = 0, pago = 0, aberto = 0, est = 0;
    itens.filter((x) => contaNoTotal(x, ids)).forEach((x) => { const f = finR(x); total += f.total; pago += f.pago; aberto += f.aberto; est += f.totalEstimado; });
    const umaDoad = doadoras.length === 1 ? doadoras[0][0] : "";
    const tourosArr = [...tmap.keys()].filter((t) => t && t !== "—");
    const label = pac.leilao
      ? `${rotuloPacote(pac)}${umaDoad ? " · " + umaDoad : ""}`
      : umaDoad
        ? `${umaDoad}${tourosArr.length === 1 ? " × " + tourosArr[0] : ""}`
        : (rotuloPacote(pac) || `Pacote (${tipo === "aspiracao" ? "aspirações" : "prenhezes"})`);
    // participação e sociedade herdam da ORIGEM do valor (o pacote, ou a aspiração de origem via finRel),
    // porque na ficha da prenhez elas ficam em branco (0%) — o custo e a % moram no registro de origem.
    const raiz = (pac && num(pac.porcentagemComprada) > 0) ? pac : (((finRel(itens[0]) || {}).root) || itens[0] || {});
    const pct = num(raiz.porcentagemComprada) || num(itens[0] && itens[0].porcentagemComprada) || 0;
    const soc = (pac.socios && pac.socios.length) ? pac.socios
      : ((raiz.sociedadeAtual || raiz.socios || (itens[0] && (itens[0].sociedadeAtual || itens[0].socios))) || []);
    return {
      __pac: true, id: "pac:" + key, tipo, nome: label,
      leilao: pac.leilao || raiz.leilao || (itens[0] && itens[0].leilao) || "", dataCompra: pac.dataCompra || raiz.dataCompra || (itens[0] && itens[0].dataCompra) || "", ondeEsta: pac.ondeEsta || (itens[0] && itens[0].ondeEsta) || "",
      socios: soc, sociedadeAtual: soc,
      porcentagemComprada: pct, comprasAdic: (raiz.comprasAdic && raiz.comprasAdic.length) ? raiz.comprasAdic : ((itens[0] && itens[0].comprasAdic) || []),
      __itens: itens, __doadoras: doadoras, __acas: [...tmap.entries()], __qtd: qtd,
      __sit: contagemSitPac(itens), __fin: { total, pago, aberto, est }, __vendedor: pac.vendedor || "",
    };
  };
  // substitui N fichas da mesma aquisição por 1 entrada consolidada; mantém as demais individuais.
  // 1º tenta o vínculo de pacote (pacoteId); quando não há pacote, junta as fichas soltas pela DOADORA.
  const consolidarPacotes = (itensSel) => {
    const porPac = new Map(), porDoad = new Map(), soltos = [], pacRecs = new Map();
    itensSel.forEach((a) => {
      if (a && a.tipo === "pacote") { pacRecs.set(a.id, a); return; }   // registro de pacote: decide depois
      const ehPA = a && (a.tipo === "prenhez" || a.tipo === "aspiracao");
      if (ehPA && a.pacoteId) { if (!porPac.has(a.pacoteId)) porPac.set(a.pacoteId, []); porPac.get(a.pacoteId).push(a); return; }
      if (ehPA) { const d = (a.doadora || "").trim().toLowerCase(); if (d) { if (!porDoad.has(d)) porDoad.set(d, []); porDoad.get(d).push(a); return; } }
      soltos.push(a);
    });
    const entradas = [...soltos];
    porPac.forEach((arr, k) => {
      if (arr.length < 2) { entradas.push(arr[0]); return; }   // 1 só: não precisa consolidar
      entradas.push(montarPacote(k, arr));
      pacRecs.delete(k);   // o registro de pacote já está representado no bloco consolidado — não repete
    });
    porDoad.forEach((arr, d) => { if (arr.length < 2) entradas.push(arr[0]); else entradas.push(montarPacote("doad:" + d, arr)); });
    pacRecs.forEach((p) => entradas.push(p));   // pacotes não consolidados voltam como estavam
    return entradas;
  };
  // linha (objeto) de uma entrada consolidada de pacote — respeita os campos marcados
  const linhaPacote = (P) => {
    const row = {}; const d = P.__doadoras;
    row["Tipo"] = P.tipo; row["Nome"] = P.nome;
    row[d.length > 1 ? "Doadoras" : "Doadora"] = d.map(([n, rg]) => (rg ? `${n} (${rgdTxt(rg)})` : n)).join("; ") || "—";
    row["Quantidade"] = `${P.__qtd} ${P.tipo === "aspiracao" ? "aspiração(ões)" : "prenhez(es)"}`;
    row[P.__acas.length > 1 ? "Acasalamentos" : "Touro"] = P.__acas.map(([t, q]) => (P.__acas.length > 1 ? `${t} (${q})` : t)).join("; ") || "—";
    if (P.leilao) row["Leilão de origem"] = P.leilao;
    if (P.dataCompra) row["Data da aquisição"] = dataBR(P.dataCompra);
    if (P.__vendedor) row["Vendedor"] = P.__vendedor;
    if (P.ondeEsta) row["Criatório"] = P.ondeEsta;
    if (P.tipo === "prenhez") row["Situação das prenhezes"] = `${P.__sit.ativas} ativa(s) · ${P.__sit.nascidas} nascida(s) · ${P.__sit.encerradas} encerrada(s)`;
    if (campos.sociedade) row["Sociedade"] = socioStr(P);
    if (campos.participacao) row["Participação atual (%)"] = participacaoAtual(P);
    if (campos.estimado) row["Valor estimado"] = P.__fin.est;
    if (campos.investido) row["Total investido"] = P.__fin.total;
    if (campos.pago) row["Valor pago"] = P.__fin.pago;
    if (campos.aberto) row["Valor em aberto"] = P.__fin.aberto;
    return row;
  };

  // monta os grupos ordenados (chaves em ordem lógica) já com os itens ordenados
  const montarGrupos = (listaSel, modo, ordenar) => {
    if (modo === "nenhum") return [{ titulo: "Todos os registros", itens: ordenarLista(listaSel, ordenar) }];
    const map = new Map();
    listaSel.forEach((a) => grupoKeysDe(a, modo).forEach((k) => { if (!map.has(k)) map.set(k, []); map.get(k).push(a); }));
    let chaves = [...map.keys()];
    if (modo === "idade") chaves = ORDEM_IDADE.filter((k) => map.has(k));
    else if (modo === "situacao") chaves = ["Ativos", "Inativos"].filter((k) => map.has(k));
    else if (modo === "participacao") chaves = FAIXAS_PART.map((f) => f[0]).filter((k) => map.has(k));
    else { const sem = chaves.filter((k) => /^Sem /.test(k)); const outros = chaves.filter((k) => !/^Sem /.test(k)).sort((a, b) => lc(a).localeCompare(lc(b), "pt-BR")); chaves = [...outros, ...sem]; }
    return chaves.map((k) => ({ titulo: (PREFIXO_GRUPO[modo] ? PREFIXO_GRUPO[modo] + ": " : "") + k, itens: ordenarLista(map.get(k), ordenar) }));
  };

  // totais gerais SEM duplicidade (sempre sobre os selecionados únicos)
  const totaisGerais = () => {
    const temFin = campos.estimado || campos.investido || campos.pago || campos.aberto;
    let est = 0, inv = 0, pago = 0, aberto = 0;
    const idsSel = new Set(selecionados.map((x) => x.id));
    selecionados.filter((a) => contaNoTotal(a, idsSel)).forEach((a) => { const f = finR(a); est += f.totalEstimado; inv += f.total; pago += f.pago; aberto += f.aberto; });
    return { unicos: selecionados.length, temFin, est, inv, pago, aberto };
  };

  // cor pastel por categoria de campo (cabeçalhos/rótulos) — células de dados ficam brancas
  const corCampoHex = (k) => {
    if (/^(tipo|nome|registro|sexo|categoria|nascimento|idade|situação|raça)/i.test(k)) return "E6F0E9"; // verde pastel — identificação
    if (/sócio|sociedade|participa/i.test(k)) return "EFE8F5"; // lilás — sociedade
    if (/valor|investido|estimado|pago|aberto|parcela|comiss/i.test(k)) return "E8F0FB"; // azul — financeiro
    if (/leilão|vendedor|comprador|compra|aquisi|pai|mãe|avô|avó|genealóg|criatório|receptora|responsável|oócitos|embri|prenhez|previsão parto|data parto/i.test(k)) return "F3ECD9"; // bege — leilão/aquisição/reprodutivo
    if (/onde|histór|obs|víde/i.test(k)) return "EFEFEF"; // cinza — complementar
    return "F5F2EA";
  };

  /* ---- conteúdo comum ao PDF e ao Excel (mesmos dados, filtros e totais) ---- */
  const TIPO_LBL = { animal: "Animal", prenhez: "Prenhez", aspiracao: "Aspiração", pacote: "Pacote" };
  const ehMoeda = (k) => relTipoColuna(k) === "moeda";
  const ehPct = (k) => relTipoColuna(k) === "pct";
  const valorTxt = (k, v) => (v == null || v === "" ? "—" : typeof v === "number" && ehMoeda(k) ? fmt(v) : ehPct(k) && v !== "" ? `${String(v).replace(".", ",")}%` : k === "Tipo" ? TIPO_LBL[v] || v : String(v));
  const metaRel = (o) => {
    const agr = (AGRUPAR_OPC.find(([k]) => k === o.agrupar) || [])[1] || "";
    const ord = (ORDENAR_OPC.find(([k]) => k === o.ordenar) || [])[1] || "";
    const filtros = [...chipsAtivos.map((c) => c.label), q.trim() ? `Busca: “${q.trim()}”` : "", o.agrupar !== "nenhum" ? `Agrupado por: ${agr}` : "", `Ordenado por: ${ord}`, `${nCampos} grupo(s) de informações`];
    const porTipo = ["animal", "prenhez", "aspiracao"].map((t) => [t, selecionados.filter((a) => a.tipo === t).length]).filter(([, n]) => n);
    return { agr, ord, filtros: filtros.filter(Boolean), porTipo };
  };
  const tituloRel = () => { const ts = [...new Set(selecionados.map((a) => a.tipo))]; return ts.length === 1 ? `Relatório de ${({ animal: "Animais", prenhez: "Prenhezes", aspiracao: "Aspirações" })[ts[0]]}` : "Relatório do Plantel"; };

  const exportarExcel = async (opts) => {
    if (!selecionados.length) return;
    const o = opts || exp;
    const entradas = o.consolidar === false ? selecionados : consolidarPacotes(selecionados);
    const grupos = montarGrupos(entradas, o.agrupar, o.ordenar);
    const M = metaRel(o);
    const linhasPorId = new Map(); const colset = [];
    entradas.forEach((a) => { const r = linhaDe(a); linhasPorId.set(a.id, r); Object.keys(r).forEach((k) => { if (!colset.includes(k)) colset.push(k); }); });
    const agrupado = o.agrupar !== "nenhum";
    const colGrupo = agrupado ? (PREFIXO_GRUPO[o.agrupar] ? M.agr : "Grupo") : null;
    // uma tabela contínua (com filtro e cabeçalho congelado); o agrupamento vira a primeira coluna
    const linhas = [];
    grupos.forEach((g) => g.itens.forEach((a) => {
      const r = { ...linhasPorId.get(a.id) }; if (r.Tipo) r.Tipo = TIPO_LBL[r.Tipo] || r.Tipo;
      // Sociedade consolidada na aba principal: nome, % e observações (quando houver)
      if (campos.sociedade && r["Sociedade"] != null) { const socs = (a.sociedadeAtual || a.socios || []).filter(Boolean); if (socs.some((s) => s.obs)) r["Sociedade"] = socs.map((s) => `${s.nome} ${num(s.pct)}%${s.obs ? ` (${s.obs})` : ""}`).join("; "); }
      if (agrupado) r[colGrupo] = g.titulo.replace(/^[^:]+:\s*/, "");
      linhas.push(r);
    }));
    const T = totaisGerais();
    // ordem lógica das colunas (nome primeiro); colunas desconhecidas mantêm a ordem original, ao final
    const colOrd = colset.slice().sort((x, y) => { const ix = ORDEM_COL.indexOf(x), iy = ORDEM_COL.indexOf(y); return (ix < 0 ? 900 + colset.indexOf(x) : ix) - (iy < 0 ? 900 + colset.indexOf(y) : iy); });
    const colunasMain = agrupado ? [colGrupo, ...colOrd] : colOrd;
    // POR PADRÃO: uma aba só (Relatório), com totais ao final. Abas de detalhe são opcionais.
    const abas = [
      { nome: "Relatório", titulo: tituloRel(), colunas: colunasMain, linhas, totalizar: true, congelarColunas: (agrupado ? 1 : 0) + Math.max(0, colOrd.indexOf("Nome")) + 1 },
    ];
    if (o.abasDetalhe) {
      const resumo = [
        { Indicador: "Registros únicos", Valor: T.unicos },
        ...M.porTipo.map(([t, n]) => ({ Indicador: ({ animal: "Animais", prenhez: "Prenhezes", aspiracao: "Aspirações" })[t], Valor: n })),
        ...(T.temFin ? [{ Indicador: "Valor estimado (total)", Valor: fmt(T.est) }, { Indicador: "Total investido", Valor: fmt(T.inv) }, { Indicador: "Valor pago", Valor: fmt(T.pago) }, { Indicador: "Valor em aberto", Valor: fmt(T.aberto) }] : []),
        ...(agrupado ? [{ Indicador: "Agrupamento", Valor: M.agr }] : []),
        { Indicador: "Ordenação", Valor: M.ord },
        ...chipsAtivos.map((c) => ({ Indicador: "Filtro", Valor: c.label })),
      ];
      abas.push({ nome: "Resumo", titulo: `${tituloRel()} — resumo`, colunas: ["Indicador", "Valor"], tipos: { Valor: "texto" }, semFiltro: true, linhas: resumo });
      if (campos.sociedade) {
        const rows = []; selecionados.forEach((a) => ((a.sociedadeAtual || a.socios || []).filter(Boolean)).forEach((s) => rows.push({ Animal: a.nome, Sócio: s.nome, "Porcentagem (%)": num(s.pct), Observações: s.obs || "" })));
        if (rows.length) abas.push({ nome: "Sociedade", titulo: "Sociedade (detalhado)", colunas: ["Animal", "Sócio", "Porcentagem (%)", "Observações"], linhas: rows, congelarColunas: 1 });
      }
      if (campos.parcelas) {
        const rows = [], idsP = new Set(selecionados.map((x) => x.id)); selecionados.filter((a) => contaNoTotal(a, idsP)).forEach((a) => parcelasRel(a).forEach((p) => rows.push({ Animal: a.nome, "Nº": p.numero, Vencimento: dataBR(p.venc), Valor: p.valor, Origem: p.valorAdic > 0 && p.valorBase > 0 ? "original+adicional" : p.valorAdic > 0 ? "adicional" : "original" })));
        if (rows.length) abas.push({ nome: "Parcelas", titulo: "Parcelas", colunas: ["Animal", "Nº", "Vencimento", "Valor", "Origem"], linhas: rows, totalizar: true, congelarColunas: 1 });
      }
      if (campos.vendas) {
        const rows = []; selecionados.forEach((a) => vendasDo(a).forEach((v) => rows.push({ Animal: a.nome, Tipo: v.tipo, Data: dataBR(v.data), "% vendida": v.pctVendida || "", Comprador: v.comprador || "", Valor: v.valor })));
        if (rows.length) abas.push({ nome: "Vendas", titulo: "Vendas", colunas: ["Animal", "Tipo", "Data", "% vendida", "Comprador", "Valor"], linhas: rows, totalizar: true, congelarColunas: 1 });
      }
      if (campos.compras) {
        const rows = []; selecionados.forEach((a) => (a.comprasAdic || []).forEach((c) => rows.push({ Animal: a.nome, Data: dataBR(c.data), "% adquirida": num(c.pctAdicional), Valor: num(c.valor) || num(c.valorParcela) * num(c.parcelas), Parcelas: c.parcelas || "" })));
        if (rows.length) abas.push({ nome: "Compras", titulo: "Compras adicionais", colunas: ["Animal", "Data", "% adquirida", "Valor", "Parcelas"], linhas: rows, totalizar: true, congelarColunas: 1 });
      }
    }
    await relExcel({ arquivo: `Relatorio-SM-${relAgora().iso}.xlsx`, titulo: tituloRel(), info: `${T.unicos} registro(s)${chipsAtivos.length ? ` · ${chipsAtivos.length} filtro(s)` : ""}`, abas });
  };

  const exportarPDF = (opts) => {
    if (!selecionados.length) return;
    const o = opts || exp;
    const entradas = o.consolidar === false ? selecionados : consolidarPacotes(selecionados);
    const M = metaRel(o);
    const LONGOS = /Histórico|Sociedade|Vendas|Compras adicionais|Observações|vinculadas|Obs\. genealógicas/;
    const genKeys = ["Pai", "Mãe", "Registro da mãe", "Avô paterno", "Avó paterna", "Avô materno", "Avó materna", "Obs. genealógicas"];
    // registro: cabeçalho (nome, tipo, RGD, situação) + todas as informações marcadas + genealogia (materna à esquerda, paterna à direita)
    const blocoDe = (a) => {
      if (a.__pac) {
        const row = linhaPacote(a);
        const fora = new Set(["Tipo", "Nome", "Quantidade"]);
        const kv = Object.entries(row).filter(([k, v]) => !fora.has(k) && v !== "" && v != null).map(([k, v]) => {
          const fin = ehMoeda(k) || ehPct(k); const tom = k === "Valor em aberto" && num(v) > 0 ? " alerta" : (k === "Valor estimado" && v ? " pos" : "");
          return `<div><span>${relEsc(k)}</span><b class="${fin ? "fin" : ""}${tom}">${relEsc(valorTxt(k, v))}</b></div>`;
        }).join("");
        return `<div data-blk data-keep><article class="reg"><div class="reg-h"><div><h3>${relEsc(a.nome)}</h3>`
          + `<div class="reg-sub">${relEsc(TIPO_LBL[a.tipo] || a.tipo)} · pacote de aquisição</div></div>`
          + `<span class="pill">${a.__qtd} ${a.tipo === "aspiracao" ? "aspiração(ões)" : "prenhez(es)"}</span></div>`
          + `<div class="kv">${kv}</div></article></div>`;
      }
      const row = linhaDe(a);
      const sub = [TIPO_LBL[a.tipo] || a.tipo, row["Registro"] ? rgdTxt(row["Registro"]) : "", row["Sexo"], row["Categoria"]].filter(Boolean).join(" · ");
      const sit = row["Situação"];
      const fora = new Set(["Nome", "Tipo", "Registro", "Situação", "Vídeos (links)", ...(campos.genealogia ? genKeys : [])]);
      const curtos = [], longos = [];
      Object.entries(row).forEach(([k, v]) => {
        if (fora.has(k) || (k === "Sexo" || k === "Categoria")) return;
        const txt = valorTxt(k, v);
        if (LONGOS.test(k) && String(v || "").length > 0) longos.push(`<div><span>${relEsc(k)}</span><p>${relEsc(txt)}</p></div>`);
        else { const fin = ehMoeda(k) || ehPct(k); const tom = k === "Valor estimado" && v ? " pos" : k === "Valor em aberto" && num(v) > 0 ? " alerta" : ""; curtos.push(`<div><span>${relEsc(k)}</span><b class="${fin ? "fin" : ""}${tom}">${relEsc(txt)}</b></div>`); }
      });
      if (campos.videos) { const vids = videosLista(a); if (vids.length) longos.push(`<div><span>Vídeos</span><p>${vids.map((v) => `<a href="${relEsc(v.url)}">${relEsc(v.tipo || "Vídeo")}: ${relEsc(v.url)}</a>`).join("<br>")}</p></div>`); }
      let html = `<div data-blk><article class="reg"><div class="reg-h"><div><h3>${relEsc(a.nome)}</h3><div class="reg-sub">${relEsc(sub)}</div></div>${sit ? `<span class="pill${sit === "Ativo" ? "" : " off"}">${relEsc(sit)}</span>` : ""}</div>`
        + (curtos.length ? `<div class="kv">${curtos.join("")}</div>` : "") + (longos.length ? `<div class="kl">${longos.join("")}</div>` : "") + `</article></div>`;
      if (campos.genealogia) {
        const svg = svgGenealogiaStr(a);
        const regMae = row["Registro da mãe"];
        if (svg) html += `<div data-blk><div class="gen"><div class="gen-t">Genealogia · ${relEsc(a.nome)}</div>${svg}<div class="leg"><span><i class="sw m"></i>Macho</span><span><i class="sw f"></i>Fêmea</span><span class="lado">◀ Materno</span><span class="lado">Paterno ▶</span></div>${regMae ? `<div class="obs">Registro da mãe: ${relEsc(regMae)}</div>` : ""}${a.obsGen ? `<div class="obs">Obs. genealógicas: ${relEsc(a.obsGen)}</div>` : ""}</div></div>`;
        else if (genKeys.some((k) => row[k])) html += `<div data-blk><div class="reg"><div class="gen-t">Genealogia</div><div class="kv">${genKeys.filter((k) => row[k]).map((k) => `<div><span>${relEsc(k)}</span><b>${relEsc(row[k])}</b></div>`).join("")}</div></div></div>`;
      }
      return html;
    };
    // índice: visão executiva dos registros incluídos (em partes, para nunca cortar na página)
    const colsIdx = [["Nome", (a, r) => `<b>${relEsc(a.nome)}</b>`], ["Tipo", (a) => relEsc(TIPO_LBL[a.tipo] || a.tipo)], ["Registro", (a) => relEsc(a.registro || "—")],
      ...(campos.participacao ? [["Participação", (a, r) => relEsc(valorTxt("Participação atual (%)", r["Participação atual (%)"])), "n"]] : []),
      ...(campos.estimado ? [["Valor estimado", (a, r) => relEsc(valorTxt("Valor estimado", r["Valor estimado"])), "n"]] : []),
      ...(campos.aberto ? [["Em aberto", (a, r) => relEsc(valorTxt("Valor em aberto", r["Valor em aberto"])), "n"]] : [])];
    const ordemIdx = ordenarLista(entradas, o.ordenar);
    const partes = [];
    for (let i = 0; i < ordemIdx.length; i += 18) partes.push(ordemIdx.slice(i, i + 18));
    const indice = partes.map((pt, pi) => `<section data-blk>${pi === 0 ? `<div class="sec">Registros incluídos (${ordemIdx.length})</div>` : ""}<table class="t"><thead><tr>${colsIdx.map(([h, , n]) => `<th class="${n || ""}">${h}</th>`).join("")}</tr></thead><tbody>${pt.map((a) => { const r = linhaDe(a); return `<tr>${colsIdx.map(([, f, n]) => `<td class="${n || ""}">${f(a, r)}</td>`).join("")}</tr>`; }).join("")}</tbody></table></section>`);
    const grupos = montarGrupos(entradas, o.agrupar, o.ordenar);
    const detalhe = [`<div data-blk data-keep><div class="sec" style="margin-top:8px">Detalhamento</div></div>`];
    grupos.forEach((g) => {
      if (o.agrupar !== "nenhum") detalhe.push(`<div data-blk data-keep><div class="grupo${o.titulos ? "" : " plano"}"><b>${relEsc(g.titulo)}</b><span>${g.itens.length} registro(s)</span></div></div>`);
      g.itens.forEach((a) => detalhe.push(blocoDe(a)));
    });
    const T = totaisGerais();
    const kpis = [["Registros", String(T.unicos), M.porTipo.map(([t, n]) => `${n} ${({ animal: "animal(is)", prenhez: "prenhez(es)", aspiracao: "aspiração(ões)" })[t]}`).join(" · ")]];
    if (selecionados.some((a) => a.tipo === "animal")) { const an = selecionados.filter((a) => a.tipo === "animal"); kpis.push(["Situação", `${an.filter(estaAtivo).length} ativo(s)`, `${an.filter((a) => !estaAtivo(a)).length} inativo(s)`]); }
    if (T.temFin) kpis.push(["Valor estimado", fmt(T.est), `investido ${fmt(T.inv)}`, "pos"], ["Pago · em aberto", fmt(T.pago), `em aberto ${fmt(T.aberto)}`, T.aberto > 0 ? "" : ""]);
    while (kpis.length < 4 && o.agrupar !== "nenhum" && kpis.length === 2) kpis.push(["Grupos", String(grupos.length), M.agr]);
    const totais = `<div data-blk><section class="totais"><div class="sec">Totais gerais · registros únicos</div><div class="linhas">
      <div class="kpi"><span>Registros</span><b>${T.unicos}</b></div>
      ${T.temFin ? `<div class="kpi"><span>Valor estimado</span><b class="pos">${relEsc(fmt(T.est))}</b></div><div class="kpi"><span>Valor pago</span><b>${relEsc(fmt(T.pago))}</b></div><div class="kpi"><span>Em aberto</span><b class="${T.aberto > 0 ? "alerta" : ""}">${relEsc(fmt(T.aberto))}</b></div>` : ""}
      </div>${T.temFin ? `<p class="sub" style="margin-top:8px">Total investido: ${relEsc(fmt(T.inv))}. Registros que aparecem em mais de um grupo são contados uma única vez.</p>` : ""}</section></div>`;
    const html = relHtmlDoc({ titulo: tituloRel(), subtitulo: `${T.unicos} registro(s) selecionado(s)${o.agrupar !== "nenhum" ? ` · agrupados por ${M.agr.toLowerCase()}` : ""}`, filtros: M.filtros, kpis, blocos: [...indice, ...detalhe, totais] });
    setPdfDoc(html);
  };

  return (
    <section className="wrap">
      <div className="card">
        <div className="card-h">Filtros principais</div>
        <div className="rep-princ">
          <div className="rep-campo"><label>Tipo de registro</label>
            <select className="rep-sel" value={adv.tipoReg} onChange={(e) => setAdv((p) => ({ ...p, tipoReg: e.target.value }))}>
              <option value="animal">Animais</option>
              <option value="prenhez">Prenhezes</option>
              <option value="aspiracao">Aspirações</option>
              <option value="todos">Todos</option>
            </select>
          </div>
          <div className="rep-campo"><label>Situação</label>
            <select className="rep-sel" value={adv.situacao} onChange={(e) => setAdv((p) => ({ ...p, situacao: e.target.value }))}>
              <option value="ativos">Ativos</option>
              <option value="inativos">Inativos / concluídos</option>
              <option value="todos">Todos</option>
            </select>
          </div>
          <div className="rep-campo rep-campo-busca"><label>Pesquisar</label>
            <div className="rep-busca-in">
              <input className="rep-inp" value={q} onChange={(e) => setQ(e.target.value)} placeholder="Nome ou RG…" />
              {q && <button className="btn btn-ghost" onClick={() => setQ("")}>limpar</button>}
            </div>
          </div>
        </div>

        <div className="rep-resumo">
          <b>{listaF.length}</b> registro(s) encontrado(s)
          {(chipsAtivos.length || q) ? <button className="btn btn-mini" style={{ marginLeft: 10 }} onClick={limparFiltros}>Limpar filtros</button> : null}
        </div>

        {chipsAtivos.length > 0 && (
          <div className="filtro-chips">
            {chipsAtivos.map((c) => <span className="fchip" key={c.k}>{c.label}<button onClick={c.clear}>✕</button></span>)}
          </div>
        )}

        <button className={`btn adv-toggle ${painelAberto ? "btn-gold" : "btn-ghost"}`} onClick={() => setPainelAberto((v) => !v)}>
          {painelAberto ? "▲ Ocultar filtros avançados" : "▼ Filtros avançados"}{chipsAtivos.length > 2 ? ` (${chipsAtivos.length - 2} extra)` : ""}
        </button>

        {painelAberto && (adv.tipoReg === "animal" || adv.tipoReg === "todos") && (
          <div className="adv-panel">
            {adv.tipoReg === "todos" && <p className="muted small" style={{ margin: "0 0 4px" }}>Os filtros avançados abaixo se aplicam apenas aos animais; prenhezes e aspirações seguem apenas o tipo e a situação.</p>}

            {/* Sociedade */}
            <div className="adv-grupo"><div className="adv-tit">Sociedade</div>
              {sociosOpc.length > 0 && <div className="adv-campo"><label>Sócios (qualquer um)</label>
                <div className="chip-opts">{sociosOpc.map((x) => <button key={x} className={`chip-opt ${adv.socios.includes(x) ? "on" : ""}`} onClick={() => toggleArr("socios", x)}>{x}</button>)}</div></div>}
              <div className="adv-row">
                <div className="adv-campo"><label>Participação da SM mín. (%)</label><input type="number" step="any" value={adv.partMin} onChange={(e) => setAdv((p) => ({ ...p, partMin: e.target.value }))} /></div>
                <div className="adv-campo"><label>máx. (%)</label><input type="number" step="any" value={adv.partMax} onChange={(e) => setAdv((p) => ({ ...p, partMax: e.target.value }))} /></div>
              </div>
              <div className="chip-opts">
                <button className={`chip-opt ${adv.comSociedade ? "on" : ""}`} onClick={() => setAdv((p) => ({ ...p, comSociedade: !p.comSociedade }))}>Com sociedade</button>
                <button className={`chip-opt ${adv.part100 ? "on" : ""}`} onClick={() => setAdv((p) => ({ ...p, part100: !p.part100 }))}>Participação 100%</button>
              </div>
            </div>

            {/* Aquisição */}
            <div className="adv-grupo"><div className="adv-tit">Aquisição</div>
              {leiloesOpc.length > 0 && <div className="adv-campo"><label>Leilões (qualquer um)</label>
                <div className="chip-opts">{leiloesOpc.map((x) => <button key={x} className={`chip-opt ${adv.leiloes.includes(x) ? "on" : ""}`} onClick={() => toggleArr("leiloes", x)}>{x}</button>)}</div></div>}
              <div className="adv-row">
                <div className="adv-campo"><label>Vendedor</label><input value={adv.vendedor} onChange={(e) => setAdv((p) => ({ ...p, vendedor: e.target.value }))} /></div>
                <div className="adv-campo"><label>Comprador</label><input value={adv.comprador} onChange={(e) => setAdv((p) => ({ ...p, comprador: e.target.value }))} /></div>
              </div>
              <div className="adv-row">
                <div className="adv-campo"><label>Compra de</label><input type="date" value={adv.compraDe} onChange={(e) => setAdv((p) => ({ ...p, compraDe: e.target.value }))} /></div>
                <div className="adv-campo"><label>até</label><input type="date" value={adv.compraAte} onChange={(e) => setAdv((p) => ({ ...p, compraAte: e.target.value }))} /></div>
              </div>
              <div className="adv-campo"><label>Tipo de aquisição</label>
                <div className="chip-opts">{AQUISICOES.map((x) => <button key={x} className={`chip-opt ${adv.aquisicao.includes(x) ? "on" : ""}`} onClick={() => toggleArr("aquisicao", x)}>{x}</button>)}</div></div>
            </div>

            {/* Localização */}
            <div className="adv-grupo"><div className="adv-tit">Criatório</div>
              <div className="adv-campo"><label>Criatório</label><input value={adv.ondeEsta} onChange={(e) => setAdv((p) => ({ ...p, ondeEsta: e.target.value }))} /></div>
            </div>

            {/* Financeiro */}
            <div className="adv-grupo"><div className="adv-tit">Financeiro</div>
              <div className="adv-row">
                <div className="adv-campo"><label>Valor estimado mín.</label><input type="number" step="any" value={adv.estMin} onChange={(e) => setAdv((p) => ({ ...p, estMin: e.target.value }))} /></div>
                <div className="adv-campo"><label>máx.</label><input type="number" step="any" value={adv.estMax} onChange={(e) => setAdv((p) => ({ ...p, estMax: e.target.value }))} /></div>
              </div>
              <div className="adv-row">
                <div className="adv-campo"><label>Valor pago mín.</label><input type="number" step="any" value={adv.pagoMin} onChange={(e) => setAdv((p) => ({ ...p, pagoMin: e.target.value }))} /></div>
                <div className="adv-campo"><label>Em aberto mín.</label><input type="number" step="any" value={adv.abertoMin} onChange={(e) => setAdv((p) => ({ ...p, abertoMin: e.target.value }))} /></div>
              </div>
            </div>

            {/* Identificação */}
            <div className="adv-grupo"><div className="adv-tit">Identificação</div>
              <div className="adv-campo"><label>Sexo</label>
                <div className="chip-opts">{["Fêmea", "Macho"].map((x) => <button key={x} className={`chip-opt ${adv.sexo.includes(x) ? "on" : ""}`} onClick={() => toggleArr("sexo", x)}>{x}</button>)}</div>
              </div>
              <div className="adv-campo"><label>Faixa de idade</label>
                <div className="chip-opts">{FAIXAS_IDADE.map(([k, l]) => <button key={k} className={`chip-opt ${adv.faixas.includes(k) ? "on" : ""}`} onClick={() => toggleArr("faixas", k)}>{l}</button>)}</div>
              </div>
              <div className="adv-row">
                <div className="adv-campo"><label>Nascimento de</label><input type="date" value={adv.nascDe} onChange={(e) => setAdv((p) => ({ ...p, nascDe: e.target.value }))} /></div>
                <div className="adv-campo"><label>até</label><input type="date" value={adv.nascAte} onChange={(e) => setAdv((p) => ({ ...p, nascAte: e.target.value }))} /></div>
              </div>
            </div>

            <div className="rep-tools">
              <button className="btn btn-gold" onClick={() => setPainelAberto(false)}>Aplicar filtros</button>
              <button className="btn btn-ghost" onClick={limparFiltros}>Limpar filtros</button>
            </div>
          </div>
        )}
      </div>

      <div className="card">
        <div className="card-h">Registros a exportar <span className="muted">({selecionados.length} selecionado(s))</span></div>
        <div className="rep-tools">
          <button className="btn btn-ghost" onClick={todos}>Selecionar todos{nq ? " da busca" : ""} ({listaF.length})</button>
          <button className="btn btn-ghost" onClick={nenhum} disabled={!selecionados.length}>Limpar seleção</button>
        </div>
        {selecionados.length > 0 && (
          <div className="filtro-chips sel-chips">
            {selecionados.map((a) => (
              <span className="fchip" key={a.id}>{a.nome}<button title="remover da seleção" onClick={() => toggleAnimal(a.id)}>✕</button></span>
            ))}
          </div>
        )}
        <div className="sel-grid">
          {listaF.map((a) => (
            <label className="sel-item" key={a.id}><input type="checkbox" checked={sel.has(a.id)} onChange={() => toggleAnimal(a.id)} /> <span>{a.nome} <em className="muted">· {ehPacote(a) ? `pacote · ${doadorasDe(a).length} doadora(s): ${doadorasDe(a).map((x) => x.doadora || x.nome).join(", ")}` : a.tipo}</em></span></label>
          ))}
          {listaF.length === 0 && <p className="muted small">Nenhum registro encontrado{nq ? " para esta busca." : "."}</p>}
        </div>
        {selecionados.length === 0 && <p className="muted small">Nenhum registro selecionado. Pesquise e marque os animais — a seleção vai se acumulando mesmo que você troque a busca — ou use “Selecionar todos”.</p>}
      </div>

      <div className="card">
        <div className="card-h">Informações para exportar <span className="muted">({nCampos} marcada(s))</span></div>
        <div className="sel-grid">
          {INFO_OPTS.map(([k, label]) => (
            <label className="sel-item" key={k}><input type="checkbox" checked={!!campos[k]} onChange={() => toggleCampo(k)} /> <span>{label}</span></label>
          ))}
        </div>
      </div>

      <div className="card">
        <div className="card-h">Resumo</div>
        <p className="muted" style={{ marginTop: -4 }}>
          Serão exportados <b>{selecionados.length} animal(is)</b> com <b>{nCampos} grupo(s) de informação</b>
          {": "}{INFO_OPTS.filter(([k]) => campos[k]).map(([, l]) => l).join(", ") || "nenhum campo marcado"}.
        </p>
        <div className="rep-tools">
          <button className="btn btn-gold" onClick={() => { setExp(EXP_PADRAO); setShowExport(true); }} disabled={!selecionados.length || !nCampos}>⤓ Exportar Relatório</button>
        </div>
        {(!selecionados.length || !nCampos) && <p className="muted small">Selecione ao menos um registro e uma informação para exportar.</p>}
      </div>

      {showExport && (
        <div className="modal-bg" onClick={(e) => { if (e.target === e.currentTarget) setShowExport(false); }}>
          <div className="modal" style={{ width: "min(560px,100%)" }}>
            <div className="modal-head"><h2>Exportar relatório</h2><button className="btn btn-mini" onClick={() => setShowExport(false)}>✕</button></div>
            <div className="modal-body">
              <p className="muted small" style={{ marginTop: 0 }}><b>{selecionados.length}</b> registro(s) selecionado(s) · <b>{nCampos}</b> grupo(s) de informação. Os filtros definem <b>quais</b> entram; as opções abaixo definem <b>como</b> aparecem.</p>

              <div className="exp-campo"><label>Formato</label>
                <div className="seg-group">{[["pdf", "PDF"], ["excel", "Excel"]].map(([k, l]) => <button key={k} className={`seg ${exp.formato === k ? "on" : ""}`} onClick={() => setExp((p) => ({ ...p, formato: k }))}>{l}</button>)}</div>
              </div>

              {exp.formato === "excel" && (
                <div className="exp-campo"><label>Abas do Excel</label>
                  <div className="seg-group">{[["Uma aba", false], ["Com abas de detalhe", true]].map(([l, v]) => <button key={l} className={`seg ${!!exp.abasDetalhe === v ? "on" : ""}`} onClick={() => setExp((p) => ({ ...p, abasDetalhe: v }))}>{l}</button>)}</div>
                  <p className="muted small" style={{ margin: "6px 0 0" }}>{exp.abasDetalhe ? "Adiciona abas separadas (resumo, sociedade, parcelas, vendas) além da principal." : "Tudo numa aba só, com os totais no final — mais direto de ler."}</p>
                </div>
              )}

              <div className="exp-campo"><label>Prenhezes/aspirações do mesmo pacote</label>
                <div className="seg-group">{[["Agrupado por pacote", true], ["Individualizado", false]].map(([l, v]) => <button key={l} className={`seg ${exp.consolidar === v ? "on" : ""}`} onClick={() => setExp((p) => ({ ...p, consolidar: v }))}>{l}</button>)}</div>
                <p className="muted small" style={{ margin: "6px 0 0" }}>{exp.consolidar ? "Cada pacote de aquisição aparece como um bloco único (doadora, quantidade, acasalamentos, leilão, valores) — relatório compacto." : "Cada prenhez/aspiração aparece separadamente — relatório detalhado."}</p>
              </div>

              <div className="exp-campo"><label>Agrupar por</label>
                <select className="rep-sel" value={exp.agrupar} onChange={(e) => setExp((p) => ({ ...p, agrupar: e.target.value }))}>
                  {AGRUPAR_OPC.map(([k, l]) => <option key={k} value={k}>{l}</option>)}
                </select>
              </div>

              <div className="exp-campo"><label>Ordenar por</label>
                <select className="rep-sel" value={exp.ordenar} onChange={(e) => setExp((p) => ({ ...p, ordenar: e.target.value }))}>
                  {ORDENAR_OPC.map(([k, l]) => <option key={k} value={k}>{l}</option>)}
                </select>
              </div>

              <div className="exp-campo"><label>Separar grupos com títulos coloridos</label>
                <div className="seg-group">{[["sim", true], ["não", false]].map(([l, v]) => <button key={l} className={`seg ${exp.titulos === v ? "on" : ""}`} onClick={() => setExp((p) => ({ ...p, titulos: v }))}>{l === "sim" ? "Sim" : "Não"}</button>)}</div>
                {exp.agrupar === "nenhum" && <p className="muted small" style={{ margin: "6px 0 0" }}>Sem agrupamento selecionado — os títulos coloridos não se aplicam.</p>}
              </div>
            </div>
            <div className="modal-foot">
              <button className="btn btn-ghost" onClick={() => setShowExport(false)}>Cancelar</button>
              <button className="btn btn-gold" onClick={() => { const o = exp; setShowExport(false); if (o.formato === "excel") exportarExcel(o); else exportarPDF(o); }}>Gerar relatório</button>
            </div>
          </div>
        </div>
      )}

      <BackupSecao db={db} onRestaurar={onRestaurar} isAdmin={isAdmin} usuario={usuario} ativos={ativos} />

      {pdfDoc && (
        <div className="pdf-viewer" role="dialog" aria-label="Relatório em PDF">
          <div className="pdf-bar">
            <button className="pdf-btn pdf-x" onClick={() => setPdfDoc(null)} aria-label="Fechar" disabled={gerandoPdf}>✕</button>
            <div className="pdf-bar-tit">{gerandoPdf ? "Gerando PDF…" : "Relatório — pré-visualização"}</div>
            <div className="pdf-bar-acts">
              <button className="pdf-btn" onClick={baixarPdf} disabled={gerandoPdf}>⤓ Baixar</button>
              <button className="pdf-btn" onClick={compartilharPdf} disabled={gerandoPdf}>⇪ Compartilhar</button>
            </div>
          </div>
          <p className="pdf-hint">{gerandoPdf ? "Gerando o arquivo PDF, aguarde um instante…" : <>Toque em <b>Compartilhar</b> para enviar o PDF por <b>WhatsApp</b>, <b>Mail</b> ou <b>AirDrop</b>, ou em <b>Baixar</b> para salvar o arquivo (no iPhone: <b>Salvar em Arquivos</b>).</>}</p>
          <iframe className="pdf-frame" ref={pdfFrame} srcDoc={pdfDoc} title="Relatório em PDF" />
        </div>
      )}
    </section>
  );
}

/* --------------------------- Backup / Restauração ---------------------- */
function BackupSecao({ db, onRestaurar, isAdmin, usuario, ativos }) {
  const [msg, setMsg] = useState("");
  const [pendente, setPendente] = useState(null);   // conteúdo aguardando confirmação de restauro
  const inputRef = useRef(null);
  // --- backups automáticos na nuvem (tabela app_backups, criada pelo script do Supabase) ---
  const [autoList, setAutoList] = useState(null);    // null = carregando; [] = sem cópias
  const [autoErro, setAutoErro] = useState(false);   // true = tabela ainda não existe (script não rodado)
  const carregarAuto = async () => {
    try {
      const { data, error } = await supabase.from("app_backups").select("id, origem, criado_em").order("criado_em", { ascending: false }).limit(30);
      if (error) { setAutoErro(true); setAutoList([]); return; }
      setAutoErro(false); setAutoList(data || []);
    } catch (e) { setAutoErro(true); setAutoList([]); }
  };
  useEffect(() => { carregarAuto(); }, []);
  const restaurarNuvem = async (id) => {
    setMsg("");
    try {
      const { data, error } = await supabase.from("app_backups").select("value, criado_em").eq("id", id).maybeSingle();
      if (error || !data || !data.value) { setMsg("Não consegui carregar essa cópia."); return; }
      setPendente({ dados: JSON.parse(data.value), nome: "Backup automático da nuvem", quando: data.criado_em });
    } catch (e) { setMsg("Não consegui carregar essa cópia."); }
  };

  const contar = (b) => ({
    animais: (b.ativos || []).filter((a) => a && a.tipo === "animal").length,
    prenhezes: (b.ativos || []).filter((a) => a && a.tipo === "prenhez").length,
    aspiracoes: (b.ativos || []).filter((a) => a && a.tipo === "aspiracao").length,
    socios: (b.socios || []).length, leiloes: (b.leiloes || []).length,
  });

  const baixar = () => {
    const backup = { _tipo: "sm-sistema-backup", _versao: 1, _data: new Date().toISOString(), _por: usuario || "", dados: db };
    const blob = new Blob([JSON.stringify(backup, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    const hoje = new Date().toISOString().slice(0, 10);
    link.href = url; link.download = `backup-sm-sistema-${hoje}.json`;
    document.body.appendChild(link); link.click(); document.body.removeChild(link);
    URL.revokeObjectURL(url);
    setMsg("Backup baixado. Guarde esse arquivo em local seguro (nuvem, e-mail, pen drive).");
  };

  const escolherArquivo = async (file) => {
    setMsg("");
    try {
      const txt = await file.text();
      const obj = JSON.parse(txt);
      const dados = obj && obj._tipo === "sm-sistema-backup" ? obj.dados : obj;
      if (!dados || (!Array.isArray(dados.ativos) && !Array.isArray(dados.socios))) {
        setMsg("Esse arquivo não parece um backup válido do SM sistema."); return;
      }
      setPendente({ dados, nome: file.name, quando: obj._data });
    } catch (e) { setMsg("Não consegui ler o arquivo. Envie um backup .json gerado pelo próprio sistema."); }
    if (inputRef.current) inputRef.current.value = "";
  };

  const confirmarRestauro = () => {
    onRestaurar(pendente.dados);
    setPendente(null);
    setMsg("Backup restaurado. Os dados anteriores foram substituídos pelos do arquivo.");
  };

  const atual = contar(db);

  return (
    <div className="card">
      <div className="card-h">💾 Backup / Cópia de segurança</div>
      <p className="muted small" style={{ marginTop: -4 }}>
        Baixe uma cópia completa da sua base ({atual.animais} animais, {atual.prenhezes} prenhezes, {atual.aspiracoes} aspirações, {atual.socios} sócios, {atual.leiloes} leilões). O arquivo contém <b>tudo</b> da sua conta e serve para guardar em segurança ou restaurar depois.
      </p>
      <div className="rep-tools">
        <button className="btn btn-gold" onClick={baixar}>⤓ Baixar backup completo</button>
        {isAdmin && (
          <>
            <button className="btn btn-ghost" onClick={() => inputRef.current && inputRef.current.click()}>⤒ Restaurar de um backup</button>
            <input ref={inputRef} type="file" accept=".json,application/json" style={{ display: "none" }} onChange={(e) => e.target.files[0] && escolherArquivo(e.target.files[0])} />
          </>
        )}
      </div>
      {msg && <p className="muted small" style={{ marginTop: 10 }}>{msg}</p>}
      <p className="muted small" style={{ marginTop: 8 }}>Dica: baixe um backup de tempos em tempos (ex.: uma vez por mês). O arquivo é só seu e não é enviado a lugar nenhum.</p>

      {pendente && (
        <div className="modal-bg" onClick={() => setPendente(null)}>
          <div className="modal confirm" onClick={(e) => e.stopPropagation()}>
            <div className="confirm-h">Restaurar este backup?</div>
            <p className="confirm-msg">
              Arquivo: <b>{pendente.nome}</b>{pendente.quando ? ` (de ${new Date(pendente.quando).toLocaleDateString("pt-BR")})` : ""}.<br />
              Ele contém {contar(pendente.dados).animais} animais, {contar(pendente.dados).socios} sócios, {contar(pendente.dados).leiloes} leilões.<br /><br />
              <b>Atenção:</b> restaurar vai <b>substituir</b> os dados atuais da sua conta pelos do arquivo. Faça um backup do estado atual antes, se tiver dúvida.
            </p>
            <div className="confirm-acts">
              <button className="btn btn-ghost" onClick={() => setPendente(null)}>Cancelar</button>
              <button className="btn btn-gold" onClick={baixar}>Baixar backup atual antes</button>
              <button className="btn btn-danger" onClick={confirmarRestauro}>Restaurar mesmo assim</button>
            </div>
          </div>
        </div>
      )}

      <div className="card-h" style={{ marginTop: 20 }}>☁️ Backups automáticos (nuvem)</div>
      {autoList === null ? (
        <p className="muted small" style={{ marginTop: -4 }}>Carregando…</p>
      ) : autoErro ? (
        <p className="muted small" style={{ marginTop: -4 }}>Os backups automáticos ainda não foram ativados no servidor. Depois de rodar o script no Supabase, as cópias diárias aparecem aqui sozinhas.</p>
      ) : autoList.length === 0 ? (
        <p className="muted small" style={{ marginTop: -4 }}>Nenhuma cópia automática ainda. A primeira aparece na próxima execução diária (ou assim que o script for rodado).</p>
      ) : (
        <>
          <p className="muted small" style={{ marginTop: -4 }}>Último backup automático: <b>{new Date(autoList[0].criado_em).toLocaleString("pt-BR")}</b>. São guardadas as últimas {autoList.length} cópias (uma por dia).</p>
          <div className="tbl-wrap"><table className="tbl">
            <thead><tr><th>Data e hora</th><th>Origem</th><th></th></tr></thead>
            <tbody>{autoList.map((b) => (
              <tr key={b.id}>
                <td>{new Date(b.criado_em).toLocaleString("pt-BR")}</td>
                <td>{b.origem === "manual" ? "Manual" : "Automático"}</td>
                <td style={{ whiteSpace: "nowrap" }}>{isAdmin && <button className="btn btn-mini" onClick={() => restaurarNuvem(b.id)}>Restaurar esta cópia</button>}</td>
              </tr>
            ))}</tbody>
          </table></div>
          <p className="muted small" style={{ marginTop: 8 }}>Restaurar substitui os dados atuais da sua conta pelos da cópia escolhida — o sistema pede confirmação antes.</p>
        </>
      )}
    </div>
  );
}



/* ====================== CRIATÓRIOS PARCEIROS ========================== */
function CriatoriosView({ criatorios, ativos, embrioes, socioNames, onSalvar, onExcluir, onRegistrarContato, onAbrir }) {
  const [form, setForm] = useState(null);     // criatório em edição/criação
  const [contato, setContato] = useState(null); // criatório recebendo contato
  const [cForm, setCForm] = useState({ data: today(), responsavel: "", meio: "WhatsApp", assunto: "", recebido: "", proximo: "" });

  const reais = (ativos || []).filter((a) => a && a.origem !== "genealogia" && !a.arquivada);
  // registros vinculados a um criatório (por campo criatorio OU onde está)
  const doCriatorio = (nome) => reais.filter((a) => lc(a.criatorio) === lc(nome) || lc(a.ondeEsta) === lc(nome));

  const salvarCont = () => {
    if (!cForm.assunto && !cForm.recebido) { setContato(null); return; }
    onRegistrarContato(contato.id, { id: uid(), ...cForm });
    setContato(null); setCForm({ data: today(), responsavel: "", meio: "WhatsApp", assunto: "", recebido: "", proximo: "" });
  };

  return (
    <section className="wrap">
      <div className="card">
        <div className="card-h">Criatórios Parceiros <span className="muted">({(criatorios || []).length})</span></div>
        <p className="muted small" style={{ marginTop: -4 }}>Onde seus animais, prenhezes e aspirações estão sob responsabilidade de parceiros. Vincule preenchendo o <b>Criatório responsável</b> nas fichas.</p>
        <button className="btn btn-gold" style={{ marginTop: 8 }} onClick={() => setForm({ id: uid(), nome: "", contato: "", tel: "", obs: "", contatos: [] })}>+ Novo criatório</button>
      </div>

      <div className="cards-grid wide">
        {(criatorios || []).map((c) => {
          const regs = doCriatorio(c.nome);
          const animais = regs.filter((a) => a.tipo === "animal");
          const prenh = regs.filter((a) => a.tipo === "prenhez");
          const asp = regs.filter((a) => a.tipo === "aspiracao");
          const partosProx = prenh.filter((a) => { const n = alertaParto(a); return n && n !== null; });
          const ultimo = (c.contatos || []).slice().sort((x, y) => (y.data || "").localeCompare(x.data || ""))[0];
          return (
            <div className="card" key={c.id}>
              <div className="card-h">{c.nome}</div>
              <div className="socio-lines">
                <div><span>Contato</span><b>{c.contato || "—"}</b></div>
                <div><span>Telefone/WhatsApp</span><b>{c.tel || "—"}</b></div>
                <div><span>Animais</span><b>{animais.length}</b></div>
                <div><span>Prenhezes</span><b>{prenh.length}</b></div>
                <div><span>Aspirações</span><b>{asp.length}</b></div>
                {(() => { const es = (embrioes || []).filter((u) => u && !u.arquivado && (lc(u.criatorioOrigem) === lc(c.nome) || lc(u.propriedade) === lc(c.nome))); return es.length ? <div><span>Embriões (origem ou armazenados)</span><b>{es.filter((u) => saldoLote(u) > 0).length} em estoque</b></div> : null; })()}
                <div><span>Partos próximos/atrasados</span><b className={partosProx.length ? "neg" : ""}>{partosProx.length}</b></div>
                <div><span>Último contato</span><b>{ultimo ? dataBR(ultimo.data) : "—"}</b></div>
              </div>
              <div className="socio-parts">{regs.slice(0, 12).map((a) => <span className="tag" key={a.id} onClick={() => onAbrir(a)}>{a.nome}</span>)}
                {regs.length === 0 && <span className="muted small">Nenhum registro vinculado ainda.</span>}</div>
              {(c.contatos || []).length > 0 && (
                <div className="muted small" style={{ marginTop: 8 }}>{c.contatos.length} contato(s) registrado(s). Último: {ultimo.assunto || ultimo.recebido || "—"}</div>
              )}
              <div className="card-acts">
                <button className="btn btn-mini gold" onClick={() => setContato(c)}>Registrar contato</button>
                <button className="btn btn-mini" onClick={() => setForm(c)}>Editar</button>
                <button className="btn-del" onClick={() => onExcluir(c)}><Ico n="lixeira" size={14} />Excluir</button>
              </div>
            </div>
          );
        })}
        {(criatorios || []).length === 0 && <div className="empty">Nenhum criatório cadastrado. Clique em "+ Novo criatório".</div>}
      </div>

      {form && (
        <div className="modal-bg" onClick={() => setForm(null)}>
          <div className="modal confirm" onClick={(e) => e.stopPropagation()}>
            <div className="confirm-h">{form.nome ? "Editar criatório" : "Novo criatório"}</div>
            <label className="field"><span>Nome do criatório</span><input value={form.nome} onChange={(e) => setForm({ ...form, nome: e.target.value })} placeholder="ex.: Nelore Lince" autoFocus /></label>
            <label className="field"><span>Pessoa de contato</span><input value={form.contato} onChange={(e) => setForm({ ...form, contato: e.target.value })} /></label>
            <label className="field"><span>Telefone / WhatsApp</span><input value={form.tel} onChange={(e) => setForm({ ...form, tel: e.target.value })} /></label>
            <label className="field"><span>Observações</span><textarea rows={2} value={form.obs} onChange={(e) => setForm({ ...form, obs: e.target.value })} /></label>
            <div className="confirm-acts">
              <button className="btn btn-ghost" onClick={() => setForm(null)}>Cancelar</button>
              <button className="btn btn-gold" disabled={!form.nome.trim()} onClick={() => { onSalvar(form); setForm(null); }}>Salvar</button>
            </div>
          </div>
        </div>
      )}

      {contato && (
        <div className="modal-bg" onClick={() => setContato(null)}>
          <div className="modal confirm" onClick={(e) => e.stopPropagation()}>
            <div className="confirm-h">Registrar contato — {contato.nome}</div>
            <div className="grid">
              <label className="field"><span>Data</span><input type="date" value={cForm.data} onChange={(e) => setCForm({ ...cForm, data: e.target.value })} /></label>
              <label className="field"><span>Responsável</span><input value={cForm.responsavel} onChange={(e) => setCForm({ ...cForm, responsavel: e.target.value })} /></label>
              <label className="field"><span>Meio</span>
                <select value={cForm.meio} onChange={(e) => setCForm({ ...cForm, meio: e.target.value })}><option>WhatsApp</option><option>Telefone</option><option>E-mail</option><option>Presencial</option><option>Outro</option></select></label>
              <label className="field"><span>Próximo acompanhamento</span><input type="date" value={cForm.proximo} onChange={(e) => setCForm({ ...cForm, proximo: e.target.value })} /></label>
              <label className="field wide"><span>Assunto</span><input value={cForm.assunto} onChange={(e) => setCForm({ ...cForm, assunto: e.target.value })} /></label>
              <label className="field wide"><span>Informações recebidas</span><textarea rows={2} value={cForm.recebido} onChange={(e) => setCForm({ ...cForm, recebido: e.target.value })} /></label>
            </div>
            {(contato.contatos || []).length > 0 && (
              <div className="tbl-wrap" style={{ marginTop: 6, maxHeight: 160, overflow: "auto" }}><table className="tbl">
                <thead><tr><th>Data</th><th>Meio</th><th>Assunto</th></tr></thead>
                <tbody>{contato.contatos.slice().sort((x, y) => (y.data || "").localeCompare(x.data || "")).map((h) => (
                  <tr key={h.id}><td>{dataBR(h.data)}</td><td>{h.meio}</td><td className="small">{h.assunto || h.recebido || "—"}</td></tr>
                ))}</tbody>
              </table></div>
            )}
            <div className="confirm-acts">
              <button className="btn btn-ghost" onClick={() => setContato(null)}>Fechar</button>
              <button className="btn btn-gold" onClick={salvarCont}>Salvar contato</button>
            </div>
          </div>
        </div>
      )}
    </section>
  );
}

/* ================================= APP ================================= */
/* --------------------------- Lixeira de animais ------------------------ */
function LixeiraView({ lixeira, onRestaurar, onExcluirDefinitivo }) {
  const RETENCAO = 30; // dias de referência para recuperação
  const diasRestantes = (iso) => {
    if (!iso) return null;
    const dias = Math.floor((Date.now() - new Date(iso).getTime()) / 86400000);
    return Math.max(0, RETENCAO - dias);
  };
  const itens = (lixeira || []).slice().sort((a, b) => String(b.__deletedAt || "").localeCompare(String(a.__deletedAt || "")));
  return (
    <section className="wrap">
      <div className="card">
        <div className="card-h">Lixeira de animais <span className="muted">({itens.length})</span></div>
        <p className="muted small" style={{ marginTop: -4 }}>
          Animais excluídos ficam aqui e podem ser restaurados com todas as informações (genealogia, sociedade, participação, compras, vendas, parcelas e históricos). A exclusão permanente é feita só manualmente, por você. Nada é apagado automaticamente.
        </p>
        {itens.length === 0 ? (
          <p className="muted small">A lixeira está vazia.</p>
        ) : (
          <div className="tbl-wrap"><table className="tbl">
            <thead><tr><th>Nome</th><th>RG</th><th>Excluído em</th><th>Por</th><th>Prazo p/ recuperar</th><th></th></tr></thead>
            <tbody>{itens.map((a) => {
              const dr = diasRestantes(a.__deletedAt);
              return (
                <tr key={a.id}>
                  <td>{a.nome || "(sem nome)"}</td>
                  <td>{a.registro || "—"}</td>
                  <td>{a.__deletedAt ? dataBR(String(a.__deletedAt).slice(0, 10)) : "—"}</td>
                  <td>{a.__deletedBy || "—"}</td>
                  <td>{dr == null ? "—" : `${dr} dia(s)`}</td>
                  <td style={{ whiteSpace: "nowrap" }}>
                    <button className="btn btn-gold btn-mini" onClick={() => onRestaurar(a.id)}>Restaurar</button>{" "}
                    <button className="btn-del" onClick={() => onExcluirDefinitivo(a.id)}>Excluir definitivamente</button>
                  </td>
                </tr>
              );
            })}</tbody>
          </table></div>
        )}
      </div>
    </section>
  );
}

/* ===================== IMPORTAÇÃO POR EXCEL ===================== *
 * Aditivo e isolado: lê a planilha e monta PRÉ-CADASTROS no formato do
 * sistema. Nada entra em "ativos" sem aprovação individual.
 * Regras de sociedade combinadas: sem % => divide igual (SM no rateio);
 * SM não citada ou % parcial => fica "a conferir" (vermelho).            */
const impNorm = (s) => (s == null ? "" : s.toString().trim());
const impLow = (s) => impNorm(s).toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");
const impNum = (v) => { if (v == null || v === "") return 0; if (typeof v === "number") return v; const n = parseFloat(v.toString().replace(/[^\d.,-]/g, "").replace(/\.(?=\d{3}(\D|$))/g, "").replace(",", ".")); return isNaN(n) ? 0 : n; };
function impData(v) {
  if (v == null || v === "") return "";
  if (v instanceof Date) return `${v.getUTCFullYear()}-${String(v.getUTCMonth() + 1).padStart(2, "0")}-${String(v.getUTCDate()).padStart(2, "0")}`;
  const s = v.toString().trim();
  let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
  if (m) { const y = m[3].length === 2 ? "20" + m[3] : m[3]; return `${y}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`; }
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const n = Number(s);
  if (!isNaN(n) && n > 20000 && n < 80000) { const dt = new Date(Date.UTC(1899, 11, 30) + n * 86400000); return dt.toISOString().slice(0, 10); }
  return "";
}
const IMP_SM = ["agro sm nelore", "agro sm", "sm agropecuaria", "sm"];
const impIsSM = (nome) => { const n = impLow(nome); return n === "sm" || n.startsWith("agro sm") || IMP_SM.includes(n) || IMP_SM.map((x) => x.replace(/\s/g, "")).includes(n.replace(/\s/g, "")); };
function impParsePct(tok) {
  tok = impNorm(tok); if (!tok) return null;
  let m = tok.match(/\(([\d.,]+)\s*%?\)/);
  if (m) return { nome: tok.slice(0, m.index).replace(/[-/\s]+$/, "").trim(), pct: parseFloat(m[1].replace(",", ".")) };
  m = tok.match(/^([\d.,]+)\s*%\s*(.+)$/);
  if (m) return { nome: m[2].replace(/^[-/\s]+/, "").trim(), pct: parseFloat(m[1].replace(",", ".")) };
  m = tok.match(/(.+?)\s+([\d.,]+)\s*%$/);
  if (m) return { nome: m[1].replace(/[-/\s]+$/, "").trim(), pct: parseFloat(m[2].replace(",", ".")) };
  return { nome: tok.replace(/^[-/\s]+|[-/\s]+$/g, "").trim(), pct: null };
}
function impParseSoc(texto) {
  const raw = impNorm(texto);
  if (!raw) return { sm: null, outros: [], status: "conferir", motivo: "sociedade vazia" };
  const parsed = raw.split(/\s*\/\s*|\s+-\s+/).filter((x) => x.trim()).map(impParsePct).filter((p) => p && p.nome);
  if (!parsed.length) return { sm: null, outros: [], status: "conferir", motivo: "sociedade não reconhecida" };
  const smi = parsed.findIndex((p) => impIsSM(p.nome));
  const allG = parsed.every((p) => p.pct != null);
  const allN = parsed.every((p) => p.pct == null);
  const outros = (idx) => parsed.filter((_, i) => i !== idx).map((p) => ({ nome: p.nome, pct: p.pct }));
  if (smi < 0) return { sm: null, outros: parsed.map((p) => ({ nome: p.nome, pct: p.pct })), status: "conferir", motivo: "SM não citada — preencher % da SM" };
  if (allG) { const tot = parsed.reduce((s, p) => s + p.pct, 0); const ok = Math.abs(tot - 100) <= 0.5; return { sm: Math.round(parsed[smi].pct * 100) / 100, outros: outros(smi), status: ok ? "ok" : "conferir", motivo: ok ? "" : `soma ${tot}%` }; }
  if (allN) { const eq = Math.round((100 / parsed.length) * 100) / 100; return { sm: eq, outros: parsed.filter((_, i) => i !== smi).map((p) => ({ nome: p.nome, pct: eq })), status: "ok", motivo: "divisão igual" }; }
  if (parsed[smi].pct != null) { const given = parsed.reduce((s, p) => s + (p.pct || 0), 0); const nun = parsed.filter((p) => p.pct == null).length; const rem = nun ? Math.round(((100 - given) / nun) * 100) / 100 : 0; return { sm: Math.round(parsed[smi].pct * 100) / 100, outros: parsed.filter((_, i) => i !== smi).map((p) => ({ nome: p.nome, pct: p.pct == null ? rem : p.pct })), status: "conferir", motivo: "% parcial — confira a divisão" }; }
  return { sm: null, outros: outros(smi), status: "conferir", motivo: "% da SM não informado" };
}
const IMP_TIPOS = { aspiracao: "aspiracao", prenhez: "prenhez", prenhezes: "prenhez" };
function impField(h) {
  h = impLow(h); if (!h) return null;
  if (h === "data") return "dataCompra";
  if (h.includes("socied")) return "__soc";
  if (h.includes("leil")) return "leilao";
  if (h === "lote") return "__lote";
  if (h.includes("r$") && h.includes("parc")) return "__rparc";
  if (h === "parc" || h === "parc." || (h.startsWith("parc") && !h.includes("parto"))) return "parcelas";
  if (h.includes("valor total")) return "__vtotal";
  if (h.includes("inicio")) return "primeiroVenc";
  if (h === "tipo") return "__tipo";
  if (h.includes("quant")) return "qtd";
  if (h === "rg" || h === "registro" || h.includes("registro da") || (h.includes("registro") && h.includes("doadora"))) return "regDoadora";
  if (h.includes("doadora")) return "doadora";
  if (h.includes("touro")) return "pai";
  if (h.startsWith("obs")) return "obs";
  return null;
}
/* separa RG + nome quando vêm juntos na mesma célula.
 * "FGN 417 - RUSSIA FIV DA GUANABARA" ou "CABN 9513 DELUXE FIV CBA"
 *   -> rg "CABN 9513", nome "DELUXE FIV CBA". Só separa quando confiável;
 *   senão devolve o texto inteiro como nome (não inventa RG). */
function impSepararRG(texto) {
  const orig = impNorm(texto).replace(/\s+/g, " ").trim();
  if (!orig) return { rg: "", nome: "", orig: "" };
  let m = orig.match(/^([A-Za-zÀ-ÿ]{2,6}\s+[A-Za-z]?\d{1,6}[A-Za-z]?)\s*[-–—]\s*(.+)$/);
  if (m) return { rg: m[1].toUpperCase().replace(/\s+/g, " ").trim(), nome: m[2].replace(/\s+/g, " ").trim(), orig };
  m = orig.match(/^([A-Za-zÀ-ÿ]{2,6}\s+[A-Za-z]?\d{3,6}[A-Za-z]?)\s+([A-Za-zÀ-ÿ].*)$/);
  if (m) return { rg: m[1].toUpperCase().replace(/\s+/g, " ").trim(), nome: m[2].replace(/\s+/g, " ").trim(), orig };
  return { rg: "", nome: orig, orig };
}
/* nomes de animais/genealogia sempre em MAIÚSCULAS na importação
 * (preserva acentos; só espaços duplicados são removidos). */
const impUpper = (s) => impNorm(s).replace(/\s+/g, " ").trim().toUpperCase();

/* ===== BASE GENEALÓGICA (reutiliza os "ativos"; sem tabela nova) ===== */
const gnorm = (s) => (s == null ? "" : s.toString()).trim().toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");
const GEN_CAMPOS = ["pai", "mae", "avoPaterno", "avoPaterna", "avoMaterno", "avoMaterna"];
const genScore = (a) => GEN_CAMPOS.reduce((n, k) => n + (a && a[k] && a[k].toString().trim() ? 1 : 0), 0);

/* ===== CLONES (TN, TN1, TN2…) =====
   O clone é um animal próprio (nome, RGD, dono, sociedade, local, histórico), ligado ao original por cloneDeId.
   A genealogia genética NÃO é copiada: é lida do original na hora, então qualquer correção nele vale para os clones. */
const GEN_TODOS = [...GEN_CAMPOS, "bis_pp_p", "bis_pp_m", "bis_pm_p", "bis_pm_m", "bis_mp_p", "bis_mp_m", "bis_mm_p", "bis_mm_m"];
const TN_RE = /(^|\s)TN[\s-]*(\d{0,2})(?=\s|$)/i;
// "LANDAU TN3" → { n: 3, base: "LANDAU" }; "PARLA TN1 HVP" → { base: "PARLA HVP", antes: "PARLA" }
function cloneInfoNome(nome) {
  const s = String(nome || "").replace(/\s+/g, " ").trim(); const m = TN_RE.exec(s);
  if (!m) return null;
  const antes = s.slice(0, m.index).trim(), depois = s.slice(m.index + m[0].length).trim();
  return antes ? { n: m[2] ? +m[2] : 0, base: [antes, depois].filter(Boolean).join(" "), antes } : null;
}
// original confirmado (segue a cadeia clone→original, sem laço)
function originalDoClone(a, ativos) {
  let x = a; const vistos = new Set();
  while (x && x.cloneDeId && !vistos.has(x.id)) { vistos.add(x.id); const o = (ativos || []).find((y) => y && y.id === x.cloneDeId && y.tipo === "animal"); if (!o) break; x = o; }
  return x && x !== a ? x : null;
}
// registro com a genealogia que vale (a do original, se for clone confirmado) — só em memória, não grava
function comGenClone(a, ativos) {
  if (!a || !a.cloneDeId) return a;
  const o = originalDoClone(a, ativos); if (!o) return a;
  const g = {}; GEN_TODOS.forEach((k) => { g[k] = o[k] || ""; });
  return { ...a, ...g, __genDeClone: o.nome, __genDeCloneId: o.id };
}
const clonesDe = (a, ativos) => (a ? (ativos || []).filter((x) => x && x.tipo === "animal" && x.cloneDeId === a.id) : []);
const sexoLetra = (s) => (lc(s || "").startsWith("f") ? "F" : lc(s || "").startsWith("m") ? "M" : "");
// possíveis originais pelo nome (só SUGESTÃO; o vínculo é sempre confirmado pelo usuário)
function sugerirOriginal(nome, sexo, ativos, idProprio) {
  const ci = cloneInfoNome(nome); if (!ci) return [];
  const anim = (ativos || []).filter((x) => x && x.tipo === "animal" && x.nome && x.id !== idProprio && !cloneInfoNome(x.nome));
  const okSexo = (x) => !sexoLetra(sexo) || !sexoLetra(x.sexo) || sexoLetra(sexo) === sexoLetra(x.sexo);
  let c = anim.filter((x) => okSexo(x) && (gnorm(x.nome) === gnorm(ci.base) || gnorm(x.nome) === gnorm(ci.antes)));
  if (!c.length) c = anim.filter((x) => okSexo(x) && gnorm(x.nome).startsWith(gnorm(ci.antes) + " "));
  // um por nome: a ficha própria (não de referência) e com mais genealogia
  const por = {};
  c.sort((x, y) => (x.origem === "genealogia") - (y.origem === "genealogia") || genScore(y) - genScore(x)).forEach((x) => { const k = gnorm(x.nome); if (!por[k]) por[k] = x; });
  return Object.values(por).slice(0, 5);
}
// animal cadastrado com este nome (ficha própria primeiro)
const animalPorNome = (nome, ativos) => { const n = gnorm(nome); if (!n) return null; const l = (ativos || []).filter((x) => x && x.tipo === "animal" && gnorm(x.nome) === n); return l.find((x) => x.origem !== "genealogia") || l[0] || null; };
/* dica ao lado de um campo de animal (pai, mãe, doadora, touro): mostra o vínculo de clone ou sugere confirmar */
function DicaClone({ nome, ativos, onVincular }) {
  const rec = animalPorNome(nome, ativos);
  if (rec && rec.cloneDeId) { const o = originalDoClone(rec, ativos); return o ? <small className="clone-dica">🧬 clone de <b>{o.nome}</b> · genealogia do original</small> : null; }
  if (!cloneInfoNome(nome)) return null;
  const sug = sugerirOriginal(nome, rec && rec.sexo, ativos, rec && rec.id);
  if (!sug.length) return null;
  if (!rec || !onVincular) return <small className="clone-dica">🧬 Possível clone de <b>{sug[0].nome}</b>. Confirme na ficha do animal para usar a genealogia do original.</small>;
  return <small className="clone-dica">🧬 Possível clone de {sug.map((o, i) => <React.Fragment key={o.id}>{i ? " ou " : ""}<b>{o.nome}</b></React.Fragment>)}. Deseja vincular a genealogia?
    {sug.map((o) => <button type="button" key={o.id} className="rp-infolink" onClick={() => onVincular(rec.id, o.id)}>{sug.length > 1 ? `É clone de ${o.nome}` : "Vincular"}</button>)}</small>;
}
/* Animais → "Possíveis clones": todo nome com TN no sistema (fichas próprias, referências de genealogia
   e nomes usados como pai/mãe/doadora), com o original sugerido. Nada é vinculado sem confirmação. */
function PainelClones({ ativos, animalNames, onVincular, onRecusar, onAbrir }) {
  const [aberto, setAberto] = useState(false);
  const [outro, setOutro] = useState({});   // nome do clone → texto do original digitado
  const anim = (ativos || []).filter((x) => x && x.tipo === "animal" && x.nome);
  const nomes = new Map();
  anim.forEach((x) => { if (cloneInfoNome(x.nome)) { const k = gnorm(x.nome); const ant = nomes.get(k); if (!ant || (ant.origem === "genealogia" && x.origem !== "genealogia")) nomes.set(k, x); } });
  (ativos || []).forEach((a) => { if (!a) return; [a.pai, a.mae, a.doadora, a.touro].forEach((n) => { if (n && cloneInfoNome(n) && !nomes.has(gnorm(n))) nomes.set(gnorm(n), { nome: String(n).trim(), semFicha: true }); }); });
  const itens = [...nomes.values()].sort((x, y) => x.nome.localeCompare(y.nome));
  const vinc = itens.filter((x) => x.cloneDeId && originalDoClone(x, ativos));
  const pend = itens.filter((x) => !x.cloneDeId && !(x.cloneRecusado && gnorm(x.cloneRecusado) === gnorm(x.nome)));
  if (!itens.length) return null;
  return (
    <div className="card clone-painel">
      <button type="button" className="clone-painel-h" onClick={() => setAberto((v) => !v)} aria-expanded={aberto}>
        <span>🧬 <b>Clones (TN)</b> · {pend.length ? `${pend.length} possível(is) clone(s) para confirmar` : "nenhum pendente"}{vinc.length ? ` · ${vinc.length} vinculado(s)` : ""}</span><span className="muted small">{aberto ? "fechar" : "revisar"}</span></button>
      {aberto && <div className="clone-painel-b">
        <p className="muted small">O nome com TN é só uma pista: confirme o original de cada clone. A genealogia do clone passa a ser lida do original (nada é copiado); RGD, dono e histórico continuam próprios.</p>
        {pend.map((x) => { const sug = sugerirOriginal(x.nome, x.sexo, ativos, x.id); const t = outro[x.nome] || ""; const achado = t ? animalPorNome(t, anim.filter((y) => !cloneInfoNome(y.nome))) : null; return (
          <div className="clone-item" key={x.nome}>
            <div><b>{x.nome}</b>{x.registro ? <span className="muted small"> · {x.registro}</span> : null}<span className="muted small">{x.semFicha ? " · só citado em fichas" : x.origem === "genealogia" ? " · referência de genealogia" : ""}</span></div>
            <div className="clone-acts">
              {sug.length ? sug.map((o) => <button type="button" key={o.id} className="btn btn-gold btn-mini" onClick={() => onVincular(x, o)}>É clone de {o.nome}</button>) : <span className="muted small">Nenhum original com nome parecido.</span>}
              <span className="clone-outro"><AutoField value={t} onChange={(v) => setOutro((s) => ({ ...s, [x.nome]: v }))} suggestions={animalNames} placeholder="outro original…" />
                {achado && <button type="button" className="btn btn-mini" onClick={() => onVincular(x, achado)}>Vincular a {achado.nome}</button>}</span>
              <button type="button" className="btn btn-ghost btn-mini" onClick={() => onRecusar(x)}>Não é clone</button>
            </div>
          </div>); })}
        {vinc.length > 0 && <div className="clone-vinc"><span className="muted small">Vinculados:</span> {vinc.map((x, i) => { const o = originalDoClone(x, ativos); return <React.Fragment key={x.id}>{i ? " · " : ""}<button type="button" className="rp-infolink" onClick={() => onAbrir(x)}>{x.nome}</button> → <button type="button" className="rp-infolink" onClick={() => onAbrir(o)}>{o.nome}</button></React.Fragment>; })}</div>}
      </div>}
    </div>
  );
}
// genealogia do original, só leitura, dentro do formulário do clone
function GenHerdada({ o, ativos }) {
  const g = comGenClone(o, ativos) || o;
  const L = [["Pai", g.pai], ["Mãe", g.mae], ["Avô paterno", g.avoPaterno], ["Avó paterna", g.avoPaterna], ["Avô materno", g.avoMaterno], ["Avó materna", g.avoMaterna]];
  const nBis = GEN_TODOS.slice(6).filter((k) => g[k]).length;
  return (
    <div className="clone-gen-l">
      {L.map(([r, v]) => <div key={r}><span>{r}</span><b>{v || "—"}</b></div>)}
      <p className="muted small">Vem da ficha de {o.nome}{nBis ? ` (inclui ${nBis} bisavô(ó)s)` : ""}. Para corrigir, edite o original — os clones acompanham. Nada é copiado para este cadastro.</p>
    </div>
  );
}
function buildGenIndex(ativos0) {
  const ativos = (ativos0 || []).map((a) => comGenClone(a, ativos0));   // clones contam com a genealogia do original
  const byName = {}, byRg = {}, cnt = {}, parents = {};
  // registra um candidato de pai/mãe para um nome (soma evidências)
  const add = (nameRaw, side, valRaw) => {
    const n = gnorm(nameRaw); const v = (valRaw == null ? "" : valRaw.toString()).trim();
    if (!n || !v) return;
    if (!parents[n]) parents[n] = { pai: {}, mae: {} };
    const b = parents[n][side]; const k = gnorm(v);
    if (!b[k]) b[k] = { val: v, c: 0 };
    b[k].c++;
  };
  (ativos || []).forEach((a) => {
    if (!a) return;
    if (a.tipo === "animal") {
      const nm = gnorm(a.nome);
      if (nm) { cnt[nm] = (cnt[nm] || 0) + 1; if (!byName[nm] || genScore(a) > genScore(byName[nm])) byName[nm] = a; }
      const rg = gnorm(a.registro); if (rg && !byRg[rg]) byRg[rg] = a;
      // pais próprios do animal (fonte direta)
      add(a.nome, "pai", a.pai); add(a.nome, "mae", a.mae);
    }
    // APRENDIZADO nível 1: os avós informados em qualquer cadastro revelam
    // quem são os pais do reprodutor (pai/doadora) usado ali.
    const maeNome = a.tipo === "animal" ? a.mae : a.doadora;
    if (a.pai) { add(a.pai, "pai", a.avoPaterno); add(a.pai, "mae", a.avoPaterna); }
    if (maeNome) { add(maeNome, "pai", a.avoMaterno); add(maeNome, "mae", a.avoMaterna); }
    // APRENDIZADO nível 2: os bisavós informados revelam os pais dos avós.
    if (a.avoPaterno) { add(a.avoPaterno, "pai", a.bis_pp_p); add(a.avoPaterno, "mae", a.bis_pp_m); }
    if (a.avoPaterna) { add(a.avoPaterna, "pai", a.bis_pm_p); add(a.avoPaterna, "mae", a.bis_pm_m); }
    if (a.avoMaterno) { add(a.avoMaterno, "pai", a.bis_mp_p); add(a.avoMaterno, "mae", a.bis_mp_m); }
    if (a.avoMaterna) { add(a.avoMaterna, "pai", a.bis_mm_p); add(a.avoMaterna, "mae", a.bis_mm_m); }
  });
  return { byName, byRg, cnt, parents };
}
/* resolve os pais de um nome juntando o direto + o aprendido.
 * um único valor => usa; valores divergentes => não sugere aquele lado (evita erro). */
function resolveParents(nome, index) {
  const p = index && index.parents && index.parents[gnorm(nome)];
  if (!p) return { pai: "", mae: "" };
  const pick = (b) => { const vs = Object.values(b || {}); return vs.length === 1 ? vs[0].val : ""; };
  return { pai: pick(p.pai), mae: pick(p.mae) };
}
/* devolve pai/mae do reprodutor identificado (RG tem prioridade; nome exato como apoio;
 * nome ambíguo sem RG => não sugere). Nunca junta por nome só parecido. */
function genealogiaDe(nome, rg, index) {
  if (!index) return null;
  let canon = nome, temRg = false;
  const r = gnorm(rg);
  if (r && index.byRg[r]) { canon = index.byRg[r].nome; temRg = true; }
  const n = gnorm(canon);
  if (!n) return null;
  const pr = resolveParents(canon, index);
  const rec = index.byName[n];
  return { pai: pr.pai, mae: pr.mae, nome: rec ? rec.nome : canon, registro: rec ? rec.registro : "" };
}
/* preenche a ÁRVORE de um lado (avós + bisavós) a partir de um reprodutor conhecido.
 * np = cópia do registro; sug = Set de campos marcados como sugestão.
 * Só preenche campos VAZIOS; pula ambíguo/conflito; não cria laço (não repete o próprio nome). */
function fillArvore(np, side, repNome, repRg, index, sug, comBisavos) {
  if (!repNome || !repNome.toString().trim() || !index) return;
  const g = genealogiaDe(repNome, repRg, index);
  if (!g) return;
  const K = side === "pat"
    ? { avo: "avoPaterno", ava: "avoPaterna", bAvoP: "bis_pp_p", bAvoM: "bis_pp_m", bAvaP: "bis_pm_p", bAvaM: "bis_pm_m" }
    : { avo: "avoMaterno", ava: "avoMaterna", bAvoP: "bis_mp_p", bAvoM: "bis_mp_m", bAvaP: "bis_mm_p", bAvaM: "bis_mm_m" };
  const put = (k, v, ref) => { const val = (v || "").toString().trim(); if (val && gnorm(val) !== gnorm(ref) && gnorm(val) !== gnorm(np.nome) && !(np[k] && np[k].toString().trim())) { np[k] = val; sug.add(k); } };
  const avo = g.pai, ava = g.mae;     // avós do novo animal = pais do reprodutor
  put(K.avo, avo, repNome);
  put(K.ava, ava, repNome);
  if (comBisavos) {
    // bisavós = os AVÓS do próprio reprodutor (direto da ficha dele); se faltar,
    // tenta descobrir pela ficha dos avós (aprendizado). Preenche todo quadradinho possível.
    const rec = (repRg && index.byRg[gnorm(repRg)]) || index.byName[gnorm(g.nome || repNome)] || {};
    const alt = (nome) => (nome ? genealogiaDe(nome, "", index) : null) || { pai: "", mae: "" };
    const a1 = alt(avo), a2 = alt(ava);
    put(K.bAvoP, rec.avoPaterno || a1.pai, avo);   // pai do avô
    put(K.bAvoM, rec.avoPaterna || a1.mae, avo);   // mãe do avô
    put(K.bAvaP, rec.avoMaterno || a2.pai, ava);   // pai da avó
    put(K.bAvaM, rec.avoMaterna || a2.mae, ava);   // mãe da avó
  }
}
/* mapa: campo de avô/avó -> os dois bisavós (pai/mãe daquele avô). */
const AVO_BIS = {
  avoPaterno: ["bis_pp_p", "bis_pp_m"], avoPaterna: ["bis_pm_p", "bis_pm_m"],
  avoMaterno: ["bis_mp_p", "bis_mp_m"], avoMaterna: ["bis_mm_p", "bis_mm_m"],
};
/* ao informar um AVÔ/AVÓ conhecido, preenche os bisavós (os pais dele),
 * mesmo que o pai/mãe daquele lado seja desconhecido. */
function fillBisDeAvo(np, campoAvo, valor, index, sug) {
  if (!valor || !valor.toString().trim() || !AVO_BIS[campoAvo]) return;
  const g = genealogiaDe(valor, "", index);
  if (!g) return;
  const [bp, bm] = AVO_BIS[campoAvo];
  const put = (k, v, ref) => { const val = (v || "").toString().trim(); if (val && gnorm(val) !== gnorm(ref) && gnorm(val) !== gnorm(np.nome) && !(np[k] && np[k].toString().trim())) { np[k] = val; sug.add(k); } };
  put(bp, g.pai, valor);
  put(bm, g.mae, valor);
}

function impMontaPreficha(vals) {
  const tipoRaw = impLow(vals.__tipo);
  if (tipoRaw === "combo") return { skip: "COMBO", nome: impNorm(vals.doadora) };
  const tipo = IMP_TIPOS[tipoRaw];
  if (!tipo) return { skip: tipoRaw || "tipo em branco", nome: impNorm(vals.doadora) };
  const soc = impParseSoc(vals.__soc);
  const rparc = impNum(vals.__rparc);
  const parcelas = Math.round(impNum(vals.parcelas));
  const smPct = soc.sm;
  const lote = impNorm(vals.__lote);
  // RG + nome da doadora (coluna própria tem prioridade; senão tenta separar do nome)
  const rgCol = impNorm(vals.regDoadora);
  const sep = impSepararRG(vals.doadora);
  const doadoraNome = impUpper(sep.nome || impNorm(vals.doadora));
  const rgDoadora = rgCol ? impUpper(rgCol) : sep.rg;
  const rgConferir = !!(rgCol && sep.rg && impLow(rgCol) !== impLow(sep.rg));
  const d = {
    id: uid(), tipo,
    doadora: doadoraNome, pai: impUpper(vals.pai),
    regDoadora: rgDoadora,
    qtd: impNum(vals.qtd) || 1,
    status: tipo === "prenhez" ? "Aguardando confirmação" : "Realizada",
    leilao: impNorm(vals.leilao),
    dataCompra: impData(vals.dataCompra),
    primeiroVenc: impData(vals.primeiroVenc) || impData(vals.dataCompra),
    porcentagemComprada: smPct != null ? smPct : "",
    // IMPORTANTE: o valor do Excel JÁ É a parte da SM — não multiplicar pela % de novo.
    valorParcela: rparc || "",
    parcelas: parcelas || "",
    comissaoPct: 8, comissaoTipo: "Sobre o valor da parcela", considerarVencidasPagas: true,
    socios: (soc.outros || []).filter((s) => s.nome).map((s) => ({ id: uid(), nome: s.nome, pct: s.pct == null ? "" : s.pct, obs: "" })),
    videos: [], historico: [],
  };
  if (rgDoadora) d.__regAuto = false;
  const notas = [];
  if (lote) notas.push("Lote: " + lote);
  if (impNorm(vals.__soc)) notas.push('Sociedade (planilha): "' + impNorm(vals.__soc) + '"');
  if (smPct == null) notas.push("⚠ Defina a participação da SM (%). O valor da parcela já é a parte da SM.");
  d.obsCompra = notas.join(" · ");
  d.nome = rotuloReprod(d);
  const status = (soc.status === "conferir" || rgConferir) ? "conferir" : "ok";
  const motivo = rgConferir ? ((soc.motivo ? soc.motivo + "; " : "") + "RG da coluna difere do RG no nome") : soc.motivo;
  return { d, status, motivo, societRaw: impNorm(vals.__soc), lote, rgInfo: { orig: sep.orig, rg: rgDoadora, nome: doadoraNome } };
}
function impLerArquivo(arrayBuffer) {
  const out = { registros: [], pulados: [], erro: "" };
  let wb; try { wb = XLSX.read(arrayBuffer, { type: "array" }); } catch (e) { out.erro = "Não consegui abrir o arquivo. Envie um .xlsx válido."; return out; }
  const ws = wb.Sheets[wb.SheetNames[0]];
  if (!ws) { out.erro = "A planilha está vazia."; return out; }
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  let hi = -1;
  for (let i = 0; i < aoa.length; i++) {
    const cells = (aoa[i] || []).map(impLow);
    if (cells.includes("data") && cells.some((c) => c.includes("socied"))) { hi = i; break; }
  }
  if (hi < 0) { out.erro = "Não encontrei o cabeçalho (uma linha com DATA e SOCIED.). Confira a planilha."; return out; }
  const col = {};
  (aoa[hi] || []).forEach((h, idx) => { const f = impField(h); if (f && col[f] == null) col[f] = idx; });
  for (let i = hi + 1; i < aoa.length; i++) {
    const row = aoa[i] || [];
    if (!row.some((c) => c != null && c !== "")) continue;
    const vals = {}; Object.keys(col).forEach((f) => { vals[f] = row[col[f]]; });
    if (impLow(vals.__tipo) === "total" || impLow(vals.doadora) === "total" || impLow(vals.leilao) === "total") continue;
    if (!impNorm(vals.doadora) && !impNorm(vals.__tipo) && !impNorm(vals.leilao)) continue;
    const r = impMontaPreficha(vals);
    if (r.skip) { out.pulados.push(r.skip + (r.nome ? ": " + r.nome : "")); continue; }
    out.registros.push({ id: uid(), origem: "excel", criadoEm: today(), estado: r.status === "conferir" ? "pendente" : "novo", status: r.status, motivo: r.motivo, societRaw: r.societRaw, lote: r.lote, rgInfo: r.rgInfo, dados: r.d });
  }
  const seen = {};
  out.registros.forEach((x) => { const k = impLow(x.dados.doadora) + "|" + impLow(x.dados.leilao) + "|" + impLow(x.lote); x.dup = !!seen[k]; seen[k] = true; });
  return out;
}
/* commit compartilhado: aplica um novo registro sobre o estado do banco
 * (stubs de doadora/touro, listas-mestre, histórico). Usado pelo cadastro
 * manual (salvar) e pela aprovação de pré-cadastro — comportamento idêntico. */
function aplicarNovoRegistro(p, d, profileNome, veioDeOrigem, origemId) {
  let list = [...p.ativos];
  const nameSet = new Set(list.filter((a) => a && a.tipo === "animal" && a.nome).map((a) => lc(a.nome)));
  linkKeysOf(d.tipo).forEach((k) => { const nm = (d[k] ?? "").toString().trim(); if (nm && !nameSet.has(lc(nm)) && lc(nm) !== lc(d.nome)) { list.push(stubAnimal(nm, profileNome)); nameSet.add(lc(nm)); } });
  const regPairs = { prenhez: [["doadora", "regDoadora"]], aspiracao: [["doadora", "regDoadora"]], animal: [["mae", "maeRegistro"]] };
  (regPairs[d.tipo] || []).forEach(([nk, rk]) => {
    const nm = (d[nk] || "").toString().trim(); const rg = (d[rk] || "").toString().trim();
    if (nm && rg) list = list.map((a) => (a && a.tipo === "animal" && lc(a.nome) === lc(nm) && !a.registro ? { ...a, registro: rg } : a));
  });
  const exists = list.some((a) => a.id === d.id);
  if (exists) list = list.map((a) => (a.id === d.id ? d : a));
  else {
    const histIni = [{ id: uid(), data: today(), tipo: "Cadastro criado", desc: "Ficha criada", responsavel: profileNome }];
    if (veioDeOrigem && d.origemLabel) histIni.unshift({ id: uid(), data: today(), tipo: "Origem", desc: d.tipo === "animal" ? `Nascido de ${d.origemLabel}` : `Gerada a partir de ${d.origemLabel}`, responsavel: profileNome });
    list = [{ ...d, historico: [...histIni, ...(d.historico || [])] }, ...list];
  }
  // só o NASCIMENTO (ficha de animal) conta na origem; prenhez gerada de aspiração não é nascimento
  if (veioDeOrigem && origemId && d.tipo === "animal") {
    list = list.map((a) => {
      if (a.id !== origemId) return a;
      const conv = qtdConvertidos(a) + 1;
      const arquivada = conv + qtdPerdas(a) >= qtdTotal(a);
      const h = { id: uid(), data: today(), tipo: "Nascimento", desc: `Nasceu 1 (${d.nome || "animal"}). Restam ${Math.max(0, qtdTotal(a) - conv - qtdPerdas(a))} de ${qtdTotal(a)}.`, responsavel: profileNome };
      const extra = a.tipo === "prenhez" && !a.dataParto && d.nascimento ? { dataParto: d.nascimento } : {};
      return { ...a, ...extra, convertidos: conv, arquivada, animaisIds: [...(a.animaisIds || []), d.id], historico: [...(a.historico || []), h] };
    });
  }
  // prenhez nova gerada a partir de uma aspiração: registra no histórico da aspiração
  if (veioDeOrigem && origemId && d.tipo === "prenhez" && !exists) {
    list = list.map((a) => (a && a.id === origemId ? { ...a, historico: [...(a.historico || []), { id: uid(), data: today(), tipo: "Prenhez gerada", desc: `Prenhez ${d.receptora ? `na receptora ${d.receptora} ` : ""}gerada a partir desta aspiração`, responsavel: profileNome, refId: d.id }] } : a));
  }
  let leiloes = [...(p.leiloes || [])]; if (d.leilao && !leiloes.some((l) => l && lc(l.nome) === lc(d.leilao))) leiloes = [...leiloes, { id: uid(), nome: d.leilao }];
  let locais = [...(p.locais || [])]; if (d.ondeEsta && !locais.some((l) => chaveNome(l) === chaveNome(d.ondeEsta))) locais = [...locais, d.ondeEsta];
  let vendedores = [...(p.vendedores || [])]; if (d.vendedor && !vendedores.some((v) => v && lc(v.nome) === lc(d.vendedor))) vendedores = [...vendedores, { id: uid(), nome: d.vendedor, tipo: "Outro", doc: "", tel: "", email: "", obs: "" }];
  let socios = [...(p.socios || [])]; (d.socios || []).forEach((s) => { if (s && s.nome && !socios.some((x) => x && lc(x.nome) === lc(s.nome))) socios = [...socios, { id: uid(), nome: s.nome, doc: "", tel: "", email: "", endereco: "", obs: "" }]; });
  return { ...p, ativos: list, leiloes, locais, vendedores, socios };
}

export default function App() {
  const [db, setDb] = useState(SEED);
  const [view, setView] = useState("dashboard");
  const [busca, setBusca] = useState("");
  const [aberto, setAberto] = useState(null);
  const [analise, setAnalise] = useState(null);   // gráfico do Painel aberto em análise detalhada
  const [repro, setRepro] = useState(null);       // janela de ação reprodutiva aberta (transferência, diagnóstico, nascimento…)
  const [loteSel, setLoteSel] = useState(null);
  const [bancoDoadora, setBancoDoadora] = useState(null);
  const [avisoMig, setAvisoMig] = useState(null);
  const [novaVersao, setNovaVersao] = useState(false);
  useEffect(() => {
    const atual = (() => { const sc = [...document.querySelectorAll("script[src]")].map((x) => x.getAttribute("src")).find((x) => /\/assets\/index-[^/]+\.js$/.test(x || "")); return sc || ""; })();
    if (!atual) return undefined;   // ambiente de desenvolvimento: nada a comparar
    let vivo = true;
    const confere = async () => {
      try {
        const html = await (await fetch("/?v=" + Date.now(), { cache: "no-store" })).text();
        const m = html.match(/\/assets\/index-[^"']+\.js/);
        if (vivo && m && m[0] !== atual) setNovaVersao(true);
      } catch (e) {}
    };
    const t = setInterval(confere, 5 * 60 * 1000);
    const vis = () => { if (document.visibilityState === "visible") confere(); };
    document.addEventListener("visibilitychange", vis);
    confere();
    return () => { vivo = false; clearInterval(t); document.removeEventListener("visibilitychange", vis); };
  }, []);   // resultado da individualização dos lotes antigos   // Banco de Embriões filtrado pela doadora (vindo do card do animal)
  useEffect(() => { if (view !== "embrioes") setBancoDoadora(null); }, [view]);   // lote selecionado no Banco de Embriões
  const [toast, setToast] = useState("");
  useEffect(() => { if (!toast) return; const t = setTimeout(() => setToast(""), 4500); return () => clearTimeout(t); }, [toast]);
  const [form, setForm] = useState(null);
  const [novo, setNovo] = useState(false);
  const [navOpen, setNavOpen] = useState(false);
  const [showAncestrais, setShowAncestrais] = useState(false);
  const [filtroSit, setFiltroSit] = useState("ativos");   // ativos | inativos | todos
  // filtros do Painel (afetam inteligência financeira e composição do plantel)
  const [dfSituacao, setDfSituacao] = useState("ativos");
  const [dfSocio, setDfSocio] = useState("");
  const [dfCriatorio, setDfCriatorio] = useState("");
  const [dfPeriodo, setDfPeriodo] = useState("12m");
  // sempre que ENTRAR no Painel, o filtro de situação volta a ATIVOS (padrão), sem guardar a última escolha
  useEffect(() => { if (view === "dashboard") setDfSituacao("ativos"); }, [view]);
  // celular: quando o menu-gaveta está aberto, trava a rolagem do fundo (não trava no desktop)
  useEffect(() => {
    if (navOpen) {
      const antes = document.body.style.overflow;
      document.body.style.overflow = "hidden";
      return () => { document.body.style.overflow = antes; };
    }
  }, [navOpen]);
  const [privado, setPrivado] = useState(() => { try { return localStorage.getItem("sm_privado") === "1"; } catch (e) { return false; } });
  useEffect(() => { try { localStorage.setItem("sm_privado", privado ? "1" : "0"); } catch (e) {} }, [privado]);
  const money = (v) => (privado ? "R$ ••••••" : fmt(v));
  const [session, setSession] = useState(null);       // sessão do Supabase
  const [profile, setProfile] = useState(null);       // perfil (nome, permissão, aprovação)
  const [profileLoaded, setProfileLoaded] = useState(false);
  const [authReady, setAuthReady] = useState(false);
  const [dataReady, setDataReady] = useState(false);
  const [recovering, setRecovering] = useState(false); // veio pelo link de redefinição de senha

  const dbRef = useRef(null);
  const lastWrite = useRef(0);
  const firstSave = useRef(true);
  const migPend = useRef(false);   // há conversão do Banco de Embriões a gravar no primeiro carregamento
  // --- estado de salvamento na nuvem (indicador) ---
  const [saveStatus, setSaveStatus] = useState("idle"); // idle|pending|saving|saved|error|offline
  const saveTimer = useRef(null);
  const saveSeq = useRef(0);        // sequência monotônica: impede gravação antiga sobrescrever recente
  const latestJson = useRef("");    // último db serializado (pendente de gravação)
  const flushNext = useRef(false);  // próxima gravação é imediata (ações críticas)
  const revRef = useRef(null);      // versão da linha na nuvem que carreguei (null = ainda não existe)
  const [conflito, setConflito] = useState(false); // outro aparelho gravou enquanto eu editava

  /* carregar banco (compartilhado → antigo pessoal → seed) e sessão salva */
  /* garante que o banco tenha todas as coleções, mesmo vindo de versões antigas */
  const normalizeDb = (b) => {
    const base = b && typeof b === "object" ? b : {};
    // lotes antigos (um registro com quantidade) viram embriões individuais; registros já individuais ficam como estão
    const mig = individualizarEmbrioes(Array.isArray(base.embrioes) ? base.embrioes.filter(Boolean) : []);
    let extraMig = {};
    if (mig.info.originais.length) {
      const orig = Array.isArray(base.embrioesOriginais) ? base.embrioesOriginais.filter(Boolean) : [];
      const guard = new Set(orig.map((x) => x.id));
      const migs = Array.isArray(base.migracoes) ? base.migracoes.filter(Boolean) : [];
      const idMig = ("embrioes-individuais:" + mig.info.originais.map((x) => x.id).join(",")).slice(0, 240);
      extraMig = { embrioesOriginais: [...orig, ...mig.info.originais.filter((x) => !guard.has(x.id))],   // cópia de segurança dos lotes antes da conversão
        migracoes: migs.some((m) => m && m.id === idMig) ? migs : [...migs, { id: idMig, tipo: "Banco de Embriões: embriões individualizados", data: new Date().toISOString(), lotes: mig.info.lotes, embrioes: mig.info.embrioes, inconsistencias: mig.info.inconsist }] };
      ultimaIndividualizacao = mig.info;
    }
    return {
      ...base,
      ativos: Array.isArray(base.ativos) ? base.ativos.filter(Boolean) : [],
      socios: Array.isArray(base.socios) ? base.socios.filter(Boolean) : [],
      leiloes: Array.isArray(base.leiloes) ? base.leiloes.filter(Boolean) : [],
      locais: Array.isArray(base.locais) ? base.locais.filter(Boolean) : [],
      vendedores: Array.isArray(base.vendedores) ? base.vendedores.filter(Boolean) : [],
      users: Array.isArray(base.users) ? base.users.filter(Boolean) : [],
      prefichas: Array.isArray(base.prefichas) ? base.prefichas.filter(Boolean) : [],
      migracoes: Array.isArray(base.migracoes) ? base.migracoes.filter(Boolean) : [],
      criatorios: Array.isArray(base.criatorios) ? base.criatorios.filter(Boolean) : [],
      lixeira: Array.isArray(base.lixeira) ? base.lixeira.filter(Boolean) : [],
      embrioes: mig.lista,   // Banco de Embriões: um registro por embrião (loteId liga ao lote de cadastro)
      ...extraMig,
    };
  };

  /* ---- sessão (Supabase Auth) ---- */
  useEffect(() => {
    supabase.auth.getSession()
      .then(({ data }) => { setSession(data && data.session ? data.session : null); setAuthReady(true); })
      .catch(() => setAuthReady(true));
    const { data: sub } = supabase.auth.onAuthStateChange((ev, s) => { setSession(s); if (ev === "PASSWORD_RECOVERY") setRecovering(true); });
    return () => { try { sub.subscription.unsubscribe(); } catch (e) {} };
  }, []);

  /* ---- perfil do usuário logado (nome, permissão, aprovação) ---- */
  useEffect(() => {
    if (!session) { setProfile(null); setProfileLoaded(false); setDataReady(false); firstSave.current = true; return; }
    let alive = true;
    (async () => {
      try {
        const { data } = await supabase.from("profiles").select("*").eq("id", session.user.id).maybeSingle();
        if (alive) { setProfile(data || null); setProfileLoaded(true); }
      } catch (e) { if (alive) { setProfile(null); setProfileLoaded(true); } }
    })();
    return () => { alive = false; };
  }, [session]);

  const aprovado = !!(profile && profile.aprovado);
  const isAdmin = !!(profile && profile.role === "Administrador" && profile.aprovado);

  /* ---- carregar o banco DO USUÁRIO logado (isolado por user_id) ---- */
  useEffect(() => {
    if (!session || !aprovado) return;
    let alive = true;
    (async () => {
      try {
        const { data } = await supabase.from("app_data").select("value, rev").eq("user_id", session.user.id).maybeSingle();
        if (!alive) return;
        // usuário novo (sem linha própria) começa ZERADO — nunca vê dados de outro usuário
        ultimaIndividualizacao = null;
        const base = normalizeDb(data && data.value ? JSON.parse(data.value) : {});
        setDb(base); dbRef.current = JSON.stringify(base);
        if (ultimaIndividualizacao) {   // converteu lotes antigos: grava a conversão na nuvem logo em seguida
          const info = ultimaIndividualizacao; ultimaIndividualizacao = null;
          migPend.current = true; dbRef.current = data && data.value ? data.value : "";
          if (info.lotes) { setAvisoMig(info); setToast(`Banco de Embriões: ${info.lotes} cadastro(s) antigo(s) convertido(s) em ${info.embrioes} embriões individuais.`); }
        }
        revRef.current = data ? (typeof data.rev === "number" ? data.rev : 0) : null; // null = ainda não há linha
      } catch (e) {
        const base = normalizeDb({}); setDb(base); dbRef.current = JSON.stringify(base); revRef.current = null;
      }
      if (alive) setDataReady(true);
    })();
    return () => { alive = false; };
  }, [session, aprovado]);

  /* ---- gravação real na nuvem, com confirmação do Supabase ---- */
  const temPendencia = () => !!latestJson.current && latestJson.current !== dbRef.current;
  const doSave = async () => {
    if (!session) return;
    const json = latestJson.current;
    if (!json) return;
    if (json === dbRef.current) { setSaveStatus(temPendencia() ? "pending" : "saved"); return; } // nada novo para gravar
    if (typeof navigator !== "undefined" && navigator.onLine === false) { setSaveStatus("offline"); return; }
    const seq = ++saveSeq.current;
    const uid = session.user.id;
    setSaveStatus("saving");
    try {
      if (revRef.current == null) {
        // ainda não existe linha para este usuário → cria
        const { data, error } = await supabase.from("app_data").insert({ user_id: uid, value: json, rev: 0, updated_at: new Date().toISOString() }).select("rev");
        if (error) {
          if (error.code === "23505") {
            // a linha já existe (p.ex. outra aba MINHA criou) → adoto a versão atual e regravo, sem alarmar
            const { data: at } = await supabase.from("app_data").select("rev").eq("user_id", uid).maybeSingle();
            revRef.current = at && typeof at.rev === "number" ? at.rev : 0;
            if (seq === saveSeq.current) doSave();
            return;
          }
          if (seq === saveSeq.current) setSaveStatus("error");
          return;
        }
        revRef.current = (data && data[0] && typeof data[0].rev === "number") ? data[0].rev : 0;
        dbRef.current = json; lastWrite.current = Date.now();
      } else {
        const alvo = revRef.current;
        const { data, error } = await supabase.from("app_data")
          .update({ value: json, rev: alvo + 1, updated_at: new Date().toISOString() })
          .eq("user_id", uid).eq("rev", alvo).select("rev");
        if (error) { if (seq === saveSeq.current) setSaveStatus("error"); return; }
        if (!data || data.length === 0) {
          // a versão na nuvem não é a que eu tinha. ANTES de alarmar, confiro se foi a MINHA
          // própria gravação (ex.: salvamentos em sequência) e não outro aparelho de verdade.
          const { data: at } = await supabase.from("app_data").select("value, rev").eq("user_id", uid).maybeSingle();
          if (at && typeof at.rev === "number") revRef.current = at.rev;
          const meuProprio = at && (at.value === dbRef.current || at.value === json);
          if (meuProprio) {
            if (at.value === json) { dbRef.current = json; lastWrite.current = Date.now(); }
            else { if (seq === saveSeq.current) doSave(); return; } // ainda tenho diferença minha → regravo sobre a versão atual
          } else {
            // conteúdo realmente diferente do que eu conheço → conflito REAL de outro aparelho
            if (seq === saveSeq.current) { setConflito(true); setSaveStatus("error"); }
            return;
          }
        } else {
          revRef.current = data[0].rev; dbRef.current = json; lastWrite.current = Date.now();
        }
      }
      if (seq === saveSeq.current) setSaveStatus(temPendencia() ? "pending" : "saved");
    } catch (e) {
      if (seq === saveSeq.current) setSaveStatus("error");
    }
  };

  // baixa a versão mais recente da nuvem (descartando as minhas alterações não gravadas)
  const atualizarDaNuvem = async () => {
    if (!session) return;
    try {
      const { data } = await supabase.from("app_data").select("value, rev").eq("user_id", session.user.id).maybeSingle();
      if (data && data.value) {
        dbRef.current = data.value; latestJson.current = data.value;
        revRef.current = typeof data.rev === "number" ? data.rev : 0;
        setDb(normalizeDb(JSON.parse(data.value)));
      }
      setConflito(false); setSaveStatus("saved");
    } catch (e) { setSaveStatus("error"); }
  };

  // mantém as minhas e grava por cima (opção consciente do usuário no aviso de conflito)
  const sobrescreverComMinhas = async () => {
    if (!session) return;
    setConflito(false); setSaveStatus("saving");
    try {
      const { data: atual } = await supabase.from("app_data").select("rev").eq("user_id", session.user.id).maybeSingle();
      const base = atual && typeof atual.rev === "number" ? atual.rev : (revRef.current || 0);
      const json = latestJson.current;
      const { data, error } = await supabase.from("app_data")
        .update({ value: json, rev: base + 1, updated_at: new Date().toISOString() })
        .eq("user_id", session.user.id).select("rev");
      if (error || !data || data.length === 0) { setSaveStatus("error"); return; }
      revRef.current = data[0].rev; dbRef.current = json; lastWrite.current = Date.now();
      setSaveStatus("saved");
    } catch (e) { setSaveStatus("error"); }
  };

  // baixa um arquivo com o estado atual (minhas alterações), para não perder nada antes de decidir
  const baixarLocalBackup = () => {
    try {
      const backup = { _tipo: "sm-sistema-backup", _versao: 1, _data: new Date().toISOString(), _por: (profile && profile.nome) || "", dados: db };
      const blob = new Blob([JSON.stringify(backup, null, 2)], { type: "application/json" });
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url; link.download = `minhas-alteracoes-sm-${new Date().toISOString().slice(0, 10)}.json`;
      document.body.appendChild(link); link.click(); document.body.removeChild(link);
      URL.revokeObjectURL(url);
    } catch (e) {}
  };

  /* ---- salvar na nuvem com pequeno atraso (debounce ~1s); ações críticas salvam na hora ---- */
  useEffect(() => {
    if (!dataReady || !session) return;
    const json = JSON.stringify(db);
    if (firstSave.current) { firstSave.current = false; latestJson.current = json; if (!migPend.current) { dbRef.current = json; return; } migPend.current = false; flushNext.current = true; }
    latestJson.current = json;
    setSaveStatus("pending");
    if (saveTimer.current) clearTimeout(saveTimer.current);
    const imediato = flushNext.current; flushNext.current = false;
    saveTimer.current = setTimeout(() => { doSave(); }, imediato ? 0 : 1000);
    return () => {};
  }, [db, dataReady, session]);

  // "Salvo" volta a sumir depois de alguns segundos (sem alarmes repetitivos)
  useEffect(() => {
    if (saveStatus !== "saved") return;
    const t = setTimeout(() => setSaveStatus((s) => (s === "saved" ? "idle" : s)), 2500);
    return () => clearTimeout(t);
  }, [saveStatus]);

  // reage a conexão: ao voltar a internet, tenta gravar o que ficou pendente
  useEffect(() => {
    const onOnline = () => { if (temPendencia()) doSave(); };
    const onOffline = () => { if (temPendencia()) setSaveStatus("offline"); };
    window.addEventListener("online", onOnline);
    window.addEventListener("offline", onOffline);
    return () => { window.removeEventListener("online", onOnline); window.removeEventListener("offline", onOffline); };
  }, [session]);

  // evita perda silenciosa ao fechar/trocar de aba com alterações pendentes
  useEffect(() => {
    const flush = () => { if (temPendencia()) { if (saveTimer.current) clearTimeout(saveTimer.current); doSave(); } };
    const onVis = () => { if (document.visibilityState === "hidden") flush(); };
    const onBefore = (e) => { if (temPendencia()) { flush(); e.preventDefault(); e.returnValue = ""; } };
    document.addEventListener("visibilitychange", onVis);
    window.addEventListener("pagehide", flush);
    window.addEventListener("beforeunload", onBefore);
    return () => { document.removeEventListener("visibilitychange", onVis); window.removeEventListener("pagehide", flush); window.removeEventListener("beforeunload", onBefore); };
  }, [session]);

  const tentarSalvarAgora = () => { if (saveTimer.current) clearTimeout(saveTimer.current); doSave(); };

  /* ---- sincronização: puxa mudanças do MESMO usuário (outros aparelhos) a cada 5s ---- */
  useEffect(() => {
    if (!dataReady || !session) return;
    const t = setInterval(async () => {
      if (form || aberto || novo || conflito || repro) return;
      if (Date.now() - lastWrite.current < 3000) return;
      if (temPendencia() || saveStatus === "saving" || saveStatus === "error" || saveStatus === "offline") return; // nunca descarta alteração local não gravada
      try {
        const { data } = await supabase.from("app_data").select("value, rev").eq("user_id", session.user.id).maybeSingle();
        if (data && data.value && data.value !== dbRef.current) {
          dbRef.current = data.value; latestJson.current = data.value;
          revRef.current = typeof data.rev === "number" ? data.rev : revRef.current;
          setDb(normalizeDb(JSON.parse(data.value)));
        } else if (data && typeof data.rev === "number") {
          revRef.current = data.rev; // mantém a versão em dia mesmo sem mudança de conteúdo
        }
      } catch (e) {}
    }, 5000);
    return () => clearInterval(t);
  }, [dataReady, form, aberto, novo, session, saveStatus, conflito, repro]);

  const logout = async () => { try { await supabase.auth.signOut(); } catch (e) {} };

  const soSocio = false;
  const ativos = db.ativos;
  const GEN_KEYS = ["doadora", "pai", "mae", "touro", "avoPaterno", "avoPaterna", "avoMaterno", "avoMaterna"];
  const animalNames = useMemo(() => {
    const set = new Set();
    (ativos || []).forEach((a) => {
      if (!a) return;
      if (a.tipo === "animal" && typeof a.nome === "string" && a.nome) set.add(a.nome);
      GEN_KEYS.forEach((k) => { if (typeof a[k] === "string" && a[k].trim()) set.add(a[k].trim()); });
    });
    return [...set];
  }, [ativos]);
  // mapa nome(min.) -> registro, para preencher automaticamente o registro da mãe doadora
  const animalReg = useMemo(() => {
    const m = {};
    (ativos || []).forEach((a) => {
      if (!a) return;
      if (a.tipo === "animal" && a.nome && a.registro && !m[lc(a.nome)]) m[lc(a.nome)] = a.registro;
      if (a.doadora && a.regDoadora && !m[lc(a.doadora)]) m[lc(a.doadora)] = a.regDoadora;
      if (a.mae && a.maeRegistro && !m[lc(a.mae)]) m[lc(a.mae)] = a.maeRegistro;
    });
    return m;
  }, [ativos]);
  // base genealógica centralizada (derivada dos próprios animais; sem tabela nova)
  PR = paramsRepro(db);   // parâmetros do cálculo de datas reprodutivas (salvos no banco)
  const genIndex = useMemo(() => buildGenIndex(ativos), [ativos]);
  const salvarParamsRepro = (v) => {
    flushNext.current = true;
    const antes = paramsRepro(db);
    setDb((p) => ({ ...p, paramsRepro: v, paramsReproLog: [...(p.paramsReproLog || []), { data: new Date().toISOString(), por: quemReg(), antes, depois: v }] }));
    setToast("Parâmetros do cálculo salvos. Só as datas estimadas usam estes valores; datas informadas não mudam.");
  };
  // confirma que um animal é clone de outro: a genealogia passa a vir do original (nada é copiado)
  const vincularClone = (animalId, origId) => {
    flushNext.current = true;
    setDb((p) => {
      const o = (p.ativos || []).find((x) => x && x.id === origId);
      if (!o) return p;
      return { ...p, ativos: p.ativos.map((x) => (x && x.id === animalId ? { ...x, cloneDeId: o.id, cloneDe: o.nome,
        historico: [...(x.historico || []), { id: uid(), data: today(), tipo: "Clone", desc: `Vinculado como clone de ${o.nome}: a genealogia passa a ser a do original`, responsavel: quemReg() }] } : x)) };
    });
    setToast("Clone vinculado. A genealogia vem do animal original.");
  };
  // painel de clones: o item pode ser uma ficha (própria ou de referência) ou um nome só citado (vira referência de genealogia)
  const vincularCloneItem = (x, o) => {
    if (x.id) return vincularClone(x.id, o.id);
    flushNext.current = true;
    setDb((p) => { const s = stubAnimal(x.nome, quemReg()); return { ...p, ativos: [...p.ativos, { ...s, cloneDeId: o.id, cloneDe: o.nome, historico: [...(s.historico || []), { id: uid(), data: today(), tipo: "Clone", desc: `Vinculado como clone de ${o.nome}: a genealogia passa a ser a do original`, responsavel: quemReg() }] }] }; });
    setToast(`${x.nome} vinculado como clone de ${o.nome}.`);
  };
  const recusarClone = (x) => {
    flushNext.current = true;
    if (x.id) setDb((p) => ({ ...p, ativos: p.ativos.map((a) => (a && a.id === x.id ? { ...a, cloneRecusado: a.nome } : a)) }));
    else setDb((p) => ({ ...p, ativos: [...p.ativos, { ...stubAnimal(x.nome, quemReg()), cloneRecusado: x.nome }] }));
    setToast(`${x.nome}: marcado como não clone.`);
  };
  // histórico das mudanças de datas reprodutivas e do vínculo de clone (com a origem de cada data)
  const histMudancas = (antes, d) => {
    if (!antes) return d.cloneDeId ? [{ id: uid(), data: today(), tipo: "Clone", desc: `Cadastrado como clone de ${d.cloneDe || "animal original"}: a genealogia é a do original`, responsavel: quemReg() }] : [];
    const h = [], quem = quemReg();
    const dt = (v, o) => (v ? `${dataBR(v)}${o ? ` (${o})` : ""}` : "vazia");
    [["dataAspiracao", "Data da aspiração", "dataAspiracaoOrigem"], ["dataTE", "Data da TE", "dataTEOrigem"], ["dataConfirmacao", "Diagnóstico positivo", "dataConfirmacaoOrigem"], ["previsaoParto", "Previsão de parto", "previsaoPartoOrigem"], ["dataParto", "Data do parto", ""]].forEach(([k, rot, ok]) => {
      if ((antes[k] || "") !== (d[k] || "") || (ok && (antes[ok] || "") !== (d[ok] || "") && d[k])) h.push({ id: uid(), data: today(), tipo: "Datas reprodutivas", desc: `${rot}: ${dt(antes[k], ok && antes[ok])} → ${dt(d[k], ok && d[k] && d[ok])}`, responsavel: quem });
    });
    if ((antes.idadeEmbriao ?? "") !== (d.idadeEmbriao ?? "")) h.push({ id: uid(), data: today(), tipo: "Datas reprodutivas", desc: `Idade do embrião na TE: ${antes.idadeEmbriao || "—"} → ${d.idadeEmbriao || "—"} dia(s)`, responsavel: quem });
    if ((antes.cloneDeId || "") !== (d.cloneDeId || "")) h.push({ id: uid(), data: today(), tipo: "Clone", desc: d.cloneDeId ? `Vinculado como clone de ${d.cloneDe || "animal original"}: a genealogia passa a ser a do original` : `Vínculo de clone com ${antes.cloneDe || "o original"} desfeito`, responsavel: quem });
    return h;
  };
  const leilaoNames = useMemo(() => { const s = new Set((db.leiloes || []).filter((l) => l && !l.arquivado).map((l) => l.nome).filter(Boolean)); (ativos || []).forEach((a) => a && a.leilao && s.add(a.leilao)); return [...s]; }, [db.leiloes, ativos]);
  const localNames = useMemo(() => { const s = new Set((db.locais || []).filter(Boolean)); (ativos || []).forEach((a) => { if (a && a.ondeEsta) s.add(a.ondeEsta); if (a && a.criatorio) s.add(a.criatorio); }); (db.criatorios || []).forEach((c) => c && c.nome && s.add(c.nome)); return [...s]; }, [db.locais, db.criatorios, ativos]);
  const vendedorNames = useMemo(() => { const s = new Set((db.vendedores || []).map((v) => v && v.nome).filter(Boolean)); (ativos || []).forEach((a) => a && a.vendedor && s.add(a.vendedor)); return [...s]; }, [db.vendedores, ativos]);
  const socioNames = useMemo(() => (db.socios || []).filter((s) => s && !s.arquivado).map((s) => s.nome).filter(Boolean), [db.socios]);

  const visiveis = useMemo(() => {
    let list = (ativos || []).filter(Boolean);
    if (norm(busca).trim()) { const q = norm(busca); list = list.filter((a) => { try { return norm(JSON.stringify(a)).includes(q); } catch (e) { return false; } }); }
    return list;
  }, [ativos, busca]);

  const parcelas = useMemo(() => (ativos || []).filter(Boolean).flatMap((a) => { try { return cronograma(a); } catch (e) { return []; } }), [ativos]);
  const reais = (ativos || []).filter((a) => a && a.origem !== "genealogia");
  const kpis = useMemo(() => { const acc = { total: 0, pago: 0, aberto: 0, patrimonio: 0 }; reais.forEach((a) => { const f = finance(a); acc.total += f.total; acc.pago += f.pago; acc.aberto += f.aberto; acc.patrimonio += f.totalEstimado; }); return acc; }, [ativos]);
  const vencidas = parcelas.filter((p) => p.status === "vencido");
  const parcelasMes = useMemo(() => {
    const now = new Date(); const ym = now.getFullYear() + "-" + String(now.getMonth() + 1).padStart(2, "0");
    const doMes = parcelas.filter((p) => (p.venc || "").slice(0, 7) === ym);
    return { qtd: doMes.length, total: doMes.reduce((s, p) => s + num(p.valor), 0), pagas: doMes.filter((p) => p.status === "pago").length };
  }, [parcelas]);
  const proximas = parcelas.filter((p) => p.status === "aberto" || p.status === "parcial").sort((a, b) => (a.venc || "").localeCompare(b.venc || "")).slice(0, 6);
  const count = (t) => (ativos || []).filter((a) => a && a.tipo === t && a.origem !== "genealogia" && !a.arquivada && (t === "prenhez" ? prenhezAtiva(a) : t === "aspiracao" ? aspAtiva(a) : ehAtivo(a))).length;

  const salvar = (d) => {
    flushNext.current = true; // concluir cadastro = gravação imediata
    // edição de pré-ficha: só atualiza a pré-ficha (não cria nada no banco principal)
    if (d.__pref) {
      const prefId = d.__pref; const dados = { ...d }; delete dados.__pref; delete dados.__fromOrigem; delete dados.origemLabel;
      setDb((p) => ({ ...p, prefichas: (p.prefichas || []).map((x) => (x.id === prefId ? { ...x, dados } : x)) }));
      setForm(null); return;
    }
    if (d.tipo === "prenhez" || d.tipo === "aspiracao") d = { ...d, nome: rotuloReprod(d) };
    const origemId = d.origemId; const veioDeOrigem = d.__fromOrigem;
    d = { ...d }; delete d.__fromOrigem; delete d.__genSug;
    d = { ...d, parcelasList: ensureParcelas(d) };
    const antes = (db.ativos || []).find((x) => x && x.id === d.id);
    const hm = histMudancas(antes, d);
    if (hm.length) d = { ...d, historico: [...(d.historico || []), ...hm] };
    setDb((p) => aplicarNovoRegistro(p, d, profile && profile.nome, veioDeOrigem, origemId));
    setForm(null); setAberto(d);
  };

  /* ---- Importação por Excel: cria pré-cadastros (nada entra sem aprovação) ---- */
  const [impMsg, setImpMsg] = useState("");
  const [impResumo, setImpResumo] = useState(null);
  const [impFiltro, setImpFiltro] = useState("todos");
  const importarExcel = (file) => {
    if (!file) return;
    const reader = new FileReader();
    reader.onerror = () => setImpResumo({ erro: "Não consegui ler o arquivo." });
    reader.onload = (ev) => {
      const res = impLerArquivo(new Uint8Array(ev.target.result));
      if (res.erro) { setImpResumo({ erro: res.erro }); setImpMsg(""); return; }
      setDb((p) => {
        const chave = (nm, lei) => lc(nm || "") + "|" + lc(lei || "");
        const setExist = new Set((p.ativos || []).filter(Boolean).map((a) => chave(a.doadora || a.nome, a.leilao)));
        const idx = buildGenIndex(p.ativos);
        const novos = res.registros.map((r) => {
          const d = r.dados; const sug = new Set();
          fillArvore(d, "pat", d.pai, "", idx, sug, d.tipo === "animal");
          fillArvore(d, "mat", d.doadora, d.regDoadora, idx, sug, d.tipo === "animal");
          if (sug.size) d.__genSug = [...sug];
          return { ...r, genSug: sug.size, dupSistema: setExist.has(chave(d.doadora, d.leilao)) };
        });
        return { ...p, prefichas: [...novos, ...(p.prefichas || [])] };
      });
      setImpResumo({ novos: res.registros.length, pulados: res.pulados, erro: "" });
      setImpMsg(`${res.registros.length} pré-cadastro(s) criado(s)` + (res.pulados.length ? ` · ${res.pulados.length} linha(s) pulada(s)` : "") + ".");
    };
    reader.readAsArrayBuffer(file);
  };
  const abrirPreficha = (pref) => setForm({ tipo: pref.dados.tipo, initial: { ...pref.dados, __pref: pref.id } });
  /* Banco de Embriões a partir do pré-cadastro: a aspiração ainda não existe, então os embriões
     guardam o pré-cadastro (prefichaId) e a linha da doadora (prefLinha); ao aprovar, ganham o vínculo com a ficha criada. */
  const aspsVirtuaisPref = (pref) => {
    const d = pref.dados || {};
    if (d.tipo === "pacote") return (d.doadoras || []).filter((x) => x && (x.doadora || "").trim()).map((x) => ({
      id: `pref:${pref.id}:${x.id}`, tipo: "aspiracao", nome: `Pré-cadastro: ${x.doadora}`, doadora: x.doadora, regDoadora: x.regDoadora || "", pai: x.pai || "",
      dataAspiracao: x.dataAspiracao || "", socios: d.socios || [], porcentagemComprada: d.porcentagemComprada, ondeEsta: d.ondeEsta || "" }));
    return [{ ...d, id: `pref:${pref.id}`, tipo: "aspiracao", nome: `Pré-cadastro: ${d.doadora || "doadora não informada"}` }];
  };
  const embPref = (prefId) => {
    const es = (db.embrioes || []).filter((u) => u && u.prefichaId === prefId);
    if (!es.length) return null;
    const est = es.filter((u) => !u.arquivado && saldoLote(u) > 0).length;
    const por = [...new Set(es.map((u) => u.doadora || "doadora"))].map((n) => `${n}: ${es.filter((u) => (u.doadora || "doadora") === n).length}`).join(" · ");
    return <div className="imp-flag ok">🧊 {es.length} embrião(ões) já no Banco de Embriões ({est} em estoque){es.length > 1 && por.includes("·") ? ` — ${por}` : ""}. Ao aprovar, ficam ligados à aspiração.</div>;
  };
  const enviarBancoPref = (pref) => {
    const v = aspsVirtuaisPref(pref);
    setRepro({ tipo: "lote", envio: { aspId: v.length === 1 ? v[0].id : "", opcoes: v.map((x) => x.id), virtuais: v, chave: uid() } });
  };
  // ao aprovar: liga os embriões enviados no pré-cadastro às fichas criadas (linha da doadora, ou o nome se a linha mudou)
  const religaEmbrioesPref = (lista, prefId, fichas, pacoteId) => (lista || []).map((u) => {
    if (!u || u.prefichaId !== prefId) return u;
    const f = fichas.find((x) => u.prefLinha && x.linha === u.prefLinha) || fichas.find((x) => chaveNome(x.doadora) === chaveNome(u.doadora)) || (fichas.length === 1 ? fichas[0] : null);
    const { prefichaId, prefLinha, prefRef, ...resto } = u;
    return { ...resto, deFichaPreCadastro: prefId, aspiracaoId: f ? f.id : u.aspiracaoId || "", pacoteId: pacoteId || u.pacoteId || "" };
  });
  const setEstadoPreficha = (id, estado) => { flushNext.current = true; setDb((p) => ({ ...p, prefichas: (p.prefichas || []).map((x) => (x.id === id ? { ...x, estado } : x)) })); };
  const removerPreficha = (id) => { flushNext.current = true; setDb((p) => ({ ...p, prefichas: (p.prefichas || []).filter((x) => x.id !== id) })); };
  const limparImportados = () => { flushNext.current = true; setDb((p) => ({ ...p, prefichas: (p.prefichas || []).filter((x) => (x.origem !== "excel" && x.origem !== "pacote") || (x.estado !== "aprovado" && x.estado !== "rejeitado")) })); };
  /* aprova (cadastra de verdade) a ficha — usa a MESMA lógica do cadastro manual */
  const aprovarFicha = (dd) => {
    const prefId = dd.__pref;
    flushNext.current = true;
    let r = { ...dd }; delete r.__pref; delete r.__fromOrigem; delete r.__regAuto; delete r.__genSug;
    if (r.tipo === "prenhez" || r.tipo === "aspiracao") r = { ...r, nome: rotuloReprod(r) };
    r = { ...r, id: uid(), parcelasList: ensureParcelas(r) };
    setDb((p) => {
      const np = aplicarNovoRegistro(p, r, profile && profile.nome, false, null);
      const emb = prefId && r.tipo === "aspiracao" ? religaEmbrioesPref(np.embrioes, prefId, [{ id: r.id, doadora: r.doadora, linha: "" }], "") : np.embrioes;
      return { ...np, embrioes: emb, prefichas: (np.prefichas || []).filter((x) => x.id !== prefId) };
    });
    setForm(null); setImpMsg(`Cadastrado: ${r.nome}`);
  };

  /* ---- Pacotes: um registro de compra + uma ficha por doadora ---- */
  const [pacForm, setPacForm] = useState(null);   // { modo: "novo"|"pref"|"editar", initial }
  // monta a ficha individual de uma doadora do pacote (sem valores de compra: eles ficam no pacote)
  const fichaDoadora = (pacote, x, antiga, ordem) => {
    const base = antiga || { id: uid(), videos: [], historico: [], comissaoPct: 0 };
    let c = { ...base, tipo: pacote.subtipo, pacoteId: pacote.id, pacoteOrdem: ordem || base.pacoteOrdem || 0,
      doadora: x.doadora, regDoadora: x.regDoadora || "", pai: x.pai || "", qtd: x.qtd === 0 || x.qtd === "0" ? 0 : Math.max(1, Math.round(num(x.qtd)) || 1), status: x.status || "", obs: x.obs || "",
      ...(pacote.subtipo === "prenhez" ? { receptora: x.receptora || "", previsaoParto: x.previsaoParto || "", previsaoPartoOrigem: x.previsaoParto ? x.previsaoPartoOrigem || "informada" : "" } : { dataAspiracao: x.dataAspiracao || "" }),
      porcentagemComprada: pacote.porcentagemComprada ?? "",   // só o percentual (herdado por nascimentos); valores ficam no pacote
      socios: (pacote.socios || []).filter((s) => s && s.nome).map((s) => ({ id: uid(), nome: s.nome, pct: s.pct, obs: s.obs || "" })) };
    CAMPOS_COMPRA_PACOTE.filter((k) => k !== "porcentagemComprada").forEach((k) => { delete c[k]; });
    delete c.parcelasList; delete c.__regAuto; delete c.__existe; delete c.comissaoPagamentos; delete c.comissaoNaCompra;
    if (!antiga) c = genCompleta(c);
    return { ...c, nome: rotuloReprod(c) };
  };
  const dadosPacote = (d) => {
    const p = { ...d }; delete p.doadoras; delete p.__pref; delete p.__converteDe;
    p.tipo = "pacote"; p.subtipo = d.subtipo === "prenhez" ? "prenhez" : "aspiracao";
    p.socios = (d.socios || []).filter((s) => s && (s.nome || "").trim()).map((s) => ({ id: s.id || uid(), nome: s.nome.trim(), pct: s.pct, obs: s.obs || "" }));
    p.nome = rotuloPacote(p);
    return { ...p, parcelasList: ensureParcelas(p) };
  };
  // novo pacote ou rascunho: vai (ou continua) na fila de aprovação do Importar
  const enviarPacote = (d) => {
    flushNext.current = true;
    const prefId = d.__pref;
    const dados = { ...d, tipo: "pacote" }; delete dados.__pref;
    const st = statusPacotePref(dados);
    if (prefId) setDb((p) => ({ ...p, prefichas: (p.prefichas || []).map((x) => (x.id === prefId ? { ...x, dados, status: st.status, motivo: st.motivo, lote: dados.lote || "" } : x)) }));
    else setDb((p) => ({ ...p, prefichas: [{ id: uid(), origem: "pacote", criadoEm: today(), criadoPor: quemReg(), estado: st.status === "conferir" ? "pendente" : "novo", status: st.status, motivo: st.motivo, lote: dados.lote || "", dados }, ...(p.prefichas || [])] }));
    setPacForm(null);
    setToast(prefId ? "Rascunho do pacote salvo na fila de aprovação." : `Pacote enviado para a fila de aprovação (Importar) com ${(d.doadoras || []).length} doadora(s).`);
  };
  // aprovar: cria o pacote (compra única) e uma ficha por doadora, com a mesma gravação do cadastro manual
  const aprovarPacote = (d) => {
    const prefId = d.__pref;
    const pacote = { ...dadosPacote(d), id: uid() };
    flushNext.current = true;
    setDb((p0) => {
      let st = aplicarNovoRegistro(p0, pacote, quemReg(), false, null);
      const fichas = [];
      (d.doadoras || []).forEach((x, i) => { const c = fichaDoadora(pacote, x, null, i + 1); fichas.push({ id: c.id, doadora: c.doadora, linha: x.id }); st = aplicarNovoRegistro(st, c, quemReg(), false, null); });
      const emb = prefId && pacote.subtipo === "aspiracao" ? religaEmbrioesPref(st.embrioes, prefId, fichas, pacote.id) : st.embrioes;
      return { ...st, embrioes: emb, prefichas: (st.prefichas || []).filter((x) => x.id !== prefId) };
    });
    setPacForm(null); setImpMsg(`Cadastrado: ${pacote.nome} (${(d.doadoras || []).length} doadora(s))`);
    setToast(`Pacote aprovado: ${(d.doadoras || []).length} doadora(s) com ficha própria.`);
  };
  // editar pacote já aprovado: atualiza a compra e cada doadora; doadoras novas ganham ficha
  const salvarPacote = (d) => {
    flushNext.current = true;
    const quem = quemReg();
    setDb((p0) => {
      let antigo = p0.ativos.find((x) => x && x.id === d.id && x.tipo === "pacote");
      let st;
      if (!antigo) {
        // cadastro individual virando pacote: o pacote nasce com a compra dele (parcelas pagas e comissão inclusas)
        const orig = d.__converteDe ? p0.ativos.find((x) => x && x.id === d.__converteDe) : null;
        if (!orig) return p0;
        const novo = { ...dadosPacote(d), id: d.id, parcelasList: orig.parcelasList || [], comissaoPagamentos: orig.comissaoPagamentos || [],
          ...(orig.comissaoNaCompra === false ? { comissaoNaCompra: false } : {}), historico: [histE("Pacote criado", `Criado a partir de ${orig.nome || "um cadastro individual"}`)] };
        novo.parcelasList = ensureParcelas(novo);
        st = aplicarNovoRegistro(p0, novo, quem, false, null);
        antigo = st.ativos.find((x) => x && x.id === novo.id);
      } else {
        // preserva o que é registrado fora do formulário: pagamentos de parcelas, pagamentos de comissão e histórico
        const pac = { ...antigo, ...dadosPacote(d), id: antigo.id, parcelasList: antigo.parcelasList || [], comissaoPagamentos: antigo.comissaoPagamentos || [],
          historico: [...(antigo.historico || []), histE("Pacote editado", "Dados do pacote atualizados")] };
        pac.parcelasList = ensureParcelas(pac);
        st = { ...p0, ativos: p0.ativos.map((x) => (x && x.id === pac.id ? pac : x)) };
        antigo = pac;
      }
      const pac = antigo;
      (d.doadoras || []).forEach((x, i) => {
        const velha = x.__existe ? st.ativos.find((y) => y && y.id === x.id) : null;
        if (velha) st = { ...st, ativos: st.ativos.map((y) => (y && y.id === velha.id ? fichaDoadora(pac, x, velha, i + 1) : y)) };
        else st = aplicarNovoRegistro(st, fichaDoadora(pac, x, null, i + 1), quem, false, null);
      });
      // a % da SM e a sociedade do pacote valem para todas as doadoras
      st = { ...st, ativos: st.ativos.map((y) => (y && y.pacoteId === pac.id && y.tipo !== "pacote" ? { ...y, porcentagemComprada: pac.porcentagemComprada ?? "", socios: (pac.socios || []).map((s) => ({ id: uid(), nome: s.nome, pct: s.pct, obs: s.obs || "" })) } : y)) };
      let leiloes = st.leiloes || []; if (pac.leilao && !leiloes.some((l) => l && lc(l.nome) === lc(pac.leilao))) leiloes = [...leiloes, { id: uid(), nome: pac.leilao }];
      return { ...st, leiloes };
    });
    setPacForm(null); setToast(d.__converteDe ? `Pacote criado com ${(d.doadoras || []).length} doadora(s).` : "Pacote atualizado.");
  };
  /* ficha individual (pré-cadastro ou cadastro) → dados do formulário de pacote.
     Doadoras escritas juntas ("A / B / C", "COMBO A E B") viram linhas separadas. */
  const separarDoadoras = (txt) => {
    const orig = (txt || "").replace(/\s+/g, " ").trim(); if (!orig) return [];
    const combo = /^(combo|pacote)\b/i.test(orig);
    const t = orig.replace(/^(combo|pacote)(\s+aspira[cç][aã]o)?\s+/i, "");
    const partes = t.includes("/") ? t.split(/\s*\/\s*/) : combo ? t.split(/\s+E\s+/) : [t];
    return partes.map((s) => s.trim()).filter(Boolean);
  };
  const paraPacote = (x, t) => {
    const pc = { tipo: "pacote", subtipo: t };
    CAMPOS_COMPRA_PACOTE.forEach((k) => { if (x[k] != null && x[k] !== "") pc[k] = x[k]; });
    if (!pc.lote) { const m = (x.obsCompra || "").match(/Lote: ([^·]+)/); if (m) pc.lote = m[1].trim(); }
    if (x.comissaoNaCompra === false) pc.comissaoNaCompra = false;
    pc.socios = (x.socios || []).filter((s) => s && s.nome).map((s) => ({ id: uid(), nome: s.nome, pct: s.pct, obs: s.obs || "" }));
    const nomes = separarDoadoras(x.doadora);
    const base = { qtd: x.qtd || 1, pai: x.pai || "", status: x.status || "", receptora: x.receptora || "", previsaoParto: x.previsaoParto || "", previsaoPartoOrigem: x.previsaoPartoOrigem || "", dataAspiracao: x.dataAspiracao || "" };
    pc.doadoras = (nomes.length ? nomes : [""]).map((n) => ({ ...novaLinhaDoadora(), ...base, doadora: n, regDoadora: nomes.length <= 1 ? (x.regDoadora || "") : "" }));
    if (pc.doadoras.length === 1) pc.doadoras.push(novaLinhaDoadora());
    pc.obs = x.obs || "";
    return pc;
  };
  // botão "Pacote" dentro de uma ficha individual aberta no formulário
  const virarPacote = (t, atual, iniDireto) => {
    const ini = iniDireto || (form && form.initial); setForm(null); setAberto(null);
    if (!ini) { setPacForm({ modo: "novo", initial: { subtipo: t } }); return; }
    const pc = paraPacote(atual || ini, t);
    if (ini.__pref) { setPacForm({ modo: "pref", initial: { ...pc, __pref: ini.__pref } }); return; }
    // cadastro existente: a própria ficha é a doadora 1 (mantém id, histórico e vínculos)
    const x = atual || ini;
    pc.doadoras = [{ ...novaLinhaDoadora(), id: ini.id, __existe: true, doadora: x.doadora || "", regDoadora: x.regDoadora || "", qtd: x.qtd || 1, pai: x.pai || "", status: x.status || "", receptora: x.receptora || "", previsaoParto: x.previsaoParto || "", previsaoPartoOrigem: x.previsaoPartoOrigem || "", dataAspiracao: x.dataAspiracao || "", obs: x.obs || "" }, novaLinhaDoadora()];
    pc.obs = "";
    setPacForm({ modo: "converter", initial: { ...pc, __converteDe: ini.id } });
  };
  const abrirPacoteEdicao = (pac) => {
    const doadoras = doPacote(ativos, pac.id).map((x) => ({ id: x.id, __existe: true, doadora: x.doadora || "", regDoadora: x.regDoadora || "", qtd: x.qtd || 1, pai: x.pai || "", status: x.status || "", receptora: x.receptora || "", previsaoParto: x.previsaoParto || "", previsaoPartoOrigem: x.previsaoPartoOrigem || "", dataAspiracao: x.dataAspiracao || "", obs: x.obs || "" }));
    const initial = { ...pac, doadoras: doadoras.length ? doadoras : [novaLinhaDoadora()] }; delete initial.parcelasList; delete initial.comissaoPagamentos; delete initial.historico;
    setAberto(null); setPacForm({ modo: "editar", initial });
  };
  // grava uma ficha sem trocar a janela aberta (ações feitas dentro do card do pacote)
  /* tirar UMA doadora do pacote: a ficha vai para a Lixeira (restaurável); a compra do pacote não muda */
  const pedirExcluirDoadora = (x) => {
    const filhos = (ativos || []).filter((an) => an && an.tipo === "animal" && an.origemId === x.id).length;
    setConfirmar({ titulo: `Excluir ${x.doadora || "esta doadora"} do pacote?`,
      mensagem: `A ficha desta doadora vai para a Lixeira e pode ser restaurada de lá. A compra, as parcelas e a comissão do pacote não mudam.${filhos ? ` Atenção: há ${filhos} nascimento(s) vinculado(s) a ela — o animal continua cadastrado.` : ""}`, usos: [],
      botoes: [{ label: "Excluir doadora", tone: "danger", onClick: () => {
        flushNext.current = true;
        setDb((p) => {
          const alvo = p.ativos.find((a) => a && a.id === x.id); if (!alvo) return p;
          const reg = { ...alvo, __deletedAt: new Date().toISOString(), __deletedBy: quemReg() };
          return { ...p, lixeira: [...(p.lixeira || []), reg], ativos: p.ativos.filter((a) => a && a.id !== x.id).map((a) => (a.id === x.pacoteId ? { ...a, historico: [...(a.historico || []), histE("Doadora excluída", `${x.doadora || "Doadora"} saiu do pacote (ficha na Lixeira)`, x.id)] } : a)) };
        });
        setConfirmar(null); setToast(`${x.doadora || "Doadora"} excluída do pacote. A ficha está na Lixeira.`);
      } }] });
  };
  /* desfazer o pacote: volta a ser cadastro individual. A compra (leilão, valores, parcelas pagas, comissão)
     vai para a ficha da doadora escolhida; as outras viram fichas individuais SEM valores (nada é duplicado). */
  const desfazerPacote = (pac, manterId) => {
    flushNext.current = true;
    setDb((p) => {
      const P = p.ativos.find((a) => a && a.id === pac.id); if (!P) return p;
      const filhos = doPacote(p.ativos, P.id);
      const alvo = filhos.find((f) => f.id === manterId) || filhos[0]; if (!alvo) return p;
      const compra = {}; CAMPOS_COMPRA_PACOTE.forEach((k) => { if (P[k] != null && P[k] !== "") compra[k] = P[k]; });
      if (P.lote && !/Lote:/.test(P.obsCompra || "")) compra.obsCompra = [P.obsCompra, `Lote: ${P.lote}`].filter(Boolean).join(" · ");
      const solto = (f) => { const n = { ...f }; delete n.pacoteId; delete n.pacoteOrdem; return n; };
      const ativosN = p.ativos.filter((a) => a && a.id !== P.id).map((a) => {
        if (!a || a.pacoteId !== P.id) return a;
        if (a.id === alvo.id) {
          const n = { ...solto(a), ...compra, socios: (P.socios || []).map((s) => ({ id: uid(), nome: s.nome, pct: s.pct, obs: s.obs || "" })),
            parcelasList: P.parcelasList || [], comissaoPagamentos: P.comissaoPagamentos || [], ...(P.comissaoNaCompra === false ? { comissaoNaCompra: false } : {}),
            obs: [a.obs, P.obs].filter((t) => t && t.trim()).join("\n\n"),
            historico: [...(a.historico || []), histE("Pacote desfeito", `${rotuloPacote(P)} desfeito: a compra voltou para esta ficha`)] };
          n.parcelasList = ensureParcelas(n);
          return { ...n, nome: rotuloReprod(n) };
        }
        return { ...solto(a), historico: [...(a.historico || []), histE("Pacote desfeito", `Saiu de ${rotuloPacote(P)}; a compra ficou na ficha de ${alvo.doadora || "outra doadora"}`)] };
      });
      return { ...p, ativos: ativosN };
    });
    setConfirmar(null); setAberto(null);
    setToast("Pacote desfeito: voltou a ser cadastro individual.");
  };
  /* agrupar fichas individuais já cadastradas num pacote: a compra vem da ficha escolhida;
     os valores das outras (lançados repetidos) deixam de contar e ficam anotados nelas */
  const [agrupar, setAgrupar] = useState(null);   // lista de fichas marcadas
  const agruparEmPacote = (ids, baseId) => {
    flushNext.current = true;
    const quem = quemReg();
    let nomePac = "";
    setDb((p) => {
      const regs = ids.map((id) => p.ativos.find((a) => a && a.id === id && !a.pacoteId && (a.tipo === "prenhez" || a.tipo === "aspiracao"))).filter(Boolean);
      if (regs.length < 2) return p;
      const base = regs.find((r) => r.id === baseId) || regs[0];
      const pc = paraPacote(base, base.tipo); pc.obs = "";
      const pac = { ...dadosPacote({ ...pc, doadoras: [] }), id: uid(), parcelasList: base.parcelasList || [], comissaoPagamentos: base.comissaoPagamentos || [],
        ...(base.comissaoNaCompra === false ? { comissaoNaCompra: false } : {}) };
      pac.parcelasList = ensureParcelas(pac);
      nomePac = pac.nome;
      let st = aplicarNovoRegistro(p, pac, quem, false, null);
      st = { ...st, ativos: st.ativos.map((a) => {
        const i = a ? regs.findIndex((r) => r.id === a.id) : -1; if (i < 0) return a;
        const linha = { doadora: a.doadora, regDoadora: a.regDoadora, qtd: a.qtd, pai: a.pai, status: a.status, receptora: a.receptora, previsaoParto: a.previsaoParto, previsaoPartoOrigem: a.previsaoPartoOrigem, dataAspiracao: a.dataAspiracao, obs: a.obs };
        const c = fichaDoadora(pac, linha, a, i + 1);
        const fa = finance(a);
        if (a.id !== base.id && fa.total > 0.004) c.compraDescartada = { leilao: a.leilao || "", dataCompra: a.dataCompra || "", porcentagemComprada: a.porcentagemComprada ?? "", valorParcela: a.valorParcela ?? "", parcelas: a.parcelas ?? "", primeiroVenc: a.primeiroVenc || "", comissaoPct: a.comissaoPct ?? "", total: fa.total, em: today() };
        c.historico = [...(c.historico || []), histE("Agrupada em pacote", a.id === base.id ? `Entrou em ${pac.nome}; a compra desta ficha passou para o pacote`
          : `Entrou em ${pac.nome}${fa.total > 0.004 ? `; a compra lançada nesta ficha (${a.leilao || "sem leilão"} · ${fmt(num(a.valorParcela))} × ${a.parcelas || 0} · total ${fmt(fa.total)}) foi desconsiderada por estar repetida` : ""}`)];
        return c;
      }) };
      return st;
    });
    setAgrupar(null);
    setToast(`${ids.length} fichas agrupadas em um pacote.`);
  };
  const pedirDesfazerPacote = (pac) => {
    const filhos = doPacote(ativos, pac.id);
    if (!filhos.length) { setToast("Este pacote não tem doadoras. Para removê-lo, use Excluir."); return; }
    const um = filhos.length === 1;
    setConfirmar({ titulo: "Desfazer este pacote?",
      mensagem: um ? `${rotuloPacote(pac)} volta a ser ${pac.subtipo === "prenhez" ? "uma prenhez" : "uma aspiração"} individual de ${filhos[0].doadora || "doadora sem nome"}, com a compra, as parcelas e a comissão do pacote. Os totais não mudam.`
        : `Escolha em qual ficha a compra (leilão, parcelas e comissão) vai ficar. As outras ${filhos.length - 1} doadora(s) viram fichas individuais sem valores — a compra não é duplicada. Se alguma entrou por engano, você pode excluí-la antes.`, usos: [],
      botoes: filhos.slice(0, 8).map((f) => ({ label: um ? "Desfazer pacote" : `Compra fica em ${f.doadora || "doadora"}`, tone: "gold", onClick: () => desfazerPacote(pac, f.id) })) });
  };
  const atualizarSemAbrir = (d) => { flushNext.current = true; if (d.tipo === "prenhez" || d.tipo === "aspiracao") d = { ...d, nome: rotuloReprod(d) }; setDb((p) => ({ ...p, ativos: p.ativos.map((a) => (a.id === d.id ? d : a)) })); };

  const updateAtivo = (d) => { flushNext.current = true; if (d.tipo === "prenhez" || d.tipo === "aspiracao") d = { ...d, nome: rotuloReprod(d) }; setDb((p) => ({ ...p, ativos: p.ativos.map((a) => (a.id === d.id ? d : a)) })); setAberto(d); };

  /* botão "Nasceu": monta um novo animal já preenchido com genealogia + sociedade + origem */
  const montaNascimento = (src) => {
    const ehPren = src.tipo === "prenhez";
    return {
      id: uid(), tipo: "animal", origem: "nascimento",
      origemTipo: src.tipo, origemId: src.id, origemLabel: rotuloReprod(src),
      __fromOrigem: true,
      nome: "", registro: "", raca: src.raca || "Nelore",
      sexo: ehPren ? (src.sexagem || "") : "",       // vem da sexagem, quando informada
      nascimento: ehPren ? (src.dataParto || "") : "", status: "", ondeEsta: src.ondeEsta || "", criatorio: src.criatorio || "",
      // participação da SM herdada da origem (só o percentual: a compra e as parcelas continuam na origem)
      porcentagemComprada: participacaoAtual(src) > 0 ? participacaoAtual(src) : "", pctHerdadaDe: participacaoAtual(src) > 0 ? src.id : "",
      origemAnimal: src.tipo === "aspiracao" ? "Nascimento de aspiração" : "Nascimento de prenhez",
      // DADOS DE AQUISIÇÃO HERDADOS (informativos — não gera compra/parcelas; vazios se for produção própria):
      // a data de aquisição do animal é a data da COMPRA da prenhez (não o nascimento), vinda da prenhez ou do pacote.
      dataCompra: src.dataCompra || (pacoteDe(ativos, src) || {}).dataCompra || "",
      leilao: src.leilao || (pacoteDe(ativos, src) || {}).leilao || "",
      vendedor: src.vendedor || (pacoteDe(ativos, src) || {}).vendedor || "",
      // cadeia de rastreabilidade (vínculos reais, sem duplicar registros)
      aspiracaoOrigemId: src.aspiracaoOrigemId || (src.tipo === "aspiracao" ? src.id : ""),
      loteOrigemId: src.loteOrigemId || "", embriaoId: src.embriaoId || "",
      receptora: src.receptora || "",            // identificação da receptora (NÃO é a mãe genética)
      dataTE: src.dataTE || "", dataTEOrigem: src.dataTEOrigem || "",
      // genealogia herdada
      pai: src.pai || src.touro || "", mae: src.doadora || "",
      maeRegistro: src.regDoadora || "", paiRegistro: src.regPai || "",
      avoPaterno: src.avoPaterno || "", avoPaterna: src.avoPaterna || "",
      avoMaterno: src.avoMaterno || "", avoMaterna: src.avoMaterna || "",
      obsGen: src.obsGen || "",
      // sociedade transferida (informativa) — revisável antes de salvar
      socios: (src.socios || []).filter(Boolean).map((s) => ({ id: uid(), nome: s.nome, pct: s.pct, obs: s.obs || "" })),
      // sem financeiro duplicado: a compra continua na origem
      videos: [], historico: [], comissaoPct: 8, obs: src.obs || "",
    };
  };
  const nascer = (src) => { setAberto(null); setForm({ tipo: "animal", initial: montaNascimento(src) }); };

  /* aspiração → gera uma PRENHEZ vinculada (a aspiração continua existindo) */
  const gerarPrenhez = (asp) => {
    const nova = {
      id: uid(), tipo: "prenhez", origem: "aspiracao",
      origemId: asp.id, aspiracaoOrigemId: asp.id, origemLabel: rotuloReprod(asp), __fromOrigem: true, origemTipo: "aspiracao",
      doadora: asp.doadora || "", regDoadora: asp.regDoadora || "", pai: asp.pai || asp.touro || "",
      qtd: 1, status: "Aguardando confirmação", ondeEsta: asp.ondeEsta || "", criatorio: asp.criatorio || "",
      avoPaterno: asp.avoPaterno || "", avoPaterna: asp.avoPaterna || "", avoMaterno: asp.avoMaterno || "", avoMaterna: asp.avoMaterna || "",
      obsGen: asp.obsGen || "",
      socios: (asp.socios || []).filter(Boolean).map((s) => ({ id: uid(), nome: s.nome, pct: s.pct, obs: s.obs || "" })),
      videos: [], historico: [], comissaoPct: 8, obs: "",
    };
    setAberto(null);
    setForm({ tipo: "prenhez", initial: nova });
  };

  /* ---- Reprodução: transferência, diagnóstico, perda, nascimento e Banco de Embriões ----
     Cada ação grava na hora (flushNext), usa a mesma gravação do cadastro (aplicarNovoRegistro)
     e nunca copia valores financeiros: compra e parcelas ficam na ficha de origem. */
  const embrioes = useMemo(() => {
    const porId = {}; (ativos || []).forEach((x) => { if (x && x.id) porId[x.id] = x; });
    return (db.embrioes || []).map((u) => {
      const d = u && u.doadoraId ? porId[u.doadoraId] : null, t = u && u.touroId ? porId[u.touroId] : null;
      return d || t ? { ...u, ...(d ? { doadora: d.nome || u.doadora, regDoadora: d.registro || "" } : {}), ...(t ? { pai: t.nome || u.pai, regPai: t.registro || "" } : {}) } : u;
    });
  }, [db.embrioes, ativos]);
  // grava no próprio registro a situação calculada (aspirações e prenhezes), para ficar salva no banco e servir a relatórios
  useEffect(() => {
    if (!dataReady) return;
    const lista = db.ativos || [], mud = new Map();
    lista.forEach((a) => {
      if (!a || a.origem === "genealogia" || (a.tipo !== "aspiracao" && a.tipo !== "prenhez")) return;
      let txt, grupo;
      if (a.tipo === "aspiracao") { const D = dadosAsp(a, lista, embrioes); txt = D.st[0]; grupo = D.grupo; }
      else { const sp = statusPrenhez(a); grupo = sp.grupo; txt = /^Parto em|^Parto previsto hoje/.test(sp.txt) ? "Confirmada" : /^Parto atrasado/.test(sp.txt) ? "Parto atrasado" : sp.txt; }
      const inativo = !grupoAtivo(grupo);
      if (a.statusAuto !== txt || a.statusGrupo !== grupo || !!a.inativo !== inativo) mud.set(a.id, [txt, grupo, inativo]);
    });
    if (mud.size) setDb((p) => ({ ...p, ativos: (p.ativos || []).map((a) => {
      const m = a && mud.get(a.id); if (!m) return a;
      const [txt, grupo, inativo] = m, eraIn = !!a.inativo, conhecido = a.statusGrupo != null;
      const n = { ...a, statusAuto: txt, statusGrupo: grupo, inativo };
      if (inativo && !eraIn) { n.inativadoEm = today(); n.concluidoEm = today(); n.historico = [...(a.historico || []), { id: uid(), data: today(), tipo: grupo === "concluido" ? "Conclusão automática" : "Encerramento automático", desc: `${txt} — registro passou para ${grupo === "concluido" ? "os concluídos" : "os encerrados sem sucesso"} (dados preservados)`, responsavel: "Sistema" }]; }
      else if (inativo && eraIn && grupoSem(grupo) !== grupoSem(a.statusGrupo || "") && conhecido) n.historico = [...(a.historico || []), { id: uid(), data: today(), tipo: "Situação atualizada", desc: `${txt} — agora em ${GRUPO_TXT[grupo]}`, responsavel: "Sistema" }];
      if (!inativo && eraIn) { n.inativadoEm = ""; n.concluidoEm = ""; n.historico = [...(a.historico || []), { id: uid(), data: today(), tipo: "Reabertura automática", desc: `${txt} — conclusão revertida, registro voltou para os ativos`, responsavel: "Sistema" }]; }
      return n; }) }));
  }, [db.ativos, embrioes, dataReady]);
  const abertoAtual = aberto ? ((ativos || []).find((x) => x && x.id === aberto.id) || aberto) : null;   // ficha sempre com os dados mais recentes
  const quemReg = () => (profile && profile.nome) || "";
  const nomesAnimais = useMemo(() => (ativos || []).filter((x) => x && x.tipo === "animal" && x.nome).map((x) => x.nome), [ativos]);
  const genCompleta = (np) => { const sug = new Set(); fillArvore(np, "pat", np.pai, "", genIndex, sug, false); fillArvore(np, "mat", np.doadora, np.regDoadora, genIndex, sug, false); return np; };
  const proxCodLote = (lista) => "EMB-" + String((lista || []).reduce((m, l) => Math.max(m, parseInt(String((l && (l.loteCod || l.cod)) || "").replace(/\D/g, ""), 10) || 0), 0) + 1).padStart(4, "0");

  const registrarTransferencia = ({ asp, lote, n, datas, dataTE: te0, receptoras, criatorio, confirmada: conf0, dataConf }) => {
    // datas ligadas da tela (TE / diagnóstico / previsão, cada uma informada ou estimada); chamadas antigas continuam valendo
    const dts = datas || recalcDatas({ tipo: "prenhez", dataTE: te0 || today(), dataTEOrigem: "informada", ...(conf0 ? { dataConfirmacao: dataConf || te0, dataConfirmacaoOrigem: "informada" } : {}) });
    const dataTE = dts.dataTE || "";
    const confirmada = !!dts.dataConfirmacao;
    const diagInformado = confirmada && dts.dataConfirmacaoOrigem !== "estimada";
    flushNext.current = true;
    const quem = quemReg();
    const criatorioTE = nomeCanonico(localNames, criatorio);
    setDb((p) => {
      const lotes = p.embrioes || [];
      const L = lote ? lotes.find((x) => x && x.id === lote.id) : null;
      const us = L ? pegaEmbrioes(lotes, L, n) : [];
      if (L && us.length < n) return p;   // nunca usa mais embriões do que existem em estoque no lote
      const A = asp ? p.ativos.find((x) => x && x.id === asp.id) : (L && L.aspiracaoId ? p.ativos.find((x) => x && x.id === L.aspiracaoId) : null);
      const src = L || A;
      if (!src) return p;
      let st = p; const ids = [];
      for (let i = 0; i < n; i++) {
        const rec = (receptoras[i] || "").trim();
        let d = {
          id: uid(), tipo: "prenhez", origem: L ? "banco" : "aspiracao", origemTipo: L ? "banco" : "aspiracao",
          origemId: A ? A.id : "", aspiracaoOrigemId: A ? A.id : "", loteOrigemId: L ? grupoDe(L) : "", embriaoId: L ? us[i].id : "",
          origemLabel: A ? rotuloReprod(A) : `Embrião ${us[i].cod} (Banco de Embriões)`,
          doadora: src.doadora || "", regDoadora: src.regDoadora || "", pai: src.pai || src.touro || "", regPai: src.regPai || "",
          qtd: 1, status: confirmada ? "Confirmada" : "Aguardando confirmação", ...(confirmada ? { ...(diagInformado ? { diagnostico: "positivo", dataDiagnostico: dts.dataConfirmacao } : {}), dataConfirmacao: dts.dataConfirmacao, dataConfirmacaoOrigem: dts.dataConfirmacaoOrigem || "informada" } : {}), ondeEsta: criatorioTE || (A && A.ondeEsta) || (L && L.propriedade) || "", criatorio: (A && A.criatorio) || "",
          receptora: rec, dataTE, dataTEOrigem: dataTE ? dts.dataTEOrigem || "informada" : "", previsaoParto: dts.previsaoParto || "", previsaoPartoOrigem: dts.previsaoParto ? dts.previsaoPartoOrigem || "estimada" : "", responsavel: (A && A.responsavel) || "",
          avoPaterno: (A && A.avoPaterno) || "", avoPaterna: (A && A.avoPaterna) || "", avoMaterno: (A && A.avoMaterno) || "", avoMaterna: (A && A.avoMaterna) || "", obsGen: (A && A.obsGen) || "",
          socios: (src.socios || []).filter((x) => x && x.nome).map((x) => ({ id: uid(), nome: x.nome, pct: x.pct, obs: x.obs || "" })),
          videos: [], comissaoPct: 8, obs: "",
          historico: [{ id: uid(), data: dataTE || today(), tipo: "Transferência de embrião", desc: `TE${rec ? ` na receptora ${rec}` : ""}${L ? ` · embrião congelado ${us[i].cod}` : " · embrião fresco da aspiração"}${dts.dataTEOrigem === "estimada" ? " · data da TE estimada" : ""}${dts.previsaoParto ? ` · previsão de parto ${dataBR(dts.previsaoParto)} (${dts.previsaoPartoOrigem || "estimada"})` : ""}`, responsavel: quem }],
        };
        d = genCompleta(d);
        d = { ...d, nome: rotuloReprod(d) };
        d = { ...d, parcelasList: ensureParcelas(d) };
        st = aplicarNovoRegistro(st, d, quem, false, null);
        ids.push(d.id);
      }
      let embr = st.embrioes || lotes;
      if (L) {   // cada embrião usado recebe o seu próprio registro de uso, ligado à prenhez criada com ele
        const ag = new Date().toISOString(), gM = uid(), pos = new Map(us.map((u, i) => [u.id, i]));
        embr = embr.map((x) => { if (!pos.has(x.id)) return x; const i = pos.get(x.id), rec = (receptoras[i] || "").trim();
          return { ...x, movs: [...(x.movs || []), { id: uid(), grupo: gM, data: dataTE || today(), tipo: "uso", qtd: 1, ref: `TE${rec ? ` na receptora ${rec}` : ""}`, prenhezIds: [ids[i]], responsavel: quem, criadoEm: ag }] }; });
      }
      if (A) st = { ...st, ativos: st.ativos.map((x) => (x.id === A.id ? { ...x, historico: [...(x.historico || []), { id: uid(), data: dataTE || today(), tipo: "Transferência", desc: `${n} prenhez(es) criada(s)${L ? ` com embriões congelados (${us.map((u) => u.cod).join(", ")})` : ""}`, responsavel: quem }] } : x)) };
      return { ...st, embrioes: embr };
    });
    setRepro(null);
    setToast(`${n} prenhez(es) criada(s)${lote ? " com embriões do banco" : ""}. Status: ${confirmada ? "prenhez confirmada" : "aguardando diagnóstico"}.`);
  };
  const registrarDiagnostico = (p, { res, data, sexagem, prev, prevOrig }) => {
    if (res === "nao") {
      const semDiag = { ...p, dataConfirmacao: "" };
      const prevEst = prevEhEstimada(p) ? previsaoEstimada(semDiag) : p.previsaoParto || "";   // estimativa que vinha do diagnóstico some junto
      const np = { ...p, diagnostico: "", dataDiagnostico: "", dataConfirmacao: "", dataConfirmacaoOrigem: "", status: "Aguardando confirmação",
        previsaoParto: prevEst, previsaoPartoOrigem: prevEst ? origemPrev(p) : "",
        historico: [...(p.historico || []), { id: uid(), data: today(), tipo: "Diagnóstico", desc: "Diagnóstico removido: passa a constar como não informado", responsavel: quemReg() }] };
      setRepro(null); updateAtivo(recalcDatas(np)); setToast("Diagnóstico marcado como não informado."); return;
    }
    const pos = res === "positivo";
    const novaPrev = pos ? (prev || p.previsaoParto || "") : (p.previsaoParto || "");
    const novaOrig = pos ? (prev ? prevOrig || "informada" : origemPrev(p)) : origemPrev(p);
    const mudouPrev = pos && novaPrev && (novaPrev !== (p.previsaoParto || "") || novaOrig !== (p.previsaoPartoOrigem || ""));
    const np = { ...p, diagnostico: res, dataDiagnostico: data, status: pos ? "Confirmada" : "Não confirmada",
      dataConfirmacao: pos ? data : (p.dataConfirmacao || ""), dataConfirmacaoOrigem: pos ? "confirmada" : (p.dataConfirmacaoOrigem || ""), sexagem: pos ? sexagem : (p.sexagem || ""),
      previsaoParto: novaPrev, previsaoPartoOrigem: novaPrev ? novaOrig : "",
      historico: [...(p.historico || []), { id: uid(), data, tipo: "Diagnóstico", desc: (pos ? `Positivo${sexagem ? ` · sexagem: ${lc(sexagem)}` : ""}` : "Negativo (não confirmada)") + (mudouPrev ? ` · previsão de parto ${dataBR(novaPrev)} (${novaOrig})` : ""), responsavel: quemReg() }] };
    setRepro(null); updateAtivo(recalcDatas(np));
    setToast(pos ? "Diagnóstico positivo registrado." : "Diagnóstico negativo registrado. Prenhez encerrada sem nascimento.");
  };
  const registrarPerda = (p, { data, motivo, obs }) => {
    const perdas = qtdPerdas(p) + 1;
    const restam = Math.max(0, qtdTotal(p) - qtdConvertidos(p) - perdas);
    const np = { ...p, perdas, perda: { data, motivo, obs },
      status: restam === 0 && qtdConvertidos(p) === 0 ? "Perda gestacional" : p.status,
      arquivada: p.arquivada || (restam === 0 && qtdConvertidos(p) > 0),
      historico: [...(p.historico || []), { id: uid(), data, tipo: "Perda gestacional", desc: `${motivo}${obs ? ` · ${obs}` : ""}${qtdTotal(p) > 1 ? ` · restam ${restam} de ${qtdTotal(p)}` : ""}`, responsavel: quemReg() }] };
    setRepro(null); updateAtivo(np);
    setToast("Perda gestacional registrada.");
  };
  const registrarNascimento = (p, { nome, data, sexo, registro, pct }) => {
    if (qtdRest(p) < 1) return;   // a prenhez já teve todos os nascimentos registrados
    const base = montaNascimento(p), pc = num(pct);
    const d = { ...base, nome, nascimento: data, sexo, registro, porcentagemComprada: pc > 0 ? pc : "", pctHerdadaDe: pc > 0 && pc === num(base.porcentagemComprada) ? base.pctHerdadaDe : "" };
    setRepro(null); setAberto(null);
    salvar(d);   // mesma gravação do cadastro manual: genealogia, sociedade, origem e contador da prenhez
    setToast(`Animal ${nome} cadastrado a partir da prenhez.`);
  };
  /* ---- vínculos retroativos e conclusão manual ---- */
  const histE = (tipo, desc, refId) => ({ id: uid(), data: today(), tipo, desc, responsavel: quemReg(), ...(refId ? { refId } : {}) });
  const vincularAnimalPrenhez = ({ pid, anId, completarGen, copiarSocios, herdarPct }) => {
    const p0 = (ativos || []).find((x) => x && x.id === pid), an0 = (ativos || []).find((x) => x && x.id === anId);
    if (!p0 || !an0 || conferirVinculoAnimal(p0, an0, ativos).bloq.length) { setToast("Não foi possível vincular: confira os dados."); return; }
    flushNext.current = true;
    setDb((st) => {
      const p = st.ativos.find((x) => x && x.id === pid), an = st.ativos.find((x) => x && x.id === anId);
      if (!p || !an || conferirVinculoAnimal(p, an, st.ativos).bloq.length) return st;
      const conv = qtdConvertidos(p) + 1, pai = p.pai || p.touro || "", aspId = origemDe(p);
      const gen = completarGen ? { mae: an.mae || p.doadora || "", maeRegistro: an.maeRegistro || p.regDoadora || "", pai: an.pai || pai,
        avoPaterno: an.avoPaterno || p.avoPaterno || "", avoPaterna: an.avoPaterna || p.avoPaterna || "", avoMaterno: an.avoMaterno || p.avoMaterno || "", avoMaterna: an.avoMaterna || p.avoMaterna || "" } : {};
      const soc = copiarSocios && !sociedadeTxt(an.socios) ? { socios: (p.socios || []).filter((x) => x && x.nome).map((x) => ({ id: uid(), nome: x.nome, pct: x.pct, obs: x.obs || "" })) } : {};
      const pc = herdarPct && participacaoAtual(an) <= 0 && participacaoAtual(p) > 0 ? { porcentagemComprada: participacaoAtual(p), pctHerdadaDe: p.id } : {};
      const nAn = { ...an, ...gen, ...soc, ...pc, origemTipo: "prenhez", origemId: p.id, origemLabel: rotuloReprod(p), origemVinculadaEm: today(),
        historico: [...(an.historico || []), histE("Origem", `Vinculado como nascido de ${rotuloReprod(p)} (cadastro existente mantido)${completarGen ? " · genealogia vazia completada" : ""}${soc.socios ? " · sociedade copiada da prenhez" : ""}${pc.porcentagemComprada ? ` · participação da SM ${pctTxt(pc.porcentagemComprada)}` : ""}`, p.id)] };
      const nP = { ...p, convertidos: conv, arquivada: conv + qtdPerdas(p) >= qtdTotal(p), animaisIds: [...(p.animaisIds || []), an.id],
        ...(!p.dataParto && an.nascimento ? { dataParto: an.nascimento, dataPartoDoAnimal: true } : {}),
        historico: [...(p.historico || []), histE("Nascimento", `Vinculado ao animal ${an.nome}, já cadastrado${an.nascimento ? ` (nascido em ${dataBR(an.nascimento)})` : ""}`, an.id)] };
      return { ...st, ativos: st.ativos.map((x) => (!x ? x : x.id === an.id ? nAn : x.id === p.id ? nP
        : aspId && x.id === aspId ? { ...x, historico: [...(x.historico || []), histE("Nascimento", `${an.nome} vinculado como nascido da prenhez${p.receptora ? ` da receptora ${p.receptora}` : ""}`, an.id)] } : x)) };
    });
    setRepro(null);
    setToast(`${an0.nome} vinculado à prenhez. Prenhez concluída.`);
  };
  const desfazerOrigem = (an) => setConfirmar({
    titulo: "Desfazer vínculo de origem?",
    mensagem: `${an.nome} deixa de constar como nascido de ${an.origemLabel || "sua origem"}. O cadastro do animal é mantido e a prenhez volta a aguardar o nascimento. Valores e parcelas não são alterados.`, usos: [],
    botoes: [{ label: "Desfazer vínculo", tone: "danger", onClick: () => {
      flushNext.current = true;
      setDb((st) => ({ ...st, ativos: st.ativos.map((x) => {
        if (!x) return x;
        if (x.id === an.id) { const { origemId, origemTipo, origemLabel, origemVinculadaEm, ...resto } = x; return { ...resto, historico: [...(x.historico || []), histE("Origem", `Vínculo com ${x.origemLabel || "a origem"} desfeito`)] }; }
        if (x.id === an.origemId) {
          const conv = Math.max(0, qtdConvertidos(x) - 1);
          return { ...x, convertidos: conv, arquivada: conv > 0 && conv + qtdPerdas(x) >= qtdTotal(x), animaisIds: (x.animaisIds || []).filter((i) => i !== an.id),
            ...(x.dataPartoDoAnimal && conv === 0 ? { dataParto: "", dataPartoDoAnimal: false } : {}),
            historico: [...(x.historico || []), histE("Nascimento", `Vínculo com o animal ${an.nome} desfeito`, an.id)] };
        }
        return x; }) }));
      setConfirmar(null); setToast("Vínculo de origem desfeito.");
    } }],
  });
  const vincularPrenhezAsp = ({ pid, aspId }) => {
    flushNext.current = true;
    setDb((st) => {
      const p = st.ativos.find((x) => x && x.id === pid), A = st.ativos.find((x) => x && x.id === aspId);
      if (!p || !A || origemDe(p)) return st;
      return { ...st, ativos: st.ativos.map((x) => (!x ? x : x.id === p.id ? { ...x, origemId: A.id, aspiracaoOrigemId: A.id, origemTipo: "aspiracao", origemLabel: rotuloReprod(A),
        historico: [...(x.historico || []), histE("Origem", `Vinculada à ${rotuloReprod(A)}`, A.id)] }
        : x.id === A.id ? { ...x, historico: [...(x.historico || []), histE("Prenhez vinculada", `Prenhez ${p.receptora ? `da receptora ${p.receptora} ` : ""}vinculada a esta aspiração`, p.id)] } : x)) };
    });
    setRepro(null); setToast("Prenhez vinculada à aspiração.");
  };
  const desfazerAsp = (p) => { const A = (ativos || []).find((x) => x && x.id === origemDe(p)); setConfirmar({
    titulo: "Desfazer vínculo com a aspiração?", mensagem: `A prenhez deixa de constar como gerada de ${A ? rotuloReprod(A) : "sua aspiração"}. Nenhum registro é excluído.`, usos: [],
    botoes: [{ label: "Desfazer vínculo", tone: "danger", onClick: () => {
      flushNext.current = true;
      setDb((st) => ({ ...st, ativos: st.ativos.map((x) => {
        if (!x) return x;
        if (x.id === p.id) { const { origemId, aspiracaoOrigemId, origemTipo, origemLabel, ...resto } = x; return { ...resto, historico: [...(x.historico || []), histE("Origem", "Vínculo com a aspiração desfeito")] }; }
        if (A && x.id === A.id) return { ...x, historico: [...(x.historico || []), histE("Prenhez desvinculada", `Prenhez ${p.receptora ? `da receptora ${p.receptora} ` : ""}desvinculada`, p.id)] };
        return x; }) }));
      setConfirmar(null); setToast("Vínculo com a aspiração desfeito.");
    } }] }); };
  const concluirAsp = (a) => {
    const D = dadosAsp(a, ativos, embrioes);
    const pend = [D.E == null ? "resultado do laboratório não lançado" : "", D.disp ? `${D.disp} embrião(ões) fresco(s) sem destino registrado` : "",
      D.saldoBanco ? `${D.saldoBanco} embrião(ões) no Banco (continuam no estoque)` : "",
      D.ps.filter((x) => prenhezAtiva(x)).length ? `${D.ps.filter((x) => prenhezAtiva(x)).length} prenhez(es) ainda em andamento (continuam ativas)` : ""].filter(Boolean);
    setConfirmar({ titulo: "Concluir esta aspiração?",
      mensagem: pend.length ? `Ainda consta: ${pend.join("; ")}. Concluir não altera o Banco nem as prenhezes; a aspiração vai para as Concluídas (sai da contagem de ativas, com histórico preservado) e pode ser reaberta.` : "A aspiração vai para as Concluídas (sai da contagem de ativas, com histórico preservado) e pode ser reaberta depois.", usos: [],
      botoes: [{ label: "Concluir aspiração", tone: "gold", onClick: () => { updateAtivo({ ...a, mantidaAtiva: false, concluidaManual: { data: today(), por: quemReg() }, historico: [...(a.historico || []), histE("Conclusão", `Concluída manualmente${pend.length ? ` (constava: ${pend.join("; ")})` : ""}`)] }); setConfirmar(null); setToast("Aspiração concluída."); } }] });
  };
  const reabrirAsp = (a) => { const { concluidaManual, ...resto } = a; updateAtivo({ ...resto, mantidaAtiva: true, historico: [...(a.historico || []), histE("Reabertura", "Aspiração reaberta")] }); setToast("Aspiração reaberta."); };
  const acaoRepro = (tipo, a) => {
    if (tipo === "desvOrigem") return desfazerOrigem(a);
    if (tipo === "desvAsp") return desfazerAsp(a);
    if (tipo === "concluirAsp") return concluirAsp(a);
    if (tipo === "reabrirAsp") return reabrirAsp(a);
    if (tipo === "nascVinc") return setRepro({ tipo: "nasc", alvo: a, modo: "existente" });
    if (tipo === "banco") {
      // envio direto ao Banco de Embriões a partir da ficha (aspiração, doadora de pacote ou pacote inteiro)
      const pacId = ehPacote(a) ? a.id : a.pacoteId || "";
      const opcoes = pacId ? doPacote(ativos, pacId).filter((x) => x && x.tipo === "aspiracao").map((x) => x.id) : null;
      const aspId = ehPacote(a) ? (opcoes && opcoes.length === 1 ? opcoes[0] : "") : a.id;
      return setRepro({ tipo: "lote", envio: { aspId, opcoes, pacoteId: pacId, chave: uid() } });
    }
    setRepro({ tipo, alvo: a });
  };
  // campos que pertencem ao embrião individual e não são copiados entre embriões do mesmo lote
  const CAMPOS_PROPRIOS = ["id", "cod", "seq", "loteId", "loteCod", "movs", "arquivado", "criadoEm", "criadoPor", "migradoDe"];
  // grava no mesmo banco tudo o que o cadastro de embriões trouxe de novo (mesmas listas usadas por Animais, Compras e Leilões)
  const aplicaCadastros = (p, dados, plano, quem) => {
    let ativos = p.ativos || [];
    ((plano && plano.criar) || []).forEach((c) => {
      if (ativos.some((a) => a && a.id === c.id)) return;
      const st = stubAnimal(c.nome, quem);
      ativos = [...ativos, { ...st, id: c.id, registro: c.registro || "", sexo: c.sexo, categoria: c.categoria,
        historico: [{ id: uid(), data: today(), tipo: "Cadastro criado", desc: `Cadastrado pelo Banco de Embriões (${c.papel})`, responsavel: quem || "Sistema" }] }];
    });
    ((plano && plano.atualizar) || []).forEach((u) => {
      ativos = ativos.map((a) => (a && a.id === u.id ? { ...a, registro: u.registro, historico: [...(a.historico || []), { id: uid(), data: today(), tipo: "Registro atualizado",
        desc: u.antes ? `RGD alterado de ${u.antes} para ${u.registro} pelo Banco de Embriões` : `${rgdTxt(u.registro)} informado pelo Banco de Embriões`, responsavel: quem }] } : a));
    });
    const k = chaveNome;
    const jaLocal = (nm) => (p.locais || []).some((x) => k(x) === k(nm)) || (p.criatorios || []).some((c) => c && k(c.nome) === k(nm)) || ativos.some((a) => a && (k(a.ondeEsta) === k(nm) || k(a.criatorio) === k(nm)));
    let locais = p.locais || [];
    [dados.criatorioOrigem, dados.propriedade].forEach((nm) => { if (nm && !jaLocal(nm) && !locais.some((x) => k(x) === k(nm))) locais = [...locais, nm]; });
    let leiloes = p.leiloes || [], vendedores = p.vendedores || [], socios = p.socios || [];
    const lei = dados.origem === "compra" && dados.compra ? dados.compra.leilao : "", ven = dados.origem === "compra" && dados.compra ? dados.compra.vendedor : "";
    if (lei && !leiloes.some((l) => l && k(l.nome) === k(lei))) leiloes = [...leiloes, { id: uid(), nome: lei }];
    if (ven && !vendedores.some((v) => v && k(v.nome) === k(ven))) vendedores = [...vendedores, { id: uid(), nome: ven, tipo: "Outro", doc: "", tel: "", email: "", obs: "" }];
    if (dados.origem === "parceiro" && dados.parceiro && !socios.some((x) => x && k(x.nome) === k(dados.parceiro))) socios = [...socios, { id: uid(), nome: dados.parceiro, doc: "", tel: "", email: "", endereco: "", obs: "" }];
    return { ...p, ativos, locais, leiloes, vendedores, socios };
  };
  const salvarLote = (dados, qtd, opc) => {
    const plano = opc && opc.plano;
    flushNext.current = true;
    const quem = quemReg(), agora = new Date().toISOString();
    const limpo = { ...dados, socios: (dados.socios || []).filter((x) => x && (x.nome || "").trim()), partSM: dados.partSM === "" || dados.partSM == null ? "" : num(dados.partSM) };
    if (dados.id) {
      const todosDoLote = !!(opc && opc.todos);
      const campos = { ...limpo }; CAMPOS_PROPRIOS.forEach((k) => delete campos[k]);
      const gid = grupoDe(dados), gMov = uid();
      let n = 0;
      setDb((p0) => { const p = aplicaCadastros(p0, limpo, plano, quem); return { ...p, embrioes: (p.embrioes || []).map((l) => {
        if (!(l.id === dados.id || (todosDoLote && grupoDe(l) === gid))) return l;
        n += 1;
        const movs = [...(l.movs || [])];
        if ((l.local || "") !== (campos.local || "")) movs.push({ id: uid(), grupo: gMov, data: today(), tipo: "local", qtd: 0, ref: `${l.local || "sem local"} → ${campos.local || "sem local"}`, responsavel: quem, criadoEm: agora });
        return { ...l, ...campos, socios: (campos.socios || []).map((s) => ({ ...s })), movs };
      }) }; });
      setToast(todosDoLote ? "Embriões cadastrados juntos atualizados." : `Embrião ${dados.cod} atualizado.`);
    } else {
      const gid = uid(), gEnt = uid(), ids = [];
      for (let i = 0; i < qtd; i++) ids.push(uid());
      const envioId = (opc && opc.envioId) || "";
      // mesma tentativa de envio (duplo clique ou repetição): não cadastra de novo
      if (envioId && (db.embrioes || []).some((u) => u && u.envioId === envioId)) { setRepro(null); setToast("Estes embriões já foram enviados ao Banco de Embriões; nada foi duplicado."); return; }
      setDb((p0) => {
        if (envioId && (p0.embrioes || []).some((u) => u && u.envioId === envioId)) return p0;
        const p = aplicaCadastros(p0, limpo, plano, quem);
        const cod = proxCodLote(p.embrioes);
        const A = limpo.origem === "aspiracao" ? (p.ativos || []).find((x) => x && x.id === limpo.aspiracaoId) : null;
        // vindo do pré-cadastro (aspiração ainda não aprovada): guarda o pré-cadastro e a linha da doadora
        const vRef = limpo.origem === "aspiracao" && String(limpo.aspiracaoId || "").startsWith("pref:") ? String(limpo.aspiracaoId) : "";
        const [, vPref, vLinha] = vRef ? vRef.split(":") : [];
        const vincPref = vRef ? { prefichaId: vPref, prefLinha: vLinha || "", prefRef: vRef } : {};
        const ref = vRef ? `Congelamento da aspiração (pré-cadastro: ${limpo.doadora || "doadora"})` : A ? `Congelamento da aspiração (${A.nome})` : limpo.origem === "aspiracao" ? "Produção própria · aspiração" : limpo.origem === "compra" ? `Compra${limpo.compra && limpo.compra.leilao ? ` · ${limpo.compra.leilao}` : ""}`
          : limpo.origem === "parceiro" ? `Recebido de ${limpo.parceiro || "sócio ou parceiro"}` : limpo.origem === "outra" ? (limpo.origemDesc || "Outra origem") : "Estoque existente · inventário inicial";
        const campos = { ...limpo }; CAMPOS_PROPRIOS.forEach((k) => delete campos[k]);
        const novos = ids.map((id, i) => ({ ...campos, socios: campos.socios.map((s) => ({ ...s })), compra: campos.compra ? { ...campos.compra } : campos.compra,
          aspiracaoId: A ? A.id : "", pacoteId: A && A.pacoteId ? A.pacoteId : "", ...vincPref, ...(envioId ? { envioId } : {}),
          id, loteId: gid, loteCod: cod, seq: i + 1, cod: codEmb(cod, i + 1, qtd), arquivado: false, criadoEm: agora, criadoPor: quem,
          movs: [{ id: uid(), grupo: gEnt, data: limpo.dataCongelamento || today(), tipo: "entrada", qtd: 1, ref, responsavel: quem, criadoEm: agora }] }));
        const socios = [...(p.socios || [])];
        campos.socios.forEach((x) => { if (!socios.some((y) => y && lc(y.nome) === lc(x.nome))) socios.push({ id: uid(), nome: x.nome, doc: "", tel: "", email: "", endereco: "", obs: "" }); });
        const ativosN = A ? p.ativos.map((x) => (x.id === A.id ? { ...x, historico: [...(x.historico || []), { id: uid(), data: today(), tipo: "Banco de Embriões", desc: `${qtd} embrião(ões) congelado(s) · Banco de Embriões ${codEmb(cod, 1, qtd)}${qtd > 1 ? ` a ${codEmb(cod, qtd, qtd)}` : ""}${opc && opc.concluirAsp ? " · aspiração concluída no envio" : ""}`, responsavel: quem }], ...(opc && opc.concluirAsp && !x.concluidaManual ? { mantidaAtiva: false, concluidaManual: { data: today(), por: quem, via: "Banco de Embriões" } } : {}) } : x)) : p.ativos;
        return { ...p, ativos: ativosN, socios, embrioes: [...(p.embrioes || []), ...novos] };
      });
      // depois de cadastrar/enviar, abre o Banco de Embriões com os embriões novos selecionados
      setLoteSel(ids[0]); setView("embrioes");
      if (envioId) setAberto(null);
      if (envioId && String(limpo.aspiracaoId || "").startsWith("pref:")) setToast(`${qtd} embrião(ões) enviado(s) ao Banco de Embriões. Ao aprovar o pré-cadastro, eles ficam ligados à aspiração.`);
      else if (envioId) setToast(`${qtd} embrião(ões) enviado(s) ao Banco de Embriões e ligado(s) à aspiração.`);
      else setToast(`${qtd} embrião(ões) cadastrado(s), cada um com registro próprio.`);
    }
    setRepro(null);
  };
  const movimentarLote = (lote, { tipo, qtd, data, ref, sinal }) => {
    flushNext.current = true;
    const quem = quemReg(), agora = new Date().toISOString(), gMov = uid();
    const acrescenta = tipo === "entrada" || (tipo === "ajuste" && sinal > 0);
    const novosIds = acrescenta ? Array.from({ length: qtd }, () => uid()) : [];
    setDb((p) => {
      const lista = p.embrioes || [];
      const L = lista.find((x) => x && x.id === lote.id);
      if (!L) return p;
      const mov = (extra) => { const m = { id: uid(), grupo: gMov, data, tipo, qtd: 1, ref, responsavel: quem, criadoEm: agora, ...extra }; if (tipo === "ajuste") m.sinal = sinal; return m; };
      if (acrescenta) {
        // novos embriões individuais no mesmo lote, com os mesmos dados
        const gid = grupoDe(L), g = doGrupo(lista, gid), maxSeq = g.reduce((m, x) => Math.max(m, x.seq || 0), 0), total = maxSeq + qtd, cod = codLote(L);
        const campos = { ...L }; CAMPOS_PROPRIOS.forEach((k) => delete campos[k]);
        const novos = novosIds.map((id, i) => ({ ...campos, socios: (L.socios || []).map((s) => ({ ...s })), id, loteId: gid, loteCod: cod, seq: maxSeq + i + 1, cod: codEmb(cod, maxSeq + i + 1, total), arquivado: false, criadoEm: agora, criadoPor: quem, movs: [mov()] }));
        return { ...p, embrioes: [...lista, ...novos] };
      }
      const us = pegaEmbrioes(lista, L, qtd);
      if (us.length < qtd) return p;   // nenhuma saída maior que o estoque do lote
      const ids = new Set(us.map((u) => u.id));
      return { ...p, embrioes: lista.map((x) => (ids.has(x.id) ? { ...x, movs: [...(x.movs || []), mov()] } : x)) };
    });
    if (novosIds.length) setLoteSel(novosIds[0]);
    setRepro(null);
    setToast(acrescenta ? `${qtd} embrião(ões) cadastrado(s) com os mesmos dados.` : `${(MOV_TIPOS[tipo] || ["Movimentação"])[0]} registrada: ${qtd} embrião(ões).`);
  };
  const acaoBanco = (acao, lote, extra) => {
    if (acao === "novoLote") setRepro({ tipo: "lote" });
    else if (acao === "editarLote") setRepro({ tipo: "lote", lote });
    else if (acao === "mov") setRepro({ tipo: "mov", lote, mov: extra });
    else if (acao === "usar") setRepro({ tipo: "transf", lote });
    else if (acao === "arquivar") { flushNext.current = true; setDb((p) => ({ ...p, embrioes: (p.embrioes || []).map((l) => (l.id === lote.id ? { ...l, arquivado: !l.arquivado } : l)) })); setToast(lote.arquivado ? "Embrião desarquivado." : "Embrião arquivado. Ele continua em “Arquivados”."); }
  };
  const irLote = (id) => {   // aceita o id de um embrião ou de um lote (abre o primeiro embrião em estoque)
    const alvo = embrioes.find((x) => x && x.id === id) || (() => { const g = doGrupo(embrioes, id); return g.find(noEstoque) || g[0]; })();
    setAberto(null); setLoteSel(alvo ? alvo.id : id); setView("embrioes");
  };
  // saldo dos lotes ligados a cada doadora (para o card do animal)
  const embDoadora = {};
  embrioes.forEach((l) => { if (!l || !l.doadoraId) return; const e = embDoadora[l.doadoraId] || (embDoadora[l.doadoraId] = { saldo: 0, lotes: [] }); e.lotes.push(l); if (!l.arquivado) e.saldo += saldoLote(l); });
  const verEmbrioesDoadora = (a) => {
    const ls = (embDoadora[a.id] || { lotes: [] }).lotes;
    const prim = ls.find((l) => !l.arquivado && saldoLote(l) > 0) || ls[0];
    setAberto(null); setView("embrioes"); setLoteSel(prim ? prim.id : null);
    setTimeout(() => setBancoDoadora({ id: a.id, nome: a.nome }), 0);
  };
  const excluirLote = (u) => {
    if ((u.movs || []).some((m) => m && m.tipo === "uso") || (db.ativos || []).some((p) => p && p.embriaoId === u.id)) return;   // já usado em TE: só arquivar
    flushNext.current = true;
    const quem = quemReg();
    setDb((p) => ({ ...p,
      embrioes: (p.embrioes || []).filter((l) => l.id !== u.id),
      ativos: u.aspiracaoId ? (p.ativos || []).map((x) => (x && x.id === u.aspiracaoId ? { ...x, historico: [...(x.historico || []), { id: uid(), data: today(), tipo: "Banco de Embriões", desc: `Embrião ${u.cod} excluído do Banco de Embriões`, responsavel: quem }] } : x)) : p.ativos }));
    setRepro(null); setLoteSel(null);
    setToast(`Embrião ${u.cod} excluído.`);
  };

  // excluir = mover para a LIXEIRA (exclusão lógica). O animal sai das listagens,
  // mas é guardado inteiro (genealogia, sociedade, participação, compras, vendas,
  // parcelas, históricos) para poder ser restaurado. Não apaga nada de outros animais.
  const excluir = (id) => {
    flushNext.current = true;
    setDb((p) => {
      const alvo = (p.ativos || []).find((a) => a && a.id === id);
      if (!alvo) return p;
      const marca = { __deletedAt: new Date().toISOString(), __deletedBy: (profile && profile.nome) || "" };
      // pacote: as fichas das doadoras vão junto para a lixeira (cada uma pode ser restaurada)
      const ids = new Set([id, ...(ehPacote(alvo) ? doPacote(p.ativos, id).map((x) => x.id) : [])]);
      const regs = p.ativos.filter((a) => a && ids.has(a.id)).map((a) => ({ ...a, ...marca }));
      return { ...p, ativos: p.ativos.filter((a) => !ids.has(a.id)), lixeira: [...(p.lixeira || []), ...regs] };
    });
    setAberto(null);
  };
  // restaurar da lixeira: volta ao sistema com as informações preservadas
  const restaurarAnimal = (id) => {
    flushNext.current = true;
    setDb((p) => {
      const reg = (p.lixeira || []).find((a) => a && a.id === id);
      if (!reg) return p;
      const limpo = { ...reg }; delete limpo.__deletedAt; delete limpo.__deletedBy;
      return { ...p, lixeira: (p.lixeira || []).filter((a) => a.id !== id), ativos: [...(p.ativos || []), limpo] };
    });
  };
  // exclusão permanente: só manual, com confirmação específica (nunca automática)
  const excluirDefinitivo = (id) => setConfirmar({
    titulo: "Excluir definitivamente?",
    mensagem: "Este animal será removido em definitivo da lixeira e NÃO poderá mais ser recuperado pelo sistema. Esta ação não pode ser desfeita.",
    usos: [],
    botoes: [{ label: "Excluir para sempre", tone: "danger", onClick: () => { flushNext.current = true; setDb((p) => ({ ...p, lixeira: (p.lixeira || []).filter((a) => a.id !== id) })); setConfirmar(null); } }],
  });


  const [confirmar, setConfirmar] = useState(null);
  const [verArquivados, setVerArquivados] = useState(false);
  // onde um sócio é usado (por nome, para não quebrar histórico)
  const usosSocio = (s) => {
    const nome = s.nome; const set = new Map();
    reais.forEach((a) => {
      const naSoc = (a.socios || []).some((x) => x && lc(x.nome) === lc(nome)) || (a.sociedadeAtual || []).some((x) => x && lc(x.nome) === lc(nome));
      const naVenda = vendasDo(a).some((v) => lc(v.comprador) === lc(nome) || (v.linhas || []).some((l) => lc(l.vendedor) === lc(nome) || lc(l.comprador) === lc(nome)));
      if (naSoc || naVenda) set.set(a.id, a.nome);
    });
    return [...set.values()];
  };
  const usosLeilao = (l) => reais.filter((a) => lc(a.leilao || "") === lc(l.nome)).map((a) => a.nome);

  const excluirSocio = (s) => {
    const usos = usosSocio(s); const botoes = [];
    if (usos.length) {
      botoes.push({ label: "Arquivar", tone: "gold", onClick: () => { setDb((p) => ({ ...p, socios: (p.socios || []).map((x) => (x.id === s.id ? { ...x, arquivado: true } : x)) })); setConfirmar(null); } });
      botoes.push({ label: "Excluir mesmo assim", tone: "danger", onClick: () => { setDb((p) => ({ ...p, socios: (p.socios || []).filter((x) => x.id !== s.id) })); setConfirmar(null); } });
    } else {
      botoes.push({ label: "Excluir", tone: "danger", onClick: () => { setDb((p) => ({ ...p, socios: (p.socios || []).filter((x) => x.id !== s.id) })); setConfirmar(null); } });
    }
    setConfirmar({ titulo: `Excluir o sócio ${s.nome}?`, mensagem: usos.length ? `Este sócio está vinculado a ${usos.length} registro(s). Para preservar o histórico, recomendamos arquivar em vez de excluir (ele some das listas e do autocomplete, mas continua nos históricos).` : `Tem certeza de que deseja excluir o sócio ${s.nome}? Esta ação não pode ser desfeita.`, usos, botoes });
  };
  const excluirLeilao = (l) => {
    const usos = usosLeilao(l); const botoes = [];
    if (usos.length) {
      botoes.push({ label: "Arquivar", tone: "gold", onClick: () => { setDb((p) => ({ ...p, leiloes: (p.leiloes || []).map((x) => (x.id === l.id ? { ...x, arquivado: true } : x)) })); setConfirmar(null); } });
      botoes.push({ label: "Excluir mesmo assim", tone: "danger", onClick: () => { setDb((p) => ({ ...p, leiloes: (p.leiloes || []).filter((x) => x.id !== l.id) })); setConfirmar(null); } });
    } else {
      botoes.push({ label: "Excluir", tone: "danger", onClick: () => { setDb((p) => ({ ...p, leiloes: (p.leiloes || []).filter((x) => x.id !== l.id) })); setConfirmar(null); } });
    }
    setConfirmar({ titulo: `Excluir o leilão ${l.nome}?`, mensagem: usos.length ? `Este leilão está vinculado a ${usos.length} animal(is). Para preservar o histórico, recomendamos arquivar em vez de excluir.` : `Tem certeza de que deseja excluir o leilão ${l.nome}? Esta ação não pode ser desfeita.`, usos, botoes });
  };
  const restaurarSocio = (s) => setDb((p) => ({ ...p, socios: (p.socios || []).map((x) => (x.id === s.id ? { ...x, arquivado: false } : x)) }));
  const restaurarLeilao = (l) => setDb((p) => ({ ...p, leiloes: (p.leiloes || []).map((x) => (x.id === l.id ? { ...x, arquivado: false } : x)) }));
  const pedirExcluirAtivo = (a) => setConfirmar({
    titulo: `Excluir ${a.nome || "este registro"}?`,
    mensagem: ehPacote(a) ? `O pacote e as fichas das ${doPacote(ativos, a.id).length} doadora(s) vão para a Lixeira, de onde podem ser restaurados.` : "Tem certeza de que deseja excluir este registro? Esta ação não pode ser desfeita.",
    usos: [],
    botoes: [{ label: "Excluir", tone: "danger", onClick: () => { excluir(a.id); setConfirmar(null); } }],
  });
  const quickAnimal = (nm) => { nm = (nm ?? "").toString().replace(/\s+/g, " ").trim(); if (!nm) return; setDb((p) => (p.ativos.some((a) => a && a.tipo === "animal" && chaveNome(a.nome) === chaveNome(nm)) ? p : { ...p, ativos: [...p.ativos, stubAnimal(nm, profile && profile.nome)] })); };
  const quickLeilao = (nm) => { nm = (nm ?? "").toString().replace(/\s+/g, " ").trim(); if (!nm) return; setDb((p) => ((p.leiloes || []).some((l) => l && chaveNome(l.nome) === chaveNome(nm)) ? p : { ...p, leiloes: [...(p.leiloes || []), { id: uid(), nome: nm }] })); };
  const quickLocal = (nm) => { nm = (nm ?? "").toString().replace(/\s+/g, " ").trim(); if (!nm) return; setDb((p) => ((p.locais || []).some((l) => chaveNome(l) === chaveNome(nm)) ? p : { ...p, locais: [...(p.locais || []), nm] })); };
  const quickVendedor = (nm) => { nm = (nm ?? "").toString().replace(/\s+/g, " ").trim(); if (!nm) return; setDb((p) => ((p.vendedores || []).some((v) => v && chaveNome(v.nome) === chaveNome(nm)) ? p : { ...p, vendedores: [...(p.vendedores || []), { id: uid(), nome: nm, tipo: "Outro", doc: "", tel: "", email: "", obs: "" }] })); };
  const quickSocio = (nm) => { nm = (nm ?? "").toString().replace(/\s+/g, " ").trim(); if (!nm) return; setDb((p) => ((p.socios || []).some((s) => s && chaveNome(s.nome) === chaveNome(nm)) ? p : { ...p, socios: [...(p.socios || []), { id: uid(), nome: nm, doc: "", tel: "", email: "", endereco: "", obs: "" }] })); };

  // Criatórios parceiros
  const salvarCriatorio = (c) => setDb((p) => {
    const existe = (p.criatorios || []).some((x) => x.id === c.id);
    return { ...p, criatorios: existe ? (p.criatorios || []).map((x) => (x.id === c.id ? c : x)) : [...(p.criatorios || []), c] };
  });
  const excluirCriatorio = (c) => setConfirmar({ titulo: `Excluir o criatório ${c.nome}?`, mensagem: "O criatório sai da lista. Os animais/prenhezes vinculados a ele não são afetados (o vínculo é pelo nome nas fichas).", usos: [], botoes: [{ label: "Excluir", tone: "danger", onClick: () => { setDb((p) => ({ ...p, criatorios: (p.criatorios || []).filter((x) => x.id !== c.id) })); setConfirmar(null); } }] });
  const registrarContato = (criatorioId, contato) => setDb((p) => ({ ...p, criatorios: (p.criatorios || []).map((x) => (x.id === criatorioId ? { ...x, contatos: [...(x.contatos || []), contato] } : x)) }));

  const invTipo = useMemo(() => { const m = {}; reais.forEach((a) => { m[a.tipo] = (m[a.tipo] || 0) + finance(a).cota; }); return Object.entries(m).map(([name, value]) => ({ name, value })); }, [ativos]);

  // Acompanhamento reprodutivo: indicadores e pendências com dados reais
  const reprod = useMemo(() => {
    const todos = (ativos || []).filter((a) => a && a.origem !== "genealogia");
    const aspAndamento = todos.filter(aspAtiva);
    const prenhez = todos.filter(prenhezAtiva);
    const confirmadas = prenhez.filter((a) => ["conf", "parto"].includes(faseReprod(a).k));
    // histórico (não diminui quando o registro é concluído): aspirações realizadas, prenhezes geradas, nascimentos registrados
    const asps = todos.filter((a) => a.tipo === "aspiracao" && !ehPacote(a)), prens = todos.filter((a) => a.tipo === "prenhez" && !ehPacote(a));
    const hist = { aspRealizadas: asps.filter((a) => !lc(a.status).includes("cancel") && (a.statusGrupo ? a.statusGrupo !== "pendente" : (a.dataAspiracao || a.dataAsp || "") && (a.dataAspiracao || a.dataAsp) <= today())).length,
      aspConcluidas: asps.filter((a) => a.statusGrupo === "concluido" || a.concluidaManual).length,
      prenGeradas: prens.reduce((s, a) => s + (qtdZero(a) ? 0 : qtdTotal(a)), 0), prenConcluidas: prens.filter((a) => statusPrenhez(a).grupo === "concluido").length,
      nascimentos: prens.reduce((s, a) => s + qtdConvertidos(a), 0) + asps.reduce((s, a) => s + qtdConvertidos(a), 0) };
    const proximas = prenhez.filter((a) => { const n = alertaParto(a); return n === "30" || n === "15" || n === "7" || n === "hoje"; });
    const atrasadas = prenhez.filter((a) => alertaParto(a) === "atrasado");
    // nascimentos aguardando cadastro: status "Nascimento informado" ou fila explícita
    const aguardando = todos.filter((a) => a.tipo === "prenhez" && !a.arquivada && lc(a.status).includes("nascimento informado"));
    // pendências: parto atrasado > próximo > aspiração sem data realizada
    const pend = [];
    atrasadas.forEach((a) => pend.push({ id: "pa-" + a.id, prio: 1, tipo: "Parto atrasado", ref: a, data: a.previsaoParto, criatorio: a.criatorio || a.ondeEsta || "—", acao: "Confirmar parto ou atualizar previsão" }));
    proximas.forEach((a) => pend.push({ id: "pp-" + a.id, prio: 2, tipo: "Parto próximo", ref: a, data: a.previsaoParto, criatorio: a.criatorio || a.ondeEsta || "—", acao: "Acompanhar com o criatório" }));
    aguardando.forEach((a) => pend.push({ id: "ag-" + a.id, prio: 2, tipo: "Nascimento aguardando cadastro", ref: a, data: a.dataParto || "", criatorio: a.criatorio || a.ondeEsta || "—", acao: "Cadastrar o animal (botão Nasceu)" }));
    aspAndamento.filter((a) => !a.dataAspiracao).forEach((a) => pend.push({ id: "as-" + a.id, prio: 3, tipo: "Aspiração sem atualização", ref: a, data: "", criatorio: a.criatorio || a.ondeEsta || "—", acao: "Cobrar resultado do criatório" }));
    pend.sort((x, y) => x.prio - y.prio);
    return { aspAndamento, prenhez, confirmadas, proximas, atrasadas, aguardando, pendencias: pend, hist };
  }, [ativos]);
  // Idade do plantel: só animais com cadastro próprio, ativos (participação > 0), com nascimento válido
  const plantel = useMemo(() => {
    const animais = reais.filter((a) => a && a.tipo === "animal" && !a.arquivada && participacaoAtual(a) > 0);
    const comIdade = animais.map((a) => ({ a, meses: mesesDe(a.nascimento) })).filter((x) => x.meses != null && x.meses >= 0);
    const semData = animais.length - comIdade.length;
    const faixasDef = [["< 1 ano", 0, 12], ["1 a 2 anos", 12, 24], ["2 a 4 anos", 24, 48], ["4 a 6 anos", 48, 72], ["6 a 8 anos", 72, 96], ["+ 8 anos", 96, Infinity]];
    const faixas = faixasDef.map(([name, lo, hi]) => ({ name, value: comIdade.filter((x) => x.meses >= lo && x.meses < hi).length }));
    let mediaTxt = "—", media = null, novo = null, velho = null;
    if (comIdade.length) {
      media = comIdade.reduce((s, x) => s + x.meses, 0) / comIdade.length;
      const anos = Math.floor(media / 12), mes = Math.round(media - anos * 12);
      mediaTxt = anos > 0 ? `${anos} ${anos === 1 ? "ano" : "anos"}${mes ? ` e ${mes} ${mes === 1 ? "mês" : "meses"}` : ""}` : `${mes} ${mes === 1 ? "mês" : "meses"}`;
      const ord = comIdade.slice().sort((x, y) => x.meses - y.meses);
      novo = ord[0]; velho = ord[ord.length - 1];
    }
    return { total: comIdade.length, semData, faixas, mediaTxt, novo, velho };
  }, [ativos]);
  const PIE = ["#C6A15B", "#2F5D45", "#7A5230", "#9BB39F", "#E0C079", "#4A4A4A"];

  /* ===================== PAINEL — filtros e agregações ===================== */
  const dfMatch = (a) => {
    if (dfSocio && !((a.sociedadeAtual || a.socios || []).some((s) => s && lc(s.nome) === lc(dfSocio)))) return false;
    if (dfCriatorio && lc((a.ondeEsta || a.criatorio || "")) !== lc(dfCriatorio)) return false;
    if (dfSituacao !== "todos" && a.tipo === "animal") { const at = ehAtivo(a); if (dfSituacao === "ativos" && !at) return false; if (dfSituacao === "inativos" && at) return false; }
    return true;
  };
  const dfAtivo = dfSituacao !== "todos" || !!dfSocio || !!dfCriatorio;
  const fReais = useMemo(() => reais.filter(dfMatch), [ativos, dfSituacao, dfSocio, dfCriatorio]);
  const fAnimais = useMemo(() => fReais.filter((a) => a.tipo === "animal"), [fReais]);

  // listas para os seletores de filtro
  const sociosDash = useMemo(() => { const s = new Set(); reais.forEach((a) => (a.sociedadeAtual || a.socios || []).forEach((x) => x && x.nome && s.add(x.nome))); return [...s].sort((x, y) => lc(x).localeCompare(lc(y))); }, [ativos]);
  const criatoriosDash = useMemo(() => { const s = new Set(); reais.forEach((a) => { const c = (a.ondeEsta || a.criatorio || "").trim(); if (c) s.add(c); }); return [...s].sort((x, y) => lc(x).localeCompare(lc(y))); }, [ativos]);

  // KPIs financeiros (respeitam os filtros do painel)
  const fKpis = useMemo(() => { const acc = { total: 0, pago: 0, aberto: 0, patrimonio: 0, comPaga: 0, comPrev: 0, comPags: 0, comRegs: 0 }; fReais.forEach((a) => { const f = finance(a); acc.total += f.total; acc.pago += f.pago; acc.aberto += f.aberto; acc.patrimonio += f.totalEstimado;
    // comissões: soma do que a SM já pagou (parte da SM), pagamento a pagamento; parcial conta só o que foi pago
    acc.comPaga += f.comPaga; acc.comPrev += f.com.total; const n = comissaoQtdPag(a); acc.comPags += n; if (n) acc.comRegs += 1; }); return acc; }, [fReais]);

  // contagens do rebanho (sempre o total real, não dependem dos filtros)
  const nAtivos = useMemo(() => (ativos || []).filter((a) => a && a.tipo === "animal" && a.origem !== "genealogia" && !a.arquivada && ehAtivo(a)).length, [ativos]);
  const nInativos = useMemo(() => (ativos || []).filter((a) => a && a.tipo === "animal" && a.origem !== "genealogia" && !a.arquivada && !ehAtivo(a)).length, [ativos]);

  // investimentos da SM ASSOCIADOS a cada sócio (um animal com vários sócios aparece em cada — a soma entre sócios NÃO é o total)
  const porSocio = useMemo(() => {
    const m = new Map();
    fAnimais.forEach((a) => { const inv = finance(a).total; (a.sociedadeAtual || a.socios || []).filter(Boolean).forEach((s) => { if (!s.nome) return; if (!m.has(s.nome)) m.set(s.nome, { nome: s.nome, qtd: 0, invest: 0 }); const o = m.get(s.nome); o.qtd += 1; o.invest += inv; }); });
    return [...m.values()].sort((x, y) => y.invest - x.invest);
  }, [fAnimais]);

  // investimentos por criatório (campo único "Criatório responsável" = ondeEsta) — cada animal em um grupo só
  const porCriatorio = useMemo(() => {
    const m = new Map();
    fAnimais.forEach((a) => { const c = (a.ondeEsta || a.criatorio || "").trim() || "Sem criatório informado"; if (!m.has(c)) m.set(c, { nome: c, qtd: 0, invest: 0 }); const o = m.get(c); o.qtd += 1; o.invest += finance(a).total; });
    return [...m.values()].sort((x, y) => y.invest - x.invest);
  }, [fAnimais]);

  // distribuição por participação da SM (só animais ativos no conjunto filtrado)
  const porParticipacao = useMemo(() => {
    const faixas = [["100%", (p) => p >= 100], ["75–99%", (p) => p >= 75 && p < 100], ["50–74%", (p) => p >= 50 && p < 75], ["25–49%", (p) => p >= 25 && p < 50], ["1–24%", (p) => p >= 1 && p < 25]];
    const base = fAnimais.filter((a) => ehAtivo(a));
    return faixas.map(([name, fn]) => ({ name, value: base.filter((a) => fn(participacaoAtual(a))).length })).filter((x) => x.value > 0);
  }, [fAnimais]);

  // idade do plantel no conjunto filtrado
  const plantelF = useMemo(() => {
    const comIdade = fAnimais.filter((a) => participacaoAtual(a) > 0).map((a) => mesesDe(a.nascimento)).filter((m) => m != null && m >= 0);
    const faixasDef = [["< 1 ano", 0, 12], ["1 a 2", 12, 24], ["2 a 4", 24, 48], ["4 a 6", 48, 72], ["6 a 8", 72, 96], ["+ 8", 96, Infinity]];
    return faixasDef.map(([name, lo, hi]) => ({ name, key: "f" + lo, value: comIdade.filter((m) => m >= lo && m < hi).length })).filter((x) => x.value > 0);
  }, [fAnimais]);

  // evolução financeira (previsto x realizado) por mês, respeitando filtros e período
  const evolucao = useMemo(() => {
    const by = {};
    fReais.forEach((a) => { parcelasPorMes(a).forEach((mo) => { if (!mo.ym) return; if (!by[mo.ym]) by[mo.ym] = { ym: mo.ym, previsto: 0, pago: 0 }; by[mo.ym].previsto += num(mo.total); by[mo.ym].pago += num(mo.pago); }); });
    let arr = Object.values(by).sort((x, y) => x.ym.localeCompare(y.ym));
    const now = new Date();
    const ymNow = now.getFullYear() + "-" + String(now.getMonth() + 1).padStart(2, "0");
    if (dfPeriodo === "6m" || dfPeriodo === "12m") {
      const n = dfPeriodo === "6m" ? 6 : 12;
      const lim = new Date(now.getFullYear(), now.getMonth() - (n - 1), 1);
      const ymLim = lim.getFullYear() + "-" + String(lim.getMonth() + 1).padStart(2, "0");
      arr = arr.filter((x) => x.ym >= ymLim && x.ym <= ymNow);
    } else if (dfPeriodo === "ano") {
      arr = arr.filter((x) => x.ym.startsWith(String(now.getFullYear())));
    }
    return arr.map((x) => ({ ...x, mes: mesLabel(x.ym) }));
  }, [fReais, dfPeriodo]);

  // abre o gráfico em análise detalhada; os filtros começam iguais aos do Painel
  const cliqueGrafico = useRef(null);
  const abrirAnalise = (tipo, sel, el) => {
    const card = el || document.querySelector(`[data-an="${tipo}"]`);
    let origem = null;
    if (card) { const r = card.getBoundingClientRect(); origem = { left: r.left, top: r.top, width: r.width, height: r.height }; card.classList.add("card-foco"); }
    setAnalise({ tipo, alvo: tipo, origem, sel: sel ?? null, filtros: { sit: tipo === "participacao" ? "ativos" : dfSituacao, socio: dfSocio, criatorio: dfCriatorio, periodo: dfPeriodo } });
  };
  const fecharAnalise = () => { document.querySelectorAll(".card-foco").forEach((x) => x.classList.remove("card-foco")); setAnalise(null); };
  const areaGrafico = (tipo, rotulo) => ({
    className: "chart-clk", role: "button", tabIndex: 0, "aria-label": `Ampliar e analisar: ${rotulo}`, title: "Clique para ampliar e analisar",
    onClick: (e) => { const s = cliqueGrafico.current; cliqueGrafico.current = null; abrirAnalise(tipo, s, e.currentTarget.closest("[data-an]")); },
    onKeyDown: (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); abrirAnalise(tipo, null, e.currentTarget.closest("[data-an]")); } },
  });
  const botaoAnalise = (tipo) => <button type="button" className="exp-btn" onClick={(e) => abrirAnalise(tipo, null, e.currentTarget.closest("[data-an]"))} title="Ampliar e analisar"><Ico n="expandir" size={13} /><span>Analisar</span></button>;
  const limparFiltrosDash = () => { setDfSituacao("ativos"); setDfSocio(""); setDfCriatorio(""); setDfPeriodo("12m"); };

  const exportCSV = () => {
    const rows = [["Tipo", "Nome", "Status", "Cota (R$)", "Total estimado", "Pago", "Em aberto"]];
    visiveis.forEach((a) => { const f = finance(a); rows.push([a.tipo, a.nome, a.status || "", f.cota, f.totalEstimado, f.pago, f.aberto]); });
    const csv = rows.map((r) => r.map((c) => `"${String(c).replace(/"/g, '""')}"`).join(";")).join("\n");
    const blob = new Blob(["\uFEFF" + csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob); const el = document.createElement("a"); el.href = url; el.download = "relatorio-gado-elite.csv"; el.click(); URL.revokeObjectURL(url);
  };

  const qBusca = norm(busca).trim();
  const buscaGlobal = useMemo(() => {
    if (!qBusca) return null;
    const m = (a) => { try { return norm(JSON.stringify(a)).includes(qBusca); } catch (e) { return false; } };
    return {
      animal: (ativos || []).filter((a) => a && a.tipo === "animal" && !a.arquivada && a.origem !== "genealogia" && m(a)),
      prenhez: (ativos || []).filter((a) => a && a.tipo === "prenhez" && !a.arquivada && m(a)),
      aspiracao: (ativos || []).filter((a) => a && a.tipo === "aspiracao" && !a.arquivada && m(a)),
      socios: (db.socios || []).filter((s) => s && !s.arquivado && norm([s.nome, s.obs, s.doc, s.tel, s.email].join(" ")).includes(qBusca)),
      leiloes: (db.leiloes || []).filter((l) => l && !l.arquivado && norm(l.nome).includes(qBusca)),
    };
  }, [qBusca, ativos, db.socios, db.leiloes]);

  const nav = [["dashboard", "dashboard", "Painel"], ["animal", "animal", "Animais"], ["prenhez", "prenhez", "Prenhezes"], ["aspiracao", "aspiracao", "Aspirações"], ["embrioes", "embriao", "Banco de Embriões"],
    ["importar", "importar", "Importar"],
    ["pendencias", "pendencias", "Pendências"], ["criatorios", "criatorios", "Criatórios"], ["socios", "socios", "Sócios"], ["parcelas", "parcelas", "Parcelas"], ["leiloes", "leiloes", "Leilões"], ["relatorios", "relatorios", "Relatórios"], ["lixeira", "lixeira", "Lixeira"],
    ...(isAdmin ? [["usuarios", "usuarios", "Usuários"]] : []),
    ["recebimentos", "recebimentos", "Recebimentos"]]; // área separada (public/recebimentos), mesmo login
  // agrupamento do menu (só apresentação — as mesmas telas de sempre)
  const NAV_GRUPOS = [["", ["dashboard"]], ["Plantel", ["animal", "prenhez", "aspiracao", "embrioes", "criatorios"]], ["Patrimônio", ["parcelas", "socios", "leiloes"]],
    ["Operação", ["pendencias", "importar", "relatorios"]], ["Vendas", ["recebimentos"]], ["Sistema", ["lixeira", "usuarios"]]];
  const nLixeira = (db.lixeira || []).length;
  const saldoBancoTotal = embrioes.filter((l) => l && !l.arquivado).reduce((s, l) => s + saldoLote(l), 0);
  const nImport = (db.prefichas || []).filter((x) => x && x.estado !== "aprovado" && x.estado !== "rejeitado").length;

  if (!authReady) return <AuthShell><div className="auth-load"><span className="load-ring" />Carregando…</div></AuthShell>;
  if (recovering && session) return <NovaSenha onDone={() => setRecovering(false)} />;
  if (!session) return <Auth />;
  if (!profileLoaded) return <AuthShell><div className="auth-load"><span className="load-ring" />Carregando seu perfil…</div></AuthShell>;
  if (!profile) return <Pendente bloqueado nome="" onLogout={logout} />;
  if (!profile.aprovado) return <Pendente nome={profile.nome} onLogout={logout} />;
  if (!dataReady) return <AuthShell><div className="auth-load"><span className="load-ring" />Carregando dados…</div></AuthShell>;

  const SAVE_INFO = {
    pending: { cls: "pend", txt: "Alterações pendentes", ic: "●" },
    saving: { cls: "saving", txt: "Salvando…", ic: "⟳" },
    saved: { cls: "ok", txt: "Salvo", ic: "✓" },
    error: { cls: "err", txt: "Erro ao salvar", ic: "⚠" },
    offline: { cls: "off", txt: "Sem conexão", ic: "⚠" },
  };
  const saveChip = (() => {
    const info = SAVE_INFO[saveStatus];
    if (!info) return null;
    const podeTentar = saveStatus === "error" || saveStatus === "offline";
    return (
      <span className={`save-chip ${info.cls}`} title={saveStatus === "error" ? "Se o erro continuar, saia e faça login novamente." : ""}>
        <span className="save-ic">{info.ic}</span>{info.txt}
        {podeTentar && <button className="save-retry" onClick={tentarSalvarAgora}>Tentar de novo</button>}
      </span>
    );
  })();

  return (
    <div className="app">
      <style>{CSS}</style>
      <div className="topbar"><button className="burger" onClick={() => setNavOpen((v) => !v)} aria-label="Abrir menu"><Ico n="menu" size={20} /></button><Logo small className="topbar-logo" /><div className="brand-mini">SM Agropecuária</div>{saveChip}</div>

      <aside className={`side ${navOpen ? "open" : ""}`}>
        <div className="brand"><Logo small className="side-logo" /><div className="brand-name">SM Agropecuária</div><div className="brand-sub">Nelore de elite</div></div>
        <nav>{NAV_GRUPOS.map(([g, keys]) => {
          const itens = nav.filter(([k]) => keys.includes(k));
          if (!itens.length) return null;
          return (
            <div className="nav-grp" key={g || "inicio"}>
              {g && <div className="nav-grp-t">{g}</div>}
              {itens.map(([k, ic, l]) => (
                <button key={k} className={`nav-item ${view === k ? "on" : ""}`} onClick={() => { if (k === "recebimentos") { window.location.href = "/recebimentos/"; return; } setView(k); setNavOpen(false); }}>
                  <span className="nav-ic"><Ico n={ic} /></span>{l}{["animal", "prenhez", "aspiracao"].includes(k) && <span className="nav-count">{count(k)}</span>}{k === "embrioes" && saldoBancoTotal > 0 && <span className="nav-count">{saldoBancoTotal}</span>}{k === "lixeira" && nLixeira > 0 && <span className="nav-count">{nLixeira}</span>}{k === "importar" && nImport > 0 && <span className="nav-count">{nImport}</span>}</button>
              ))}
            </div>
          );
        })}</nav>
        <div className="side-foot">
          <div className="user-box"><div className="user-av">{((profile.nome || profile.email || "?").trim()[0] || "?").toUpperCase()}</div><div><div className="user-name">{profile.nome || profile.email}</div><div className="user-role">{profile.role}</div></div></div>
          <button className="btn btn-ghost" onClick={logout}>Sair</button>
        </div>
      </aside>

      <main className="main">
        <header className="head">
          <div><div className="eyebrow">{(NAV_GRUPOS.find(([, ks]) => ks.includes(view)) || [""])[0] || "Gestão patrimonial"} · {new Date().toLocaleDateString("pt-BR", { day: "2-digit", month: "long", year: "numeric" })}</div><h1 className="serif">{nav.find((n) => n[0] === view)?.[2]}</h1></div>
          <div className="head-tools">
            <span className="save-chip-desk">{saveChip}</span>
            <input className="search" placeholder="Buscar animal, prenhez, sócio, leilão…" value={busca} onChange={(e) => setBusca(e.target.value)} />
            {!soSocio && <button className="btn btn-gold" onClick={() => setNovo(true)}>+ Novo cadastro</button>}
          </div>
        </header>

        {view === "dashboard" && qBusca && buscaGlobal && (() => {
          const total = buscaGlobal.animal.length + buscaGlobal.prenhez.length + buscaGlobal.aspiracao.length + buscaGlobal.socios.length + buscaGlobal.leiloes.length;
          const grupo = (titulo, itens, render) => itens.length > 0 && (
            <div className="busca-grupo"><div className="busca-cat">{titulo} ({itens.length})</div><div className="socio-parts">{itens.map(render)}</div></div>
          );
          return (
            <section className="wrap">
              <div className="card">
                <div className="card-h">Resultados para “{busca}” — {total} encontrado(s)</div>
                {total === 0 && <p className="muted small">Nada encontrado. Tente outro termo.</p>}
                {grupo("Animais", buscaGlobal.animal, (a) => <span className="tag" key={a.id} onClick={() => setAberto(a)}>{a.nome}</span>)}
                {grupo("Prenhezes", buscaGlobal.prenhez, (a) => <span className="tag" key={a.id} onClick={() => setAberto(a)}>{a.nome}</span>)}
                {grupo("Aspirações", buscaGlobal.aspiracao, (a) => <span className="tag" key={a.id} onClick={() => setAberto(a)}>{a.nome}</span>)}
                {grupo("Sócios", buscaGlobal.socios, (s) => <span className="tag" key={s.id} onClick={() => setView("socios")}>{s.nome}</span>)}
                {grupo("Leilões", buscaGlobal.leiloes, (l) => <span className="tag" key={l.id} onClick={() => setView("leiloes")}>{l.nome}</span>)}
              </div>
            </section>
          );
        })()}

        {view === "dashboard" && !qBusca && (
          <section className="wrap dash">
            <div className="dash-head" style={{ justifyContent: "flex-end" }}>
              <button className="eye-btn" onClick={() => setPrivado((p) => !p)} title={privado ? "Mostrar valores" : "Ocultar valores"} aria-label={privado ? "Mostrar valores" : "Ocultar valores"}>
                {privado ? EYE_OFF : EYE_ON}<span>{privado ? "Mostrar valores" : "Ocultar valores"}</span>
              </button>
            </div>

            {/* ÁREA 1 — VISÃO GERAL (cartões financeiros) — clique abre os registros que compõem cada valor */}
            {(() => {
              const quit = fKpis.total > 0 ? Math.max(0, Math.min(1, fKpis.pago / fKpis.total)) : 0;
              const cartao = (tipo, rotulo) => ({ "data-an": tipo, role: "button", tabIndex: 0, title: `Ver os registros que compõem: ${rotulo}`, "aria-label": `${rotulo}: ver composição`,
                onClick: (e) => abrirAnalise(tipo, null, e.currentTarget), onKeyDown: (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); abrirAnalise(tipo, null, e.currentTarget); } } });
              return (
                <div className="fin-hero">
                  <div className="fh-card fh-main fh-clk" {...cartao("ind-patrimonio", "Patrimônio estimado")}>
                    <span className="fh-k">Patrimônio estimado</span>
                    <MoneyViva v={fKpis.patrimonio} money={money} className="fh-v" />
                    <span className="fh-d">{nAtivos} animais ativos · {count("prenhez")} prenhezes ativas · {count("aspiracao")} aspirações ativas</span>
                  </div>
                  <div className="fh-card fh-clk" {...cartao("ind-total", "Total investido")}>
                    <span className="fh-k">Total investido</span>
                    <MoneyViva v={fKpis.total} money={money} className="fh-v" />
                    <span className="fh-d">compra + custos + compras adicionais</span>
                  </div>
                  <div className="fh-card fh-clk" {...cartao("ind-pago", "Já pago")}>
                    <span className="fh-k">Já pago</span>
                    <MoneyViva v={fKpis.pago} money={money} className="fh-v pos" />
                    <span className="fh-bar" aria-hidden="true"><i style={{ width: `${(quit * 100).toFixed(1)}%` }} /></span>
                    <span className="fh-d">{Math.round(quit * 100)}% do investido</span>
                  </div>
                  <div className="fh-card fh-clk" {...cartao("ind-aberto", "Saldo a pagar")}>
                    <span className="fh-k">Saldo a pagar</span>
                    <MoneyViva v={fKpis.aberto} money={money} className="fh-v" />
                    <span className="fh-d">Este mês: {money(parcelasMes.total)} · {parcelasMes.pagas} de {parcelasMes.qtd} pagas</span>
                  </div>
                  <div className="fh-card fh-clk" {...cartao("ind-comissao", "Comissões pagas")}>
                    <span className="fh-k">Comissões pagas</span>
                    <MoneyViva v={fKpis.comPaga} money={money} className="fh-v" />
                    <span className="fh-d">{fKpis.comPags} pagamento(s) em {fKpis.comRegs} compra(s) · previsto {money(fKpis.comPrev)}</span>
                  </div>
                </div>
              );
            })()}
            <div className="kpi-row kpi-plantel">
              <KPI label="Animais ativos" value={<ContaViva v={nAtivos} />} icon={<Ico n="animal" size={15} />} onClick={() => { setFiltroSit("ativos"); setView("animal"); }} />
              <KPI label="Animais inativos" value={<ContaViva v={nInativos} />} icon={<Ico n="animal" size={15} />} onClick={() => { setFiltroSit("inativos"); setView("animal"); }} />
              <KPI label="Prenhezes ativas" value={<ContaViva v={count("prenhez")} />} icon={<Ico n="prenhez" size={15} />} onClick={() => setView("prenhez")} />
              <KPI label="Aspirações ativas" value={<ContaViva v={count("aspiracao")} />} icon={<Ico n="aspiracao" size={15} />} onClick={() => setView("aspiracao")} />
            </div>

            {/* FILTROS */}
            <div className="dash-filtros">
              <span className="df-tit">Filtros</span>
              <div className="seg-group sm">{[["todos", "Todos"], ["ativos", "Ativos"], ["inativos", "Inativos"]].map(([k, l]) => <button key={k} className={`seg ${dfSituacao === k ? "on" : ""}`} onClick={() => setDfSituacao(k)}>{l}</button>)}</div>
              <select className="df-sel" value={dfSocio} onChange={(e) => setDfSocio(e.target.value)}><option value="">Todos os sócios</option>{sociosDash.map((s) => <option key={s} value={s}>{s}</option>)}</select>
              <select className="df-sel" value={dfCriatorio} onChange={(e) => setDfCriatorio(e.target.value)}><option value="">Todos os criatórios</option>{criatoriosDash.map((c) => <option key={c} value={c}>{c}</option>)}</select>
              {dfAtivo && <button className="btn btn-mini" onClick={limparFiltrosDash}>Limpar filtros</button>}
              <span className="df-hint">afetam as seções Inteligência financeira e Composição do plantel</span>
            </div>

            {/* ÁREA 2 — INTELIGÊNCIA FINANCEIRA */}
            <div className="dash-sec-tit">Inteligência financeira</div>
            <div className="card card-exp" data-an="evolucao">
              <div className="card-h card-h-flex"><span>Evolução financeira</span>
                <span className="card-h-tools"><span className="seg-group sm">{[["6m", "6 meses"], ["12m", "12 meses"], ["ano", "Ano atual"], ["tudo", "Tudo"]].map(([k, l]) => <button key={k} className={`seg ${dfPeriodo === k ? "on" : ""}`} onClick={() => setDfPeriodo(k)}>{l}</button>)}</span>{botaoAnalise("evolucao")}</span>
              </div>
              {evolucao.length > 0 ? (
                <div {...areaGrafico("evolucao", "Evolução financeira")}>
                  <BarrasVivas dados={evolucao} series={[{ key: "previsto", ...SERIE_PREVISTO }, { key: "pago", ...SERIE_ESMERALDA }]} altura={250} xKey="mes" chave={(x) => x.ym}
                    onEscolher={(x) => { cliqueGrafico.current = x.ym; }} eixoValor={(v) => (privado ? "•••" : `${(v / 1000).toFixed(0)}k`)} yLargura={40} maxBarra={26}
                    legenda={(v) => (v === "previsto" ? "Previsto" : "Realizado")} dica="Clique para analisar o mês" animDur={700}
                    tip={(x) => [["Previsto", money(x.previsto), "#D9D4C7"], ["Realizado", money(x.pago), "#176B46"], ["Não pago", money(Math.max(0, x.previsto - x.pago))]]} />
                </div>
              ) : <p className="muted small">Nenhuma parcela no período selecionado.</p>}
              <p className="muted small" style={{ marginTop: 6 }}>Previsto = parcelas com vencimento no mês. Realizado = parcelas registradas como pagas.</p>
            </div>

            <div className="cols-2">
              <div className="card card-exp" data-an="socio"><div className="card-h"><span>Investimentos por sociedade</span>{botaoAnalise("socio")}</div>
                {porSocio.length > 0 ? (
                  <div {...areaGrafico("socio", "Investimentos por sociedade")}>
                    <BarrasVivas horizontal dados={porSocio.slice(0, 8)} series={[{ key: "invest", ...SERIE_ESMERALDA }]} altura={Math.max(150, Math.min(porSocio.length, 8) * 40)} xKey="nome" chave={(x) => x.nome}
                      onEscolher={(x) => { cliqueGrafico.current = x.nome; }} eixoValor={(v) => (privado ? "•••" : `${(v / 1000).toFixed(0)}k`)} yLargura={100} maxBarra={22}
                      rotulo={(x) => (privado ? "•••" : `${Math.round(x.invest / 1000).toLocaleString("pt-BR")} mil`)} dica="Clique para ver os animais" animDur={700}
                      tip={(x) => [["Investido", money(x.invest), "#176B46"], ["Animais", x.qtd]]} />
                  </div>
                ) : <p className="muted small">Nenhum sócio no conjunto filtrado.</p>}
                <p className="muted small" style={{ marginTop: 6 }}>Investimentos da SM <b>associados</b> a cada sócio. Um animal com vários sócios aparece em mais de um — a soma entre sócios não é o patrimônio total. Clique para analisar e ver os animais.</p>
              </div>
              <div className="card card-exp" data-an="criatorio"><div className="card-h"><span>Investimentos por criatório</span>{botaoAnalise("criatorio")}</div>
                {porCriatorio.length > 0 ? (
                  <div {...areaGrafico("criatorio", "Investimentos por criatório")}>
                    <BarrasVivas horizontal dados={porCriatorio.slice(0, 8)} series={[{ key: "invest", ...SERIE_SALVIA }]} altura={Math.max(150, Math.min(porCriatorio.length, 8) * 40)} xKey="nome" chave={(x) => x.nome}
                      onEscolher={(x) => { cliqueGrafico.current = x.nome; }} eixoValor={(v) => (privado ? "•••" : `${(v / 1000).toFixed(0)}k`)} yLargura={100} maxBarra={22}
                      rotulo={(x) => (privado ? "•••" : `${Math.round(x.invest / 1000).toLocaleString("pt-BR")} mil`)} dica="Clique para ver os animais" animDur={700}
                      tip={(x) => [["Investido", money(x.invest), "#7FA592"], ["Animais", x.qtd]]} />
                  </div>
                ) : <p className="muted small">Nenhum criatório no conjunto filtrado.</p>}
                <p className="muted small" style={{ marginTop: 6 }}>Cada animal entra em um criatório só (sem dupla contagem).</p>
              </div>
            </div>

            {/* ÁREA 3 — COMPOSIÇÃO DO PLANTEL */}
            <div className="dash-sec-tit">Composição do plantel</div>
            <div className="cols-2">
              <div className="card card-exp" data-an="idade"><div className="card-h"><span>Por faixa de idade</span>{botaoAnalise("idade")}</div>
                <div className="plantel-media">Idade média: <b>{plantel.mediaTxt}</b></div>
                {plantelF.length > 0 ? (() => { const tot = plantelF.reduce((s, x) => s + x.value, 0); return (
                  <div {...areaGrafico("idade", "Idade do plantel")}>
                    <BarrasVivas dados={plantelF} series={[{ key: "value", ...SERIE_ESMERALDA }]} altura={200} chave={(x) => x.key} contagem maxBarra={56} yLargura={30}
                      onEscolher={(x) => { cliqueGrafico.current = x.key; }} rotulo={(x) => x.value} dica="Clique para ver os animais da faixa" animDur={700}
                      tip={(x) => [["Animais", x.value, "#176B46"], ["Do plantel no gráfico", tot ? pctTxt((x.value / tot) * 100) : "—"]]} />
                  </div>); })() : <p className="muted small">Nenhum animal com data de nascimento válida.</p>}
              </div>
              <div className="card card-exp" data-an="participacao"><div className="card-h"><span>Por participação da SM</span>{botaoAnalise("participacao")}</div>
                {porParticipacao.length > 0 ? (() => { const tot = porParticipacao.reduce((s, x) => s + x.value, 0); return (
                  <div {...areaGrafico("participacao", "Participação da SM")}>
                    <BarrasVivas dados={porParticipacao} series={[{ key: "value", ...SERIE_OURO }]} altura={200} chave={(x) => x.name} contagem maxBarra={56} yLargura={30}
                      onEscolher={(x) => { cliqueGrafico.current = x.name; }} rotulo={(x) => x.value} dica="Clique para ver os animais da faixa" animDur={700}
                      tip={(x) => [["Animais", x.value, "#B89A5E"], ["Dos ativos no gráfico", tot ? pctTxt((x.value / tot) * 100) : "—"]]} />
                  </div>); })() : <p className="muted small">Nenhum animal ativo no conjunto filtrado.</p>}
              </div>
            </div>

            {/* ÁREA 4 — PENDÊNCIAS E ATENÇÃO */}
            <div className="dash-sec-tit">Pendências e atenção</div>
            <div className="cols-2">
              <div className="card"><div className="card-h">Próximas parcelas</div>
                <table className="tbl"><thead><tr><th>Ativo</th><th>Nº</th><th>Venc.</th><th>Valor</th></tr></thead>
                  <tbody>{proximas.map((p, i) => <tr key={i}><td>{p.ativoNome}</td><td>{p.numero}</td><td>{dataBR(p.venc)}</td><td>{money(p.valor)}</td></tr>)}
                    {proximas.length === 0 && <tr><td colSpan={4} className="muted">Nenhuma parcela em aberto.</td></tr>}</tbody></table></div>
              <div className="card"><div className="card-h">Acompanhamento reprodutivo</div>
                <div className="repro-kpis">
                  <button className="repro-kpi" onClick={() => setView("aspiracao")}><span>Aspirações ativas</span><b>{reprod.aspAndamento.length}</b></button>
                  <button className="repro-kpi" onClick={() => setView("prenhez")}><span>Prenhezes ativas</span><b>{reprod.prenhez.length}</b></button>
                  <button className="repro-kpi" onClick={() => setView("embrioes")}><span>Embriões disponíveis no Banco</span><b>{saldoBancoTotal}</b></button>
                  <button className="repro-kpi" onClick={() => setView("prenhez")}><span>Prenhezes confirmadas</span><b>{reprod.confirmadas.length}</b></button>
                  <button className="repro-kpi" onClick={() => setView("pendencias")}><span>Partos próximos</span><b className={reprod.proximas.length ? "gold" : ""}>{reprod.proximas.length}</b></button>
                  <button className="repro-kpi" onClick={() => setView("pendencias")}><span>Partos atrasados</span><b className={reprod.atrasadas.length ? "neg" : ""}>{reprod.atrasadas.length}</b></button>
                  <button className="repro-kpi" onClick={() => setView("prenhez")}><span>Nascimentos aguardando</span><b className={reprod.aguardando.length ? "gold" : ""}>{reprod.aguardando.length}</b></button>
                  <button className="repro-kpi" onClick={() => setView("pendencias")}><span>Pendências totais</span><b className={reprod.pendencias.length ? "gold" : ""}>{reprod.pendencias.length}</b></button>
                </div>
                <div className="repro-hist" title="Histórico: não diminui quando o registro é concluído"><span>Histórico</span><span><b>{reprod.hist.aspRealizadas}</b> aspirações realizadas ({reprod.hist.aspConcluidas} concluídas)</span><span><b>{reprod.hist.prenGeradas}</b> prenhezes geradas ({reprod.hist.prenConcluidas} concluídas)</span><span><b>{reprod.hist.nascimentos}</b> nascimentos registrados</span></div>
              </div>
            </div>

            {/* ÁREA 5 — ACESSOS RÁPIDOS */}
            <div className="dash-sec-tit">Acessos rápidos</div>
            <div className="dash-atalhos">
              {[["animal", "animal", "Animais"], ["prenhez", "prenhez", "Prenhezes"], ["aspiracao", "aspiracao", "Aspirações"], ["relatorios", "relatorios", "Relatórios"], ["criatorios", "criatorios", "Criatórios"], ["lixeira", "lixeira", "Lixeira"]].map(([k, ic, l]) => (
                <button key={k} className="dash-atalho" onClick={() => setView(k)}><span className="da-ic"><Ico n={ic} /></span>{l}</button>
              ))}
            </div>
          </section>
        )}

        {view === "prenhez" && <PaginaPrenhezes lista={visiveis} ativos={ativos} embrioes={embrioes} onAbrir={setAberto} onAgrupar={setAgrupar} />}
        {view === "aspiracao" && <PaginaAspiracoes lista={visiveis} ativos={ativos} embrioes={embrioes} onAbrir={setAberto} onAgrupar={setAgrupar} />}
        {view === "embrioes" && <PaginaBanco embrioes={embrioes} ativos={ativos} busca={busca} sel={loteSel} setSel={setLoteSel} onAcao={acaoBanco} onAbrir={setAberto} filtroDoadora={bancoDoadora} onLimparDoadora={() => setBancoDoadora(null)} aviso={avisoMig} onFecharAviso={() => setAvisoMig(null)} migracoes={db.migracoes} />}
        {view === "animal" && (() => {
          // conta ativos/inativos (só animais com cadastro próprio)
          const baseAnim = view === "animal" ? visiveis.filter((a) => a.tipo === "animal" && !a.arquivada && (showAncestrais || a.origem !== "genealogia")) : [];
          const nAtivos = baseAnim.filter(ehAtivo).length;
          const nInativos = baseAnim.filter((a) => a.origem !== "genealogia" && !ehAtivo(a)).length;
          const passaSit = (a) => view !== "animal" || filtroSit === "todos" || (filtroSit === "ativos" ? ehAtivo(a) : (a.origem !== "genealogia" && !ehAtivo(a)));
          return (
          <section className="wrap">
            {view === "animal" && (
              <div className="sit-bar">
                <div className="seg-group">
                  <button className={`seg ${filtroSit === "ativos" ? "on" : ""}`} onClick={() => setFiltroSit("ativos")}>Ativos ({nAtivos})</button>
                  <button className={`seg ${filtroSit === "inativos" ? "on" : ""}`} onClick={() => setFiltroSit("inativos")}>Inativos ({nInativos})</button>
                  <button className={`seg ${filtroSit === "todos" ? "on" : ""}`} onClick={() => setFiltroSit("todos")}>Todos ({nAtivos + nInativos})</button>
                </div>
                <label className="toggle"><input type="checkbox" checked={showAncestrais} onChange={(e) => setShowAncestrais(e.target.checked)} /> Mostrar ancestrais (genealogia)</label>
              </div>
            )}
            {view === "animal" && <PainelClones ativos={ativos} animalNames={animalNames} onVincular={vincularCloneItem} onRecusar={recusarClone} onAbrir={setAberto} />}
            <div className="cards-grid">
              {visiveis.filter((a) => a.tipo === view && !a.arquivada && (view !== "animal" || showAncestrais || a.origem !== "genealogia") && passaSit(a)).map((a) => {
                const f = finance(a);
                const ehAnimal = a.tipo === "animal";
                const part = ehAnimal ? participacaoAtual(a) : null;
                const sexoLbl = a.sexo ? (lc(a.sexo).startsWith("f") ? "Fêmea" : lc(a.sexo).startsWith("m") ? "Macho" : a.sexo) : "";
                return (
                  <div className="asset-card" key={a.id} onClick={() => setAberto(a)} onKeyDown={(e) => { if (e.key === "Enter") setAberto(a); }} tabIndex={0} role="button" aria-label={`Abrir ${a.nome}`}>
                    <MidiaAnimal a={a} chips={<>
                      {(a.categoria || (a.tipo !== "animal" && a.status)) && <span className="ac-chip">{a.categoria || a.status}</span>}
                      {sexoLbl && <span className="ac-chip ac-sx">{sexoLbl === "Fêmea" ? "♀ " : sexoLbl === "Macho" ? "♂ " : ""}{sexoLbl}</span>}
                    </>} />
                    <div className="ac-body">
                      <div className="asset-head">
                        <div className="asset-name">{a.nome || "—"}</div>
                        {a.origem === "genealogia" ? <Badge tone="gold">ancestral</Badge> : (ehAnimal && !ehAtivo(a)) ? <Badge tone="neg">inativo</Badge> : null}
                      </div>
                      <div className="ac-meta">{[a.registro && (/^s*rg/i.test(a.registro) ? a.registro : `RG ${a.registro}`), a.raca, ehAnimal ? sexoLbl : (a.doadora ? `Doadora ${a.doadora}` : "")].filter(Boolean).join(" · ") || "—"}</div>
                      {((a.tipo === "prenhez" || a.tipo === "aspiracao") || alertaParto(a) || a.origemLabel) && (
                        <div className="asset-tags">
                          {(a.tipo === "prenhez" || a.tipo === "aspiracao") && <span className="tag">restam {qtdRest(a)} de {qtdTotal(a)}</span>}
                          {alertaParto(a) === "atrasado" && <span className="tag tag-alerta">parto atrasado</span>}
                          {["hoje", "7", "15", "30"].includes(alertaParto(a)) && <span className="tag tag-proximo">parto em {diasAteParto(a)}d</span>}
                          {a.origemLabel && <span className="tag tag-video">origem: {a.origemLabel}</span>}
                        </div>
                      )}
                      {ehAnimal && a.origem !== "genealogia" && (
                        <div className="asset-part"><span>Participação SM</span><span className="ac-bar"><i style={{ width: `${Math.max(0, Math.min(100, num(part)))}%` }} /></span><b className={part <= 0 ? "neg" : ""}>{String(part).replace(".", ",")}%</b></div>
                      )}
                      {ehAnimal && embDoadora[a.id] && (
                        <button type="button" className="ac-emb" onClick={(e) => { e.stopPropagation(); verEmbrioesDoadora(a); }} onKeyDown={(e) => e.stopPropagation()} title="Ver os lotes no Banco de Embriões">
                          <i aria-hidden="true" />Embriões congelados: <b>{embDoadora[a.id].saldo}</b> {embDoadora[a.id].saldo === 1 ? "disponível" : "disponíveis"}</button>
                      )}
                      <div className="asset-fin">
                        <div><small>{ehAnimal ? "Valor patrimonial" : "Valor"}</small><MoneyBig v={f.totalEstimado || f.cota} money={money} /></div>
                        {f.vencidas.length > 0 ? <span className="ac-st ve">{f.vencidas.length} vencida{f.vencidas.length > 1 ? "s" : ""}</span> : f.aberto > 0 ? <span className="ac-st ab">Em dia</span> : <span className="ac-st ok">Quitado</span>}
                      </div>
                      <div className="ac-open">{f.aberto > 0 ? <>Em aberto <b>{money(f.aberto)}</b>{f.proxima ? ` · próxima ${dataBR(f.proxima)}` : ""}</> : "Sem saldo em aberto"}</div>
                    </div>

                  </div>
                );
              })}
              {visiveis.filter((a) => a.tipo === view && !a.arquivada && (view !== "animal" || showAncestrais || a.origem !== "genealogia") && passaSit(a)).length === 0 && (
                <div className="empty">Nenhum registro {view === "animal" && filtroSit !== "todos" ? `(${filtroSit})` : ""}. {soSocio ? "Você não participa de ativos deste tipo." : "Use “+ Novo cadastro”."}</div>
              )}
            </div>
          </section>
          );
        })()}

        {view === "socios" && (
          <section className="wrap">
            {(db.socios || []).some((s) => s && s.arquivado) && (
              <label className="toggle"><input type="checkbox" checked={verArquivados} onChange={(e) => setVerArquivados(e.target.checked)} /> Mostrar arquivados</label>
            )}
            <div className="cards-grid wide">
            {db.socios.filter((s) => verArquivados ? true : !s.arquivado).filter((s) => {
              if (!qBusca) return true;
              const parts = reais.filter((a) => (a.socios || []).some((x) => x.nome === s.nome));
              return norm([s.nome, s.obs, s.doc, s.tel, s.email, ...parts.map((a) => a.nome)].join(" ")).includes(qBusca);
            }).map((s) => {
              const parts = reais.filter((a) => (a.socios || []).some((x) => x.nome === s.nome));
              return (
                <div className={`card socio-card ${s.arquivado ? "arquivado" : ""}`} key={s.id}>
                  <div className="socio-top"><div className="avatar">{s.nome.slice(0, 1)}</div><div><div className="serif socio-name">{s.nome}{s.arquivado ? " · arquivado" : ""}</div><div className="muted small">{s.doc || "—"}</div></div></div>
                  <div className="socio-lines">
                    <div><span>Telefone</span><b>{s.tel || "—"}</b></div>
                    <div><span>E-mail</span><b>{s.email || "—"}</b></div>
                    <div><span>Ativos em que participa</span><b>{parts.length}</b></div>
                  </div>
                  <div className="socio-parts">{parts.map((a) => { const sc = a.socios.find((x) => x.nome === s.nome); return <span className="tag" key={a.id} onClick={() => setAberto(a)}>{a.nome} · {sc.pct}%</span>; })}</div>
                  {isAdmin && <div className="card-acts">{s.arquivado ? <button className="btn btn-mini" onClick={() => restaurarSocio(s)}>Restaurar</button> : <button className="btn-del" onClick={() => excluirSocio(s)} title="Excluir sócio"><Ico n="lixeira" size={14} />Excluir</button>}</div>}
                </div>
              );
            })}
          </div></section>
        )}

        {view === "parcelas" && (
          <section className="wrap">
            <div className="kpi-row">
              <KPI label="Vencidas" value={vencidas.length} tone="neg" sub={fmt(vencidas.reduce((s, p) => s + p.valor, 0))} />
              <KPI label="Em aberto" value={parcelas.filter((p) => p.status === "aberto").length} tone="amber" />
              <KPI label="Pagas" value={parcelas.filter((p) => p.status === "pago").length} tone="pos" />
              <KPI label="Total de parcelas" value={parcelas.length} />
            </div>
            <div className="card"><div className="card-h">Todas as parcelas</div>
              <div className="tbl-wrap"><table className="tbl">
                <thead><tr><th>Ativo</th><th>Tipo</th><th>Nº</th><th>Vencimento</th><th>Valor</th><th>Status</th></tr></thead>
                <tbody>{parcelas.slice().sort((a, b) => (a.venc || "").localeCompare(b.venc || "")).filter((p) => {
                  if (!qBusca) return true;
                  const a = ativos.find((x) => x.id === p.ativoId) || {};
                  return norm([p.ativoNome, p.tipo, a.leilao, a.vendedor, a.obs, p.venc, dataBR(p.venc), mesLabel((p.venc || "").slice(0, 7)), p.valor, p.origemLabel, p.obs].join(" ")).includes(qBusca);
                }).map((p, i) => (
                  <tr key={i} className={`clk ${p.status === "vencido" ? "row-late" : ""}`} onClick={() => setAberto(ativos.find((a) => a.id === p.ativoId))}>
                    <td>{p.ativoNome}</td><td>{p.tipo}</td><td>{p.numero}</td><td>{dataBR(p.venc)}</td><td>{fmt(p.valor)}</td><td><Badge tone={statusTone(p.status)}>{p.status}</Badge></td></tr>
                ))}</tbody></table></div></div>
          </section>
        )}

        {view === "leiloes" && (
          <section className="wrap">
            {(db.leiloes || []).some((l) => l && l.arquivado) && (
              <label className="toggle"><input type="checkbox" checked={verArquivados} onChange={(e) => setVerArquivados(e.target.checked)} /> Mostrar arquivados</label>
            )}
            <div className="cards-grid wide">
            {db.leiloes.filter((l) => verArquivados ? true : !l.arquivado).filter((l) => {
              if (!qBusca) return true;
              const comp = reais.filter((a) => (a.leilao || "") === l.nome);
              return norm([l.nome, ...comp.flatMap((a) => [a.nome, a.vendedor, a.obs])].join(" ")).includes(qBusca);
            }).map((l) => {
              const comp = reais.filter((a) => (a.leilao || "") === l.nome);
              const tot = comp.reduce((s, a) => s + finance(a).total, 0), pago = comp.reduce((s, a) => s + finance(a).pago, 0);
              return (
                <div className={`card ${l.arquivado ? "arquivado" : ""}`} key={l.id}><div className="card-h">{l.nome}{l.arquivado ? " · arquivado" : ""}</div>
                  <div className="socio-lines"><div><span>Ativos comprados</span><b>{comp.length}</b></div>
                    <div><span>Total comprado</span><b className="gold">{fmt(tot)}</b></div><div><span>Pago</span><b className="pos">{fmt(pago)}</b></div>
                    <div><span>Em aberto</span><b className="neg">{fmt(tot - pago)}</b></div></div>
                  <div className="socio-parts">{comp.map((a) => <span className="tag" key={a.id} onClick={() => setAberto(a)}>{a.nome}</span>)}
                    {comp.length === 0 && <span className="muted small">Sem ativos vinculados ainda.</span>}</div>
                  {isAdmin && <div className="card-acts">{l.arquivado ? <button className="btn btn-mini" onClick={() => restaurarLeilao(l)}>Restaurar</button> : <button className="btn-del" onClick={() => excluirLeilao(l)} title="Excluir leilão"><Ico n="lixeira" size={14} />Excluir</button>}</div>}
                </div>
              );
            })}
          </div></section>
        )}

        {view === "pendencias" && (
          <section className="wrap">
            <div className="card">
              <div className="card-h">Pendências da SM <span className="muted">({reprod.pendencias.length})</span></div>
              <p className="muted small" style={{ marginTop: -4 }}>Organizadas por prioridade. Calculadas pela previsão de parto e pelo status das prenhezes/aspirações. Clique para abrir o registro.</p>
              {reprod.pendencias.length === 0 ? (
                <p className="muted" style={{ marginTop: 10 }}>Nenhuma pendência no momento. 👍 Preencha a <b>previsão de parto</b> nas prenhezes para o acompanhamento funcionar.</p>
              ) : (
                <div className="tbl-wrap" style={{ marginTop: 10 }}><table className="tbl">
                  <thead><tr><th>Prioridade</th><th>Tipo</th><th>Registro</th><th>Criatório</th><th>Data ref.</th><th>Próxima ação</th></tr></thead>
                  <tbody>{reprod.pendencias.map((p) => (
                    <tr key={p.id} className="clk" onClick={() => setAberto(p.ref)}>
                      <td>{p.prio === 1 ? <Badge tone="neg">alta</Badge> : p.prio === 2 ? <Badge tone="gold">média</Badge> : <Badge tone="gold">baixa</Badge>}</td>
                      <td>{p.tipo}</td>
                      <td><b>{p.ref.nome || rotuloReprod(p.ref)}</b></td>
                      <td>{p.criatorio}</td>
                      <td>{p.data ? dataBR(p.data) : "—"}</td>
                      <td className="muted small">{p.acao}</td>
                    </tr>
                  ))}</tbody>
                </table></div>
              )}
            </div>
          </section>
        )}

        {view === "criatorios" && (
          <CriatoriosView criatorios={db.criatorios || []} ativos={ativos} embrioes={embrioes} socioNames={socioNames}
            onSalvar={salvarCriatorio} onExcluir={excluirCriatorio} onRegistrarContato={registrarContato} onAbrir={setAberto} />
        )}

        {view === "relatorios" && (
          <RelatoriosView lista={ativos} ativos={ativos} db={db} onRestaurar={(novo) => { setDb(normalizeDb(novo)); }} isAdmin={isAdmin} usuario={profile && profile.nome} />
        )}

        {view === "lixeira" && (
          <LixeiraView lixeira={db.lixeira || []} onRestaurar={restaurarAnimal} onExcluirDefinitivo={excluirDefinitivo} />
        )}

        {view === "importar" && (() => {
          const prefs = (db.prefichas || []).filter(Boolean);
          const pend = (x) => x.estado !== "aprovado" && x.estado !== "rejeitado";
          const vis = prefs.filter((x) => {
            if (impFiltro === "conferir") return x.status === "conferir" && pend(x);
            if (impFiltro === "pronto") return x.status === "ok" && pend(x);
            if (impFiltro === "rejeitado") return x.estado === "rejeitado";
            return true;
          });
          const nConf = prefs.filter((x) => x.status === "conferir" && pend(x)).length;
          const nRej = prefs.filter((x) => x.estado === "rejeitado").length;
          const FILT = [["todos", "Todos"], ["conferir", "A conferir"], ["pronto", "Prontos"], ["rejeitado", "Rejeitados"]];
          return (
            <section className="wrap">
              <header className="head"><div><div className="eyebrow">Importação por Excel</div><h1 className="serif">Pré-cadastros</h1></div></header>
              <div className="card imp-upload">
                <div className="imp-up-ico">⇪</div>
                <div style={{ flex: 1, minWidth: 180 }}>
                  <div className="imp-up-tit serif">Enviar planilha (.xlsx)</div>
                  <div className="muted small">O sistema lê compras e aspirações da planilha e cria pré-cadastros para você conferir e aprovar um a um. Nada é salvo no sistema sem a sua aprovação.</div>
                </div>
                <label className="btn btn-gold" style={{ cursor: "pointer", whiteSpace: "nowrap" }}>Escolher arquivo
                  <input type="file" accept=".xlsx,.xls" style={{ display: "none" }} onChange={(e) => { const f = e.target.files && e.target.files[0]; importarExcel(f); e.target.value = ""; }} />
                </label>
              </div>
              {impResumo && impResumo.erro && <div className="aviso" style={{ marginBottom: 14 }}>{impResumo.erro}</div>}
              {impMsg && <div className="auth-ok" style={{ marginBottom: 14 }}>{impMsg}</div>}
              {impResumo && impResumo.pulados && impResumo.pulados.length > 0 && (
                <div className="aviso" style={{ marginBottom: 14 }}>Não importadas (cadastre manualmente se quiser): {impResumo.pulados.join(" · ")}</div>
              )}
              {prefs.length === 0 ? (
                <div className="empty">Nenhum pré-cadastro ainda. Envie uma planilha para começar.</div>
              ) : (<>
                <div className="kpi-row" style={{ marginBottom: 14 }}>
                  <div className="kpi"><div className="kpi-label">Pré-cadastros</div><div className="kpi-value">{prefs.length}</div></div>
                  <div className="kpi"><div className="kpi-label">A conferir</div><div className="kpi-value">{nConf}</div></div>
                  <div className="kpi"><div className="kpi-label">Rejeitados</div><div className="kpi-value">{nRej}</div></div>
                </div>
                <div className="imp-filtros">
                  {FILT.map(([k, l]) => <button key={k} className={`chip-opt ${impFiltro === k ? "on" : ""}`} onClick={() => setImpFiltro(k)}>{l}</button>)}
                  {nRej > 0 && <button className="btn btn-ghost btn-mini" style={{ marginLeft: "auto" }} onClick={limparImportados}>Limpar rejeitados</button>}
                </div>
                {vis.length === 0 ? <div className="empty">Nada neste filtro.</div> : vis.map((pref) => {
                  const d = pref.dados; const conf = pref.status === "conferir"; const rej = pref.estado === "rejeitado";
                  if (d && d.tipo === "pacote") {
                    const fp = finance(d); const ds = (d.doadoras || []).filter((x) => x && x.doadora);
                    return (
                      <div className={`card imp-card ${conf ? "imp-red" : ""} ${rej ? "imp-rej" : ""}`} key={pref.id}>
                        <div className="imp-top">
                          <div>
                            <span className="imp-badge pacote">{TIPO_PAC_TXT[d.subtipo] || "Pacote"}</span>
                            <div className="serif imp-nome">{ds.length} doadora(s)</div>
                            <div className="muted small">{ds.map((x) => x.doadora + (x.regDoadora ? ` (${x.regDoadora})` : "")).join(" · ")}</div>
                          </div>
                          {rej && <span className="imp-state">rejeitado</span>}
                        </div>
                        <div className="imp-meta">
                          <span>Leilão: <b>{d.leilao || "—"}</b></span>
                          <span>Lote(s): <b>{d.lote || "—"}</b></span>
                          <span>Data: <b>{dataBR(d.dataCompra)}</b></span>
                          <span>SM: <b>{d.porcentagemComprada !== "" && d.porcentagemComprada != null ? d.porcentagemComprada + "%" : "—"}</b></span>
                          <span>Parcela SM: <b>{d.valorParcela ? fmt(num(d.valorParcela)) : "—"}</b> × {d.parcelas || "—"}</span>
                          <span>Comissão: <b>{fmt(fp.com.total)}</b></span>
                        </div>
                        {embPref(pref.id)}
                        {conf ? <div className="imp-flag conf">⚠ Confira antes de aprovar — {pref.motivo}.</div>
                          : <div className="imp-flag ok">✓ Pacote completo. Ao aprovar, vira um único card com uma ficha por doadora.</div>}
                        <div className="imp-acts">
                          <button className="btn btn-ghost" onClick={() => setPacForm({ modo: "pref", initial: { ...d, __pref: pref.id } })}>Abrir / conferir</button>
                          {!rej && d.subtipo !== "prenhez" && <button className="btn btn-ghost" onClick={() => enviarBancoPref(pref)} title="Registrar no Banco de Embriões os embriões congelados de uma doadora deste pacote">Enviar ao Banco de Embriões</button>}
                          {!rej && <button className="btn btn-gold" onClick={() => aprovarPacote({ ...d, __pref: pref.id })} disabled={conf} title={conf ? "Abra e ajuste antes de aprovar" : ""}>✓ Aprovar e cadastrar</button>}
                          {!rej
                            ? <button className="btn btn-ghost" onClick={() => setEstadoPreficha(pref.id, "rejeitado")}>Rejeitar</button>
                            : <button className="btn btn-ghost" onClick={() => setEstadoPreficha(pref.id, "pendente")}>Restaurar</button>}
                          <button className="btn btn-ghost btn-mini" onClick={() => removerPreficha(pref.id)}>Excluir</button>
                        </div>
                      </div>
                    );
                  }
                  return (
                    <div className={`card imp-card ${conf ? "imp-red" : ""} ${rej ? "imp-rej" : ""}`} key={pref.id}>
                      <div className="imp-top">
                        <div>
                          <span className={`imp-badge ${d.tipo}`}>{d.tipo === "prenhez" ? "Prenhez" : "Aspiração"}</span>
                          <div className="serif imp-nome">{d.doadora || "(sem doadora)"}</div>
                          {d.regDoadora && <div className="muted small">RG: <b>{d.regDoadora}</b></div>}
                          {pref.rgInfo && pref.rgInfo.orig && impLow(pref.rgInfo.orig) !== impLow(d.doadora) && <div className="muted small" style={{ opacity: 0.75 }}>Texto original: {pref.rgInfo.orig}</div>}
                          {d.pai && <div className="muted small">Touro: {d.pai}</div>}
                        </div>
                        {rej && <span className="imp-state">rejeitado</span>}
                      </div>
                      <div className="imp-meta">
                        <span>Leilão: <b>{d.leilao || "—"}</b></span>
                        <span>Lote: <b>{pref.lote || "—"}</b></span>
                        <span>Data: <b>{dataBR(d.dataCompra)}</b></span>
                        <span>SM: <b>{d.porcentagemComprada !== "" && d.porcentagemComprada != null ? d.porcentagemComprada + "%" : "—"}</b></span>
                        <span>Parcela SM: <b>{d.valorParcela !== "" && d.valorParcela != null ? fmt(num(d.valorParcela)) : "—"}</b> × {d.parcelas || "—"}</span>
                      </div>
                      {pref.dupSistema && <div className="imp-flag dup">⚑ Já existe algo parecido no sistema (mesma doadora/leilão). Confira antes de aprovar.</div>}
                      {pref.dup && !pref.dupSistema && <div className="imp-flag dup">⚑ Aparece repetido na própria planilha.</div>}
                      {embPref(pref.id)}
                      {conf ? <div className="imp-flag conf">⚠ Confira a participação da SM — {pref.motivo}. Abra e ajuste antes de aprovar.</div>
                            : <div className="imp-flag ok">✓ Sociedade reconhecida. Pronto para conferir e cadastrar.</div>}
                      {pref.genSug > 0 && <div className="imp-flag gen">🧬 {pref.genSug} avô(s)/avó(s) sugerido(s) pela genealogia — confira ao abrir.</div>}
                      <div className="imp-acts">
                        <button className="btn btn-ghost" onClick={() => abrirPreficha(pref)}>Abrir / conferir</button>
                        {!rej && d.tipo === "aspiracao" && <button className="btn btn-ghost" onClick={() => enviarBancoPref(pref)} title="Registrar no Banco de Embriões os embriões congelados desta aspiração">Enviar ao Banco de Embriões</button>}
                        {!rej && (d.tipo === "prenhez" || d.tipo === "aspiracao") && <button className="btn btn-ghost" onClick={() => setPacForm({ modo: "pref", initial: { ...paraPacote(d, d.tipo), __pref: pref.id } })} title="Cadastrar várias mães doadoras neste mesmo card">Transformar em pacote</button>}
                        {!rej && <button className="btn btn-gold" onClick={() => aprovarFicha({ ...d, __pref: pref.id })} disabled={conf} title={conf ? "Abra e ajuste o % da SM antes de aprovar" : ""}>✓ Aprovar e cadastrar</button>}
                        {!rej
                          ? <button className="btn btn-ghost" onClick={() => setEstadoPreficha(pref.id, "rejeitado")}>Rejeitar</button>
                          : <button className="btn btn-ghost" onClick={() => setEstadoPreficha(pref.id, "pendente")}>Restaurar</button>}
                        <button className="btn btn-ghost btn-mini" onClick={() => removerPreficha(pref.id)}>Excluir</button>
                      </div>
                    </div>
                  );
                })}
              </>)}
            </section>
          );
        })()}

        {view === "usuarios" && isAdmin && (
          <UsersView meId={session.user.id} />
        )}
      </main>

      {novo && (
        <div className="modal-bg" onClick={() => setNovo(false)}>
          <div className="modal chooser" onClick={(e) => e.stopPropagation()}>
            <div className="modal-head"><h2 className="serif">O que deseja cadastrar?</h2><button className="x" onClick={() => setNovo(false)}>✕</button></div>
            <div className="chooser-grid">
              {[["animal", "animal", "Animal", "Ficha, genealogia inteligente, compra por cota e vídeos"],
                ["prenhez", "prenhez", "Prenhez", "Doadora, receptora, touro e pagamento por cota"],
                ["aspiracao", "aspiracao", "Aspiração", "Oócitos, embriões e custo por resultado"],
                ["embrioes", "embriao", "Embriões congelados", "Entrada no Banco de Embriões"]].map(([t, ic, tit, dsc]) => (
                <button className="choose" key={t} onClick={() => { setNovo(false); if (t === "embrioes") setRepro({ tipo: "lote" }); else setForm({ tipo: t }); }}>
                  <span className="choose-ic"><Ico n={ic} size={26} /></span><span className="serif choose-t">{tit}</span><span className="choose-d">{dsc}</span></button>
              ))}
            </div>
          </div>
        </div>
      )}

      {analise && <AnaliseGrafico key={analise.tipo} tipo={analise.tipo} inicial={analise} reais={reais} money={money} privado={privado}
        onAbrir={setAberto} bloqueado={!!aberto || !!form || !!confirmar} onClose={fecharAnalise}
        onVerLista={(nome) => { fecharAnalise(); setBusca(nome); setView("animal"); }} />}
      {form && <FichaForm tipo={form.tipo} initial={form.initial}
        animalNames={animalNames} animalReg={animalReg} genIndex={genIndex} leilaoNames={leilaoNames} localNames={localNames} vendedorNames={vendedorNames} socioNames={socioNames}
        ativos={ativos} onVincularClone={vincularClone} onParamsRepro={salvarParamsRepro}
        onQuickAnimal={quickAnimal} onQuickLeilao={quickLeilao} onQuickLocal={quickLocal} onQuickVendedor={quickVendedor} onQuickSocio={quickSocio}
        onSave={salvar} onApprove={aprovarFicha} onClose={() => setForm(null)}
        onPacote={virarPacote}
        pacoteNome={form.initial && form.initial.pacoteId ? (() => { const pc = pacoteDe(ativos, form.initial); return pc ? rotuloPacote(pc) : ""; })() : ""} />}
      {agrupar && <AgruparPacote regs={agrupar} onConfirm={agruparEmPacote} onClose={() => setAgrupar(null)} />}
      {pacForm && <PacoteForm key={pacForm.modo + (pacForm.initial && pacForm.initial.id)} modo={pacForm.modo} initial={pacForm.initial}
        animalNames={animalNames} animalReg={animalReg} leilaoNames={leilaoNames} vendedorNames={vendedorNames} socioNames={socioNames}
        onQuickLeilao={quickLeilao} onQuickVendedor={quickVendedor} onQuickSocio={quickSocio}
        onEnviar={enviarPacote} onApprove={aprovarPacote} onSalvar={salvarPacote}
        onIndividual={(t) => { setPacForm(null); setForm({ tipo: t }); }} onClose={() => setPacForm(null)} />}
      {abertoAtual && <Detalhe a={abertoAtual} onVincularClone={vincularClone} ativos={ativos} embrioes={embrioes} canDelete={isAdmin} socioNamesGlobais={socioNames} onQuickSocio={quickSocio} onNascer={nascer} onGerarPrenhez={gerarPrenhez} onConfirm={setConfirmar} onAbrir={setAberto} onClose={() => setAberto(null)} onUpdate={updateAtivo} onAtualizarOutro={atualizarSemAbrir} onVirarPacote={(x) => virarPacote(x.tipo, x, x)} onDesfazerPacote={pedirDesfazerPacote} onExcluirDoadora={pedirExcluirDoadora}
        onRepro={acaoRepro} onIrLote={irLote}
        onEdit={() => { if (ehPacote(abertoAtual)) { abrirPacoteEdicao(abertoAtual); return; } setForm({ tipo: abertoAtual.tipo, initial: abertoAtual }); setAberto(null); }} onDelete={() => pedirExcluirAtivo(abertoAtual)} />}
      {repro && repro.tipo === "transf" && (() => {
        const asp = repro.alvo ? ((ativos || []).find((x) => x && x.id === repro.alvo.id) || repro.alvo) : null;
        const lote = repro.lote ? (embrioes.find((l) => l.id === repro.lote.id) || repro.lote) : null;
        return <FolhaTransferencia asp={asp} lote={lote} ativos={ativos} embrioes={embrioes} localNames={localNames} onQuickLocal={quickLocal} onConfirm={registrarTransferencia} onClose={() => setRepro(null)}
          onFormCompleto={asp ? () => { setRepro(null); gerarPrenhez(asp); } : null} />;
      })()}
      {repro && repro.tipo === "diag" && <FolhaDiagnostico p={repro.alvo} onConfirm={(v) => registrarDiagnostico(abertoAtual && abertoAtual.id === repro.alvo.id ? abertoAtual : repro.alvo, v)} onClose={() => setRepro(null)} />}
      {repro && repro.tipo === "perda" && <FolhaPerda p={repro.alvo} onConfirm={(v) => registrarPerda(abertoAtual && abertoAtual.id === repro.alvo.id ? abertoAtual : repro.alvo, v)} onClose={() => setRepro(null)} />}
      {repro && repro.tipo === "vincOrigem" && <FolhaVincularOrigem an={(ativos || []).find((x) => x && x.id === repro.alvo.id) || repro.alvo} ativos={ativos} onConfirm={vincularAnimalPrenhez} onClose={() => setRepro(null)} />}
      {repro && repro.tipo === "vincPren" && <FolhaVincularPrenhez asp={(ativos || []).find((x) => x && x.id === repro.alvo.id) || repro.alvo} ativos={ativos} onConfirm={vincularPrenhezAsp} onClose={() => setRepro(null)} />}
      {repro && repro.tipo === "nasc" && <FolhaNascimento p={(ativos || []).find((x) => x && x.id === repro.alvo.id) || repro.alvo} ativos={ativos} modoInicial={repro.modo} onVincular={vincularAnimalPrenhez} animalNames={nomesAnimais} onConfirm={(v) => registrarNascimento(abertoAtual && abertoAtual.id === repro.alvo.id ? abertoAtual : repro.alvo, v)}
        onFull={() => { const a = repro.alvo; setRepro(null); nascer(a); }} onClose={() => setRepro(null)} />}
      {repro && repro.tipo === "mov" && <FolhaMovLote lote={embrioes.find((l) => l.id === repro.lote.id) || repro.lote} embrioes={embrioes} tipoInicial={repro.mov} onConfirm={(v) => movimentarLote(repro.lote, v)} onClose={() => setRepro(null)} />}
      {repro && repro.tipo === "lote" && <FolhaLote inicial={repro.lote ? (embrioes.find((l) => l.id === repro.lote.id) || repro.lote) : null} ativos={ativos} embrioes={embrioes} animalNames={animalNames} animalReg={animalReg} localNames={localNames} onQuickLocal={quickLocal} leilaoNames={leilaoNames} onQuickLeilao={quickLeilao} vendedorNames={vendedorNames} onQuickVendedor={quickVendedor} onAbrirAnimal={(an) => { setRepro(null); setAberto(an); }} socioNames={socioNames} onQuickSocio={quickSocio}
        envio={repro.envio || null} onVincularClone={vincularClone} onConfirm={salvarLote} onExcluir={isAdmin ? excluirLote : null} onClose={() => setRepro(null)} />}
      {novaVersao && <div className="rp-versao" role="status"><span>Há uma versão nova do sistema publicada.</span>
        <button type="button" onClick={() => { if (temPendencia()) { flushNext.current = true; doSave().finally(() => window.location.reload()); } else window.location.reload(); }}>Atualizar agora</button></div>}
      {toast && <div className="rp-toast" role="status"><span>{toast}</span><button type="button" onClick={() => setToast("")}>Fechar</button></div>}

      {navOpen && <div className="scrim" onClick={() => setNavOpen(false)} />}

      {confirmar && (
        <div className="modal-bg" onClick={() => setConfirmar(null)}>
          <div className="modal confirm" onClick={(e) => e.stopPropagation()}>
            <div className="confirm-h">{confirmar.titulo}</div>
            <p className="confirm-msg">{confirmar.mensagem}</p>
            {confirmar.usos && confirmar.usos.length > 0 && (
              <div className="confirm-usos"><div className="muted small" style={{ marginBottom: 6 }}>Utilizado em:</div>
                <div className="socio-parts">{confirmar.usos.slice(0, 20).map((n, i) => <span className="tag" key={i}>{n}</span>)}{confirmar.usos.length > 20 && <span className="muted small">+{confirmar.usos.length - 20}</span>}</div></div>
            )}
            <div className="confirm-acts">
              <button className="btn btn-ghost" onClick={() => setConfirmar(null)}>Cancelar</button>
              {confirmar.botoes.map((b, i) => <button key={i} className={`btn ${b.tone === "danger" ? "btn-danger" : b.tone === "gold" ? "btn-gold" : "btn-ghost"}`} onClick={b.onClick}>{b.label}</button>)}
            </div>
          </div>
        </div>
      )}

      {conflito && (
        <div className="modal-bg">
          <div className="modal confirm" onClick={(e) => e.stopPropagation()}>
            <div className="confirm-h">Alterações em outro aparelho</div>
            <p className="confirm-msg">
              Enquanto você editava, este cadastro foi salvo em <b>outro aparelho</b> (ou outro navegador). Para <b>não apagar</b> o trabalho do outro, escolha o que fazer:
              <br /><br />
              • <b>Baixar as minhas</b> guarda um arquivo com o que você alterou, para não perder nada.<br />
              • <b>Usar a versão mais recente</b> traz o que está na nuvem (descarta suas alterações ainda não gravadas).<br />
              • <b>Manter as minhas</b> grava as suas por cima da versão do outro aparelho.
            </p>
            <div className="confirm-acts">
              <button className="btn btn-ghost" onClick={baixarLocalBackup}>Baixar as minhas (backup)</button>
              <button className="btn btn-gold" onClick={atualizarDaNuvem}>Usar a versão mais recente</button>
              <button className="btn btn-danger" onClick={sobrescreverComMinhas}>Manter as minhas (sobrescrever)</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

/* ================================= CSS ================================= */
const CSS = `
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');
/* =====================================================================
   SM AGROPECUÁRIA — "Agro Premium" (tema claro, inspirado no macOS)
   Branco-quente · Marfim · Esmeralda #176B46 · Floresta #0F3B2A · Champagne #B89A5E
   Uma só família tipográfica (SF Pro no Mac/iPhone, Inter nos demais).
   Somente apresentação: nenhuma regra de negócio depende deste CSS.
   ===================================================================== */
*{box-sizing:border-box}
html{-webkit-text-size-adjust:100%}
:root,.app,.auth-bg{
  --bg:#F6F4EF; --bg2:#EFECE5; --surf:#FFFFFF; --surf2:#FBFAF7; --side:rgba(239,236,229,.78);
  --txt:#1C2621; --ink:#111A15; --muted:#5C6761; --muted2:#8A938E;
  --line:rgba(28,40,33,.09); --line2:rgba(28,40,33,.14); --line3:rgba(28,40,33,.2);
  --em:#176B46; --em2:#1E7F53; --em-l:#E6F1EB; --forest:#0F3B2A; --champ:#B89A5E; --champ-l:#F4EEDF; --champ-d:#8A6F35;
  --pos:#1F8A52; --pos-l:#E7F4EC; --neg:#C2412D; --neg-l:#FBECE8; --warn:#B7791F; --warn-l:#FBF2E2; --info:#3F6E8C; --info-l:#E9F1F6;
  --pat:#5E7491; --pat-l:#EEF1F5; --pat-d:#4C5F78; --mat:#A8707A; --mat-l:#F6EEEF; --mat-d:#8E5A64;
  --gold:#B89A5E; --paper:#FBFAF7; --card:#FFFFFF; --bege:#EFECE5;
  --sh1:0 1px 2px rgba(20,30,25,.06),0 1px 1px rgba(20,30,25,.03);
  --sh2:0 2px 6px rgba(20,30,25,.05),0 10px 24px rgba(20,30,25,.07);
  --sh3:0 22px 50px rgba(20,30,25,.14),0 4px 12px rgba(20,30,25,.06);
  --shadow-sm:var(--sh1); --shadow:var(--sh2); --shadow-lg:var(--sh3);
  --f:-apple-system,BlinkMacSystemFont,"SF Pro Text","SF Pro Display","Inter","Segoe UI",system-ui,sans-serif;
  --r1:8px; --r2:12px; --r3:16px;
  --ease:cubic-bezier(.2,.7,.2,1);
}
body{margin:0;background:#F6F4EF}
.app{font-family:var(--f);color:var(--txt);min-height:100vh;display:flex;font-size:14.5px;line-height:1.45;-webkit-font-smoothing:antialiased;font-feature-settings:"cv11","ss01";background:var(--bg)}
.app ::selection{background:rgba(23,107,70,.18)}
*{scrollbar-width:thin;scrollbar-color:rgba(28,40,33,.2) transparent}
.serif{font-weight:600;letter-spacing:-.015em}
.eyebrow{font-size:12.5px;font-weight:500;color:var(--muted2)}
.muted{color:var(--muted)}.small{font-size:12.5px}.pos{color:var(--pos)}.neg{color:var(--neg)}.gold{color:var(--champ-d)}
.warn{color:var(--neg);font-size:12px;font-weight:600;margin-left:8px}
.hint{font-weight:400;margin-left:8px}
.new-hint{color:var(--em);font-style:normal;font-size:11.5px}
.ico{display:inline-block;vertical-align:middle;flex:none}
a{color:var(--em)}
:focus-visible{outline:2px solid var(--em);outline-offset:2px}
.sm-logo{display:block;height:auto;max-width:100%;background:none;border:0;padding:0;user-select:none}
.money,.kpi-value,.tbl,.repro-kpi b,.rep-resumo b,.fin-live b,.plantel-media b,.aud-resumo b,.pes-kpis b,.vit-v b{font-variant-numeric:tabular-nums}

/* ---------- menu lateral (material claro, translúcido) ---------- */
.side{width:248px;min-height:100vh;height:100vh;position:sticky;top:0;overflow-y:auto;display:flex;flex-direction:column;color:var(--txt);
  background:var(--side);-webkit-backdrop-filter:saturate(180%) blur(22px);backdrop-filter:saturate(180%) blur(22px);border-right:1px solid var(--line)}
.brand{display:grid;grid-template-columns:48px minmax(0,1fr);column-gap:11px;align-items:center;padding:20px 18px 16px}
.side-logo{width:48px;grid-row:span 2}
.brand-name{font-size:14.5px;font-weight:700;letter-spacing:-.01em;color:var(--ink);align-self:end}
.brand-sub{font-size:12px;color:var(--muted2);align-self:start}
.side nav{padding:2px 10px 14px;display:flex;flex-direction:column;gap:1px;flex:1}
.nav-grp{display:flex;flex-direction:column;gap:1px}
.nav-grp-t{font-size:11.5px;font-weight:600;color:var(--muted2);padding:14px 10px 5px}
.nav-item{position:relative;display:flex;align-items:center;gap:10px;padding:7px 10px;border:0;background:transparent;color:var(--txt);border-radius:var(--r1);cursor:pointer;font-size:14px;font-weight:500;text-align:left;width:100%;font-family:inherit;transition:background .15s,color .15s}
.nav-item:hover{background:rgba(28,40,33,.05)}
.nav-item.on{background:var(--em);color:#fff;box-shadow:0 1px 2px rgba(15,59,42,.25)}
.nav-ic{width:20px;display:inline-flex;justify-content:center;color:var(--em)}
.nav-item.on .nav-ic{color:rgba(255,255,255,.9)}
.nav-count{margin-left:auto;font-size:12px;font-weight:500;color:var(--muted2)}
.nav-item.on .nav-count{color:rgba(255,255,255,.8)}
.side-foot{padding:12px 14px;border-top:1px solid var(--line);display:flex;flex-direction:column;gap:8px}
.user-box{display:flex;gap:10px;align-items:center}
.user-av{width:32px;height:32px;flex:none;display:grid;place-items:center;border-radius:50%;background:linear-gradient(135deg,#1E7F53,#0F3B2A);color:#fff;font-weight:600;font-size:13px}
.user-name{font-weight:600;font-size:13.5px;color:var(--ink)}
.user-role{color:var(--muted2);font-size:12px}
.side-foot .btn-ghost{padding:7px 12px}
.side-role{font-size:12px;color:var(--muted);display:flex;flex-direction:column;gap:5px}
.side-role select{background:var(--surf);border:1px solid var(--line2);border-radius:var(--r1);padding:7px;font-size:13px}

/* ---------- área principal ---------- */
.main{flex:1;min-width:0;padding:26px 32px 64px}
.head{display:flex;justify-content:space-between;align-items:flex-end;gap:16px;flex-wrap:wrap;margin-bottom:20px}
.head h1{font-size:30px;margin:2px 0 0;font-weight:700;color:var(--ink);letter-spacing:-.03em}
.head-tools{display:flex;gap:10px;align-items:center;flex-wrap:wrap}
.search{width:min(320px,60vw);padding:9px 12px 9px 34px;border:1px solid transparent;border-radius:10px;font-size:14px;color:var(--txt);font-family:inherit;
  background:rgba(28,40,33,.055) url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='15' height='15' viewBox='0 0 24 24' fill='none' stroke='%238A938E' stroke-width='2.2' stroke-linecap='round'%3E%3Ccircle cx='11' cy='11' r='7'/%3E%3Cpath d='m20 20-4-4'/%3E%3C/svg%3E") no-repeat 11px 50%;transition:background-color .15s,box-shadow .15s,border-color .15s}
.search::placeholder{color:var(--muted2)}
.search:focus{outline:none;background-color:var(--surf);border-color:rgba(23,107,70,.35);box-shadow:0 0 0 3px rgba(23,107,70,.14)}
.wrap{display:flex;flex-direction:column;gap:16px;animation:entra .35s var(--ease)}
.toggle{display:inline-flex;align-items:center;gap:8px;font-size:13.5px;color:var(--muted);cursor:pointer}
.toggle input,.sel-item input{accent-color:var(--em)}

/* ---------- botões ---------- */
.btn{border:0;border-radius:10px;padding:9px 16px;font-size:13.5px;font-weight:600;cursor:pointer;font-family:inherit;display:inline-flex;align-items:center;justify-content:center;gap:7px;transition:transform .12s,filter .15s,background .15s,box-shadow .15s,border-color .15s;letter-spacing:-.005em}
.btn:active{transform:scale(.98)}
.btn:disabled{opacity:.5;cursor:not-allowed}
.btn-gold{background:var(--em);color:#fff;box-shadow:0 1px 2px rgba(15,59,42,.3),inset 0 1px 0 rgba(255,255,255,.14)}
.btn-gold:hover{background:var(--em2)}
.btn-ghost{background:var(--surf);border:1px solid var(--line2);color:var(--txt);box-shadow:var(--sh1)}
.btn-ghost:hover{background:var(--surf2);border-color:var(--line3)}
.btn-mini{background:var(--surf);border:1px solid var(--line2);color:var(--muted);padding:6px 11px;font-size:12.5px;border-radius:8px}
.btn-mini:hover{color:var(--txt);border-color:var(--line3)}
.btn-mini.gold{border-color:rgba(23,107,70,.35);color:var(--em)}
.btn-mini.aprovar{border-color:rgba(31,138,82,.4);color:var(--pos)}
.btn-danger{background:var(--neg);color:#fff}.btn-danger:hover{filter:brightness(1.06)}
.btn-del{display:inline-flex;align-items:center;gap:6px;background:var(--surf);border:1px solid var(--line2);color:var(--muted);padding:6px 11px;border-radius:8px;font-size:12.5px;cursor:pointer;font-family:inherit;transition:.15s}
.btn-del:hover{border-color:rgba(194,65,45,.4);color:var(--neg);background:var(--neg-l)}
.eye-btn{display:inline-flex;align-items:center;gap:8px;padding:7px 13px;border:1px solid var(--line2);border-radius:999px;background:var(--surf);color:var(--muted);font-size:13px;cursor:pointer;font-family:inherit;box-shadow:var(--sh1);transition:.15s}
.eye-btn:hover{color:var(--txt);border-color:var(--line3)}
.eye-btn svg{display:block}
.x{border:0;background:rgba(28,40,33,.06);width:32px;height:32px;border-radius:50%;cursor:pointer;color:var(--muted);display:inline-grid;place-items:center;font-size:14px;transition:background .15s}
.x:hover{background:rgba(28,40,33,.1);color:var(--txt)}
.x.abs{position:absolute;top:16px;right:16px}

/* ---------- painel: cartões financeiros ---------- */
.money{font-weight:600;letter-spacing:-.025em;white-space:nowrap}
.money .cur{font-size:.56em;font-weight:500;color:var(--muted2);margin-right:.28em;letter-spacing:0}
.money .cents{font-size:.56em;font-weight:500;color:var(--muted2);letter-spacing:0}
.fin-hero{display:grid;grid-template-columns:1.45fr 1fr 1fr 1fr;gap:14px}
.fh-card{background:var(--surf);border:1px solid var(--line);border-radius:var(--r3);padding:16px 18px;box-shadow:var(--sh1);display:flex;flex-direction:column;gap:4px;min-width:0}
.fh-k{font-size:13px;font-weight:500;color:var(--muted)}
.fh-v{font-size:26px;color:var(--ink);margin-top:4px}
.fh-v.pos{color:var(--pos)}
.fh-d{font-size:12.5px;color:var(--muted2)}
.fh-bar{display:block;height:6px;border-radius:3px;background:var(--bg2);overflow:hidden;margin:6px 0 2px}
.fh-bar i{display:block;height:100%;border-radius:3px;background:var(--em);animation:barra 1s var(--ease) both}
.fh-main{position:relative;overflow:hidden;background:linear-gradient(155deg,#1A744C 0%,#0F3B2A 100%);border:0;color:#fff;box-shadow:0 10px 28px rgba(15,59,42,.25)}
.fh-main::after{content:"";position:absolute;right:-50px;top:-60px;width:220px;height:220px;border-radius:50%;background:radial-gradient(circle,rgba(255,255,255,.16),transparent 70%);pointer-events:none}
.fh-main .fh-k,.fh-main .fh-d{color:rgba(255,255,255,.76)}
.fh-main .fh-v{font-size:34px;color:#fff}
.fh-main .money .cur,.fh-main .money .cents{color:rgba(255,255,255,.6)}

/* ---------- indicadores ---------- */
.kpi-row{display:grid;grid-template-columns:repeat(4,1fr);gap:14px}
.kpi{position:relative;background:var(--surf);border:1px solid var(--line);border-radius:var(--r3);padding:14px 16px;box-shadow:var(--sh1);transition:transform .2s var(--ease),box-shadow .2s}
.kpi-top{display:flex;align-items:center;gap:8px}
.kpi-ic{display:inline-grid;place-items:center;width:26px;height:26px;border-radius:8px;background:var(--em-l);color:var(--em)}
.kpi-label{font-size:13px;font-weight:500;color:var(--muted)}
.kpi-value{font-size:22px;font-weight:600;margin-top:8px;color:var(--ink);letter-spacing:-.02em}
.kpi-value.gold{color:var(--em)}.kpi-value.pos{color:var(--pos)}.kpi-value.neg{color:var(--neg)}.kpi-value.amber{color:var(--warn)}
.kpi-sub{font-size:12px;color:var(--muted2);margin-top:2px}
.kpi.clk{cursor:pointer}
.kpi.clk:hover{transform:translateY(-2px);box-shadow:var(--sh2)}
.kpi-plantel .kpi-value{font-size:26px}

/* ---------- painel: seções e filtros ---------- */
.dash-head{display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap}
.dash-title{font-size:22px;margin:0}
.dash-sec-tit{font-size:17px;font-weight:700;letter-spacing:-.015em;color:var(--ink);margin:14px 0 -4px}
.dash-filtros{display:flex;align-items:center;gap:10px;flex-wrap:wrap;background:rgba(255,255,255,.7);-webkit-backdrop-filter:blur(12px);backdrop-filter:blur(12px);border:1px solid var(--line);border-radius:var(--r2);padding:8px 12px;box-shadow:var(--sh1)}
.dash-filtros .df-tit{font-size:13px;font-weight:600;color:var(--muted)}
.df-sel{padding:6px 10px;border:1px solid var(--line2);border-radius:8px;background:var(--surf);font-size:13px;max-width:210px;font-family:inherit;color:var(--txt)}
.df-hint{font-size:12px;color:var(--muted2);margin-left:auto}
.card-h-flex{display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap}
.dash-atalhos{display:grid;grid-template-columns:repeat(auto-fill,minmax(160px,1fr));gap:12px}
.dash-atalho{display:flex;align-items:center;gap:11px;background:var(--surf);border:1px solid var(--line);border-radius:var(--r2);padding:12px 14px;font-size:14px;font-weight:600;color:var(--ink);cursor:pointer;font-family:inherit;box-shadow:var(--sh1);transition:transform .2s var(--ease),box-shadow .2s;text-align:left}
.dash-atalho:hover{transform:translateY(-2px);box-shadow:var(--sh2)}
.dash-atalho .da-ic{display:inline-grid;place-items:center;width:32px;height:32px;border-radius:9px;background:var(--em-l);color:var(--em)}

/* ---------- cartões ---------- */
.card{position:relative;background:var(--surf);border:1px solid var(--line);border-radius:var(--r3);padding:18px 20px;box-shadow:var(--sh1)}
.card-h{font-size:15.5px;font-weight:600;letter-spacing:-.01em;margin-bottom:12px;color:var(--ink)}
.cols-2{display:grid;grid-template-columns:1fr 1fr;gap:14px}
.cards-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:16px}
.cards-grid.wide{grid-template-columns:repeat(auto-fill,minmax(320px,1fr))}
.card.arquivado{opacity:.6}
.card-acts{display:flex;justify-content:flex-end;gap:8px;margin-top:14px;padding-top:12px;border-top:1px solid var(--line)}
.plantel-media{font-size:13.5px;color:var(--muted);margin:-4px 0 10px}.plantel-media b{color:var(--ink);font-weight:600}
.plantel-info{display:flex;flex-wrap:wrap;gap:8px 18px;margin-top:12px;font-size:12.5px;color:var(--muted)}.plantel-info b{color:var(--ink)}

/* ---------- catálogo: cartão do animal ---------- */
.asset-card{position:relative;background:var(--surf);border:1px solid var(--line);border-radius:var(--r3);overflow:hidden;cursor:pointer;display:flex;flex-direction:column;box-shadow:var(--sh2);transition:transform .25s var(--ease),box-shadow .25s}
.asset-card:hover{transform:translateY(-3px);box-shadow:var(--sh3)}
.asset-card:active{transform:translateY(-1px) scale(.995)}
.asset-card:focus-visible{outline:2px solid var(--em);outline-offset:3px}
.ac-media{position:relative;aspect-ratio:16/10;overflow:hidden;background:#E9E6DF;isolation:isolate}
.ac-blur{position:absolute;inset:-12%;width:124%;height:124%;object-fit:cover;filter:blur(22px) saturate(1.1);opacity:.75;transform:scale(1.05)}
.ac-fg{position:absolute;left:50%;top:50%;width:100%;aspect-ratio:16/9;transform:translate(-50%,-50%);overflow:hidden}
.ac-fg img{width:100%;height:100%;object-fit:cover;display:block}
.ac-media.vert .ac-fg{width:auto;height:100%;aspect-ratio:9/16}
.ac-player{opacity:0;transition:opacity .5s ease;background:transparent}
.ac-player.on{opacity:1}
.ac-player iframe,.ac-player video{position:absolute;inset:0;width:100%;height:100%;border:0;pointer-events:none;object-fit:contain;background:transparent}
.ac-media.vazio{background:linear-gradient(180deg,#F3F1EB,#E9E5DC)}
.ac-ph{position:absolute;inset:0;display:grid;place-items:center}
.ac-ph img{width:64px;height:auto;opacity:.32;filter:grayscale(.35)}
.ac-chips{position:absolute;left:10px;right:10px;top:10px;display:flex;justify-content:space-between;gap:6px;pointer-events:none}
.ac-chip{font-size:11px;font-weight:600;padding:3px 9px;border-radius:999px;background:rgba(255,255,255,.86);-webkit-backdrop-filter:blur(10px);backdrop-filter:blur(10px);color:var(--txt);box-shadow:0 1px 2px rgba(0,0,0,.08)}
.ac-chip.ac-sx{margin-left:auto;color:var(--muted)}
.ac-vbtn{position:absolute;left:10px;bottom:10px;display:inline-flex;align-items:center;gap:6px;border:0;font:inherit;font-size:11.5px;font-weight:600;color:#fff;background:rgba(0,0,0,.42);-webkit-backdrop-filter:blur(10px);backdrop-filter:blur(10px);padding:5px 6px 5px 10px;border-radius:999px;cursor:pointer;transition:background .15s}
.ac-vbtn:hover{background:rgba(0,0,0,.6)}
.ac-exp{display:inline-grid;place-items:center;width:20px;height:20px;border-radius:50%;background:rgba(255,255,255,.2);margin-left:2px}
.ac-prog{position:absolute;left:0;right:0;bottom:0;height:2px;background:rgba(255,255,255,.25);pointer-events:none}
.ac-prog i{display:block;height:100%;background:rgba(255,255,255,.85);animation:prog 8s linear infinite}
.ac-body{padding:13px 15px 13px;display:flex;flex-direction:column;gap:8px;flex:1}
.asset-head{display:flex;justify-content:space-between;align-items:flex-start;gap:8px}
.asset-name{font-size:16.5px;font-weight:600;letter-spacing:-.015em;line-height:1.25;color:var(--ink)}
.ac-meta{font-size:12.5px;color:var(--muted2);margin-top:-4px}
.asset-tags{display:flex;flex-wrap:wrap;gap:6px}
.asset-part{display:flex;align-items:center;gap:8px;font-size:12.5px;color:var(--muted)}
.asset-part b{font-size:13px;color:var(--ink);font-weight:600}
.ac-bar{flex:1;height:5px;border-radius:3px;background:var(--bg2);overflow:hidden}
.ac-bar i{display:block;height:100%;border-radius:3px;background:var(--em)}
.asset-fin{display:flex;justify-content:space-between;align-items:flex-end;gap:8px;border-top:1px solid var(--line);padding-top:10px;margin-top:auto}
.asset-fin > div > small{display:block;font-size:11.5px;color:var(--muted2);margin-bottom:1px}
.asset-fin .money{font-size:19px;color:var(--ink)}
.ac-st{font-size:11.5px;font-weight:600;padding:3px 9px;border-radius:999px;white-space:nowrap}
.ac-st.ok{background:var(--pos-l);color:var(--pos)}.ac-st.ab{background:var(--champ-l);color:var(--champ-d)}.ac-st.ve{background:var(--neg-l);color:var(--neg)}
.ac-open{font-size:12px;color:var(--muted2)}
.ac-open b{color:var(--muted);font-weight:600}
.empty{grid-column:1/-1;text-align:center;color:var(--muted);padding:44px;border:1px dashed var(--line3);border-radius:var(--r3);background:var(--surf2)}
.tag{display:inline-flex;align-items:center;gap:5px;font-size:11.5px;font-weight:500;padding:3px 9px;border-radius:999px;background:var(--bg2);color:var(--muted);cursor:pointer;transition:background .15s}
.tag:hover{background:#E6E2D9}
.asset-tags .tag{cursor:default}
.tag-m{background:var(--pat-l)!important;color:var(--pat-d)!important}
.tag-f{background:var(--mat-l)!important;color:var(--mat-d)!important}
.tag-video{background:var(--em-l)!important;color:var(--em)!important}
.tag-alerta{background:var(--neg-l)!important;color:var(--neg)!important}
.tag-proximo{background:var(--warn-l)!important;color:var(--warn)!important}

/* vídeo completo */
.vfull-bg{position:fixed;inset:0;z-index:400;background:rgba(15,20,17,.55);-webkit-backdrop-filter:blur(8px);backdrop-filter:blur(8px);display:grid;place-items:center;padding:calc(20px + env(safe-area-inset-top,0px)) 16px calc(20px + env(safe-area-inset-bottom,0px));animation:fundo .2s ease}
.vfull{width:min(1000px,100%);background:#0E1411;border-radius:var(--r3);overflow:hidden;box-shadow:var(--sh3);animation:sobe .28s var(--ease)}
.vfull.vert{width:min(420px,100%)}
.vfull-h{display:flex;align-items:center;justify-content:space-between;gap:10px;padding:10px 12px 10px 16px;color:#fff}
.vfull-h b{font-size:15px;font-weight:600}
.vfull-h .x{background:rgba(255,255,255,.12);color:#fff}
.vfull-frame{position:relative;aspect-ratio:16/9;background:#000}
.vfull.vert .vfull-frame{aspect-ratio:9/16;max-height:78vh}
.vfull-frame iframe,.vfull-frame video{position:absolute;inset:0;width:100%;height:100%;border:0}

/* ---------- selos de estado ---------- */
.badge{display:inline-flex;align-items:center;gap:5px;padding:3px 9px;border-radius:999px;font-size:11.5px;font-weight:600}
.badge-gold{background:var(--bg2);color:var(--muted)}
.badge-green{background:var(--pos-l);color:var(--pos)}
.badge-red,.badge-neg{background:var(--neg-l);color:var(--neg)}
.badge-amber{background:var(--warn-l);color:var(--warn)}
.badge-fase{background:var(--em);color:#fff}

/* ---------- tabelas ---------- */
.tbl-wrap{overflow-x:auto;-webkit-overflow-scrolling:touch;border:1px solid var(--line);border-radius:var(--r2);background:var(--surf)}
.tbl{width:100%;border-collapse:collapse;font-size:13.5px}
.tbl th{position:sticky;top:0;z-index:1;text-align:left;font-size:12px;font-weight:600;color:var(--muted);padding:10px 12px;background:var(--surf2);border-bottom:1px solid var(--line2);white-space:nowrap}
.tbl td{padding:10px 12px;border-bottom:1px solid var(--line);color:var(--txt)}
.tbl tbody tr{transition:background .12s}
.tbl tbody tr:last-child td{border-bottom:0}
.tbl tbody tr:hover{background:rgba(23,107,70,.035)}
.tbl tr.clk{cursor:pointer}
.tbl tbody tr.row-now{background:var(--em-l)}
.tbl tbody tr.row-late,.row-late{background:#FDF6F4}
.tbl tbody tr.row-late td:first-child{box-shadow:inset 3px 0 0 var(--neg)}
.tbl tfoot td{border-top:1px solid var(--line2);border-bottom:0;background:var(--surf2);color:var(--ink)}
.pstatus{border:0;border-radius:999px;padding:3px 11px;font-size:11.5px;font-weight:600;cursor:pointer;text-transform:capitalize;font-family:inherit}
.pstatus:disabled{cursor:default;opacity:.85}
.pstatus.pago{background:var(--pos-l);color:var(--pos)}
.pstatus.aberto{background:var(--champ-l);color:var(--champ-d)}
.pstatus.vencido{background:var(--neg-l);color:var(--neg)}
.pstatus.parcial{background:var(--info-l);color:var(--info)}
.mini-sel,.mini-inp{border:1px solid var(--line2);border-radius:8px;padding:6px 8px;font-size:12.5px;background:var(--surf);color:var(--txt);font-family:inherit;max-width:150px}
.mini-sel:focus,.mini-inp:focus{outline:none;border-color:rgba(23,107,70,.4);box-shadow:0 0 0 3px rgba(23,107,70,.12)}
.pay-inp{width:108px}.obs-inp{max-width:220px;width:200px}

/* ---------- janelas ---------- */
.modal-bg{position:fixed;inset:0;background:rgba(20,28,24,.32);-webkit-backdrop-filter:blur(6px);backdrop-filter:blur(6px);display:grid;place-items:start center;padding:28px 16px;overflow:auto;overscroll-behavior:contain;-webkit-overflow-scrolling:touch;z-index:100;animation:fundo .2s ease}
.modal{position:relative;background:var(--bg);border-radius:18px;width:min(980px,100%);box-shadow:var(--sh3);overflow:hidden;border:1px solid rgba(255,255,255,.6);animation:sobe .28s var(--ease)}
.modal-head{display:flex;justify-content:space-between;align-items:center;gap:12px;padding:16px 22px;border-bottom:1px solid var(--line);background:rgba(255,255,255,.75);-webkit-backdrop-filter:blur(14px);backdrop-filter:blur(14px)}
.modal-head h2{margin:0;font-size:17px;font-weight:700;letter-spacing:-.02em;color:var(--ink)}
.modal-head h2 .serif{font-weight:600}
.modal-body{padding:20px 22px;max-height:calc(100vh - 210px);overflow:auto}
.modal-foot{display:flex;justify-content:flex-end;gap:10px;padding:12px 22px;border-top:1px solid var(--line);background:rgba(255,255,255,.75)}
.confirm{max-width:460px;padding:24px;background:var(--surf)}
.confirm-h{font-size:17px;font-weight:700;color:var(--ink);margin-bottom:8px;letter-spacing:-.015em}
.confirm-msg{font-size:14px;color:var(--txt);line-height:1.55;margin:0 0 14px}
.confirm-usos{background:var(--surf2);border:1px solid var(--line);border-radius:var(--r2);padding:12px;margin-bottom:16px;max-height:160px;overflow:auto}
.confirm-acts{display:flex;justify-content:flex-end;gap:10px;flex-wrap:wrap}
.chooser{width:min(760px,100%)}
.chooser-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:14px;padding:22px}
.choose{display:flex;flex-direction:column;gap:6px;align-items:flex-start;text-align:left;background:var(--surf);border:1px solid var(--line);border-radius:var(--r3);padding:20px;cursor:pointer;transition:transform .2s var(--ease),box-shadow .2s;font-family:inherit;color:var(--txt);box-shadow:var(--sh1)}
.choose:hover{transform:translateY(-2px);box-shadow:var(--sh2)}
.choose-ic{color:var(--em);width:44px;height:44px;border-radius:12px;background:var(--em-l);display:grid;place-items:center}
.choose-t{font-size:17px;font-weight:600;color:var(--ink);margin-top:4px}.choose-d{font-size:12.5px;color:var(--muted)}

/* PDF */
.pdf-viewer{position:fixed;inset:0;z-index:300;background:var(--bg2);display:flex;flex-direction:column}
.pdf-bar{display:flex;align-items:center;gap:10px;background:rgba(246,244,239,.9);-webkit-backdrop-filter:blur(16px);backdrop-filter:blur(16px);color:var(--txt);border-bottom:1px solid var(--line);
  padding:calc(10px + env(safe-area-inset-top,0px)) calc(12px + env(safe-area-inset-right,0px)) 10px calc(12px + env(safe-area-inset-left,0px))}
.pdf-bar-tit{flex:1;font-size:14px;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.pdf-bar-acts{display:flex;gap:8px;flex-shrink:0}
.pdf-btn{border:0;border-radius:10px;background:var(--em);color:#fff;font-weight:600;font-size:14px;padding:10px 14px;cursor:pointer;min-height:44px;font-family:inherit}
.pdf-btn.pdf-x{background:rgba(28,40,33,.08);color:var(--txt);width:44px;padding:10px 0;font-size:17px;flex-shrink:0}
.pdf-hint{margin:0;padding:8px 14px;font-size:12.5px;color:var(--muted);background:var(--surf2);border-bottom:1px solid var(--line);line-height:1.4}
.pdf-frame{flex:1;width:100%;border:0;background:#fff}
.exp-campo{margin-bottom:16px}.exp-campo>label{display:block;font-size:13px;font-weight:600;color:var(--ink);margin-bottom:7px}
.exp-campo .rep-sel{width:100%}.exp-campo .seg-group{width:100%}.exp-campo .seg-group .seg{flex:1}

/* ---------- ficha do animal ---------- */
.ficha{width:min(1060px,100%)}
.ficha .ficha-hero{position:relative;display:flex;background:var(--surf);border-bottom:1px solid var(--line)}
.ficha .ficha-hero.no-media .ficha-hero-info{width:100%}
.ficha-hero-info{padding:22px 24px 18px;position:relative;flex:1}
.ficha-hero-info .eyebrow{padding-right:50px}
.ficha-hero-info h2{margin:4px 0 12px;font-size:30px;font-weight:700;color:var(--ink);line-height:1.1;letter-spacing:-.03em}
.chips{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:16px}
.ficha-actions{display:flex;gap:8px;flex-wrap:wrap}
.ficha-nav{position:sticky;top:0;z-index:5;display:flex;flex-direction:row;flex-wrap:nowrap;gap:4px;overflow-x:auto;scrollbar-width:none;padding:8px 18px;background:rgba(246,244,239,.85);-webkit-backdrop-filter:blur(14px);backdrop-filter:blur(14px);border-bottom:1px solid var(--line)}
.ficha-nav button{flex:none;border:0;background:transparent;color:var(--muted);font:inherit;font-size:13px;font-weight:500;padding:6px 12px;border-radius:999px;cursor:pointer;transition:background .15s,color .15s}
.ficha-nav button:hover{background:rgba(28,40,33,.06);color:var(--txt)}
.fx-anchor{scroll-margin-top:60px}
.fin-cards{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin-bottom:10px;scroll-margin-top:60px}
.fin-cards .kpi{padding:12px 14px}
.fin-cards .kpi-value{font-size:18px}
.fin-cards .kpi-label{font-size:12px}
.info-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:10px}
.info{display:flex;flex-direction:column;gap:2px;background:var(--surf);border:1px solid var(--line);border-radius:var(--r2);padding:10px 13px}
.info span{font-size:12px;color:var(--muted2)}.info b{font-size:14px;font-weight:600;color:var(--ink)}
.obs{margin-top:12px;background:var(--surf);border:1px solid var(--line);border-left:3px solid var(--em);border-radius:var(--r1);padding:12px 15px;font-size:14px;color:var(--txt)}

/* ---------- genealogia ---------- */
.geneal{background:var(--surf);border:1px solid var(--line);border-radius:var(--r3);padding:0;overflow:hidden;box-shadow:var(--sh1)}
.geneal.ped{display:flex;flex-direction:column}
.ped-bar{display:flex;align-items:center;gap:10px;flex-wrap:wrap;padding:10px 14px;border-bottom:1px solid var(--line)}
.ped-legend{display:flex;flex-wrap:wrap;gap:6px 14px;align-items:center;font-size:12.5px;color:var(--muted)}
.ped-legend span{display:inline-flex;align-items:center;gap:6px}
.ped-legend .sw{width:11px;height:11px;border-radius:3px;display:inline-block;border:1px solid}
.ped-legend .sw-p{background:#E1E9F3;border-color:#4F6A8C}
.ped-legend .sw-m,.ped-legend .sw-f{background:#F2E1E5;border-color:#9E5D6B}
.ped-legend .sw-c{background:var(--em);border-color:var(--em)}
.ped-zoom{margin-left:auto;display:inline-flex;align-items:center;background:rgba(28,40,33,.055);border-radius:9px;padding:2px}
.ped-zoom button{border:0;background:transparent;font:inherit;font-size:12.5px;font-weight:500;color:var(--txt);padding:5px 9px;border-radius:7px;cursor:pointer;display:inline-flex;align-items:center;min-height:28px}
.ped-zoom button:hover{background:rgba(28,40,33,.06)}
.ped-zoom button.on{background:var(--surf);box-shadow:var(--sh1);font-weight:600}
.ped-zoom .ped-zv{font-size:12px;color:var(--muted);min-width:48px;justify-content:center;font-variant-numeric:tabular-nums}
.ped-view{position:relative;overflow:auto;background:linear-gradient(180deg,#FCFBF8,#F7F5F0);touch-action:pan-x pan-y;contain:layout paint;cursor:grab;user-select:none;-webkit-user-select:none}
.ped-view.arrastando{cursor:grabbing}
.ped-canvas{display:flex;align-items:center;justify-content:center;min-width:100%;min-height:100%;width:max-content;padding:8px;box-sizing:border-box}
.ped-canvas svg{flex:none;max-width:none}
.ped-dica{display:none;font-size:11.5px;color:var(--muted2);text-align:center;padding:7px 10px;border-top:1px solid var(--line)}

.ped-svg{display:block;font-family:var(--f)}
.ped-svg .ph-m{fill:#84485A}.ped-svg .ph-p{fill:#3E5676}
.ped-svg .pl-m{stroke:#9E5D6B;stroke-opacity:.62}.ped-svg .pl-p{stroke:#4F6A8C;stroke-opacity:.62}
.ped-svg .pn-box{fill:#fff;stroke-width:1}
.ped-svg .pn-M .pn-box{fill:#F6E8EB;stroke:rgba(158,93,107,.55)}
.ped-svg .pn-P .pn-box{fill:#E9EFF6;stroke:rgba(79,106,140,.55)}
.ped-svg .pn-C .pn-box{fill:#176B46;stroke:#176B46}
.ped-svg .pn-M .pn-l{fill:#84485A}.ped-svg .pn-P .pn-l{fill:#3E5676}.ped-svg .pn-C .pn-l{fill:rgba(255,255,255,.8)}
.ped-svg .pn-v{fill:#1C2621}.ped-svg .pn-C .pn-v{fill:#fff}
.ped-svg .pn.vazio .pn-v{fill:#A3AAA6;font-weight:500}
.ped-svg .pn.vazio .pn-box{stroke-dasharray:3 3}
.geneal.tree{display:flex;flex-direction:column;gap:24px;padding:16px}
.tree-row{display:flex;justify-content:center;gap:14px;flex-wrap:wrap}.tree-row.bisrow{gap:8px;flex-wrap:nowrap;min-width:min-content}
.gnode{background:var(--surf2);border:1px solid var(--line);border-radius:var(--r2);padding:9px 14px;min-width:130px;text-align:center}.gnode-sm{min-width:96px;padding:6px 9px}
.gnode-t{display:block;font-size:11px;color:var(--muted2);font-weight:600}
.gnode-n{display:block;font-size:14px;font-weight:600;color:var(--ink);margin-top:2px}.gnode-sm .gnode-n{font-size:12.5px}
.gnode-main{background:var(--em);border-color:var(--em)}.gnode-main .gnode-n,.gnode-main .gnode-t{color:#fff}
.geneal.asp{display:flex;align-items:center;justify-content:center;gap:24px;flex-wrap:wrap;padding:16px}
.asp-col{display:flex;flex-direction:column;gap:12px;align-items:center}.asp-head{font-weight:600;color:var(--ink)}.asp-pair{display:flex;gap:12px}
.asp-x{font-size:26px;color:var(--muted2)}

/* ---------- formulários ---------- */
.fsec{margin-bottom:22px;scroll-margin-top:60px}
.fsec-h{display:flex;align-items:center;flex-wrap:wrap;gap:4px 10px;font-size:16px;font-weight:700;letter-spacing:-.015em;color:var(--ink);padding-bottom:8px;margin-bottom:12px;border-bottom:1px solid var(--line)}
.fsec-h .muted,.fsec-h .hint{font-size:12.5px;font-weight:400}
.grid{display:grid;grid-template-columns:repeat(3,1fr);gap:12px 14px}
.field{display:flex;flex-direction:column;gap:5px;font-size:12px;color:var(--muted)}.field.wide{grid-column:1/-1}
.field span{font-size:12.5px;font-weight:500;color:var(--muted)}
.field input,.field select,.field textarea,.socio-row input,.socio-row select,.auto input,.rep-sel,.rep-inp,.adv-campo input{border:1px solid var(--line2);border-radius:10px;padding:9px 12px;font-size:14px;background:var(--surf);color:var(--ink);font-family:inherit;width:100%;transition:border-color .15s,box-shadow .15s}
.field textarea{min-height:80px;resize:vertical}
.field input::placeholder,.auto input::placeholder,.rep-inp::placeholder{color:#A3AAA6}
.field input:focus,.field select:focus,.field textarea:focus,.socio-row input:focus,.socio-row select:focus,.auto input:focus,.rep-sel:focus,.rep-inp:focus,.adv-campo input:focus{outline:none;border-color:rgba(23,107,70,.45);box-shadow:0 0 0 3px rgba(23,107,70,.13)}
.fin-live{display:flex;flex-wrap:wrap;gap:8px 22px;background:var(--em-l);border:1px solid rgba(23,107,70,.15);border-radius:var(--r2);padding:12px 16px;margin-top:14px;font-size:12px;color:var(--muted)}
.fin-live b{display:block;font-size:15.5px;color:var(--ink);font-weight:600}
.segmented,.seg-group{display:inline-flex;background:rgba(28,40,33,.055);border-radius:9px;padding:2px;width:fit-content;gap:2px}
.seg{border:0;background:transparent;padding:6px 14px;font-size:13px;font-weight:500;cursor:pointer;font-family:inherit;color:var(--muted);border-radius:7px;transition:background .15s,color .15s,box-shadow .15s}
.seg:hover{color:var(--txt)}
.seg.on,.seg-group .seg.on{background:var(--surf);color:var(--ink);font-weight:600;box-shadow:var(--sh1)}
.seg-group.sm .seg{padding:5px 11px;font-size:12.5px}
.socio-row{display:flex;gap:10px;margin-bottom:10px;align-items:center;flex-wrap:wrap}
.socio-row>input{flex:1;min-width:120px}
.socio-auto{flex:1;min-width:170px}.socio-calc{font-size:12px;color:var(--muted);white-space:nowrap}
.auto{position:relative;width:100%}
.auto-menu{position:absolute;top:calc(100% + 4px);left:0;right:0;background:rgba(255,255,255,.96);-webkit-backdrop-filter:blur(16px);backdrop-filter:blur(16px);border:1px solid var(--line2);border-radius:var(--r2);box-shadow:var(--sh3);z-index:20;overflow:hidden;padding:4px}
.auto-item{display:flex;justify-content:space-between;align-items:center;gap:10px;width:100%;text-align:left;border:0;background:transparent;padding:8px 10px;font-size:13.5px;cursor:pointer;font-family:inherit;color:var(--txt);border-radius:7px}
.auto-item:hover,.auto-item.hi{background:var(--em);color:#fff}
.auto-item.create{color:var(--em);font-weight:600}
.auto-item.create:hover,.auto-item.create.hi{color:#fff}
.auto-rg{font-size:11px;color:var(--muted);background:var(--bg2);border-radius:5px;padding:1px 6px;flex:none;font-weight:600}
.gen-sug{color:var(--em)}

/* vídeos (ficha) */
.videos-list{display:grid;grid-template-columns:repeat(auto-fill,minmax(300px,1fr));gap:14px}
.btn-video{align-self:flex-start}
.video-item{display:flex;flex-direction:column;gap:6px}
.video-obs{font-size:12px;color:var(--muted)}
.video-frame{aspect-ratio:16/9;border-radius:var(--r2);overflow:hidden;background:#000;width:100%}.video-frame iframe{width:100%;height:100%;border:0}

/* busca / relatórios / filtros */
.busca-grupo{margin-top:12px}
.busca-cat{font-size:12.5px;font-weight:600;color:var(--muted);margin-bottom:6px}
.sel-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(230px,1fr));gap:8px 16px;margin-top:6px}
.sel-item{display:flex;align-items:center;gap:8px;font-size:14px;padding:4px 0;cursor:pointer}
.sel-item input{width:17px;height:17px;flex-shrink:0}
.sel-item em{font-style:normal;font-size:12px;color:var(--muted2)}
.rep-busca{display:flex;gap:10px;align-items:center;flex-wrap:wrap}
.rep-sel{min-width:150px}
.rep-inp{flex:1;min-width:140px}
.rep-princ{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:12px;align-items:end}
.rep-campo label{display:block;font-size:12.5px;font-weight:500;color:var(--muted);margin-bottom:5px}
.rep-campo-busca{grid-column:1/-1}
.rep-busca-in{display:flex;gap:8px;align-items:center}
.adv-toggle{margin-top:12px}
.rep-resumo{margin-top:10px;font-size:14px;color:var(--txt)}.rep-resumo b{font-size:16px;color:var(--em)}
.rep-tools{display:flex;gap:10px;margin-bottom:12px;flex-wrap:wrap}
.filtro-chips{display:flex;flex-wrap:wrap;gap:6px;margin-top:10px}
.fchip{display:inline-flex;align-items:center;gap:6px;background:var(--em-l);border-radius:999px;padding:4px 6px 4px 11px;font-size:12.5px;color:var(--em);font-weight:500}
.fchip button{border:0;background:rgba(23,107,70,.14);color:var(--em);border-radius:50%;width:18px;height:18px;cursor:pointer;font-size:10px;line-height:1}
.fchip button:hover{background:var(--neg);color:#fff}
.sel-chips{max-height:150px;overflow:auto;padding:4px;border:1px dashed var(--line3);border-radius:var(--r2);margin-top:10px}
.adv-panel{margin-top:14px;border-top:1px solid var(--line);padding-top:14px;display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:14px}
.adv-grupo{background:var(--surf2);border:1px solid var(--line);border-radius:var(--r2);padding:12px 14px}
.adv-tit{font-size:13px;font-weight:600;color:var(--ink);margin-bottom:10px}
.adv-row{display:flex;gap:10px;flex-wrap:wrap}.adv-row .adv-campo{flex:1;min-width:110px}
.adv-campo{margin-bottom:10px}.adv-campo label{display:block;font-size:12px;color:var(--muted);margin-bottom:4px}
.adv-campo input{padding:8px 10px}
.chip-opts{display:flex;flex-wrap:wrap;gap:6px}
.chip-opt{border:1px solid var(--line2);background:var(--surf);border-radius:999px;padding:5px 12px;font-size:12.5px;font-weight:500;cursor:pointer;font-family:inherit;color:var(--muted);transition:.12s}
.chip-opt:hover{border-color:var(--line3);color:var(--txt)}
.chip-opt.on{background:var(--em-l);border-color:rgba(23,107,70,.3);color:var(--em)}

/* auditoria / pesagens / descendência */
.aud-resumo{display:grid;grid-template-columns:repeat(auto-fill,minmax(160px,1fr));gap:10px;margin-top:4px}
.aud-resumo>div{background:var(--surf);border:1px solid var(--line);border-radius:var(--r2);padding:10px 12px;display:flex;flex-direction:column;gap:2px}
.aud-resumo span{font-size:12px;color:var(--muted)}.aud-resumo b{font-size:20px;font-weight:600;color:var(--ink)}
.aud-filtros{display:flex;flex-wrap:wrap;gap:4px;background:rgba(28,40,33,.055);border-radius:10px;padding:3px;margin-bottom:14px;width:fit-content}
.aud-filtros .seg{border-radius:7px}
.aud-lista{display:flex;flex-direction:column;gap:10px}
.aud-item{border:1px solid var(--line);border-radius:var(--r2);padding:12px 14px;background:var(--surf)}
.aud-item.preficha{border-left:3px solid var(--em)}
.aud-item-h{display:flex;align-items:center;gap:10px;flex-wrap:wrap;font-size:15px}
.aud-item-b{margin-top:5px;line-height:1.5}
.aud-acts{margin-top:9px;display:flex;gap:8px}
.pes-kpis{display:flex;flex-wrap:wrap;gap:10px;margin-top:4px}
.pes-kpis>div{background:var(--surf);border:1px solid var(--line);border-radius:var(--r2);padding:8px 14px;display:flex;flex-direction:column;gap:1px;min-width:110px}
.pes-kpis span{font-size:12px;color:var(--muted)}.pes-kpis b{font-size:17px;font-weight:600;color:var(--ink)}
.pes-marcos{display:flex;flex-wrap:wrap;gap:8px;margin:4px 0 12px}
.marco-tag{font-size:12.5px;padding:5px 11px;border-radius:999px;background:var(--bg2)}
.marco-tag.nasc{background:var(--pos-l)}.marco-tag.desm{background:var(--champ-l)}.marco-tag.gmd{background:var(--info-l)}
.desc-sub{font-size:12.5px;font-weight:600;color:var(--muted);margin-bottom:6px}
.desc-lista{display:grid;grid-template-columns:repeat(auto-fill,minmax(220px,1fr));gap:8px}
.desc-item{border:1px solid var(--line);border-radius:var(--r2);padding:9px 12px;cursor:pointer;transition:.15s;background:var(--surf)}
.desc-item:hover{box-shadow:var(--sh2)}

/* IA / importação */
.ia-status{display:flex;align-items:center;gap:10px;font-size:14px;padding:12px 14px;border-radius:var(--r2);background:var(--surf);border:1px solid var(--line)}
.ia-status.erro{background:var(--neg-l);border-color:rgba(194,65,45,.25);color:var(--neg)}
.ia-status.ok{background:var(--pos-l);border-color:rgba(31,138,82,.25);color:var(--pos)}
.ia-spin{width:16px;height:16px;border:2px solid var(--line2);border-top-color:var(--em);border-radius:50%;animation:gira .8s linear infinite;flex-shrink:0}
.ia-previa{margin-top:14px;max-width:280px;max-height:280px;border-radius:var(--r2);border:1px solid var(--line)}
.ia-corpo{display:flex;gap:14px;margin-top:8px;flex-wrap:wrap}
.ia-thumb{width:90px;height:90px;object-fit:cover;border-radius:var(--r2);border:1px solid var(--line);cursor:pointer;flex-shrink:0}
.ia-dados{flex:1;min-width:200px}
.ia-campos{display:flex;flex-wrap:wrap;gap:5px 12px;font-size:13px}
.ia-campo{color:var(--muted)}.ia-campo b{color:var(--ink)}
.ia-faltando,.ia-baixa,.ia-dup{margin-top:6px;font-size:12.5px;border-radius:8px;padding:6px 10px}
.ia-faltando{color:var(--warn);background:var(--warn-l)}
.ia-baixa,.ia-dup{color:var(--neg);background:var(--neg-l)}
.imp-upload{display:flex;align-items:center;gap:16px;flex-wrap:wrap;margin-bottom:16px}
.imp-up-ico{width:48px;height:48px;border-radius:14px;display:flex;align-items:center;justify-content:center;font-size:22px;background:var(--em-l);color:var(--em);flex:none}
.imp-up-tit{font-size:16px;font-weight:600;color:var(--ink)}
.imp-filtros{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:14px}
.imp-card{margin-bottom:12px}
.imp-card.imp-red{border-color:rgba(194,65,45,.3)}
.imp-card.imp-rej{opacity:.5}
.imp-top{display:flex;justify-content:space-between;align-items:flex-start;gap:10px;margin-bottom:6px}
.imp-badge{font-size:11px;font-weight:600;padding:3px 9px;border-radius:999px}
.imp-badge.prenhez{background:var(--pos-l);color:var(--pos)}
.imp-badge.aspiracao{background:var(--champ-l);color:var(--champ-d)}
.imp-nome{font-size:16px;font-weight:600;color:var(--ink);margin-top:3px}
.imp-state{font-size:11px;font-weight:600;padding:3px 9px;border-radius:999px;background:var(--neg-l);color:var(--neg);white-space:nowrap}
.imp-meta{display:flex;flex-wrap:wrap;gap:4px 16px;font-size:13px;color:var(--muted);margin:6px 0}
.imp-meta b{color:var(--ink)}
.imp-flag{font-size:12.5px;border-radius:8px;padding:8px 11px;margin:8px 0 0;font-weight:500}
.imp-flag.ok{background:var(--pos-l);color:var(--pos)}
.imp-flag.conf{background:var(--neg-l);color:var(--neg)}
.imp-flag.dup{background:var(--warn-l);color:var(--warn)}
.imp-flag.gen{background:var(--info-l);color:var(--info)}
.imp-acts{display:flex;gap:8px;flex-wrap:wrap;margin-top:11px}

/* reprodução / situação */
.repro-kpis{display:grid;grid-template-columns:repeat(auto-fill,minmax(160px,1fr));gap:10px;margin-top:4px}
.repro-kpi{display:flex;flex-direction:column;gap:2px;align-items:flex-start;background:var(--surf2);border:1px solid var(--line);border-radius:var(--r2);padding:11px 13px;cursor:pointer;transition:transform .2s var(--ease),box-shadow .2s;font-family:inherit;text-align:left;color:var(--txt)}
.repro-kpi:hover{transform:translateY(-2px);box-shadow:var(--sh2);background:var(--surf)}
.repro-kpi span{font-size:12.5px;color:var(--muted)}
.repro-kpi b{font-size:22px;font-weight:600;color:var(--ink)}
.repro-kpi b.gold{color:var(--warn)}.repro-kpi b.neg{color:var(--neg)}
.sit-bar{display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap}
.sit-atual{display:flex;align-items:center;gap:8px;flex-wrap:wrap;font-size:14px}

/* linha do tempo */
.timeline{display:flex;flex-direction:column;padding-left:6px}
.tl-item{display:flex;gap:14px;padding:10px 0 10px 18px;border-left:2px solid var(--line);margin-left:5px;position:relative}
.tl-dot{position:absolute;left:-6px;top:15px;width:10px;height:10px;border-radius:50%;background:var(--em);box-shadow:0 0 0 3px var(--bg)}
.tl-top{display:flex;gap:10px;align-items:center;margin-bottom:3px}.tl-date{font-size:12px;color:var(--muted2)}

/* sócios */
.socio-card{display:flex;flex-direction:column;gap:12px}
.socio-top{display:flex;gap:12px;align-items:center}
.avatar{width:42px;height:42px;border-radius:50%;background:linear-gradient(135deg,#1E7F53,#0F3B2A);color:#fff;display:grid;place-items:center;font-weight:600;font-size:17px;flex:none}
.socio-name{font-size:16px;font-weight:600;color:var(--ink)}
.socio-lines{display:flex;flex-direction:column;gap:7px}
.socio-lines>div{display:flex;justify-content:space-between;gap:10px;font-size:13.5px;border-bottom:1px solid var(--line);padding-bottom:6px}
.socio-lines span{color:var(--muted)}.socio-lines b{color:var(--ink);font-weight:600}
.socio-parts{display:flex;flex-wrap:wrap;gap:6px}

/* vendas / compras adicionais */
.venda-form{margin-top:14px;background:var(--surf2);border:1px solid var(--line);border-radius:var(--r2);padding:16px}
.soc-hist{display:grid;grid-template-columns:1fr 1fr;gap:12px;margin:6px 0}
.soc-hist>div{background:var(--surf2);border:1px solid var(--line);border-radius:var(--r1);padding:8px 10px}
.venda-linha{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:8px}
.venda-linha .socio-auto{flex:1;min-width:140px}
.previa-soc{margin-top:10px;background:var(--surf2);border:1px solid var(--line);border-radius:var(--r1);padding:10px 12px}
.row-inline-mini{display:inline-flex;gap:6px;align-items:center;flex-wrap:wrap}
.aviso{background:var(--warn-l);color:var(--warn);border-radius:var(--r2);padding:10px 14px;font-size:13px;font-weight:600}

/* ---------- acesso ---------- */
.auth-bg{min-height:100vh;display:grid;place-items:center;padding:calc(24px + env(safe-area-inset-top,0px)) 20px calc(24px + env(safe-area-inset-bottom,0px));font-family:var(--f);color:var(--txt);-webkit-font-smoothing:antialiased;
  background:radial-gradient(60% 50% at 25% 30%,rgba(255,255,255,.9),transparent 70%),radial-gradient(50% 60% at 100% 100%,rgba(23,107,70,.08),transparent 70%),var(--bg)}
.auth-stage{width:min(980px,100%);display:grid;grid-template-columns:minmax(0,1fr) minmax(0,400px);align-items:center;gap:56px;animation:sobe .45s var(--ease)}
.auth-hero{display:grid;justify-items:center;text-align:center;gap:8px}
.auth-logo{width:min(300px,62%);filter:drop-shadow(0 18px 30px rgba(20,30,25,.12))}
.auth-name{font-size:26px;font-weight:700;letter-spacing:-.03em;color:var(--ink);margin-top:10px}
.auth-tag{font-size:14px;color:var(--muted)}
.auth-card{background:rgba(255,255,255,.82);-webkit-backdrop-filter:saturate(180%) blur(20px);backdrop-filter:saturate(180%) blur(20px);border:1px solid rgba(255,255,255,.9);border-radius:20px;box-shadow:var(--sh3);padding:28px 28px 22px}
.auth-eyebrow{font-size:12.5px;font-weight:600;color:var(--em)}
.auth-h{font-size:22px;font-weight:700;letter-spacing:-.025em;color:var(--ink);margin:4px 0 18px}
.auth-field{display:flex;flex-direction:column;gap:6px;margin-bottom:12px}
.auth-field span{font-size:13px;font-weight:500;color:var(--muted)}
.auth-field input{border:1px solid var(--line2);border-radius:11px;padding:12px 14px;font-size:16px;background:var(--surf);color:var(--ink);font-family:inherit;transition:border-color .15s,box-shadow .15s}
.auth-field input:focus{outline:none;border-color:rgba(23,107,70,.45);box-shadow:0 0 0 4px rgba(23,107,70,.13)}
.auth-btn{width:100%;margin-top:6px;padding:12px 18px;font-size:15px;border-radius:11px}
.auth-erro{background:var(--neg-l);color:var(--neg);border-radius:10px;padding:9px 12px;font-size:13px;margin-bottom:12px}
.auth-ok{background:var(--pos-l);color:var(--pos);border-radius:10px;padding:9px 12px;font-size:13px;margin-bottom:12px}
.auth-note{font-size:12.5px;color:var(--muted);margin-top:14px;text-align:center;line-height:1.5}
.auth-link{display:block;width:100%;margin-top:12px;background:transparent;border:0;color:var(--em);font-weight:600;font-size:14px;cursor:pointer;font-family:inherit;text-align:center}
.auth-link:hover{text-decoration:underline}
.auth-sec{display:flex;align-items:center;justify-content:center;gap:7px;margin-top:18px;padding-top:14px;border-top:1px solid var(--line);font-size:12px;color:var(--muted2);text-align:center}
.auth-sec::before{content:"";width:6px;height:6px;border-radius:50%;background:var(--pos);flex:none}
.auth-load{display:flex;align-items:center;justify-content:center;gap:12px;padding:18px 0;color:var(--muted);font-size:14px}
.load-ring{width:18px;height:18px;border:2px solid var(--line2);border-top-color:var(--em);border-radius:50%;animation:gira .8s linear infinite}

/* ---------- barra superior (celular) e salvamento ---------- */
.topbar{display:none;position:fixed;top:0;left:0;right:0;width:100%;z-index:70;background:rgba(246,244,239,.82);-webkit-backdrop-filter:saturate(180%) blur(20px);backdrop-filter:saturate(180%) blur(20px);border-bottom:1px solid var(--line);color:var(--txt);padding:8px 14px;align-items:center;gap:10px}
.burger{display:inline-flex;align-items:center;justify-content:center;width:40px;height:40px;background:transparent;border:0;border-radius:10px;color:var(--em);cursor:pointer;flex-shrink:0}
.burger:active{background:rgba(28,40,33,.06)}
.topbar-logo{width:34px}
.brand-mini{font-weight:700;font-size:15px;letter-spacing:-.015em;color:var(--ink);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.scrim{display:none}
.save-chip{display:inline-flex;align-items:center;gap:6px;font-size:12px;font-weight:500;padding:4px 10px;border-radius:999px;background:var(--surf);border:1px solid var(--line);white-space:nowrap;color:var(--muted)}
.save-chip .save-ic{font-size:11px;line-height:1}
.save-chip.pend{color:var(--warn)}
.save-chip.ok{color:var(--pos)}
.save-chip.err,.save-chip.off{color:var(--neg);background:var(--neg-l);border-color:transparent}
.save-retry{margin-left:4px;border:0;background:var(--neg);color:#fff;border-radius:999px;padding:3px 9px;font-size:11.5px;font-weight:600;cursor:pointer;font-family:inherit}
.topbar .save-chip{margin-left:auto}
.save-chip-desk{display:inline-flex}

/* ---------- Painel: gráficos expansíveis e análise detalhada ---------- */
.card-exp .card-h{display:flex;align-items:center;justify-content:space-between;gap:10px}
.exp-btn{display:inline-flex;align-items:center;gap:6px;border:1px solid var(--line2);background:var(--surf);color:var(--muted);font:inherit;font-size:12.5px;font-weight:500;padding:5px 11px;border-radius:999px;cursor:pointer;transition:background .18s,color .18s,border-color .18s,transform .18s var(--ease)}
.exp-btn:hover{background:var(--em-l);color:var(--em);border-color:rgba(23,107,70,.25)}
.exp-btn:active{transform:scale(.96)}
.chart-clk{cursor:zoom-in;border-radius:12px;transition:background .2s}
.chart-clk:hover{background:rgba(23,107,70,.025)}
.chart-clk:focus-visible{outline:2px solid rgba(23,107,70,.35);outline-offset:3px}
.card-exp{transition:box-shadow .25s var(--ease),transform .25s var(--ease)}
@media(hover:hover){.card-exp:hover{box-shadow:var(--sh2)}}
.an-bg{z-index:95}
.an-modal{width:min(1080px,100%);overflow:visible;animation:anEntra .32s var(--ease);background:var(--bg)}
.an-bg.saindo{animation:fundoSai .21s ease forwards}
.an-bg.saindo .an-modal{animation:anSai .21s ease forwards}
.an-head{position:sticky;top:0;z-index:3;display:flex;justify-content:space-between;align-items:center;gap:12px;padding:18px 22px 12px;background:var(--bg);border-radius:18px 18px 0 0}
.an-head h2{margin:2px 0 0;font-size:22px;font-weight:700;letter-spacing:-.02em;color:var(--ink)}
.an-filtros{display:flex;flex-wrap:wrap;gap:8px 10px;align-items:center;padding:0 22px 14px;border-bottom:1px solid var(--line)}
.an-body{padding:16px 22px 24px;display:flex;flex-direction:column;gap:14px}
.an-kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:10px}
.an-kpi{display:flex;flex-direction:column;gap:2px;text-align:left;font:inherit;color:inherit;background:var(--surf);border:1px solid var(--line);border-radius:14px;padding:12px 14px;box-shadow:var(--sh1);min-width:0;transition:border-color .2s,box-shadow .2s,transform .2s var(--ease)}
.an-kpi span{font-size:12.5px;font-weight:500;color:var(--muted)}
.an-kpi b{font-size:19px;font-weight:650;letter-spacing:-.015em;color:var(--ink);font-variant-numeric:tabular-nums;animation:entra .35s var(--ease)}
.an-kpi small{font-size:12px;color:var(--muted2);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.an-kpi.clk{cursor:pointer}
.an-kpi.clk:hover{border-color:rgba(23,107,70,.28);box-shadow:var(--sh2)}
.an-kpi.clk:active{transform:scale(.985)}
.an-kpi.on{border-color:var(--em);box-shadow:0 0 0 3px rgba(23,107,70,.12)}
.an-card{background:var(--surf);border:1px solid var(--line);border-radius:16px;padding:16px 18px;box-shadow:var(--sh1)}
.an-card-h{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:8px 12px;margin-bottom:10px;font-size:15px;font-weight:600;color:var(--ink)}
.an-chart{animation:entra .3s var(--ease)}
.an-chart .recharts-bar-rectangle path,.an-chart .recharts-rectangle{transition:fill-opacity .28s ease}
.an-chart .recharts-wrapper{cursor:pointer}
.an-chart .recharts-surface:focus,.an-chart .recharts-wrapper:focus{outline:none}
.an-nota{margin:8px 0 0}
.an-un{font-size:12px;font-weight:500;color:var(--muted2)}
.an-tip{background:rgba(255,255,255,.97);border:1px solid rgba(28,40,33,.1);border-radius:12px;padding:10px 12px;box-shadow:0 12px 30px rgba(20,30,25,.15);font-size:12.5px;min-width:170px;animation:tipEntra .16s ease-out;pointer-events:none}
.an-tip-t{font-weight:650;color:var(--ink);margin-bottom:6px}
.an-tip-l{display:flex;align-items:center;gap:7px;color:var(--muted);padding:1px 0}
.an-tip-l i{width:9px;height:9px;border-radius:3px;flex:none}
.an-tip-l b{margin-left:auto;color:var(--ink);font-weight:600;font-variant-numeric:tabular-nums;padding-left:12px}
.an-tip-h{margin-top:6px;padding-top:6px;border-top:1px solid var(--line);font-size:11px;color:var(--muted2)}
.an-faixas{display:flex;flex-direction:column;gap:4px;margin-top:12px}
.an-fx{display:grid;grid-template-columns:110px 1fr auto;align-items:center;gap:12px;border:0;background:transparent;font:inherit;color:inherit;text-align:left;padding:7px 10px;border-radius:10px;cursor:pointer;transition:background .2s,opacity .25s}
.an-fx:hover:not(:disabled){background:rgba(28,40,33,.04)}
.an-fx:disabled{cursor:default;opacity:.45}
.an-fx.on{background:var(--em-l)}
.an-fx.apaga{opacity:.5}
.an-fx-n{font-size:13px;font-weight:500;color:var(--txt)}
.an-fx-bar{height:8px;border-radius:99px;background:rgba(28,40,33,.06);overflow:hidden}
.an-fx-bar i{display:block;height:100%;border-radius:99px;transition:width .5s var(--ease)}
.an-fx-v{display:flex;align-items:baseline;gap:8px;min-width:78px;justify-content:flex-end;font-variant-numeric:tabular-nums}
.an-fx-v b{font-size:13.5px;color:var(--ink)}
.an-fx-v small{font-size:12px;color:var(--muted2);min-width:40px;text-align:right}
.an-lista{background:var(--surf);border:1px solid var(--line);border-radius:16px;box-shadow:var(--sh1);overflow:hidden;animation:entra .3s var(--ease)}
.an-lista-h{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:8px 12px;padding:14px 16px;border-bottom:1px solid var(--line);background:var(--surf2)}
.an-lista-h > div:first-child{display:flex;flex-direction:column;gap:1px;min-width:0}
.an-lista-h b{font-size:15px;font-weight:650;color:var(--ink)}
.an-lista-h span{font-size:12.5px;color:var(--muted)}
.an-lista-tools{display:flex;gap:8px;align-items:center;flex-wrap:wrap}
.an-vazio{padding:16px}
.an-rows{display:flex;flex-direction:column}
.an-row{display:grid;grid-template-columns:minmax(0,1fr) auto 14px;align-items:center;gap:14px;border:0;border-bottom:1px solid var(--line);background:transparent;font:inherit;color:inherit;text-align:left;padding:11px 16px;cursor:pointer;transition:background .18s}
.an-row:last-of-type{border-bottom:0}
.an-row:hover{background:rgba(23,107,70,.04)}
.an-row:active{background:rgba(23,107,70,.08)}
.an-row-main{display:flex;flex-direction:column;min-width:0}
.an-row-main b{font-size:14px;font-weight:600;color:var(--ink);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.an-row-main small{font-size:12px;color:var(--muted2);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.an-row-vals{display:flex;gap:18px}
.an-row-vals > span{display:flex;flex-direction:column;align-items:flex-end;min-width:64px}
.an-row-vals small{font-size:11px;color:var(--muted2)}
.an-row-vals b{font-size:13.5px;font-weight:600;color:var(--ink);font-variant-numeric:tabular-nums;white-space:nowrap}
.an-row-vals .pos b{color:var(--pos)}.an-row-vals .neg b{color:var(--neg)}.an-row-vals .gold b{color:var(--champ-d)}.an-row-vals .muted b{color:var(--muted)}
.an-row-go{font-size:20px;color:var(--muted2);line-height:1}
.an-mais{margin:10px auto 12px;display:block}
@keyframes anEntra{from{opacity:.001;transform:translateY(10px) scale(.975)}to{opacity:1;transform:none}}
@keyframes anSai{from{opacity:1;transform:none}to{opacity:0;transform:translateY(8px) scale(.98)}}
@keyframes fundoSai{from{opacity:1}to{opacity:0}}
@keyframes tipEntra{from{opacity:0;transform:translateY(3px)}to{opacity:1;transform:none}}
@keyframes folhaSai{from{transform:none;opacity:1}to{transform:translateY(60px);opacity:0}}
@media(max-width:560px){
  .an-head{padding:16px 16px 10px;border-radius:16px 16px 0 0}
  .an-head h2{font-size:20px}
  .an-filtros{padding:0 16px 12px;gap:8px}
  .an-filtros .seg-group{flex:1 1 100%}.an-filtros .seg-group .seg{flex:1}
  .an-filtros .df-sel{flex:1 1 calc(50% - 4px);max-width:none;min-width:0}
  .an-body{padding:12px 12px calc(28px + env(safe-area-inset-bottom,0px));gap:12px}
  .an-kpis{grid-template-columns:1fr 1fr;gap:8px}
  .an-kpis > :last-child:nth-child(odd){grid-column:1/-1}
  .an-kpi{padding:10px 12px}.an-kpi b{font-size:16px}
  .an-kpi small{white-space:normal}
  .an-card{padding:12px}
  .an-card-h .seg-group{width:100%}.an-card-h .seg-group .seg{flex:1}
  .an-fx{grid-template-columns:88px 1fr auto;gap:8px;padding:8px 6px}
  .an-row{grid-template-columns:minmax(0,1fr) 12px;gap:6px 10px;padding:11px 12px}
  .an-row-vals{grid-column:1;grid-row:2;gap:14px;justify-content:flex-start}
  .an-row-vals > span{align-items:flex-start;min-width:0}
  .an-row-go{grid-column:2;grid-row:1/3}
  .an-lista-h{padding:12px}
  .an-bg.saindo .an-modal{animation:folhaSai .21s ease forwards}
  .exp-btn span{display:none}.exp-btn{padding:6px 8px}
}
.card-h-tools{display:flex;gap:8px;align-items:center;flex-wrap:wrap}

/* ---------- gráficos vivos (foco por mouse/toque) ---------- */
.bv-wrap{position:relative;-webkit-tap-highlight-color:transparent}
.bv-wrap .recharts-wrapper,.bv-wrap svg{outline:none}
.bv .bv-corpo{transition:opacity .3s var(--ease),filter .3s var(--ease)}
.bv.apaga .bv-corpo{opacity:.3}
.bv.marcado .bv-corpo{opacity:1}
.bv.ativo .bv-corpo{filter:drop-shadow(0 6px 12px rgba(23,107,70,.26))}
.bv-fx{animation:bvForma .42s cubic-bezier(.2,.8,.2,1) both}
.bv-traco{stroke-width:1.3;stroke-dasharray:100;stroke-dashoffset:100;opacity:.85;animation:bvTraco .7s cubic-bezier(.4,0,.2,1) .05s forwards}
.bv-pts{animation:bvPts .5s ease .1s both;filter:drop-shadow(0 0 2.5px rgba(217,188,114,.9))}
.bv-luz{transform:translate(var(--mx,-300px),var(--my,-300px));mix-blend-mode:screen;pointer-events:none}
.bv-rot{font-size:11.5px;font-weight:650;fill:var(--ink);font-variant-numeric:tabular-nums;animation:bvRot .26s var(--ease) both;pointer-events:none}
.bv-feixe{animation:bvFeixe .22s ease both}
@keyframes bvForma{from{opacity:0;transform:scale(.35)}to{opacity:1;transform:none}}
@keyframes bvTraco{to{stroke-dashoffset:0}}
@keyframes bvPts{from{opacity:0}to{opacity:1}}
@keyframes bvRot{from{opacity:0;transform:translateY(4px)}to{opacity:1;transform:none}}
@keyframes bvFeixe{from{opacity:0}to{opacity:1}}
@media(hover:none),(pointer:coarse){.bv.ativo .bv-corpo{filter:none}.bv-pts{filter:none}.an-tip{padding:7px 10px;min-width:0;font-size:12px;box-shadow:0 6px 18px rgba(20,30,25,.14)}.an-tip-t{margin-bottom:3px}.an-tip-h{display:none}}
/* camada holográfica contínua (canvas sobre o gráfico, abaixo do tooltip) */
.bv-tela{position:absolute;left:0;top:0;width:100%;height:100%;pointer-events:none;z-index:1;animation:bvTela 1.2s ease .3s both}
@keyframes bvTela{from{opacity:0}to{opacity:1}}
@media(prefers-reduced-motion:reduce){.bv-tela{display:none}}
/* indicadores financeiros clicáveis */

.fh-clk{cursor:pointer;transition:transform .25s var(--ease),box-shadow .25s var(--ease)}
@media(hover:hover){.fh-clk:hover{transform:translateY(-2px);box-shadow:var(--sh2)}.fh-main.fh-clk:hover{box-shadow:0 14px 34px rgba(15,59,42,.28)}}
.fh-clk:active{transform:scale(.985)}
.fh-clk:focus-visible{outline:2px solid rgba(23,107,70,.4);outline-offset:3px}
/* destaque do cartão de origem enquanto a análise está aberta */
.card-foco{box-shadow:0 0 0 2px rgba(23,107,70,.28),var(--sh2)!important}
/* expansão com continuidade: cartão fantasma do cartão até a janela */
.an-fantasma{display:none;position:fixed;z-index:4;pointer-events:none;transform-origin:0 0;border-radius:18px;background:linear-gradient(180deg,#FFFFFF,#F7F5F0);box-shadow:0 0 0 1px rgba(23,107,70,.16),0 30px 70px rgba(15,40,28,.22);overflow:hidden;will-change:transform,opacity}
.an-fantasma::after{content:"";position:absolute;inset:0;background:linear-gradient(115deg,transparent 30%,rgba(201,169,97,.20) 46%,rgba(23,107,70,.10) 54%,transparent 70%);background-size:250% 100%;animation:anVarre .55s ease-out both}
@keyframes anVarre{from{background-position:120% 0}to{background-position:-30% 0}}
.an-modal.com-origem{animation:none}
.an-modal .an-filtros{animation:anProg .38s var(--ease) .08s both}
.an-modal .an-body > *{animation:anProg .42s var(--ease) both}
.an-modal .an-body > :nth-child(1){animation-delay:.12s}
.an-modal .an-body > :nth-child(2){animation-delay:.19s}
.an-modal .an-body > :nth-child(3){animation-delay:.26s}
.an-modal .an-body > :nth-child(4){animation-delay:.32s}
@keyframes anProg{from{opacity:0;transform:translateY(10px)}to{opacity:1;transform:none}}
.an-bg{transition:background-color .3s ease}
.an-bg.saindo-fantasma{background-color:transparent;-webkit-backdrop-filter:none;backdrop-filter:none}
.an-filtro-nota{font-size:12px;color:var(--muted2)}
@media(max-width:560px){.an-modal.com-origem{animation:none}.an-filtro-nota{flex:1 1 100%}}

/* ---------- reprodução: aspirações, prenhezes e banco de embriões ---------- */
.badge-info{background:var(--info-l);color:var(--info)}
.btn-danger-solid{background:var(--neg);color:#fff}
.btn-danger-solid:hover{filter:brightness(.95)}
.btn:disabled{opacity:.45;cursor:not-allowed;transform:none}
.rp-pag{display:flex;flex-direction:column;gap:16px}
.rp-topo{display:flex;gap:12px;align-items:center;justify-content:space-between;flex-wrap:wrap}
.rp-kpis{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:12px}
.rp-tabs{display:flex;gap:6px;flex-wrap:wrap}
.rp-tabs button{font-family:inherit;border:1px solid var(--line2);background:var(--surf);border-radius:999px;padding:8px 14px;font-size:13px;font-weight:600;color:var(--muted);cursor:pointer;min-height:40px;display:inline-flex;gap:8px;align-items:center;transition:background .15s,color .15s}
.rp-tabs button b{font-size:11.5px;background:var(--bg2);border-radius:99px;padding:2px 8px;font-variant-numeric:tabular-nums;color:var(--txt)}
.rp-tabs button.on{background:var(--forest);border-color:var(--forest);color:#fff}
.rp-tabs button.on b{background:rgba(255,255,255,.18);color:#fff}
.rp-filtros{display:flex;gap:10px;flex-wrap:wrap;align-items:center}
.rp-filtros select{font-family:inherit;font-size:13.5px;padding:8px 10px;border:1px solid var(--line2);border-radius:10px;background:var(--surf);color:var(--txt);min-height:40px;max-width:100%}
.rp-grid{grid-template-columns:repeat(auto-fill,minmax(300px,1fr))}
.rp-card{font-family:inherit;text-align:left;width:100%;cursor:pointer;background:var(--surf);border:1px solid var(--line);border-radius:var(--r3);padding:16px 18px;display:flex;flex-direction:column;gap:9px;color:var(--txt);box-shadow:var(--sh1);transition:transform .2s var(--ease),box-shadow .2s,border-color .2s}
@media(hover:hover){.rp-card:hover{transform:translateY(-2px);box-shadow:var(--sh2);border-color:rgba(23,107,70,.25)}}
.rp-card.on{border-color:var(--em);box-shadow:0 0 0 3px rgba(23,107,70,.14)}
.rp-card:focus-visible{outline:2px solid var(--em);outline-offset:2px}
.rp-card-h{display:flex;gap:10px;align-items:flex-start;justify-content:space-between}
.rp-t{font-size:15px;font-weight:650;letter-spacing:-.01em;color:var(--ink);min-width:0;overflow-wrap:anywhere}
.rp-meta{font-size:12.5px;color:var(--muted)}
.rp-prox{font-size:12.5px;font-weight:600;color:var(--em)}
.rp-chips{display:flex;gap:6px;flex-wrap:wrap}
.rp-chip{display:inline-flex;align-items:center;gap:4px;font-size:11.5px;font-weight:600;padding:3px 9px;border-radius:999px;background:var(--bg2);color:var(--muted)}
.rp-chip.o-banco{background:var(--info-l);color:var(--info)}
.rp-chip.o-compra{background:var(--champ-l);color:var(--champ-d)}
.rp-chip.o-aspiracao{background:var(--em-l);color:var(--em)}
.rp-chip.o-existente{background:var(--info-l);color:var(--info)}
.rp-chip.o-parceiro{background:var(--info-l);color:var(--info)}
.rp-chip.o-outra{background:var(--bg2);color:var(--muted)}
.rp-chip-x{border:0;background:transparent;color:inherit;font:inherit;font-size:14px;line-height:1;padding:0 0 0 4px;cursor:pointer}
.rp-vinc{display:inline-flex;align-items:center;gap:6px;margin-top:6px;font-size:12px;font-weight:600;color:var(--em)}
.rp-vinc button{border:0;background:transparent;color:var(--muted);font:inherit;font-weight:500;text-decoration:underline;cursor:pointer;padding:0}
.rp-exc{margin-right:auto;color:var(--neg,#B4463A)}
.ac-emb{display:flex;align-items:center;gap:7px;width:100%;margin-top:2px;padding:6px 10px;border:1px solid rgba(23,107,70,.16);border-radius:10px;background:rgba(23,107,70,.05);color:var(--muted);font:inherit;font-size:12.5px;text-align:left;cursor:pointer;transition:background .15s,border-color .15s}
.ac-emb:hover{background:rgba(23,107,70,.09);border-color:rgba(23,107,70,.3)}
.ac-emb b{color:var(--em);font-weight:700}
.ac-emb i{width:7px;height:7px;border-radius:50%;background:var(--em);box-shadow:0 0 0 3px rgba(23,107,70,.14);flex:none}
.rp-doa{grid-template-columns:repeat(auto-fit,minmax(130px,1fr))}
.rp-cruz{display:grid;gap:6px}
.rp-cruz>div{display:flex;flex-wrap:wrap;align-items:baseline;gap:4px 10px;padding:9px 12px;border:1px solid var(--line);border-radius:var(--r2);background:var(--surf)}
.rp-cruz small{font-size:11.5px;color:var(--muted)}
.rp-cruz span{margin-left:auto;font-size:12.5px;color:var(--muted)}
.rp-tl{list-style:none;margin:0;padding:0 0 0 16px;border-left:2px solid var(--line)}
.rp-tl>li{position:relative;padding:0 0 14px 4px}
.rp-tl>li::before{content:"";position:absolute;left:-23px;top:5px;width:10px;height:10px;border-radius:50%;background:var(--surf);border:2px solid #7F9BBF}
.rp-tl>li.prod::before{border-color:var(--em);background:var(--em)}
.rp-tl>li.saida::before{border-color:#C9AE74}
.rp-tl-h{font-size:13.5px}
/* situação dos registros reprodutivos: o card inteiro recebe um grifo suave da cor do status */
.rp-card.st-neutro{background:var(--surf)}
.rp-card.st-aguarda{background:linear-gradient(180deg,#FBF4DF,#FDF9EE);border-color:rgba(176,134,40,.30);box-shadow:0 1px 2px rgba(176,134,40,.08),inset 0 1px 0 rgba(255,255,255,.7)}
.rp-card.st-ok{background:linear-gradient(180deg,#E6F1EA,#F1F7F3);border-color:rgba(23,107,70,.28);box-shadow:0 1px 2px rgba(23,107,70,.07),inset 0 1px 0 rgba(255,255,255,.7)}
.rp-card.st-falha{background:linear-gradient(180deg,#F8E9E6,#FBF2F0);border-color:rgba(164,68,58,.26);box-shadow:0 1px 2px rgba(164,68,58,.07),inset 0 1px 0 rgba(255,255,255,.7)}
@media(hover:hover){.rp-card.st-aguarda:hover{border-color:rgba(176,134,40,.48);box-shadow:0 10px 24px rgba(176,134,40,.12)}
  .rp-card.st-ok:hover{border-color:rgba(23,107,70,.45);box-shadow:0 10px 24px rgba(23,107,70,.10)}
  .rp-card.st-falha:hover{border-color:rgba(164,68,58,.42);box-shadow:0 10px 24px rgba(164,68,58,.10)}}
.rp-card.atraso{border-color:rgba(164,68,58,.40)}
.rp-card.banco-faixa{box-shadow:inset 4px 0 0 var(--info),var(--sh1)}
@media(hover:hover){.rp-card.banco-faixa:hover{box-shadow:inset 4px 0 0 var(--info),var(--sh2)}}
.rp-dot{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:6px;vertical-align:1px;border:1px solid rgba(0,0,0,.12)}
.rp-dot.e-ativos{background:#EFD99A}.rp-dot.e-concluidos{background:#9FCBB2}.rp-dot.e-sem{background:#E2ABA3}.rp-dot.e-inativos{background:linear-gradient(90deg,#9FCBB2 50%,#E2ABA3 50%)}.rp-dot.e-todos{background:linear-gradient(90deg,#EFD99A 33%,#9FCBB2 33% 66%,#E2ABA3 66%)}
.repro-hist{display:flex;flex-wrap:wrap;gap:6px 16px;margin-top:12px;padding-top:10px;border-top:1px solid var(--line);font-size:12.5px;color:var(--muted)}
.repro-hist>span:first-child{font-weight:650;color:var(--ink);text-transform:uppercase;letter-spacing:.04em;font-size:11px}
.repro-hist b{color:var(--ink);font-variant-numeric:tabular-nums}
.rp-banco-selo{align-self:flex-start;display:inline-flex;align-items:center;gap:4px;background:var(--info-l);color:var(--info);border-radius:999px;padding:2px 9px;font-size:12px;font-weight:600}
.rp-banco-selo.mini{margin-left:6px;padding:0 7px;font-size:11px;vertical-align:middle}
.dt-orig{display:inline-block;margin-left:6px;padding:0 7px;border-radius:999px;font-size:10.5px;font-style:normal;font-weight:600;letter-spacing:.02em;vertical-align:middle;line-height:17px}
.dt-orig.estimada{background:var(--info-l);color:var(--info);border:1px dashed rgba(63,110,140,.45)}
.dt-orig.informada{background:var(--warn-l);color:#8A5A12}
.dt-orig.confirmada{background:var(--pos-l);color:var(--pos)}
.dt-hint{display:block;margin-top:5px;font-size:12px;color:var(--muted);line-height:1.45}
.dt-hint .rp-infolink{margin-left:4px}
.dt-par{display:block;margin-top:6px;font-size:11.5px;text-align:left}
.dt-params{border:1px solid var(--line);border-radius:var(--r2,10px);padding:12px 14px;background:var(--surf)}
.dt-params-acts{display:flex;gap:8px;justify-content:flex-end;flex-wrap:wrap;margin-top:8px}
.clone-box{border:1px solid rgba(201,174,116,.55);background:rgba(201,174,116,.10);border-radius:10px;padding:10px 12px;gap:8px}
.clone-box.sug{border-style:dashed}
.clone-acts{display:flex;gap:8px;flex-wrap:wrap;margin-top:6px}
.clone-dica{display:block;margin-top:5px;font-size:12px;color:#7A6232;line-height:1.45}
.clone-dica .rp-infolink{margin-left:6px}
.clone-gen{margin:0 0 10px}
.clone-gen-l{display:grid;grid-template-columns:repeat(auto-fill,minmax(180px,1fr));gap:8px 16px}
.clone-gen-l div{display:flex;flex-direction:column;gap:2px}.clone-gen-l span{font-size:11.5px;color:var(--muted)}
.clone-gen-l p{grid-column:1/-1;margin:4px 0 0}
.clone-link{font-size:12.5px;text-align:left}
.clone-l{margin-top:-6px}
.clone-painel{margin:0 0 16px;padding:0;overflow:hidden;border-color:rgba(201,174,116,.55)}
.clone-painel-h{width:100%;display:flex;justify-content:space-between;align-items:center;gap:12px;padding:12px 16px;background:rgba(201,174,116,.10);border:0;cursor:pointer;font:inherit;color:var(--txt);text-align:left}
.clone-painel-b{padding:10px 16px 14px;display:flex;flex-direction:column;gap:10px}
.clone-item{border-top:1px solid var(--line);padding-top:10px;display:flex;flex-direction:column;gap:6px}
.clone-outro{display:inline-flex;gap:6px;align-items:center;min-width:220px}
.clone-vinc{border-top:1px solid var(--line);padding-top:10px;font-size:13px}
.clone-dicas{display:flex;flex-direction:column;gap:4px;margin:0 0 12px}
.dt-lista{display:flex;flex-direction:column;gap:6px;margin-top:4px}
.dt-lista div{display:flex;flex-wrap:wrap;gap:4px 10px;font-size:13px}
.rp-sitbar{display:flex;flex-wrap:wrap;align-items:center;gap:10px 18px;margin:16px 0 8px}
.rp-sitbar .rp-tabs{margin:0}
.rp-ocultar{display:inline-flex;align-items:center;gap:7px;font-size:13px;color:var(--muted);cursor:pointer}
.rp-tl-reg{margin-top:6px}
.rp-tl-reg>li.futuro::before{border-style:dashed;border-color:#9CC5AF;background:var(--surf)}
.rp-tl-links{display:flex;flex-wrap:wrap;gap:5px;margin-top:5px}
.rp-tl-links button{font:inherit;font-size:12px;padding:2px 9px;border-radius:999px;border:1px solid rgba(23,107,70,.22);background:rgba(23,107,70,.06);color:var(--em);cursor:pointer}
.rp-tl-links button:hover{background:rgba(23,107,70,.12)}
.rp-escopo{display:inline-flex}
.rp-escopo .seg b{font-weight:600;opacity:.6;margin-left:4px;font-size:12px}
.rp-modo{margin:0 0 14px;display:flex}
.rp-modo .seg{flex:1}
.rp-vincbox{display:flex;flex-direction:column;gap:10px;margin-top:6px}
.rp-vinc-res{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.rp-vinc-res>div{border:1px solid var(--line);border-radius:12px;padding:10px 12px;display:flex;flex-direction:column;gap:2px;background:var(--surf)}
.rp-vinc-res span{font-size:11.5px;color:var(--muted);text-transform:uppercase;letter-spacing:.04em}
.rp-vinc-res em{font-style:normal;font-size:12.5px;color:var(--muted)}
.rp-opcoes{display:flex;flex-direction:column;gap:6px;max-height:300px;overflow:auto;margin:4px 0 10px;padding:2px}
.rp-opcao{text-align:left;border:1px solid var(--line);background:var(--surf);border-radius:12px;padding:9px 12px;display:flex;flex-direction:column;gap:2px;cursor:pointer;font:inherit;color:inherit;position:relative}
.rp-opcao:hover{border-color:rgba(23,107,70,.35)}
.rp-opcao.on{border-color:var(--em);background:rgba(23,107,70,.07);box-shadow:0 0 0 3px rgba(23,107,70,.12)}
.rp-opcao span{font-size:12.5px;color:var(--muted)}
.rp-compat{position:absolute;top:9px;right:10px;font-style:normal;font-size:11px;color:var(--em);background:rgba(23,107,70,.08);border-radius:999px;padding:1px 8px}
.rp-acoes-l{display:flex;flex-wrap:wrap;gap:4px 16px;margin-top:6px}
.rp-infolink{border:0;background:transparent;padding:0;font:inherit;font-weight:600;color:var(--em);cursor:pointer;text-align:left}
.rp-infolink:hover{text-decoration:underline}
@media (max-width:640px){.rp-vinc-res{grid-template-columns:1fr}.rp-modo{flex-direction:column}}
.rp-grupo{background:var(--surf);border:1px solid var(--line);border-radius:var(--r3);padding:14px 16px;box-shadow:var(--sh1);display:flex;flex-direction:column;gap:10px}
.rp-grupo-h{display:flex;justify-content:space-between;align-items:flex-start;gap:12px}
.rp-grupo-h>div{display:flex;flex-direction:column;gap:2px;min-width:0}
.rp-grupo-h .rp-saldo small{white-space:nowrap}
.rp-embs{display:grid;grid-template-columns:repeat(auto-fill,minmax(96px,1fr));gap:6px}
.rp-emb{font-family:inherit;text-align:left;display:flex;flex-direction:column;gap:1px;padding:8px 10px;border:1px solid var(--line);border-radius:10px;background:var(--surf2,#FAFAF7);color:var(--txt);cursor:pointer;transition:background .15s,border-color .15s,box-shadow .15s}
.rp-emb b{font-size:13px;font-weight:700;color:var(--em)}
.rp-emb small{font-size:11px;color:var(--muted);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.rp-emb:hover{border-color:rgba(23,107,70,.3)}
.rp-emb.on{border-color:var(--em);box-shadow:0 0 0 2px rgba(23,107,70,.15);background:rgba(23,107,70,.05)}
.rp-emb.fora b{color:var(--muted)}
.rp-emb.fora{opacity:.75}
.rp-ecards{display:flex;flex-direction:column;gap:6px}
.rp-ecard{font-family:inherit;width:100%;display:flex;align-items:center;justify-content:space-between;gap:10px;padding:9px 12px;border:1px solid var(--line);border-radius:12px;background:var(--surf);color:var(--txt);cursor:pointer;text-align:left;transition:background .15s,border-color .15s,box-shadow .15s}
.rp-ecard:hover{border-color:rgba(23,107,70,.3)}
.rp-ecard.on{border-color:var(--em);box-shadow:0 0 0 2px rgba(23,107,70,.15);background:rgba(23,107,70,.04)}
.rp-ecard.fora{opacity:.78}
.rp-ecard.st-ok{background:linear-gradient(180deg,#E6F1EA,#F1F7F3);border-color:rgba(23,107,70,.28)}
.rp-ecard.st-falha{background:linear-gradient(180deg,#F8E9E6,#FBF2F0);border-color:rgba(164,68,58,.26)}
.rp-ecard.st-outro{background:#F3F2EE;border-color:var(--line)}
.rp-ecard-l{display:flex;flex-direction:column;gap:1px;min-width:0}
.rp-ecard-l b{font-size:13.5px;font-weight:700;letter-spacing:.01em}
.rp-ecard-l small{font-size:11.5px;color:var(--muted);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.rp-ecard .badge{white-space:nowrap;flex:none}
.rp-bloco{margin:16px 0 6px;font-size:11.5px;font-weight:700;letter-spacing:.08em;text-transform:uppercase;color:var(--muted)}
.rp-ro{background:var(--bg2)!important;color:var(--txt)}
.rp-semrgd{display:flex;flex-wrap:wrap;align-items:center;gap:8px;padding:9px 12px;border-radius:var(--r2);background:var(--warn-l);color:var(--warn);font-size:13px;font-weight:600}
.rp-semrgd button{border:0;background:transparent;color:inherit;font:inherit;text-decoration:underline;cursor:pointer;padding:0}
.rp-diag{margin-top:6px}
.rp-versao{position:fixed;left:50%;top:14px;transform:translateX(-50%);z-index:300;display:flex;align-items:center;gap:12px;padding:10px 14px 10px 16px;border-radius:14px;background:#13241C;color:#fff;font-size:13.5px;box-shadow:0 10px 30px rgba(0,0,0,.25);max-width:calc(100vw - 32px)}
.rp-versao button{border:0;background:var(--champ,#B89A5E);color:#13241C;font:inherit;font-weight:700;padding:6px 12px;border-radius:9px;cursor:pointer;white-space:nowrap}
.rp-conflito{display:flex;flex-direction:column;gap:8px;padding:12px 14px;margin:4px 0 10px;border-radius:var(--r2);background:var(--warn-l);color:var(--warn);font-size:13px}
.rp-conflito>b{font-size:13.5px}
.rp-conf-i{display:flex;flex-direction:column;gap:6px;color:var(--txt)}
.rp-conf-i em{font-style:normal;font-weight:700;color:var(--warn)}
.rp-conf-i>div{display:flex;flex-wrap:wrap;gap:6px}
.rp-link{align-self:flex-start;border:0;background:transparent;color:var(--muted);font:inherit;font-size:12px;text-decoration:underline;cursor:pointer;padding:4px 0 0}
.rp-todos{display:flex;align-items:center;gap:8px;font-size:13px;font-weight:600;color:var(--txt);margin:2px 0 4px}
.rp-aviso-mig{display:flex;gap:12px;align-items:flex-start;justify-content:space-between;margin-bottom:14px}
.rp-aviso-mig ul{margin:6px 0 0;padding-left:18px;font-weight:500}
.rp-tl ul{margin:4px 0 0;padding-left:18px;font-size:12.5px;color:var(--muted)}
.rp-tl ul li{margin:1px 0}
.rp-gest{display:flex;flex-direction:column;gap:5px}
.rp-gest-t{display:flex;justify-content:space-between;gap:8px;font-size:12px;color:var(--muted);font-variant-numeric:tabular-nums}
.rp-gest-t b{color:var(--txt);font-weight:600}
.rp-gest-b{height:6px;background:var(--bg2);border-radius:99px;overflow:hidden}
.rp-gest-b i{display:block;height:100%;background:var(--em);border-radius:99px}
.rp-gest-b i.late{background:var(--neg)}
.rp-dest{display:flex;height:7px;border-radius:99px;overflow:hidden;background:var(--bg2);gap:2px}
.rp-dest i{display:block;height:100%}
.rp-legenda{display:flex;gap:14px;flex-wrap:wrap;font-size:12px;color:var(--muted)}
.rp-legenda span{display:inline-flex;gap:6px;align-items:center}
.rp-legenda i{width:10px;height:10px;border-radius:3px;display:inline-block}
.rp-sec .rp-linha{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:12px}
.rp-cadeia{display:flex;gap:8px;flex-wrap:wrap;align-items:stretch;margin-bottom:14px}
.rp-elo{font-family:inherit;flex:1 1 150px;min-width:0;text-align:left;border:1px solid var(--line2);border-radius:var(--r2);padding:9px 12px;background:var(--surf);display:flex;flex-direction:column;gap:2px;color:var(--txt)}
button.rp-elo{cursor:pointer;transition:background .15s,border-color .15s}
button.rp-elo:hover{background:var(--surf2);border-color:rgba(23,107,70,.3)}
.rp-elo.atual{border-color:var(--em);background:var(--em-l)}
.rp-elo.vazio{border-style:dashed;color:var(--muted)}
.rp-elo span{font-size:11px;font-weight:700;letter-spacing:.05em;text-transform:uppercase;color:var(--muted)}
.rp-elo b{font-size:13.5px;font-weight:600;overflow-wrap:anywhere}
.rp-seta{align-self:center;color:var(--champ);font-weight:700}
.rp-funil{display:flex;flex-direction:column;gap:8px;margin-bottom:10px}
.rp-fl{display:grid;grid-template-columns:170px minmax(0,1fr) 44px;gap:12px;align-items:center;font-size:13px}
.rp-fl-b{height:10px;background:var(--bg2);border-radius:99px;overflow:hidden}
.rp-fl-b i{display:block;height:100%;background:var(--em);border-radius:99px}
.rp-fl b{text-align:right;font-variant-numeric:tabular-nums}
.rp-ind{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px;margin:12px 0}
.rp-ind div{background:var(--surf);border:1px solid var(--line);border-radius:var(--r2);padding:11px 13px;display:flex;flex-direction:column;gap:2px}
.rp-ind span,.rp-ind small{font-size:12px;color:var(--muted)}
.rp-ind b{font-size:18px;font-variant-numeric:tabular-nums}
.rp-sub{font-size:12px;font-weight:700;letter-spacing:.06em;text-transform:uppercase;color:var(--muted);margin:16px 0 8px;display:flex;gap:8px;flex-wrap:wrap;align-items:baseline}
.rp-sub small{text-transform:none;letter-spacing:0;font-weight:500}
.rp-prow{font-family:inherit;width:100%;text-align:left;display:flex;gap:12px;align-items:center;justify-content:space-between;padding:10px 13px;margin-bottom:6px;border:1px solid var(--line);border-radius:var(--r2);background:var(--surf);cursor:pointer;color:var(--txt);transition:background .15s,border-color .15s}
.rp-prow:hover{background:var(--surf2);border-color:rgba(23,107,70,.25)}
.rp-prow span:first-child{display:flex;flex-direction:column;gap:1px;min-width:0}
.rp-prow small{font-size:12px;color:var(--muted)}
.rp-pordoa{display:flex;flex-direction:column;gap:8px}
.rp-cols{display:flex;flex-wrap:wrap;gap:18px;align-items:flex-start}
.rp-lista{flex:1 1 320px;min-width:0;display:flex;flex-direction:column;gap:10px}
.rp-det{flex:999 1 520px;min-width:0;display:flex;flex-direction:column}
.rp-det-h{display:flex;gap:14px;justify-content:space-between;align-items:flex-start;flex-wrap:wrap}
.rp-det-h h2{margin:2px 0 8px;font-size:22px}
.rp-acoes{display:flex;gap:8px;flex-wrap:wrap}
.rp-saldo{display:flex;flex-direction:column;align-items:flex-end;line-height:1}
.rp-saldo b{font-size:24px;color:var(--em);font-variant-numeric:tabular-nums;letter-spacing:-.02em}
.rp-saldo b.zero{color:var(--muted2)}
.rp-saldo small{font-size:11.5px;color:var(--muted);margin-top:3px}
.rp-saldos{display:grid;grid-template-columns:repeat(auto-fit,minmax(96px,1fr));gap:8px;margin-bottom:6px}
.rp-saldos div{background:var(--surf2);border:1px solid var(--line);border-radius:var(--r2);padding:10px 12px;display:flex;flex-direction:column;gap:2px}
.rp-saldos span{font-size:11.5px;color:var(--muted)}
.rp-saldos b{font-size:17px;font-variant-numeric:tabular-nums}
.rp-saldos .final{background:var(--em-l);border-color:rgba(23,107,70,.25)}
.rp-saldos .final b{color:var(--em)}
.rp-det .info-grid{margin:10px 0}
.rp-tbl .r{text-align:right}
.rp-tbl .badge{white-space:nowrap}
.rp-tbl td.pos{color:var(--pos);font-weight:600}.rp-tbl td.neg{color:var(--neg);font-weight:600}
.tab-num{font-variant-numeric:tabular-nums}
.rp-rodape{display:flex;justify-content:flex-end;margin-top:12px}
.rp-vazio{display:flex;flex-direction:column;gap:6px;align-items:flex-start}
/* janelas de ação */
.folha{width:min(640px,100%);background:var(--surf)}
.folha-h{position:relative;padding:20px 64px 14px 24px;border-bottom:1px solid var(--line);display:flex;flex-direction:column;gap:4px}
.folha-h h2{margin:0;font-size:20px;letter-spacing:-.015em}
.folha-h p{margin:0;font-size:13px;color:var(--muted);line-height:1.5}
.folha-eb{font-size:11.5px;font-weight:700;letter-spacing:.07em;text-transform:uppercase;color:var(--champ-d)}
.folha-b{padding:18px 24px;display:flex;flex-direction:column;gap:14px}
.folha-b .grid{grid-template-columns:repeat(2,minmax(0,1fr))}
.folha-b .field input,.folha-b .field select{min-height:40px}
.folha-f{padding:14px 24px 20px;border-top:1px solid var(--line);display:flex;gap:10px;justify-content:flex-end;flex-wrap:wrap}
.folha-f .rp-esq{margin-right:auto}
.rp-step{display:inline-flex;align-items:center;border:1px solid var(--line2);border-radius:10px;overflow:hidden;align-self:flex-start;background:var(--surf)}
.rp-step button{font-family:inherit;font-size:18px;width:42px;height:40px;border:0;background:var(--surf2);cursor:pointer;color:var(--txt)}
.rp-step button:disabled{opacity:.35;cursor:not-allowed}
.rp-step b{min-width:46px;text-align:center;font-size:16px;font-variant-numeric:tabular-nums;color:var(--txt)}
.rp-recs{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}
.rp-herda{background:var(--em-l);border:1px solid rgba(23,107,70,.2);border-radius:var(--r2);padding:12px 14px;display:flex;flex-direction:column;gap:5px;font-size:13px;color:#24412F;line-height:1.5}
.rp-seg-wrap{flex-wrap:wrap;width:auto}
.fsec-abrir{font-family:inherit;width:100%;text-align:left;border:1px dashed var(--line3);background:var(--surf2);border-radius:var(--r2);padding:12px 14px;font-size:14px;font-weight:650;color:var(--ink);cursor:pointer}
.fsec-abrir span{font-weight:500;color:var(--muted);font-size:12.5px}
.fsec-abrir:hover{border-color:rgba(23,107,70,.35);background:var(--em-l)}
.aviso.aviso-info{background:var(--info-l);color:var(--info)}
.rp-toast{position:fixed;left:50%;bottom:calc(20px + env(safe-area-inset-bottom,0px));transform:translateX(-50%);z-index:140;display:flex;gap:14px;align-items:center;max-width:calc(100% - 32px);background:var(--forest);color:#fff;border-radius:14px;padding:12px 16px;font-size:14px;box-shadow:0 14px 40px rgba(10,20,15,.3);animation:rpToast .3s var(--ease)}
@keyframes rpToast{from{opacity:0;transform:translate(-50%,10px)}to{opacity:1;transform:translate(-50%,0)}}
.rp-toast button{font-family:inherit;background:transparent;border:0;color:#E6D9B8;font-weight:600;cursor:pointer;padding:4px}
@media(max-width:1100px){.rp-kpis{grid-template-columns:repeat(3,minmax(0,1fr))}}
@media(max-width:760px){
  .rp-kpis{grid-template-columns:repeat(2,minmax(0,1fr))}
  .rp-kpis > :last-child:nth-child(odd){grid-column:1/-1}
  .rp-fl{grid-template-columns:110px minmax(0,1fr) 36px}
  .rp-grid{grid-template-columns:minmax(0,1fr)}
  .folha-b .grid,.rp-recs{grid-template-columns:minmax(0,1fr)}
  .modal.folha{min-height:0;border-radius:18px 18px 0 0;margin-top:auto}
  .folha-bg{align-content:end}
  .folha-f{padding-bottom:calc(16px + env(safe-area-inset-bottom,0px))}
  .folha-f .btn{flex:1 1 auto}
  .folha-f .rp-esq{flex-basis:100%;margin-right:0;order:3}
  .rp-acoes .btn{flex:1 1 auto}
}
/* ---------- microanimações ---------- */
@keyframes entra{from{opacity:.001;transform:translateY(6px)}to{opacity:1;transform:none}}
@keyframes sobe{from{opacity:.001;transform:translateY(14px) scale(.99)}to{opacity:1;transform:none}}
@keyframes fundo{from{opacity:0}to{opacity:1}}
@keyframes gira{to{transform:rotate(360deg)}}
@keyframes barra{from{width:0}}
@keyframes prog{from{width:0}to{width:100%}}

/* ---------- responsivo ---------- */
@media(min-width:1500px){.main{padding:30px 44px 72px;margin:0 auto;max-width:1600px}}
@media(min-width:1700px){.main{max-width:1760px}.cards-grid{grid-template-columns:repeat(auto-fill,minmax(270px,1fr))}}
@media(max-width:1200px){.main{padding:24px 24px 60px}.fin-hero{grid-template-columns:1fr 1fr}.fh-main{grid-column:1/-1}}
@media(max-width:1024px){
  .kpi-row,.fin-cards{grid-template-columns:repeat(2,1fr)}
  .cols-2{grid-template-columns:1fr}
  .grid,.info-grid{grid-template-columns:repeat(2,1fr)}
  .head h1{font-size:26px}
}
@media(max-width:860px){
  .topbar{display:flex;padding-top:calc(6px + env(safe-area-inset-top,0px));padding-left:calc(10px + env(safe-area-inset-left,0px));padding-right:calc(12px + env(safe-area-inset-right,0px))}
  .save-chip-desk{display:none}
  .side{position:fixed;left:0;top:0;bottom:0;z-index:80;transform:translateX(-100%);transition:transform .32s var(--ease);box-shadow:var(--sh3);width:min(300px,86vw);padding-top:env(safe-area-inset-top,0px);background:rgba(244,242,236,.94)}
  .side.open{transform:translateX(0)}
  .scrim{display:block;position:fixed;inset:0;background:rgba(20,28,24,.28);z-index:75;animation:fundo .2s ease}
  .main{padding:72px 16px 56px;padding-top:calc(72px + env(safe-area-inset-top,0px));padding-left:max(16px,env(safe-area-inset-left,0px));padding-right:max(16px,env(safe-area-inset-right,0px))}
  .field input,.field select,.field textarea,.socio-row input,.socio-row select,.search,.auto input,.mini-inp,.mini-sel,.rep-inp,.rep-sel,.df-sel{font-size:16px}
  .btn{padding:11px 16px;min-height:44px}.btn-mini{padding:8px 12px;min-height:36px}
  .nav-item{padding:11px 12px;font-size:15.5px}
  .pstatus{padding:6px 12px}.seg{padding:8px 14px}
  .auth-stage{grid-template-columns:1fr;gap:22px;max-width:420px}
  .auth-logo{width:min(190px,52vw)}
  .auth-name{font-size:22px;margin-top:4px}
}
@media(max-width:640px){
  .ped-legend{font-size:11.5px;gap:4px 10px}
  .ped-zoom{margin-left:0;width:100%;justify-content:space-between}
  .ped-zoom button{min-height:34px;padding:6px 12px}
  .ped-dica{display:block}
}
@media(max-width:560px){
  .main{padding-bottom:52px}
  .head{flex-direction:column;align-items:stretch;gap:12px;margin-bottom:14px}
  .head-tools{width:100%}.search{flex:1;width:auto}.head-tools .btn{width:100%}
  .head h1{font-size:30px}
  .grid,.info-grid,.chooser-grid{grid-template-columns:1fr}
  .kpi-row,.fin-cards{grid-template-columns:1fr 1fr;gap:10px}
  .fin-hero{grid-template-columns:1fr 1fr;gap:10px}
  .fh-card{padding:13px 14px}.fh-v{font-size:19px}.fh-main .fh-v{font-size:30px}
  .cards-grid,.cards-grid.wide{grid-template-columns:1fr}
  .kpi{padding:12px 14px}.kpi-value{font-size:19px}.card{padding:15px}
  .modal-bg{padding:calc(10px + env(safe-area-inset-top,0px)) 0 0;place-items:start stretch;align-content:start}
  .modal{border-radius:16px 16px 0 0;width:100%;min-height:calc(100vh - 10px - env(safe-area-inset-top,0px));border:0;animation:folha .32s var(--ease)}
  .modal-body{max-height:none;padding:16px;padding-bottom:calc(24px + env(safe-area-inset-bottom,0px))}
  .pdf-bar-tit{display:none}
  .pdf-btn{font-size:13px;padding:10px 12px}
  .ficha-hero-info{padding:18px 16px 14px}
  .ficha-hero-info h2{font-size:26px}
  .ficha .x.abs{position:fixed;top:calc(18px + env(safe-area-inset-top,0px));right:calc(12px + env(safe-area-inset-right,0px));width:36px;height:36px;z-index:120;background:rgba(255,255,255,.88);-webkit-backdrop-filter:blur(12px);backdrop-filter:blur(12px);box-shadow:0 2px 10px rgba(20,30,25,.16)}
  .ficha-nav{padding-right:60px}
  .ficha-nav{padding:8px 12px}
  .fin-live{gap:8px 14px}
  .socio-row{gap:8px}.socio-row input{min-width:0}
  .previa-soc,.venda-linha{width:100%}
  .tbl{font-size:13px}.tbl th,.tbl td{padding:9px 10px}
  .eye-btn span{display:none}.eye-btn{padding:8px}
  .dash-filtros .df-hint{margin-left:0}
}
@media(max-width:860px){.modal-bg,.modal-head,.ficha-nav,.modal-foot{-webkit-backdrop-filter:none;backdrop-filter:none}.modal-bg{background:rgba(20,28,24,.45)}.ficha-nav{background:#F3F1EC}.modal-head,.modal-foot{background:#FBFAF7}}
.ped-canvas{transform-origin:0 0}
@keyframes folha{from{transform:translateY(40px);opacity:.001}to{transform:none;opacity:1}}
@media print{.side,.topbar,.head-tools,.rep-tools,.btn,.ficha-nav,.ped-zoom{display:none!important}.main{padding:0}}
@media (prefers-reduced-motion:reduce){*,*::before,*::after{animation:none!important;transition:none!important}}
/* pacotes (várias doadoras) e comissões */
.pac-modo{display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin:0 0 14px}
.pac-modo-t{font-size:13px;font-weight:600;color:var(--muted)}
.pac-linha{border:1px solid var(--line);border-radius:var(--r2,12px);padding:12px 14px;margin-bottom:12px;background:var(--surf2)}
.pac-linha-h{display:flex;align-items:center;justify-content:space-between;gap:10px;margin-bottom:8px}
.pac-lista{display:flex;flex-direction:column;gap:10px;margin-bottom:12px}
.pac-item{border:1px solid var(--line);border-radius:var(--r2,12px);padding:12px 14px;background:var(--surf);display:flex;flex-direction:column;gap:8px}
.pac-item-h{display:flex;align-items:flex-start;justify-content:space-between;gap:10px}
.pac-item-h .muted.small{margin-top:3px}
.pac-acts{display:flex;gap:8px;flex-wrap:wrap;align-items:center}
.pac-inline{display:inline-flex;gap:6px;align-items:center;flex-wrap:wrap}
.pac-inline input{border:1px solid var(--line2);border-radius:8px;padding:5px 8px;font:inherit;font-size:13px}
.pac-nasc{font-size:13px;display:flex;gap:8px;flex-wrap:wrap;align-items:center}
.pac-aviso{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin:0 0 14px}
.rp-pac{border-color:var(--champ)}
.rp-pac-lista{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:6px}
.rp-pac-lista li{display:flex;justify-content:space-between;gap:8px;align-items:center;font-size:13px}
.rp-pac-lista li span:first-child{min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.rp-li-btn{display:flex;justify-content:space-between;gap:8px;align-items:center;width:100%;background:none;border:0;padding:4px 6px;margin:-2px -4px;border-radius:8px;cursor:pointer;font:inherit;color:inherit;text-align:left}
.rp-li-btn:hover{background:rgba(0,0,0,.05)}
.rp-li-btn span:first-child{min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.imp-badge.pacote{background:var(--em-l);color:var(--em)}
.com-novo{border:1px solid var(--line);border-radius:var(--r2,12px);padding:12px 14px;background:var(--surf2);margin-top:8px}
.com-novo-acts{display:flex;gap:10px;align-items:center;justify-content:flex-end;flex-wrap:wrap;margin-top:8px}
.com-novo-acts .muted{margin-right:auto}
.com-auto{margin:4px 0 10px}
.rp-agr-bar{display:flex;gap:8px;align-items:center;flex-wrap:wrap;font-size:13px;background:var(--champ-l);border-radius:10px;padding:6px 10px}
.rp-card{position:relative}
.rp-card.rp-sel{border-color:var(--em);box-shadow:0 0 0 2px var(--em-l)}
.rp-check{position:absolute;top:-9px;left:-9px;z-index:1;width:22px;height:22px;border-radius:6px;border:1.5px solid var(--line3);background:var(--surf);display:grid;place-items:center;font-size:13px;font-weight:700;color:var(--em)}
.rp-sel .rp-check{background:var(--em);border-color:var(--em);color:#fff}
.rp-card.rp-desab{opacity:.45;cursor:not-allowed}
.agr-op{flex-direction:row;align-items:flex-start;gap:10px;cursor:pointer}
.agr-op.on{border-color:var(--em);background:var(--em-l)}
.pac-erro{margin-right:auto;color:var(--neg);font-size:13px;font-weight:600;align-self:center}
.rp-envio-res{display:flex;flex-direction:column;gap:4px;margin-bottom:12px}.rp-envio-res span{font-size:13px}
@media(min-width:1201px){.fin-hero{grid-template-columns:1.35fr 1fr 1fr 1fr 1fr}}
`;
