const $ = (s, e = document) => e.querySelector(s);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const DEMO = !window.SELECT_API;
const iso = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
const deIso = s => { const [a, m, d] = s.split("-").map(Number); return new Date(a, m - 1, d, 12); };
const somar = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
const hoje = () => { const d = new Date(); d.setHours(12, 0, 0, 0); return d; };
const segunda = d => somar(d, -((d.getDay() + 6) % 7));
const br = s => s ? s.split("-").reverse().join("/") : "";
const brCurto = d => d.toLocaleDateString("pt-BR", { day: "2-digit", month: "2-digit" });
const reais = v => v.toLocaleString("pt-BR", { style: "currency", currency: "BRL", maximumFractionDigits: 0 });
const guardar = { ler(k, s = localStorage) { try { return JSON.parse(s.getItem(k)); } catch { return null; } }, por(k, v, s = localStorage) { try { v == null ? s.removeItem(k) : s.setItem(k, JSON.stringify(v)); } catch { } } };

/** Conversa com a planilha. Senha e PIN vão no corpo do pedido, nunca no endereço. */
async function api(acao, dados = {}) {
  if (DEMO) return demo(acao, dados);
  let r;
  try {
    const resp = await fetch(window.SELECT_API, { method: "POST", body: JSON.stringify({ acao, ...dados }) });
    r = await resp.json();
  } catch { throw new Error("Sem conexão com a planilha. Confira a internet e tente de novo."); }
  if (!r.ok) throw new Error(r.erro);
  return r;
}

/* Demonstração: nomes e números inventados, só para mostrar as telas. */
const LISTAS_DEMO = {
  atividades: [["Ligação", 1], ["WhatsApp", 1], ["Visita", 1], ["Atendimento na loja", 1], ["Proposta", 0], ["Venda fechada", 0]].map(([nome, c]) => ({ nome, contato: !!c })),
  resultados: ["Em negociação", "Retornar depois", "Sem interesse", "Não atendeu", "Concluído"]
};
const EQUIPE_DEMO = [{ nome: "Vendedor 1", setor: "Máquinas", meta: 25 }, { nome: "Vendedor 2", setor: "Máquinas", meta: 25 }, { nome: "Vendedor 3", setor: "Peças", meta: 40 }];
let regsDemo;
function registrosDemo() {
  if (regsDemo) return regsDemo;
  let s = 7; const al = () => (s = (s * 16807) % 2147483647) / 2147483647, um = l => l[Math.floor(al() * l.length)];
  const h = hoje(); regsDemo = [];
  for (let k = 190; k >= 0; k--) {
    const d = somar(h, -k); if (d.getDay() === 0 || d.getDay() === 6) continue;
    EQUIPE_DEMO.forEach((v, i) => {
      const q = Math.round((v.meta / 5) * (0.75 + al() * 0.6)) + 1;
      for (let j = 0; j < q; j++) {
        const x = al(), at = x < .4 ? "WhatsApp" : x < .68 ? "Ligação" : x < .85 ? (i === 2 ? "Atendimento na loja" : "Visita") : x < .97 ? "Proposta" : "Venda fechada";
        const val = at === "Proposta" || at === "Venda fechada" ? Math.round((i === 2 ? 300 + al() * 4000 : 40000 + al() * 200000) / 100) * 100 : 0;
        const res = at === "Venda fechada" ? "Concluído" : um(LISTAS_DEMO.resultados.slice(0, 4));
        regsDemo.push({ id: `demo-${k}-${i}-${j}`, vendedor: v.nome, data: iso(d), atividade: at, cliente: "Cliente " + (1 + Math.floor(al() * 400)), cidade: um(["Campo Mourão", "Maringá", "Goioerê", "Ubiratã"]), interesse: i === 2 ? um(["Filtros", "Rolamentos", "Correias"]) : um(["Trator", "Plantadeira", "Pulverizador"]), resultado: res, valor: val, proximo: res === "Retornar depois" && al() < .3 ? iso(somar(d, 7)) : "", obs: "" });
      }
    });
  }
  return regsDemo;
}
async function demo(acao, p) {
  if (acao === "vendedores") return { vendedores: EQUIPE_DEMO };
  if (acao === "entrar") { const v = EQUIPE_DEMO.find(x => x.nome === p.vendedor); return { ...v, ...LISTAS_DEMO, registros: registrosDemo().filter(r => r.vendedor === v.nome) }; }
  if (acao === "equipe") return { vendedores: EQUIPE_DEMO, atividades: LISTAS_DEMO.atividades, contagem: registrosDemo().map(r => [r.vendedor, r.data, r.atividade, 1]) };
  if (acao === "painel") {
    const nomes = [["RECEITAS", "RECEITAS"], ["DESPESAS", "DESPESAS"], ["TIPO:a", "Administrativa"], ["TIPO:f", "Folha de Pagamento"], ["TIPO:o", "Operacional"], ["SALDO_MAQUINAS", "SALDO MÁQUINAS"], ["RECEITAS_PECAS", "RECEITAS PEÇAS"], ["PECAS", "DESPESAS PEÇAS"], ["SALDO_PECAS", "SALDO PEÇAS"], ["SALDO_FINAL", "SALDO FINAL SELECT"]];
    const m = [...Array(12)].map((_, i) => { const r = 100000 + i * 5000, a = 10000, f = 25000, o = 40000 + i * 2000, rp = 20000, dp = 12000; return [r, a + f + o, a, f, o, r - a - f - o, rp, dp, rp - dp, r - a - f - o + rp - dp]; });
    return { vendedores: EQUIPE_DEMO, registros: registrosDemo(), ...LISTAS_DEMO, financeiro: { ano: 2027, linhas: nomes.map(([id, nome], i) => ({ id, nome, valores: [...m.map(x => x[i]), m.reduce((s, x) => s + x[i], 0)] })) } };
  }
  return {};
}
if (DEMO) document.body.insertAdjacentHTML("afterbegin", '<p class="demo">Demonstração com nomes e números inventados. Nada é gravado até ligar a planilha.</p>');
