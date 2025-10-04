// === Config ===
const XLSX_URL = "/Filtrados/ISE_resumo_estadual.xlsx";
const GEOJSON_URL = "/static/brasil.json";

const CLASS_COLORS = {
  "Muito saudável": "#1a9850",
  Saudável: "#91cf60",
  Médio: "#ffffbf",
  Arriscado: "#fc8d59",
  Problemático: "#d73027",
  Perigoso: "#7f0000",
  "Sem dados": "#cccccc",
};

const SIGLA_TO_NOME = {
  AC: "Acre",
  AL: "Alagoas",
  AP: "Amapá",
  AM: "Amazonas",
  BA: "Bahia",
  CE: "Ceará",
  DF: "Distrito Federal",
  ES: "Espírito Santo",
  GO: "Goiás",
  MA: "Maranhão",
  MT: "Mato Grosso",
  MS: "Mato Grosso do Sul",
  MG: "Minas Gerais",
  PA: "Pará",
  PB: "Paraíba",
  PR: "Paraná",
  PE: "Pernambuco",
  PI: "Piauí",
  RJ: "Rio de Janeiro",
  RN: "Rio Grande do Norte",
  RS: "Rio Grande do Sul",
  RO: "Rondônia",
  RR: "Roraima",
  SC: "Santa Catarina",
  SP: "São Paulo",
  SE: "Sergipe",
  TO: "Tocantins",
};

// === Utils ===
const norm = (s) =>
  (s ?? "")
    .toString()
    .normalize("NFKD")
    .replace(/[\u0300-\u036f]/g, "")
    .trim()
    .toLowerCase();

const NOME_TO_SIGLA = Object.fromEntries(
  Object.entries(SIGLA_TO_NOME).map(([sig, nm]) => [norm(nm), sig])
);

function toNum(x) {
  if (x == null) return NaN;
  if (typeof x === "number") return Number.isFinite(x) ? x : NaN;
  let s = String(x).trim().replace(/\s+/g, "");
  let y = s.replace(/,/g, "");
  if (!isNaN(+y)) return +y;
  y = s.replace(/\./g, "").replace(",", ".");
  if (!isNaN(+y)) return +y;
  y = s.replace(/[^\d.-]/g, "");
  return isNaN(+y) ? NaN : +y;
}
function brNum(x, { pct = false, maxFrac = 2, minFrac = 0 } = {}) {
  const n = +x;
  const s = Number.isFinite(n)
    ? n.toLocaleString("pt-BR", {
        minimumFractionDigits: minFrac,
        maximumFractionDigits: maxFrac,
      })
    : "--";
  return pct ? s + "%" : s;
}
function classFromPct(p) {
  if (!isFinite(p)) return "Sem dados";
  if (Math.abs(p - 100) < 1e-9 || p > 100) return "Perigoso";
  if (p >= 95) return "Problemático";
  if (p >= 85) return "Arriscado";
  if (p >= 70) return "Médio";
  if (p >= 50) return "Saudável";
  if (p >= 0) return "Muito saudável";
  return "Sem dados";
}

// === Estado global ===
let rows = [],
  bySigla = {},
  byNome = {};
let geo,
  map,
  layer,
  currentMode = "classe",
  selectedUF = null,
  selectedNome = null;
const scaleCache = {};

// === Carregar XLSX (Resumo) ===
async function loadFromXlsx() {
  const res = await fetch(XLSX_URL);
  if (!res.ok) throw new Error(`HTTP ${res.status} em ${XLSX_URL}`);
  const wb = XLSX.read(await res.arrayBuffer(), { type: "array" });
  const sheet =
    wb.SheetNames.find((n) => norm(n) === "resumo") || wb.SheetNames[0];
  const arr = XLSX.utils.sheet_to_json(wb.Sheets[sheet], { defval: null });

  const mapCol = (obj, keys, to) => {
    for (const k of keys) {
      if (k in obj) return (obj[to] = obj[k]);
      const hit = Object.keys(obj).find((h) => norm(h) === norm(k));
      if (hit) return (obj[to] = obj[hit]);
    }
  };

  const out = [];
  for (const r of arr) {
    mapCol(r, ["Estados", "Estado", "UF"], "Estados");
    if (!r.Estados || norm(r.Estados).startsWith("fonte")) continue;
    mapCol(r, ["RendaTotal", "Renda Total"], "RendaTotal");
    mapCol(r, ["DespesaTotal", "Despesa Total"], "DespesaTotal");
    mapCol(
      r,
      ["PercRendaGasto", "% Renda Gasta", "Perc Renda Gasta"],
      "PercRendaGasto"
    );
    mapCol(r, ["ClasseISE", "Classe ISE", "Classe"], "ClasseISE");

    const est = String(r.Estados).trim();
    const sigla = SIGLA_TO_NOME[est.toUpperCase()]
      ? est.toUpperCase()
      : NOME_TO_SIGLA[norm(est)] || null;
    const renda = toNum(r.RendaTotal),
      desp = toNum(r.DespesaTotal);
    let perc = toNum(r.PercRendaGasto);
    perc = Number.isFinite(perc) ? Math.min(100, Math.max(0, perc)) : NaN;

    out.push({
      Estados: est,
      Estado_sigla: sigla,
      RendaTotal: renda,
      DespesaTotal: desp,
      PercRendaGasto: perc,
      ClasseISE: r.ClasseISE || classFromPct(perc),
    });
  }

  const brasil = out.find((r) => norm(r.Estados) === "brasil");
  const outros = out.filter((r) => norm(r.Estados) !== "brasil");
  outros.sort(
    (a, b) => (b.PercRendaGasto || -Infinity) - (a.PercRendaGasto || -Infinity)
  );
  rows = brasil ? [brasil, ...outros] : outros;

  bySigla = {};
  byNome = {};
  rows.forEach((r) => {
    if (r.Estado_sigla) bySigla[r.Estado_sigla.toUpperCase()] = r;
    if (r.Estados) byNome[norm(r.Estados)] = r;
  });

  buildCardsFromRows();
}

// === Escalas numéricas (quantis) ===
function buildScale(mode) {
  if (scaleCache[mode]) return scaleCache[mode];
  const vals = rows
    .filter((r) => r.Estado_sigla && Number.isFinite(+getModeValue(r, mode)))
    .map((r) => +getModeValue(r, mode))
    .sort((a, b) => a - b);
  const k = 5,
    colors = ["#ffffbf", "#fee08b", "#fdae61", "#f46d43", "#d73027"];
  const breaks = [];
  for (let i = 1; i <= k; i++)
    breaks.push(vals[Math.floor((vals.length - 1) * (i / k))]);
  return (scaleCache[mode] = { breaks, colors });
}
const getModeValue = (r, m) =>
  m === "PercRendaGasto"
    ? r.PercRendaGasto
    : m === "RendaTotal"
    ? r.RendaTotal
    : r.DespesaTotal;
function colorForNumeric(v, mode) {
  if (!Number.isFinite(+v)) return "#cccccc";
  const { breaks, colors } = buildScale(mode);
  for (let i = 0; i < breaks.length; i++) if (v <= breaks[i]) return colors[i];
  return colors[colors.length - 1];
}

// === Geo helpers ===
function rowForFeature(f) {
  const p = f.properties || {};
  const sig = (p.sigla_uf || p.sigla || p.SIGLA || p.UF || "")
    .toString()
    .toUpperCase();
  const nome = (
    p.name ||
    p.nome ||
    p.NAME_1 ||
    p.NAME ||
    SIGLA_TO_NOME[sig] ||
    ""
  ).toString();
  return (sig && bySigla[sig]) || byNome[norm(nome)] || null;
}
function colorForFeature(f, mode = "classe") {
  const r = rowForFeature(f);
  if (!r) return "#cccccc";
  if (mode === "classe") return CLASS_COLORS[r.ClasseISE] || "#cccccc";
  return colorForNumeric(getModeValue(r, mode), mode);
}
const popupHtml = (r) =>
  `<b>${r.Estados}</b><br>Renda: R$ ${brNum(
    r.RendaTotal
  )}<br>Despesa: R$ ${brNum(r.DespesaTotal)}<br>% renda gasta: ${brNum(
    r.PercRendaGasto,
    { pct: true, maxFrac: 2 }
  )}<br>Classe ISE: ${r.ClasseISE}`;

function toggleResumoFilterByFeature(f) {
  const p = f.properties || {};
  const sig = (p.sigla_uf || p.sigla || p.SIGLA || p.UF || "")
    .toString()
    .toUpperCase();
  const nome = (
    p.name ||
    p.nome ||
    p.NAME_1 ||
    p.NAME ||
    SIGLA_TO_NOME[sig] ||
    ""
  ).toString();
  if (selectedUF === sig) setResumoFilter(null, null, false);
  else setResumoFilter(sig || null, nome || null, true);
}

// === Mapa ===
async function drawMap(mode = "classe") {
  currentMode = mode;
  if (!map) {
    map = L.map("map").setView([-14.235, -51.925], 4);
    L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png", {
      maxZoom: 18,
    }).addTo(map);
  }
  if (!geo) {
    const r = await fetch(GEOJSON_URL);
    if (!r.ok) return console.error("Erro GeoJSON:", r.status);
    geo = await r.json();
  }
  if (!rows.length) await loadFromXlsx();
  if (mode !== "classe") buildScale(mode);
  if (layer) map.removeLayer(layer);

  layer = L.geoJSON(geo, {
    style: (f) => ({
      fillColor: colorForFeature(f, mode),
      color: "#fff",
      weight: 1,
      fillOpacity: 0.85,
    }),
    onEachFeature: (f, lyr) => {
      const r = rowForFeature(f);
      lyr.bindPopup(
        r
          ? popupHtml(r)
          : `<b>${
              SIGLA_TO_NOME[
                (f.properties?.UF || f.properties?.SIGLA || "")
                  .toString()
                  .toUpperCase()
              ] || "UF"
            }</b><br>Sem dados.`
      );
      lyr.on("click", () => toggleResumoFilterByFeature(f));
    },
  }).addTo(map);

  try {
    map.fitBounds(layer.getBounds(), { padding: [10, 10] });
  } catch {}
  refreshLegend();
}

// === Legenda ===
const legend = L.control({ position: "bottomright" });
legend.onAdd = function () {
  const div = L.DomUtil.create("div", "info legend");
  let html = "";
  if (currentMode === "classe") {
    html += "<strong>Classe ISE</strong><br>";
    [
      "Muito saudável",
      "Saudável",
      "Médio",
      "Arriscado",
      "Problemático",
      "Perigoso",
    ].forEach((c) => {
      html += `<i style="background:${CLASS_COLORS[c]}"></i> ${c}<br>`;
    });
  } else {
    const { breaks, colors } = buildScale(currentMode);
    const isPct = currentMode === "PercRendaGasto";
    html += `<strong>${
      isPct
        ? "% Renda Gasta"
        : currentMode === "RendaTotal"
        ? "Renda Total (R$)"
        : "Despesa Total (R$)"
    }</strong><br>`;
    let prev = null;
    for (let i = 0; i < breaks.length; i++) {
      const b = breaks[i],
        fmt = (v) => brNum(v, { maxFrac: isPct ? 2 : 0 }) + (isPct ? "%" : "");
      html += `<i style="background:${colors[i]}"></i> ${
        prev == null ? `≤ ${fmt(b)}` : `${fmt(prev)} – ${fmt(b)}`
      }<br>`;
      prev = b;
    }
    if (breaks.length) {
      const last = breaks[breaks.length - 1],
        c = colors[colors.length - 1];
      html += `<i style="background:${c}"></i> > ${brNum(last, {
        maxFrac: isPct ? 2 : 0,
      })}${isPct ? "%" : ""}`;
    }
  }
  div.innerHTML = html;
  return div;
};
function refreshLegend() {
  if (map) {
    if (legend._map) legend.remove();
    legend.addTo(map);
  }
}

// === Cards / Resumo ===
function buildCardsFromRows() {
  const onlyUF = rows.filter((r) => r.Estado_sigla);
  const maiorPct = onlyUF.reduce(
    (a, r) =>
      isFinite(r.PercRendaGasto) && (!a || r.PercRendaGasto > a.PercRendaGasto)
        ? r
        : a,
    null
  );
  const pctVals = onlyUF
    .filter((r) => isFinite(r.PercRendaGasto))
    .map((r) => r.PercRendaGasto);
  const mediaPct = pctVals.length
    ? pctVals.reduce((s, v) => s + v, 0) / pctVals.length
    : NaN;
  const maiorRenda = onlyUF.reduce(
    (a, r) =>
      isFinite(r.RendaTotal) && (!a || r.RendaTotal > a.RendaTotal) ? r : a,
    null
  );
  const maiorDesp = onlyUF.reduce(
    (a, r) =>
      isFinite(r.DespesaTotal) && (!a || r.DespesaTotal > a.DespesaTotal)
        ? r
        : a,
    null
  );

  const txt = (el, v) => (document.getElementById(el).innerText = v);
  txt(
    "k-top-pct",
    maiorPct
      ? `${maiorPct.Estados} – ${brNum(maiorPct.PercRendaGasto, {
          pct: true,
          maxFrac: 2,
        })}`
      : "--"
  );
  txt("k-avg-pct", brNum(mediaPct, { pct: true, maxFrac: 2 }));
  txt(
    "k-top-renda",
    maiorRenda
      ? `${maiorRenda.Estados} – ${brNum(maiorRenda.RendaTotal)}`
      : "--"
  );
  txt(
    "k-top-despesa",
    maiorDesp ? `${maiorDesp.Estados} – ${brNum(maiorDesp.DespesaTotal)}` : "--"
  );
}

// === Tabela Resumo + Expando ===
function fillTables() {
  const tb = document.querySelector("#tbl_resumo tbody");
  if (!tb) return;
  tb.innerHTML = "";

  const ordered = rows
    .filter((r) => r.Estado_sigla)
    .sort((a, b) => {
      const av = +a.PercRendaGasto,
        bv = +b.PercRendaGasto;
      if (!isFinite(av) && !isFinite(bv)) return 0;
      if (!isFinite(av)) return 1;
      if (!isFinite(bv)) return -1;
      return bv - av;
    })
    .filter(
      (r) =>
        !selectedUF ||
        r.Estado_sigla.toUpperCase() === selectedUF ||
        (selectedNome && norm(r.Estados) === norm(selectedNome))
    );

  for (const r of ordered) {
    const tr = document.createElement("tr");
    tr.className = "row-estado";
    tr.dataset.uf = r.Estado_sigla || "";
    tr.dataset.nome = r.Estados;
    tr.innerHTML = `
      <td class="cell-estado">${r.Estados}</td>
      <td>R$ ${brNum(r.RendaTotal)}</td>
      <td>R$ ${brNum(r.DespesaTotal)}</td>
      <td><strong>${brNum(r.PercRendaGasto, {
        pct: true,
        maxFrac: 2,
      })}</strong></td>
      <td>${r.ClasseISE}</td>`;
    tr.addEventListener("click", () => expandResumoRow(tr));
    tb.appendChild(tr);
  }
}

async function fetchDetalhes(uf, nome) {
  const qs = new URLSearchParams();
  if (uf) qs.set("uf", uf);
  else if (nome) qs.set("estado", nome);
  const r = await fetch(`/ise/api/detalhes?${qs.toString()}`);
  if (!r.ok) throw new Error(`HTTP ${r.status}`);
  return r.json();
}

async function expandResumoRow(tr) {
  const next = tr.nextElementSibling;
  if (next?.classList.contains("tr-expando")) {
    next.remove();
    tr.classList.remove("open");
    return;
  }

  document
    .querySelectorAll("#tbl_resumo .tr-expando")
    .forEach((n) => n.remove());
  document
    .querySelectorAll("#tbl_resumo tbody tr.open")
    .forEach((r) => r.classList.remove("open"));

  const exp = document.createElement("tr");
  exp.className = "tr-expando";
  const td = document.createElement("td");
  td.colSpan = 5;
  td.innerHTML = `
    <div class="expando-card">
      <div class="section-title">Despesas</div>
      <div class="tree" id="exp-desp">Carregando...</div>
    </div>`;
  exp.appendChild(td);
  tr.after(exp);
  tr.classList.add("open");

  try {
    const data = await fetchDetalhes(
      tr.dataset.uf || null,
      tr.dataset.nome || null
    );
    document.getElementById("exp-desp").innerHTML = treeWithValuesHTML(
      data.despesas || {}
    );
  } catch (e) {
    document.getElementById("exp-desp").textContent = "Falha ao carregar.";
    console.error(e);
  }
}

// === Filtro (mapa controla a tabela) ===
function setResumoFilter(uf, nome, expandAfter = false) {
  selectedUF = uf ? uf.toUpperCase() : null;
  selectedNome = nome || null;
  fillTables();
  if (expandAfter && selectedUF) {
    const tr =
      document.querySelector(`#tbl_resumo tbody tr[data-uf="${selectedUF}"]`) ||
      [...document.querySelectorAll("#tbl_resumo tbody tr")].find(
        (r) => norm(r.dataset.nome) === norm(selectedNome || "")
      );
    if (tr) expandResumoRow(tr);
  }
}

// === Árvore (compacta) ===
(function () {
  const NAME_KEYS = [
    "Label",
    "categoria",
    "subcategoria",
    "nome",
    "label",
    "titulo",
  ];
  const VALUE_KEYS = [
    "Valor",
    "valor",
    "total",
    "soma",
    "valor_total",
    "Total",
  ];
  const CHILD_KEYS = [
    "categorias",
    "subcategorias",
    "children",
    "filhos",
    "itens",
    "subitens",
    "subs",
    "items",
    "grupos",
  ];

  const getName = (n) =>
    NAME_KEYS.map((k) => n?.[k])
      .map((v) => (v == null ? "" : String(v).trim()))
      .find((s) => s) || "";
  const getValue = (n) => {
    for (const k of VALUE_KEYS) {
      const v = toNum(n?.[k]);
      if (isFinite(v)) return v;
    }
    return NaN;
  };
  const getChildren = (n) => {
    for (const k of CHILD_KEYS)
      if (Array.isArray(n?.[k]) && n[k].length) return n[k];
    for (const v of Object.values(n || {}))
      if (
        Array.isArray(v) &&
        v.length &&
        v.every((e) => e && typeof e === "object")
      )
        return v;
    return [];
  };

  function extractFlat(b) {
    if (!b) return null;
    if (Array.isArray(b)) return b;
    if (Array.isArray(b.rows)) return b.rows;
    if (Array.isArray(b.data)) return b.data;
    if (Array.isArray(b.registros)) return b.registros;
    if (Array.isArray(b.linhas)) {
      if (!b.linhas.length) return [];
      if (Array.isArray(b.linhas[0])) {
        const cols = (b.colunas || []).map(
          (c) => (typeof c === "string" ? c : c?.name || c?.label) || ""
        );
        return b.linhas.map((arr) =>
          Object.fromEntries(arr.map((v, i) => [cols[i] || `c${i}`, v]))
        );
      }
      return b.linhas;
    }
    return null;
  }

  function buildTreeFromFlat(linesRaw) {
    const nr = (r) => {
      const o = Object.fromEntries(
        Object.entries(r || {}).map(([k, v]) => [norm(k), v])
      );
      return {
        id: String(o.id ?? "").trim(),
        parent: (o.id_pai ?? "").toString().trim() || null,
        codigo: String(o.codigo ?? "").trim(),
        nivel: toNum(o.nivel),
        nome: String(o.label ?? o.nome ?? "").trim(),
        valor: toNum(o.valor ?? o.total ?? o.soma),
      };
    };
    const HIDE = new Set([
      "1",
      "Despesa total",
      "Rendimento total",
      "Rendimento total e variação patrimonial",
    ]);

    const lines = (linesRaw || [])
      .map(nr)
      .filter((r) => r.id || r.codigo || r.nome);
    const idMap = new Map(),
      codeMap = new Map(),
      roots = [];
    for (const r of lines) {
      const n = (r.id && idMap.get(r.id)) ||
        (r.codigo && codeMap.get(r.codigo)) || {
          nome: r.nome,
          valor: r.valor,
          subcategorias: [],
        };
      if (r.nome && !n.nome) n.nome = r.nome;
      if (isFinite(r.valor)) n.valor = r.valor;
      if (r.id) idMap.set(r.id, n);
      if (r.codigo) codeMap.set(r.codigo, n);
    }
    const ordered = [...lines].sort(
      (a, b) =>
        (isFinite(a.nivel) ? a.nivel : 99) -
          (isFinite(b.nivel) ? b.nivel : 99) ||
        (a.codigo || "").length - (b.codigo || "").length
    );

    for (const r of ordered) {
      const n =
        (r.id && idMap.get(r.id)) || (r.codigo && codeMap.get(r.codigo));
      if (!n) continue;
      let p = r.parent && idMap.get(r.parent);
      if (!p && r.codigo) {
        let pc = r.codigo;
        while (pc.includes(".") && !p) {
          pc = pc.slice(0, pc.lastIndexOf("."));
          p = codeMap.get(pc);
        }
      }
      const hidden = HIDE.has(n.nome) || /^\d+(\.\d+)*$/.test(n.nome);
      if (p) p.subcategorias.push(n);
      else if (!hidden) roots.push(n);
    }
    return { categorias: roots.filter((n) => (n.subcategorias || []).length) };
  }

  function sanitizeDeep(b) {
    const flat = extractFlat(b);
    if (flat) return buildTreeFromFlat(flat);
    const HIDE = new Set([
      "1",
      "Despesa total",
      "Rendimento total",
      "Rendimento total e variação patrimonial",
    ]);
    const clean = (n) => {
      const nome = getName(n);
      if (!nome || HIDE.has(nome) || /^\d+(\.\d+)*$/.test(nome)) return null;
      const kids = getChildren(n).map(clean).filter(Boolean);
      const v = getValue(n);
      return { nome, valor: isFinite(v) ? v : NaN, subcategorias: kids };
    };
    const top = (b?.categorias ?? getChildren(b) ?? [])
      .map(clean)
      .filter(Boolean);
    return { categorias: top.filter((c) => (c.subcategorias || []).length) };
  }

  const sum = (n) =>
    Number.isFinite(+n?.valor)
      ? +n.valor
      : (n?.subcategorias || []).reduce((a, k) => a + sum(k), 0);

  function nodeHTML(n, level = 0, open = false) {
    const kids = n.subcategorias || [];
    const valor = sum(n);

    // Se não tem filhos, é um item de lista
    if (!kids.length) {
      return `<li data-level="${level}">
        <div class="tree-row">
          <div class="tree-col-name">
            <span class="name">${n.nome}</span>
          </div>
          <div class="tree-col-val">
            <span class="value">R$ ${brNum(valor)}</span>
          </div>
        </div>
      </li>`;
    }

    // Se tem filhos, é um details
    return `<details data-level="${level}"${open ? " open" : ""}>
      <summary>
        <div class="tree-row">
          <div class="tree-col-name">
            <span class="name">${n.nome}</span>
          </div>
          <div class="tree-col-val">
            <span class="value">R$ ${brNum(valor)}</span>
          </div>
        </div>
      </summary>
      <div class="content">
        <ul>
          ${kids.map((c) => nodeHTML(c, level + 1)).join("")}
        </ul>
      </div>
    </details>`;
  }

  window.treeWithValuesHTML = (b) => {
    const clean = sanitizeDeep(b);
    let first = true;
    const html = (clean.categorias || [])
      .map((c) => {
        const h = nodeHTML(c, 0, first);
        first = false;
        return h;
      })
      .join("");

    return `<div class="tree-head">
      <div>Categoria</div>
      <div>Valor</div>
    </div>${html}`;
  };
})();

// === UI: filtros ===
document.addEventListener("click", (e) => {
  const btn = e.target.closest("#filtros-ise button");
  if (!btn) return;
  document
    .querySelectorAll("#filtros-ise button")
    .forEach((b) => b.classList.toggle("active", b === btn));
  drawMap(btn.dataset.mode || "classe");
});

// === Boot ===
document.addEventListener("DOMContentLoaded", async () => {
  try {
    await loadFromXlsx();
    await drawMap("classe");
    buildCardsFromRows();
    fillTables();
    console.log("ISE pronto:", {
      rows: rows.length,
      features: geo?.features?.length,
    });
  } catch (e) {
    console.error("Falha no boot do ISE:", e);
  }
});
