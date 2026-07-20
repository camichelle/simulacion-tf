import React, { useState, useMemo, useRef, useEffect } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import {
  LineChart, Line, BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip,
  Legend, ResponsiveContainer, ReferenceLine, ComposedChart, Area, Brush, Cell,
} from "recharts";

/* =========================================================================
   TEMA — identidad institucional para un aplicativo de analítica seria.
   Fondo grafito neutro, tipografía serif para jerarquía, mono para datos.
   ========================================================================= */
const bg = "#EEF0F3";
const panel = "#FFFFFF";
const border = "#DCE1E8";
const borderStrong = "#B7C0CC";
const ink = "#10192E";
const good = "#1B7A5A";
const bad = "#9B2C2C";
const warn = "#9A6A16";
const textMain = "#151B27";
const textDim = "#5B6675";

const font = { fontFamily: "'Source Sans Pro', 'Inter', system-ui, sans-serif" };
const serif = { fontFamily: "'Source Serif Pro', Georgia, 'Times New Roman', serif" };
const mono = { fontFamily: "'JetBrains Mono', 'Courier New', monospace" };

// paleta institucional para tarjetas KPI — tonos profundos, sin saturación de neón
const KPI_PALETTE = ["#1F4E8C", "#0E6E76", "#8A6D3B", "#3D5A80", "#7A2E2E", "#4B6043", "#5B4B8A", "#2F6F4E", "#9C3D54"];

/* =========================================================================
   UTILIDADES ESTADÍSTICAS Y ALEATORIAS
   ========================================================================= */
function mean(a) { return a.reduce((s, x) => s + x, 0) / a.length; }
// Math.min(...arr)/Math.max(...arr) puede reventar con arrays grandes (bases de datos reales
// suelen tener miles de filas); usamos reduce, que no tiene ese límite.
function arrMin(a) { return a.reduce((m, x) => (x < m ? x : m), a[0]); }
function arrMax(a) { return a.reduce((m, x) => (x > m ? x : m), a[0]); }
function variance(a) { const m = mean(a); return a.reduce((s, x) => s + (x - m) ** 2, 0) / (a.length - 1); }
function std(a) { return Math.sqrt(Math.max(variance(a), 1e-9)); }
function skewness(a) {
  const m = mean(a), s = std(a), n = a.length;
  return (n / ((n - 1) * (n - 2))) * a.reduce((sum, x) => sum + ((x - m) / s) ** 3, 0);
}
function seededRandomFactory(seed) {
  let s = (seed || 1) % 2147483647;
  if (s <= 0) s += 2147483646;
  return function () { s = (s * 16807) % 2147483647; return (s - 1) / 2147483646; };
}
function randNormalSeeded(rng, mu, sigma) {
  const u1 = rng() || 1e-9, u2 = rng();
  const z = Math.sqrt(-2 * Math.log(u1)) * Math.cos(2 * Math.PI * u2);
  return mu + sigma * z;
}
function randExpSeeded(rng, lambda) { return -Math.log(1 - rng()) / lambda; }
function randPoissonSeeded(rng, lambda) {
  // Algoritmo de Knuth — genera conteos de eventos con frecuencia promedio "lambda"
  const L = Math.exp(-Math.max(lambda, 1e-6));
  let k = 0, p = 1;
  do { k++; p *= rng(); } while (p > L);
  return k - 1;
}
function randUniformSeeded(rng, a, b) { return a + rng() * (b - a); }

function erf(x) {
  const sign = x >= 0 ? 1 : -1; x = Math.abs(x);
  const a1 = 0.254829592, a2 = -0.284496736, a3 = 1.421413741, a4 = -1.453152027, a5 = 1.061405429, p = 0.3275911;
  const t = 1 / (1 + p * x);
  const y = 1 - ((((a5 * t + a4) * t + a3) * t + a2) * t + a1) * t * Math.exp(-x * x);
  return sign * y;
}
// log(k!) mediante suma directa — suficiente para los tamaños de muestra de esta app
function logFactorial(k) { let s = 0; for (let i = 2; i <= k; i++) s += Math.log(i); return s; }
function cdfPoisson(x, lambda) {
  const k = Math.floor(x);
  if (k < 0) return 0;
  let cum = 0;
  for (let i = 0; i <= k; i++) cum += Math.exp(-lambda + i * Math.log(Math.max(lambda, 1e-9)) - logFactorial(i));
  return Math.min(1, cum);
}
function cdfUniform(x, a, b) { if (x <= a) return 0; if (x >= b) return 1; return (x - a) / (b - a || 1); }

function chiSquareGOF(data, distType, params) {
  const nBins = Math.max(5, Math.min(10, Math.floor(Math.sqrt(data.length))));
  const min = arrMin(data), max = arrMax(data);
  const width = (max - min) / nBins || 1;
  const observed = new Array(nBins).fill(0);
  data.forEach((x) => { let idx = Math.floor((x - min) / width); idx = Math.min(nBins - 1, Math.max(0, idx)); observed[idx]++; });
  const cdfNormal = (x, mu, sigma) => 0.5 * (1 + erf((x - mu) / (sigma * Math.sqrt(2))));
  const cdfExp = (x, lambda) => (x < 0 ? 0 : 1 - Math.exp(-lambda * x));
  const cdfFor = (x) => {
    if (distType === "normal") return cdfNormal(x, params.mu, params.sigma);
    if (distType === "exponential") return cdfExp(x, params.lambda);
    if (distType === "poisson") return cdfPoisson(x, params.lambda);
    return cdfUniform(x, params.a, params.b); // uniform
  };
  const expected = [];
  for (let i = 0; i < nBins; i++) {
    const lo = min + i * width, hi = i === nBins - 1 ? max + 1e-9 : min + (i + 1) * width;
    expected.push((cdfFor(hi) - cdfFor(lo)) * data.length);
  }
  let chi2 = 0;
  for (let i = 0; i < nBins; i++) if (expected[i] > 0) chi2 += (observed[i] - expected[i]) ** 2 / expected[i];
  const nParams = distType === "normal" || distType === "uniform" ? 2 : 1;
  const df = nBins - 1 - nParams;
  return { chi2, df, observed, expected, nBins };
}
function chiSquarePValue(chi2, df) {
  if (df <= 0) return 1;
  const z = (Math.pow(chi2 / df, 1 / 3) - (1 - 2 / (9 * df))) / Math.sqrt(2 / (9 * df));
  return Math.min(1, Math.max(0, 1 - 0.5 * (1 + erf(z / Math.sqrt(2)))));
}
function histogram(data, nBins = 12) {
  const min = arrMin(data), max = arrMax(data);
  const width = (max - min) / nBins || 1;
  const bins = new Array(nBins).fill(0);
  data.forEach((x) => { let idx = Math.floor((x - min) / width); idx = Math.min(nBins - 1, Math.max(0, idx)); bins[idx]++; });
  return bins.map((count, i) => ({ bin: (min + i * width).toFixed(1), count }));
}
function percentile(arr, p) {
  const s = [...arr].sort((a, b) => a - b);
  const idx = Math.floor((p / 100) * (s.length - 1));
  return s[idx];
}
// diagnóstico de "salud de los datos": método de rango intercuartílico (IQR)
function detectOutliers(data) {
  if (!data || data.length < 8) return null;
  const q1 = percentile(data, 25), q3 = percentile(data, 75);
  const iqr = q3 - q1;
  const lo = q1 - 1.5 * iqr, hi = q3 + 1.5 * iqr;
  const count = data.filter((v) => v < lo || v > hi).length;
  return { lo, hi, count, pct: count / data.length };
}
// Dispara la descarga de un archivo de texto. Algunos navegadores / vistas previas en iframe
// (por ejemplo, el panel de vista previa de un entorno de build) exigen que el <a> esté
// insertado en el documento antes de simular el clic, o el navegador ignora la descarga.
function downloadTextFile(filename, content, mime = "text/plain") {
  try {
    const blob = new Blob([content], { type: mime });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    a.rel = "noopener";
    a.style.display = "none";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    return true;
  } catch (err) {
    console.error("Error al generar la descarga:", err);
    // Alternativa: abre el contenido en una pestaña nueva para que el usuario pueda
    // guardarlo manualmente si el navegador bloqueó la descarga automática.
    try {
      const w = window.open("", "_blank");
      if (w) { w.document.write(`<pre>${content.replace(/</g, "&lt;")}</pre>`); w.document.title = filename; }
      else alert("No se pudo iniciar la descarga automáticamente. Revisa si tu navegador está bloqueando ventanas emergentes o descargas.");
    } catch { alert("No se pudo generar el archivo de descarga."); }
    return false;
  }
}
function hexToRgba(hex, a) {
  const v = hex.replace("#", "");
  const r = parseInt(v.substring(0, 2), 16), g = parseInt(v.substring(2, 4), 16), b = parseInt(v.substring(4, 6), 16);
  return `rgba(${r},${g},${b},${a})`;
}

/* =========================================================================
   MAPEO INTELIGENTE DE COLUMNAS REALES → VARIABLE DEL MODELO
   Las columnas de un archivo real casi nunca se llaman igual que la
   variable interna del modelo (p.ej. "tiempoEntreLlegadas" vs
   "Momento_Llegada"). Además, cuando la variable requerida es un "tiempo
   ENTRE eventos" (interarribo) y lo que trae el archivo son marcas de
   tiempo acumuladas (fechas de falla, momentos de llegada, etc.), hay que
   calcular la diferencia entre eventos consecutivos — usar el valor crudo
   directamente rompe la simulación (arroja esperas ≈ 0 o resultados sin
   sentido, que es exactamente el síntoma de "no se ven las gráficas").
   ========================================================================= */
function normTokens(s) {
  return String(s || "")
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .split(" ")
    .filter(Boolean);
}
const TIMESTAMP_TOKENS = new Set(["momento", "instante", "fecha", "hora", "timestamp", "arrival", "llegada", "salida", "date"]);
function isTimestampLikeColumn(colName) { return normTokens(colName).some((t) => TIMESTAMP_TOKENS.has(t)); }
function impliesInterarrival(schemaVar) { return normTokens(schemaVar.key + " " + schemaVar.label).includes("entre"); }
function parseDateFlexible(v) {
  if (v == null || v === "") return null;
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  if (typeof v === "number") return null;
  const t = Date.parse(v);
  return isNaN(t) ? null : new Date(t);
}
// adivina, entre las columnas numéricas disponibles, cuál corresponde mejor a la
// variable del modelo por similitud de palabras (ponderando más las palabras
// "raras" — que aparecen en pocas columnas — que las genéricas como "tiempo")
function guessBestColumn(cols, schemaVar) {
  const targetToks = normTokens(schemaVar.key + " " + schemaVar.label);
  const df = {}; const colToks = {};
  cols.forEach((c) => {
    const toks = Array.from(new Set(normTokens(c)));
    colToks[c] = toks;
    toks.forEach((t) => { df[t] = (df[t] || 0) + 1; });
  });
  let best = null, bestScore = 0;
  cols.forEach((c) => {
    let score = 0;
    colToks[c].forEach((t) => {
      if (targetToks.includes(t)) score += 1 / (df[t] || 1);
      else targetToks.forEach((tt) => {
        if (t.length >= 5 && tt.length >= 5 && (t.startsWith(tt.slice(0, 5)) || tt.startsWith(t.slice(0, 5)))) score += 0.5 / (df[t] || 1);
      });
    });
    if (score > bestScore) { bestScore = score; best = c; }
  });
  return { col: best, score: bestScore };
}
// decide la columna por defecto y si hay que usar diferencias consecutivas
// (tiempo transcurrido entre filas) en vez del valor crudo de la columna
function chooseDefaultColumn(meaningfulCols, dateCols, schemaVar) {
  if (impliesInterarrival(schemaVar)) {
    const tsDate = dateCols.find(isTimestampLikeColumn) || dateCols[0];
    if (tsDate) return { col: tsDate, useDiffs: true };
    const tsNumeric = meaningfulCols.find(isTimestampLikeColumn);
    const primary = guessBestColumn(meaningfulCols, schemaVar);
    if (tsNumeric && (!primary.col || primary.score < 1)) return { col: tsNumeric, useDiffs: true };
  }
  const primary = guessBestColumn(meaningfulCols, schemaVar);
  if (primary.col) return { col: primary.col, useDiffs: false };
  return { col: meaningfulCols[0] || dateCols[0] || null, useDiffs: dateCols.includes(meaningfulCols[0]) };
}

/* =========================================================================
   GRÁFICAS SVG "ESTÁTICAS" PARA LOS INFORMES DESCARGABLES
   Los informes (.html / .pdf) se abren fuera de esta aplicación, así que no
   pueden depender de React ni de Recharts: estas funciones producen SVG
   plano embebible directamente en el HTML exportado.
   ========================================================================= */
function escapeXml(s) { return String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c])); }
function fmtNum(v) { return typeof v === "number" ? (Math.abs(v) < 10 && v !== Math.round(v) ? v.toFixed(2) : v.toFixed(0)) : String(v); }
function svgBarChart({ data, xKey, yKey, color = "#1F4E8C", width = 640, height = 280, title = "" }) {
  if (!data || !data.length) return `<p style="color:#5B6675;font-size:13px">Sin datos suficientes para esta gráfica.</p>`;
  const marginL = 56, marginR = 20, marginT = title ? 34 : 14, marginB = 64;
  const w = width - marginL - marginR, h = height - marginT - marginB;
  const vals = data.map((d) => Number(d[yKey]) || 0);
  const maxV = Math.max(...vals, 0), minV = Math.min(...vals, 0);
  const range = (maxV - minV) || 1;
  const gap = w / data.length, barW = Math.min(60, gap * 0.6);
  const zeroY = marginT + h - ((0 - minV) / range) * h;
  const bars = data.map((d, i) => {
    const val = Number(d[yKey]) || 0;
    const barH = Math.max(1, (Math.abs(val) / range) * h);
    const x = marginL + i * gap + (gap - barW) / 2;
    const y = val >= 0 ? zeroY - barH : zeroY;
    const lx = x + barW / 2, ly = height - marginB + 16;
    return `<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${barW.toFixed(1)}" height="${barH.toFixed(1)}" fill="${color}" rx="3"/>` +
      `<text x="${lx.toFixed(1)}" y="${ly.toFixed(1)}" font-size="10" fill="#5B6675" text-anchor="end" transform="rotate(-28 ${lx.toFixed(1)} ${ly.toFixed(1)})">${escapeXml(String(d[xKey]).slice(0, 22))}</text>` +
      `<text x="${lx.toFixed(1)}" y="${(val >= 0 ? y - 5 : y + barH + 12).toFixed(1)}" font-size="10" fill="#151B27" text-anchor="middle">${escapeXml(fmtNum(val))}</text>`;
  }).join("");
  return `<svg viewBox="0 0 ${width} ${height}" width="100%" style="max-width:${width}px;font-family:'Source Sans Pro',Arial,sans-serif">` +
    (title ? `<text x="${width / 2}" y="18" font-size="13" font-weight="700" text-anchor="middle" fill="#151B27">${escapeXml(title)}</text>` : "") +
    `<line x1="${marginL}" y1="${zeroY.toFixed(1)}" x2="${width - marginR}" y2="${zeroY.toFixed(1)}" stroke="#DCE1E8" stroke-width="1"/>` +
    bars + `</svg>`;
}
function svgLineChart({ data, yKey, color = "#1F4E8C", width = 640, height = 260, title = "", refLine = null }) {
  if (!data || data.length < 2) return `<p style="color:#5B6675;font-size:13px">Sin datos suficientes para esta gráfica.</p>`;
  const marginL = 56, marginR = 20, marginT = title ? 34 : 14, marginB = 30;
  const w = width - marginL - marginR, h = height - marginT - marginB;
  const ys = data.map((d) => Number(d[yKey]) || 0);
  const maxY = Math.max(...ys, refLine ?? -Infinity, 0);
  const minY = Math.min(...ys, refLine ?? Infinity, 0);
  const rangeY = (maxY - minY) || 1;
  const stepX = w / Math.max(1, data.length - 1);
  const pts = ys.map((v, i) => `${(marginL + i * stepX).toFixed(1)},${(marginT + h - ((v - minY) / rangeY) * h).toFixed(1)}`).join(" ");
  const areaPts = `${marginL},${(marginT + h).toFixed(1)} ${pts} ${(marginL + w).toFixed(1)},${(marginT + h).toFixed(1)}`;
  const refY = refLine != null ? marginT + h - ((refLine - minY) / rangeY) * h : null;
  return `<svg viewBox="0 0 ${width} ${height}" width="100%" style="max-width:${width}px;font-family:'Source Sans Pro',Arial,sans-serif">` +
    (title ? `<text x="${width / 2}" y="18" font-size="13" font-weight="700" text-anchor="middle" fill="#151B27">${escapeXml(title)}</text>` : "") +
    `<polygon points="${areaPts}" fill="${hexToRgba(color, 0.15)}" stroke="none"/>` +
    `<polyline points="${pts}" fill="none" stroke="${color}" stroke-width="2"/>` +
    (refY != null ? `<line x1="${marginL}" y1="${refY.toFixed(1)}" x2="${marginL + w}" y2="${refY.toFixed(1)}" stroke="#9A6A16" stroke-dasharray="4 4"/>` : "") +
    `<line x1="${marginL}" y1="${(marginT + h).toFixed(1)}" x2="${marginL + w}" y2="${(marginT + h).toFixed(1)}" stroke="#DCE1E8"/>` +
    `</svg>`;
}

/* =========================================================================
   MEJOR DISTRIBUCIÓN — evalúa Normal / Exponencial / Poisson / Uniforme de
   una sola vez y recomienda la de mejor ajuste (mayor p-valor) para que el
   aplicativo sugiera, en vez de solo probar una por una.
   ========================================================================= */
function evaluateAllDistributions(data, distFit, alpha) {
  const distTypes = ["normal", "exponential", "poisson", "uniform"];
  return distTypes.map((distType) => {
    const params = distType === "normal" ? distFit.normal
      : distType === "exponential" ? distFit.exponential
      : distType === "poisson" ? distFit.poisson
      : { a: distFit.uniform.a, b: distFit.uniform.b };
    const res = chiSquareGOF(data, distType, params);
    const p = chiSquarePValue(res.chi2, res.df);
    return { ...res, p, distType, reject: p < alpha };
  }).sort((a, b) => b.p - a.p);
}
const DIST_LABELS = { normal: "Normal", exponential: "Exponencial", poisson: "Poisson", uniform: "Uniforme" };

/* =========================================================================
   DEFINICIÓN DE LOS 9 MÓDULOS
   ========================================================================= */
const MODULES = [
  {
    id: "inventarios", n: "01", name: "Inventarios", color: "#1F4E8C", desc: "Política de reorden (s,Q): costos y nivel de servicio.",
    dataSchema: [
      { key: "demanda", label: "Demanda diaria (u)", dist: "normal", mu: 50, sigma: 10 },
      { key: "leadTime", label: "Lead time (días)", dist: "normal", mu: 3, sigma: 0.6 },
      { key: "costoUnitario", label: "Costo unitario ($)", dist: "normal", mu: 25, sigma: 3 },
    ],
    params: [
      { key: "leadTimeMean", label: "Lead time (días)", default: 3 },
      { key: "orderCost", label: "Costo de pedir ($)", default: 80 },
      { key: "holdCost", label: "Costo de mantener ($/u/día)", default: 1.5 },
      { key: "shortageCost", label: "Costo de faltante ($/u)", default: 12 },
      { key: "reorderPoint", label: "Punto de reorden (s)", default: 60 },
      { key: "orderQty", label: "Cantidad de pedido (Q)", default: 300 },
      { key: "days", label: "Horizonte (días)", default: 180 },
    ],
    sensitivityKey: "reorderPoint",
    templates: [
      { name: "Retail de alta rotación", patch: { leadTimeMean: 2, orderCost: 50, holdCost: 2.2, shortageCost: 18, reorderPoint: 80, orderQty: 250, days: 180 } },
      { name: "Repuestos industriales (baja rotación)", patch: { leadTimeMean: 15, orderCost: 120, holdCost: 0.8, shortageCost: 40, reorderPoint: 20, orderQty: 100, days: 180 } },
    ],
    kpiLabels: { costoTotalEsperado: "Costo total esperado ($)", nivelServicioEsperado: "Nivel de servicio", inventarioPromedio: "Inventario promedio (u)", rotacion: "Rotación (x)" },
    primaryKpi: "costoTotalEsperado",
    simulate(params, dataStats, replicas, seed) {
      const rng = seededRandomFactory(seed);
      const results = [];
      for (let r = 0; r < replicas; r++) {
        let inv = params.orderQty, onOrder = false, arrival = -1;
        let oc = 0, hc = 0, sc = 0, stockoutDays = 0;
        const series = [];
        for (let d = 0; d < params.days; d++) {
          if (onOrder && d === arrival) { inv += params.orderQty; onOrder = false; }
          const demand = Math.max(0, Math.round(randNormalSeeded(rng, dataStats.mean, dataStats.std)));
          const shortage = Math.max(0, demand - inv);
          inv = Math.max(0, inv - demand);
          if (shortage > 0) { stockoutDays++; sc += shortage * params.shortageCost; }
          hc += inv * params.holdCost;
          if (inv <= params.reorderPoint && !onOrder) {
            onOrder = true; oc += params.orderCost;
            arrival = d + Math.max(1, Math.round(randNormalSeeded(rng, params.leadTimeMean, params.leadTimeMean * 0.2)));
          }
          series.push({ t: d + 1, value: inv });
        }
        results.push({ totalCost: oc + hc + sc, stockoutDays, avgInv: mean(series.map((s) => s.value)), service: 1 - stockoutDays / params.days, series });
      }
      const costs = results.map((r) => r.totalCost);
      return {
        kpis: {
          costoTotalEsperado: mean(costs), nivelServicioEsperado: mean(results.map((r) => r.service)),
          inventarioPromedio: mean(results.map((r) => r.avgInv)), rotacion: (dataStats.mean * params.days) / Math.max(1, mean(results.map((r) => r.avgInv))),
        },
        sampleSeries: results[0].series, seriesLabel: "Inventario (u)", refLine: params.reorderPoint,
      };
    },
  },
  {
    id: "logistica", n: "02", name: "Logística y Transporte", color: "#0E6E76", desc: "Tiempos de entrega, cumplimiento OTIF y costo de flota.",
    dataSchema: [
      { key: "tiempoViaje", label: "Tiempo de viaje (min)", dist: "normal", mu: 90, sigma: 20 },
      { key: "distanciaKm", label: "Distancia (km)", dist: "normal", mu: 45, sigma: 8 },
      { key: "demandaEntrega", label: "Demanda por entrega (u)", dist: "normal", mu: 30, sigma: 6 },
    ],
    params: [
      { key: "ventanaEntrega", label: "Ventana de entrega (min)", default: 120 },
      { key: "costoPorKm", label: "Costo por km ($)", default: 1.2 },
      { key: "distanciaPromedio", label: "Distancia promedio (km)", default: 45 },
      { key: "costoFijoViaje", label: "Costo fijo por viaje ($)", default: 25 },
      { key: "capacidadVehiculo", label: "Capacidad vehículo (u)", default: 80 },
      { key: "costoDemurrageDia", label: "Costo de demurrage ($/día)", default: 0 },
      { key: "diasFondeoPromedio", label: "Días promedio de fondeo/espera", default: 0 },
      { key: "days", label: "Viajes a simular", default: 150 },
    ],
    sensitivityKey: "ventanaEntrega",
    templates: [
      { name: "Última milla urbana", patch: { ventanaEntrega: 60, costoPorKm: 1.5, distanciaPromedio: 15, costoFijoViaje: 15, capacidadVehiculo: 40, costoDemurrageDia: 0, diasFondeoPromedio: 0 } },
      { name: "Comercio internacional / marítimo (incluye demurrage y fondeo)", patch: { ventanaEntrega: 2880, costoPorKm: 0.4, distanciaPromedio: 500, costoFijoViaje: 1200, capacidadVehiculo: 2000, costoDemurrageDia: 150, diasFondeoPromedio: 2 } },
    ],
    kpiLabels: { tiempoPromedio: "Tiempo promedio de entrega (min)", otif: "OTIF (% a tiempo)", costoTotal: "Costo total de transporte ($)", utilizacionFlota: "Utilización de flota" },
    primaryKpi: "otif",
    simulate(params, dataStats, replicas, seed) {
      const rng = seededRandomFactory(seed);
      const results = [];
      for (let r = 0; r < replicas; r++) {
        let onTime = 0, cost = 0; const series = [];
        for (let d = 0; d < params.days; d++) {
          const t = Math.max(1, randNormalSeeded(rng, dataStats.mean, dataStats.std));
          if (t <= params.ventanaEntrega) onTime++;
          cost += params.costoFijoViaje + params.distanciaPromedio * params.costoPorKm + params.costoDemurrageDia * params.diasFondeoPromedio;
          series.push({ t: d + 1, value: t });
        }
        results.push({ avgT: mean(series.map((s) => s.value)), otif: onTime / params.days, cost });
      }
      return {
        kpis: {
          tiempoPromedio: mean(results.map((r) => r.avgT)), otif: mean(results.map((r) => r.otif)),
          costoTotal: mean(results.map((r) => r.cost)), utilizacionFlota: 0.7,
        },
        sampleSeries: results[0].series, seriesLabel: "Tiempo de viaje (min)", refLine: params.ventanaEntrega,
      };
    },
  },
  {
    id: "produccion", n: "03", name: "Producción", color: "#8A6D3B", desc: "Línea de proceso: throughput y tasa de defectos.",
    dataSchema: [
      { key: "tiempoProceso", label: "Tiempo de proceso (min/u)", dist: "normal", mu: 4, sigma: 0.8 },
      { key: "tiempoSetup", label: "Tiempo de setup (min)", dist: "normal", mu: 15, sigma: 3 },
    ],
    params: [
      { key: "horasTurno", label: "Horas de turno", default: 8 },
      { key: "tasaDefecto", label: "Tasa de defecto (%)", default: 3 },
      { key: "diasSimulacion", label: "Días a simular", default: 60 },
      { key: "costoUnidadDefecto", label: "Costo por unidad defectuosa ($)", default: 15 },
    ],
    sensitivityKey: "tasaDefecto",
    templates: [
      { name: "Línea de ensamble ligera", patch: { horasTurno: 8, tasaDefecto: 2, diasSimulacion: 60, costoUnidadDefecto: 10 } },
      { name: "Proceso de alta precisión", patch: { horasTurno: 8, tasaDefecto: 0.8, diasSimulacion: 60, costoUnidadDefecto: 60 } },
    ],
    kpiLabels: { throughputPromedio: "Throughput promedio (u/día)", utilizacion: "Utilización de línea", tasaDefectoObs: "Tasa de defecto observada", costoDefectos: "Costo por defectos ($)" },
    primaryKpi: "throughputPromedio",
    simulate(params, dataStats, replicas, seed) {
      const rng = seededRandomFactory(seed);
      const results = [];
      const minutosDisponibles = params.horasTurno * 60;
      for (let r = 0; r < replicas; r++) {
        let totalUnits = 0, defects = 0; const series = [];
        for (let d = 0; d < params.diasSimulacion; d++) {
          const tProceso = Math.max(0.5, randNormalSeeded(rng, dataStats.mean, dataStats.std));
          const unidades = Math.floor(minutosDisponibles / tProceso);
          const defectosDia = Math.round(unidades * (params.tasaDefecto / 100));
          totalUnits += unidades; defects += defectosDia;
          series.push({ t: d + 1, value: unidades });
        }
        results.push({ throughput: totalUnits / params.diasSimulacion, defects, series });
      }
      const throughputs = results.map((r) => r.throughput);
      return {
        kpis: {
          throughputPromedio: mean(throughputs), utilizacion: Math.min(1, dataStats.mean * mean(throughputs) / minutosDisponibles),
          tasaDefectoObs: params.tasaDefecto / 100, costoDefectos: mean(results.map((r) => r.defects)) * params.costoUnidadDefecto,
        },
        sampleSeries: results[0].series, seriesLabel: "Unidades producidas/día", refLine: mean(throughputs),
      };
    },
  },
  {
    id: "colas", n: "04", name: "Colas y Atención al Cliente", color: "#3D5A80", desc: "M/M/c: espera en cola, longitud y utilización.",
    dataSchema: [
      { key: "tiempoEntreLlegadas", label: "Tiempo entre llegadas (min)", dist: "exponential", lambda: 0.2 },
      { key: "tiempoServicio", label: "Tiempo de servicio (min)", dist: "exponential", lambda: 0.14 },
    ],
    params: [
      { key: "numServidores", label: "Número de servidores (c)", default: 2 },
      { key: "tiempoServicioMedio", label: "Tiempo de servicio medio (min)", default: 7 },
      { key: "numClientes", label: "Clientes a simular", default: 500 },
    ],
    sensitivityKey: "numServidores",
    templates: [
      { name: "Sucursal bancaria", patch: { numServidores: 3, tiempoServicioMedio: 6, numClientes: 400 } },
      { name: "Call center", patch: { numServidores: 8, tiempoServicioMedio: 4, numClientes: 1200 } },
    ],
    kpiLabels: { esperaPromedio: "Espera promedio en cola (min)", longitudCola: "Longitud de cola promedio", utilizacion: "Utilización (ρ)", probEspera: "Probabilidad de esperar" },
    primaryKpi: "esperaPromedio",
    simulate(params, dataStats, replicas, seed) {
      const rng = seededRandomFactory(seed);
      const results = [];
      // "número de servidores" es un conteo: debe ser un entero >= 1. El cálculo de
      // sensibilidad (±10%/±20%) y el control "¿Y si...?" pueden proponer valores
      // fraccionarios (p. ej. 1.6); new Array(1.6) lanzaría un error y abortaría toda
      // la simulación en silencio, dejando el gráfico de sensibilidad vacío.
      const numServidores = Math.max(1, Math.round(params.numServidores));
      for (let r = 0; r < replicas; r++) {
        const servidores = new Array(numServidores).fill(0);
        let t = 0, sumWait = 0, waited = 0; const series = [];
        for (let i = 0; i < params.numClientes; i++) {
          t += Math.max(0.01, randNormalSeeded(rng, dataStats.mean, dataStats.std));
          const s = Math.max(0.5, randExpSeeded(rng, 1 / params.tiempoServicioMedio));
          const freeIdx = servidores.indexOf(Math.min(...servidores));
          const start = Math.max(t, servidores[freeIdx]);
          const wait = start - t;
          if (wait > 0.01) waited++;
          sumWait += wait;
          servidores[freeIdx] = start + s;
          if (i % Math.ceil(params.numClientes / 60) === 0) series.push({ t: i + 1, value: wait });
        }
        results.push({ avgWait: sumWait / params.numClientes, pWait: waited / params.numClientes, series });
      }
      const lambdaEff = 1 / dataStats.mean;
      const rho = (lambdaEff * params.tiempoServicioMedio) / numServidores;
      return {
        kpis: {
          esperaPromedio: mean(results.map((r) => r.avgWait)), longitudCola: lambdaEff * mean(results.map((r) => r.avgWait)),
          utilizacion: Math.min(0.99, rho), probEspera: mean(results.map((r) => r.pWait)),
        },
        sampleSeries: results[0].series, seriesLabel: "Espera del cliente (min)", refLine: mean(results.map((r) => r.avgWait)),
      };
    },
  },
  {
    id: "mantenimiento", n: "05", name: "Mantenimiento", color: "#7A2E2E", desc: "Confiabilidad, disponibilidad y costo de fallas.",
    dataSchema: [
      { key: "tiempoEntreFallas", label: "Tiempo entre fallas (días)", dist: "normal", mu: 45, sigma: 12 },
      { key: "tiempoReparacion", label: "Tiempo de reparación (días)", dist: "normal", mu: 2, sigma: 0.5 },
    ],
    params: [
      { key: "ttrMedio", label: "Tiempo de reparación medio (días)", default: 2 },
      { key: "costoCorrectivo", label: "Costo por falla ($)", default: 600 },
      { key: "costoPreventivo", label: "Costo mantenimiento preventivo ($/mes)", default: 150 },
      { key: "horizonteDias", label: "Horizonte (días)", default: 365 },
    ],
    sensitivityKey: "ttrMedio",
    templates: [
      { name: "Maquinaria pesada", patch: { ttrMedio: 4, costoCorrectivo: 1500, costoPreventivo: 400, horizonteDias: 365 } },
      { name: "Equipo de oficina / TI", patch: { ttrMedio: 1, costoCorrectivo: 250, costoPreventivo: 60, horizonteDias: 365 } },
    ],
    kpiLabels: { disponibilidad: "Disponibilidad", mtbf: "MTBF (días)", mttr: "MTTR (días)", costoTotalMtto: "Costo total mantenimiento ($)" },
    primaryKpi: "disponibilidad",
    simulate(params, dataStats, replicas, seed) {
      const rng = seededRandomFactory(seed);
      const results = [];
      for (let r = 0; r < replicas; r++) {
        let day = 0, downDays = 0, failures = 0; const series = [];
        while (day < params.horizonteDias) {
          const tbf = Math.max(1, randNormalSeeded(rng, dataStats.mean, dataStats.std));
          day += tbf;
          if (day >= params.horizonteDias) break;
          const ttr = Math.max(0.5, randNormalSeeded(rng, params.ttrMedio, params.ttrMedio * 0.3));
          downDays += ttr; failures++; day += ttr;
          series.push({ t: Math.round(day), value: 1 });
        }
        const costoTotal = failures * params.costoCorrectivo + (params.horizonteDias / 30) * params.costoPreventivo;
        results.push({ disponibilidad: 1 - downDays / params.horizonteDias, failures, downDays, costoTotal, series });
      }
      return {
        kpis: {
          disponibilidad: mean(results.map((r) => r.disponibilidad)), mtbf: dataStats.mean,
          mttr: params.ttrMedio, costoTotalMtto: mean(results.map((r) => r.costoTotal)),
        },
        sampleSeries: results[0].series.length ? results[0].series : [{ t: 0, value: 0 }], seriesLabel: "Eventos de falla", refLine: null,
      };
    },
  },
  {
    id: "pronostico", n: "06", name: "Pronóstico de Demanda", color: "#4B6043", desc: "Suavización exponencial y error de pronóstico (MAPE/RMSE).",
    dataSchema: [
      { key: "demandaHistorica", label: "Demanda histórica por periodo", dist: "normal", mu: 100, sigma: 15 },
    ],
    params: [
      { key: "alfa", label: "Alfa de suavización (0-1)", default: 0.3 },
      { key: "horizonte", label: "Periodos a pronosticar", default: 12 },
    ],
    sensitivityKey: "alfa",
    templates: [
      { name: "Demanda estable", patch: { alfa: 0.2, horizonte: 12 } },
      { name: "Demanda volátil / estacional", patch: { alfa: 0.5, horizonte: 12 } },
    ],
    kpiLabels: { mape: "MAPE (%)", rmse: "RMSE", sesgo: "Sesgo promedio" },
    primaryKpi: "mape",
    simulate(params, dataStats, replicas, seed, rawData) {
      const serie = rawData && rawData.length > 5 ? rawData : Array.from({ length: 40 }, (_, i) => dataStats.mean + Math.sin(i / 3) * dataStats.std + (Math.random() - 0.5) * dataStats.std);
      const cut = Math.max(5, Math.floor(serie.length * 0.8));
      const train = serie.slice(0, cut), test = serie.slice(cut);
      let s = train[0]; const fitted = [s];
      for (let i = 1; i < train.length; i++) { s = params.alfa * train[i] + (1 - params.alfa) * s; fitted.push(s); }
      const forecast = []; let last = s;
      for (let i = 0; i < Math.max(test.length, params.horizonte); i++) { forecast.push(last); }
      const errors = test.map((v, i) => Math.abs((v - forecast[i]) / v));
      const mape = test.length ? mean(errors) * 100 : 0;
      const rmse = test.length ? Math.sqrt(mean(test.map((v, i) => (v - forecast[i]) ** 2))) : 0;
      const sesgo = test.length ? mean(test.map((v, i) => v - forecast[i])) : 0;
      const series = serie.map((v, i) => ({ t: i + 1, value: v })).concat(
        Array.from({ length: params.horizonte }, (_, i) => ({ t: serie.length + i + 1, value: last }))
      );
      return { kpis: { mape, rmse, sesgo }, sampleSeries: series, seriesLabel: "Demanda / Pronóstico", refLine: null };
    },
  },
  {
    id: "optimizacion", n: "07", name: "Optimización de Recursos", color: "#5B4B8A", desc: "Capacidad, utilización y beneficio esperado.",
    dataSchema: [
      { key: "demandaTareas", label: "Demanda de tareas (u)", dist: "normal", mu: 200, sigma: 40 },
      { key: "capacidadDisponible", label: "Capacidad disponible (u)", dist: "normal", mu: 250, sigma: 30 },
    ],
    params: [
      { key: "numRecursos", label: "Número de recursos", default: 5 },
      { key: "capacidadRecurso", label: "Capacidad por recurso (u)", default: 45 },
      { key: "costoRecurso", label: "Costo por recurso ($)", default: 300 },
      { key: "beneficioPorTarea", label: "Beneficio por unidad atendida ($)", default: 8 },
      { key: "replicasDias", label: "Días a simular", default: 100 },
    ],
    sensitivityKey: "numRecursos",
    templates: [
      { name: "Equipo de soporte pequeño", patch: { numRecursos: 3, capacidadRecurso: 30, costoRecurso: 250, beneficioPorTarea: 6, replicasDias: 100 } },
      { name: "Planta con múltiples líneas", patch: { numRecursos: 10, capacidadRecurso: 60, costoRecurso: 500, beneficioPorTarea: 9, replicasDias: 100 } },
    ],
    kpiLabels: { utilizacionPromedio: "Utilización promedio", beneficioNeto: "Beneficio neto esperado ($)", probSobrecapacidad: "P(demanda > capacidad)" },
    primaryKpi: "beneficioNeto",
    simulate(params, dataStats, replicas, seed) {
      const rng = seededRandomFactory(seed);
      const capTotal = params.numRecursos * params.capacidadRecurso;
      const results = []; const series = [];
      for (let d = 0; d < params.replicasDias; d++) {
        const demanda = Math.max(0, randNormalSeeded(rng, dataStats.mean, dataStats.std));
        const atendido = Math.min(demanda, capTotal);
        const beneficio = atendido * params.beneficioPorTarea - params.numRecursos * params.costoRecurso / params.replicasDias;
        results.push({ util: atendido / capTotal, sobre: demanda > capTotal ? 1 : 0, beneficio });
        series.push({ t: d + 1, value: atendido });
      }
      return {
        kpis: {
          utilizacionPromedio: mean(results.map((r) => r.util)), beneficioNeto: mean(results.map((r) => r.beneficio)) * params.replicasDias,
          probSobrecapacidad: mean(results.map((r) => r.sobre)),
        },
        sampleSeries: series, seriesLabel: "Demanda atendida (u)", refLine: capTotal,
      };
    },
  },
  {
    id: "costos", n: "08", name: "Costos y Análisis Financiero", color: "#2F6F4E", desc: "Monte Carlo de VAN y riesgo financiero del proyecto.",
    dataSchema: [
      { key: "flujoCaja", label: "Flujo de caja mensual ($)", dist: "normal", mu: 8000, sigma: 1500 },
      { key: "costoOperativo", label: "Costo operativo mensual ($)", dist: "normal", mu: 2000, sigma: 300 },
    ],
    params: [
      { key: "inversionInicial", label: "Inversión inicial ($)", default: 150000 },
      { key: "tasaDescuentoAnual", label: "Tasa de descuento anual (%)", default: 12 },
      { key: "costosFijosMensuales", label: "Costos fijos mensuales ($)", default: 2000 },
      { key: "horizonteMeses", label: "Horizonte (meses)", default: 36 },
    ],
    sensitivityKey: "horizonteMeses",
    templates: [
      { name: "Proyecto de expansión conservador", patch: { inversionInicial: 150000, tasaDescuentoAnual: 10, costosFijosMensuales: 2000, horizonteMeses: 36 } },
      { name: "Proyecto agresivo de alto crecimiento", patch: { inversionInicial: 400000, tasaDescuentoAnual: 16, costosFijosMensuales: 5000, horizonteMeses: 24 } },
    ],
    kpiLabels: { vanEsperado: "VAN esperado ($)", probVanPositivo: "P(VAN > 0)", var5: "VaR 5% ($)" },
    primaryKpi: "vanEsperado",
    simulate(params, dataStats, replicas, seed) {
      const rng = seededRandomFactory(seed);
      const rMensual = Math.pow(1 + params.tasaDescuentoAnual / 100, 1 / 12) - 1;
      const vans = []; let sampleSeries = [];
      for (let r = 0; r < replicas; r++) {
        let van = -params.inversionInicial; const series = [];
        for (let m = 0; m < params.horizonteMeses; m++) {
          const flujo = randNormalSeeded(rng, dataStats.mean, dataStats.std) - params.costosFijosMensuales;
          van += flujo / Math.pow(1 + rMensual, m + 1);
          series.push({ t: m + 1, value: van });
        }
        vans.push(van);
        if (r === 0) sampleSeries = series;
      }
      return {
        kpis: { vanEsperado: mean(vans), probVanPositivo: vans.filter((v) => v > 0).length / vans.length, var5: percentile(vans, 5) },
        sampleSeries, seriesLabel: "VAN acumulado ($)", refLine: 0,
      };
    },
  },
  {
    id: "riesgo", n: "09", name: "Monte Carlo — Análisis de Riesgo", color: "#9C3D54", desc: "Propagación de incertidumbre, VaR y CVaR.",
    dataSchema: [
      { key: "variableX", label: "Variable de riesgo X", dist: "normal", mu: 100, sigma: 20 },
      { key: "variableZ", label: "Variable secundaria Z", dist: "normal", mu: 50, sigma: 10 },
    ],
    params: [
      { key: "coefA", label: "Coeficiente a  (Y = a·X + b)", default: 2.5 },
      { key: "coefB", label: "Constante b", default: 10 },
      { key: "umbral", label: "Umbral crítico de Y", default: 300 },
      { key: "replicasN", label: "Iteraciones Monte Carlo", default: 2000 },
    ],
    sensitivityKey: "coefA",
    templates: [
      { name: "Exposición moderada", patch: { coefA: 2, coefB: 10, umbral: 300, replicasN: 2000 } },
      { name: "Exposición alta / cola pesada", patch: { coefA: 4, coefB: 20, umbral: 250, replicasN: 3000 } },
    ],
    kpiLabels: { valorEsperadoY: "Valor esperado de Y", var5: "VaR 5%", cvar5: "CVaR 5%", probExceso: "P(Y > umbral)" },
    primaryKpi: "probExceso",
    simulate(params, dataStats, replicas, seed) {
      const rng = seededRandomFactory(seed);
      const ys = []; const series = [];
      for (let i = 0; i < params.replicasN; i++) {
        const x = randNormalSeeded(rng, dataStats.mean, dataStats.std);
        const y = params.coefA * x + params.coefB;
        ys.push(y);
        if (i < 200) series.push({ t: i + 1, value: y });
      }
      const v5 = percentile(ys, 5);
      const cvar5 = mean(ys.filter((y) => y <= v5));
      return {
        kpis: { valorEsperadoY: mean(ys), var5: v5, cvar5, probExceso: ys.filter((y) => y > params.umbral).length / ys.length },
        sampleSeries: series, seriesLabel: "Y simulado", refLine: params.umbral,
      };
    },
  },
];

/* =========================================================================
   LECTURA AUTOMÁTICA DE RESULTADOS
   Cada regla evalúa un KPI contra un umbral de gestión y devuelve una
   conclusión en lenguaje de negocio, no solo el número.
   ========================================================================= */
function pct(x) { return `${(x * 100).toFixed(1)}%`; }
function money(x) { return `$${x.toLocaleString(undefined, { maximumFractionDigits: 0 })}`; }
// KPIs donde "menos es mejor" (costos, tiempos de espera, error de pronóstico, probabilidad de exceso)
const LOWER_IS_BETTER = new Set(["costoTotalEsperado", "esperaPromedio", "mape", "probExceso"]);
function fmtKpi(label, v) {
  if (label && label.includes("$")) return money(v);
  if (Math.abs(v) <= 1.5 && !Number.isInteger(v)) return pct(v);
  return v.toFixed(2);
}

const INTERPRETERS = {
  inventarios: (k) => {
    const out = [];
    out.push(k.nivelServicioEsperado >= 0.95
      ? { level: "good", text: `Nivel de servicio de ${pct(k.nivelServicioEsperado)}: la política de reorden que ya maneja el equipo está cubriendo la demanda casi sin quiebres de stock — buen trabajo.` }
      : k.nivelServicioEsperado >= 0.85
      ? { level: "warn", text: `Nivel de servicio de ${pct(k.nivelServicioEsperado)}: hay quiebres de stock ocasionales. No indica un mal manejo del inventario; es una señal para explorar si vale la pena subir un poco el punto de reorden.` }
      : { level: "bad", text: `Nivel de servicio de ${pct(k.nivelServicioEsperado)}: los faltantes son más frecuentes de lo ideal. Con los datos actuales, ajustar el punto de reorden (s,Q) podría traer una mejora importante sin cambiar el resto del proceso.` });
    out.push(k.rotacion < 4
      ? { level: "warn", text: `Rotación de ${k.rotacion.toFixed(1)}x: hay algo de capital inmovilizado en inventario. Puede ser una decisión consciente de seguridad de stock; si no lo es, hay margen para liberar capital de trabajo.` }
      : { level: "good", text: `Rotación de ${k.rotacion.toFixed(1)}x: el capital invertido en inventario se mueve a un ritmo saludable, en línea con buenas prácticas del sector.` });
    return out;
  },
  logistica: (k) => ([
    k.otif >= 0.95
      ? { level: "good", text: `OTIF de ${pct(k.otif)}: el cumplimiento de la ventana de entrega está en el estándar de clase mundial — la operación actual está funcionando muy bien.` }
      : k.otif >= 0.85
      ? { level: "warn", text: `OTIF de ${pct(k.otif)}: por debajo del 95% de referencia habitual del sector. No refleja necesariamente un problema de ejecución; puede valer la pena revisar tiempos de ruta o la ventana pactada con el cliente.` }
      : { level: "bad", text: `OTIF de ${pct(k.otif)}: el cumplimiento de ventana está lejos del objetivo. Antes de ajustar procesos, conviene confirmar si la ventana pactada es realista para las distancias y tiempos actuales.` },
    { level: "info", text: `Costo total de transporte estimado: ${money(k.costoTotal)} para el horizonte simulado.` },
  ]),
  produccion: (k) => {
    const out = [];
    out.push(k.utilizacion > 0.9
      ? { level: "warn", text: `Utilización de línea de ${pct(k.utilizacion)}: la línea trabaja muy cerca de su límite, lo cual habla bien de la demanda que ha logrado el equipo comercial, aunque deja poco margen ante imprevistos.` }
      : k.utilizacion < 0.55
      ? { level: "warn", text: `Utilización de línea de ${pct(k.utilizacion)}: hay capacidad disponible que podría aprovecharse para más volumen o mantenimiento programado sin afectar el servicio.` }
      : { level: "good", text: `Utilización de línea de ${pct(k.utilizacion)}: buen balance entre capacidad instalada y demanda actual.` });
    out.push(k.tasaDefectoObs > 0.05
      ? { level: "warn", text: `Tasa de defecto observada de ${pct(k.tasaDefectoObs)}: por encima del 5% de referencia. Esto es información valiosa para el equipo de calidad, no un señalamiento — puede guiar dónde enfocar la siguiente revisión del proceso.` }
      : { level: "good", text: `Tasa de defecto observada de ${pct(k.tasaDefectoObs)}: dentro de un rango controlado, reflejo del control de calidad ya vigente.` });
    return out;
  },
  colas: (k) => ([
    k.utilizacion > 0.85
      ? { level: "warn", text: `Utilización del sistema de ${pct(k.utilizacion)}: el equipo de atención está trabajando cerca del límite de su capacidad. Ante picos de demanda, las filas pueden crecer rápido — vale la pena tener un plan de refuerzo para esos momentos.` }
      : k.utilizacion > 0.65
      ? { level: "warn", text: `Utilización de ${pct(k.utilizacion)}: el sistema está exigido pero funcional; conviene monitorear la espera en horas pico.` }
      : { level: "good", text: `Utilización de ${pct(k.utilizacion)}: la capacidad de atención actual está bien dimensionada para la demanda de hoy.` },
    { level: "info", text: `${pct(k.probEspera)} de los clientes espera antes de ser atendido; la espera promedio es de ${k.esperaPromedio.toFixed(1)} min.` },
  ]),
  mantenimiento: (k) => ([
    k.disponibilidad >= 0.98
      ? { level: "good", text: `Disponibilidad de ${pct(k.disponibilidad)}: el programa de mantenimiento actual está logrando confiabilidad de referencia industrial — resultado sólido para el equipo.` }
      : k.disponibilidad >= 0.9
      ? { level: "warn", text: `Disponibilidad de ${pct(k.disponibilidad)}: algo por debajo del 98% deseable. Podría valer la pena evaluar un mantenimiento preventivo ligeramente más frecuente, sin que esto implique que el esquema actual esté mal planteado.` }
      : { level: "bad", text: `Disponibilidad de ${pct(k.disponibilidad)}: las fallas están afectando la operación de forma notoria. Es una buena oportunidad para revisar la frecuencia del mantenimiento preventivo junto con el equipo técnico.` },
    { level: "info", text: `MTBF ≈ ${k.mtbf.toFixed(1)} días entre fallas, MTTR ≈ ${k.mttr.toFixed(1)} días de reparación.` },
  ]),
  pronostico: (k) => ([
    k.mape < 10
      ? { level: "good", text: `Error de pronóstico (MAPE) de ${k.mape.toFixed(1)}%: el modelo de suavización está pronosticando con muy buena precisión.` }
      : k.mape < 20
      ? { level: "warn", text: `Error de pronóstico (MAPE) de ${k.mape.toFixed(1)}%: precisión aceptable, con margen de mejora. Probar otro valor de suavización (α) puede afinar el resultado.` }
      : { level: "warn", text: `Error de pronóstico (MAPE) de ${k.mape.toFixed(1)}%: el patrón actual de demanda es más variable de lo que este modelo simple captura bien — no invalida el trabajo del equipo, solo sugiere probar otro α o un modelo con estacionalidad.` },
    Math.abs(k.sesgo) > k.rmse * 0.3
      ? { level: "warn", text: `Sesgo de ${k.sesgo.toFixed(1)}: el pronóstico tiende a ${k.sesgo > 0 ? "subestimar" : "sobreestimar"} la demanda de forma sistemática. Es un ajuste fino y no un error de método.` }
      : { level: "good", text: "Sin sesgo sistemático relevante entre el pronóstico y la demanda real: el modelo está bien calibrado." },
  ]),
  optimizacion: (k) => ([
    k.beneficioNeto > 0
      ? { level: "good", text: `Beneficio neto esperado de ${money(k.beneficioNeto)}: la asignación de recursos actual es rentable.` }
      : { level: "warn", text: `Beneficio neto esperado de ${money(k.beneficioNeto)}: la configuración actual no genera valor con los supuestos ingresados. Vale la pena revisar los parámetros de capacidad o precio antes de sacar conclusiones definitivas.` },
    k.probSobrecapacidad > 0.2
      ? { level: "warn", text: `${pct(k.probSobrecapacidad)} de probabilidad de que la demanda supere la capacidad instalada: una señal útil para anticipar cuellos de botella, más que un problema actual.` }
      : { level: "good", text: `Solo ${pct(k.probSobrecapacidad)} de probabilidad de exceder la capacidad instalada: buen margen de holgura.` },
  ]),
  costos: (k) => ([
    k.vanEsperado > 0 && k.probVanPositivo >= 0.8
      ? { level: "good", text: `VAN esperado de ${money(k.vanEsperado)} con ${pct(k.probVanPositivo)} de probabilidad de ser positivo: el proyecto se ve financieramente sólido bajo los supuestos actuales.` }
      : k.probVanPositivo >= 0.5
      ? { level: "warn", text: `VAN esperado de ${money(k.vanEsperado)}, con ${pct(k.probVanPositivo)} de probabilidad de ser positivo: hay algo de riesgo financiero que conviene tener presente al decidir, sin que eso reste mérito al análisis ya hecho.` }
      : { level: "warn", text: `Solo ${pct(k.probVanPositivo)} de probabilidad de VAN positivo: bajo los supuestos actuales el proyecto es sensible al riesgo. Puede ser útil revisar los escenarios de costo o ingreso antes de decidir.` },
    { level: "info", text: `VaR 5%: en el 5% de los escenarios menos favorables, el VAN llega hasta ${money(k.var5)}.` },
  ]),
  riesgo: (k) => ([
    k.probExceso > 0.2
      ? { level: "warn", text: `${pct(k.probExceso)} de probabilidad de superar el umbral definido: exposición considerable que vale la pena monitorear de cerca o mitigar, sin que ello cuestione el criterio con el que se definió el umbral.` }
      : k.probExceso > 0.05
      ? { level: "warn", text: `${pct(k.probExceso)} de probabilidad de superar el umbral: exposición moderada, razonable de seguir monitoreando.` }
      : { level: "good", text: `Solo ${pct(k.probExceso)} de probabilidad de superar el umbral crítico: exposición baja bajo los supuestos actuales.` },
    { level: "info", text: `CVaR 5% de ${k.cvar5.toFixed(1)}: pérdida promedio esperada en el 5% de los peores escenarios.` },
  ]),
};

function interpretKpis(moduleId, kpis) {
  const fn = INTERPRETERS[moduleId];
  if (!fn) return [];
  try { return fn(kpis); } catch { return []; }
}

/* =========================================================================
   ESTILOS GLOBALES (hover, transiciones, animación) inyectados una vez
   ========================================================================= */
const GlobalStyle = () => (
  <style>{`
    @keyframes floatIn { from { opacity:0; transform: translateY(6px);} to {opacity:1; transform: translateY(0);} }
    .module-card { position:relative; overflow:hidden; background:#fff; border:1px solid #DCE1E8; border-radius:6px;
      padding:22px; cursor:pointer; text-align:left; transition: border-color .15s ease, box-shadow .15s ease; animation: floatIn .3s ease both; }
    .module-card:hover { border-color: var(--card-c); box-shadow: 0 6px 16px -12px var(--card-c-shadow); }
    .module-card::before { content:''; position:absolute; top:0; left:0; bottom:0; width:4px; background: var(--card-c); }
    .module-badge { display:inline-flex; align-items:center; justify-content:center; width:32px; height:32px; border-radius:4px;
      background: var(--card-c-soft); color: var(--card-c); font-weight:700; font-size:12px; }
    .btn-anim { transition: filter .12s ease, box-shadow .12s ease; }
    .btn-anim:hover { filter: brightness(1.06); box-shadow: 0 4px 10px -6px rgba(16,25,46,.4); }
    .btn-anim:active { filter: brightness(0.97); }
    .step-chip { transition: background .15s ease, border-color .15s ease; }
    .stat-card { transition: box-shadow .15s ease; animation: floatIn .25s ease both; }
    .stat-card:hover { box-shadow: 0 4px 12px -8px rgba(16,25,46,.3); }
    .var-row { transition: background .15s ease; }
    .var-row:hover { background: #FAFBFF; }
    .fade-in { animation: floatIn .3s ease both; }
    table.preview-table th { position: sticky; top:0; }

    /* ---- viñetas animadas características de cada módulo ---- */
    .module-hero { flex: 0 0 260px; height: 92px; background: var(--h-soft); border: 1px solid var(--h-line); border-radius: 6px;
      cursor: pointer; position: relative; overflow: hidden; }
    .module-hero:hover { border-color: var(--h-c); }
    .module-hero:active { filter: brightness(0.98); }
    .module-hero .hint { position:absolute; bottom:3px; right:6px; font-size:9px; letter-spacing:.4px; opacity:0; transition: opacity .15s ease; }
    .module-hero:hover .hint { opacity: 0.65; }
    .module-hero.boosted svg { animation: heroFlash .5s ease; }
    @keyframes heroFlash { 0%{ filter: brightness(1);} 40%{ filter: brightness(1.35);} 100%{ filter: brightness(1);} }

    @keyframes heroSlideEnter { 0%{ transform: translateX(0); opacity:0;} 8%{ opacity:1;} 46%{ transform: translateX(128px); opacity:1;} 58%{ opacity:0;} 100%{ opacity:0; transform: translateX(128px);} }
    @keyframes heroSlideLoop { 0%{ transform: translateX(0);} 100%{ transform: translateX(190px);} }
    @keyframes heroSpin { from { transform: rotate(0deg);} to { transform: rotate(360deg);} }
    @keyframes heroDiceRoll { 0%, 80% { transform: rotate(0deg);} 90% { transform: rotate(95deg);} 100% { transform: rotate(360deg);} }
    @keyframes heroPulseRing { 0%{ transform: scale(0.7); opacity: 0.9;} 100%{ transform: scale(1.9); opacity: 0;} }
    @keyframes heroBounce { 0%, 100% { transform: translateY(0);} 50% { transform: translateY(-6px);} }
    @keyframes heroDashMove { to { stroke-dashoffset: -32; } }
    @keyframes heroCoinDrop { 0%{ transform: translateY(-46px); opacity: 0;} 12%{ opacity:1;} 55%{ transform: translateY(0); opacity:1;} 100%{ transform: translateY(0); opacity:1;} }
    @keyframes heroBarGrow { 0%, 100% { transform: scaleY(1);} 50% { transform: scaleY(1.5);} }
    @keyframes heroDraw { 0%{ stroke-dashoffset: 300; } 45%, 65% { stroke-dashoffset: 0; } 100% { stroke-dashoffset: -300; } }
    @keyframes heroServe { 0%, 70% { transform: translateX(0) scale(1); opacity: 1; } 88% { transform: translateX(48px) scale(0.4); opacity: 0; } 100% { transform: translateX(0) scale(1); opacity: 1; } }

    @media (prefers-reduced-motion: reduce) {
      .module-hero * { animation: none !important; }
    }
  `}</style>
);

/* =========================================================================
   COMPONENTE PRINCIPAL
   ========================================================================= */
export default function SimulationSuiteApp() {
  const [selectedId, setSelectedId] = useState(null);
  const selected = MODULES.find((m) => m.id === selectedId);
  return (
    <>
      <GlobalStyle />
      {!selected ? <ModuleSelector onSelect={setSelectedId} /> : <ModuleWorkflow module={selected} onBack={() => setSelectedId(null)} />}
    </>
  );
}

function ModuleSelector({ onSelect }) {
  return (
    <div style={{ ...font, background: bg, minHeight: "100vh", padding: "0 0 40px" }}>
      <div style={{ background: ink, padding: "22px 20px", marginBottom: 32 }}>
        <div style={{ maxWidth: 1060, margin: "0 auto" }}>
          <div style={{ ...mono, color: "#8FA3C4", fontSize: 11, letterSpacing: 3, fontWeight: 600 }}>PLATAFORMA DE SIMULACIÓN Y ANÁLISIS CUANTITATIVO</div>
          <h1 style={{ ...serif, fontSize: 28, fontWeight: 600, color: "#F4F6F9", margin: "6px 0 4px" }}>Suite de Simulación de Operaciones</h1>
          <p style={{ color: "#A9B4C4", fontSize: 13, margin: 0 }}>Selecciona un módulo para modelar, poner a prueba y decidir con datos.</p>
        </div>
      </div>
      <div style={{ maxWidth: 1060, margin: "0 auto", padding: "0 20px" }}>
        <p style={{ color: textDim, fontSize: 13, marginTop: 0, marginBottom: 24, borderLeft: `3px solid ${border}`, paddingLeft: 12 }}>Cada módulo sigue el mismo flujo: datos → distribución → prueba de hipótesis → parámetros → ejecución → resultados.</p>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(280px, 1fr))", gap: 16 }}>
          {MODULES.map((m, i) => (
            <button key={m.id} onClick={() => onSelect(m.id)} className="module-card"
              style={{ "--card-c": m.color, "--card-c-shadow": hexToRgba(m.color, 0.35), "--card-c-soft": hexToRgba(m.color, 0.12), animationDelay: `${i * 0.04}s` }}>
              <div className="module-badge">{m.n}</div>
              <div style={{ fontSize: 17, fontWeight: 700, color: textMain, margin: "10px 0 4px" }}>{m.name}</div>
              <div style={{ fontSize: 13, color: textDim, lineHeight: 1.4 }}>{m.desc}</div>
              <div style={{ display: "flex", gap: 4, marginTop: 12 }}>
                {m.dataSchema.map((v) => (
                  <span key={v.key} style={{ fontSize: 10, ...mono, color: m.color, background: hexToRgba(m.color, 0.1), padding: "2px 6px", borderRadius: 20 }}>{v.label.split(" ")[0]}</span>
                ))}
              </div>
            </button>
          ))}
        </div>
      </div>
    </div>
  );
}

/* =========================================================================
   STEPPANEL — sección de expediente: cabecera oscura con número e índice,
   cuerpo en papel blanco. Sustituye la tarjeta genérica por un formato
   de informe técnico.
   ========================================================================= */
function StepPanel({ n, title, color, children }) {
  return (
    <div style={{ background: panel, border: `1px solid ${border}`, borderRadius: 3, overflow: "hidden" }} className="fade-in">
      <div style={{ background: ink, padding: "13px 20px", display: "flex", alignItems: "baseline", gap: 12, borderBottom: `2px solid ${color}` }}>
        <span style={{ ...mono, color, fontSize: 13, fontWeight: 700, letterSpacing: 1 }}>{n}</span>
        <h2 style={{ ...serif, color: "#F4F6F9", fontSize: 18, fontWeight: 600, margin: 0 }}>{title}</h2>
      </div>
      <div style={{ padding: 22 }}>{children}</div>
    </div>
  );
}

function Purpose({ children }) {
  return (
    <div style={{ background: "#F5F7FA", border: `1px solid ${border}`, borderRadius: 4, padding: "11px 14px", marginBottom: 18, fontSize: 13, color: textMain, lineHeight: 1.55 }}>
      <span style={{ ...mono, fontSize: 10, color: textDim, textTransform: "uppercase", letterSpacing: 0.6, display: "block", marginBottom: 3 }}>¿Para qué sirve este paso?</span>
      {children}
    </div>
  );
}

// valores por defecto de cada distribución, expresados en términos operativos
function defaultVarConfig(v) {
  const mu = v.mu ?? (v.lambda ? Math.max(1, Math.round(1 / v.lambda)) : 50);
  const sigma = v.sigma ?? Math.max(1, +(mu * 0.2).toFixed(2));
  return {
    dist: v.dist || "normal",
    mu, sigma,
    meanGap: v.lambda ? +(1 / v.lambda).toFixed(2) : Math.max(1, +(mu * 0.3).toFixed(2)),
    lambdaRate: Math.max(1, +(mu / 10).toFixed(2)),
    min: Math.max(0, +(mu - sigma).toFixed(2)),
    max: +(mu + sigma).toFixed(2),
  };
}

/* --------------------------- flujo genérico de 6 pasos --------------------------- */
function ModuleWorkflow({ module, onBack }) {
  const C = module.color;
  const [step, setStep] = useState(1);
  const [mode, setMode] = useState("real");
  const [rawTable, setRawTable] = useState(null);
  const [columns, setColumns] = useState([]);
  const [columnKinds, setColumnKinds] = useState({}); // { colName: "numeric" | "date" }
  const [useDiffs, setUseDiffs] = useState(false); // usar diferencias entre filas consecutivas (interarribo)
  const [selectedVar, setSelectedVar] = useState(module.dataSchema[0].key);
  const [genConfig, setGenConfig] = useState(
    Object.fromEntries(module.dataSchema.map((v) => [v.key, defaultVarConfig(v)]))
  );
  const [genN, setGenN] = useState(200);
  const [genSeed, setGenSeed] = useState(42);
  const [alpha, setAlpha] = useState(0.05);
  const [gof, setGof] = useState(null);
  const initialParams = Object.fromEntries(module.params.map((p) => [p.key, p.default]));
  const [modelParams, setModelParams] = useState({ ...initialParams, replicas: 200, seed: 42 });
  const [simResult, setSimResult] = useState(null);
  const [sensitivity, setSensitivity] = useState(null);
  const [scenarios, setScenarios] = useState([]);
  const [showSynthetic, setShowSynthetic] = useState(false);
  const [smoothOutliers, setSmoothOutliers] = useState(false);
  const [whatIfValue, setWhatIfValue] = useState(null);
  const [whatIfLive, setWhatIfLive] = useState(null);
  const [seasonalOn, setSeasonalOn] = useState(false);
  const [seasonalProjection, setSeasonalProjection] = useState(null);
  const [statusQuo, setStatusQuo] = useState(null);
  const [reportDownloaded, setReportDownloaded] = useState(false);
  const fileInput = useRef(null);

  const steps = ["Ingesta de Datos", "Distribuciones", "Prueba de Hipótesis", "Configuración del Modelo", "Ejecución", "Resultados"];

  const rawValuesRaw = useMemo(() => {
    if (!rawTable || !selectedVar) return null;
    const kind = columnKinds[selectedVar] || "numeric";
    if (kind === "date") {
      const dates = rawTable.map((row) => parseDateFlexible(row[selectedVar])).filter(Boolean).sort((a, b) => a - b);
      if (dates.length < 3) return null;
      const diffs = [];
      for (let i = 1; i < dates.length; i++) {
        const d = (dates[i] - dates[i - 1]) / 86400000;
        if (d > 0) diffs.push(d);
      }
      return diffs.length ? diffs : null;
    }
    const nums = rawTable.map((row) => row[selectedVar]).filter((v) => typeof v === "number" && !isNaN(v));
    if (useDiffs) {
      const diffs = [];
      for (let i = 1; i < nums.length; i++) {
        const d = nums[i] - nums[i - 1];
        if (d > 0) diffs.push(d);
      }
      return diffs.length >= 3 ? diffs : (nums.length ? nums : null);
    }
    return nums.length ? nums : null;
  }, [rawTable, selectedVar, columnKinds, useDiffs]);
  const dataHealth = useMemo(() => (rawValuesRaw ? detectOutliers(rawValuesRaw) : null), [rawValuesRaw]);
  const rawData = useMemo(() => {
    if (!rawValuesRaw) return null;
    if (smoothOutliers && dataHealth && dataHealth.count > 0) return rawValuesRaw.map((v) => Math.min(dataHealth.hi, Math.max(dataHealth.lo, v)));
    return rawValuesRaw;
  }, [rawValuesRaw, smoothOutliers, dataHealth]);
  const dataStats = useMemo(() => (rawData && rawData.length ? { mean: mean(rawData), std: std(rawData) } : null), [rawData]);
  // serie explorable de la base de datos: fila vs. valor, con media móvil de referencia
  const dbChartData = useMemo(() => {
    if (!rawData || !rawData.length) return null;
    const window = Math.max(3, Math.round(rawData.length * 0.05));
    return rawData.map((v, i) => {
      const lo = Math.max(0, i - window), hi = Math.min(rawData.length, i + window + 1);
      const slice = rawData.slice(lo, hi);
      return { fila: i + 1, valor: v, tendencia: mean(slice) };
    });
  }, [rawData]);

  // si la columna elegida es de tipo fecha, el valor crudo (epoch) no tiene sentido:
  // siempre hay que trabajar con el tiempo transcurrido entre fechas consecutivas
  useEffect(() => {
    if (selectedVar && columnKinds[selectedVar] === "date" && !useDiffs) setUseDiffs(true);
  }, [selectedVar, columnKinds]); // eslint-disable-line react-hooks/exhaustive-deps

  // Detecta columnas numéricas mirando una muestra de filas (no solo la primera) y
  // convierte valores "casi numéricos" (con espacios, comas de miles, etc.) a número real.
  // Los CSV/Excel reales suelen tener celdas vacías o formatos inconsistentes que hacían
  // que la primera fila decidiera mal el tipo de columna, dejando la gráfica sin datos.
  function coerceNumber(v) {
    if (typeof v === "number") return isNaN(v) ? null : v;
    if (v == null) return null;
    const s = String(v).trim().replace(/,/g, "");
    if (s === "") return null;
    const n = Number(s);
    return isNaN(n) ? null : n;
  }
  function cleanParsedRows(rawRows) {
    if (!rawRows || !rawRows.length) return { rows: [], cols: [], numericCols: [], dateCols: [] };
    // quita el caracter BOM que a veces queda pegado al primer encabezado
    const rows = rawRows.map((row) => {
      const clean = {};
      Object.keys(row).forEach((k) => { clean[k.replace(/^\uFEFF/, "").trim()] = row[k]; });
      return clean;
    });
    const headers = Object.keys(rows[0]);
    const sample = rows.slice(0, Math.min(50, rows.length));
    const numericCols = headers.filter((h) => {
      const vals = sample.map((r) => r[h]).filter((v) => v !== null && v !== undefined && v !== "");
      if (!vals.length) return false;
      const okCount = vals.filter((v) => coerceNumber(v) !== null).length;
      return okCount / vals.length >= 0.7;
    });
    numericCols.forEach((h) => rows.forEach((r) => { r[h] = coerceNumber(r[h]); }));
    // columnas de fecha: no numéricas, pero cuyos valores se interpretan como fecha
    const dateCols = headers.filter((h) => {
      if (numericCols.includes(h)) return false;
      const vals = sample.map((r) => r[h]).filter((v) => v !== null && v !== undefined && v !== "");
      if (!vals.length) return false;
      const okCount = vals.filter((v) => parseDateFlexible(v) !== null).length;
      return okCount / vals.length >= 0.7;
    });
    const cols = [...numericCols, ...dateCols];
    return { rows, cols: cols.length ? cols : headers, numericCols, dateCols };
  }

  function applyParsedRows(rawRows) {
    if (!rawRows.length) return;
    const { rows, cols, numericCols, dateCols } = cleanParsedRows(rawRows);
    if (!rows.length) return;
    setColumns(cols);
    setColumnKinds(Object.fromEntries([...numericCols.map((c) => [c, "numeric"]), ...dateCols.map((c) => [c, "date"])]));
    setRawTable(rows);
    setMode("real");
    if (cols.length) {
      // evita elegir por defecto una columna tipo "ID" (numérica pero poco informativa para graficar)
      const meaningful = numericCols.filter((c) => !/(^|_)id($|_)/i.test(c));
      const { col, useDiffs: diffMode } = chooseDefaultColumn(meaningful.length ? meaningful : numericCols, dateCols, module.dataSchema[0]);
      setSelectedVar(col || cols[0]);
      setUseDiffs(!!diffMode);
    }
  }

  function handleFile(e) {
    const file = e.target.files[0];
    if (!file) return;
    const isExcel = /\.xlsx?$/i.test(file.name);
    if (isExcel) {
      const reader = new FileReader();
      reader.onload = (evt) => {
        const wb = XLSX.read(evt.target.result, { type: "array" });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet, { defval: null });
        applyParsedRows(rows);
      };
      reader.readAsArrayBuffer(file);
    } else {
      Papa.parse(file, {
        header: true, dynamicTyping: true, skipEmptyLines: true,
        complete: (res) => applyParsedRows(res.data),
      });
    }
  }

  function generateSynthetic() {
    const rng = seededRandomFactory(genSeed);
    const rows = [];
    for (let i = 0; i < genN; i++) {
      const row = {};
      module.dataSchema.forEach((v) => {
        const cfg = genConfig[v.key];
        let val;
        if (cfg.dist === "normal") val = Math.max(0, randNormalSeeded(rng, cfg.mu, cfg.sigma));
        else if (cfg.dist === "exponential") val = randExpSeeded(rng, 1 / Math.max(0.0001, cfg.meanGap));
        else if (cfg.dist === "poisson") val = randPoissonSeeded(rng, Math.max(0.0001, cfg.lambdaRate));
        else val = randUniformSeeded(rng, cfg.min, cfg.max);
        row[v.key] = +val.toFixed(3);
      });
      rows.push(row);
    }
    setColumns(module.dataSchema.map((v) => v.key));
    setRawTable(rows);
    setSelectedVar(module.dataSchema[0].key);
    setMode("synthetic");
  }

  const distFit = useMemo(() => {
    if (!rawData || !rawData.length) return null;
    const m = mean(rawData), s = std(rawData);
    return {
      normal: { mu: m, sigma: s },
      exponential: { lambda: 1 / m },
      poisson: { lambda: m },
      uniform: { a: arrMin(rawData), b: arrMax(rawData) },
      skew: skewness(rawData), hist: histogram(rawData),
    };
  }, [rawData]);

  function runGOF(distType) {
    if (!rawData) return;
    const params = distType === "normal" ? distFit.normal
      : distType === "exponential" ? distFit.exponential
      : distType === "poisson" ? distFit.poisson
      : { a: distFit.uniform.a, b: distFit.uniform.b };
    const res = chiSquareGOF(rawData, distType, params);
    const p = chiSquarePValue(res.chi2, res.df);
    setGof({ ...res, p, distType, reject: p < alpha });
  }
  // evalúa las 4 distribuciones candidatas de una sola vez y ordena de mejor a peor ajuste,
  // para poder recomendar automáticamente la más adecuada según los datos cargados
  const allDistResults = useMemo(() => (rawData && rawData.length >= 8 && distFit ? evaluateAllDistributions(rawData, distFit, alpha) : null), [rawData, distFit, alpha]);
  const bestDist = allDistResults ? allDistResults[0] : null;

  function runSimulation() {
    try {
      const stats = dataStats || { mean: 50, std: 10 };
      const result = module.simulate(modelParams, stats, modelParams.replicas, modelParams.seed, rawData);
      setSimResult(result);
      const base = modelParams[module.sensitivityKey];
      // Si el parámetro base es un conteo (entero: servidores, recursos, etc.), las
      // variaciones de sensibilidad también deben quedar en enteros; de lo contrario
      // valores como 1.6 pueden no tener sentido de negocio o, en algunos módulos,
      // provocar errores internos (ver módulo "colas").
      const isCount = Number.isInteger(base);
      const sens = [-0.2, -0.1, 0, 0.1, 0.2].map((delta) => {
        const raw = base * (1 + delta);
        const val = isCount ? Math.max(1, Math.round(raw)) : Math.max(0.01, Math.round(raw * 100) / 100);
        const r = module.simulate({ ...modelParams, [module.sensitivityKey]: val }, stats, Math.max(20, Math.floor(modelParams.replicas / 4)), modelParams.seed, rawData);
        return { variacion: `${(delta * 100).toFixed(0)}%`, valorParam: val, kpi: r.kpis[module.primaryKpi] };
      });
      setSensitivity(sens);
    } catch (err) {
      console.error("No se pudo ejecutar la simulación:", err);
      alert("Ocurrió un problema ejecutando la simulación con los parámetros/datos actuales. Revisa los valores ingresados e intenta de nuevo.");
    }
  }
  function runWhatIf(val) {
    try {
      const stats = dataStats || { mean: 50, std: 10 };
      const baseP = module.params.find((p) => p.key === module.sensitivityKey);
      const isCount = Number.isInteger(baseP?.default ?? modelParams[module.sensitivityKey]);
      const useVal = isCount ? Math.max(1, Math.round(val)) : val;
      const r = module.simulate({ ...modelParams, [module.sensitivityKey]: useVal }, stats, Math.max(20, Math.floor(modelParams.replicas / 4)), modelParams.seed, rawData);
      setWhatIfValue(useVal);
      setWhatIfLive(r.kpis[module.primaryKpi]);
    } catch (err) {
      console.error("No se pudo calcular el escenario '¿Y si...?':", err);
    }
  }
  // patrón estacional ilustrativo (ej. pico de fin de año) para proyectar el KPI principal a futuro
  const seasonalProjectionData = useMemo(() => {
    if (!seasonalOn || !simResult) return null;
    const base = mean(simResult.sampleSeries.map((s) => s.value));
    const seasonalIndex = [1.05, 0.95, 1.0, 0.9, 0.95, 1.0, 1.05, 1.1, 1.0, 0.95, 1.15, 1.25];
    return seasonalIndex.map((idx, i) => ({ periodo: `Periodo ${i + 1}`, valor: +(base * idx).toFixed(2) }));
  }, [seasonalOn, simResult]);
  function addScenario() {
    if (!simResult) return;
    setScenarios((prev) => [...prev, { nombre: `Escenario ${prev.length + 1}`, params: { ...modelParams }, kpis: { ...simResult.kpis } }]);
  }
  // Construye el informe como HTML autocontenido (sin dependencias externas: nada de R,
  // nada de recharts) con las gráficas dibujadas en SVG plano, para que se pueda abrir
  // directamente en cualquier navegador o convertir a PDF con el diálogo de impresión.
  function buildReportHtml() {
    const fecha = new Date().toLocaleDateString();
    const section = (n, title, body) => `<section class="rpt-section"><h2>${n}. ${escapeXml(title)}</h2>${body}</section>`;
    const p = (txt) => `<p>${txt}</p>`;

    // 1. Datos utilizados
    const dataBody = p(`Variable analizada: <b>${escapeXml(selectedVar || "N/D")}</b>${useDiffs ? " (tiempo entre eventos consecutivos)" : ""} · Origen: ${mode === "real" ? "datos reales cargados por el usuario (CSV/Excel)" : "datos de ejemplo generados para exploración"}.`) +
      (rawData ? p(`Tamaño de muestra: ${rawData.length} observaciones · Promedio histórico ≈ ${mean(rawData).toFixed(2)} · Volatilidad ≈ ${std(rawData).toFixed(2)}.`) : p("Aún no se cargaron datos en esta sesión.")) +
      (dataHealth && dataHealth.count > 0 ? p(`Se detectaron ${dataHealth.count} valor(es) fuera de lo habitual (${(dataHealth.pct * 100).toFixed(1)}% de la muestra)${smoothOutliers ? ", y se aplicó un suavizado antes del análisis." : ", que no fueron suavizados en esta corrida."} Esto es común en datos operativos reales.`) : "") +
      (distFit ? `<div class="rpt-chart">${svgBarChart({ data: distFit.hist, xKey: "bin", yKey: "count", color: C, title: `Distribución observada de ${selectedVar || ""}` })}</div>` : "");

    // 2. Hipótesis — H0/H1 + recomendación
    let hypBody;
    if (allDistResults) {
      const rows = allDistResults.map((r) => `<tr class="${r.distType === bestDist.distType ? "rpt-best" : ""}"><td>${DIST_LABELS[r.distType]}${r.distType === bestDist.distType ? " ★" : ""}</td><td style="text-align:right">${(r.p * 100).toFixed(1)}%</td><td style="color:${r.reject ? "#9B2C2C" : "#1B7A5A"}">${r.reject ? "Se rechaza H0" : "No se rechaza H0"}</td></tr>`).join("");
      hypBody = p(`Para cada distribución candidata, se plantea: <b>H0</b> — "${escapeXml(selectedVar || "")}" sí se comporta como esa distribución (las diferencias observadas son solo azar de muestreo); <b>H1</b> — "${escapeXml(selectedVar || "")}" NO se comporta como esa distribución.`) +
        `<table class="rpt-table"><thead><tr><th>Distribución</th><th style="text-align:right">p-valor</th><th>Resultado (α=${(alpha * 100).toFixed(0)}%)</th></tr></thead><tbody>${rows}</tbody></table>` +
        `<div class="rpt-callout ${bestDist.reject ? "warn" : "good"}"><b>Recomendación del aplicativo:</b> ` +
        (bestDist.reject
          ? `Ninguna distribución clásica describe bien a "${escapeXml(selectedVar || "")}" con este nivel de exigencia. La menos mala es <b>${DIST_LABELS[bestDist.distType]}</b> (${(bestDist.p * 100).toFixed(1)}%), pero se recomienda simular con los datos históricos directamente en vez de forzar un patrón teórico.`
          : `La distribución <b>${DIST_LABELS[bestDist.distType]}</b> es el mejor supuesto (${(bestDist.p * 100).toFixed(1)}% de coincidencia, no se rechaza H0): rechazar H0 habría significado que ese patrón no explica el comportamiento real de los datos; al no rechazarse, puede usarse con confianza.`) +
        `</div>`;
    } else {
      hypBody = p("La prueba de bondad de ajuste no se pudo calcular en esta sesión (se necesitan al menos 8 observaciones).");
    }

    // 3. Configuración del modelo
    const paramsRows = module.params.map((pm) => `<tr><td>${escapeXml(pm.label)}</td><td>${modelParams[pm.key]}</td></tr>`).join("");
    const paramsBody = `<table class="rpt-table"><tbody>${paramsRows}<tr><td>Repeticiones del experimento</td><td>${modelParams.replicas}</td></tr></tbody></table>`;

    // 4. Resultados clave (KPIs + trayectoria + sensibilidad)
    let resultsBody = "";
    if (simResult) {
      const kpiData = Object.entries(simResult.kpis).map(([k, v]) => ({ nombre: module.kpiLabels[k] || k, valor: typeof v === "number" ? v : 0 }));
      resultsBody += `<div class="rpt-kpis">${Object.entries(simResult.kpis).map(([k, v], i) => `<div class="rpt-kpi" style="border-left-color:${KPI_PALETTE[i % KPI_PALETTE.length]}"><div class="rpt-kpi-label">${escapeXml(module.kpiLabels[k] || k)}</div><div class="rpt-kpi-value">${typeof v === "number" ? fmtNum(v) : v}</div></div>`).join("")}</div>`;
      resultsBody += `<div class="rpt-chart">${svgBarChart({ data: kpiData, xKey: "nombre", yKey: "valor", color: C, title: "Indicadores clave de la simulación" })}</div>`;
      resultsBody += `<div class="rpt-chart">${svgLineChart({ data: simResult.sampleSeries, yKey: "value", color: C, title: `Trayectoria simulada (${simResult.seriesLabel})`, refLine: simResult.refLine })}</div>`;
      if (sensitivity) resultsBody += `<div class="rpt-chart">${svgBarChart({ data: sensitivity.map((s) => ({ nombre: s.variacion, valor: s.kpi })), xKey: "nombre", yKey: "valor", color: KPI_PALETTE[4], title: `Sensibilidad de "${module.kpiLabels[module.primaryKpi]}"` })}</div>`;
    } else {
      resultsBody = p("Simulación no ejecutada en esta sesión.");
    }

    // 5. Lectura de resultados
    const readingBody = simResult
      ? interpretKpis(module.id, simResult.kpis).map((i) => `<div class="rpt-insight ${i.level}">${escapeXml(i.text)}</div>`).join("")
      : p("Ejecuta la simulación en el Paso 5 para obtener una lectura de resultados.");

    // 6. Costo de oportunidad
    let oppBody = "";
    if (statusQuo && simResult) {
      const label = module.kpiLabels[module.primaryKpi];
      const sq = statusQuo.kpis[module.primaryKpi], opt = simResult.kpis[module.primaryKpi];
      const lowerBetter = LOWER_IS_BETTER.has(module.primaryKpi);
      const diff = lowerBetter ? sq - opt : opt - sq;
      oppBody = `<div class="rpt-chart">${svgBarChart({ data: [{ nombre: "Status Quo", valor: sq }, { nombre: "Escenario evaluado", valor: opt }], xKey: "nombre", yKey: "valor", color: diff >= 0 ? "#1B7A5A" : "#9A6A16", title: "Status Quo vs. escenario evaluado" })}</div>` +
        p(Math.abs(diff) < 1e-9
          ? `No se observa una diferencia relevante entre el Status Quo y el escenario evaluado en <b>${escapeXml(label)}</b>.`
          : diff > 0
          ? `Frente al Status Quo, el escenario evaluado mejora <b>${escapeXml(label)}</b> en aproximadamente ${escapeXml(fmtKpi(label, Math.abs(diff)))}.`
          : `Frente al Status Quo, el escenario evaluado muestra un resultado algo menos favorable en <b>${escapeXml(label)}</b> (diferencia de ${escapeXml(fmtKpi(label, Math.abs(diff)))}).`);
    } else {
      oppBody = p("No se fijó un Status Quo en esta sesión.");
    }

    // 7. Escenarios guardados
    let scenBody = "";
    if (scenarios.length) {
      scenBody = `<div class="rpt-chart">${svgBarChart({ data: scenarios.map((s) => ({ nombre: s.nombre, valor: s.kpis[module.primaryKpi] })), xKey: "nombre", yKey: "valor", color: C, title: `Comparación de escenarios — ${module.kpiLabels[module.primaryKpi] || ""}` })}</div>`;
      const kpiKeys = simResult ? Object.keys(simResult.kpis) : [];
      scenBody += `<table class="rpt-table"><thead><tr><th>Escenario</th>${kpiKeys.map((k) => `<th style="text-align:right">${escapeXml(module.kpiLabels[k] || k)}</th>`).join("")}</tr></thead><tbody>` +
        scenarios.map((s) => `<tr><td>${escapeXml(s.nombre)}</td>${kpiKeys.map((k) => `<td style="text-align:right">${typeof s.kpis[k] === "number" ? s.kpis[k].toFixed(2) : s.kpis[k]}</td>`).join("")}</tr>`).join("") + `</tbody></table>`;
    } else {
      scenBody = p("No se guardaron escenarios adicionales en esta sesión.");
    }

    return `<!DOCTYPE html><html lang="es"><head><meta charset="UTF-8"/>
<title>Informe Gerencial — ${escapeXml(module.name)}</title>
<style>
  @page { size: A4; margin: 18mm 14mm; }
  * { box-sizing: border-box; }
  body { font-family: 'Source Sans Pro', Arial, sans-serif; color: #151B27; background: #fff; margin: 0; padding: 24px; line-height: 1.5; }
  h1 { font-family: Georgia, 'Times New Roman', serif; font-size: 24px; margin: 0 0 4px; color: ${C}; }
  h2 { font-size: 16px; border-bottom: 2px solid ${C}; padding-bottom: 4px; margin-top: 30px; }
  .rpt-subtitle { color: #5B6675; font-size: 13px; margin-bottom: 2px; }
  .rpt-date { color: #5B6675; font-size: 12px; margin-bottom: 20px; }
  .rpt-section { page-break-inside: avoid; margin-bottom: 6px; }
  .rpt-chart { margin: 14px 0; text-align: center; }
  .rpt-table { width: 100%; border-collapse: collapse; font-size: 12.5px; margin: 10px 0; }
  .rpt-table th, .rpt-table td { border-bottom: 1px solid #DCE1E8; padding: 6px 8px; text-align: left; }
  .rpt-table th { color: #5B6675; font-weight: 600; }
  tr.rpt-best { background: #EAF5EF; }
  .rpt-callout { border-radius: 6px; padding: 12px 14px; font-size: 13.5px; margin: 12px 0; border-left: 4px solid; }
  .rpt-callout.good { background: #EAF5EF; border-color: #1B7A5A; }
  .rpt-callout.warn { background: #FBF3E3; border-color: #9A6A16; }
  .rpt-insight { border: 1px solid #DCE1E8; border-left: 3px solid #5B6675; border-radius: 4px; padding: 8px 12px; margin-bottom: 8px; font-size: 13.5px; }
  .rpt-insight.good { border-left-color: #1B7A5A; }
  .rpt-insight.bad { border-left-color: #9B2C2C; }
  .rpt-insight.warn { border-left-color: #9A6A16; }
  .rpt-insight.info { border-left-color: #5B6675; }
  .rpt-kpis { display: flex; flex-wrap: wrap; gap: 10px; margin: 12px 0; }
  .rpt-kpi { flex: 1 1 150px; background: #FAFBFC; border: 1px solid #DCE1E8; border-left: 4px solid ${C}; border-radius: 6px; padding: 10px 12px; }
  .rpt-kpi-label { font-size: 10.5px; text-transform: uppercase; letter-spacing: 0.5px; color: #5B6675; }
  .rpt-kpi-value { font-family: 'JetBrains Mono', monospace; font-size: 17px; font-weight: 700; margin-top: 3px; color: ${C}; }
  .rpt-footer { margin-top: 30px; padding-top: 14px; border-top: 1px solid #DCE1E8; font-size: 12px; color: #5B6675; }
  @media print { .rpt-noprint { display: none !important; } }
</style></head><body>
  <h1>Informe Gerencial de Simulación — ${escapeXml(module.name)}</h1>
  <div class="rpt-subtitle">Suite de Simulación y Análisis de Operaciones</div>
  <div class="rpt-date">${fecha}</div>
  <p>Este informe traduce los resultados de la simulación del módulo <b>${escapeXml(module.name)}</b> a un lenguaje claro para la toma de decisiones. La información aquí presentada busca apoyar — no reemplazar — el criterio y la experiencia ya aplicados por el equipo en la gestión diaria de esta operación.</p>
  ${section(1, "Datos utilizados", dataBody)}
  ${section(2, "Prueba de hipótesis — bondad de ajuste", hypBody)}
  ${section(3, "Configuración del modelo", paramsBody)}
  ${section(4, "Resultados clave", resultsBody)}
  ${section(5, "Lectura de resultados", readingBody)}
  ${section(6, "Costo de oportunidad — Status Quo vs. escenario evaluado", oppBody)}
  ${section(7, "Comparación de escenarios guardados", scenBody)}
  <div class="rpt-footer">Los resultados de esta simulación son un insumo para la conversación con el equipo, no un veredicto sobre su desempeño. Las metodologías y criterios ya vigentes en la operación siguen siendo la base; este análisis simplemente aporta una vista adicional, basada en datos, para decidir con más información dónde puede valer la pena ajustar.</div>
</body></html>`;
  }

  function downloadReportHtml() {
    try {
      downloadTextFile(`informe_${module.id}.html`, buildReportHtml(), "text/html");
      setReportDownloaded(true);
    } catch (err) {
      console.error("No se pudo generar el informe HTML:", err);
      alert("Ocurrió un problema generando el informe. Intenta de nuevo.");
    }
  }

  // Genera un PDF sin dependencias externas, disparando el diálogo de impresión del
  // navegador (el usuario elige "Guardar como PDF"). Antes esto se hacía abriendo una
  // pestaña nueva con window.open(), pero muchos navegadores y, sobre todo, vistas
  // previas dentro de un iframe (como la de este mismo editor) BLOQUEAN los popups sin
  // avisar claramente — el resultado era que el PDF simplemente nunca se generaba.
  // Ahora usamos un <iframe> oculto insertado en la misma página: no es un popup, así
  // que no lo bloquea el navegador, y solo si eso llegara a fallar probamos con
  // window.open() como respaldo.
  function downloadReportPdf() {
    try {
      const html = buildReportHtml();
      const iframe = document.createElement("iframe");
      iframe.style.position = "fixed";
      iframe.style.right = "0";
      iframe.style.bottom = "0";
      iframe.style.width = "0";
      iframe.style.height = "0";
      iframe.style.border = "0";
      iframe.setAttribute("aria-hidden", "true");
      document.body.appendChild(iframe);

      const cleanup = () => { try { document.body.removeChild(iframe); } catch { /* noop */ } };

      const doc = iframe.contentWindow?.document;
      if (!doc) { cleanup(); throw new Error("No se pudo preparar el documento de impresión."); }
      doc.open();
      doc.write(html);
      doc.close();

      const triggerPrint = () => {
        try {
          iframe.contentWindow.focus();
          iframe.contentWindow.print();
        } catch (printErr) {
          console.error("Falló la impresión vía iframe, probando con ventana nueva:", printErr);
          const w = window.open("", "_blank");
          if (!w) { alert("No se pudo generar el PDF: tu navegador está bloqueando la vista de impresión. Usa la opción de descarga en HTML y ábrelo/imprímelo manualmente."); cleanup(); return; }
          w.document.open(); w.document.write(html); w.document.close(); w.document.title = `informe_${module.id}`;
          setTimeout(() => { try { w.focus(); w.print(); } catch { /* noop */ } }, 300);
        } finally {
          // Se deja tiempo para que el navegador procese el diálogo de impresión antes
          // de quitar el iframe del DOM (quitarlo demasiado pronto cancela la impresión).
          setTimeout(cleanup, 1000);
        }
      };

      if (doc.readyState === "complete") setTimeout(triggerPrint, 300);
      else iframe.onload = () => setTimeout(triggerPrint, 300);

      setReportDownloaded(true);
    } catch (err) {
      console.error("No se pudo generar el PDF:", err);
      alert("Ocurrió un problema generando el PDF. Intenta de nuevo, o usa la opción de descarga en HTML.");
    }
  }

  const labelStyle = { color: textDim, fontSize: 11.5, textTransform: "uppercase", letterSpacing: 0.6, marginBottom: 6, display: "block", ...font };
  const inputStyle = { ...mono, background: "#FAFBFC", border: `1px solid ${borderStrong}`, borderRadius: 4, padding: "9px 10px", color: textMain, width: "100%" };
  const btnPrimary = { background: C, color: "#fff", border: "none", borderRadius: 4, padding: "10px 18px", fontWeight: 600, cursor: "pointer", ...font, fontSize: 13.5 };
  const btnGhost = { background: "#fff", color: textMain, border: `1px solid ${borderStrong}`, borderRadius: 4, padding: "10px 18px", cursor: "pointer", ...font, fontSize: 13.5 };

  return (
    <div style={{ ...font, color: textMain, background: bg, minHeight: "100vh", padding: "28px 20px" }}>
      <div style={{ maxWidth: 1020, margin: "0 auto" }}>
        <button className="btn-anim" onClick={onBack} style={{ ...btnGhost, fontSize: 13, padding: "6px 12px", marginBottom: 16 }}>← Todos los módulos</button>
        <div style={{ marginBottom: 24, display: "flex", justifyContent: "space-between", alignItems: "center", gap: 20, flexWrap: "wrap" }}>
          <div style={{ flex: "1 1 320px" }}>
            <div style={{ ...mono, color: C, fontSize: 11, letterSpacing: 2, fontWeight: 700 }}>MÓDULO {module.n}</div>
            <h1 style={{ ...serif, fontSize: 25, fontWeight: 600, margin: "4px 0", color: textMain, borderBottom: `2px solid ${C}`, display: "inline-block", paddingBottom: 4 }}>{module.name}</h1>
            <p style={{ color: textDim, fontSize: 13.5, marginTop: 8 }}>{module.desc}</p>
          </div>
          <ModuleHero id={module.id} color={C} />
        </div>

        <div style={{ position: "relative", marginBottom: 28, padding: "0 4px" }}>
          <div style={{ position: "absolute", top: 13, left: 18, right: 18, height: 2, background: border }} />
          <div style={{ position: "absolute", top: 13, left: 18, height: 2, background: C, width: `calc(${(step - 1) / (steps.length - 1) * 100}% - ${(step - 1) / (steps.length - 1) * 36}px)`, transition: "width .2s ease" }} />
          <div style={{ position: "relative", display: "flex", justifyContent: "space-between" }}>
            {steps.map((s, i) => {
              const n = i + 1, done = n < step, active = n === step;
              return (
                <button key={i} onClick={() => setStep(n)} className="btn-anim" style={{ background: "none", border: "none", cursor: "pointer", display: "flex", flexDirection: "column", alignItems: "center", gap: 6, width: 90, ...font }}>
                  <span style={{
                    width: 26, height: 26, borderRadius: "50%", display: "flex", alignItems: "center", justifyContent: "center",
                    ...mono, fontSize: 11, fontWeight: 700,
                    background: done || active ? C : "#fff",
                    color: done || active ? "#fff" : textDim,
                    border: `2px solid ${done || active ? C : borderStrong}`,
                  }}>{done ? "✓" : String(n).padStart(2, "0")}</span>
                  <span style={{ fontSize: 10.5, textAlign: "center", lineHeight: 1.2, color: active ? C : textDim, fontWeight: active ? 700 : 400 }}>{s}</span>
                </button>
              );
            })}
          </div>
        </div>

        {step === 1 && (
          <StepPanel n="01" title="Ingesta de Datos" color={C}>
            <Purpose>Aquí defines la información que usará el modelo. Lo ideal es subir tus datos reales de operación (CSV o Excel); si aún no los tienes a la mano, más abajo puedes generar datos de ejemplo para explorar el modelo mientras tanto.</Purpose>
            <p style={{ color: textDim, fontSize: 13, marginTop: 0 }}>
              Variables de este módulo: {module.dataSchema.map((v) => v.label).join(" · ")}.
            </p>
            <div><label style={labelStyle}>Archivo de datos (.csv, .xls o .xlsx — con columnas numéricas)</label><input ref={fileInput} type="file" accept=".csv,.xls,.xlsx" onChange={handleFile} /></div>

            <button className="btn-anim" style={{ background: "none", border: "none", color: textDim, textDecoration: "underline", cursor: "pointer", fontSize: 12.5, padding: "12px 0 0", ...font }} onClick={() => setShowSynthetic((s) => !s)}>
              {showSynthetic ? "Ocultar generador de datos de ejemplo" : "¿No tienes datos a la mano todavía? Generar datos de ejemplo"}
            </button>

            {showSynthetic && (
              <div style={{ marginTop: 14, padding: 14, background: "#FAFBFC", border: `1px dashed ${borderStrong}`, borderRadius: 6 }}>
                <div style={{ display: "flex", gap: 14, marginBottom: 16 }}>
                  <div><label style={labelStyle}>Filas de ejemplo (n)</label><input style={inputStyle} type="number" value={genN} onChange={(e) => setGenN(+e.target.value)} /></div>
                  <div><label style={labelStyle}>Semilla (para poder repetir el mismo ejemplo)</label><input style={inputStyle} type="number" value={genSeed} onChange={(e) => setGenSeed(+e.target.value)} /></div>
                </div>
                <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                  {module.dataSchema.map((v) => {
                    const cfg = genConfig[v.key];
                    const upd = (patch) => setGenConfig({ ...genConfig, [v.key]: { ...cfg, ...patch } });
                    return (
                      <div key={v.key} className="var-row" style={{ display: "grid", gridTemplateColumns: "1.1fr 1.3fr 1fr 1fr", gap: 10, alignItems: "end", padding: 10, borderRadius: 8, border: `1px solid ${border}` }}>
                        <div>
                          <span style={{ ...mono, fontSize: 11, color: C, fontWeight: 700 }}>{v.key}</span>
                          <div style={{ fontSize: 13 }}>{v.label}</div>
                        </div>
                        <div><label style={labelStyle}>Comportamiento típico</label>
                          <select style={inputStyle} value={cfg.dist} onChange={(e) => upd({ dist: e.target.value })}>
                            <option value="normal">Normal — valores que rondan un promedio</option>
                            <option value="exponential">Exponencial — tiempo entre eventos</option>
                            <option value="poisson">Poisson — conteo de eventos por periodo</option>
                            <option value="uniform">Uniforme — cualquier valor dentro de un rango</option>
                          </select>
                        </div>
                        {cfg.dist === "normal" && (<>
                          <div><label style={labelStyle}>Promedio histórico</label><input style={inputStyle} type="number" value={cfg.mu} onChange={(e) => upd({ mu: +e.target.value })} /></div>
                          <div><label style={labelStyle}>Volatilidad (variación típica)</label><input style={inputStyle} type="number" value={cfg.sigma} onChange={(e) => upd({ sigma: +e.target.value })} /></div>
                        </>)}
                        {cfg.dist === "exponential" && (
                          <div style={{ gridColumn: "span 2" }}><label style={labelStyle}>Tiempo promedio entre eventos</label><input style={inputStyle} type="number" step="0.1" value={cfg.meanGap} onChange={(e) => upd({ meanGap: +e.target.value })} /></div>
                        )}
                        {cfg.dist === "poisson" && (
                          <div style={{ gridColumn: "span 2" }}><label style={labelStyle}>Frecuencia promedio de arribos (eventos por periodo)</label><input style={inputStyle} type="number" step="0.1" value={cfg.lambdaRate} onChange={(e) => upd({ lambdaRate: +e.target.value })} /></div>
                        )}
                        {cfg.dist === "uniform" && (<>
                          <div><label style={labelStyle}>Valor mínimo esperado</label><input style={inputStyle} type="number" value={cfg.min} onChange={(e) => upd({ min: +e.target.value })} /></div>
                          <div><label style={labelStyle}>Valor máximo esperado</label><input style={inputStyle} type="number" value={cfg.max} onChange={(e) => upd({ max: +e.target.value })} /></div>
                        </>)}
                      </div>
                    );
                  })}
                </div>
                <button className="btn-anim" style={{ ...btnPrimary, marginTop: 16 }} onClick={generateSynthetic}>Generar base de datos de ejemplo</button>
              </div>
            )}

            {rawTable && (
              <div style={{ marginTop: 20 }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
                  <div style={{ ...mono, fontSize: 13, color: C, fontWeight: 700 }}>{rawTable.length} filas cargadas {mode === "synthetic" ? "(datos de ejemplo)" : "(datos reales)"}</div>
                  <div>
                    <label style={{ ...labelStyle, display: "inline", marginRight: 8 }}>Variable a analizar</label>
                    <select style={{ ...inputStyle, width: "auto", display: "inline-block" }} value={selectedVar} onChange={(e) => setSelectedVar(e.target.value)}>
                      {columns.map((c) => <option key={c} value={c}>{c}{columnKinds[c] === "date" ? " (fecha)" : ""}</option>)}
                    </select>
                  </div>
                </div>
                <p style={{ fontSize: 12, color: textDim, marginTop: -4, marginBottom: 10 }}>
                  El modelo necesita: <b style={{ color: C }}>{module.dataSchema[0].label}</b>. Elegimos "{selectedVar}" de tu archivo como la mejor coincidencia — cámbiala arriba si no es correcta.
                </p>
                {(columnKinds[selectedVar] === "date" || isTimestampLikeColumn(selectedVar)) && (
                  <label style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 14, fontSize: 12.5, background: hexToRgba(C, 0.05), border: `1px solid ${border}`, borderRadius: 4, padding: "8px 10px" }}>
                    <input type="checkbox" checked={useDiffs} disabled={columnKinds[selectedVar] === "date"} onChange={(e) => setUseDiffs(e.target.checked)} />
                    <span>
                      "{selectedVar}" parece ser un momento/fecha de cada evento (no una duración). Calcular el <b>tiempo transcurrido entre eventos consecutivos</b>{columnKinds[selectedVar] === "date" ? " (obligatorio para columnas de fecha)" : ""} en vez de usar el valor crudo — esto es lo que suele necesitar el modelo.
                    </span>
                  </label>
                )}
                <div style={{ maxHeight: 200, overflow: "auto", border: `1px solid ${border}`, borderRadius: 6, marginBottom: 14 }}>
                  <table className="preview-table" style={{ width: "100%", borderCollapse: "collapse", ...mono, fontSize: 12 }}>
                    <thead><tr>{columns.map((c) => <th key={c} style={{ background: hexToRgba(C, 0.1), color: C, textAlign: "left", padding: "6px 10px", borderBottom: `1px solid ${border}` }}>{c}</th>)}</tr></thead>
                    <tbody>{rawTable.slice(0, 8).map((row, i) => (
                      <tr key={i}>{columns.map((c) => <td key={c} style={{ padding: "6px 10px", borderBottom: `1px solid ${border}` }}>{typeof row[c] === "number" ? row[c].toFixed(2) : row[c]}</td>)}</tr>
                    ))}</tbody>
                  </table>
                </div>

                {dataHealth && (
                  <div style={{
                    background: dataHealth.count > 0 ? hexToRgba(warn, 0.06) : hexToRgba(good, 0.06),
                    border: `1px solid ${border}`, borderLeft: `3px solid ${dataHealth.count > 0 ? warn : good}`,
                    borderRadius: 4, padding: "10px 14px", marginBottom: 18, fontSize: 13, lineHeight: 1.55,
                  }}>
                    <span style={{ ...mono, fontSize: 10, color: textDim, textTransform: "uppercase", letterSpacing: 0.6, display: "block", marginBottom: 3 }}>Diagnóstico de salud de los datos — {selectedVar}</span>
                    {dataHealth.count > 0 ? (
                      <>
                        Encontramos {dataHealth.count} valor(es) fuera de lo habitual ({pct(dataHealth.pct)} de la muestra). Esto es común en datos operativos reales y no significa un error de captura; si quieres, podemos suavizarlos para que no distorsionen el análisis.
                        <label style={{ display: "block", marginTop: 6, ...mono, fontSize: 12 }}>
                          <input type="checkbox" checked={smoothOutliers} onChange={(e) => setSmoothOutliers(e.target.checked)} style={{ marginRight: 6 }} />
                          Suavizar valores atípicos para el análisis y la simulación
                        </label>
                      </>
                    ) : "No se detectaron valores atípicos relevantes en esta variable: buena señal de consistencia en los datos."}
                  </div>
                )}

                {dbChartData ? (
                  <>
                    <h3 style={{ fontSize: 13, color: textDim, textTransform: "uppercase", letterSpacing: 0.6, marginBottom: 6 }}>
                      Exploración interactiva — {selectedVar}{useDiffs ? " (tiempo entre eventos consecutivos)" : ""} <span style={{ fontWeight: 400, textTransform: "none", color: textDim }}>(arrastra los extremos de la franja inferior para acercar un rango)</span>
                    </h3>
                    <ResponsiveContainer width="100%" height={240}>
                      <ComposedChart data={dbChartData} margin={{ top: 4, right: 8, left: 0, bottom: 0 }}>
                        <CartesianGrid stroke={border} strokeDasharray="3 3" />
                        <XAxis dataKey="fila" tick={{ fill: textDim, fontSize: 11 }} />
                        <YAxis tick={{ fill: textDim, fontSize: 11 }} />
                        <Tooltip contentStyle={{ background: panel, border: `1px solid ${border}` }} />
                        <Legend />
                        <Area type="monotone" dataKey="valor" name="Valor observado" stroke={C} fill={hexToRgba(C, 0.15)} dot={false} />
                        <Line type="monotone" dataKey="tendencia" name="Media móvil" stroke={textMain} strokeWidth={1.5} dot={false} strokeDasharray="4 2" />
                        <Brush dataKey="fila" height={22} stroke={C} travellerWidth={8} fill={hexToRgba(C, 0.06)} />
                      </ComposedChart>
                    </ResponsiveContainer>
                  </>
                ) : (
                  <p style={{ fontSize: 12.5, color: textDim }}>
                    La columna "{selectedVar}" no tiene suficientes valores numéricos para graficar (revisa que no esté vacía o que sus valores sean números). Prueba eligiendo otra columna en el selector de arriba.
                  </p>
                )}
              </div>
            )}
          </StepPanel>
        )}

        {step === 2 && (
          <StepPanel n="02" title="Distribuciones y Estadística Descriptiva" color={C}>
            <Purpose>Antes de simular, miramos cómo se comporta la variable en la práctica: su promedio, qué tanto varía y si hay valores atípicos. Esto ayuda a elegir un supuesto realista para representarla en el modelo — es una foto rápida, no un juicio sobre los datos.</Purpose>
            {(!rawData || !rawData.length) && (
              <p style={{ color: textDim }}>
                {rawTable ? `La columna "${selectedVar}" no tiene valores numéricos utilizables; elige otra variable en el Paso 1.` : "Primero ingresa datos en el Paso 1."}
              </p>
            )}
            {rawData && rawData.length > 0 && distFit && (
              <>
                <p style={{ color: textDim, fontSize: 13, marginTop: 0 }}>Analizando variable: <b style={{ color: C }}>{selectedVar}</b></p>
                <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 10, marginBottom: 16 }}>
                  <Stat label="Promedio histórico" value={mean(rawData).toFixed(2)} color={KPI_PALETTE[0]} />
                  <Stat label="Volatilidad (variación típica)" value={std(rawData).toFixed(2)} color={KPI_PALETTE[1]} />
                  <Stat label="Forma de la distribución" value={distFit.skew.toFixed(2)} color={KPI_PALETTE[2]} />
                  <Stat label="Dispersión relativa (CV)" value={((std(rawData) / mean(rawData)) * 100).toFixed(1) + "%"} color={KPI_PALETTE[3]} />
                </div>
                <ResponsiveContainer width="100%" height={260}>
                  <BarChart data={distFit.hist}>
                    <CartesianGrid stroke={border} strokeDasharray="3 3" />
                    <XAxis dataKey="bin" tick={{ fill: textDim, fontSize: 11 }} />
                    <YAxis tick={{ fill: textDim, fontSize: 11 }} />
                    <Tooltip contentStyle={{ background: panel, border: `1px solid ${border}` }} />
                    <Bar dataKey="count" fill={C} radius={[3, 3, 0, 0]} />
                  </BarChart>
                </ResponsiveContainer>
                <p style={{ color: textDim, fontSize: 12.5, marginTop: 10, lineHeight: 1.6 }}>
                  Si el comportamiento se pareciera a cada patrón conocido, así se vería en términos de negocio:
                  &nbsp;<b>Normal</b> → promedio histórico ≈ {distFit.normal.mu.toFixed(2)}, volatilidad ≈ {distFit.normal.sigma.toFixed(2)};
                  &nbsp;<b>Exponencial</b> → tiempo promedio entre eventos ≈ {(1 / distFit.exponential.lambda).toFixed(2)};
                  &nbsp;<b>Poisson</b> → frecuencia promedio de arribos ≈ {distFit.poisson.lambda.toFixed(2)} por periodo;
                  &nbsp;<b>Uniforme</b> → rango esperado entre {distFit.uniform.a.toFixed(1)} y {distFit.uniform.b.toFixed(1)}.
                  En el siguiente paso puedes comprobar cuál de estos patrones describe mejor tus datos.
                </p>
              </>
            )}
          </StepPanel>
        )}

        {step === 3 && (
          <StepPanel n="03" title="Prueba de Hipótesis — Bondad de Ajuste" color={C}>
            <Purpose>Esta prueba compara tu variable contra un patrón conocido (Normal, Exponencial, Poisson o Uniforme) para saber si puedes usarlo con confianza al generar más escenarios. No es un examen que el proceso pueda "reprobar": es una guía para elegir el supuesto más adecuado, y en la práctica cualquier resultado es información útil.</Purpose>
            {(!rawData || !rawData.length) && (
              <p style={{ color: textDim }}>
                {rawTable ? `La columna "${selectedVar}" no tiene valores numéricos utilizables; elige otra variable en el Paso 1.` : "Primero ingresa datos en el Paso 1."}
              </p>
            )}
            {rawData && rawData.length > 0 && (
              <>
                <div style={{ background: "#FAFBFC", border: `1px solid ${border}`, borderRadius: 6, padding: 14, marginBottom: 16, fontSize: 13, lineHeight: 1.65 }}>
                  <b style={{ display: "block", marginBottom: 4 }}>¿Cómo funciona esta prueba, en simple?</b>
                  1. Elegimos un patrón candidato (por ejemplo, Normal). &nbsp;
                  2. Comparamos cuántos datos caen en cada rango contra lo que ese patrón predeciría. &nbsp;
                  3. El "nivel de coincidencia" (p-valor) resume qué tan parecidos son: mientras más alto, mejor se ajusta el patrón a tus datos reales.
                </div>
                <div style={{ display: "flex", gap: 20, alignItems: "center", marginBottom: 16, flexWrap: "wrap" }}>
                  <div><label style={labelStyle}>¿Qué tan estrictos queremos ser al comparar?</label>
                    <select style={inputStyle} value={alpha} onChange={(e) => setAlpha(+e.target.value)}>
                      <option value={0.10}>Flexible (10%)</option>
                      <option value={0.05}>Estándar (5%)</option>
                      <option value={0.01}>Exigente (1%)</option>
                    </select>
                  </div>
                </div>

                {allDistResults && (
                  <>
                    <h3 style={{ fontSize: 13, color: textDim, textTransform: "uppercase", letterSpacing: 0.6, marginBottom: 10 }}>Comparación automática de las 4 distribuciones</h3>
                    <table style={{ width: "100%", borderCollapse: "collapse", ...mono, fontSize: 12, marginBottom: 14 }}>
                      <thead><tr style={{ color: textDim, borderBottom: `1px solid ${border}` }}>
                        <th style={{ textAlign: "left", padding: 6 }}>Distribución</th>
                        <th style={{ textAlign: "right", padding: 6 }}>p-valor</th>
                        <th style={{ textAlign: "left", padding: 6 }}>Resultado con α = {(alpha * 100).toFixed(0)}%</th>
                      </tr></thead>
                      <tbody>
                        {allDistResults.map((r) => (
                          <tr key={r.distType} style={{ borderBottom: `1px solid ${border}`, background: r.distType === bestDist.distType ? hexToRgba(good, 0.06) : "transparent" }}>
                            <td style={{ padding: 6 }}>{DIST_LABELS[r.distType]}{r.distType === bestDist.distType ? " ★" : ""}</td>
                            <td style={{ padding: 6, textAlign: "right" }}>{(r.p * 100).toFixed(1)}%</td>
                            <td style={{ padding: 6, color: r.reject ? bad : good }}>{r.reject ? "Se rechaza H0" : "No se rechaza H0"}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                    <div style={{ background: hexToRgba(good, 0.06), border: `1px solid ${border}`, borderLeft: `3px solid ${good}`, borderRadius: 4, padding: "10px 14px", marginBottom: 20, fontSize: 13.5, lineHeight: 1.6 }}>
                      <b>Recomendación del aplicativo:</b>{" "}
                      {bestDist.reject
                        ? <>Ninguna de las 4 distribuciones clásicas describe bien a "{selectedVar}" con este nivel de exigencia (todas fueron rechazadas). La menos mala es <b>{DIST_LABELS[bestDist.distType]}</b> ({(bestDist.p * 100).toFixed(1)}% de coincidencia), pero lo más seguro es simular directamente con los datos históricos tal cual, en vez de forzar un patrón teórico.</>
                        : <>La distribución <b>{DIST_LABELS[bestDist.distType]}</b> es el mejor supuesto para "{selectedVar}" ({(bestDist.p * 100).toFixed(1)}% de coincidencia, no se rechaza H0). Puedes usarla con confianza para generar escenarios adicionales.</>}
                    </div>
                  </>
                )}

                <div style={{ display: "flex", gap: 10, marginBottom: 16, flexWrap: "wrap" }}>
                  <button className="btn-anim" style={btnGhost} onClick={() => runGOF("normal")}>Ver detalle — Normal</button>
                  <button className="btn-anim" style={btnGhost} onClick={() => runGOF("exponential")}>Ver detalle — Exponencial</button>
                  <button className="btn-anim" style={btnGhost} onClick={() => runGOF("poisson")}>Ver detalle — Poisson</button>
                  <button className="btn-anim" style={btnGhost} onClick={() => runGOF("uniform")}>Ver detalle — Uniforme</button>
                </div>
                {gof && (
                  <div style={{ background: "#FAFBFC", padding: 16, borderRadius: 8, border: `1px solid ${border}`, borderLeft: `3px solid ${gof.reject ? warn : good}` }}>
                    <div style={{ ...mono, fontSize: 11.5, color: textDim, textTransform: "uppercase", letterSpacing: 0.5, marginBottom: 10 }}>
                      Distribución comparada: {DIST_LABELS[gof.distType]} &nbsp;·&nbsp; Nivel de coincidencia (p-valor) ≈ {(gof.p * 100).toFixed(1)}% &nbsp;·&nbsp; α = {(alpha * 100).toFixed(0)}%
                    </div>
                    <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, marginBottom: 12 }}>
                      <div style={{ background: panel, border: `1px solid ${border}`, borderRadius: 4, padding: 10, fontSize: 12.5, lineHeight: 1.5 }}>
                        <b style={{ display: "block", marginBottom: 3 }}>H0 (hipótesis nula)</b>
                        "{selectedVar}" sí se comporta como una distribución {DIST_LABELS[gof.distType]}; las diferencias frente a los datos observados se deben solo al azar del muestreo.
                      </div>
                      <div style={{ background: panel, border: `1px solid ${border}`, borderRadius: 4, padding: 10, fontSize: 12.5, lineHeight: 1.5 }}>
                        <b style={{ display: "block", marginBottom: 3 }}>H1 (hipótesis alternativa)</b>
                        "{selectedVar}" NO se comporta como una distribución {DIST_LABELS[gof.distType]}; la diferencia observada es demasiado grande para explicarla solo por azar.
                      </div>
                    </div>
                    <div style={{ fontSize: 13.5, lineHeight: 1.6 }}>
                      {gof.reject
                        ? <>Como el p-valor ({(gof.p * 100).toFixed(1)}%) es menor que α ({(alpha * 100).toFixed(0)}%), <b>se rechaza H0</b>. En términos prácticos: el patrón "{DIST_LABELS[gof.distType]}" no describe bien el comportamiento observado de "{selectedVar}". Esto es habitual en datos operativos reales y no cuestiona el trabajo ya hecho: conviene probar otro patrón de la lista, usar la recomendación automática de arriba, o avanzar usando los datos reales tal cual en la simulación.</>
                        : <>Como el p-valor ({(gof.p * 100).toFixed(1)}%) es mayor o igual que α ({(alpha * 100).toFixed(0)}%), <b>no se rechaza H0</b>. En términos prácticos: no hay evidencia suficiente para descartar que "{selectedVar}" siga un patrón "{DIST_LABELS[gof.distType]}", así que puedes usarlo con confianza al generar escenarios adicionales en el resto del análisis.</>}
                    </div>
                  </div>
                )}
              </>
            )}
          </StepPanel>
        )}

        {step === 4 && (
          <StepPanel n="04" title="Configuración del Modelo" color={C}>
            <Purpose>Aquí ajustas los supuestos operativos y de costos que usará la simulación — por ejemplo, cuánto cuesta pedir, cuánto tarda una entrega, o cuántas veces quieres repetir el experimento para tener resultados confiables.</Purpose>
            {module.templates && module.templates.length > 0 && (
              <div style={{ background: hexToRgba(C, 0.06), border: `1px solid ${border}`, borderRadius: 6, padding: 12, marginBottom: 18, display: "flex", gap: 12, alignItems: "center", flexWrap: "wrap" }}>
                <label style={{ ...labelStyle, marginBottom: 0 }}>Plantilla predefinida</label>
                <select style={{ ...inputStyle, width: "auto", flex: "1 1 260px" }} defaultValue="" onChange={(e) => {
                  const t = module.templates.find((t) => t.name === e.target.value);
                  if (t) setModelParams({ ...modelParams, ...t.patch });
                }}>
                  <option value="" disabled>Elige un escenario típico para autocompletar…</option>
                  {module.templates.map((t) => <option key={t.name} value={t.name}>{t.name}</option>)}
                </select>
                <span style={{ fontSize: 12, color: textDim }}>Autocompleta costos y tiempos comunes del sector; luego puedes ajustarlos a mano.</span>
              </div>
            )}
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 14 }}>
              {module.params.map((p) => (
                <div key={p.key}><label style={labelStyle}>{p.label}</label>
                  <input style={inputStyle} type="number" value={modelParams[p.key]} onChange={(e) => setModelParams({ ...modelParams, [p.key]: +e.target.value })} /></div>
              ))}
              <div><label style={labelStyle}>Repeticiones del experimento (réplicas)</label>
                <input style={inputStyle} type="number" value={modelParams.replicas} onChange={(e) => setModelParams({ ...modelParams, replicas: +e.target.value })} /></div>
              <div><label style={labelStyle}>Semilla (para poder repetir el mismo resultado)</label>
                <input style={inputStyle} type="number" value={modelParams.seed} onChange={(e) => setModelParams({ ...modelParams, seed: +e.target.value })} /></div>
            </div>
          </StepPanel>
        )}

        {step === 5 && (
          <StepPanel n="05" title="Ejecución y Análisis" color={C}>
            <Purpose>Con un clic, el modelo repite el experimento cientos de veces (simulación Monte Carlo) para mostrarte no un único resultado, sino el rango de resultados posibles y cómo cambia el desempeño si ajustas el parámetro clave.</Purpose>
            <div style={{ display: "flex", gap: 10, marginBottom: 16 }}>
              <button className="btn-anim" style={btnPrimary} onClick={runSimulation}>▶ Ejecutar simulación Monte Carlo</button>
              <button className="btn-anim" style={btnGhost} onClick={addScenario} disabled={!simResult}>+ Guardar como escenario</button>
            </div>

            {dataStats && (() => {
              const baseP = module.params.find((p) => p.key === module.sensitivityKey);
              const base = baseP?.default ?? modelParams[module.sensitivityKey] ?? 1;
              const isCount = Number.isInteger(base);
              const loRaw = base * 0.5, hiRaw = base * 1.5;
              const lo = isCount ? Math.max(1, Math.round(loRaw)) : +loRaw.toFixed(2);
              const hi = isCount ? Math.max(lo + 1, Math.round(hiRaw)) : +hiRaw.toFixed(2);
              const step = isCount ? 1 : Math.max(0.01, (hi - lo) / 100);
              const current = whatIfValue ?? modelParams[module.sensitivityKey];
              return (
                <div style={{ background: hexToRgba(C, 0.05), border: `1px solid ${border}`, borderRadius: 6, padding: 14, marginBottom: 20 }}>
                  <div style={{ ...mono, fontSize: 11, color: textDim, textTransform: "uppercase", letterSpacing: 0.6, marginBottom: 8 }}>
                    Explorar en tiempo real — "¿Y si...?" ({baseP?.label || module.sensitivityKey})
                  </div>
                  <input type="range" min={lo} max={hi} step={step} value={current}
                    onChange={(e) => runWhatIf(+e.target.value)} style={{ width: "100%", accentColor: C }} />
                  <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, color: textDim, marginTop: 4 }}>
                    <span>{lo}</span><span style={{ ...mono, fontWeight: 700, color: C }}>{current}</span><span>{hi}</span>
                  </div>
                  {whatIfLive != null && (
                    <div style={{ marginTop: 10, fontSize: 13.5 }}>
                      Con este valor, <b>{module.kpiLabels[module.primaryKpi]}</b> sería aproximadamente&nbsp;
                      <span style={{ ...mono, color: C, fontWeight: 700 }}>{whatIfLive.toFixed(3)}</span> — pruébalo antes de confirmar el escenario final.
                    </div>
                  )}
                </div>
              );
            })()}

            {simResult && (
              <>
                <h3 style={{ fontSize: 14, color: textDim, textTransform: "uppercase" }}>Trayectoria simulada ({simResult.seriesLabel})</h3>
                <ResponsiveContainer width="100%" height={220}>
                  <ComposedChart data={simResult.sampleSeries}>
                    <CartesianGrid stroke={border} strokeDasharray="3 3" />
                    <XAxis dataKey="t" tick={{ fill: textDim, fontSize: 11 }} />
                    <YAxis tick={{ fill: textDim, fontSize: 11 }} />
                    <Tooltip contentStyle={{ background: panel, border: `1px solid ${border}` }} />
                    {simResult.refLine != null && <ReferenceLine y={simResult.refLine} stroke={KPI_PALETTE[5]} strokeDasharray="4 4" />}
                    <Area type="monotone" dataKey="value" stroke={C} fill={hexToRgba(C, 0.15)} />
                  </ComposedChart>
                </ResponsiveContainer>
                <h3 style={{ fontSize: 14, color: textDim, textTransform: "uppercase", marginTop: 20 }}>
                  Sensibilidad de "{module.kpiLabels[module.primaryKpi]}" vs. {module.params.find((p) => p.key === module.sensitivityKey)?.label}
                </h3>
                <ResponsiveContainer width="100%" height={220}>
                  <LineChart data={sensitivity}>
                    <CartesianGrid stroke={border} strokeDasharray="3 3" />
                    <XAxis dataKey="variacion" tick={{ fill: textDim, fontSize: 11 }} />
                    <YAxis tick={{ fill: textDim, fontSize: 11 }} />
                    <Tooltip contentStyle={{ background: panel, border: `1px solid ${border}` }} />
                    <Legend />
                    <Line type="monotone" dataKey="kpi" name={module.kpiLabels[module.primaryKpi]} stroke={KPI_PALETTE[4]} strokeWidth={2.5} dot={{ r: 3 }} />
                  </LineChart>
                </ResponsiveContainer>

                <label style={{ display: "flex", alignItems: "center", gap: 8, marginTop: 22, fontSize: 13, cursor: "pointer" }}>
                  <input type="checkbox" checked={seasonalOn} onChange={(e) => setSeasonalOn(e.target.checked)} />
                  Proyectar tendencia futura con estacionalidad (ilustrativo)
                </label>
                {seasonalProjectionData && (
                  <>
                    <p style={{ color: textDim, fontSize: 12.5, marginTop: 6 }}>Proyección de {module.kpiLabels[module.primaryKpi] || "la variable"} para los próximos 12 periodos, aplicando un patrón estacional típico (con repunte hacia fin de año).</p>
                    <ResponsiveContainer width="100%" height={200}>
                      <ComposedChart data={seasonalProjectionData}>
                        <CartesianGrid stroke={border} strokeDasharray="3 3" />
                        <XAxis dataKey="periodo" tick={{ fill: textDim, fontSize: 10 }} />
                        <YAxis tick={{ fill: textDim, fontSize: 11 }} />
                        <Tooltip contentStyle={{ background: panel, border: `1px solid ${border}` }} />
                        <Area type="monotone" dataKey="valor" name="Proyección estacional" stroke={KPI_PALETTE[6]} fill={hexToRgba(KPI_PALETTE[6], 0.15)} />
                      </ComposedChart>
                    </ResponsiveContainer>
                  </>
                )}
              </>
            )}
          </StepPanel>
        )}

        {step === 6 && (
          <StepPanel n="06" title="Resultados y KPIs" color={C}>
            <Purpose>Aquí traducimos los números de la simulación a conclusiones para la toma de decisiones: qué tan bien le está yendo a la operación actual y qué ajustes, si los hay, podrían mejorarla — reconociendo siempre el trabajo y los criterios ya aplicados en la gestión diaria.</Purpose>
            {!simResult && <p style={{ color: textDim }}>Ejecuta la simulación en el Paso 5 primero.</p>}
            {simResult && (
              <>
                <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 12, marginBottom: 20 }}>
                  {Object.entries(simResult.kpis).map(([k, v], i) => (
                    <Stat key={k} label={module.kpiLabels[k] || k} color={KPI_PALETTE[i % KPI_PALETTE.length]}
                      value={typeof v === "number" ? (Math.abs(v) < 5 && v !== Math.round(v) ? v.toFixed(3) : v.toFixed(2)) : v} big />
                  ))}
                </div>

                <h3 style={{ fontSize: 13, color: textDim, textTransform: "uppercase", letterSpacing: 0.6, marginBottom: 10 }}>Lectura de resultados</h3>
                <div style={{ display: "flex", flexDirection: "column", gap: 8, marginBottom: 22 }}>
                  {interpretKpis(module.id, simResult.kpis).map((ins, i) => {
                    const c = ins.level === "good" ? good : ins.level === "bad" ? bad : ins.level === "warn" ? warn : textDim;
                    const icon = ins.level === "good" ? "✓" : ins.level === "bad" ? "✕" : ins.level === "warn" ? "!" : "·";
                    return (
                      <div key={i} style={{ display: "flex", gap: 10, alignItems: "flex-start", padding: "8px 12px", background: "#FAFBFC", border: `1px solid ${border}`, borderLeft: `3px solid ${c}`, borderRadius: 4 }}>
                        <span style={{ ...mono, color: c, fontWeight: 800, fontSize: 13, lineHeight: "20px" }}>{icon}</span>
                        <span style={{ fontSize: 13.5, color: textMain, lineHeight: 1.5 }}>{ins.text}</span>
                      </div>
                    );
                  })}
                </div>

                <h3 style={{ fontSize: 13, color: textDim, textTransform: "uppercase", letterSpacing: 0.6, marginBottom: 10 }}>Calculadora de Costo de Oportunidad</h3>
                <div style={{ background: "#FAFBFC", border: `1px solid ${border}`, borderRadius: 6, padding: 14, marginBottom: 22 }}>
                  {!statusQuo ? (
                    <>
                      <p style={{ fontSize: 13, color: textDim, marginTop: 0 }}>Fija el resultado actual como "Status Quo" (línea base). Luego ajusta parámetros en el Paso 4, vuelve a ejecutar la simulación, y aquí verás cuánto se gana — o se deja de ganar — frente a mantener las cosas como están hoy.</p>
                      <button className="btn-anim" style={btnGhost} onClick={() => setStatusQuo({ kpis: { ...simResult.kpis } })}>📌 Fijar resultado actual como Status Quo</button>
                    </>
                  ) : (() => {
                    const label = module.kpiLabels[module.primaryKpi];
                    const sq = statusQuo.kpis[module.primaryKpi], opt = simResult.kpis[module.primaryKpi];
                    const lowerBetter = LOWER_IS_BETTER.has(module.primaryKpi);
                    const diff = lowerBetter ? sq - opt : opt - sq;
                    const chartData = [{ nombre: "Status Quo", valor: sq }, { nombre: "Escenario actual", valor: opt }];
                    return (
                      <>
                        <ResponsiveContainer width="100%" height={180}>
                          <BarChart data={chartData}>
                            <CartesianGrid stroke={border} strokeDasharray="3 3" />
                            <XAxis dataKey="nombre" tick={{ fill: textDim, fontSize: 12 }} />
                            <YAxis tick={{ fill: textDim, fontSize: 11 }} />
                            <Tooltip contentStyle={{ background: panel, border: `1px solid ${border}` }} />
                            <Bar dataKey="valor" name={label} radius={[4, 4, 0, 0]}>
                              <Cell fill={textDim} /><Cell fill={diff >= 0 ? good : warn} />
                            </Bar>
                          </BarChart>
                        </ResponsiveContainer>
                        <p style={{ fontSize: 13.5, lineHeight: 1.6, marginBottom: 10 }}>
                          {Math.abs(diff) < 1e-9
                            ? `No hay una diferencia relevante entre el Status Quo y el escenario actual en "${label}": ambos enfoques rinden de forma muy similar.`
                            : diff > 0
                            ? `Frente al Status Quo, el escenario actual mejora "${label}" en aproximadamente ${fmtKpi(label, Math.abs(diff))}. Ese es, en términos prácticos, el costo de oportunidad de no aplicar este ajuste.`
                            : `Frente al Status Quo, el escenario actual muestra un resultado algo menos favorable en "${label}" (diferencia de ${fmtKpi(label, Math.abs(diff))}). No invalida el ajuste — puede haber otras ventajas — pero conviene tenerlo presente antes de decidir.`}
                        </p>
                        <button className="btn-anim" style={{ ...btnGhost, fontSize: 12 }} onClick={() => setStatusQuo(null)}>Quitar línea base y volver a fijar</button>
                      </>
                    );
                  })()}
                </div>

                {scenarios.length > 0 && (
                  <>
                    <h3 style={{ fontSize: 14, color: textDim, textTransform: "uppercase" }}>Comparación de escenarios</h3>
                    <ResponsiveContainer width="100%" height={200}>
                      <BarChart data={scenarios.map((s) => ({ nombre: s.nombre, valor: s.kpis[module.primaryKpi] }))}>
                        <CartesianGrid stroke={border} strokeDasharray="3 3" />
                        <XAxis dataKey="nombre" tick={{ fill: textDim, fontSize: 11 }} />
                        <YAxis tick={{ fill: textDim, fontSize: 11 }} />
                        <Tooltip contentStyle={{ background: panel, border: `1px solid ${border}` }} />
                        <Bar dataKey="valor" name={module.kpiLabels[module.primaryKpi]} fill={C} radius={[4, 4, 0, 0]} />
                      </BarChart>
                    </ResponsiveContainer>
                    <table style={{ width: "100%", borderCollapse: "collapse", ...mono, fontSize: 12, margin: "12px 0 16px" }}>
                      <thead><tr style={{ color: textDim, borderBottom: `1px solid ${border}` }}>
                        <th style={{ textAlign: "left", padding: 6 }}>Escenario</th>
                        {Object.keys(simResult.kpis).map((k) => <th key={k} style={{ textAlign: "right", padding: 6 }}>{module.kpiLabels[k] || k}</th>)}
                      </tr></thead>
                      <tbody>
                        {scenarios.map((s, i) => (
                          <tr key={i} style={{ borderBottom: `1px solid ${border}` }}>
                            <td style={{ padding: 6 }}>{s.nombre}</td>
                            {Object.keys(simResult.kpis).map((k) => <td key={k} style={{ padding: 6, textAlign: "right", color: C, fontWeight: 700 }}>{s.kpis[k]?.toFixed?.(2) ?? s.kpis[k]}</td>)}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </>
                )}
                <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
                  <button className="btn-anim" style={btnPrimary} onClick={downloadReportHtml}>⬇ Descargar informe (.html)</button>
                  <button className="btn-anim" style={btnPrimary} onClick={downloadReportPdf}>⬇ Descargar informe (PDF)</button>
                </div>
                <p style={{ fontSize: 11.5, color: textDim, marginTop: 6 }}>El informe HTML se abre directamente en cualquier navegador e incluye todas las gráficas. Para el PDF se abre una vista previa en una pestaña nueva y se dispara el diálogo de impresión — elige "Guardar como PDF" como destino.</p>
                {reportDownloaded && (
                  <div style={{ marginTop: 16, background: hexToRgba(good, 0.06), border: `1px solid ${border}`, borderLeft: `3px solid ${good}`, borderRadius: 6, padding: 14, display: "flex", alignItems: "center", justifyContent: "space-between", gap: 12, flexWrap: "wrap" }}>
                    <span style={{ fontSize: 13.5 }}>✓ Informe generado. Puedes seguir ajustando el modelo, o volver al panel de módulos.</span>
                    <button className="btn-anim" style={btnGhost} onClick={onBack}>← Volver a los módulos</button>
                  </div>
                )}
              </>
            )}
          </StepPanel>
        )}

        <div style={{ display: "flex", justifyContent: "space-between", marginTop: 20 }}>
          <button className="btn-anim" style={btnGhost} onClick={() => setStep(Math.max(1, step - 1))} disabled={step === 1}>← Anterior</button>
          <button className="btn-anim" style={btnPrimary} onClick={() => setStep(Math.min(6, step + 1))} disabled={step === 6}>Siguiente →</button>
        </div>
      </div>
    </div>
  );
}

function Stat({ label, value, big, color }) {
  return (
    <div className="stat-card" style={{ background: "#FAFBFC", border: `1px solid ${border}`, borderLeft: `4px solid ${color || "#6C5CE7"}`, borderRadius: 8, padding: 14 }}>
      <div style={{ ...font, color: textDim, fontSize: 11, textTransform: "uppercase", letterSpacing: 0.6 }}>{label}</div>
      <div style={{ ...mono, color: color || textMain, fontSize: big ? 20 : 15, fontWeight: 700, marginTop: 4 }}>{value}</div>
    </div>
  );
}

/* =========================================================================
   VIÑETA ANIMADA — un icono de escena, característico del negocio de cada
   módulo, en movimiento continuo. Un clic dispara un destello (interacción).
   ========================================================================= */
function ModuleHero({ id, color }) {
  const [boosted, setBoosted] = useState(false);
  function trigger() { setBoosted(true); setTimeout(() => setBoosted(false), 520); }
  const wrapStyle = { "--h-c": color, "--h-soft": hexToRgba(color, 0.06), "--h-line": hexToRgba(color, 0.25) };

  const scenes = {
    inventarios: (
      <svg viewBox="0 0 260 92" width="100%" height="100%">
        <line x1="10" y1="70" x2="250" y2="70" stroke={color} strokeOpacity="0.3" strokeWidth="2" />
        <rect x="150" y="46" width="22" height="22" rx="2" fill={color} opacity="0.85" />
        <rect x="176" y="46" width="22" height="22" rx="2" fill={color} opacity="0.55" />
        <rect x="10" y="46" width="22" height="22" rx="2" fill={color} style={{ animation: "heroSlideEnter 3.2s linear infinite" }} />
        <rect x="10" y="46" width="22" height="22" rx="2" fill={color} opacity="0.7" style={{ animation: "heroSlideEnter 3.2s linear infinite", animationDelay: "1.6s" }} />
        <text x="200" y="24" fontSize="9" fill={textDim} fontFamily="monospace">stock (s,Q)</text>
      </svg>
    ),
    logistica: (
      <svg viewBox="0 0 260 92" width="100%" height="100%">
        <line x1="10" y1="66" x2="250" y2="66" stroke={border} strokeDasharray="6 6" strokeWidth="2" style={{ animation: "heroDashMove 1.4s linear infinite" }} />
        <g style={{ animation: "heroSlideLoop 3.6s linear infinite" }}>
          <rect x="6" y="44" width="30" height="16" rx="2" fill={color} />
          <rect x="36" y="49" width="14" height="11" rx="1" fill={color} opacity="0.7" />
          <circle cx="14" cy="62" r="4" fill={textMain} />
          <circle cx="42" cy="62" r="4" fill={textMain} />
        </g>
        <circle cx="238" cy="52" r="6" fill="none" stroke={color} strokeWidth="2" style={{ animation: "heroPulseRing 1.8s ease-out infinite" }} />
        <text x="150" y="20" fontSize="9" fill={textDim} fontFamily="monospace">OTIF</text>
      </svg>
    ),
    produccion: (
      <svg viewBox="0 0 260 92" width="100%" height="100%">
        <line x1="10" y1="66" x2="180" y2="66" stroke={color} strokeOpacity="0.35" strokeWidth="3" strokeDasharray="9 7" style={{ animation: "heroDashMove 1s linear infinite" }} />
        <rect width="14" height="14" fill={color} style={{ animation: "heroSlideEnter 2.4s linear infinite" }} x="10" y="55" />
        <rect width="14" height="14" fill={color} opacity="0.6" style={{ animation: "heroSlideEnter 2.4s linear infinite", animationDelay: "1.2s" }} x="10" y="55" />
        <g transform="translate(212,34)" style={{ animation: "heroSpin 2.6s linear infinite", transformOrigin: "212px 34px" }}>
          <circle r="15" fill="none" stroke={color} strokeWidth="4" />
          <circle r="4" fill={color} />
        </g>
        <text x="150" y="20" fontSize="9" fill={textDim} fontFamily="monospace">throughput</text>
      </svg>
    ),
    colas: (
      <svg viewBox="0 0 260 92" width="100%" height="100%">
        <rect x="205" y="30" width="14" height="40" fill={color} opacity="0.85" />
        <circle cx="30" cy="50" r="8" fill={color} style={{ animation: "heroServe 3s ease-in-out infinite" }} />
        <circle cx="62" cy="50" r="8" fill={color} opacity="0.75" style={{ animation: "heroServe 3s ease-in-out infinite", animationDelay: "1s" }} />
        <circle cx="94" cy="50" r="8" fill={color} opacity="0.55" style={{ animation: "heroServe 3s ease-in-out infinite", animationDelay: "2s" }} />
        <text x="150" y="20" fontSize="9" fill={textDim} fontFamily="monospace">M/M/c</text>
      </svg>
    ),
    mantenimiento: (
      <svg viewBox="0 0 260 92" width="100%" height="100%">
        <g transform="translate(60,48)" style={{ animation: "heroSpin 5s linear infinite", transformOrigin: "60px 48px" }}>
          <circle r="20" fill="none" stroke={color} strokeWidth="5" />
          <circle r="5" fill={color} />
        </g>
        <circle cx="190" cy="46" r="9" fill="none" stroke={color} strokeWidth="3" style={{ animation: "heroPulseRing 1.6s ease-out infinite" }} />
        <circle cx="190" cy="46" r="4" fill={color} />
        <text x="140" y="20" fontSize="9" fill={textDim} fontFamily="monospace">disponibilidad</text>
      </svg>
    ),
    pronostico: (
      <svg viewBox="0 0 260 92" width="100%" height="100%">
        <path d="M10,68 L55,40 L95,54 L135,24 L170,44" fill="none" stroke={color} strokeWidth="2.5"
          strokeDasharray="300" style={{ animation: "heroDraw 4s ease-in-out infinite" }} />
        <path d="M170,44 L210,28 L250,36" fill="none" stroke={color} strokeWidth="2" strokeDasharray="5 4" opacity="0.55" />
        <text x="150" y="16" fontSize="9" fill={textDim} fontFamily="monospace">pronóstico</text>
      </svg>
    ),
    optimizacion: (
      <svg viewBox="0 0 260 92" width="100%" height="100%">
        <line x1="10" y1="24" x2="250" y2="24" stroke={border} strokeDasharray="4 4" />
        {[0, 1, 2, 3].map((i) => (
          <rect key={i} x={40 + i * 45} y="40" width="18" height="30" fill={color} opacity={1 - i * 0.15}
            style={{ transformOrigin: `${40 + i * 45 + 9}px 70px`, animation: `heroBarGrow 2.4s ease-in-out infinite`, animationDelay: `${i * 0.3}s` }} />
        ))}
        <text x="150" y="18" fontSize="9" fill={textDim} fontFamily="monospace">capacidad</text>
      </svg>
    ),
    costos: (
      <svg viewBox="0 0 260 92" width="100%" height="100%">
        <line x1="90" y1="76" x2="180" y2="76" stroke={color} strokeOpacity="0.3" strokeWidth="2" />
        <circle cx="135" cy="66" r="10" fill={color} style={{ animation: "heroCoinDrop 2.4s ease-in infinite" }} />
        <circle cx="135" cy="52" r="10" fill={color} opacity="0.8" style={{ animation: "heroCoinDrop 2.4s ease-in infinite", animationDelay: "0.8s" }} />
        <circle cx="135" cy="38" r="10" fill={color} opacity="0.6" style={{ animation: "heroCoinDrop 2.4s ease-in infinite", animationDelay: "1.6s" }} />
        <text x="150" y="20" fontSize="9" fill={textDim} fontFamily="monospace">VAN</text>
      </svg>
    ),
    riesgo: (
      <svg viewBox="0 0 260 92" width="100%" height="100%">
        <path d="M20,72 Q70,16 130,72 Q190,16 240,72" fill="none" stroke={border} strokeWidth="1.5" opacity="0.6" />
        <circle cx="60" cy="58" r="4" fill={color} style={{ animation: "heroBounce 1.6s ease-in-out infinite" }} />
        <circle cx="90" cy="42" r="4" fill={color} opacity="0.75" style={{ animation: "heroBounce 1.6s ease-in-out infinite", animationDelay: "0.3s" }} />
        <circle cx="120" cy="62" r="4" fill={color} opacity="0.55" style={{ animation: "heroBounce 1.6s ease-in-out infinite", animationDelay: "0.6s" }} />
        <g transform="translate(205,44)" style={{ animation: "heroDiceRoll 3.2s ease-in-out infinite", transformOrigin: "205px 44px" }}>
          <rect x="-14" y="-14" width="28" height="28" rx="6" fill={color} />
          <circle cx="-6" cy="-6" r="2.2" fill="#fff" /><circle cx="6" cy="6" r="2.2" fill="#fff" /><circle cx="0" cy="0" r="2.2" fill="#fff" />
        </g>
        <text x="20" y="16" fontSize="9" fill={textDim} fontFamily="monospace">Monte Carlo</text>
      </svg>
    ),
  };

  return (
    <div className={`module-hero ${boosted ? "boosted" : ""}`} style={wrapStyle} onClick={trigger} title="Haz clic para ver un ciclo">
      {scenes[id] || null}
      <span className="hint" style={{ ...mono, color }}>toca para ver un ciclo</span>
    </div>
  );
}
