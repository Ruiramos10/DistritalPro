import React, { useState, useMemo, useCallback, useEffect, useRef } from "react";
import * as XLSX from "xlsx";
import {
  Shield,
  Users,
  ClipboardList,
  LayoutGrid,
  Shuffle,
  CheckCircle2,
  ChevronRight,
  RotateCcw,
  Filter,
  Swords,
  Rows3,
  ListOrdered,
  CalendarDays,
  ArrowLeftRight,
  Plus,
  X,
  MapPin,
  Trash2,
  UserPlus,
  FileDown,
  HelpCircle,
  Activity,
} from "lucide-react";

// ---------------------------------------------------------------------------
// Design tokens — modo noturno
// ---------------------------------------------------------------------------
// Símbolo "DistritalPro" — quatro blocos: campo de futebol e quadro de inscrições (SVG embebido,
// sem depender de nenhum alojamento externo).
const LOGO_SRC = "data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjggOCAxMTIgMTEyIj48ZGVmcz48bGluZWFyR3JhZGllbnQgaWQ9ImciIHgxPSIwIiB5MT0iMCIgeDI9IjEiIHkyPSIxIj48c3RvcCBvZmZzZXQ9IjAiIHN0b3AtY29sb3I9IiNBMTI2MzYiLz48c3RvcCBvZmZzZXQ9IjEiIHN0b3AtY29sb3I9IiM1QjEyMUMiLz48L2xpbmVhckdyYWRpZW50PjwvZGVmcz48ZyB0cmFuc2Zvcm09InRyYW5zbGF0ZSgzNiAzNikgc2NhbGUoMS4zKSB0cmFuc2xhdGUoLTM0IC0zNCkiPjxyZWN0IHg9IjE3IiB5PSIxNiIgd2lkdGg9IjM0IiBoZWlnaHQ9IjM2IiByeD0iMyIgZmlsbD0iI0ZGRkZGRiIvPjxnIGZpbGw9Im5vbmUiIHN0cm9rZT0iIzBEMEQwRCIgc3Ryb2tlLXdpZHRoPSIyLjIiIHN0cm9rZS1saW5lY2FwPSJyb3VuZCIgc3Ryb2tlLWxpbmVqb2luPSJyb3VuZCI+PHJlY3QgeD0iMTciIHk9IjE2IiB3aWR0aD0iMzQiIGhlaWdodD0iMzYiIHJ4PSIyIi8+PGxpbmUgeDE9IjE3IiB5MT0iMzQiIHgyPSI1MSIgeTI9IjM0Ii8+PGNpcmNsZSBjeD0iMzQiIGN5PSIzNCIgcj0iNiIvPjxyZWN0IHg9IjI2IiB5PSIxNiIgd2lkdGg9IjE2IiBoZWlnaHQ9IjgiLz48cmVjdCB4PSIyNiIgeT0iNDQiIHdpZHRoPSIxNiIgaGVpZ2h0PSI4Ii8+PC9nPjwvZz48cmVjdCB4PSI2NiIgeT0iMTAiIHdpZHRoPSI1MiIgaGVpZ2h0PSI1MiIgcng9IjE1IiBmaWxsPSJ1cmwoI2cpIi8+PHJlY3QgeD0iMTAiIHk9IjY2IiB3aWR0aD0iNTIiIGhlaWdodD0iNTIiIHJ4PSIxNSIgZmlsbD0idXJsKCNnKSIvPjxnIHRyYW5zZm9ybT0idHJhbnNsYXRlKDkyIDkyKSBzY2FsZSgxLjMpIHRyYW5zbGF0ZSgtOTQgLTk0KSI+PHJlY3QgeD0iNzciIHk9Ijc3IiB3aWR0aD0iMzQiIGhlaWdodD0iMzQiIHJ4PSI0IiBmaWxsPSIjRkZGRkZGIi8+PGcgZmlsbD0ibm9uZSIgc3Ryb2tlPSIjMEQwRDBEIiBzdHJva2Utd2lkdGg9IjIuMiIgc3Ryb2tlLWxpbmVjYXA9InJvdW5kIiBzdHJva2UtbGluZWpvaW49InJvdW5kIj48cmVjdCB4PSI3NyIgeT0iNzciIHdpZHRoPSIzNCIgaGVpZ2h0PSIzNCIgcng9IjMiLz48bGluZSB4MT0iNzciIHkxPSI4OCIgeDI9IjExMSIgeTI9Ijg4Ii8+PGxpbmUgeDE9Ijc3IiB5MT0iOTkuNSIgeDI9IjExMSIgeTI9Ijk5LjUiLz48bGluZSB4MT0iOTAiIHkxPSI4OCIgeDI9IjkwIiB5Mj0iMTExIi8+PC9nPjxwYXRoIGQ9Ik04MC41IDgyLjUgbDIuNiAyLjYgbDQuNCAtNC44IiBmaWxsPSJub25lIiBzdHJva2U9IiMwRDBEMEQiIHN0cm9rZS13aWR0aD0iMi40IiBzdHJva2UtbGluZWNhcD0icm91bmQiIHN0cm9rZS1saW5lam9pbj0icm91bmQiLz48cGF0aCBkPSJNODAuNSA5NCBsMi42IDIuNiBsNC40IC00LjgiIGZpbGw9Im5vbmUiIHN0cm9rZT0iIzBEMEQwRCIgc3Ryb2tlLXdpZHRoPSIyLjQiIHN0cm9rZS1saW5lY2FwPSJyb3VuZCIgc3Ryb2tlLWxpbmVqb2luPSJyb3VuZCIvPjxnIHN0cm9rZT0iIzBEMEQwRCIgc3Ryb2tlLXdpZHRoPSIyLjQiIHN0cm9rZS1saW5lY2FwPSJyb3VuZCI+PGxpbmUgeDE9Ijk0IiB5MT0iODIuNSIgeDI9IjEwNyIgeTI9IjgyLjUiLz48bGluZSB4MT0iOTQiIHkxPSI5NCIgeDI9IjEwNyIgeTI9Ijk0Ii8+PGxpbmUgeDE9Ijk0IiB5MT0iMTA1LjUiIHgyPSIxMDciIHkyPSIxMDUuNSIvPjwvZz48cmVjdCB4PSI3OS41IiB5PSIxMDIuOCIgd2lkdGg9IjYiIGhlaWdodD0iNS40IiByeD0iMS40IiBmaWxsPSJub25lIiBzdHJva2U9IiMwRDBEMEQiIHN0cm9rZS13aWR0aD0iMS44Ii8+PC9nPjwvc3ZnPg==";

const T = {
  bg: "#F5F0EC", // papel quente
  surface: "#FFFFFF",
  surface2: "#F7F2EF",
  panel: "#FBF8F6",
  line: "#E5D8D3",
  lineSoft: "#EFE5E1",
  text: "#160A0D",
  text2: "#433336",
  text3: "#6B585B",
  ink: "#160A0D", // preto do símbolo (botões secundários)
  brand: "#A12636", // vermelho do símbolo
  brandDeep: "#5B121C",
  brandText: "#A12636",
  brandSoft: "#F9E6E8",
  gold: "#8A4A0C", // âmbar escuro (avisos, prazos)
  goldSoft: "#FCF0DC",
  danger: "#B3261E",
  dangerSoft: "#FDE9E7",
  violet: "#7E2A4E",
  violetSoft: "#F6E6EE",
  blue: "#1F5079",
  blueSoft: "#E6EFF7",
};

const FONT_CSS = `
@font-face { font-family: 'Uni Sans'; font-weight: 400; font-style: normal; font-display: swap;
  src: local('Uni Sans Regular'), local('UniSans-Regular'), url('/fonts/UniSans-Regular.woff2') format('woff2'), url('/fonts/UniSans-Regular.otf') format('opentype'), url('/fonts/UniSans-Regular.ttf') format('truetype'); }
@font-face { font-family: 'Uni Sans'; font-weight: 700; font-style: normal; font-display: swap;
  src: local('Uni Sans Bold'), local('UniSans-Bold'), url('/fonts/UniSans-Bold.woff2') format('woff2'), url('/fonts/UniSans-Bold.otf') format('opentype'), url('/fonts/UniSans-Bold.ttf') format('truetype'); }
@keyframes pf-confete { 0% { transform: translateY(-10px) rotate(0deg); opacity: 1; } 100% { transform: translateY(130px) rotate(540deg); opacity: 0; } }
@keyframes pf-bola { 0%,100% { transform: translateY(0); } 50% { transform: translateY(-6px); } }
.pf-confete { position: absolute; top: 0; width: 8px; height: 12px; border-radius: 2px; animation: pf-confete 1.8s ease-out forwards; pointer-events: none; }
.pf-bola { display: inline-block; animation: pf-bola 1.2s ease-in-out infinite; }
@media (prefers-reduced-motion: reduce) { .pf-confete { display: none; } .pf-bola { animation: none; } }
.pf-display { font-family: 'Uni Sans', system-ui, -apple-system, 'Segoe UI', Arial, sans-serif; font-weight: 700; letter-spacing: 0.01em; }
.pf-body { font-family: 'Uni Sans', system-ui, -apple-system, 'Segoe UI', Arial, sans-serif; }
.pf-mono { font-family: 'IBM Plex Mono', monospace; }
.pf-tab-btn { transition: color .15s ease, border-color .15s ease; }
.pf-card { transition: border-color .15s ease, box-shadow .15s ease, transform .15s ease; box-shadow: 0 1px 2px rgba(60,20,25,.06), 0 14px 32px -20px rgba(60,20,25,.35); }
.pf-shadow { box-shadow: 0 1px 2px rgba(60,20,25,.06), 0 16px 36px -20px rgba(60,20,25,.4); }
.pf-btn-brand { background: linear-gradient(155deg, #A12636, #5B121C); box-shadow: 0 6px 18px -6px rgba(161,38,54,.7); transition: filter .15s ease, transform .15s ease; }
.pf-btn-brand:hover { filter: brightness(1.08); }
.pf-btn-brand:active { transform: translateY(1px); }
.pf-logo-badge { background: linear-gradient(155deg, ${T.brand}, #7A1F29); box-shadow: 0 4px 14px -4px rgba(193,60,75,.65); }
.pf-card:hover { transform: translateY(-1px); }
.pf-focus:focus-visible { outline: 2px solid ${T.brandText}; outline-offset: 2px; }
.pf-skip { position: absolute; left: -9999px; top: 8px; z-index: 100; padding: 8px 14px; border-radius: 8px; background: #160A0D; color: #FFFFFF; font-weight: 600; }
.pf-skip:focus { left: 8px; }
button:focus-visible, a:focus-visible, input:focus-visible, select:focus-visible, textarea:focus-visible, [tabindex]:focus-visible { outline: 2px solid #A12636; outline-offset: 2px; }
main:focus { outline: none; }
@media (prefers-reduced-motion: reduce) { *, *::before, *::after { transition-duration: .01ms !important; animation-duration: .01ms !important; scroll-behavior: auto !important; } .pf-card:hover { transform: none; } }
@media (pointer: coarse) { header button, nav button, header input { min-height: 44px; } }
@media (max-width: 640px) { input, select, textarea { font-size: 16px !important; } main select, main label, main .flex-wrap > div { max-width: 100%; min-width: 0; } }
select, input { color-scheme: light; }
body { background: ${T.bg}; }
.pf-display { letter-spacing: -0.02em; }
.pf-card { border-radius: 18px; }
main section.rounded-xl, main .rounded-xl { border-radius: 20px; }
main .rounded-lg.border, main .rounded-xl.border { box-shadow: 0 1px 2px rgba(60,20,25,.05), 0 12px 32px -22px rgba(60,20,25,.35); }
.pf-hero-campo { background-image:
  linear-gradient(rgba(255,255,255,.08) 2px, transparent 2px),
  linear-gradient(90deg, rgba(255,255,255,.08) 2px, transparent 2px);
  background-size: 100% 50%, 50% 100%; background-position: center; }
.pf-hero { display: grid; gap: 32px; align-items: center; grid-template-columns: 1fr; }
.pf-hero-logo { display: none; }
.pf-hero-titulo { font-size: 40px; }
@media (min-width: 640px) { .pf-hero-titulo { font-size: 60px; } }
@media (min-width: 768px) { .pf-hero { grid-template-columns: 1.4fr 1fr; } .pf-hero-logo { display: block; } }
.pf-nav-pill { transition: background-color .15s ease, color .15s ease; }
.pf-nav-pill:hover { background-color: ${T.brandSoft}; }
.pf-nav-pill[aria-current="page"]:hover { background-color: ${T.ink}; }
@media print {
  body * { visibility: hidden; }
  .print-area, .print-area * { visibility: visible; }
  .print-area { position: absolute; left: 0; top: 0; width: 100%; }
  .no-print { display: none !important; }
  .print-page-break { page-break-before: always; }
}
`;

// ---------------------------------------------------------------------------
// Geografia — concelhos do distrito de Beja (coordenadas aproximadas das sedes
// de concelho, usadas para o algoritmo de proximidade). Ajustável.
// ---------------------------------------------------------------------------
const BEJA_CONCELHOS = {
  ser: { nome: "Serpa", lat: 37.9497, lon: -7.5964 },
  bej: { nome: "Beja", lat: 38.015, lon: -7.8632 },
  ode: { nome: "Odemira", lat: 37.5975, lon: -8.6389 },
  vid: { nome: "Vidigueira", lat: 38.2094, lon: -7.8092 },
  mou: { nome: "Moura", lat: 38.1394, lon: -7.4478 },
  fal: { nome: "Ferreira do Alentejo", lat: 38.0503, lon: -8.1173 },
  cve: { nome: "Castro Verde", lat: 37.7008, lon: -8.0898 },
  alm: { nome: "Almodôvar", lat: 37.5136, lon: -8.0658 },
  bar: { nome: "Barrancos", lat: 38.1428, lon: -6.9781 },
  cub: { nome: "Cuba", lat: 38.1631, lon: -7.8887 },
  alj: { nome: "Aljustrel", lat: 37.8817, lon: -8.1667 },
  mer: { nome: "Mértola", lat: 37.6397, lon: -7.6636 },
  our: { nome: "Ourique", lat: 37.6486, lon: -8.2262 },
  alv: { nome: "Alvito", lat: 38.2569, lon: -8.0022 },
};

// ---------------------------------------------------------------------------
// Clubes da AF Beja (extraído de "Competições_26-27.pptx")
// concelhoId é uma aproximação a partir do nome do clube — reveja/ajuste se necessário.
// ---------------------------------------------------------------------------
const BEJA_CLUBES = [
  { id: "c1", nome: "CA Aldenovense", concelhoId: "ser", recintoOficial: "Parque Desportivo de Vila Nova de São Bento" },
  { id: "c2", nome: "CCD Bairro NSC", concelhoId: "bej", recintoOficial: "Campo de Jogos do Bairro da Conceição" },
  { id: "c3", nome: "CD Almodôvar", concelhoId: "alm", recintoOficial: "Complexo Desportivo Filipe Venâncio" },
  { id: "c4", nome: "CD Praia Milfontes", concelhoId: "ode", recintoOficial: "Campo de Jogos Foz do Mira" },
  { id: "c5", nome: "CF Vasco da Gama", concelhoId: "vid", recintoOficial: "Estádio Municipal da Vidigueira" },
  { id: "c6", nome: "FC Albernoense", concelhoId: "bej", recintoOficial: "Campo de Jogos Manuel António Saramago" },
  { id: "c7", nome: "FC Castrense", concelhoId: "cve", recintoOficial: "Estádio Municipal 25 de Abril" },
  { id: "c8", nome: "FC Negrilhos", concelhoId: "alj" },
  { id: "c9", nome: "GD Renascente", concelhoId: "ode", recintoOficial: "Campo de Jogos das Figueiras" },
  { id: "c10", nome: "Moura AC", concelhoId: "mou" },
  { id: "c11", nome: "SC Ferreirense", concelhoId: "fal" },
  { id: "c12", nome: "SC Odemirense", concelhoId: "ode" },
  { id: "c13", nome: "Barrancos FC", concelhoId: "bar" },
  { id: "c14", nome: "CCD Trindade", concelhoId: "bej" },
  { id: "c15", nome: "CDC Panóias", concelhoId: "our" },
  { id: "c16", nome: "Despertar SC", concelhoId: "bej", recintoOficial: "Complexo Desportivo Fernando Mamede" },
  { id: "c17", nome: "FC Serpa", concelhoId: "ser" },
  { id: "c18", nome: "GD Messejanense", concelhoId: "alj" },
  { id: "c19", nome: "GD Santa Luzia", concelhoId: "our" },
  { id: "c20", nome: "JC Boavista", concelhoId: "ode" },
  { id: "c21", nome: "Piense SC", concelhoId: "ser" },
  { id: "c22", nome: "SC Cuba", concelhoId: "cub" },
  { id: "c23", nome: "SC Figueirense", concelhoId: "fal" },
  { id: "c24", nome: "ACD Penedo Gordo", concelhoId: "bej" },
  { id: "c25", nome: "AJ Brinches", concelhoId: "ser" },
  { id: "c26", nome: "CCRD Santa Vitória", concelhoId: "bej" },
  { id: "c27", nome: "CD Beja", concelhoId: "bej" },
  { id: "c28", nome: "CDR Salvadense", concelhoId: "bej" },
  { id: "c29", nome: "CF Guadiana", concelhoId: "mer" },
  { id: "c30", nome: "CDR Cabeça Gorda", concelhoId: "bej" },
  { id: "c31", nome: "GD Amarelejense", concelhoId: "mou" },
  { id: "c32", nome: "GDR Faro do Alentejo", concelhoId: "cub" },
  { id: "c33", nome: "Louredense FC", concelhoId: "bej" },
  { id: "c34", nome: "São Domingos FC", concelhoId: "mer" },
  { id: "c35", nome: "UDC Beringelense", concelhoId: "bej" },
  { id: "c36", nome: "ACD Santa Clara-a-Nova", concelhoId: "alm" },
  { id: "c37", nome: "Alvorada FC", concelhoId: "alj" },
  { id: "c38", nome: "FC Pereirense", concelhoId: "ode" },
  { id: "c39", nome: "São Marcos FC", concelhoId: "cve" },
  { id: "c40", nome: "GD Sete", concelhoId: "cve" },
  { id: "c41", nome: "GDCR Naverredondense", concelhoId: "ode" },
  { id: "c42", nome: "GDR Amoreiras-Gare", concelhoId: "ode" },
  { id: "c43", nome: "GDR Luzianes-Gare", concelhoId: "ode" },
  { id: "c44", nome: "Ourique DC", concelhoId: "our" },
  { id: "c45", nome: "Sabóia AC", concelhoId: "ode" },
  { id: "c46", nome: "SRD Entradense", concelhoId: "cve" },
  { id: "c47", nome: "SCM Aljustrelense", concelhoId: "alj" },
  { id: "c48", nome: "GDC Alvito", concelhoId: "alv" },
  { id: "c49", nome: "Núcleo SCP Moura", concelhoId: "mou" },
  { id: "c50", nome: "AD Cubense", concelhoId: "cub" },
];

// ---------------------------------------------------------------------------
// Provas — escalões seniores e de formação, época 2026/2027
// diaIdx: 0 = Domingo, 6 = Sábado (usado para gerar o calendário)
// ---------------------------------------------------------------------------
const BEJA_COMPETICOES = [
  // --- Futebol Masculino — Campeonatos ---
  { id: "d1", nome: "Camp. Dist. da 1ª Divisão", escalao: "Seniores", tipo: "Seniores", grupo: "Masculino", formato: "campeonato", obrigaTaca: true, hasSeries: false, diaIdx: 0, hora: "15:00" },
  { id: "dh", nome: "Camp. Dist. Divisão de Honra de Seniores", escalao: "Seniores", tipo: "Seniores", grupo: "Masculino", formato: "campeonato", obrigaTaca: true, hasSeries: false, diaIdx: 0, hora: "15:00" },
  { id: "d2", nome: "Camp. Dist. da 2ª Divisão", escalao: "Seniores", tipo: "Seniores", grupo: "Masculino", formato: "campeonato", hasSeries: true, numSeries: 2, diaIdx: 0, hora: "15:00" },
  { id: "s23", nome: "Camp. Dist. de Sub-23", escalao: "Sub-23", tipo: "Seniores", grupo: "Masculino", formato: "campeonato", hasSeries: false, diaIdx: 0, hora: "15:00" },
  { id: "s18", nome: 'Camp. Dist. de Juniores "A" Sub 18', escalao: "Sub-18", tipo: "Formação", grupo: "Masculino", formato: "campeonato", obrigaTaca: true, hasSeries: false, formatoDefault: "liga", diaIdx: 6, hora: "18:30" },
  { id: "s16", nome: 'Camp. Dist. de Juniores "B" Sub 16', escalao: "Sub-16", tipo: "Formação", grupo: "Masculino", formato: "campeonato", hasSeries: false, formatoDefault: "liga", diaIdx: 0, hora: "11:00" },
  { id: "s14", nome: 'Camp. Dist. de Juniores "C" Sub 14', escalao: "Sub-14", tipo: "Formação", grupo: "Masculino", formato: "campeonato", hasSeries: false, formatoDefault: "liga", diaIdx: 0, hora: "10:30" },
  { id: "s13", nome: "Liga Desenvolvimento Sub 13", escalao: "Sub-13", tipo: "Formação", grupo: "Masculino", formato: "campeonato", hasSeries: true, numSeries: 3, momentos: true, diaIdx: 6, hora: "10:00" },
  { id: "s11", nome: "Liga Formação - Benjamins", escalao: "Sub-11", tipo: "Formação", grupo: "Masculino", formato: "campeonato", hasSeries: true, numSeries: 3, momentos: true, diaIdx: 6, hora: "10:00" },
  { id: "s9", nome: "Liga Aprender - Traquinas", escalao: "Sub-9", tipo: "Formação", grupo: "Masculino", formato: "campeonato", hasSeries: false, diaIdx: 6, hora: "10:00" },
  { id: "s7", nome: "Liga Brincar - Petizes", escalao: "Sub-7", tipo: "Formação", grupo: "Masculino", formato: "campeonato", hasSeries: false, diaIdx: 6, hora: "10:00" },
  // --- Futebol Masculino — Taças / Ligas de Honra ---
  { id: "tdbs", nome: "Taça do Distrito de Beja - Seniores", escalao: "Seniores", tipo: "Seniores", grupo: "Masculino", formato: "taça", hasSeries: false, formatoDefault: "eliminatoria", diaIdx: 6, hora: "15:00" },
  { id: "tis", nome: "Taça de Inverno de Seniores", escalao: "Seniores", tipo: "Seniores", grupo: "Masculino", formato: "taça", hasSeries: false, formatoDefault: "eliminatoria", diaIdx: 6, hora: "15:00" },
  { id: "tdj18", nome: 'Taça do Distrito de Beja - Juniores "A" Sub 18', escalao: "Sub-18", tipo: "Formação", grupo: "Masculino", formato: "taça", hasSeries: false, formatoDefault: "eliminatoria", diaIdx: 6, hora: "18:30" },
  { id: "thj18", nome: 'Taça de Honra de Juniores "A" Sub 18', escalao: "Sub-18", tipo: "Formação", grupo: "Masculino", formato: "taça", hasSeries: false, formatoDefault: "eliminatoria", diaIdx: 6, hora: "18:30" },
  { id: "tan16", nome: "Taça Armando Nascimento - Juvenis Sub 16", escalao: "Sub-16", tipo: "Formação", grupo: "Masculino", formato: "taça", hasSeries: false, formatoDefault: "eliminatoria", diaIdx: 0, hora: "11:00" },
  { id: "lh16", nome: "Liga de Honra – Juvenis Sub 16", escalao: "Sub-16", tipo: "Formação", grupo: "Masculino", formato: "taça", hasSeries: false, formatoDefault: "liga", diaIdx: 0, hora: "11:00" },
  { id: "tmg14", nome: "Taça Melo Garrido - Iniciados Sub 14", escalao: "Sub-14", tipo: "Formação", grupo: "Masculino", formato: "taça", hasSeries: false, formatoDefault: "eliminatoria", diaIdx: 0, hora: "10:30" },
  { id: "lh14", nome: "Liga de Honra – Iniciados Sub 14", escalao: "Sub-14", tipo: "Formação", grupo: "Masculino", formato: "taça", hasSeries: false, formatoDefault: "liga", diaIdx: 0, hora: "10:30" },
  { id: "tcl13", nome: "Taça Dr. Covas Lima - Infantis Sub 13", escalao: "Sub-13", tipo: "Formação", grupo: "Masculino", formato: "taça", hasSeries: false, formatoDefault: "eliminatoria", diaIdx: 6, hora: "10:00" },
  // --- Futebol Feminino ---
  { id: "fsen11", nome: "Camp. Dist. Seniores Feminino - FUT 11", escalao: "Seniores Fem.", tipo: "Feminino", grupo: "Feminino", formato: "campeonato", obrigaTaca: true, hasSeries: false, diaIdx: 0, hora: "15:00" },
  { id: "fsen7", nome: "Camp. Dist. Seniores Feminino - FUT 7", escalao: "Seniores Fem.", tipo: "Feminino", grupo: "Feminino", formato: "campeonato", obrigaTaca: true, hasSeries: false, diaIdx: 0, hora: "15:00" },
  { id: "fjun11", nome: "Camp. Dist. Juniores Feminino - FUT 11", escalao: "Juniores Fem.", tipo: "Feminino", grupo: "Feminino", formato: "campeonato", obrigaTaca: true, hasSeries: false, diaIdx: 6, hora: "15:00" },
  { id: "fjun7", nome: "Camp. Dist. Juniores Feminino - FUT 7", escalao: "Juniores Fem.", tipo: "Feminino", grupo: "Feminino", formato: "campeonato", obrigaTaca: true, hasSeries: false, diaIdx: 6, hora: "15:00" },
  { id: "fini11", nome: "Camp. Dist. Iniciados Feminino - FUT 11", escalao: "Iniciados Fem.", tipo: "Feminino", grupo: "Feminino", formato: "campeonato", hasSeries: false, diaIdx: 0, hora: "10:30" },
  { id: "fini7", nome: "Camp. Dist. Iniciados Feminino - FUT 7", escalao: "Iniciados Fem.", tipo: "Feminino", grupo: "Feminino", formato: "campeonato", hasSeries: false, diaIdx: 0, hora: "10:30" },
  { id: "ftds", nome: "Taça do Distrito de Beja Feminino - Seniores", escalao: "Seniores Fem.", tipo: "Feminino", grupo: "Feminino", formato: "taça", hasSeries: false, formatoDefault: "eliminatoria", diaIdx: 0, hora: "15:00" },
  { id: "ftdj", nome: "Taça do Distrito de Beja Feminino - Juniores", escalao: "Juniores Fem.", tipo: "Feminino", grupo: "Feminino", formato: "taça", hasSeries: false, formatoDefault: "eliminatoria", diaIdx: 6, hora: "15:00" },
  // --- Liga de Recreação e Lazer ---
  { id: "walk", nome: "Walking Football", escalao: "Lazer", tipo: "Lazer", grupo: "Recreação", formato: "lazer", hasSeries: false, formatoDefault: "liga", diaIdx: 6, hora: "10:00" },
  { id: "vet7", nome: "Veteranos FUT 7", escalao: "Lazer", tipo: "Lazer", grupo: "Recreação", formato: "lazer", hasSeries: false, formatoDefault: "liga", diaIdx: 6, hora: "10:00" },
  { id: "sen11l", nome: "Seniores FUT 11 (Lazer)", escalao: "Lazer", tipo: "Lazer", grupo: "Recreação", formato: "lazer", hasSeries: false, formatoDefault: "liga", diaIdx: 6, hora: "10:00" },
];
const compById = (id) => COMPETICOES.find((c) => c.id === id);

// ---------------------------------------------------------------------------
// Inscrições reais 2026/2027, já divididas nas séries definidas pela AF Beja.
// [clubeId, competicaoId, serie ('A'/'B'/'C' ou null), designação explícita opcional]
// ---------------------------------------------------------------------------
const BEJA_SEED = [
  // 1ª Divisão (grupo único)
  ["c1", "d1"], ["c2", "d1"], ["c3", "d1"], ["c4", "d1"], ["c5", "d1"], ["c6", "d1"],
  ["c7", "d1"], ["c8", "d1"], ["c9", "d1"], ["c10", "d1"], ["c11", "d1"], ["c12", "d1"],
  // Divisão de Honra (grupo único)
  ["c13", "dh"], ["c1", "dh", null, "B"], ["c14", "dh"], ["c15", "dh"], ["c16", "dh"],
  ["c17", "dh", null, "B"], ["c18", "dh"], ["c19", "dh"], ["c20", "dh"], ["c21", "dh"], ["c22", "dh"], ["c23", "dh"],
  // 2ª Divisão — Série A / Série B
  ["c24", "d2", "A"], ["c25", "d2", "A"], ["c26", "d2", "A"], ["c27", "d2", "A"], ["c28", "d2", "A"],
  ["c29", "d2", "A"], ["c30", "d2", "A"], ["c31", "d2", "A"], ["c32", "d2", "A"], ["c33", "d2", "A"],
  ["c34", "d2", "A"], ["c35", "d2", "A"],
  ["c36", "d2", "B"], ["c37", "d2", "B"], ["c4", "d2", "B", "B"], ["c38", "d2", "B"], ["c39", "d2", "B"],
  ["c40", "d2", "B"], ["c41", "d2", "B"], ["c42", "d2", "B"], ["c43", "d2", "B"], ["c44", "d2", "B"],
  ["c45", "d2", "B"], ["c46", "d2", "B"],
  // Juniores Sub-18 — Série A / Série B
  ["c24", "s18", "A"], ["c13", "s18", "A"], ["c2", "s18", "A"], ["c27", "s18", "A"], ["c5", "s18", "A"],
  ["c16", "s18", "A"], ["c17", "s18", "A"],
  ["c3", "s18", "B"], ["c4", "s18", "B"], ["c20", "s18", "B"], ["c11", "s18", "B"], ["c47", "s18", "B"], ["c44", "s18", "B"],
  // Juvenis Sub-16 — Série A / Série B
  ["c2", "s16", "A"], ["c27", "s16", "A"], ["c29", "s16", "A"], ["c5", "s16", "A"], ["c30", "s16", "A"],
  ["c17", "s16", "A"], ["c31", "s16", "A"], ["c10", "s16", "A"], ["c21", "s16", "A"],
  ["c24", "s16", "B"], ["c3", "s16", "B"], ["c4", "s16", "B"], ["c7", "s16", "B"], ["c9", "s16", "B"],
  ["c20", "s16", "B"], ["c8", "s16", "B"], ["c11", "s16", "B"], ["c47", "s16", "B"],
  // Iniciados Sub-14 — Série A / Série B
  ["c24", "s14", "A"], ["c1", "s14", "A"], ["c2", "s14", "A"], ["c27", "s14", "A"],
  ["c5", "s14", "A"], ["c16", "s14", "A"], ["c17", "s14", "A"], ["c10", "s14", "A"],
  ["c3", "s14", "B"], ["c27", "s14", "B"], ["c4", "s14", "B"], ["c16", "s14", "B"], ["c7", "s14", "B"],
  ["c12", "s14", "B"], ["c47", "s14", "B"],
  // Liga de Desenvolvimento — Infantis Sub-13 — Série A / B / C
  ["c13", "s13", "A"], ["c1", "s13", "A"], ["c2", "s13", "A"], ["c27", "s13", "A"], ["c29", "s13", "A"],
  ["c16", "s13", "A"], ["c17", "s13", "A"], ["c31", "s13", "A"], ["c10", "s13", "A"], ["c21", "s13", "A"],
  ["c24", "s13", "B"], ["c2", "s13", "B"], ["c27", "s13", "B"], ["c5", "s13", "B"], ["c30", "s13", "B"],
  ["c16", "s13", "B"], ["c6", "s13", "B"], ["c22", "s13", "B"], ["c11", "s13", "B"],
  ["c3", "s13", "C"], ["c4", "s13", "C"], ["c7", "s13", "C"], ["c18", "s13", "C"], ["c9", "s13", "C"],
  ["c20", "s13", "C"], ["c44", "s13", "C"], ["c12", "s13", "C"], ["c47", "s13", "C"],
  // Liga de Formação — Benjamins Sub-11 — Série A / B / C
  ["c1", "s11", "A"], ["c2", "s11", "A"], ["c27", "s11", "A"], ["c29", "s11", "A"],
  ["c16", "s11", "A"], ["c17", "s11", "A"], ["c31", "s11", "A"], ["c10", "s11", "A"], ["c21", "s11", "A"],
  ["c24", "s11", "B"], ["c2", "s11", "B"], ["c27", "s11", "B"], ["c5", "s11", "B"],
  ["c30", "s11", "B"], ["c7", "s11", "B"], ["c10", "s11", "B"], ["c11", "s11", "B"], ["c32", "s11", "B"],
  ["c2", "s11", "C"], ["c3", "s11", "C"], ["c4", "s11", "C"], ["c18", "s11", "C"], ["c9", "s11", "C"],
  ["c20", "s11", "C"], ["c44", "s11", "C"], ["c47", "s11", "C"], ["c7", "s11", "C"], ["c11", "s11", "C"],

  // Taças, Ligas de Honra, Traquinas/Petizes e Recreação — importado de "Listagem_Inscrições_em_Provas_26_27.xlsx"
  ["c27", "s9"],
  ["c27", "s7"],
  ["c27", "tdbs"],
  ["c27", "tis"],
  ["c27", "tdj18"],
  ["c27", "thj18"],
  ["c27", "tan16"],
  ["c27", "lh16"],
  ["c27", "tmg14"],
  ["c27", "tmg14"],
  ["c27", "lh14"],
  ["c27", "lh14"],
  ["c27", "tcl13"],
  ["c27", "tcl13"],
  ["c16", "s9"],
  ["c16", "s7"],
  ["c16", "tdbs"],
  ["c16", "tis"],
  ["c16", "tdj18"],
  ["c16", "thj18"],
  ["c16", "tmg14"],
  ["c16", "tmg14"],
  ["c16", "lh14"],
  ["c16", "lh14"],
  ["c16", "tcl13"],
  ["c16", "tcl13"],
  ["c34", "tdbs"],
  ["c34", "tis"],
  ["c17", "s9"],
  ["c17", "s9"],
  ["c17", "s7"],
  ["c17", "s7"],
  ["c17", "tis"],
  ["c17", "tdj18"],
  ["c17", "thj18"],
  ["c17", "tan16"],
  ["c17", "lh16"],
  ["c17", "tmg14"],
  ["c17", "lh14"],
  ["c17", "tcl13"],
  ["c10", "s9"],
  ["c10", "s7"],
  ["c10", "tdbs"],
  ["c10", "tis"],
  ["c10", "tan16"],
  ["c10", "lh16"],
  ["c10", "tmg14"],
  ["c10", "lh14"],
  ["c10", "tcl13"],
  ["c5", "s9"],
  ["c5", "s9"],
  ["c5", "s7"],
  ["c5", "s7"],
  ["c5", "tdbs"],
  ["c5", "tdj18"],
  ["c5", "thj18"],
  ["c5", "tan16"],
  ["c5", "lh16"],
  ["c5", "tmg14"],
  ["c5", "lh14"],
  ["c5", "tcl13"],
  ["c29", "s9"],
  ["c29", "tdbs"],
  ["c29", "tis"],
  ["c29", "tan16"],
  ["c29", "tcl13"],
  ["c47", "s9"],
  ["c47", "s7"],
  ["c47", "tdj18"],
  ["c47", "thj18"],
  ["c47", "tan16"],
  ["c47", "lh16"],
  ["c47", "tmg14"],
  ["c47", "lh14"],
  ["c47", "tcl13"],
  ["c11", "s9"],
  ["c11", "s7"],
  ["c11", "tdbs"],
  ["c11", "tis"],
  ["c11", "tdj18"],
  ["c11", "thj18"],
  ["c11", "tan16"],
  ["c11", "lh16"],
  ["c11", "tmg14"],
  ["c11", "lh14"],
  ["c11", "tcl13"],
  ["c1", "s9"],
  ["c1", "s7"],
  ["c1", "tdbs"],
  ["c1", "tis"],
  ["c12", "s9"],
  ["c12", "s7"],
  ["c12", "tdbs"],
  ["c12", "tis"],
  ["c12", "tmg14"],
  ["c12", "lh14"],
  ["c12", "tcl13"],
  ["c7", "s9"],
  ["c7", "s7"],
  ["c7", "tdbs"],
  ["c7", "tis"],
  ["c7", "tan16"],
  ["c7", "lh16"],
  ["c7", "tmg14"],
  ["c7", "lh14"],
  ["c7", "tcl13"],
  ["c45", "s9"],
  ["c45", "s7"],
  ["c45", "tdbs"],
  ["c45", "tis"],
  ["c22", "s9"],
  ["c22", "s7"],
  ["c22", "tdbs"],
  ["c22", "tis"],
  ["c22", "tan16"],
  ["c22", "lh16"],
  ["c22", "tcl13"],
  ["c21", "s9"],
  ["c21", "s7"],
  ["c21", "tdbs"],
  ["c21", "tis"],
  ["c21", "tan16"],
  ["c21", "lh16"],
  ["c21", "tcl13"],
  ["c35", "tdbs"],
  ["c35", "tis"],
  ["c30", "s9"],
  ["c30", "s7"],
  ["c30", "tdbs"],
  ["c30", "tis"],
  ["c30", "tan16"],
  ["c30", "lh16"],
  ["c30", "tcl13"],
  ["c44", "s9"],
  ["c44", "s7"],
  ["c44", "tdbs"],
  ["c44", "tis"],
  ["c44", "tdj18"],
  ["c44", "thj18"],
  ["c44", "tcl13"],
  ["c4", "s9"],
  ["c4", "s7"],
  ["c4", "tdbs"],
  ["c4", "tis"],
  ["c4", "tdj18"],
  ["c4", "thj18"],
  ["c4", "tan16"],
  ["c4", "lh16"],
  ["c4", "tmg14"],
  ["c4", "lh14"],
  ["c4", "tcl13"],
  ["c23", "tdbs"],
  ["c23", "tis"],
  ["c24", "s9"],
  ["c24", "s7"],
  ["c24", "tdbs"],
  ["c24", "tis"],
  ["c24", "tdj18"],
  ["c24", "thj18"],
  ["c24", "tan16"],
  ["c24", "lh16"],
  ["c24", "tmg14"],
  ["c24", "lh14"],
  ["c24", "tcl13"],
  ["c24", "walk"],
  ["c37", "tdbs"],
  ["c37", "tis"],
  ["c8", "s9"],
  ["c8", "s7"],
  ["c8", "tdbs"],
  ["c8", "tis"],
  ["c8", "tan16"],
  ["c8", "lh16"],
  ["c8", "tcl13"],
  ["c8", "walk"],
  ["c8", "vet7"],
  ["c3", "s9"],
  ["c3", "s7"],
  ["c3", "tdbs"],
  ["c3", "tis"],
  ["c3", "tdj18"],
  ["c3", "thj18"],
  ["c3", "tan16"],
  ["c3", "lh16"],
  ["c3", "tmg14"],
  ["c3", "lh14"],
  ["c3", "tcl13"],
  ["c15", "tdbs"],
  ["c18", "s9"],
  ["c18", "s7"],
  ["c18", "tdbs"],
  ["c18", "vet7"],
  ["c20", "s9"],
  ["c20", "s7"],
  ["c20", "tdbs"],
  ["c20", "tis"],
  ["c20", "tdj18"],
  ["c20", "thj18"],
  ["c20", "tan16"],
  ["c20", "lh16"],
  ["c20", "tcl13"],
  ["c48", "s9"],
  ["c48", "s7"],
  ["c13", "s9"],
  ["c13", "s7"],
  ["c13", "tdbs"],
  ["c13", "tis"],
  ["c13", "tdj18"],
  ["c13", "thj18"],
  ["c13", "tmg14"],
  ["c13", "tcl13"],
  ["c31", "s9"],
  ["c31", "s7"],
  ["c31", "tdbs"],
  ["c31", "tis"],
  ["c31", "tan16"],
  ["c31", "lh16"],
  ["c31", "tcl13"],
  ["c26", "tdbs"],
  ["c26", "tis"],
  ["c46", "s9"],
  ["c46", "tdbs"],
  ["c9", "s9"],
  ["c9", "s7"],
  ["c9", "tdbs"],
  ["c9", "tis"],
  ["c9", "tan16"],
  ["c9", "lh16"],
  ["c9", "tmg14"],
  ["c9", "lh14"],
  ["c9", "tcl13"],
  ["c2", "s9"],
  ["c2", "s9"],
  ["c2", "s7"],
  ["c2", "s7"],
  ["c2", "tdbs"],
  ["c2", "tis"],
  ["c2", "tdj18"],
  ["c2", "thj18"],
  ["c2", "tan16"],
  ["c2", "lh16"],
  ["c2", "tmg14"],
  ["c2", "lh14"],
  ["c2", "tcl13"],
  ["c2", "tcl13"],
  ["c39", "tdbs"],
  ["c39", "tis"],
  ["c28", "tdbs"],
  ["c28", "tis"],
  ["c40", "tdbs"],
  ["c40", "tis"],
  ["c32", "s9"],
  ["c32", "s7"],
  ["c32", "tdbs"],
  ["c32", "tis"],
  ["c43", "s9"],
  ["c43", "tdbs"],
  ["c43", "tis"],
  ["c36", "tdbs"],
  ["c36", "tis"],
  ["c36", "vet7"],
  ["c38", "tdbs"],
  ["c38", "tis"],
  ["c42", "tdbs"],
  ["c42", "tis"],
  ["c6", "s9"],
  ["c6", "tdbs"],
  ["c6", "tis"],
  ["c25", "tdbs"],
  ["c25", "tis"],
  ["c19", "tdbs"],
  ["c19", "tis"],
  ["c33", "tdbs"],
  ["c33", "tis"],
  ["c14", "tdbs"],
  ["c14", "tis"],
];

// ===========================================================================
// ASSOCIAÇÕES — a plataforma é um motor único; cada associação distrital é uma
// configuração (clubes, concelhos, provas, datas, contactos). Para juntar uma
// nova associação basta acrescentar um objeto a ASSOCIACOES.
// A associação ativa vem do endereço: ?a=beja, ou o 1º nome do domínio
// (beja.distritalpro.pt). Sem indicação usa a associação por defeito.
// ===========================================================================
const BEJA = {
  slug: "beja",
  nome: "Associação de Futebol de Beja",
  sigla: "AF Beja",
  publica: true, // aparece na escolha de associação do registo de clubes
  ativa: true, // já tem a plataforma configurada
  epoca: "2026/2027",
  slogan: "A tua prova. O teu clube. O teu distrito.",
  emailGabinete: "gabtecnico@afbeja.com",
  telefoneGabinete: "284 322 355",
  prazoInscricao: "2026-09-15",
  idGabinete: "afbeja",
  linkResultados: "https://resultados.fpf.pt/Competition/GetCompetitionsByAssociation?associationId=218&seasonId=106",
  storageKey: "af-beja-estado-2026-27-v2", // mantém os dados já guardados
  centro: { lat: 37.98, lon: -7.95 },
  concelhos: BEJA_CONCELHOS,
  clubes: BEJA_CLUBES,
  competicoes: BEJA_COMPETICOES,
  seed: BEJA_SEED,
  // Pausas/feriados fixos da época (datas inclusivas)
  pausas: [
    ["2026-09-05", "2026-09-13"], // arranque / equilíbrio / sorteios
    ["2026-12-24", "2027-01-04"], // pausa de Natal
    ["2027-02-06", "2027-02-07"], // provas de árbitros / formação de treinadores
    ["2027-03-27", "2027-03-28"], // Páscoa
  ],
  // Datas reais de arranque da Fase 1 por prova
  inicios: {
    d2: "2026-09-19", d1: "2026-09-27", dh: "2026-09-27", s18: "2026-10-10", s16: "2026-10-11",
    s14: "2026-10-11", s13: "2026-10-17", s11: "2026-10-17", s7: "2026-10-24", s9: "2026-11-01",
  },
  // Escalões que partilham dia/hora e por isso se desencontram entre si
  paresEscalao: { s13: "s11", s11: "s13", s16: "s14", s14: "s16" },
  // Campeonato -> Taça distrital de participação obrigatória
  tacaObrigatoria: { d1: "tdbs", dh: "tdbs", s18: "tdj18" },
};

// Associação "modelo": mesma estrutura de provas, sem clubes nem equipas, para
// começar de raiz (o Gabinete acrescenta concelhos e clubes na Configuração).
const MODELO = {
  ...BEJA,
  slug: "modelo",
  nome: "Associação de Futebol (modelo)",
  sigla: "AF Modelo",
  publica: false,
  ativa: true,
  slogan: "A tua prova. O teu clube. O teu distrito.",
  emailGabinete: "",
  telefoneGabinete: "",
  prazoInscricao: "",
  idGabinete: "afmodelo",
  linkResultados: null,
  storageKey: "modelo-estado-v1",
  centro: { lat: 39.5, lon: -8.0 },
  concelhos: {},
  clubes: [],
  competicoes: BEJA_COMPETICOES.map((c) => ({ ...c, nome: c.nome.replace(/ de Beja/g, "").replace(/ Beja/g, "") })),
  seed: [],
  pausas: [],
  inicios: {},
};

// As 22 associações de futebol (18 distritais do continente + 4 das regiões
// autónomas). As que ainda não têm a plataforma configurada aparecem na escolha
// como "brevemente"; para ativar uma, preenche-se a sua configuração e passa
// a ativa: true (clubes, concelhos, provas, datas).
const OUTRAS_ASSOCIACOES = [
  ["algarve", "Associação de Futebol do Algarve", "AF Algarve"],
  ["aveiro", "Associação de Futebol de Aveiro", "AF Aveiro"],
  ["braga", "Associação de Futebol de Braga", "AF Braga"],
  ["braganca", "Associação de Futebol de Bragança", "AF Bragança"],
  ["castelo-branco", "Associação de Futebol de Castelo Branco", "AF Castelo Branco"],
  ["coimbra", "Associação de Futebol de Coimbra", "AF Coimbra"],
  ["evora", "Associação de Futebol de Évora", "AF Évora"],
  ["guarda", "Associação de Futebol da Guarda", "AF Guarda"],
  ["leiria", "Associação de Futebol de Leiria", "AF Leiria"],
  ["lisboa", "Associação de Futebol de Lisboa", "AF Lisboa"],
  ["portalegre", "Associação de Futebol de Portalegre", "AF Portalegre"],
  ["porto", "Associação de Futebol do Porto", "AF Porto"],
  ["santarem", "Associação de Futebol de Santarém", "AF Santarém"],
  ["setubal", "Associação de Futebol de Setúbal", "AF Setúbal"],
  ["viana-do-castelo", "Associação de Futebol de Viana do Castelo", "AF Viana do Castelo"],
  ["vila-real", "Associação de Futebol de Vila Real", "AF Vila Real"],
  ["viseu", "Associação de Futebol de Viseu", "AF Viseu"],
  ["madeira", "Associação de Futebol da Madeira", "AF Madeira"],
  ["angra-do-heroismo", "Associação de Futebol de Angra do Heroísmo", "AF Angra do Heroísmo"],
  ["horta", "Associação de Futebol da Horta", "AF Horta"],
  ["ponta-delgada", "Associação de Futebol de Ponta Delgada", "AF Ponta Delgada"],
];
const ASSOCIACOES = { beja: BEJA, modelo: MODELO };
OUTRAS_ASSOCIACOES.forEach(([slug, nome, sigla]) => {
  ASSOCIACOES[slug] = { ...MODELO, slug, nome, sigla, idGabinete: `af${slug.replace(/-/g, "")}`, publica: true, ativa: false, storageKey: `${slug}-estado-v1` };
});
// Procura a associação a que pertence um ID de acesso (IDs pré-definidos + o desta associação).
function associacaoDoId(id) {
  const k = normChave(id).replace(/\s+/g, "");
  if (!k) return null;
  if (normChave(AC.idGabinete || "").replace(/\s+/g, "") === k) return ASSOC.slug;
  const a = Object.values(ASSOCIACOES).find((x) => x.slug !== ASSOC.slug && normChave(x.idGabinete || "").replace(/\s+/g, "") === k);
  return a ? a.slug : null;
}
// Clube com o código validado no servidor nesta página (para as gravações do clube).
const SESSAO_CLUBE = { clubeId: null, codigo: "" };
// Ids das equipas que um quadro já tem colocadas.
function idsDoDraw(d) {
  if (!d) return null;
  if (d.modo === "grupos") return d.grupos.flat().map((t) => t.id);
  if (d.modo === "liga") return d.liga.map((t) => t.id);
  if (d.modo === "eliminatoria") return (d.equipasChave || "").split("|").filter(Boolean);
  return null;
}
// Recompõe só as provas cujo quadro não tem exatamente as equipas inscritas
// (ex.: inscrições feitas por outros clubes desde a última gravação do Gabinete).
function sincronizarDraws(draws, teamsLabeled) {
  let mudou = false;
  const next = { ...draws };
  const porComp = {};
  teamsLabeled.forEach((t) => { (porComp[t.competicaoId] = porComp[t.competicaoId] || []).push(t.id); });
  Object.entries(porComp).forEach(([compId, ids]) => {
    if (!compById(compId)) return;
    const comp = compById(compId);
    const modoCerto = comp.formatoDefault === "eliminatoria" ? "eliminatoria" : comp.hasSeries ? "grupos" : "liga";
    const atual = draws[compId];
    if (atual && atual.modo !== modoCerto) { next[compId] = comporProva(compId, teamsLabeled, undefined); mudou = true; return; }
    const atuais = idsDoDraw(atual);
    const iguais = atuais && atuais.length === ids.length && [...atuais].sort().join("|") === [...ids].sort().join("|");
    if (!iguais) { next[compId] = comporProva(compId, teamsLabeled, atual); mudou = true; }
  });
  return mudou ? next : draws;
}
const ASSOCIACAO_POR_DEFEITO = "beja";
function escolherAssociacao() {
  try {
    const q = (new URLSearchParams(window.location.search).get("a") || "").toLowerCase();
    const sub = (window.location.hostname.split(".")[0] || "").toLowerCase();
    const a = ASSOCIACOES[q] || ASSOCIACOES[sub];
    return a && a.ativa ? a : ASSOCIACOES[ASSOCIACAO_POR_DEFEITO];
  } catch (e) {
    return ASSOCIACOES[ASSOCIACAO_POR_DEFEITO];
  }
}
const ASSOC = escolherAssociacao();
// Configuração ativa: parte de ASSOC e pode ser ajustada pelo Gabinete (nome,
// época, prazo, contactos…) — guardada à parte, por associação.
const AC = { ...ASSOC };
const CONFIG_PLATAFORMA = AC;
const BASE_CLUBES = ASSOC.clubes.length;
const BASE_CONCELHOS = Object.keys(ASSOC.concelhos);
const CONCELHOS = { ...ASSOC.concelhos };
const CLUBES = ASSOC.clubes.map((c) => ({ ...c }));
const COMPETICOES = ASSOC.competicoes;
const seedRaw = ASSOC.seed;
const slugFicheiro = () => (AC.sigla || "AF").replace(/[^A-Za-z0-9]+/g, "-").replace(/^-|-$/g, "");

const seedTeams = seedRaw.map(([clubeId, competicaoId, serie, equipaSeed], i) => ({
  id: `seed-${i}`,
  clubeId,
  competicaoId,
  serie: serie ?? null,
  equipaSeed: equipaSeed ?? null,
  data: "01/08/2026",
  estado: "Confirmada",
}));

// ---------------------------------------------------------------------------
// Helpers de domínio
// ---------------------------------------------------------------------------
function clubeById(id) {
  return CLUBES.find((c) => c.id === id);
}
// Localização aproximada para clubes inscritos manualmente sem concelho definido
// (centro do distrito), para o sorteio por proximidade não rebentar.
const CONCELHO_FALLBACK = { nome: "—", ...ASSOC.centro };
function concelhoDoClube(clube) {
  return CONCELHOS[clube.concelhoId] || CONCELHO_FALLBACK;
}
// Regista um clube novo (fora da lista pré-carregada) e devolve o seu id.
function addClube(nome, concelhoId = null) {
  const existente = CLUBES.find((c) => c.nome.toLowerCase() === nome.trim().toLowerCase());
  if (existente) return existente.id;
  const maxNum = Math.max(0, ...CLUBES.map((c) => parseInt(c.id.replace("c", ""), 10) || 0));
  const id = `c${maxNum + 1}`;
  CLUBES.push({ id, nome: nome.trim(), concelhoId });
  return id;
}

// Atribui automaticamente "A"/"B"/"C" quando um clube tem mais do que uma
// equipa na mesma prova; respeita designações explícitas quando existem.
function computeLabels(teams) {
  const groups = {};
  teams.forEach((t) => {
    const k = t.clubeId + "|" + t.competicaoId;
    (groups[k] = groups[k] || []).push(t);
  });
  const label = new Map();
  Object.values(groups).forEach((arr) => {
    if (arr.length === 1) {
      label.set(arr[0].id, arr[0].equipaSeed ?? null);
    } else {
      arr.forEach((t, i) => label.set(t.id, t.equipaSeed ?? String.fromCharCode(65 + i)));
    }
  });
  return teams.map((t) => ({ ...t, equipa: label.get(t.id) }));
}

function teamLabel(t) {
  const clube = clubeById(t.clubeId);
  return clube.nome + (t.equipa ? ` "${t.equipa}"` : "");
}
function baseClubName(label) {
  return label.replace(/\s+"[^"]+"$/, "");
}
// Recinto onde a equipa joga em casa: o que foi indicado na inscrição da
// equipa ou, na falta desse, o recinto oficial conhecido do clube.
function recintoDaEquipa(teamId, teamsLabeled) {
  const t = teamsLabeled.find((x) => x.id === teamId);
  if (!t) return null;
  return t.recinto || clubeById(t.clubeId)?.recintoOficial || null;
}

function stripAccents(s) {
  return s.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
}
function sigla(nome) {
  const stopWords = new Set(["de", "do", "da", "dos", "das", "e", "a"]);
  const tokens = nome.replace(/["]/g, "").split(" ").filter(Boolean);
  let i = 0;
  while (i < tokens.length - 1 && tokens[i] === tokens[i].toUpperCase() && tokens[i].length <= 5) i++;
  let rest = tokens.slice(i).filter((t) => !stopWords.has(t.toLowerCase()));
  if (rest.length === 0) rest = tokens;
  let s;
  if (rest.length === 1) {
    s = rest[0].slice(0, 3);
  } else {
    const initials = rest.slice(0, 3).map((w) => w[0]).join("");
    s = initials.length >= 3 ? initials : rest[0].slice(0, 3);
  }
  return stripAccents(s).toUpperCase();
}
function shuffle(arr) {
  const a = [...arr];
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

// ---------------------------------------------------------------------------
// Sorteio por proximidade geográfica (capacidade fixa por série)
// ---------------------------------------------------------------------------
function haversine(a, b) {
  const R = 6371;
  const toRad = (d) => (d * Math.PI) / 180;
  const dLat = toRad(b.lat - a.lat);
  const dLon = toRad(b.lon - a.lon);
  const h =
    Math.sin(dLat / 2) ** 2 +
    Math.cos(toRad(a.lat)) * Math.cos(toRad(b.lat)) * Math.sin(dLon / 2) ** 2;
  return 2 * R * Math.asin(Math.sqrt(h));
}
function farthestSeeds(points, k) {
  const seeds = [points[0]];
  while (seeds.length < k && seeds.length < points.length) {
    let best = null;
    let bestD = -1;
    points.forEach((p) => {
      const d = Math.min(...seeds.map((s) => haversine(p, s)));
      if (d > bestD) {
        bestD = d;
        best = p;
      }
    });
    seeds.push(best);
  }
  return seeds;
}
// teams: [{ id, lat, lon }] -> devolve array de k arrays de ids
function geoGroupIds(teams, k) {
  if (k <= 1) return [teams.map((t) => t.id)];
  if (teams.length <= k) return teams.map((t) => [t.id]); // uma equipa por série enquanto há poucas
  let centroids = farthestSeeds(teams, k).map((s) => ({ lat: s.lat, lon: s.lon }));
  const capacity = Math.ceil(teams.length / k);
  let groupsIdx = [];
  for (let iter = 0; iter < 4; iter++) {
    const pairs = [];
    teams.forEach((t, ti) => centroids.forEach((c, ci) => pairs.push({ ti, ci, d: haversine(t, c) })));
    pairs.sort((a, b) => a.d - b.d);
    const gi2 = Array.from({ length: k }, () => []);
    const taken = new Array(teams.length).fill(false);
    pairs.forEach(({ ti, ci }) => {
      if (taken[ti] || gi2[ci].length >= capacity) return;
      gi2[ci].push(ti);
      taken[ti] = true;
    });
    teams.forEach((t, ti) => {
      if (!taken[ti]) {
        const gi = gi2.findIndex((g) => g.length < capacity);
        gi2[gi].push(ti);
        taken[ti] = true;
      }
    });
    groupsIdx = gi2;
    centroids = gi2.map((idxs) => {
      const pts = idxs.map((i) => teams[i]);
      if (!pts.length) return { lat: 0, lon: 0 };
      return {
        lat: pts.reduce((s, p) => s + p.lat, 0) / pts.length,
        lon: pts.reduce((s, p) => s + p.lon, 0) / pts.length,
      };
    });
  }
  return groupsIdx.map((idxs) => idxs.map((i) => teams[i].id));
}

// Depois do sorteio geográfico, garante que equipas "A"/"B"/"C" do mesmo
// clube nunca ficam na mesma série — troca com a série mais próxima possível
// que ainda não tenha esse clube.
function separarEquipasMesmoClube(idGroups, teamsById) {
  const grupos = idGroups.map((g) => [...g]);
  let mudou = true;
  let tentativas = 0;
  while (mudou && tentativas < 100) {
    mudou = false;
    tentativas++;
    for (let gi = 0; gi < grupos.length; gi++) {
      const porClube = {};
      grupos[gi].forEach((id) => {
        const cid = teamsById[id].clubeId;
        (porClube[cid] = porClube[cid] || []).push(id);
      });
      for (const cid in porClube) {
        if (porClube[cid].length <= 1) continue;
        const extras = porClube[cid].slice(1);
        for (const teamId of extras) {
          const alvoSemClube = grupos.findIndex((g, gj) => gj !== gi && !g.some((id) => teamsById[id].clubeId === cid));
          if (alvoSemClube === -1) continue;
          const candidato = grupos[alvoSemClube].find((id) => !grupos[gi].some((x) => teamsById[x].clubeId === teamsById[id].clubeId));
          if (candidato) {
            grupos[gi] = grupos[gi].filter((x) => x !== teamId).concat([candidato]);
            grupos[alvoSemClube] = grupos[alvoSemClube].filter((x) => x !== candidato).concat([teamId]);
            mudou = true;
          }
        }
      }
    }
  }
  return grupos;
}

// ---------------------------------------------------------------------------
// Calendário — round robin (ida e volta) + datas por escalão
// ---------------------------------------------------------------------------
function roundRobinDouble(ids) {
  const arr = [...ids];
  const bye = arr.length % 2 !== 0 ? "__BYE__" : null;
  if (bye) arr.push(bye);
  const n = arr.length;
  const rounds1 = [];
  let rot = [...arr];
  for (let r = 0; r < n - 1; r++) {
    const round = [];
    for (let i = 0; i < n / 2; i++) {
      const home = rot[i];
      const away = rot[n - 1 - i];
      if (home !== bye && away !== bye) {
        round.push(r % 2 === 0 ? { home, away } : { home: away, away: home });
      }
    }
    rounds1.push(round);
    const fixed = rot[0];
    const rest = rot.slice(1);
    rest.unshift(rest.pop());
    rot = [fixed, ...rest];
  }
  const rounds2 = rounds1.map((round) => round.map((m) => ({ home: m.away, away: m.home })));
  return [...rounds1, ...rounds2];
}

// Pausas/feriados fixos da época (definidos na configuração da associação).
const PAUSAS_EPOCA = ASSOC.pausas.map(([a, b]) => [new Date(a + "T00:00:00"), new Date(b + "T23:59:59")]);

function emPausa(date) {
  return PAUSAS_EPOCA.some(([ini, fim]) => date >= ini && date <= fim);
}
// Gera N datas semanais (mesmo dia da semana que "anchor"), saltando as pausas.
function gerarDatasJornadas(anchor, numJornadas) {
  const datas = [];
  const cursor = new Date(anchor);
  while (datas.length < numJornadas) {
    if (!emPausa(cursor)) datas.push(new Date(cursor));
    cursor.setDate(cursor.getDate() + 7);
  }
  return datas;
}

// Datas reais de arranque da Fase 1 por prova, tiradas do vosso calendário
// 26/27 (cada escalão arranca numa semana diferente). Sem entrada = usa a
// primeira semana livre a seguir à pausa de abertura.
const INICIO_FASE1 = ASSOC.inicios;

function seasonAnchor(diaIdx) {
  const now = new Date();
  const anoInicio = now.getMonth() >= 6 ? now.getFullYear() : now.getFullYear() - 1;
  const sept1 = new Date(anoInicio, 8, 1);
  const d = new Date(sept1);
  while (d.getDay() !== diaIdx) d.setDate(d.getDate() + 1);
  return d;
}
// Âncora da Fase 1 de uma prova: data real de arranque se a conhecermos,
// senão a primeira semana livre do dia da semana da prova.
function anchorFase1(compId) {
  const comp = compById(compId);
  return INICIO_FASE1[compId] ? new Date(INICIO_FASE1[compId] + "T00:00:00") : seasonAnchor(comp.diaIdx);
}
function formatData(d) {
  return new Intl.DateTimeFormat("pt-PT", { weekday: "short", day: "2-digit", month: "2-digit" }).format(d);
}

// grupos: array de arrays de team objects (com .id)
// startDate: opcional — quando definido, a Jornada 1 começa nessa data (usado para
// encadear Fase 2 / Fase Honra logo a seguir à última jornada da Fase 1).
function buildCalendarioGrupos(compId, grupos, startDate, jornadaOffset = 0) {
  const comp = compById(compId);
  const anchor = startDate ? new Date(startDate) : anchorFase1(compId);
  const seriesData = grupos.map((teamsArr, gi) => ({
    serieLabel: String.fromCharCode(65 + gi),
    rounds: roundRobinDouble(teamsArr.map((t) => t.id)),
    teamsById: Object.fromEntries(teamsArr.map((t) => [t.id, teamLabel(t)])),
  }));
  const maxRounds = Math.max(0, ...seriesData.map((s) => s.rounds.length));
  const datas = gerarDatasJornadas(anchor, maxRounds);
  const jornadas = [];
  for (let j = 0; j < maxRounds; j++) {
    const data = datas[j];
    const jogosPorSerie = seriesData
      .filter((s) => s.rounds[j] && s.rounds[j].length)
      .map((s) => ({
        serie: s.serieLabel,
        jogos: s.rounds[j].map((m) => ({
          home: m.home,
          away: m.away,
          homeLabel: s.teamsById[m.home],
          awayLabel: s.teamsById[m.away],
        })),
      }));
    jornadas.push({ jornada: j + 1 + jornadaOffset, data, jogosPorSerie });
  }
  return { jornadas, comp };
}
function buildCalendarioLiga(compId, liga, startDate, jornadaOffset = 0) {
  const comp = compById(compId);
  const anchor = startDate ? new Date(startDate) : anchorFase1(compId);
  const teamsById = Object.fromEntries(liga.map((t) => [t.id, teamLabel(t)]));
  const rounds = roundRobinDouble(liga.map((t) => t.id));
  const datas = gerarDatasJornadas(anchor, rounds.length);
  const jornadas = rounds.map((round, j) => ({
    jornada: j + 1 + jornadaOffset,
    data: datas[j],
    jogosPorSerie: [
      {
        serie: null,
        jogos: round.map((m) => ({ home: m.home, away: m.away, homeLabel: teamsById[m.home], awayLabel: teamsById[m.away] })),
      },
    ],
  }));
  return { jornadas, comp };
}
// Devolve a data do primeiro slot livre (mesmo dia da semana) a seguir à última
// jornada de um calendário — usado para encadear a Fase 2 / Fase Honra.
function nextSlotAfter(calendario) {
  if (!calendario || calendario.jornadas.length === 0) return null;
  const last = calendario.jornadas[calendario.jornadas.length - 1].data;
  const d = new Date(last);
  d.setDate(d.getDate() + 7);
  return d;
}



// Grupos de equipas do mesmo clube que partilham campo (desencontro obrigatório)
// Extrai a lista de equipas (id+label) presentes num calendário.
function poolEquipas(calendario) {
  const pool = [];
  if (!calendario) return pool;
  const seen = new Set();
  calendario.jornadas.forEach((j) => j.jogosPorSerie.forEach((sp) => sp.jogos.forEach((m) => {
    if (!seen.has(m.home)) { pool.push({ id: m.home, label: m.homeLabel }); seen.add(m.home); }
    if (!seen.has(m.away)) { pool.push({ id: m.away, label: m.awayLabel }); seen.add(m.away); }
  })));
  return pool;
}
// Calendário da prova "irmã" (mesmo dia/hora) desta prova, se existir e já
// tiver quadro/calendário gerado (Fase 1 apenas).
function calendarioParceiroDe(compId, draws) {
  const parceiroId = PARES_ESCALAO[compId];
  return parceiroId ? draws?.[parceiroId]?.calendario : null;
}

// certo para os desencontros entre escalões (Infantis+Benjamins ao sábado,
// Juvenis+Iniciados ao domingo).
const PARES_ESCALAO = ASSOC.paresEscalao;

// teamsPool: array de {id,label} — todas as equipas a considerar (da prova
// principal + da prova "irmã", se houver). pedidos: lista de pedidos de
// desencontro feitos na inscrição (podem ser entre escalões diferentes).
function autoDesencontroGroups(teamsPool, teamsLabeled, pedidos) {
  const all = new Map();
  teamsPool.forEach((t) => all.set(t.id, t.label));
  // 1) mesmo clube (ex.: "Despertar SC A" / "Despertar SC B")
  const byBase = {};
  all.forEach((label, id) => {
    const base = baseClubName(label);
    (byBase[base] = byBase[base] || []).push(id);
  });
  const gruposClube = Object.values(byBase).filter((g) => g.length > 1);
  // 2) mesmo recinto desportivo indicado na inscrição (pode ser de clubes diferentes)
  const byRecinto = {};
  if (teamsLabeled) {
    all.forEach((label, id) => {
      const t = teamsLabeled.find((x) => x.id === id);
      const r = t?.recinto?.trim().toLowerCase();
      if (!r) return;
      (byRecinto[r] = byRecinto[r] || []).push(id);
    });
  }
  const gruposRecinto = Object.values(byRecinto).filter((g) => g.length > 1);
  // 3) pedidos explícitos feitos na inscrição — podem ser entre escalões
  // diferentes (ex.: Infantis do clube X com Benjamins do clube X ou Y)
  const gruposPedidos = [];
  if (teamsLabeled && pedidos) {
    pedidos.forEach((p) => {
      const origem = teamsLabeled.filter((t) => t.clubeId === p.clubeId && t.competicaoId === p.escalaoProprio && all.has(t.id));
      const alvo = teamsLabeled.filter((t) => t.clubeId === p.clubeAlvo && t.competicaoId === p.escalaoAlvo && all.has(t.id));
      origem.forEach((o) => alvo.forEach((a) => { if (o.id !== a.id) gruposPedidos.push([o.id, a.id]); }));
    });
  }
  // 4) legado — campo "desencontrarDe" preenchido diretamente numa equipa
  const gruposLegado = [];
  if (teamsLabeled) {
    all.forEach((label, id) => {
      const t = teamsLabeled.find((x) => x.id === id);
      if (!t?.desencontrarDe?.length) return;
      t.desencontrarDe.forEach((clubeAlvoId) => {
        const alvos = teamsLabeled.filter((x) => x.clubeId === clubeAlvoId && x.competicaoId === t.competicaoId && all.has(x.id));
        alvos.forEach((alvo) => gruposLegado.push([id, alvo.id]));
      });
    });
  }
  // combina e remove grupos duplicados (mesmo conjunto de ids)
  const vistos = new Set();
  const todos = [];
  [...gruposClube, ...gruposRecinto, ...gruposPedidos, ...gruposLegado].forEach((g) => {
    const chave = [...g].sort().join(",");
    if (vistos.has(chave)) return;
    vistos.add(chave);
    todos.push(g);
  });
  return todos;
}
// Ajusta mando de campo para que, na mesma jornada, no máximo 1 equipa de
// cada grupo desencontrado jogue em casa — considerando também a prova
// "irmã" (mesmo dia/hora), alinhada pelo número da jornada.
function applyDesencontros(calendario, groups, calendarioParceiro) {
  const ajustes = [];
  const clonar = (cal) => (cal ? cal.jornadas.map((j) => ({
    ...j,
    jogosPorSerie: j.jogosPorSerie.map((sp) => ({ ...sp, jogos: sp.jogos.map((m) => ({ ...m })) })),
  })) : []);
  const jornadas = clonar(calendario);
  const jornadasParceiro = clonar(calendarioParceiro);
  const maxLen = Math.max(jornadas.length, jornadasParceiro.length);
  // Contagem de jogos em casa por equipa — igual ao espírito das "tabelas de bolas":
  // quando há de trocar, troca-se sempre quem já tem mais jogos em casa, para o
  // desencontro não penalizar sempre a mesma equipa do par ao longo da época.
  const homeCount = {};
  const getCount = (id) => homeCount[id] || 0;
  for (let idx = 0; idx < maxLen; idx++) {
    const flat = [];
    if (jornadas[idx]) jornadas[idx].jogosPorSerie.forEach((sp) => sp.jogos.forEach((m) => flat.push(m)));
    if (jornadasParceiro[idx]) jornadasParceiro[idx].jogosPorSerie.forEach((sp) => sp.jogos.forEach((m) => flat.push(m)));
    groups.forEach((g) => {
      const emCasa = flat.filter((m) => g.includes(m.home));
      if (emCasa.length > 1) {
        const ordenados = [...emCasa].sort((a, b) => getCount(a.home) - getCount(b.home));
        ordenados.slice(1).forEach((m) => {
          const antes = `${m.homeLabel} — ${m.awayLabel}`;
          const h = m.home, hl = m.homeLabel;
          m.home = m.away; m.homeLabel = m.awayLabel;
          m.away = h; m.awayLabel = hl;
          m.ajustado = true;
          ajustes.push({ jornada: idx + 1, antes, depois: `${m.homeLabel} — ${m.awayLabel}` });
        });
      }
    });
    flat.forEach((m) => { homeCount[m.home] = (homeCount[m.home] || 0) + 1; });
  }
  return { jornadas, ajustes };
}

// ---------------------------------------------------------------------------
// Estado inicial dos quadros — já nascem divididos pelas séries reais
// ---------------------------------------------------------------------------
function initialDraws(teamsLabeled) {
  const draws = {};
  COMPETICOES.forEach((comp) => {
    const compTeams = teamsLabeled.filter((t) => t.competicaoId === comp.id);
    if (comp.formatoDefault === "eliminatoria") {
      draws[comp.id] = compTeams.length >= 2
        ? { modo: "eliminatoria", bracket: buildBracket(compTeams.map((t) => teamLabel(t))) }
        : { modo: "eliminatoria", bracket: [] };
    } else if (comp.hasSeries) {
      const bySerie = {};
      compTeams.forEach((t) => {
        const s = t.serie || "A";
        (bySerie[s] = bySerie[s] || []).push(t);
      });
      const grupos = Object.keys(bySerie).sort().map((k) => bySerie[k]);
      draws[comp.id] = { modo: "grupos", grupos, calendario: buildCalendarioGrupos(comp.id, grupos) };
    } else {
      draws[comp.id] = { modo: "liga", liga: compTeams, calendario: buildCalendarioLiga(comp.id, compTeams) };
    }
  });
  return draws;
}

// ---------------------------------------------------------------------------
// Composição automática de uma prova — chamada sempre que há novas inscrições.
// Respeita o regulamento de cada prova:
//  • Taças (eliminatória): quadro provisório com todas as equipas inscritas;
//  • Provas sem séries / Ligas de Honra: liga única com todas as equipas;
//  • Provas com séries: a 1ª composição divide por proximidade geográfica
//    (equipas do mesmo clube em séries diferentes); inscrições seguintes entram
//    na série mais próxima com lugar, sem mexer no que o Gabinete já fixou.
// Mantém Fase 2 / Fase de Honra (draw.fases) tal como estão.
// ---------------------------------------------------------------------------
function comporProva(compId, teamsLabeled, drawAtual) {
  const comp = compById(compId);
  const compTeams = teamsLabeled.filter((t) => t.competicaoId === compId);
  const porId = Object.fromEntries(compTeams.map((t) => [t.id, t]));
  const extra = drawAtual && drawAtual.fases ? { fases: drawAtual.fases } : {};

  if (comp.formatoDefault === "eliminatoria") {
    const mesmas = drawAtual && drawAtual.modo === "eliminatoria" && drawAtual.equipasChave === compTeams.map((t) => t.id).sort().join("|");
    if (mesmas) return drawAtual;
    return {
      modo: "eliminatoria",
      provisorio: true,
      equipasChave: compTeams.map((t) => t.id).sort().join("|"),
      bracket: compTeams.length >= 2 ? buildBracket(compTeams.map((t) => teamLabel(t))) : [],
    };
  }

  if (!comp.hasSeries) {
    const anterior = drawAtual && drawAtual.modo === "liga" ? drawAtual.liga.filter((t) => porId[t.id]).map((t) => porId[t.id]) : [];
    const colocadas = new Set(anterior.map((t) => t.id));
    const liga = [...anterior, ...compTeams.filter((t) => !colocadas.has(t.id))];
    return { modo: "liga", liga, calendario: buildCalendarioLiga(compId, liga), ...extra };
  }

  // Prova com séries
  let grupos = drawAtual && drawAtual.modo === "grupos"
    ? drawAtual.grupos.map((g) => g.filter((t) => porId[t.id]).map((t) => porId[t.id]))
    : [];
  const colocadas = new Set(grupos.flatMap((g) => g.map((t) => t.id)));
  const porColocar = compTeams.filter((t) => !colocadas.has(t.id));

  if (porColocar.length > 0) {
    const info = (t) => ({ id: t.id, ...concelhoDoClube(clubeById(t.clubeId)) });
    if (colocadas.size === 0) {
      // O nº de séries é o do regulamento, mesmo que as primeiras inscrições sejam
      // poucas — senão a prova ficava para sempre com uma única série.
      const k = Math.max(1, comp.numSeries || 2);
      const ids = separarEquipasMesmoClube(geoGroupIds(porColocar.map(info), k), porId);
      while (ids.length < k) ids.push([]);
      grupos = ids.map((g) => g.map((id) => porId[id]));
    } else {
      const k = grupos.length;
      const total = compTeams.length;
      const cap = Math.ceil(total / k);
      porColocar.forEach((t) => {
        const pos = concelhoDoClube(clubeById(t.clubeId));
        const centro = (g) => {
          if (!g.length) return pos;
          const pts = g.map((x) => concelhoDoClube(clubeById(x.clubeId)));
          return { lat: pts.reduce((a, p) => a + p.lat, 0) / pts.length, lon: pts.reduce((a, p) => a + p.lon, 0) / pts.length };
        };
        const cands = grupos
          .map((g, gi) => ({ g, gi, semClube: !g.some((x) => x.clubeId === t.clubeId), cheia: g.length >= cap, d: g.length ? haversine(pos, centro(g)) : 1e9 }))
          .sort((a, b) => (b.semClube - a.semClube) || (a.cheia - b.cheia) || (a.d - b.d) || (a.g.length - b.g.length));
        grupos[cands[0].gi] = [...cands[0].g, t];
      });
    }
  }
  return { modo: "grupos", grupos, calendario: buildCalendarioGrupos(compId, grupos), ...extra };
}

// ---------------------------------------------------------------------------
// Resultados, classificações e alterações de jogos (lógica pura, testável)
// ---------------------------------------------------------------------------
// Cada jogo tem uma chave estável: prova | fase | casa>fora (em cada fase,
// cada par joga uma vez em casa de cada equipa, por isso a chave é única).
const chaveJogo = (compId, faseId, home, away) => `${compId}|${faseId}|${home}>${away}`;
const FASES_ID = { "Fase 1": "f1", "Fase 2": "f2", "Fase Honra": "honra" };

// Golos válidos: inteiros entre 0 e 99. Devolve null se não for válido.
function golosValidos(v) {
  if (v === "" || v === null || v === undefined) return null;
  const n = Number(v);
  return Number.isInteger(n) && n >= 0 && n <= 99 ? n : null;
}

// Alterações aprovadas → { chaveJogo: { tipo, data, hora, campo, adiado } } (a mais recente prevalece).
function ajustesDeJogos(alteracoes = []) {
  const out = {};
  alteracoes
    .filter((a) => a.estado === "aprovada")
    .sort((a, b) => (a.decididoEm || "").localeCompare(b.decididoEm || ""))
    .forEach((a) => {
      out[a.chave] = { tipo: a.tipo, data: a.novaData || null, hora: a.novaHora || null, campo: a.novoCampo || null, adiado: a.tipo === "adiamento" && !a.novaData, id: a.id };
    });
  return out;
}

// Classificação (3 pontos por vitória, 1 por empate). Desempate: diferença de golos,
// golos marcados, nome. NOTA: os critérios de desempate do regulamento (confronto
// direto, etc.) não são aplicados automaticamente — o Gabinete confirma-os.
function classificacao(jogos, resultados) {
  const tab = {};
  const linha = (id, label) => (tab[id] = tab[id] || { id, label, j: 0, v: 0, e: 0, d: 0, gm: 0, gs: 0, pts: 0 });
  jogos.forEach((m) => {
    const a = linha(m.home, m.homeLabel), b = linha(m.away, m.awayLabel);
    const r = resultados[m.key];
    const gc = r ? golosValidos(r.gc) : null, gf = r ? golosValidos(r.gf) : null;
    if (gc === null || gf === null) return;
    a.j++; b.j++; a.gm += gc; a.gs += gf; b.gm += gf; b.gs += gc;
    if (gc > gf) { a.v++; b.d++; a.pts += 3; }
    else if (gc < gf) { b.v++; a.d++; b.pts += 3; }
    else { a.e++; b.e++; a.pts++; b.pts++; }
  });
  return Object.values(tab)
    .map((t) => ({ ...t, dg: t.gm - t.gs }))
    .sort((x, y) => y.pts - x.pts || y.dg - x.dg || y.gm - x.gm || x.label.localeCompare(y.label, "pt"))
    .map((t, i) => ({ ...t, pos: i + 1 }));
}

// Todos os jogos de um calendário, agrupados por série (null = liga única), com chave.
function jogosPorSerieDoCalendario(compId, faseId, calendario) {
  const porSerie = {};
  ((calendario && calendario.jornadas) || []).forEach((j) => j.jogosPorSerie.forEach((sp) => {
    const k = sp.serie || "";
    (porSerie[k] = porSerie[k] || []).push(...sp.jogos.map((m) => ({ ...m, key: chaveJogo(compId, faseId, m.home, m.away), jornada: j.jornada })));
  }));
  return porSerie;
}

// Estado de um pedido de alteração: validações básicas antes de gravar.
const TIPOS_ALTERACAO = { data: "Alterar data/hora", campo: "Mudar de campo", adiamento: "Adiar (sem data nova)" };
function validarPedidoAlteracao(p) {
  const erros = [];
  if (!p.chave) erros.push("Escolha o jogo.");
  if (!TIPOS_ALTERACAO[p.tipo]) erros.push("Escolha o tipo de alteração.");
  if (p.tipo === "data" && !/^\d{4}-\d{2}-\d{2}$/.test(p.novaData || "")) erros.push("Indique a nova data.");
  if (p.novaHora && !/^([01]\d|2[0-3]):[0-5]\d$/.test(p.novaHora)) erros.push("A hora deve estar no formato HH:MM.");
  if (p.tipo === "campo" && !(p.novoCampo || "").trim()) erros.push("Indique o novo campo.");
  if (!(p.motivo || "").trim()) erros.push("Escreva o motivo do pedido.");
  return erros;
}

// ---------------------------------------------------------------------------
// Importação em massa (Excel) e modelos de email — lógica pura, testável
// ---------------------------------------------------------------------------
const normChave = (v) => stripAccents(String(v ?? "")).toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;

// Nomes aceites para cada coluna (sem acentos, minúsculas).
const COLUNAS_CLUBES = {
  clube: ["clube", "nome do clube", "nome", "club"],
  concelho: ["concelho", "municipio", "localidade"],
  email: ["email", "e mail", "correio eletronico", "mail"],
  morada: ["morada", "endereco", "sede"],
  campo: ["campo", "campo principal", "recinto", "recinto principal", "estadio"],
  campo2: ["campo secundario", "recinto secundario", "campo 2"],
};
const COLUNAS_EQUIPAS = {
  clube: ["clube", "nome do clube", "club"],
  prova: ["prova", "competicao", "escalao", "campeonato"],
  n: ["n", "numero", "n de equipas", "equipas", "quantidade", "qtd"],
  recinto: ["recinto", "campo", "campo de jogo"],
};

// Converte uma folha (matriz de células) em objetos com as chaves canónicas.
// Procura a linha de cabeçalho nas primeiras 5 linhas; devolve também as colunas em falta.
function folhaParaLinhas(matriz, colunas, obrigatorias) {
  const lista = Array.isArray(matriz) ? matriz : [];
  for (let h = 0; h < Math.min(5, lista.length); h++) {
    const cab = (lista[h] || []).map(normChave);
    const idx = {};
    Object.keys(colunas).forEach((k) => {
      const i = cab.findIndex((c) => colunas[k].includes(c));
      if (i >= 0) idx[k] = i;
    });
    if (obrigatorias.every((k) => k in idx)) {
      const linhas = [];
      for (let r = h + 1; r < lista.length; r++) {
        const row = lista[r] || [];
        if (row.every((c) => String(c ?? "").trim() === "")) continue;
        const o = { linha: r + 1 };
        Object.keys(idx).forEach((k) => { o[k] = String(row[idx[k]] ?? "").trim(); });
        linhas.push(o);
      }
      return { linhas, faltam: [] };
    }
  }
  return { linhas: [], faltam: obrigatorias };
}

function nomeCurtoProva(c) {
  return c.nome.replace(/^Camp\. Dist\. (da |de |do )?/, "").replace(/^Liga \w+ - /, "");
}

// ctx = { clubes, concelhos, competicoes, teams, perfis }
// Devolve o que vai acontecer, linha a linha, sem alterar nada.
function validarImportacao(entrada, ctx) {
  const concelhosPorNome = {};
  Object.entries(ctx.concelhos).forEach(([id, c]) => { concelhosPorNome[normChave(c.nome)] = id; });
  const provas = {};
  ctx.competicoes.forEach((c) => {
    [c.id, c.nome, nomeCurtoProva(c)].forEach((x) => { provas[normChave(x)] = c.id; });
  });
  const clubePorNome = {};
  ctx.clubes.forEach((c) => { clubePorNome[normChave(c.nome)] = c.id; });

  const clubes = [];
  const nomesNoFicheiro = new Set();
  (entrada.clubes || []).forEach((l) => {
    const erros = [], avisos = [];
    const nome = (l.clube || "").trim();
    const chave = normChave(nome);
    if (!nome) erros.push("Falta o nome do clube.");
    if (chave && nomesNoFicheiro.has(chave)) erros.push("Clube repetido no ficheiro.");
    if (chave) nomesNoFicheiro.add(chave);
    let concelhoId = null;
    if (l.concelho) {
      concelhoId = concelhosPorNome[normChave(l.concelho)] || null;
      if (!concelhoId) avisos.push(`Concelho "${l.concelho}" não existe — o clube fica sem concelho (acrescente-o na Configuração).`);
    }
    const existente = chave ? clubePorNome[chave] || null : null;
    const email = (l.email || "").trim();
    if (email && !EMAIL_RE.test(email)) avisos.push("Email inválido — o perfil não é criado.");
    const perfilOk = EMAIL_RE.test(email) && !!(l.morada || "").trim() && !!(l.campo || "").trim();
    if (!perfilOk && !erros.length) avisos.push("Perfil incompleto (email, morada e campo): o clube completa-o no portal.");
    if (existente && ctx.perfis[existente]) avisos.push("Clube já tem perfil — o perfil existente não é alterado.");
    clubes.push({
      linha: l.linha, nome, concelhoId, clubeId: existente,
      estado: erros.length ? "erro" : existente ? "existe" : "novo",
      erros, avisos,
      perfil: perfilOk && !(existente && ctx.perfis[existente])
        ? { email, morada: l.morada.trim(), campoPrincipal: l.campo.trim(), campoSecundario: (l.campo2 || "").trim(), equipPrincipal: "", equipSecundario: "", equipGR: "" }
        : null,
    });
  });
  const novosPorNome = {};
  clubes.filter((c) => c.estado !== "erro").forEach((c) => { novosPorNome[normChave(c.nome)] = c; });

  const jaTem = {}; // clube|prova -> equipas já existentes
  ctx.teams.forEach((t) => { const k = `${t.clubeId}|${t.competicaoId}`; jaTem[k] = (jaTem[k] || 0) + 1; });
  const pedido = {}; // clube|prova -> já pedidas neste ficheiro
  const equipas = [];
  (entrada.equipas || []).forEach((l) => {
    const erros = [], avisos = [];
    const chaveClube = normChave(l.clube);
    const noFicheiro = novosPorNome[chaveClube];
    const clubeId = clubePorNome[chaveClube] || null;
    if (!l.clube) erros.push("Falta o clube.");
    else if (!clubeId && !noFicheiro) erros.push(`Clube "${l.clube}" não existe (acrescente-o na folha Clubes).`);
    const compId = provas[normChave(l.prova)] || null;
    if (!l.prova) erros.push("Falta a prova."); else if (!compId) erros.push(`Prova "${l.prova}" desconhecida.`);
    let n = 1;
    if (l.n !== undefined && String(l.n).trim() !== "") {
      n = Number(String(l.n).replace(",", "."));
      if (!Number.isInteger(n) || n < 1 || n > 8) { erros.push("O número de equipas deve estar entre 1 e 8."); n = 0; }
    }
    let estado = "ok", aInscrever = n;
    if (!erros.length) {
      const k = `${clubeId || "novo:" + chaveClube}|${compId}`;
      const antes = (jaTem[k] || 0) + (pedido[k] || 0);
      if (antes >= n && (jaTem[k] || 0) > 0) { estado = "ignorada"; aInscrever = 0; avisos.push(`Já tem ${jaTem[k]} equipa(s) nesta prova — nada a fazer.`); }
      else if ((jaTem[k] || 0) > 0 && n > jaTem[k]) { aInscrever = n - jaTem[k]; avisos.push(`Já tem ${jaTem[k]}; entram mais ${aInscrever}.`); }
      pedido[k] = (pedido[k] || 0) + aInscrever;
    }
    equipas.push({ linha: l.linha, clubeNome: l.clube || "", clubeId, compId, n, aInscrever, recinto: (l.recinto || "").trim(), estado: erros.length ? "erro" : estado, erros, avisos });
  });
  const resumo = {
    clubesNovos: clubes.filter((c) => c.estado === "novo").length,
    perfis: clubes.filter((c) => c.perfil).length,
    equipas: equipas.filter((e) => e.estado === "ok").reduce((a, e) => a + e.aInscrever, 0),
    erros: clubes.filter((c) => c.estado === "erro").length + equipas.filter((e) => e.estado === "erro").length,
  };
  return { clubes, equipas, resumo };
}

// Referência do comprovativo (estável para a mesma inscrição do mesmo dia).
function referenciaInscricao(slug, clubeId, data = new Date()) {
  const d = data.toISOString().slice(0, 10).replace(/-/g, "");
  return `DP-${String(slug).toUpperCase()}-${String(clubeId).toUpperCase()}-${d}`;
}

// Modelos de email. Devolve { assunto, corpo }.
function modeloEmail(tipo, d) {
  const ass = d.assinatura || "Gabinete Técnico";
  const cab = d.nomeAssoc || "";
  if (tipo === "confirmacao") {
    const linhas = (d.equipas || []).map((e) => `  • ${e}`).join("\n") || "  (sem equipas inscritas)";
    return {
      assunto: `${cab} — confirmação de inscrição ${d.epoca || ""}`.trim(),
      corpo: `Exmos. Senhores do ${d.clube},\n\nConfirmamos a receção da inscrição do clube para a época ${d.epoca}, com as seguintes equipas:\n\n${linhas}\n\nReferência: ${d.referencia || "—"}\n\nCaso detetem algum erro, respondam a este email.\n\nCom os melhores cumprimentos,\n${ass}\n${cab}`,
    };
  }
  if (tipo === "prazo") {
    return {
      assunto: `${cab} — prazo de inscrições ${d.epoca || ""}`.trim(),
      corpo: `Exmos. Senhores,\n\nLembramos que o prazo para inscrição de equipas na época ${d.epoca} termina a ${d.prazo || "—"}.\n\nA inscrição faz-se na plataforma DistritalPro${d.link ? `: ${d.link}` : ""}.\nSe ainda não tiverem o código de acesso do clube, peçam-no respondendo a este email.\n\nCom os melhores cumprimentos,\n${ass}\n${cab}`,
    };
  }
  if (tipo === "calendario") {
    return {
      assunto: `${cab} — calendário publicado: ${d.prova || ""}`.trim(),
      corpo: `Exmos. Senhores,\n\nFoi publicado o calendário da prova ${d.prova}${d.link ? `, disponível em: ${d.link}` : ""}.\n\nPedimos que verifiquem as datas e os recintos dos jogos em casa. Qualquer pedido de alteração deve ser feito na plataforma.\n\nCom os melhores cumprimentos,\n${ass}\n${cab}`,
    };
  }
  if (tipo === "alteracao") {
    return {
      assunto: `${cab} — alteração de jogo ${d.decisao === "aprovada" ? "aprovada" : "recusada"}`.trim(),
      corpo: `Exmos. Senhores,\n\nO pedido de alteração do jogo ${d.jogo} (${d.prova}) foi ${d.decisao}.\n${d.detalhe ? `\n${d.detalhe}\n` : ""}${d.nota ? `\nNota do Gabinete: ${d.nota}\n` : ""}\nCom os melhores cumprimentos,\n${ass}\n${cab}`,
    };
  }
  return { assunto: cab, corpo: "" };
}

// Ligação mailto. Muitos browsers cortam ligações enormes: acima do limite, avisa-se.
const LIMITE_MAILTO = 1800;
function ligacaoMailto({ para = [], bcc = [], assunto = "", corpo = "" }) {
  const partes = [];
  if (bcc.length) partes.push("bcc=" + encodeURIComponent(bcc.join(",")));
  partes.push("subject=" + encodeURIComponent(assunto));
  partes.push("body=" + encodeURIComponent(corpo));
  const href = `mailto:${para.map(encodeURIComponent).join(",")}?${partes.join("&")}`;
  return { href, longo: href.length > LIMITE_MAILTO };
}

// ---------------------------------------------------------------------------
// Mudança de época
// ---------------------------------------------------------------------------
// "2026/2027" -> "2027/2028" (também aceita "2026/27").
function proximaEpoca(e) {
  const m = String(e || "").match(/^(\d{4})\s*\/\s*(\d{2}|\d{4})$/);
  if (!m) return "";
  const a = Number(m[1]) + 1;
  return m[2].length === 2 ? `${a}/${String(a + 1).slice(2)}` : `${a}/${a + 1}`;
}
// Equipas por clube e prova (sem as taças que se juntam sozinhas), para sugerir na época seguinte.
function equipasPorClube(teams, tacaObrigatoria = {}) {
  const auto = new Set(Object.values(tacaObrigatoria));
  const out = {};
  teams.forEach((t) => {
    if (auto.has(t.competicaoId)) return;
    out[t.clubeId] = out[t.clubeId] || {};
    out[t.clubeId][t.competicaoId] = (out[t.clubeId][t.competicaoId] || 0) + 1;
  });
  return out;
}

// ---------------------------------------------------------------------------
// Momentos (Sub-11 e Sub-13): resultados do 1.º momento e séries do 2.º momento por nível
// ---------------------------------------------------------------------------
const chaveResultado = (compId, casaId, foraId) => `${compId}|m1|${casaId}>${foraId}`;

// Todos os jogos possíveis do 1.º momento: cada par da mesma série, em casa de cada um.
function jogosDoMomento1(compId, draw) {
  const out = [];
  if (!draw || draw.modo !== "grupos") return out;
  draw.grupos.forEach((g, gi) => {
    g.forEach((a) => g.forEach((b) => {
      if (a.id !== b.id) out.push({ id: chaveResultado(compId, a.id, b.id), compId, serie: String.fromCharCode(65 + gi), casaId: a.id, foraId: b.id });
    }));
  });
  return out;
}

// Classificação de cada série do 1.º momento, só com resultados confirmados.
function classificacaoMomento1(compId, draw, resultados, teamsLabeled) {
  if (!draw || draw.modo !== "grupos") return [];
  const porId = Object.fromEntries(teamsLabeled.map((t) => [t.id, t]));
  const validos = {};
  Object.values(resultados || {}).forEach((r) => { if (r && r.compId === compId && r.estado === "confirmado") validos[r.id] = { gc: r.gc, gf: r.gf }; });
  return draw.grupos.map((g, gi) => {
    const jogos = [];
    g.forEach((a) => g.forEach((b) => {
      if (a.id === b.id) return;
      jogos.push({ home: a.id, away: b.id, homeLabel: porId[a.id] ? teamLabel(porId[a.id]) : a.id, awayLabel: porId[b.id] ? teamLabel(porId[b.id]) : b.id, key: chaveResultado(compId, a.id, b.id) });
    }));
    const linhas = classificacao(jogos, validos);
    // Equipas sem jogos também aparecem (no fim).
    g.forEach((t) => { if (!linhas.find((l) => l.id === t.id)) linhas.push({ id: t.id, label: porId[t.id] ? teamLabel(porId[t.id]) : t.id, j: 0, v: 0, e: 0, d: 0, gm: 0, gs: 0, dg: 0, pts: 0, pos: linhas.length + 1 }); });
    return { serie: String.fromCharCode(65 + gi), linhas: linhas.map((l) => ({ ...l, clubeId: porId[l.id] && porId[l.id].clubeId })) };
  });
}

// Ordena todas as equipas por nível: primeiro os 1.os de cada série, depois os 2.os…
// (desempate por pontos/jogo, diferença de golos/jogo, golos marcados/jogo). Sem jogos vão para o fim.
function rankingPorNivel(tabelas) {
  const todas = tabelas.flatMap((t) => t.linhas.map((l) => ({ ...l, serie: t.serie })));
  const r = (x, y) => (x.j ? x[y] / x.j : 0);
  return todas
    .map((l) => ({ ...l, ppj: r(l, "pts"), dgj: r(l, "dg"), gmj: r(l, "gm") }))
    .sort((a, b) => (!a.j - !b.j) || a.pos - b.pos || b.ppj - a.ppj || b.dgj - a.dgj || b.gmj - a.gmj || String(a.label).localeCompare(String(b.label), "pt"))
    .map((l, i) => ({ ...l, nivel: i + 1 }));
}

// Divide a lista ordenada em k séries seguidas (as melhores na 1.ª) e evita duas
// equipas do mesmo clube na mesma série, trocando com a equipa de nível mais próximo.
function seriesPorNivel(ranking, k) {
  const n = ranking.length;
  k = Math.max(1, Math.min(k, n || 1));
  const base = Math.floor(n / k), extra = n % k;
  const grupos = [];
  let i = 0;
  for (let g = 0; g < k; g++) { const tam = base + (g < extra ? 1 : 0); grupos.push(ranking.slice(i, i + tam)); i += tam; }
  const conflito = (g, t, ignorar) => g.some((x) => x !== ignorar && x.clubeId && x.clubeId === t.clubeId);
  for (let volta = 0; volta < 3; volta++) {
    for (let gi = 0; gi < grupos.length; gi++) {
      // sai a equipa de nível mais baixo do par repetido (percorre do fim para o início)
      for (let ti = grupos[gi].length - 1; ti >= 0; ti--) {
        const t = grupos[gi][ti];
        if (!conflito(grupos[gi], t, t)) continue;
        // candidatos noutras séries, do nível mais próximo
        let melhor = null;
        grupos.forEach((g2, gj) => {
          if (gj === gi) return;
          g2.forEach((u, uj) => {
            if (conflito(grupos[gi], u, t) || conflito(g2, t, u)) return;
            const d = Math.abs(u.nivel - t.nivel);
            if (!melhor || d < melhor.d) melhor = { gj, uj, d };
          });
        });
        if (melhor) { const u = grupos[melhor.gj][melhor.uj]; grupos[melhor.gj][melhor.uj] = t; grupos[gi][ti] = u; }
      }
    }
  }
  return grupos.map((g) => [...g].sort((a, b) => a.nivel - b.nivel));
}

const validarGolos = (v) => { const n = Number(v); return v !== "" && v !== null && Number.isInteger(n) && n >= 0 && n <= 99 ? n : null; };

// ---------------------------------------------------------------------------
// UI atoms
// ---------------------------------------------------------------------------
function TipoBadge({ tipo }) {
  const cores = {
    Seniores: [T.brandText, T.brandSoft],
    Formação: [T.gold, T.goldSoft],
    Feminino: [T.violet, T.violetSoft],
    Lazer: [T.blue, T.blueSoft],
  };
  const [cor, corSoft] = cores[tipo] || [T.text2, T.surface2];
  return (
    <span
      className="pf-body inline-flex items-center gap-1 rounded-full px-2.5 py-0.5 text-xs font-semibold"
      style={{ color: cor, backgroundColor: corSoft }}
    >
      {tipo}
    </span>
  );
}
function Avatar({ nome }) {
  return (
    <div
      className="pf-mono flex h-8 w-8 shrink-0 items-center justify-center rounded-full text-xs font-semibold"
      style={{ backgroundColor: T.panel, color: T.text }}
    >
      {sigla(nome)}
    </div>
  );
}

// Menu suspenso construído à mão (não usa <select> nativo do browser) —
// mais fiável dentro deste ambiente do que o menu nativo do sistema.
function Dropdown({ value, onChange, options, placeholder, style }) {
  const [open, setOpen] = useState(false);
  const ref = useRef(null);
  useEffect(() => {
    function aoClicarFora(e) {
      if (ref.current && !ref.current.contains(e.target)) setOpen(false);
    }
    document.addEventListener("mousedown", aoClicarFora);
    return () => document.removeEventListener("mousedown", aoClicarFora);
  }, []);
  const selecionada = options.find((o) => o.value === value);
  return (
    <div ref={ref} style={{ position: "relative", ...style }}>
      <button
        type="button"
        onClick={() => setOpen((v) => !v)}
        className="pf-body pf-focus flex w-full items-center justify-between rounded-md border px-3 py-2 text-sm"
        style={{ borderColor: T.line, color: selecionada ? T.text : T.text3, backgroundColor: T.surface2 }}
      >
        <span className="truncate">{selecionada ? selecionada.label : placeholder}</span>
        <span style={{ color: T.text3, marginLeft: 8 }}>▾</span>
      </button>
      {open && (
        <div
          className="pf-shadow"
          style={{ position: "absolute", top: "calc(100% + 4px)", left: 0, right: 0, zIndex: 40, maxHeight: 260, overflowY: "auto", borderRadius: 8, border: `1px solid ${T.line}`, backgroundColor: T.surface2 }}
        >
          {options.map((o) => (
            <button
              key={o.value}
              type="button"
              onClick={() => { onChange(o.value); setOpen(false); }}
              className="pf-body pf-focus block w-full px-3 py-2 text-left text-sm"
              style={{ color: T.text, backgroundColor: o.value === value ? T.brandSoft : "transparent" }}
            >
              {o.label}
            </button>
          ))}
          {options.length === 0 && <p className="pf-body px-3 py-2 text-sm" style={{ color: T.text3 }}>Sem opções.</p>}
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------------------
// Tab 1 — Inscrição
// ---------------------------------------------------------------------------
// ---------------------------------------------------------------------------
// Códigos de clube — gerados pela app, entregues pelo Gabinete ao email oficial
// do clube. Só o "hash" é guardado: o código em si só se vê no momento de gerar.
// ---------------------------------------------------------------------------
const ALFABETO_CODIGO = "ABCDEFGHJKMNPQRSTUVWXYZ23456789";
function gerarCodigo() {
  const bytes = new Uint8Array(10);
  crypto.getRandomValues(bytes);
  const c = Array.from(bytes, (b) => ALFABETO_CODIGO[b % ALFABETO_CODIGO.length]).join("");
  return `${c.slice(0, 5)}-${c.slice(5)}`;
}
const normCodigo = (s) => (s || "").toUpperCase().replace(/[^A-Z0-9]/g, "");
async function sha256Hex(texto) {
  const buf = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(texto));
  return Array.from(new Uint8Array(buf), (b) => b.toString(16).padStart(2, "0")).join("");
}
// Os códigos ficam guardados cifrados com uma chave derivada da palavra-passe do
// Gabinete: só quem entrou no Gabinete os consegue ver, a qualquer momento.
const b64 = (u8) => btoa(String.fromCharCode(...u8));
const deb64 = (t) => Uint8Array.from(atob(t), (c) => c.charCodeAt(0));
async function chaveDaSenha(senha) {
  const base = await crypto.subtle.importKey("raw", new TextEncoder().encode(senha), "PBKDF2", false, ["deriveKey"]);
  return crypto.subtle.deriveKey(
    { name: "PBKDF2", salt: new TextEncoder().encode(`${ASSOC.slug}|codigos`), iterations: 100000, hash: "SHA-256" },
    base, { name: "AES-GCM", length: 256 }, false, ["encrypt", "decrypt"]
  );
}
async function cifrarTexto(texto, senha) {
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const ct = new Uint8Array(await crypto.subtle.encrypt({ name: "AES-GCM", iv }, await chaveDaSenha(senha), new TextEncoder().encode(texto)));
  return `${b64(iv)}.${b64(ct)}`;
}
async function decifrarTexto(valor, senha) {
  try {
    const [iv, ct] = valor.split(".");
    const buf = await crypto.subtle.decrypt({ name: "AES-GCM", iv: deb64(iv) }, await chaveDaSenha(senha), deb64(ct));
    return new TextDecoder().decode(buf);
  } catch (e) {
    return null;
  }
}
async function hashCodigo(clubeId, codigo) {
  const data = new TextEncoder().encode(`${clubeId}|${normCodigo(codigo)}|distritalpro`);
  const buf = await crypto.subtle.digest("SHA-256", data);
  return Array.from(new Uint8Array(buf), (b) => b.toString(16).padStart(2, "0")).join("");
}
// true quando o código escrito corresponde ao do clube escolhido
// No Gabinete compara com os resumos já carregados; para os clubes pergunta ao
// servidor (que devolve também o perfil do clube, que não é público).
function useCodigoOk(clubeId, input, codigos, aoValidar) {
  const [ok, setOk] = useState(false);
  useEffect(() => {
    let vivo = true;
    setOk(false);
    if (!clubeId || normCodigo(input).length < 10) return;
    const esperado = codigos[clubeId];
    if (esperado) {
      hashCodigo(clubeId, input).then((h) => { if (vivo) setOk(h === esperado); });
      return () => { vivo = false; };
    }
    const t = setTimeout(async () => {
      try {
        const r = window.dp ? await window.dp.entrarClube(ASSOC.slug, clubeId, normCodigo(input)) : null;
        if (!vivo || !r || !r.ok) return;
        SESSAO_CLUBE.clubeId = clubeId;
        SESSAO_CLUBE.codigo = normCodigo(input);
        if (aoValidar) aoValidar(clubeId, r.perfil || null);
        setOk(true);
      } catch (e) { reportarErro("codigo", e); }
    }, 350);
    return () => { vivo = false; clearTimeout(t); };
  }, [clubeId, input, codigos]);
  return ok;
}
function CodigoClubeInput({ clubeId, value, onChange, ok, temCodigo }) {
  if (!clubeId) return null;
  if (!temCodigo) {
    return (
      <p className="pf-body mt-3 rounded-md px-3 py-2.5 text-sm" style={{ backgroundColor: T.goldSoft, color: T.gold }}>
        Este clube ainda não tem código. Peça-o ao Gabinete Técnico da {AC.sigla}{AC.emailGabinete ? ` (${AC.emailGabinete})` : ""}.
      </p>
    );
  }
  return (
    <div className="mt-3">
      <label className="pf-body block text-sm font-medium" style={{ color: T.text2 }}>Código do clube</label>
      <input
        value={value}
        onChange={(e) => onChange(e.target.value.toUpperCase())}
        placeholder="XXXXX-XXXXX"
        autoComplete="off"
        className="pf-mono pf-focus mt-1.5 w-full rounded-md border px-3 py-2 text-sm tracking-widest"
        style={{ borderColor: ok ? T.brand : T.line, color: T.text, backgroundColor: T.surface2 }}
      />
      <p className="pf-body mt-1 text-xs" style={{ color: ok ? T.brandText : T.text3 }}>
        {ok ? "Código validado." : `O código foi enviado pela ${AC.sigla} para o email oficial do clube.`}
      </p>
    </div>
  );
}

// Taça distrital obrigatória associada a cada campeonato (regulamento: "*").
const TACA_OBRIGATORIA = ASSOC.tacaObrigatoria;
const nomeCurto = (c) => c.nome.replace(/^Camp\. Dist\. (da |de |do )?/, "").replace(/^Liga \w+ - /, "");

function InscricaoForm({ clubeId, anterior, teamsLabeled, draws = {}, perfis = {}, onRegister, pedidosDesencontro = [], onAddPedido, onRemovePedido }) {
  const clubeNovo = false;
  const [qtds, setQtds] = useState({}); // { [compId]: nº de equipas }
  const codigoOk = true; // já validado no passo anterior
  const perfil = clubeId ? perfis[clubeId] : null;
  const recinto = perfil?.campoPrincipal || "";
  const [resultado, setResultado] = useState(null); // { clubeId, compIds }
  const [mostrarOutras, setMostrarOutras] = useState(false);
  const [mostrarDesenc, setMostrarDesenc] = useState(false);
  const [filtro, setFiltro] = useState("");
  const [enviando, setEnviando] = useState(false);
  const [erroEnvio, setErroEnvio] = useState("");

  const [pedEscalaoProprio, setPedEscalaoProprio] = useState("");
  const [pedClubeAlvo, setPedClubeAlvo] = useState("");
  const [pedEscalaoAlvo, setPedEscalaoAlvo] = useState("");
  const [pedMotivo, setPedMotivo] = useState("");

  const setQtd = (compId, delta) =>
    setQtds((prev) => ({ ...prev, [compId]: Math.max(0, Math.min(9, (prev[compId] || 0) + delta)) }));

  // Lista final de inscrições: o que o clube escolheu + as taças obrigatórias.
  const selecionadasBase = Object.entries(qtds).filter(([, n]) => n > 0);
  const selecionadas = useMemo(() => {
    const mapa = { ...qtds };
    Object.entries(qtds).forEach(([cid, n]) => {
      const taca = TACA_OBRIGATORIA[cid];
      if (n > 0 && taca && !(qtds[taca] > 0)) mapa[taca] = n;
    });
    return Object.entries(mapa).filter(([, n]) => n > 0);
  }, [qtds]);
  const totalEquipas = selecionadasBase.reduce((s, [, n]) => s + n, 0);
  const tacasAuto = selecionadas.filter(([cid]) => !(qtds[cid] > 0));

  const identidadeValidada = !!clubeId && codigoOk;
  const podeAdicionarPedido = identidadeValidada && pedEscalaoProprio && pedClubeAlvo && pedEscalaoAlvo && pedMotivo.trim();
  const adicionarPedido = () => {
    if (!podeAdicionarPedido) return;
    onAddPedido({ clubeId, escalaoProprio: pedEscalaoProprio, clubeAlvo: pedClubeAlvo, escalaoAlvo: pedEscalaoAlvo, motivo: pedMotivo.trim() });
    setPedEscalaoProprio(""); setPedClubeAlvo(""); setPedEscalaoAlvo(""); setPedMotivo("");
  };
  const meusPedidos = clubeId ? pedidosDesencontro.filter((p) => p.clubeId === clubeId) : [];

  const podeSubmeter = selecionadasBase.length > 0 && !!recinto.trim() && !!clubeId && codigoOk && !!perfil;

  const submit = () => {
    if (!podeSubmeter) return;
    let idFinal = clubeId;
    if (!clubeNovo) {
      const avisos = selecionadas
        .map(([compId, n]) => {
          const existentes = teamsLabeled.filter((t) => t.clubeId === idFinal && t.competicaoId === compId).length;
          return existentes > 0 ? `• ${compById(compId).nome}: já tem ${existentes} — ficaria com ${existentes + n}` : null;
        })
        .filter(Boolean);
      if (avisos.length > 0 && !window.confirm(`${clubeById(idFinal).nome} já tem equipas nestas provas:\n\n${avisos.join("\n")}\n\nAdicionar mesmo assim?`)) return;
    }
    setEnviando(true); setErroEnvio("");
    Promise.resolve(onRegister(idFinal, selecionadas, recinto.trim()))
      .then(() => {
        setResultado({ clubeId: idFinal, compIds: selecionadas.map(([c]) => c) });
        setQtds({});
        window.scrollTo?.({ top: 0, behavior: "smooth" });
      })
      .catch((e) => setErroEnvio("A inscrição não foi gravada: " + mensagemDoErro(e) + " Tente de novo."))
      .finally(() => setEnviando(false));
  };

  // Onde ficou cada equipa depois da composição automática.
  const colocacao = (cid, compId) => {
    const d = draws[compId];
    if (!d) return "inscrita";
    if (d.modo === "grupos") {
      const gi = d.grupos.findIndex((g) => g.some((t) => t.clubeId === cid));
      return gi >= 0 ? `Série ${String.fromCharCode(65 + gi)}` : "inscrita";
    }
    if (d.modo === "liga") return d.liga.some((t) => t.clubeId === cid) ? "Liga única" : "inscrita";
    if (d.modo === "eliminatoria") return "Quadro da taça (provisório)";
    return "inscrita";
  };

  const sugestao = anterior && anterior.equipas ? anterior.equipas[clubeId] : null;
  const passaFiltro = (c) => {
    const f = normChave(filtro);
    return !f || normChave(`${c.nome} ${c.escalao || ""}`).includes(f);
  };
  const campeonatos = (grupo) => COMPETICOES.filter((c) => c.grupo === grupo && c.formato !== "taça");
  const outras = COMPETICOES.filter((c) => c.formato === "taça");
  const blocos = [
    { nome: "Seniores", cor: T.brandText, lista: campeonatos("Masculino").filter((c) => c.tipo === "Seniores") },
    { nome: "Formação", cor: T.gold, lista: campeonatos("Masculino").filter((c) => c.tipo === "Formação") },
    { nome: "Futebol Feminino", cor: T.violet, lista: campeonatos("Feminino") },
    { nome: "Recreação e Lazer", cor: T.blue, lista: campeonatos("Recreação") },
  ].filter((b) => b.lista.length > 0);

  const Tile = ({ comp, cor }) => {
    const n = qtds[comp.id] || 0;
    const ativo = n > 0;
    return (
      <div
        className="rounded-xl border p-3 transition-colors"
        style={{ borderColor: ativo ? cor : T.line, backgroundColor: ativo ? T.brandSoft : T.surface }}
      >
        <button type="button" onClick={() => setQtd(comp.id, ativo ? -n : 1)} className="pf-focus block w-full text-left">
          <p className="pf-display text-sm font-semibold leading-tight" style={{ color: T.text }}>{nomeCurto(comp)}</p>
          <p className="pf-body mt-0.5 text-xs" style={{ color: T.text3 }}>
            {comp.escalao}{comp.obrigaTaca && TACA_OBRIGATORIA[comp.id] ? " · inclui a Taça" : ""}
          </p>
        </button>
        <div className="mt-2.5 flex items-center justify-between">
          <span className="pf-body text-[11px]" style={{ color: T.text3 }}>{teamsLabeled.filter((t) => t.competicaoId === comp.id).length} inscritas</span>
          <div className="flex items-center gap-2">
            <button type="button" aria-label={`Menos uma equipa em ${nomeCurto(comp)}`} onClick={() => setQtd(comp.id, -1)} disabled={!ativo} className="pf-focus flex h-8 w-8 items-center justify-center rounded-full text-lg disabled:opacity-30" style={{ backgroundColor: T.surface2, color: T.text }}>–</button>
            <span className="pf-mono w-5 text-center text-base font-semibold" style={{ color: ativo ? cor : T.text3 }}>{n}</span>
            <button type="button" aria-label={`Mais uma equipa em ${nomeCurto(comp)}`} onClick={() => setQtd(comp.id, 1)} className="pf-focus flex h-8 w-8 items-center justify-center rounded-full text-lg" style={{ backgroundColor: cor, color: "#FFFFFF" }}>+</button>
          </div>
        </div>
      </div>
    );
  };

  const campoStyle = { borderColor: T.line, color: T.text, backgroundColor: T.surface2 };

  return (
    <div className="space-y-6">
      {resultado && (
        <div role="status" className="relative overflow-hidden rounded-xl border p-5" style={{ borderColor: T.brand, backgroundColor: T.brandSoft }}>
          <Confete />
          <div className="relative flex items-start justify-between gap-3">
            <p className="pf-display flex items-center gap-2 text-base font-semibold" style={{ color: T.brandText }}>
              <CheckCircle2 size={18} aria-hidden="true" /> Golo! {clubeById(resultado.clubeId)?.nome} está inscrito!
            </p>
            <button onClick={() => setResultado(null)} className="pf-focus" aria-label="Fechar aviso" style={{ color: T.brandText }}><X size={16} aria-hidden="true" /></button>
          </div>
          <p className="pf-body relative mt-1 text-sm" style={{ color: T.text2 }}>As provas já se compuseram com a sua inscrição. As suas equipas ficaram assim:</p>
          <ul className="pf-body mt-3 space-y-1.5 text-sm" style={{ color: T.text }}>
            {resultado.compIds.map((cid) => (
              <li key={cid} className="flex items-center justify-between gap-3 rounded-md px-3 py-1.5" style={{ backgroundColor: T.surface }}>
                <span>{nomeCurto(compById(cid))}</span>
                <strong style={{ color: T.gold }}>{colocacao(resultado.clubeId, cid)}</strong>
              </li>
            ))}
          </ul>
          <p className="pf-body mt-3 text-xs" style={{ color: T.text3 }}>A composição pode ser ajustada pelo Gabinete Técnico até à publicação dos calendários.</p>
        </div>
      )}

      <div>
        <h2 className="pf-display text-lg font-semibold" style={{ color: T.text }}>Inscrição de equipas · {AC.epoca}</h2>
        <p className="pf-body mt-1 text-sm" style={{ color: T.text3 }}>Marque os escalões e quantas equipas tem em cada um. As provas compõem-se sozinhas.</p>
      </div>

      {/* Passo 2 */}
      <section>
        <h3 className="pf-display text-base font-semibold" style={{ color: T.text }}>Escalões e número de equipas</h3>
        <p className="pf-body mt-0.5 text-sm" style={{ color: T.text3 }}>Toque em + para cada equipa que o clube inscreve. Sem equipa num escalão? Deixe a 0.</p>
        <div className="mt-3 flex flex-wrap items-center gap-2">
          <label htmlFor="filtro-escalao" className="sr-only">Procurar escalão</label>
          <input id="filtro-escalao" type="search" value={filtro} onChange={(e) => setFiltro(e.target.value)} placeholder="Procurar escalão… (ex.: sub 15)" className="pf-body pf-focus min-w-0 flex-1 rounded-full border px-4 py-2 text-sm" style={{ borderColor: T.line, color: T.text, backgroundColor: T.surface2 }} />
          {sugestao && Object.keys(sugestao).length > 0 && (
            <button type="button" onClick={() => setQtds({ ...sugestao })} className="pf-body pf-focus rounded-full px-3 py-2 text-xs font-bold" style={{ backgroundColor: T.ink, color: "#FFFFFF" }}>↻ Repetir as equipas de {anterior.epoca}</button>
          )}
          <button type="button" onClick={() => setQtds(Object.fromEntries(campeonatos("Masculino").filter((c) => c.tipo === "Formação").map((c) => [c.id, 1])))} className="pf-body pf-focus rounded-full border px-3 py-2 text-xs font-semibold" style={{ borderColor: T.line, color: T.text2 }}>⚡ Toda a formação ×1</button>
          {totalEquipas > 0 && <button type="button" onClick={() => setQtds({})} className="pf-body pf-focus rounded-full border px-3 py-2 text-xs font-semibold" style={{ borderColor: T.line, color: T.text3 }}>Limpar</button>}
        </div>
        <div className="mt-3 space-y-5">
          {blocos.map((b) => ({ ...b, lista: b.lista.filter(passaFiltro) })).filter((b) => b.lista.length > 0).map((b) => (
            <div key={b.nome}>
              <p className="pf-display mb-2 text-sm font-semibold" style={{ color: b.cor }}>{b.nome}</p>
              <div className="grid gap-2.5 sm:grid-cols-2">
                {b.lista.map((c) => <React.Fragment key={c.id}>{Tile({ comp: c, cor: b.cor })}</React.Fragment>)}
              </div>
            </div>
          ))}
        </div>

        <button type="button" onClick={() => setMostrarOutras((v) => !v)} className="pf-body pf-focus mt-4 text-sm font-semibold" style={{ color: T.gold }}>
          {mostrarOutras ? "Esconder" : "Ver"} taças e ligas de honra (opcional)
        </button>
        {mostrarOutras && (
          <div className="mt-2.5 grid gap-2.5 sm:grid-cols-2">
            {outras.filter(passaFiltro).map((c) => <React.Fragment key={c.id}>{Tile({ comp: c, cor: T.gold })}</React.Fragment>)}
          </div>
        )}
      </section>

      {/* Passo 3 */}
      <section className="sticky bottom-3 z-10 rounded-xl border p-4 shadow-lg" style={{ borderColor: totalEquipas ? T.brand : T.line, backgroundColor: T.surface }}>
        <h3 className="pf-display text-base font-semibold" style={{ color: T.text }}>A tua equipa de inscrições</h3>
        {selecionadasBase.length === 0 ? (
          <p className="pf-body mt-2 text-sm" style={{ color: T.text3 }}>Ainda sem equipas marcadas — toca no + de um escalão para começar.</p>
        ) : (
          <>
            <p className="pf-body mt-2 text-sm" style={{ color: T.text }}>
              <strong>{totalEquipas}</strong> equipa{totalEquipas > 1 ? "s" : ""} em <strong>{selecionadasBase.length}</strong> escalão{selecionadasBase.length > 1 ? "ões" : ""}:{" "}
              {selecionadasBase.map(([id, n]) => `${nomeCurto(compById(id))} ×${n}`).join(", ")}
            </p>
            {tacasAuto.length > 0 && (
              <p className="pf-body mt-1.5 text-xs" style={{ color: T.gold }}>
                Taça obrigatória incluída automaticamente: {tacasAuto.map(([id]) => compById(id).nome).join(", ")}.
              </p>
            )}
          </>
        )}
        {erroEnvio && <p role="alert" className="pf-body mt-3 rounded-md px-3 py-2 text-sm" style={{ backgroundColor: T.dangerSoft, color: T.danger }}>{erroEnvio}</p>}
        <button onClick={submit} disabled={!podeSubmeter || enviando} className="pf-btn-brand pf-body pf-focus mt-4 w-full rounded-lg py-3 text-sm font-semibold disabled:cursor-not-allowed disabled:opacity-40" style={{ color: "#FFFFFF" }}>
          {enviando ? "A gravar…" : totalEquipas > 0 ? `Confirmar ${totalEquipas} equipa${totalEquipas > 1 ? "s" : ""} ⚽` : "Confirmar inscrição"}
        </button>
        {!podeSubmeter && (
          <p className="pf-body mt-2 text-xs" style={{ color: T.text3 }}>
            Falta: {[!clubeId && "clube", clubeId && !codigoOk && "código do clube", clubeId && codigoOk && !perfil && "registo do clube", selecionadasBase.length === 0 && "pelo menos uma equipa"].filter(Boolean).join(", ")}.
          </p>
        )}
      </section>

      {/* Desencontros — opcional */}
      <section className="rounded-xl border p-5" style={{ borderColor: T.line, backgroundColor: T.surface }}>
        <button type="button" onClick={() => setMostrarDesenc((v) => !v)} className="pf-focus flex w-full items-center justify-between text-left">
          <span className="pf-display text-base font-semibold" style={{ color: T.text }}>Precisa de desencontros? <span className="pf-body text-sm font-normal" style={{ color: T.text3 }}>(opcional)</span></span>
          <span style={{ color: T.text3 }}>{mostrarDesenc ? "▴" : "▾"}</span>
        </button>
        {mostrarDesenc && (
          <>
            <p className="pf-body mt-2 text-sm" style={{ color: T.text3 }}>
              Equipas que não podem jogar em casa na mesma jornada (mesmo campo, ou escalões que partilham dia/hora). Indique o motivo. Os casos do mesmo clube e do mesmo campo já são detetados automaticamente.
            </p>
            {!identidadeValidada ? (
              <p className="pf-body mt-3 text-sm" style={{ color: T.gold }}>Escolha primeiro o clube no passo 1.</p>
            ) : (
              <>
                <div className="mt-3 space-y-2">
                  <Dropdown value={pedEscalaoProprio} onChange={setPedEscalaoProprio} options={COMPETICOES.map((c) => ({ value: c.id, label: c.nome }))} placeholder="O meu escalão…" />
                  <Dropdown value={pedClubeAlvo} onChange={setPedClubeAlvo} options={[{ value: clubeId, label: "O meu próprio clube" }, ...CLUBES.filter((c) => c.id !== clubeId).map((c) => ({ value: c.id, label: c.nome }))]} placeholder="Desencontrar com o clube…" />
                  <Dropdown value={pedEscalaoAlvo} onChange={setPedEscalaoAlvo} options={COMPETICOES.map((c) => ({ value: c.id, label: c.nome }))} placeholder="O escalão desse clube…" />
                  <input value={pedMotivo} onChange={(e) => setPedMotivo(e.target.value)} placeholder="Motivo (ex.: mesmo campo, treinadores comuns)" className="pf-body pf-focus w-full rounded-md border px-3 py-2 text-sm" style={campoStyle} />
                </div>
                <button onClick={adicionarPedido} disabled={!podeAdicionarPedido} className="pf-body pf-focus mt-2.5 flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-semibold disabled:opacity-40" style={{ backgroundColor: T.ink, color: "#FFFFFF" }}>
                  <Plus size={13} /> Adicionar pedido
                </button>
              </>
            )}
            {meusPedidos.length > 0 && (
              <ul className="pf-body mt-4 space-y-1.5">
                {meusPedidos.map((p) => (
                  <li key={p.id} className="flex items-center justify-between gap-2 rounded-md px-3 py-2 text-sm" style={{ backgroundColor: T.goldSoft, color: T.gold }}>
                    <span>
                      <strong>{compById(p.escalaoProprio)?.nome}</strong> ↔ <strong>{clubeById(p.clubeAlvo)?.nome} · {compById(p.escalaoAlvo)?.nome}</strong>
                      <span className="pf-body block text-xs" style={{ opacity: 0.85 }}>{p.motivo}</span>
                    </span>
                    <button onClick={() => onRemovePedido(p.id)} className="pf-focus shrink-0" aria-label="Remover pedido" style={{ color: T.gold }}><X size={14} aria-hidden="true" /></button>
                  </li>
                ))}
              </ul>
            )}
          </>
        )}
      </section>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Registo do clube (obrigatório antes da primeira inscrição)
// ---------------------------------------------------------------------------
// ---------------------------------------------------------------------------
// Equipamentos — cada peça tem um padrão e 1 ou 2 cores, com pré-visualização
// ---------------------------------------------------------------------------
const PALETA = [
  ["Branco", "#FFFFFF"], ["Preto", "#111111"], ["Vermelho", "#D32F2F"], ["Grená", "#7A1F29"],
  ["Azul", "#1E4FA3"], ["Azul-claro", "#4FA3E0"], ["Verde", "#1E8E3E"], ["Amarelo", "#F2C200"],
  ["Laranja", "#F57C00"], ["Roxo", "#6A3FA0"], ["Castanho", "#7A4A21"], ["Cinzento", "#8A8A8A"], ["Rosa", "#E58BB0"],
];
const nomeCor = (hex) => (PALETA.find(([, h]) => h.toLowerCase() === (hex || "").toLowerCase()) || [hex])[0];
const PADROES = [
  { id: "liso", label: "Preenchida (1 cor)" },
  { id: "verticais", label: "Listas na vertical" },
  { id: "horizontais", label: "Listas na horizontal" },
  { id: "metade", label: "Metade / metade" },
];
const PECAS = [["camisola", "Camisola"], ["calcoes", "Calções"], ["meias", "Meias"]];
const pecaBranca = () => ({ padrao: "liso", cor1: "#FFFFFF", cor2: null });
const kitNovo = () => ({ camisola: pecaBranca(), calcoes: pecaBranca(), meias: pecaBranca() });
// aceita registos antigos em texto livre
const normKit = (k) => {
  const out = kitNovo();
  if (k && typeof k === "object") PECAS.forEach(([c]) => { if (k[c] && typeof k[c] === "object") out[c] = { ...pecaBranca(), ...k[c] }; });
  return out;
};
const descPeca = (v) =>
  v.padrao === "liso" ? `${nomeCor(v.cor1)}`
    : `${PADROES.find((x) => x.id === v.padrao)?.label.replace(" (1 cor)", "")} ${nomeCor(v.cor1)}/${nomeCor(v.cor2)}`;

function preenchimento(padrao, c1, c2, w, h) {
  const base = <rect width={w} height={h} fill={c1} />;
  if (padrao === "liso" || !c2) return base;
  if (padrao === "metade") return <>{base}<rect x={w / 2} width={w / 2} height={h} fill={c2} /></>;
  const n = 6;
  const bandas = [1, 3, 5].map((i) =>
    padrao === "verticais"
      ? <rect key={i} x={(i * w) / n} width={w / n} height={h} fill={c2} />
      : <rect key={i} y={(i * h) / n} width={w} height={h / n} fill={c2} />
  );
  return <>{base}{bandas}</>;
}
const FORMAS = {
  camisola: { vb: [100, 100], d: "M30 8 L10 20 L2 42 L18 48 L22 38 L22 94 L78 94 L78 38 L82 48 L98 42 L90 20 L70 8 Q50 22 30 8 Z" },
  calcoes: { vb: [100, 80], d: "M14 6 L86 6 L92 74 L56 74 L50 40 L44 74 L8 74 Z" },
  meias: { vb: [50, 100], d: "M14 4 L36 4 L36 58 L48 80 Q50 96 32 96 Q20 96 16 82 L14 58 Z" },
};
function PecaSvg({ tipo, valor, altura = 64 }) {
  const raw = React.useId();
  const id = "p" + raw.replace(/[^a-zA-Z0-9]/g, "");
  const { vb, d } = FORMAS[tipo];
  return (
    <svg viewBox={`0 0 ${vb[0]} ${vb[1]}`} height={altura} style={{ width: (altura * vb[0]) / vb[1] }} role="img" aria-label={`${tipo}: ${descPeca(valor)}`}>
      <defs><clipPath id={id}><path d={d} /></clipPath></defs>
      <g clipPath={`url(#${id})`}>{preenchimento(valor.padrao, valor.cor1, valor.cor2, vb[0], vb[1])}</g>
      <path d={d} fill="none" stroke="#00000066" strokeWidth="2" />
    </svg>
  );
}
function KitPreview({ kit, altura = 64 }) {
  const k = normKit(kit);
  return (
    <div className="flex items-end gap-2">
      {PECAS.map(([c]) => <PecaSvg key={c} tipo={c} valor={k[c]} altura={c === "camisola" ? altura : c === "calcoes" ? altura * 0.8 : altura} />)}
    </div>
  );
}
function KitResumo({ kit }) {
  const k = normKit(kit);
  return (
    <div>
      <KitPreview kit={k} altura={34} />
      <p className="pf-body mt-1 text-[11px]" style={{ color: T.text3 }}>{PECAS.map(([c, l]) => `${l}: ${descPeca(k[c])}`).join(" · ")}</p>
    </div>
  );
}
function CorPicker({ value, onChange, etiqueta }) {
  return (
    <div>
      <p className="pf-body text-xs" style={{ color: T.text3 }}>{etiqueta}</p>
      <div className="mt-1 flex flex-wrap items-center gap-1.5">
        {PALETA.map(([nome, hex]) => (
          <button key={hex} type="button" title={nome} aria-label={nome} onClick={() => onChange(hex)} className="pf-focus rounded-full"
            style={{ width: 24, height: 24, flexShrink: 0, backgroundColor: hex, border: `2px solid ${value && value.toLowerCase() === hex.toLowerCase() ? T.brand : T.line}`, boxShadow: value && value.toLowerCase() === hex.toLowerCase() ? `0 0 0 2px ${T.brandSoft}` : "none" }} />
        ))}
        <label className="pf-body flex cursor-pointer items-center gap-1 text-xs" style={{ color: T.text3 }} title="Escolher outra cor">
          <input type="color" value={value || "#FFFFFF"} onChange={(e) => onChange(e.target.value)} className="h-6 w-8 cursor-pointer rounded border-0 bg-transparent p-0" aria-label="Outra cor" /> outra
        </label>
      </div>
      <p className="pf-body mt-1 text-xs" style={{ color: T.text2 }}>{value ? nomeCor(value) : "—"}</p>
    </div>
  );
}
function PecaEditor({ titulo, tipo, valor, onChange }) {
  const dois = valor.padrao !== "liso";
  const setPadrao = (padrao) => onChange({ ...valor, padrao, cor2: padrao === "liso" ? null : valor.cor2 || (valor.cor1.toLowerCase() === "#1e4fa3" ? "#FFFFFF" : "#1E4FA3") });
  return (
    <div className="rounded-lg border p-3" style={{ borderColor: T.line, backgroundColor: T.surface }}>
      <div className="flex items-center justify-between">
        <p className="pf-display text-sm font-semibold" style={{ color: T.text }}>{titulo}</p>
        <PecaSvg tipo={tipo} valor={valor} altura={44} />
      </div>
      <div className="mt-2 flex flex-col gap-1" role="radiogroup" aria-label={`Disposição das cores — ${titulo}`}>
        {PADROES.map((pd) => {
          const ativo = valor.padrao === pd.id;
          return (
            <button key={pd.id} type="button" role="radio" aria-checked={ativo} onClick={() => setPadrao(pd.id)} className="pf-body pf-focus flex items-center gap-2 rounded-md border px-2 py-1.5 text-left text-xs"
              style={{ borderColor: ativo ? T.brand : T.line, backgroundColor: ativo ? T.brandSoft : "transparent", color: T.text }}>
              <svg width="22" height="22" viewBox="0 0 100 100" style={{ borderRadius: 4, border: `1px solid ${T.line}` }}>{preenchimento(pd.id, valor.cor1, valor.cor2 || "#1E4FA3", 100, 100)}</svg>
              {pd.label}
            </button>
          );
        })}
      </div>
      <div className="mt-3 space-y-2.5">
        <CorPicker etiqueta={dois ? "Cor 1" : "Cor"} value={valor.cor1} onChange={(c) => onChange({ ...valor, cor1: c })} />
        {dois && <CorPicker etiqueta="Cor 2" value={valor.cor2} onChange={(c) => onChange({ ...valor, cor2: c })} />}
      </div>
    </div>
  );
}
function KitEditor({ titulo, cor, valor, onChange }) {
  return (
    <div className="rounded-xl border p-4" style={{ borderColor: T.line, backgroundColor: T.surface2 }}>
      <div className="flex flex-wrap items-center justify-between gap-3">
        <p className="pf-display text-sm font-semibold" style={{ color: cor }}>{titulo}</p>
        <KitPreview kit={valor} altura={70} />
      </div>
      <div className="mt-3 grid gap-3 md:grid-cols-3">
        {PECAS.map(([c, l]) => <PecaEditor key={c} titulo={l} tipo={c} valor={valor[c]} onChange={(v) => onChange(c, v)} />)}
      </div>
    </div>
  );
}

const PERFIL_VAZIO = { email: "", morada: "", campoPrincipal: "", campoSecundario: "", equipPrincipal: kitNovo(), equipSecundario: kitNovo(), equipGR: kitNovo() };

const Campo = ({ label, children, hint }) => (
  <label className="block">
    <span className="pf-body block text-sm font-medium" style={{ color: T.text2 }}>{label}</span>
    {children}
    {hint && <span className="pf-body mt-1 block text-xs" style={{ color: T.text3 }}>{hint}</span>}
  </label>
);

function RegistoClubeForm({ clubeId, perfis, onSavePerfil, aoGuardar }) {
  const [erroGuardar, setErroGuardar] = useState("");
  const [consentimento, setConsentimento] = useState(!!(perfis[clubeId] && perfis[clubeId].consentimento));
  const codigoOk = true; // já validado no passo anterior
  const [f, setF] = useState(PERFIL_VAZIO);
  const [guardado, setGuardado] = useState(null);
  const [tentou, setTentou] = useState(false);

  useEffect(() => {
    const id = clubeId;
    setGuardado(null); setTentou(false);
    const p = perfis[id];
    setF(p ? { ...PERFIL_VAZIO, ...p, equipPrincipal: normKit(p.equipPrincipal), equipSecundario: normKit(p.equipSecundario), equipGR: normKit(p.equipGR) } : { ...PERFIL_VAZIO, equipPrincipal: kitNovo(), equipSecundario: kitNovo(), equipGR: kitNovo() });
  }, [clubeId]); // eslint-disable-line
  const set = (k, v) => setF((x) => ({ ...x, [k]: v }));
  const setKit = (kit, k, v) => setF((x) => ({ ...x, [kit]: { ...x[kit], [k]: v } }));

  const emailOk = /^\S+@\S+\.\S+$/.test(f.email.trim());
  const kitOk = (k) => PECAS.every(([c]) => k[c] && k[c].cor1 && (k[c].padrao === "liso" || (k[c].cor2 && k[c].cor2.toLowerCase() !== k[c].cor1.toLowerCase())));
  const erros = [
    !clubeId && "nome do clube",
    !codigoOk && "código do clube",
    !emailOk && "email válido",
    !f.morada.trim() && "morada",
    !f.campoPrincipal.trim() && "campo principal",
    !kitOk(f.equipPrincipal) && "equipamento principal",
    !kitOk(f.equipSecundario) && "equipamento secundário",
    !kitOk(f.equipGR) && "equipamento de guarda-redes",
    !consentimento && "confirmação da Política de Privacidade",
  ].filter(Boolean);

  const guardar = () => {
    setTentou(true);
    if (erros.length) return;
    const id = clubeId;
    setErroGuardar("");
    Promise.resolve(onSavePerfil(id, { ...f, consentimento: new Date().toISOString() }))
      .then(() => { setGuardado(id); aoGuardar && aoGuardar(); })
      .catch((e) => setErroGuardar("Os dados não foram gravados: " + mensagemDoErro(e)));
  };

  const campoStyle = { borderColor: T.line, color: T.text, backgroundColor: T.surface2 };
  const input = (k, ph, type = "text") => (
    <input type={type} value={f[k]} onChange={(e) => set(k, e.target.value)} placeholder={ph} className="pf-body pf-focus mt-1.5 w-full rounded-md border px-3 py-2 text-sm" style={campoStyle} />
  );
  return (
    <div className="space-y-6">
      {codigoOk && (
      <>
      <section className="space-y-4 rounded-xl border p-5" style={{ borderColor: T.line, backgroundColor: T.surface }}>
        <h3 className="pf-display text-base font-semibold" style={{ color: T.text }}>Contactos</h3>
        <Campo label="Email do clube *">{input("email", "geral@clube.pt", "email")}</Campo>
        <Campo label="Morada *">{input("morada", "Rua, código postal, localidade")}</Campo>
      </section>

      <section className="space-y-4 rounded-xl border p-5" style={{ borderColor: T.line, backgroundColor: T.surface }}>
        <h3 className="pf-display text-base font-semibold" style={{ color: T.text }}>Campos de jogo</h3>
        <Campo label="Campo principal *" hint="É onde as equipas jogam em casa e serve para detetar desencontros.">{input("campoPrincipal", "ex.: Parque Desportivo 1º de Maio, Pias")}</Campo>
        <Campo label="Campo secundário (se houver)">{input("campoSecundario", "ex.: Campo de treinos")}</Campo>
      </section>

      <section className="space-y-3 rounded-xl border p-5" style={{ borderColor: T.line, backgroundColor: T.surface }}>
        <h3 className="pf-display text-base font-semibold" style={{ color: T.text }}>Equipamentos</h3>
        <p className="pf-body text-sm" style={{ color: T.text3 }}>Para cada peça, escolha como são as cores (lisa, listas ou metade/metade) e 1 ou 2 cores. Camisola, calções e meias podem ser todos diferentes, ou todos brancos.</p>
        <KitEditor titulo="Equipamento principal" cor={T.brandText} valor={f.equipPrincipal} onChange={(c, v) => setKit("equipPrincipal", c, v)} />
        <KitEditor titulo="Equipamento secundário" cor={T.gold} valor={f.equipSecundario} onChange={(c, v) => setKit("equipSecundario", c, v)} />
        <KitEditor titulo="Guarda-redes" cor={T.blue} valor={f.equipGR} onChange={(c, v) => setKit("equipGR", c, v)} />
      </section>

      {tentou && erros.length > 0 && (
        <p className="pf-body rounded-md px-3 py-2 text-sm" style={{ backgroundColor: T.goldSoft, color: T.gold }}>Falta preencher: {erros.join(", ")}.</p>
      )}
      <label className="pf-body flex items-start gap-2 text-sm" style={{ color: T.text2 }}>
        <input type="checkbox" className="mt-1" checked={consentimento} onChange={(e) => setConsentimento(e.target.checked)} />
        <span>Confirmo que estes dados são do clube e que li a <button type="button" onClick={() => abrirPrivacidade()} className="pf-focus font-semibold underline" style={{ color: T.brandText }}>Política de Privacidade</button>.</span>
      </label>
      {erroGuardar && <p role="alert" className="pf-body rounded-md px-3 py-2 text-sm" style={{ backgroundColor: T.dangerSoft, color: T.danger }}>{erroGuardar}</p>}
      <button onClick={guardar} className="pf-btn-brand pf-body pf-focus w-full rounded-lg py-3 text-sm font-semibold" style={{ color: "#FFFFFF" }}>Guardar registo do clube</button>
      </>
      )}
    </div>
  );
}

// ---------------------------------------------------------------------------
// Portal do clube — um único separador: código → dados do clube → equipas
// ---------------------------------------------------------------------------
function PassosInscricao({ passo }) {
  const passos = ["O teu clube", "Dados do clube", "Equipas", "Feito!"];
  return (
    <ol aria-label="Passos da inscrição" className="flex items-center gap-1.5">
      {passos.map((nome, i) => {
        const n = i + 1, feito = n < passo, atual = n === passo;
        return (
          <li key={nome} aria-current={atual ? "step" : undefined} className="flex min-w-0 flex-1 flex-col gap-1">
            <span className="h-1.5 rounded-full" style={{ backgroundColor: feito || atual ? T.brand : T.line, opacity: atual ? 1 : feito ? 0.75 : 1 }} />
            <span className="pf-body truncate text-[11px] font-semibold" style={{ color: atual ? T.text : feito ? T.brandText : T.text3 }}>
              {feito ? "✓ " : `${n}. `}{nome}
            </span>
          </li>
        );
      })}
    </ol>
  );
}

function Confete() {
  const cores = [T.brand, T.gold, T.blue, T.violet, "#FFFFFF"];
  return (
    <div aria-hidden="true" className="pointer-events-none absolute inset-x-0 top-0 h-32 overflow-hidden">
      {Array.from({ length: 28 }, (_, i) => (
        <span key={i} className="pf-confete" style={{ left: `${(i * 37) % 100}%`, backgroundColor: cores[i % cores.length], animationDelay: `${(i % 7) * 0.12}s` }} />
      ))}
    </div>
  );
}

function PortalClubeTab({ perfis, codigos, comCodigo = [], onPerfilDoServidor, onSavePerfil, teamsLabeled, draws, onRegister, pedidosDesencontro, onAddPedido, onRemovePedido, alteracoes = [], onAddAlteracao, onExportarPDF, epocaAnterior }) {
  const [assocEmBreve, setAssocEmBreve] = useState(null);
  const [clubeId, setClubeId] = useState("");
  const [codigoInput, setCodigoInput] = useState("");
  const codigoOk = useCodigoOk(clubeId, codigoInput, codigos, onPerfilDoServidor);
  const [editarDados, setEditarDados] = useState(false);
  const perfil = clubeId ? perfis[clubeId] : null;
  const mostrarForm = codigoOk && (!perfil || editarDados);
  const jaInscrito = !!clubeId && teamsLabeled.some((t) => t.clubeId === clubeId);
  const passo = !codigoOk ? 1 : !perfil ? 2 : jaInscrito ? 4 : 3;
  const [mudarAssoc, setMudarAssoc] = useState(false);

  return (
    <div className="mx-auto max-w-3xl space-y-6">
      <div>
        <h2 className="pf-display text-xl font-semibold" style={{ color: T.text }}><span className="pf-bola" aria-hidden="true">⚽</span> Vamos inscrever o clube · {AC.epoca}</h2>
        <p className="pf-body mt-1 text-sm" style={{ color: T.text3 }}>Quatro passos rápidos: escolhe o clube, confirma os dados (só à primeira vez), marca as equipas e pronto — as séries compõem-se sozinhas.</p>
      </div>
      <PassosInscricao passo={passo} />

      {!mudarAssoc && !assocEmBreve && (
        <p className="pf-body text-sm" style={{ color: T.text3 }}>
          Associação: <strong style={{ color: T.text }}>{AC.nome}</strong>{" "}
          <button type="button" onClick={() => setMudarAssoc(true)} className="pf-focus underline" style={{ color: T.text2 }}>não é a minha</button>
        </p>
      )}
      <section hidden={!mudarAssoc && !assocEmBreve} className="rounded-xl border p-5" style={{ borderColor: T.line, backgroundColor: T.surface }}>
        <h3 className="pf-display text-base font-semibold" style={{ color: T.text }}>A sua associação</h3>
        <p className="pf-body mt-0.5 text-sm" style={{ color: T.text3 }}>Escolha a associação de futebol a que o clube pertence.</p>
        <Dropdown
          value={ASSOC.slug}
          onChange={(v) => {
            if (v === ASSOC.slug) { setAssocEmBreve(null); return; }
            if (!ASSOCIACOES[v].ativa) { setAssocEmBreve(ASSOCIACOES[v]); return; }
            try {
              const u = new URL(window.location.href);
              u.searchParams.set("a", v);
              u.searchParams.set("t", "registo");
              window.location.href = u.toString();
            } catch (e) { /* sem navegação */ }
          }}
          options={Object.values(ASSOCIACOES)
            .filter((a) => a.publica || a.slug === ASSOC.slug)
            .sort((x, y) => (y.ativa - x.ativa) || x.nome.localeCompare(y.nome))
            .map((a) => ({ value: a.slug, label: a.ativa ? a.nome : `${a.nome} — brevemente` }))}
          placeholder="Escolher a associação…"
          style={{ marginTop: 10 }}
        />
        {assocEmBreve && (
          <p className="pf-body mt-3 rounded-md px-3 py-2.5 text-sm" style={{ backgroundColor: T.goldSoft, color: T.gold }}>
            A {assocEmBreve.nome} ainda não ativou a plataforma DistritalPro. Contacte a sua associação para saber quando ficará disponível.
          </p>
        )}
      </section>

      <section className="rounded-xl border p-5" style={{ borderColor: T.line, backgroundColor: T.surface }}>
        <h3 className="pf-display text-base font-semibold" style={{ color: T.text }}>1 · O seu clube</h3>
        <Dropdown
          value={clubeId}
          onChange={(v) => { setClubeId(v); setCodigoInput(""); setEditarDados(false); }}
          options={CLUBES.map((c) => ({ value: c.id, label: c.nome }))}
          placeholder="Escolher o clube…"
          style={{ marginTop: 10 }}
        />
        <CodigoClubeInput clubeId={clubeId} value={codigoInput} onChange={setCodigoInput} ok={codigoOk} temCodigo={!!codigos[clubeId] || comCodigo.includes(clubeId)} />
        <p className="pf-body mt-3 text-xs" style={{ color: T.text3 }}>O clube não está na lista? Contacte o Gabinete Técnico.</p>
      </section>

      {codigoOk && (
        <>
          <section className="rounded-xl border p-5" style={{ borderColor: T.line, backgroundColor: T.surface }}>
            <div className="flex items-center justify-between gap-3">
              <h3 className="pf-display text-base font-semibold" style={{ color: T.text }}>
                2 · Dados do clube {perfil && <span className="pf-body ml-1 text-sm font-normal" style={{ color: T.brandText }}>✓ registado</span>}
              </h3>
              {perfil && (
                <button type="button" onClick={() => setEditarDados((v) => !v)} className="pf-body pf-focus text-xs font-semibold" style={{ color: T.gold }}>
                  {editarDados ? "Fechar" : "Ver / atualizar"}
                </button>
              )}
            </div>
            {!perfil && <p className="pf-body mt-1 text-sm" style={{ color: T.text3 }}>Faz-se uma vez. Depois já pode inscrever as equipas.</p>}
            {perfil && !editarDados && (
              <p className="pf-body mt-2 text-sm" style={{ color: T.text2 }}>
                {perfil.email} · Campo principal: <strong style={{ color: T.text }}>{perfil.campoPrincipal}</strong>
                {perfil.campoSecundario ? <> · secundário: <strong style={{ color: T.text }}>{perfil.campoSecundario}</strong></> : null}
              </p>
            )}
            {mostrarForm && (
              <div className="mt-4">
                <RegistoClubeForm clubeId={clubeId} perfis={perfis} onSavePerfil={onSavePerfil} aoGuardar={() => setEditarDados(false)} />
              </div>
            )}
          </section>

          {perfil ? (
            <div>
              <h3 className="pf-display mb-3 text-base font-semibold" style={{ color: T.text }}>3 · Equipas</h3>
              <InscricaoForm clubeId={clubeId} anterior={epocaAnterior} teamsLabeled={teamsLabeled} draws={draws} perfis={perfis} onRegister={onRegister} pedidosDesencontro={pedidosDesencontro} onAddPedido={onAddPedido} onRemovePedido={onRemovePedido} />
              {onExportarPDF && teamsLabeled.some((t) => t.clubeId === clubeId) && (
                <button type="button" onClick={() => onExportarPDF({ tipo: "comprovativo", clubeId })} className="pf-body pf-focus mt-3 flex items-center gap-1.5 rounded-md border px-3 py-2 text-sm font-semibold" style={{ borderColor: T.line, color: T.text2 }}>
                  <FileDown size={14} aria-hidden="true" /> Comprovativo de inscrição (PDF)
                </button>
              )}
            </div>
          ) : (
            <p className="pf-body rounded-md px-3 py-2 text-sm" style={{ backgroundColor: T.goldSoft, color: T.gold }}>Guarde primeiro os dados do clube para poder inscrever equipas.</p>
          )}
        </>
      )}
    </div>
  );
}

function ConfigAssociacaoTab({ cfg, onSaveCfg, onAddConcelho }) {
  const [f, setF] = useState({ idGabinete: AC.idGabinete || ASSOC.idGabinete || "", nome: AC.nome, sigla: AC.sigla, epoca: AC.epoca, slogan: AC.slogan || "", prazoInscricao: AC.prazoInscricao || "", emailGabinete: AC.emailGabinete || "", telefoneGabinete: AC.telefoneGabinete || "", linkResultados: AC.linkResultados || "" });
  const [pass, setPass] = useState("");
  const [guardado, setGuardado] = useState(false);
  const [cNome, setCNome] = useState("");
  const [cLat, setCLat] = useState("");
  const [cLon, setCLon] = useState("");
  const set = (k, v) => { setF((x) => ({ ...x, [k]: v })); setGuardado(false); };
  const campoStyle = { borderColor: T.line, color: T.text, backgroundColor: T.surface2 };
  const campo = (k, label, ph, type = "text") => (
    <Campo label={label}>
      <input type={type} value={f[k]} onChange={(e) => set(k, e.target.value)} placeholder={ph} className="pf-body pf-focus mt-1.5 w-full rounded-md border px-3 py-2 text-sm" style={campoStyle} />
    </Campo>
  );
  const idValido = /^[A-Za-z0-9._-]{3,40}$/.test((f.idGabinete || "").trim());
  const guardar = async () => {
    if ((pass && pass.length < 8) || !idValido) return;
    await onSaveCfg({ ...f, idGabinete: f.idGabinete.trim(), linkResultados: f.linkResultados.trim() || null }, pass);
    setPass(""); setGuardado(true);
  };
  const latOk = !isNaN(Number(cLat)) && cLat !== "" && Math.abs(Number(cLat)) <= 90;
  const lonOk = !isNaN(Number(cLon)) && cLon !== "" && Math.abs(Number(cLon)) <= 180;
  const concelhos = Object.entries(CONCELHOS).sort((a, b) => a[1].nome.localeCompare(b[1].nome));

  return (
    <div className="mx-auto max-w-3xl space-y-6">
      <div>
        <h2 className="pf-display text-lg font-semibold" style={{ color: T.text }}>Configuração da associação</h2>
        <p className="pf-body text-sm" style={{ color: T.text3 }}>
          Dados de <strong>{ASSOC.nome}</strong> (endereço <span className="pf-mono">?a={ASSOC.slug}</span>). Cada associação tem os seus dados, separados das outras.
        </p>
      </div>

      <section className="space-y-4 rounded-xl border p-5" style={{ borderColor: T.line, backgroundColor: T.surface }}>
        <h3 className="pf-display text-base font-semibold" style={{ color: T.text }}>Identidade e contactos</h3>
        {campo("nome", "Nome da associação", "Associação de Futebol de …")}
        <div className="grid gap-4 sm:grid-cols-2">
          {campo("sigla", "Sigla", "AF Beja")}
          {campo("epoca", "Época", "2026/2027")}
        </div>
        {campo("slogan", "Frase de apresentação", "A tua prova. O teu clube. O teu distrito.")}
        <div className="grid gap-4 sm:grid-cols-2">
          {campo("prazoInscricao", "Prazo das inscrições", "", "date")}
          {campo("telefoneGabinete", "Telefone do Gabinete", "000 000 000")}
        </div>
        {campo("emailGabinete", "Email do Gabinete", "gabinete@associacao.pt", "email")}
        {campo("linkResultados", "Ligação aos resultados (opcional)", "https://…")}
      </section>

      <section className="space-y-3 rounded-xl border p-5" style={{ borderColor: T.line, backgroundColor: T.surface }}>
        <h3 className="pf-display text-base font-semibold" style={{ color: T.text }}>Acesso do Gabinete</h3>
        <p className="pf-body text-sm" style={{ color: T.text2 }}>ID de acesso: <strong className="pf-mono" style={{ color: T.text }}>{f.idGabinete}</strong> <span style={{ color: T.text3 }}>(fixo; para o mudar, contacte a DistritalPro)</span></p>
        <p className="pf-body text-sm" style={{ color: T.text3 }}>Nova palavra-passe: deixe em branco para manter a atual. Mínimo 8 caracteres. É verificada e guardada no servidor.</p>
        <input type="password" value={pass} onChange={(e) => { setPass(e.target.value); setGuardado(false); }} placeholder="Nova palavra-passe" autoComplete="new-password" className="pf-body pf-focus w-full rounded-md border px-3 py-2 text-sm" style={campoStyle} />
        {pass && pass.length < 8 && <p className="pf-body text-xs" style={{ color: T.gold }}>Faltam {8 - pass.length} caracteres.</p>}
      </section>

      <button onClick={guardar} disabled={(!!pass && pass.length < 8) || !idValido} className="pf-btn-brand pf-body pf-focus w-full rounded-lg py-3 text-sm font-semibold disabled:opacity-40" style={{ color: "#FFFFFF" }}>
        {guardado ? "Guardado ✓" : "Guardar configuração"}
      </button>

      <section className="space-y-3 rounded-xl border p-5" style={{ borderColor: T.line, backgroundColor: T.surface }}>
        <h3 className="pf-display text-base font-semibold" style={{ color: T.text }}>Concelhos <span className="pf-body text-sm font-normal" style={{ color: T.text3 }}>({concelhos.length})</span></h3>
        <p className="pf-body text-sm" style={{ color: T.text3 }}>Servem para formar as séries por proximidade. Indique a sede do concelho e as suas coordenadas (no Google Maps, clique com o botão direito no local e copie a latitude e a longitude).</p>
        <div className="grid gap-2 sm:grid-cols-[1fr_110px_110px_auto]">
          <input value={cNome} onChange={(e) => setCNome(e.target.value)} placeholder="Concelho" className="pf-body pf-focus rounded-md border px-3 py-2 text-sm" style={campoStyle} />
          <input value={cLat} onChange={(e) => setCLat(e.target.value.replace(",", "."))} placeholder="Latitude" inputMode="decimal" className="pf-mono pf-focus rounded-md border px-3 py-2 text-sm" style={campoStyle} />
          <input value={cLon} onChange={(e) => setCLon(e.target.value.replace(",", "."))} placeholder="Longitude" inputMode="decimal" className="pf-mono pf-focus rounded-md border px-3 py-2 text-sm" style={campoStyle} />
          <button onClick={() => { onAddConcelho(cNome, cLat, cLon); setCNome(""); setCLat(""); setCLon(""); }} disabled={!cNome.trim() || !latOk || !lonOk} className="pf-body pf-focus rounded-md px-3 py-2 text-xs font-semibold disabled:opacity-40" style={{ backgroundColor: T.ink, color: "#FFFFFF" }}>Adicionar</button>
        </div>
        <div className="flex flex-wrap gap-1.5">
          {concelhos.map(([id, c]) => <span key={id} className="pf-body rounded-full px-2.5 py-1 text-xs" style={{ backgroundColor: T.surface2, color: T.text2 }}>{c.nome}</span>)}
          {concelhos.length === 0 && <span className="pf-body text-sm" style={{ color: T.text3 }}>Ainda sem concelhos.</span>}
        </div>
        <p className="pf-body text-xs" style={{ color: T.text3 }}>Os clubes são adicionados no separador "Códigos dos clubes".</p>
      </section>
    </div>
  );
}

function CodigosClubesTab({ perfis, codigos, codigosCif, senha, onGerar, onAddClube }) {
  const [visiveis, setVisiveis] = useState({});
  // Mostra sempre os códigos guardados (decifrados com a palavra-passe do Gabinete).
  useEffect(() => {
    let vivo = true;
    (async () => {
      const out = {};
      for (const [id, v] of Object.entries(codigosCif || {})) {
        const c = await decifrarTexto(v, senha);
        if (c) out[id] = c;
      }
      if (vivo) setVisiveis((prev) => ({ ...prev, ...out }));
    })();
    return () => { vivo = false; };
  }, [codigosCif, senha]);
  const [nome, setNome] = useState("");
  const [concelho, setConcelho] = useState("");
  const [, forcar] = useState(0);

  const gerar = async (ids) => {
    const novos = await onGerar(ids);
    setVisiveis((v) => ({ ...v, ...novos }));
  };
  const emFalta = CLUBES.filter((c) => !codigos[c.id]).map((c) => c.id);
  const exportar = () => {
    const rows = CLUBES.filter((c) => visiveis[c.id]).map((c) => ({ Clube: c.nome, Email: perfis[c.id]?.email || "", "Código": visiveis[c.id] }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), "Códigos");
    XLSX.writeFile(wb, `${slugFicheiro()}-Codigos-Clubes_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };
  const adicionar = async () => {
    if (!nome.trim()) return;
    const id = onAddClube(nome, concelho || null);
    setNome(""); setConcelho(""); forcar((x) => x + 1);
    await gerar([id]);
  };
  const nVisiveis = Object.keys(visiveis).length;

  return (
    <div className="space-y-4">
      <div>
        <h2 className="pf-display text-lg font-semibold" style={{ color: T.text }}>Códigos dos clubes</h2>
        <p className="pf-body text-sm" style={{ color: T.text3 }}>
          Cada clube precisa do seu código para se registar e inscrever equipas. Gere o código aqui e envie-o <strong>para o email oficial do clube</strong> (o que consta na FPF/AF).
          Os códigos ficam guardados e visíveis aqui sempre que entrar no Gabinete (estão cifrados com a palavra-passe do Gabinete). Se gerar um novo, o anterior deixa de funcionar.
        </p>
      </div>
      <div className="flex flex-wrap items-center gap-2">
        <button onClick={() => gerar(emFalta)} disabled={emFalta.length === 0} className="pf-btn-brand pf-body pf-focus rounded-md px-3 py-2 text-xs font-semibold disabled:opacity-40" style={{ color: "#FFFFFF" }}>
          Gerar códigos em falta ({emFalta.length})
        </button>
        <button onClick={exportar} disabled={nVisiveis === 0} className="pf-body pf-focus rounded-md border px-3 py-2 text-xs font-semibold disabled:opacity-40" style={{ borderColor: T.line, color: T.text2 }}>
          Exportar códigos (Excel)
        </button>
      </div>
      <div className="rounded-lg border p-3" style={{ borderColor: T.line, backgroundColor: T.surface }}>
        <p className="pf-body text-xs font-semibold" style={{ color: T.text2 }}>Adicionar clube que não está na lista</p>
        <div className="mt-2 grid gap-2 sm:grid-cols-[1fr_220px_auto]">
          <input value={nome} onChange={(e) => setNome(e.target.value)} placeholder="Nome do clube" className="pf-body pf-focus rounded-md border px-3 py-2 text-sm" style={{ borderColor: T.line, color: T.text, backgroundColor: T.surface2 }} />
          <Dropdown value={concelho} onChange={setConcelho} options={Object.entries(CONCELHOS).map(([id, c]) => ({ value: id, label: c.nome }))} placeholder="Concelho…" />
          <button onClick={adicionar} disabled={!nome.trim()} className="pf-body pf-focus rounded-md px-3 py-2 text-xs font-semibold disabled:opacity-40" style={{ backgroundColor: T.ink, color: "#FFFFFF" }}>Adicionar e gerar código</button>
        </div>
      </div>
      <div className="overflow-x-auto rounded-lg border" style={{ borderColor: T.line, backgroundColor: T.surface }}>
        <table className="pf-body w-full text-left text-sm" style={{ color: T.text }}>
          <thead className="text-xs" style={{ color: T.text3 }}>
            <tr><th className="px-3 py-2">Clube</th><th className="px-3 py-2">Código</th><th className="px-3 py-2">Registo</th><th className="px-3 py-2"><span className="sr-only">Ações</span></th></tr>
          </thead>
          <tbody>
            {CLUBES.map((c) => (
              <tr key={c.id} className="border-t" style={{ borderColor: T.lineSoft }}>
                <td className="px-3 py-2">{c.nome}</td>
                <td className="pf-mono px-3 py-2">
                  {visiveis[c.id] ? <strong style={{ color: T.gold }}>{visiveis[c.id]}</strong> : codigos[c.id] ? <span style={{ color: T.text3 }} title="Gerado antes de os códigos passarem a ficar guardados. Gere um novo para o ver.">emitido (gere novo para ver)</span> : <span style={{ color: T.text3 }}>—</span>}
                </td>
                <td className="px-3 py-2">{perfis[c.id] ? <span style={{ color: T.brandText }}>feito</span> : <span style={{ color: T.text3 }}>por fazer</span>}</td>
                <td className="px-3 py-2 text-right">
                  <button
                    onClick={() => { if (!codigos[c.id] || window.confirm(`Gerar um código novo para ${c.nome}? O anterior deixa de funcionar.`)) gerar([c.id]); }}
                    className="pf-body pf-focus rounded-md border px-2.5 py-1 text-xs font-semibold" style={{ borderColor: T.line, color: T.text2 }}
                  >
                    {codigos[c.id] ? "Gerar novo" : "Gerar"}
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function ClubesRegistadosTab({ perfis, teamsLabeled = [], onExportarPDF }) {
  const linhas = CLUBES.map((c) => ({ c, p: perfis[c.id] })).filter((x) => x.p);
  return (
    <div className="space-y-4">
      <div>
        <h2 className="pf-display text-lg font-semibold" style={{ color: T.text }}>Clubes registados</h2>
        <p className="pf-body text-sm" style={{ color: T.text3 }}>{linhas.length} de {CLUBES.length} clubes já fizeram o registo.</p>
      </div>
      <div role="region" aria-label="Tabela de clubes registados" tabIndex={0} className="overflow-x-auto rounded-lg border" style={{ borderColor: T.line, backgroundColor: T.surface }}>
        <table className="pf-body w-full text-left text-xs" style={{ color: T.text }}>
          <thead style={{ color: T.text3 }}>
            <tr>{["Clube", "Email", "Morada", "Campo principal", "Campo secundário", "Equip. principal", "Equip. secundário", "Guarda-redes", "Comprovativo"].map((h) => <th key={h} className="px-3 py-2 font-semibold">{h}</th>)}</tr>
          </thead>
          <tbody>
            {linhas.map(({ c, p }) => (
              <tr key={c.id} className="border-t" style={{ borderColor: T.lineSoft }}>
                <td className="px-3 py-2 font-semibold">{c.nome}</td>
                <td className="px-3 py-2">{p.email}</td>
                <td className="px-3 py-2">{p.morada}</td>
                <td className="px-3 py-2">{p.campoPrincipal}</td>
                <td className="px-3 py-2">{p.campoSecundario || "—"}</td>
                <td className="px-3 py-2 min-w-[190px]"><KitResumo kit={p.equipPrincipal} /></td>
                <td className="px-3 py-2 min-w-[190px]"><KitResumo kit={p.equipSecundario} /></td>
                <td className="px-3 py-2 min-w-[190px]"><KitResumo kit={p.equipGR} /></td>
                <td className="px-3 py-2">
                  {onExportarPDF && teamsLabeled.some((t) => t.clubeId === c.id)
                    ? <button type="button" onClick={() => onExportarPDF({ tipo: "comprovativo", clubeId: c.id })} aria-label={`Comprovativo de ${c.nome}`} className="pf-focus flex items-center gap-1 rounded border px-2 py-1" style={{ borderColor: T.line, color: T.text2 }}><FileDown size={12} aria-hidden="true" /> PDF</button>
                    : <span style={{ color: T.text3 }}>—</span>}
                </td>
              </tr>
            ))}
            {linhas.length === 0 && <tr><td colSpan={9} className="px-3 py-6 text-center" style={{ color: T.text3 }}>Ainda nenhum clube se registou.</td></tr>}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Tab 2 — Equipas inscritas
// ---------------------------------------------------------------------------
function EquipasTab({ teamsLabeled, onRemoveEquipa, onExportarPDF }) {
  const [filtroTipo, setFiltroTipo] = useState("Todos");
  const [filtroComp, setFiltroComp] = useState("Todas");
  const filtradas = teamsLabeled.filter((t) => {
    const comp = compById(t.competicaoId);
    if (filtroTipo !== "Todos" && comp.tipo !== filtroTipo) return false;
    if (filtroComp !== "Todas" && comp.id !== filtroComp) return false;
    return true;
  });
  const compOpcoes = COMPETICOES.filter((c) => filtroTipo === "Todos" || c.tipo === filtroTipo);
  const subtituloExport = filtroComp !== "Todas" ? compById(filtroComp).nome : filtroTipo !== "Todos" ? filtroTipo : "Equipas Inscritas";

  return (
    <div>
      <div className="flex flex-wrap items-center gap-3">
        <div className="flex items-center gap-1.5 pf-body text-sm font-semibold" style={{ color: T.text2 }}><Filter size={15} /> Filtrar</div>
        <select aria-label="Filtrar por tipo" value={filtroTipo} onChange={(e) => { setFiltroTipo(e.target.value); setFiltroComp("Todas"); }} className="pf-body pf-focus rounded-md border px-3 py-1.5 text-sm" style={{ borderColor: T.line, color: T.text, backgroundColor: T.surface2 }}>
          <option>Todos</option><option>Seniores</option><option>Formação</option><option>Feminino</option><option>Lazer</option>
        </select>
        <select aria-label="Filtrar por prova" value={filtroComp} onChange={(e) => setFiltroComp(e.target.value)} className="pf-body pf-focus rounded-md border px-3 py-1.5 text-sm" style={{ borderColor: T.line, color: T.text, backgroundColor: T.surface2 }}>
          <option value="Todas">Todas as provas</option>
          {compOpcoes.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
        </select>
        <div className="ml-auto flex items-center gap-2">
          <button onClick={() => exportarEquipasExcel(filtradas, subtituloExport)} className="pf-body pf-focus flex items-center gap-1.5 rounded-md border px-2.5 py-1.5 text-xs font-semibold" style={{ borderColor: T.line, color: T.text2 }}>
            <FileDown size={12} /> Excel
          </button>
          <button onClick={() => onExportarPDF({ tipo: "equipas", lista: filtradas, subtitulo: subtituloExport })} className="pf-body pf-focus flex items-center gap-1.5 rounded-md border px-2.5 py-1.5 text-xs font-semibold" style={{ borderColor: T.line, color: T.text2 }}>
            <FileDown size={12} /> PDF
          </button>
          <span className="pf-mono text-sm" style={{ color: T.text3 }}>
            {new Set(filtradas.map((t) => t.clubeId)).size} clube{new Set(filtradas.map((t) => t.clubeId)).size !== 1 ? "s" : ""} · {filtradas.length} equipa{filtradas.length !== 1 ? "s" : ""}
          </span>
        </div>
      </div>

      <div role="region" aria-label="Tabela de equipas inscritas" tabIndex={0} className="mt-4 overflow-x-auto rounded-lg border" style={{ borderColor: T.line }}>
        <table className="w-full text-left text-sm">
          <thead>
            <tr className="pf-body" style={{ backgroundColor: T.surface2, color: T.text2 }}>
              <th className="px-4 py-2.5 font-semibold">Clube</th>
              <th className="px-4 py-2.5 font-semibold">Concelho</th>
              <th className="px-4 py-2.5 font-semibold">Prova</th>
              <th className="px-4 py-2.5 font-semibold">Série</th>
              <th className="px-4 py-2.5 font-semibold">Tipo</th>
              <th className="px-4 py-2.5 font-semibold">Estado</th>
              <th className="px-4 py-2.5 font-semibold"><span className="sr-only">Ações</span></th>
            </tr>
          </thead>
          <tbody className="pf-body">
            {filtradas.length === 0 && (
              <tr><td colSpan={7} className="px-4 py-8 text-center" style={{ color: T.text3 }}>Sem equipas inscritas para este filtro.</td></tr>
            )}
            {filtradas.map((t, i) => {
              const clube = clubeById(t.clubeId);
              const comp = compById(t.competicaoId);
              return (
                <tr key={t.id} style={{ borderTop: `1px solid ${T.lineSoft}`, backgroundColor: i % 2 ? T.surface : "transparent" }}>
                  <td className="px-4 py-2.5">
                    <div className="flex items-center gap-2.5">
                      <Avatar nome={clube.nome} />
                      <span style={{ color: T.text }}>
                        {clube.nome}
                        {t.equipa && <span className="pf-mono ml-1.5 text-xs" style={{ color: T.text3 }}>"{t.equipa}"</span>}
                      </span>
                    </div>
                  </td>
                  <td className="pf-mono px-4 py-2.5" style={{ color: T.text3 }}>{CONCELHOS[clube.concelhoId]?.nome}</td>
                  <td className="px-4 py-2.5" style={{ color: T.text }}>{comp.nome}</td>
                  <td className="pf-mono px-4 py-2.5" style={{ color: T.text2 }}>{t.serie ?? "—"}</td>
                  <td className="px-4 py-2.5"><TipoBadge tipo={comp.tipo} /></td>
                  <td className="px-4 py-2.5">
                    <span className="inline-flex items-center gap-1 rounded-full px-2 py-0.5 text-xs font-semibold" style={{ color: T.brandText, backgroundColor: T.brandSoft }}>
                      <CheckCircle2 size={12} /> {t.estado}
                    </span>
                  </td>
                  <td className="px-4 py-2.5 text-right">
                    <button
                      onClick={() => { if (window.confirm(`Retirar ${teamLabel(t)} de ${comp.nome}?`)) onRemoveEquipa(t.id); }}
                      className="pf-focus rounded-md p-1.5"
                      style={{ color: T.danger }}
                      title="Retirar da competição" aria-label="Retirar da competição"
                    >
                      <X size={15} aria-hidden="true" />
                    </button>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Tab 3 — Quadros competitivos
// ---------------------------------------------------------------------------
function buildBracket(teamObjs) {
  const shuffled = shuffle(teamObjs);
  const rounds = [];
  const first = [];
  for (let i = 0; i < shuffled.length; i += 2) first.push({ a: shuffled[i], b: shuffled[i + 1] ?? null });
  rounds.push(first);
  let count = first.length, r = 1;
  while (count > 1) {
    const nextCount = Math.ceil(count / 2);
    const next = [];
    for (let i = 0; i < nextCount; i++) next.push({ a: `Vencedor J${r}.${2 * i + 1}`, b: 2 * i + 2 <= count ? `Vencedor J${r}.${2 * i + 2}` : null });
    rounds.push(next);
    count = nextCount; r++;
  }
  return rounds;
}
function roundLabel(index, total) {
  const fromEnd = total - index;
  if (fromEnd === 1) return "Final";
  if (fromEnd === 2) return "Meias-finais";
  if (fromEnd === 3) return "Quartos-de-final";
  return `Ronda ${index + 1}`;
}

// ---------------------------------------------------------------------------
// Tab — Zonas Geográficas: clubes agrupados por concelho, tal como nos mapas
// que a AF Beja usa para as competições. Serve de referência para o sorteio
// por proximidade e para confirmar/corrigir o concelho de cada clube.
// ---------------------------------------------------------------------------
function ZonasGeograficasTab({ teamsLabeled, onExportarPDF }) {
  const porConcelho = {};
  CLUBES.forEach((c) => {
    const key = c.concelhoId || "?";
    (porConcelho[key] = porConcelho[key] || []).push(c);
  });
  const concelhoIds = Object.keys(porConcelho).sort((a, b) => {
    const na = CONCELHOS[a]?.nome || "Sem concelho";
    const nb = CONCELHOS[b]?.nome || "Sem concelho";
    return na.localeCompare(nb);
  });
  const nProvasDoClube = (clubeId) => new Set(teamsLabeled.filter((t) => t.clubeId === clubeId).map((t) => t.competicaoId)).size;

  return (
    <div>
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="pf-display text-lg font-semibold" style={{ color: T.text }}>Zonas Geográficas</h2>
          <p className="pf-body mt-1 text-xs" style={{ color: T.text3 }}>
            Os {CLUBES.length} clubes agrupados por concelho — a mesma base que o sorteio por proximidade usa para formar as séries.
          </p>
        </div>
        <button onClick={() => onExportarPDF({ tipo: "zonas", porConcelho, concelhoIds })} className="pf-body pf-focus flex items-center gap-1.5 rounded-md border px-2.5 py-1.5 text-xs font-semibold" style={{ borderColor: T.line, color: T.text2 }}>
          <FileDown size={12} /> PDF
        </button>
      </div>

      <div className="mt-5 grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
        {concelhoIds.map((cid) => {
          const clubes = porConcelho[cid].slice().sort((a, b) => a.nome.localeCompare(b.nome));
          return (
            <div key={cid} className="rounded-lg border" style={{ borderColor: T.line, backgroundColor: T.surface }}>
              <div className="pf-display flex items-center justify-between rounded-t-lg px-4 py-2 text-sm font-semibold" style={{ backgroundColor: T.panel, color: T.text }}>
                <span className="flex items-center gap-1.5"><MapPin size={13} /> {CONCELHOS[cid]?.nome || "Sem concelho"}</span>
                <span className="pf-mono text-xs" style={{ color: T.text3 }}>{clubes.length}</span>
              </div>
              <ul className="pf-body divide-y text-sm" style={{ borderColor: T.lineSoft }}>
                {clubes.map((c) => (
                  <li key={c.id} className="flex items-center justify-between gap-2 px-4 py-2" style={{ color: T.text, borderColor: T.lineSoft }}>
                    <span className="flex items-center gap-2">
                      <Avatar nome={c.nome} />
                      {c.nome}
                    </span>
                    {nProvasDoClube(c.id) > 0 && <span className="pf-mono text-xs" style={{ color: T.text3 }}>{nProvasDoClube(c.id)} prova{nProvasDoClube(c.id) > 1 ? "s" : ""}</span>}
                  </li>
                ))}
              </ul>
            </div>
          );
        })}
      </div>
    </div>
  );
}

function QuadrosTab({ teamsLabeled, draws, onUpdateDraw, onRemoveEquipa, onExportarPDF, pedidosDesencontro = [] }) {
  const comps = COMPETICOES;
  const [compId, setCompId] = useState(comps[0].id);
  const comp = compById(compId);
  const draw = draws[compId];
  const [numGrupos, setNumGrupos] = useState(comp.numSeries || 2);
  const [addAlvo, setAddAlvo] = useState({}); // { [compId]: teamId escolhido no seletor de "adicionar equipa" }

  useEffect(() => {
    const c = compById(compId);
    setNumGrupos((draws[compId]?.grupos?.length) || c.numSeries || 2);
  }, [compId]); // eslint-disable-line

  const equipasDaComp = useMemo(
    () => teamsLabeled.filter((t) => t.competicaoId === compId).map((t) => ({ id: t.id, clubeId: t.clubeId, label: teamLabel(t), ...concelhoDoClube(clubeById(t.clubeId)) })),
    [teamsLabeled, compId]
  );
  const byId = useMemo(() => Object.fromEntries(equipasDaComp.map((t) => [t.id, t])), [equipasDaComp]);

  // Desencontros relevantes para esta prova — para se saber, ao sortear, quais
  // equipas têm de ficar separadas (mesmo dentro desta prova ou com outra).
  const desencontrosAuto = useMemo(
    () => autoDesencontroGroups(equipasDaComp, teamsLabeled, []),
    [equipasDaComp, teamsLabeled]
  );
  const desencontrosCruzados = useMemo(
    () => pedidosDesencontro.filter((p) => p.escalaoProprio === compId || p.escalaoAlvo === compId),
    [pedidosDesencontro, compId]
  );
  const temDesencontros = desencontrosAuto.length > 0 || desencontrosCruzados.length > 0;

  // equipas já inscritas nesta prova mas ainda não colocadas em nenhuma série/liga do quadro atual
  const colocadasIds = useMemo(() => {
    if (!draw) return new Set();
    if (draw.modo === "grupos") return new Set(draw.grupos.flatMap((g) => g.map((t) => t.id)));
    if (draw.modo === "liga") return new Set(draw.liga.map((t) => t.id));
    return new Set();
  }, [draw]);
  const naoColocadas = equipasDaComp.filter((t) => !colocadasIds.has(t.id));

  const [modo, setModo] = useState(draw?.modo || (comp.hasSeries ? "grupos" : "liga"));
  useEffect(() => setModo(draws[compId]?.modo || (compById(compId).hasSeries ? "grupos" : "liga")), [compId]); // eslint-disable-line

  const gerar = () => {
    if (modo === "grupos") {
      const idGroupsBrutos = geoGroupIds(equipasDaComp, Math.min(numGrupos, Math.max(1, equipasDaComp.length)));
      const idGroups = separarEquipasMesmoClube(idGroupsBrutos, byId);
      const grupos = idGroups.map((ids) => ids.map((id) => byId[id]));
      onUpdateDraw(compId, { modo: "grupos", grupos, calendario: buildCalendarioGrupos(compId, grupos.map((g) => g.map((t) => ({ id: t.id, clubeId: teamsLabeled.find((x) => x.id === t.id).clubeId, equipa: teamsLabeled.find((x) => x.id === t.id).equipa })))) });
    } else if (modo === "eliminatoria") {
      onUpdateDraw(compId, { modo: "eliminatoria", bracket: buildBracket(equipasDaComp.map((t) => t.label)) });
    } else {
      const liga = shuffle(equipasDaComp).map((t) => t.id);
      const ligaTeams = liga.map((id) => teamsLabeled.find((x) => x.id === id));
      onUpdateDraw(compId, { modo: "liga", liga: ligaTeams, calendario: buildCalendarioLiga(compId, ligaTeams) });
    }
  };

  // ---- Fase 2 / Fase Honra — colocação manual (por classificação final da Fase 1) ----
  const [numSeriesHonra, setNumSeriesHonra] = useState(comp.numSeries || 2);
  useEffect(() => {
    const c = compById(compId);
    setNumSeriesHonra(draws[compId]?.grupos?.length || c.numSeries || 2);
  }, [compId]); // eslint-disable-line

  const prepararFases = () => {
    const honraGrupos = Array.from({ length: Math.max(1, numSeriesHonra) }, () => []);
    onUpdateDraw(compId, { ...draw, fases: { numSeriesHonra, fase2: { grupos: [[]], calendario: null }, honra: { grupos: honraGrupos, calendario: null } } });
  };

  const recalcularFases = (fase2Grupos, honraGrupos) => {
    const startDate = nextSlotAfter(draw.calendario);
    const fase2Cal = fase2Grupos[0].length >= 2
      ? buildCalendarioGrupos(compId, fase2Grupos.map((g) => g.map((t) => ({ id: t.id, clubeId: t.clubeId, equipa: t.equipa }))), startDate)
      : null;
    const honraCal = honraGrupos.some((g) => g.length >= 2)
      ? buildCalendarioGrupos(compId, honraGrupos.map((g) => g.map((t) => ({ id: t.id, clubeId: t.clubeId, equipa: t.equipa }))), startDate)
      : null;
    onUpdateDraw(compId, { ...draw, fases: { numSeriesHonra, fase2: { grupos: fase2Grupos, calendario: fase2Cal }, honra: { grupos: honraGrupos, calendario: honraCal } } });
  };
  const adicionarEquipaFase2 = (teamId) => {
    const teamFull = teamsLabeled.find((t) => t.id === teamId);
    if (!teamFull) return;
    recalcularFases([[...draw.fases.fase2.grupos[0], teamFull]], draw.fases.honra.grupos);
  };
  const retirarEquipaFase2 = (teamId) => {
    recalcularFases([draw.fases.fase2.grupos[0].filter((t) => t.id !== teamId)], draw.fases.honra.grupos);
  };
  const adicionarEquipaHonra = (teamId, si) => {
    const teamFull = teamsLabeled.find((t) => t.id === teamId);
    if (!teamFull) return;
    recalcularFases(draw.fases.fase2.grupos, draw.fases.honra.grupos.map((g, i) => (i === si ? [...g, teamFull] : g)));
  };
  const retirarEquipaHonra = (teamId, si) => {
    recalcularFases(draw.fases.fase2.grupos, draw.fases.honra.grupos.map((g, i) => (i === si ? g.filter((t) => t.id !== teamId) : g)));
  };
  const colocadasFasesIds = useMemo(() => {
    if (!draw?.fases) return new Set();
    const ids = new Set(draw.fases.fase2.grupos[0].map((t) => t.id));
    draw.fases.honra.grupos.forEach((g) => g.forEach((t) => ids.add(t.id)));
    return ids;
  }, [draw]);
  const naoColocadasFases = equipasDaComp.filter((t) => !colocadasFasesIds.has(t.id));

  const moverEquipa = (teamId, deGrupo, paraGrupo) => {
    if (deGrupo === paraGrupo) return;
    const novoGrupos = draw.grupos.map((g) => [...g]);
    const team = novoGrupos[deGrupo].find((t) => t.id === teamId);
    novoGrupos[deGrupo] = novoGrupos[deGrupo].filter((t) => t.id !== teamId);
    novoGrupos[paraGrupo] = [...novoGrupos[paraGrupo], team];
    onUpdateDraw(compId, {
      ...draw,
      grupos: novoGrupos,
      calendario: buildCalendarioGrupos(compId, novoGrupos.map((g) => g.map((t) => ({ id: t.id, clubeId: teamsLabeled.find((x) => x.id === t.id).clubeId, equipa: teamsLabeled.find((x) => x.id === t.id).equipa })))),
    });
  };

  const retirarDoQuadro = (teamId, gi) => {
    if (draw.modo === "grupos") {
      const novoGrupos = draw.grupos.map((g) => [...g]);
      novoGrupos[gi] = novoGrupos[gi].filter((t) => t.id !== teamId);
      onUpdateDraw(compId, {
        ...draw,
        grupos: novoGrupos,
        calendario: buildCalendarioGrupos(compId, novoGrupos.map((g) => g.map((t) => ({ id: t.id, clubeId: teamsLabeled.find((x) => x.id === t.id).clubeId, equipa: teamsLabeled.find((x) => x.id === t.id).equipa })))),
      });
    } else if (draw.modo === "liga") {
      const liga = draw.liga.filter((t) => t.id !== teamId);
      onUpdateDraw(compId, { modo: "liga", liga, calendario: buildCalendarioLiga(compId, liga) });
    }
  };

  const adicionarAoQuadro = (teamId, gi) => {
    const teamFull = teamsLabeled.find((t) => t.id === teamId);
    if (!teamFull) return;
    if (draw.modo === "grupos") {
      const novoGrupos = draw.grupos.map((g) => [...g]);
      novoGrupos[gi] = [...novoGrupos[gi], teamFull];
      onUpdateDraw(compId, {
        ...draw,
        grupos: novoGrupos,
        calendario: buildCalendarioGrupos(compId, novoGrupos.map((g) => g.map((t) => ({ id: t.id, clubeId: teamsLabeled.find((x) => x.id === t.id).clubeId, equipa: teamsLabeled.find((x) => x.id === t.id).equipa })))),
      });
    } else if (draw.modo === "liga") {
      const liga = [...draw.liga, teamFull];
      onUpdateDraw(compId, { modo: "liga", liga, calendario: buildCalendarioLiga(compId, liga) });
    }
    setAddAlvo((prev) => ({ ...prev, [compId]: "" }));
  };

  return (
    <div>
      <div className="flex flex-wrap items-end gap-3">
        <div>
          <label className="pf-body block text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Prova</label>
          <select aria-label="Prova" value={compId} onChange={(e) => setCompId(e.target.value)} className="pf-body pf-focus mt-1 rounded-md border px-3 py-1.5 text-sm" style={{ borderColor: T.line, color: T.text, backgroundColor: T.surface2 }}>
            {comps.map((c) => <option key={c.id} value={c.id}>{c.nome} · {teamsLabeled.filter((t) => t.competicaoId === c.id).length} equipas</option>)}
          </select>
        </div>
        {draw && (draw.modo === "grupos" || draw.modo === "liga" || draw.modo === "eliminatoria") && (
          <div className="ml-auto flex gap-2">
            <button onClick={() => exportarQuadroExcel(comp, draw)} className="pf-body pf-focus flex items-center gap-1.5 rounded-md border px-2.5 py-1.5 text-xs font-semibold" style={{ borderColor: T.line, color: T.text2 }}>
              <FileDown size={12} /> Excel
            </button>
            <button onClick={() => onExportarPDF({ tipo: "quadro", comp, draw })} className="pf-body pf-focus flex items-center gap-1.5 rounded-md border px-2.5 py-1.5 text-xs font-semibold" style={{ borderColor: T.line, color: T.text2 }}>
              <FileDown size={12} /> PDF
            </button>
          </div>
        )}
      </div>
      <div className="mt-3 flex flex-wrap items-end gap-3">
        <div>
          <label className="pf-body block text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Formato</label>
          <div className="mt-1 flex overflow-hidden rounded-md border" style={{ borderColor: T.line }}>
            {[
              { id: "grupos", label: "Séries (proximidade)", icon: Rows3 },
              { id: "liga", label: "Liga única", icon: ListOrdered },
              { id: "eliminatoria", label: "Eliminatória direta", icon: Swords },
            ].map((m, i) => (
              <button key={m.id} onClick={() => setModo(m.id)} className="pf-body flex items-center gap-1.5 px-3 py-1.5 text-sm font-medium" style={{ borderLeft: i ? `1px solid ${T.line}` : "none", backgroundColor: modo === m.id ? T.brand : T.surface, color: modo === m.id ? "#FFFFFF" : T.text2 }}>
                <m.icon size={14} /> {m.label}
              </button>
            ))}
          </div>
        </div>
        {modo === "grupos" && (
          <div>
            <label className="pf-body block text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Nº de séries</label>
            <select aria-label="Número de séries" value={numGrupos} onChange={(e) => setNumGrupos(Number(e.target.value))} className="pf-body pf-focus mt-1 rounded-md border px-3 py-1.5 text-sm" style={{ borderColor: T.line, color: T.text, backgroundColor: T.surface2 }}>
              {[1, 2, 3, 4].map((n) => <option key={n} value={n}>{n} série{n > 1 ? "s" : ""}</option>)}
            </select>
          </div>
        )}
        <button onClick={gerar} disabled={equipasDaComp.length < 2} className="pf-body pf-focus flex items-center gap-1.5 rounded-md px-4 py-2 text-sm font-semibold disabled:cursor-not-allowed disabled:opacity-40" style={{ backgroundColor: T.ink, color: "#FFFFFF" }}>
          <Shuffle size={15} /> {modo === "grupos" ? "Sortear por proximidade" : "Gerar sorteio"}
        </button>
      </div>

      {modo === "grupos" && (
        <p className="pf-body mt-3 flex items-center gap-1.5 text-xs" style={{ color: T.text3 }}>
          <MapPin size={13} /> As séries já refletem a divisão oficial da {AC.sigla}; ao sortear de novo, os clubes são agrupados por proximidade geográfica (concelho), com ajuste manual disponível por equipa.
        </p>
      )}

      {temDesencontros && (
        <div className="mt-3 rounded-lg border p-4" style={{ borderColor: T.gold, backgroundColor: T.goldSoft }}>
          <h3 className="pf-body flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wide" style={{ color: T.gold }}>
            <ArrowLeftRight size={13} /> Desencontros a considerar neste sorteio
          </h3>
          <ul className="pf-body mt-2 space-y-1 text-sm" style={{ color: T.gold }}>
            {desencontrosAuto.map((g, i) => (
              <li key={"a" + i}>
                {g.map((id) => byId[id]?.label).join(" ↔ ")} <span className="text-xs opacity-80">(mesmo clube/recinto, dentro desta prova)</span>
              </li>
            ))}
            {desencontrosCruzados.map((p) => {
              const outraProva = p.escalaoProprio === compId ? p.escalaoAlvo : p.escalaoProprio;
              return (
                <li key={p.id}>
                  {clubeById(p.clubeId)?.nome} ↔ {clubeById(p.clubeAlvo)?.nome} <span className="text-xs opacity-80">({compById(outraProva)?.nome} · {p.motivo})</span>
                </li>
              );
            })}
          </ul>
          <p className="pf-body mt-2 text-xs" style={{ color: T.gold, opacity: 0.85 }}>
            O sorteio por proximidade não separa automaticamente estas equipas em séries diferentes — o calendário é que garante depois que nunca jogam em casa na mesma jornada.
          </p>
        </div>
      )}

      {equipasDaComp.length < 2 && <p className="pf-body mt-4 text-sm" style={{ color: T.text3 }}>São necessárias pelo menos 2 equipas inscritas nesta prova.</p>}

      {draw?.modo === "grupos" && draw.grupos && (
        <div className="mt-6 grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
          {draw.grupos.map((lista, gi) => (
            <div key={gi} className="rounded-lg border" style={{ borderColor: T.line, backgroundColor: T.surface }}>
              <div className="pf-display rounded-t-lg px-4 py-2 text-sm font-semibold" style={{ backgroundColor: T.panel, color: T.text }}>Série {String.fromCharCode(65 + gi)}</div>
              <ul className="pf-body divide-y" style={{ borderColor: T.lineSoft }}>
                {lista.map((t) => (
                  <li key={t.id} className="flex items-center justify-between gap-2 px-4 py-2 text-sm" style={{ color: T.text, borderColor: T.lineSoft }}>
                    <span>{teamLabel(teamsLabeled.find((x) => x.id === t.id))}</span>
                    <span className="flex items-center gap-1">
                      <select aria-label="Mover equipa para outra série" value={gi} onChange={(e) => moverEquipa(t.id, gi, Number(e.target.value))} className="pf-mono pf-focus rounded border px-1.5 py-0.5 text-xs" style={{ borderColor: T.line, color: T.text3, backgroundColor: T.surface2 }}>
                        {draw.grupos.map((_, oi) => <option key={oi} value={oi}>{String.fromCharCode(65 + oi)}</option>)}
                      </select>
                      <button onClick={() => retirarDoQuadro(t.id, gi)} className="pf-focus rounded p-1" style={{ color: T.danger }} title="Retirar do quadro" aria-label="Retirar do quadro">
                        <X size={13} aria-hidden="true" />
                      </button>
                    </span>
                  </li>
                ))}
                {lista.length === 0 && <li className="px-4 py-3 text-sm italic" style={{ color: T.text3 }}>Sem equipas</li>}
              </ul>
              {naoColocadas.length > 0 && (
                <div className="border-t p-2" style={{ borderColor: T.lineSoft }}>
                  <select
                    aria-label="Adicionar equipa à série"
                    value=""
                    onChange={(e) => e.target.value && adicionarAoQuadro(e.target.value, gi)}
                    className="pf-body pf-focus w-full rounded-md border px-2 py-1.5 text-xs"
                    style={{ borderColor: T.line, color: T.text2, backgroundColor: T.surface2 }}
                  >
                    <option value="">+ Adicionar equipa a esta série…</option>
                    {naoColocadas.map((t) => <option key={t.id} value={t.id}>{teamLabel(teamsLabeled.find((x) => x.id === t.id))}</option>)}
                  </select>
                </div>
              )}
            </div>
          ))}
        </div>
      )}

      {comp.hasFases && draw?.modo === "grupos" && draw.grupos && (
        <div className="mt-6 rounded-lg border p-4" style={{ borderColor: T.line, backgroundColor: T.surface }}>
          <h3 className="pf-display flex items-center gap-1.5 text-sm font-semibold" style={{ color: T.text }}>Fase 2 / Fase Honra</h3>
          <p className="pf-body mt-1 text-xs" style={{ color: T.text3 }}>
            Colocação manual, por classificação final da Fase 1 (a determinar pelo Gabinete Técnico) — não é sorteada.
          </p>
          <div className="mt-3 flex flex-wrap items-end gap-3">
            <div>
              <label className="pf-body block text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Nº séries na Fase Honra</label>
              <input type="number" min={1} max={6} value={numSeriesHonra} onChange={(e) => setNumSeriesHonra(Number(e.target.value))} className="pf-body pf-focus mt-1 w-24 rounded-md border px-2 py-1.5 text-sm" style={{ borderColor: T.line, color: T.text, backgroundColor: T.surface2 }} />
            </div>
            <button onClick={prepararFases} className="pf-body pf-focus flex items-center gap-1.5 rounded-md px-4 py-2 text-sm font-semibold" style={{ backgroundColor: T.ink, color: "#FFFFFF" }}>
              {draw.fases ? "Reiniciar (apaga colocação atual)" : "Preparar Fase 2 e Fase Honra"}
            </button>
          </div>

          {draw.fases && (
            <div className="mt-4 grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
              <div className="rounded-lg border" style={{ borderColor: T.line, backgroundColor: T.bg }}>
                <div className="pf-display rounded-t-lg px-4 py-2 text-sm font-semibold" style={{ backgroundColor: T.brandSoft, color: T.brandText }}>Fase 2</div>
                <ul className="pf-body divide-y text-sm" style={{ borderColor: T.lineSoft, color: T.text }}>
                  {draw.fases.fase2.grupos[0].map((t) => (
                    <li key={t.id} className="flex items-center justify-between gap-2 px-4 py-2">
                      <span>{teamLabel(t)}</span>
                      <button onClick={() => retirarEquipaFase2(t.id)} className="pf-focus" aria-label="Retirar equipa" style={{ color: T.danger }}><X size={13} aria-hidden="true" /></button>
                    </li>
                  ))}
                  {draw.fases.fase2.grupos[0].length === 0 && <li className="px-4 py-3 text-sm italic" style={{ color: T.text3 }}>Sem equipas</li>}
                </ul>
                {naoColocadasFases.length > 0 && (
                  <div className="border-t p-2" style={{ borderColor: T.lineSoft }}>
                    <select aria-label="Adicionar equipa à Fase 2" value="" onChange={(e) => e.target.value && adicionarEquipaFase2(e.target.value)} className="pf-body pf-focus w-full rounded-md border px-2 py-1.5 text-xs" style={{ borderColor: T.line, color: T.text2, backgroundColor: T.surface2 }}>
                      <option value="">+ Adicionar equipa…</option>
                      {naoColocadasFases.map((t) => <option key={t.id} value={t.id}>{teamLabel(teamsLabeled.find((x) => x.id === t.id))}</option>)}
                    </select>
                  </div>
                )}
              </div>
              {draw.fases.honra.grupos.map((g, gi) => (
                <div key={gi} className="rounded-lg border" style={{ borderColor: T.line, backgroundColor: T.bg }}>
                  <div className="pf-display rounded-t-lg px-4 py-2 text-sm font-semibold" style={{ backgroundColor: T.goldSoft, color: T.gold }}>Fase Honra {String.fromCharCode(65 + gi)}</div>
                  <ul className="pf-body divide-y text-sm" style={{ borderColor: T.lineSoft, color: T.text }}>
                    {g.map((t) => (
                      <li key={t.id} className="flex items-center justify-between gap-2 px-4 py-2">
                        <span>{teamLabel(t)}</span>
                        <button onClick={() => retirarEquipaHonra(t.id, gi)} className="pf-focus" aria-label="Retirar equipa" style={{ color: T.danger }}><X size={13} aria-hidden="true" /></button>
                      </li>
                    ))}
                    {g.length === 0 && <li className="px-4 py-3 text-sm italic" style={{ color: T.text3 }}>Sem equipas</li>}
                  </ul>
                  {naoColocadasFases.length > 0 && (
                    <div className="border-t p-2" style={{ borderColor: T.lineSoft }}>
                      <select aria-label="Adicionar equipa à Fase de Honra" value="" onChange={(e) => e.target.value && adicionarEquipaHonra(e.target.value, gi)} className="pf-body pf-focus w-full rounded-md border px-2 py-1.5 text-xs" style={{ borderColor: T.line, color: T.text2, backgroundColor: T.surface2 }}>
                        <option value="">+ Adicionar equipa…</option>
                        {naoColocadasFases.map((t) => <option key={t.id} value={t.id}>{teamLabel(teamsLabeled.find((x) => x.id === t.id))}</option>)}
                      </select>
                    </div>
                  )}
                </div>
              ))}
            </div>
          )}
        </div>
      )}

      {draw?.modo === "liga" && draw.liga && (
        <div className="mt-6 max-w-md overflow-hidden rounded-lg border" style={{ borderColor: T.line }}>
          <div className="pf-display px-4 py-2.5 text-sm font-semibold" style={{ backgroundColor: T.panel, color: T.text }}>Liga Única · {comp.nome}</div>
          <table className="w-full text-left text-sm">
            <thead><tr className="pf-body" style={{ backgroundColor: T.surface2, color: T.text2 }}><th className="w-16 px-4 py-2 font-semibold">Posição</th><th className="px-4 py-2 font-semibold">Clube</th><th className="px-2 py-2"><span className="sr-only">Ações</span></th></tr></thead>
            <tbody className="pf-body">
              {draw.liga.map((t, i) => (
                <tr key={t.id} style={{ borderTop: `1px solid ${T.lineSoft}`, backgroundColor: i % 2 ? T.surface : "transparent" }}>
                  <td className="pf-mono px-4 py-2" style={{ color: T.text3 }}>{i + 1}</td>
                  <td className="px-4 py-2" style={{ color: T.text }}>{teamLabel(t)}</td>
                  <td className="px-2 py-2 text-right">
                    <button onClick={() => retirarDoQuadro(t.id, 0)} className="pf-focus rounded p-1" style={{ color: T.danger }} title="Retirar do quadro" aria-label="Retirar do quadro">
                      <X size={13} aria-hidden="true" />
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
          {naoColocadas.length > 0 && (
            <div className="border-t p-2" style={{ borderColor: T.lineSoft }}>
              <select
                aria-label="Adicionar equipa ao quadro"
                value=""
                onChange={(e) => e.target.value && adicionarAoQuadro(e.target.value, 0)}
                className="pf-body pf-focus w-full rounded-md border px-2 py-1.5 text-xs"
                style={{ borderColor: T.line, color: T.text2, backgroundColor: T.surface2 }}
              >
                <option value="">+ Adicionar equipa à liga…</option>
                {naoColocadas.map((t) => <option key={t.id} value={t.id}>{teamLabel(teamsLabeled.find((x) => x.id === t.id))}</option>)}
              </select>
            </div>
          )}
        </div>
      )}

      {draw?.modo === "eliminatoria" && draw.bracket && (
        <div className="mt-6 flex gap-6 overflow-x-auto pb-2">
          {draw.bracket.map((ronda, ri) => (
            <div key={ri} className="flex min-w-[220px] flex-1 flex-col justify-around gap-4">
              <p className="pf-display text-center text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>{roundLabel(ri, draw.bracket.length)}</p>
              {ronda.map((jogo, ji) => (
                <div key={ji} className="rounded-lg border" style={{ borderColor: T.line, backgroundColor: T.surface }}>
                  <div className="pf-body flex items-center justify-between border-b px-3 py-2 text-sm" style={{ borderColor: T.lineSoft, color: T.text }}>
                    <span>{jogo.a}</span><span className="pf-mono text-xs" style={{ color: T.text3 }}>J{ri + 1}.{ji + 1}</span>
                  </div>
                  <div className="pf-body px-3 py-2 text-sm" style={{ color: jogo.b ? T.text : T.text3 }}>{jogo.b ?? "Isento (bye)"}</div>
                </div>
              ))}
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------------------
// Tab 4 — Calendário
// ---------------------------------------------------------------------------
// Resultados e alterações aprovadas, partilhados com as exportações (Excel/PDF) e com
// o calendário; atualizado pelo App a cada alteração.
const DADOS_JOGOS = { resultados: {}, ajustes: {} };

// Informação final de um jogo: data/hora/campo com alterações aprovadas aplicadas.
function infoDoJogo(compId, faseId, m, dataJornada, comp, teamsLabeled) {
  const chave = chaveJogo(compId, faseId, m.home, m.away);
  const aj = DADOS_JOGOS.ajustes[chave] || null;
  const res = DADOS_JOGOS.resultados[chave] || null;
  const recinto = recintoDaEquipa(m.home, teamsLabeled);
  return {
    chave, aj, res,
    data: aj && aj.data ? new Date(aj.data + "T00:00:00") : dataJornada,
    hora: (aj && aj.hora) || comp.hora,
    campo: (aj && aj.campo) || recinto,
    adiado: !!(aj && aj.adiado),
    alterado: !!aj,
  };
}

// Caixa para o Gabinete escrever o resultado de um jogo (grava ao sair do campo).
function ResultadoInput({ chave, descricao, valor, onSet, nomeCasa, nomeFora }) {
  const [gc, setGc] = useState(valor ? String(valor.gc) : "");
  const [gf, setGf] = useState(valor ? String(valor.gf) : "");
  useEffect(() => { setGc(valor ? String(valor.gc) : ""); setGf(valor ? String(valor.gf) : ""); }, [valor && valor.gc, valor && valor.gf]);
  const confirmar = () => {
    if (gc === "" && gf === "") { if (valor) onSet(chave, null, null, descricao); return; }
    const a = golosValidos(gc), b = golosValidos(gf);
    if (a !== null && b !== null && (!valor || valor.gc !== a || valor.gf !== b)) onSet(chave, a, b, descricao);
  };
  const incompleto = (gc === "") !== (gf === "") || (gc !== "" && golosValidos(gc) === null) || (gf !== "" && golosValidos(gf) === null);
  const estilo = { borderColor: incompleto ? T.danger : T.line, color: T.text, backgroundColor: T.surface2, width: 44 };
  const tecla = (e) => { if (e.key === "Enter") e.currentTarget.blur(); };
  return (
    <span className="mt-0.5 flex items-center gap-1">
      <input type="number" inputMode="numeric" min={0} max={99} aria-label={`Golos de ${nomeCasa}`} value={gc} onChange={(e) => setGc(e.target.value)} onBlur={confirmar} onKeyDown={tecla} className="pf-mono pf-focus rounded border px-1 py-0.5 text-center text-xs" style={estilo} />
      <span style={{ color: T.text3 }} aria-hidden="true">–</span>
      <input type="number" inputMode="numeric" min={0} max={99} aria-label={`Golos de ${nomeFora}`} value={gf} onChange={(e) => setGf(e.target.value)} onBlur={confirmar} onKeyDown={tecla} className="pf-mono pf-focus rounded border px-1 py-0.5 text-center text-xs" style={estilo} />
      {incompleto && <span className="pf-body text-[11px]" style={{ color: T.danger }}>Preencha os dois (0–99)</span>}
    </span>
  );
}

// Classificação de cada série (ou da liga única), calculada a partir dos resultados.
function ClassificacaoPanel({ comp, faseId, faseNome, calendario, onExportarPDF, modoPublico }) {
  const porSerie = useMemo(() => jogosPorSerieDoCalendario(comp.id, faseId, calendario), [comp.id, faseId, calendario]);
  const tabelas = Object.keys(porSerie).sort().map((serie) => ({ serie, linhas: classificacao(porSerie[serie], DADOS_JOGOS.resultados) }));
  const jogados = tabelas.reduce((n, t) => n + t.linhas.reduce((a, l) => a + l.j, 0), 0) / 2;
  if (!jogados) {
    return modoPublico ? null : (
      <p className="pf-body rounded-lg border p-3 text-xs" style={{ borderColor: T.line, color: T.text3 }}>
        A classificação aparece aqui assim que escrever o primeiro resultado (campos por baixo de cada jogo).
      </p>
    );
  }
  const col = (txt, w) => <th scope="col" className="px-2 py-1.5 text-right font-semibold" style={{ width: w }}>{txt}</th>;
  return (
    <section aria-label={`Classificação — ${comp.nome}`} className="space-y-3">
      <div className="flex items-center justify-between gap-2">
        <h2 className="pf-display text-base font-semibold" style={{ color: T.text }}>Classificação</h2>
        {onExportarPDF && (
          <button type="button" onClick={() => onExportarPDF({ tipo: "classificacao", comp, faseNome, tabelas })} className="pf-body pf-focus flex items-center gap-1.5 rounded-md border px-2.5 py-1 text-xs font-semibold" style={{ borderColor: T.line, color: T.text2 }}>
            <FileDown size={12} aria-hidden="true" /> PDF
          </button>
        )}
      </div>
      {tabelas.map(({ serie, linhas }) => (
        <div key={serie || "u"} role="region" aria-label={serie ? `Classificação da série ${serie}` : "Classificação"} tabIndex={0} className="overflow-x-auto rounded-lg border" style={{ borderColor: T.line, backgroundColor: T.surface }}>
          {serie && <p className="pf-body px-3 pt-2 text-xs font-semibold uppercase tracking-wide" style={{ color: T.text3 }}>Série {serie}</p>}
          <table className="pf-body w-full text-xs" style={{ color: T.text }}>
            <thead style={{ color: T.text3 }}>
              <tr><th scope="col" className="px-2 py-1.5 text-left font-semibold">#</th><th scope="col" className="px-2 py-1.5 text-left font-semibold">Equipa</th>{col("J", 28)}{col("V", 28)}{col("E", 28)}{col("D", 28)}{col("GM", 32)}{col("GS", 32)}{col("DG", 34)}{col("Pts", 36)}</tr>
            </thead>
            <tbody>
              {linhas.map((l) => (
                <tr key={l.id} style={{ borderTop: `1px solid ${T.lineSoft}` }}>
                  <td className="pf-mono px-2 py-1.5" style={{ color: T.text3 }}>{l.pos}</td>
                  <td className="px-2 py-1.5">{l.label}</td>
                  {[l.j, l.v, l.e, l.d, l.gm, l.gs, l.dg].map((v, i) => <td key={i} className="pf-mono px-2 py-1.5 text-right">{v}</td>)}
                  <td className="pf-mono px-2 py-1.5 text-right font-semibold">{l.pts}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      ))}
      <p className="pf-body text-[11px]" style={{ color: T.text3 }}>3 pontos por vitória, 1 por empate. Desempate automático por diferença de golos e golos marcados; confirme os restantes critérios do regulamento.</p>
    </section>
  );
}

const abrirPrivacidade = () => { try { window.dispatchEvent(new CustomEvent("dp-privacidade")); } catch (e) { /* ignorar */ } };

function PoliticaPrivacidade({ onFechar }) {
  const h = "pf-display mt-5 text-base";
  const p = "pf-body mt-1.5 text-sm";
  return (
    <div className="fixed inset-0 z-50 flex items-start justify-center overflow-y-auto p-4 sm:p-8" style={{ backgroundColor: "rgba(22,10,13,.55)" }} onMouseDown={(e) => { if (e.target === e.currentTarget) onFechar(); }}>
      <div role="dialog" aria-modal="true" aria-labelledby="priv-titulo" className="w-full max-w-2xl rounded-3xl p-6 sm:p-8" style={{ backgroundColor: T.surface, color: T.text2 }} onKeyDown={(e) => e.key === "Escape" && onFechar()}>
        <div className="flex items-start justify-between gap-3">
          <h2 id="priv-titulo" className="pf-display text-xl" style={{ color: T.text }}>Política de Privacidade</h2>
          <button type="button" autoFocus onClick={onFechar} className="pf-focus rounded-full p-1" aria-label="Fechar" style={{ color: T.text3 }}><X size={18} aria-hidden="true" /></button>
        </div>
        <p className={p}>Esta política explica que dados pessoais a plataforma DistritalPro trata quando é usada pela <strong style={{ color: T.text }}>{AC.nome}</strong>, para quê e quais são os seus direitos.</p>
        <h3 className={h} style={{ color: T.text }}>Quem é responsável</h3>
        <p className={p}>O responsável pelo tratamento é a {AC.nome}{AC.emailGabinete ? ` (${AC.emailGabinete})` : ""}. A DistritalPro fornece a plataforma e trata os dados apenas por conta e segundo as instruções da associação (subcontratante).</p>
        <h3 className={h} style={{ color: T.text }}>Que dados</h3>
        <p className={p}>Dados de contacto do clube (email, morada), recintos de jogo, cores dos equipamentos e as equipas inscritas em cada prova. A plataforma não pede dados de jogadores nem de outras pessoas singulares. Para diagnóstico de falhas guarda também mensagens técnicas de erro (sem dados pessoais).</p>
        <h3 className={h} style={{ color: T.text }}>Para quê e com que fundamento</h3>
        <p className={p}>Para organizar as inscrições e os quadros competitivos da época e para a associação contactar o clube sobre as provas. O fundamento é o interesse legítimo da associação na organização das competições e as obrigações que decorrem dos seus regulamentos.</p>
        <h3 className={h} style={{ color: T.text }}>Quem vê o quê</h3>
        <p className={p}>São públicos apenas o nome do clube, as equipas inscritas e os quadros competitivos. O email, a morada e os códigos de acesso só são acessíveis ao Gabinete Técnico da associação, com conta própria, e o acesso é verificado no servidor.</p>
        <h3 className={h} style={{ color: T.text }}>Onde ficam e por quanto tempo</h3>
        <p className={p}>Os dados ficam numa base de dados alojada pela Supabase, em servidores na União Europeia. São mantidos durante a época e arquivados quando a associação abre a época seguinte; a associação apaga o arquivo quando já não for necessário para as suas obrigações.</p>
        <h3 className={h} style={{ color: T.text }}>Os seus direitos</h3>
        <p className={p}>Pode pedir acesso, retificação ou apagamento dos dados do clube, ou opor-se ao tratamento, contactando a associação{AC.emailGabinete ? ` em ${AC.emailGabinete}` : ""}. Pode também apresentar reclamação à Comissão Nacional de Proteção de Dados (CNPD).</p>
        <p className="pf-body mt-6 text-xs" style={{ color: T.text3 }}>Versão de dezembro de 2026.</p>
      </div>
    </div>
  );
}

function CalendariosFPF() {
  return (
    <div className="mx-auto max-w-2xl space-y-4">
      <h2 className="pf-display text-xl font-semibold" style={{ color: T.text }}>Calendários e resultados</h2>
      <p className="pf-body text-sm" style={{ color: T.text2 }}>
        Os calendários, as alterações de jogos e os resultados são geridos no Centro de Resultados da FPF, que é a fonte oficial.
      </p>
      {AC.linkResultados ? (
        <a href={AC.linkResultados} target="_blank" rel="noopener noreferrer" className="pf-body pf-focus inline-flex items-center gap-1.5 rounded-md px-4 py-2 text-sm font-semibold" style={{ backgroundColor: T.brand, color: "#FFFFFF" }}>
          <MapPin size={14} aria-hidden="true" /> Abrir o Centro de Resultados FPF
        </a>
      ) : (
        <p className="pf-body text-sm" style={{ color: T.text3 }}>A ligação ao Centro de Resultados ainda não foi configurada pelo Gabinete.</p>
      )}
    </div>
  );
}

function CalendarioTab({ teamsLabeled, draws, publicados = {}, onTogglePublicar, modoPublico = false, onExportarPDF, pedidosDesencontro = [], onSetResultado }) {
  const compsComCalendario = COMPETICOES.filter((c) => draws[c.id]?.calendario && (!modoPublico || publicados[c.id]));
  const [compId, setCompId] = useState(compsComCalendario[0]?.id ?? "");
  const [fase, setFase] = useState("f1");
  const [customGroups, setCustomGroups] = useState({});
  const [novoA, setNovoA] = useState("");
  const [novoB, setNovoB] = useState("");

  const comp = compById(compId);
  const draw = draws[compId];
  useEffect(() => setFase("f1"), [compId]);
  const calendario = fase === "f1" ? draw?.calendario : fase === "f2" ? draw?.fases?.fase2?.calendario : draw?.fases?.honra?.calendario;

  const equipasDaComp = useMemo(() => {
    if (!calendario) return [];
    const ids = new Set();
    calendario.jornadas.forEach((j) => j.jogosPorSerie.forEach((sp) => sp.jogos.forEach((m) => { ids.add(m.home); ids.add(m.away); })));
    return teamsLabeled.filter((t) => ids.has(t.id));
  }, [calendario, teamsLabeled]);

  const autoGroups = useMemo(() => {
    if (!calendario) return [];
    const pool = [...poolEquipas(calendario), ...poolEquipas(calendarioParceiroDe(compId, draws))];
    return autoDesencontroGroups(pool, teamsLabeled, pedidosDesencontro);
  }, [calendario, teamsLabeled, compId, draws, pedidosDesencontro]);
  const custom = customGroups[compId + fase] || [];
  const { jornadas, ajustes } = useMemo(() => {
    if (!calendario) return { jornadas: [], ajustes: [] };
    return applyDesencontros(calendario, [...autoGroups, ...custom], calendarioParceiroDe(compId, draws));
  }, [calendario, autoGroups, custom, compId, draws]);

  const addCustomPair = () => {
    if (!novoA || !novoB || novoA === novoB) return;
    setCustomGroups((prev) => ({ ...prev, [compId + fase]: [...(prev[compId + fase] || []), [novoA, novoB]] }));
    setNovoA(""); setNovoB("");
  };
  const removeCustomGroup = (idx) => {
    setCustomGroups((prev) => ({ ...prev, [compId + fase]: (prev[compId + fase] || []).filter((_, i) => i !== idx) }));
  };
  const teamLabelById = (id) => teamLabel(teamsLabeled.find((t) => t.id === id));

  if (compsComCalendario.length === 0) {
    return (
      <div className="rounded-lg border p-10 text-center" style={{ borderColor: T.line }}>
        <CalendarDays size={28} className="mx-auto" style={{ color: T.text3 }} />
        <p className="pf-body mt-3 text-sm" style={{ color: T.text3 }}>
          {modoPublico
            ? "Ainda não há calendários publicados pelo Gabinete Técnico. Volte mais tarde."
            : "Gere um quadro (séries ou liga única) para que o calendário seja criado automaticamente."}
        </p>
      </div>
    );
  }

  const temFases = !!draw?.fases;

  return (
    <div>
      <div className="flex flex-wrap items-end justify-between gap-3">
        <div className="flex flex-wrap items-end gap-3">
          <div>
            <label className="pf-body block text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Prova</label>
            <select aria-label="Prova" value={compId} onChange={(e) => setCompId(e.target.value)} className="pf-body pf-focus mt-1 rounded-md border px-3 py-1.5 text-sm" style={{ borderColor: T.line, color: T.text, backgroundColor: T.surface2 }}>
              {compsComCalendario.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
            </select>
          </div>
          {temFases && (
            <div className="flex overflow-hidden rounded-md border" style={{ borderColor: T.line }}>
              {[{ id: "f1", label: "Fase 1" }, { id: "f2", label: "Fase 2" }, { id: "honra", label: "Fase Honra" }].map((f, i) => (
                <button key={f.id} onClick={() => setFase(f.id)} className="pf-body px-3 py-1.5 text-sm font-medium" style={{ borderLeft: i ? `1px solid ${T.line}` : "none", backgroundColor: fase === f.id ? T.brand : T.surface, color: fase === f.id ? "#FFFFFF" : T.text2 }}>
                  {f.label}
                </button>
              ))}
            </div>
          )}
        </div>
        {comp && (
          <div className="flex flex-wrap items-center gap-2">
            <div className="pf-body flex items-center gap-1.5 rounded-md px-3 py-1.5 text-sm" style={{ backgroundColor: T.surface2, color: T.text2 }}>
              <CalendarDays size={14} /> {comp.diaIdx === 6 ? "Sábados" : "Domingos"} · {comp.hora}
            </div>
            {AC.linkResultados && (
            <a
              href={AC.linkResultados}
              target="_blank"
              rel="noopener noreferrer"
              className="pf-body pf-focus flex items-center gap-1.5 rounded-md border px-3 py-1.5 text-sm"
              style={{ borderColor: T.line, color: T.text2 }}
            >
              <MapPin size={14} /> Ver no Centro de Resultados FPF
            </a>
            )}
            {calendario && jornadas.length > 0 && (
              <>
                <button
                  onClick={() => exportarCalendarioExcel(comp, fase === "f1" ? "Fase 1" : fase === "f2" ? "Fase 2" : "Fase Honra", calendario, teamsLabeled, draws, pedidosDesencontro)}
                  className="pf-body pf-focus flex items-center gap-1.5 rounded-md border px-2.5 py-1.5 text-xs font-semibold"
                  style={{ borderColor: T.line, color: T.text2 }}
                >
                  <FileDown size={12} /> Excel
                </button>
                {onExportarPDF && (
                  <button
                    onClick={() => onExportarPDF({ tipo: "calendario", comp, faseNome: fase === "f1" ? "Fase 1" : fase === "f2" ? "Fase 2" : "Fase Honra", calendario, teamsLabeled, draws, pedidosDesencontro })}
                    className="pf-body pf-focus flex items-center gap-1.5 rounded-md border px-2.5 py-1.5 text-xs font-semibold"
                    style={{ borderColor: T.line, color: T.text2 }}
                  >
                    <FileDown size={12} /> PDF
                  </button>
                )}
              </>
            )}
            {!modoPublico && (
              <button
                onClick={() => onTogglePublicar(compId)}
                className="pf-body pf-focus flex items-center gap-1.5 rounded-md px-3 py-1.5 text-sm font-semibold"
                style={publicados[compId] ? { backgroundColor: T.brandSoft, color: T.brandText, border: `1px solid ${T.brand}` } : { backgroundColor: T.ink, color: "#FFFFFF" }}
              >
                {publicados[compId] ? <><CheckCircle2 size={14} /> Publicado — despublicar</> : "Publicar calendário"}
              </button>
            )}
          </div>
        )}
      </div>

      {!calendario || jornadas.length === 0 ? (
        <p className="pf-body mt-4 text-sm" style={{ color: T.text3 }}>
          {fase !== "f1" ? "Ainda não foi gerada esta fase — faça-o em Quadros competitivos." : "Este formato (eliminatória direta) não gera calendário de jornadas."}
        </p>
      ) : (
        <div className="mt-6 grid gap-6 lg:grid-cols-[1fr_300px]">
          <div className="space-y-3">
            <ClassificacaoPanel comp={comp} faseId={fase} faseNome={fase === "f1" ? "Fase 1" : fase === "f2" ? "Fase 2" : "Fase Honra"} calendario={calendario} onExportarPDF={onExportarPDF} modoPublico={modoPublico} />
            {jornadas.map((j) => (
              <div key={j.jornada} className="rounded-lg border" style={{ borderColor: T.line, backgroundColor: T.surface }}>
                <div className="pf-display flex items-center justify-between px-4 py-2 text-sm font-semibold" style={{ backgroundColor: T.panel, color: T.text }}>
                  <span>Jornada {j.jornada}</span>
                  <span className="pf-mono text-xs font-normal" style={{ color: T.text2 }}>{formatData(j.data)}</span>
                </div>
                <div className="grid gap-px" style={{ backgroundColor: T.lineSoft, gridTemplateColumns: `repeat(${Math.max(1, j.jogosPorSerie.length)}, minmax(0, 1fr))` }}>
                  {j.jogosPorSerie.map((sp) => (
                    <div key={sp.serie ?? "u"} style={{ backgroundColor: T.surface }}>
                      {sp.serie && <p className="pf-body px-3 pt-2 text-xs font-semibold uppercase tracking-wide" style={{ color: T.text3 }}>Série {sp.serie}</p>}
                      <ul className="pf-body px-3 pb-2 text-sm" style={{ color: T.text }}>
                        {sp.jogos.map((m, mi) => {
                          const info = infoDoJogo(compId, fase, m, j.data, comp, teamsLabeled);
                          const descricao = `${m.homeLabel} – ${m.awayLabel}`;
                          return (
                            <li key={mi} className="flex flex-col gap-0.5 py-1">
                              <span className="flex items-start justify-between gap-2">
                                <span>
                                  {m.homeLabel}{" "}
                                  {info.res ? <strong className="pf-mono" style={{ color: T.text }}>{info.res.gc} – {info.res.gf}</strong> : <span style={{ color: T.text3 }}>–</span>}
                                  {" "}{m.awayLabel}
                                </span>
                                {m.ajustado && <ArrowLeftRight size={12} style={{ color: T.gold }} title="Ajustado por desencontro" aria-label="Ajustado por desencontro" />}
                              </span>
                              {info.alterado && (
                                <span className="pf-body text-xs font-semibold" style={{ color: T.gold }}>
                                  {info.adiado ? "Adiado — data a definir" : `Alterado: ${formatData(info.data)} · ${info.hora}`}
                                </span>
                              )}
                              {info.campo && (
                                <span className="pf-body flex items-center gap-1 text-xs" style={{ color: T.text3 }}>
                                  <MapPin size={10} aria-hidden="true" /> {info.campo}
                                </span>
                              )}
                              {!modoPublico && onSetResultado && (
                                <ResultadoInput chave={info.chave} descricao={descricao} valor={info.res} onSet={onSetResultado} nomeCasa={m.homeLabel} nomeFora={m.awayLabel} />
                              )}
                            </li>
                          );
                        })}
                      </ul>
                    </div>
                  ))}
                </div>
              </div>
            ))}
          </div>

          <div className="space-y-4">
            {!modoPublico && (
              <div className="rounded-lg border p-4" style={{ borderColor: T.line, backgroundColor: T.surface }}>
                <h2 className="pf-display flex items-center gap-1.5 text-sm font-semibold" style={{ color: T.text }}><ArrowLeftRight size={15} aria-hidden="true" /> Desencontros</h2>
                <p className="pf-body mt-1 text-xs" style={{ color: T.text3 }}>Equipas do mesmo clube (mesmo campo) nunca jogam em casa na mesma jornada.</p>

                {autoGroups.length > 0 && (
                  <div className="mt-3 space-y-1.5">
                    {autoGroups.map((g, i) => (
                      <div key={i} className="pf-body flex flex-wrap gap-1 text-xs">
                        {g.map((id) => <span key={id} className="rounded-full px-2 py-0.5" style={{ backgroundColor: T.brandSoft, color: T.brandText }}>{teamLabelById(id)}</span>)}
                      </div>
                    ))}
                  </div>
                )}

                {custom.length > 0 && (
                  <div className="mt-3 space-y-1.5">
                    {custom.map((g, i) => (
                      <div key={i} className="pf-body flex items-center justify-between gap-1 text-xs">
                        <div className="flex flex-wrap gap-1">
                          {g.map((id) => <span key={id} className="rounded-full px-2 py-0.5" style={{ backgroundColor: T.goldSoft, color: T.gold }}>{teamLabelById(id)}</span>)}
                        </div>
                        <button onClick={() => removeCustomGroup(i)} className="pf-focus" aria-label="Remover grupo" style={{ color: T.text3 }}><X size={13} aria-hidden="true" /></button>
                      </div>
                    ))}
                  </div>
                )}

                <div className="mt-4 space-y-2 border-t pt-3" style={{ borderColor: T.lineSoft }}>
                  <p className="pf-body text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Adicionar par manual</p>
                  <select aria-label="Primeira equipa do desencontro" value={novoA} onChange={(e) => setNovoA(e.target.value)} className="pf-body pf-focus w-full rounded-md border px-2 py-1.5 text-xs" style={{ borderColor: T.line, color: T.text, backgroundColor: T.surface2 }}>
                    <option value="">Equipa 1…</option>
                    {equipasDaComp.map((t) => <option key={t.id} value={t.id}>{teamLabel(t)}</option>)}
                  </select>
                  <select aria-label="Segunda equipa do desencontro" value={novoB} onChange={(e) => setNovoB(e.target.value)} className="pf-body pf-focus w-full rounded-md border px-2 py-1.5 text-xs" style={{ borderColor: T.line, color: T.text, backgroundColor: T.surface2 }}>
                    <option value="">Equipa 2…</option>
                    {equipasDaComp.map((t) => <option key={t.id} value={t.id}>{teamLabel(t)}</option>)}
                  </select>
                  <button onClick={addCustomPair} disabled={!novoA || !novoB} className="pf-body pf-focus flex w-full items-center justify-center gap-1 rounded-md py-1.5 text-xs font-semibold disabled:opacity-40" style={{ backgroundColor: T.ink, color: "#FFFFFF" }}>
                    <Plus size={13} /> Adicionar
                  </button>
                </div>
              </div>
            )}

            {!modoPublico && ajustes.length > 0 && (
              <div className="rounded-lg border p-4" style={{ borderColor: T.line, backgroundColor: T.surface }}>
                <h2 className="pf-body text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Ajustes aplicados ({ajustes.length})</h2>
                <ul className="pf-mono mt-2 max-h-48 space-y-1 overflow-y-auto text-[11px]" style={{ color: T.text3 }}>
                  {ajustes.map((a, i) => <li key={i}>J{a.jornada}: {a.antes} → {a.depois}</li>)}
                </ul>
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------------------
// Alterações de jogos, importação, comunicações
// ---------------------------------------------------------------------------
function descarregarFicheiro(nome, conteudo, mime) {
  try {
    const url = URL.createObjectURL(new Blob([conteudo], { type: mime }));
    const a = document.createElement("a");
    a.href = url; a.download = nome;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  } catch (e) { /* sem download */ }
}

// Todos os jogos (de todas as provas/fases) em que o clube participa, ou todos se clubeId for nulo.
function jogosParaAlteracao(clubeId, draws, teamsLabeled) {
  const out = [];
  COMPETICOES.forEach((comp) => {
    const d = draws[comp.id];
    if (!d) return;
    [["f1", "Fase 1", d.calendario], ["f2", "Fase 2", d.fases?.fase2?.calendario], ["honra", "Fase Honra", d.fases?.honra?.calendario]].forEach(([faseId, faseNome, cal]) => {
      if (!cal) return;
      cal.jornadas.forEach((j) => j.jogosPorSerie.forEach((sp) => sp.jogos.forEach((m) => {
        const th = teamsLabeled.find((t) => t.id === m.home), ta = teamsLabeled.find((t) => t.id === m.away);
        if (clubeId && !(th && th.clubeId === clubeId) && !(ta && ta.clubeId === clubeId)) return;
        const chave = chaveJogo(comp.id, faseId, m.home, m.away);
        const info = infoDoJogo(comp.id, faseId, m, j.data, comp, teamsLabeled);
        out.push({
          chave, compId: comp.id, compNome: nomeCurto(comp), faseNome, jornada: j.jornada, serie: sp.serie || "",
          data: info.data, home: m.homeLabel, away: m.awayLabel, homeClubeId: th?.clubeId, awayClubeId: ta?.clubeId,
          descricao: `${nomeCurto(comp)}${faseId !== "f1" ? " · " + faseNome : ""} · J${j.jornada} · ${m.homeLabel} – ${m.awayLabel} (${formatData(info.data)})`,
        });
      })));
    });
  });
  return out.sort((a, b) => a.data - b.data);
}

const formVazioAlteracao = { chave: "", tipo: "data", novaData: "", novaHora: "", novoCampo: "", motivo: "", adversarioConcorda: false };

function FormAlteracao({ jogos, aoSubmeter, rotuloBotao, mostrarAdversario, comFiltroProva }) {
  const [f, setF] = useState(formVazioAlteracao);
  const [prova, setProva] = useState("");
  const jogosVisiveis = comFiltroProva ? (prova ? jogos.filter((j) => j.compId === prova) : []) : jogos;
  const provasComJogos = comFiltroProva ? COMPETICOES.filter((c) => jogos.some((j) => j.compId === c.id)) : [];
  const [erros, setErros] = useState([]);
  const set = (k, v) => setF((p) => ({ ...p, [k]: v }));
  const estiloInput = { borderColor: T.line, color: T.text, backgroundColor: T.surface2 };
  const lbl = "pf-body block text-xs font-semibold uppercase tracking-wide";
  const submeter = (e) => {
    e.preventDefault();
    const er = validarPedidoAlteracao(f);
    if (mostrarAdversario && !f.adversarioConcorda) er.push("Confirme que o adversário foi informado.");
    setErros(er);
    if (er.length) return;
    aoSubmeter(f);
    setF(formVazioAlteracao);
  };
  return (
    <form onSubmit={submeter} className="space-y-3" noValidate>
      {comFiltroProva && (
        <div>
          <label htmlFor="alt-prova" className={lbl} style={{ color: T.text2 }}>Prova</label>
          <select id="alt-prova" value={prova} onChange={(e) => { setProva(e.target.value); set("chave", ""); }} className="pf-body pf-focus mt-1 w-full rounded-md border px-3 py-2 text-sm" style={estiloInput}>
            <option value="">Escolher a prova…</option>
            {provasComJogos.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
          </select>
        </div>
      )}
      <div>
        <label htmlFor="alt-jogo" className={lbl} style={{ color: T.text2 }}>Jogo</label>
        <select id="alt-jogo" value={f.chave} onChange={(e) => set("chave", e.target.value)} className="pf-body pf-focus mt-1 w-full rounded-md border px-3 py-2 text-sm" style={estiloInput}>
          <option value="">Escolher o jogo…</option>
          {jogosVisiveis.map((j) => <option key={j.chave} value={j.chave}>{j.descricao}</option>)}
        </select>
      </div>
      <div className="grid gap-3 sm:grid-cols-2">
        <div>
          <label htmlFor="alt-tipo" className={lbl} style={{ color: T.text2 }}>O que pretende</label>
          <select id="alt-tipo" value={f.tipo} onChange={(e) => set("tipo", e.target.value)} className="pf-body pf-focus mt-1 w-full rounded-md border px-3 py-2 text-sm" style={estiloInput}>
            {Object.entries(TIPOS_ALTERACAO).map(([k, v]) => <option key={k} value={k}>{v}</option>)}
          </select>
        </div>
        {f.tipo !== "adiamento" && (
          <div className="grid grid-cols-2 gap-2">
            <div>
              <label htmlFor="alt-data" className={lbl} style={{ color: T.text2 }}>Nova data{f.tipo === "campo" ? " (opcional)" : ""}</label>
              <input id="alt-data" type="date" value={f.novaData} onChange={(e) => set("novaData", e.target.value)} className="pf-body pf-focus mt-1 w-full rounded-md border px-2 py-2 text-sm" style={estiloInput} />
            </div>
            <div>
              <label htmlFor="alt-hora" className={lbl} style={{ color: T.text2 }}>Hora</label>
              <input id="alt-hora" type="time" value={f.novaHora} onChange={(e) => set("novaHora", e.target.value)} className="pf-body pf-focus mt-1 w-full rounded-md border px-2 py-2 text-sm" style={estiloInput} />
            </div>
          </div>
        )}
      </div>
      {f.tipo === "campo" && (
        <div>
          <label htmlFor="alt-campo" className={lbl} style={{ color: T.text2 }}>Novo campo</label>
          <input id="alt-campo" type="text" value={f.novoCampo} onChange={(e) => set("novoCampo", e.target.value)} className="pf-body pf-focus mt-1 w-full rounded-md border px-3 py-2 text-sm" style={estiloInput} />
        </div>
      )}
      <div>
        <label htmlFor="alt-motivo" className={lbl} style={{ color: T.text2 }}>Motivo</label>
        <textarea id="alt-motivo" rows={2} value={f.motivo} onChange={(e) => set("motivo", e.target.value)} className="pf-body pf-focus mt-1 w-full rounded-md border px-3 py-2 text-sm" style={estiloInput} />
      </div>
      {mostrarAdversario && (
        <label className="pf-body flex items-start gap-2 text-sm" style={{ color: T.text2 }}>
          <input type="checkbox" checked={f.adversarioConcorda} onChange={(e) => set("adversarioConcorda", e.target.checked)} className="mt-1" />
          Já informei o clube adversário deste pedido.
        </label>
      )}
      {erros.length > 0 && (
        <ul role="alert" className="pf-body list-disc rounded-md px-6 py-2 text-sm" style={{ backgroundColor: T.dangerSoft, color: T.danger }}>
          {erros.map((e) => <li key={e}>{e}</li>)}
        </ul>
      )}
      <button type="submit" className="pf-body pf-focus rounded-md px-4 py-2 text-sm font-semibold" style={{ backgroundColor: T.brand, color: "#FFFFFF" }}>{rotuloBotao}</button>
    </form>
  );
}

const ESTADO_COR = { pendente: ["goldSoft", "gold", "Pendente"], aprovada: ["blueSoft", "blue", "Aprovada"], recusada: ["dangerSoft", "danger", "Recusada"] };
function EstadoPill({ estado }) {
  const [bg, fg, txt] = ESTADO_COR[estado] || ESTADO_COR.pendente;
  return <span className="pf-body rounded-full px-2 py-0.5 text-[11px] font-semibold" style={{ backgroundColor: T[bg], color: T[fg] }}>{txt}</span>;
}

// Secção do portal do clube: pedir alteração de um jogo e ver o estado dos pedidos.
function AlteracoesClube({ clubeId, teamsLabeled, draws, alteracoes, onAdd }) {
  const jogos = useMemo(() => jogosParaAlteracao(clubeId, draws, teamsLabeled), [clubeId, draws, teamsLabeled]);
  const meus = alteracoes.filter((a) => a.clubeId === clubeId).sort((x, y) => y.criadoEm.localeCompare(x.criadoEm));
  const descr = (chave) => (jogosParaAlteracao(null, draws, teamsLabeled).find((j) => j.chave === chave) || {}).descricao || chave;
  return (
    <section className="rounded-xl border p-5" style={{ borderColor: T.line, backgroundColor: T.surface }}>
      <h3 className="pf-display text-base font-semibold" style={{ color: T.text }}>5 · Pedir alteração de um jogo</h3>
      {jogos.length === 0 ? (
        <p className="pf-body mt-1 text-sm" style={{ color: T.text3 }}>Quando o calendário das suas provas estiver gerado, poderá pedir aqui o adiamento ou a mudança de data/campo de um jogo. O Gabinete decide e o jogo atualiza-se no calendário público.</p>
      ) : (
        <>
          <p className="pf-body mt-1 mb-3 text-sm" style={{ color: T.text3 }}>O pedido só produz efeito depois de aprovado pelo Gabinete Técnico.</p>
          <FormAlteracao jogos={jogos} mostrarAdversario rotuloBotao="Enviar pedido" aoSubmeter={(f) => onAdd({ ...f, clubeId, compId: (jogos.find((j) => j.chave === f.chave) || {}).compId })} />
        </>
      )}
      {meus.length > 0 && (
        <div className="mt-5">
          <h4 className="pf-body text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Os seus pedidos</h4>
          <ul className="mt-2 space-y-2">
            {meus.map((a) => (
              <li key={a.id} className="pf-body rounded-md border p-3 text-sm" style={{ borderColor: T.lineSoft, color: T.text2 }}>
                <div className="flex items-start justify-between gap-2"><span>{descr(a.chave)}</span><EstadoPill estado={a.estado} /></div>
                <p className="mt-1 text-xs" style={{ color: T.text3 }}>{TIPOS_ALTERACAO[a.tipo]}{a.novaData ? ` · ${a.novaData.split("-").reverse().join("/")}` : ""}{a.novaHora ? ` ${a.novaHora}` : ""}{a.novoCampo ? ` · ${a.novoCampo}` : ""}</p>
                {a.nota && <p className="mt-1 text-xs" style={{ color: T.text }}>Nota do Gabinete: {a.nota}</p>}
              </li>
            ))}
          </ul>
        </div>
      )}
    </section>
  );
}

function AlteracoesTab({ alteracoes, historico, draws, teamsLabeled, perfis, onDecidir, onDireta }) {
  const [notas, setNotas] = useState({});
  const [verDireta, setVerDireta] = useState(false);
  const todos = useMemo(() => jogosParaAlteracao(null, draws, teamsLabeled), [draws, teamsLabeled]);
  const porChave = useMemo(() => Object.fromEntries(todos.map((j) => [j.chave, j])), [todos]);
  const pendentes = alteracoes.filter((a) => a.estado === "pendente");
  const decididas = alteracoes.filter((a) => a.estado !== "pendente").sort((x, y) => (y.decididoEm || "").localeCompare(x.decididoEm || ""));
  const dados = (a) => porChave[a.chave] || { descricao: a.chave, compNome: "" };
  const detalhe = (a) => a.tipo === "adiamento" ? "O jogo fica adiado, com data a definir." : [a.novaData && `Nova data: ${a.novaData.split("-").reverse().join("/")}`, a.novaHora && `Hora: ${a.novaHora}`, a.novoCampo && `Campo: ${a.novoCampo}`].filter(Boolean).join(" · ");
  const emailDecisao = (a) => {
    const p = perfis[a.clubeId];
    const m = modeloEmail("alteracao", { nomeAssoc: AC.nome, jogo: dados(a).descricao, prova: dados(a).compNome, decisao: a.estado, detalhe: a.estado === "aprovada" ? detalhe(a) : "", nota: a.nota });
    return p && p.email ? ligacaoMailto({ para: [p.email], assunto: m.assunto, corpo: m.corpo }).href : null;
  };
  const exportar = () => {
    const rows = alteracoes.map((a) => ({ Jogo: dados(a).descricao, Clube: clubeById(a.clubeId)?.nome || "Gabinete", Tipo: TIPOS_ALTERACAO[a.tipo], "Nova data": a.novaData || "", "Nova hora": a.novaHora || "", "Novo campo": a.novoCampo || "", Motivo: a.motivo, Estado: ESTADO_COR[a.estado][2], "Pedido em": a.criadoEm.slice(0, 16).replace("T", " "), "Decidido em": (a.decididoEm || "").slice(0, 16).replace("T", " "), Nota: a.nota || "" }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows.length ? rows : [{ Jogo: "" }]), "Alterações");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(historico.map((h) => ({ Data: h.t.slice(0, 16).replace("T", " "), Quem: h.quem, Ação: h.acao }))), "Histórico");
    XLSX.writeFile(wb, `${slugFicheiro()}-Alteracoes_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };
  const cartao = (a, comAcoes) => (
    <li key={a.id} className="pf-body rounded-lg border p-3 text-sm" style={{ borderColor: T.line, backgroundColor: T.surface, color: T.text2 }}>
      <div className="flex items-start justify-between gap-2">
        <span style={{ color: T.text }}>{dados(a).descricao}</span><EstadoPill estado={a.estado} />
      </div>
      <p className="mt-1 text-xs">{clubeById(a.clubeId)?.nome || "Gabinete"} · {TIPOS_ALTERACAO[a.tipo]}{detalhe(a) ? ` · ${detalhe(a)}` : ""}</p>
      <p className="mt-1 text-xs" style={{ color: T.text3 }}>Motivo: {a.motivo}{a.adversarioConcorda ? " · adversário informado" : ""}</p>
      {comAcoes ? (
        <div className="mt-3 flex flex-wrap items-center gap-2">
          <label className="sr-only" htmlFor={`nota-${a.id}`}>Nota para o clube</label>
          <input id={`nota-${a.id}`} type="text" placeholder="Nota para o clube (opcional)" value={notas[a.id] || ""} onChange={(e) => setNotas((n) => ({ ...n, [a.id]: e.target.value }))} className="pf-body pf-focus min-w-0 flex-1 rounded-md border px-2 py-1.5 text-xs" style={{ borderColor: T.line, color: T.text, backgroundColor: T.surface2 }} />
          <button type="button" onClick={() => onDecidir(a.id, "aprovada", notas[a.id] || "")} className="pf-body pf-focus rounded-md px-3 py-1.5 text-xs font-semibold" style={{ backgroundColor: T.brand, color: "#FFFFFF" }}>Aprovar</button>
          <button type="button" onClick={() => onDecidir(a.id, "recusada", notas[a.id] || "")} className="pf-body pf-focus rounded-md border px-3 py-1.5 text-xs font-semibold" style={{ borderColor: T.line, color: T.text2 }}>Recusar</button>
        </div>
      ) : (
        <p className="mt-1 text-xs" style={{ color: T.text3 }}>
          Decidido em {(a.decididoEm || "").slice(0, 10).split("-").reverse().join("/")}{a.nota ? ` · Nota: ${a.nota}` : ""}
          {emailDecisao(a) && <> · <a href={emailDecisao(a)} className="pf-focus underline" style={{ color: T.text2 }}>Avisar o clube por email</a></>}
        </p>
      )}
    </li>
  );
  return (
    <div className="mx-auto max-w-3xl space-y-6">
      <div className="flex flex-wrap items-start justify-between gap-3">
        <div>
          <h2 className="pf-display text-lg font-semibold" style={{ color: T.text }}>Alterações de jogos</h2>
          <p className="pf-body text-sm" style={{ color: T.text3 }}>{pendentes.length} pedido(s) por decidir. Ao aprovar, o calendário público atualiza-se logo.</p>
        </div>
        <div className="flex gap-2">
          <button type="button" onClick={() => setVerDireta((v) => !v)} aria-expanded={verDireta} className="pf-body pf-focus rounded-md border px-3 py-1.5 text-sm" style={{ borderColor: T.line, color: T.text2 }}>Alterar um jogo diretamente</button>
          <button type="button" onClick={exportar} className="pf-body pf-focus flex items-center gap-1.5 rounded-md border px-3 py-1.5 text-sm" style={{ borderColor: T.line, color: T.text2 }}><FileDown size={14} aria-hidden="true" /> Excel</button>
        </div>
      </div>
      {verDireta && (
        <div className="rounded-xl border p-4" style={{ borderColor: T.line, backgroundColor: T.surface }}>
          <FormAlteracao jogos={todos} comFiltroProva rotuloBotao="Aplicar alteração" aoSubmeter={(f) => { onDireta({ ...f, compId: (porChave[f.chave] || {}).compId }); setVerDireta(false); }} />
        </div>
      )}
      <section aria-label="Pedidos pendentes" className="space-y-2">
        <h3 className="pf-body text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Por decidir</h3>
        {pendentes.length === 0 ? <p className="pf-body text-sm" style={{ color: T.text3 }}>Sem pedidos pendentes.</p> : <ul className="space-y-2">{pendentes.map((a) => cartao(a, true))}</ul>}
      </section>
      {decididas.length > 0 && (
        <section aria-label="Pedidos decididos" className="space-y-2">
          <h3 className="pf-body text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Decididos</h3>
          <ul className="space-y-2">{decididas.slice(0, 50).map((a) => cartao(a, false))}</ul>
        </section>
      )}
      <section aria-label="Histórico" className="space-y-2">
        <h3 className="pf-body text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Histórico (últimas 30 ações)</h3>
        {historico.length === 0 ? <p className="pf-body text-sm" style={{ color: T.text3 }}>Ainda sem ações registadas.</p> : (
          <ul className="pf-body space-y-1 text-xs" style={{ color: T.text3 }}>
            {[...historico].reverse().slice(0, 30).map((h, i) => <li key={i}><span className="pf-mono">{h.t.slice(0, 16).replace("T", " ")}</span> · {h.quem} · <span style={{ color: T.text2 }}>{h.acao}</span></li>)}
          </ul>
        )}
      </section>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Importação em massa
// ---------------------------------------------------------------------------
function descarregarModeloImportacao() {
  const wb = XLSX.utils.book_new();
  const exClube = CLUBES[0]?.nome || "Clube Exemplo";
  const exConcelho = Object.values(CONCELHOS)[0]?.nome || "";
  const exProva = COMPETICOES[0]?.nome || "";
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
    ["Clube", "Concelho", "Email", "Morada", "Campo principal", "Campo secundário"],
    ["Clube de Exemplo (apagar esta linha)", exConcelho, "geral@clube.pt", "Rua da Escola, 1, 7800-000 Beja", "Campo Municipal", ""],
  ]), "Clubes");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
    ["Clube", "Prova", "N.º de equipas", "Recinto (opcional)"],
    [exClube + " (apagar esta linha)", exProva, 1, ""],
  ]), "Equipas");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
    ["Como preencher"],
    ["1. Folha Clubes: um clube por linha. Só o nome é obrigatório; sem email, morada e campo o clube completa o perfil no portal."],
    ["2. Folha Equipas: uma linha por clube e prova, com o número de equipas (1 a 8). O nome do clube tem de ser igual ao da folha Clubes ou a um clube já existente."],
    ["3. O nome da prova tem de ser igual a um da folha Provas (ou ao nome curto)."],
    ["4. Pode importar o mesmo ficheiro mais do que uma vez: equipas que o clube já tem são ignoradas."],
    ["5. Apague as linhas de exemplo antes de importar."],
  ]), "Instruções");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Prova", "Nome curto"], ...COMPETICOES.map((c) => [c.nome, nomeCurto(c)])]), "Provas");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Concelhos aceites"], ...Object.values(CONCELHOS).map((c) => [c.nome])]), "Concelhos");
  XLSX.writeFile(wb, `${slugFicheiro()}-modelo-importacao.xlsx`);
}

function ImportarTab({ perfis, teams, onAplicar }) {
  const [ficheiro, setFicheiro] = useState("");
  const [erroLeitura, setErroLeitura] = useState("");
  const [entrada, setEntrada] = useState(null);
  const [gerar, setGerar] = useState(true);
  const [aplicando, setAplicando] = useState(false);
  const [feito, setFeito] = useState(null);
  const [mostrarTudo, setMostrarTudo] = useState(false);
  const val = useMemo(() => entrada && validarImportacao(entrada, { clubes: CLUBES, concelhos: CONCELHOS, competicoes: COMPETICOES, teams, perfis }), [entrada, teams, perfis]);

  const ler = (e) => {
    const campo = e.target;
    const f = campo.files && campo.files[0];
    setFeito(null); setErroLeitura(""); setEntrada(null);
    if (!f) return;
    setFicheiro(f.name);
    const r = new FileReader();
    r.onerror = () => setErroLeitura("Não foi possível ler o ficheiro.");
    r.onload = () => {
      try {
        const wb = XLSX.read(r.result, { type: "array" });
        const nomes = wb.SheetNames;
        const folha = (pred) => { const n = nomes.find((x) => pred(normChave(x))); return n ? XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: "", raw: false }) : null; };
        const mc = folha((n) => n.startsWith("clube"));
        const me = folha((n) => n.startsWith("equipa"));
        if (!mc && !me) { setErroLeitura("Não encontrei as folhas \"Clubes\" e \"Equipas\". Use o modelo para começar."); return; }
        const c = mc ? folhaParaLinhas(mc, COLUNAS_CLUBES, ["clube"]) : { linhas: [], faltam: [] };
        const q = me ? folhaParaLinhas(me, COLUNAS_EQUIPAS, ["clube", "prova"]) : { linhas: [], faltam: [] };
        if (c.faltam.length || q.faltam.length) { setErroLeitura(`Faltam colunas: ${[...c.faltam.map((x) => "Clubes/" + x), ...q.faltam.map((x) => "Equipas/" + x)].join(", ")}.`); return; }
        setEntrada({ clubes: c.linhas, equipas: q.linhas });
      } catch (err) { setErroLeitura("O ficheiro não é um Excel válido."); }
    };
    r.readAsArrayBuffer(f);
    campo.value = ""; // permite escolher outra vez o mesmo ficheiro
  };

  const aplicar = async () => {
    setAplicando(true);
    try { setFeito(await onAplicar(val, gerar)); setEntrada(null); setFicheiro(""); }
    finally { setAplicando(false); }
  };
  const pill = (est) => ({ novo: ["blueSoft", "blue", "Novo"], existe: ["surface2", "text2", "Já existe"], ok: ["blueSoft", "blue", "Entra"], ignorada: ["surface2", "text2", "Ignorada"], erro: ["dangerSoft", "danger", "Erro"] }[est]);
  const linha = (key, ident, est, msgs) => {
    const [bg, fg, txt] = pill(est);
    return (
      <tr key={key} style={{ borderTop: `1px solid ${T.lineSoft}` }}>
        <td className="pf-mono px-2 py-1.5" style={{ color: T.text3 }}>{key.split("-")[1]}</td>
        <td className="px-2 py-1.5">{ident}</td>
        <td className="px-2 py-1.5"><span className="rounded-full px-2 py-0.5 text-[11px] font-semibold" style={{ backgroundColor: T[bg], color: T[fg] }}>{txt}</span></td>
        <td className="px-2 py-1.5 text-xs" style={{ color: est === "erro" ? T.danger : T.text3 }}>{msgs.join(" ")}</td>
      </tr>
    );
  };
  const tabela = (titulo, linhas) => {
    const lista = mostrarTudo ? linhas : linhas.filter((l) => l[2] === "erro" || l[3].length).slice(0, 25);
    return (
      <div role="region" aria-label={titulo} tabIndex={0} className="overflow-x-auto rounded-lg border" style={{ borderColor: T.line, backgroundColor: T.surface }}>
        <table className="pf-body w-full text-left text-xs" style={{ color: T.text }}>
          <caption className="px-3 pt-2 text-left text-xs font-semibold uppercase tracking-wide" style={{ color: T.text3 }}>{titulo}</caption>
          <thead style={{ color: T.text3 }}><tr><th scope="col" className="px-2 py-1.5">Linha</th><th scope="col" className="px-2 py-1.5">Registo</th><th scope="col" className="px-2 py-1.5">Estado</th><th scope="col" className="px-2 py-1.5">Observações</th></tr></thead>
          <tbody>{lista.map((l) => linha(...l))}{lista.length === 0 && <tr><td colSpan={4} className="px-3 py-3" style={{ color: T.text3 }}>Sem avisos ou erros.</td></tr>}</tbody>
        </table>
      </div>
    );
  };
  return (
    <div className="mx-auto max-w-4xl space-y-5">
      <div>
        <h2 className="pf-display text-lg font-semibold" style={{ color: T.text }}>Importar clubes e equipas (Excel)</h2>
        <p className="pf-body text-sm" style={{ color: T.text3 }}>Carregue um ficheiro Excel para criar clubes, perfis e inscrever equipas de uma só vez. Antes de gravar, vê o que vai acontecer.</p>
      </div>
      <div className="flex flex-wrap items-center gap-3">
        <button type="button" onClick={descarregarModeloImportacao} className="pf-body pf-focus flex items-center gap-1.5 rounded-md border px-3 py-2 text-sm" style={{ borderColor: T.line, color: T.text2 }}><FileDown size={14} aria-hidden="true" /> Descarregar modelo</button>
        <div>
          <label htmlFor="imp-ficheiro" className="pf-body block text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Ficheiro Excel (.xlsx)</label>
          <input id="imp-ficheiro" type="file" accept=".xlsx,.xls" onChange={ler} className="pf-body pf-focus mt-1 text-sm" style={{ color: T.text2 }} />
        </div>
      </div>
      {erroLeitura && <p role="alert" className="pf-body rounded-md px-3 py-2 text-sm" style={{ backgroundColor: T.dangerSoft, color: T.danger }}>{erroLeitura}</p>}
      {feito && (
        <div role="status" className="pf-body space-y-2 rounded-md px-3 py-3 text-sm" style={{ backgroundColor: T.blueSoft, color: T.blue }}>
          <p>Importação concluída: {feito.clubes} clube(s) novo(s), {feito.perfis} perfil(is), {feito.equipas} equipa(s) inscrita(s).</p>
          {feito.codigos && feito.codigos.length > 0 && (
            <p>
              Foram gerados {feito.codigos.length} código(s) de acesso.{" "}
              <button type="button" onClick={() => descarregarFicheiro(`${slugFicheiro()}-codigos.csv`, "﻿Clube;Código\n" + feito.codigos.map(([n, c]) => `${n};${c}`).join("\n"), "text/csv;charset=utf-8")} className="pf-focus underline">Descarregar a lista (CSV)</button>. Esta é a única vez que a lista é mostrada em claro; depois só no separador Códigos dos clubes.
            </p>
          )}
        </div>
      )}
      {val && (
        <>
          <p className="pf-body text-sm" style={{ color: T.text2 }} role="status">
            {ficheiro}: {val.resumo.clubesNovos} clube(s) novo(s), {val.resumo.perfis} perfil(is), {val.resumo.equipas} equipa(s) a inscrever
            {val.resumo.erros ? <strong style={{ color: T.danger }}> · {val.resumo.erros} linha(s) com erro (serão ignoradas)</strong> : null}.
          </p>
          {tabela("Clubes", val.clubes.map((c) => [`c-${c.linha}`, c.nome || "(sem nome)", c.estado, [...c.erros, ...c.avisos]]))}
          {tabela("Equipas", val.equipas.map((e) => [`e-${e.linha}`, `${e.clubeNome} · ${e.compId ? nomeCurto(compById(e.compId)) : "?"} × ${e.n || "?"}`, e.estado, [...e.erros, ...e.avisos]]))}
          <label className="pf-body flex items-center gap-2 text-sm" style={{ color: T.text2 }}>
            <input type="checkbox" checked={mostrarTudo} onChange={(e) => setMostrarTudo(e.target.checked)} /> Mostrar todas as linhas (por omissão só avisos e erros)
          </label>
          <label className="pf-body flex items-center gap-2 text-sm" style={{ color: T.text2 }}>
            <input type="checkbox" checked={gerar} onChange={(e) => setGerar(e.target.checked)} /> Gerar códigos de acesso para os clubes novos
          </label>
          <button type="button" disabled={aplicando || (val.resumo.clubesNovos + val.resumo.equipas + val.resumo.perfis === 0)} onClick={aplicar} className="pf-body pf-focus rounded-md px-4 py-2 text-sm font-semibold disabled:opacity-50" style={{ backgroundColor: T.brand, color: "#FFFFFF" }}>
            {aplicando ? "A importar…" : "Confirmar importação"}
          </button>
        </>
      )}
    </div>
  );
}

// ---------------------------------------------------------------------------
// Comunicações por email (mailto — sem servidor)
// ---------------------------------------------------------------------------
function ComunicacoesTab({ perfis, teamsLabeled, draws, publicados }) {
  const [tipo, setTipo] = useState("prazo");
  const [clubeId, setClubeId] = useState("");
  const [compId, setCompId] = useState("");
  const [copiado, setCopiado] = useState("");
  const link = (() => { try { return window.location.origin + window.location.pathname; } catch (e) { return ""; } })();
  const comEmail = CLUBES.filter((c) => perfis[c.id] && EMAIL_RE.test(perfis[c.id].email || ""));
  const semInscricao = comEmail.filter((c) => !teamsLabeled.some((t) => t.clubeId === c.id));
  const compsPub = COMPETICOES.filter((c) => publicados[c.id] && draws[c.id]?.calendario);

  let destinatarios = [], modelo = null, aviso = "";
  if (tipo === "confirmacao") {
    const c = clubeId && clubeById(clubeId);
    if (c) {
      const eq = teamsLabeled.filter((t) => t.clubeId === c.id).map((t) => `${nomeCurto(compById(t.competicaoId))}${t.equipa ? " “" + t.equipa + "”" : ""}${t.serie ? " — série " + t.serie : ""}`);
      destinatarios = perfis[c.id] && perfis[c.id].email ? [perfis[c.id].email] : [];
      modelo = modeloEmail("confirmacao", { nomeAssoc: AC.nome, clube: c.nome, epoca: AC.epoca, equipas: eq, referencia: referenciaInscricao(ASSOC.slug, c.id) });
    }
  } else if (tipo === "prazo") {
    destinatarios = semInscricao.map((c) => perfis[c.id].email);
    modelo = modeloEmail("prazo", { nomeAssoc: AC.nome, epoca: AC.epoca, prazo: AC.prazoInscricao ? AC.prazoInscricao.split("-").reverse().join("/") : "", link });
    aviso = `Destinatários: clubes registados e ainda sem equipas inscritas (${destinatarios.length}).`;
  } else if (tipo === "calendario") {
    const comp = compId && compById(compId);
    if (comp) {
      const ids = new Set(teamsLabeled.filter((t) => t.competicaoId === comp.id).map((t) => t.clubeId));
      destinatarios = comEmail.filter((c) => ids.has(c.id)).map((c) => perfis[c.id].email);
      modelo = modeloEmail("calendario", { nomeAssoc: AC.nome, prova: comp.nome, link });
      aviso = `Destinatários: clubes com equipas nesta prova que já registaram email (${destinatarios.length}).`;
    }
  }
  const unicos = [...new Set(destinatarios)];
  const sel = "pf-body pf-focus mt-1 w-full rounded-md border px-3 py-2 text-sm";
  const estiloSel = { borderColor: T.line, color: T.text, backgroundColor: T.surface2 };
  const m = modelo && ligacaoMailto({ para: tipo === "confirmacao" ? unicos : [], bcc: tipo === "confirmacao" ? [] : unicos, assunto: modelo.assunto, corpo: modelo.corpo });
  const copiar = async (rotulo, texto) => {
    try { await navigator.clipboard.writeText(texto); setCopiado(rotulo); setTimeout(() => setCopiado(""), 2500); } catch (e) { setCopiado("Não foi possível copiar — selecione o texto à mão."); }
  };
  return (
    <div className="mx-auto max-w-3xl space-y-5">
      <div>
        <h2 className="pf-display text-lg font-semibold" style={{ color: T.text }}>Comunicações com os clubes</h2>
        <p className="pf-body text-sm" style={{ color: T.text3 }}>Prepara o email pronto a enviar a partir da sua aplicação de correio. A plataforma não envia emails sozinha: abre o rascunho e envia o Gabinete.</p>
      </div>
      <div className="grid gap-3 sm:grid-cols-2">
        <div>
          <label htmlFor="com-tipo" className="pf-body block text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Mensagem</label>
          <select id="com-tipo" value={tipo} onChange={(e) => setTipo(e.target.value)} className={sel} style={estiloSel}>
            <option value="prazo">Lembrete do prazo de inscrição</option>
            <option value="confirmacao">Confirmação de inscrição (a um clube)</option>
          </select>
        </div>
        {tipo === "confirmacao" && (
          <div>
            <label htmlFor="com-clube" className="pf-body block text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Clube</label>
            <select id="com-clube" value={clubeId} onChange={(e) => setClubeId(e.target.value)} className={sel} style={estiloSel}>
              <option value="">Escolher…</option>
              {comEmail.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
            </select>
          </div>
        )}
        {tipo === "calendario" && (
          <div>
            <label htmlFor="com-prova" className="pf-body block text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Prova (calendário publicado)</label>
            <select id="com-prova" value={compId} onChange={(e) => setCompId(e.target.value)} className={sel} style={estiloSel}>
              <option value="">Escolher…</option>
              {compsPub.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
            </select>
          </div>
        )}
      </div>
      {aviso && <p className="pf-body text-sm" style={{ color: T.text3 }}>{aviso}</p>}
      {modelo && (
        <div className="space-y-3 rounded-xl border p-4" style={{ borderColor: T.line, backgroundColor: T.surface }}>
          <p className="pf-body text-sm" style={{ color: T.text2 }}><strong style={{ color: T.text }}>Assunto:</strong> {modelo.assunto}</p>
          <pre className="pf-body whitespace-pre-wrap text-sm" style={{ color: T.text2, fontFamily: "inherit" }} tabIndex={0} aria-label="Texto da mensagem">{modelo.corpo}</pre>
          {unicos.length === 0 ? (
            <p className="pf-body text-sm" style={{ color: T.danger }}>Não há destinatários com email válido para esta mensagem.</p>
          ) : (
            <div className="flex flex-wrap items-center gap-2">
              <a href={m.href} className="pf-body pf-focus rounded-md px-3 py-2 text-sm font-semibold" style={{ backgroundColor: T.brand, color: "#FFFFFF" }}>Abrir no programa de email</a>
              <button type="button" onClick={() => copiar("Texto copiado.", `Assunto: ${modelo.assunto}\n\n${modelo.corpo}`)} className="pf-body pf-focus rounded-md border px-3 py-2 text-sm" style={{ borderColor: T.line, color: T.text2 }}>Copiar texto</button>
              <button type="button" onClick={() => copiar(`${unicos.length} endereço(s) copiado(s).`, unicos.join("; "))} className="pf-body pf-focus rounded-md border px-3 py-2 text-sm" style={{ borderColor: T.line, color: T.text2 }}>Copiar destinatários ({unicos.length})</button>
            </div>
          )}
          {m && m.longo && <p className="pf-body text-xs" style={{ color: T.gold }}>A lista é longa e alguns programas de email cortam o rascunho: se faltarem destinatários, use «Copiar destinatários» e cole-os no campo BCC.</p>}
          {copiado && <p role="status" className="pf-body text-xs" style={{ color: T.blue }}>{copiado}</p>}
          <p className="pf-body text-xs" style={{ color: T.text3 }}>Os endereços vão em cópia oculta (BCC) para não expor os emails dos clubes uns aos outros.</p>
        </div>
      )}
      <p className="pf-body rounded-md border px-3 py-2 text-xs" style={{ borderColor: T.lineSoft, color: T.text3 }}>
        Envio automático (sem o Gabinete carregar em «enviar») exige um serviço de email no servidor. É possível ligar mais tarde, mas não é preciso para usar a plataforma.
      </p>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Tab (Gabinete) — Estado do sistema: gravação, teste de ligação, erros recentes
// e cópia de segurança. Serve para saber se algo falha antes de os clubes se queixarem.
// ---------------------------------------------------------------------------
function NovaEpocaTab({ teams, epocaAnterior, onNovaEpoca }) {
  const sugerida = proximaEpoca(AC.epoca);
  const [nova, setNova] = useState(sugerida);
  const [manter, setManter] = useState(true);
  const [copia, setCopia] = useState(false);
  const [confirmacao, setConfirmacao] = useState("");
  const [aFazer, setAFazer] = useState(false);
  const [res, setRes] = useState(null);
  const valida = /^\d{4}\/(\d{2}|\d{4})$/.test(nova) && nova !== AC.epoca;
  const podeIniciar = valida && copia && confirmacao.trim() === nova && !aFazer;
  const nClubes = new Set(teams.map((t) => t.clubeId)).size;
  const iniciar = async () => {
    setAFazer(true);
    try { setRes(await onNovaEpoca({ novaEpoca: nova, manterSugestoes: manter })); } finally { setAFazer(false); }
  };
  const lbl = "pf-body block text-xs font-semibold uppercase tracking-wide";
  return (
    <div className="mx-auto max-w-2xl space-y-5">
      <div>
        <h2 className="pf-display text-lg font-semibold" style={{ color: T.text }}>Nova época</h2>
        <p className="pf-body text-sm" style={{ color: T.text3 }}>Prepara a plataforma para a época seguinte. Os clubes, os perfis, os códigos de acesso e as definições mantêm-se.</p>
      </div>
      {epocaAnterior && <p role="status" className="pf-body rounded-md px-3 py-2 text-sm" style={{ backgroundColor: T.blueSoft, color: T.blue }}>Época anterior guardada: {epocaAnterior.epoca}. Os clubes veem o botão «Repetir as equipas de {epocaAnterior.epoca}» ao inscrever.</p>}
      <section className="space-y-3 rounded-xl border p-5" style={{ borderColor: T.line, backgroundColor: T.surface }}>
        <h3 className="pf-display text-base font-semibold" style={{ color: T.text }}>O que vai acontecer</h3>
        <ul className="pf-body list-disc space-y-1 pl-5 text-sm" style={{ color: T.text2 }}>
          <li>A época {AC.epoca} fica <strong>arquivada</strong> na base de dados (inscrições, quadros, perfis).</li>
          <li>As {teams.length} equipas de {nClubes} clubes são retiradas e os quadros ficam vazios.</li>
          <li>Pode guardar as equipas atuais como <strong>sugestão</strong>: cada clube repete a inscrição com um clique.</li>
          <li>O prazo de inscrição é limpo, para definir o novo em Configuração.</li>
        </ul>
        <div>
          <label htmlFor="ne-nova" className={lbl} style={{ color: T.text2 }}>Nova época</label>
          <input id="ne-nova" value={nova} onChange={(e) => setNova(e.target.value)} placeholder="2027/2028" className="pf-mono pf-focus mt-1 w-40 rounded-md border px-3 py-2 text-sm" style={{ borderColor: valida ? T.line : T.danger, color: T.text, backgroundColor: T.surface2 }} />
          {!valida && <p className="pf-body mt-1 text-xs" style={{ color: T.danger }}>Use o formato 2027/2028 e diferente da época atual.</p>}
        </div>
        <label className="pf-body flex items-start gap-2 text-sm" style={{ color: T.text2 }}>
          <input type="checkbox" className="mt-1" checked={manter} onChange={(e) => setManter(e.target.checked)} /> Guardar as equipas atuais como sugestão para os clubes repetirem
        </label>
      </section>
      <section className="space-y-3 rounded-xl border p-5" style={{ borderColor: T.danger, backgroundColor: T.dangerSoft }}>
        <h3 className="pf-display text-base font-semibold" style={{ color: T.danger }}>Confirmar</h3>
        <label className="pf-body flex items-start gap-2 text-sm" style={{ color: T.text }}>
          <input type="checkbox" className="mt-1" checked={copia} onChange={(e) => setCopia(e.target.checked)} /> Já descarreguei a cópia de segurança em Estado do sistema (recomendado).
        </label>
        <div>
          <label htmlFor="ne-conf" className={lbl} style={{ color: T.text2 }}>Escreva {nova || "a nova época"} para confirmar</label>
          <input id="ne-conf" value={confirmacao} onChange={(e) => setConfirmacao(e.target.value)} className="pf-mono pf-focus mt-1 w-40 rounded-md border px-3 py-2 text-sm" style={{ borderColor: T.line, color: T.text, backgroundColor: T.surface2 }} />
        </div>
        <button type="button" disabled={!podeIniciar} onClick={iniciar} className="pf-btn-brand pf-body pf-focus rounded-lg px-5 py-2.5 text-sm font-semibold disabled:cursor-not-allowed disabled:opacity-40" style={{ color: "#FFFFFF" }}>
          {aFazer ? "A arquivar…" : `Começar a época ${nova}`}
        </button>
        {res && (res.ok
          ? <p role="status" className="pf-body text-sm" style={{ color: T.blue }}>Pronto. Época {AC.epoca} aberta; a anterior ficou arquivada. Defina agora o prazo em Configuração.</p>
          : <p role="alert" className="pf-body text-sm" style={{ color: T.danger }}>{res.erro}</p>)}
      </section>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Resultados do 1.º momento (clubes) e 2.º momento por nível (Gabinete)
// ---------------------------------------------------------------------------
const ESTADO_RES = {
  pendente: { txt: "À espera do visitante", bg: "goldSoft", fg: "gold" },
  confirmado: { txt: "Confirmado", bg: "blueSoft", fg: "blue" },
  contestado: { txt: "Contestado", bg: "dangerSoft", fg: "danger" },
};
function PillResultado({ estado }) {
  const e = ESTADO_RES[estado];
  if (!e) return <span className="pf-body rounded-full px-2 py-0.5 text-[11px] font-semibold" style={{ backgroundColor: T.surface2, color: T.text3 }}>Por registar</span>;
  return <span className="pf-body rounded-full px-2 py-0.5 text-[11px] font-semibold" style={{ backgroundColor: T[e.bg], color: T[e.fg] }}>{e.txt}</span>;
}
const SEM_CODIGOS = {}; // força a verificação do código no servidor
const compsMomentos = () => COMPETICOES.filter((c) => c.momentos);

function LinhaJogoCasa({ jogo, res, nomeCasa, nomeFora, onRegistar }) {
  const [gc, setGc] = useState(res ? String(res.gc) : "");
  const [gf, setGf] = useState(res ? String(res.gf) : "");
  const [data, setData] = useState(res && res.data ? res.data : "");
  const [aGravar, setAGravar] = useState(false);
  const [erro, setErro] = useState("");
  const bloqueado = res && res.estado === "confirmado";
  const ok = validarGolos(gc) !== null && validarGolos(gf) !== null;
  const mudou = !res || res.gc !== Number(gc) || res.gf !== Number(gf) || (res.data || "") !== data;
  const gravar = async () => {
    setAGravar(true); setErro("");
    try { await onRegistar(jogo, Number(gc), Number(gf), data); } catch (e) { setErro(mensagemDoErro(e)); } finally { setAGravar(false); }
  };
  const caixa = { borderColor: T.line, color: T.text, backgroundColor: T.surface2 };
  return (
    <li className="rounded-lg border p-3" style={{ borderColor: T.lineSoft }}>
      <div className="flex flex-wrap items-center justify-between gap-2">
        <span className="pf-body text-sm" style={{ color: T.text }}><strong>{nomeCasa}</strong> <span style={{ color: T.text3 }}>vs</span> {nomeFora}</span>
        <PillResultado estado={res && res.estado} />
      </div>
      <div className="mt-2 flex flex-wrap items-center gap-2">
        <label className="sr-only" htmlFor={`gc-${jogo.id}`}>Golos de {nomeCasa}</label>
        <input id={`gc-${jogo.id}`} type="number" inputMode="numeric" min={0} max={99} disabled={bloqueado} value={gc} onChange={(e) => setGc(e.target.value)} className="pf-mono pf-focus w-14 rounded-md border px-2 py-1.5 text-center text-sm" style={caixa} />
        <span aria-hidden="true" style={{ color: T.text3 }}>–</span>
        <label className="sr-only" htmlFor={`gf-${jogo.id}`}>Golos de {nomeFora}</label>
        <input id={`gf-${jogo.id}`} type="number" inputMode="numeric" min={0} max={99} disabled={bloqueado} value={gf} onChange={(e) => setGf(e.target.value)} className="pf-mono pf-focus w-14 rounded-md border px-2 py-1.5 text-center text-sm" style={caixa} />
        <label className="sr-only" htmlFor={`dt-${jogo.id}`}>Data do jogo</label>
        <input id={`dt-${jogo.id}`} type="date" disabled={bloqueado} value={data} onChange={(e) => setData(e.target.value)} className="pf-body pf-focus rounded-md border px-2 py-1.5 text-sm" style={caixa} />
        {!bloqueado && (
          <button type="button" disabled={!ok || !mudou || aGravar} onClick={gravar} className="pf-btn-brand pf-body pf-focus rounded-md px-3 py-1.5 text-sm font-semibold disabled:opacity-40" style={{ color: "#FFFFFF" }}>
            {aGravar ? "A gravar…" : res ? "Corrigir" : "Registar"}
          </button>
        )}
      </div>
      {res && res.estado === "contestado" && <p className="pf-body mt-2 text-xs" style={{ color: T.danger }}>O visitante contestou{res.motivo ? `: “${res.motivo}”` : ""}. Corrija o resultado ou fale com o Gabinete.</p>}
      {erro && <p role="alert" className="pf-body mt-2 text-xs" style={{ color: T.danger }}>{erro}</p>}
    </li>
  );
}

function LinhaJogoFora({ res, nomeCasa, nomeFora, onResponder }) {
  const [motivo, setMotivo] = useState("");
  const [contestar, setContestar] = useState(false);
  const [aGravar, setAGravar] = useState(false);
  const [erro, setErro] = useState("");
  const responder = async (aceita) => {
    setAGravar(true); setErro("");
    try { await onResponder(res.id, aceita, motivo); } catch (e) { setErro(mensagemDoErro(e)); } finally { setAGravar(false); }
  };
  return (
    <li className="rounded-lg border p-3" style={{ borderColor: T.lineSoft }}>
      <div className="flex flex-wrap items-center justify-between gap-2">
        <span className="pf-body text-sm" style={{ color: T.text }}>
          {nomeCasa} {res ? <strong className="pf-mono">{res.gc} – {res.gf}</strong> : <span style={{ color: T.text3 }}>–</span>} <strong>{nomeFora}</strong>
          {res && res.data && <span className="pf-body ml-2 text-xs" style={{ color: T.text3 }}>{res.data.split("-").reverse().join("/")}</span>}
        </span>
        <PillResultado estado={res && res.estado} />
      </div>
      {!res && <p className="pf-body mt-1 text-xs" style={{ color: T.text3 }}>O clube da casa ainda não registou o resultado.</p>}
      {res && res.estado === "pendente" && (
        <div className="mt-2 flex flex-wrap items-center gap-2">
          <button type="button" disabled={aGravar} onClick={() => responder(true)} className="pf-btn-brand pf-body pf-focus rounded-md px-3 py-1.5 text-sm font-semibold disabled:opacity-40" style={{ color: "#FFFFFF" }}>Confirmar</button>
          {!contestar ? (
            <button type="button" onClick={() => setContestar(true)} className="pf-body pf-focus rounded-md border px-3 py-1.5 text-sm" style={{ borderColor: T.line, color: T.text2 }}>Não está certo</button>
          ) : (
            <>
              <label className="sr-only" htmlFor={`mot-${res.id}`}>Motivo</label>
              <input id={`mot-${res.id}`} value={motivo} onChange={(e) => setMotivo(e.target.value)} placeholder="Qual é o resultado certo?" className="pf-body pf-focus min-w-0 flex-1 rounded-md border px-2 py-1.5 text-sm" style={{ borderColor: T.line, color: T.text, backgroundColor: T.surface2 }} />
              <button type="button" disabled={aGravar || !motivo.trim()} onClick={() => responder(false)} className="pf-body pf-focus rounded-md px-3 py-1.5 text-sm font-semibold disabled:opacity-40" style={{ backgroundColor: T.ink, color: "#FFFFFF" }}>Contestar</button>
            </>
          )}
        </div>
      )}
      {erro && <p role="alert" className="pf-body mt-2 text-xs" style={{ color: T.danger }}>{erro}</p>}
    </li>
  );
}

function ResultadosTab({ teamsLabeled, draws, comCodigo }) {
  const [clubeId, setClubeId] = useState("");
  const [codigoInput, setCodigoInput] = useState("");
  const codigoOk = useCodigoOk(clubeId, codigoInput, SEM_CODIGOS, null);
  const [resultados, setResultados] = useState({});
  const [erro, setErro] = useState("");
  const carregar = useCallback(async () => {
    try {
      const lista = await window.dp.resultadosClube(ASSOC.slug, SESSAO_CLUBE.clubeId, SESSAO_CLUBE.codigo);
      setResultados(Object.fromEntries(lista.map((r) => [r.id, r])));
      setErro("");
    } catch (e) { setErro("Não foi possível ler os resultados: " + mensagemDoErro(e)); }
  }, []);
  useEffect(() => { if (codigoOk) carregar(); else setResultados({}); }, [codigoOk, clubeId, carregar]);

  const porId = useMemo(() => Object.fromEntries(teamsLabeled.map((t) => [t.id, t])), [teamsLabeled]);
  const nome = (id) => (porId[id] ? teamLabel(porId[id]) : "?");
  const meus = (t) => porId[t] && porId[t].clubeId === clubeId;
  const registar = async (jogo, gc, gf, data) => {
    await window.dp.registarResultado(ASSOC.slug, SESSAO_CLUBE.clubeId, SESSAO_CLUBE.codigo, { compId: jogo.compId, casaId: jogo.casaId, foraId: jogo.foraId, gc, gf, data });
    await carregar();
  };
  const responder = async (id, aceita, motivo) => {
    await window.dp.responderResultado(ASSOC.slug, SESSAO_CLUBE.clubeId, SESSAO_CLUBE.codigo, id, aceita, motivo);
    await carregar();
  };
  const comps = compsMomentos().filter((c) => draws[c.id] && draws[c.id].modo === "grupos" && teamsLabeled.some((t) => t.competicaoId === c.id && t.clubeId === clubeId));
  const caixa = { borderColor: T.line, backgroundColor: T.surface };
  return (
    <div className="mx-auto max-w-3xl space-y-6">
      <div>
        <h2 className="pf-display text-xl" style={{ color: T.text }}>Resultados do 1.º momento</h2>
        <p className="pf-body mt-1 text-sm" style={{ color: T.text3 }}>
          {compsMomentos().map((c) => nomeCurto(c)).join(" e ")}: o clube da casa regista o resultado de cada jogo e o visitante confirma. Os resultados servem ao Gabinete para formar as séries do 2.º momento por nível e não são públicos.
        </p>
      </div>
      <section className="rounded-2xl border p-5" style={caixa}>
        <h3 className="pf-display text-base" style={{ color: T.text }}>O seu clube</h3>
        <Dropdown value={clubeId} onChange={(v) => { setClubeId(v); setCodigoInput(""); }} options={CLUBES.map((c) => ({ value: c.id, label: c.nome }))} placeholder="Escolher o clube…" style={{ marginTop: 10 }} />
        <CodigoClubeInput clubeId={clubeId} value={codigoInput} onChange={setCodigoInput} ok={codigoOk} temCodigo={comCodigo.includes(clubeId)} />
      </section>
      {erro && <p role="alert" className="pf-body rounded-md px-3 py-2 text-sm" style={{ backgroundColor: T.dangerSoft, color: T.danger }}>{erro}</p>}
      {codigoOk && comps.length === 0 && (
        <p className="pf-body rounded-md px-3 py-2 text-sm" style={{ backgroundColor: T.goldSoft, color: T.gold }}>Este clube não tem equipas em séries de {compsMomentos().map((c) => nomeCurto(c)).join(" ou ")}.</p>
      )}
      {codigoOk && comps.map((c) => {
        const jogos = jogosDoMomento1(c.id, draws[c.id]);
        const casa = jogos.filter((j) => meus(j.casaId));
        const fora = jogos.filter((j) => meus(j.foraId));
        const porConfirmar = fora.filter((j) => resultados[j.id] && resultados[j.id].estado === "pendente").length;
        return (
          <section key={c.id} className="space-y-4 rounded-2xl border p-5" style={caixa}>
            <h3 className="pf-display text-lg" style={{ color: T.text }}>{c.nome}</h3>
            <div>
              <h4 className="pf-body text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Jogos em casa — registar o resultado ({casa.filter((j) => resultados[j.id]).length}/{casa.length})</h4>
              <ul className="mt-2 space-y-2">{casa.map((j) => <LinhaJogoCasa key={j.id} jogo={j} res={resultados[j.id]} nomeCasa={nome(j.casaId)} nomeFora={nome(j.foraId)} onRegistar={registar} />)}</ul>
            </div>
            <div>
              <h4 className="pf-body text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Jogos fora — confirmar{porConfirmar ? ` (${porConfirmar} à espera)` : ""}</h4>
              <ul className="mt-2 space-y-2">{fora.map((j) => <LinhaJogoFora key={j.id} res={resultados[j.id]} nomeCasa={nome(j.casaId)} nomeFora={nome(j.foraId)} onResponder={responder} />)}</ul>
            </div>
          </section>
        );
      })}
    </div>
  );
}

function MomentosTab({ teamsLabeled, draws, momentos, onGuardarMomento }) {
  const comps = compsMomentos();
  const [compId, setCompId] = useState(comps[0] ? comps[0].id : "");
  const comp = compById(compId);
  const [resultados, setResultados] = useState(null);
  const [erro, setErro] = useState("");
  const [numSeries, setNumSeries] = useState(comp ? comp.numSeries || 3 : 3);
  const [proposta, setProposta] = useState(null); // [[teamId…]…]
  const [mensagem, setMensagem] = useState("");
  const carregar = useCallback(async () => {
    try { const l = await window.dp.resultadosGabinete(ASSOC.slug); setResultados(Object.fromEntries(l.map((r) => [r.id, r]))); setErro(""); }
    catch (e) { setErro("Não foi possível ler os resultados: " + mensagemDoErro(e)); }
  }, []);
  useEffect(() => { carregar(); }, [carregar]);
  useEffect(() => { setProposta(null); setMensagem(""); setNumSeries(comp ? comp.numSeries || 3 : 3); }, [compId]);

  const porId = useMemo(() => Object.fromEntries(teamsLabeled.map((t) => [t.id, t])), [teamsLabeled]);
  const nome = (id) => (porId[id] ? teamLabel(porId[id]) : "?");
  const draw = draws[compId];
  const jogos = useMemo(() => jogosDoMomento1(compId, draw), [compId, draw]);
  const res = resultados || {};
  const contagem = { confirmado: 0, pendente: 0, contestado: 0, falta: 0 };
  jogos.forEach((j) => { const r = res[j.id]; contagem[r ? r.estado : "falta"]++; });
  const tabelas = useMemo(() => classificacaoMomento1(compId, draw, res, teamsLabeled), [compId, draw, resultados, teamsLabeled]);
  const ranking = useMemo(() => rankingPorNivel(tabelas), [tabelas]);
  const porRever = Object.values(res).filter((r) => r.compId === compId && r.estado !== "confirmado").sort((a, b) => (a.estado === "contestado" ? -1 : 1));
  const guardado = momentos[compId];
  const vista = proposta || (guardado ? guardado.grupos : null);

  const validar = async (r, gc, gf) => {
    try {
      await window.dp.guardarResultadoGabinete(ASSOC.slug, { ...r, gc, gf, estado: "confirmado", motivo: null });
      await carregar();
    } catch (e) { setErro("Não foi possível gravar: " + mensagemDoErro(e)); }
  };
  const apagar = async (r) => {
    if (!window.confirm(`Apagar o resultado ${nome(r.casaId)} ${r.gc}–${r.gf} ${nome(r.foraId)}?`)) return;
    try { await window.dp.apagarResultadoGabinete(ASSOC.slug, r.id); await carregar(); } catch (e) { setErro("Não foi possível apagar: " + mensagemDoErro(e)); }
  };
  const gerar = () => { setProposta(seriesPorNivel(ranking, numSeries).map((g) => g.map((t) => t.id))); setMensagem(""); };
  const mover = (teamId, para) => setProposta((p) => {
    const base = (p || vista).map((g) => g.filter((id) => id !== teamId));
    base[para] = [...base[para], teamId];
    return base;
  });
  const guardar = () => { onGuardarMomento(compId, { grupos: vista, criadoEm: new Date().toISOString() }); setProposta(null); setMensagem("2.º momento guardado."); };
  const exportar = () => {
    const nivel = Object.fromEntries(ranking.map((l) => [l.id, l]));
    const rows = vista.flatMap((g, gi) => g.map((id) => ({ Prova: comp.nome, "Série (2.º momento)": gi + 1, Equipa: nome(id), "Nível": nivel[id] ? nivel[id].nivel : "", "Série 1.º momento": nivel[id] ? nivel[id].serie : "", "Lugar 1.º momento": nivel[id] ? nivel[id].pos : "", Pontos: nivel[id] ? nivel[id].pts : "", Jogos: nivel[id] ? nivel[id].j : "" })));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), "2.º momento");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ranking.map((l) => ({ "Nível": l.nivel, Equipa: l.label, "Série": l.serie, Lugar: l.pos, J: l.j, V: l.v, E: l.e, D: l.d, GM: l.gm, GS: l.gs, Pts: l.pts }))), "Classificação 1.º momento");
    XLSX.writeFile(wb, `${slugFicheiro()}-${compId}-2-momento.xlsx`);
  };
  const caixa = { borderColor: T.line, backgroundColor: T.surface };
  const sel = "pf-body pf-focus rounded-md border px-2 py-1 text-xs";
  const conflitos = vista ? vista.map((g) => { const c = {}; g.forEach((id) => { const k = porId[id] && porId[id].clubeId; c[k] = (c[k] || 0) + 1; }); return Object.values(c).some((n) => n > 1); }) : [];

  return (
    <div className="mx-auto max-w-5xl space-y-6">
      <div className="flex flex-wrap items-end justify-between gap-3">
        <div>
          <h2 className="pf-display text-lg" style={{ color: T.text }}>2.º momento — séries por nível</h2>
          <p className="pf-body text-sm" style={{ color: T.text3 }}>Com os resultados confirmados do 1.º momento, a plataforma ordena as equipas por nível e forma as séries: as mais fortes juntas, as seguintes juntas…</p>
        </div>
        <div>
          <label htmlFor="mom-prova" className="pf-body block text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Prova</label>
          <select id="mom-prova" value={compId} onChange={(e) => setCompId(e.target.value)} className="pf-body pf-focus mt-1 rounded-md border px-3 py-2 text-sm" style={{ borderColor: T.line, color: T.text, backgroundColor: T.surface2 }}>
            {comps.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
          </select>
        </div>
      </div>
      {erro && <p role="alert" className="pf-body rounded-md px-3 py-2 text-sm" style={{ backgroundColor: T.dangerSoft, color: T.danger }}>{erro}</p>}
      {(!draw || draw.modo !== "grupos") ? (
        <p className="pf-body text-sm" style={{ color: T.text3 }}>Esta prova ainda não tem séries do 1.º momento.</p>
      ) : (
        <>
          <section className="rounded-2xl border p-5" style={caixa}>
            <h3 className="pf-display text-base" style={{ color: T.text }}>Resultados do 1.º momento</h3>
            <div className="mt-3 grid grid-cols-2 gap-2 sm:grid-cols-4">
              {[["Confirmados", contagem.confirmado, T.blue], ["À espera do visitante", contagem.pendente, T.gold], ["Contestados", contagem.contestado, T.danger], ["Por registar", contagem.falta, T.text3]].map(([l, n, c]) => (
                <div key={l} className="rounded-xl border p-3" style={{ borderColor: T.lineSoft }}><p className="pf-display text-2xl" style={{ color: c }}>{n}</p><p className="pf-body text-xs" style={{ color: T.text3 }}>{l}</p></div>
              ))}
            </div>
            {resultados === null && <p className="pf-body mt-3 text-sm" style={{ color: T.text3 }}>A carregar…</p>}
            {porRever.length > 0 && (
              <div className="mt-4">
                <h4 className="pf-body text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Por rever ({porRever.length})</h4>
                <ul className="mt-2 space-y-2">
                  {porRever.map((r) => <LinhaRevisao key={r.id} r={r} nomeCasa={nome(r.casaId)} nomeFora={nome(r.foraId)} onValidar={validar} onApagar={apagar} />)}
                </ul>
              </div>
            )}
          </section>

          <section className="rounded-2xl border p-5" style={caixa}>
            <h3 className="pf-display text-base" style={{ color: T.text }}>Classificação do 1.º momento</h3>
            <div className="mt-3 grid gap-3 md:grid-cols-3">
              {tabelas.map((t) => (
                <div key={t.serie} role="region" tabIndex={0} aria-label={`Série ${t.serie}`} className="overflow-x-auto rounded-xl border" style={{ borderColor: T.lineSoft }}>
                  <table className="pf-body w-full text-xs" style={{ color: T.text }}>
                    <caption className="px-3 pt-2 text-left text-xs font-semibold uppercase" style={{ color: T.text3 }}>Série {t.serie}</caption>
                    <thead style={{ color: T.text3 }}><tr><th scope="col" className="px-2 py-1 text-left">#</th><th scope="col" className="px-2 py-1 text-left">Equipa</th><th scope="col" className="px-2 py-1 text-right">J</th><th scope="col" className="px-2 py-1 text-right">DG</th><th scope="col" className="px-2 py-1 text-right">Pts</th></tr></thead>
                    <tbody>{t.linhas.map((l) => <tr key={l.id} style={{ borderTop: `1px solid ${T.lineSoft}` }}><td className="px-2 py-1">{l.j ? l.pos : "–"}</td><td className="px-2 py-1">{l.label}</td><td className="pf-mono px-2 py-1 text-right">{l.j}</td><td className="pf-mono px-2 py-1 text-right">{l.dg}</td><td className="pf-mono px-2 py-1 text-right font-semibold">{l.pts}</td></tr>)}</tbody>
                  </table>
                </div>
              ))}
            </div>
            <p className="pf-body mt-2 text-xs" style={{ color: T.text3 }}>Só contam resultados confirmados. Nível: primeiro os 1.os de cada série, depois os 2.os…; entre equipas do mesmo lugar desempata pontos por jogo, diferença de golos por jogo e golos marcados por jogo.</p>
          </section>

          <section className="rounded-2xl border p-5" style={caixa}>
            <div className="flex flex-wrap items-end justify-between gap-3">
              <h3 className="pf-display text-base" style={{ color: T.text }}>Séries do 2.º momento {guardado && !proposta && <span className="pf-body text-xs font-normal" style={{ color: T.blue }}>· guardadas em {guardado.criadoEm.slice(0, 10).split("-").reverse().join("/")}</span>}</h3>
              <div className="flex flex-wrap items-end gap-2">
                <div>
                  <label htmlFor="mom-n" className="pf-body block text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>N.º de séries</label>
                  <input id="mom-n" type="number" min={1} max={8} value={numSeries} onChange={(e) => setNumSeries(Math.max(1, Math.min(8, Number(e.target.value) || 1)))} className="pf-body pf-focus mt-1 w-20 rounded-md border px-2 py-1.5 text-sm" style={{ borderColor: T.line, color: T.text, backgroundColor: T.surface2 }} />
                </div>
                <button type="button" onClick={gerar} className="pf-body pf-focus rounded-md px-3 py-2 text-sm font-semibold" style={{ backgroundColor: T.ink, color: "#FFFFFF" }}>{vista ? "Gerar de novo" : "Gerar séries por nível"}</button>
              </div>
            </div>
            {contagem.falta + contagem.pendente + contagem.contestado > 0 && <p className="pf-body mt-2 text-xs" style={{ color: T.gold }}>Atenção: ainda há {contagem.falta + contagem.pendente + contagem.contestado} jogo(s) sem resultado confirmado — a ordem por nível pode mudar.</p>}
            {vista && (
              <>
                <div className="mt-4 grid gap-3 md:grid-cols-3">
                  {vista.map((g, gi) => (
                    <div key={gi} className="rounded-xl border p-3" style={{ borderColor: conflitos[gi] ? T.danger : T.lineSoft }}>
                      <p className="pf-display text-sm" style={{ color: T.text }}>Série {gi + 1} <span className="pf-body text-xs font-normal" style={{ color: T.text3 }}>· {g.length} equipas</span></p>
                      {conflitos[gi] && <p className="pf-body text-xs" style={{ color: T.danger }}>Duas equipas do mesmo clube nesta série.</p>}
                      <ul className="mt-2 space-y-1">
                        {g.map((id) => {
                          const n = ranking.find((l) => l.id === id);
                          return (
                            <li key={id} className="flex items-center justify-between gap-2">
                              <span className="pf-body text-sm" style={{ color: T.text }}><span className="pf-mono text-xs" style={{ color: T.text3 }}>{n ? n.nivel : "–"}.</span> {nome(id)}</span>
                              <label className="sr-only" htmlFor={`mv-${id}`}>Mudar {nome(id)} de série</label>
                              <select id={`mv-${id}`} value={gi} onChange={(e) => mover(id, Number(e.target.value))} className={sel} style={{ borderColor: T.line, color: T.text2, backgroundColor: T.surface2 }}>
                                {vista.map((_, k) => <option key={k} value={k}>Série {k + 1}</option>)}
                              </select>
                            </li>
                          );
                        })}
                      </ul>
                    </div>
                  ))}
                </div>
                <div className="mt-4 flex flex-wrap gap-2">
                  {proposta && <button type="button" onClick={guardar} className="pf-btn-brand pf-body pf-focus rounded-md px-4 py-2 text-sm font-semibold" style={{ color: "#FFFFFF" }}>Guardar 2.º momento</button>}
                  {proposta && guardado && <button type="button" onClick={() => setProposta(null)} className="pf-body pf-focus rounded-md border px-3 py-2 text-sm" style={{ borderColor: T.line, color: T.text2 }}>Voltar ao guardado</button>}
                  <button type="button" onClick={exportar} className="pf-body pf-focus flex items-center gap-1.5 rounded-md border px-3 py-2 text-sm" style={{ borderColor: T.line, color: T.text2 }}><FileDown size={14} aria-hidden="true" /> Excel</button>
                </div>
              </>
            )}
            {mensagem && <p role="status" className="pf-body mt-2 text-sm" style={{ color: T.blue }}>{mensagem}</p>}
          </section>
        </>
      )}
    </div>
  );
}

function LinhaRevisao({ r, nomeCasa, nomeFora, onValidar, onApagar }) {
  const [gc, setGc] = useState(String(r.gc));
  const [gf, setGf] = useState(String(r.gf));
  const ok = validarGolos(gc) !== null && validarGolos(gf) !== null;
  const caixa = { borderColor: T.line, color: T.text, backgroundColor: T.surface2 };
  return (
    <li className="rounded-lg border p-3" style={{ borderColor: r.estado === "contestado" ? T.danger : T.lineSoft }}>
      <div className="flex flex-wrap items-center justify-between gap-2">
        <span className="pf-body text-sm" style={{ color: T.text }}>{nomeCasa} <strong className="pf-mono">{r.gc} – {r.gf}</strong> {nomeFora}</span>
        <PillResultado estado={r.estado} />
      </div>
      {r.motivo && <p className="pf-body mt-1 text-xs" style={{ color: T.danger }}>Motivo do visitante: “{r.motivo}”</p>}
      <div className="mt-2 flex flex-wrap items-center gap-2">
        <label className="sr-only" htmlFor={`rgc-${r.id}`}>Golos de {nomeCasa}</label>
        <input id={`rgc-${r.id}`} type="number" min={0} max={99} value={gc} onChange={(e) => setGc(e.target.value)} className="pf-mono pf-focus w-14 rounded-md border px-2 py-1 text-center text-sm" style={caixa} />
        <span aria-hidden="true">–</span>
        <label className="sr-only" htmlFor={`rgf-${r.id}`}>Golos de {nomeFora}</label>
        <input id={`rgf-${r.id}`} type="number" min={0} max={99} value={gf} onChange={(e) => setGf(e.target.value)} className="pf-mono pf-focus w-14 rounded-md border px-2 py-1 text-center text-sm" style={caixa} />
        <button type="button" disabled={!ok} onClick={() => onValidar(r, Number(gc), Number(gf))} className="pf-btn-brand pf-body pf-focus rounded-md px-3 py-1 text-sm font-semibold disabled:opacity-40" style={{ color: "#FFFFFF" }}>Validar</button>
        <button type="button" onClick={() => onApagar(r)} className="pf-body pf-focus rounded-md border px-3 py-1 text-sm" style={{ borderColor: T.line, color: T.text2 }}>Apagar</button>
      </div>
    </li>
  );
}

function EstadoSistemaTab({ gravacao, onGuardarAgora, payloadAtual, resumo }) {
  const [teste, setTeste] = useState(null); // null | "a correr" | { passos, ms }
  const [erros, setErros] = useState(null);
  const [mensagem, setMensagem] = useState("");
  const fmt = (iso) => (iso ? new Intl.DateTimeFormat("pt-PT", { day: "2-digit", month: "2-digit", hour: "2-digit", minute: "2-digit", second: "2-digit" }).format(new Date(iso)) : "—");
  const carregarErros = useCallback(async () => {
    try {
      setErros(await window.dp.lerErros(ASSOC.slug));
    } catch (e) { setErros("falhou"); }
  }, []);
  useEffect(() => { carregarErros(); }, [carregarErros]);

  const testarLigacao = async () => {
    setTeste("a correr");
    const passos = [];
    const t0 = performance.now();
    try {
      await window.dp.testar();
      passos.push({ ok: true, texto: "Ligação ao servidor" });
      await window.dp.carregar(ASSOC.slug);
      passos.push({ ok: true, texto: "Ler os dados públicos" });
      await window.dp.carregarGabinete(ASSOC.slug);
      passos.push({ ok: true, texto: "Ler os dados do Gabinete (com a sua conta)" });
    } catch (e) {
      passos.push({ ok: false, texto: "Falhou", detalhe: mensagemDoErro(e) });
    }
    setTeste({ passos, ms: Math.round(performance.now() - t0) });
  };

  const descarregarCopia = () => {
    try {
      const corpo = JSON.stringify({ aplicacao: "DistritalPro", associacao: ASSOC.slug, criadoEm: new Date().toISOString(), estado: JSON.parse(payloadAtual()) }, null, 1);
      const url = URL.createObjectURL(new Blob([corpo], { type: "application/json" }));
      const a = document.createElement("a");
      a.href = url; a.download = `copia-seguranca-${slugFicheiro()}-${new Date().toISOString().slice(0, 10)}.json`;
      document.body.appendChild(a); a.click(); a.remove(); URL.revokeObjectURL(url);
      setMensagem("Cópia descarregada. Guarde-a num local seguro: contém emails, moradas e códigos cifrados dos clubes.");
    } catch (e) { setMensagem("Não foi possível criar a cópia: " + mensagemDoErro(e)); }
  };
  const limparErros = async () => {
    try { await window.dp.limparErros(ASSOC.slug); setErros([]); } catch (e) { setMensagem("Não foi possível limpar: " + mensagemDoErro(e)); }
  };

  const causa = gravacao.erro ? causaProvavel(gravacao.erro.msg) : null;
  const caixa = { borderColor: T.line, backgroundColor: T.surface };
  const kbTexto = gravacao.kb ? `${gravacao.kb} KB` : "—";
  return (
    <div className="mx-auto max-w-3xl space-y-5">
      <div>
        <h2 className="pf-display text-lg font-semibold" style={{ color: T.text }}>Estado do sistema</h2>
        <p className="pf-body mt-1 text-sm" style={{ color: T.text2 }}>Veja se as alterações estão a ser guardadas e se algum clube teve problemas.</p>
      </div>

      <section aria-labelledby="sis-gravacao" className="rounded-lg border p-4" style={{ ...caixa, borderColor: gravacao.erro ? T.danger : T.line }}>
        <h3 id="sis-gravacao" className="pf-display flex items-center gap-2 text-base font-semibold" style={{ color: T.text }}>
          {gravacao.erro ? <X size={16} aria-hidden="true" style={{ color: T.danger }} /> : <CheckCircle2 size={16} aria-hidden="true" style={{ color: T.blue }} />}
          Gravação dos dados — {gravacao.erro ? "com problemas" : gravacao.ultimaOk ? "a funcionar" : "ainda sem gravação nesta sessão"}
        </h3>
        <dl className="pf-body mt-3 grid grid-cols-2 gap-y-1 text-sm" style={{ color: T.text2 }}>
          <dt>Última gravação com sucesso</dt><dd style={{ color: T.text }}>{fmt(gravacao.ultimaOk)}</dd>
          <dt>Tamanho dos dados guardados</dt><dd style={{ color: T.text }}>{kbTexto}</dd>
          <dt>Clubes registados · equipas · códigos</dt><dd style={{ color: T.text }}>{resumo.clubes} · {resumo.equipas} · {resumo.codigos}</dd>
        </dl>
        {gravacao.erro && (
          <div className="mt-3 rounded-md border p-3" style={{ borderColor: T.danger, backgroundColor: T.dangerSoft }}>
            <p className="pf-body text-sm font-semibold" style={{ color: T.text }}>{gravacao.erro.tipo === "leitura" ? "Não foi possível carregar os dados guardados" : causa.titulo}</p>
            {gravacao.erro.tipo === "leitura" && <p className="pf-body mt-1 text-sm" style={{ color: T.text2 }}>Por segurança, a gravação ficou suspensa para não apagar os dados que já estão guardados. {causa.titulo}. Recarregue a página quando o problema estiver resolvido.</p>}
            <ul className="pf-body mt-1.5 list-disc space-y-1 pl-5 text-sm" style={{ color: T.text2 }}>{causa.passos.map((p) => <li key={p}>{p}</li>)}</ul>
            <p className="pf-mono mt-2 break-words text-[11px]" style={{ color: T.text3 }}>Mensagem técnica ({fmt(gravacao.erro.hora)}): {gravacao.erro.msg}</p>
          </div>
        )}
        <div className="mt-3 flex flex-wrap gap-2">
          <button type="button" onClick={onGuardarAgora} disabled={gravacao.bloqueada} className="pf-btn-brand pf-focus rounded-md px-3 py-1.5 text-sm font-semibold disabled:opacity-50" style={{ color: "#FFFFFF" }}>Guardar agora</button>
          <button type="button" onClick={testarLigacao} className="pf-focus rounded-md border px-3 py-1.5 text-sm font-semibold" style={{ borderColor: T.line, color: T.text2 }}>Testar ligação</button>
          {gravacao.bloqueada && <button type="button" onClick={() => window.location.reload()} className="pf-focus rounded-md border px-3 py-1.5 text-sm font-semibold" style={{ borderColor: T.line, color: T.text2 }}>Recarregar a página</button>}
        </div>
        {teste && (
          <div className="pf-body mt-3 text-sm" role="status" aria-live="polite" style={{ color: T.text2 }}>
            {teste === "a correr" ? "A testar…" : (
              <>
                <ul className="space-y-0.5">{teste.passos.map((p) => <li key={p.texto}>{p.ok ? "✓" : "✗"} {p.texto}{p.detalhe ? ` — ${p.detalhe}` : ""}</li>)}</ul>
                <p className="mt-1 text-xs" style={{ color: T.text3 }}>{teste.passos.every((p) => p.ok) ? `Tudo bem — resposta em ${teste.ms} ms.` : "A ligação falhou. " + causaProvavel(teste.passos.find((p) => !p.ok).detalhe).titulo + "."}</p>
              </>
            )}
          </div>
        )}
      </section>

      <section aria-labelledby="sis-erros" className="rounded-lg border p-4" style={caixa}>
        <div className="flex items-center justify-between gap-2">
          <h3 id="sis-erros" className="pf-display text-base font-semibold" style={{ color: T.text }}>Erros registados pelos utilizadores</h3>
          <div className="flex gap-2">
            <button type="button" onClick={carregarErros} className="pf-focus rounded-md border px-2.5 py-1 text-xs font-semibold" style={{ borderColor: T.line, color: T.text2 }}>Atualizar</button>
            <button type="button" onClick={limparErros} disabled={!Array.isArray(erros) || !erros.length} className="pf-focus rounded-md border px-2.5 py-1 text-xs font-semibold disabled:opacity-50" style={{ borderColor: T.line, color: T.text2 }}>Limpar</button>
          </div>
        </div>
        {erros === null && <p className="pf-body mt-2 text-sm" style={{ color: T.text3 }}>A carregar…</p>}
        {erros === "falhou" && <p className="pf-body mt-2 text-sm" style={{ color: T.danger }}>Não foi possível ler o registo de erros.</p>}
        {Array.isArray(erros) && !erros.length && <p className="pf-body mt-2 text-sm" style={{ color: T.text2 }}>Nenhum erro registado. 🎉</p>}
        {Array.isArray(erros) && erros.length > 0 && (
          <ul className="pf-mono mt-2 max-h-72 space-y-1.5 overflow-y-auto text-[11px]" style={{ color: T.text2 }} tabIndex={0} aria-label="Lista de erros">
            {[...erros].reverse().map((e, i) => <li key={i} className="break-words rounded border px-2 py-1" style={{ borderColor: T.lineSoft }}><span style={{ color: T.text3 }}>{fmt(e.t)} · {e.o}</span><br />{e.m}</li>)}
          </ul>
        )}
      </section>

      <section aria-labelledby="sis-copia" className="rounded-lg border p-4" style={caixa}>
        <h3 id="sis-copia" className="pf-display text-base font-semibold" style={{ color: T.text }}>Cópia de segurança</h3>
        <p className="pf-body mt-1 text-sm" style={{ color: T.text2 }}>Descarregue uma cópia de tudo (clubes, equipas, quadros, calendários). Recomendado antes de mexer nos sorteios e no fim de cada fase.</p>
        <button type="button" onClick={descarregarCopia} className="pf-focus mt-3 flex items-center gap-1.5 rounded-md border px-3 py-1.5 text-sm font-semibold" style={{ borderColor: T.line, color: T.text2 }}><FileDown size={15} aria-hidden="true" /> Descarregar cópia (.json)</button>
        {mensagem && <p className="pf-body mt-2 text-sm" role="status" style={{ color: T.text2 }}>{mensagem}</p>}
      </section>

      <section aria-labelledby="sis-externa" className="rounded-lg border p-4" style={caixa}>
        <h3 id="sis-externa" className="pf-display text-base font-semibold" style={{ color: T.text }}>Alertas automáticos (recomendado)</h3>
        <ul className="pf-body mt-2 list-disc space-y-1.5 pl-5 text-sm" style={{ color: T.text2 }}>
          <li>No GitHub do projeto, o ficheiro <span className="pf-mono">.github/workflows/manter-ativo.yml</span> verifica todos os dias se a base de dados responde. Se falhar, o GitHub envia um email ao dono do repositório. Também ajuda a que o Supabase gratuito não pause por inatividade.</li>
          <li>Pode ainda criar um monitor gratuito em <span className="pf-mono">uptimerobot.com</span> com o endereço desta página: avisa por email se o site deixar de abrir.</li>
          <li>Os testes automáticos (separador Actions do GitHub) mostram um visto verde se as regras de sorteio e calendário continuam certas depois de cada alteração.</li>
        </ul>
      </section>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Tab — Ajuda: guia passo a passo para os clubes + perguntas frequentes.
// (No Gabinete aparece também a lista de verificação de início de época.)
// As perguntas usam <details>/<summary>: funcionam com teclado e leitores de ecrã.
// ---------------------------------------------------------------------------
function AjudaTab({ modoGabinete }) {
  const prazo = AC.prazoInscricao ? new Date(AC.prazoInscricao + "T00:00:00") : null;
  const prazoTexto = prazo ? new Intl.DateTimeFormat("pt-PT", { day: "2-digit", month: "long", year: "numeric" }).format(prazo) : null;
  const contacto = (
    <>
      {AC.emailGabinete && <a href={`mailto:${AC.emailGabinete}`} className="pf-focus underline" style={{ color: T.text }}>{AC.emailGabinete}</a>}
      {AC.emailGabinete && AC.telefoneGabinete && " · "}
      {AC.telefoneGabinete && <a href={`tel:${AC.telefoneGabinete.replace(/\s/g, "")}`} className="pf-focus underline" style={{ color: T.text }}>{AC.telefoneGabinete}</a>}
    </>
  );
  const passos = [
    ["Escolha a associação", `No separador "Registar clube", escolha ${AC.sigla} (a associação a que o seu clube pertence).`],
    ["Escolha o clube e escreva o código", `Selecione o seu clube e escreva o código que o Gabinete Técnico enviou para o email oficial do clube. O código tem 10 caracteres (por exemplo, K7M2P-9XQ4R).`],
    ["Preencha os dados do clube", "Email, morada, campo principal e secundário, e as cores dos equipamentos (principal, secundário e guarda-redes). Só tem de o fazer uma vez; pode alterar mais tarde."],
    ["Escolha os escalões e o número de equipas", "Use os botões + e − em cada escalão. As taças e ligas opcionais estão na zona \"opcional\"."],
    ["Confirme", "Depois de confirmar, as equipas entram logo nas provas e vê em que série ou grupo ficaram. O Gabinete publica os calendários mais tarde."],
  ];
  const perguntas = [
    ["Não recebi o código ou perdi-o. O que faço?", <>Peça um novo ao Gabinete Técnico: {contacto}. O código é pessoal do clube; o Gabinete pode consultá-lo e voltar a enviá-lo.</>],
    ["Posso inscrever mais do que uma equipa no mesmo escalão?", <>Sim. Basta aumentar o número no escalão. As equipas ficam identificadas como A, B, C… e, nas provas com séries, são colocadas em séries diferentes.</>],
    ["Até quando posso inscrever-me?", prazoTexto ? <>O prazo de inscrição indicado pela {AC.sigla} é <strong>{prazoTexto}</strong>. Depois dessa data, contacte o Gabinete.</> : <>O prazo é definido pela {AC.sigla}. Em caso de dúvida, contacte o Gabinete: {contacto}.</>],
    ["Posso alterar ou retirar uma equipa depois de confirmar?", <>Pode inscrever mais equipas a qualquer momento. Para retirar ou corrigir uma inscrição, contacte o Gabinete Técnico: {contacto}.</>],
    ["O que são os pedidos de desencontro?", <>São pedidos para que duas equipas (por exemplo, do mesmo clube ou do mesmo campo) não joguem em casa na mesma jornada. Pode fazê-los na inscrição, na zona "opcional". O Gabinete ajusta os mandos de campo em conformidade.</>],
    ["Para que servem as cores dos equipamentos?", <>Para o Gabinete e os adversários saberem as cores do seu clube e evitar coincidências nos jogos. Pode escolher camisola, calções e meias, com uma ou duas cores, a lisa, às listas ou aos meios.</>],
    ["Alguns escalões incluem uma Taça. É obrigatório?", <>Em alguns escalões a participação na Taça é obrigatória segundo o regulamento: nesses casos a inscrição já a inclui. Nos restantes, a Taça é opcional.</>],
    ["Posso usar a plataforma no telemóvel?", <>Sim, a plataforma funciona no telemóvel, no tablet e no computador. Nos ecrãs pequenos, deslize o menu de separadores para o lado para ver todas as secções.</>],
    ["Quem vê os dados do meu clube?", <>Os dados do clube servem para a {AC.sigla} organizar as competições. Os calendários publicados são públicos; o email, a morada e o código do clube só são mostrados ao Gabinete Técnico.</>],
  ];
  const caixa = { borderColor: T.line, backgroundColor: T.surface };
  return (
    <div className="mx-auto max-w-3xl">
      <h2 className="pf-display text-xl font-semibold" style={{ color: T.text }}>Ajuda</h2>
      <p className="pf-body mt-1 text-sm" style={{ color: T.text2 }}>Guia rápido e respostas às dúvidas mais frequentes.</p>

      <section aria-labelledby="ajuda-passos" className="mt-6">
        <h3 id="ajuda-passos" className="pf-display text-base font-semibold" style={{ color: T.text }}>Como inscrever o seu clube</h3>
        <ol className="mt-3 space-y-3">
          {passos.map(([t, d], i) => (
            <li key={t} className="flex gap-3 rounded-lg border p-4" style={caixa}>
              <span aria-hidden="true" className="pf-mono flex h-7 w-7 shrink-0 items-center justify-center rounded-full text-sm font-semibold" style={{ backgroundColor: T.brandSoft, color: T.brandText }}>{i + 1}</span>
              <div>
                <p className="pf-body text-sm font-semibold" style={{ color: T.text }}><span className="sr-only">Passo {i + 1}: </span>{t}</p>
                <p className="pf-body mt-0.5 text-sm" style={{ color: T.text2 }}>{d}</p>
              </div>
            </li>
          ))}
        </ol>
      </section>

      <section aria-labelledby="ajuda-faq" className="mt-8">
        <h3 id="ajuda-faq" className="pf-display text-base font-semibold" style={{ color: T.text }}>Perguntas frequentes</h3>
        <div className="mt-3 space-y-2">
          {perguntas.map(([q, r]) => (
            <details key={q} className="rounded-lg border" style={caixa}>
              <summary className="pf-body pf-focus cursor-pointer select-none px-4 py-3 text-sm font-medium" style={{ color: T.text }}>{q}</summary>
              <div className="pf-body px-4 pb-4 text-sm" style={{ color: T.text2 }}>{r}</div>
            </details>
          ))}
        </div>
      </section>

      {modoGabinete && (
        <section aria-labelledby="ajuda-gabinete" className="mt-8">
          <h3 id="ajuda-gabinete" className="pf-display text-base font-semibold" style={{ color: T.text }}>Início de época — lista de verificação do Gabinete</h3>
          <ol className="pf-body mt-3 list-decimal space-y-1.5 rounded-lg border py-4 pl-9 pr-4 text-sm" style={{ ...caixa, color: T.text2 }}>
            <li><strong style={{ color: T.text }}>Configuração:</strong> confirme nome, época, prazo, contactos e concelhos.</li>
            <li><strong style={{ color: T.text }}>Códigos dos clubes:</strong> gere um código por clube e envie-o para o email oficial.</li>
            <li><strong style={{ color: T.text }}>Clubes registados / Equipas inscritas:</strong> acompanhe as inscrições; retire equipas se for preciso.</li>
            <li><strong style={{ color: T.text }}>Quadros competitivos:</strong> reveja as séries propostas e ajuste à mão o que for necessário.</li>
            <li><strong style={{ color: T.text }}>Calendário (gestão):</strong> confirme datas e desencontros e publique. Exporte para Excel ou PDF se precisar.</li>
            <li><strong style={{ color: T.text }}>Estado do sistema:</strong> confirme que as alterações estão a ser guardadas (ver canto superior direito).</li>
          </ol>
        </section>
      )}

      <p className="pf-body mt-8 rounded-lg border p-4 text-sm" style={{ ...caixa, color: T.text2 }}>
        Não encontrou o que procurava? Fale com o Gabinete Técnico da {AC.sigla}: {contacto}
      </p>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Página de entrada — explica a plataforma e encaminha para as duas áreas
// públicas (boletim de inscrição e calendários publicados).
// ---------------------------------------------------------------------------
function LandingPage({ teamsLabeled, draws, publicados }) {
  const nClubes = new Set(teamsLabeled.map((t) => t.clubeId)).size;
  const nEquipas = teamsLabeled.length;
  const nProvasComEquipas = new Set(teamsLabeled.map((t) => t.competicaoId)).size;

  const stats = [
    { label: "Clubes inscritos", valor: nClubes },
    { label: "Equipas inscritas", valor: nEquipas },
    { label: "Provas com equipas", valor: nProvasComEquipas },
    { label: "Escalões em disputa", valor: COMPETICOES.length },
  ];

  const prazo = AC.prazoInscricao ? new Date(AC.prazoInscricao + "T00:00:00") : null;
  const prazoTexto = prazo ? new Intl.DateTimeFormat("pt-PT", { day: "2-digit", month: "long", year: "numeric" }).format(prazo) : "";
  const prazoPassado = !prazo || prazo < new Date();

  const passos = [
    { n: 1, titulo: "O Gabinete envia o código", texto: `Cada clube recebe da ${AC.sigla}, no email oficial, um código próprio e secreto.` },
    { n: 2, titulo: "O clube regista-se", texto: "Com o código, o clube indica o email, a morada, os campos de jogo e as cores dos equipamentos." },
    { n: 3, titulo: "Escolhe escalões e equipas", texto: "Marca os escalões em que participa e quantas equipas tem em cada um." },
    { n: 4, titulo: "As provas compõem-se sozinhas", texto: "Séries por proximidade, liga única ou quadro das taças, conforme o regulamento de cada prova." },
    { n: 5, titulo: "Calendários e resultados", texto: "Jornadas, datas e resultados consultam-se no Centro de Resultados da FPF." },
  ];

  return (
    <div>
      {!prazoPassado && (
        <div className="mx-auto mb-5 flex max-w-5xl items-center gap-2 rounded-full border px-4 py-2.5" style={{ borderColor: T.gold, backgroundColor: T.goldSoft }}>
          <CalendarDays size={16} style={{ color: T.gold }} />
          <p className="pf-body text-sm" style={{ color: T.gold }}>
            Prazo de entrega dos boletins de inscrição: <span className="font-semibold">{prazoTexto}</span>
          </p>
        </div>
      )}

      <section className="pf-hero relative mx-auto max-w-5xl overflow-hidden px-6 py-10 sm:px-12 sm:py-14" style={{ borderRadius: 28, backgroundColor: "#A12636", backgroundImage: "linear-gradient(140deg, #B12B3D 0%, #8A1F2E 45%, #4E0F18 100%)", boxShadow: "0 30px 70px -30px rgba(91,18,28,.75)" }}>
        <div aria-hidden="true" className="pointer-events-none absolute inset-0" style={{ backgroundImage: "linear-gradient(rgba(255,255,255,.07) 2px, transparent 2px), linear-gradient(90deg, rgba(255,255,255,.07) 2px, transparent 2px)", backgroundSize: "100% 50%, 50% 100%" }} />
        <div aria-hidden="true" className="pointer-events-none absolute left-1/2 top-1/2 h-56 w-56 -translate-x-1/2 -translate-y-1/2 rounded-full" style={{ border: "2px solid rgba(255,255,255,.07)" }} />
        <div className="relative">
          <p className="pf-body inline-flex items-center gap-2 rounded-full px-3 py-1 text-[11px] font-bold uppercase tracking-widest" style={{ backgroundColor: "rgba(255,255,255,.14)", color: "#FFFFFF" }}>
            <span className="h-1.5 w-1.5 rounded-full" style={{ backgroundColor: "#FFFFFF" }} /> {AC.sigla} · Época {AC.epoca}
          </p>
          <h2 className="pf-display pf-hero-titulo mt-5" style={{ color: "#FFFFFF", lineHeight: 1.02 }}>
            Inscreve<br />o teu clube<br /><span style={{ color: "#FFFFFF", textDecoration: "underline", textDecorationColor: "rgba(255,255,255,.4)", textDecorationThickness: "0.08em", textUnderlineOffset: "0.14em" }}>em minutos.</span>
          </h2>
          <p className="pf-body mt-5 max-w-md text-base" style={{ color: "#FFEDEA" }}>
            Escolhe o clube, confirma os dados e marca as equipas.
          </p>
        </div>
        <div className="pf-hero-logo relative">
          <div style={{ width: 240, height: 240, margin: "0 auto", display: "flex", alignItems: "center", justifyContent: "center", borderRadius: 32, backgroundColor: "#FFFFFF", padding: 30, boxShadow: "0 30px 60px -20px rgba(0,0,0,.55)", transform: "rotate(-4deg)" }}>
            <img src={LOGO_SRC} alt="" style={{ width: "100%", height: "100%", objectFit: "contain" }} />
          </div>
        </div>
      </section>

      <div className="mx-auto mt-6 grid max-w-5xl grid-cols-2 gap-3 sm:grid-cols-4">
        {stats.map((s, i) => (
          <div key={s.label} className="rounded-2xl p-5" style={{ backgroundColor: i === 0 ? T.ink : T.surface, border: i === 0 ? "none" : `1px solid ${T.line}` }}>
            <p className="pf-display text-4xl" style={{ color: i === 0 ? "#FFFFFF" : T.text }}>{s.valor}</p>
            <p className="pf-body mt-1 text-xs font-semibold uppercase tracking-wide" style={{ color: i === 0 ? "#D9C9C5" : T.text3 }}>{s.label}</p>
          </div>
        ))}
      </div>

      <div className="mx-auto mt-16 max-w-5xl">
        <p className="pf-body text-xs font-bold uppercase tracking-widest" style={{ color: T.brandText }}>Como funciona</p>
        <h2 className="pf-display mt-1 text-2xl sm:text-3xl" style={{ color: T.text }}>Do código à série, sem papéis.</h2>
        <ol className="mt-6 grid gap-3 sm:grid-cols-2 lg:grid-cols-5">
          {passos.map((p) => (
            <li key={p.n} className="relative overflow-hidden rounded-2xl border p-5" style={{ borderColor: T.line, backgroundColor: T.surface }}>
              <span aria-hidden="true" className="pf-display pointer-events-none absolute right-3 top-1 text-6xl leading-none" style={{ color: T.brandSoft }}>{p.n}</span>
              <span className="pf-display relative flex h-9 w-9 items-center justify-center rounded-xl text-sm" style={{ backgroundColor: T.brand, color: "#FFFFFF" }}>{p.n}</span>
              <h3 className="pf-display relative mt-4 text-base" style={{ color: T.text }}>{p.titulo}</h3>
              <p className="pf-body relative mt-1 text-sm" style={{ color: T.text3 }}>{p.texto}</p>
            </li>
          ))}
        </ol>
      </div>

      <div className="mx-auto mt-12 flex max-w-5xl flex-wrap items-center justify-between gap-3 rounded-2xl px-6 py-5" style={{ backgroundColor: T.ink }}>
        <p className="pf-display text-lg" style={{ color: "#FFFFFF" }}>Dúvidas sobre a inscrição?</p>
        <p className="pf-body text-sm" style={{ color: "#E8DCD9" }}>
          Gabinete Técnico
          {AC.emailGabinete && <> · <a href={`mailto:${AC.emailGabinete}`} className="pf-focus font-semibold underline" style={{ color: "#FFFFFF" }}>{AC.emailGabinete}</a></>}
          {AC.telefoneGabinete && <> · <a href={`tel:${AC.telefoneGabinete.replace(/\s/g, "")}`} className="pf-focus font-semibold underline" style={{ color: "#FFFFFF" }}>{AC.telefoneGabinete}</a></>}
        </p>
      </div>
    </div>
  );
}

// Restaura objetos Date dentro dos calendários guardados (JSON não preserva o tipo Date).
function reviveDrawsDates(draws) {
  const fix = (cal) => (cal ? { ...cal, jornadas: cal.jornadas.map((j) => ({ ...j, data: new Date(j.data) })) } : cal);
  const revived = {};
  Object.entries(draws || {}).forEach(([compId, entry]) => {
    const next = { ...entry, calendario: fix(entry.calendario) };
    if (entry.fases) {
      next.fases = {
        ...entry.fases,
        fase2: entry.fases.fase2 ? { ...entry.fases.fase2, calendario: fix(entry.fases.fase2.calendario) } : entry.fases.fase2,
        honra: entry.fases.honra ? { ...entry.fases.honra, calendario: fix(entry.fases.honra.calendario) } : entry.fases.honra,
      };
    }
    revived[compId] = next;
  });
  return revived;
}
// ---------------------------------------------------------------------------
// Exportação para Excel — Equipas Inscritas, Calendário e Classificações,
// prontas a abrir e a partilhar tal como o vosso ficheiro atual.
// ---------------------------------------------------------------------------
// ---------------------------------------------------------------------------
// Exportações contextuais — Excel e PDF exportam apenas o que está visível no
// separador aberto (não a plataforma toda).
// ---------------------------------------------------------------------------
function linhasCalendario(comp, calendario, teamsLabeled, faseNome, draws, pedidosDesencontro) {
  const parceiro = calendarioParceiroDe(comp.id, draws || {});
  const pool = [...poolEquipas(calendario), ...poolEquipas(parceiro)];
  const autoGroups = autoDesencontroGroups(pool, teamsLabeled, pedidosDesencontro);
  const { jornadas } = applyDesencontros(calendario, autoGroups, parceiro);
  const linhas = [];
  jornadas.forEach((j) => {
    j.jogosPorSerie.forEach((sp) => {
      sp.jogos.forEach((m) => {
        const info = infoDoJogo(comp.id, FASES_ID[faseNome] || "f1", m, j.data, comp, teamsLabeled);
        linhas.push({
          Prova: comp.nome,
          Fase: faseNome,
          "Série": sp.serie || "-",
          Jornada: j.jornada,
          Data: info.adiado ? "A definir" : info.data.toLocaleDateString("pt-PT"),
          Dia: info.adiado ? "" : new Intl.DateTimeFormat("pt-PT", { weekday: "long" }).format(info.data),
          Hora: info.hora,
          "Equipa Casa": m.homeLabel,
          "Equipa Fora": m.awayLabel,
          Resultado: info.res ? `${info.res.gc}-${info.res.gf}` : "",
          "Recinto": info.campo || "",
          Estado: info.adiado ? "Adiado" : info.alterado ? "Alterado" : "",
        });
      });
    });
  });
  return linhas;
}

function exportarEquipasExcel(lista, sufixo) {
  const rows = lista.map((t) => {
    const clube = clubeById(t.clubeId);
    const comp = compById(t.competicaoId);
    return {
      Clube: teamLabel(t),
      Concelho: CONCELHOS[clube.concelhoId]?.nome || "",
      Prova: comp.nome,
      Tipo: comp.tipo,
      "Série": t.serie || "-",
      "Recinto": t.recinto || "",
      Estado: t.estado,
    };
  });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), "Equipas Inscritas");
  XLSX.writeFile(wb, `${slugFicheiro()}-Equipas${sufixo ? "-" + sufixo : ""}_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

function exportarCalendarioExcel(comp, faseNome, calendario, teamsLabeled, draws, pedidosDesencontro) {
  const rows = linhasCalendario(comp, calendario, teamsLabeled, faseNome, draws, pedidosDesencontro);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), "Calendário");
  XLSX.writeFile(wb, `${slugFicheiro()}-Calendario-${comp.id}_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

function exportarQuadroExcel(comp, draw) {
  const rows = [];
  if (draw.modo === "grupos") {
    draw.grupos.forEach((g, gi) => g.forEach((t) => rows.push({ Prova: comp.nome, "Série": String.fromCharCode(65 + gi), Clube: teamLabel(t) })));
  } else if (draw.modo === "liga") {
    draw.liga.forEach((t, i) => rows.push({ Prova: comp.nome, "Posição": i + 1, Clube: teamLabel(t) }));
  } else if (draw.modo === "eliminatoria") {
    draw.bracket.forEach((ronda, ri) => ronda.forEach((jogo, ji) => rows.push({ Prova: comp.nome, Ronda: ri + 1, Jogo: ji + 1, Casa: jogo.a, Fora: jogo.b ?? "Isento" })));
  }
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), "Quadro");
  XLSX.writeFile(wb, `${slugFicheiro()}-Quadro-${comp.id}_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

const P_PDF = { ink: "#16110F", ink2: "#5A4E48", line: "#D8CFC8", soft: "#F3EEE9" };
function PrintShell({ subtitulo, onClose, children }) {
  return (
    <div className="fixed inset-0 z-50 overflow-y-auto" style={{ backgroundColor: "#FFFFFF" }}>
      <div className="no-print sticky top-0 z-10 flex items-center justify-between border-b px-6 py-3" style={{ backgroundColor: "#F3EEE9", borderColor: P_PDF.line }}>
        <p className="pf-body text-sm font-semibold" style={{ color: P_PDF.ink }}>Pré-visualização — {subtitulo}</p>
        <div className="flex gap-2">
          <button onClick={() => window.print()} className="pf-body flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-semibold text-white" style={{ backgroundColor: "#C13C4B" }}>
            <FileDown size={13} /> Imprimir / Guardar PDF
          </button>
          <button onClick={onClose} className="pf-body rounded-md border px-3 py-1.5 text-xs font-semibold" style={{ borderColor: P_PDF.line, color: P_PDF.ink }}>Fechar</button>
        </div>
      </div>
      <div className="print-area mx-auto max-w-3xl px-8 py-8" style={{ color: P_PDF.ink, fontFamily: "'Uni Sans', system-ui, Arial, sans-serif" }}>
        <div className="flex items-center justify-between gap-4 border-b-2 pb-3" style={{ borderColor: P_PDF.ink }}>
          <div className="flex items-center gap-3">
            <img src={LOGO_SRC} alt="" style={{ width: 44, height: 44 }} />
            <div>
              <p style={{ fontFamily: "'Uni Sans', system-ui, Arial, sans-serif", fontWeight: 700, fontSize: 18, lineHeight: 1.15 }}>{AC.nome}</p>
              <p style={{ fontSize: 11, color: P_PDF.ink2 }}>{subtitulo} — Época {AC.epoca}</p>
            </div>
          </div>
          <p style={{ fontSize: 10, color: P_PDF.ink2, textAlign: "right" }}>Gerado em {new Date().toLocaleDateString("pt-PT")}<br />às {new Date().toLocaleTimeString("pt-PT")}</p>
        </div>
        {children}
        <p style={{ marginTop: 24, borderTop: `1px solid ${P_PDF.line}`, paddingTop: 6, fontSize: 9, color: P_PDF.ink2 }}>
          Documento gerado pela plataforma <strong>Distrital<span style={{ color: "#C13C4B" }}>Pro</span></strong> · {AC.sigla}
          {AC.emailGabinete ? ` · ${AC.emailGabinete}` : ""}{AC.telefoneGabinete ? ` · ${AC.telefoneGabinete}` : ""}
        </p>
      </div>
    </div>
  );
}

// request: { tipo: 'equipas', lista, subtitulo } | { tipo:'calendario', comp, faseNome, calendario, teamsLabeled } | { tipo:'quadro', comp, draw }
function RelatorioPDF({ request, onClose }) {
  if (!request) return null;
  if (request.tipo === "equipas") {
    return (
      <PrintShell subtitulo={request.subtitulo || "Equipas Inscritas"} onClose={onClose}>
        <table style={{ width: "100%", fontSize: 10.5, borderCollapse: "collapse", marginTop: 16 }}>
          <thead>
            <tr style={{ color: P_PDF.ink2, textAlign: "left" }}>
              <th style={{ padding: "3px 6px", fontWeight: 600 }}>Clube</th>
              <th style={{ padding: "3px 6px", fontWeight: 600 }}>Prova</th>
              <th style={{ padding: "3px 6px", fontWeight: 600 }}>Série</th>
              <th style={{ padding: "3px 6px", fontWeight: 600 }}>Recinto</th>
            </tr>
          </thead>
          <tbody>
            {request.lista.map((t) => (
              <tr key={t.id} style={{ borderTop: `1px solid ${P_PDF.line}` }}>
                <td style={{ padding: "3px 6px" }}>{teamLabel(t)}</td>
                <td style={{ padding: "3px 6px" }}>{compById(t.competicaoId).nome}</td>
                <td style={{ padding: "3px 6px" }}>{t.serie ?? "—"}</td>
                <td style={{ padding: "3px 6px" }}>{t.recinto ?? "—"}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </PrintShell>
    );
  }
  if (request.tipo === "calendario") {
    const { comp, faseNome, calendario, teamsLabeled, draws, pedidosDesencontro } = request;
    const parceiro = calendarioParceiroDe(comp.id, draws || {});
    const pool = [...poolEquipas(calendario), ...poolEquipas(parceiro)];
    const autoGroups = autoDesencontroGroups(pool, teamsLabeled, pedidosDesencontro);
    const { jornadas } = applyDesencontros(calendario, autoGroups, parceiro);
    return (
      <PrintShell subtitulo={`Calendário · ${comp.nome}${faseNome ? " · " + faseNome : ""}`} onClose={onClose}>
        {jornadas.map((j) => (
          <div key={j.jornada} style={{ marginTop: 10, breakInside: "avoid" }}>
            <p style={{ fontSize: 11, fontWeight: 600 }}>
              Jornada {j.jornada} <span style={{ fontWeight: 400, color: P_PDF.ink2 }}>· {formatData(j.data)} · {comp.hora}</span>
            </p>
            {j.jogosPorSerie.map((sp) => (
              <div key={sp.serie ?? "u"} style={{ fontSize: 10.5, paddingLeft: 10 }}>
                {sp.jogos.map((m, mi) => {
                  const info = infoDoJogo(comp.id, FASES_ID[faseNome] || "f1", m, j.data, comp, teamsLabeled);
                  return (
                    <p key={mi} style={{ margin: "1px 0" }}>
                      {sp.serie ? `[Série ${sp.serie}] ` : ""}{m.homeLabel} {info.res ? <strong>{info.res.gc} – {info.res.gf}</strong> : "–"} {m.awayLabel}
                      {info.campo && <span style={{ color: P_PDF.ink2 }}> · {info.campo}</span>}
                      {info.alterado && <strong style={{ color: "#B5651D" }}> · {info.adiado ? "ADIADO (data a definir)" : `ALTERADO: ${formatData(info.data)} ${info.hora}`}</strong>}
                    </p>
                  );
                })}
              </div>
            ))}
          </div>
        ))}
      </PrintShell>
    );
  }
  if (request.tipo === "comprovativo") {
    const clube = clubeById(request.clubeId);
    const { perfil: p, teamsLabeled } = request;
    const eq = teamsLabeled.filter((t) => t.clubeId === request.clubeId);
    return (
      <PrintShell subtitulo={`Comprovativo de inscrição · ${clube.nome}`} onClose={onClose}>
        <p style={{ marginTop: 14, fontSize: 11 }}>Referência: <strong>{referenciaInscricao(ASSOC.slug, clube.id)}</strong></p>
        <p style={{ marginTop: 10, fontSize: 12 }}>
          Confirma-se que o clube <strong>{clube.nome}</strong> tem inscritas, na época {AC.epoca}, as equipas indicadas abaixo.
        </p>
        {p && (
          <div style={{ marginTop: 10, fontSize: 10.5, color: P_PDF.ink2 }}>
            {p.email && <p>Email: {p.email}</p>}{p.morada && <p>Morada: {p.morada}</p>}
            {p.campoPrincipal && <p>Campo principal: {p.campoPrincipal}{p.campoSecundario ? ` · secundário: ${p.campoSecundario}` : ""}</p>}
          </div>
        )}
        <table style={{ width: "100%", fontSize: 11, borderCollapse: "collapse", marginTop: 14 }}>
          <thead><tr style={{ textAlign: "left", color: P_PDF.ink2 }}>{["Prova", "Equipa", "Série / grupo", "Recinto", "Inscrita em"].map((h) => <th key={h} style={{ padding: "4px 6px", fontWeight: 600 }}>{h}</th>)}</tr></thead>
          <tbody>
            {eq.map((t) => (
              <tr key={t.id} style={{ borderTop: `1px solid ${P_PDF.line}` }}>
                <td style={{ padding: "4px 6px" }}>{compById(t.competicaoId).nome}</td>
                <td style={{ padding: "4px 6px" }}>{teamLabel(t)}</td>
                <td style={{ padding: "4px 6px" }}>{t.serie || "—"}</td>
                <td style={{ padding: "4px 6px" }}>{recintoDaEquipa(t.id, teamsLabeled) || "—"}</td>
                <td style={{ padding: "4px 6px" }}>{t.data}</td>
              </tr>
            ))}
          </tbody>
        </table>
        <p style={{ marginTop: 18, fontSize: 9.5, color: P_PDF.ink2 }}>Este comprovativo atesta a receção da inscrição na plataforma. A série/grupo pode ser ajustada pelo Gabinete até à publicação do quadro competitivo.</p>
      </PrintShell>
    );
  }
  if (request.tipo === "classificacao") {
    const { comp, faseNome, tabelas } = request;
    return (
      <PrintShell subtitulo={`Classificação · ${comp.nome}${faseNome ? " · " + faseNome : ""}`} onClose={onClose}>
        {tabelas.map(({ serie, linhas }) => (
          <div key={serie || "u"} style={{ marginTop: 12, breakInside: "avoid" }}>
            {serie && <p style={{ fontSize: 11.5, fontWeight: 600, backgroundColor: P_PDF.soft, padding: "4px 8px", borderRadius: 4 }}>Série {serie}</p>}
            <table style={{ width: "100%", fontSize: 10.5, borderCollapse: "collapse", marginTop: 4 }}>
              <thead><tr style={{ color: P_PDF.ink2, textAlign: "right" }}>{["#", "Equipa", "J", "V", "E", "D", "GM", "GS", "DG", "Pts"].map((h, i) => <th key={h} style={{ padding: "3px 6px", fontWeight: 600, textAlign: i < 2 ? "left" : "right" }}>{h}</th>)}</tr></thead>
              <tbody>
                {linhas.map((l) => (
                  <tr key={l.id} style={{ borderTop: `1px solid ${P_PDF.line}` }}>
                    <td style={{ padding: "3px 6px" }}>{l.pos}</td><td style={{ padding: "3px 6px" }}>{l.label}</td>
                    {[l.j, l.v, l.e, l.d, l.gm, l.gs, l.dg].map((v, i) => <td key={i} style={{ padding: "3px 6px", textAlign: "right" }}>{v}</td>)}
                    <td style={{ padding: "3px 6px", textAlign: "right", fontWeight: 700 }}>{l.pts}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        ))}
        <p style={{ marginTop: 10, fontSize: 9.5, color: P_PDF.ink2 }}>3 pontos por vitória, 1 por empate. Desempate por diferença de golos e golos marcados.</p>
      </PrintShell>
    );
  }
  if (request.tipo === "quadro") {
    const { comp, draw } = request;
    return (
      <PrintShell subtitulo={`Quadro · ${comp.nome}`} onClose={onClose}>
        {draw.modo === "grupos" && draw.grupos.map((g, gi) => (
          <div key={gi} style={{ marginTop: 12 }}>
            <p style={{ fontSize: 11.5, fontWeight: 600, backgroundColor: P_PDF.soft, padding: "4px 8px", borderRadius: 4 }}>Série {String.fromCharCode(65 + gi)}</p>
            {g.map((t) => <p key={t.id} style={{ fontSize: 10.5, margin: "2px 6px" }}>{teamLabel(t)}</p>)}
          </div>
        ))}
        {draw.modo === "liga" && (
          <table style={{ width: "100%", fontSize: 10.5, borderCollapse: "collapse", marginTop: 12 }}>
            <tbody>
              {draw.liga.map((t, i) => (
                <tr key={t.id} style={{ borderTop: `1px solid ${P_PDF.line}` }}>
                  <td style={{ padding: "3px 6px", width: 30 }}>{i + 1}</td>
                  <td style={{ padding: "3px 6px" }}>{teamLabel(t)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
        {draw.modo === "eliminatoria" && draw.bracket.map((ronda, ri) => (
          <div key={ri} style={{ marginTop: 10 }}>
            <p style={{ fontSize: 11, fontWeight: 600 }}>{roundLabel(ri, draw.bracket.length)}</p>
            {ronda.map((jogo, ji) => <p key={ji} style={{ fontSize: 10.5, margin: "2px 0" }}>{jogo.a} – {jogo.b ?? "Isento"}</p>)}
          </div>
        ))}
      </PrintShell>
    );
  }
  if (request.tipo === "zonas") {
    const { porConcelho, concelhoIds } = request;
    return (
      <PrintShell subtitulo="Zonas Geográficas" onClose={onClose}>
        {concelhoIds.map((cid) => (
          <div key={cid} style={{ marginTop: 12 }}>
            <p style={{ fontSize: 11.5, fontWeight: 600, backgroundColor: P_PDF.soft, padding: "4px 8px", borderRadius: 4 }}>{CONCELHOS[cid]?.nome || "Sem concelho"}</p>
            {porConcelho[cid].map((c) => <p key={c.id} style={{ fontSize: 10.5, margin: "2px 6px" }}>{c.nome}</p>)}
          </div>
        ))}
      </PrintShell>
    );
  }
  return null;
}

// Acesso ao Gabinete Técnico — proteção simples ao nível da interface.
// NOTA HONESTA: isto NÃO é segurança real. O código corre no browser de quem
// o abre, por isso qualquer pessoa com conhecimentos técnicos pode contornar
// esta password inspecionando a página. Serve para impedir acesso casual dos
// clubes às restantes áreas, não para proteger dados sensíveis. Para acesso
// verdadeiramente seguro (contas separadas por clube, etc.) seria preciso um
// site com autenticação a sério no servidor — fora do alcance de um artefacto.


// ---------------------------------------------------------------------------
// Monitorização — regista erros e explica falhas de gravação em linguagem simples
// ---------------------------------------------------------------------------
const CHAVE_ERROS = () => `${ASSOC.slug}-erros-v1`;
const bufferErros = [];
let totalErrosSessao = 0;
let agendaEnvioErros = null;
const IGNORAR_ERRO = /ResizeObserver loop|Script error\.?$/i;

function mensagemDoErro(e) {
  if (!e) return "Erro desconhecido";
  if (typeof e === "string") return e;
  const partes = [e.message || e.toString?.(), e.code && `(${e.code})`, e.details].filter(Boolean);
  return partes.join(" ").slice(0, 300);
}

// Explica uma falha de gravação/leitura da base de dados em termos que o Gabinete percebe.
function causaProvavel(msg = "") {
  const m = String(msg);
  if (/row-level security|42501|permission denied|not allowed/i.test(m))
    return { titulo: "Faltam permissões na tabela da base de dados", passos: ["No Supabase, abra Authentication → Policies → tabela storage_kv.", "Confirme que existem as 4 regras públicas (leitura, escrita, atualização, eliminação) — estão no ficheiro README do projeto."] };
  if (/relation .* does not exist|42P01|storage_kv.*not found|PGRST205/i.test(m))
    return { titulo: "As tabelas da base de dados não existem", passos: ["Falta correr no Supabase o código de criação das tabelas da DistritalPro (01-estrutura.sql)."] };
  if (/row-level security|violates row-level|permission denied|42501/i.test(m))
    return { titulo: "Sem permissão para gravar", passos: ["A sessão do Gabinete pode ter terminado: saia e volte a entrar.", "Se continuar, confirme que esta conta está ligada a esta associação."] };
  if (/jwt|apikey|invalid api key|401|403/i.test(m))
    return { titulo: "A chave de acesso à base de dados não é válida", passos: ["No Supabase, abra Project Settings → API e copie de novo o 'Project URL' e a chave 'anon public' para o ficheiro supabase-config.js."] };
  if (/413|payload too large|too large/i.test(m))
    return { titulo: "Os dados guardados ficaram demasiado grandes", passos: ["Contacte quem mantém a plataforma: é preciso dividir os dados em partes."] };
  if (/failed to fetch|networkerror|load failed|network request failed|timeout|ECONN|502|503|504|paus/i.test(m))
    return { titulo: "Sem ligação à base de dados", passos: ["Verifique a ligação à internet deste computador.", "Abra o painel do Supabase: se o projeto estiver 'Paused' (pausado por inatividade), clique em 'Restore project' e espere uns minutos."] };
  return { titulo: "Falha não identificada", passos: ["Carregue em «Testar ligação». Se continuar, envie a mensagem técnica abaixo a quem mantém a plataforma."] };
}

async function enviarErrosPartilhados() {
  try {
    if (!bufferErros.length || !window.dp) return;
    const pendentes = bufferErros.splice(0, bufferErros.length);
    await window.dp.registarErros(ASSOC.slug, pendentes);
  } catch (e) { /* o registo de erros nunca pode causar mais erros */ }
}

// Guarda o erro localmente e (com atraso e limite) na base de dados partilhada,
// para o Gabinete os ver no separador "Estado do sistema".
function reportarErro(origem, erro, extra = {}) {
  try {
    const m = mensagemDoErro(erro);
    if (IGNORAR_ERRO.test(m) || totalErrosSessao >= 40) return;
    totalErrosSessao++;
    bufferErros.push({ t: new Date().toISOString(), o: origem, m, ua: (navigator.userAgent || "").slice(0, 90), ...extra });
    if (!agendaEnvioErros) agendaEnvioErros = setTimeout(() => { agendaEnvioErros = null; enviarErrosPartilhados(); }, 8000);
  } catch (e) { /* ignorar */ }
}

// Se o ecrã rebentar, mostra uma mensagem em vez de uma página em branco.
class LimiteErros extends React.Component {
  constructor(props) { super(props); this.state = { erro: null }; }
  static getDerivedStateFromError(erro) { return { erro }; }
  componentDidCatch(erro) { reportarErro("ecrã", erro); }
  render() {
    if (!this.state.erro) return this.props.children;
    return (
      <div role="alert" className="pf-body mx-auto max-w-lg p-8 text-center" style={{ color: T.text, backgroundColor: T.bg, minHeight: "100vh" }}>
        <h1 className="pf-display text-xl font-semibold">Algo correu mal</h1>
        <p className="mt-2 text-sm" style={{ color: T.text2 }}>Os seus dados não foram apagados. O erro foi registado para o Gabinete Técnico o ver. Recarregue a página para continuar.</p>
        <button type="button" onClick={() => window.location.reload()} className="pf-btn-brand pf-focus mt-5 rounded-md px-4 py-2 text-sm font-semibold" style={{ color: "#FFFFFF" }}>Recarregar a página</button>
      </div>
    );
  }
}

function AppInterna() {
  const [teams, setTeams] = useState(seedTeams);
  const teamsLabeled = useMemo(() => computeLabels(teams), [teams]);
  const [draws, setDraws] = useState(() => initialDraws(computeLabels(seedTeams)));
  const [publicados, setPublicados] = useState({});
  const [pedidosDesencontro, setPedidosDesencontro] = useState([]);
  const [perfis, setPerfis] = useState({});
  const [codigos, setCodigos] = useState({});
  const [cfg, setCfg] = useState({});
  const [codigosCif, setCodigosCif] = useState({});
  const senhaSessao = useRef("");
  const codigosCifRef = useRef({});
  codigosCifRef.current = codigosCif;
  const [resultados, setResultados] = useState({});
  const [alteracoes, setAlteracoes] = useState([]);
  const [historico, setHistorico] = useState([]);
  const [epocaAnterior, setEpocaAnterior] = useState(null); // { epoca, equipas: { clubeId: { compId: n } } }
  const [versaoDados, setVersaoDados] = useState(0);
  const [comCodigo, setComCodigo] = useState([]);
  const [momentos, setMomentos] = useState({}); // 2.º momento: { compId: { grupos, criadoEm } } // clubes que já têm código (sem o código)
  const [dadosGabinete, setDadosGabinete] = useState(false); // dados privados carregados?
  const [verPrivacidade, setVerPrivacidade] = useState(false);
  const modoGabineteRef = useRef(false);
  // Saúde da gravação: última gravação com sucesso, último erro e tamanho dos dados
  const [gravacao, setGravacao] = useState({ ultimaOk: null, erro: null, kb: 0, bloqueada: false });
  const bloqueioLeitura = useRef(false);
  const tentativasGravar = useRef(0);
  const [tab, setTab] = useState(() => {
    try {
      const t = new URLSearchParams(window.location.search).get("t");
      return ["registo", "ajuda", "publico", "resultados"].includes(t) ? t : "inicio";
    } catch (e) {
      return "inicio";
    }
  });
  const mainRef = useRef(null);
  const primeiraVez = useRef(true);
  // Título do separador do browser e idioma da página (leitores de ecrã e motores de busca)
  useEffect(() => {
    document.title = `DistritalPro · ${AC.sigla}`;
    document.documentElement.lang = "pt-PT";
  }, []);
  // Ao mudar de secção, o foco passa para o conteúdo (teclado e leitores de ecrã)
  useEffect(() => {
    if (primeiraVez.current) { primeiraVez.current = false; return; }
    if (mainRef.current) mainRef.current.focus({ preventScroll: true });
  }, [tab]);
  const [carregado, setCarregado] = useState(false);
  const [estadoGravacao, setEstadoGravacao] = useState("");
  const [modoGabinete, setModoGabinete] = useState(false);
  const [printRequest, setPrintRequest] = useState(null);
  const [mostrarLogin, setMostrarLogin] = useState(() => {
    try { return new URLSearchParams(window.location.search).get("entrar") === "1"; } catch (e) { return false; }
  });
  const [passwordInput, setPasswordInput] = useState("");
  const [idInput, setIdInput] = useState("");
  const [erroLogin, setErroLogin] = useState(false);

  const fecharLogin = () => { setMostrarLogin(false); setPasswordInput(""); setIdInput(""); setErroLogin(false); };
  const [aEntrar, setAEntrar] = useState(false);
  useEffect(() => {
    const abrir = () => setVerPrivacidade(true);
    window.addEventListener("dp-privacidade", abrir);
    return () => window.removeEventListener("dp-privacidade", abrir);
  }, []);
  const tentarEntrar = async (e) => {
    if (e && e.preventDefault) e.preventDefault();
    const dono = associacaoDoId(idInput);
    if (dono && dono !== ASSOC.slug) {
      const outra = ASSOCIACOES[dono];
      if (!outra.ativa) { setErroLogin(`O ID «${idInput.trim()}» é da ${outra.sigla}, que ainda não tem a plataforma ativa.`); return; }
      try { window.location.href = `${window.location.pathname}?a=${dono}&entrar=1`; } catch (err) { /* sem navegação */ }
      return;
    }
    if (!window.dp) { setErroLogin("Sem ligação à base de dados."); return; }
    setAEntrar(true);
    try {
      const r = await window.dp.entrar(idInput, passwordInput);
      if (!r.ok) { setErroLogin(/invalid login|credentials/i.test(r.motivo || "") ? true : r.motivo); return; }
      if (r.assoc !== ASSOC.slug) {
        await window.dp.sair();
        try { window.location.href = `${window.location.pathname}?a=${r.assoc}&entrar=1`; } catch (err) { /* sem navegação */ }
        return;
      }
      const g = await window.dp.carregarGabinete(ASSOC.slug);
      setPerfis(g.perfis);
      setCodigos(g.codigos);
      if (g.privado) {
        if (g.privado.codigosCif) setCodigosCif(g.privado.codigosCif);
        if (Array.isArray(g.privado.historico)) setHistorico(g.privado.historico);
        if (g.privado.resultados) setResultados(g.privado.resultados);
        if (Array.isArray(g.privado.alteracoes)) setAlteracoes(g.privado.alteracoes);
      }
      senhaSessao.current = passwordInput;
      modoGabineteRef.current = true;
      setDadosGabinete(true);
      setModoGabinete(true);
      setMostrarLogin(false);
      setPasswordInput("");
      setIdInput("");
      setErroLogin(false);
    } catch (err) {
      reportarErro("entrar", err);
      setErroLogin("Não foi possível entrar: " + mensagemDoErro(err));
    } finally {
      setAEntrar(false);
    }
  };
  const sairGabinete = () => {
    if (window.dp) window.dp.sair().catch(() => {});
    modoGabineteRef.current = false;
    senhaSessao.current = "";
    setDadosGabinete(false);
    setModoGabinete(false);
    setPerfis({});
    setCodigos({});
    setCodigosCif({});
    setHistorico([]);
    setTab("inicio");
  };

  // Aplica o que é público (quadros, configuração…) vindo da base de dados.
  const aplicarPublico = (pub) => {
    if (!pub) return;
    if (Array.isArray(pub.clubesExtra)) pub.clubesExtra.forEach((c) => { if (!CLUBES.find((x) => x.id === c.id)) CLUBES.push(c); });
    if (pub.concelhosExtra) Object.assign(CONCELHOS, pub.concelhosExtra);
    if (pub.cfg) { const c = { ...pub.cfg }; delete c.passwordHash; Object.assign(AC, c); setCfg(c); }
    if (pub.draws) setDraws(reviveDrawsDates(pub.draws));
    if (pub.publicados) setPublicados(pub.publicados);
    if (pub.epocaAnterior) setEpocaAnterior(pub.epocaAnterior);
    if (pub.momentos) setMomentos(pub.momentos);
  };

  // Carrega os dados da associação ao abrir a página.
  useEffect(() => {
    (async () => {
      try {
        if (!window.dp) throw new Error("Sem ligação à base de dados (módulo dp em falta).");
        const r = await window.dp.carregar(ASSOC.slug);
        aplicarPublico(r.publico);
        if (r.publico || r.equipas.length) setTeams(r.equipas);
        setPedidosDesencontro(r.pedidos);
        setComCodigo(r.comCodigo);
        setEstadoGravacao("Dados carregados.");
      } catch (e) {
        console.error("Falha ao carregar:", e);
        // Sem conseguir ler, NÃO se grava — senão um estado vazio apagaria os dados guardados.
        bloqueioLeitura.current = true;
        reportarErro("carregar", e);
        setEstadoGravacao("Falha ao carregar — gravação suspensa");
        setGravacao((g) => ({ ...g, bloqueada: true, erro: { msg: mensagemDoErro(e), hora: new Date().toISOString(), tipo: "leitura" } }));
      } finally {
        setCarregado(true);
      }
    })();
  }, []);

  // Quadros sempre coerentes com as equipas inscritas (inclui inscrições de outros clubes).
  useEffect(() => {
    if (!carregado) return;
    setDraws((prev) => sincronizarDraws(prev, computeLabels(teams)));
  }, [teams, carregado]);

  // Vai buscando as inscrições feitas noutros computadores (a cada 20 s, com a página visível).
  useEffect(() => {
    if (!carregado || bloqueioLeitura.current || !window.dp) return;
    const iv = setInterval(async () => {
      if (document.hidden) return;
      try {
        const r = await window.dp.atualizar(ASSOC.slug);
        const chave = (lista) => lista.map((t) => t.id).join("|");
        if (modoGabineteRef.current) {
          // No Gabinete só se juntam as novas (as alterações locais ainda por gravar ficam).
          setTeams((prev) => {
            const ids = new Set(prev.map((t) => t.id));
            const novas = r.equipas.filter((t) => !ids.has(t.id));
            if (!novas.length) return prev;
            const todas = [...prev, ...novas];
            teamsRef.current = todas;
            return todas;
          });
          setPedidosDesencontro((prev) => {
            const ids = new Set(prev.map((p) => p.id));
            const novos = r.pedidos.filter((p) => !ids.has(p.id));
            return novos.length ? [...prev, ...novos] : prev;
          });
        } else {
          setTeams((prev) => { if (chave(prev) === chave(r.equipas)) return prev; teamsRef.current = r.equipas; return r.equipas; });
          setPedidosDesencontro((prev) => (chave(prev) === chave(r.pedidos) ? prev : r.pedidos));
        }
      } catch (e) { /* tenta de novo na próxima volta */ }
    }, 20000);
    return () => clearInterval(iv);
  }, [carregado]);

  const montarDados = () => {
    const clubesExtra = CLUBES.slice(BASE_CLUBES);
    const concelhosExtra = Object.fromEntries(Object.entries(CONCELHOS).filter(([id]) => !BASE_CONCELHOS.includes(id)));
    const cfgLimpa = { ...cfg }; delete cfgLimpa.passwordHash;
    return {
      publico: { draws, publicados, cfg: cfgLimpa, concelhosExtra, clubesExtra, epocaAnterior, momentos },
      privado: { codigosCif, historico, resultados, alteracoes },
      equipas: teams, perfis, codigos, pedidos: pedidosDesencontro,
    };
  };
  // Cópia completa (para descarregar e para o arquivo de época).
  const montarPayload = () => {
    const d = montarDados();
    return JSON.stringify({ ...d.publico, ...d.privado, teams: d.equipas, perfis: d.perfis, codigos: d.codigos, pedidosDesencontro: d.pedidos });
  };

  // Só o Gabinete grava em bloco; cada registo vai para a sua linha e só segue o que mudou.
  // Se falhar, tenta de novo sozinho (3s, 10s, 30s) e deixa o motivo visível em "Estado do sistema".
  useEffect(() => {
    if (!carregado || bloqueioLeitura.current || !modoGabinete || !dadosGabinete || !window.dp) return;
    const t = setTimeout(async () => {
      try {
        const dados = montarDados();
        const n = await window.dp.guardarGabinete(ASSOC.slug, dados);
        tentativasGravar.current = 0;
        setEstadoGravacao(`Guardado às ${new Date().toLocaleTimeString("pt-PT")}`);
        setGravacao((g) => ({ ...g, ultimaOk: new Date().toISOString(), erro: null, kb: Math.round(JSON.stringify(dados.publico).length / 102.4) / 10, registos: n }));
      } catch (e) {
        console.error("Falha ao guardar:", e);
        reportarErro("gravar", e);
        setEstadoGravacao("Falha ao guardar");
        setGravacao((g) => ({ ...g, erro: { msg: mensagemDoErro(e), hora: new Date().toISOString(), tipo: "escrita" } }));
        const espera = [3000, 10000, 30000][tentativasGravar.current];
        if (espera) { tentativasGravar.current++; setTimeout(() => setVersaoDados((v) => v + 1), espera); }
      }
    }, 900);
    return () => clearTimeout(t);
  }, [teams, draws, publicados, pedidosDesencontro, perfis, codigos, codigosCif, cfg, resultados, alteracoes, historico, epocaAnterior, momentos, carregado, modoGabinete, dadosGabinete, versaoDados]);

  // Captura erros que não foram tratados em nenhum sítio.
  useEffect(() => {
    const aoErro = (ev) => reportarErro("janela", ev.error || ev.message);
    const aoRejeitar = (ev) => reportarErro("promessa", ev.reason);
    window.addEventListener("error", aoErro);
    window.addEventListener("unhandledrejection", aoRejeitar);
    return () => { window.removeEventListener("error", aoErro); window.removeEventListener("unhandledrejection", aoRejeitar); };
  }, []);

  // Se a última gravação falhou, avisa antes de fechar a página (para não se perder trabalho).
  useEffect(() => {
    if (!gravacao.erro || gravacao.bloqueada) return;
    const aviso = (e) => { e.preventDefault(); e.returnValue = ""; };
    window.addEventListener("beforeunload", aviso);
    return () => window.removeEventListener("beforeunload", aviso);
  }, [gravacao.erro, gravacao.bloqueada]);

  // Resultados e alterações aprovadas ficam acessíveis ao calendário e às exportações.
  const ajustes = useMemo(() => ajustesDeJogos(alteracoes), [alteracoes]);
  DADOS_JOGOS.resultados = resultados;
  DADOS_JOGOS.ajustes = ajustes;

  const addHistorico = useCallback((quem, acao) => {
    setHistorico((h) => [...h, { t: new Date().toISOString(), quem, acao }].slice(-300));
  }, []);
  const onSetResultado = useCallback((chave, gc, gf, descricao) => {
    setResultados((prev) => {
      const n = { ...prev };
      if (gc === null || gf === null) delete n[chave]; else n[chave] = { gc, gf, em: new Date().toISOString() };
      return n;
    });
    addHistorico("Gabinete", gc === null ? `Resultado apagado: ${descricao}` : `Resultado registado: ${descricao} (${gc}–${gf})`);
  }, [addHistorico]);

  const teamsRef = useRef(teams);
  teamsRef.current = teams;
  const registar = useCallback((clubeId, selecionadas, recinto, desencontrarDe) => {
    // selecionadas: [[competicaoId, quantidade], ...]
    const novas = [];
    let i = 0;
    selecionadas.forEach(([competicaoId, n]) => {
      for (let k = 0; k < n; k++) {
        novas.push({
          id: `t-${Date.now()}-${i++}`,
          clubeId,
          competicaoId,
          serie: null,
          equipaSeed: null,
          recinto: recinto || null,
          desencontrarDe: desencontrarDe && desencontrarDe.length ? desencontrarDe : null,
          data: new Date().toLocaleDateString("pt-PT"),
          estado: "Confirmada",
        });
      }
    });
    const aplicar = () => {
      const todas = [...teamsRef.current, ...novas];
      teamsRef.current = todas;
      setTeams(todas);
      // As provas afetadas compõem-se sozinhas, de acordo com o seu regulamento.
      const rotuladas = computeLabels(todas);
      const afetadas = [...new Set(selecionadas.map(([c]) => c))];
      setDraws((prev) => {
        const next = { ...prev };
        afetadas.forEach((compId) => { next[compId] = comporProva(compId, rotuladas, prev[compId]); });
        return next;
      });
    };
    if (modoGabineteRef.current) { aplicar(); return Promise.resolve(); }
    // Clube: só fica inscrito quando o servidor confirmar (com o código do clube).
    if (SESSAO_CLUBE.clubeId !== clubeId || !window.dp) return Promise.reject(new Error("Valide de novo o código do clube."));
    return window.dp.inscrever(ASSOC.slug, clubeId, SESSAO_CLUBE.codigo, novas).then(aplicar);
  }, []);

  const onUpdateDraw = useCallback((compId, entry) => {
    setDraws((prev) => ({ ...prev, [compId]: entry }));
  }, []);

  const onTogglePublicar = useCallback((compId) => {
    setPublicados((prev) => ({ ...prev, [compId]: !prev[compId] }));
  }, []);

  const onAddPedido = useCallback((pedido) => {
    const novo = { ...pedido, id: `pd-${Date.now()}` };
    if (modoGabineteRef.current || !window.dp) { setPedidosDesencontro((prev) => [...prev, novo]); return; }
    window.dp.adicionarPedido(ASSOC.slug, pedido.clubeId, SESSAO_CLUBE.codigo, novo)
      .then(() => setPedidosDesencontro((prev) => [...prev, novo]))
      .catch((e) => { reportarErro("pedido", e); window.alert("O pedido não foi gravado: " + mensagemDoErro(e)); });
  }, []);
  const onRemovePedido = useCallback((id) => {
    if (modoGabineteRef.current || !window.dp) { setPedidosDesencontro((prev) => prev.filter((p) => p.id !== id)); return; }
    window.dp.removerPedido(ASSOC.slug, SESSAO_CLUBE.clubeId, SESSAO_CLUBE.codigo, id)
      .then(() => setPedidosDesencontro((prev) => prev.filter((p) => p.id !== id)))
      .catch((e) => { reportarErro("pedido", e); window.alert("O pedido não foi retirado: " + mensagemDoErro(e)); });
  }, []);

  // Retira uma equipa da prova por completo: apaga a inscrição e remove-a de
  // qualquer série/liga onde já estivesse colocada, recalculando o calendário.
  const removerEquipa = useCallback((teamId) => {
    setTeams((prev) => prev.filter((t) => t.id !== teamId));
    setDraws((prev) => {
      const next = { ...prev };
      Object.keys(next).forEach((compId) => {
        const entry = next[compId];
        if (entry.modo === "grupos" && entry.grupos.some((g) => g.some((t) => t.id === teamId))) {
          const grupos = entry.grupos.map((g) => g.filter((t) => t.id !== teamId));
          next[compId] = { modo: "grupos", grupos, calendario: buildCalendarioGrupos(compId, grupos.map((g) => g.map((t) => ({ id: t.id, clubeId: t.clubeId, equipa: t.equipa })))) };
        } else if (entry.modo === "liga" && entry.liga.some((t) => t.id === teamId)) {
          const liga = entry.liga.filter((t) => t.id !== teamId);
          next[compId] = { modo: "liga", liga, calendario: buildCalendarioLiga(compId, liga) };
        }
      });
      return next;
    });
  }, []);

  const onSavePerfil = useCallback((clubeId, perfil) => {
    const p = { ...perfil, atualizado: new Date().toLocaleDateString("pt-PT") };
    const aplicar = () => setPerfis((prev) => ({ ...prev, [clubeId]: p }));
    if (modoGabineteRef.current) { aplicar(); return Promise.resolve(); }
    if (SESSAO_CLUBE.clubeId !== clubeId || !window.dp) return Promise.reject(new Error("Valide de novo o código do clube."));
    return window.dp.guardarPerfil(ASSOC.slug, clubeId, SESSAO_CLUBE.codigo, p).then(aplicar);
  }, []);
  // Perfil devolvido pelo servidor quando o clube valida o código.
  const onPerfilDoServidor = useCallback((clubeId, perfil) => {
    if (perfil) setPerfis((prev) => ({ ...prev, [clubeId]: perfil }));
  }, []);

  const onGerarCodigos = useCallback(async (ids) => {
    const claros = {};
    const hashes = {};
    const cifrados = {};
    for (const id of ids) {
      const c = gerarCodigo();
      claros[id] = c;
      hashes[id] = await hashCodigo(id, c);
      if (senhaSessao.current) cifrados[id] = await cifrarTexto(c, senhaSessao.current);
    }
    setCodigos((prev) => ({ ...prev, ...hashes }));
    setCodigosCif((prev) => ({ ...prev, ...cifrados }));
    return claros;
  }, []);

  const onSaveCfg = useCallback(async (patch, novaPassword) => {
    const p = { ...patch };
    delete p.passwordHash;
    if (novaPassword) {
      await window.dp.mudarPassword(novaPassword);
      const novos = {};
      for (const [id, v] of Object.entries(codigosCifRef.current)) {
        const claro = await decifrarTexto(v, senhaSessao.current);
        if (claro) novos[id] = await cifrarTexto(claro, novaPassword);
      }
      senhaSessao.current = novaPassword;
      setCodigosCif(novos);
    }
    Object.assign(AC, p);
    setCfg((prev) => ({ ...prev, ...p }));
  }, []);
  const onAddConcelho = useCallback((nome, lat, lon) => {
    const id = nome.trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^a-z0-9]+/g, "-").slice(0, 24) || `c${Date.now()}`;
    CONCELHOS[id] = { nome: nome.trim(), lat: Number(lat), lon: Number(lon) };
    setVersaoDados((v) => v + 1);
    return id;
  }, []);

  const onAddClube = useCallback((nome, concelhoId) => {
    const id = addClube(nome, concelhoId);
    setVersaoDados((v) => v + 1);
    return id;
  }, []);

  // Nova época: arquiva a atual, limpa inscrições/quadros e guarda as equipas como sugestão.
  const onNovaEpoca = useCallback(async ({ novaEpoca, manterSugestoes }) => {
    const atual = AC.epoca;
    const chaveArquivo = `arquivo ${atual}`;
    try {
      await window.dp.arquivar(ASSOC.slug, atual, JSON.parse(montarPayload()));
    } catch (e) {
      return { ok: false, erro: "Não foi possível arquivar a época atual (" + mensagemDoErro(e) + "). Nada foi alterado." };
    }
    const sugestoes = manterSugestoes ? equipasPorClube(teamsRef.current, TACA_OBRIGATORIA) : {};
    setEpocaAnterior({ epoca: atual, equipas: sugestoes });
    teamsRef.current = [];
    setTeams([]);
    setDraws(initialDraws([]));
    setPublicados({});
    setPedidosDesencontro([]);
    setResultados({});
    setAlteracoes([]);
    Object.assign(AC, { epoca: novaEpoca, prazoInscricao: null });
    setCfg((prev) => ({ ...prev, epoca: novaEpoca, prazoInscricao: null }));
    addHistorico("Gabinete", `Nova época ${novaEpoca} (arquivo da ${atual}: ${chaveArquivo})`);
    return { ok: true, chaveArquivo };
  }, [addHistorico, teams, draws, publicados, pedidosDesencontro, perfis, codigos, codigosCif, cfg, resultados, alteracoes, historico, epocaAnterior]);

  const onGuardarMomento = useCallback((compId, m) => {
    setMomentos((prev) => ({ ...prev, [compId]: m }));
    addHistorico("Gabinete", `2.º momento guardado: ${compById(compId).nome}`);
  }, [addHistorico]);

  const pedirPDF = useCallback((r) => setPrintRequest(r.tipo === "comprovativo" ? { ...r, teamsLabeled, perfil: perfis[r.clubeId] } : r), [teamsLabeled, perfis]);
  const onAddAlteracao = useCallback((p) => {
    setAlteracoes((prev) => [...prev, { id: `al-${Date.now()}-${prev.length}`, chave: p.chave, clubeId: p.clubeId, compId: p.compId, tipo: p.tipo, novaData: p.novaData || "", novaHora: p.novaHora || "", novoCampo: (p.novoCampo || "").trim(), motivo: p.motivo.trim(), adversarioConcorda: !!p.adversarioConcorda, estado: "pendente", criadoEm: new Date().toISOString(), decididoEm: null, nota: "" }]);
    addHistorico(clubeById(p.clubeId)?.nome || "Clube", `Pedido de alteração (${TIPOS_ALTERACAO[p.tipo]})`);
  }, [addHistorico]);
  const onDecidirAlteracao = useCallback((id, estado, nota) => {
    setAlteracoes((prev) => prev.map((a) => (a.id === id ? { ...a, estado, nota, decididoEm: new Date().toISOString() } : a)));
    addHistorico("Gabinete", `Pedido ${estado === "aprovada" ? "aprovado" : "recusado"}`);
  }, [addHistorico]);
  const onAlteracaoDireta = useCallback((p) => {
    const agora = new Date().toISOString();
    setAlteracoes((prev) => [...prev, { id: `al-${Date.now()}-${prev.length}`, chave: p.chave, clubeId: null, compId: p.compId, tipo: p.tipo, novaData: p.novaData || "", novaHora: p.novaHora || "", novoCampo: (p.novoCampo || "").trim(), motivo: p.motivo.trim(), adversarioConcorda: false, estado: "aprovada", criadoEm: agora, decididoEm: agora, nota: "" }]);
    addHistorico("Gabinete", `Alteração direta (${TIPOS_ALTERACAO[p.tipo]})`);
  }, [addHistorico]);

  // Importação em massa: cria clubes/perfis, inscreve todas as equipas de uma vez e compõe as provas afetadas uma só vez.
  const onImportar = useCallback(async (val, gerarCodigos) => {
    const idPorNome = {};
    const novosIds = [];
    val.clubes.forEach((c) => {
      if (c.estado === "novo") { const id = addClube(c.nome, c.concelhoId); idPorNome[normChave(c.nome)] = id; novosIds.push([id, c.nome]); }
      else if (c.estado === "existe") idPorNome[normChave(c.nome)] = c.clubeId;
    });
    const novosPerfis = {};
    val.clubes.forEach((c) => { const id = idPorNome[normChave(c.nome)]; if (c.perfil && id) novosPerfis[id] = { ...c.perfil, atualizado: new Date().toLocaleDateString("pt-PT") }; });
    if (Object.keys(novosPerfis).length) setPerfis((prev) => ({ ...prev, ...novosPerfis }));
    const novas = [];
    let i = 0;
    val.equipas.filter((e) => e.estado === "ok").forEach((e) => {
      const clubeId = e.clubeId || idPorNome[normChave(e.clubeNome)];
      if (!clubeId) return;
      for (let k = 0; k < e.aInscrever; k++) novas.push({ id: `t-${Date.now()}-i${i++}`, clubeId, competicaoId: e.compId, serie: null, equipaSeed: null, recinto: e.recinto || null, desencontrarDe: null, data: new Date().toLocaleDateString("pt-PT"), estado: "Confirmada" });
    });
    if (novas.length) {
      const todas = [...teamsRef.current, ...novas];
      teamsRef.current = todas;
      setTeams(todas);
      const rotuladas = computeLabels(todas);
      const afetadas = [...new Set(novas.map((t) => t.competicaoId))];
      setDraws((prev) => {
        const next = { ...prev };
        afetadas.forEach((compId) => { next[compId] = comporProva(compId, rotuladas, prev[compId]); });
        return next;
      });
    }
    let codigos = null;
    if (gerarCodigos && novosIds.length) {
      const claros = await onGerarCodigos(novosIds.map(([id]) => id));
      codigos = novosIds.map(([id, nome]) => [nome, claros[id]]);
    }
    setVersaoDados((v) => v + 1);
    addHistorico("Gabinete", `Importação Excel: ${novosIds.length} clube(s), ${novas.length} equipa(s)`);
    return { clubes: novosIds.length, perfis: Object.keys(novosPerfis).length, equipas: novas.length, codigos };
  }, [addHistorico, onGerarCodigos]);

  const tabs = [
    { id: "inicio", label: "Início", icon: Shield },
    { id: "registo", label: "Registar clube", icon: ClipboardList },
    { id: "resultados", label: "Resultados", icon: ClipboardList },
    { id: "publico", label: "Calendários FPF", icon: CalendarDays },
    { id: "ajuda", label: "Ajuda", icon: HelpCircle },
  ];
  const nPendentes = alteracoes.filter((a) => a.estado === "pendente").length;
  // Separadores do Gabinete, agrupados por tema.
  const gruposGab = modoGabinete
    ? [
        { id: "g-clubes", label: "Clubes", icon: Users, tabs: [
          { id: "clubes", label: "Clubes registados", icon: Users },
          { id: "codigos", label: "Códigos dos clubes", icon: Shield },
          { id: "importar", label: "Importar Excel", icon: FileDown },
          { id: "comunicacoes", label: "Comunicações", icon: ClipboardList },
        ] },
        { id: "g-competicao", label: "Competição", icon: LayoutGrid, tabs: [
          { id: "equipas", label: "Equipas inscritas", icon: Users },
          { id: "quadros", label: "Quadros competitivos", icon: LayoutGrid },
          { id: "zonas", label: "Zonas Geográficas", icon: MapPin },
          { id: "momentos", label: "2.º momento", icon: LayoutGrid },
        ] },
        { id: "g-sistema", label: "Sistema", icon: Activity, tabs: [
          { id: "config", label: "Configuração", icon: LayoutGrid },
          { id: "sistema", label: "Estado do sistema", icon: Activity },
          { id: "novaepoca", label: "Nova época", icon: RotateCcw },
        ] },
      ]
    : [];
  const grupoAtivo = gruposGab.find((g) => g.tabs.some((t) => t.id === tab));

  return (
    <div className="pf-body min-h-screen w-full" style={{ backgroundColor: T.bg }}>
      <style>{FONT_CSS}</style>
      <a href="#conteudo" className="pf-skip">Saltar para o conteúdo</a>
      <header className="z-30 border-b sm:sticky sm:top-0" style={{ borderColor: T.line, backgroundColor: "rgba(255,255,255,.92)", backdropFilter: "blur(10px)", WebkitBackdropFilter: "blur(10px)" }}>
        <div aria-hidden="true" style={{ height: 4, background: "linear-gradient(90deg, #A12636, #5B121C 60%, #160A0D)" }} />
        <div className="mx-auto flex max-w-6xl items-center gap-3 px-5 py-4">
          <img src={LOGO_SRC} alt="Distrital Pro" className="h-11 w-11 shrink-0 object-contain" />
          <div className="flex-1">
            <h1 className="pf-display text-base font-semibold leading-tight" style={{ color: T.text }}>
              <span style={{ color: T.text }}>Distrital</span><span style={{ color: T.brandText }}>Pro</span>
            </h1>
            <p className="pf-body hidden text-xs sm:block" style={{ color: T.text3 }}>
              {modoGabinete ? `Gabinete Técnico · ${AC.sigla} · Época ${AC.epoca}` : "Inscrições e quadros competitivos para o futebol distrital"}
            </p>
          </div>
          {modoGabinete && (
            <div role="status" aria-live="polite" className={`pf-mono text-right text-[11px] ${gravacao.erro ? "" : "hidden sm:block"}`} style={{ color: gravacao.erro ? T.danger : T.text3 }}>
              {gravacao.erro ? (
                <button type="button" onClick={() => setTab("sistema")} className="pf-mono pf-focus rounded text-right text-[11px] underline" style={{ color: T.danger }}>
                  {estadoGravacao || "Falha ao guardar"} · ver detalhes
                </button>
              ) : (estadoGravacao || "A carregar…")}
            </div>
          )}
          {modoGabinete ? (
            <>
              <button onClick={sairGabinete} className="pf-body pf-focus rounded-md border px-3 py-1.5 text-xs font-semibold" style={{ borderColor: T.line, color: T.text2 }}>
                Sair do Gabinete Técnico
              </button>
            </>
          ) : (
            <button onClick={() => setMostrarLogin(true)} aria-haspopup="dialog" className="pf-body pf-focus rounded-md border px-3 py-1.5 text-xs font-semibold" style={{ borderColor: T.line, color: T.text2 }}>
              Acesso Gabinete Técnico
            </button>
          )}
        </div>
        <nav aria-label="Secções da plataforma" className="mx-auto flex max-w-6xl gap-1 overflow-x-auto px-5 pb-3">
          {tabs.map((t) => {
            const Icon = t.icon;
            const active = tab === t.id;
            return (
              <button key={t.id} onClick={() => setTab(t.id)} aria-current={active ? "page" : undefined} className="pf-nav-pill pf-body flex shrink-0 items-center gap-1.5 rounded-full px-4 py-2 text-sm font-semibold" style={{ backgroundColor: active ? T.ink : "transparent", color: active ? "#FFFFFF" : T.text2 }}>
                <Icon size={15} aria-hidden="true" /> {t.label}
              </button>
            );
          })}
        </nav>

        {modoGabinete && (
          <div style={{ borderTop: `1px solid ${T.lineSoft}`, backgroundColor: T.surface }}>
            <nav aria-label="Áreas do Gabinete" className="mx-auto flex max-w-6xl gap-1 overflow-x-auto px-5 pt-2">
              <span className="pf-body flex shrink-0 items-center px-2 text-[11px] font-semibold uppercase tracking-wide" style={{ color: T.text3 }}>Gabinete</span>
              {gruposGab.map((g) => {
                const Icon = g.icon;
                const ativo = grupoAtivo && grupoAtivo.id === g.id;
                return (
                  <button key={g.id} type="button" onClick={() => setTab(g.tabs[0].id)} aria-current={ativo ? "true" : undefined} className="pf-tab-btn pf-body flex shrink-0 items-center gap-1.5 rounded-md px-3 py-1.5 text-sm font-semibold" style={{ backgroundColor: ativo ? T.brandSoft : "transparent", color: ativo ? T.text : T.text2 }}>
                    <Icon size={14} aria-hidden="true" /> {g.label}
                  </button>
                );
              })}
            </nav>
            {grupoAtivo && (
              <nav aria-label={`Separadores de ${grupoAtivo.label}`} className="mx-auto flex max-w-6xl gap-1 overflow-x-auto px-5">
                {grupoAtivo.tabs.map((t) => {
                  const Icon = t.icon;
                  const active = tab === t.id;
                  return (
                    <button key={t.id} type="button" onClick={() => setTab(t.id)} aria-current={active ? "page" : undefined} className="pf-tab-btn pf-body flex shrink-0 items-center gap-1.5 border-b-2 px-3 py-2 text-sm font-medium" style={{ borderColor: active ? T.brand : "transparent", color: active ? T.text : T.text3 }}>
                      <Icon size={14} aria-hidden="true" /> {t.label}
                    </button>
                  );
                })}
              </nav>
            )}
          </div>
        )}
      </header>

      <main id="conteudo" ref={mainRef} tabIndex={-1} className="mx-auto max-w-6xl px-5 py-8">
        {tab === "inicio" && <LandingPage teamsLabeled={teamsLabeled} draws={draws} publicados={publicados} />}
        {tab === "registo" && <PortalClubeTab perfis={perfis} codigos={codigos} comCodigo={comCodigo} onPerfilDoServidor={onPerfilDoServidor} onSavePerfil={onSavePerfil} teamsLabeled={teamsLabeled} draws={draws} onRegister={registar} pedidosDesencontro={pedidosDesencontro} onAddPedido={onAddPedido} onRemovePedido={onRemovePedido} alteracoes={alteracoes} onAddAlteracao={onAddAlteracao} onExportarPDF={pedirPDF} epocaAnterior={epocaAnterior} />}
        {modoGabinete && tab === "config" && <ConfigAssociacaoTab cfg={cfg} onSaveCfg={onSaveCfg} onAddConcelho={onAddConcelho} />}
        {modoGabinete && tab === "codigos" && <CodigosClubesTab perfis={perfis} codigos={codigos} codigosCif={codigosCif} senha={senhaSessao.current} onGerar={onGerarCodigos} onAddClube={onAddClube} />}
        {modoGabinete && tab === "clubes" && <ClubesRegistadosTab perfis={perfis} teamsLabeled={teamsLabeled} onExportarPDF={pedirPDF} />}
        {tab === "ajuda" && <AjudaTab modoGabinete={modoGabinete} />}
        {modoGabinete && tab === "sistema" && (
          <EstadoSistemaTab
            gravacao={gravacao}
            onGuardarAgora={() => { tentativasGravar.current = 0; setVersaoDados((v) => v + 1); }}
            payloadAtual={montarPayload}
            resumo={{ clubes: Object.keys(perfis).length, equipas: teams.length, codigos: Object.keys(codigos).length, provas: COMPETICOES.length }}
          />
        )}
        {tab === "publico" && <CalendariosFPF />}
        {tab === "resultados" && <ResultadosTab teamsLabeled={teamsLabeled} draws={draws} comCodigo={comCodigo} />}
        {modoGabinete && tab === "momentos" && <MomentosTab teamsLabeled={teamsLabeled} draws={draws} momentos={momentos} onGuardarMomento={onGuardarMomento} />}
        {modoGabinete && tab === "equipas" && <EquipasTab teamsLabeled={teamsLabeled} onRemoveEquipa={removerEquipa} onExportarPDF={setPrintRequest} />}
        {modoGabinete && tab === "quadros" && <QuadrosTab teamsLabeled={teamsLabeled} draws={draws} onUpdateDraw={onUpdateDraw} onRemoveEquipa={removerEquipa} onExportarPDF={setPrintRequest} pedidosDesencontro={pedidosDesencontro} />}
        {modoGabinete && tab === "zonas" && <ZonasGeograficasTab teamsLabeled={teamsLabeled} onExportarPDF={setPrintRequest} />}
        {modoGabinete && tab === "novaepoca" && <NovaEpocaTab teams={teams} epocaAnterior={epocaAnterior} onNovaEpoca={onNovaEpoca} />}
        {modoGabinete && tab === "importar" && <ImportarTab perfis={perfis} teams={teams} onAplicar={onImportar} />}
        {modoGabinete && tab === "comunicacoes" && <ComunicacoesTab perfis={perfis} teamsLabeled={teamsLabeled} draws={draws} publicados={publicados} />}
      </main>
      <footer className="no-print border-t" style={{ borderColor: T.line, backgroundColor: T.surface }}>
        <div className="mx-auto flex max-w-6xl flex-wrap items-center justify-between gap-2 px-5 py-5">
          <p className="pf-body text-xs" style={{ color: T.text3 }}>
            <strong style={{ color: T.text }}>Distrital<span style={{ color: T.brandText }}>Pro</span></strong> · plataforma independente de inscrições, ao serviço das associações de futebol.
          </p>
          <p className="pf-body text-xs" style={{ color: T.text3 }}>Em uso por: <strong style={{ color: T.text2 }}>{AC.nome}</strong> · <button type="button" onClick={abrirPrivacidade} className="pf-focus underline" style={{ color: T.text2 }}>Política de Privacidade</button></p>
        </div>
      </footer>
      {verPrivacidade && <PoliticaPrivacidade onFechar={() => setVerPrivacidade(false)} />}
      {mostrarLogin && !modoGabinete && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4" style={{ backgroundColor: "rgba(22,10,13,.55)" }} onMouseDown={(e) => { if (e.target === e.currentTarget) fecharLogin(); }}>
          <div role="dialog" aria-modal="true" aria-labelledby="login-titulo" className="w-full max-w-sm rounded-3xl p-6" style={{ backgroundColor: T.surface, boxShadow: "0 30px 80px -20px rgba(22,10,13,.6)" }}>
          <form onSubmit={tentarEntrar} onKeyDown={(e) => e.key === "Escape" && fecharLogin()} className="space-y-4">
            <div className="flex items-start justify-between gap-3">
              <div>
                <h2 id="login-titulo" className="pf-display text-xl" style={{ color: T.text }}>Acesso Gabinete Técnico</h2>
                <p className="pf-body mt-1 text-sm" style={{ color: T.text3 }}>{AC.nome}</p>
              </div>
              <button type="button" onClick={fecharLogin} className="pf-focus rounded-full p-1" aria-label="Fechar" style={{ color: T.text3 }}><X size={18} aria-hidden="true" /></button>
            </div>
            <div>
              <label htmlFor="login-id" className="pf-body block text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>ID de acesso</label>
              <input id="login-id" autoFocus autoComplete="username" autoCapitalize="none" spellCheck={false} value={idInput} onChange={(e) => { setIdInput(e.target.value); setErroLogin(false); }} className="pf-body pf-focus mt-1.5 w-full rounded-lg border px-3 py-2.5 text-sm" style={{ borderColor: erroLogin ? T.danger : T.line, color: T.text, backgroundColor: T.surface2 }} />
            </div>
            <div>
              <label htmlFor="login-pass" className="pf-body block text-xs font-semibold uppercase tracking-wide" style={{ color: T.text2 }}>Palavra-passe</label>
              <input id="login-pass" type="password" autoComplete="current-password" value={passwordInput} onChange={(e) => { setPasswordInput(e.target.value); setErroLogin(false); }} className="pf-body pf-focus mt-1.5 w-full rounded-lg border px-3 py-2.5 text-sm" style={{ borderColor: erroLogin ? T.danger : T.line, color: T.text, backgroundColor: T.surface2 }} />
            </div>
            {erroLogin && <p role="alert" className="pf-body text-sm" style={{ color: T.danger }}>{typeof erroLogin === "string" ? erroLogin : "ID ou palavra-passe incorretos."}</p>}
            <button type="submit" disabled={!idInput.trim() || !passwordInput || aEntrar} className="pf-btn-brand pf-body pf-focus w-full rounded-xl py-3 text-sm font-semibold disabled:opacity-40" style={{ color: "#FFFFFF" }}>{aEntrar ? "A entrar…" : "Entrar"}</button>
          </form>
          </div>
        </div>
      )}
      {printRequest && <RelatorioPDF request={printRequest} onClose={() => setPrintRequest(null)} />}
    </div>
  );
}

export default function App() {
  return (
    <LimiteErros>
      <AppInterna />
    </LimiteErros>
  );
}
