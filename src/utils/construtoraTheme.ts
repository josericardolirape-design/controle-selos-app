import { normalizeText } from "../services/checklistClient";

export interface ConstrutoraTheme {
  badgeClass: string;
  accentBorderClass: string;
  cardTintClass: string;
  dotClass: string;
  iconClass: string;
  textClass: string;
}

const ELITE_THEME: ConstrutoraTheme = {
  badgeClass: "bg-blue-50 text-blue-900 border-blue-300",
  accentBorderClass: "border-l-4 border-l-blue-600 border-blue-200",
  cardTintClass: "bg-blue-50/40",
  dotClass: "bg-blue-600",
  iconClass: "text-blue-700",
  textClass: "text-blue-900",
};

const MULTISET_THEME: ConstrutoraTheme = {
  badgeClass: "bg-orange-50 text-orange-950 border-orange-300",
  accentBorderClass: "border-l-4 border-l-orange-600 border-orange-200",
  cardTintClass: "bg-orange-50/45",
  dotClass: "bg-orange-600",
  iconClass: "text-orange-700",
  textClass: "text-orange-950",
};

const FALLBACK_THEMES: ConstrutoraTheme[] = [
  {
    badgeClass: "bg-teal-50 text-teal-900 border-teal-300",
    accentBorderClass: "border-l-4 border-l-teal-600 border-teal-200",
    cardTintClass: "bg-teal-50/40",
    dotClass: "bg-teal-600",
    iconClass: "text-teal-700",
    textClass: "text-teal-900",
  },
  {
    badgeClass: "bg-indigo-50 text-indigo-900 border-indigo-300",
    accentBorderClass: "border-l-4 border-l-indigo-600 border-indigo-200",
    cardTintClass: "bg-indigo-50/40",
    dotClass: "bg-indigo-600",
    iconClass: "text-indigo-700",
    textClass: "text-indigo-900",
  },
  {
    badgeClass: "bg-rose-50 text-rose-900 border-rose-300",
    accentBorderClass: "border-l-4 border-l-rose-600 border-rose-200",
    cardTintClass: "bg-rose-50/40",
    dotClass: "bg-rose-600",
    iconClass: "text-rose-700",
    textClass: "text-rose-900",
  },
  {
    badgeClass: "bg-cyan-50 text-cyan-900 border-cyan-300",
    accentBorderClass: "border-l-4 border-l-cyan-600 border-cyan-200",
    cardTintClass: "bg-cyan-50/40",
    dotClass: "bg-cyan-600",
    iconClass: "text-cyan-700",
    textClass: "text-cyan-900",
  },
];

const NEUTRAL_THEME: ConstrutoraTheme = {
  badgeClass: "bg-slate-100 text-slate-700 border-slate-300",
  accentBorderClass: "border-l-4 border-l-slate-400 border-slate-200",
  cardTintClass: "bg-slate-50/70",
  dotClass: "bg-slate-500",
  iconClass: "text-slate-600",
  textClass: "text-slate-800",
};

export function getConstrutoraTheme(construtora?: string | null): ConstrutoraTheme {
  const norm = normalizeText(construtora || "");
  if (!norm || norm === "sem construtora" || norm === "construtora nao definida") {
    return NEUTRAL_THEME;
  }
  if (norm.includes("elite")) {
    return ELITE_THEME;
  }
  if (norm.includes("multiset")) {
    return MULTISET_THEME;
  }

  let hash = 0;
  for (let i = 0; i < norm.length; i += 1) {
    hash = (hash * 31 + norm.charCodeAt(i)) >>> 0;
  }
  return FALLBACK_THEMES[hash % FALLBACK_THEMES.length];
}
