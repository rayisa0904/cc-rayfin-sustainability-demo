import * as atlas from "azure-maps-control";
import "azure-maps-control/dist/atlas.min.css";
import React, { useEffect, useRef, useState } from "react";
import { createRoot } from "react-dom/client";
import html2canvas from "html2canvas";
import { jsPDF } from "jspdf";
import { InteractionRequiredAuthError, PublicClientApplication } from "@azure/msal-browser";
import "./styles.css";

type CommentarySection = "Executive Summary" | "Recommendations";
type RegionFilter = "All" | "UK" | "Germany" | "France";
type CountryFilter = Exclude<RegionFilter, "All">;
type ScopeFilter = "All" | "Scope 1" | "Scope 2" | "Scope 3";
type EmissionsScope = Exclude<ScopeFilter, "All">;
type ThemeMode = "light" | "dark";
type ExportFormat = "board-pack" | "regulatory-annex" | "country-report" | "current-view";

type AgentMessage = {
  id: string;
  role: "agent" | "user";
  content: string;
  sources?: string[];
  widgetId?: string;
};

type AiWidget = {
  id: string;
  title: string;
  description: string;
  chartType: "bar" | "donut";
  mode: "dynamic" | "snapshot";
  updatedAt: string;
  items: Array<{ label: string; value: number; max: number; suffix: string }>;
  table?: {
    columns: string[];
    rows: string[][];
  };
  insights?: string[];
};

type Indicator = {
  title: string;
  protocol: string;
  value: string;
  unit: string;
  delta: string;
  direction: "up" | "down";
  favourable: boolean;
  footnote: string;
  series: number[];
};

type KpiMovementItem = {
  id: string;
  title: string;
  protocol: string;
  latest: string;
  unit: string;
  changePct: number;
  favourable: boolean;
  targetStatus: "On track" | "Watch" | "Off track";
  targetTone: "good" | "watch" | "bad";
  target: string;
  quality: string;
  commentary: string;
  series: Array<{ year: string; value: number }>;
};

type NarrativeDraft = {
  lead: string;
  drivers: string;
  countryView: string;
  outlook: string;
  disclosure: string;
  decisions: string[];
};

const metrics = {
  customer: "Northwind Manufacturing Group",
  period: "2025",
  priorYearEmissions: 56000,
  currentYearEmissions: 45854,
  reductionPct: 18.12,
  renewableEnergyPrior: 46.3,
  renewableEnergyCurrent: 69.3,
  sustainabilityScorePrior: 70.3,
  sustainabilityScoreCurrent: 83,
  targetReductionPct: 15,
  netZeroTarget: 2040,
};

const emissionsByRegion: Array<{
  region: CountryFilter;
  fy2024: number;
  fy2025: number;
  reduction: number;
  renewableEnergy: number;
  sustainabilityScore: number;
  coordinates: [number, number];
}> = [
  { region: "UK", fy2024: 27200, fy2025: 22304, reduction: 18, renewableEnergy: 71, sustainabilityScore: 84, coordinates: [-0.1276, 51.5072] },
  { region: "Germany", fy2024: 17000, fy2025: 14110, reduction: 17, renewableEnergy: 71, sustainabilityScore: 82, coordinates: [10.4, 51.1] },
  { region: "France", fy2024: 11800, fy2025: 9440, reduction: 20, renewableEnergy: 66, sustainabilityScore: 83, coordinates: [2.2, 46.6] },
];

const countries: CountryFilter[] = ["UK", "Germany", "France"];

const azureMapsConfig = {
  clientId: "6ccb40fe-7a5f-4aa2-8fe3-e584f5992ca3",
  aadAppId: "bb114528-cc0c-445f-b1c4-f11a7f265ba0",
  aadTenant: "d81a2d8c-e3b8-45b2-b235-19e6c7d90d09",
};

const fabricDataAgent = {
  name: "SustainabilityReportDataAgent",
  workspaceId: "5bd3739d-fb59-433e-9a1a-b2ff99327412",
  itemId: "d9f9f277-a29b-4241-add2-6e393dabf623",
  tenantId: "d81a2d8c-e3b8-45b2-b235-19e6c7d90d09",
  mcpUrl:
    "https://api.fabric.microsoft.com/v1/mcp/workspaces/5bd3739d-fb59-433e-9a1a-b2ff99327412/dataagents/d9f9f277-a29b-4241-add2-6e393dabf623/agent",
};

const dataAgentProxyUrl =
  import.meta.env.VITE_DATA_AGENT_PROXY_URL ??
  "https://cc-fabric-agent-proxy-65cec569.azurewebsites.net/api/data-agent/ask";

const msalClient = new PublicClientApplication({
  auth: {
    clientId: azureMapsConfig.aadAppId,
    authority: `https://login.microsoftonline.com/${fabricDataAgent.tenantId}`,
    redirectUri: window.location.origin,
  },
  cache: {
    cacheLocation: "localStorage",
  },
});

const msalReady = msalClient.initialize();

const emissionsByScope = [
  { scope: "Scope 1", tonnes: 11299 },
  { scope: "Scope 2", tonnes: 8842 },
  { scope: "Scope 3", tonnes: 25713 },
];

const emissionsScopes: EmissionsScope[] = ["Scope 1", "Scope 2", "Scope 3"];

const emissionsByRegionScope: Record<CountryFilter, Record<"FY2024" | "FY2025", Record<EmissionsScope, number>>> = {
  UK: {
    FY2024: { "Scope 1": 6800, "Scope 2": 5300, "Scope 3": 15100 },
    FY2025: { "Scope 1": 5576, "Scope 2": 4346, "Scope 3": 12382 },
  },
  Germany: {
    FY2024: { "Scope 1": 4100, "Scope 2": 3200, "Scope 3": 9700 },
    FY2025: { "Scope 1": 3403, "Scope 2": 2656, "Scope 3": 8051 },
  },
  France: {
    FY2024: { "Scope 1": 2900, "Scope 2": 2300, "Scope 3": 6600 },
    FY2025: { "Scope 1": 2320, "Scope 2": 1840, "Scope 3": 5280 },
  },
};

const sustainabilityTrend = [
  { year: "FY2021", emissions: 52800, scope1: 18200, scope2: 14200, scope3: 20400, renewableEnergy: 41, score: 62, intensity: 64, energyGWh: 92.1, fleetEv: 6, waterWithdrawal000m3: 120.0, wasteDivertedPct: 70.6, itAssetsReusedPct: 90 },
  { year: "FY2022", emissions: 50520, scope1: 17100, scope2: 13150, scope3: 20270, renewableEnergy: 44, score: 66, intensity: 58, energyGWh: 90.2, fleetEv: 11, waterWithdrawal000m3: 116.0, wasteDivertedPct: 73.4, itAssetsReusedPct: 91 },
  { year: "FY2023", emissions: 48200, scope1: 15800, scope2: 12100, scope3: 20300, renewableEnergy: 49, score: 70, intensity: 53, energyGWh: 88.9, fleetEv: 17, waterWithdrawal000m3: 112.5, wasteDivertedPct: 76.1, itAssetsReusedPct: 92 },
  { year: "FY2024", emissions: 56000, scope1: 13800, scope2: 10800, scope3: 31400, renewableEnergy: 46.3, score: 70.3, intensity: 51, energyGWh: 94, fleetEv: 22, waterWithdrawal000m3: 110.0, wasteDivertedPct: 78.5, itAssetsReusedPct: 93 },
  { year: "FY2025", emissions: 45854, scope1: 11299, scope2: 8842, scope3: 25713, renewableEnergy: 69.3, score: 83, intensity: 44.8, energyGWh: 88.36, fleetEv: 29, waterWithdrawal000m3: 103.0, wasteDivertedPct: 82.0, itAssetsReusedPct: 95 },
];

const scopeTrend = sustainabilityTrend.map(({ year, scope1, scope2, scope3 }) => ({ year, scope1, scope2, scope3 }));

const scope3Categories = [
  { category: "Purchased goods and services", tonnes: 11240 },
  { category: "Use of sold hardware", tonnes: 7240 },
  { category: "Upstream transport", tonnes: 3140 },
  { category: "Business travel", tonnes: 2088 },
  { category: "Waste and end-of-life", tonnes: 2005 },
];

const focusAreas = [
  { icon: "⚡", title: "Renewable procurement", status: "Ahead", progress: 71, detail: "Expand market-based certificates in Germany and France." },
  { icon: "🚚", title: "Fleet electrification", status: "Scaling", progress: 58, detail: "Move remaining service fleet to EV transition plan." },
  { icon: "🏭", title: "Supplier engagement", status: "At risk", progress: 44, detail: "Prioritise Scope 3 supplier scorecards and procurement levers." },
];

const emissionsByScopeComparison = [
  { scope: "Scope 1", fy2024: 13800, fy2025: 11299, change: -2501, changePct: -18.1 },
  { scope: "Scope 2", fy2024: 10800, fy2025: 8842, change: -1958, changePct: -18.1 },
  { scope: "Scope 3", fy2024: 31400, fy2025: 25713, change: -5687, changePct: -18.1 },
];

const originalCommentary: Record<CommentarySection, string> = {
  "Executive Summary":
    "Northwind Manufacturing Group reduced total emissions by 18% year-over-year, exceeding its annual target of 15%. Renewable energy adoption increased from 46% to 71%, placing the organisation ahead of its sustainability roadmap.",
  Recommendations:
    "Prioritise supplier engagement for Scope 3 emissions and extend renewable procurement into remaining facilities.",
};

const approvedCommentary: Record<CommentarySection, string> = {
  "Executive Summary":
    "Northwind Manufacturing Group reduced total emissions by 18% year-over-year and exceeded the 15% annual reduction target. Renewable electricity adoption increased materially, supporting continued progress toward the 2040 net-zero commitment.",
  Recommendations:
    "Prioritise supplier engagement for Scope 3 emissions, expand renewable procurement in Germany and France, and target natural gas reduction through facilities efficiency programmes.",
};

const suggestedQuestions = [
  "Why did Germany's Scope 2 rise in 2024?",
  "Are we on track for the 2030 target?",
  "What is the biggest Scope 3 category?",
  "Compare the UK and France",
];

function formatNumber(value: number) {
  return new Intl.NumberFormat("en-GB").format(value);
}

function formatYearLabel(year: string | number) {
  return String(year).replace("FY", "");
}

function getSliderProgress(year: number) {
  return `${((year - 2021) / 4) * 100}%`;
}

function getSelectedRegionRows(regions: CountryFilter[]) {
  return emissionsByRegion.filter((item) => regions.includes(item.region));
}

function formatSelectedRegions(regions: CountryFilter[]) {
  return regions.length === countries.length ? "All countries" : regions.join(" + ");
}

function getCurrentMetrics(regions: CountryFilter[]) {
  const rows = getSelectedRegionRows(regions);
  if (rows.length === countries.length) {
    return {
      label: "All regions",
      totalEmissions: metrics.currentYearEmissions,
      priorEmissions: metrics.priorYearEmissions,
      reductionPct: metrics.reductionPct,
      renewableEnergy: metrics.renewableEnergyCurrent,
      sustainabilityScore: metrics.sustainabilityScoreCurrent,
    };
  }

  const totalEmissions = rows.reduce((sum, row) => sum + row.fy2025, 0);
  const priorEmissions = rows.reduce((sum, row) => sum + row.fy2024, 0);
  const weighted = (key: "renewableEnergy" | "sustainabilityScore") =>
    rows.reduce((sum, row) => sum + row[key] * row.fy2025, 0) / Math.max(totalEmissions, 1);

  return {
    label: formatSelectedRegions(regions),
    totalEmissions,
    priorEmissions,
    reductionPct: Number((((priorEmissions - totalEmissions) / Math.max(priorEmissions, 1)) * 100).toFixed(1)),
    renewableEnergy: Number(weighted("renewableEnergy").toFixed(1)),
    sustainabilityScore: Number(weighted("sustainabilityScore").toFixed(1)),
  };
}

function getScopeValue(item: typeof scopeTrend[number], scope: ScopeFilter) {
  if (scope === "Scope 1") return item.scope1;
  if (scope === "Scope 2") return item.scope2;
  if (scope === "Scope 3") return item.scope3;
  return item.scope1 + item.scope2 + item.scope3;
}

function getScopeKey(scope: EmissionsScope) {
  if (scope === "Scope 1") return "scope1";
  if (scope === "Scope 2") return "scope2";
  return "scope3";
}

function getRegionalScopeValueForCountry(year: string, region: CountryFilter, scope: ScopeFilter) {
  const global = scopeTrend.find((item) => item.year === year);
  if (!global) return 0;

  if ((year === "FY2024" || year === "FY2025") && scope !== "All") {
    return emissionsByRegionScope[region][year][scope];
  }

  if (year === "FY2024" || year === "FY2025") {
    return Object.values(emissionsByRegionScope[region][year]).reduce((sum, value) => sum + value, 0);
  }

  if (scope !== "All") {
    const globalFy2024 = scopeTrend.find((item) => item.year === "FY2024")!;
    const regionFy2024Scope = emissionsByRegionScope[region].FY2024[scope];
    return Math.round(global[getScopeKey(scope)] * (regionFy2024Scope / globalFy2024[getScopeKey(scope)]));
  }

  const regionFy2024 = Object.values(emissionsByRegionScope[region].FY2024).reduce((sum, value) => sum + value, 0);
  return Math.round(getScopeValue(global, "All") * (regionFy2024 / metrics.priorYearEmissions));
}

function getRegionalScopeValue(year: string, regions: CountryFilter[], scope: ScopeFilter) {
  if (regions.length === countries.length) {
    const global = scopeTrend.find((item) => item.year === year);
    return global ? getScopeValue(global, scope) : 0;
  }

  return regions.reduce((sum, region) => sum + getRegionalScopeValueForCountry(year, region, scope), 0);
}

function getRegionalScopesValue(year: string, regions: CountryFilter[], scopes: EmissionsScope[]) {
  return scopes.reduce((sum, scope) => sum + getRegionalScopeValue(year, regions, scope), 0);
}

function getTrendPoints(regions: CountryFilter[], scopes: EmissionsScope[], fromYear: number, toYear: number) {
  return scopeTrend
    .filter((item) => {
      const year = Number(item.year.replace("FY", ""));
      return year >= fromYear && year <= toYear;
    })
    .map((item) => ({
      year: item.year,
      value: getRegionalScopesValue(item.year, regions, scopes),
    }));
}

function getScopeMix(regions: CountryFilter[], year: number) {
  const fiscalYear = `FY${year}`;
  return emissionsScopes.map((scope) => ({
    label: scope,
    value: getRegionalScopeValue(fiscalYear, regions, scope),
  }));
}

function getRegionalSustainabilityTrend(regions: CountryFilter[], fromYear: number, toYear: number) {
  const selectedMetrics = getCurrentMetrics(regions);
  const renewableAdjustment = regions.length === countries.length ? 0 : selectedMetrics.renewableEnergy - metrics.renewableEnergyCurrent;
  const scoreAdjustment = regions.length === countries.length ? 0 : selectedMetrics.sustainabilityScore - metrics.sustainabilityScoreCurrent;
  return sustainabilityTrend
    .filter((point) => {
      const year = Number(point.year.replace("FY", ""));
      return year >= fromYear && year <= toYear;
    })
    .map((point) => ({
      ...point,
      renewableEnergy: Math.max(0, Math.min(100, Number((point.renewableEnergy + renewableAdjustment).toFixed(1)))),
      score: Math.max(0, Math.min(100, Number((point.score + scoreAdjustment).toFixed(1)))),
    }));
}

function getIndicatorYearIndex(year: number) {
  return Math.max(0, Math.min(sustainabilityTrend.length - 1, year - 2021));
}

function scaleSeries(series: number[], factor: number) {
  return series.map((value) => Math.round(value * factor * 10) / 10);
}

function formatSelectedScopes(scopes: EmissionsScope[]) {
  return scopes.length === emissionsScopes.length ? "Scopes 1:2:3" : scopes.map((scope) => scope.replace("Scope ", "S")).join(" + ");
}

function getIndicators(regions: CountryFilter[], scopes: EmissionsScope[], fromYear: number, toYear: number): Indicator[] {
  const fromIndex = getIndicatorYearIndex(fromYear);
  const toIndex = getIndicatorYearIndex(toYear);
  const selectedRows = getSelectedRegionRows(regions);
  const totalFactor = selectedRows.reduce((sum, row) => sum + row.fy2024, 0) / metrics.priorYearEmissions;
  const totalSeries = sustainabilityTrend.map((point) => Math.round(point.emissions * totalFactor));
  const scope1Series = scopeTrend.map((point) => getRegionalScopeValue(point.year, regions, "Scope 1"));
  const scope2Series = scopeTrend.map((point) => getRegionalScopeValue(point.year, regions, "Scope 2"));
  const scope3Series = scopeTrend.map((point) => getRegionalScopeValue(point.year, regions, "Scope 3"));
  const currentTotal = scopes.length === emissionsScopes.length ? totalSeries[toIndex] : getRegionalScopesValue(`FY${toYear}`, regions, scopes);
  const previousTotal = scopes.length === emissionsScopes.length ? totalSeries[fromIndex] : getRegionalScopesValue(`FY${fromYear}`, regions, scopes);
  const selectedMetrics = getCurrentMetrics(regions);
  const regionAdjustment = regions.length === countries.length
    ? { renewable: 0, score: 0 }
    : {
        renewable: selectedMetrics.renewableEnergy - metrics.renewableEnergyCurrent,
        score: selectedMetrics.sustainabilityScore - metrics.sustainabilityScoreCurrent,
      };
  const renewableSeries = sustainabilityTrend.map((point) =>
    Math.max(0, Math.min(100, Number((point.renewableEnergy + regionAdjustment.renewable).toFixed(1)))),
  );
  const scoreSeries = sustainabilityTrend.map((point) =>
    Math.max(0, Math.min(100, Number((point.score + regionAdjustment.score).toFixed(1)))),
  );
  const intensitySeries = scaleSeries(sustainabilityTrend.map((point) => point.intensity), regions.length === countries.length ? 1 : 0.96);
  const energySeries = scaleSeries(sustainabilityTrend.map((point) => point.energyGWh), totalFactor);
  const fleetSeries = sustainabilityTrend.map((point) => Math.min(100, point.fleetEv + (regions.length === countries.length ? 0 : 2)));
  const waterSeries = scaleSeries(sustainabilityTrend.map((point) => point.waterWithdrawal000m3), regions.length === countries.length ? 1 : 0.94);
  const wasteSeries = sustainabilityTrend.map((point) => Math.min(100, point.wasteDivertedPct + (regions.length === countries.length ? 0 : 1.5)));

  const delta = (from: number, to: number, inverse = true) => {
    if (!from) return "0.0%";
    const pct = ((to - from) / from) * 100;
    const signed = pct >= 0 ? "+" : "";
    return `${inverse && pct < 0 ? "▼ " : pct >= 0 ? "▲ " : "▼ "}${signed}${pct.toFixed(1)}% ${fromYear}–${toYear}`;
  };

  const scopeIndicators: Record<EmissionsScope, Indicator> = {
    "Scope 1": {
      title: "Scope 1 — direct",
      protocol: "GHG Protocol",
      value: formatNumber(scope1Series[toIndex]),
      unit: "tCO2e",
      delta: delta(scope1Series[fromIndex], scope1Series[toIndex]),
      direction: scope1Series[toIndex] >= scope1Series[fromIndex] ? "up" : "down",
      favourable: scope1Series[toIndex] < scope1Series[fromIndex],
      footnote: "Metered · 99% coverage",
      series: scope1Series,
    },
    "Scope 2": {
      title: "Scope 2 — electricity",
      protocol: "GHG Protocol",
      value: formatNumber(scope2Series[toIndex]),
      unit: "tCO2e",
      delta: delta(scope2Series[fromIndex], scope2Series[toIndex]),
      direction: scope2Series[toIndex] >= scope2Series[fromIndex] ? "up" : "down",
      favourable: scope2Series[toIndex] < scope2Series[fromIndex],
      footnote: "Invoiced · dual reporting",
      series: scope2Series,
    },
    "Scope 3": {
      title: "Scope 3 — value chain",
      protocol: "GHG Protocol",
      value: formatNumber(scope3Series[toIndex]),
      unit: "tCO2e",
      delta: delta(scope3Series[fromIndex], scope3Series[toIndex]),
      direction: scope3Series[toIndex] >= scope3Series[fromIndex] ? "up" : "down",
      favourable: scope3Series[toIndex] < scope3Series[fromIndex],
      footnote: "58% supplier-specific",
      series: scope3Series,
    },
  };

  const indicatorSet: Indicator[] = [
    {
      title: "Total emissions",
      protocol: "GHG Protocol",
      value: formatNumber(currentTotal),
      unit: "tCO2e",
      delta: delta(previousTotal, currentTotal),
      direction: currentTotal >= previousTotal ? "up" : "down",
      favourable: currentTotal < previousTotal,
      footnote: scopes.length === emissionsScopes.length ? "Assured (S1/2) · Estimated (S3)" : `${formatSelectedScopes(scopes)} selected`,
      series: scopes.length === emissionsScopes.length ? totalSeries : scopeTrend.map((point) => getRegionalScopesValue(point.year, regions, scopes)),
    },
    ...scopes.map((scope) => scopeIndicators[scope]),
    {
      title: "Carbon intensity",
      protocol: "SECR",
      value: intensitySeries[toIndex].toFixed(1),
      unit: "tCO2e / £m revenue",
      delta: delta(intensitySeries[fromIndex], intensitySeries[toIndex]),
      direction: intensitySeries[toIndex] >= intensitySeries[fromIndex] ? "up" : "down",
      favourable: intensitySeries[toIndex] < intensitySeries[fromIndex],
      footnote: "Derived measure",
      series: intensitySeries,
    },
    {
      title: "Renewable electricity",
      protocol: "RE100",
      value: renewableSeries[toIndex].toFixed(0),
      unit: "%",
      delta: delta(renewableSeries[fromIndex], renewableSeries[toIndex], false),
      direction: renewableSeries[toIndex] >= renewableSeries[fromIndex] ? "up" : "down",
      favourable: renewableSeries[toIndex] > renewableSeries[fromIndex],
      footnote: "REGO / GoO certificates",
      series: renewableSeries,
    },
    {
      title: "Energy consumption",
      protocol: "SECR",
      value: energySeries[toIndex].toFixed(1),
      unit: "GWh",
      delta: delta(energySeries[fromIndex], energySeries[toIndex]),
      direction: energySeries[toIndex] >= energySeries[fromIndex] ? "up" : "down",
      favourable: energySeries[toIndex] < energySeries[fromIndex],
      footnote: "Metered",
      series: energySeries,
    },
    {
      title: "Fleet electrification",
      protocol: "Internal",
      value: fleetSeries[toIndex].toFixed(0),
      unit: "% BEV",
      delta: delta(fleetSeries[fromIndex], fleetSeries[toIndex], false),
      direction: fleetSeries[toIndex] >= fleetSeries[fromIndex] ? "up" : "down",
      favourable: fleetSeries[toIndex] > fleetSeries[fromIndex],
      footnote: "Fleet register",
      series: fleetSeries,
    },
  ];

  if (scopes.length <= 2) {
    indicatorSet.push({
      title: "Water withdrawal",
      protocol: "ESRS E3",
      value: waterSeries[toIndex].toFixed(0),
      unit: "000 m³",
      delta: delta(waterSeries[fromIndex], waterSeries[toIndex]),
      direction: waterSeries[toIndex] >= waterSeries[fromIndex] ? "up" : "down",
      favourable: waterSeries[toIndex] < waterSeries[fromIndex],
      footnote: "Invoiced",
      series: waterSeries,
    });
  }

  if (scopes.length === 1) {
    indicatorSet.push({
      title: "Waste diverted from landfill",
      protocol: "ESRS E5",
      value: wasteSeries[toIndex].toFixed(0),
      unit: "%",
      delta: delta(wasteSeries[fromIndex], wasteSeries[toIndex], false),
      direction: wasteSeries[toIndex] >= wasteSeries[fromIndex] ? "up" : "down",
      favourable: wasteSeries[toIndex] > wasteSeries[fromIndex],
      footnote: "Contractor returns",
      series: wasteSeries,
    });
  }

  return indicatorSet;
}

function getPctChange(from: number, to: number) {
  return from === 0 ? 0 : ((to - from) / from) * 100;
}

function getReductionPct(from: number, to: number) {
  return from === 0 ? 0 : ((from - to) / from) * 100;
}

function formatPct(value: number, digits = 1) {
  return `${value >= 0 ? "+" : ""}${value.toFixed(digits)}%`;
}

function getScopeNarrativeLabel(scopes: EmissionsScope[]) {
  return scopes.length === emissionsScopes.length
    ? "Scope 1, 2, 3"
    : `Scope ${scopes.map((scope) => scope.replace("Scope ", "")).join(", ")}`;
}

function getExecutiveNarrative(regions: CountryFilter[], scopes: EmissionsScope[], fromYear: number, toYear: number) {
  const fromFiscalYear = `FY${fromYear}`;
  const toFiscalYear = `FY${toYear}`;
  const fromTotal = getRegionalScopesValue(fromFiscalYear, regions, scopes);
  const toTotal = getRegionalScopesValue(toFiscalYear, regions, scopes);
  const reductionPct = getReductionPct(fromTotal, toTotal);
  const yearSpan = Math.max(1, toYear - fromYear);
  const annualReductionPct = reductionPct / yearSpan;
  const annualTargetPct = 4.2;
  const isAhead = annualReductionPct >= annualTargetPct;
  const scopeMovements = emissionsScopes.map((scope) => {
    const from = getRegionalScopeValue(fromFiscalYear, regions, scope);
    const to = getRegionalScopeValue(toFiscalYear, regions, scope);
    return {
      scope,
      reductionPct: getReductionPct(from, to),
      from,
      to,
    };
  });
  const selectedMetrics = getCurrentMetrics(regions);
  const intensityFrom = sustainabilityTrend[getIndicatorYearIndex(fromYear)].intensity;
  const intensityTo = sustainabilityTrend[getIndicatorYearIndex(toYear)].intensity * (regions.length === countries.length ? 1 : 0.96);
  const countryMovements = getSelectedRegionRows(regions).map((row) => ({
    country: row.region,
    reductionPct: getReductionPct(
      getRegionalScopesValue(fromFiscalYear, [row.region], scopes),
      getRegionalScopesValue(toFiscalYear, [row.region], scopes),
    ),
  }));
  const sortedCountries = [...countryMovements].sort((a, b) => b.reductionPct - a.reductionPct);
  const furtherReduction = Math.max(0, Math.round(toTotal * 0.18));

  return {
    annualReductionPct,
    annualTargetPct,
    countryLabel: formatSelectedRegions(regions),
    fromYear,
    toYear,
    fromTotal,
    toTotal,
    furtherReduction,
    intensityFrom: Number(intensityFrom.toFixed(1)),
    intensityTo: Number(intensityTo.toFixed(1)),
    isAhead,
    reductionPct,
    renewableEnergy: selectedMetrics.renewableEnergy,
    scopeLabel: getScopeNarrativeLabel(scopes),
    scopeMovements,
    strongestCountry: sortedCountries[0],
    weakestCountry: sortedCountries[sortedCountries.length - 1],
  };
}

function getExecutiveNarrativeDraft(narrative: ReturnType<typeof getExecutiveNarrative>): NarrativeDraft {
  const movementText = narrative.scopeMovements
    .map((movement) => `${movement.scope} moved ${movement.reductionPct.toFixed(1)}%`)
    .join(", ");
  const countryText = narrative.strongestCountry
    ? `${narrative.strongestCountry.country} leads with ${narrative.strongestCountry.reductionPct.toFixed(1)}%${
        narrative.weakestCountry && narrative.weakestCountry.country !== narrative.strongestCountry.country
          ? `, while ${narrative.weakestCountry.country} is the slowest mover at ${narrative.weakestCountry.reductionPct.toFixed(1)}%`
          : ""
      }.`
    : "";

  return {
    lead: `Between ${narrative.fromYear} and ${narrative.toYear}, ${narrative.countryLabel} reduced ${narrative.scopeLabel} emissions by ${narrative.reductionPct.toFixed(1)}% to ${formatNumber(narrative.toTotal)} tCO2e — an average of ${narrative.annualReductionPct.toFixed(1)}% a year, ${narrative.isAhead ? "ahead of" : "behind"} the ${narrative.annualTargetPct.toFixed(1)}% annual glide-path required for a 1.5 °C-aligned target.`,
    drivers: `${movementText}, with renewable electricity now at ${narrative.renewableEnergy}%.`,
    countryView: `${countryText} Carbon intensity improved from ${narrative.intensityFrom} to ${narrative.intensityTo} tCO2e per £m revenue, so growth is decoupling from emissions.`,
    outlook: `Hitting -42% by 2030 requires ${formatNumber(narrative.furtherReduction)} tCO2e of further annual reduction; the Scope 3 supplier programme is the critical path.`,
    disclosure: "Scope 1 & 2 are assurance-ready under ESRS E1 and SECR; Scope 3 supplier-specific coverage is 58% and needs to reach 75% for reasonable assurance.",
    decisions: [
      "Approve the Germany PPA extension — closes the largest Scope 2 gap; approximately 2,400 tCO2e p.a. at current grid factors.",
      "Fund supplier data programme (Cat 1) — move top-50 suppliers to product-level factors; lifts assured Scope 3 coverage to 75%.",
      "Accelerate fleet BEV transition to 60% by 2027 — brings Scope 1 onto the -50% trajectory two years early.",
      "Adopt market-based Scope 2 as headline — dual reporting remains; aligns headline with CSRD peers.",
    ],
  };
}

function formatMovementValue(value: number, unit: string) {
  if (unit === "%" || unit === "% BEV") return value.toFixed(0);
  if (unit === "tCO2e / £m revenue" || unit === "GWh") return value.toFixed(1);
  return formatNumber(Math.round(value));
}

function createKpiMovementItem(
  config: Omit<KpiMovementItem, "latest" | "changePct" | "favourable" | "series"> & {
    lowerIsBetter: boolean;
    values: Array<{ year: string; value: number }>;
  },
  fromYear: number,
  toYear: number,
): KpiMovementItem {
  const series = config.values.filter((point) => {
    const year = Number(point.year.replace("FY", ""));
    return year >= fromYear && year <= toYear;
  });
  const first = series[0]?.value ?? 0;
  const latest = series[series.length - 1]?.value ?? 0;
  const changePct = getPctChange(first, latest);
  const favourable = config.lowerIsBetter ? latest < first : latest > first;

  return {
    ...config,
    latest: formatMovementValue(latest, config.unit),
    changePct,
    favourable,
    series,
  };
}

function getKpiMovementItems(regions: CountryFilter[], scopes: EmissionsScope[], fromYear: number, toYear: number): KpiMovementItem[] {
  const selectedRows = getSelectedRegionRows(regions);
  const totalFactor = selectedRows.reduce((sum, row) => sum + row.fy2024, 0) / metrics.priorYearEmissions;
  const trend = getRegionalSustainabilityTrend(regions, 2021, 2025);
  const emissionsSeries = sustainabilityTrend.map((point) => ({
    year: point.year,
    value: getRegionalScopesValue(point.year, regions, scopes),
  }));
  const allItems = [
    createKpiMovementItem({
      id: "total-emissions",
      title: "Total emissions",
      protocol: "GHG Protocol · ESRS E1-6",
      unit: "tCO2e",
      lowerIsBetter: true,
      targetStatus: "Off track",
      targetTone: "bad",
      target: "-42% vs 2021 by 2030",
      quality: "Assured (S1/2) · Estimated (S3)",
      commentary: "Reductions are concentrated in Scope 1 and 2; Scope 3 momentum depends on supplier engagement and product use-phase efficiency.",
      values: emissionsSeries,
    }, fromYear, toYear),
    ...emissionsScopes
      .filter((scope) => scopes.includes(scope))
      .map((scope) => {
        const status = scope === "Scope 1" ? "Watch" : scope === "Scope 2" ? "Off track" : "On track";
        return createKpiMovementItem({
          id: scope.toLowerCase().replace(" ", "-"),
          title: scope === "Scope 1" ? "Scope 1 — direct" : scope === "Scope 2" ? "Scope 2 — electricity" : "Scope 3 — value chain",
          protocol: scope === "Scope 3" ? "GHG Protocol · ESRS E1-6" : "GHG Protocol · SECR",
          unit: "tCO2e",
          lowerIsBetter: true,
          targetStatus: status,
          targetTone: status === "On track" ? "good" : status === "Watch" ? "watch" : "bad",
          target: scope === "Scope 1" ? "-50% by 2030" : scope === "Scope 2" ? "100% renewable by 2028" : "-25% by 2030",
          quality: scope === "Scope 1" ? "Metered · 99% coverage" : scope === "Scope 2" ? "Invoiced · dual reporting" : "58% supplier-specific",
          commentary: scope === "Scope 1"
            ? "Fleet BEV adoption and boiler replacement at consolidated sites are the main drivers."
            : scope === "Scope 2"
              ? "Location-based figures track national grid factors; the market-based view reflects PPA and REGO/GoO procurement."
              : "Cat 1 purchased goods and Cat 11 use of sold products account for approximately two-thirds of Scope 3.",
          values: sustainabilityTrend.map((point) => ({
            year: point.year,
            value: getRegionalScopeValue(point.year, regions, scope),
          })),
        }, fromYear, toYear);
      }),
    createKpiMovementItem({
      id: "carbon-intensity",
      title: "Carbon intensity",
      protocol: "SECR · ESRS E1-6",
      unit: "tCO2e / £m revenue",
      lowerIsBetter: true,
      targetStatus: "On track",
      targetTone: "good",
      target: "≤50 tCO2e / £m by 2025",
      quality: "Derived measure",
      commentary: "Carbon intensity is improving as revenue growth decouples from emissions.",
      values: sustainabilityTrend.map((point) => ({ year: point.year, value: point.intensity * (regions.length === countries.length ? 1 : 0.96) })),
    }, fromYear, toYear),
    createKpiMovementItem({
      id: "renewable-electricity",
      title: "Renewable electricity",
      protocol: "RE100 · ESRS E1-5",
      unit: "%",
      lowerIsBetter: false,
      targetStatus: "Off track",
      targetTone: "bad",
      target: "90% renewable by 2028",
      quality: "REGO / GoO certificates",
      commentary: "Renewable electricity is rising, but remaining German and French coverage gaps require procurement decisions.",
      values: trend.map((point) => ({ year: point.year, value: point.renewableEnergy })),
    }, fromYear, toYear),
    createKpiMovementItem({
      id: "energy-consumption",
      title: "Energy consumption",
      protocol: "SECR · ESRS E1-5",
      unit: "GWh",
      lowerIsBetter: true,
      targetStatus: "On track",
      targetTone: "good",
      target: "-10% vs 2021 by 2025",
      quality: "Metered",
      commentary: "Efficiency actions are reducing consumption while renewable procurement improves Scope 2 outcomes.",
      values: sustainabilityTrend.map((point) => ({ year: point.year, value: point.energyGWh * totalFactor })),
    }, fromYear, toYear),
    createKpiMovementItem({
      id: "fleet-electrification",
      title: "Fleet electrification",
      protocol: "Internal · EV100",
      unit: "% BEV",
      lowerIsBetter: false,
      targetStatus: "Off track",
      targetTone: "bad",
      target: "60% BEV by 2027",
      quality: "Fleet register",
      commentary: "Fleet transition is accelerating, but reaching the 2027 milestone needs further vehicle replacement decisions.",
      values: sustainabilityTrend.map((point) => ({ year: point.year, value: Math.min(100, point.fleetEv + (regions.length === countries.length ? 0 : 2)) })),
    }, fromYear, toYear),
    createKpiMovementItem({
      id: "water-withdrawal",
      title: "Water withdrawal",
      protocol: "ESRS E3",
      unit: "000 m³",
      lowerIsBetter: true,
      targetStatus: "On track",
      targetTone: "good",
      target: "-12% vs 2021 by 2025",
      quality: "Invoiced",
      commentary: "Facilities optimisation and consolidated site rationalisation are reducing water withdrawal.",
      values: sustainabilityTrend.map((point) => ({ year: point.year, value: point.waterWithdrawal000m3 * (regions.length === countries.length ? 1 : 0.94) })),
    }, fromYear, toYear),
    createKpiMovementItem({
      id: "waste-diverted",
      title: "Waste diverted from landfill",
      protocol: "ESRS E5",
      unit: "%",
      lowerIsBetter: false,
      targetStatus: "On track",
      targetTone: "good",
      target: "80% diverted by 2025",
      quality: "Contractor returns",
      commentary: "Waste diversion has crossed the target threshold and remains suitable for customer-facing reporting.",
      values: sustainabilityTrend.map((point) => ({ year: point.year, value: Math.min(100, point.wasteDivertedPct + (regions.length === countries.length ? 0 : 1.5)) })),
    }, fromYear, toYear),
    createKpiMovementItem({
      id: "it-assets-reused",
      title: "IT assets reused / recycled",
      protocol: "ESRS E5 · WEEE",
      unit: "%",
      lowerIsBetter: false,
      targetStatus: "On track",
      targetTone: "good",
      target: "95% reused or recycled by 2025",
      quality: "Asset lifecycle records",
      commentary: "Circularity performance is strong and provides a credible customer-facing proof point for IT lifecycle services.",
      values: sustainabilityTrend.map((point) => ({ year: point.year, value: point.itAssetsReusedPct })),
    }, fromYear, toYear),
  ];

  return allItems;
}

function answerReportQuestion(question: string, selectedRegions: CountryFilter[]) {
  const normalized = question.toLowerCase();
  const selectedMetrics = getCurrentMetrics(selectedRegions);
  const bestRegion = emissionsByRegion.reduce((best, current) =>
    current.reduction > best.reduction ? current : best,
  );
  const scope3 = emissionsByScope.find((scope) => scope.scope === "Scope 3");

  if (normalized.includes("germany") && normalized.includes("scope 2") && normalized.includes("2024")) {
    return "Germany's Scope 2 position in 2024 reflects a temporary increase in location-based electricity intensity and incomplete renewable certificate coverage before the 2025 recovery. The recommendation is to extend market-based procurement coverage and lock in renewable supply for remaining German facilities.";
  }

  if (normalized.includes("2030") || normalized.includes("track")) {
    return `${metrics.customer} is ahead of the 2025 annual reduction target, with ${selectedMetrics.reductionPct}% emissions reduction against a ${metrics.targetReductionPct}% target. For the 2030 glide path, Scope 3 remains the dependency to watch because it represents the majority of residual emissions.`;
  }

  if (normalized.includes("biggest") && normalized.includes("scope 3")) {
    return `The biggest Scope 3 pressure area is purchased goods and services, followed by use-phase emissions from sold hardware. Together, these categories drive the supplier engagement and sustainable procurement recommendations in the report.`;
  }

  if (normalized.includes("compare") && normalized.includes("uk") && normalized.includes("france")) {
    const uk = emissionsByRegion.find((item) => item.region === "UK")!;
    const france = emissionsByRegion.find((item) => item.region === "France")!;
    return `The UK has the larger 2025 footprint at ${formatNumber(uk.fy2025)} tCO2e, but France shows the stronger reduction rate at ${france.reduction}% versus the UK's ${uk.reduction}%. UK performance is volume-led, while France is the sharper improvement story.`;
  }

  if (normalized.includes("region") || normalized.includes("improved")) {
    return `${bestRegion.region} shows the strongest regional improvement, reducing emissions by ${bestRegion.reduction}% year-over-year to ${formatNumber(bestRegion.fy2025)} tCO2e in 2025.`;
  }

  if (normalized.includes("scope 3") || normalized.includes("risk") || normalized.includes("supplier")) {
    return `Scope 3 remains the largest emissions category at ${formatNumber(scope3?.tonnes ?? 0)} tCO2e. The main recommendation is to prioritise supplier engagement and procurement-led reduction plans.`;
  }

  if (normalized.includes("board") || normalized.includes("executive")) {
    return `${metrics.customer} reduced ${selectedMetrics.label} emissions by ${selectedMetrics.reductionPct}% and exceeded the ${metrics.targetReductionPct}% annual target. Renewable energy and sustainability score both improved, making this a positive board-level story with Scope 3 still the main focus area.`;
  }

  if (normalized.includes("renewable") || normalized.includes("energy")) {
    return `${selectedMetrics.label} renewable energy is ${selectedMetrics.renewableEnergy}% in 2025, supporting the 2040 net-zero pathway.`;
  }

  return `${metrics.customer} reduced ${selectedMetrics.label} emissions from ${formatNumber(selectedMetrics.priorEmissions)} tCO2e in 2024 to ${formatNumber(selectedMetrics.totalEmissions)} tCO2e in 2025, a ${selectedMetrics.reductionPct}% reduction. Sustainability score is ${selectedMetrics.sustainabilityScore}.`;
}

function getAgentSources() {
  return ["ESG semantic model · certified", "Row-level security: UK / DE / FR"];
}

function buildScopedAgentQuestion(question: string, selectedRegionLabel: string) {
  return [
    "You are answering from the Computacenter sustainability report demo.",
    "Customer: Northwind Manufacturing Group.",
    "Reporting scope: 2024-2025, Scope 1, Scope 2, Scope 3, UK, Germany and France.",
    `Current page country filter: ${selectedRegionLabel}.`,
    `User question: ${question}`,
  ].join("\n");
}

function formatWidgetTimestamp() {
  return new Date().toLocaleTimeString("en-GB", { hour: "2-digit", minute: "2-digit" });
}

function isChartRequest(question: string) {
  const normalized = question.toLowerCase();
  return ["chart", "graph", "visual", "visualise", "visualize", "breakdown", "plot"].some((term) =>
    normalized.includes(term),
  );
}

function shouldCreateAiModuleArtifact(question: string, answer: string | null) {
  const normalized = question.toLowerCase();
  const answerText = answer?.toLowerCase() ?? "";
  return (
    isChartRequest(question) ||
    ["what changed", "compare", "fy2024", "fy2025", "scope", "table"].some((term) => normalized.includes(term)) ||
    answerText.includes("|") ||
    answerText.includes("###") ||
    answerText.includes("suggested visual")
  );
}

function buildAiWidget(question: string, selectedRegions: CountryFilter[], agentAnswer?: string | null): AiWidget {
  const normalized = question.toLowerCase();
  const timestamp = formatWidgetTimestamp();
  const selectedRegionLabel = formatSelectedRegions(selectedRegions);

  if (normalized.includes("what changed") || (normalized.includes("fy2024") && normalized.includes("fy2025"))) {
    const total2024 = emissionsByScopeComparison.reduce((sum, row) => sum + row.fy2024, 0);
    const total2025 = emissionsByScopeComparison.reduce((sum, row) => sum + row.fy2025, 0);
    const totalChange = total2025 - total2024;
    const maxReduction = Math.max(...emissionsByScopeComparison.map((row) => Math.abs(row.change)));
    return {
      id: `widget-${Date.now()}`,
      title: "2024 vs 2025 emissions change",
      description: "Dynamic table and chart generated from the certified ESG semantic model response.",
      chartType: "bar",
      mode: "dynamic",
      updatedAt: timestamp,
      items: emissionsByScopeComparison.map((row) => ({
        label: row.scope,
        value: Math.abs(row.change),
        max: maxReduction,
        suffix: " tCO2e reduction",
      })),
      table: {
        columns: ["Scope", "2024", "2025", "Change"],
        rows: [
          ...emissionsByScopeComparison.map((row) => [
            row.scope,
            `${formatNumber(row.fy2024)} tCO2e`,
            `${formatNumber(row.fy2025)} tCO2e`,
            `${formatNumber(row.change)} (${row.changePct}%)`,
          ]),
          [
            "Total",
            `${formatNumber(total2024)} tCO2e`,
            `${formatNumber(total2025)} tCO2e`,
            `${formatNumber(totalChange)} (${metrics.reductionPct.toFixed(1)}%)`,
          ],
        ],
      },
      insights: [
        "Emissions reduced across Scope 1, Scope 2 and Scope 3.",
        "Scope 3 delivered the largest absolute reduction but remains the largest footprint component.",
        "Renewable energy share increased from 46.3% to 69.3%.",
      ],
    };
  }

  if (normalized.includes("scope")) {
    return {
      id: `widget-${Date.now()}`,
      title: "Scope emissions breakdown",
      description: "Dynamic Scope 1, 2 and 3 emissions chart generated from the report semantic model.",
      chartType: "bar",
      mode: "dynamic",
      updatedAt: timestamp,
      items: emissionsByScope.map((row) => ({
        label: row.scope,
        value: row.tonnes,
        max: Math.max(...emissionsByScope.map((scope) => scope.tonnes)),
        suffix: " tCO2e",
      })),
      table: {
        columns: ["Scope", "2025 emissions"],
        rows: emissionsByScope.map((row) => [row.scope, `${formatNumber(row.tonnes)} tCO2e`]),
      },
      insights: agentAnswer ? ["Grounded by SustainabilityReportDataAgent."] : undefined,
    };
  }

  if (normalized.includes("renewable") || normalized.includes("energy")) {
    return {
      id: `widget-${Date.now()}`,
      title: "Renewable energy by country",
      description: "Dynamic renewable electricity adoption view for UK, Germany and France.",
      chartType: "bar",
      mode: "dynamic",
      updatedAt: timestamp,
      items: emissionsByRegion.map((row) => ({
        label: row.region,
        value: row.renewableEnergy,
        max: 100,
        suffix: "%",
      })),
      table: {
        columns: ["Country", "Renewable energy", "Sustainability score"],
        rows: emissionsByRegion.map((row) => [row.region, `${row.renewableEnergy}%`, `${row.sustainabilityScore}`]),
      },
    };
  }

  if (normalized.includes("compare") && normalized.includes("uk") && normalized.includes("france")) {
    const rows = emissionsByRegion.filter((row) => row.region === "UK" || row.region === "France");
    return {
      id: `widget-${Date.now()}`,
      title: "UK vs France emissions comparison",
      description: "Dynamic comparison chart generated from the Rayfin Agent conversation.",
      chartType: "bar",
      mode: "dynamic",
      updatedAt: timestamp,
      items: rows.map((row) => ({
        label: row.region,
        value: row.fy2025,
        max: Math.max(...rows.map((item) => item.fy2025)),
        suffix: " tCO2e",
      })),
      table: {
        columns: ["Country", "2024", "2025", "Reduction", "Renewable energy"],
        rows: rows.map((row) => [
          row.region,
          `${formatNumber(row.fy2024)} tCO2e`,
          `${formatNumber(row.fy2025)} tCO2e`,
          `${row.reduction}%`,
          `${row.renewableEnergy}%`,
        ]),
      },
      insights: [
        "The UK remains the larger absolute footprint.",
        "France has the stronger relative reduction rate.",
      ],
    };
  }

  const rows = getSelectedRegionRows(selectedRegions);
  const isSingleRegion = rows.length === 1;

  return {
    id: `widget-${Date.now()}`,
    title: isSingleRegion ? `${rows[0].region} emissions trend` : "Emissions by country",
    description: isSingleRegion
      ? `Dynamic 2024 to 2025 emissions view for ${rows[0].region}.`
      : `Dynamic regional 2025 emissions breakdown for ${selectedRegionLabel}.`,
    chartType: "bar",
    mode: "dynamic",
    updatedAt: timestamp,
    items: !isSingleRegion
      ? rows.map((row) => ({
          label: row.region,
          value: row.fy2025,
          max: Math.max(...emissionsByRegion.map((item) => item.fy2024)),
          suffix: " tCO2e",
        }))
      : [
          { label: "2024", value: rows[0].fy2024, max: rows[0].fy2024, suffix: " tCO2e" },
          { label: "2025", value: rows[0].fy2025, max: rows[0].fy2024, suffix: " tCO2e" },
        ],
    table: {
      columns: !isSingleRegion ? ["Country", "2024", "2025", "Reduction"] : ["Period", "Emissions"],
      rows: !isSingleRegion
        ? rows.map((row) => [
            row.region,
            `${formatNumber(row.fy2024)} tCO2e`,
            `${formatNumber(row.fy2025)} tCO2e`,
            `${row.reduction}%`,
          ])
        : [
            ["2024", `${formatNumber(rows[0].fy2024)} tCO2e`],
            ["2025", `${formatNumber(rows[0].fy2025)} tCO2e`],
          ],
    },
  };
}

function getWidgetConfirmation(widget: AiWidget) {
  return `I created a dynamic chart and table that you can refresh anytime: "${widget.title}". You can find it in your AI Module. Would you like a different chart type, or to compare another country or scope?`;
}

async function askFabricDataAgent(question: string, selectedRegionLabel: string) {
  try {
    return await askFabricDataAgentDirect(question, selectedRegionLabel);
  } catch (error) {
    console.warn("Direct Fabric Data Agent MCP call failed; falling back to proxy.", error);
  }

  return askFabricDataAgentViaProxy(question, selectedRegionLabel);
}

async function askFabricDataAgentDirect(question: string, selectedRegionLabel: string) {
  const token = await acquireFabricToken();
  await postMcpRequest(token, 1, "initialize", {
    protocolVersion: "2025-03-26",
    capabilities: {},
    clientInfo: { name: "cc-rayfin-sustainability-fabric-app", version: "1.0.0" },
  });

  const toolsResult = await postMcpRequest(token, 2, "tools/list", {});
  const tool = toolsResult.result?.tools?.[0];
  if (!tool) {
    throw new Error(`${fabricDataAgent.name} did not expose an MCP tool.`);
  }

  const questionArg = Object.keys(tool.inputSchema?.properties ?? {})[0] ?? "userQuestion";
  const callResult = await postMcpRequest(token, 3, "tools/call", {
    name: tool.name,
    arguments: {
      [questionArg]: buildScopedAgentQuestion(question, selectedRegionLabel),
    },
  });

  if (callResult.result?.isError) {
    throw new Error(`${fabricDataAgent.name} returned an MCP tool error.`);
  }

  const answer = (callResult.result?.content ?? [])
    .filter((block: { type?: string; text?: string }) => block.type === "text" && typeof block.text === "string")
    .map((block: { text: string }) => block.text)
    .join("\n")
    .trim();

  if (!answer) {
    throw new Error(`${fabricDataAgent.name} returned an empty answer.`);
  }

  return answer;
}

async function postMcpRequest(
  accessToken: string,
  id: number,
  method: "initialize" | "tools/list" | "tools/call",
  params: Record<string, unknown>,
) {
  const response = await fetch(fabricDataAgent.mcpUrl, {
    method: "POST",
    headers: {
      "Accept": "application/json, text/event-stream",
      "Authorization": `Bearer ${accessToken}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify({
      jsonrpc: "2.0",
      id,
      method,
      params,
    }),
  });

  if (!response.ok) {
    throw new Error(`MCP ${method} failed with status ${response.status}: ${await response.text()}`);
  }

  return response.json();
}

async function acquireFabricToken() {
  await msalReady;
  await msalClient.handleRedirectPromise();

  const scopes = ["https://api.fabric.microsoft.com/.default"];
  const account = msalClient.getActiveAccount() ?? msalClient.getAllAccounts()[0];
  if (account) {
    msalClient.setActiveAccount(account);
    try {
      const silentResult = await msalClient.acquireTokenSilent({ scopes, account });
      return silentResult.accessToken;
    } catch (error) {
      if (!(error instanceof InteractionRequiredAuthError)) {
        console.warn("Silent Fabric token acquisition failed; opening popup.", error);
      }
    }
  }

  const popupResult = await msalClient.acquireTokenPopup({ scopes, account: account ?? undefined });
  msalClient.setActiveAccount(popupResult.account);
  return popupResult.accessToken;
}

async function askFabricDataAgentViaProxy(question: string, selectedRegionLabel: string) {
  const response = await fetch(dataAgentProxyUrl, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      question,
      selectedRegion: selectedRegionLabel,
      dataAgent: fabricDataAgent.name,
    }),
  });

  if (!response.ok) {
    const message = await response.text();
    throw new Error(message || `Data Agent request failed with status ${response.status}.`);
  }

  const result = await response.json();

  if (!result.answer || result.answer.trim().length === 0) {
    throw new Error(`${fabricDataAgent.name} returned an empty answer.`);
  }

  return result.answer;
}

const exportFormats: Array<{
  id: ExportFormat;
  title: string;
  description: string;
}> = [
  {
    id: "board-pack",
    title: "Board pack",
    description: "Executive narrative, KPI scorecards, KPI movement and scenario views · A4 landscape concept",
  },
  {
    id: "regulatory-annex",
    title: "Regulatory annex",
    description: "Full KPI tables, methodology, data-lineage and assurance notes · SECR / ESRS E1 layout",
  },
  {
    id: "country-report",
    title: "Country report",
    description: "One customer-ready section for each selected country, with applied filters",
  },
  {
    id: "current-view",
    title: "Current view",
    description: "Exactly what is on screen now, with current country, scope and period filters applied",
  },
];

function getExportFilename(format: ExportFormat) {
  const suffix = format.replaceAll("-", "_");
  return `Sustainability_Green_Energy_Emissions_Report_NWMG_${suffix}_FY2025.pdf`;
}

function getExportPackage(format: ExportFormat) {
  const packages: Record<ExportFormat, { orientation: "portrait" | "landscape"; pages: string[][]; title: string }> = {
    "board-pack": {
      orientation: "landscape",
      title: "Board pack",
      pages: [[".hero"], ["#executive-narrative"], ["#scorecard"], ["#insights"], ["#kpi-movement"]],
    },
    "regulatory-annex": {
      orientation: "portrait",
      title: "Regulatory annex",
      pages: [["#scorecard"], ["#kpi-movement"], ["#lineage"]],
    },
    "country-report": {
      orientation: "portrait",
      title: "Country report",
      pages: [["#executive-narrative", "#scorecard"], ["#emissions-map", "#insights"]],
    },
    "current-view": {
      orientation: "portrait",
      title: "Current view",
      pages: [[".hero"], ["#scorecard"], ["#executive-narrative"], ["#emissions-map"], ["#insights"], ["#kpi-movement"], ["#ai-module"], ["#lineage"]],
    },
  };

  return packages[format];
}

function createExportCompositePage(sections: HTMLElement[], width: number) {
  const page = document.createElement("div");
  page.className = "export-composite-page";
  page.style.position = "fixed";
  page.style.left = "-10000px";
  page.style.top = "0";
  page.style.width = `${width}px`;
  page.style.padding = "16px";
  page.style.background = getComputedStyle(document.body).backgroundColor;
  page.style.display = "grid";
  page.style.gap = "18px";

  sections.forEach((section) => {
    const clone = section.cloneNode(true) as HTMLElement;
    clone.classList.remove("export-hidden");
    page.appendChild(clone);
  });

  document.body.appendChild(page);
  return page;
}

async function downloadPdfFromRenderedApp(format: ExportFormat) {
  const app = document.querySelector(".app-shell") as HTMLElement | null;
  if (!app) {
    throw new Error("Unable to find the report app content to export.");
  }

  const exportPackage = getExportPackage(format);
  const pages = exportPackage.pages
    .map((pageSelectors) =>
      pageSelectors
        .map((selector) => document.querySelector(selector) as HTMLElement | null)
        .filter((section): section is HTMLElement => Boolean(section)),
    )
    .filter((pageSections) => pageSections.length > 0);

  if (pages.length === 0) {
    throw new Error(`No sections are available for ${exportPackage.title}.`);
  }

  app.classList.add("pdf-exporting");
  await new Promise((resolve) => window.requestAnimationFrame(resolve));

  const pdf = new jsPDF({ unit: "mm", format: "a4", orientation: exportPackage.orientation });
  const pageWidth = pdf.internal.pageSize.getWidth();
  const pageHeight = pdf.internal.pageSize.getHeight();
  const margin = 8;
  const maxWidth = pageWidth - margin * 2;
  const maxHeight = pageHeight - margin * 2;
  const bodyBackground = getComputedStyle(document.body).backgroundColor;
  let isFirstPage = true;

  try {
    for (const pageSections of pages) {
      const hiddenSections = pageSections.filter((section) => section.classList.contains("export-hidden"));
      hiddenSections.forEach((section) => section.classList.remove("export-hidden"));
      const exportElement = pageSections.length === 1
        ? pageSections[0]
        : createExportCompositePage(pageSections, app.clientWidth);

      const canvas = await html2canvas(exportElement, {
        backgroundColor: bodyBackground,
        scale: 2,
        useCORS: true,
        windowWidth: document.documentElement.scrollWidth,
        windowHeight: exportElement.scrollHeight,
      });

      if (pageSections.length > 1) {
        exportElement.remove();
      }
      hiddenSections.forEach((section) => section.classList.add("export-hidden"));

      if (!isFirstPage) {
        pdf.addPage();
      }

      const widthRatio = maxWidth / canvas.width;
      const heightRatio = maxHeight / canvas.height;
      const ratio = Math.min(widthRatio, heightRatio);
      const imageWidth = canvas.width * ratio;
      const imageHeight = canvas.height * ratio;
      const x = margin + (maxWidth - imageWidth) / 2;
      const y = margin + (maxHeight - imageHeight) / 2;

      pdf.addImage(canvas.toDataURL("image/png"), "PNG", x, y, imageWidth, imageHeight);
      isFirstPage = false;
    }
  } finally {
    app.classList.remove("pdf-exporting");
  }

  pdf.save(getExportFilename(format));
}

function App() {
  const [selectedRegions, setSelectedRegions] = useState<CountryFilter[]>(countries);
  const [selectedScopes, setSelectedScopes] = useState<EmissionsScope[]>(emissionsScopes);
  const [expandedKpis, setExpandedKpis] = useState<string[]>([]);
  const [scenarioLevers, setScenarioLevers] = useState({
    renewableElectricity: 60,
    fleetElectrification: 29,
    supplierEngagement: 50,
    deviceLifecycle: 4.0,
  });
  const [yearFrom, setYearFrom] = useState(2021);
  const [yearTo, setYearTo] = useState(2025);
  const [theme, setTheme] = useState<ThemeMode>(() => {
    const stored = window.localStorage.getItem("rayfin-sustainability-theme");
    return stored === "dark" || stored === "light" ? stored : "light";
  });
  const [isAgentOpen, setIsAgentOpen] = useState(false);
  const [publicationState, setPublicationState] = useState("Draft generated from Fabric data");
  const [question, setQuestion] = useState("");
  const [isAgentThinking, setIsAgentThinking] = useState(false);
  const [isNarrativeEditing, setIsNarrativeEditing] = useState(false);
  const [isExportModalOpen, setIsExportModalOpen] = useState(false);
  const [selectedExportFormat, setSelectedExportFormat] = useState<ExportFormat>("board-pack");
  const [savedNarrative, setSavedNarrative] = useState<NarrativeDraft | null>(null);
  const [narrativeDraft, setNarrativeDraft] = useState<NarrativeDraft | null>(null);
  const [aiWidgets, setAiWidgets] = useState<AiWidget[]>(() => {
    const stored = window.localStorage.getItem("rayfin-sustainability-ai-widgets");
    return stored ? JSON.parse(stored) : [];
  });
  const [conversation, setConversation] = useState<AgentMessage[]>([
    {
      id: "welcome",
      role: "agent",
      content:
        "Hi 👋 I'm grounded on the same certified Fabric semantic model as this page, so my answers follow your filters. Ask me why a number moved, whether you're on track, or to draft a summary.",
      sources: getAgentSources(),
    },
  ]);

  const selectedRegionLabel = formatSelectedRegions(selectedRegions);
  const selectedMetrics = getCurrentMetrics(selectedRegions);
  const filteredScopeTrend = getTrendPoints(selectedRegions, selectedScopes, yearFrom, yearTo);
  const filteredSustainabilityTrend = getRegionalSustainabilityTrend(selectedRegions, yearFrom, yearTo);
  const scopeMix = getScopeMix(selectedRegions, yearTo);
  const indicators = getIndicators(selectedRegions, selectedScopes, yearFrom, yearTo);
  const kpiMovementItems = getKpiMovementItems(selectedRegions, selectedScopes, yearFrom, yearTo);
  const executiveNarrative = getExecutiveNarrative(selectedRegions, selectedScopes, yearFrom, yearTo);
  const generatedNarrativeDraft = getExecutiveNarrativeDraft(executiveNarrative);
  const displayedNarrative = isNarrativeEditing
    ? narrativeDraft ?? generatedNarrativeDraft
    : savedNarrative ?? generatedNarrativeDraft;
  const scenarioBase = getRegionalScopesValue(`FY${yearTo}`, selectedRegions, selectedScopes);
  const scenarioBaseline = getRegionalScopesValue(`FY${yearFrom}`, selectedRegions, selectedScopes);
  const scenarioTarget = scenarioBaseline * 0.58;
  const scenarioReductionFactor =
    (scenarioLevers.renewableElectricity - 60) * 0.0012 +
    (scenarioLevers.fleetElectrification - 29) * 0.001 +
    (scenarioLevers.supplierEngagement - 50) * 0.0016 +
    (scenarioLevers.deviceLifecycle - 4) * 0.018;
  const scenarioProjected = Math.max(0, Math.round(scenarioBase * (1 - scenarioReductionFactor)));
  const scenarioVsCurrent = getPctChange(scenarioBase, scenarioProjected);
  const scenarioVsTarget = getPctChange(scenarioTarget, scenarioProjected);

  useEffect(() => {
    document.documentElement.setAttribute("data-theme", theme);
    window.localStorage.setItem("rayfin-sustainability-theme", theme);
  }, [theme]);

  function saveWidgets(nextWidgets: AiWidget[]) {
    setAiWidgets(nextWidgets);
    window.localStorage.setItem("rayfin-sustainability-ai-widgets", JSON.stringify(nextWidgets));
  }

  function refreshWidget(widgetId: string) {
    saveWidgets(aiWidgets.map((widget) =>
      widget.id === widgetId
        ? { ...widget, updatedAt: formatWidgetTimestamp() }
        : widget,
    ));
  }

  function deleteWidget(widgetId: string) {
    saveWidgets(aiWidgets.filter((widget) => widget.id !== widgetId));
  }

  function reloadWidgets() {
    const timestamp = formatWidgetTimestamp();
    saveWidgets(aiWidgets.map((widget) => ({ ...widget, updatedAt: timestamp })));
  }

  function updateYearFrom(value: number) {
    setYearFrom(Math.min(value, yearTo));
  }

  function updateYearTo(value: number) {
    setYearTo(Math.max(value, yearFrom));
  }

  function resetFilters() {
    setSelectedRegions(countries);
    setSelectedScopes(emissionsScopes);
    setYearFrom(2021);
    setYearTo(2025);
  }

  function expandAllKpis() {
    setExpandedKpis(kpiMovementItems.map((item) => item.id));
  }

  function collapseAllKpis() {
    setExpandedKpis([]);
  }

  function toggleKpiMovement(id: string) {
    setExpandedKpis((current) =>
      current.includes(id) ? current.filter((item) => item !== id) : [...current, id],
    );
  }

  function amendNarrative() {
    setNarrativeDraft(savedNarrative ?? generatedNarrativeDraft);
    setIsNarrativeEditing(true);
  }

  function updateNarrativeDraft<K extends keyof NarrativeDraft>(key: K, value: NarrativeDraft[K]) {
    setNarrativeDraft((current) => ({
      ...(current ?? generatedNarrativeDraft),
      [key]: value,
    }));
  }

  function saveNarrativeDraft() {
    const nextNarrative = narrativeDraft ?? generatedNarrativeDraft;
    setSavedNarrative(nextNarrative);
    setNarrativeDraft(nextNarrative);
    setIsNarrativeEditing(false);
    setPublicationState("Edited executive narrative written back for approval");
  }

  function toggleRegion(region: RegionFilter) {
    if (region === "All") {
      setSelectedRegions(countries);
      return;
    }

    setSelectedRegions((current) => {
      if (current.length === countries.length) {
        return [region];
      }

      const next = current.includes(region)
        ? current.filter((item) => item !== region)
        : [...current, region].sort((a, b) => countries.indexOf(a) - countries.indexOf(b));

      return next.length === 0 ? countries : next;
    });
  }

  function toggleScope(scope: ScopeFilter) {
    if (scope === "All") {
      setSelectedScopes(emissionsScopes);
      return;
    }

    setSelectedScopes((current) => {
      if (current.length === emissionsScopes.length) {
        return [scope];
      }

      const next = current.includes(scope)
        ? current.filter((item) => item !== scope)
        : [...current, scope].sort((a, b) => emissionsScopes.indexOf(a) - emissionsScopes.indexOf(b));

      return next.length === 0 ? emissionsScopes : next;
    });
  }

  async function askDataAgent(nextQuestion = question) {
    const trimmed = nextQuestion.trim();
    if (!trimmed || isAgentThinking) {
      return;
    }

    const userMessage: AgentMessage = {
      id: `user-${Date.now()}`,
      role: "user",
      content: trimmed,
    };

    setConversation((current) => [
      ...current,
      userMessage,
    ]);
    setQuestion("");
    setIsAgentThinking(true);

    try {
      const liveAnswer = await askFabricDataAgent(trimmed, selectedRegionLabel);
      const generatedWidget = shouldCreateAiModuleArtifact(trimmed, liveAnswer)
        ? buildAiWidget(trimmed, selectedRegions, liveAnswer)
        : null;
      if (generatedWidget) {
        saveWidgets([generatedWidget, ...aiWidgets]);
      }
      const answer = generatedWidget
        ? getWidgetConfirmation(generatedWidget)
        : liveAnswer ?? answerReportQuestion(trimmed, selectedRegions);
      setConversation((current) => [
        ...current,
        {
          id: `agent-${Date.now()}`,
          role: "agent",
          content: answer,
          sources: getAgentSources(),
          widgetId: generatedWidget?.id,
        },
      ]);
    } catch (error) {
      setConversation((current) => [
        ...current,
        {
          id: `agent-error-${Date.now()}`,
          role: "agent",
          content: error instanceof Error
            ? `I couldn't reach ${fabricDataAgent.name}: ${error.message}`
            : `I couldn't reach ${fabricDataAgent.name}.`,
          sources: getAgentSources(),
        },
      ]);
    } finally {
      setIsAgentThinking(false);
    }
  }

  async function generatePdfExport() {
    setPublicationState(`Exported ${exportFormats.find((format) => format.id === selectedExportFormat)?.title ?? "PDF"} for download`);
    setIsExportModalOpen(false);
    await new Promise((resolve) => window.requestAnimationFrame(resolve));
    await downloadPdfFromRenderedApp(selectedExportFormat);
  }

  return (
    <>
      <nav className="topbar export-hidden" aria-label="Report sections">
        <a className="topbar-brand" href="#" aria-label="Computacenter Rayfin ESG Insights Microsoft Fabric home">
          <ComputacenterLogo compact />
          <span className="brand-copy">
            <strong>Rayfin</strong>
            <span>ESG Insights · Microsoft Fabric</span>
          </span>
        </a>
        <div className="topbar-links">
          <button
            className="theme-toggle"
            onClick={() => setTheme(theme === "light" ? "dark" : "light")}
            title="Toggle light and dark mode"
            type="button"
          >
            <span aria-hidden="true">{theme === "light" ? "☀" : "☾"}</span>
            Theme: {theme === "light" ? "Light" : "Dark"}
          </button>
          <a href="#executive-narrative">
            <svg className="topbar-icon" viewBox="0 0 24 24" aria-hidden="true">
              <path d="M6 3h9l3 3v15H6z" />
              <path d="M15 3v4h4" />
              <path d="M9 11h6M9 15h6M9 19h4" />
            </svg>
            Executive narrative
          </a>
          <button onClick={() => setIsExportModalOpen(true)} type="button">
            <svg className="topbar-icon" viewBox="0 0 24 24" aria-hidden="true">
              <path d="M6 3h12v18H6z" />
              <path d="M9 8h6M9 12h6M9 16h4" />
            </svg>
            Export PDF
          </button>
          <button onClick={() => setIsAgentOpen(true)} type="button">
            <svg className="topbar-icon" viewBox="0 0 24 24" aria-hidden="true">
              <path d="M12 3l1.8 4.8L18.5 10l-4.7 2.2L12 17l-1.8-4.8L5.5 10l4.7-2.2z" />
              <path d="M19 15l.8 2.2L22 18l-2.2.8L19 21l-.8-2.2L16 18l2.2-.8z" />
            </svg>
            Ask Rayfin
          </button>
        </div>
      </nav>

      <main className="app-shell">
      <section className="hero">
        <div>
          <ComputacenterLogo />
          <p className="eyebrow">Helping our customers change the world</p>
          <h1>Sustainability & Green Energy Emissions Report</h1>
          <p className="hero-copy">
            Explore how Computacenter can turn governed Fabric sustainability data into a
            customer-ready Rayfin report with regional insight, AI-assisted commentary and PDF publication.
          </p>
          <div className="hero-actions">
            <a className="button primary" href="#kpi-movement">View KPI movement</a>
            <button className="button secondary" onClick={() => setIsAgentOpen(true)} type="button">Ask Data Agent</button>
            <button className="button secondary" onClick={() => setIsExportModalOpen(true)} type="button">Export PDF</button>
          </div>
        </div>
        <aside className="cover-card">
          <span>Customer</span>
          <strong>{metrics.customer}</strong>
          <span>Reporting period</span>
          <strong>{metrics.period}</strong>
          <span>Publication state</span>
          <strong>{publicationState}</strong>
        </aside>
      </section>

      <section className="filter-strip export-hidden" aria-label="Report filters">
        <div className="filter-group">
          <span>Country</span>
          <div className="chip-row">
            {(["All", "UK", "Germany", "France"] as RegionFilter[]).map((region) => (
              <button
                className={(region === "All" ? selectedRegions.length === countries.length : selectedRegions.includes(region)) ? "filter-chip active" : "filter-chip"}
                key={region}
                onClick={() => toggleRegion(region)}
                type="button"
              >
                {region === "All" ? "All countries" : region}
              </button>
            ))}
          </div>
        </div>
        <div className="filter-group">
          <span>Scope</span>
          <div className="chip-row">
            {(["All", "Scope 1", "Scope 2", "Scope 3"] as ScopeFilter[]).map((scope) => (
              <button
                className={(scope === "All" ? selectedScopes.length === emissionsScopes.length : selectedScopes.includes(scope)) ? "filter-chip active" : "filter-chip"}
                key={scope}
                onClick={() => toggleScope(scope)}
                type="button"
              >
                {scope === "All" ? "Scopes 1:2:3" : scope}
              </button>
            ))}
          </div>
        </div>
        <div className="filter-group">
          <span>Period</span>
          <div className="period-slider" aria-label="Draggable reporting period">
            <output>{yearFrom}</output>
            <input
              aria-label="Period start year"
              max="2025"
              min="2021"
              onChange={(event) => updateYearFrom(Number(event.target.value))}
              step="1"
              style={{ "--slider-progress": getSliderProgress(yearFrom) } as React.CSSProperties}
              type="range"
              value={yearFrom}
            />
            <span>→</span>
            <input
              aria-label="Period end year"
              max="2025"
              min="2021"
              onChange={(event) => updateYearTo(Number(event.target.value))}
              step="1"
              style={{ "--slider-progress": getSliderProgress(yearTo) } as React.CSSProperties}
              type="range"
              value={yearTo}
            />
            <output>{yearTo}</output>
          </div>
        </div>
        <button className="filter-reset" onClick={resetFilters} type="button" aria-label="Reset report filters">
          Reset
        </button>
      </section>

      <section className="panel key-indicators-panel" id="scorecard">
        <div className="section-heading">
          <div>
            <p className="eyebrow">Key indicators</p>
            <h2>Latest reporting position</h2>
            <p className="section-description">Selected country and scope context from the governed SustainabilityLakehouse dataset.</p>
          </div>
          <span className="pill">tCO2e unless stated</span>
        </div>
        <div className="grid kpi-grid" aria-label="Sustainability scorecard">
          {indicators.map((indicator) => (
            <IndicatorCard indicator={indicator} key={indicator.title} />
          ))}
        </div>
      </section>

      <section className="panel executive-narrative-panel" id="executive-narrative">
        <div className="section-heading narrative-heading">
          <div>
            <p className="eyebrow">Executive narrative</p>
            <h2>Generated from the filtered semantic model</h2>
            <p className="section-description">Rewrites as filters change and stays editable in Amend mode for Rayfin commentary write-back.</p>
          </div>
          <span className="live-pill">● Auto-narrative</span>
        </div>
        <div className="executive-narrative-grid">
          <article className="narrative-card narrative-copy">
            {isNarrativeEditing ? (
              <div className="narrative-edit-stack">
                <label>
                  Headline
                  <textarea value={displayedNarrative.lead} onChange={(event) => updateNarrativeDraft("lead", event.target.value)} />
                </label>
                <label>
                  Reduction drivers
                  <textarea value={displayedNarrative.drivers} onChange={(event) => updateNarrativeDraft("drivers", event.target.value)} />
                </label>
                <label>
                  Country view
                  <textarea value={displayedNarrative.countryView} onChange={(event) => updateNarrativeDraft("countryView", event.target.value)} />
                </label>
                <label>
                  Outlook
                  <textarea value={displayedNarrative.outlook} onChange={(event) => updateNarrativeDraft("outlook", event.target.value)} />
                </label>
                <label>
                  Disclosure readiness
                  <textarea value={displayedNarrative.disclosure} onChange={(event) => updateNarrativeDraft("disclosure", event.target.value)} />
                </label>
              </div>
            ) : (
              <>
                <p className="narrative-lead"><HighlightedNarrativeText text={displayedNarrative.lead} /></p>
                <p><strong>Where the reduction came from.</strong> <HighlightedNarrativeText text={displayedNarrative.drivers} /></p>
                <p><strong>Country view.</strong> <HighlightedNarrativeText text={displayedNarrative.countryView} /></p>
                <ul>
                  <li><strong>Outlook:</strong> <HighlightedNarrativeText text={displayedNarrative.outlook} /></li>
                  <li><strong>Disclosure readiness:</strong> <HighlightedNarrativeText text={displayedNarrative.disclosure} /></li>
                </ul>
              </>
            )}
          </article>
          <article className="narrative-card decision-card">
            <h3>What the board needs to decide</h3>
            <p>Derived from variance-to-target analysis</p>
            {isNarrativeEditing ? (
              <div className="narrative-edit-stack">
                {displayedNarrative.decisions.map((decision, index) => (
                  <label key={`decision-${index + 1}`}>
                    Decision {index + 1}
                    <textarea
                      value={decision}
                      onChange={(event) => {
                        const nextDecisions = [...displayedNarrative.decisions];
                        nextDecisions[index] = event.target.value;
                        updateNarrativeDraft("decisions", nextDecisions);
                      }}
                    />
                  </label>
                ))}
              </div>
            ) : (
              <ol>
                {displayedNarrative.decisions.map((decision) => {
                  const [title, detail] = decision.split(" — ");
                  return (
                    <li key={decision}>
                      <strong>{title}</strong>
                      <span>{detail ?? ""}</span>
                    </li>
                  );
                })}
              </ol>
            )}
          </article>
        </div>
        <div className="narrative-actions">
          {isNarrativeEditing ? (
            <button className="button primary" onClick={saveNarrativeDraft} type="button">Save narrative</button>
          ) : (
            <button className="button secondary" onClick={amendNarrative} type="button">Amend narrative</button>
          )}
        </div>
      </section>

      <section className="panel export-hidden" id="emissions-map">
        <div className="section-heading">
          <div>
            <p className="eyebrow">Regional emissions map</p>
            <h2>Select a country to update the report view</h2>
          </div>
          <span className="pill">Fabric Maps-style regional filter</span>
        </div>
        <div className="region-layout">
          <fieldset className="region-selector">
            <legend>Region / country</legend>
            {(["All", "UK", "Germany", "France"] as RegionFilter[]).map((region) => (
              <label className="radio-card" key={region}>
                <input
                  type="checkbox"
                  value={region}
                  checked={region === "All" ? selectedRegions.length === countries.length : selectedRegions.includes(region)}
                  onChange={() => toggleRegion(region)}
                />
                <span>{region === "All" ? "All regions" : region}</span>
              </label>
            ))}
          </fieldset>
          <div className="map-card fabric-map" aria-label="Fabric Maps real map preview">
            <FabricMap selectedRegions={selectedRegions} onToggleRegion={toggleRegion} />
            <div className="map-caption">
              Interactive map surface for demo. Production pattern: Fabric Maps / Azure Maps visual bound to SustainabilityLakehouse geography.
            </div>
          </div>
          <div className="region-summary">
            <h3>{selectedMetrics.label}</h3>
            <p>{formatNumber(selectedMetrics.totalEmissions)} tCO2e in 2025, with a {selectedMetrics.reductionPct}% year-over-year reduction.</p>
            <p>Renewable energy is {selectedMetrics.renewableEnergy}% and the sustainability score is {selectedMetrics.sustainabilityScore}.</p>
          </div>
        </div>
      </section>

      <section className="panel insights-panel" id="insights">
        <div className="section-heading">
          <div>
            <p className="eyebrow">Performance insights</p>
            <h2>Reference-style analytics from Fabric data</h2>
            <p className="section-description">Reusable dashboard visuals for trend, scope mix, Scope 3 concentration and target progress.</p>
          </div>
          <span className="pill">{yearFrom}–{yearTo}</span>
        </div>
        <div className="analytics-grid">
          <article className="analytics-card wide">
            <div className="analytics-card-header">
              <div>
                <h3>{selectedScopes.length === emissionsScopes.length ? "Total emissions trend" : `${formatSelectedScopes(selectedScopes)} emissions trend`}</h3>
                <p>Animated line view by selected scope</p>
              </div>
              <span className="pill">{selectedRegionLabel}</span>
            </div>
            <TrendLineChart points={filteredScopeTrend} />
          </article>
          <article className="analytics-card">
            <div className="analytics-card-header">
              <div>
                <h3>Total Scope Mix</h3>
                <p>{selectedRegionLabel} · {yearTo} · Scope 1, 2 and 3</p>
              </div>
            </div>
            <DonutChart items={scopeMix} />
          </article>
          <article className="analytics-card">
            <div className="analytics-card-header">
              <div>
                <h3>Renewable energy & score</h3>
                <p>Trajectory toward roadmap</p>
              </div>
            </div>
            <DualMetricTrend points={filteredSustainabilityTrend} />
          </article>
          <article className="analytics-card wide">
            <div className="analytics-card-header">
              <div>
                <h3>Scope 3 category concentration</h3>
                <p>Priority areas for supplier engagement</p>
              </div>
            </div>
            <HorizontalBars items={scope3Categories} />
          </article>
          <article className="analytics-card">
            <div className="analytics-card-header">
              <div>
                <h3>Focus areas</h3>
                <p>Actions generated from ESG trend signals</p>
              </div>
            </div>
            <div className="focus-list">
              {focusAreas.map((area) => (
                <div className="focus-card" key={area.title}>
                  <span className="focus-icon" aria-hidden="true">{area.icon}</span>
                  <div>
                    <strong>{area.title}</strong>
                    <p>{area.detail}</p>
                    <div className="progress-line"><i style={{ width: `${area.progress}%` }} /></div>
                    <small>{area.status} · {area.progress}% maturity</small>
                  </div>
                </div>
              ))}
            </div>
          </article>
          <article className="analytics-card">
            <div className="analytics-card-header">
              <div>
                <h3>Country scorecard</h3>
                <p>2025 operating comparison</p>
              </div>
            </div>
            <CountryTable selectedRegions={selectedRegions} />
          </article>
        </div>
      </section>

      <section className="panel kpi-movement-panel" id="kpi-movement">
        <div className="section-heading">
          <div>
            <p className="eyebrow">KPI movement over time</p>
            <h2>Expandable indicator performance</h2>
            <p className="section-description">Each indicator in its own collapsible card — expand for the year-by-year series, target status and commentary.</p>
          </div>
          <div className="movement-actions">
            <button className="button secondary" onClick={expandAllKpis} type="button">Expand all</button>
            <button className="button secondary" onClick={collapseAllKpis} type="button">Collapse all</button>
          </div>
        </div>
        <KpiMovementTable
          expandedIds={expandedKpis}
          items={kpiMovementItems}
          onToggle={toggleKpiMovement}
        />
        <div className="movement-lower-grid">
          <article className="movement-side-card">
            <div className="side-card-heading">
              <div>
                <h3>Scope 3 by category</h3>
                <p>GHG Protocol categories · {yearTo} · tCO2e</p>
              </div>
              <span className="live-pill">Largest lever</span>
            </div>
            <Scope3CategoryCard />
          </article>
          <article className="movement-side-card scenario-card">
            <div className="side-card-heading">
              <div>
                <h3>Scenario explorer</h3>
                <p>Move the levers to re-project the {yearTo} footprint (concept — simple linear model)</p>
              </div>
              <span className="scenario-pill">What-if</span>
            </div>
            <div className="scenario-controls">
              <ScenarioSlider
                label="Renewable electricity"
                description="Share of purchased electricity under PPA / REGO"
                max={100}
                min={30}
                suffix="%"
                value={scenarioLevers.renewableElectricity}
                onChange={(value) => setScenarioLevers((current) => ({ ...current, renewableElectricity: value }))}
              />
              <ScenarioSlider
                label="Fleet electrification"
                description="Share of company vehicles that are BEV"
                max={80}
                min={0}
                suffix="%"
                value={scenarioLevers.fleetElectrification}
                onChange={(value) => setScenarioLevers((current) => ({ ...current, fleetElectrification: value }))}
              />
              <ScenarioSlider
                label="Supplier engagement"
                description="Spend with suppliers holding validated SBTs"
                max={100}
                min={10}
                suffix="%"
                value={scenarioLevers.supplierEngagement}
                onChange={(value) => setScenarioLevers((current) => ({ ...current, supplierEngagement: value }))}
              />
              <ScenarioSlider
                label="Device lifecycle extension"
                description="Average refresh cycle for resold hardware, years"
                max={6}
                min={2}
                step={0.1}
                suffix="y"
                value={scenarioLevers.deviceLifecycle}
                onChange={(value) => setScenarioLevers((current) => ({ ...current, deviceLifecycle: value }))}
              />
            </div>
            <div className="scenario-results">
              <div>
                <strong>{formatNumber(scenarioProjected)}</strong>
                <span>Projected tCO₂e ({yearTo} basis)</span>
              </div>
              <div>
                <strong className={scenarioVsCurrent <= 0 ? "good" : "bad"}>{formatPct(scenarioVsCurrent)}</strong>
                <span>vs current {yearTo}</span>
              </div>
              <div>
                <strong className={scenarioVsTarget <= 0 ? "good" : "watch"}>{formatPct(scenarioVsTarget)}</strong>
                <span>vs {yearFrom} baseline · target −42%</span>
              </div>
            </div>
          </article>
        </div>
      </section>

      <section className="panel ai-module export-hidden" id="ai-module">
        <div className="ai-module-hero">
          <div className="ai-module-icon" aria-hidden="true">✦</div>
          <div>
            <p className="eyebrow">AI Module</p>
            <h2>Agent-created charts</h2>
            <p className="section-description">
              Ask Rayfin Agent to create dynamic charts from the certified ESG semantic model. Generated visuals appear here for review and refresh.
            </p>
          </div>
          <button className="button secondary" onClick={() => setIsAgentOpen(true)} type="button">Ask Rayfin Agent</button>
        </div>
        <div className="ai-module-actions">
          <p>Want to add more modules? Chat with the AI to create more dynamic sustainability charts.</p>
          <button className="button secondary" onClick={reloadWidgets} type="button" disabled={aiWidgets.length === 0}>Reload All</button>
        </div>
        {aiWidgets.length > 0 ? (
          <div className="widget-grid">
            {aiWidgets.map((widget) => (
              <AiWidgetCard
                key={widget.id}
                widget={widget}
                onDelete={() => deleteWidget(widget.id)}
                onRefresh={() => refreshWidget(widget.id)}
              />
            ))}
          </div>
        ) : (
          <div className="empty-widget-state">
            <strong>No AI-generated charts yet</strong>
            <p>Try asking: "show me a chart of emissions by country" or "create a Scope 3 breakdown chart".</p>
          </div>
        )}
      </section>

      <section className="panel lineage-panel" id="lineage">
        <div className="section-heading">
          <div>
            <p className="eyebrow">Data lineage &amp; assurance</p>
            <h2>Fabric audit trail behind the ESG numbers</h2>
            <p className="section-description">How each figure on this page is produced from governed Fabric data, Rayfin calculations, and reviewed commentary.</p>
          </div>
          <span className="pill">Fabric · OneLake</span>
        </div>
        <div className="lineage-flow" aria-label="Data lineage flow">
          {[
            {
              stage: "Sources",
              title: "Operational ESG systems",
              detail: "SAP S/4, fleet, utility invoices, travel and supplier carbon responses represented by the demo CSV assets.",
              status: "Source mapped",
            },
            {
              stage: "Ingest",
              title: "OneLake Files",
              detail: "SustainabilityTrend and Scope3CategoryBreakdown files land in SustainabilityLakehouse/Files/SustainabilityDemo.",
              status: "Mirrored to OneLake",
            },
            {
              stage: "Transform",
              title: "Lakehouse + report logic",
              detail: "Scope 1-3, water, waste, IT reuse and scenario fields are consolidated for repeatable KPI calculations.",
              status: "Factors v2025.1",
            },
            {
              stage: "Model",
              title: "Semantic layer + Data Agent",
              detail: "Certified ESG measures, row-level country context and Fabric Data Agent grounding support filtered answers.",
              status: "Certified",
            },
            {
              stage: "Experience",
              title: "Rayfin + Copilot",
              detail: "This page, generated charts, KPI movement, scenarios and commentary write-back use the same governed data story.",
              status: "Single source",
            },
          ].map((item) => (
            <article className="lineage-card" key={item.stage}>
              <span>{item.stage}</span>
              <strong>{item.title}</strong>
              <p>{item.detail}</p>
              <em>{item.status}</em>
            </article>
          ))}
        </div>
        <div className="assurance-grid">
          <article>
            <strong>● Scope 1 &amp; 2 — assurance-ready</strong>
            <p>Metered and invoiced data supports SECR / ESRS E1 reporting. Current demo coverage assumes 97% metered or supplier-confirmed data.</p>
          </article>
          <article>
            <strong>● Scope 3 — partially estimated</strong>
            <p>58% supplier-specific coverage with remaining values modelled from spend/category factors. Supplier engagement remains the main assurance uplift.</p>
          </article>
          <article>
            <strong>● Change history</strong>
            <p>Commentary edits are captured in the ReportCommentary workflow; source changes are versioned in GitHub and redeployed to the Fabric app.</p>
          </article>
        </div>
      </section>

      </main>

      {isExportModalOpen ? (
        <div className="export-modal-shell export-hidden" role="presentation">
          <button className="export-modal-backdrop" onClick={() => setIsExportModalOpen(false)} type="button" aria-label="Close export dialog" />
          <section className="export-modal" role="dialog" aria-modal="true" aria-labelledby="export-modal-title">
            <h2 id="export-modal-title">Export as PDF</h2>
            <p>
              Concept: Rayfin renders the filtered Fabric view from governed OneLake data, with KPI movement,
              narrative context and data-lineage assurance included for the selected package.
            </p>
            <div className="export-format-grid">
              {exportFormats.map((format) => (
                <button
                  className={selectedExportFormat === format.id ? "export-format-card active" : "export-format-card"}
                  key={format.id}
                  onClick={() => setSelectedExportFormat(format.id)}
                  type="button"
                >
                  <strong>{format.title}</strong>
                  <span>{format.description}</span>
                </button>
              ))}
            </div>
            <div className="export-modal-actions">
              <button className="button secondary" onClick={() => setIsExportModalOpen(false)} type="button">Cancel</button>
              <button className="button primary" onClick={generatePdfExport} type="button">Generate</button>
            </div>
          </section>
        </div>
      ) : null}

      <button className="agent-orb export-hidden" onClick={() => setIsAgentOpen(true)} type="button" aria-label="Open CC Agent">
        <span>CC</span>
      </button>

      <AgentPanel
        isOpen={isAgentOpen}
        question={question}
        conversation={conversation}
        isThinking={isAgentThinking}
        onAsk={askDataAgent}
        onClose={() => setIsAgentOpen(false)}
        onQuestionChange={setQuestion}
        selectedRegionLabel={selectedRegionLabel}
      />
    </>
  );
}

function ComputacenterLogo({ compact = false }: { compact?: boolean }) {
  return (
    <div className={compact ? "cc-logo compact" : "cc-logo"} aria-label="Computacenter logo">
      <img src="/computacenter-logo.png" alt="Computacenter Services & Solutions" />
    </div>
  );
}

function AgentPanel({
  isOpen,
  question,
  conversation,
  isThinking,
  onAsk,
  onClose,
  onQuestionChange,
  selectedRegionLabel,
}: {
  isOpen: boolean;
  question: string;
  conversation: AgentMessage[];
  isThinking: boolean;
  onAsk: (question?: string) => void;
  onClose: () => void;
  onQuestionChange: (question: string) => void;
  selectedRegionLabel: string;
}) {
  return (
    <div className={isOpen ? "agent-drawer-shell open export-hidden" : "agent-drawer-shell export-hidden"} aria-hidden={!isOpen}>
      <button className="agent-backdrop" onClick={onClose} type="button" aria-label="Close CC Agent" />
      <aside className="agent-drawer" role="dialog" aria-modal="true" aria-label="CC Agent">
        <div className="agent-drawer-header">
          <div className="agent-identity" aria-hidden="true">✦</div>
          <div>
            <h2>Rayfin Agent</h2>
            <p><span className="agent-status-dot" /> Grounded on the certified ESG semantic model</p>
          </div>
          <button className="close-button" onClick={onClose} type="button" aria-label="Close">X</button>
        </div>
        <div className="agent-context-strip" aria-label="Agent context">
          <span>Context:</span>
          <strong>{selectedRegionLabel}</strong>
          <strong>Scopes 1:2:3</strong>
          <strong>2021-2025</strong>
        </div>
        <div className="conversation" aria-live="polite">
          {conversation.map((item) => (
            <article className={item.role === "user" ? "chat-message user-message" : "chat-message agent-message"} key={item.id}>
              <p>{item.content}</p>
              {item.sources ? (
                <div className="source-list" aria-label="Sources">
                  <span>Sources:</span>
                  {item.sources.map((source) => <strong key={source}>{source}</strong>)}
                </div>
              ) : null}
              {item.widgetId ? (
                <a className="widget-callout" href="#ai-module">
                  <strong>Dynamic widget created</strong>
                  <span>Open the AI Module tab to see your new visualisation.</span>
                </a>
              ) : null}
            </article>
          ))}
          {isThinking ? (
            <article className="chat-message agent-message typing-message">
              <p>Checking {fabricDataAgent.name}...</p>
            </article>
          ) : null}
        </div>
        <div className="suggestions">
          {suggestedQuestions.map((suggestion) => (
            <button className="agent-suggestion" key={suggestion} onClick={() => onAsk(suggestion)} type="button">
              {suggestion}
            </button>
          ))}
        </div>
        <div className="ask-row" aria-label="Ask Rayfin Agent">
          <input
            id="agent-question"
            value={question}
            onChange={(event) => onQuestionChange(event.target.value)}
            onKeyDown={(event) => {
              if (event.key === "Enter") {
                onAsk();
              }
            }}
            placeholder="Ask about emissions, targets, drivers..."
          />
          <button className="send-button" onClick={() => onAsk()} type="button" aria-label="Send question" disabled={isThinking}>
            ➤
          </button>
        </div>
      </aside>
    </div>
  );
}

function HighlightedNarrativeText({ text }: { text: string }) {
  const highlightPattern = /(ahead of|behind|[+-]?\d[\d,]*(?:\.\d+)?\s*tCO2e(?:\s+per\s+£m\s+revenue)?|[+-]?\d[\d,]*(?:\.\d+)?\s*tCO₂e(?:\s+per\s+£m\s+revenue)?|[+-]?\d[\d,]*(?:\.\d+)?%)/gi;
  const parts = text.split(highlightPattern).filter(Boolean);

  return (
    <>
      {parts.map((part, index) => {
        if (!highlightPattern.test(part)) {
          highlightPattern.lastIndex = 0;
          return <React.Fragment key={`${part}-${index}`}>{part}</React.Fragment>;
        }
        highlightPattern.lastIndex = 0;
        const tone = part.toLowerCase() === "behind" ? "bad" : "good";
        return <span className={`narrative-metric ${tone}`} key={`${part}-${index}`}>{part}</span>;
      })}
    </>
  );
}

function FabricMap({
  selectedRegions,
  onToggleRegion,
}: {
  selectedRegions: CountryFilter[];
  onToggleRegion: (region: RegionFilter) => void;
}) {
  const mapContainerRef = useRef<HTMLDivElement | null>(null);
  const mapRef = useRef<atlas.Map | null>(null);
  const markersRef = useRef<atlas.HtmlMarker[]>([]);

  useEffect(() => {
    if (!mapContainerRef.current || mapRef.current) {
      return;
    }

    const map = new atlas.Map(mapContainerRef.current, {
      center: [2.5, 50.7],
      zoom: 4,
      minZoom: 3,
      maxZoom: 8,
      style: "grayscale_light",
      language: "en-GB",
      view: "Auto",
      showFeedbackLink: false,
      showLogo: false,
      authOptions: {
        authType: "aad",
        clientId: azureMapsConfig.clientId,
        aadAppId: azureMapsConfig.aadAppId,
        aadTenant: azureMapsConfig.aadTenant,
      },
    });

    mapRef.current = map;

    return () => {
      markersRef.current.forEach((marker) => map.markers.remove(marker));
      markersRef.current = [];
      map.dispose();
      mapRef.current = null;
    };
  }, []);

  useEffect(() => {
    const map = mapRef.current;
    if (!map) {
      return;
    }

    markersRef.current.forEach((marker) => map.markers.remove(marker));
    markersRef.current = [];

    emissionsByRegion.forEach((item) => {
      const isActive = selectedRegions.includes(item.region);
      const marker = new atlas.HtmlMarker({
        position: item.coordinates,
        pixelOffset: [0, -24],
        htmlContent: `<button class="${isActive ? "fabric-map-marker active" : "fabric-map-marker"}" type="button"><span>${item.region}</span><strong>${item.reduction}%</strong></button>`,
      });

      map.markers.add(marker);
      map.events.add("click", marker, () => onToggleRegion(item.region));
      markersRef.current.push(marker);
    });
  }, [onToggleRegion, selectedRegions]);

  return <div className="fabric-map-canvas" ref={mapContainerRef} />;
}

function KpiMovementTable({
  expandedIds,
  items,
  onToggle,
}: {
  expandedIds: string[];
  items: KpiMovementItem[];
  onToggle: (id: string) => void;
}) {
  return (
    <div className="movement-table" role="table" aria-label="KPI movement over time">
      <div className="movement-row movement-head" role="row">
        <span>Indicator</span>
        <span>Latest</span>
        <span>Change over period</span>
        <span>Target status</span>
        <span aria-hidden="true" />
      </div>
      {items.map((item) => {
        const isExpanded = expandedIds.includes(item.id);
        return (
          <article className={isExpanded ? "movement-item expanded" : "movement-item"} key={item.id}>
            <button className="movement-row movement-trigger" onClick={() => onToggle(item.id)} type="button" aria-expanded={isExpanded}>
              <span className="movement-indicator">
                <strong>{item.title}</strong>
                <em>{item.protocol}</em>
              </span>
              <span className="movement-latest">
                <strong>{item.latest}</strong>
                <small>{item.unit}</small>
              </span>
              <span className={item.favourable ? "movement-change favourable" : "movement-change adverse"}>
                {item.changePct >= 0 ? "▲" : "▼"} {formatPct(item.changePct)}
              </span>
              <span className={`target-status ${item.targetTone}`}>
                <i /> {item.targetStatus}
              </span>
              <span className="movement-chevron">{isExpanded ? "⌃" : "⌄"}</span>
            </button>
            {isExpanded ? <KpiMovementDetail item={item} /> : null}
          </article>
        );
      })}
    </div>
  );
}

function KpiMovementDetail({ item }: { item: KpiMovementItem }) {
  return (
    <div className="movement-detail">
      <KpiMovementChart item={item} />
      <div className="movement-context">
        <p><strong>Target:</strong> {item.target}</p>
        <p><strong>Data quality:</strong> {item.quality}</p>
        <p>{item.commentary}</p>
        <table className="movement-series-table">
          <thead>
            <tr>
              <th>Year</th>
              <th>{item.unit}</th>
              <th>YoY</th>
            </tr>
          </thead>
          <tbody>
            {item.series.map((point, index) => {
              const previous = item.series[index - 1];
              const yoy = previous ? getPctChange(previous.value, point.value) : null;
              return (
                <tr key={point.year}>
                  <td>{formatYearLabel(point.year)}</td>
                  <td>{formatMovementValue(point.value, item.unit)}</td>
                  <td>{yoy === null ? "—" : formatPct(yoy)}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function KpiMovementChart({ item }: { item: KpiMovementItem }) {
  const width = 720;
  const height = 220;
  const paddingX = 52;
  const paddingTop = 24;
  const paddingBottom = 36;
  const values = item.series.map((point) => point.value);
  const min = Math.min(...values) * 0.86;
  const max = Math.max(...values) * 1.08;
  const range = max - min || 1;
  const x = (index: number) => paddingX + (index * (width - paddingX * 2)) / Math.max(1, item.series.length - 1);
  const y = (value: number) => height - paddingBottom - ((value - min) / range) * (height - paddingTop - paddingBottom);
  const d = item.series.map((point, index) => `${index === 0 ? "M" : "L"} ${x(index)} ${y(point.value)}`).join(" ");
  const area = `${d} L ${x(item.series.length - 1)} ${height - paddingBottom} L ${paddingX} ${height - paddingBottom} Z`;

  return (
    <svg className={item.favourable ? "movement-chart favourable" : "movement-chart adverse"} viewBox={`0 0 ${width} ${height}`} role="img" aria-label={`${item.title} movement chart`}>
      {[0, 1, 2].map((line) => (
        <line
          className="chart-grid-line"
          key={line}
          x1={paddingX}
          x2={width - paddingX}
          y1={paddingTop + line * 58}
          y2={paddingTop + line * 58}
        />
      ))}
      <path className="movement-chart-area" d={area} />
      <path className="movement-chart-line" d={d} />
      {item.series.map((point, index) => (
        <g key={point.year}>
          <circle className="movement-chart-point" cx={x(index)} cy={y(point.value)} r="6" />
          <text className="movement-chart-value" x={x(index)} y={y(point.value) - 12} textAnchor="middle">{formatMovementValue(point.value, item.unit)}</text>
          <text className="chart-label" x={x(index)} y={height - 8} textAnchor="middle">{formatYearLabel(point.year)}</text>
        </g>
      ))}
    </svg>
  );
}

function Scope3CategoryCard() {
  const max = Math.max(...scope3Categories.map((item) => item.tonnes));
  const total = scope3Categories.reduce((sum, item) => sum + item.tonnes, 0);
  const topTwo = scope3Categories.slice(0, 2).reduce((sum, item) => sum + item.tonnes, 0);
  const categoryCodes = ["Cat 1", "Cat 11", "Cat 4", "Cat 6", "Cat 7"];

  return (
    <div className="scope3-category-list">
      {scope3Categories.map((item, index) => (
        <div className="scope3-category-row" key={item.category}>
          <span><strong>{categoryCodes[index]}</strong> · {item.category}</span>
          <div className="scope3-category-track"><i style={{ width: `${(item.tonnes / max) * 100}%` }} /></div>
          <strong>{formatNumber(item.tonnes)}</strong>
        </div>
      ))}
      <p>Total Scope 3: {formatNumber(total)} tCO2e · Cat 1 + Cat 11 = {Math.round((topTwo / total) * 100)}% of total</p>
    </div>
  );
}

function ScenarioSlider({
  description,
  label,
  max,
  min,
  onChange,
  step = 1,
  suffix,
  value,
}: {
  description: string;
  label: string;
  max: number;
  min: number;
  onChange: (value: number) => void;
  step?: number;
  suffix: string;
  value: number;
}) {
  return (
    <label className="scenario-control">
      <span>
        <strong>{label}</strong>
        <small>{description}</small>
      </span>
      <input
        max={max}
        min={min}
        onChange={(event) => onChange(Number(event.target.value))}
        step={step}
        type="range"
        value={value}
      />
      <em>{Number.isInteger(value) ? value : value.toFixed(1)}{suffix}</em>
    </label>
  );
}

function IndicatorCard({ indicator }: { indicator: Indicator }) {
  return (
    <article className="kpi-card">
      <div className="kpi-topline">
        <span>{indicator.title}</span>
        <em>{indicator.protocol}</em>
      </div>
      <div className="kpi-value">
        <strong>{indicator.value}</strong>
        <small>{indicator.unit}</small>
      </div>
      <div className={indicator.favourable ? "kpi-delta favourable" : "kpi-delta adverse"}>
        <span>{indicator.delta}</span>
      </div>
      <div className="kpi-bottom">
        <small>{indicator.footnote}</small>
        <Sparkline values={indicator.series} favourable={indicator.favourable} />
      </div>
    </article>
  );
}

function Sparkline({ values, favourable }: { values: number[]; favourable: boolean }) {
  const width = 112;
  const height = 40;
  const min = Math.min(...values);
  const max = Math.max(...values);
  const range = max - min || 1;
  const points = values.map((value, index) => {
    const x = (index / (values.length - 1)) * width;
    const y = height - ((value - min) / range) * (height - 8) - 4;
    return `${x},${y}`;
  });
  const d = values.map((value, index) => {
    const x = (index / (values.length - 1)) * width;
    const y = height - ((value - min) / range) * (height - 8) - 4;
    return `${index === 0 ? "M" : "L"} ${x} ${y}`;
  }).join(" ");
  const area = `${d} L ${width} ${height} L 0 ${height} Z`;

  return (
    <svg className={favourable ? "sparkline favourable" : "sparkline adverse"} viewBox={`0 0 ${width} ${height}`} aria-hidden="true">
      <path className="spark-area" d={area} />
      <polyline className="spark-line" points={points.join(" ")} />
      <circle className="spark-point" cx={width} cy={Number(points[points.length - 1].split(",")[1])} r="3" />
    </svg>
  );
}

function TrendLineChart({ points }: { points: Array<{ year: string; value: number }> }) {
  const width = 560;
  const height = 220;
  const padding = 34;
  const values = points.map((point) => point.value);
  const min = Math.min(...values) * 0.94;
  const max = Math.max(...values) * 1.04;
  const x = (index: number) => padding + (index * (width - padding * 2)) / (points.length - 1);
  const y = (value: number) => height - padding - ((value - min) / (max - min)) * (height - padding * 2);
  const d = points.map((point, index) => `${index === 0 ? "M" : "L"} ${x(index)} ${y(point.value)}`).join(" ");

  return (
    <svg className="trend-chart chart-motion" viewBox={`0 0 ${width} ${height}`} role="img" aria-label="Emissions trend chart">
      {[0, 1, 2, 3].map((line) => (
        <line
          className="chart-grid-line"
          key={line}
          x1={padding}
          x2={width - padding}
          y1={padding + line * 42}
          y2={padding + line * 42}
        />
      ))}
      <path className="trend-area" d={`${d} L ${width - padding} ${height - padding} L ${padding} ${height - padding} Z`} />
      <path className="trend-line draw-line" d={d} />
      {points.map((point, index) => (
        <g key={point.year}>
          <circle className="trend-point" cx={x(index)} cy={y(point.value)} r="5" />
          <text className="chart-label" x={x(index)} y={height - 10} textAnchor="middle">{formatYearLabel(point.year)}</text>
          <text className="chart-value" x={x(index)} y={y(point.value) - 10} textAnchor="middle">{formatNumber(Math.round(point.value))}</text>
        </g>
      ))}
    </svg>
  );
}

function DonutChart({ items }: { items: Array<{ label: string; value: number }> }) {
  const total = items.reduce((sum, item) => sum + item.value, 0);
  const circumference = 465;
  let offset = 0;

  return (
    <div className="donut-layout">
      <svg className="donut-chart chart-motion" viewBox="0 0 220 220" role="img" aria-label="Scope mix donut chart">
        <circle className="donut-bg" cx="110" cy="110" r="74" />
        {items.map((item, index) => {
          const dash = (item.value / total) * circumference;
          const segment = (
            <circle
              className={`donut-segment segment-${index + 1}`}
              key={item.label}
              cx="110"
              cy="110"
              r="74"
              strokeDasharray={`${dash} ${circumference - dash}`}
              strokeDashoffset={-offset}
            />
          );
          offset += dash;
          return segment;
        })}
        <text className="donut-total" x="110" y="104" textAnchor="middle">{formatNumber(total)}</text>
        <text className="donut-caption" x="110" y="124" textAnchor="middle">tCO2e</text>
      </svg>
      <div className="donut-legend">
        {items.map((item, index) => (
          <div key={item.label}>
            <span><i className={`legend-dot segment-${index + 1}`} />{item.label}</span>
            <strong>{formatNumber(item.value)} tCO2e · {Math.round((item.value / total) * 100)}%</strong>
          </div>
        ))}
      </div>
    </div>
  );
}

function DualMetricTrend({ points }: { points: typeof sustainabilityTrend }) {
  const maxRenewable = 100;
  const maxScore = 100;

  return (
    <div className="dual-trend">
      {points.map((point) => (
        <div className="dual-row" key={point.year}>
          <span>{point.year}</span>
          <div className="dual-track">
            <i className="renewable-bar" style={{ width: `${(point.renewableEnergy / maxRenewable) * 100}%` }} />
            <i className="score-bar" style={{ width: `${(point.score / maxScore) * 100}%` }} />
          </div>
          <strong>{point.renewableEnergy}% / {point.score}</strong>
        </div>
      ))}
      <div className="legend compact">
        <span><i className="legend-dot renewable" />Renewable %</span>
        <span><i className="legend-dot score" />Sustainability score</span>
      </div>
    </div>
  );
}

function HorizontalBars({ items }: { items: Array<{ category: string; tonnes: number }> }) {
  const max = Math.max(...items.map((item) => item.tonnes));

  return (
    <div className="horizontal-bars">
      {items.map((item) => (
        <div className="horizontal-bar" key={item.category}>
          <span>{item.category}</span>
          <div className="bar-track">
            <i style={{ width: `${(item.tonnes / max) * 100}%` }} />
          </div>
          <strong>{formatNumber(item.tonnes)}</strong>
        </div>
      ))}
    </div>
  );
}

function CountryTable({ selectedRegions }: { selectedRegions: CountryFilter[] }) {
  const rows = getSelectedRegionRows(selectedRegions);

  return (
    <table className="country-table">
      <thead>
        <tr>
          <th>Country</th>
          <th>2025</th>
          <th>Reduction</th>
          <th>Score</th>
        </tr>
      </thead>
      <tbody>
        {rows.map((row) => (
          <tr key={row.region}>
            <td><span className="country-flag">{row.region}</span></td>
            <td>{formatNumber(row.fy2025)} tCO2e</td>
            <td>{row.reduction}%</td>
            <td>{row.sustainabilityScore}</td>
          </tr>
        ))}
      </tbody>
    </table>
  );
}

function AiWidgetCard({
  widget,
  onDelete,
  onRefresh,
}: {
  widget: AiWidget;
  onDelete: () => void;
  onRefresh: () => void;
}) {
  return (
    <article className="generated-widget" id={widget.id}>
      <header className="widget-header">
        <div>
          <div className="widget-title-row">
            <span className="widget-spark" aria-hidden="true">✦</span>
            <h3>{widget.title}</h3>
            <span className="live-pill">{widget.mode === "dynamic" ? "Live" : "Snapshot"}</span>
          </div>
          <p>{widget.description}</p>
        </div>
        <div className="widget-actions" aria-label={`${widget.title} actions`}>
          <span>Updated {widget.updatedAt}</span>
          <button type="button" onClick={onRefresh} aria-label={`Refresh ${widget.title}`}>↻</button>
          <a href={`#${widget.id}`} aria-label={`Open ${widget.title}`}>↗</a>
          <button type="button" onClick={onDelete} aria-label={`Delete ${widget.title}`}>×</button>
        </div>
      </header>
      <ChartCard title={widget.chartType === "donut" ? `${widget.title} donut` : widget.title} items={widget.items} />
      {widget.table ? (
        <div className="widget-table-wrap">
          <table className="widget-table">
            <thead>
              <tr>
                {widget.table.columns.map((column) => <th key={column}>{column}</th>)}
              </tr>
            </thead>
            <tbody>
              {widget.table.rows.map((row) => (
                <tr key={row.join("-")}>
                  {row.map((cell, index) => <td key={`${cell}-${index}`}>{cell}</td>)}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      ) : null}
      {widget.insights ? (
        <ul className="widget-insights">
          {widget.insights.map((insight) => <li key={insight}>{insight}</li>)}
        </ul>
      ) : null}
    </article>
  );
}

function ChartCard({
  title,
  items,
}: {
  title: string;
  items: Array<{ label: string; value: number; max: number; suffix: string }>;
}) {
  return (
    <div className="chart-card">
      <h4>{title}</h4>
      {items.map((item) => (
        <div className="bar-row" key={item.label}>
          <span>{item.label}</span>
          <div className="bar-track">
            <div className="bar-fill" style={{ width: `${Math.max(8, (item.value / item.max) * 100)}%` }} />
          </div>
          <small>{formatNumber(item.value)}{item.suffix}</small>
        </div>
      ))}
    </div>
  );
}

createRoot(document.getElementById("root")!).render(<App />);
