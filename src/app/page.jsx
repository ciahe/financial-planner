"use client";

import React, { useState, useMemo, useRef, useEffect } from "react";
import {
  Line, AreaChart, Area, BarChart, Bar,
  XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, ComposedChart,
} from "recharts";
import { Save, Upload, Download, ChevronDown, ChevronRight, Plus, Trash2, Info, X, Copy as CopyIcon } from "lucide-react";
import * as XLSX from "xlsx";

const CPF_WAGE_CEILING_MONTHLY = 8000;
const CPF_TOTAL_ANNUAL_CEILING = 102000; // OW + AW combined cap (2026)
const CPF_CONTRIB_RATES = [
  { maxAge: 35, employee: 0.2, employer: 0.17 },
  { maxAge: 45, employee: 0.2, employer: 0.17 },
  { maxAge: 50, employee: 0.2, employer: 0.17 },
  { maxAge: 55, employee: 0.2, employer: 0.17 },
  { maxAge: 60, employee: 0.17, employer: 0.155 },
  { maxAge: 65, employee: 0.115, employer: 0.115 },
  { maxAge: 70, employee: 0.075, employer: 0.09 },
  { maxAge: 999, employee: 0.05, employer: 0.075 },
];
const CPF_ALLOCATION = [
  { maxAge: 35, oa: 0.6217, sa: 0.1621, ma: 0.2162 },
  { maxAge: 45, oa: 0.5676, sa: 0.1891, ma: 0.2432 },
  { maxAge: 50, oa: 0.5135, sa: 0.2162, ma: 0.2703 },
  { maxAge: 55, oa: 0.4054, sa: 0.3108, ma: 0.2838 },
  { maxAge: 60, oa: 0.375, sa: 0.3125, ma: 0.3125 },
  { maxAge: 65, oa: 0.18, sa: 0.42, ma: 0.4 },
  { maxAge: 70, oa: 0.11, sa: 0.31, ma: 0.58 },
  { maxAge: 999, oa: 0.08, sa: 0.18, ma: 0.74 },
];
const BHS_DEFAULT = 75500;
const FRS_DEFAULT = 220400;
const SRS_CAP = 15300;
const SG_TAX_BRACKETS = [
  { upper: 20000, rate: 0 }, { upper: 30000, rate: 0.02 }, { upper: 40000, rate: 0.035 },
  { upper: 80000, rate: 0.07 }, { upper: 120000, rate: 0.115 }, { upper: 160000, rate: 0.15 },
  { upper: 200000, rate: 0.18 }, { upper: 240000, rate: 0.19 }, { upper: 280000, rate: 0.195 },
  { upper: 320000, rate: 0.2 }, { upper: 500000, rate: 0.22 }, { upper: 1000000, rate: 0.23 },
  { upper: Infinity, rate: 0.24 },
];
const QCR_PER_CHILD = 4000;

const findBand = (age, table) => table.find((b) => age <= b.maxAge);
const computeSGTax = (chargeable) => {
  if (chargeable <= 0) return 0;
  let tax = 0, prevUpper = 0;
  for (const b of SG_TAX_BRACKETS) {
    if (chargeable <= b.upper) { tax += (chargeable - prevUpper) * b.rate; return tax; }
    tax += (b.upper - prevUpper) * b.rate; prevUpper = b.upper;
  }
  return tax;
};
const sampleNormal = () => {
  let u = 0, v = 0;
  while (u === 0) u = Math.random();
  while (v === 0) v = Math.random();
  return Math.sqrt(-2.0 * Math.log(u)) * Math.cos(2.0 * Math.PI * v);
};
const fmtSGD = (v, opts = {}) => {
  if (v == null || isNaN(v)) return "—";
  const abs = Math.abs(v);
  if (opts.short && abs >= 1_000_000) return `${v < 0 ? "-" : ""}S$${(abs / 1_000_000).toFixed(2)}M`;
  if (opts.short && abs >= 1_000) return `${v < 0 ? "-" : ""}S$${(abs / 1_000).toFixed(0)}k`;
  return `${v < 0 ? "-" : ""}S$${abs.toLocaleString("en-SG", { maximumFractionDigits: 0 })}`;
};

function project(config, random) {
  const {
    currentAge, retirementAge, planningAge,
    cashStart, dividendInvestedStart, growthInvestedStart, oaStart, saStart, maStart, raStart,
    spouseEnabled, spouseCurrentAge, spouseRetirementAge,
    grossSalary, salaryGrowth, bonusPct,
    spouseGrossSalary, spouseSalaryGrowth, spouseBonusPct,
    srsAnnual, rstuAnnual, otherReliefs, numQualifyingChildren,
    optionsIncomeToday, postRetIncome,
    propertyValue, mortgageRemaining, mortgageRate, mortgageTenureYears, mortgageMonthly, propertyAppreciation, mortgagePayFromOA,
    monthlyNonMortgageExpense, monthlyHealthcareExpense,
    generalInflation, healthcareInflation, educationInflation,
    educationLines, lumpyExpenses, retirementAnnualExpense,
    dividendYieldPct, dividendBucketGrowthPct, growthBucketReturnPct, excessCashToDividendPct, srsReturnPct,
    returnStdMC,
    emergencyMonths, cpfLifePlan, cpfLifeStartAge, bhsAmount, frsAmount,
  } = config;

  const yearsToPlanning = planningAge - currentAge;
  if (yearsToPlanning <= 0) return [];

  let cash = cashStart;
  let dividendInvested = dividendInvestedStart;
  let growthInvested = growthInvestedStart;
  let srsBal = 0;
  let oa = oaStart, sa = saStart, ma = maStart, ra = raStart;
  let raAt65 = 0;
  let property = propertyValue;
  let mortgage = mortgageRemaining;
  let mortgageMonthsLeft = Math.round(mortgageTenureYears * 12);

  const computedMortgageMonthly = (() => {
    if (mortgageMonthly > 0) return mortgageMonthly;
    if (mortgage <= 0 || mortgageMonthsLeft <= 0) return 0;
    const r = mortgageRate / 12;
    if (r === 0) return mortgage / mortgageMonthsLeft;
    return (mortgage * r) / (1 - Math.pow(1 + r, -mortgageMonthsLeft));
  })();

  const trajectory = [];
  const startYear = new Date().getFullYear();

  for (let i = 0; i < yearsToPlanning; i++) {
    const year = startYear + i;
    const age = currentAge + i;
    const spouseAge = spouseEnabled ? spouseCurrentAge + i : null;
    const shock = random ? sampleNormal() * returnStdMC : 0;
    const divGrowthThisYear = dividendBucketGrowthPct + shock;
    const growthReturnThisYear = growthBucketReturnPct + shock;
    const inflFactor = Math.pow(1 + generalInflation, i);
    const healthInflFactor = Math.pow(1 + healthcareInflation, i);

    let employeeCpf = 0, grossThisYear = 0, oaContrib = 0, saContrib = 0, maContrib = 0;

    if (age < retirementAge) {
      const salary = grossSalary * Math.pow(1 + salaryGrowth, i);
      const bonus = salary * bonusPct;
      grossThisYear += salary + bonus;
      const rates = findBand(age, CPF_CONTRIB_RATES);
      const alloc = findBand(age, CPF_ALLOCATION);
      const cappedAnnualOW = Math.min(salary, CPF_WAGE_CEILING_MONTHLY * 12);
      const awCeiling = Math.max(0, CPF_TOTAL_ANNUAL_CEILING - cappedAnnualOW);
      const cappedAW = Math.min(bonus, awCeiling);
      const eeOW = cappedAnnualOW * rates.employee;
      const erOW = cappedAnnualOW * rates.employer;
      const eeAW = cappedAW * rates.employee;
      const erAW = cappedAW * rates.employer;
      employeeCpf += eeOW + eeAW;
      const totalCpf = eeOW + eeAW + erOW + erAW;
      oaContrib += totalCpf * alloc.oa;
      saContrib += totalCpf * alloc.sa;
      maContrib += totalCpf * alloc.ma;
    }

    if (spouseEnabled && spouseAge != null && spouseAge < spouseRetirementAge) {
      const sal = spouseGrossSalary * Math.pow(1 + spouseSalaryGrowth, i);
      const bon = sal * spouseBonusPct;
      grossThisYear += sal + bon;
      const rates = findBand(spouseAge, CPF_CONTRIB_RATES);
      const alloc = findBand(spouseAge, CPF_ALLOCATION);
      const cappedAnnualOW = Math.min(sal, CPF_WAGE_CEILING_MONTHLY * 12);
      const awCeiling = Math.max(0, CPF_TOTAL_ANNUAL_CEILING - cappedAnnualOW);
      const cappedAW = Math.min(bon, awCeiling);
      const eeOW = cappedAnnualOW * rates.employee;
      const eeAW = cappedAW * rates.employee;
      const erOW = cappedAnnualOW * rates.employer;
      const erAW = cappedAW * rates.employer;
      employeeCpf += eeOW + eeAW;
      const totalCpf = eeOW + eeAW + erOW + erAW;
      oaContrib += totalCpf * alloc.oa;
      saContrib += totalCpf * alloc.sa;
      maContrib += totalCpf * alloc.ma;
    }

    const srsThisYear = age < retirementAge ? Math.min(srsAnnual, SRS_CAP) : 0;
    srsBal += srsThisYear;

    const dividends = dividendInvested * dividendYieldPct;
    const optionsInc = optionsIncomeToday * inflFactor;

    let postRetTotal = 0;
    for (const src of postRetIncome) {
      if (year >= src.startYear && year <= src.endYear) {
        const factor = src.inflates ? Math.pow(1 + generalInflation, year - startYear) : 1;
        postRetTotal += src.amount * factor;
      }
    }

    const earnedIncomeRelief = age < retirementAge ? 1000 : 0;
    const myChargeable = Math.max(0, grossThisYear - employeeCpf - srsThisYear - rstuAnnual - QCR_PER_CHILD * numQualifyingChildren - otherReliefs - earnedIncomeRelief);
    const tax = computeSGTax(myChargeable);

    const combined = oa + sa + ma + ra;
    const extraCap = Math.min(60000, combined);
    const oaExtraBase = Math.min(oa, 20000, extraCap);
    let remExtra = Math.max(0, extraCap - oaExtraBase);
    const saExtraBase = Math.min(sa, remExtra);
    remExtra = Math.max(0, remExtra - saExtraBase);
    const maExtraBase = Math.min(ma, remExtra);
    remExtra = Math.max(0, remExtra - maExtraBase);
    const raExtraBase = Math.min(ra, remExtra);

    oa += oaContrib + oa * 0.025 + oaExtraBase * 0.01;
    sa += saContrib + sa * 0.04 + saExtraBase * 0.01;
    ma += maContrib + ma * 0.04 + maExtraBase * 0.01;
    ra += ra * 0.04 + raExtraBase * 0.01;

    if (ma > bhsAmount) {
      const overflow = ma - bhsAmount;
      ma = bhsAmount;
      if (age < 55) sa += overflow; else ra += overflow;
    }
    if (age < 55) sa += rstuAnnual; else ra += rstuAnnual;

    if (age === 55) {
      const target = frsAmount;
      const fromSA = Math.min(sa, Math.max(0, target - ra));
      sa -= fromSA; ra += fromSA;
      if (ra < target) {
        const fromOA = Math.min(oa, target - ra);
        oa -= fromOA; ra += fromOA;
      }
    }

    const livingExpense = age < retirementAge
      ? monthlyNonMortgageExpense * 12 * inflFactor
      : retirementAnnualExpense * inflFactor;
    const healthcareExpense = monthlyHealthcareExpense * 12 * healthInflFactor;
    let educationExpense = 0;
    for (const e of educationLines) {
      if (year >= e.startYear && year <= e.endYear) {
        educationExpense += e.amount * Math.pow(1 + educationInflation, year - startYear);
      }
    }
    let lumpyExpense = 0;
    for (const l of lumpyExpenses) {
      if (l.year === year) {
        lumpyExpense += l.amount * Math.pow(1 + generalInflation, year - startYear);
      }
    }

    let mortgageAnnual = 0, cashUsedForMortgage = 0;
    if (mortgage > 0 && mortgageMonthsLeft > 0) {
      const monthsThisYear = Math.min(12, mortgageMonthsLeft);
      const r = mortgageRate / 12;
      let balance = mortgage;
      for (let m = 0; m < monthsThisYear; m++) {
        const interest = balance * r;
        const principal = Math.max(0, computedMortgageMonthly - interest);
        balance -= principal;
        mortgageAnnual += computedMortgageMonthly;
        if (balance <= 0) { balance = 0; break; }
      }
      mortgage = Math.max(0, balance);
      mortgageMonthsLeft -= monthsThisYear;
      if (mortgagePayFromOA) {
        const oaUsed = Math.min(oa, mortgageAnnual);
        oa -= oaUsed;
        cashUsedForMortgage = mortgageAnnual - oaUsed;
      } else {
        cashUsedForMortgage = mortgageAnnual;
      }
    }

    if (age === cpfLifeStartAge) raAt65 = ra;
    let cpfLifePayout = 0;
    if (age >= cpfLifeStartAge && raAt65 > 0) {
      const yearsInto = age - cpfLifeStartAge;
      if (cpfLifePlan === "standard") cpfLifePayout = raAt65 * 0.068;
      else if (cpfLifePlan === "basic") cpfLifePayout = raAt65 * 0.05;
      else if (cpfLifePlan === "escalating") cpfLifePayout = raAt65 * 0.055 * Math.pow(1.02, yearsInto);
      ra = Math.max(0, ra - cpfLifePayout * 0.5);
    }

    property *= 1 + propertyAppreciation;

    const netSalary = grossThisYear - employeeCpf - srsThisYear - rstuAnnual - tax;
    const totalIncome = netSalary + postRetTotal + dividends + optionsInc + cpfLifePayout;
    const totalExpense = livingExpense + healthcareExpense + educationExpense + lumpyExpense + cashUsedForMortgage;
    const netCashFlow = totalIncome - totalExpense;

    cash += netCashFlow;
    const emergencyBuffer = (monthlyNonMortgageExpense + monthlyHealthcareExpense) * emergencyMonths * inflFactor;
    if (cash > emergencyBuffer && age < retirementAge) {
      const excess = cash - emergencyBuffer;
      dividendInvested += excess * excessCashToDividendPct;
      growthInvested += excess * (1 - excessCashToDividendPct);
      cash = emergencyBuffer;
    }
    if (cash < 0) {
      // Draw from growth bucket first (preserve income-generating asset)
      const fromGrowth = Math.min(growthInvested, -cash);
      growthInvested -= fromGrowth; cash += fromGrowth;
      if (cash < 0) {
        const fromDiv = Math.min(dividendInvested, -cash);
        dividendInvested -= fromDiv; cash += fromDiv;
      }
      if (cash < 0 && age >= 62) {
        const fromSRS = Math.min(srsBal, -cash);
        srsBal -= fromSRS; cash += fromSRS;
      }
      if (cash < 0 && age >= 55) {
        const fromOA = Math.min(oa, -cash);
        oa -= fromOA; cash += fromOA;
      }
    }

    dividendInvested *= 1 + divGrowthThisYear;
    growthInvested *= 1 + growthReturnThisYear;
    srsBal *= 1 + srsReturnPct + shock;

    const liquidNetWorth = cash + dividendInvested + growthInvested + srsBal + oa + sa + ma + ra;
    const totalNetWorth = liquidNetWorth + property - mortgage;
    const passiveIncome = dividends + optionsInc + postRetTotal + cpfLifePayout;

    trajectory.push({
      year, age, spouseAge, cash,
      invested: dividendInvested + growthInvested,
      dividendInvested, growthInvested,
      srs: srsBal, oa, sa, ma, ra, property, mortgage,
      liquidNetWorth, totalNetWorth, grossIncome: grossThisYear,
      netSalary, postRet: postRetTotal, dividends, options: optionsInc, cpfLife: cpfLifePayout,
      passiveIncome,
      totalIncome, livingExpense, healthcareExpense, educationExpense, lumpyExpense,
      mortgageExpense: cashUsedForMortgage, totalExpense, netCashFlow, tax,
    });

    if (totalNetWorth < -10_000_000) break;
  }
  return trajectory;
}

function runMonteCarlo(config, nTrials) {
  const results = [];
  for (let i = 0; i < nTrials; i++) results.push(project(config, true));
  return results;
}

function computeBands(trajectories) {
  if (!trajectories.length) return [];
  const maxLen = Math.max(...trajectories.map((t) => t.length));
  const bands = [];
  for (let i = 0; i < maxLen; i++) {
    const vals = trajectories.map((t) => t[i]?.totalNetWorth).filter((v) => v !== undefined).sort((a, b) => a - b);
    if (!vals.length) continue;
    const pct = (p) => vals[Math.floor((vals.length - 1) * p)];
    const sample = trajectories.find((t) => t[i])?.[i];
    bands.push({ year: sample.year, age: sample.age, p10: pct(0.1), p25: pct(0.25), p50: pct(0.5), p75: pct(0.75), p90: pct(0.9) });
  }
  return bands;
}

function computeSuccessRate(trajectories, bequestTargetNominal) {
  if (!trajectories.length) return 0;
  let successes = 0;
  for (const traj of trajectories) {
    const last = traj[traj.length - 1];
    if (!last) continue;
    const everBust = traj.some((row) => row.liquidNetWorth < 0);
    const meetsBequest = last.totalNetWorth >= bequestTargetNominal;
    if (!everBust && meetsBequest) successes++;
  }
  return successes / trajectories.length;
}

const currentYear = new Date().getFullYear();
const DEFAULT_CONFIG = {
  currentAge: 45, retirementAge: 50, planningAge: 80,
  cashStart: 20000,
  dividendInvestedStart: 1300000, growthInvestedStart: 100000,
  oaStart: 97500, saStart: 262000, maStart: 79000, raStart: 0,
  spouseEnabled: false, spouseCurrentAge: 38, spouseRetirementAge: 60,
  spouseGrossSalary: 100000, spouseSalaryGrowth: 0.03, spouseBonusPct: 0.15,
  numChildren: 2, childAges: [16, 14],
  grossSalary: 300000, salaryGrowth: 0.03, bonusPct: 0.05,
  srsAnnual: 15300, rstuAnnual: 0, otherReliefs: 0, numQualifyingChildren: 2,
  optionsIncomeToday: 6000, postRetIncome: [],
  propertyValue: 3000000, mortgageRemaining: 1300000, mortgageRate: 0.018,
  mortgageTenureYears: 29, mortgageMonthly: 5000, propertyAppreciation: 0.015, mortgagePayFromOA: false,
  monthlyNonMortgageExpense: 4500, monthlyHealthcareExpense: 500,
  generalInflation: 0.025, healthcareInflation: 0.04, educationInflation: 0.03,
  educationLines: [
    { id: 1, description: "Poly for Mike", amount: 3200, startYear: 2027, endYear: 2030 },
    { id: 2, description: "Poly for George", amount: 3300, startYear: 2029, endYear: 2031 },
    { id: 3, description: "Uni for Mike", amount: 9600, startYear: 2031, endYear: 2032 },
    { id: 4, description: "Uni for George", amount: 10000, startYear: 2032, endYear: 2033 },
  ],
  lumpyExpenses: [
    { id: 1, description: "Home Renovation", amount: 60000, year: 2027 },
  ],
  retirementAnnualExpense: 54000, retirementLifestyle: "comfortable",
  dividendYieldPct: 0.055, dividendBucketGrowthPct: 0.015, growthBucketReturnPct: 0.07,
  srsReturnPct: 0.07,
  excessCashToDividendPct: 0.799,
  returnStdMC: 0.15,
  emergencyMonths: 6, mcTrials: 300,
  cpfLifePlan: "standard", cpfLifeStartAge: 65,
  bhsAmount: BHS_DEFAULT, frsAmount: FRS_DEFAULT, bequestTarget: 500000,
};
const LIFESTYLE_PRESETS = { lean: 48000, comfortable: 96000, premium: 180000 };

const sectionTitleClass = "text-[15px] font-medium tracking-tight text-stone-900";
const labelClass = "text-[11px] uppercase tracking-[0.1em] text-stone-500 font-medium";
const inputClass = "w-full px-2.5 py-1.5 text-[13px] bg-white border border-stone-300 rounded-sm focus:outline-none focus:border-stone-900 font-mono-feature";

function NumberField({ label, value, onChange, prefix, suffix, step = 1, help }) {
  return (
    <div className="flex flex-col gap-1">
      <label className={labelClass}>
        {label}
        {help && <span className="ml-1 text-stone-400 normal-case tracking-normal text-[10px]">({help})</span>}
      </label>
      <div className="relative">
        {prefix && <span className="absolute left-2 top-1/2 -translate-y-1/2 text-[12px] text-stone-400">{prefix}</span>}
        <input type="number" value={value} step={step}
          onChange={(e) => onChange(parseFloat(e.target.value) || 0)}
          className={`${inputClass} ${prefix ? "pl-7" : ""} ${suffix ? "pr-8" : ""}`} />
        {suffix && <span className="absolute right-2 top-1/2 -translate-y-1/2 text-[12px] text-stone-400">{suffix}</span>}
      </div>
    </div>
  );
}

function PercentField({ label, value, onChange, help }) {
  return <NumberField label={label} value={+(value * 100).toFixed(2)} onChange={(v) => onChange(v / 100)} suffix="%" step={0.1} help={help} />;
}

function SelectField({ label, value, onChange, options }) {
  return (
    <div className="flex flex-col gap-1">
      <label className={labelClass}>{label}</label>
      <select value={value} onChange={(e) => onChange(e.target.value)} className={inputClass}>
        {options.map((o) => <option key={o.value} value={o.value}>{o.label}</option>)}
      </select>
    </div>
  );
}

function ToggleField({ label, value, onChange }) {
  return (
    <div className="flex items-center justify-between py-1">
      <label className={labelClass}>{label}</label>
      <button onClick={() => onChange(!value)}
        className={`relative w-9 h-5 rounded-full transition-colors ${value ? "bg-stone-900" : "bg-stone-300"}`}>
        <span className={`absolute top-0.5 w-4 h-4 bg-white rounded-full transition-transform ${value ? "left-[18px]" : "left-0.5"}`} />
      </button>
    </div>
  );
}

function Section({ title, children, defaultOpen = true, badge }) {
  const [open, setOpen] = useState(defaultOpen);
  return (
    <div className="border-b border-stone-200">
      <button onClick={() => setOpen(!open)} className="w-full flex items-center justify-between py-3 px-4 hover:bg-stone-50 transition-colors">
        <div className="flex items-center gap-2">
          {open ? <ChevronDown size={14} className="text-stone-400" /> : <ChevronRight size={14} className="text-stone-400" />}
          <span className={sectionTitleClass}>{title}</span>
          {badge && <span className="text-[10px] text-stone-400">{badge}</span>}
        </div>
      </button>
      {open && <div className="px-4 pb-4 space-y-3">{children}</div>}
    </div>
  );
}

// ============================================================
// SAVE / LOAD MODALS — sandbox-safe
// ============================================================

function SaveModal({ json, onClose }) {
  const taRef = useRef(null);
  const [copied, setCopied] = useState(false);

  const tryCopy = async () => {
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(json);
        setCopied(true);
        setTimeout(() => setCopied(false), 2000);
        return;
      }
    } catch (e) {}
    // Fallback: select textarea and exec command
    try {
      taRef.current?.select();
      const ok = document.execCommand && document.execCommand("copy");
      if (ok) {
        setCopied(true);
        setTimeout(() => setCopied(false), 2000);
      }
    } catch (e) {}
  };

  return (
    <div className="fixed inset-0 bg-black/40 z-50 flex items-center justify-center p-4" onClick={onClose}>
      <div className="bg-white rounded-sm border border-stone-300 max-w-2xl w-full max-h-[80vh] flex flex-col" onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between p-4 border-b border-stone-200">
          <h3 className="text-[15px] font-medium">Save scenario</h3>
          <button onClick={onClose} className="text-stone-400 hover:text-stone-700"><X size={16} /></button>
        </div>
        <div className="p-4 space-y-3 overflow-auto">
          <p className="text-[12px] text-stone-600 leading-relaxed">
            Your scenario data is below. Click <strong>Copy</strong>, then paste into a text file on your computer (e.g. <code className="bg-stone-100 px-1">base.json</code>) and save it. Next time, use <strong>Load</strong> to paste it back.
          </p>
          <textarea ref={taRef} readOnly value={json}
            className="w-full h-64 p-3 text-[11px] font-mono bg-stone-50 border border-stone-300 rounded-sm resize-none" />
          <div className="flex gap-2">
            <button onClick={tryCopy}
              className="flex items-center gap-1.5 px-4 py-2 text-[12px] bg-stone-900 text-stone-50 rounded-sm hover:bg-stone-800">
              <CopyIcon size={12} /> {copied ? "Copied!" : "Copy to clipboard"}
            </button>
            <button onClick={() => { taRef.current?.select(); }}
              className="px-4 py-2 text-[12px] bg-white border border-stone-300 rounded-sm hover:bg-stone-100">
              Select all
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

function LoadModal({ onLoad, onClose }) {
  const [text, setText] = useState("");
  const [error, setError] = useState("");

  const apply = () => {
    try {
      const parsed = JSON.parse(text);
      onLoad(parsed);
      onClose();
    } catch (e) {
      setError("Invalid JSON — please check the pasted content");
    }
  };

  return (
    <div className="fixed inset-0 bg-black/40 z-50 flex items-center justify-center p-4" onClick={onClose}>
      <div className="bg-white rounded-sm border border-stone-300 max-w-2xl w-full max-h-[80vh] flex flex-col" onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between p-4 border-b border-stone-200">
          <h3 className="text-[15px] font-medium">Load scenario</h3>
          <button onClick={onClose} className="text-stone-400 hover:text-stone-700"><X size={16} /></button>
        </div>
        <div className="p-4 space-y-3 overflow-auto">
          <p className="text-[12px] text-stone-600">
            Paste the contents of your saved scenario JSON below, then click Apply.
          </p>
          <textarea value={text} onChange={(e) => { setText(e.target.value); setError(""); }}
            placeholder='{"currentAge": 40, ...}'
            className="w-full h-64 p-3 text-[11px] font-mono bg-stone-50 border border-stone-300 rounded-sm resize-none" />
          {error && <p className="text-[12px] text-red-700">{error}</p>}
          <div className="flex gap-2">
            <button onClick={apply}
              className="px-4 py-2 text-[12px] bg-stone-900 text-stone-50 rounded-sm hover:bg-stone-800">
              Apply
            </button>
            <button onClick={onClose}
              className="px-4 py-2 text-[12px] bg-white border border-stone-300 rounded-sm hover:bg-stone-100">
              Cancel
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

function CSVExportModal({ csv, onClose }) {
  const taRef = useRef(null);
  const [copied, setCopied] = useState(false);

  const tryCopy = async () => {
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(csv);
        setCopied(true);
        setTimeout(() => setCopied(false), 2000);
        return;
      }
    } catch (e) {}
    try {
      taRef.current?.select();
      const ok = document.execCommand && document.execCommand("copy");
      if (ok) {
        setCopied(true);
        setTimeout(() => setCopied(false), 2000);
      }
    } catch (e) {}
  };

  return (
    <div className="fixed inset-0 bg-black/40 z-50 flex items-center justify-center p-4" onClick={onClose}>
      <div className="bg-white rounded-sm border border-stone-300 max-w-4xl w-full max-h-[85vh] flex flex-col" onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between p-4 border-b border-stone-200">
          <h3 className="text-[15px] font-medium">Export deterministic table (CSV)</h3>
          <button onClick={onClose} className="text-stone-400 hover:text-stone-700"><X size={16} /></button>
        </div>
        <div className="p-4 space-y-3 overflow-auto flex-1 flex flex-col">
          <p className="text-[12px] text-stone-600 leading-relaxed">
            Click <strong>Copy</strong>, then paste into a text file with <code className="bg-stone-100 px-1">.csv</code> extension (e.g. <code className="bg-stone-100 px-1">projection.csv</code>). Open it in Excel, Numbers, or Google Sheets.
          </p>
          <textarea ref={taRef} readOnly value={csv}
            className="w-full flex-1 min-h-[300px] p-3 text-[10px] font-mono bg-stone-50 border border-stone-300 rounded-sm resize-none whitespace-pre" />
          <div className="flex gap-2">
            <button onClick={tryCopy}
              className="flex items-center gap-1.5 px-4 py-2 text-[12px] bg-stone-900 text-stone-50 rounded-sm hover:bg-stone-800">
              <CopyIcon size={12} /> {copied ? "Copied!" : "Copy to clipboard"}
            </button>
            <button onClick={() => { taRef.current?.select(); }}
              className="px-4 py-2 text-[12px] bg-white border border-stone-300 rounded-sm hover:bg-stone-100">
              Select all
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

// ============================================================
// ERROR BOUNDARY
// ============================================================

class ErrorBoundary extends React.Component {
  constructor(props) { super(props); this.state = { error: null }; }
  static getDerivedStateFromError(error) { return { error }; }
  render() {
    if (this.state.error) {
      return (
        <div className="p-6 bg-red-50 border border-red-200 rounded-sm m-6">
          <h3 className="font-medium text-red-900 mb-2">Something went wrong</h3>
          <pre className="text-[11px] text-red-800 overflow-auto">{String(this.state.error)}</pre>
          <button onClick={() => this.setState({ error: null })} className="mt-3 px-3 py-1 text-[12px] bg-red-900 text-white rounded-sm">Try again</button>
        </div>
      );
    }
    return this.props.children;
  }
}

// ============================================================
// MAIN APP
// ============================================================

function App() {
  const [config, setConfig] = useState(DEFAULT_CONFIG);
  const [displayMode, setDisplayMode] = useState("nominal");
  const [showSave, setShowSave] = useState(false);
  const [showLoad, setShowLoad] = useState(false);
  const [showCSV, setShowCSV] = useState(false);
  const [earliestRetirement, setEarliestRetirement] = useState(null);
  const [earliestCalculated, setEarliestCalculated] = useState(false);
  const [calculatingEarliest, setCalculatingEarliest] = useState(false);

  const upd = (key, value) => setConfig((c) => ({ ...c, [key]: value }));
  const updChildAge = (i, v) => { const arr = [...config.childAges]; arr[i] = v; upd("childAges", arr); };
  const updNumChildren = (n) => {
    const safe = Math.max(0, Math.min(6, n));
    const arr = [...config.childAges];
    while (arr.length < safe) arr.push(0);
    while (arr.length > safe) arr.pop();
    upd("childAges", arr); upd("numChildren", safe); upd("numQualifyingChildren", safe);
  };
  const addEducationLine = () => {
    if (config.educationLines.length >= 4) return;
    upd("educationLines", [...config.educationLines, {
      id: Date.now(), description: `School fee ${config.educationLines.length + 1}`,
      amount: 12000, startYear: currentYear + 1, endYear: currentYear + 6,
    }]);
  };
  const updEduLine = (id, key, value) => upd("educationLines", config.educationLines.map((e) => e.id === id ? { ...e, [key]: value } : e));
  const removeEduLine = (id) => upd("educationLines", config.educationLines.filter((e) => e.id !== id));
  const addPostRetIncome = () => upd("postRetIncome", [...config.postRetIncome, {
    id: Date.now(), description: "Part-time consulting", amount: 30000,
    startYear: currentYear + (config.retirementAge - config.currentAge),
    endYear: currentYear + (config.retirementAge - config.currentAge) + 5, inflates: true,
  }]);
  const updPostRet = (id, key, value) => upd("postRetIncome", config.postRetIncome.map((p) => p.id === id ? { ...p, [key]: value } : p));
  const removePostRet = (id) => upd("postRetIncome", config.postRetIncome.filter((p) => p.id !== id));
  const addLumpy = () => upd("lumpyExpenses", [...config.lumpyExpenses, {
    id: Date.now(), description: "Car replacement", amount: 100000, year: currentYear + 5,
  }]);
  const updLumpy = (id, key, value) => upd("lumpyExpenses", config.lumpyExpenses.map((l) => l.id === id ? { ...l, [key]: value } : l));
  const removeLumpy = (id) => upd("lumpyExpenses", config.lumpyExpenses.filter((l) => l.id !== id));
  const setLifestyle = (preset) => { upd("retirementLifestyle", preset); upd("retirementAnnualExpense", LIFESTYLE_PRESETS[preset]); };

  const handleLoad = (loaded) => {
    setConfig({ ...DEFAULT_CONFIG, ...loaded });
  };

  const deterministic = useMemo(() => project(config, false), [config]);

  const fiYear = useMemo(() => {
    return deterministic.find((d) => d.passiveIncome >= d.totalExpense) || null;
  }, [deterministic]);
  const monteCarlo = useMemo(() => runMonteCarlo(config, config.mcTrials), [config]);
  const bands = useMemo(() => computeBands(monteCarlo), [monteCarlo]);
  const bequestNominal = useMemo(() => {
    const years = config.planningAge - config.currentAge;
    return config.bequestTarget * Math.pow(1 + config.generalInflation, years);
  }, [config.bequestTarget, config.planningAge, config.currentAge, config.generalInflation]);
  const successRate = useMemo(() => computeSuccessRate(monteCarlo, bequestNominal), [monteCarlo, bequestNominal]);
  const sensitivity = useMemo(() => {
    return [-0.2, -0.1, 0, 0.1, 0.2].map((m) => {
      const newCfg = { ...config, retirementAnnualExpense: config.retirementAnnualExpense * (1 + m) };
      const trials = runMonteCarlo(newCfg, 150);
      return { multiplier: m, spend: config.retirementAnnualExpense * (1 + m), successRate: computeSuccessRate(trials, bequestNominal) };
    });
  }, [config, bequestNominal]);

  // Earliest retirement is heavy — only compute on demand, persist until user re-clicks
  const calculateEarliest = () => {
    setCalculatingEarliest(true);
    setTimeout(() => {
      let result = null;
      for (let age = config.currentAge + 1; age <= 70; age++) {
        const trials = runMonteCarlo({ ...config, retirementAge: age }, 100);
        if (computeSuccessRate(trials, bequestNominal) >= 0.85) {
          result = age;
          break;
        }
      }
      setEarliestRetirement(result);
      setEarliestCalculated(true);
      setCalculatingEarliest(false);
    }, 50);
  };

  const transformValue = (v, year) => {
    if (displayMode === "nominal") return v;
    return v / Math.pow(1 + config.generalInflation, year - currentYear);
  };
  const bandsDisplay = bands.map((b) => ({
    ...b,
    p10: transformValue(b.p10, b.year), p25: transformValue(b.p25, b.year),
    p50: transformValue(b.p50, b.year), p75: transformValue(b.p75, b.year), p90: transformValue(b.p90, b.year),
  }));
  const cpfData = deterministic.map((d) => ({
    age: d.age, OA: transformValue(d.oa, d.year), SA: transformValue(d.sa, d.year),
    MA: transformValue(d.ma, d.year), RA: transformValue(d.ra, d.year),
  }));
  const flowData = deterministic.map((d) => ({
    age: d.age,
    "Net salary": transformValue(d.netSalary, d.year),
    Dividends: transformValue(d.dividends, d.year),
    Options: transformValue(d.options, d.year),
    "Post-retirement": transformValue(d.postRet, d.year),
    "CPF LIFE": transformValue(d.cpfLife, d.year),
    Expenses: -transformValue(d.totalExpense, d.year),
  }));

  const successColor = successRate >= 0.85 ? "#2d5d5e" : successRate >= 0.6 ? "#b8651f" : "#a3392f";
  const configJson = JSON.stringify(config, null, 2);

  const csvData = useMemo(() => {
    const headers = [
      "Year", "Age", "SpouseAge",
      "TotalIncome", "PassiveIncome", "FIRatio", "NetSalary", "Dividends", "Options", "PostRetIncome", "CPFLifePayout",
      "TotalExpense", "LivingExpense", "HealthcareExpense", "EducationExpense", "LumpyExpense", "MortgageExpense",
      "Tax", "NetCashFlow",
      "Cash", "DividendBucket", "GrowthBucket", "TotalInvested", "SRS", "OA", "SA", "MA", "RA", "CPFTotal",
      "Property", "MortgageBalance",
      "LiquidNetWorth", "TotalNetWorth"
    ];
    const tv = (v, year) => transformValue(v, year);
    const rows = deterministic.map((d) => {
      const fiRatio = d.totalExpense > 0 ? d.passiveIncome / d.totalExpense : 0;
      return [
        d.year, d.age, d.spouseAge ?? "",
        tv(d.totalIncome, d.year), tv(d.passiveIncome, d.year), fiRatio.toFixed(3), tv(d.netSalary, d.year), tv(d.dividends, d.year), tv(d.options, d.year), tv(d.postRet, d.year), tv(d.cpfLife, d.year),
        tv(d.totalExpense, d.year), tv(d.livingExpense, d.year), tv(d.healthcareExpense, d.year), tv(d.educationExpense, d.year), tv(d.lumpyExpense, d.year), tv(d.mortgageExpense, d.year),
        tv(d.tax, d.year), tv(d.netCashFlow, d.year),
        tv(d.cash, d.year), tv(d.dividendInvested, d.year), tv(d.growthInvested, d.year), tv(d.invested, d.year), tv(d.srs, d.year), tv(d.oa, d.year), tv(d.sa, d.year), tv(d.ma, d.year), tv(d.ra, d.year), tv(d.oa + d.sa + d.ma + d.ra, d.year),
        tv(d.property, d.year), tv(d.mortgage, d.year),
        tv(d.liquidNetWorth, d.year), tv(d.totalNetWorth, d.year),
      ].map((v) => typeof v === "number" ? Math.round(v) : v).join(",");
    });
    const note = `# Display mode: ${displayMode === "real" ? "today's $ (real)" : "nominal $"}`;
    return [note, headers.join(","), ...rows].join("\n");
  }, [deterministic, displayMode, config.generalInflation]);

  const downloadXLSX = () => {
    try {
      // Cell format strings (Excel/LibreOffice number format codes)
      const cur = '"S$"#,##0;[Red]"-S$"#,##0';
      const pct = '0.0%';
      const int = '0';

      // Column definitions: header, value accessor, format, width (chars)
      const colDefs = [
        { h: "Year", a: (d) => d.year, f: int, w: 7 },
        { h: "Age", a: (d) => d.age, f: int, w: 5 },
        { h: "Spouse Age", a: (d) => d.spouseAge, f: int, w: 11 },
        { h: "Total Income", a: (d) => transformValue(d.totalIncome, d.year), f: cur, w: 14 },
        { h: "Salary", a: (d) => transformValue(d.netSalary, d.year), f: cur, w: 13 },
        { h: "Dividends", a: (d) => transformValue(d.dividends, d.year), f: cur, w: 12 },
        { h: "Options", a: (d) => transformValue(d.options, d.year), f: cur, w: 11 },
        { h: "Post-Ret", a: (d) => transformValue(d.postRet, d.year), f: cur, w: 11 },
        { h: "CPF LIFE", a: (d) => transformValue(d.cpfLife, d.year), f: cur, w: 11 },
        { h: "Passive Income", a: (d) => transformValue(d.passiveIncome, d.year), f: cur, w: 15 },
        { h: "FI Ratio", a: (d) => d.totalExpense > 0 ? d.passiveIncome / d.totalExpense : 0, f: pct, w: 10 },
        { h: "Total Expense", a: (d) => transformValue(d.totalExpense, d.year), f: cur, w: 14 },
        { h: "Living", a: (d) => transformValue(d.livingExpense, d.year), f: cur, w: 12 },
        { h: "Healthcare", a: (d) => transformValue(d.healthcareExpense, d.year), f: cur, w: 12 },
        { h: "Education", a: (d) => transformValue(d.educationExpense, d.year), f: cur, w: 12 },
        { h: "Lumpy", a: (d) => transformValue(d.lumpyExpense, d.year), f: cur, w: 11 },
        { h: "Mortgage Exp", a: (d) => transformValue(d.mortgageExpense, d.year), f: cur, w: 14 },
        { h: "Tax", a: (d) => transformValue(d.tax, d.year), f: cur, w: 11 },
        { h: "Net Cash Flow", a: (d) => transformValue(d.netCashFlow, d.year), f: cur, w: 14 },
        { h: "Cash", a: (d) => transformValue(d.cash, d.year), f: cur, w: 11 },
        { h: "Dividend Bucket", a: (d) => transformValue(d.dividendInvested, d.year), f: cur, w: 16 },
        { h: "Growth Bucket", a: (d) => transformValue(d.growthInvested, d.year), f: cur, w: 14 },
        { h: "SRS", a: (d) => transformValue(d.srs, d.year), f: cur, w: 11 },
        { h: "CPF OA", a: (d) => transformValue(d.oa, d.year), f: cur, w: 12 },
        { h: "CPF SA", a: (d) => transformValue(d.sa, d.year), f: cur, w: 12 },
        { h: "CPF MA", a: (d) => transformValue(d.ma, d.year), f: cur, w: 12 },
        { h: "CPF RA", a: (d) => transformValue(d.ra, d.year), f: cur, w: 12 },
        { h: "CPF Total", a: (d) => transformValue(d.oa + d.sa + d.ma + d.ra, d.year), f: cur, w: 13 },
        { h: "Property", a: (d) => transformValue(d.property, d.year), f: cur, w: 13 },
        { h: "Mortgage Balance", a: (d) => transformValue(d.mortgage, d.year), f: cur, w: 16 },
        { h: "Liquid Net Worth", a: (d) => transformValue(d.liquidNetWorth, d.year), f: cur, w: 16 },
        { h: "Total Net Worth", a: (d) => transformValue(d.totalNetWorth, d.year), f: cur, w: 16 },
      ];

      // Build array-of-arrays with header row + data rows
      const aoa = [colDefs.map((c) => c.h)];
      deterministic.forEach((d) => {
        aoa.push(colDefs.map((c) => {
          const v = c.a(d);
          return v == null || v === "" ? "" : v;
        }));
      });

      const ws = XLSX.utils.aoa_to_sheet(aoa);
      ws["!cols"] = colDefs.map((c) => ({ wch: c.w }));
      ws["!freeze"] = { xSplit: "3", ySplit: "1" };

      // Apply number formats to data cells (skip header row)
      const range = XLSX.utils.decode_range(ws["!ref"]);
      for (let R = range.s.r + 1; R <= range.e.r; R++) {
        for (let C = range.s.c; C <= range.e.c; C++) {
          const cellRef = XLSX.utils.encode_cell({ c: C, r: R });
          if (ws[cellRef] && typeof ws[cellRef].v === "number") {
            ws[cellRef].z = colDefs[C].f;
            ws[cellRef].t = "n";
          }
        }
      }

      // Second sheet: scenario inputs as key/value
      const scenarioRows = [["Setting", "Value"]];
      const skipKeys = ["educationLines", "lumpyExpenses", "postRetIncome", "childAges"];
      Object.entries(config).forEach(([k, v]) => {
        if (skipKeys.includes(k)) return;
        scenarioRows.push([k, typeof v === "object" ? JSON.stringify(v) : v]);
      });
      scenarioRows.push([]);
      scenarioRows.push(["Display mode", displayMode === "real" ? "Today's $ (real)" : "Nominal $"]);
      scenarioRows.push(["Generated", new Date().toISOString().slice(0, 10)]);
      const wsScenario = XLSX.utils.aoa_to_sheet(scenarioRows);
      wsScenario["!cols"] = [{ wch: 28 }, { wch: 24 }];

      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Year-by-year");
      XLSX.utils.book_append_sheet(wb, wsScenario, "Scenario");

      const date = new Date().toISOString().slice(0, 10);
      const mode = displayMode === "real" ? "real" : "nominal";
      XLSX.writeFile(wb, `financial-projection-${mode}-${date}.xlsx`);
    } catch (e) {
      alert("XLSX download failed: " + (e?.message || e) + "\n\nUse the CSV export as fallback.");
    }
  };

  return (
    <div className="min-h-screen w-full" style={{ backgroundColor: "#f5f1ea", fontFamily: "ui-sans-serif, system-ui, -apple-system, sans-serif" }}>
      <style>{`
        .font-mono-feature { font-variant-numeric: tabular-nums; }
        input[type=number]::-webkit-inner-spin-button, input[type=number]::-webkit-outer-spin-button { -webkit-appearance: none; margin: 0; }
        input[type=number] { -moz-appearance: textfield; }
      `}</style>

      <header className="border-b border-stone-300/60 bg-[#f5f1ea] sticky top-0 z-10">
        <div className="max-w-[1600px] mx-auto px-6 py-4 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-baseline gap-3">
            <h1 className="text-[24px] tracking-tight text-stone-900" style={{ fontWeight: 600 }}>Longview</h1>
            <span className="text-[10px] uppercase tracking-[0.2em] text-stone-500 hidden sm:inline">Personal Financial Simulation · SG</span>
          </div>
          <div className="flex items-center gap-2">
            <div className="flex border border-stone-300 rounded-sm overflow-hidden text-[11px]">
              <button onClick={() => setDisplayMode("nominal")} className={`px-3 py-1.5 ${displayMode === "nominal" ? "bg-stone-900 text-stone-50" : "bg-white text-stone-600 hover:bg-stone-100"}`}>Nominal $</button>
              <button onClick={() => setDisplayMode("real")} className={`px-3 py-1.5 border-l border-stone-300 ${displayMode === "real" ? "bg-stone-900 text-stone-50" : "bg-white text-stone-600 hover:bg-stone-100"}`}>Today's $</button>
            </div>
            <button onClick={() => setShowLoad(true)} className="flex items-center gap-1.5 px-3 py-1.5 text-[11px] bg-white border border-stone-300 rounded-sm hover:bg-stone-50">
              <Upload size={12} /> Load
            </button>
            <button onClick={() => setShowSave(true)} className="flex items-center gap-1.5 px-3 py-1.5 text-[11px] bg-stone-900 text-stone-50 border border-stone-900 rounded-sm hover:bg-stone-800">
              <Save size={12} /> Save
            </button>
          </div>
        </div>
      </header>

      {showSave && <SaveModal json={configJson} onClose={() => setShowSave(false)} />}
      {showLoad && <LoadModal onLoad={handleLoad} onClose={() => setShowLoad(false)} />}
      {showCSV && <CSVExportModal csv={csvData} onClose={() => setShowCSV(false)} />}

      <div className="max-w-[1600px] mx-auto px-6 py-6 grid grid-cols-1 lg:grid-cols-[440px_1fr] gap-6">
        <aside className="bg-white border border-stone-200 rounded-sm h-fit lg:sticky lg:top-[80px] lg:max-h-[calc(100vh-100px)] lg:overflow-y-auto">
          <Section title="About you" defaultOpen={true}>
            <div className="grid grid-cols-2 gap-3">
              <NumberField label="Current age" value={config.currentAge} onChange={(v) => upd("currentAge", v)} />
              <NumberField label="Retire at age" value={config.retirementAge} onChange={(v) => upd("retirementAge", v)} />
              <NumberField label="Plan to age" value={config.planningAge} onChange={(v) => upd("planningAge", v)} help="life expectancy" />
              <NumberField label="Cash savings" value={config.cashStart} onChange={(v) => upd("cashStart", v)} prefix="S$" />
              <NumberField label="Dividend bucket" value={config.dividendInvestedStart} onChange={(v) => upd("dividendInvestedStart", v)} prefix="S$" help="yielding" />
              <NumberField label="Growth bucket" value={config.growthInvestedStart} onChange={(v) => upd("growthInvestedStart", v)} prefix="S$" help="cap gains" />
              <NumberField label="CPF OA" value={config.oaStart} onChange={(v) => upd("oaStart", v)} prefix="S$" />
              <NumberField label="CPF SA" value={config.saStart} onChange={(v) => upd("saStart", v)} prefix="S$" />
              <NumberField label="CPF MA" value={config.maStart} onChange={(v) => upd("maStart", v)} prefix="S$" />
            </div>
          </Section>

          <Section title="Spouse" defaultOpen={false}>
            <ToggleField label="Include spouse" value={config.spouseEnabled} onChange={(v) => upd("spouseEnabled", v)} />
            {config.spouseEnabled && (
              <div className="grid grid-cols-2 gap-3">
                <NumberField label="Spouse age" value={config.spouseCurrentAge} onChange={(v) => upd("spouseCurrentAge", v)} />
                <NumberField label="Retire at" value={config.spouseRetirementAge} onChange={(v) => upd("spouseRetirementAge", v)} />
                <NumberField label="Gross salary" value={config.spouseGrossSalary} onChange={(v) => upd("spouseGrossSalary", v)} prefix="S$" />
                <PercentField label="Salary growth" value={config.spouseSalaryGrowth} onChange={(v) => upd("spouseSalaryGrowth", v)} />
                <PercentField label="Bonus % of salary" value={config.spouseBonusPct} onChange={(v) => upd("spouseBonusPct", v)} />
              </div>
            )}
          </Section>

          <Section title="Children" defaultOpen={false} badge={`${config.numChildren}`}>
            <NumberField label="Number of children" value={config.numChildren} onChange={updNumChildren} />
            {config.childAges.length > 0 && (
              <div className="grid grid-cols-2 gap-3">
                {config.childAges.map((age, i) => (
                  <NumberField key={i} label={`Child ${i + 1} age`} value={age} onChange={(v) => updChildAge(i, v)} />
                ))}
              </div>
            )}
            <div className="pt-2">
              <div className="flex items-center justify-between mb-2">
                <span className={labelClass}>School / university fees</span>
                <button onClick={addEducationLine} disabled={config.educationLines.length >= 4} className="flex items-center gap-1 px-2 py-1 text-[10px] bg-stone-100 border border-stone-300 rounded-sm hover:bg-stone-200 disabled:opacity-40 disabled:cursor-not-allowed">
                  <Plus size={10} /> Add school fee
                </button>
              </div>
              <div className="space-y-2">
                {config.educationLines.map((e) => (
                  <div key={e.id} className="border border-stone-200 rounded-sm p-2 space-y-2 bg-stone-50/50">
                    <div className="flex gap-2">
                      <input type="text" value={e.description} onChange={(ev) => updEduLine(e.id, "description", ev.target.value)} className={`${inputClass} flex-1 text-[12px]`} placeholder="e.g. Son 1 University" />
                      <button onClick={() => removeEduLine(e.id)} className="text-stone-400 hover:text-stone-700 px-1"><Trash2 size={12} /></button>
                    </div>
                    <div className="grid grid-cols-3 gap-2">
                      <div><label className="text-[9px] uppercase tracking-wider text-stone-400">Annual $</label><input type="number" value={e.amount} onChange={(ev) => updEduLine(e.id, "amount", parseFloat(ev.target.value) || 0)} className={`${inputClass} text-[12px]`} /></div>
                      <div><label className="text-[9px] uppercase tracking-wider text-stone-400">Start year</label><input type="number" value={e.startYear} onChange={(ev) => updEduLine(e.id, "startYear", parseInt(ev.target.value) || 0)} className={`${inputClass} text-[12px]`} /></div>
                      <div><label className="text-[9px] uppercase tracking-wider text-stone-400">End year</label><input type="number" value={e.endYear} onChange={(ev) => updEduLine(e.id, "endYear", parseInt(ev.target.value) || 0)} className={`${inputClass} text-[12px]`} /></div>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          </Section>

          <Section title="Income" defaultOpen={false}>
            <div className="grid grid-cols-2 gap-3">
              <NumberField label="Gross salary" value={config.grossSalary} onChange={(v) => upd("grossSalary", v)} prefix="S$" help="annual" />
              <PercentField label="Salary growth" value={config.salaryGrowth} onChange={(v) => upd("salaryGrowth", v)} />
              <PercentField label="Bonus % of salary" value={config.bonusPct} onChange={(v) => upd("bonusPct", v)} />
              <NumberField label="Options income" value={config.optionsIncomeToday} onChange={(v) => upd("optionsIncomeToday", v)} prefix="S$" help="today's $/yr" />
              <NumberField label="SRS contribution" value={config.srsAnnual} onChange={(v) => upd("srsAnnual", v)} prefix="S$" help="annual" />
              <NumberField label="CPF RSTU top-up" value={config.rstuAnnual} onChange={(v) => upd("rstuAnnual", v)} prefix="S$" help="to SA/RA" />
              <NumberField label="Other reliefs" value={config.otherReliefs} onChange={(v) => upd("otherReliefs", v)} prefix="S$" />
            </div>
            <div className="pt-3">
              <div className="flex items-center justify-between mb-2">
                <span className={labelClass}>Post-retirement income</span>
                <button onClick={addPostRetIncome} className="flex items-center gap-1 px-2 py-1 text-[10px] bg-stone-100 border border-stone-300 rounded-sm hover:bg-stone-200">
                  <Plus size={10} /> Add source
                </button>
              </div>
              <div className="space-y-2">
                {config.postRetIncome.map((p) => (
                  <div key={p.id} className="border border-stone-200 rounded-sm p-2 space-y-2 bg-stone-50/50">
                    <div className="flex gap-2">
                      <input type="text" value={p.description} onChange={(ev) => updPostRet(p.id, "description", ev.target.value)} className={`${inputClass} flex-1 text-[12px]`} />
                      <button onClick={() => removePostRet(p.id)} className="text-stone-400 hover:text-stone-700 px-1"><Trash2 size={12} /></button>
                    </div>
                    <div className="grid grid-cols-3 gap-2">
                      <div><label className="text-[9px] uppercase tracking-wider text-stone-400">Annual $</label><input type="number" value={p.amount} onChange={(ev) => updPostRet(p.id, "amount", parseFloat(ev.target.value) || 0)} className={`${inputClass} text-[12px]`} /></div>
                      <div><label className="text-[9px] uppercase tracking-wider text-stone-400">Start year</label><input type="number" value={p.startYear} onChange={(ev) => updPostRet(p.id, "startYear", parseInt(ev.target.value) || 0)} className={`${inputClass} text-[12px]`} /></div>
                      <div><label className="text-[9px] uppercase tracking-wider text-stone-400">End year</label><input type="number" value={p.endYear} onChange={(ev) => updPostRet(p.id, "endYear", parseInt(ev.target.value) || 0)} className={`${inputClass} text-[12px]`} /></div>
                    </div>
                    <ToggleField label="Inflates with CPI" value={p.inflates} onChange={(v) => updPostRet(p.id, "inflates", v)} />
                  </div>
                ))}
              </div>
            </div>
          </Section>

          <Section title="Property & mortgage" defaultOpen={false}>
            <div className="grid grid-cols-2 gap-3">
              <NumberField label="Current value" value={config.propertyValue} onChange={(v) => upd("propertyValue", v)} prefix="S$" />
              <NumberField label="Mortgage left" value={config.mortgageRemaining} onChange={(v) => upd("mortgageRemaining", v)} prefix="S$" />
              <PercentField label="Mortgage rate" value={config.mortgageRate} onChange={(v) => upd("mortgageRate", v)} />
              <NumberField label="Tenure left" value={config.mortgageTenureYears} onChange={(v) => upd("mortgageTenureYears", v)} suffix="yrs" />
              <NumberField label="Monthly payment" value={config.mortgageMonthly} onChange={(v) => upd("mortgageMonthly", v)} prefix="S$" help="0 = auto" />
              <PercentField label="Property appreciation" value={config.propertyAppreciation} onChange={(v) => upd("propertyAppreciation", v)} />
            </div>
            <ToggleField label="Pay mortgage from CPF OA" value={config.mortgagePayFromOA} onChange={(v) => upd("mortgagePayFromOA", v)} />
            <p className="text-[10px] text-stone-500 leading-relaxed">
              {config.mortgagePayFromOA
                ? "OA used first; cash tops up if OA is insufficient."
                : "Mortgage paid entirely from cash. OA continues to accumulate untouched."}
            </p>
          </Section>

          <Section title="Expenses today" defaultOpen={false}>
            <div className="grid grid-cols-2 gap-3">
              <NumberField label="Monthly non-mortgage" value={config.monthlyNonMortgageExpense} onChange={(v) => upd("monthlyNonMortgageExpense", v)} prefix="S$" />
              <NumberField label="Monthly healthcare" value={config.monthlyHealthcareExpense} onChange={(v) => upd("monthlyHealthcareExpense", v)} prefix="S$" />
              <PercentField label="General inflation" value={config.generalInflation} onChange={(v) => upd("generalInflation", v)} />
              <PercentField label="Healthcare inflation" value={config.healthcareInflation} onChange={(v) => upd("healthcareInflation", v)} />
              <PercentField label="Education inflation" value={config.educationInflation} onChange={(v) => upd("educationInflation", v)} />
            </div>
            <div className="pt-2">
              <div className="flex items-center justify-between mb-2">
                <span className={labelClass}>Lumpy / one-off expenses</span>
                <button onClick={addLumpy} className="flex items-center gap-1 px-2 py-1 text-[10px] bg-stone-100 border border-stone-300 rounded-sm hover:bg-stone-200">
                  <Plus size={10} /> Add item
                </button>
              </div>
              <div className="space-y-2">
                {config.lumpyExpenses.map((l) => (
                  <div key={l.id} className="border border-stone-200 rounded-sm p-2 space-y-2 bg-stone-50/50">
                    <div className="flex gap-2">
                      <input type="text" value={l.description} onChange={(ev) => updLumpy(l.id, "description", ev.target.value)} className={`${inputClass} flex-1 text-[12px]`} />
                      <button onClick={() => removeLumpy(l.id)} className="text-stone-400 hover:text-stone-700 px-1"><Trash2 size={12} /></button>
                    </div>
                    <div className="grid grid-cols-2 gap-2">
                      <div><label className="text-[9px] uppercase tracking-wider text-stone-400">Amount (today's $)</label><input type="number" value={l.amount} onChange={(ev) => updLumpy(l.id, "amount", parseFloat(ev.target.value) || 0)} className={`${inputClass} text-[12px]`} /></div>
                      <div><label className="text-[9px] uppercase tracking-wider text-stone-400">Year</label><input type="number" value={l.year} onChange={(ev) => updLumpy(l.id, "year", parseInt(ev.target.value) || 0)} className={`${inputClass} text-[12px]`} /></div>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          </Section>

          <Section title="Retirement lifestyle" defaultOpen={true}>
            <div className="flex gap-2 mb-2">
              {["lean", "comfortable", "premium"].map((l) => (
                <button key={l} onClick={() => setLifestyle(l)} className={`flex-1 py-1.5 text-[11px] uppercase tracking-wider border rounded-sm ${config.retirementLifestyle === l ? "bg-stone-900 text-stone-50 border-stone-900" : "bg-white border-stone-300 text-stone-700 hover:bg-stone-100"}`}>
                  {l}
                </button>
              ))}
            </div>
            <NumberField label="Target annual expense" value={config.retirementAnnualExpense} onChange={(v) => upd("retirementAnnualExpense", v)} prefix="S$" help="today's $" />
          </Section>

          <Section title="Investments & simulation" defaultOpen={true}>
            <div className="grid grid-cols-2 gap-3">
              <PercentField label="Dividend yield" value={config.dividendYieldPct} onChange={(v) => upd("dividendYieldPct", v)} help="on div bucket" />
              <PercentField label="Dividend bucket growth" value={config.dividendBucketGrowthPct} onChange={(v) => upd("dividendBucketGrowthPct", v)} help="price appr." />
              <PercentField label="Growth bucket return" value={config.growthBucketReturnPct} onChange={(v) => upd("growthBucketReturnPct", v)} help="cap gains" />
              <PercentField label="SRS return" value={config.srsReturnPct} onChange={(v) => upd("srsReturnPct", v)} help="if invested" />
              <PercentField label="Excess cash to div bucket" value={config.excessCashToDividendPct} onChange={(v) => upd("excessCashToDividendPct", v)} help="rest goes to growth" />
              <PercentField label="MC return σ" value={config.returnStdMC} onChange={(v) => upd("returnStdMC", v)} help="volatility" />
              <NumberField label="Emergency buffer" value={config.emergencyMonths} onChange={(v) => upd("emergencyMonths", v)} suffix="mo" />
              <NumberField label="MC trials" value={config.mcTrials} onChange={(v) => upd("mcTrials", v)} step={100} />
            </div>
            <p className="text-[10px] text-stone-500 leading-relaxed">
              Each year, excess cash above your emergency buffer splits: {(config.excessCashToDividendPct * 100).toFixed(0)}% to the dividend bucket (yields {(config.dividendYieldPct * 100).toFixed(1)}% as income, grows {(config.dividendBucketGrowthPct * 100).toFixed(1)}% in price), {((1 - config.excessCashToDividendPct) * 100).toFixed(0)}% to growth bucket ({(config.growthBucketReturnPct * 100).toFixed(1)}% capital gains, no income).
            </p>
          </Section>

          <Section title="CPF settings" defaultOpen={false}>
            <SelectField label="CPF LIFE plan" value={config.cpfLifePlan} onChange={(v) => upd("cpfLifePlan", v)} options={[{ value: "standard", label: "Standard" }, { value: "basic", label: "Basic" }, { value: "escalating", label: "Escalating" }]} />
            <div className="grid grid-cols-2 gap-3">
              <NumberField label="CPF LIFE start age" value={config.cpfLifeStartAge} onChange={(v) => upd("cpfLifeStartAge", v)} />
              <NumberField label="BHS" value={config.bhsAmount} onChange={(v) => upd("bhsAmount", v)} prefix="S$" />
              <NumberField label="FRS" value={config.frsAmount} onChange={(v) => upd("frsAmount", v)} prefix="S$" />
            </div>
          </Section>

          <Section title="Bequest goal" defaultOpen={false}>
            <NumberField label="Leave to children" value={config.bequestTarget} onChange={(v) => upd("bequestTarget", v)} prefix="S$" help="today's $" />
            <p className="text-[10px] text-stone-500 leading-relaxed">
              Inflated to {fmtSGD(bequestNominal, { short: true })} by planning age. Success = always positive liquid net worth, and final net worth ≥ this target.
            </p>
          </Section>
        </aside>

        <main className="space-y-5">
          <div className="bg-white border border-stone-200 rounded-sm p-6">
            <div className="grid grid-cols-2 md:grid-cols-4 gap-6">
              <div>
                <div className={labelClass}>Probability of success</div>
                <div className="flex items-baseline gap-2 mt-2">
                  <span className="text-[44px] leading-none font-mono-feature" style={{ color: successColor, fontWeight: 600 }}>{(successRate * 100).toFixed(0)}</span>
                  <span className="text-[18px]" style={{ color: successColor }}>%</span>
                </div>
                <div className="text-[10px] text-stone-500 mt-1">{config.mcTrials} Monte Carlo trials</div>
              </div>
              <div>
                <div className={labelClass}>Financial independence</div>
                {fiYear ? (
                  <>
                    <div className="text-[28px] mt-2 leading-none font-mono-feature" style={{ color: "#2d5d5e", fontWeight: 600 }}>age {fiYear.age}</div>
                    <div className="text-[10px] text-stone-500 mt-1">passive income ≥ total expenses</div>
                  </>
                ) : (
                  <>
                    <div className="text-[20px] mt-2 leading-none font-mono-feature text-stone-500">not reached</div>
                    <div className="text-[10px] text-stone-500 mt-1">within planning horizon</div>
                  </>
                )}
              </div>
              <div>
                <div className={labelClass}>Earliest retirement (≥85%)</div>
                {earliestCalculated && !calculatingEarliest ? (
                  <>
                    <div className="text-[28px] mt-2 text-stone-900 leading-none font-mono-feature">{earliestRetirement ? `age ${earliestRetirement}` : "after 70"}</div>
                    <button onClick={calculateEarliest} className="mt-1 text-[10px] text-stone-500 hover:text-stone-900 underline">
                      Recalculate
                    </button>
                  </>
                ) : (
                  <button onClick={calculateEarliest} disabled={calculatingEarliest} className="mt-2 px-3 py-2 text-[11px] bg-stone-900 text-stone-50 rounded-sm hover:bg-stone-800 disabled:opacity-50">
                    {calculatingEarliest ? "Calculating…" : "Calculate (slow)"}
                  </button>
                )}
                <div className="text-[10px] text-stone-500 mt-1">with current spending</div>
              </div>
              <div>
                <div className={labelClass}>Net worth at planning age (P50)</div>
                <div className="text-[28px] mt-2 text-stone-900 leading-none font-mono-feature">
                  {fmtSGD(transformValue(bands[bands.length - 1]?.p50, bands[bands.length - 1]?.year), { short: true })}
                </div>
                <div className="text-[10px] text-stone-500 mt-1">median outcome</div>
              </div>
            </div>
          </div>

          <div className="bg-white border border-stone-200 rounded-sm p-5">
            <div className="flex items-baseline justify-between mb-1">
              <h2 className={sectionTitleClass}>Net worth trajectory</h2>
              <span className="text-[10px] text-stone-400 uppercase tracking-wider">Monte Carlo · 10/25/50/75/90 · {displayMode === "real" ? "today's $" : "nominal $"}</span>
            </div>
            <ResponsiveContainer width="100%" height={340}>
              <ComposedChart data={bandsDisplay}>
                <CartesianGrid strokeDasharray="0" stroke="#e7e2d6" vertical={false} />
                <XAxis dataKey="age" tick={{ fontSize: 11, fill: "#78716c" }} stroke="#a8a29e" />
                <YAxis tickFormatter={(v) => fmtSGD(v, { short: true })} tick={{ fontSize: 11, fill: "#78716c" }} stroke="#a8a29e" width={70} />
                <Tooltip formatter={(v) => fmtSGD(v, { short: true })} labelFormatter={(l) => `Age ${l}`}
                  contentStyle={{ background: "#1c1917", border: "none", borderRadius: 2, fontSize: 11, color: "#fafaf9" }}
                  itemStyle={{ color: "#fafaf9" }} labelStyle={{ color: "#a8a29e" }} />
                <Area dataKey="p90" stroke="none" fill="#2d5d5e" fillOpacity={0.08} />
                <Area dataKey="p75" stroke="none" fill="#2d5d5e" fillOpacity={0.15} />
                <Area dataKey="p25" stroke="none" fill="#2d5d5e" fillOpacity={0.15} />
                <Area dataKey="p10" stroke="none" fill="#2d5d5e" fillOpacity={0.08} />
                <Line type="monotone" dataKey="p50" stroke="#1c1917" strokeWidth={2} dot={false} name="Median" />
              </ComposedChart>
            </ResponsiveContainer>
          </div>

          <div className="grid grid-cols-1 xl:grid-cols-2 gap-5">
            <div className="bg-white border border-stone-200 rounded-sm p-5">
              <h2 className={`${sectionTitleClass} mb-2`}>Annual cash flow</h2>
              <span className="text-[10px] text-stone-400 uppercase tracking-wider">income (+) vs expenses (−)</span>
              <ResponsiveContainer width="100%" height={280}>
                <BarChart data={flowData} stackOffset="sign">
                  <CartesianGrid strokeDasharray="0" stroke="#e7e2d6" vertical={false} />
                  <XAxis dataKey="age" tick={{ fontSize: 10, fill: "#78716c" }} stroke="#a8a29e" />
                  <YAxis tickFormatter={(v) => fmtSGD(v, { short: true })} tick={{ fontSize: 10, fill: "#78716c" }} stroke="#a8a29e" width={70} />
                  <Tooltip formatter={(v) => fmtSGD(v, { short: true })} labelFormatter={(l) => `Age ${l}`}
                    contentStyle={{ background: "#1c1917", border: "none", borderRadius: 2, fontSize: 10, color: "#fafaf9" }} />
                  <Legend wrapperStyle={{ fontSize: 10 }} iconSize={8} />
                  <Bar dataKey="Net salary" stackId="a" fill="#2d5d5e" />
                  <Bar dataKey="Dividends" stackId="a" fill="#5a8a8b" />
                  <Bar dataKey="Options" stackId="a" fill="#8aaeaf" />
                  <Bar dataKey="Post-retirement" stackId="a" fill="#b8651f" />
                  <Bar dataKey="CPF LIFE" stackId="a" fill="#d4a574" />
                  <Bar dataKey="Expenses" stackId="a" fill="#a3392f" />
                </BarChart>
              </ResponsiveContainer>
            </div>

            <div className="bg-white border border-stone-200 rounded-sm p-5">
              <h2 className={`${sectionTitleClass} mb-2`}>CPF balances</h2>
              <span className="text-[10px] text-stone-400 uppercase tracking-wider">deterministic projection</span>
              <ResponsiveContainer width="100%" height={280}>
                <AreaChart data={cpfData}>
                  <CartesianGrid strokeDasharray="0" stroke="#e7e2d6" vertical={false} />
                  <XAxis dataKey="age" tick={{ fontSize: 10, fill: "#78716c" }} stroke="#a8a29e" />
                  <YAxis tickFormatter={(v) => fmtSGD(v, { short: true })} tick={{ fontSize: 10, fill: "#78716c" }} stroke="#a8a29e" width={70} />
                  <Tooltip formatter={(v) => fmtSGD(v, { short: true })} labelFormatter={(l) => `Age ${l}`}
                    contentStyle={{ background: "#1c1917", border: "none", borderRadius: 2, fontSize: 10, color: "#fafaf9" }} />
                  <Legend wrapperStyle={{ fontSize: 10 }} iconSize={8} />
                  <Area type="monotone" dataKey="OA" stackId="1" stroke="#2d5d5e" fill="#2d5d5e" />
                  <Area type="monotone" dataKey="SA" stackId="1" stroke="#5a8a8b" fill="#5a8a8b" />
                  <Area type="monotone" dataKey="MA" stackId="1" stroke="#b8651f" fill="#b8651f" />
                  <Area type="monotone" dataKey="RA" stackId="1" stroke="#d4a574" fill="#d4a574" />
                </AreaChart>
              </ResponsiveContainer>
            </div>
          </div>

          <div className="bg-white border border-stone-200 rounded-sm p-5">
            <h2 className={`${sectionTitleClass} mb-3`}>Sensitivity to retirement spending</h2>
            <div className="overflow-x-auto">
              <table className="w-full text-[12px] font-mono-feature">
                <thead>
                  <tr className="border-b border-stone-200">
                    <th className="text-left py-2 px-3 text-[10px] uppercase tracking-wider text-stone-500 font-medium">Spending vs target</th>
                    <th className="text-right py-2 px-3 text-[10px] uppercase tracking-wider text-stone-500 font-medium">Annual spend (today's $)</th>
                    <th className="text-right py-2 px-3 text-[10px] uppercase tracking-wider text-stone-500 font-medium">Success probability</th>
                    <th className="py-2 px-3"></th>
                  </tr>
                </thead>
                <tbody>
                  {sensitivity.map((s) => {
                    const color = s.successRate >= 0.85 ? "#2d5d5e" : s.successRate >= 0.6 ? "#b8651f" : "#a3392f";
                    return (
                      <tr key={s.multiplier} className={`border-b border-stone-100 ${s.multiplier === 0 ? "bg-stone-50" : ""}`}>
                        <td className="py-2 px-3">{s.multiplier > 0 ? "+" : ""}{(s.multiplier * 100).toFixed(0)}%{s.multiplier === 0 && <span className="ml-2 text-[10px] text-stone-400">(current)</span>}</td>
                        <td className="text-right py-2 px-3">{fmtSGD(s.spend)}</td>
                        <td className="text-right py-2 px-3 font-medium" style={{ color }}>{(s.successRate * 100).toFixed(0)}%</td>
                        <td className="py-2 px-3 w-32">
                          <div className="h-1.5 bg-stone-100 rounded-full overflow-hidden">
                            <div className="h-full transition-all" style={{ width: `${s.successRate * 100}%`, background: color }} />
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>

          <details className="bg-white border border-stone-200 rounded-sm">
            <summary className={`${sectionTitleClass} p-5 cursor-pointer hover:bg-stone-50`}>Year-by-year detail (deterministic)</summary>
            <div className="px-5 pb-5">
              <div className="flex justify-end gap-2 mb-3">
                <button onClick={() => setShowCSV(true)} className="flex items-center gap-1.5 px-3 py-1.5 text-[11px] bg-white border border-stone-300 rounded-sm hover:bg-stone-100">
                  <Download size={12} /> Export as CSV
                </button>
                <button onClick={downloadXLSX} className="flex items-center gap-1.5 px-3 py-1.5 text-[11px] bg-stone-900 text-stone-50 rounded-sm hover:bg-stone-800">
                  <Download size={12} /> Export as XLSX (formatted)
                </button>
              </div>
              <div className="overflow-x-auto">
              <table className="w-full text-[11px] font-mono-feature">
                <thead>
                  <tr className="border-b border-stone-300 text-stone-500">
                    <th className="text-left py-1.5 px-2">Age</th>
                    <th className="text-right py-1.5 px-2">Total inc</th>
                    <th className="text-right py-1.5 px-2">Salary</th>
                    <th className="text-right py-1.5 px-2">Dividends</th>
                    <th className="text-right py-1.5 px-2">Options</th>
                    <th className="text-right py-1.5 px-2">Post-Ret</th>
                    <th className="text-right py-1.5 px-2">CPF LIFE</th>
                    <th className="text-right py-1.5 px-2">Passive</th>
                    <th className="text-right py-1.5 px-2">FI %</th>
                    <th className="text-right py-1.5 px-2">Total exp</th>
                    <th className="text-right py-1.5 px-2">Living</th>
                    <th className="text-right py-1.5 px-2">Healthcare</th>
                    <th className="text-right py-1.5 px-2">Education</th>
                    <th className="text-right py-1.5 px-2">Lumpy</th>
                    <th className="text-right py-1.5 px-2">Mortgage exp</th>
                    <th className="text-right py-1.5 px-2">Tax</th>
                    <th className="text-right py-1.5 px-2">Saved / Drawn</th>
                    <th className="text-right py-1.5 px-2">CPF total</th>
                    <th className="text-right py-1.5 px-2">SRS</th>
                    <th className="text-right py-1.5 px-2">Div bucket</th>
                    <th className="text-right py-1.5 px-2">Growth bucket</th>
                    <th className="text-right py-1.5 px-2">Property</th>
                    <th className="text-right py-1.5 px-2">Mortgage bal</th>
                    <th className="text-right py-1.5 px-2">Net worth</th>
                  </tr>
                </thead>
                <tbody>
                  {deterministic.map((d, i) => {
                    const fiRatio = d.totalExpense > 0 ? d.passiveIncome / d.totalExpense : 0;
                    const fiColor = fiRatio >= 1 ? "#2d5d5e" : fiRatio >= 0.5 ? "#b8651f" : "#a3392f";
                    return (
                    <tr key={i} className={`border-b border-stone-100 ${d.age === config.retirementAge ? "bg-amber-50/40" : ""} ${fiYear && d.age === fiYear.age ? "bg-teal-50/40" : ""}`}>
                      <td className="py-1 px-2">
                        {d.age}
                        {d.age === config.retirementAge && <span className="ml-1 text-[9px] text-amber-700 uppercase">retire</span>}
                        {fiYear && d.age === fiYear.age && <span className="ml-1 text-[9px] uppercase" style={{ color: "#2d5d5e" }}>FI</span>}
                      </td>
                      <td className="text-right py-1 px-2">{fmtSGD(transformValue(d.totalIncome, d.year), { short: true })}</td>
                      <td className="text-right py-1 px-2 text-stone-500">{d.netSalary > 0 ? fmtSGD(transformValue(d.netSalary, d.year), { short: true }) : "—"}</td>
                      <td className="text-right py-1 px-2 text-stone-500">{fmtSGD(transformValue(d.dividends, d.year), { short: true })}</td>
                      <td className="text-right py-1 px-2 text-stone-500">{fmtSGD(transformValue(d.options, d.year), { short: true })}</td>
                      <td className="text-right py-1 px-2 text-stone-500">{d.postRet > 0 ? fmtSGD(transformValue(d.postRet, d.year), { short: true }) : "—"}</td>
                      <td className="text-right py-1 px-2 text-stone-500">{d.cpfLife > 0 ? fmtSGD(transformValue(d.cpfLife, d.year), { short: true }) : "—"}</td>
                      <td className="text-right py-1 px-2 text-stone-500">{fmtSGD(transformValue(d.passiveIncome, d.year), { short: true })}</td>
                      <td className="text-right py-1 px-2 font-medium" style={{ color: fiColor }}>{(fiRatio * 100).toFixed(0)}%</td>
                      <td className="text-right py-1 px-2">{fmtSGD(transformValue(d.totalExpense, d.year), { short: true })}</td>
                      <td className="text-right py-1 px-2 text-stone-500">{fmtSGD(transformValue(d.livingExpense, d.year), { short: true })}</td>
                      <td className="text-right py-1 px-2 text-stone-500">{fmtSGD(transformValue(d.healthcareExpense, d.year), { short: true })}</td>
                      <td className="text-right py-1 px-2 text-stone-500">{d.educationExpense > 0 ? fmtSGD(transformValue(d.educationExpense, d.year), { short: true }) : "—"}</td>
                      <td className="text-right py-1 px-2 text-stone-500">{d.lumpyExpense > 0 ? fmtSGD(transformValue(d.lumpyExpense, d.year), { short: true }) : "—"}</td>
                      <td className="text-right py-1 px-2">{fmtSGD(transformValue(d.mortgageExpense, d.year), { short: true })}</td>
                      <td className="text-right py-1 px-2">{fmtSGD(transformValue(d.tax, d.year), { short: true })}</td>
                      <td className="text-right py-1 px-2 font-medium" style={{ color: d.netCashFlow >= 0 ? "#2d5d5e" : "#b8651f" }}>
                        {d.netCashFlow >= 0 ? "+" : ""}{fmtSGD(transformValue(d.netCashFlow, d.year), { short: true })}
                      </td>
                      <td className="text-right py-1 px-2">{fmtSGD(transformValue(d.oa + d.sa + d.ma + d.ra, d.year), { short: true })}</td>
                      <td className="text-right py-1 px-2">{fmtSGD(transformValue(d.srs, d.year), { short: true })}</td>
                      <td className="text-right py-1 px-2">{fmtSGD(transformValue(d.dividendInvested, d.year), { short: true })}</td>
                      <td className="text-right py-1 px-2">{fmtSGD(transformValue(d.growthInvested, d.year), { short: true })}</td>
                      <td className="text-right py-1 px-2">{fmtSGD(transformValue(d.property, d.year), { short: true })}</td>
                      <td className="text-right py-1 px-2">{fmtSGD(transformValue(d.mortgage, d.year), { short: true })}</td>
                      <td className="text-right py-1 px-2 font-medium">{fmtSGD(transformValue(d.totalNetWorth, d.year), { short: true })}</td>
                    </tr>
                    );
                  })}
                </tbody>
              </table>
              </div>
            </div>
          </details>

          <div className="bg-stone-100/60 border border-stone-200 rounded-sm p-5">
            <div className="flex gap-3">
              <Info size={14} className="text-stone-500 flex-shrink-0 mt-0.5" />
              <div className="text-[11px] text-stone-600 leading-relaxed space-y-2">
                <p><strong className="text-stone-900">Assumptions.</strong> CPF rates, BHS, FRS, and tax brackets are 2026 approximations — verify against the latest CPF Board & IRAS figures. CPF LIFE payouts estimated (Standard ≈ 6.8% of RA at 65, Basic ≈ 5%, Escalating ≈ 5.5% growing 2%/yr).</p>
                <p>Mortgage paid from CPF OA first, then cash. Dividends assumed SG-sourced & tax-exempt. Spouse CPF lumped with yours in display. Returns apply to capital gains only (dividends entered separately). This tool projects — it does not advise.</p>
              </div>
            </div>
          </div>
        </main>
      </div>
    </div>
  );
}

function FinancialPlannerInner() {
  return <ErrorBoundary><App /></ErrorBoundary>;
}

export default function FinancialPlanner() {
  const [mounted, setMounted] = useState(false);
  useEffect(() => setMounted(true), []);
  if (!mounted) return null;
  return <FinancialPlannerInner />;
}
