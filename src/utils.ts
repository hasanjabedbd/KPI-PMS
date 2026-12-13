import { FAKE_EMAIL_DOMAIN } from "./firebase";

export interface KpiItem {
  id: string;
  title: string;
  target: number;
  current: number;
  unit: string;
  frequency?: string;
  weight: number;
  lowerIsBetter?: boolean;
  deadline?: string;
  effectiveMonth?: string; // YYYY-MM (e.g. "2026-10")
  autoCarryForward?: boolean; // default true unless explicitly set to false
  sourceKpiId?: string; // lineage root ID across carried-forward periods
  aggregation?: "sum" | "average"; // default: "average" for "%" unit, else "sum"
}

export interface ResolvedKpiItem extends KpiItem {
  _isCarriedForward?: boolean;
  _carriedFromMonth?: string;
}

export interface KraObjective {
  id: string;
  text: string;
}

export interface KraItem {
  id: string;
  title: string;
  objectives: KraObjective[];
}

export interface CompetencyItem {
  id: string;
  title: string;
  rating: number; // 1 to 5 scale (Supervisor / HR rating: 1=20%, 2=40%, 3=60%, 4=80%, 5=100%)
  selfRating?: number; // 1 to 5 scale (Employee self-assessment rating)
  weight: number; // default 1 (equal weight) or custom weight
  note?: string;
  effectiveMonth?: string; // YYYY-MM (e.g. "2026-10")
}

export type AppraisalWorkflowStatus = "draft" | "self_submitted" | "manager_reviewed" | "hr_approved";

export const APPRAISAL_WORKFLOW_LABELS: Record<
  AppraisalWorkflowStatus,
  { label: string; color: string; bg: string }
> = {
  draft: { label: "Draft / In Progress", color: "#605e5c", bg: "#f3f2f1" },
  self_submitted: { label: "Self-Appraisal Submitted", color: "#0078d4", bg: "#eff6fc" },
  manager_reviewed: { label: "Manager Evaluated", color: "#038387", bg: "#e6f4f1" },
  hr_approved: { label: "HR Approved & Finalized", color: "#107c10", bg: "#dff6dd" },
};

export const APPRAISAL_RECOMMENDATIONS: string[] = [
  "Pending Decision",
  "Increment & Promotion (Top Star)",
  "Standard Annual/Cycle Increment",
  "Performance Bonus / Incentive",
  "Coaching & Skill Development",
  "PIP (Performance Improvement Plan)",
];

export interface QualitativeAssessment {
  quantWeight: number; // default 80
  qualWeight: number;  // default 20
  mode: "competencies" | "direct";
  directScorePct: number; // 0 to 100
  competencies: CompetencyItem[];
  strengths?: string;
  improvements?: string;
  evaluatedBy?: string;
  evaluatedAt?: string;
  effectiveMonth?: string; // YYYY-MM (e.g. "2026-10")
  workflowStatus?: AppraisalWorkflowStatus;
  recommendation?: string;
  selfAppraisalNote?: string;
  selfSubmittedAt?: string;
  employeeAcknowledged?: boolean;
  acknowledgedAt?: string;
}

export interface WorkReportEvaluation {
  score: number; // Marks awarded out of maxPoints (80 - kpiMaxPoints)
  maxPoints?: number;
  effectiveMonth: string; // YYYY-MM (e.g. "2026-10")
  remarks?: string;
  evaluatedBy?: string;
  evaluatedAt?: string;
}

export interface UserProfile {
  _uid?: string;
  userId: string;
  name: string;
  role: "hr" | "manager" | "dept_head" | "employee";
  dept: string;
  employeeCode?: string;
  title?: string;
  factory?: string;
  managerUserId?: string;
  appraisalCycle?: string;
  purpose?: string;
  kras?: KraItem[];
  kpis?: KpiItem[];
  qualitative?: QualitativeAssessment;
  qualitativeByMonth?: Record<string, QualitativeAssessment>;
  workReportEval?: WorkReportEvaluation;
  workReportEvalByMonth?: Record<string, WorkReportEvaluation>;
  lastUpdate?: string;
  createdAt?: string;
  authSecret?: string;
  passwordUpdatedAt?: string;
  resetRequestedAt?: string;
}

export interface WorkLogEntry {
  kpiId: string;
  kpiTitle: string;
  unit: string;
  quantity: number;
  notes: string;
}

export interface WorkLogDoc {
  _docId?: string;
  _allDocIds?: string[];
  userId: string;
  userUid: string;
  userName: string;
  dept: string;
  date: string;      // Work Date (selected by employee)
  logDate?: string;  // Log Date (auto-assigned by system on submission)
  entries: WorkLogEntry[];
  otherTasks?: string; // Summary of non-KPI / general daily activities
  submittedAt: string;
}

export interface WorkLogDisplayRow {
  isOther: boolean;
  kpiId?: string;
  entryIdx?: number;
  kpiTitle: string;
  quantity: number;
  unit: string;
  notes: string;
}

export function getWorkLogDisplayRows(log: WorkLogDoc): WorkLogDisplayRow[] {
  const rows: WorkLogDisplayRow[] = (log.entries || []).map((e, idx) => ({
    isOther: false,
    kpiId: e.kpiId,
    entryIdx: idx,
    kpiTitle: e.kpiTitle,
    quantity: Number(e.quantity) || 0,
    unit: e.unit || "",
    notes: e.notes || "",
  }));
  const otherText = (log.otherTasks || "").trim();
  if (otherText) {
    rows.push({
      isOther: true,
      kpiTitle: "Additional / Non-KPI Work",
      quantity: 0,
      unit: "",
      notes: otherText,
    });
  }
  return rows;
}

export function getLogDate(log: WorkLogDoc): string {
  if (log.logDate) return log.logDate;
  if (log.submittedAt && log.submittedAt.length >= 10) return log.submittedAt.slice(0, 10);
  return log.date;
}

export interface SystemSettings {
  kpiUnits: string[];
  offices: string[];
  cycles: string[];
  frequencies: string[];
  competencies: string[];
  defaultQuantWeight: number;
}

export const RATING_SCALE: Record<number, { label: string; shortLabel: string; pct: number; color: string }> = {
  1: { label: "1 — Unsatisfactory (20%)", shortLabel: "Unsatisfactory", pct: 20, color: "#a4262c" },
  2: { label: "2 — Developing (40%)", shortLabel: "Developing", pct: 40, color: "#ca5010" },
  3: { label: "3 — Meets Expectations (60%)", shortLabel: "Meets Expectations", pct: 60, color: "#0078d4" },
  4: { label: "4 — Exceeds Expectations (80%)", shortLabel: "Exceeds Expectations", pct: 80, color: "#038387" },
  5: { label: "5 — Role Model / Exceptional (100%)", shortLabel: "Role Model", pct: 100, color: "#107c10" },
};

export interface PerformanceStatus {
  label: string;
  color: string;
  bg: string;
}

export function getPerformanceBand(score: number): PerformanceStatus {
  if (score >= 80) {
    return { label: "Excellent", color: "#107c10", bg: "#dff6dd" };
  }
  if (score >= 50) {
    return { label: "Good", color: "#0078d4", bg: "#eff6fc" };
  }
  return { label: "Needs Improvement", color: "#a4262c", bg: "#fed9cc" };
}

export interface AppraisalBreakdown {
  quantWeight: number;
  qualWeight: number;
  quantRawPct: number;
  qualRawPct: number;
  quantPoints: number;
  qualPoints: number;
  totalScore: number;
  band: PerformanceStatus;
  isQualEvaluated: boolean;
  mode: "competencies" | "direct";
  effectiveMonth?: string;
  // Segment A breakdown: KPI marks (up to 80) + Work Report Evaluation gap (80 - kpiMaxPoints)
  totalKpiWeight: number;
  kpiMaxPoints: number;
  kpiPoints: number;
  kpiRawPct: number;
  workReportMaxPoints: number;
  workReportPoints: number;
  isWorkReportEvaluated: boolean;
  workReportRemarks?: string;
  workReportEvaluatedBy?: string;
  workReportEvaluatedAt?: string;
}

export function getEmployeeWorkReportEval(
  u: UserProfile,
  targetMonth?: string
): WorkReportEvaluation | undefined {
  const isMonthFiltered = Boolean(targetMonth && targetMonth !== "ALL" && targetMonth !== "all");
  if (isMonthFiltered && targetMonth) {
    if (u.workReportEvalByMonth?.[targetMonth]) {
      return u.workReportEvalByMonth[targetMonth];
    }
    if (
      u.workReportEval &&
      (!u.workReportEval.effectiveMonth || u.workReportEval.effectiveMonth === targetMonth)
    ) {
      return u.workReportEval;
    }
    return undefined;
  }
  if (u.workReportEval) return u.workReportEval;
  if (u.workReportEvalByMonth) {
    const keys = Object.keys(u.workReportEvalByMonth).sort();
    if (keys.length > 0) return u.workReportEvalByMonth[keys[keys.length - 1]];
  }
  return undefined;
}

export function getKpiAggregationMode(
  k: Pick<KpiItem, "unit" | "aggregation">
): "sum" | "average" {
  if (k.aggregation === "average") {
    return "average";
  }
  return "sum";
}

export function getKpiPeriodKey(monthStr: string, frequency?: string): string {
  const m = (monthStr || today().slice(0, 7)).slice(0, 7);
  const freq = (frequency || "Monthly").trim().toLowerCase();
  if (freq.includes("year") || freq.includes("annual")) {
    return m.slice(0, 4); // e.g. "2026"
  }
  if (freq.includes("quarter")) {
    const monthNum = Number(m.slice(5, 7)) || 1;
    const q = Math.floor((monthNum - 1) / 3) + 1;
    return `${m.slice(0, 4)}-Q${q}`; // e.g. "2026-Q4"
  }
  return m; // Daily / Weekly / Monthly reset per calendar month YYYY-MM
}

export function doesKpiCoverMonth(k: KpiItem, targetMonth?: string): boolean {
  if (!targetMonth || targetMonth === "ALL" || targetMonth === "all") return true;
  if (!k.effectiveMonth) return true;
  return getKpiPeriodKey(k.effectiveMonth, k.frequency) === getKpiPeriodKey(targetMonth, k.frequency);
}

export function doesDateBelongToKpiPeriod(dateStr: string, k: KpiItem): boolean {
  if (!dateStr || dateStr.length < 7) return false;
  if (!k.effectiveMonth) return true;
  return doesKpiCoverMonth(k, dateStr.slice(0, 7));
}

export function stripVirtualKpiFields(k: ResolvedKpiItem): KpiItem {
  const clean: KpiItem = {
    id: k.id,
    title: k.title,
    target: Number(k.target) || 1,
    current: Number(k.current) || 0,
    unit: k.unit || "%",
    weight: Number(k.weight) || 0,
    ...(k.frequency ? { frequency: k.frequency } : {}),
    ...(typeof k.lowerIsBetter === "boolean" ? { lowerIsBetter: k.lowerIsBetter } : {}),
    ...(k.deadline ? { deadline: normalizeDateString(k.deadline) } : {}),
    ...(k.effectiveMonth ? { effectiveMonth: normalizeMonthString(k.effectiveMonth) || k.effectiveMonth } : {}),
    ...(typeof k.autoCarryForward === "boolean" ? { autoCarryForward: k.autoCarryForward } : {}),
    ...(k.sourceKpiId ? { sourceKpiId: k.sourceKpiId } : {}),
    ...(k.aggregation ? { aggregation: k.aggregation } : {}),
  };
  return clean;
}

export function getEffectiveKpisForMonth(
  kpis: KpiItem[] | undefined,
  targetMonth?: string
): ResolvedKpiItem[] {
  const list = kpis || [];
  if (!targetMonth || targetMonth === "ALL" || targetMonth === "all") {
    return list;
  }

  const directMatches: ResolvedKpiItem[] = list.filter((k) => doesKpiCoverMonth(k, targetMonth));

  const coveredLineages = new Set<string>();
  const coveredTitles = new Set<string>();
  directMatches.forEach((k) => {
    coveredLineages.add(k.sourceKpiId || k.id);
    const normTitle = (k.title || "").trim().toLowerCase();
    if (normTitle) coveredTitles.add(normTitle);
  });

  // Group earlier KPIs by lineage (sourceKpiId or normalized title) and keep the latest earlier period
  const latestByLineage = new Map<string, KpiItem>();
  list.forEach((k) => {
    if (!k.effectiveMonth) return;
    if (k.effectiveMonth >= targetMonth) return;
    if (doesKpiCoverMonth(k, targetMonth)) return;
    const lineageKey = k.sourceKpiId || (k.title || "").trim().toLowerCase() || k.id;
    const existing = latestByLineage.get(lineageKey);
    if (!existing || (k.effectiveMonth || "") > (existing.effectiveMonth || "")) {
      latestByLineage.set(lineageKey, k);
    }
  });

  const carriedMatches: ResolvedKpiItem[] = [];
  latestByLineage.forEach((prev) => {
    if (prev.autoCarryForward === false) return;
    const rootId = prev.sourceKpiId || prev.id;
    const normTitle = (prev.title || "").trim().toLowerCase();
    if (coveredLineages.has(rootId) || (normTitle && coveredTitles.has(normTitle))) {
      return;
    }
    const periodKey = getKpiPeriodKey(targetMonth, prev.frequency);
    const carried: ResolvedKpiItem = {
      ...prev,
      id: `cf_${rootId}_${periodKey}`,
      sourceKpiId: rootId,
      effectiveMonth: targetMonth,
      current: 0,
      autoCarryForward: true,
      _isCarriedForward: true,
      _carriedFromMonth: prev.effectiveMonth,
    };
    delete carried.deadline;
    carriedMatches.push(carried);
    coveredLineages.add(rootId);
    if (normTitle) coveredTitles.add(normTitle);
  });

  return [...directMatches, ...carriedMatches];
}

export function filterKpisByEffectiveMonth(kpis: KpiItem[] | undefined, targetMonth?: string): ResolvedKpiItem[] {
  return getEffectiveKpisForMonth(kpis, targetMonth);
}

/**
 * Reconciles an employee's KPIs against their actual worklogs:
 * 1. Auto-materializes carried-forward KPIs for any month that already has matching worklog entries
 *    (e.g. December worklogs submitted against older November KPI IDs before carry-forward was added).
 * 2. Recalculates each period-scoped KPI's `current` strictly from worklog entries within that KPI's period
 *    (so November only counts November logs, December only counts December logs).
 * 3. Preserves manual KPI `current` values when a KPI has zero matching worklogs (unless explicitly forced via forceRecalcKpiIds).
 */
export function reconcileKpisWithWorkLogs(
  existingKpis: KpiItem[] | undefined,
  logs: WorkLogDoc[],
  forceRecalcKpiIds?: Set<string>
): { kpis: KpiItem[]; changed: boolean } {
  const baseList = existingKpis || [];
  if (baseList.length === 0) {
    return { kpis: [], changed: false };
  }
  const working: KpiItem[] = baseList.map((k) => ({ ...k }));
  let changed = false;

  // Collect all months present in worklogs (chronologically)
  const logMonths = Array.from(
    new Set(
      (logs || [])
        .filter((l) => l.date && l.date.length >= 7 && (l.entries || []).some((e) => Number(e.quantity) > 0))
        .map((l) => l.date.slice(0, 7))
    )
  ).sort();

  const entryMatchesKpi = (e: WorkLogEntry, k: KpiItem, periodKpis: KpiItem[]): boolean => {
    if (e.kpiId && e.kpiId === k.id) return true;
    const hasExactIdOwnerInPeriod = Boolean(e.kpiId && periodKpis.some((pk) => pk.id === e.kpiId));
    if (hasExactIdOwnerInPeriod) return false;
    if (k.sourceKpiId && e.kpiId && e.kpiId === k.sourceKpiId) return true;
    const normEntryTitle = (e.kpiTitle || "").trim().toLowerCase();
    const normKpiTitle = (k.title || "").trim().toLowerCase();
    if (normEntryTitle && normKpiTitle && normEntryTitle === normKpiTitle) return true;
    return false;
  };

  // Phase 1: Auto-materialize carried-forward KPIs for any month that already has matching worklog entries
  logMonths.forEach((monthStr) => {
    const monthLogs = (logs || []).filter((l) => l.date && l.date.startsWith(monthStr));
    const resolved = getEffectiveKpisForMonth(working, monthStr);
    const existingIds = new Set(working.map((k) => k.id));

    resolved.forEach((rk) => {
      if (!rk._isCarriedForward || existingIds.has(rk.id)) return;
      const hasMatchingLog = monthLogs.some((lg) =>
        (lg.entries || []).some((e) => Number(e.quantity) > 0 && entryMatchesKpi(e, rk, resolved))
      );
      if (hasMatchingLog) {
        working.push(stripVirtualKpiFields(rk));
        existingIds.add(rk.id);
        changed = true;
      }
    });
  });

  // Phase 2: Recalculate `current` strictly from entries within each KPI's active period
  const nextKpis = working.map((k) => {
    const periodPeers = k.effectiveMonth
      ? working.filter((other) => doesKpiCoverMonth(other, k.effectiveMonth))
      : working;

    const matchedValues: number[] = [];
    (logs || []).forEach((lg) => {
      if (!doesDateBelongToKpiPeriod(lg.date, k)) return;
      (lg.entries || []).forEach((e) => {
        const qty = Number(e.quantity) || 0;
        if (qty > 0 && entryMatchesKpi(e, k, periodPeers)) {
          matchedValues.push(qty);
        }
      });
    });

    if (matchedValues.length === 0) {
      if (forceRecalcKpiIds?.has(k.id) && Number(k.current || 0) !== 0) {
        changed = true;
        return { ...k, current: 0 };
      }
      return k;
    }

    const mode = getKpiAggregationMode(k);
    const sum = matchedValues.reduce((s, v) => s + v, 0);
    const computedCurrent =
      mode === "average"
        ? Number((sum / matchedValues.length).toFixed(1))
        : Number(sum.toFixed(2));

    if (Math.abs(computedCurrent - Number(k.current || 0)) > 0.001) {
      changed = true;
      return { ...k, current: computedCurrent };
    }
    return k;
  });

  return { kpis: nextKpis, changed };
}

export function computeQualitativeRawPct(qual?: QualitativeAssessment, targetMonth?: string): number {
  if (!qual) return 0;
  const isMonthFiltered = Boolean(targetMonth && targetMonth !== "ALL" && targetMonth !== "all");
  if (qual.mode === "direct") {
    if (isMonthFiltered && qual.effectiveMonth && qual.effectiveMonth !== targetMonth) {
      return 0;
    }
    return Math.max(0, Math.min(100, Math.round(Number(qual.directScorePct) || 0)));
  }
  const allComps = qual.competencies || [];
  const comps = isMonthFiltered
    ? allComps.filter((c) => !c.effectiveMonth || c.effectiveMonth === targetMonth)
    : allComps;
  if (comps.length === 0) return 0;
  const totalWeight = comps.reduce((s, c) => s + (Number(c.weight) || 1), 0) || 1;
  const weightedSum = comps.reduce((s, c) => {
    const rating = Math.max(1, Math.min(5, Number(c.rating) || 3));
    const pct = (rating / 5) * 100;
    return s + pct * (Number(c.weight) || 1);
  }, 0);
  return Math.round(weightedSum / totalWeight);
}

export interface SelfAssessmentStats {
  mode: "competencies" | "direct";
  selfRawPct: number;
  ratedCount: number;
  totalCount: number;
}

export function computeSelfAssessmentStats(
  qual?: QualitativeAssessment,
  targetMonth?: string
): SelfAssessmentStats {
  const mode: "competencies" | "direct" = qual?.mode === "competencies" ? "competencies" : "direct";
  if (!qual || mode !== "competencies") {
    return { mode, selfRawPct: 0, ratedCount: 0, totalCount: 0 };
  }
  const isMonthFiltered = Boolean(targetMonth && targetMonth !== "ALL" && targetMonth !== "all");
  const allComps = qual.competencies || [];
  const comps = isMonthFiltered
    ? allComps.filter((c) => !c.effectiveMonth || c.effectiveMonth === targetMonth)
    : allComps;
  const totalCount = comps.length;
  const ratedComps = comps.filter(
    (c) => typeof c.selfRating === "number" && c.selfRating >= 1 && c.selfRating <= 5
  );
  const ratedCount = ratedComps.length;
  if (ratedCount === 0) {
    return { mode, selfRawPct: 0, ratedCount: 0, totalCount };
  }
  const totalWeight = ratedComps.reduce((s, c) => s + (Number(c.weight) || 1), 0) || 1;
  const weightedSum = ratedComps.reduce((s, c) => {
    const r = Math.max(1, Math.min(5, Number(c.selfRating) || 3));
    const pct = (r / 5) * 100;
    return s + pct * (Number(c.weight) || 1);
  }, 0);
  return {
    mode,
    selfRawPct: Math.round(weightedSum / totalWeight),
    ratedCount,
    totalCount,
  };
}

export function computeAppraisalBreakdown(u: UserProfile, targetMonth?: string): AppraisalBreakdown {
  const quantWeight = 80;
  const qualWeight = 20;
  const isMonthFiltered = Boolean(targetMonth && targetMonth !== "ALL" && targetMonth !== "all");

  const activeKpis = filterKpisByEffectiveMonth(u.kpis, targetMonth);
  const activeQual =
    isMonthFiltered && targetMonth
      ? u.qualitativeByMonth?.[targetMonth] ||
        (u.qualitative && (!u.qualitative.effectiveMonth || u.qualitative.effectiveMonth === targetMonth)
          ? u.qualitative
          : undefined)
      : u.qualitative;

  const totalKpiWeight = Number(
    activeKpis.reduce((s, k) => s + (Number(k.weight) || 0), 0).toFixed(1)
  );
  const kpiMaxPoints = Math.min(quantWeight, totalKpiWeight);
  const workReportMaxPoints = Math.max(0, Number((quantWeight - kpiMaxPoints).toFixed(1)));

  const rawWeightedSum = activeKpis.reduce(
    (s, k) => s + kpiPercent(k) * (Number(k.weight) || 0),
    0
  );
  const kpiRawPct = totalKpiWeight > 0 ? Math.round(rawWeightedSum / totalKpiWeight) : 0;
  const kpiPoints =
    totalKpiWeight > 0
      ? Number((((rawWeightedSum / totalKpiWeight) * kpiMaxPoints) / 100).toFixed(1))
      : 0;

  const activeWorkReportEval = getEmployeeWorkReportEval(u, targetMonth);
  const isWorkReportEvaluated = Boolean(
    workReportMaxPoints > 0 &&
      activeWorkReportEval &&
      typeof activeWorkReportEval.score === "number" &&
      !Number.isNaN(activeWorkReportEval.score)
  );
  const workReportPoints = isWorkReportEvaluated
    ? Number(
        Math.max(0, Math.min(workReportMaxPoints, Number(activeWorkReportEval!.score) || 0)).toFixed(1)
      )
    : 0;

  const quantPoints = Number((kpiPoints + workReportPoints).toFixed(1));
  const quantRawPct = Math.round((quantPoints / quantWeight) * 100);

  const qualRawPct = computeQualitativeRawPct(activeQual, targetMonth);
  const qualPoints = Number(((qualRawPct * qualWeight) / 100).toFixed(1));
  const totalScore = Math.round(quantPoints + qualPoints);

  const activeComps = activeQual?.competencies
    ? isMonthFiltered
      ? activeQual.competencies.filter((c) => !c.effectiveMonth || c.effectiveMonth === targetMonth)
      : activeQual.competencies
    : [];

  const isQualEvaluated = Boolean(
    activeQual &&
      ((activeQual.mode === "competencies" && activeComps.length > 0) ||
        (activeQual.mode === "direct" &&
          (!isMonthFiltered || !activeQual.effectiveMonth || activeQual.effectiveMonth === targetMonth) &&
          Number(activeQual.directScorePct) > 0))
  );

  return {
    quantWeight,
    qualWeight,
    quantRawPct,
    qualRawPct,
    quantPoints,
    qualPoints,
    totalScore,
    band: getPerformanceBand(totalScore),
    isQualEvaluated,
    mode: activeQual?.mode || "direct",
    effectiveMonth: targetMonth || activeQual?.effectiveMonth || activeWorkReportEval?.effectiveMonth,
    totalKpiWeight,
    kpiMaxPoints,
    kpiPoints,
    kpiRawPct,
    workReportMaxPoints,
    workReportPoints,
    isWorkReportEvaluated,
    workReportRemarks: activeWorkReportEval?.remarks,
    workReportEvaluatedBy: activeWorkReportEval?.evaluatedBy,
    workReportEvaluatedAt: activeWorkReportEval?.evaluatedAt,
  };
}

export function isMonthFinalized(u?: UserProfile | null, targetMonth?: string): boolean {
  if (!u || !targetMonth || targetMonth === "ALL" || targetMonth === "all") return false;
  const monthQual = u.qualitativeByMonth?.[targetMonth];
  if (monthQual && monthQual.workflowStatus === "hr_approved") return true;
  if (
    u.qualitative &&
    u.qualitative.effectiveMonth === targetMonth &&
    u.qualitative.workflowStatus === "hr_approved"
  ) {
    return true;
  }
  return false;
}

export function isMonthLockedForRole(
  u?: UserProfile | null,
  targetMonth?: string,
  viewerRole?: string
): boolean {
  if (viewerRole === "hr") return false;
  return isMonthFinalized(u, targetMonth);
}

export const MONTH_SHORT_NAMES = [
  "Jan",
  "Feb",
  "Mar",
  "Apr",
  "May",
  "Jun",
  "Jul",
  "Aug",
  "Sep",
  "Oct",
  "Nov",
  "Dec",
];

export interface YearlyMonthRow {
  monthKey: string; // e.g. "2026-01"
  monthLabel: string; // e.g. "Jan 2026"
  hasEvaluation: boolean;
  isEvaluated: boolean;
  kpiCount: number;
  quantPoints: number;
  quantRawPct: number;
  kpiPoints: number;
  kpiMaxPoints: number;
  kpiRawPct: number;
  workReportPoints: number;
  workReportMaxPoints: number;
  isWorkReportEvaluated: boolean;
  qualPoints: number;
  qualRawPct: number;
  selfQualRawPct: number;
  selfRatedCount: number;
  totalCompCount: number;
  hasSelfNote: boolean;
  totalScore: number;
  band: PerformanceStatus;
  workflowStatus: AppraisalWorkflowStatus;
  recommendation: string;
  isLocked: boolean;
  isFinalized: boolean;
}

export interface YearlyAppraisalSummary {
  year: string;
  evaluatedMonthsCount: number;
  finalizedMonthsCount: number;
  latestRecommendation: string;
  avgQuantPoints: number;
  avgQualPoints: number;
  avgQuantRawPct: number;
  avgKpiPoints: number;
  avgKpiMaxPoints: number;
  avgKpiRawPct: number;
  avgWorkReportPoints: number;
  avgWorkReportMaxPoints: number;
  avgQualRawPct: number;
  avgSelfQualRawPct: number;
  avgTotalScore: number;
  band: PerformanceStatus;
  months: YearlyMonthRow[];
}

export function computeYearlyAppraisalSummary(u: UserProfile, yearStr?: string): YearlyAppraisalSummary {
  const year = (yearStr || today().slice(0, 4)).slice(0, 4);
  const allKpis = u.kpis || [];
  const months: YearlyMonthRow[] = [];

  const currentMonthKey = today().slice(0, 7);

  for (let m = 1; m <= 12; m++) {
    const mm = m < 10 ? `0${m}` : `${m}`;
    const monthKey = `${year}-${mm}`;
    const monthLabel = `${MONTH_SHORT_NAMES[m - 1]} ${year}`;

    const directCoveringKpis = allKpis.filter(
      (k) => Boolean(k.effectiveMonth) && doesKpiCoverMonth(k, monthKey)
    );
    const effectiveKpisForThisMonth = getEffectiveKpisForMonth(allKpis, monthKey);
    const ongoingKpis = allKpis.filter((k) => !k.effectiveMonth);
    const qualForMonth =
      u.qualitativeByMonth?.[monthKey] ||
      (u.qualitative && (!u.qualitative.effectiveMonth || u.qualitative.effectiveMonth === monthKey)
        ? u.qualitative
        : undefined);
    const wrEvalForMonth =
      u.workReportEvalByMonth?.[monthKey] ||
      (u.workReportEval?.effectiveMonth === monthKey ? u.workReportEval : undefined);

    const hasQualActivity = Boolean(
      qualForMonth &&
        ((qualForMonth.mode === "competencies" &&
          (qualForMonth.competencies || []).some(
            (c) => !c.effectiveMonth || c.effectiveMonth === monthKey
          )) ||
          (qualForMonth.mode === "direct" && Number(qualForMonth.directScorePct) > 0) ||
          Boolean(qualForMonth.selfAppraisalNote?.trim()) ||
          qualForMonth.workflowStatus === "hr_approved" ||
          qualForMonth.workflowStatus === "manager_reviewed" ||
          qualForMonth.workflowStatus === "self_submitted")
    );
    const hasWorkReportEval = Boolean(
      wrEvalForMonth &&
        typeof wrEvalForMonth.score === "number" &&
        !Number.isNaN(wrEvalForMonth.score)
    );

    const hasActiveCarriedMonth =
      monthKey <= currentMonthKey && effectiveKpisForThisMonth.some((k) => Boolean(k.effectiveMonth));

    const hasMonthData =
      directCoveringKpis.length > 0 || hasActiveCarriedMonth || hasQualActivity || hasWorkReportEval;

    const br = computeAppraisalBreakdown(u, monthKey);
    const selfStats = computeSelfAssessmentStats(qualForMonth, monthKey);
    const wfStatus: AppraisalWorkflowStatus = qualForMonth?.workflowStatus || "draft";
    const rec = qualForMonth?.recommendation || "Pending Decision";
    const finalized = isMonthFinalized(u, monthKey);

    months.push({
      monthKey,
      monthLabel,
      hasEvaluation: hasMonthData,
      isEvaluated: hasMonthData,
      kpiCount: effectiveKpisForThisMonth.length || (hasMonthData ? ongoingKpis.length : 0),
      quantPoints: hasMonthData ? br.quantPoints : 0,
      quantRawPct: hasMonthData ? br.quantRawPct : 0,
      kpiPoints: hasMonthData ? br.kpiPoints : 0,
      kpiMaxPoints: hasMonthData ? br.kpiMaxPoints : 0,
      kpiRawPct: hasMonthData ? br.kpiRawPct : 0,
      workReportPoints: hasMonthData ? br.workReportPoints : 0,
      workReportMaxPoints: hasMonthData ? br.workReportMaxPoints : 0,
      isWorkReportEvaluated: hasMonthData && br.isWorkReportEvaluated,
      qualPoints: hasMonthData ? br.qualPoints : 0,
      qualRawPct: hasMonthData ? br.qualRawPct : 0,
      selfQualRawPct: selfStats.selfRawPct,
      selfRatedCount: selfStats.ratedCount,
      totalCompCount: selfStats.totalCount,
      hasSelfNote: Boolean(qualForMonth?.selfAppraisalNote?.trim()),
      totalScore: hasMonthData ? br.totalScore : 0,
      band: getPerformanceBand(hasMonthData ? br.totalScore : 0),
      workflowStatus: wfStatus,
      recommendation: rec,
      isLocked: finalized,
      isFinalized: finalized,
    });
  }

  let evaluatedRows = months.filter((r) => r.hasEvaluation);

  if (evaluatedRows.length === 0 && (allKpis.length > 0 || u.qualitative || u.workReportEval)) {
    const fallbackBr = computeAppraisalBreakdown(u);
    const fallbackSelf = computeSelfAssessmentStats(u.qualitative);
    const defaultM = (
      u.qualitative?.effectiveMonth ||
      u.workReportEval?.effectiveMonth ||
      today().slice(0, 7)
    ).slice(5, 7);
    const idx = Math.max(0, Math.min(11, (Number(defaultM) || 1) - 1));
    const finalized = u.qualitative?.workflowStatus === "hr_approved";
    months[idx] = {
      ...months[idx],
      hasEvaluation: true,
      isEvaluated: true,
      kpiCount: allKpis.length,
      quantPoints: fallbackBr.quantPoints,
      quantRawPct: fallbackBr.quantRawPct,
      kpiPoints: fallbackBr.kpiPoints,
      kpiMaxPoints: fallbackBr.kpiMaxPoints,
      kpiRawPct: fallbackBr.kpiRawPct,
      workReportPoints: fallbackBr.workReportPoints,
      workReportMaxPoints: fallbackBr.workReportMaxPoints,
      isWorkReportEvaluated: fallbackBr.isWorkReportEvaluated,
      qualPoints: fallbackBr.qualPoints,
      qualRawPct: fallbackBr.qualRawPct,
      selfQualRawPct: fallbackSelf.selfRawPct,
      selfRatedCount: fallbackSelf.ratedCount,
      totalCompCount: fallbackSelf.totalCount,
      hasSelfNote: Boolean(u.qualitative?.selfAppraisalNote?.trim()),
      totalScore: fallbackBr.totalScore,
      band: fallbackBr.band,
      workflowStatus: u.qualitative?.workflowStatus || "draft",
      recommendation: u.qualitative?.recommendation || "Pending Decision",
      isLocked: finalized,
      isFinalized: finalized,
    };
    evaluatedRows = [months[idx]];
  }

  const count = evaluatedRows.length;
  const finalizedMonthsCount = months.filter((r) => r.isFinalized).length;
  const latestWithRec = [...evaluatedRows]
    .reverse()
    .find((r) => r.recommendation && r.recommendation !== "Pending Decision");
  const latestRecommendation =
    latestWithRec?.recommendation ||
    u.qualitative?.recommendation ||
    "Pending Decision";

  const avgQuantPoints =
    count > 0
      ? Number((evaluatedRows.reduce((s, r) => s + r.quantPoints, 0) / count).toFixed(1))
      : 0;
  const avgQualPoints =
    count > 0
      ? Number((evaluatedRows.reduce((s, r) => s + r.qualPoints, 0) / count).toFixed(1))
      : 0;
  const avgTotalScore = count > 0 ? Math.round(avgQuantPoints + avgQualPoints) : 0;
  const avgQuantRawPct = Math.round((avgQuantPoints / 80) * 100);
  const avgQualRawPct = Math.round((avgQualPoints / 20) * 100);

  const kpiRows = evaluatedRows.filter((r) => r.kpiMaxPoints > 0);
  const avgKpiPoints =
    kpiRows.length > 0
      ? Number((kpiRows.reduce((s, r) => s + r.kpiPoints, 0) / kpiRows.length).toFixed(1))
      : 0;
  const avgKpiMaxPoints =
    kpiRows.length > 0
      ? Number((kpiRows.reduce((s, r) => s + r.kpiMaxPoints, 0) / kpiRows.length).toFixed(1))
      : 0;
  const avgKpiRawPct =
    kpiRows.length > 0
      ? Math.round(kpiRows.reduce((s, r) => s + r.kpiRawPct, 0) / kpiRows.length)
      : 0;
  const avgWorkReportPoints =
    count > 0
      ? Number((evaluatedRows.reduce((s, r) => s + r.workReportPoints, 0) / count).toFixed(1))
      : 0;
  const avgWorkReportMaxPoints =
    count > 0
      ? Number((evaluatedRows.reduce((s, r) => s + r.workReportMaxPoints, 0) / count).toFixed(1))
      : 0;

  const selfRatedMonths = evaluatedRows.filter((r) => r.selfRatedCount > 0);
  const avgSelfQualRawPct =
    selfRatedMonths.length > 0
      ? Math.round(selfRatedMonths.reduce((s, r) => s + r.selfQualRawPct, 0) / selfRatedMonths.length)
      : 0;

  return {
    year,
    evaluatedMonthsCount: count,
    finalizedMonthsCount,
    latestRecommendation,
    avgQuantPoints,
    avgQualPoints,
    avgQuantRawPct,
    avgKpiPoints,
    avgKpiMaxPoints,
    avgKpiRawPct,
    avgWorkReportPoints,
    avgWorkReportMaxPoints,
    avgQualRawPct,
    avgSelfQualRawPct,
    avgTotalScore,
    band: getPerformanceBand(avgTotalScore),
    months,
  };
}

export function toFakeEmail(userId: string): string {
  return userId.trim().toLowerCase().replace(/\s+/g, "") + "@" + FAKE_EMAIL_DOMAIN;
}

export function today(): string {
  return new Date().toISOString().slice(0, 10);
}

export function escapeHtml(s: unknown): string {
  return (s || "")
    .toString()
    .replace(/[&<>"']/g, (c) => ({
      "&": "&amp;",
      "<": "&lt;",
      ">": "&gt;",
      '"': "&quot;",
      "'": "&#39;",
    }[c] || c));
}

export function kpiPercent(k: KpiItem): number {
  const target = Number(k.target) || 1;
  const current = Number(k.current) || 0;
  if (k.lowerIsBetter) {
    if (current <= 0) return 0;
    const raw = (target / current) * 100;
    return Math.max(0, Math.min(100, raw));
  }
  const raw = (current / target) * 100;
  return Math.max(0, Math.min(100, raw));
}

export function statusColor(pct: number): string {
  if (pct >= 80) return "#107c10";
  if (pct >= 50) return "#0078d4";
  return "#a4262c";
}

export function statusLabel(pct: number): string {
  if (pct >= 80) return "Excellent";
  if (pct >= 50) return "Good";
  return "Needs Improvement";
}

export function weightedScore(kpis?: KpiItem[]): number {
  if (!kpis || kpis.length === 0) return 0;
  const totalWeight = kpis.reduce((s, k) => s + Number(k.weight), 0) || 1;
  const weighted = kpis.reduce((s, k) => s + kpiPercent(k) * Number(k.weight), 0);
  return Math.round(weighted / totalWeight);
}

export function fmtVal(n: number | string, unit: string): string {
  const num = Number(n) || 0;
  if (unit === "BDT") return "৳" + num.toLocaleString("en-IN");
  return `${num}${unit === "%" ? "%" : " " + unit}`;
}

export interface DeadlineStatus {
  date: string;
  label: string;
  color: string;
  isOverdue: boolean;
  isDueSoon: boolean;
  isMet: boolean;
}

export function normalizeDateString(val: unknown): string {
  if (val === null || val === undefined || val === "") return "";
  if (val instanceof Date && !isNaN(val.getTime())) {
    return val.toISOString().slice(0, 10);
  }
  const str = String(val).trim();
  if (!str) return "";

  // Already ISO YYYY-MM-DD
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;

  // Excel serial date number (e.g. 46387 -> 2026-12-31)
  if (/^\d+(\.\d+)?$/.test(str)) {
    const num = Number(str);
    if (num >= 20000 && num <= 80000) {
      const utcMs = Date.UTC(1899, 11, 30) + Math.floor(num) * 86400000;
      const d = new Date(utcMs);
      if (!isNaN(d.getTime())) {
        return d.toISOString().slice(0, 10);
      }
    }
  }

  // YYYY/MM/DD or YYYY.MM.DD
  const ymdMatch = str.match(/^(\d{4})[/.](\d{1,2})[/.](\d{1,2})$/);
  if (ymdMatch) {
    const [, y, m, d] = ymdMatch;
    return `${y}-${m.padStart(2, "0")}-${d.padStart(2, "0")}`;
  }

  // DD/MM/YYYY or DD-MM-YYYY (common in BD/UK Excel exports)
  const dmyMatch = str.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$/);
  if (dmyMatch) {
    const first = Number(dmyMatch[1]);
    const second = Number(dmyMatch[2]);
    const year = dmyMatch[3];
    // If first > 12 it is definitely DD/MM/YYYY; if second > 12 it is MM/DD/YYYY; default DD/MM/YYYY
    const day = second > 12 ? second : first;
    const month = second > 12 ? first : second;
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      return `${year}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
    }
  }

  // Fallback parse for human-readable strings like "31 Dec 2026"
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime()) && parsed.getFullYear() >= 2000 && parsed.getFullYear() <= 2100) {
    const y = parsed.getFullYear();
    const m = String(parsed.getMonth() + 1).padStart(2, "0");
    const d = String(parsed.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }

  return str;
}

export function normalizeMonthString(val: unknown): string {
  if (val === null || val === undefined || val === "") return "";
  const str = String(val).trim();
  if (!str) return "";
  if (/^\d{4}-\d{2}$/.test(str)) return str;
  const fullDate = normalizeDateString(val);
  if (/^\d{4}-\d{2}-\d{2}$/.test(fullDate)) {
    return fullDate.slice(0, 7);
  }
  return "";
}

export function getDeadlineStatus(k: KpiItem): DeadlineStatus | null {
  const rawDate = normalizeDateString(k.deadline);
  if (!rawDate) return null;

  const pct = kpiPercent(k);
  if (pct >= 100) {
    return {
      date: rawDate,
      label: "Met",
      color: "#107c10",
      isOverdue: false,
      isDueSoon: false,
      isMet: true,
    };
  }

  const todayStr = today();
  const targetMs = new Date(rawDate + "T00:00:00").getTime();
  const todayMs = new Date(todayStr + "T00:00:00").getTime();
  if (isNaN(targetMs) || isNaN(todayMs)) {
    return {
      date: rawDate,
      label: rawDate,
      color: "#605e5c",
      isOverdue: false,
      isDueSoon: false,
      isMet: false,
    };
  }

  const diffDays = Math.round((targetMs - todayMs) / (1000 * 60 * 60 * 24));
  if (diffDays < 0) {
    return {
      date: rawDate,
      label: `Overdue (${Math.abs(diffDays)}d)`,
      color: "#a4262c",
      isOverdue: true,
      isDueSoon: false,
      isMet: false,
    };
  }
  if (diffDays === 0) {
    return {
      date: rawDate,
      label: "Due Today",
      color: "#ca5010",
      isOverdue: false,
      isDueSoon: true,
      isMet: false,
    };
  }
  if (diffDays <= 7) {
    return {
      date: rawDate,
      label: `Due in ${diffDays}d`,
      color: "#ca5010",
      isOverdue: false,
      isDueSoon: true,
      isMet: false,
    };
  }
  return {
    date: rawDate,
    label: `Due in ${diffDays}d`,
    color: "#605e5c",
    isOverdue: false,
    isDueSoon: false,
    isMet: false,
  };
}
