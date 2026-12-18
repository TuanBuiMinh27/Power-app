import { Fragment, useEffect, useMemo, useRef, useState } from "react";
import { getContext } from "@microsoft/power-apps/app";
import logoUrl from "./assets/logo-urc.jpg";
import ogsmUrl from "./assets/corporate-ogsm.png?inline";
import { actionItems as seedActions, masterTasks as seedTasks, scoreRows as seedScoreRows } from "./data";
import {
  deleteAction as deleteSharePointAction, deletePillarTeam as deleteSharePointPillarTeam,
  deleteKpi as deleteSharePointKpi, deletePlantNeed as deleteSharePointPlantNeed,
  deleteTask as deleteSharePointTask,
  deleteVision as deleteSharePointVision, loadSharePointData, normalizeWeeklyStatus,
  saveAction, saveKpi, savePillarTeam, savePlantNeed, saveScore, saveTask, saveVision,
} from "./sharepoint";
import type {
  ActionItem, KpiEntry, MasterTask, Pillar, PillarTeamMember, PlantNeed,
  ScoreRow, TaskStatus, VisionItem,
} from "./types";

type Page = "home" | "dashboard" | "master" | "plan90" | "actions" | "pillarTeam" | "plantNeeds" | "scorecard" | "vision";

const pages: { id: Page; label: string; icon: string }[] = [
  { id: "home", label: "Home", icon: "⌂" },
  { id: "dashboard", label: "Dashboard", icon: "▦" },
  { id: "master", label: "Master Plan", icon: "◎" },
  { id: "plan90", label: "90 Days Plan", icon: "▦" },
  { id: "actions", label: "Gap & Action", icon: "⚑" },
  { id: "pillarTeam", label: "Pillar Team", icon: "♟" },
  { id: "plantNeeds", label: "Business of Plant Needs", icon: "▤" },
  { id: "scorecard", label: "Scorecard", icon: "▥" },
  { id: "vision", label: "Our Vision", icon: "✦" },
];

const pillars: Pillar[] = ["EHS", "QA", "PRO", "ENG", "ISCE", "HR", "PROJECT"];
const months = [
  "January", "February", "March", "April", "May", "June",
  "July", "August", "September", "October", "November", "December",
];
const scorecardMonths = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

function getIsoWeek(date: Date): number {
  const utcDate = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  const day = utcDate.getUTCDay() || 7;
  utcDate.setUTCDate(utcDate.getUTCDate() + 4 - day);
  const yearStart = new Date(Date.UTC(utcDate.getUTCFullYear(), 0, 1));
  return Math.ceil(((utcDate.getTime() - yearStart.getTime()) / 86400000 + 1) / 7);
}

function getIsoWeeksInYear(year: number): number {
  return getIsoWeek(new Date(year, 11, 28));
}

function getIsoWeekStart(year: number, week: number): Date {
  const januaryFourth = new Date(Date.UTC(year, 0, 4));
  const weekday = januaryFourth.getUTCDay() || 7;
  januaryFourth.setUTCDate(januaryFourth.getUTCDate() - weekday + 1 + (week - 1) * 7);
  return januaryFourth;
}

function loadTasks() {
  try {
    const saved = localStorage.getItem("p2-pdca-master");
    return saved ? (JSON.parse(saved) as MasterTask[]) : seedTasks;
  } catch {
    return seedTasks;
  }
}

function loadActions() {
  try {
    const saved = localStorage.getItem("p2-pdca-actions");
    return saved ? (JSON.parse(saved) as ActionItem[]) : seedActions;
  } catch {
    return seedActions;
  }
}

function loadKpis() {
  try {
    const saved = localStorage.getItem("p2-pdca-kpis");
    return saved ? (JSON.parse(saved) as KpiEntry[]) : seedKpis;
  } catch {
    return seedKpis;
  }
}

function loadScoreRows() {
  try {
    const saved = localStorage.getItem("p2-pdca-scorecard");
    return saved ? (JSON.parse(saved) as ScoreRow[]) : seedScoreRows.map((row) => ({ ...row, year: 2026 }));
  } catch {
    return seedScoreRows.map((row) => ({ ...row, year: 2026 }));
  }
}

const seedKpis: KpiEntry[] = [
  { id: 1, year: 2026, month: "Jan", pillar: "PRO", name: "Aseptic OEE", target: "82.60%", value: 76.2, unit: "%" },
  { id: 2, year: 2026, month: "Jan", pillar: "QA", name: "GMP Daily/Weekly", target: "98.20%", value: 97.95, unit: "%" },
  { id: 3, year: 2026, month: "Feb", pillar: "EHS", name: "AIFR", target: "0.6", value: 0, unit: "" },
  { id: 4, year: 2026, month: "Mar", pillar: "ISCE", name: "Defect Handling", target: "85%", value: 80.36, unit: "%" },
  { id: 5, year: 2026, month: "Mar", pillar: "PROJECT", name: "PRF", target: "100%", value: 25, unit: "%" },
];

export default function App() {
  const [authenticatedUser, setAuthenticatedUser] = useState<string | null>(null);
  const [authChecking, setAuthChecking] = useState(false);
  const [loginError, setLoginError] = useState("");
  const [page, setPage] = useState<Page>("home");
  const [tasks, setTasks] = useState<MasterTask[]>(loadTasks);
  const [actions, setActions] = useState<ActionItem[]>(loadActions);
  const [kpis, setKpis] = useState<KpiEntry[]>(loadKpis);
  const [scoreRows, setScoreRows] = useState<ScoreRow[]>(loadScoreRows);
  const [pillarTeam, setPillarTeam] = useState<PillarTeamMember[]>([]);
  const [plantNeeds, setPlantNeeds] = useState<PlantNeed[]>([]);
  const [vision, setVision] = useState<VisionItem[]>([]);
  const [pillarFilter, setPillarFilter] = useState<"ALL" | Pillar>("ALL");
  const [yearFilter, setYearFilter] = useState<number>(2026);
  const [monthFilter, setMonthFilter] = useState<number | "ALL">("ALL");
  const [weekFilter, setWeekFilter] = useState<number | "ALL">("ALL");
  const [statusFilter, setStatusFilter] = useState<"ALL" | "PENDING" | "DONE">("ALL");
  const [taskStatusFilter, setTaskStatusFilter] = useState<"ALL" | TaskStatus>("ALL");
  const [search, setSearch] = useState("");
  const [editingTask, setEditingTask] = useState<MasterTask | null>(null);
  const [addingChildTo, setAddingChildTo] = useState<MasterTask | null>(null);
  const [editingAction, setEditingAction] = useState<ActionItem | null>(null);
  const [editingPillarMember, setEditingPillarMember] = useState<PillarTeamMember | null>(null);
  const [editingPlantNeed, setEditingPlantNeed] = useState<PlantNeed | null>(null);
  const [editingVision, setEditingVision] = useState<VisionItem | null>(null);
  const [dataLoading, setDataLoading] = useState(true);
  const [dataError, setDataError] = useState("");
  const [deletingRecordKeys, setDeletingRecordKeys] = useState<Set<string>>(() => new Set());
  const dataInitialized = useRef(false);
  const scoreSaveTimer = useRef<number | undefined>(undefined);
  const weekOptions = useMemo(
    () => Array.from({ length: getIsoWeeksInYear(yearFilter) }, (_, index) => index + 1),
    [yearFilter],
  );

  function loginWithUrcAccount() {
    setAuthChecking(true);
    setLoginError("");
    void getContext()
      .then((context) => {
        const userPrincipalName = context.user.userPrincipalName?.trim();
        if (!userPrincipalName) {
          setLoginError("No Microsoft 365 account was received. Open the app in Power Apps with an authorized account.");
          return;
        }
        setAuthenticatedUser(userPrincipalName);
      })
      .catch((error: unknown) => {
        console.error("Unable to read the signed-in Power Apps user context.", error);
        setLoginError("Unable to verify the account. Open the app in Power Apps with an authorized Microsoft 365 account.");
      })
      .finally(() => setAuthChecking(false));
  }

  useEffect(() => {
    if (authChecking || !authenticatedUser) return;
    if (dataInitialized.current) return;
    dataInitialized.current = true;

    let active = true;
    async function initializeData() {
      try {
        const data = await loadSharePointData();
        if (!active) return;
        setTasks(data.tasks);
        setActions(data.actions);
        setKpis(data.kpis);
        setScoreRows(data.scores);
        setPillarTeam(data.pillarTeam);
        setPlantNeeds(data.plantNeeds);
        setVision(data.vision);
        await syncScorecardForPlantNeeds(data.plantNeeds, data.kpis);
        if (data.portalErrors.length) setDataError(data.portalErrors.join(" "));
      } catch (error) {
        console.error("Unable to load SharePoint data.", error);
        if (active) setDataError(error instanceof Error ? error.message : "Unable to load SharePoint data.");
      } finally {
        if (active) setDataLoading(false);
      }
    }

    void initializeData();
    return () => {
      active = false;
      if (scoreSaveTimer.current !== undefined) window.clearTimeout(scoreSaveTimer.current);
    };
  }, [authChecking, authenticatedUser]);

  const filteredTasks = useMemo(() => tasks.filter((task) => {
    const parent = task.parentCode
      ? tasks.find((candidate) => !candidate.parentCode && candidate.code === task.parentCode)
      : undefined;
    const searchableText = `${task.code} ${task.program} ${task.pic} ${task.target} ${parent?.code ?? ""} ${parent?.program ?? ""}`;
    return (task.year ?? Number(task.startDate.slice(0, 4))) === yearFilter &&
      (pillarFilter === "ALL" || task.department === pillarFilter) &&
      (!search || searchableText.toLowerCase().includes(search.toLowerCase()));
  }), [tasks, pillarFilter, yearFilter, search]);

  const filteredActions = useMemo(() => actions.filter((item) =>
    (item.year ?? Number((item.dueDate.match(/\d{4}/)?.[0] ?? "2026"))) === yearFilter &&
    (pillarFilter === "ALL" || item.pillar === pillarFilter) &&
    (statusFilter === "ALL" || item.status === statusFilter),
  ), [actions, pillarFilter, yearFilter, statusFilter]);

  const masterFilteredTasks = useMemo(() => {
    if (taskStatusFilter === "ALL") return filteredTasks;

    const matchingParentCodes = new Set(
      filteredTasks
        .filter((task) => task.parentCode && task.status === taskStatusFilter)
        .map((task) => task.parentCode),
    );

    return filteredTasks.filter((task) =>
      task.parentCode
        ? task.status === taskStatusFilter
        : matchingParentCodes.has(task.code),
    );
  }, [filteredTasks, taskStatusFilter]);

  const visibleWeeks = useMemo(() => weekOptions.filter((week) => {
    if (weekFilter !== "ALL" && week !== weekFilter) return false;
    if (monthFilter === "ALL") return true;
    const weekStart = getIsoWeekStart(yearFilter, week);
    const weekEnd = new Date(weekStart);
    weekEnd.setUTCDate(weekEnd.getUTCDate() + 6);
    const monthStart = new Date(Date.UTC(yearFilter, monthFilter - 1, 1));
    const nextMonthStart = new Date(Date.UTC(yearFilter, monthFilter, 1));
    return weekStart < nextMonthStart && weekEnd >= monthStart;
  }), [monthFilter, weekFilter, weekOptions, yearFilter]);

  function saveTasks(next: MasterTask[]) {
    setTasks(next);
    const previousById = new Map(tasks.map((task) => [task.id, task]));
    const changed = next.filter((task) => {
      const previous = previousById.get(task.id);
      return !previous || JSON.stringify(previous) !== JSON.stringify(task);
    });
    void Promise.all(changed.map(saveTask))
      .then(loadSharePointData)
      .then((data) => setTasks(data.tasks))
      .catch((error: unknown) => {
        console.error("Unable to save Master Plan.", error);
        setDataError(error instanceof Error ? error.message : "Unable to save the Master Plan.");
      });
  }

  function saveActions(next: ActionItem[]) {
    setActions(next);
    const previousById = new Map(actions.map((item) => [item.id, item]));
    const changed = next.filter((item) => {
      const previous = previousById.get(item.id);
      return !previous || JSON.stringify(previous) !== JSON.stringify(item);
    });
    void Promise.all(changed.map(saveAction))
      .then(loadSharePointData)
      .then((data) => setActions(data.actions))
      .catch((error: unknown) => {
        console.error("Unable to save Action Plan.", error);
        setDataError(error instanceof Error ? error.message : "Unable to save the Action Plan.");
      });
  }

  function saveKpis(next: KpiEntry[]) {
    setKpis(next);
    const previousById = new Map(kpis.map((kpi) => [kpi.id, kpi]));
    const changed = next.filter((kpi) => {
      const previous = previousById.get(kpi.id);
      return !previous || JSON.stringify(previous) !== JSON.stringify(kpi);
    });
    void Promise.all(changed.map(saveKpi))
      .then(loadSharePointData)
      .then((data) => setKpis(data.kpis))
      .catch((error: unknown) => {
        console.error("Unable to save KPI.", error);
        setDataError(error instanceof Error ? error.message : "Unable to save the KPI.");
      });
  }

  async function syncScorecardForPlantNeeds(needs: PlantNeed[], existingKpis: KpiEntry[]) {
    const needsByRecordId = new Map(
      needs.filter((need) => need.recordId).map((need) => [need.recordId!, need]),
    );
    const existingByNeedMonth = new Map(
      existingKpis
        .filter((kpi) => kpi.plantNeedId)
        .map((kpi) => [`${kpi.plantNeedId}:${kpi.month}`, kpi]),
    );
    let nextId = Math.max(0, ...existingKpis.map((kpi) => kpi.id)) + 1;
    const next: KpiEntry[] = [];

    for (const need of needs) {
      if (!need.recordId) continue;
      for (const month of scorecardMonths) {
        const existing = existingByNeedMonth.get(`${need.recordId}:${month}`);
        const base: KpiEntry = existing ?? {
          id: nextId++,
          year: need.year,
          month,
          pillar: "PRO",
          name: need.iscTarget,
          target: need.sl1Target,
          value: null,
          unit: "",
          plantNeedId: need.recordId,
          strategy: need.strategy,
        };
        next.push({
          ...base,
          year: need.year,
          month,
          name: need.iscTarget,
          target: need.sl1Target,
          plantNeedId: need.recordId,
          strategy: need.strategy,
        });
      }
    }

    const stale = existingKpis.filter((kpi) =>
      kpi.plantNeedId && !needsByRecordId.has(kpi.plantNeedId),
    );
    const previousById = new Map(existingKpis.map((kpi) => [kpi.id, kpi]));
    const changed = next.filter((kpi) => {
      const previous = previousById.get(kpi.id);
      return !previous || JSON.stringify(previous) !== JSON.stringify(kpi);
    });

    setKpis(next);
    await Promise.all([
      ...changed.map(saveKpi),
      ...stale.map(deleteSharePointKpi),
    ]);
    const data = await loadSharePointData();
    setKpis(data.kpis);
  }

  function saveScoreRows(next: ScoreRow[]) {
    setScoreRows(next);
    if (scoreSaveTimer.current !== undefined) window.clearTimeout(scoreSaveTimer.current);
    scoreSaveTimer.current = window.setTimeout(() => {
      void Promise.all(next.map(saveScore))
        .then(loadSharePointData)
        .then((data) => setScoreRows(data.scores))
        .catch((error: unknown) => {
          console.error("Unable to save Scorecard.", error);
          setDataError(error instanceof Error ? error.message : "Unable to save the Scorecard.");
        });
    }, 250);
  }

  function savePillarTeamData(next: PillarTeamMember[]) {
    setPillarTeam(next);
    void Promise.all(next.filter((item) => {
      const previous = pillarTeam.find((candidate) => candidate.id === item.id);
      return !previous || JSON.stringify(previous) !== JSON.stringify(item);
    }).map(savePillarTeam))
      .then(loadSharePointData)
      .then((data) => setPillarTeam(data.pillarTeam))
      .catch((error: unknown) => setDataError(error instanceof Error ? error.message : "Unable to save Pillar Team."));
  }

  function savePlantNeedsData(next: PlantNeed[]) {
    setPlantNeeds(next);
    void Promise.all(next.filter((item) => {
      const previous = plantNeeds.find((candidate) => candidate.id === item.id);
      return !previous || JSON.stringify(previous) !== JSON.stringify(item);
    }).map(savePlantNeed))
      .then(loadSharePointData)
      .then(async (data) => {
        setPlantNeeds(data.plantNeeds);
        await syncScorecardForPlantNeeds(data.plantNeeds, data.kpis);
      })
      .catch((error: unknown) => setDataError(error instanceof Error ? error.message : "Unable to save Business of Plant Needs."));
  }

  function saveVisionData(next: VisionItem[]) {
    setVision(next);
    void Promise.all(next.filter((item) => {
      const previous = vision.find((candidate) => candidate.id === item.id);
      return !previous || JSON.stringify(previous) !== JSON.stringify(item);
    }).map(saveVision))
      .then(loadSharePointData)
      .then((data) => setVision(data.vision))
      .catch((error: unknown) => setDataError(error instanceof Error ? error.message : "Unable to save Our Vision."));
  }

  function updateTaskStatus(id: number, status: TaskStatus) {
    saveTasks(tasks.map((task) => task.id === id ? {
      ...task,
      status,
      progress: status === "DONE" ? 100 : task.progress,
    } : task));
  }

  async function removeTask(task: MasterTask) {
    const key = `task:${task.id}`;
    if (deletingRecordKeys.has(key)) return;
    if (!task.parentCode && tasks.some((candidate) => candidate.parentCode === task.code)) {
      setDataError("Delete all sub-targets before deleting this main target.");
      return;
    }
    if (!window.confirm(`Delete ${task.parentCode ? "sub-target" : "main target"} "${task.program}"? This cannot be undone.`)) return;

    setDeletingRecordKeys((current) => new Set(current).add(key));
    try {
      await deleteSharePointTask(task);
      setTasks((current) => current.filter((candidate) => candidate.id !== task.id));
    } catch (error) {
      console.error("Unable to delete Master Plan item.", error);
      setDataError(error instanceof Error ? error.message : "Unable to delete the Master Plan item.");
    } finally {
      setDeletingRecordKeys((current) => {
        const next = new Set(current);
        next.delete(key);
        return next;
      });
    }
  }

  async function removeAction(item: ActionItem) {
    const key = `action:${item.id}`;
    if (deletingRecordKeys.has(key)) return;
    if (!window.confirm(`Delete action plan "${item.issue}"? This cannot be undone.`)) return;

    setDeletingRecordKeys((current) => new Set(current).add(key));
    try {
      await deleteSharePointAction(item);
      setActions((current) => current.filter((candidate) => candidate.id !== item.id));
    } catch (error) {
      console.error("Unable to delete Action Plan item.", error);
      setDataError(error instanceof Error ? error.message : "Unable to delete the Action Plan item.");
    } finally {
      setDeletingRecordKeys((current) => {
        const next = new Set(current);
        next.delete(key);
        return next;
      });
    }

  }

  async function removePillarMember(item: PillarTeamMember) {
    if (!window.confirm(`Delete Pillar Team member "${item.name}"?`)) return;
    try {
      await deleteSharePointPillarTeam(item);
      setPillarTeam((current) => current.filter((candidate) => candidate.id !== item.id));
    } catch (error) {
      setDataError(error instanceof Error ? error.message : "Unable to delete the Pillar Team item.");
    }
  }

  async function removePlantNeed(item: PlantNeed) {
    if (!window.confirm(`Delete plant need "${item.strategy}"?`)) return;
    try {
      const relatedKpis = kpis.filter((kpi) => item.recordId && kpi.plantNeedId === item.recordId);
      await Promise.all([
        deleteSharePointPlantNeed(item),
        ...relatedKpis.map(deleteSharePointKpi),
      ]);
      setPlantNeeds((current) => current.filter((candidate) => candidate.id !== item.id));
      setKpis((current) => current.filter((kpi) => kpi.plantNeedId !== item.recordId));
    } catch (error) {
      setDataError(error instanceof Error ? error.message : "Unable to delete the Plant Needs item.");
    }
  }

  async function removeVision(item: VisionItem) {
    if (!window.confirm(`Delete vision item "${item.title}"?`)) return;
    try {
      await deleteSharePointVision(item);
      setVision((current) => current.filter((candidate) => candidate.id !== item.id));
    } catch (error) {
      setDataError(error instanceof Error ? error.message : "Unable to delete the Vision item.");
    }
  }

  function updateWeeklyStatus(id: number, weekIndex: number, status: "P" | "D" | "X", row: "plan" | "actual") {
    saveTasks(tasks.map((task) => {
      if (task.id !== id) return task;
      const field = row === "plan" ? "weeklyStatus" : "actualWeeklyStatus";
      const weeklyStatus = normalizeWeeklyStatus(task[field]).split("");
      weeklyStatus[weekIndex] = status;
      return { ...task, [field]: weeklyStatus.join("") };
    }));
  }

  function toggleAction(id: number) {
    saveActions(actions.map((item) => item.id === id ? {
      ...item,
      status: item.status === "DONE" ? "PENDING" : "DONE",
    } : item));
  }

  const doneTasks = filteredTasks.filter((task) => task.status === "DONE").length;
  const doingTasks = filteredTasks.filter((task) => task.status === "DOING").length;
  const pendingActions = filteredActions.filter((item) => item.status === "PENDING").length;
  const avgProgress = filteredTasks.length ? Math.round(filteredTasks.reduce((sum, task) => sum + task.progress, 0) / filteredTasks.length) : 0;

  if (!authenticatedUser) {
    return (
      <main className="login-page">
        <section className="login-card">
          <div className="login-brand">
            <img src={logoUrl} alt="URC Universal Robina" />
          </div>
          <div className="login-heading">
            <p>PLANT 2 PORTAL</p>
            <h1>PDCA Board</h1>
            <span>Sign in with your Microsoft 365 account</span>
          </div>
          <button className="login-button" onClick={loginWithUrcAccount} disabled={authChecking}>
            {authChecking ? "Verifying…" : "Sign in with URC email"}
          </button>
          <div className={loginError ? "login-error" : "login-status"} role="status" aria-live="polite">
            {loginError || "Click the button above to verify your URC Microsoft 365 account."}
          </div>
          <footer>URC Vietnam · ISCE 2026</footer>
        </section>
      </main>
    );
  }

  return (
    <div className="app-shell">
      <aside className="sidebar">
        <div className="brand">
          <div><strong>PLANT 2</strong><span>PDCA BOARD</span></div>
        </div>
        <nav>
          {pages.map((item) => (
            <button key={item.id} className={page === item.id ? "active" : ""} onClick={() => setPage(item.id)}>
              <span className="nav-icon">{item.icon}</span>{item.label}
            </button>
          ))}
        </nav>
        <SidebarOgsm />
        <div className="sidebar-footer">
          <div className="avatar">P2</div>
          <div><strong>Plant 2</strong><span>{yearFilter}</span></div>
        </div>
      </aside>

      <main>
        <header className="topbar">
          <img className="topbar-logo" src={logoUrl} alt="URC Universal Robina" />
          <div>
            <p className="eyebrow">ISCE 2026 / PLANT 2</p>
            <h1>{pages.find((item) => item.id === page)?.label}</h1>
          </div>
          <div className="top-actions">
            <label className="filter-select">Year
              <select value={yearFilter} onChange={(event) => {
                const year = Number(event.target.value);
                setYearFilter(year);
                if (weekFilter !== "ALL" && weekFilter > getIsoWeeksInYear(year)) setWeekFilter("ALL");
              }}>
                {[2027, 2026, 2025].map((year) => <option key={year} value={year}>{year}</option>)}
              </select>
            </label>
            <label className="filter-select">Pillar
              <select value={pillarFilter} onChange={(event) => setPillarFilter(event.target.value as "ALL" | Pillar)}>
                <option value="ALL">All pillars</option>
                {pillars.map((pillar) => <option key={pillar} value={pillar}>{pillar}</option>)}
              </select>
            </label>
            {page === "master" && (
              <label className="filter-select">Status
                <select value={taskStatusFilter} onChange={(event) => setTaskStatusFilter(event.target.value as "ALL" | TaskStatus)}>
                  <option value="ALL">All status</option>
                  <option value="TO DO">TO DO</option>
                  <option value="DOING">DOING</option>
                  <option value="DONE">DONE</option>
                </select>
              </label>
            )}
            {page === "actions" && (
              <label className="filter-select">Status
                <select value={statusFilter} onChange={(event) => setStatusFilter(event.target.value as "ALL" | "PENDING" | "DONE")}>
                  <option value="ALL">All status</option>
                  <option value="PENDING">PENDING</option>
                  <option value="DONE">DONE</option>
                </select>
              </label>
            )}
            {page === "plan90" && (
              <>
                <label className="filter-select">Month
                  <select value={monthFilter} onChange={(event) => setMonthFilter(event.target.value === "ALL" ? "ALL" : Number(event.target.value))}>
                    <option value="ALL">All months</option>
                    {months.map((month, index) => <option key={month} value={index + 1}>{month}</option>)}
                  </select>
                </label>
                <label className="filter-select">Week
                  <select value={weekFilter} onChange={(event) => setWeekFilter(event.target.value === "ALL" ? "ALL" : Number(event.target.value))}>
                    <option value="ALL">All weeks</option>
                    {weekOptions.map((week) => <option key={week} value={week}>Week {String(week).padStart(2, "0")}</option>)}
                  </select>
                </label>
              </>
            )}
            <span className="current-user" title={authenticatedUser}>{authenticatedUser}</span>
          </div>
        </header>
        {dataLoading && <div className="data-status" role="status">Loading SharePoint data…</div>}
        {dataError && <div className="data-error" role="alert">{dataError}</div>}

        {page === "home" && (
          <HomePage openDashboard={() => setPage("dashboard")} openPillarTeam={() => setPage("pillarTeam")}
            openPlantNeeds={() => setPage("plantNeeds")} openScorecard={() => setPage("scorecard")}
            openVision={() => setPage("vision")} />
        )}
        {page === "dashboard" && (
          <Dashboard tasks={filteredTasks} actions={filteredActions} doneTasks={doneTasks} doingTasks={doingTasks}
            pendingActions={pendingActions} avgProgress={avgProgress} openMaster={() => setPage("master")}
            openActions={() => setPage("actions")} />
        )}
        {page === "pillarTeam" && (
          <PillarTeamPage rows={pillarTeam} onAdd={() => setEditingPillarMember({
            id: Math.max(0, ...pillarTeam.map((item) => item.id)) + 1,
            pillar: "", name: "", businessLeadership: "", responsibilities: "", desiredLevel: "", qualificationStatus: "",
          })} onEdit={setEditingPillarMember} onDelete={(item) => { void removePillarMember(item); }} />
        )}
        {page === "plantNeeds" && (
          <PlantNeedsPage rows={plantNeeds} onAdd={() => setEditingPlantNeed({
            id: Math.max(0, ...plantNeeds.map((item) => item.id)) + 1,
            year: yearFilter, strategy: "", iscTarget: "", sl1Target: "",
          })} onEdit={setEditingPlantNeed} onDelete={(item) => { void removePlantNeed(item); }} />
        )}
        {page === "scorecard" && (
          <ScorecardPage rows={plantNeeds} kpis={kpis} year={yearFilter} onSave={saveKpis} />
        )}
        {page === "vision" && (
          <VisionPage rows={vision} onAdd={() => setEditingVision({
            id: Math.max(0, ...vision.map((item) => item.id)) + 1,
            title: "", text: "", sortOrder: vision.length + 1,
          })} onEdit={setEditingVision} onDelete={(item) => { void removeVision(item); }} />
        )}
        {page === "master" && (
          <section className="content-card">
            <div className="card-toolbar">
              <div><h2>Master Plan</h2><p>{masterFilteredTasks.filter((task) => !task.parentCode).length} main targets · {masterFilteredTasks.filter((task) => task.parentCode).length} sub-targets</p></div>
                <input className="search" value={search} onChange={(event) => setSearch(event.target.value)} placeholder="Search code, program, PIC…" />
              <button className="primary" onClick={() => setEditingTask({
                id: Math.max(0, ...tasks.map((task) => task.id)) + 1,
                year: yearFilter,
                code: "", department: pillarFilter === "ALL" ? "EHS" : pillarFilter,
                program: "", target: "", phase: "Plan", status: "TO DO", pic: "",
                startDate: `${yearFilter}-01-01`, endDate: `${yearFilter}-12-31`, progress: 0,
                weeklyStatus: "X".repeat(53), actualWeeklyStatus: "X".repeat(53),
              })}>+ Add main target</button>
            </div>
            <div className="table-wrap">
              <table className="hierarchy-table">
                <thead><tr>
                  <th>Pillar</th><th>Main target</th><th>Sub target</th><th>Target</th>
                  <th>Start date</th><th>End date</th><th>Status</th><th>PIC</th><th></th>
                </tr></thead>
                <tbody>
                  {masterFilteredTasks.filter((task) => !task.parentCode).map((mainTask) => {
                    const children = masterFilteredTasks.filter((task) => task.parentCode === mainTask.code);
                    const hasSubTargets = tasks.some((task) => task.parentCode === mainTask.code);
                    const mainDeleteKey = `task:${mainTask.id}`;
                    return (children.length ? children : [null]).map((child, index) => (
                      <tr key={child?.id ?? `${mainTask.id}-empty`} onDoubleClick={() => setEditingTask(child ?? mainTask)}>
                        {index === 0 && <td rowSpan={Math.max(1, children.length)}><span className={`pillar pill-${mainTask.department.toLowerCase()}`}>{mainTask.department}</span></td>}
                        {index === 0 && <td rowSpan={Math.max(1, children.length)} className="main-target-cell">
                          <strong>{mainTask.program}</strong><small>{mainTask.code} · {mainTask.target}</small>
                          <button className="table-action" onClick={(event) => { event.stopPropagation(); setEditingTask(mainTask); }}>Edit main target</button>
                          <button className="table-action delete-action" disabled={dataLoading || !mainTask.recordId || hasSubTargets || deletingRecordKeys.has(mainDeleteKey)}
                            title={hasSubTargets ? "Delete all sub-targets first" : "Delete main target"}
                            onClick={() => { void removeTask(mainTask); }}>Delete main target</button>
                        </td>}
                        <td className="sub-target-cell">
                          {child ? <><strong>{child.program}</strong><small>{child.code}</small></> : <span className="muted">No sub-targets yet</span>}
                        </td>
                        <td>{child?.target ?? "—"}</td>
                        <td>{child?.startDate ?? "—"}</td><td>{child?.endDate ?? "—"}</td>
                        <td>{child ? <select className={`status status-${child.status.toLowerCase().replace(" ", "-")}`} value={child.status}
                          onChange={(event) => updateTaskStatus(child.id, event.target.value as TaskStatus)}>
                          <option>TO DO</option><option>DOING</option><option>DONE</option>
                        </select> : "—"}</td>
                        <td>{child?.pic ?? "—"}</td>
                        <td><button className="table-action" onClick={() => child ? setEditingTask(child) : setEditingTask(mainTask)}>Edit</button>
                          <button className="table-action add-subtarget" onClick={() => setAddingChildTo(mainTask)}>+ Sub-target</button>
                          {child && <button className="table-action delete-action" disabled={dataLoading || !child.recordId || deletingRecordKeys.has(`task:${child.id}`)}
                            title="Delete sub-target" onClick={() => { void removeTask(child); }}>Delete sub-target</button>}</td>
                      </tr>
                    ));
                  })}
                </tbody>
              </table>
            </div>
          </section>
        )}
        {page === "plan90" && (
          <section className="content-card">
            <div className="card-toolbar">
              <div><h2>90 Days Plan</h2><p>{filteredTasks.filter((task) => task.parentCode).length} sub-targets · ISO week schedule for {yearFilter}</p></div>
              <input className="search" value={search} onChange={(event) => setSearch(event.target.value)} placeholder="Search code, target, PIC…" />
            </div>
            <div className="plan90-legend" aria-label="Weekly status legend">
              <strong>P:</strong> Planned, <strong>Do:</strong> Doing, <strong>X:</strong> Pending
            </div>
            <div className="table-wrap plan90-wrap">
              <table className="plan90-table" style={{ width: `${916 + visibleWeeks.length * 52}px` }}>
                <colgroup>
                  <col style={{ width: 42 }} />
                  <col style={{ width: 100 }} />
                  <col style={{ width: 84 }} />
                  <col style={{ width: 310 }} />
                  <col style={{ width: 190 }} />
                  <col style={{ width: 110 }} />
                  <col style={{ width: 80 }} />
                  {visibleWeeks.map((week) => <col key={week} style={{ width: 52 }} />)}
                </colgroup>
                <thead><tr>
                  <th className="plan90-fixed id-col">#</th>
                  <th className="plan90-fixed code-col">Code</th>
                  <th className="plan90-fixed pillar-col">Pillar</th>
                  <th className="plan90-fixed target-col">Sub-target</th>
                  <th className="plan90-fixed measure-col">Target</th>
                  <th className="plan90-fixed implement-col">Implement date</th>
                  <th className="plan90-fixed row-label-col">Week</th>
                  {visibleWeeks.map((week) => <th className="plan90-week" key={week}>W{String(week).padStart(2, "0")}-{String(yearFilter).slice(-2)}</th>)}
                </tr></thead>
                <tbody>
                  {filteredTasks.filter((task) => task.parentCode).map((task, index) => {
                    const planStatuses = normalizeWeeklyStatus(task.weeklyStatus);
                    const actualStatuses = normalizeWeeklyStatus(task.actualWeeklyStatus);
                    const weeklyCells = (row: "plan" | "actual") => visibleWeeks.map((week) => {
                      const weekIndex = week - 1;
                      const status = (row === "plan" ? planStatuses[weekIndex] : actualStatuses[weekIndex]) as "P" | "D" | "X";
                      return <td className="plan90-cell" key={`${week}-${row}`}>
                        <StatusSelect status={status} label={`${row === "plan" ? "Plan" : "Actual"} week ${week} for ${task.code}`}
                          onChange={(value) => updateWeeklyStatus(task.id, weekIndex, value, row)} />
                      </td>;
                    });
                    return (
                      <Fragment key={task.id}>
                        <tr key={`${task.id}-plan`}>
                          <td className="plan90-id plan90-fixed-cell id-col" rowSpan={2}>{index + 1}</td>
                          <td className="code plan90-fixed-cell code-col" rowSpan={2}>{task.code}</td>
                          <td className="plan90-fixed-cell pillar-col" rowSpan={2}>
                            <span className={`pillar pill-${task.department.toLowerCase()}`}>{task.department}</span>
                          </td>
                          <td className="plan90-program plan90-fixed-cell target-col" rowSpan={2}>{task.program}</td>
                          <td className="plan90-fixed-cell measure-col" rowSpan={2}>{task.target}</td>
                          <td className="plan90-fixed-cell implement-col" rowSpan={2}>{task.startDate}</td>
                          <td className="plan90-row-label row-label-col plan-label">Plan</td>
                          {weeklyCells("plan")}
                        </tr>
                        <tr key={`${task.id}-actual`}>
                          <td className="plan90-row-label row-label-col actual-label">Actual</td>
                          {weeklyCells("actual")}
                        </tr>
                      </Fragment>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </section>
        )}
        {page === "actions" && (
          <section className="content-card">
            <div className="card-toolbar">
              <div><h2>Gap Analysis & Action Plan</h2><p>{filteredActions.length} action items</p></div>
              <button className="primary" onClick={() => setEditingAction({
                id: Math.max(0, ...actions.map((item) => item.id)) + 1,
                year: yearFilter,
                pillar: pillarFilter === "ALL" ? "EHS" : pillarFilter,
                code: "", issue: "", rootCause: "", action: "", pic: "",
                dueDate: `${yearFilter}-12-31`, status: "PENDING",
              })}>+ Add action plan</button>
            </div>
            <div className="action-grid">
              {filteredActions.map((item) => (
                <article key={item.id} className={item.status === "DONE" ? "action done" : "action"}>
                  <div className="action-head">
                    <span className={`pillar pill-${item.pillar.toLowerCase()}`}>{item.pillar}</span>
                    <span className={item.status === "DONE" ? "complete" : "pending"}>{item.status}</span>
                  </div>
                  <h3>{item.issue}</h3>
                  {item.code && <p className="code">{item.code}</p>}
                  <dl><dt>Root cause</dt><dd>{item.rootCause || "—"}</dd><dt>Action</dt><dd>{item.action || "—"}</dd></dl>
                  <footer><div><span>PIC</span><strong>{item.pic || "—"}</strong></div><div><span>Due</span><strong>{item.dueDate || "—"}</strong></div>
                    <button onClick={() => setEditingAction(item)}>Edit</button>
                    <button onClick={() => toggleAction(item.id)}>{item.status === "DONE" ? "Reopen" : "Mark done"}</button>
                    <button className="delete-action" disabled={dataLoading || !item.recordId || deletingRecordKeys.has(`action:${item.id}`)}
                      title="Delete action plan" onClick={() => { void removeAction(item); }}>Delete</button>
                  </footer>
                </article>
              ))}
            </div>
          </section>
        )}
      </main>

      {editingTask && (
        <TaskModal task={editingTask} tasks={tasks} onClose={() => setEditingTask(null)} onSave={(saved) => {
          const parent = tasks.find((task) => !task.parentCode && task.code === saved.parentCode);
          saved.year = parent?.year ?? (Number(saved.startDate.slice(0, 4)) || yearFilter);
          const previous = tasks.find((task) => task.id === saved.id);
          const next = previous
            ? tasks.map((task) => task.id === saved.id
              ? saved
              : !previous.parentCode && task.parentCode === previous.code
                ? { ...task, parentCode: saved.code, department: saved.department, year: saved.year }
                : task)
            : [saved, ...tasks];
          saveTasks(next);
          setEditingTask(null);
        }} />
      )}
      {addingChildTo && (
        <TaskModal task={{
          id: Math.max(0, ...tasks.map((task) => task.id)) + 1,
          year: yearFilter,
          parentCode: addingChildTo.code,
          code: "", department: addingChildTo.department, program: "", target: "",
          phase: "Plan", status: "TO DO", pic: "",
          startDate: `${yearFilter}-01-01`, endDate: `${yearFilter}-12-31`, progress: 0,
          weeklyStatus: "X".repeat(53), actualWeeklyStatus: "X".repeat(53),
        }} tasks={tasks} onClose={() => setAddingChildTo(null)} onSave={(saved) => {
          saved.year = addingChildTo.year ?? Number(addingChildTo.startDate.slice(0, 4));
          saveTasks([...tasks, saved]);
          setAddingChildTo(null);
        }} />
      )}
      {editingAction && (
        <ActionModal action={editingAction} onClose={() => setEditingAction(null)} onSave={(saved) => {
          saved.year = Number(saved.dueDate.slice(0, 4)) || yearFilter;
          const exists = actions.some((item) => item.id === saved.id);
          saveActions(exists ? actions.map((item) => item.id === saved.id ? saved : item) : [saved, ...actions]);
          setEditingAction(null);
        }} />
      )}
      {editingPillarMember && (
        <PillarTeamModal member={editingPillarMember} onClose={() => setEditingPillarMember(null)} onSave={(saved) => {
          const exists = pillarTeam.some((item) => item.id === saved.id);
          savePillarTeamData(exists ? pillarTeam.map((item) => item.id === saved.id ? saved : item) : [saved, ...pillarTeam]);
          setEditingPillarMember(null);
        }} />
      )}
      {editingPlantNeed && (
        <PlantNeedModal item={editingPlantNeed} onClose={() => setEditingPlantNeed(null)} onSave={(saved) => {
          const exists = plantNeeds.some((item) => item.id === saved.id);
          savePlantNeedsData(exists ? plantNeeds.map((item) => item.id === saved.id ? saved : item) : [saved, ...plantNeeds]);
          setEditingPlantNeed(null);
        }} />
      )}
      {editingVision && (
        <VisionModal item={editingVision} onClose={() => setEditingVision(null)} onSave={(saved) => {
          const exists = vision.some((item) => item.id === saved.id);
          saveVisionData(exists ? vision.map((item) => item.id === saved.id ? saved : item) : [saved, ...vision]);
          setEditingVision(null);
        }} />
      )}
    </div>
  );
}

function HomePage({ openDashboard, openPillarTeam, openPlantNeeds, openScorecard, openVision }: {
  openDashboard: () => void; openPillarTeam: () => void; openPlantNeeds: () => void;
  openScorecard: () => void; openVision: () => void;
}) {
  const cards = [
    { title: "Dashboard", text: "Track KPIs, PDCA progress, and action plans.", action: openDashboard, icon: "▦", tone: "blue" },
    { title: "Pillar Team", text: "View team members, responsibilities, and capability status.", action: openPillarTeam, icon: "♟", tone: "red" },
    { title: "Business of Plant Needs", text: "Review ISC Strategies, ISC Targets, and SL1 Targets.", action: openPlantNeeds, icon: "▤", tone: "gold" },
    { title: "Scorecard", text: "Enter monthly KPI results for each plant need.", action: openScorecard, icon: "▥", tone: "blue" },
    { title: "Our Vision", text: "Review URC's vision, mission, and objectives.", action: openVision, icon: "✦", tone: "green" },
  ];
  return (
    <section className="home-page">
      <div className="home-hero">
        <p>PLANT 2 · URC VIETNAM</p>
        <h2>Plant 2 Portal</h2>
        <span>Select a section to view or update SharePoint data.</span>
      </div>
      <div className="home-grid">
        {cards.map((card) => (
          <button key={card.title} className={`home-card ${card.tone}`} onClick={card.action}>
            <span className="home-card-icon">{card.icon}</span>
            <strong>{card.title}</strong>
            <small>{card.text}</small>
            <b>Open section →</b>
          </button>
        ))}
      </div>
    </section>
  );
}

function PillarTeamPage({ rows, onAdd, onEdit, onDelete }: {
  rows: PillarTeamMember[]; onAdd: () => void; onEdit: (item: PillarTeamMember) => void;
  onDelete: (item: PillarTeamMember) => void;
}) {
  return (
    <section className="content-card portal-content">
      <div className="card-toolbar"><div><h2>Pillar Team</h2><p>Responsibility & qualification status · SharePoint list</p></div><button className="primary" onClick={onAdd}>+ Add member</button></div>
      <div className="table-wrap">
        <table className="portal-table">
          <thead><tr><th>ID</th><th>Pillar</th><th>Name</th><th>Business Leadership</th><th>Responsibilities</th><th>Desired Level</th><th>Qualification Status</th><th></th></tr></thead>
          <tbody>{rows.map((row, index) => (
            <tr key={row.id}><td>{index + 1}</td><td>{row.pillar}</td><td><strong>{row.name}</strong></td><td>{row.businessLeadership}</td><td>{row.responsibilities}</td><td>{row.desiredLevel}</td><td>{row.qualificationStatus}</td><td><button className="table-action" onClick={() => onEdit(row)}>Edit</button><button className="table-action delete-action" onClick={() => onDelete(row)}>Delete</button></td></tr>
          ))}</tbody>
        </table>
      </div>
    </section>
  );
}

function PlantNeedsPage({ rows, onAdd, onEdit, onDelete }: {
  rows: PlantNeed[]; onAdd: () => void; onEdit: (item: PlantNeed) => void; onDelete: (item: PlantNeed) => void;
}) {
  return (
    <section className="content-card portal-content">
      <div className="card-toolbar"><div><h2>Business of Plant Needs</h2><p>ISC Strategies, ISC Targets & SL1 Targets · SharePoint list</p></div><button className="primary" onClick={onAdd}>+ Add need</button></div>
      <div className="table-wrap">
        <table className="portal-table">
          <thead><tr><th>ID</th><th>Year</th><th>ISC Strategies</th><th>ISC Targets</th><th>SL1 Targets</th><th></th></tr></thead>
          <tbody>{rows.map((row, index) => (
            <tr key={row.id}><td>{index + 1}</td><td>{row.year}</td><td><strong>{row.strategy}</strong></td><td>{row.iscTarget}</td><td>{row.sl1Target}</td><td><button className="table-action" onClick={() => onEdit(row)}>Edit</button><button className="table-action delete-action" onClick={() => onDelete(row)}>Delete</button></td></tr>
          ))}</tbody>
        </table>
      </div>
    </section>
  );
}

function VisionPage({ rows, onAdd, onEdit, onDelete }: {
  rows: VisionItem[]; onAdd: () => void; onEdit: (item: VisionItem) => void; onDelete: (item: VisionItem) => void;
}) {
  const sortedRows = [...rows].sort((a, b) => a.sortOrder - b.sortOrder);
  const letterRows = sortedRows.length
    ? sortedRows
    : [
      { id: -1, title: "P", text: "", sortOrder: 1 },
      { id: -2, title: "L", text: "", sortOrder: 2 },
      { id: -3, title: "A", text: "", sortOrder: 3 },
      { id: -4, title: "N", text: "", sortOrder: 4 },
      { id: -5, title: "T", text: "", sortOrder: 5 },
      { id: -6, title: "2", text: "", sortOrder: 6 },
    ];

  return (
    <section className="vision-page">
      <div className="vision-heading">
        <div>
          <p>OUR VISION</p>
          <h2>Plant 2 Vision</h2>
          <span>Content is stored in a SharePoint list and can be edited.</span>
        </div>
        <button className="primary" onClick={onAdd}>+ Add vision item</button>
      </div>
      <div className="vision-wordmark" aria-label="Plant 2 Vision">
        {letterRows.map((item, index) => (
          <span key={item.id} className={`vision-letter vision-letter-${index % 6}`}>
            {item.title.trim().toUpperCase()}
          </span>
        ))}
      </div>
      <div className="vision-grid">
        {letterRows.map((item, index) => (
          <article key={item.id} className="vision-card">
            <span className={`vision-card-letter vision-letter-${index % 6}`}>{item.title.trim().toUpperCase()}</span>
            <div>
              <h3>{item.title.trim().toUpperCase()}</h3>
              <p>{item.text || "Enter the vision content for this item."}</p>
            </div>
            {item.id > 0 && (
              <footer>
                <button onClick={() => onEdit(item as VisionItem)}>Edit</button>
                <button className="delete-action" onClick={() => onDelete(item as VisionItem)}>Delete</button>
              </footer>
            )}
          </article>
        ))}
      </div>
    </section>
  );
}

function PillarTeamModal({ member, onClose, onSave }: {
  member: PillarTeamMember; onClose: () => void; onSave: (item: PillarTeamMember) => void;
}) {
  const [draft, setDraft] = useState(member);
  return (
    <div className="modal-backdrop" onMouseDown={onClose}>
      <form className="modal" onMouseDown={(event) => event.stopPropagation()} onSubmit={(event) => { event.preventDefault(); onSave(draft); }}>
        <div className="modal-head"><div><p>Pillar Team</p><h2>{member.name ? "Edit member" : "Add member"}</h2></div><button type="button" onClick={onClose}>×</button></div>
        <div className="form-grid">
          <label>Pillar<input value={draft.pillar} onChange={(event) => setDraft({ ...draft, pillar: event.target.value })} required /></label>
          <label>Name<input value={draft.name} onChange={(event) => setDraft({ ...draft, name: event.target.value })} required /></label>
          <label>Business Leadership<input value={draft.businessLeadership} onChange={(event) => setDraft({ ...draft, businessLeadership: event.target.value })} /></label>
          <label>Desired Level<input value={draft.desiredLevel} onChange={(event) => setDraft({ ...draft, desiredLevel: event.target.value })} /></label>
          <label className="wide">Responsibilities<textarea value={draft.responsibilities} onChange={(event) => setDraft({ ...draft, responsibilities: event.target.value })} /></label>
          <label className="wide">Qualification Status<input value={draft.qualificationStatus} onChange={(event) => setDraft({ ...draft, qualificationStatus: event.target.value })} /></label>
        </div>
        <div className="modal-actions"><button type="button" onClick={onClose}>Cancel</button><button className="primary" type="submit">Save member</button></div>
      </form>
    </div>
  );
}

function PlantNeedModal({ item, onClose, onSave }: {
  item: PlantNeed; onClose: () => void; onSave: (item: PlantNeed) => void;
}) {
  const [draft, setDraft] = useState(item);
  return (
    <div className="modal-backdrop" onMouseDown={onClose}>
      <form className="modal" onMouseDown={(event) => event.stopPropagation()} onSubmit={(event) => { event.preventDefault(); onSave(draft); }}>
        <div className="modal-head"><div><p>Business of Plant Needs</p><h2>{item.strategy ? "Edit need" : "Add need"}</h2></div><button type="button" onClick={onClose}>×</button></div>
        <div className="form-grid">
          <label>Year<input type="number" value={draft.year} onChange={(event) => setDraft({ ...draft, year: Number(event.target.value) })} /></label>
          <label>ISC Strategies<input value={draft.strategy} onChange={(event) => setDraft({ ...draft, strategy: event.target.value })} required /></label>
          <label className="wide">ISC Targets<textarea value={draft.iscTarget} onChange={(event) => setDraft({ ...draft, iscTarget: event.target.value })} /></label>
          <label className="wide">SL1 Targets<textarea value={draft.sl1Target} onChange={(event) => setDraft({ ...draft, sl1Target: event.target.value })} /></label>
        </div>
        <div className="modal-actions"><button type="button" onClick={onClose}>Cancel</button><button className="primary" type="submit">Save need</button></div>
      </form>
    </div>
  );
}

function VisionModal({ item, onClose, onSave }: {
  item: VisionItem; onClose: () => void; onSave: (item: VisionItem) => void;
}) {
  const [draft, setDraft] = useState(item);
  return (
    <div className="modal-backdrop" onMouseDown={onClose}>
      <form className="modal" onMouseDown={(event) => event.stopPropagation()} onSubmit={(event) => { event.preventDefault(); onSave(draft); }}>
        <div className="modal-head"><div><p>Our Vision</p><h2>{item.title ? "Edit vision item" : "Add vision item"}</h2></div><button type="button" onClick={onClose}>×</button></div>
        <div className="form-grid">
          <label>Title<input value={draft.title} onChange={(event) => setDraft({ ...draft, title: event.target.value })} required /></label>
          <label>Sort order<input type="number" value={draft.sortOrder} onChange={(event) => setDraft({ ...draft, sortOrder: Number(event.target.value) })} /></label>
          <label className="wide">Content<textarea value={draft.text} onChange={(event) => setDraft({ ...draft, text: event.target.value })} required /></label>
        </div>
        <div className="modal-actions"><button type="button" onClick={onClose}>Cancel</button><button className="primary" type="submit">Save vision</button></div>
      </form>
    </div>
  );
}

function SidebarOgsm() {
  const [imageState, setImageState] = useState<"loading" | "loaded" | "error">("loading");
  return (
    <div className="sidebar-ogsm" data-state={imageState}>
      <div className="sidebar-ogsm-fallback" aria-hidden="true">
        <strong>OGSM</strong>
        <span>PLANT 2</span>
      </div>
      {imageState !== "error" && (
        <img
          src={ogsmUrl}
          alt="Corporate OGSM"
          loading="eager"
          onLoad={() => setImageState("loaded")}
          onError={() => setImageState("error")}
        />
      )}
    </div>
  );
}

function Dashboard({ tasks, actions, doneTasks, doingTasks, pendingActions, avgProgress, openMaster, openActions }: {
  tasks: MasterTask[]; actions: ActionItem[]; doneTasks: number; doingTasks: number;
  pendingActions: number; avgProgress: number; openMaster: () => void; openActions: () => void;
}) {
  const focusTasks = [...tasks].sort((a, b) => b.progress - a.progress).slice(0, 5);
  return (
    <section className="dashboard">
      <div className="kpi-grid">
        <article className="kpi blue"><span>Master Plan</span><strong>{tasks.length}</strong><small>Active programs</small></article>
        <article className="kpi green"><span>Doing</span><strong>{doingTasks}</strong><small>{doneTasks} completed</small></article>
        <article className="kpi amber"><span>Average progress</span><strong>{avgProgress}%</strong><small>Across all programs</small></article>
        <article className="kpi red"><span>Open actions</span><strong>{pendingActions}</strong><small>{actions.length} total actions</small></article>
      </div>
      <div className="dashboard-grid">
        <article className="panel">
          <div className="panel-head"><div><h2>PDCA focus</h2><p>Highest-progress tactical programs</p></div><button onClick={openMaster}>View all</button></div>
          <div className="focus-list">
            {focusTasks.map((task) => (
              <div className="focus-row" key={task.id}>
                <span className={`pillar pill-${task.department.toLowerCase()}`}>{task.department}</span>
                <div><strong>{task.program}</strong><small>{task.code} · {task.pic}</small></div>
                <div className="progress"><span style={{ width: `${task.progress}%` }} /><b>{task.progress}%</b></div>
              </div>
            ))}
          </div>
        </article>
        <article className="panel">
          <div className="panel-head"><div><h2>Action urgency</h2><p>Unclosed gap items</p></div><button onClick={openActions}>View all</button></div>
          <div className="urgency-list">
            {actions.filter((item) => item.status === "PENDING").slice(0, 5).map((item) => (
              <div className="urgency-row" key={item.id}>
                <span className={`pillar pill-${item.pillar.toLowerCase()}`}>{item.pillar}</span>
                <div><strong>{item.issue}</strong><small>{item.pic} · Due {item.dueDate}</small></div>
              </div>
            ))}
          </div>
        </article>
      </div>
    </section>
  );
}

function StatusSelect({ status, label, onChange }: {
  status: "P" | "D" | "X";
  label: string;
  onChange: (status: "P" | "D" | "X") => void;
}) {
  return (
    <select className={`week-status week-${status.toLowerCase()}`} value={status} aria-label={label}
      onChange={(event) => onChange(event.target.value as "P" | "D" | "X")}>
      <option value="P">P</option><option value="D">D</option><option value="X">X</option>
    </select>
  );
}

function ScorecardPage({ rows, kpis, year, onSave }: {
  rows: PlantNeed[]; kpis: KpiEntry[]; year: number; onSave: (next: KpiEntry[]) => void;
}) {
  const visibleRows = rows.filter((row) => row.year === year);

  function updateValue(need: PlantNeed, month: string, value: string) {
    if (!need.recordId) return;
    const existing = kpis.find((kpi) =>
      kpi.plantNeedId === need.recordId && kpi.year === year && kpi.month === month,
    );
    const updated: KpiEntry = existing ? {
      ...existing,
      value: value === "" ? null : Number(value),
    } : {
      id: Math.max(0, ...kpis.map((kpi) => kpi.id)) + 1,
      year,
      month,
      pillar: "PRO",
      name: need.iscTarget,
      target: need.sl1Target,
      value: value === "" ? null : Number(value),
      unit: "",
      plantNeedId: need.recordId,
      strategy: need.strategy,
    };
    onSave([
      ...kpis.filter((kpi) => kpi.id !== updated.id),
      updated,
    ]);
  }

  return (
    <section className="content-card portal-content">
      <div className="card-toolbar">
        <div><h2>Monthly Scorecard</h2><p>Plant 2 KPI results for {year} · Enter monthly values directly</p></div>
      </div>
      <div className="table-wrap scorecard-table">
        <table className="portal-table">
          <thead><tr><th>KPI / ISC Target</th><th>Strategy</th><th>SL1 Target</th>{scorecardMonths.map((month) => <th key={month}>{month}</th>)}</tr></thead>
          <tbody>
            {visibleRows.map((need) => (
              <tr key={need.id}>
                <td><strong>{need.iscTarget || "—"}</strong></td>
                <td>{need.strategy}</td>
                <td>{need.sl1Target || "—"}</td>
                {scorecardMonths.map((month) => {
                  const kpi = kpis.find((item) =>
                    item.plantNeedId === need.recordId && item.year === year && item.month === month,
                  );
                  return (
                    <td key={month}>
                    <input
                      className="score-input"
                      type="number"
                      step="any"
                      value={kpi?.value ?? ""}
                      placeholder="—"
                      onChange={(event) => updateValue(need, month, event.target.value)}
                    />
                  </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </section>
  );
}

function ActionModal({ action, onClose, onSave }: { action: ActionItem; onClose: () => void; onSave: (action: ActionItem) => void }) {
  const [draft, setDraft] = useState(action);
  return (
    <div className="modal-backdrop" onMouseDown={onClose}>
      <form className="modal" onMouseDown={(event) => event.stopPropagation()} onSubmit={(event) => { event.preventDefault(); onSave(draft); }}>
        <div className="modal-head"><div><p>Gap & Action Plan</p><h2>{action.issue ? "Edit action plan" : "Add action plan"}</h2></div><button type="button" onClick={onClose}>×</button></div>
        <div className="form-grid">
          <label>Pillar<select value={draft.pillar} onChange={(event) => setDraft({ ...draft, pillar: event.target.value as Pillar })}>{pillars.map((pillar) => <option key={pillar}>{pillar}</option>)}</select></label>
          <label>Code<input value={draft.code} onChange={(event) => setDraft({ ...draft, code: event.target.value })} /></label>
          <label className="wide">Issue statement<textarea value={draft.issue} onChange={(event) => setDraft({ ...draft, issue: event.target.value })} required /></label>
          <label className="wide">Root cause<textarea value={draft.rootCause} onChange={(event) => setDraft({ ...draft, rootCause: event.target.value })} /></label>
          <label className="wide">Action plan<textarea value={draft.action} onChange={(event) => setDraft({ ...draft, action: event.target.value })} required /></label>
          <label>PIC<input value={draft.pic} onChange={(event) => setDraft({ ...draft, pic: event.target.value })} /></label>
          <label>Due date<input type="date" value={draft.dueDate} onChange={(event) => setDraft({ ...draft, dueDate: event.target.value })} /></label>
          <label>Status<select value={draft.status} onChange={(event) => setDraft({ ...draft, status: event.target.value as ActionItem["status"] })}><option>PENDING</option><option>DONE</option></select></label>
        </div>
        <div className="modal-actions"><button type="button" onClick={onClose}>Cancel</button><button className="primary" type="submit">Save action</button></div>
      </form>
    </div>
  );
}

function KpiModal({ kpi, onClose, onSave }: { kpi: KpiEntry; onClose: () => void; onSave: (kpi: KpiEntry) => void }) {
  const [draft, setDraft] = useState(kpi);
  const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  return (
    <div className="modal-backdrop" onMouseDown={onClose}>
      <form className="modal" onMouseDown={(event) => event.stopPropagation()} onSubmit={(event) => { event.preventDefault(); onSave(draft); }}>
        <div className="modal-head"><div><p>Monthly Scorecard</p><h2>{kpi.name ? "Edit KPI" : "Add KPI"}</h2></div><button type="button" onClick={onClose}>×</button></div>
        <div className="form-grid">
          <label>Year<input type="number" min="2020" max="2100" value={draft.year} onChange={(event) => setDraft({ ...draft, year: Number(event.target.value) })} /></label>
          <label>Month<select value={draft.month} onChange={(event) => setDraft({ ...draft, month: event.target.value })}>{months.map((month) => <option key={month}>{month}</option>)}</select></label>
          <label>Pillar<select value={draft.pillar} onChange={(event) => setDraft({ ...draft, pillar: event.target.value as Pillar })}>{pillars.map((pillar) => <option key={pillar}>{pillar}</option>)}</select></label>
          <label>Unit<input value={draft.unit} onChange={(event) => setDraft({ ...draft, unit: event.target.value })} placeholder="%, ppm, USD..." /></label>
          <label className="wide">KPI name<input value={draft.name} onChange={(event) => setDraft({ ...draft, name: event.target.value })} required /></label>
          <label>Target<input value={draft.target} onChange={(event) => setDraft({ ...draft, target: event.target.value })} /></label>
          <label>Actual value<input type="number" step="any" value={draft.value ?? ""} onChange={(event) => setDraft({ ...draft, value: event.target.value === "" ? null : Number(event.target.value) })} /></label>
        </div>
        <div className="modal-actions"><button type="button" onClick={onClose}>Cancel</button><button className="primary" type="submit">Save KPI</button></div>
      </form>
    </div>
  );
}

function TaskModal({ task, tasks, onClose, onSave }: { task: MasterTask; tasks: MasterTask[]; onClose: () => void; onSave: (task: MasterTask) => void }) {
  const [draft, setDraft] = useState(task);
  const [validationError, setValidationError] = useState("");
  const mainTargets = tasks.filter((candidate) =>
    !candidate.parentCode && candidate.id !== task.id && candidate.department === draft.department &&
    (candidate.year ?? Number(candidate.startDate.slice(0, 4))) === (draft.year ?? Number(draft.startDate.slice(0, 4))),
  );
  return (
    <div className="modal-backdrop" onMouseDown={onClose}>
      <form className="modal" onMouseDown={(event) => event.stopPropagation()} onSubmit={(event) => {
        event.preventDefault();
        const code = draft.code.trim();
        const normalizedCode = code.toLowerCase();
        const hasInvalidDuplicate = tasks.some((candidate) => {
          if (candidate.id === draft.id || candidate.code.trim().toLowerCase() !== normalizedCode) return false;
          const sharesCodeWithParent = Boolean(
            draft.parentCode && !candidate.parentCode &&
            candidate.code.trim().toLowerCase() === draft.parentCode.trim().toLowerCase(),
          );
          const sharesCodeWithSibling = Boolean(
            draft.parentCode && candidate.parentCode &&
            normalizedCode === draft.parentCode.trim().toLowerCase() &&
            candidate.parentCode.trim().toLowerCase() === draft.parentCode.trim().toLowerCase(),
          );
          const sharesCodeWithChild = Boolean(
            !draft.parentCode && candidate.parentCode &&
            candidate.parentCode.trim().toLowerCase() === task.code.trim().toLowerCase(),
          );
          return !sharesCodeWithParent && !sharesCodeWithSibling && !sharesCodeWithChild;
        });
        if (hasInvalidDuplicate) {
          setValidationError("Code must be unique, except when a sub-target uses its main target's code.");
          return;
        }
        onSave({ ...draft, code });
      }}>
        <div className="modal-head"><div><p>PDCA program</p><h2>{task.code ? "Edit program" : "Add program"}</h2></div><button type="button" onClick={onClose}>×</button></div>
        <div className="form-grid">
          <label>Code<input value={draft.code} onChange={(event) => { setDraft({ ...draft, code: event.target.value }); setValidationError(""); }} required /></label>
          <label>Pillar<select value={draft.department} onChange={(event) => setDraft({ ...draft, department: event.target.value as Pillar, parentCode: undefined })}>{pillars.map((pillar) => <option key={pillar}>{pillar}</option>)}</select></label>
          <label className="wide">Main target<select value={draft.parentCode ?? ""} onChange={(event) => setDraft({ ...draft, parentCode: event.target.value || undefined })}>
            <option value="">This is a main target</option>
            {mainTargets.map((parent) => <option key={parent.id} value={parent.code}>{parent.code} · {parent.program}</option>)}
          </select></label>
          {validationError && <p className="form-error wide" role="alert">{validationError}</p>}
          <label className="wide">Program<input value={draft.program} onChange={(event) => setDraft({ ...draft, program: event.target.value })} required /></label>
          <label className="wide">Target<input value={draft.target} onChange={(event) => setDraft({ ...draft, target: event.target.value })} /></label>
          <label>PDCA phase<select value={draft.phase} onChange={(event) => setDraft({ ...draft, phase: event.target.value as MasterTask["phase"] })}><option>Plan</option><option>Do</option><option>Check</option><option>Act</option></select></label>
          <label>Status<select value={draft.status} onChange={(event) => setDraft({ ...draft, status: event.target.value as TaskStatus })}><option>TO DO</option><option>DOING</option><option>DONE</option></select></label>
          <label>PIC<input value={draft.pic} onChange={(event) => setDraft({ ...draft, pic: event.target.value })} /></label>
          <label>Progress<input type="number" min="0" max="100" value={draft.progress} onChange={(event) => setDraft({ ...draft, progress: Number(event.target.value) })} /></label>
          <label>Start date<input type="date" value={draft.startDate} onChange={(event) => setDraft({ ...draft, startDate: event.target.value })} /></label>
          <label>End date<input type="date" value={draft.endDate} onChange={(event) => setDraft({ ...draft, endDate: event.target.value })} /></label>
        </div>
        <div className="modal-actions"><button type="button" onClick={onClose}>Cancel</button><button className="primary" type="submit">Save program</button></div>
      </form>
    </div>
  );
}
