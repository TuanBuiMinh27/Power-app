import { getClient } from "@microsoft/power-apps/data";
import { dataSourcesInfo } from "../.power/schemas/appschemas/dataSourcesInfo";
import type { ActionItem, KpiEntry, MasterTask, PillarTeamMember, PlantNeed, ScoreRow, VisionItem } from "./types";

const client = getClient(dataSourcesInfo);

const sources = {
  tasks: "sp_mastertasks",
  actions: "sp_actionitems",
  kpis: "sp_scorecard",
  scores: "sp_scorerows",
  pillarTeam: "sp_pillarteams",
  plantNeeds: "sp_plantneeds",
  vision: "sp_vision",
};

type TaskRecord = {
  ID: number;
  Title: string;
  Year?: number;
  Code?: string;
  ParentCode?: string;
  Department?: string;
  Program?: string;
  Target?: string;
  Phase?: string;
  Status?: string;
  Pic?: string;
  StartDate?: string;
  EndDate?: string;
  Progress?: number;
  WeeklyStatus?: string;
  ActualWeeklyStatus?: string;
};

type ActionRecord = {
  ID: number;
  Title: string;
  Year?: number;
  Pillar?: string;
  Code?: string;
  Issue?: string;
  RootCause?: string;
  ActionText?: string;
  Pic?: string;
  DueDate?: string;
  Status?: string;
};

type KpiRecord = {
  ID: number;
  Title: string;
  Year?: number;
  Month?: string;
  Pillar?: string;
  Name?: string;
  Target?: string;
  Value?: number;
  Unit?: string;
  PlantNeedId?: string;
  Strategy?: string;
  KPIName?: string;
};

type ScoreRecord = {
  ID: number;
  Title: string;
  Year?: number;
  Month?: string;
  Ehs?: number;
  Qa?: number;
  Pro?: number;
  Eng?: number;
  Isce?: number;
  Hr?: number;
  Project?: number;
};

type PillarTeamRecord = {
  ID: number;
  Title: string;
  Pillar?: string;
  Name?: string;
  BusinessLeadership?: string;
  Responsibilities?: string;
  DesiredLevel?: string;
  QualificationStatus?: string;
};

type PlantNeedRecord = {
  ID: number;
  Title: string;
  Year?: number;
  Strategy?: string;
  IscTarget?: string;
  Sl1Target?: string;
};

type VisionRecord = {
  ID: number;
  Title: string;
  Text?: string;
  SortOrder?: number;
};

const taskFields = [
  "ID", "Title", "Year", "Code", "ParentCode", "Department", "Program", "Target", "Phase",
  "Status", "Pic", "StartDate", "EndDate", "Progress", "WeeklyStatus", "ActualWeeklyStatus",
];
const actionFields = ["ID", "Title", "Year", "Pillar", "Code", "Issue", "RootCause", "ActionText", "Pic", "DueDate", "Status"];
const kpiFields = ["ID", "Title", "Year", "Month", "PlantNeedId", "Strategy", "KPIName", "Target", "Value", "Unit"];
const scoreFields = ["ID", "Title", "Year", "Month", "Ehs", "Qa", "Pro", "Eng", "Isce", "Hr", "Project"];
const pillarTeamFields = ["ID", "Title", "Pillar", "Name", "BusinessLeadership", "Responsibilities", "DesiredLevel", "QualificationStatus"];
const plantNeedFields = ["ID", "Title", "Year", "Strategy", "IscTarget", "Sl1Target"];
const visionFields = ["ID", "Title", "Text", "SortOrder"];

function requiredData<T>(result: { success: boolean; data: T; error?: unknown }, operation: string): T {
  if (!result.success) {
    throw new Error(`${operation}: ${result.error instanceof Error ? result.error.message : "SharePoint request failed."}`);
  }
  return result.data;
}

function optionalNumber(value: number | string | null | undefined): number | null {
  if (value === null || value === undefined || String(value).trim() === "") return null;
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : null;
}

function title(value: string, fallback: string): string {
  return (value.trim() || fallback).slice(0, 255);
}

function yearFromDate(value: string): number {
  const year = Number(value.slice(0, 4));
  return Number.isFinite(year) && year > 0 ? year : 2026;
}

export function normalizeWeeklyStatus(value: string | null | undefined): string {
  const statuses = (value ?? "").slice(0, 53).toUpperCase().replace(/[^PDX]/g, "X");
  return statuses.padEnd(53, "X");
}

async function retrieveAllRecords<T>(tableName: string, select: string[], operation: string): Promise<T[]> {
  const records: T[] = [];
  let skipToken: string | undefined;
  do {
    const result = await client.retrieveMultipleRecordsAsync<T>(tableName, {
      select,
      orderBy: ["ID asc"],
      top: 5000,
      ...(skipToken ? { skipToken } : {}),
    });
    records.push(...requiredData(result, operation));
    skipToken = result.skipToken;
  } while (skipToken);
  return records;
}

function mapTask(record: TaskRecord, index: number): MasterTask {
  return {
    id: index + 1,
    recordId: String(record.ID),
    year: optionalNumber(record.Year) ?? undefined,
    code: record.Code ?? "",
    parentCode: record.ParentCode || undefined,
    department: (record.Department ?? "EHS") as MasterTask["department"],
    program: record.Program ?? "",
    target: record.Target ?? "",
    phase: (record.Phase ?? "Plan") as MasterTask["phase"],
    status: (record.Status ?? "TO DO") as MasterTask["status"],
    pic: record.Pic ?? "",
    startDate: record.StartDate ?? "",
    endDate: record.EndDate ?? "",
    progress: optionalNumber(record.Progress) ?? 0,
    weeklyStatus: normalizeWeeklyStatus(record.WeeklyStatus),
    actualWeeklyStatus: normalizeWeeklyStatus(record.ActualWeeklyStatus),
  };
}

function mapAction(record: ActionRecord, index: number): ActionItem {
  return {
    id: index + 1,
    recordId: String(record.ID),
    year: optionalNumber(record.Year) ?? undefined,
    pillar: (record.Pillar ?? "EHS") as ActionItem["pillar"],
    code: record.Code ?? "",
    issue: record.Issue ?? "",
    rootCause: record.RootCause ?? "",
    action: record.ActionText ?? "",
    pic: record.Pic ?? "",
    dueDate: record.DueDate ?? "",
    status: (record.Status ?? "PENDING") as ActionItem["status"],
  };
}

function deduplicateActions(actions: ActionItem[]): ActionItem[] {
  const seenRecordIds = new Set<string>();
  const seenContent = new Set<string>();
  return actions.filter((item) => {
    const contentKey = [
      item.year,
      item.pillar,
      item.code,
      item.issue,
      item.rootCause,
      item.action,
      item.pic,
      item.dueDate,
      item.status,
    ].map((value) => String(value ?? "").trim()).join("\u001f");

    if (item.recordId && seenRecordIds.has(item.recordId)) return false;
    if (seenContent.has(contentKey)) return false;

    if (item.recordId) seenRecordIds.add(item.recordId);
    seenContent.add(contentKey);
    return true;
  });
}

function mapKpi(record: KpiRecord, index: number): KpiEntry {
  return {
    id: index + 1,
    recordId: String(record.ID),
    year: optionalNumber(record.Year) ?? new Date().getFullYear(),
    month: record.Month ?? "",
    pillar: (record.Pillar ?? "EHS") as KpiEntry["pillar"],
    name: record.KPIName ?? record.Name ?? "",
    target: record.Target ?? "",
    value: optionalNumber(record.Value),
    unit: record.Unit ?? "",
    plantNeedId: record.PlantNeedId || undefined,
    strategy: record.Strategy ?? "",
  };
}

function mapScore(record: ScoreRecord): ScoreRow {
  return {
    recordId: String(record.ID),
    year: optionalNumber(record.Year) ?? new Date().getFullYear(),
    month: record.Month ?? "",
    ehs: optionalNumber(record.Ehs),
    qa: optionalNumber(record.Qa),
    pro: optionalNumber(record.Pro),
    eng: optionalNumber(record.Eng),
    isce: optionalNumber(record.Isce),
    hr: optionalNumber(record.Hr),
    project: optionalNumber(record.Project),
  };
}

function mapPillarTeam(record: PillarTeamRecord, index: number): PillarTeamMember {
  return {
    id: index + 1,
    recordId: String(record.ID),
    pillar: record.Pillar ?? "",
    name: record.Name ?? "",
    businessLeadership: record.BusinessLeadership ?? "",
    responsibilities: record.Responsibilities ?? "",
    desiredLevel: record.DesiredLevel ?? "",
    qualificationStatus: record.QualificationStatus ?? "",
  };
}

function mapPlantNeed(record: PlantNeedRecord, index: number): PlantNeed {
  return {
    id: index + 1,
    recordId: String(record.ID),
    year: optionalNumber(record.Year) ?? new Date().getFullYear(),
    strategy: record.Strategy ?? "",
    iscTarget: record.IscTarget ?? "",
    sl1Target: record.Sl1Target ?? "",
  };
}

function mapVision(record: VisionRecord, index: number): VisionItem {
  return {
    id: index + 1,
    recordId: String(record.ID),
    title: record.Title ?? "",
    text: record.Text ?? "",
    sortOrder: optionalNumber(record.SortOrder) ?? index,
  };
}

function taskPayload(task: MasterTask) {
  return {
    Title: title(task.code || task.program, "Master Plan item"),
    Year: task.year ?? yearFromDate(task.startDate),
    Code: task.code,
    ParentCode: task.parentCode ?? "",
    Department: task.department,
    Program: task.program,
    Target: task.target,
    Phase: task.phase,
    Status: task.status,
    Pic: task.pic,
    StartDate: task.startDate,
    EndDate: task.endDate,
    Progress: task.progress,
    WeeklyStatus: normalizeWeeklyStatus(task.weeklyStatus),
    ActualWeeklyStatus: normalizeWeeklyStatus(task.actualWeeklyStatus),
  };
}

function actionPayload(item: ActionItem) {
  return {
    Title: title(item.code || item.issue, "Action Plan item"),
    Year: item.year ?? yearFromDate(item.dueDate),
    Pillar: item.pillar,
    Code: item.code,
    Issue: item.issue,
    RootCause: item.rootCause,
    ActionText: item.action,
    Pic: item.pic,
    DueDate: item.dueDate,
    Status: item.status,
  };
}

function kpiPayload(kpi: KpiEntry) {
  return {
    Title: title(kpi.name, `${kpi.pillar} ${kpi.month}`),
    Year: kpi.year,
    Month: kpi.month,
    PlantNeedId: kpi.plantNeedId ?? "",
    Strategy: kpi.strategy ?? "",
    KPIName: kpi.name,
    Target: kpi.target,
    Value: kpi.value,
    Unit: kpi.unit,
  };
}

function scorePayload(row: ScoreRow) {
  const year = row.year ?? 2026;
  return {
    Title: title(`${year} ${row.month}`, "Scorecard"),
    Year: year,
    Month: row.month,
    Ehs: row.ehs,
    Qa: row.qa,
    Pro: row.pro,
    Eng: row.eng,
    Isce: row.isce,
    Hr: row.hr,
    Project: row.project,
  };
}

function pillarTeamPayload(member: PillarTeamMember) {
  return {
    Title: title(member.name || member.pillar, "Pillar Team member"),
    Pillar: member.pillar,
    Name: member.name,
    BusinessLeadership: member.businessLeadership,
    Responsibilities: member.responsibilities,
    DesiredLevel: member.desiredLevel,
    QualificationStatus: member.qualificationStatus,
  };
}

function plantNeedPayload(item: PlantNeed) {
  return {
    Title: title(item.strategy, "Plant need"),
    Year: item.year,
    Strategy: item.strategy,
    IscTarget: item.iscTarget,
    Sl1Target: item.sl1Target,
  };
}

function visionPayload(item: VisionItem) {
  return {
    Title: title(item.title, "Vision item"),
    Text: item.text,
    SortOrder: item.sortOrder,
  };
}

async function retrieveTasks() {
  return (await retrieveAllRecords<TaskRecord>(sources.tasks, taskFields, "Load Master Plan")).map(mapTask);
}

async function retrieveActions() {
  const actions = (await retrieveAllRecords<ActionRecord>(sources.actions, actionFields, "Load Action Plan")).map(mapAction);
  return deduplicateActions(actions);
}

async function retrieveKpis() {
  return (await retrieveAllRecords<KpiRecord>(sources.kpis, kpiFields, "Load KPI")).map(mapKpi);
}

async function retrieveScores() {
  return (await retrieveAllRecords<ScoreRecord>(sources.scores, scoreFields, "Load Scorecard")).map(mapScore);
}

async function retrievePillarTeam() {
  return (await retrieveAllRecords<PillarTeamRecord>(sources.pillarTeam, pillarTeamFields, "Load Pillar Team")).map(mapPillarTeam);
}

async function retrievePlantNeeds() {
  return (await retrieveAllRecords<PlantNeedRecord>(sources.plantNeeds, plantNeedFields, "Load Plant Needs")).map(mapPlantNeed);
}

async function retrieveVision() {
  return (await retrieveAllRecords<VisionRecord>(sources.vision, visionFields, "Load Vision")).map(mapVision);
}

export async function loadSharePointData() {
  const [tasks, actions, kpis, scores] = await Promise.all([
    retrieveTasks(),
    retrieveActions(),
    retrieveKpis(),
    retrieveScores(),
  ]);
  const portalResults = await Promise.allSettled([
    retrievePillarTeam(),
    retrievePlantNeeds(),
    retrieveVision(),
  ]);
  const pillarTeam = portalResults[0].status === "fulfilled" ? portalResults[0].value : [];
  const plantNeeds = portalResults[1].status === "fulfilled" ? portalResults[1].value : [];
  const vision = portalResults[2].status === "fulfilled" ? portalResults[2].value : [];
  const portalErrors = portalResults
    .filter((result): result is PromiseRejectedResult => result.status === "rejected")
    .map((result) => result.reason instanceof Error ? result.reason.message : "SharePoint portal list request failed.");
  return { tasks, actions, kpis, scores, pillarTeam, plantNeeds, vision, portalErrors };
}

export async function saveTask(task: MasterTask) {
  if (task.recordId) {
    const result = await client.updateRecordAsync(sources.tasks, task.recordId, taskPayload(task));
    requiredData(result, "Update Master Plan");
    return;
  }
  const result = await client.createRecordAsync(sources.tasks, taskPayload(task));
  requiredData(result, "Create Master Plan");
}

export async function deleteTask(task: MasterTask) {
  await deleteRecord(sources.tasks, task.recordId, "Delete Master Plan");
}

export async function saveAction(item: ActionItem) {
  if (item.recordId) {
    const result = await client.updateRecordAsync(sources.actions, item.recordId, actionPayload(item));
    requiredData(result, "Update Action Plan");
    return;
  }
  const result = await client.createRecordAsync(sources.actions, actionPayload(item));
  requiredData(result, "Create Action Plan");
}

export async function deleteAction(item: ActionItem) {
  await deleteRecord(sources.actions, item.recordId, "Delete Action Plan");
}

export async function saveKpi(kpi: KpiEntry) {
  if (kpi.recordId) {
    const result = await client.updateRecordAsync(sources.kpis, kpi.recordId, kpiPayload(kpi));
    requiredData(result, "Update KPI");
    return;
  }
  const result = await client.createRecordAsync(sources.kpis, kpiPayload(kpi));
  requiredData(result, "Create KPI");
}

export async function deleteKpi(kpi: KpiEntry) {
  await deleteRecord(sources.kpis, kpi.recordId, "Delete KPI");
}

export async function saveScore(row: ScoreRow) {
  if (row.recordId) {
    const result = await client.updateRecordAsync(sources.scores, row.recordId, scorePayload(row));
    requiredData(result, "Update Scorecard");
    return;
  }
  const result = await client.createRecordAsync(sources.scores, scorePayload(row));
  requiredData(result, "Create Scorecard");
}

export async function savePillarTeam(member: PillarTeamMember) {
  if (member.recordId) {
    const result = await client.updateRecordAsync(sources.pillarTeam, member.recordId, pillarTeamPayload(member));
    requiredData(result, "Update Pillar Team");
    return;
  }
  const result = await client.createRecordAsync(sources.pillarTeam, pillarTeamPayload(member));
  requiredData(result, "Create Pillar Team");
}

export async function deletePillarTeam(member: PillarTeamMember) {
  await deleteRecord(sources.pillarTeam, member.recordId, "Delete Pillar Team");
}

export async function savePlantNeed(item: PlantNeed) {
  if (item.recordId) {
    const result = await client.updateRecordAsync(sources.plantNeeds, item.recordId, plantNeedPayload(item));
    requiredData(result, "Update Plant Needs");
    return;
  }
  const result = await client.createRecordAsync(sources.plantNeeds, plantNeedPayload(item));
  requiredData(result, "Create Plant Needs");
}

export async function deletePlantNeed(item: PlantNeed) {
  await deleteRecord(sources.plantNeeds, item.recordId, "Delete Plant Needs");
}

export async function saveVision(item: VisionItem) {
  if (item.recordId) {
    const result = await client.updateRecordAsync(sources.vision, item.recordId, visionPayload(item));
    requiredData(result, "Update Vision");
    return;
  }
  const result = await client.createRecordAsync(sources.vision, visionPayload(item));
  requiredData(result, "Create Vision");
}

export async function deleteVision(item: VisionItem) {
  await deleteRecord(sources.vision, item.recordId, "Delete Vision");
}

async function deleteRecord(tableName: string, recordId: string | undefined, operation: string) {
  if (!recordId) throw new Error(`${operation}: cannot delete an item without a SharePoint ID.`);
  const result = await client.deleteRecordAsync(tableName, recordId);
  requiredData(result, operation);
}
