export type Pillar = "EHS" | "QA" | "PRO" | "ENG" | "ISCE" | "HR" | "PROJECT";
export type PdcaPhase = "Plan" | "Do" | "Check" | "Act";
export type TaskStatus = "TO DO" | "DOING" | "DONE";
export type WeeklyStatus = "P" | "D" | "X";

export interface MasterTask {
  id: number;
  recordId?: string;
  year?: number;
  parentCode?: string;
  code: string;
  department: Pillar;
  program: string;
  target: string;
  phase: PdcaPhase;
  status: TaskStatus;
  pic: string;
  startDate: string;
  endDate: string;
  progress: number;
  weeklyStatus: string;
  actualWeeklyStatus: string;
}

export interface ActionItem {
  id: number;
  recordId?: string;
  year?: number;
  pillar: Pillar;
  code: string;
  issue: string;
  rootCause: string;
  action: string;
  pic: string;
  dueDate: string;
  status: "PENDING" | "DONE";
}

export interface KpiEntry {
  id: number;
  recordId?: string;
  year: number;
  month: string;
  pillar: Pillar;
  name: string;
  target: string;
  value: number | null;
  unit: string;
  plantNeedId?: string;
  strategy?: string;
}

export interface ScoreRow {
  recordId?: string;
  year?: number;
  month: string;
  ehs: number | null;
  qa: number | null;
  pro: number | null;
  eng: number | null;
  isce: number | null;
  hr: number | null;
  project: number | null;
}

export interface PillarTeamMember {
  id: number;
  recordId?: string;
  pillar: string;
  name: string;
  businessLeadership: string;
  responsibilities: string;
  desiredLevel: string;
  qualificationStatus: string;
}

export interface PlantNeed {
  id: number;
  recordId?: string;
  year: number;
  strategy: string;
  iscTarget: string;
  sl1Target: string;
}

export interface VisionItem {
  id: number;
  recordId?: string;
  title: string;
  text: string;
  sortOrder: number;
}
