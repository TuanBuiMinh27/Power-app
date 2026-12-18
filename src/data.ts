import type { ActionItem, MasterTask, ScoreRow, KpiEntry } from "./types";

const seedMasterTasks: Omit<MasterTask, "weeklyStatus" | "actualWeeklyStatus">[] = [
  { id: 1, code: "EHS26.01.1", department: "EHS", program: "Deploy the Annual Occupational Health and Safety Plan", target: "90% completion", phase: "Do", status: "DOING", pic: "Gió", startDate: "2026-01-26", endDate: "2026-12-26", progress: 68 },
  { id: 2, code: "EHS26.02.3", department: "EHS", program: "Fix unsafe condition / act observation records", target: "97% CR", phase: "Do", status: "DOING", pic: "All dept", startDate: "2026-01-26", endDate: "2026-12-26", progress: 91 },
  { id: 3, code: "QA26.01.1", department: "QA", program: "Finished Product Index FPI", target: "99.96%", phase: "Do", status: "DOING", pic: "Ngọc", startDate: "2026-01-01", endDate: "2026-12-01", progress: 100 },
  { id: 4, code: "QA26.02.5", department: "QA", program: "BBQFS behavior-based quality & food safety", target: "216 OB/year", phase: "Do", status: "DOING", pic: "Ngọc", startDate: "2026-01-01", endDate: "2026-12-01", progress: 37 },
  { id: 5, code: "PRO.AS.26.01.02", department: "PRO", program: "Reduce shrink film thickness", target: "45 to 42 to 40 mic", phase: "Do", status: "DOING", pic: "Vàng", startDate: "2026-04-01", endDate: "2026-05-31", progress: 75 },
  { id: 6, code: "PL-PRO.26.02", department: "PRO", program: "OEE of Plant 2", target: "83.40%", phase: "Check", status: "DOING", pic: "Vàng & Tuấn", startDate: "2026-01-01", endDate: "2026-12-31", progress: 82 },
  { id: 7, code: "ENG_AS.26.01", department: "ENG", program: "Increase Xform production speed", target: "36,000 bph", phase: "Act", status: "DONE", pic: "Trung", startDate: "2026-06-01", endDate: "2026-07-16", progress: 100 },
  { id: 8, code: "ENG_AS.26.03", department: "ENG", program: "Reduce air conveyor downtime", target: "-28%", phase: "Check", status: "DONE", pic: "Trung", startDate: "2026-01-01", endDate: "2026-12-31", progress: 100 },
  { id: 9, code: "ISCE26.01.01", department: "ISCE", program: "Establish lubrication management system", target: "100% EO training", phase: "Do", status: "DOING", pic: "BEC team", startDate: "2026-03-01", endDate: "2027-03-01", progress: 50 },
  { id: 10, code: "ISCE26.01.03", department: "ISCE", program: "Identify and correct lubrication defects", target: "-80% oil/grease leakage", phase: "Do", status: "DOING", pic: "BEC team", startDate: "2026-04-01", endDate: "2027-04-01", progress: 50 },
  { id: 11, code: "PROJECT26.01.01", department: "PROJECT", program: "Hoist and feeding screw for sugar jumbo bag", target: "Meet commitment", phase: "Plan", status: "TO DO", pic: "Mr Vàng", startDate: "2026-03-01", endDate: "2027-03-01", progress: 20 },
  { id: 12, code: "PROJECT26.01.06", department: "PROJECT", program: "Digitization for Aseptic - rollout P2", target: "Meet commitment", phase: "Do", status: "DOING", pic: "Mr Vàng", startDate: "2026-03-01", endDate: "2027-03-01", progress: 45 },
];

export const masterTasks: MasterTask[] = seedMasterTasks.map((task) => ({
  weeklyStatus: "X".repeat(53),
  actualWeeklyStatus: "X".repeat(53),
  ...task,
}));

export const actionItems: ActionItem[] = [
  { id: 1, pillar: "EHS", code: "EHS26.02.3", issue: "CR target is below 97%", rootCause: "Some issues require time and budget", action: "Track in DSU to drive improvement across departments", pic: "All dept", dueDate: "2026-03-31", status: "PENDING" },
  { id: 2, pillar: "QA", code: "QA26.03.2", issue: "C2 Green Tea Lemon label does not clearly show the production date", rootCause: "The label gets stuck and shrinks with temperature changes", action: "Trial a 106mm label roll and change the labelling position", pic: "Mr Vang / Mr Trung / Mrs Ngoc", dueDate: "2026-05-30", status: "PENDING" },
  { id: 3, pillar: "QA", code: "QA26.02.5", issue: "Complaint OPP tape mixed in Chicken Leg Pellet", rootCause: "Tape cores are mixed in during manual packing", action: "Train employees and deploy a tape dispenser", pic: "Mr Tuan / Mr Trung", dueDate: "2026-03-30", status: "DONE" },
  { id: 4, pillar: "PRO", code: "PRO.AS.26.01.02", issue: "Follow up trial shrink film 40mic", rootCause: "Waiting for material approval", action: "PO issue in 08/04/26", pic: "Nguyen Van Vang", dueDate: "2026-04-08", status: "PENDING" },
  { id: 5, pillar: "ENG", code: "ENG01.26.01", issue: "Xform < 32,000 preforms/hour", rootCause: "Scale buildup and contamination in cooling plate", action: "Wait O-rings, open 96 bowls, replace O-rings", pic: "Team ENG", dueDate: "2026-06-15", status: "DONE" },
  { id: 6, pillar: "ISCE", code: "ISCE26.01.01", issue: "Add lubrication tasks to CIL / time-based PM", rootCause: "Lubrication task not standardized", action: "Integrate lubrication tasks into CIL and PM system", pic: "ENG, BEC Team", dueDate: "2026-05-30", status: "PENDING" },
  { id: 7, pillar: "PROJECT", code: "PROJECT04", issue: "CER implementation postponed", rootCause: "CER 101743 pending approval", action: "Mr Vince meeting with Ms Caren", pic: "Mr Vince", dueDate: "2026-10-03", status: "DONE" },
];

export const scoreRows: ScoreRow[] = [
  { month: "Jan", ehs: 92, qa: 96, pro: 81, eng: 76, isce: 86, hr: null, project: 25 },
  { month: "Feb", ehs: 94, qa: 97, pro: 84, eng: 82, isce: 88, hr: null, project: 25 },
  { month: "Mar", ehs: 96, qa: 98, pro: 83, eng: 83, isce: 87, hr: null, project: 38 },
  { month: "Apr", ehs: 93, qa: 97, pro: null, eng: 76, isce: null, hr: null, project: 38 },
  { month: "May", ehs: null, qa: null, pro: 75, eng: null, isce: null, hr: null, project: 40 },
  { month: "Jun", ehs: null, qa: null, pro: 76, eng: null, isce: null, hr: null, project: 41 },
  { month: "Jul", ehs: null, qa: null, pro: 35, eng: null, isce: null, hr: null, project: 60 },
  { month: "Aug", ehs: null, qa: null, pro: null, eng: null, isce: null, hr: null, project: 64 },
  { month: "Sep", ehs: null, qa: null, pro: null, eng: null, isce: null, hr: null, project: 69 },
  { month: "Oct", ehs: null, qa: null, pro: null, eng: null, isce: null, hr: null, project: 69 },
  { month: "Nov", ehs: null, qa: null, pro: null, eng: null, isce: null, hr: null, project: 72 },
  { month: "Dec", ehs: null, qa: null, pro: null, eng: null, isce: null, hr: null, project: null },
];
