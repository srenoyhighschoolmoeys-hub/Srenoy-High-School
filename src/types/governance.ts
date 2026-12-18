export type GovernanceRole = 'principal' | 'teacher';

export type BookColumnType = 'date' | 'text' | 'number' | 'select' | 'textarea';

export interface BookColumn {
  key: string;
  labelKm: string;
  labelEn: string;
  type: BookColumnType;
  options?: string[];
  required?: boolean;
}

export interface BookAppendixItem {
  code: string;
  part: 'ផ្នែកទី១' | 'ផ្នែកទី២' | 'ផ្នែកទី៣';
  titleKm: string;
  purposeKm: string;
}

export interface BookReferenceItem {
  code: string;
  group?: string;
  labelKm: string;
  detailKm?: string;
  url?: string;
}

export interface MoeysBookGuide {
  editionLabel: string;
  objectiveKm: string;
  part1TitleKm: string;
  part1Steps: string[];
  referenceSectionTitle?: string;
  referenceItems?: BookReferenceItem[];
  appendices: BookAppendixItem[];
  part3ReportTitleKm: string;
  part3FrequencyKm: string;
  signatories: string[];
  externalPortalUrl?: string;
  externalPortalLabel?: string;
}

export interface GovernanceBookConfig {
  id: string;
  code: string;
  role: GovernanceRole;
  order: number;
  titleKm: string;
  titleEn: string;
  descriptionKm: string;
  sheetName: string;
  supportsStudentPicker?: boolean;
  moeysGuide?: MoeysBookGuide;
  columns: BookColumn[];
}

export interface BookEntryRow {
  rowNumber: number;
  values: Record<string, string>;
}

export type StudentStatus = 'កំពុងសិក្សា' | 'ផ្អាកការសិក្សា' | 'ផ្លាស់ចេញ';

export interface Source1ColumnDef {
  index: number;
  colLetter: string;
  label: string;
}

export interface Source1MasterSummary {
  active: boolean;
  spreadsheetId: string;
  spreadsheetTitle: string;
  spreadsheetUrl: string;
  tabTitle: string;
  range: string;
  columns: Source1ColumnDef[];
  syncedAt: string;
}

export interface StudentRecord {
  rowNumber: number;
  studentId: string;
  fullName: string;
  gender: 'ប្រុស' | 'ស្រី';
  dob: string;
  gradeClass: string;
  guardianName: string;
  guardianPhone: string;
  status: StudentStatus;
  note: string;
  /** Full raw fields preserved verbatim from Authoritative Source 1 (all columns) */
  extraFields?: Record<string, string>;
}

export type AttendanceStatus = 'មករៀន' | 'ច្បាប់' | 'ឥតច្បាប់';

export interface AttendanceRecord {
  rowNumber: number;
  date: string;
  studentId: string;
  studentName: string;
  gradeClass: string;
  gender: string;
  status: AttendanceStatus;
  reason: string;
  recordedBy: string;
}

export interface DailyReportRecord {
  rowNumber: number;
  date: string;
  totalStudents: number;
  femaleStudents: number;
  presentCount: number;
  excusedCount: number;
  unexcusedCount: number;
  attendanceRate: number;
  classesReported: number;
  principalEntries: number;
  teacherEntries: number;
  highlights: string;
  generatedBy: string;
  timestamp: string;
}

export interface SheetTabInfo {
  sheetId: number;
  title: string;
  rowCount: number;
  columnCount: number;
}

export interface SpreadsheetSummary {
  spreadsheetId: string;
  title: string;
  spreadsheetUrl: string;
  tabs: SheetTabInfo[];
}

export interface SavedWorkbookBookmark {
  spreadsheetId: string;
  title: string;
  lastOpened: string;
}

export interface ConfirmActionRequest {
  title: string;
  description: string;
  spreadsheetTitle: string;
  sheetName: string;
  actionSummary: string;
  affectedCount?: number;
  isDestructive?: boolean;
  confirmLabel?: string;
  onConfirm: () => Promise<void>;
}

export type ActiveView =
  | 'dashboard'
  | 'students'
  | 'student-plans'
  | 'attendance'
  | 'principal-tables'
  | 'teacher-tables'
  | 'principal-books'
  | 'teacher-books'
  | 'appendices'
  | 'sheet-import'
  | 'reports'
  | 'users';

export type WorkspaceRoleFilter = 'all' | 'principal' | 'teacher';

export interface SchoolProfile {
  schoolName: string;
  province: string;
  district: string;
  academicYear: string;
  principalName: string;
  smcChairName: string;
}

export type UserRole = 'admin' | 'principal' | 'teacher' | 'pending';
export type UserAccountStatus = 'active' | 'pending' | 'suspended';
export type PortalMode = 'principal' | 'teacher';

export interface SchoolUserAccount {
  uid: string;
  email: string;
  displayName: string;
  role: UserRole;
  status: UserAccountStatus;
  requestedRole: PortalMode;
  assignedClass: string;
  subject: string;
  phone: string;
  inviteId: string;
  lastLoginAt: string | null;
  createdAt: string | null;
  updatedAt: string | null;
}

export interface StaffInvite {
  inviteId: string;
  email: string;
  displayName: string;
  role: 'principal' | 'teacher';
  assignedClass: string;
  subject: string;
  status: 'active' | 'revoked';
  createdBy: string;
  createdAt: string | null;
  updatedAt: string | null;
}

export interface SchoolCloudConfig extends SchoolProfile {
  configId: 'primary';
  spreadsheetId: string;
  spreadsheetTitle: string;
  dualSourceConfigJson?: string;
  updatedBy: string;
  createdAt: string | null;
  updatedAt: string | null;
}

export interface LoginLogEntry {
  logId: string;
  uid: string;
  email: string;
  displayName: string;
  role: UserRole;
  portalMode: PortalMode;
  action: 'login' | 'logout';
  createdAt: string | null;
}


