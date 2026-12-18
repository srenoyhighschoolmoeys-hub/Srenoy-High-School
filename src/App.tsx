import React, { useCallback, useEffect, useMemo, useState } from 'react';
import { User } from 'firebase/auth';
import {
  LayoutDashboard,
  Users,
  CheckSquare,
  Briefcase,
  BookOpen,
  FileBarChart2,
  RefreshCw,
  ExternalLink,
  FolderSync,
  LogOut,
  Menu,
  X,
  Loader2,
  CheckCircle2,
  AlertCircle,
  Shield,
  Layers,
  FileDown,
  Search,
  PanelLeftClose,
  PanelLeftOpen,
  Target,
  ChevronDown,
  ChevronRight,
  Settings,
} from 'lucide-react';
import {
  ActiveView,
  AttendanceRecord,
  BookEntryRow,
  ConfirmActionRequest,
  DailyReportRecord,
  GovernanceBookConfig,
  PortalMode,
  SavedWorkbookBookmark,
  SchoolProfile,
  SchoolUserAccount,
  Source1ColumnDef,
  Source1MasterSummary,
  SpreadsheetSummary,
  StudentRecord,
  WorkspaceRoleFilter,
} from './types/governance';
import {
  CORE_SHEET_NAMES,
  DEFAULT_GOVERNANCE_BOOKS,
  getAllRequiredSheetSpecs,
  loadBookConfigsForSpreadsheet,
  saveBookConfigsForSpreadsheet,
} from './data/governanceBooks';
import {
  getDefaultSchoolProfile,
  loadSchoolProfile,
  saveSchoolProfile,
} from './data/schoolProfile';
import {
  clearCachedToken,
  googleSignIn,
  initAuth,
  logout,
  reauthorizeGoogleSheets,
} from './services/googleAuth';
import {
  DiagnosedSheetsError,
  SheetsApiError,
  appendRows,
  batchReadSheets,
  clearActiveSpreadsheetId,
  createSchoolGovernanceWorkbook,
  deleteRow,
  diagnoseSheetsError,
  getLastActiveSpreadsheetId,
  getSpreadsheetMetadata,
  initializeMissingTabs,
  loadWorkbookBookmarks,
  parseAttendance,
  parseBookRows,
  parseDailyReports,
  saveWorkbookBookmark,
  serializeAttendance,
  serializeBookRow,
  serializeDailyReport,
  serializeStudentForColumns,
  syncStudentsTabWithExactColumns,
  updateRow,
  updateSheetHeaders,
} from './services/googleSheets';
import {
  fetchAuthoritativeSource1Students,
  hasConfiguredDualSources,
  hydrateDualSourceConfigFromCloud,
  loadDualSourceConfig,
  markDualSourceCloudSynced,
  parseDualSourceConfigJson,
  parseSource1RawToMasterStudents,
  registerDualSourceCloudSync,
  sanitizeDualSourceConfig,
  serializeDualSourceConfig,
} from './services/source1MasterStudents';
import { SignedOutLanding } from './components/SignedOutLanding';
import { PendingAccessScreen } from './components/PendingAccessScreen';
import { WorkbookConnector } from './components/WorkbookConnector';
import { ConfirmSheetActionModal } from './components/ConfirmSheetActionModal';
import { DashboardAnalytics } from './components/DashboardAnalytics';
import { StudentsManager } from './components/StudentsManager';
import { DailyAttendanceView } from './components/DailyAttendanceView';
import { GovernanceBooksView } from './components/GovernanceBooksView';
import { DailyReportsView } from './components/DailyReportsView';
import { SchoolProfileModal } from './components/SchoolProfileModal';
import { UsersManagementView } from './components/UsersManagementView';
import { AppendicesHubView } from './components/AppendicesHubView';
import { SheetDataImporterView } from './components/SheetDataImporterView';
import { CommandPaletteModal } from './components/CommandPaletteModal';
import {
  getRoleLabelKm,
  isManagerRole,
  listSchoolUsers,
  loadSchoolCloudConfig,
  recordAuthEvent,
  refreshMyUserAccount,
  resolveOrCreateUserAccount,
  saveSchoolCloudConfig,
  saveSchoolCloudDualSourceConfig,
  updateOwnUserProfile,
} from './services/schoolUsers';

const KH_DIGITS_APP = ['០', '១', '២', '៣', '៤', '៥', '៦', '៧', '៨', '៩'];
const KH_DAYS_APP = ['អាទិត្យ', 'ចន្ទ', 'អង្គារ', 'ពុធ', 'ព្រហស្បតិ៍', 'សុក្រ', 'សៅរ៍'];
const KH_MONTHS_APP = [
  'មករា',
  'កុម្ភៈ',
  'មីនា',
  'មេសា',
  'ឧសភា',
  'មិថុនា',
  'កក្កដា',
  'សីហា',
  'កញ្ញា',
  'តុលា',
  'វិច្ឆិកា',
  'ធ្នូ',
];

function toKhDigits(val: number | string): string {
  return String(val).replace(/[0-9]/g, (d) => KH_DIGITS_APP[Number(d)] || d);
}

function formatKhmerDateAndClock(now: Date): { dateKm: string; clock: string } {
  const dayName = KH_DAYS_APP[now.getDay()];
  const dayNum = toKhDigits(now.getDate());
  const monthName = KH_MONTHS_APP[now.getMonth()];
  const yearKm = toKhDigits(now.getFullYear());
  const pad2 = (n: number) => String(n).padStart(2, '0');
  return {
    dateKm: `ថ្ងៃ${dayName} ទី${dayNum} ខែ${monthName} ${yearKm}`,
    clock: `${pad2(now.getHours())}:${pad2(now.getMinutes())}:${pad2(now.getSeconds())}`,
  };
}

const NAV_ITEMS: Array<{
  id: ActiveView;
  label: string;
  group: 'principal' | 'teacher';
  icon: React.ComponentType<{ className?: string }>;
  tileBg: string;
  managerOnly?: boolean;
}> = [
  // ១. មុខងារធំទី១៖ គណៈគ្រប់គ្រង
  { id: 'principal-tables', label: 'តារាងឧបសម្ព័ន្ធ គណៈគ្រប់គ្រង', group: 'principal', icon: Layers, tileBg: 'bg-emerald-500', managerOnly: true },
  { id: 'principal-books', label: 'សៀវភៅនាយក (៦ ក្បាល)', group: 'principal', icon: Briefcase, tileBg: 'bg-blue-600', managerOnly: true },
  { id: 'dashboard', label: 'ផ្ទាំងវិភាគប្រចាំថ្ងៃ', group: 'principal', icon: LayoutDashboard, tileBg: 'bg-cyan-500' },
  { id: 'sheet-import', label: 'តភ្ជាប់ & ទាញពី Sheets', group: 'principal', icon: FileDown, tileBg: 'bg-violet-500' },
  { id: 'reports', label: 'របាយការណ៍ប្រចាំថ្ងៃ', group: 'principal', icon: FileBarChart2, tileBg: 'bg-teal-500' },
  { id: 'users', label: 'គ្រប់គ្រងគណនី និងសិទ្ធិ', group: 'principal', icon: Shield, tileBg: 'bg-amber-500', managerOnly: true },

  // ២. មុខងារធំទី២៖ គ្រូបង្រៀន និងសៀវភៅសិស្ស
  { id: 'teacher-tables', label: 'តារាងគ្រូ & សៀវភៅសិស្ស', group: 'teacher', icon: Target, tileBg: 'bg-emerald-500' },
  { id: 'teacher-books', label: 'សៀវភៅគ្រូបង្រៀន (៦ ក្បាល)', group: 'teacher', icon: BookOpen, tileBg: 'bg-indigo-500' },
  { id: 'students', label: 'ទិន្នន័យសិស្ស', group: 'teacher', icon: Users, tileBg: 'bg-blue-500' },
  { id: 'attendance', label: 'វត្តមានប្រចាំថ្ងៃ', group: 'teacher', icon: CheckSquare, tileBg: 'bg-orange-500' },
];

const NAV_GROUP_META: Record<
  'principal' | 'teacher',
  { label: string; tileBg: string; icon: React.ComponentType<{ className?: string }> }
> = {
  principal: { label: 'គណៈគ្រប់គ្រង', tileBg: 'bg-blue-600', icon: Briefcase },
  teacher: { label: 'គ្រូបង្រៀន', tileBg: 'bg-emerald-600', icon: BookOpen },
};

export default function App() {
  // Auth & RBAC state (strictly gated per workspace-integration & Firebase RBAC guidelines)
  const [isCheckingAuth, setIsCheckingAuth] = useState(true);
  const [needsAuth, setNeedsAuth] = useState(true);
  const [token, setToken] = useState<string | null>(null);
  const [user, setUser] = useState<User | null>(null);
  const [selectedPortal, setSelectedPortal] = useState<PortalMode>('principal');
  const [userAccount, setUserAccount] = useState<SchoolUserAccount | null>(null);
  const [isResolvingAccount, setIsResolvingAccount] = useState(false);
  const [pendingUsersCount, setPendingUsersCount] = useState(0);
  const [isLoggingIn, setIsLoggingIn] = useState(false);
  const [authNotice, setAuthNotice] = useState<string | null>(null);

  // Connected Google Spreadsheet & live data state
  const [spreadsheet, setSpreadsheet] = useState<SpreadsheetSummary | null>(null);
  const [showConnector, setShowConnector] = useState(false);
  const [bookmarks, setBookmarks] = useState<SavedWorkbookBookmark[]>(() =>
    loadWorkbookBookmarks()
  );
  const [books, setBooks] = useState<GovernanceBookConfig[]>(DEFAULT_GOVERNANCE_BOOKS);

  const [students, setStudents] = useState<StudentRecord[]>([]);
  const [source1Master, setSource1Master] = useState<Source1MasterSummary | null>(null);
  const [systemStudentColumns, setSystemStudentColumns] = useState<Source1ColumnDef[]>([]);
  const [attendanceRecords, setAttendanceRecords] = useState<AttendanceRecord[]>([]);
  const [dailyReports, setDailyReports] = useState<DailyReportRecord[]>([]);
  const [bookEntriesMap, setBookEntriesMap] = useState<Record<string, BookEntryRow[]>>({});
  const [bookSheetHeadersMap, setBookSheetHeadersMap] = useState<Record<string, string[]>>({});

  // UI navigation & feedback state
  const [activeView, setActiveView] = useState<ActiveView>('dashboard');
  const [selectedDate, setSelectedDate] = useState<string>(() =>
    new Date().toISOString().slice(0, 10)
  );
  const [roleFilter, setRoleFilter] = useState<WorkspaceRoleFilter>('all');
  const [selectedPrincipalBookId, setSelectedPrincipalBookId] = useState('principal-1');
  const [selectedTeacherBookId, setSelectedTeacherBookId] = useState('teacher-1');
  const [requestedBookSection, setRequestedBookSection] = useState<'part2' | 'part3' | undefined>(
    undefined
  );
  const [requestedSectionNonce, setRequestedSectionNonce] = useState(0);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);
  const [sidebarSearch, setSidebarSearch] = useState('');
  const [expandedGroups, setExpandedGroups] = useState<{ principal: boolean; teacher: boolean }>({
    principal: true,
    teacher: true,
  });
  const [nowDate, setNowDate] = useState<Date>(() => new Date());
  const [isCommandOpen, setIsCommandOpen] = useState(false);
  const [schoolProfile, setSchoolProfile] = useState<SchoolProfile>(() =>
    getDefaultSchoolProfile('សាលារៀន')
  );
  const [isSchoolProfileOpen, setIsSchoolProfileOpen] = useState(false);

  // Live clock for top bar
  useEffect(() => {
    const timer = window.setInterval(() => setNowDate(new Date()), 1000);
    return () => window.clearInterval(timer);
  }, []);

  // Global Cmd+K / Ctrl+K shortcut for Quick Command Palette
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        setIsCommandOpen((prev) => !prev);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  const [isLoadingData, setIsLoadingData] = useState(false);
  const [connectorError, setConnectorError] = useState<string | null>(null);
  const [connectorDiagnosedError, setConnectorDiagnosedError] =
    useState<DiagnosedSheetsError | null>(null);
  const [banner, setBanner] = useState<{ type: 'success' | 'error'; message: string } | null>(null);
  const [confirmRequest, setConfirmRequest] = useState<ConfirmActionRequest | null>(null);

  const handleApiError = useCallback(
    (err: unknown, fallbackMsg: string, spreadsheetId?: string) => {
      if (err instanceof SheetsApiError && err.status === 401) {
        clearCachedToken();
        setToken(null);
        setNeedsAuth(true);
        setAuthNotice('សម័យភ្ជាប់ Google Sheets បានផុតកំណត់។ សូមចូលគណនី Google ម្តងទៀត។');
        return;
      }
      const diagnosed = diagnoseSheetsError(err, user?.email || userAccount?.email, spreadsheetId);
      setBanner({ type: 'error', message: `${diagnosed.titleKm} — ${diagnosed.detailKm}` });
      setConnectorError(diagnosed.detailKm || fallbackMsg);
      setConnectorDiagnosedError(diagnosed);
    },
    [user?.email, userAccount?.email]
  );

  const handleReauthorizeSheets = useCallback(async (): Promise<string | null> => {
    try {
      const res = await reauthorizeGoogleSheets();
      if (res) {
        setToken(res.accessToken);
        setUser(res.user);
        setConnectorError(null);
        setConnectorDiagnosedError(null);
        setBanner({
          type: 'success',
          message: `បានផ្តល់សិទ្ធិ Google Sheets ថ្មីដោយជោគជ័យ (${res.user.email || 'Google'})។ សូមសាកល្បងភ្ជាប់ឯកសារម្តងទៀត!`,
        });
        return res.accessToken;
      }
      return null;
    } catch (err) {
      const msg =
        err instanceof Error
          ? err.message
          : 'ការផ្តល់សិទ្ធិ Google Sheets ត្រូវបានបោះបង់ ឬត្រូវបានរារាំង Pop-up។ សូមសាកល្បងម្តងទៀត។';
      setBanner({ type: 'error', message: msg });
      return null;
    }
  }, []);

  const loadWorkbookData = useCallback(
    async (
      accessToken: string,
      summary: SpreadsheetSummary,
      bookConfigs: GovernanceBookConfig[]
    ) => {
      setIsLoadingData(true);
      try {
        const existingTabTitles = new Set(summary.tabs.map((t) => t.title));
        const tabsToRead = new Set<string>();

        if (existingTabTitles.has(CORE_SHEET_NAMES.STUDENTS)) {
          tabsToRead.add(CORE_SHEET_NAMES.STUDENTS);
        }
        if (existingTabTitles.has(CORE_SHEET_NAMES.ATTENDANCE)) {
          tabsToRead.add(CORE_SHEET_NAMES.ATTENDANCE);
        }
        if (existingTabTitles.has(CORE_SHEET_NAMES.REPORTS)) {
          tabsToRead.add(CORE_SHEET_NAMES.REPORTS);
        }
        bookConfigs.forEach((b) => {
          if (existingTabTitles.has(b.sheetName)) {
            tabsToRead.add(b.sheetName);
          }
        });

        const sheetValues = await batchReadSheets(
          accessToken,
          summary.spreadsheetId,
          Array.from(tabsToRead)
        );

        const rawSystemStudentRows = existingTabTitles.has(CORE_SHEET_NAMES.STUDENTS)
          ? sheetValues[CORE_SHEET_NAMES.STUDENTS] || []
          : [];
        const parsedSystemStudents =
          rawSystemStudentRows.length > 0
            ? parseSource1RawToMasterStudents({
                rawRows: rawSystemStudentRows,
                firstRowIsHeader: true,
                rangeStr: 'A1',
                tabTitle: CORE_SHEET_NAMES.STUDENTS,
              })
            : { columns: [], students: [], colMap: {} };

        setSystemStudentColumns(parsedSystemStudents.columns);
        const fallbackWorkbookStudents = parsedSystemStudents.students;

        // Source 1 is the Authoritative Master Student Directory when configured
        try {
          const masterResult = await fetchAuthoritativeSource1Students(accessToken, summary);
          if (masterResult && masterResult.students.length > 0) {
            setStudents(masterResult.students);
            setSource1Master(masterResult.summary);
          } else {
            setStudents(fallbackWorkbookStudents);
            setSource1Master(null);
          }
        } catch {
          setStudents(fallbackWorkbookStudents);
          setSource1Master(null);
        }

        setAttendanceRecords(
          existingTabTitles.has(CORE_SHEET_NAMES.ATTENDANCE)
            ? parseAttendance(sheetValues[CORE_SHEET_NAMES.ATTENDANCE] || [])
            : []
        );
        setDailyReports(
          existingTabTitles.has(CORE_SHEET_NAMES.REPORTS)
            ? parseDailyReports(sheetValues[CORE_SHEET_NAMES.REPORTS] || [])
            : []
        );

        const nextBookMap: Record<string, BookEntryRow[]> = {};
        const nextHeadersMap: Record<string, string[]> = {};
        bookConfigs.forEach((b) => {
          const rawRows = existingTabTitles.has(b.sheetName)
            ? sheetValues[b.sheetName] || []
            : [];
          nextBookMap[b.id] = parseBookRows(rawRows, b);
          nextHeadersMap[b.id] = rawRows[0] || [];
        });
        setBookEntriesMap(nextBookMap);
        setBookSheetHeadersMap(nextHeadersMap);
      } catch (err) {
        handleApiError(err, 'មិនអាចទាញយកទិន្នន័យពី Google Sheets បានទេ។');
      } finally {
        setIsLoadingData(false);
      }
    },
    [handleApiError]
  );

  const connectSpreadsheetById = useCallback(
    async (
      accessToken: string,
      spreadsheetId: string,
      accountOverride?: SchoolUserAccount | null
    ) => {
      setIsLoadingData(true);
      setConnectorError(null);
      setConnectorDiagnosedError(null);
      try {
        const meta = await getSpreadsheetMetadata(accessToken, spreadsheetId);
        const loadedBooks = loadBookConfigsForSpreadsheet(meta.spreadsheetId);
        const localProfile = loadSchoolProfile(meta.spreadsheetId, meta.title);
        setSpreadsheet(meta);
        setBooks(loadedBooks);
        setSchoolProfile((prev) =>
          prev.province || prev.district || prev.principalName ? prev : localProfile
        );
        setShowConnector(false);
        setBookmarks(saveWorkbookBookmark(meta.spreadsheetId, meta.title));
        await loadWorkbookData(accessToken, meta, loadedBooks);

        const activeAccount = accountOverride ?? userAccount;
        if (activeAccount && activeAccount.status === 'active' && isManagerRole(activeAccount.role)) {
          void saveSchoolCloudConfig(
            activeAccount.uid,
            localProfile,
            meta.spreadsheetId,
            meta.title
          ).catch(() => {});
        }
      } catch (err) {
        handleApiError(
          err,
          'មិនអាចភ្ជាប់ទៅកាន់ Google Sheet នេះបានទេ។ សូមពិនិត្យតំណភ្ជាប់ ឬសិទ្ធិចូលប្រើ។',
          spreadsheetId
        );
      } finally {
        setIsLoadingData(false);
      }
    },
    [handleApiError, loadWorkbookData, userAccount]
  );

  // Initialize Firebase Auth listener
  useEffect(() => {
    const unsubscribe = initAuth(
      (signedInUser, accessToken) => {
        setUser(signedInUser);
        setToken(accessToken);
        setNeedsAuth(false);
        setIsCheckingAuth(false);
      },
      () => {
        setUser(null);
        setToken(null);
        setUserAccount(null);
        setNeedsAuth(true);
        setIsCheckingAuth(false);
      }
    );
    return unsubscribe;
  }, []);

  // Hydrate shared school cloud config & pending count whenever an active staff user is resolved
  const hydrateActiveSession = useCallback(
    async (accessToken: string, account: SchoolUserAccount) => {
      if (account.role === 'teacher') {
        setRoleFilter('teacher');
        setActiveView((prev) =>
          prev === 'principal-books' || prev === 'principal-tables' || prev === 'users'
            ? 'teacher-tables'
            : prev
        );
      }

      let cloudSpreadsheetId = '';
      try {
        const cloudConfig = await loadSchoolCloudConfig();
        const localDual = sanitizeDualSourceConfig(loadDualSourceConfig());
        const cloudDual = parseDualSourceConfigJson(cloudConfig?.dualSourceConfigJson);

        if (cloudConfig) {
          const hydratedProfile: SchoolProfile = {
            schoolName: cloudConfig.schoolName,
            province: cloudConfig.province,
            district: cloudConfig.district,
            academicYear: cloudConfig.academicYear,
            principalName: cloudConfig.principalName,
            smcChairName: cloudConfig.smcChairName,
          };
          setSchoolProfile(hydratedProfile);
          cloudSpreadsheetId = cloudConfig.spreadsheetId;

          if (hasConfiguredDualSources(cloudDual)) {
            hydrateDualSourceConfigFromCloud(cloudDual!);
          }

          // If a Manager has Source 1/2/3 configured locally (e.g. from AI Studio) that isn't yet in Firestore,
          // push it automatically to Firestore so Vercel & all devices share the exact same sources.
          if (
            isManagerRole(account.role) &&
            hasConfiguredDualSources(localDual) &&
            (!cloudDual?.studentSheetId || !cloudDual?.scoreSheetId || !cloudDual?.homeroomTeacherTab)
          ) {
            const mergedDual = sanitizeDualSourceConfig({
              ...localDual,
              ...(cloudDual || {}),
            });
            const serialized = serializeDualSourceConfig(mergedDual);
            markDualSourceCloudSynced(mergedDual);
            void saveSchoolCloudDualSourceConfig(
              account.uid,
              serialized,
              hydratedProfile,
              {
                id: cloudConfig.spreadsheetId,
                title: cloudConfig.spreadsheetTitle,
              }
            ).catch(() => {});
          }
        } else if (isManagerRole(account.role) && hasConfiguredDualSources(localDual)) {
          const serialized = serializeDualSourceConfig(localDual);
          markDualSourceCloudSynced(localDual);
          void saveSchoolCloudDualSourceConfig(
            account.uid,
            serialized,
            schoolProfile,
            {
              id: getLastActiveSpreadsheetId() || '',
              title: schoolProfile.schoolName || 'សាលារៀន',
            }
          ).catch(() => {});
        }
      } catch {
        // Non-fatal if schoolConfig has not been initialized yet
      }

      if (isManagerRole(account.role)) {
        try {
          const allUsers = await listSchoolUsers();
          setPendingUsersCount(allUsers.filter((u) => u.status === 'pending').length);
        } catch {
          // Non-fatal
        }
      }

      const targetSheetId = getLastActiveSpreadsheetId() || cloudSpreadsheetId;
      if (targetSheetId) {
        await connectSpreadsheetById(accessToken, targetSheetId, account);
      }
    },
    [connectSpreadsheetById, schoolProfile]
  );

  // Continuously sync any Source 1–3 configuration changes made by Principal/Admin to Firestore cloud
  useEffect(() => {
    if (!userAccount || userAccount.status !== 'active' || !isManagerRole(userAccount.role)) {
      registerDualSourceCloudSync(null);
      return;
    }
    registerDualSourceCloudSync((cfg) => {
      const serialized = serializeDualSourceConfig(cfg);
      void saveSchoolCloudDualSourceConfig(
        userAccount.uid,
        serialized,
        schoolProfile,
        spreadsheet
          ? { id: spreadsheet.spreadsheetId, title: spreadsheet.title }
          : undefined
      ).catch(() => {});
    });
    return () => registerDualSourceCloudSync(null);
  }, [userAccount, schoolProfile, spreadsheet]);

  // Resolve Firestore RBAC profile if Firebase session restored without handleLogin
  useEffect(() => {
    if (!user || !token || needsAuth || userAccount || isResolvingAccount || isLoggingIn) return;
    let cancelled = false;
    setIsResolvingAccount(true);
    resolveOrCreateUserAccount(user, selectedPortal)
      .then(async (account) => {
        if (cancelled) return;
        setUserAccount(account);
        if (account.status === 'active') {
          await hydrateActiveSession(token, account);
        }
      })
      .catch(() => {
        if (!cancelled) {
          setAuthNotice('មិនអាចផ្ទៀងផ្ទាត់សិទ្ធិគណនីនៅក្នុងប្រព័ន្ធបានទេ។ សូមចូលម្តងទៀត។');
          setNeedsAuth(true);
        }
      })
      .finally(() => {
        if (!cancelled) setIsResolvingAccount(false);
      });
    return () => {
      cancelled = true;
    };
  }, [
    user,
    token,
    needsAuth,
    userAccount,
    isResolvingAccount,
    isLoggingIn,
    selectedPortal,
    hydrateActiveSession,
  ]);

  const handleLogin = async (portalMode: PortalMode) => {
    setSelectedPortal(portalMode);
    setIsLoggingIn(true);
    setAuthNotice(null);
    try {
      const result = await googleSignIn();
      if (result) {
        setIsResolvingAccount(true);
        const account = await resolveOrCreateUserAccount(result.user, portalMode);
        setToken(result.accessToken);
        setUser(result.user);
        setUserAccount(account);
        setNeedsAuth(false);

        void recordAuthEvent(account, portalMode, 'login').catch(() => {});

        if (account.status === 'active') {
          await hydrateActiveSession(result.accessToken, account);
        }
      }
    } catch (err) {
      setAuthNotice(
        err instanceof Error && err.message
          ? err.message
          : 'ការចូលគណនីត្រូវបានបោះបង់ ឬរារាំងដោយកម្មវិធីរុករក។ សូមអនុញ្ញាតផ្ទាំង Pop-up រួចព្យាយាមម្តងទៀត។'
      );
    } finally {
      setIsLoggingIn(false);
      setIsResolvingAccount(false);
    }
  };

  const handleRecheckApproval = async () => {
    if (!user || !token) return;
    setIsResolvingAccount(true);
    try {
      const updated = await resolveOrCreateUserAccount(user, selectedPortal);
      const fresh = (await refreshMyUserAccount(user.uid)) || updated;
      setUserAccount(fresh);
      if (fresh.status === 'active') {
        await hydrateActiveSession(token, fresh);
      }
    } finally {
      setIsResolvingAccount(false);
    }
  };

  const handleUpdatePendingProfile = async (updates: {
    displayName: string;
    requestedRole: PortalMode;
    assignedClass: string;
    subject: string;
    phone: string;
  }) => {
    if (!user) return;
    const updated = await updateOwnUserProfile(user.uid, updates);
    setUserAccount(updated);
  };

  const handleSignOut = async () => {
    if (userAccount) {
      await recordAuthEvent(userAccount, selectedPortal, 'logout').catch(() => {});
    }
    await logout();
    clearActiveSpreadsheetId();
    setSpreadsheet(null);
    setStudents([]);
    setSource1Master(null);
    setSystemStudentColumns([]);
    setAttendanceRecords([]);
    setDailyReports([]);
    setBookEntriesMap({});
    setBookSheetHeadersMap({});
    setUserAccount(null);
    setPendingUsersCount(0);
    setActiveView('dashboard');
    setNeedsAuth(true);
    setToken(null);
    setUser(null);
  };

  const handleRefreshAll = async () => {
    if (!token || !spreadsheet) return;
    setBanner(null);
    try {
      const freshMeta = await getSpreadsheetMetadata(token, spreadsheet.spreadsheetId);
      setSpreadsheet(freshMeta);
      await loadWorkbookData(token, freshMeta, books);
      setBanner({ type: 'success', message: 'បានធ្វើបច្ចុប្បន្នភាពទិន្នន័យពី Google Sheets រួចរាល់។' });
    } catch (err) {
      handleApiError(err, 'មិនអាចធ្វើបច្ចុប្បន្នភាពទិន្នន័យបានទេ។');
    }
  };

  const handleApplySource1Master = useCallback(
    (masterStudents: StudentRecord[], summary: Source1MasterSummary) => {
      if (masterStudents.length === 0) return;
      setStudents(masterStudents);
      setSource1Master(summary);
    },
    []
  );

  const handleRefreshSource1Only = useCallback(async () => {
    if (!token || !spreadsheet) return;
    setIsLoadingData(true);
    try {
      const masterResult = await fetchAuthoritativeSource1Students(token, spreadsheet);
      if (masterResult && masterResult.students.length > 0) {
        setStudents(masterResult.students);
        setSource1Master(masterResult.summary);
        setBanner({
          type: 'success',
          message: `បានទាញព័ត៌មានសិស្សសម្រេចពីប្រភពទី ១ (${masterResult.students.length} នាក់ · ${masterResult.summary.columns.length} ជួរឈរ) រួចរាល់។`,
        });
      }
    } catch (err) {
      handleApiError(err, 'មិនអាចទាញព័ត៌មានសិស្សពីប្រភពទី ១ បានទេ។');
    } finally {
      setIsLoadingData(false);
    }
  }, [token, spreadsheet, handleApiError]);

  // Compute missing standard tabs
  const missingSpecs = useMemo(() => {
    if (!spreadsheet) return [];
    const existing = new Set(spreadsheet.tabs.map((t) => t.title));
    return getAllRequiredSheetSpecs(books).filter((spec) => !existing.has(spec.sheetName));
  }, [spreadsheet, books]);

  const tabSet = useMemo(
    () => new Set((spreadsheet?.tabs || []).map((t) => t.title)),
    [spreadsheet]
  );

  // Active student columns across the entire system: exact 1:1 mirror of Source 1 when active, or system Students tab
  const activeStudentColumns = useMemo<Source1ColumnDef[]>(() => {
    if (source1Master?.active && source1Master.columns.length > 0) {
      return source1Master.columns;
    }
    return systemStudentColumns;
  }, [source1Master, systemStudentColumns]);

  const isStudentsTabSchemaSynced = useMemo(() => {
    if (!source1Master?.active || source1Master.columns.length === 0) return true;
    if (systemStudentColumns.length !== source1Master.columns.length) return false;
    return source1Master.columns.every(
      (col, idx) => (systemStudentColumns[idx]?.label || '') === col.label
    );
  }, [source1Master, systemStudentColumns]);

  const userDisplayLabel =
    userAccount?.displayName || user?.displayName || user?.email || 'អ្នកប្រើប្រាស់';
  const isManager = isManagerRole(userAccount?.role);
  const visibleNavItems = useMemo(
    () => NAV_ITEMS.filter((item) => !item.managerOnly || isManager),
    [isManager]
  );

  // =========================================================================
  // Confirmed Mutating Google Sheets Operations (Mandatory User Confirmation)
  // =========================================================================

  const requestCreateNewWorkbook = (workbookTitle: string) => {
    if (!token) return;
    setConfirmRequest({
      title: 'បង្កើតឯកសារ Google Sheet សាលារៀនថ្មី?',
      description:
        'ប្រព័ន្ធនឹងបង្កើតឯកសារ Google Sheet ថ្មីមួយនៅក្នុងគណនី Google របស់អ្នក ដែលមានស្រាប់ផ្ទាំងទិន្នន័យសិស្ស វត្តមាន របាយការណ៍ប្រចាំថ្ងៃ សៀវភៅនាយក ៦ ក្បាល និងសៀវភៅគ្រូបង្រៀន ៦ ក្បាល។',
      spreadsheetTitle: workbookTitle,
      sheetName: '15 Tabs (Students, Attendance, Reports, P1–P6, T1–T6)',
      actionSummary: 'បង្កើតឯកសារ Google Sheet ថ្មី និងក្បាលតារាង',
      affectedCount: 15,
      confirmLabel: 'បញ្ជាក់ និងបង្កើតឯកសារ',
      onConfirm: async () => {
        try {
          setIsLoadingData(true);
          setConnectorError(null);
          const created = await createSchoolGovernanceWorkbook(
            token,
            workbookTitle,
            DEFAULT_GOVERNANCE_BOOKS
          );
          const createdProfile = loadSchoolProfile(created.spreadsheetId, created.title);
          setSpreadsheet(created);
          setBooks(DEFAULT_GOVERNANCE_BOOKS);
          setSchoolProfile(createdProfile);
          setShowConnector(false);
          setBookmarks(saveWorkbookBookmark(created.spreadsheetId, created.title));
          await loadWorkbookData(token, created, DEFAULT_GOVERNANCE_BOOKS);
          if (userAccount && isManagerRole(userAccount.role)) {
            void saveSchoolCloudConfig(
              userAccount.uid,
              createdProfile,
              created.spreadsheetId,
              created.title
            ).catch(() => {});
          }
          setBanner({
            type: 'success',
            message: `បានបង្កើតឯកសារ «${created.title}» ជាមួយ ១៥ Tabs ដោយជោគជ័យ។`,
          });
        } catch (err) {
          handleApiError(err, 'មិនអាចបង្កើតឯកសារ Google Sheet ថ្មីបានទេ។');
          throw err;
        } finally {
          setIsLoadingData(false);
        }
      },
    });
  };

  const requestInitializeMissingTabs = () => {
    if (!token || !spreadsheet || missingSpecs.length === 0) return;
    setConfirmRequest({
      title: 'បន្ថែមផ្ទាំងទិន្នន័យ (Tabs) ដែលខ្វះចូល Google Sheet?',
      description: `ប្រព័ន្ធនឹងបង្កើត Tabs ថ្មីចំនួន ${missingSpecs.length} រួមជាមួយក្បាលតារាងជាភាសាខ្មែរ ដោយមិនប៉ះពាល់ដល់ទិន្នន័យដែលមានស្រាប់ឡើយ។`,
      spreadsheetTitle: spreadsheet.title,
      sheetName: missingSpecs.map((s) => s.sheetName).join(', '),
      actionSummary: 'បន្ថែម Tabs ស្តង់ដារដែលខ្វះ',
      affectedCount: missingSpecs.length,
      confirmLabel: 'បញ្ជាក់ និងបង្កើត Tabs',
      onConfirm: async () => {
        try {
          const updatedMeta = await initializeMissingTabs(
            token,
            spreadsheet.spreadsheetId,
            missingSpecs
          );
          setSpreadsheet(updatedMeta);
          await loadWorkbookData(token, updatedMeta, books);
          setBanner({
            type: 'success',
            message: `បានបន្ថែមផ្ទាំងទិន្នន័យថ្មីចំនួន ${missingSpecs.length} រួចរាល់។`,
          });
        } catch (err) {
          handleApiError(err, 'មិនអាចបង្កើត Tabs ថ្មីបានទេ។');
          throw err;
        }
      },
    });
  };

  const requestSyncSource1ColumnsToSystem = (
    overrideColumns?: Source1ColumnDef[],
    overrideStudents?: Array<Omit<StudentRecord, 'rowNumber'>>
  ) => {
    if (!token || !spreadsheet) return;
    const colsToMirror =
      overrideColumns && overrideColumns.length > 0 ? overrideColumns : activeStudentColumns;
    if (colsToMirror.length === 0) return;
    const rowsToWrite: Array<Omit<StudentRecord, 'rowNumber'>> =
      overrideStudents && overrideStudents.length > 0
        ? overrideStudents
        : students.map(({ rowNumber: _r, ...rest }) => rest);

    setConfirmRequest({
      title: `បង្កើតជួរឈរក្នុងផ្ទាំង Students ឱ្យដូចប្រភពទី ១ (${colsToMirror.length} ជួរឈរ)?`,
      description: `ប្រព័ន្ធនឹងបង្កើតជួរឈរទាំង ${colsToMirror.length} ក្នុងផ្ទាំង «${CORE_SHEET_NAMES.STUDENTS}» នៃឯកសារសាលារៀនឱ្យដូចគ្នាទាំងស្រុងនឹងប្រភពទី ១ (${colsToMirror
        .slice(0, 6)
        .map((c) => c.label)
        .join(', ')}${colsToMirror.length > 6 ? ` ... +${colsToMirror.length - 6} ជួរឈរទៀត` : ''}) និងធ្វើសមកាលកម្មសិស្ស ${rowsToWrite.length} នាក់។`,
      spreadsheetTitle: spreadsheet.title,
      sheetName: CORE_SHEET_NAMES.STUDENTS,
      actionSummary: `បង្កើត ${colsToMirror.length} ជួរឈរដូចប្រភពទី ១ និងរក្សាទុក ${rowsToWrite.length} ជួរ`,
      affectedCount: rowsToWrite.length,
      confirmLabel: `បញ្ជាក់ និងបង្កើត ${colsToMirror.length} ជួរឈរ`,
      onConfirm: async () => {
        try {
          const updatedMeta = await syncStudentsTabWithExactColumns(
            token,
            spreadsheet,
            colsToMirror,
            rowsToWrite
          );
          setSpreadsheet(updatedMeta);
          setSystemStudentColumns(colsToMirror);
          await loadWorkbookData(token, updatedMeta, books);
          setBanner({
            type: 'success',
            message: `បានបង្កើតជួរឈរទាំង ${colsToMirror.length} ក្នុងផ្ទាំង Students ឱ្យដូចប្រភពទី ១ និងធ្វើសមកាលកម្មសិស្ស ${rowsToWrite.length} នាក់ដោយជោគជ័យ!`,
          });
        } catch (err) {
          handleApiError(err, 'មិនអាចបង្កើតជួរឈរក្នុងផ្ទាំង Students បានទេ។');
          throw err;
        }
      },
    });
  };

  const getStudentWriteTarget = () => {
    if (source1Master?.active && source1Master.spreadsheetId && source1Master.tabTitle) {
      return {
        spreadsheetId: source1Master.spreadsheetId,
        spreadsheetTitle: source1Master.spreadsheetTitle,
        sheetName: source1Master.tabTitle,
        columns: source1Master.columns,
        isExternalSource1: true,
      };
    }
    return {
      spreadsheetId: spreadsheet?.spreadsheetId || '',
      spreadsheetTitle: spreadsheet?.title || '',
      sheetName: CORE_SHEET_NAMES.STUDENTS,
      columns: activeStudentColumns,
      isExternalSource1: false,
    };
  };

  const requestAddStudent = (student: Omit<StudentRecord, 'rowNumber'>) => {
    if (!token || !spreadsheet) return;
    const target = getStudentWriteTarget();
    setConfirmRequest({
      title: 'បន្ថែមសិស្សថ្មីចូល Google Sheet?',
      description: `តើអ្នកពិតជាចង់បន្ថែមសិស្ស «${student.fullName}» (${target.columns.length || 9} ជួរឈរ) ទៅក្នុងផ្ទាំង «${target.sheetName}» មែនទេ?`,
      spreadsheetTitle: target.spreadsheetTitle,
      sheetName: target.sheetName,
      actionSummary: `បន្ថែមជួរដេកសិស្សថ្មី (${target.columns.length || 9} ជួរឈរ)`,
      affectedCount: 1,
      onConfirm: async () => {
        try {
          await appendRows(token, target.spreadsheetId, target.sheetName, [
            serializeStudentForColumns(student, target.columns),
          ]);
          await loadWorkbookData(token, spreadsheet, books);
          setBanner({
            type: 'success',
            message: `បានបន្ថែមសិស្ស «${student.fullName}» ចូល Google Sheet ដោយជោគជ័យ។`,
          });
        } catch (err) {
          handleApiError(err, 'មិនអាចបន្ថែមសិស្សថ្មីបានទេ។', target.spreadsheetId);
          throw err;
        }
      },
    });
  };

  const requestUpdateStudent = (rowNumber: number, student: Omit<StudentRecord, 'rowNumber'>) => {
    if (!token || !spreadsheet) return;
    const target = getStudentWriteTarget();
    setConfirmRequest({
      title: 'ធ្វើបច្ចុប្បន្នភាពព័ត៌មានសិស្ស?',
      description: `តើអ្នកចង់កែសម្រួលព័ត៌មានសិស្ស «${student.fullName}» (${target.columns.length || 9} ជួរឈរ) នៅជួរដេកទី ${rowNumber} ក្នុងផ្ទាំង «${target.sheetName}» មែនទេ?`,
      spreadsheetTitle: target.spreadsheetTitle,
      sheetName: target.sheetName,
      actionSummary: `កែសម្រួលជួរដេកទី ${rowNumber} (${target.columns.length || 9} ជួរឈរ)`,
      affectedCount: 1,
      onConfirm: async () => {
        try {
          await updateRow(
            token,
            target.spreadsheetId,
            target.sheetName,
            rowNumber,
            serializeStudentForColumns(student, target.columns)
          );
          await loadWorkbookData(token, spreadsheet, books);
          setBanner({
            type: 'success',
            message: `បានកែសម្រួលព័ត៌មានសិស្ស «${student.fullName}» រួចរាល់។`,
          });
        } catch (err) {
          handleApiError(err, 'មិនអាចកែសម្រួលព័ត៌មានសិស្សបានទេ។', target.spreadsheetId);
          throw err;
        }
      },
    });
  };

  const requestDeleteStudent = (student: StudentRecord) => {
    if (!token || !spreadsheet) return;
    const target = getStudentWriteTarget();
    setConfirmRequest({
      title: 'លុបទិន្នន័យសិស្សចេញពី Google Sheet?',
      description: `សកម្មភាពនេះនឹងលុបជួរដេកសិស្ស «${student.fullName}» (${student.studentId}) ចេញពីផ្ទាំង «${target.sheetName}» ជាអចិន្ត្រៃយ៍។`,
      spreadsheetTitle: target.spreadsheetTitle,
      sheetName: target.sheetName,
      actionSummary: `លុបជួរដេកទី ${student.rowNumber}`,
      affectedCount: 1,
      isDestructive: true,
      confirmLabel: 'បញ្ជាក់ការលុបសិស្ស',
      onConfirm: async () => {
        try {
          let targetTabId: number | undefined;
          if (target.spreadsheetId === spreadsheet.spreadsheetId) {
            targetTabId = spreadsheet.tabs.find((t) => t.title === target.sheetName)?.sheetId;
          } else {
            const meta = await getSpreadsheetMetadata(token, target.spreadsheetId);
            targetTabId = meta.tabs.find((t) => t.title === target.sheetName)?.sheetId;
          }
          if (targetTabId === undefined) {
            throw new Error(`រកមិនឃើញសន្លឹក «${target.sheetName}» សម្រាប់លុបទេ។`);
          }
          await deleteRow(token, target.spreadsheetId, targetTabId, student.rowNumber);
          await loadWorkbookData(token, spreadsheet, books);
          setBanner({
            type: 'success',
            message: `បានលុបទិន្នន័យសិស្ស «${student.fullName}» ចេញពី Google Sheet។`,
          });
        } catch (err) {
          handleApiError(err, 'មិនអាចលុបទិន្នន័យសិស្សបានទេ។', target.spreadsheetId);
          throw err;
        }
      },
    });
  };

  const requestSaveAttendanceBatch = (
    date: string,
    classLabel: string,
    records: Array<Omit<AttendanceRecord, 'rowNumber'>>
  ) => {
    if (!token || !spreadsheet) return;
    setConfirmRequest({
      title: 'រក្សាទុកវត្តមានសិស្សប្រចាំថ្ងៃចូល Google Sheet?',
      description: `ប្រព័ន្ធនឹងកត់ត្រា/ធ្វើបច្ចុប្បន្នភាពវត្តមានសិស្ស (${classLabel}) សម្រាប់ថ្ងៃទី ${date} ចូលទៅក្នុងផ្ទាំង Daily_Attendance។`,
      spreadsheetTitle: spreadsheet.title,
      sheetName: CORE_SHEET_NAMES.ATTENDANCE,
      actionSummary: `រក្សាទុកវត្តមានថ្ងៃទី ${date} (${classLabel})`,
      affectedCount: records.length,
      onConfirm: async () => {
        try {
          const existingForDate = new Map<string, AttendanceRecord>();
          attendanceRecords
            .filter((r) => r.date === date)
            .forEach((r) => existingForDate.set(r.studentId, r));

          const toAppend: string[][] = [];
          const updates: Array<Promise<void>> = [];

          for (const rec of records) {
            const match = existingForDate.get(rec.studentId);
            if (match) {
              updates.push(
                updateRow(
                  token,
                  spreadsheet.spreadsheetId,
                  CORE_SHEET_NAMES.ATTENDANCE,
                  match.rowNumber,
                  serializeAttendance(rec)
                )
              );
            } else {
              toAppend.push(serializeAttendance(rec));
            }
          }

          if (updates.length > 0) {
            await Promise.all(updates);
          }
          if (toAppend.length > 0) {
            await appendRows(
              token,
              spreadsheet.spreadsheetId,
              CORE_SHEET_NAMES.ATTENDANCE,
              toAppend
            );
          }

          await loadWorkbookData(token, spreadsheet, books);
          setBanner({
            type: 'success',
            message: `បានរក្សាទុកវត្តមានសិស្សចំនួន ${records.length} នាក់ សម្រាប់ថ្ងៃទី ${date} រួចរាល់។`,
          });
        } catch (err) {
          handleApiError(err, 'មិនអាចរក្សាទុកវត្តមានសិស្សបានទេ។');
          throw err;
        }
      },
    });
  };

  const requestAddBookEntry = (book: GovernanceBookConfig, values: Record<string, string>) => {
    if (!token || !spreadsheet) return;
    setConfirmRequest({
      title: `បន្ថែមកំណត់ត្រាចូល ${book.code}?`,
      description: `ប្រព័ន្ធនឹងបន្ថែមកំណត់ត្រាថ្មីមួយទៅក្នុងសៀវភៅ «${book.titleKm}» លើ Google Sheet។`,
      spreadsheetTitle: spreadsheet.title,
      sheetName: book.sheetName,
      actionSummary: 'បន្ថែមកំណត់ត្រាថ្មី',
      affectedCount: 1,
      onConfirm: async () => {
        try {
          await appendRows(token, spreadsheet.spreadsheetId, book.sheetName, [
            serializeBookRow(values, book),
          ]);
          await loadWorkbookData(token, spreadsheet, books);
          setBanner({
            type: 'success',
            message: `បានរក្សាទុកកំណត់ត្រាថ្មីចូល «${book.titleKm}» រួចរាល់។`,
          });
        } catch (err) {
          handleApiError(err, 'មិនអាចបន្ថែមកំណត់ត្រាបានទេ។');
          throw err;
        }
      },
    });
  };

  const requestImportStudentsBatch = (
    importedStudents: Array<Omit<StudentRecord, 'rowNumber'>>
  ) => {
    if (!token || !spreadsheet || importedStudents.length === 0) return;
    const target = getStudentWriteTarget();
    setConfirmRequest({
      title: `នាំចូលទិន្នន័យសិស្សចំនួន ${importedStudents.length} នាក់?`,
      description: `ប្រព័ន្ធនឹងបន្ថែមទិន្នន័យសិស្សចំនួន ${importedStudents.length} នាក់ (${target.columns.length || 9} ជួរឈរ) ចូលទៅក្នុងផ្ទាំង «${target.sheetName}»។`,
      spreadsheetTitle: target.spreadsheetTitle,
      sheetName: target.sheetName,
      actionSummary: `នាំចូលទិន្នន័យសិស្ស ${importedStudents.length} នាក់ (${target.columns.length || 9} ជួរឈរ)`,
      affectedCount: importedStudents.length,
      onConfirm: async () => {
        try {
          const rows = importedStudents.map((s) => serializeStudentForColumns(s, target.columns));
          await appendRows(token, target.spreadsheetId, target.sheetName, rows);
          await loadWorkbookData(token, spreadsheet, books);
          setBanner({
            type: 'success',
            message: `បាននាំចូលសិស្សចំនួន ${importedStudents.length} នាក់ចូលប្រព័ន្ធរួចរាល់!`,
          });
        } catch (err) {
          handleApiError(err, 'មិនអាចនាំចូលទិន្នន័យសិស្សបានទេ។', target.spreadsheetId);
          throw err;
        }
      },
    });
  };

  const requestImportBookEntriesBatch = (
    book: GovernanceBookConfig,
    entriesToImport: Array<Record<string, string>>
  ) => {
    if (!token || !spreadsheet || entriesToImport.length === 0) return;
    setConfirmRequest({
      title: `នាំចូល ${entriesToImport.length} កំណត់ត្រាចូល ${book.code}?`,
      description: `ប្រព័ន្ធនឹងបន្ថែមកំណត់ត្រាចំនួន ${entriesToImport.length} ជួរ ចូលទៅក្នុងផ្ទាំង «${book.sheetName}» នៃសៀវភៅ «${book.titleKm}»។`,
      spreadsheetTitle: spreadsheet.title,
      sheetName: book.sheetName,
      actionSummary: `នាំចូល ${entriesToImport.length} កំណត់ត្រា (${book.code})`,
      affectedCount: entriesToImport.length,
      onConfirm: async () => {
        try {
          const serialized = entriesToImport.map((vals) => serializeBookRow(vals, book));
          await appendRows(token, spreadsheet.spreadsheetId, book.sheetName, serialized);
          await loadWorkbookData(token, spreadsheet, books);
          setBanner({
            type: 'success',
            message: `បាននាំចូល ${entriesToImport.length} កំណត់ត្រាចូលសៀវភៅ «${book.titleKm}» រួចរាល់។`,
          });
        } catch (err) {
          handleApiError(err, 'មិនអាចនាំចូលទិន្នន័យចូលសៀវភៅបានទេ។');
          throw err;
        }
      },
    });
  };

  const requestUpdateBookEntry = (
    book: GovernanceBookConfig,
    rowNumber: number,
    values: Record<string, string>
  ) => {
    if (!token || !spreadsheet) return;
    setConfirmRequest({
      title: `កែសម្រួលកំណត់ត្រាក្នុង ${book.code}?`,
      description: `ប្រព័ន្ធនឹងធ្វើបច្ចុប្បន្នភាពជួរដេកទី ${rowNumber} នៃសៀវភៅ «${book.titleKm}»។`,
      spreadsheetTitle: spreadsheet.title,
      sheetName: book.sheetName,
      actionSummary: `កែសម្រួលជួរដេកទី ${rowNumber}`,
      affectedCount: 1,
      onConfirm: async () => {
        try {
          await updateRow(
            token,
            spreadsheet.spreadsheetId,
            book.sheetName,
            rowNumber,
            serializeBookRow(values, book)
          );
          await loadWorkbookData(token, spreadsheet, books);
          setBanner({
            type: 'success',
            message: `បានកែសម្រួលកំណត់ត្រាក្នុង «${book.titleKm}» រួចរាល់។`,
          });
        } catch (err) {
          handleApiError(err, 'មិនអាចកែសម្រួលកំណត់ត្រាបានទេ។');
          throw err;
        }
      },
    });
  };

  const requestDeleteBookEntry = (book: GovernanceBookConfig, row: BookEntryRow) => {
    if (!token || !spreadsheet) return;
    const tab = spreadsheet.tabs.find((t) => t.title === book.sheetName);
    if (!tab) return;
    setConfirmRequest({
      title: `លុបកំណត់ត្រាពី ${book.code}?`,
      description: `សកម្មភាពនេះនឹងលុបជួរដេកទី ${row.rowNumber} ចេញពីសៀវភៅ «${book.titleKm}» លើ Google Sheet ជាអចិន្ត្រៃយ៍។`,
      spreadsheetTitle: spreadsheet.title,
      sheetName: book.sheetName,
      actionSummary: `លុបជួរដេកទី ${row.rowNumber}`,
      affectedCount: 1,
      isDestructive: true,
      confirmLabel: 'បញ្ជាក់ការលុបកំណត់ត្រា',
      onConfirm: async () => {
        try {
          await deleteRow(token, spreadsheet.spreadsheetId, tab.sheetId, row.rowNumber);
          await loadWorkbookData(token, spreadsheet, books);
          setBanner({
            type: 'success',
            message: `បានលុបកំណត់ត្រាចេញពី «${book.titleKm}» រួចរាល់។`,
          });
        } catch (err) {
          handleApiError(err, 'មិនអាចលុបកំណត់ត្រាបានទេ។');
          throw err;
        }
      },
    });
  };

  const requestUpdateBookConfig = (
    updatedBook: GovernanceBookConfig,
    syncHeadersToSheet: boolean
  ) => {
    if (!spreadsheet) return;
    const nextBooks = books.map((b) => (b.id === updatedBook.id ? updatedBook : b));

    if (!syncHeadersToSheet || !token || !tabSet.has(updatedBook.sheetName)) {
      setBooks(nextBooks);
      saveBookConfigsForSpreadsheet(spreadsheet.spreadsheetId, nextBooks);
      if (token) {
        loadWorkbookData(token, spreadsheet, nextBooks);
      }
      setBanner({
        type: 'success',
        message: `បានរក្សាទុករចនាសម្ព័ន្ធសៀវភៅ «${updatedBook.titleKm}» រួចរាល់។`,
      });
      return;
    }

    setConfirmRequest({
      title: 'ធ្វើបច្ចុប្បន្នភាពក្បាលតារាងជួរទី ១ លើ Google Sheet?',
      description: `ប្រព័ន្ធនឹងរក្សាទុករចនាសម្ព័ន្ធសៀវភៅ «${updatedBook.titleKm}» និងកែប្រែជួរទី ១ (Row 1 Headers) នៅក្នុងផ្ទាំង «${updatedBook.sheetName}» តាមជួរឈរថ្មីចំនួន ${updatedBook.columns.length}។`,
      spreadsheetTitle: spreadsheet.title,
      sheetName: updatedBook.sheetName,
      actionSummary: 'ធ្វើបច្ចុប្បន្នភាព Row 1 Headers',
      affectedCount: updatedBook.columns.length,
      onConfirm: async () => {
        try {
          await updateSheetHeaders(
            token,
            spreadsheet.spreadsheetId,
            updatedBook.sheetName,
            updatedBook.columns.map((c) => c.labelKm)
          );
          setBooks(nextBooks);
          saveBookConfigsForSpreadsheet(spreadsheet.spreadsheetId, nextBooks);
          await loadWorkbookData(token, spreadsheet, nextBooks);
          setBanner({
            type: 'success',
            message: `បានធ្វើបច្ចុប្បន្នភាពក្បាលតារាង «${updatedBook.sheetName}» រួចរាល់។`,
          });
        } catch (err) {
          handleApiError(err, 'មិនអាចធ្វើបច្ចុប្បន្នភាពក្បាលតារាងបានទេ។');
          throw err;
        }
      },
    });
  };

  const requestSaveDailyReport = (report: Omit<DailyReportRecord, 'rowNumber'>) => {
    if (!token || !spreadsheet) return;
    setConfirmRequest({
      title: 'រក្សាទុករបាយការណ៍ប្រចាំថ្ងៃចូល Google Sheet?',
      description: `ប្រព័ន្ធនឹងកត់ត្រាសង្ខេបរបាយការណ៍ប្រចាំថ្ងៃទី ${report.date} (អត្រាវត្តមាន ${report.attendanceRate}%) ចូលទៅក្នុងផ្ទាំង Daily_Reports។`,
      spreadsheetTitle: spreadsheet.title,
      sheetName: CORE_SHEET_NAMES.REPORTS,
      actionSummary: `បន្ថែមរបាយការណ៍ថ្ងៃទី ${report.date}`,
      affectedCount: 1,
      onConfirm: async () => {
        try {
          await appendRows(token, spreadsheet.spreadsheetId, CORE_SHEET_NAMES.REPORTS, [
            serializeDailyReport(report),
          ]);
          await loadWorkbookData(token, spreadsheet, books);
          setBanner({
            type: 'success',
            message: `បានរក្សាទុករបាយការណ៍ប្រចាំថ្ងៃទី ${report.date} ចូល Google Sheet រួចរាល់។`,
          });
        } catch (err) {
          handleApiError(err, 'មិនអាចរក្សាទុករបាយការណ៍ប្រចាំថ្ងៃបានទេ។');
          throw err;
        }
      },
    });
  };

  // =========================================================================
  // Auth Gate Renders
  // =========================================================================

  if (isCheckingAuth || isResolvingAccount) {
    return (
      <div className="min-h-screen bg-slate-50 flex flex-col items-center justify-center p-6">
        <Loader2 className="w-8 h-8 text-blue-900 animate-spin mb-3" />
        <p className="text-sm font-medium text-slate-600">
          កំពុងផ្ទៀងផ្ទាត់គណនី និងសិទ្ធិប្រើប្រាស់ប្រព័ន្ធ...
        </p>
      </div>
    );
  }

  if (needsAuth || !token || !user || !userAccount) {
    return (
      <SignedOutLanding
        selectedPortal={selectedPortal}
        onSelectPortal={setSelectedPortal}
        onSignIn={handleLogin}
        isSigningIn={isLoggingIn}
        notice={authNotice}
      />
    );
  }

  // Gate pending or suspended accounts until approved by Principal/Admin
  if (userAccount.status !== 'active') {
    return (
      <PendingAccessScreen
        account={userAccount}
        isBusy={isResolvingAccount}
        onRecheckStatus={handleRecheckApproval}
        onUpdateProfile={handleUpdatePendingProfile}
        onSignOut={handleSignOut}
      />
    );
  }

  // Authenticated & active staff but no Spreadsheet connected yet (or user chose to switch)
  if (!spreadsheet || showConnector) {
    return (
      <div className="min-h-screen bg-[#F6F8FB] bg-mineral-grid">
        <header className="sticky top-0 z-20 bg-white/85 backdrop-blur-md border-b border-slate-200/80 px-6 h-16 flex items-center justify-between gap-6">
          <div className="flex items-center gap-3 min-w-0">
            <div className="w-8 h-8 rounded-xl bg-[#0B1324] text-white flex items-center justify-center shrink-0">
              <svg viewBox="0 0 24 24" className="w-4 h-4" fill="none" stroke="currentColor" strokeWidth="2">
                <path d="M4 19.5v-15A2.5 2.5 0 0 1 6.5 2H20v20H6.5a2.5 2.5 0 0 1 0-5H20" />
              </svg>
            </div>
            <span className="text-base font-bold tracking-tight text-slate-900 whitespace-nowrap">
              អភិបាលកិច្ចសាលារៀន
            </span>
          </div>
          <div className="flex items-center gap-4 shrink-0">
            <span className="text-xs text-slate-500 hidden sm:inline">
              {getRoleLabelKm(userAccount.role)} · {userAccount.email}
            </span>
            <button
              type="button"
              onClick={handleSignOut}
              className="px-3.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-xl transition-colors cursor-pointer"
            >
              ចាកចេញ
            </button>
          </div>
        </header>

        <WorkbookConnector
          userEmail={user?.email || userAccount.email}
          bookmarks={bookmarks}
          isBusy={isLoadingData}
          errorMessage={connectorError}
          diagnosedError={connectorDiagnosedError}
          onCreateNewWorkbook={requestCreateNewWorkbook}
          onConnectExisting={(id) => connectSpreadsheetById(token, id)}
          onReauthorizeSheets={handleReauthorizeSheets}
          onCancel={spreadsheet ? () => setShowConnector(false) : undefined}
        />

        <ConfirmSheetActionModal
          request={confirmRequest}
          onClose={() => setConfirmRequest(null)}
        />
      </div>
    );
  }

  const { dateKm, clock } = formatKhmerDateAndClock(nowDate);
  const activeStudentCount = students.filter(
    (s) => s.status !== 'ផ្អាកការសិក្សា' && s.status !== 'ផ្លាស់ចេញ'
  ).length;
  const activeFemaleCount = students.filter(
    (s) =>
      s.status !== 'ផ្អាកការសិក្សា' &&
      s.status !== 'ផ្លាស់ចេញ' &&
      (s.gender === 'ស្រី' || s.gender.toLowerCase().includes('f'))
  ).length;
  const searchQueryNorm = sidebarSearch.trim().toLowerCase();

  return (
    <div className="min-h-screen bg-[#F7F9FC] text-slate-900 flex flex-col">
      {/* ==================== CLEAN WHITE TOP HEADER BAR (Matching Reference) ==================== */}
      <header className="no-print sticky top-0 z-30 h-16 bg-white border-b border-slate-200/90 px-4 lg:px-5 flex items-center justify-between gap-4 shrink-0">
        {/* Left: Emblem + School Name + Khmer Date/Clock + Academic Year */}
        <div className="flex items-center gap-3 min-w-0">
          <button
            type="button"
            onClick={() => setMobileMenuOpen(true)}
            aria-label="បើកម៉ឺនុយ"
            className="lg:hidden p-2 -ml-1.5 text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded-xl cursor-pointer shrink-0"
          >
            <Menu className="w-5 h-5" />
          </button>

          <div className="w-10 h-10 rounded-xl bg-blue-600 text-white flex items-center justify-center shrink-0 shadow-xs font-bold text-xs tracking-tight select-none">
            សាលា
          </div>

          <div className="min-w-0">
            <h1 className="text-[15px] sm:text-base font-bold text-slate-950 truncate leading-tight">
              {schoolProfile.schoolName || spreadsheet.title}
            </h1>
            <p className="text-[11px] sm:text-xs text-slate-500 truncate mt-0.5 flex items-center gap-1.5">
              <span className="hidden sm:inline">{dateKm}</span>
              <span className="hidden sm:inline text-slate-300" aria-hidden="true">·</span>
              <span className="font-mono tabular-nums font-semibold text-slate-700">{clock}</span>
              <span className="text-slate-300" aria-hidden="true">·</span>
              <span>ឆ្នាំសិក្សា {schoolProfile.academicYear || '២០២៥-២០២៦'}</span>
            </p>
          </div>
        </div>

        {/* Right: User Info + Live Student Counts + Clean Utility Icon Pill Bar + Sign Out */}
        <div className="flex items-center gap-3 shrink-0">
          <div className="hidden md:block text-right leading-tight">
            <p className="text-xs sm:text-[13px] font-bold text-slate-900 truncate max-w-[200px]">
              {userAccount.displayName}
            </p>
            <p className="text-[11px] text-slate-500 mt-0.5 tabular-nums">
              <span>{getRoleLabelKm(userAccount.role)}</span>
              <span className="mx-1.5 text-slate-300" aria-hidden="true">·</span>
              <span className="font-medium text-slate-700">
                សិស្ស {toKhDigits(activeStudentCount)} (ស្រី {toKhDigits(activeFemaleCount)})
              </span>
            </p>
          </div>

          {/* Bordered Utility Action Bar (Strictly Wired Real Actions) */}
          <div className="flex items-center gap-0.5 bg-slate-50/90 border border-slate-200/90 rounded-xl p-1">
            <button
              type="button"
              onClick={handleRefreshAll}
              disabled={isLoadingData}
              title="ធ្វើបច្ចុប្បន្នភាពទិន្នន័យ"
              aria-label="ធ្វើបច្ចុប្បន្នភាពទិន្នន័យ"
              className="p-2 text-slate-600 hover:text-blue-700 hover:bg-white rounded-lg transition-colors cursor-pointer disabled:opacity-50"
            >
              <RefreshCw className={`w-4 h-4 ${isLoadingData ? 'animate-spin' : ''}`} />
            </button>

            <a
              href={spreadsheet.spreadsheetUrl}
              target="_blank"
              rel="noopener noreferrer"
              title={`បើក Google Sheet (${spreadsheet.title})`}
              aria-label="បើក Google Sheet"
              className="p-2 text-emerald-700 hover:text-emerald-800 hover:bg-white rounded-lg transition-colors"
            >
              <ExternalLink className="w-4 h-4" />
            </a>

            <button
              type="button"
              onClick={() => setShowConnector(true)}
              title="ប្ដូរឯកសារ Google Sheet"
              aria-label="ប្ដូរឯកសារ Google Sheet"
              className="p-2 text-slate-600 hover:text-blue-700 hover:bg-white rounded-lg transition-colors cursor-pointer"
            >
              <FolderSync className="w-4 h-4" />
            </button>

            <button
              type="button"
              onClick={() => setIsCommandOpen(true)}
              title="ស្វែងរករហ័ស (Ctrl+K)"
              aria-label="ស្វែងរករហ័ស"
              className="p-2 text-slate-600 hover:text-blue-700 hover:bg-white rounded-lg transition-colors cursor-pointer"
            >
              <Search className="w-4 h-4" />
            </button>

            {isManager && (
              <button
                type="button"
                onClick={() => setIsSchoolProfileOpen(true)}
                title="កំណត់ព័ត៌មានសាលារៀន"
                aria-label="កំណត់ព័ត៌មានសាលារៀន"
                className="p-2 text-slate-600 hover:text-blue-700 hover:bg-white rounded-lg transition-colors cursor-pointer"
              >
                <Settings className="w-4 h-4" />
              </button>
            )}
          </div>

          <button
            type="button"
            onClick={handleSignOut}
            title="ចាកចេញពីប្រព័ន្ធ"
            aria-label="ចាកចេញពីប្រព័ន្ធ"
            className="p-2 text-slate-500 hover:text-rose-600 hover:bg-rose-50 rounded-xl transition-colors cursor-pointer shrink-0"
          >
            <LogOut className="w-4 h-4" />
          </button>
        </div>
      </header>

      {/* ==================== BODY: WHITE ACCORDION SIDEBAR + SOFT CANVAS ==================== */}
      <div className="flex flex-1 min-w-0 relative">
        {/* Mobile Sidebar Backdrop */}
        {mobileMenuOpen && (
          <div
            className="fixed inset-0 z-30 bg-slate-950/40 backdrop-blur-xs lg:hidden"
            onClick={() => setMobileMenuOpen(false)}
          />
        )}

        {/* Clean White Collapsible Sidebar (Matching Reference) */}
        <aside
          className={`no-print fixed lg:sticky lg:top-16 lg:h-[calc(100vh-4rem)] inset-y-0 left-0 z-40 bg-white border-r border-slate-200/90 flex flex-col justify-between transition-all duration-200 ${
            sidebarCollapsed ? 'lg:w-[72px]' : 'w-[264px]'
          } ${mobileMenuOpen ? 'translate-x-0' : '-translate-x-full lg:translate-x-0'}`}
        >
          <div className="flex flex-col min-h-0 flex-1">
            {/* Sidebar Section Title & Collapse Button */}
            <div className="px-3.5 pt-3.5 pb-2.5 flex items-center justify-between gap-2 shrink-0">
              {!sidebarCollapsed && (
                <span className="text-xs font-semibold text-slate-500 tracking-wide">
                  មុខងារប្រព័ន្ធ
                </span>
              )}

              <button
                type="button"
                onClick={() => setMobileMenuOpen(false)}
                aria-label="បិទម៉ឺនុយ"
                className="lg:hidden p-1.5 text-slate-400 hover:text-slate-700 rounded-lg cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>

              <button
                type="button"
                onClick={() => setSidebarCollapsed((prev) => !prev)}
                aria-label={sidebarCollapsed ? 'ពង្រីករបារចំហៀង' : 'បង្រួមរបារចំហៀង'}
                title={sidebarCollapsed ? 'ពង្រីករបារចំហៀង' : 'បង្រួមរបារចំហៀង'}
                className={`hidden lg:flex p-1.5 text-slate-400 hover:text-slate-700 hover:bg-slate-100 rounded-lg transition-colors cursor-pointer shrink-0 ${
                  sidebarCollapsed ? 'mx-auto' : ''
                }`}
              >
                {sidebarCollapsed ? (
                  <PanelLeftOpen className="w-4 h-4" />
                ) : (
                  <PanelLeftClose className="w-4 h-4" />
                )}
              </button>
            </div>

            {/* Live Sidebar Search Input */}
            {!sidebarCollapsed && (
              <div className="px-3 pb-3 border-b border-slate-100 shrink-0">
                <div className="relative">
                  <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={sidebarSearch}
                    onChange={(e) => setSidebarSearch(e.target.value)}
                    placeholder="ស្វែងរកមុខងារ..."
                    className="w-full pl-8 pr-3 py-1.5 text-xs text-slate-800 bg-slate-50/90 border border-slate-200/90 rounded-xl placeholder:text-slate-400 focus:bg-white focus:border-blue-400 focus:outline-none transition-colors"
                  />
                </div>
              </div>
            )}

            {/* Expandable 2-Pillar Accordion Navigation Tree */}
            <nav className="p-2.5 space-y-2 overflow-y-auto flex-1">
              {(['principal', 'teacher'] as const).map((groupKey) => {
                const groupItems = visibleNavItems.filter(
                  (item) =>
                    item.group === groupKey &&
                    (!searchQueryNorm || item.label.toLowerCase().includes(searchQueryNorm))
                );
                if (groupItems.length === 0) return null;

                const groupMeta = NAV_GROUP_META[groupKey];
                const GroupIcon = groupMeta.icon;
                const isExpanded = searchQueryNorm ? true : expandedGroups[groupKey];
                const hasActiveChild = groupItems.some((it) => it.id === activeView);

                return (
                  <div key={groupKey} className="space-y-1 pb-1.5 border-b border-slate-100 last:border-b-0">
                    {/* Accordion Parent Header */}
                    {!sidebarCollapsed && (
                      <button
                        type="button"
                        onClick={() =>
                          setExpandedGroups((prev) => ({
                            ...prev,
                            [groupKey]: !prev[groupKey],
                          }))
                        }
                        className={`w-full flex items-center justify-between gap-2 px-2 py-2 rounded-xl transition-colors cursor-pointer ${
                          hasActiveChild
                            ? 'bg-slate-50 text-slate-950'
                            : 'text-slate-800 hover:bg-slate-50'
                        }`}
                      >
                        <span className="flex items-center gap-2.5 min-w-0">
                          <span
                            className={`w-8 h-8 rounded-lg ${groupMeta.tileBg} text-white flex items-center justify-center shrink-0 shadow-2xs`}
                          >
                            <GroupIcon className="w-4 h-4" />
                          </span>
                          <span className="text-[13.5px] font-bold truncate">
                            {groupMeta.label}
                          </span>
                        </span>
                        {isExpanded ? (
                          <ChevronDown className="w-4 h-4 text-slate-400 shrink-0" />
                        ) : (
                          <ChevronRight className="w-4 h-4 text-slate-400 shrink-0" />
                        )}
                      </button>
                    )}

                    {/* Nested Child Menu Items */}
                    {(isExpanded || sidebarCollapsed) && (
                      <div className={sidebarCollapsed ? 'space-y-1.5' : 'pl-3 space-y-0.5'}>
                        {groupItems.map((item) => {
                          const Icon = item.icon;
                          const isActive = activeView === item.id;
                          return (
                            <button
                              key={item.id}
                              type="button"
                              title={sidebarCollapsed ? item.label : undefined}
                              onClick={() => {
                                setActiveView(item.id);
                                setMobileMenuOpen(false);
                              }}
                              className={`w-full flex items-center ${
                                sidebarCollapsed ? 'justify-center px-1.5' : 'justify-between px-2'
                              } gap-2 py-1.5 text-[13px] rounded-xl transition-all whitespace-nowrap cursor-pointer ${
                                isActive
                                  ? 'bg-blue-50 text-blue-800 font-semibold'
                                  : 'text-slate-700 hover:bg-slate-50 hover:text-slate-950 font-medium'
                              }`}
                            >
                              <span className="flex items-center gap-2.5 min-w-0">
                                <span
                                  className={`w-7 h-7 rounded-lg ${item.tileBg} text-white flex items-center justify-center shrink-0 shadow-2xs`}
                                >
                                  <Icon className="w-3.5 h-3.5" />
                                </span>
                                {!sidebarCollapsed && (
                                  <span className="truncate">{item.label}</span>
                                )}
                              </span>
                              {!sidebarCollapsed && item.id === 'users' && pendingUsersCount > 0 ? (
                                <span className="px-1.5 py-0.5 text-[10.5px] font-mono font-bold bg-amber-500 text-white rounded-md shrink-0">
                                  {pendingUsersCount}
                                </span>
                              ) : !sidebarCollapsed ? (
                                <ChevronRight
                                  className={`w-3.5 h-3.5 shrink-0 ${
                                    isActive ? 'text-blue-600' : 'text-slate-300'
                                  }`}
                                />
                              ) : null}
                            </button>
                          );
                        })}
                      </div>
                    )}
                  </div>
                );
              })}
            </nav>
          </div>
        </aside>

        {/* Main Workspace Viewport */}
        <div className="flex-1 flex flex-col min-w-0">

        {/* Feedback Banner */}
        {banner && (
          <div className="no-print px-5 lg:px-7 pt-4 max-w-7xl w-full mx-auto animate-ui-fade">
            <div
              role="status"
              className={`px-4 py-3 rounded-xl border flex items-center justify-between gap-3 text-sm shadow-xs ${
                banner.type === 'success'
                  ? 'bg-emerald-50/90 border-emerald-200/80 text-emerald-950'
                  : 'bg-rose-50/90 border-rose-200/80 text-rose-950'
              }`}
            >
              <div className="flex items-center gap-2.5">
                {banner.type === 'success' ? (
                  <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                ) : (
                  <AlertCircle className="w-4 h-4 text-rose-600 shrink-0" />
                )}
                <span>{banner.message}</span>
              </div>
              <button
                type="button"
                onClick={() => setBanner(null)}
                aria-label="បិទសារ"
                className="text-current opacity-60 hover:opacity-100 p-1 rounded-lg cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          </div>
        )}

        {/* Active Module Viewport */}
        <main className="flex-1 p-5 lg:p-7 max-w-7xl w-full mx-auto animate-ui-fade">
          {activeView === 'dashboard' && (
            <DashboardAnalytics
              selectedDate={selectedDate}
              onChangeDate={setSelectedDate}
              roleFilter={roleFilter}
              onChangeRoleFilter={setRoleFilter}
              students={students}
              attendanceRecords={attendanceRecords}
              dailyReports={dailyReports}
              books={books}
              bookEntriesMap={bookEntriesMap}
              missingTabCount={missingSpecs.length}
              isLoading={isLoadingData}
              onInitializeMissingTabs={requestInitializeMissingTabs}
              onNavigateToBook={(role, bookId) => {
                if (role === 'principal') {
                  if (!isManager) {
                    setBanner({
                      type: 'error',
                      message: 'សៀវភៅអភិបាលកិច្ចនាយក (ន-០១ – ន-០៦) សម្រាប់តែគណៈគ្រប់គ្រង និងនាយកសាលាប៉ុណ្ណោះ។',
                    });
                    return;
                  }
                  setSelectedPrincipalBookId(bookId);
                  setActiveView('principal-books');
                } else {
                  setSelectedTeacherBookId(bookId);
                  setActiveView('teacher-books');
                }
              }}
              onNavigateToStudents={() => setActiveView('students')}
              onNavigateToAttendance={() => setActiveView('attendance')}
              onNavigateToReports={() => setActiveView('reports')}
              onNavigateToAppendices={() =>
                setActiveView(isManager ? 'principal-tables' : 'teacher-tables')
              }
              onNavigateToStudentPlans={() => setActiveView('teacher-tables')}
            />
          )}

          {activeView === 'students' && (
            <StudentsManager
              students={students}
              hasStudentsTab={tabSet.has(CORE_SHEET_NAMES.STUDENTS)}
              isLoading={isLoadingData}
              schoolTitle={spreadsheet.title}
              schoolProfile={schoolProfile}
              source1Master={source1Master}
              activeStudentColumns={activeStudentColumns}
              isStudentsTabSchemaSynced={isStudentsTabSchemaSynced}
              onSyncColumnsToSystemSheet={() => requestSyncSource1ColumnsToSystem()}
              onRefreshSource1={handleRefreshSource1Only}
              onOpenSource1Settings={() => setActiveView('sheet-import')}
              onAddStudent={requestAddStudent}
              onUpdateStudent={requestUpdateStudent}
              onDeleteStudent={requestDeleteStudent}
              onImportStudents={requestImportStudentsBatch}
              onInitializeMissingTabs={requestInitializeMissingTabs}
            />
          )}

          {activeView === 'attendance' && (
            <DailyAttendanceView
              students={students}
              attendanceRecords={attendanceRecords}
              hasAttendanceTab={tabSet.has(CORE_SHEET_NAMES.ATTENDANCE)}
              isLoading={isLoadingData}
              selectedDate={selectedDate}
              onChangeDate={setSelectedDate}
              recordedByLabel={userDisplayLabel}
              schoolTitle={spreadsheet.title}
              schoolProfile={schoolProfile}
              onSaveAttendanceBatch={requestSaveAttendanceBatch}
              onInitializeMissingTabs={requestInitializeMissingTabs}
            />
          )}

          {activeView === 'principal-books' && isManager && (
            <GovernanceBooksView
              role="principal"
              books={books}
              selectedBookId={selectedPrincipalBookId}
              onSelectBook={setSelectedPrincipalBookId}
              bookEntriesMap={bookEntriesMap}
              bookSheetHeadersMap={bookSheetHeadersMap}
              availableTabs={spreadsheet.tabs}
              students={students}
              schoolTitle={spreadsheet.title}
              schoolProfile={schoolProfile}
              generatedByLabel={userDisplayLabel}
              isLoading={isLoadingData}
              onAddEntry={requestAddBookEntry}
              onImportBookEntries={requestImportBookEntriesBatch}
              onUpdateEntry={requestUpdateBookEntry}
              onDeleteEntry={requestDeleteBookEntry}
              onUpdateBookConfig={requestUpdateBookConfig}
              onInitializeMissingTabs={requestInitializeMissingTabs}
              requestedSection={requestedBookSection}
              requestedSectionNonce={requestedSectionNonce}
              renderStudentPlanSheet={
                token
                  ? () => (
                      <SheetDataImporterView
                        accessToken={token}
                        userEmail={user?.email || userAccount.email}
                        currentSpreadsheet={spreadsheet}
                        schoolProfile={schoolProfile}
                        books={books}
                        isManager={isManager}
                        existingStudents={students}
                        existingP2Rows={bookEntriesMap['principal-2'] || []}
                        initialTab="student-plans"
                        hideSourceOverview
                        onNavigateToSheetImport={() => setActiveView('sheet-import')}
                        hasStudentsTab={tabSet.has(CORE_SHEET_NAMES.STUDENTS)}
                        availableTabs={spreadsheet.tabs}
                        onSource1MasterSynced={handleApplySource1Master}
                        onMirrorColumnsToSystemSheet={(cols, rows) =>
                          requestSyncSource1ColumnsToSystem(cols, rows)
                        }
                        onImportStudents={requestImportStudentsBatch}
                        onImportBookEntries={requestImportBookEntriesBatch}
                        onInitializeMissingTabs={requestInitializeMissingTabs}
                        onReauthorizeSheets={handleReauthorizeSheets}
                        onApiError={handleApiError}
                      />
                    )
                  : undefined
              }
            />
          )}

          {activeView === 'teacher-books' && (
            <GovernanceBooksView
              role="teacher"
              books={books}
              selectedBookId={selectedTeacherBookId}
              onSelectBook={setSelectedTeacherBookId}
              bookEntriesMap={bookEntriesMap}
              bookSheetHeadersMap={bookSheetHeadersMap}
              availableTabs={spreadsheet.tabs}
              students={students}
              schoolTitle={spreadsheet.title}
              schoolProfile={schoolProfile}
              generatedByLabel={userDisplayLabel}
              isLoading={isLoadingData}
              onAddEntry={requestAddBookEntry}
              onImportBookEntries={requestImportBookEntriesBatch}
              onUpdateEntry={requestUpdateBookEntry}
              onDeleteEntry={requestDeleteBookEntry}
              onUpdateBookConfig={requestUpdateBookConfig}
              onInitializeMissingTabs={requestInitializeMissingTabs}
              requestedSection={requestedBookSection}
              requestedSectionNonce={requestedSectionNonce}
            />
          )}

          {(activeView === 'principal-tables' ||
            activeView === 'teacher-tables' ||
            activeView === 'appendices') && (
            <AppendicesHubView
              books={books}
              isManager={isManager}
              bookEntriesMap={bookEntriesMap}
              availableTabs={spreadsheet.tabs}
              students={students}
              schoolTitle={spreadsheet.title}
              schoolProfile={schoolProfile}
              initialPillar={
                activeView === 'principal-tables'
                  ? 'principal'
                  : activeView === 'teacher-tables'
                  ? 'teacher'
                  : undefined
              }
              initialPillarNonce={activeView === 'principal-tables' ? 1 : activeView === 'teacher-tables' ? 2 : 0}
              onAddEntry={requestAddBookEntry}
              onOpenBookSection={(role, bookId, section) => {
                setRequestedBookSection(section);
                setRequestedSectionNonce((n) => n + 1);
                if (role === 'principal') {
                  if (!isManager) return;
                  setSelectedPrincipalBookId(bookId);
                  setActiveView('principal-books');
                } else {
                  setSelectedTeacherBookId(bookId);
                  setActiveView('teacher-books');
                }
              }}
              renderStudentPlanSheet={
                token
                  ? () => (
                      <SheetDataImporterView
                        accessToken={token}
                        userEmail={user?.email || userAccount.email}
                        currentSpreadsheet={spreadsheet}
                        schoolProfile={schoolProfile}
                        books={books}
                        isManager={isManager}
                        existingStudents={students}
                        existingP2Rows={bookEntriesMap['principal-2'] || []}
                        initialTab="student-plans"
                        hideSourceOverview
                        onNavigateToSheetImport={() => setActiveView('sheet-import')}
                        hasStudentsTab={tabSet.has(CORE_SHEET_NAMES.STUDENTS)}
                        availableTabs={spreadsheet.tabs}
                        onSource1MasterSynced={handleApplySource1Master}
                        onMirrorColumnsToSystemSheet={(cols, rows) =>
                          requestSyncSource1ColumnsToSystem(cols, rows)
                        }
                        onImportStudents={requestImportStudentsBatch}
                        onImportBookEntries={requestImportBookEntriesBatch}
                        onInitializeMissingTabs={requestInitializeMissingTabs}
                        onReauthorizeSheets={handleReauthorizeSheets}
                        onApiError={handleApiError}
                      />
                    )
                  : undefined
              }
            />
          )}

          {(activeView === 'student-plans' || activeView === 'sheet-import') && token && (
            <SheetDataImporterView
              accessToken={token}
              userEmail={user?.email || userAccount.email}
              currentSpreadsheet={spreadsheet}
              schoolProfile={schoolProfile}
              books={books}
              isManager={isManager}
              existingStudents={students}
              existingP2Rows={bookEntriesMap['principal-2'] || []}
              initialTab={activeView === 'student-plans' ? 'student-plans' : 'students-source'}
              hideSourceOverview={activeView === 'student-plans'}
              onNavigateToSheetImport={() => setActiveView('sheet-import')}
              hasStudentsTab={tabSet.has(CORE_SHEET_NAMES.STUDENTS)}
              availableTabs={spreadsheet.tabs}
              onSource1MasterSynced={handleApplySource1Master}
              onMirrorColumnsToSystemSheet={(cols, rows) =>
                requestSyncSource1ColumnsToSystem(cols, rows)
              }
              onImportStudents={requestImportStudentsBatch}
              onImportBookEntries={requestImportBookEntriesBatch}
              onInitializeMissingTabs={requestInitializeMissingTabs}
              onReauthorizeSheets={handleReauthorizeSheets}
              onApiError={handleApiError}
            />
          )}

          {activeView === 'reports' && (
            <DailyReportsView
              schoolTitle={spreadsheet.title}
              schoolProfile={schoolProfile}
              selectedDate={selectedDate}
              onChangeDate={setSelectedDate}
              students={students}
              attendanceRecords={attendanceRecords}
              books={books}
              bookEntriesMap={bookEntriesMap}
              dailyReports={dailyReports}
              hasReportsTab={tabSet.has(CORE_SHEET_NAMES.REPORTS)}
              generatedByLabel={userDisplayLabel}
              onSaveDailyReport={requestSaveDailyReport}
              onInitializeMissingTabs={requestInitializeMissingTabs}
            />
          )}
          {activeView === 'users' && isManager && (
            <UsersManagementView
              currentUser={userAccount}
              onPendingCountChange={setPendingUsersCount}
              onNotify={(type, message) => setBanner({ type, message })}
            />
          )}
        </main>

        {/* Subtle Centered Institutional Footer (Matching Reference) */}
        <footer className="no-print bg-white border-t border-slate-200/80 px-6 py-3 text-center text-xs text-slate-500">
          <span className="font-semibold text-slate-700">
            {schoolProfile.schoolName || spreadsheet.title}
          </span>
          {schoolProfile.district && (
            <>
              <span className="mx-2 text-slate-300" aria-hidden="true">·</span>
              <span>{schoolProfile.district}</span>
            </>
          )}
          <span className="mx-2 text-slate-300" aria-hidden="true">·</span>
          <span>ឆ្នាំសិក្សា {schoolProfile.academicYear || '២០២៥-២០២៦'}</span>
          <span className="mx-2 text-slate-300" aria-hidden="true">·</span>
          <span>© ២០២៦</span>
        </footer>
      </div>
      </div>

      {/* School Official Profile Settings Modal (Principal/Admin only) */}
      {isManager && (
        <SchoolProfileModal
          isOpen={isSchoolProfileOpen}
          profile={schoolProfile}
          onSave={(updated) => {
            setSchoolProfile(updated);
            if (spreadsheet) {
              saveSchoolProfile(spreadsheet.spreadsheetId, updated);
              void saveSchoolCloudConfig(
                userAccount.uid,
                updated,
                spreadsheet.spreadsheetId,
                spreadsheet.title
              ).catch(() => {});
            }
            setBanner({
              type: 'success',
              message: 'បានរក្សាទុកព័ត៌មានសាលារៀន និងក្បាលរបាយការណ៍ផ្លូវការរួចរាល់។',
            });
          }}
          onClose={() => setIsSchoolProfileOpen(false)}
        />
      )}

      {/* Quick Command & Navigation Palette (Ctrl+K / Cmd+K) */}
      <CommandPaletteModal
        isOpen={isCommandOpen}
        onClose={() => setIsCommandOpen(false)}
        navItems={visibleNavItems}
        books={books}
        students={students}
        isManager={isManager}
        onNavigateView={(view) => setActiveView(view)}
        onNavigateBook={(role, bookId) => {
          if (role === 'principal') {
            if (!isManager) return;
            setSelectedPrincipalBookId(bookId);
            setActiveView('principal-books');
          } else {
            setSelectedTeacherBookId(bookId);
            setActiveView('teacher-books');
          }
        }}
        onRefreshData={handleRefreshAll}
        onSwitchSheet={() => setShowConnector(true)}
        onOpenSchoolProfile={isManager ? () => setIsSchoolProfileOpen(true) : undefined}
      />

      {/* Mandatory Confirmation Modal for All Google Sheets Mutations */}
      <ConfirmSheetActionModal
        request={confirmRequest}
        onClose={() => setConfirmRequest(null)}
      />
    </div>
  );
}
