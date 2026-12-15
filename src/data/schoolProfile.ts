import { BookEntryRow, GovernanceBookConfig, SchoolProfile } from '../types/governance';

const SCHOOL_PROFILE_STORAGE_PREFIX = 'sg_school_profile_v1_';

function toNum(val?: string): number {
  const n = Number(String(val || '').replace(/,/g, '').trim());
  return Number.isFinite(n) ? n : 0;
}

export function getDefaultSchoolProfile(fallbackTitle: string): SchoolProfile {
  const year = new Date().getFullYear();
  return {
    schoolName: fallbackTitle || 'សាលារៀន',
    province: 'ខេត្ត/រាជធានី ......................',
    district: 'ការិយាល័យអប់រំ យុវជន និងកីឡា ក្រុង/ស្រុក/ខណ្ឌ ......................',
    academicYear: `${year}-${year + 1}`,
    principalName: '',
    smcChairName: '',
  };
}

export function loadSchoolProfile(
  spreadsheetId: string,
  fallbackTitle: string
): SchoolProfile {
  const defaults = getDefaultSchoolProfile(fallbackTitle);
  try {
    const raw = localStorage.getItem(`${SCHOOL_PROFILE_STORAGE_PREFIX}${spreadsheetId}`);
    if (!raw) return defaults;
    const parsed = JSON.parse(raw) as Partial<SchoolProfile>;
    return {
      schoolName: parsed.schoolName?.trim() || defaults.schoolName,
      province: parsed.province?.trim() || defaults.province,
      district: parsed.district?.trim() || defaults.district,
      academicYear: parsed.academicYear?.trim() || defaults.academicYear,
      principalName: parsed.principalName?.trim() || '',
      smcChairName: parsed.smcChairName?.trim() || '',
    };
  } catch {
    return defaults;
  }
}

export function saveSchoolProfile(spreadsheetId: string, profile: SchoolProfile): void {
  try {
    localStorage.setItem(
      `${SCHOOL_PROFILE_STORAGE_PREFIX}${spreadsheetId}`,
      JSON.stringify(profile)
    );
  } catch {
    // Ignore storage quota issues
  }
}

export interface MasterGovernanceMetrics {
  // P1: Standardized Tests
  p1Sessions: number;
  p1TotalTested: number;
  p1TotalABC: number;
  p1TotalDEF: number;
  p1PassRate: number | null;
  // P2: Plans & Model School 5-Standard Score
  p2TotalPlans: number;
  p2HighestModelScore: number;
  p2SelfEvalCount: number;
  // P3: CCT & SMC Governance
  p3TotalRecords: number;
  p3ParentObservations: number;
  p3CommunityRiel: number;
  p3StudentsHelped: number;
  // P4: Staff Performance Agreements
  p4TotalStaff: number;
  p4SignedAgreements: number;
  p4OutstandingStaff: number;
  // P5: Student Council (15+5)
  p5TotalRecords: number;
  p5AvgTablesCompleted: number;
  p5ListeningMeetings: number;
  // P6: Monitoring Meetings
  p6TotalMeetings: number;
  p6TotalAttendees: number;
  p6ReportsSentDoe: number;
  // T1: Student Study Schedules & Pathways
  t1TotalStudents: number;
  t1HasSchedule: number;
  t1ParentSigned: number;
  // T2: Study Clubs & Vulnerable Support
  t2TotalClubs: number;
  t2VulnerableHelped: number;
  // T3: MoEYS-EdTech App Self-Study
  t3TotalStudents: number;
  t3TotalExercises: number;
  // T4: Teacher App Data Pull
  t4TotalRecords: number;
  t4AvgPullPercent: number;
  // T5: STEAM Interdisciplinary Projects
  t5TotalProjects: number;
  t5CompletedReports: number;
  // T6: Vocational Pathways & Student Income
  t6TotalStudents: number;
  t6TotalIncomeRiel: number;
  // Per-book live highlight string for Dashboard & Master Report
  perBookHighlight: Record<string, string>;
}

export function computeMasterGovernanceMetrics(
  books: GovernanceBookConfig[],
  bookEntriesMap: Record<string, BookEntryRow[]>
): MasterGovernanceMetrics {
  const rowsOf = (id: string) => bookEntriesMap[id] || [];

  // P1
  const p1 = rowsOf('principal-1');
  const p1TotalTested = p1.reduce((acc, r) => acc + toNum(r.values.totalTested), 0);
  const p1TotalABC = p1.reduce((acc, r) => acc + toNum(r.values.countABC), 0);
  const p1TotalDEF = p1.reduce((acc, r) => acc + toNum(r.values.countDEF), 0);
  const p1PassRate =
    p1TotalTested > 0 ? Math.round((p1TotalABC / p1TotalTested) * 1000) / 10 : null;

  // P2
  const p2 = rowsOf('principal-2');
  const p2SelfEvals = p2.filter((r) => r.values.planLevel?.includes('សាលាគំរូ'));
  const p2HighestModelScore =
    p2SelfEvals.length > 0
      ? Math.max(...p2SelfEvals.map((r) => toNum(r.values.scoreOrCount)))
      : 0;

  // P3
  const p3 = rowsOf('principal-3');
  const p3ParentObservations = p3.reduce((acc, r) => acc + toNum(r.values.parentObsCount), 0);
  const p3CommunityRiel = p3.reduce(
    (acc, r) => acc + toNum(r.values.communityContributionRiel),
    0
  );
  const p3StudentsHelped = p3.reduce((acc, r) => acc + toNum(r.values.studentsHelped), 0);

  // P4
  const p4 = rowsOf('principal-4');
  const p4SignedAgreements = p4.filter((r) => r.values.signedAgreement?.includes('✓')).length;
  const p4OutstandingStaff = p4.filter((r) =>
    r.values.outstandingSelected?.includes('✓')
  ).length;

  // P5
  const p5 = rowsOf('principal-5');
  const p5AvgTablesCompleted =
    p5.length > 0
      ? Math.round(
          (p5.reduce((acc, r) => acc + toNum(r.values.tablesCompletedCount), 0) / p5.length) * 10
        ) / 10
      : 0;
  const p5ListeningMeetings = p5.filter((r) =>
    r.values.leadershipListeningMet?.includes('✓')
  ).length;

  // P6
  const p6 = rowsOf('principal-6');
  const p6TotalAttendees = p6.reduce((acc, r) => acc + toNum(r.values.attendeesCount), 0);
  const p6ReportsSentDoe = p6.filter((r) => r.values.reportSentToDoe?.includes('✓')).length;

  // T1
  const t1 = rowsOf('teacher-1');
  const t1HasSchedule = t1.filter((r) => r.values.hasSchedule?.includes('✓')).length;
  const t1ParentSigned = t1.filter((r) => r.values.parentSigned?.includes('✓')).length;

  // T2
  const t2 = rowsOf('teacher-2');
  const t2VulnerableHelped = t2
    .filter((r) => r.values.vulnerableSupport && r.values.vulnerableSupport !== 'មិនមានករណី')
    .reduce((acc, r) => acc + Math.max(toNum(r.values.helpedCount), 1), 0);

  // T3
  const t3 = rowsOf('teacher-3');
  const t3TotalExercises = t3.reduce(
    (acc, r) =>
      acc +
      toNum(r.values.inGradeExercises) +
      toNum(r.values.aboveGradeExercises) +
      toNum(r.values.baciiNationalCount) +
      toNum(r.values.pisaCount),
    0
  );

  // T4
  const t4 = rowsOf('teacher-4');
  const t4AvgPullPercent =
    t4.length > 0
      ? Math.round(
          t4.reduce((acc, r) => acc + toNum(r.values.pulledDataPercent), 0) / t4.length
        )
      : 0;

  // T5
  const t5 = rowsOf('teacher-5');
  const t5CompletedReports = t5.filter((r) => r.values.hasReport?.includes('✓')).length;

  // T6
  const t6 = rowsOf('teacher-6');
  const t6TotalIncomeRiel = t6.reduce(
    (acc, r) => acc + toNum(r.values.monthlyIncomeRiel),
    0
  );

  const perBookHighlight: Record<string, string> = {};
  books.forEach((b) => {
    const count = rowsOf(b.id).length;
    if (count === 0) {
      perBookHighlight[b.id] = 'មិនទាន់មានទិន្នន័យ';
      return;
    }
    switch (b.id) {
      case 'principal-1':
        perBookHighlight[b.id] =
          p1PassRate !== null
            ? `ABC ${p1PassRate}% (${p1TotalABC}/${p1TotalTested}) · DEF ${p1TotalDEF}`
            : `${count} សម័យតេស្ត`;
        break;
      case 'principal-2':
        perBookHighlight[b.id] =
          p2HighestModelScore > 0
            ? `ពិន្ទុសាលាគំរូ ${p2HighestModelScore} · ផែនការ ${count}`
            : `ផែនការ ${count} កំណត់ត្រា`;
        break;
      case 'principal-3':
        perBookHighlight[b.id] = `សង្កេត ${p3ParentObservations} លើក · ${p3CommunityRiel.toLocaleString('en-US')} ៛`;
        break;
      case 'principal-4':
        perBookHighlight[b.id] = `កិច្ចព្រមព្រៀង ${p4SignedAgreements}/${count} · ឆ្នើម ${p4OutstandingStaff}`;
        break;
      case 'principal-5':
        perBookHighlight[b.id] = `មធ្យម ${p5AvgTablesCompleted}/20 តារាង · ប្រជុំស្តាប់ ${p5ListeningMeetings}`;
        break;
      case 'principal-6':
        perBookHighlight[b.id] = `ប្រជុំ ${count} លើក · ចូលរួម ${p6TotalAttendees} នាក់`;
        break;
      case 'teacher-1':
        perBookHighlight[b.id] = `កាលវិភាគ ${t1HasSchedule}/${count} · អាណាព្យាបាល ${t1ParentSigned}`;
        break;
      case 'teacher-2':
        perBookHighlight[b.id] = `ក្លឹប ${count} · ជួយសិស្សលំបាក ${t2VulnerableHelped} នាក់`;
        break;
      case 'teacher-3':
        perBookHighlight[b.id] = `សិស្ស ${count} · លំហាត់សរុប ${t3TotalExercises.toLocaleString('en-US')}`;
        break;
      case 'teacher-4':
        perBookHighlight[b.id] = `គ្រូ ${count} · មធ្យមទាញទិន្នន័យ ${t4AvgPullPercent}%`;
        break;
      case 'teacher-5':
        perBookHighlight[b.id] = `គម្រោង ${count} · របាយការណ៍ ៤ ជំពូក ${t5CompletedReports}`;
        break;
      case 'teacher-6':
        perBookHighlight[b.id] = `សិស្ស ${count} · ចំណូល ${t6TotalIncomeRiel.toLocaleString('en-US')} ៛`;
        break;
      default:
        perBookHighlight[b.id] = `${count} កំណត់ត្រា`;
    }
  });

  return {
    p1Sessions: p1.length,
    p1TotalTested,
    p1TotalABC,
    p1TotalDEF,
    p1PassRate,
    p2TotalPlans: p2.length,
    p2HighestModelScore,
    p2SelfEvalCount: p2SelfEvals.length,
    p3TotalRecords: p3.length,
    p3ParentObservations,
    p3CommunityRiel,
    p3StudentsHelped,
    p4TotalStaff: p4.length,
    p4SignedAgreements,
    p4OutstandingStaff,
    p5TotalRecords: p5.length,
    p5AvgTablesCompleted,
    p5ListeningMeetings,
    p6TotalMeetings: p6.length,
    p6TotalAttendees,
    p6ReportsSentDoe,
    t1TotalStudents: t1.length,
    t1HasSchedule,
    t1ParentSigned,
    t2TotalClubs: t2.length,
    t2VulnerableHelped,
    t3TotalStudents: t3.length,
    t3TotalExercises,
    t4TotalRecords: t4.length,
    t4AvgPullPercent,
    t5TotalProjects: t5.length,
    t5CompletedReports,
    t6TotalStudents: t6.length,
    t6TotalIncomeRiel,
    perBookHighlight,
  };
}
