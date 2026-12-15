import React, { useMemo, useState } from 'react';
import { Copy, Check, FileBarChart2 } from 'lucide-react';
import { BookEntryRow, GovernanceBookConfig, SchoolProfile } from '../types/governance';
import {
  exportOfficialAppendixPdf,
  exportTableToAppendixExcel,
} from '../services/appendixExportImport';
import { ExcelPdfToolbar } from './ExcelPdfToolbar';

interface TeacherBookPart3ReportProps {
  book: GovernanceBookConfig;
  entries: BookEntryRow[];
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
  generatedByLabel: string;
}

interface SummaryRow {
  label: string;
  count: number | string;
  detail?: string;
}

function toNum(val?: string): number {
  const n = Number(String(val || '').replace(/,/g, '').trim());
  return Number.isFinite(n) ? n : 0;
}

export const TeacherBookPart3Report: React.FC<TeacherBookPart3ReportProps> = ({
  book,
  entries,
  schoolTitle,
  schoolProfile,
  generatedByLabel,
}) => {
  const officialSchoolName = schoolProfile?.schoolName || schoolTitle;
  const [periodFilter, setPeriodFilter] = useState('ALL');
  const [copied, setCopied] = useState(false);

  const guide = book.moeysGuide;

  // Detect period key (monthPeriod or quarter) for filtering
  const periodKey = useMemo(() => {
    if (book.columns.some((c) => c.key === 'monthPeriod')) return 'monthPeriod';
    if (book.columns.some((c) => c.key === 'quarter')) return 'quarter';
    return null;
  }, [book.columns]);

  const availablePeriods = useMemo(() => {
    if (!periodKey) return [];
    const set = new Set<string>();
    entries.forEach((e) => {
      const val = (e.values[periodKey] || '').trim();
      if (val) set.add(val);
    });
    return Array.from(set);
  }, [entries, periodKey]);

  const filteredRows = useMemo(() => {
    if (periodFilter === 'ALL' || !periodKey) return entries;
    return entries.filter((e) => (e.values[periodKey] || '').trim() === periodFilter);
  }, [entries, periodFilter, periodKey]);

  // Compute live MoEYS Part 3 Report metrics strictly from Google Sheet rows
  const reportData = useMemo(() => {
    const total = filteredRows.length;
    const female = filteredRows.filter((r) => r.values.gender === 'ស្រី').length;

    const kpis: Array<{ label: string; value: string; sub?: string }> = [];
    const breakdownRows: SummaryRow[] = [];

    if (book.id === 'teacher-1') {
      const hasSchedule = filteredRows.filter((r) => r.values.hasSchedule?.includes('✓')).length;
      const parentSigned = filteredRows.filter((r) => r.values.parentSigned?.includes('✓')).length;
      const cctSigned = filteredRows.filter((r) => r.values.cctSigned?.includes('✓')).length;

      const sci = filteredRows.filter((r) => r.values.educationPathway === 'គន្លងវិទ្យាសាស្ត្រ').length;
      const soc = filteredRows.filter((r) => r.values.educationPathway === 'គន្លងវិទ្យាសាស្ត្រសង្គម').length;
      const voc = filteredRows.filter((r) => r.values.educationPathway === 'គន្លងអប់រំវិជ្ជាជីវៈ').length;
      const undecided = total - sci - soc - voc;

      kpis.push(
        { label: 'សិស្សបានតាមដានសរុប', value: `${total}`, sub: `ស្រី ${female} នាក់` },
        {
          label: 'មានកាលវិភាគរៀន (✓)',
          value: `${hasSchedule}`,
          sub: total > 0 ? `${Math.round((hasSchedule / total) * 100)}%` : '0%',
        },
        { label: 'មានហត្ថលេខាអាណាព្យាបាល', value: `${parentSigned}`, sub: `គគថ ${cctSigned} នាក់` },
        { label: 'បានជ្រើសគន្លងអប់រំ', value: `${sci + soc + voc}`, sub: `វិទ្យាសាស្ត្រ ${sci} · សង្គម ${soc} · វិជ្ជាជីវៈ ${voc}` }
      );

      breakdownRows.push(
        { label: '៣.១ សិស្សមានកាលវិភាគរៀនពេញមួយថ្ងៃ និងជួយការងារផ្ទះ', count: `${hasSchedule} / ${total}`, detail: `អាណាព្យាបាលចុះហត្ថលេខា ${parentSigned} · គគថ ${cctSigned}` },
        { label: '៣.២ គន្លងវិទ្យាសាស្ត្រ (Science Pathway)', count: sci, detail: total > 0 ? `${Math.round((sci / total) * 100)}%` : '0%' },
        { label: '៣.២ គន្លងវិទ្យាសាស្ត្រសង្គម (Social Science Pathway)', count: soc, detail: total > 0 ? `${Math.round((soc / total) * 100)}%` : '0%' },
        { label: '៣.២ គន្លងអប់រំវិជ្ជាជីវៈ (Vocational Pathway)', count: voc, detail: total > 0 ? `${Math.round((voc / total) * 100)}%` : '0%' },
        { label: 'មិនទាន់ជ្រើសរើសគន្លងអប់រំ', count: undecided, detail: 'ត្រូវការប្រឹក្សាគរុកោសល្យបន្ថែម' }
      );
    } else if (book.id === 'teacher-2') {
      const totalMembers = filteredRows.reduce((acc, r) => acc + toNum(r.values.memberCount), 0);
      const toolsComplete = filteredRows.filter((r) => r.values.toolsReady?.includes('✓')).length;

      const slowLearners = filteredRows
        .filter((r) => r.values.vulnerableSupport === 'ជួយសិស្សរៀនយឺត')
        .reduce((acc, r) => acc + Math.max(toNum(r.values.helpedCount), 1), 0);
      const violence = filteredRows
        .filter((r) => r.values.vulnerableSupport === 'ជួយសិស្សរងអំពើហិង្សា')
        .reduce((acc, r) => acc + Math.max(toNum(r.values.helpedCount), 1), 0);
      const materials = filteredRows
        .filter((r) => r.values.vulnerableSupport === 'ជួយសម្ភារៈសិក្សា')
        .reduce((acc, r) => acc + Math.max(toNum(r.values.helpedCount), 1), 0);
      const food = filteredRows
        .filter((r) => r.values.vulnerableSupport === 'ជួយស្បៀងអាហារ/ជីវភាព')
        .reduce((acc, r) => acc + Math.max(toNum(r.values.helpedCount), 1), 0);

      const totalHelped = slowLearners + violence + materials + food;

      kpis.push(
        { label: 'ក្រុម/ក្លឹបសិក្សាសរុប', value: `${total}`, sub: `សមាជិកសរុប ${totalMembers} នាក់` },
        { label: 'មានឧបករណ៍គ្រប់ទាំង ៣ (✓)', value: `${toolsComplete}`, sub: 'តារាងកត់ត្រា សរុប និងរបាយការណ៍' },
        { label: 'សិស្សជួបការលំបាកបានជួយសរុប', value: `${totalHelped}`, sub: 'គ្រប់ប្រភេទទាំង ៤' },
        { label: 'ជួយសិស្សរៀនយឺត', value: `${slowLearners}`, sub: `សម្ភារៈ ${materials} · ស្បៀង ${food}` }
      );

      breakdownRows.push(
        { label: '១. ការជួយសិស្សរៀនយឺត (Remediation)', count: slowLearners, detail: 'សិស្សបានទទួលការបំប៉ន/ជួយពីក្លឹប និងគ្រូ' },
        { label: '២. ការជួយសិស្សរងអំពើហិង្សា/ការសម្លុត', count: violence, detail: 'កិច្ចការពារកុមារ និងប្រឹក្សា' },
        { label: '៣. ការជួយសិស្សខ្វះខាតសម្ភារៈសិក្សា', count: materials, detail: 'សៀវភៅ ប៊ិច ឯកសណ្ឋាន ឬកង់' },
        { label: '៤. ការជួយសិស្សខ្វះខាតស្បៀងអាហារ/ជីវភាព', count: food, detail: 'ជំនួយសហគមន៍ គគថ និងសាលារៀន' }
      );
    } else if (book.id === 'teacher-3') {
      const lowerSec = filteredRows.filter((r) => r.values.educationLevel?.includes('បឋមភូមិ')).length;
      const upperSec = filteredRows.filter((r) => r.values.educationLevel?.includes('ទុតិយភូមិ')).length;
      const ownPhone = filteredRows.filter((r) => r.values.deviceSource === 'ទូរស័ព្ទផ្ទាល់ខ្លួន').length;
      const familyPhone = filteredRows.filter((r) => r.values.deviceSource === 'ទូរស័ព្ទសមាជិកគ្រួសារ').length;
      const otherSource = total - ownPhone - familyPhone;

      const lvl1 = filteredRows.reduce((acc, r) => acc + toNum(r.values.inGradeExercises), 0);
      const lvl2 = filteredRows.reduce((acc, r) => acc + toNum(r.values.aboveGradeExercises), 0);
      const lvl3 = filteredRows.reduce((acc, r) => acc + toNum(r.values.baciiNationalCount), 0);
      const lvl4 = filteredRows.reduce((acc, r) => acc + toNum(r.values.pisaCount), 0);

      kpis.push(
        { label: 'សិស្សប្រើ EdTech សរុប', value: `${total}`, sub: `បឋមភូមិ ${lowerSec} · ទុតិយភូមិ ${upperSec}` },
        { label: 'ទូរស័ព្ទផ្ទាល់ខ្លួន/គ្រួសារ', value: `${ownPhone + familyPhone}`, sub: `ខ្លួនឯង ${ownPhone} · គ្រួសារ ${familyPhone}` },
        { label: 'លំហាត់សរុប (៤ កម្រិត)', value: `${lvl1 + lvl2 + lvl3 + lvl4}`, sub: `ក្នុងថ្នាក់ ${lvl1} · លើសថ្នាក់ ${lvl2}` },
        { label: 'កម្រិតជាតិ & PISA', value: `${lvl3 + lvl4}`, sub: `បាក់ឌុប/ជាតិ ${lvl3} · PISA ${lvl4}` }
      );

      breakdownRows.push(
        { label: 'មធ្យមសិក្សាបឋមភូមិ (ថ្នាក់ទី៧–ទី៩)', count: lowerSec, detail: 'ចំនួនកំណត់ត្រាសិស្សបឋមភូមិ' },
        { label: 'មធ្យមសិក្សាទុតិយភូមិ (ថ្នាក់ទី១០–ទី១២)', count: upperSec, detail: 'ចំនួនកំណត់ត្រាសិស្សទុតិយភូមិ' },
        { label: 'ឧបករណ៍៖ ទូរស័ព្ទខ្លួនឯង / គ្រួសារ / ប្រភពផ្សេង', count: `${ownPhone} / ${familyPhone} / ${otherSource}`, detail: 'ប្រភពចូលប្រើ MoEYS-EdTech App' },
        { label: 'លំហាត់កម្រិត ១ (ក្នុងកម្រិតថ្នាក់)', count: lvl1, detail: 'ចំនួនលំហាត់បានធ្វើសរុប' },
        { label: 'លំហាត់កម្រិត ២ (លើសកម្រិតថ្នាក់)', count: lvl2, detail: 'ចំនួនលំហាត់ពង្រីកសមត្ថភាព' },
        { label: 'លំហាត់កម្រិត ៣ (បាក់ឌុប និងរង្វាយតម្លៃជាតិ)', count: lvl3, detail: 'ត្រៀមប្រឡងថ្នាក់ជាតិ' },
        { label: 'លំហាត់កម្រិត ៤ (រង្វាយតម្លៃអន្តរជាតិ PISA)', count: lvl4, detail: 'ស្តង់ដាអន្តរជាតិ' }
      );
    } else if (book.id === 'teacher-4') {
      const lowerGrades = new Set(['ថ្នាក់ទី៧', 'ថ្នាក់ទី៨', 'ថ្នាក់ទី៩']);
      const lowerTeachers = filteredRows.filter((r) => lowerGrades.has(r.values.gradeLevel)).length;
      const upperTeachers = total - lowerTeachers;
      const avgPull =
        total > 0
          ? Math.round(
              filteredRows.reduce((acc, r) => acc + toNum(r.values.pulledDataPercent), 0) / total
            )
          : 0;
      const tested = filteredRows.filter((r) => r.values.testedExercises?.includes('✓')).length;
      const issuesFound = filteredRows.reduce((acc, r) => acc + toNum(r.values.issuesFoundCount), 0);
      const reportedTup = filteredRows.filter((r) => r.values.reportedToTup?.includes('✓')).length;

      kpis.push(
        { label: 'គ្រូបានទាញទិន្នន័យសរុប', value: `${total}`, sub: `ស្រី ${female} នាក់` },
        { label: 'មធ្យមភាគ % មេរៀនទាញទិន្នន័យ', value: `${avgPull}%`, sub: `ទី៧–៩ (${lowerTeachers}) · ទី១០–១២ (${upperTeachers})` },
        { label: 'បានសាកល្បងលំហាត់ (✓)', value: `${tested}`, sub: `ក្នុងចំណោម ${total} កំណត់ត្រា` },
        { label: 'ចំណុចខ្វះខាតរាយការណ៍ TUP', value: `${issuesFound}`, sub: `បានរាយការណ៍ ${reportedTup} លើក` }
      );

      breakdownRows.push(
        { label: 'គ្រូបង្រៀនមធ្យមសិក្សាបឋមភូមិ (ថ្នាក់ទី៧–ទី៩)', count: lowerTeachers, detail: 'ទាញទិន្នន័យពី admin.fedrupp.org' },
        { label: 'គ្រូបង្រៀនមធ្យមសិក្សាទុតិយភូមិ (ថ្នាក់ទី១០–ទី១២)', count: upperTeachers, detail: 'ទាញទិន្នន័យពី admin.fedrupp.org' },
        { label: 'មធ្យមភាគមេរៀនដែលបានទាញទិន្នន័យរៀបចំកិច្ចតែងការ', count: `${avgPull}%`, detail: 'គណនាពីទិន្នន័យជាក់ស្តែង' },
        { label: 'គ្រូបានសាកល្បងធ្វើលំហាត់ក្នុងអាប់ (ទី៧–ទី១២)', count: tested, detail: 'ផ្ទៀងផ្ទាត់គុណភាពលំហាត់' },
        { label: 'ចំណុចខ្វះខាតរកឃើញ និងបានរាយការណ៍ជូន TUP', count: `${issuesFound} ចំណុច`, detail: `បានរាយការណ៍ជូន TUP ចំនួន ${reportedTup} លើក` }
      );
    } else if (book.id === 'teacher-5') {
      const proposals = filteredRows.filter((r) => r.values.hasProposal?.includes('✓')).length;
      const reports = filteredRows.filter((r) => r.values.hasReport?.includes('✓')).length;
      const classPres = filteredRows.filter((r) =>
        r.values.presentationStatus?.includes('ថ្នាក់/សាលា')
      ).length;
      const communityPres = filteredRows.filter((r) =>
        r.values.presentationStatus?.includes('សហគមន៍')
      ).length;
      const uniqueTeachers = new Set(
        filteredRows.map((r) => (r.values.leadTeacher || '').trim()).filter(Boolean)
      ).size;

      kpis.push(
        { label: 'គម្រោង/ក្រុមស្រាវជ្រាវ STEAM', value: `${total}`, sub: `គ្រូដឹកនាំ ${uniqueTeachers} នាក់` },
        { label: 'សំណើគម្រោង (១.១)', value: `${proposals}`, sub: 'បានរៀបចំរួចរាល់' },
        { label: 'របាយការណ៍ ៤ ជំពូក (១.២)', value: `${reports}`, sub: 'បានបញ្ចប់ និងត្រួតពិនិត្យ' },
        { label: 'បទបង្ហាញ & ផ្សព្វផ្សាយ', value: `${classPres + communityPres}`, sub: `សាលា ${classPres} · សហគមន៍ ${communityPres}` }
      );

      breakdownRows.push(
        { label: 'ចំនួនគ្រូមុខវិជ្ជាដឹកនាំគម្រោងស្រាវជ្រាវ STEAM', count: uniqueTeachers, detail: 'រាប់តាមឈ្មោះគ្រូដឹកនាំមិនជាន់គ្នា' },
        { label: 'សំណើគម្រោងស្រាវជ្រាវបានអនុម័ត (ឧបសម្ព័ន្ធ ១.១)', count: proposals, detail: `ក្នុងចំណោម ${total} គម្រោង` },
        { label: 'របាយការណ៍ស្រាវជ្រាវ ៤ ជំពូកបានបញ្ចប់ (ឧបសម្ព័ន្ធ ១.២)', count: reports, detail: 'បានពិនិត្យកែលម្អដោយគ្រូដឹកនាំ' },
        { label: 'បទបង្ហាញក្នុងថ្នាក់/សាលារៀន', count: classPres, detail: 'សិស្សឡើងធ្វើបទបង្ហាញលទ្ធផល' },
        { label: 'ការផ្សព្វផ្សាយលទ្ធផលទៅសហគមន៍/អន្តរាគមន៍', count: communityPres, detail: 'ផ្សារភ្ជាប់ជីវភាពមូលដ្ឋាន' }
      );
    } else if (book.id === 'teacher-6') {
      const agri = filteredRows.filter((r) => r.values.sector === 'កសិកម្ម').length;
      const craft = filteredRows.filter((r) => r.values.sector === 'សិប្បកម្ម').length;
      const commerce = filteredRows.filter((r) => r.values.sector === 'ពាណិជ្ជកម្ម').length;
      const techOther = total - agri - craft - commerce;
      const totalIncome = filteredRows.reduce((acc, r) => acc + toNum(r.values.monthlyIncomeRiel), 0);
      const uniqueSupporting = new Set(
        filteredRows.map((r) => (r.values.supportingTeacher || '').trim()).filter(Boolean)
      ).size;

      kpis.push(
        { label: 'សិស្សអនុវត្តបំណិនជីវិតសរុប', value: `${total}`, sub: `ស្រី ${female} នាក់` },
        { label: 'គ្រូជួយគាំទ្រសរុប', value: `${uniqueSupporting}`, sub: 'តាមដាន និងសម្របសម្រួល' },
        { label: 'ប្រាក់ចំណូលសិស្សសរុប', value: `${totalIncome.toLocaleString('en-US')} ៛`, sub: 'គណនាពី Google Sheet' },
        { label: 'វិស័យសកម្មបំផុត', value: agri >= craft && agri >= commerce && agri >= techOther ? 'កសិកម្ម' : commerce >= craft && commerce >= techOther ? 'ពាណិជ្ជកម្ម' : craft >= techOther ? 'សិប្បកម្ម' : 'ឌីជីថល/ផ្សេងៗ', sub: `កសិកម្ម ${agri} · សិប្បកម្ម ${craft} · ពាណិជ្ជកម្ម ${commerce}` }
      );

      breakdownRows.push(
        { label: 'វិស័យទី១៖ កសិកម្ម (ដាំដំណាំ ចិញ្ចឹមសត្វ)', count: agri, detail: 'ចំនួនសិស្សចូលរួមអនុវត្ត' },
        { label: 'វិស័យទី២៖ សិប្បកម្ម (កែច្នៃ ជាង ត្បាញ)', count: craft, detail: 'ចំនួនសិស្សចូលរួមអនុវត្ត' },
        { label: 'វិស័យទី៣៖ ពាណិជ្ជកម្ម (លក់ដូរ សេវាកម្ម)', count: commerce, detail: 'ចំនួនសិស្សចូលរួមអនុវត្ត' },
        { label: 'វិស័យទី៤៖ បច្ចេកវិទ្យា/ឌីជីថល និងផ្សេងៗ', count: techOther, detail: 'Coding, Canva, ជួសជុល និងជំនាញផ្សេងៗ' },
        { label: 'ប្រាក់ចំណូល/ចំណេញសរុបរបស់សិស្ស', count: `${totalIncome.toLocaleString('en-US')} រៀល`, detail: `គាំទ្រដោយគ្រូចំនួន ${uniqueSupporting} នាក់` }
      );
    } else if (book.id === 'principal-1') {
      const totalTested = filteredRows.reduce((acc, r) => acc + toNum(r.values.totalTested), 0);
      const totalABC = filteredRows.reduce((acc, r) => acc + toNum(r.values.countABC), 0);
      const totalDEF = filteredRows.reduce((acc, r) => acc + toNum(r.values.countDEF), 0);
      const passRate = totalTested > 0 ? Math.round((totalABC / totalTested) * 1000) / 10 : 0;
      const published = filteredRows.filter((r) => r.values.publishedPublicly?.includes('✓')).length;
      const onlineCount = filteredRows.filter((r) =>
        r.values.testMode?.includes('MoEYS-EdTech')
      ).length;
      const writtenCount = filteredRows.filter((r) => r.values.testMode?.includes('សរសេរផ្ទាល់')).length;
      const oralCount = filteredRows.filter((r) => r.values.testMode?.includes('អានស្ទាត់')).length;

      const byCycle = new Map<string, { sessions: number; tested: number; abc: number; def: number }>();
      filteredRows.forEach((r) => {
        const cycle = r.values.testCycle || 'វដ្តផ្សេងៗ';
        const cur = byCycle.get(cycle) || { sessions: 0, tested: 0, abc: 0, def: 0 };
        cur.sessions += 1;
        cur.tested += toNum(r.values.totalTested);
        cur.abc += toNum(r.values.countABC);
        cur.def += toNum(r.values.countDEF);
        byCycle.set(cycle, cur);
      });

      kpis.push(
        { label: 'សម័យតេស្តស្តង់ដាសរុប', value: `${total}`, sub: `ផ្សព្វផ្សាយសាធារណៈ ${published} លើក` },
        { label: 'សិស្សចូលប្រឡងសរុប', value: `${totalTested.toLocaleString('en-US')}`, sub: `App ${onlineCount} · សរសេរ ${writtenCount} · អានស្ទាត់ ${oralCount}` },
        { label: 'និទ្ទេស ABC (ជាប់ស្តង់ដា)', value: `${totalABC.toLocaleString('en-US')}`, sub: `អត្រាជាប់ស្តង់ដា ${passRate}%` },
        { label: 'និទ្ទេស DEF (រៀនយឺត)', value: `${totalDEF.toLocaleString('en-US')}`, sub: 'ត្រូវទទួលការបំប៉ន ២.៥ & ជួបអាណាព្យាបាល' }
      );

      breakdownRows.push(
        {
          label: 'សរុបលទ្ធផលតេស្តស្តង់ដាទូទាំងសាលា (ABC ធៀបនឹង DEF)',
          count: `ABC: ${totalABC} · DEF: ${totalDEF}`,
          detail: `សិស្សប្រឡងសរុប ${totalTested} នាក់ (${passRate}% ជាប់ស្តង់ដា)`,
        },
        {
          label: 'ទម្រង់ធ្វើតេស្ត (MoEYS-EdTech App / សរសេរផ្ទាល់ / អានស្ទាត់)',
          count: `${onlineCount} / ${writtenCount} / ${oralCount}`,
          detail: `បានផ្សព្វផ្សាយលទ្ធផលជាសាធារណៈ ${published}/${total} លើក`,
        }
      );

      byCycle.forEach((stat, cycleName) => {
        const rate = stat.tested > 0 ? Math.round((stat.abc / stat.tested) * 100) : 0;
        breakdownRows.push({
          label: `វដ្ត៖ ${cycleName}`,
          count: `ABC ${stat.abc} / DEF ${stat.def}`,
          detail: `${stat.sessions} សម័យ · សិស្សសរុប ${stat.tested} នាក់ (${rate}% ABC)`,
        });
      });
    } else if (book.id === 'principal-2') {
      const studentPlans = filteredRows.filter((r) => r.values.planLevel?.includes('១.១')).length;
      const teacherPlans = filteredRows.filter((r) => r.values.planLevel?.includes('១.២')).length;
      const schoolPlans = filteredRows.filter((r) => r.values.planLevel?.includes('១.៣')).length;
      const selfEvals = filteredRows.filter((r) => r.values.planLevel?.includes('សាលាគំរូ'));
      const signedComplete = filteredRows.filter((r) => r.values.completionStatus?.includes('✓')).length;
      const reviewed = filteredRows.filter((r) => r.values.monthlyReview?.includes('✓')).length;
      const evidenceOk = filteredRows.filter((r) => r.values.evidenceReady?.includes('✓')).length;
      const latestModelScore =
        selfEvals.length > 0
          ? Math.max(...selfEvals.map((r) => toNum(r.values.scoreOrCount)))
          : 0;

      kpis.push(
        { label: 'កំណត់ត្រាផែនការសរុប', value: `${total}`, sub: `មានហត្ថលេខាគ្រប់ ${signedComplete} (${total > 0 ? Math.round((signedComplete / total) * 100) : 0}%)` },
        { label: 'ផែនការសិស្ស & គ្រូ', value: `${studentPlans + teacherPlans}`, sub: `សិស្ស ${studentPlans} · គ្រូ ${teacherPlans}` },
        { label: 'ពិនិត្យខែ & ភ័ស្តុតាង', value: `${reviewed}`, sub: `មានភ័ស្តុតាងសាធារណៈ ${evidenceOk}` },
        { label: 'ពិន្ទុសាលាគំរូខ្ពស់បំផុត', value: latestModelScore > 0 ? `${latestModelScore}` : '—', sub: selfEvals.length > 0 ? `ស្វ័យវាយតម្លៃ ${selfEvals.length} លើក (≥២៤៦/២៤៩ ជាប់)` : 'មិនទាន់មានកំណត់ត្រាពិន្ទុ' }
      );

      breakdownRows.push(
        { label: '១.១ ផែនការរៀនសូត្រប្រចាំឆ្នាំរបស់សិស្ស', count: studentPlans, detail: 'កំណត់គោលដៅនិទ្ទេស A–F និងពិនិត្យប្រចាំខែ' },
        { label: '១.២ ផែនការបង្រៀន ៣ឆ្នាំ-១ឆ្នាំ-៣ខែ របស់គ្រូមុខវិជ្ជា', count: teacherPlans, detail: 'ផែនការលើកកម្ពស់សិស្សនិទ្ទេស ABC' },
        { label: '១.៣ ផែនការកែលម្អសាលារៀន (១ឆ្នាំ ៣ឆ្នាំ និង ៦ឆ្នាំ GEIP)', count: schoolPlans, detail: 'គ្របដណ្តប់វិស័យគោលដៅទាំង ៧' },
        { label: 'ស្វ័យវាយតម្លៃស្តង់ដាសាលាគំរូទាំង ៥ ស្តង់ដា', count: latestModelScore > 0 ? `${latestModelScore} ពិន្ទុ` : `${selfEvals.length} លើក`, detail: `បានវាយតម្លៃ ${selfEvals.length} លើក · មានភ័ស្តុតាង ${evidenceOk}/${total}` },
        { label: 'ការពិនិត្យឡើងវិញប្រចាំខែ និងផ្សព្វផ្សាយសាធារណៈ', count: `${reviewed} / ${total}`, detail: `ផែនការមានហត្ថលេខាពេញលេញ ${signedComplete} កំណត់ត្រា` }
      );
    } else if (book.id === 'principal-3') {
      const cctRows = filteredRows.filter((r) => r.values.committeeType?.includes('គគថ')).length;
      const smcRows = filteredRows.filter((r) => r.values.committeeType?.includes('គគស')).length;
      const electionDone = filteredRows.filter((r) => r.values.electionAndBook?.includes('✓')).length;
      const actionPlanDone = filteredRows.filter((r) => r.values.hasActionPlan?.includes('✓')).length;
      const totalParentObs = filteredRows.reduce((acc, r) => acc + toNum(r.values.parentObsCount), 0);
      const totalContribution = filteredRows.reduce(
        (acc, r) => acc + toNum(r.values.communityContributionRiel),
        0
      );
      const totalHelped = filteredRows.reduce((acc, r) => acc + toNum(r.values.studentsHelped), 0);

      kpis.push(
        { label: 'កំណត់ត្រា គគថ & គគស', value: `${total}`, sub: `គគថ ${cctRows} · គគស ${smcRows}` },
        { label: 'មាតាបិតាសង្កេតថ្នាក់ ១ម៉ោង', value: `${totalParentObs}`, sub: 'សរុបចំនួនលើកចូលសង្កេត (តារាង ២.២)' },
        { label: 'វិភាគទានសហគមន៍សរុប', value: `${totalContribution.toLocaleString('en-US')} ៛`, sub: 'ថវិកា និងតម្លៃសម្ភារៈ (តារាង ២.៤)' },
        { label: 'សិស្សជួបការលំបាកបានជួយ', value: `${totalHelped} នាក់`, sub: `ផែនការសកម្មភាព ${actionPlanDone}/${total}` }
      );

      breakdownRows.push(
        { label: 'គណៈកម្មការគ្រប់គ្រងថ្នាក់រៀន (គគថ ៧ នាក់/ថ្នាក់)', count: cctRows, detail: `បោះឆ្នោត & សៀវភៅរចនាសម្ព័ន្ធគ្រប់ ${electionDone} កំណត់ត្រា` },
        { label: 'គណៈកម្មការគ្រប់គ្រងសាលារៀន (គគស ~១៦ នាក់)', count: smcRows, detail: `មានផែនការសកម្មភាពប្រចាំឆ្នាំ ${actionPlanDone} កំណត់ត្រា` },
        { label: 'ការចូលអង្គុយសង្កេតថ្នាក់រៀន ១ម៉ោងរបស់មាតាបិតា (២.២)', count: `${totalParentObs} លើក`, detail: 'យ៉ាងតិច ២ ដងក្នុង ១ ឆ្នាំសិក្សា' },
        { label: 'វិភាគទាន និងផលជះសហគមន៍គិតជាប្រាក់រៀល (២.៤)', count: `${totalContribution.toLocaleString('en-US')} រៀល`, detail: 'គាំទ្រសាលារៀន បំប៉នសិស្សរៀនយឺត និងសម្ភារៈ' },
        { label: 'ចំនួនសិស្សជួបការលំបាកបានទទួលជំនួយពីសហគមន៍', count: `${totalHelped} នាក់`, detail: 'កង់ ឯកសណ្ឋាន ស្បៀងអាហារ និងសម្ភារៈសិក្សា' }
      );
    } else if (book.id === 'principal-4') {
      const teacherRoles = new Set(['គ្រូមុខវិជ្ជា', 'គ្រូបន្ទុកថ្នាក់', 'គ្រូទទួលបន្ទុកកម្រិតថ្នាក់']);
      const officeRoles = new Set([
        'គ្រូអាយស៊ីធី (ICT)',
        'បុគ្គលិកទីចាត់ការ',
        'នាយករងបច្ចេកទេស',
        'នាយករងរដ្ឋបាល',
      ]);

      const signed = filteredRows.filter((r) => r.values.signedAgreement?.includes('✓')).length;
      const midEval = filteredRows.filter((r) => r.values.midYearEval?.includes('✓')).length;
      const endEval = filteredRows.filter((r) => r.values.endYearEval?.includes('✓')).length;
      const outstanding = filteredRows.filter((r) => r.values.outstandingSelected?.includes('✓')).length;

      const calcGroup = (rows: BookEntryRow[]) => ({
        total: rows.length,
        female: rows.filter((r) => r.values.gender === 'ស្រី').length,
        signed: rows.filter((r) => r.values.signedAgreement?.includes('✓')).length,
        mid: rows.filter((r) => r.values.midYearEval?.includes('✓')).length,
        end: rows.filter((r) => r.values.endYearEval?.includes('✓')).length,
        star: rows.filter((r) => r.values.outstandingSelected?.includes('✓')).length,
      });

      const grpTeachers = calcGroup(filteredRows.filter((r) => teacherRoles.has(r.values.staffRole)));
      const grpOffice = calcGroup(filteredRows.filter((r) => officeRoles.has(r.values.staffRole)));
      const grpPrincipal = calcGroup(filteredRows.filter((r) => r.values.staffRole === 'នាយកសាលា'));

      kpis.push(
        { label: 'បុគ្គលិកអប់រំសរុប', value: `${total}`, sub: `ស្រី ${female} នាក់` },
        { label: 'បានចុះកិច្ចព្រមព្រៀង (✓)', value: `${signed}`, sub: total > 0 ? `${Math.round((signed / total) * 100)}% នៃបុគ្គលិកសរុប` : '0%' },
        { label: 'ស្វ័យវាយតម្លៃពាក់កណ្តាល/ចុងឆ្នាំ', value: `${midEval} / ${endEval}`, sub: 'ពាក់កណ្តាលឆ្នាំ · ចុងឆ្នាំ' },
        { label: 'បុគ្គលិក/គ្រូឆ្នើមប្រចាំឆ្នាំ', value: `${outstanding} នាក់`, sub: 'សម្រាប់ពិធីលើកទឹកចិត្តប្រពៃណី' }
      );

      breakdownRows.push(
        {
          label: '១. គ្រូមុខវិជ្ជា គ្រូបន្ទុកថ្នាក់ និងគ្រូកម្រិតថ្នាក់ (១.១.ក–គ)',
          count: `${grpTeachers.signed} / ${grpTeachers.total} នាក់`,
          detail: `ស្រី ${grpTeachers.female} · ពាក់កណ្តាលឆ្នាំ ${grpTeachers.mid} · ចុងឆ្នាំ ${grpTeachers.end} · ឆ្នើម ${grpTeachers.star}`,
        },
        {
          label: '២. គ្រូ ICT បុគ្គលិកទីចាត់ការ និងនាយករងទាំង ២ (១.២.ក–គ)',
          count: `${grpOffice.signed} / ${grpOffice.total} នាក់`,
          detail: `ស្រី ${grpOffice.female} · ពាក់កណ្តាលឆ្នាំ ${grpOffice.mid} · ចុងឆ្នាំ ${grpOffice.end} · ឆ្នើម ${grpOffice.star}`,
        },
        {
          label: '៣. នាយកសាលា (កិច្ចព្រមព្រៀង ១.៣.ក ជាមួយ គគស & អភិបាល)',
          count: `${grpPrincipal.signed} / ${grpPrincipal.total} នាក់`,
          detail: `ស្រី ${grpPrincipal.female} · ពាក់កណ្តាលឆ្នាំ ${grpPrincipal.mid} · ចុងឆ្នាំ ${grpPrincipal.end} · ឆ្នើម ${grpPrincipal.star}`,
        },
        {
          label: 'សរុបបុគ្គលិកឆ្នើមបានជ្រើសរើសប្រចាំឆ្នាំ (តារាង ៣.១)',
          count: `${outstanding} នាក់`,
          detail: `កិច្ចព្រមព្រៀងសរុប ${signed}/${total} · ស្វ័យវាយតម្លៃចុងឆ្នាំ ${endEval}/${total}`,
        }
      );
    } else if (book.id === 'principal-5') {
      const classCouncils = filteredRows.filter((r) =>
        r.values.councilScope?.includes('ថ្នាក់រៀន')
      ).length;
      const schoolCouncils = filteredRows.filter((r) =>
        r.values.councilScope?.includes('សាលារៀន')
      ).length;
      const avgTables =
        total > 0
          ? Math.round(
              (filteredRows.reduce((acc, r) => acc + toNum(r.values.tablesCompletedCount), 0) /
                total) *
                10
            ) / 10
          : 0;
      const reported = filteredRows.filter((r) => r.values.monthlyReportSubmitted?.includes('✓')).length;
      const verified = filteredRows.filter((r) => r.values.evidenceVerified?.includes('✓')).length;
      const principalListening = filteredRows.filter(
        (r) =>
          r.values.leadershipListeningMet?.includes('នាយក') ||
          r.values.leadershipListeningMet?.includes('ទាំងពីរ')
      ).length;
      const smcListening = filteredRows.filter(
        (r) =>
          r.values.leadershipListeningMet?.includes('គគស') ||
          r.values.leadershipListeningMet?.includes('ទាំងពីរ')
      ).length;

      kpis.push(
        { label: 'ក្រុមប្រឹក្សាសិស្សសកម្ម', value: `${total}`, sub: `ថ្នាក់រៀន ${classCouncils} · សាលារៀន ${schoolCouncils}` },
        { label: 'មធ្យមភាគតារាង ១៥+៥', value: `${avgTables} / 20`, sub: 'តារាងទិន្នន័យរដ្ឋបាលបានកត់ត្រា' },
        { label: 'របាយការណ៍ & ភ័ស្តុតាងខែ', value: `${reported}`, sub: `បានពិនិត្យភ័ស្តុតាង ${verified} លើក` },
        { label: 'វេទិកាស្តាប់យោបល់សិស្ស', value: `${principalListening + smcListening}`, sub: `នាយក ${principalListening} · គគស/អាជ្ញាធរ ${smcListening}` }
      );

      breakdownRows.push(
        { label: 'ក្រុមប្រឹក្សាសិស្សថ្នាក់រៀនសកម្មកត់ត្រា ១៥+៥', count: classCouncils, detail: `មធ្យមភាគ ${avgTables} ក្នុងចំណោម ២០ តារាង` },
        { label: 'របាយការណ៍បូកសរុបប្រចាំខែរបស់ក្រុមប្រឹក្សាសិស្សសាលារៀន', count: `${reported} / ${total}`, detail: `សាលារៀន ${schoolCouncils} កំណត់ត្រា · ពិនិត្យភ័ស្តុតាង ${verified}` },
        { label: 'កិច្ចប្រជុំស្តាប់យោបល់សិស្សជាមួយនាយក/នាយករង (១ម៉ោង/ខែ)', count: `${principalListening} លើក`, detail: 'ផ្ទាល់ ឬតាមប្រព័ន្ធអនឡាញ' },
        { label: 'កិច្ចប្រជុំស្តាប់យោបល់សិស្សជាមួយ គគស & អាជ្ញាធរ (១ម៉ោង/ត្រីមាស)', count: `${smcListening} លើក`, detail: 'អន្តរាគមន៍ដោះស្រាយបញ្ហាសិស្ស-គ្រូជួបការលំបាក' }
      );
    } else if (book.id === 'principal-6') {
      const monthlyMeetings = filteredRows.filter((r) =>
        r.values.meetingType?.includes('ប្រចាំខែ')
      ).length;
      const quarterlyMeetings = filteredRows.filter((r) =>
        r.values.meetingType?.includes('ប្រចាំត្រីមាស')
      ).length;
      const selfEvalMeetings = filteredRows.filter((r) =>
        r.values.meetingType?.includes('សាលាគំរូ')
      ).length;
      const totalAttendees = filteredRows.reduce((acc, r) => acc + toNum(r.values.attendeesCount), 0);
      const scheduleOk = filteredRows.filter((r) => r.values.schedulePublished?.includes('✓')).length;
      const minutesOk = filteredRows.filter((r) => r.values.minutesAndAttendance?.includes('✓')).length;
      const evidenceOk = filteredRows.filter((r) => r.values.evidenceChecked?.includes('✓')).length;
      const sentDoe = filteredRows.filter((r) => r.values.reportSentToDoe?.includes('✓')).length;
      const publicized = filteredRows.filter((r) => r.values.publiclyDisseminated?.includes('✓')).length;

      kpis.push(
        { label: 'កិច្ចប្រជុំតាមដានសរុប', value: `${total}`, sub: `ខែ ${monthlyMeetings} · ត្រីមាស ${quarterlyMeetings} · សាលាគំរូ ${selfEvalMeetings}` },
        { label: 'អ្នកចូលរួមសរុប', value: `${totalAttendees.toLocaleString('en-US')}`, sub: total > 0 ? `មធ្យម ${Math.round(totalAttendees / total)} នាក់/ប្រជុំ` : '0 នាក់' },
        { label: 'កំណត់ហេតុ & ទិន្នន័យ (✓)', value: `${minutesOk}`, sub: `ផ្ទៀងផ្ទាត់ ABC/១៥+៥: ${evidenceOk}` },
        { label: 'ផ្ញើការិយាល័យអប់រំ & ផ្សព្វផ្សាយ', value: `${sentDoe}`, sub: `ផ្សព្វផ្សាយសាធារណៈ ${publicized}/${total}` }
      );

      breakdownRows.push(
        { label: '១. ប្រជុំពិនិត្យតាមដានប្រចាំខែ (ដឹកនាំដោយនាយក — ១.២.ក)', count: `${monthlyMeetings} លើក`, detail: 'ពិនិត្យលទ្ធផលតេស្តខែ ABC/DEF និងទិន្នន័យ ១៥+៥' },
        { label: '២. ប្រជុំពិនិត្យតាមដានប្រចាំត្រីមាស (ដឹកនាំដោយ គគស — ១.២.ខ)', count: `${quarterlyMeetings} លើក`, detail: 'រៀបចំរបាយការណ៍ ២ ទំព័រ (១.២.គ)' },
        { label: '៣. ប្រជុំស្វ័យវាយតម្លៃពិន្ទុស្តង់ដាសាលាគំរូ', count: `${selfEvalMeetings} លើក`, detail: 'ផ្ទៀងផ្ទាត់ពិន្ទុទាំង ៥ ស្តង់ដា' },
        { label: 'លក្ខខណ្ឌ ៤ ចំណុច៖ កាលវិភាគ / កំណត់ហេតុ-វត្តមាន / ផ្សព្វផ្សាយសាធារណៈ', count: `${scheduleOk} / ${minutesOk} / ${publicized}`, detail: `ក្នុងចំណោម ${total} កិច្ចប្រជុំ · ផ្ញើជូនការិយាល័យអប់រំ ${sentDoe} លើក` }
      );
    }

    return { total, female, kpis, breakdownRows };
  }, [book.id, filteredRows]);

  const telegramSummary = useMemo(() => {
    const lines = [
      `${guide?.part3ReportTitleKm || book.titleKm}`,
      `សាលារៀន៖ ${schoolTitle}`,
      `រយៈពេល៖ ${periodFilter === 'ALL' ? 'ទិន្នន័យសរុបទាំងអស់' : periodFilter}`,
      `--------------------------------`,
      ...reportData.breakdownRows.map(
        (r) => `- ${r.label}៖ ${r.count}${r.detail ? ` (${r.detail})` : ''}`
      ),
      `--------------------------------`,
      `អ្នករៀបចំរបាយការណ៍៖ ${generatedByLabel}`,
    ];
    return lines.join('\n');
  }, [guide, book.titleKm, schoolTitle, periodFilter, reportData.breakdownRows, generatedByLabel]);

  const handleCopy = async () => {
    try {
      await navigator.clipboard.writeText(telegramSummary);
      setCopied(true);
      setTimeout(() => setCopied(false), 2500);
    } catch {
      // ignore clipboard errors
    }
  };

  if (!guide) return null;

  return (
    <div className="space-y-5">
      {/* Filter & Export Action Bar */}
      <div className="no-print flex flex-col sm:flex-row sm:items-center justify-between gap-3 bg-slate-50 border border-slate-200 rounded-xl p-4">
        <div className="flex flex-wrap items-center gap-3">
          {periodKey && (
            <div className="flex items-center gap-2">
              <label htmlFor="part3-period-filter" className="text-xs font-medium text-slate-700">
                ច្រោះតាមរយៈពេល៖
              </label>
              <select
                id="part3-period-filter"
                value={periodFilter}
                onChange={(e) => setPeriodFilter(e.target.value)}
                className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg bg-white"
              >
                <option value="ALL">ទាំងអស់ ({entries.length} កំណត់ត្រា)</option>
                {availablePeriods.map((p) => (
                  <option key={p} value={p}>
                    {p}
                  </option>
                ))}
              </select>
            </div>
          )}
          <span className="text-xs text-slate-500">
            ប្រេកង់រាយការណ៍៖ <strong className="text-slate-700">{guide.part3FrequencyKm}</strong>
          </span>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={handleCopy}
            className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg inline-flex items-center gap-1.5 cursor-pointer"
          >
            {copied ? <Check className="w-3.5 h-3.5 text-emerald-700" /> : <Copy className="w-3.5 h-3.5" />}
            <span>{copied ? 'បានចម្លង' : 'ចម្លង Telegram'}</span>
          </button>
          <ExcelPdfToolbar
            compact
            onExportExcel={() =>
              exportTableToAppendixExcel({
                filename: `${book.sheetName}_Part3_Report_${new Date().toISOString().slice(0, 10)}`,
                sheetName: `${book.code}_Part3`,
                appendixCode: `${book.code} · ផ្នែកទី៣`,
                titleKm: guide.part3ReportTitleKm,
                subtitleKm: `រយៈពេល៖ ${periodFilter === 'ALL' ? 'ទិន្នន័យសរុបទាំងអស់' : periodFilter}`,
                schoolTitle: officialSchoolName,
                schoolProfile,
                metaRows: reportData.kpis.map((k) => ({
                  label: k.label,
                  value: k.sub ? `${k.value} (${k.sub})` : k.value,
                })),
                columns: [
                  { key: 'order', label: 'ល.រ', width: 8 },
                  { key: 'label', label: 'បរិយាយលទ្ធផលអនុវត្តតាមសូចនាករក្រសួង ២០២៦', width: 46 },
                  { key: 'count', label: 'លទ្ធផលសរុប', width: 18 },
                  { key: 'detail', label: 'កំណត់សម្គាល់', width: 34 },
                ],
                rows: reportData.breakdownRows.map((row, idx) => ({
                  order: idx + 1,
                  label: row.label,
                  count: row.count,
                  detail: row.detail || '',
                })),
                signatureRoles: guide.signatories,
              })
            }
            onExportPdf={() =>
              exportOfficialAppendixPdf({
                titleKm: guide.part3ReportTitleKm,
                subtitleKm: `ផ្នែកទី៣៖ របាយការណ៍របស់សាលារៀន ទៅការិយាល័យអប់រំ យុវជន និងកីឡា (${
                  periodFilter === 'ALL' ? 'ទិន្នន័យសរុបទាំងអស់' : periodFilter
                })`,
                appendixCode: `${book.code} · ផ្នែកទី៣`,
                bookLabel: book.titleKm,
                schoolTitle: officialSchoolName,
                schoolProfile,
                orientation: 'portrait',
                kpis: reportData.kpis.map((k) => ({ label: k.label, value: k.value })),
                sections: [
                  {
                    kind: 'table',
                    heading: 'តារាងបូកសរុបលទ្ធផលអនុវត្តតាមសូចនាករក្រសួង ២០២៦',
                    columns: [
                      { key: 'order', label: 'ល.រ', align: 'center' },
                      { key: 'label', label: 'បរិយាយលទ្ធផលអនុវត្ត' },
                      { key: 'count', label: 'លទ្ធផលសរុប', align: 'right' },
                      { key: 'detail', label: 'កំណត់សម្គាល់' },
                    ],
                    rows: reportData.breakdownRows.map((row, idx) => ({
                      order: idx + 1,
                      label: row.label,
                      count: row.count,
                      detail: row.detail || '—',
                    })),
                  },
                ],
                signatureRoles: guide.signatories,
              })
            }
          />
        </div>
      </div>

      {/* Printable Official MoEYS Part 3 School Report */}
      <div className="print-container bg-white border border-slate-200 rounded-xl p-6 sm:p-8 max-w-4xl mx-auto space-y-6">
        <div className="text-center pb-5 border-b border-slate-200">
          <p className="text-sm font-bold text-slate-900">ព្រះរាជាណាចក្រកម្ពុជា</p>
          <p className="text-xs font-medium text-slate-700 mt-0.5">ជាតិ សាសនា ព្រះមហាក្សត្រ</p>
          {schoolProfile && (
            <p className="text-xs text-slate-600 mt-2">
              {schoolProfile.province} · {schoolProfile.district}
            </p>
          )}
          <p className="text-xs font-semibold text-blue-900 mt-2.5">
            ផ្នែកទី៣៖ របាយការណ៍របស់សាលារៀន ទៅការិយាល័យអប់រំ យុវជន និងកីឡា ក្រុង ស្រុក ខណ្ឌ
          </p>
          <h3 className="text-lg font-bold text-slate-900 mt-1.5">{guide.part3ReportTitleKm}</h3>
          <p className="text-xs text-slate-600 mt-1">
            សាលារៀន៖ <strong className="text-slate-900">{officialSchoolName}</strong>
            {schoolProfile?.academicYear ? ` · ឆ្នាំសិក្សា ${schoolProfile.academicYear}` : ''} · រយៈពេល៖{' '}
            <strong className="text-slate-900">
              {periodFilter === 'ALL' ? 'ទិន្នន័យសរុបទាំងអស់' : periodFilter}
            </strong>
          </p>
        </div>

        {reportData.total === 0 ? (
          <div className="py-10 text-center border border-dashed border-slate-200 rounded-xl">
            <FileBarChart2 className="w-8 h-8 text-slate-300 mx-auto mb-2" />
            <p className="text-sm font-medium text-slate-700">
              មិនទាន់មានទិន្នន័យក្នុងតារាងតាមដាន (ផ្នែកទី២) សម្រាប់សង្ខេបរបាយការណ៍ទេ
            </p>
            <p className="text-xs text-slate-500 mt-1">
              សូមបញ្ចូលកំណត់ត្រាក្នុងផ្នែកទី២ នោះរបាយការណ៍ផ្នែកទី៣ នឹងគណនាដោយស្វ័យប្រវត្តិពី Google Sheets។
            </p>
          </div>
        ) : (
          <>
            {/* Live Computed KPI Summary Grid */}
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
              {reportData.kpis.map((kpi) => (
                <div key={kpi.label} className="border border-slate-200 rounded-lg p-3.5 bg-slate-50/50">
                  <p className="text-xs text-slate-500">{kpi.label}</p>
                  <p className="text-xl font-bold font-mono tabular-nums text-blue-950 mt-1">
                    {kpi.value}
                  </p>
                  {kpi.sub && <p className="text-xs text-slate-500 mt-1">{kpi.sub}</p>}
                </div>
              ))}
            </div>

            {/* Detailed Summary Breakdown Table */}
            <div className="overflow-x-auto border border-slate-200 rounded-lg">
              <table className="w-full text-left border-collapse text-sm">
                <thead>
                  <tr className="bg-slate-50 border-b border-slate-200 text-xs font-semibold text-slate-700">
                    <th className="py-3 px-4">ល.រ</th>
                    <th className="py-3 px-4">បរិយាយលទ្ធផលអនុវត្តតាមសូចនាករក្រសួង ២០២៦</th>
                    <th className="py-3 px-4 text-right whitespace-nowrap">លទ្ធផលសរុប</th>
                    <th className="py-3 px-4">កំណត់សម្គាល់</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {reportData.breakdownRows.map((row, idx) => (
                    <tr key={row.label}>
                      <td className="py-2.5 px-4 font-mono text-xs text-slate-500">{idx + 1}</td>
                      <td className="py-2.5 px-4 font-medium text-slate-900">{row.label}</td>
                      <td className="py-2.5 px-4 text-right font-mono tabular-nums font-bold text-blue-900 whitespace-nowrap">
                        {row.count}
                      </td>
                      <td className="py-2.5 px-4 text-xs text-slate-600">{row.detail || '—'}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </>
        )}

        {/* Official MoEYS Signatory Block */}
        <div className="pt-6 border-t border-slate-200">
          <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-5 gap-4 text-center text-xs text-slate-700">
            {guide.signatories.map((sig) => {
              const autoName =
                sig === 'នាយកសាលា' && schoolProfile?.principalName
                  ? schoolProfile.principalName
                  : sig === 'ប្រធាន គគស' && schoolProfile?.smcChairName
                  ? schoolProfile.smcChairName
                  : '........................';
              return (
                <div key={sig} className="pt-2">
                  <p className="font-semibold text-slate-900">{sig}</p>
                  <p className="text-slate-500 mt-8">{autoName}</p>
                </div>
              );
            })}
          </div>
          <div className="mt-6 flex items-center justify-between text-xs text-slate-400">
            <span>អ្នករៀបចំរបាយការណ៍៖ {generatedByLabel}</span>
            <span>ទាញទិន្នន័យផ្ទាល់ពី Google Sheets ({book.sheetName})</span>
          </div>
        </div>
      </div>
    </div>
  );
};
