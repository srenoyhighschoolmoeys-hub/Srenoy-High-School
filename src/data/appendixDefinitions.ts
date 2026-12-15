import { BookEntryRow, GovernanceBookConfig } from '../types/governance';

export type AppendixToolKind =
  | 'schedule-matrix' // Teacher Book 1 Appendix 1.1 (6x7 grid)
  | 'model-school-calc' // Principal Book 2 Appendix 1.3 (5 standards)
  | 'abc-analyzer' // Principal Book 1 Table 2.1-2.3 (A-F grade calculator)
  | 'form-builder' // Structured printable official document / form + Save to Sheet
  | 'roster-checklist' // Interactive multi-row roster / checklist / annual calendar + Print + Save to Sheet
  | 'live-summary' // Live breakdown computed from Google Sheet entries + Print
  | 'part3-redirect'; // Direct jump to automated Part 3 DOE report

export interface AppendixFieldSpec {
  key: string;
  labelKm: string;
  type: 'text' | 'textarea' | 'date' | 'number' | 'select';
  options?: string[];
  placeholder?: string;
  defaultValue?: string;
  required?: boolean;
  fullWidth?: boolean;
}

export interface RosterItemTemplate {
  code: string;
  labelKm: string;
  defaultRoleOrDetail?: string;
}

export interface AppendixToolSpec {
  id: string;
  bookId: string;
  code: string; // Must match BookAppendixItem.code
  titleKm: string;
  subtitleKm: string;
  kind: AppendixToolKind;
  formalDocHeader?: string; // Official Khmer document title on printed sheet
  supportsStudentPicker?: boolean;
  externalLinks?: Array<{ label: string; url: string }>;
  fields?: AppendixFieldSpec[];
  rosterTitle?: string;
  rosterColumn1Label?: string;
  rosterColumn2Label?: string;
  rosterItems?: RosterItemTemplate[];
  signatories?: string[];
  /**
   * Maps filled interactive appendix state into a Google Sheet row for the parent book.
   */
  mapToSheetRow?: (
    formValues: Record<string, string>,
    rosterChecked: Record<string, boolean>,
    rosterNotes: Record<string, string>,
    book: GovernanceBookConfig
  ) => Record<string, string>;
}

const todayIso = () => new Date().toISOString().slice(0, 10);

const ANNUAL_12_MONTHS: RosterItemTemplate[] = [
  { code: 'ខែ១១', labelKm: 'ខែវិច្ឆិកា (ដើមឆ្នាំសិក្សា)', defaultRoleOrDetail: 'តេស្តវិនិច្ឆ័យដើមឆ្នាំ / ផែនការ' },
  { code: 'ខែ១២', labelKm: 'ខែធ្នូ (ខែទី២)', defaultRoleOrDetail: 'តេស្តប្រចាំខែទី១' },
  { code: 'ខែ០១', labelKm: 'ខែមករា (ខែទី៣)', defaultRoleOrDetail: 'តេស្តប្រចាំខែទី២ / ត្រីមាសទី១' },
  { code: 'ខែ០២', labelKm: 'ខែកុម្ភៈ (ខែទី៤)', defaultRoleOrDetail: 'តេស្តប្រចាំខែទី៣' },
  { code: 'ខែ០៣', labelKm: 'ខែមីនា (ឆមាសទី១)', defaultRoleOrDetail: 'ប្រឡងឆមាសទី១ / ពាក់កណ្តាលឆ្នាំ' },
  { code: 'ខែ០៤', labelKm: 'ខែមេសា (ខែទី៦)', defaultRoleOrDetail: 'វិស្សមកាលតូច / បំប៉នសិស្សយឺត' },
  { code: 'ខែ០៥', labelKm: 'ខែឧសភា (ខែទី៧)', defaultRoleOrDetail: 'តេស្តប្រចាំខែ / ត្រីមាសទី២' },
  { code: 'ខែ០៦', labelKm: 'ខែមិថុនា (ខែទី៨)', defaultRoleOrDetail: 'តេស្តប្រចាំខែ' },
  { code: 'ខែ០៧', labelKm: 'ខែកក្កដា (ខែទី៩)', defaultRoleOrDetail: 'តេស្តត្រៀមប្រឡងជាតិ / ឆមាស' },
  { code: 'ខែ០៨', labelKm: 'ខែសីហា (ឆមាសទី២)', defaultRoleOrDetail: 'ប្រឡងឆមាសទី២ / បញ្ចប់ឆ្នាំសិក្សា' },
  { code: 'ខែ០៩', labelKm: 'ខែកញ្ញា', defaultRoleOrDetail: 'បូកសរុបឆ្នាំសិក្សា / សាលាគំរូ' },
  { code: 'ខែ១០', labelKm: 'ខែតុលា', defaultRoleOrDetail: 'ត្រៀមឆ្នាំសិក្សាថ្មី' },
];

const CCT_7_ROSTER: RosterItemTemplate[] = [
  { code: '១', labelKm: 'ប្រធាន គគថ (មាតាបិតាទី១)', defaultRoleOrDetail: 'ដឹកនាំ គគថ និងតាមដានថ្នាក់' },
  { code: '២', labelKm: 'អនុប្រធាន គគថ (គ្រូបន្ទុកថ្នាក់)', defaultRoleOrDetail: 'សម្របសម្រួលបច្ចេកទេស និងសិស្ស' },
  { code: '៣', labelKm: 'សមាជិក (មាតាបិតាទី២)', defaultRoleOrDetail: 'គាំទ្រសិស្សជួបការលំបាក' },
  { code: '៤', labelKm: 'សមាជិក (មាតាបិតាទី៣)', defaultRoleOrDetail: 'តាមដានវត្តមាន និងសង្កេតថ្នាក់' },
  { code: '៥', labelKm: 'សមាជិក (ក្រុមប្រឹក្សាសិស្សទី១)', defaultRoleOrDetail: 'ប្រធានក្រុមប្រឹក្សាសិស្សថ្នាក់' },
  { code: '៦', labelKm: 'សមាជិក (ក្រុមប្រឹក្សាសិស្សទី២)', defaultRoleOrDetail: 'ទទួលបន្ទុកទិន្នន័យសិស្ស' },
  { code: '៧', labelKm: 'សមាជិក (ក្រុមប្រឹក្សាសិស្សទី៣)', defaultRoleOrDetail: 'ទទួលបន្ទុកក្លឹបសិក្សា និងបរិស្ថាន' },
];

const SMC_16_ROSTER: RosterItemTemplate[] = [
  { code: '១', labelKm: 'ប្រធានកិត្តិយស (ព្រះចៅអធិការវត្ត / ព្រះសង្ឃ)', defaultRoleOrDetail: 'ផ្តល់ឱវាទ និងកៀរគរសប្បុរសជន' },
  { code: '២', labelKm: 'ប្រធាន គគស (តំណាងសហគមន៍/អាណាព្យាបាល)', defaultRoleOrDetail: 'ដឹកនាំអភិបាលកិច្ចសាលារៀន' },
  { code: '៣', labelKm: 'អនុប្រធានទី១ (ផែនការ និងថវិកាសាលា)', defaultRoleOrDetail: 'ពិនិត្យផែនការកែលម្អ និងហិរញ្ញវត្ថុ' },
  { code: '៤', labelKm: 'អនុប្រធានទី២ (តាមដានការងារគ្រូ និងនាយក)', defaultRoleOrDetail: 'តាមដានកិច្ចព្រមព្រៀង និងតេស្តស្តង់ដា' },
  { code: '៥', labelKm: 'លេខាធិការ (នាយកសាលា)', defaultRoleOrDetail: 'អនុវត្តសេចក្តីសម្រេច និងរបាយការណ៍' },
  { code: '៦', labelKm: 'ហេរញ្ញិក (តំណាងសហគមន៍)', defaultRoleOrDetail: 'គ្រប់គ្រងមូលនិធិសហគមន៍ដោយតម្លាភាព' },
  { code: '៧', labelKm: 'តំណាងក្រុមប្រឹក្សាឃុំ / សង្កាត់', defaultRoleOrDetail: 'គាំទ្រអាជ្ញាធរមូលដ្ឋាន' },
  { code: '៨', labelKm: 'មេភូមិចំណុះសាលា', defaultRoleOrDetail: 'ជួយតាមដានសិស្សបោះបង់ការសិក្សា' },
  { code: '៩', labelKm: 'តំណាងប៉ុស្តិ៍នគរបាលរដ្ឋបាល', defaultRoleOrDetail: 'សុវត្ថិភាពសាលា និងភូមិឃុំសុវត្ថិភាព' },
  { code: '១០', labelKm: 'តំណាងមណ្ឌលសុខភាព', defaultRoleOrDetail: 'ពិនិត្យភ្នែក/ត្រចៀក និងសុខភាពសិស្ស' },
  { code: '១១', labelKm: 'តំណាងប្រធាន គគថ កម្រិតថ្នាក់ទី៧–៩', defaultRoleOrDetail: 'ភ្ជាប់ព័ត៌មានពីថ្នាក់បឋមភូមិ' },
  { code: '១២', labelKm: 'តំណាងប្រធាន គគថ កម្រិតថ្នាក់ទី១០–១២', defaultRoleOrDetail: 'ភ្ជាប់ព័ត៌មានពីថ្នាក់ទុតិយភូមិ' },
  { code: '១៣', labelKm: 'តំណាងអតីតសិស្ស / សប្បុរសជន', defaultRoleOrDetail: 'កៀរគរអាហារូបករណ៍ និងសម្ភារៈ' },
  { code: '១៤', labelKm: 'តំណាងគណៈកម្មការទ្រទ្រង់វត្ត / អាចារ្យ', defaultRoleOrDetail: 'ផ្សព្វផ្សាយលទ្ធផលសិក្សាតាមវត្ត' },
  { code: '១៥', labelKm: 'តំណាងប្រធានក្រុមប្រឹក្សាសិស្សសាលា', defaultRoleOrDetail: 'លើកឡើងសំណូមពរសិស្ស' },
  { code: '១៦', labelKm: 'តំណាងគ្រូបង្រៀន / នាយករង', defaultRoleOrDetail: 'សម្របសម្រួលបច្ចេកទេសបង្រៀន' },
];

const STUDENT_15_TABLES: RosterItemTemplate[] = [
  { code: '១.១.១', labelKm: 'សិស្សស្វ័យសិក្សាតាម MoEYS-EdTech App', defaultRoleOrDetail: 'កត់ត្រាប្រចាំសប្តាហ៍' },
  { code: '១.១.២', labelKm: 'ការជួបពិគ្រោះជាមួយអាណាព្យាបាលសិស្ស', defaultRoleOrDetail: 'កត់ត្រាចំនួនលើក' },
  { code: '១.១.៣', labelKm: 'សិស្សមកយឺត និងអវត្តមានប្រចាំថ្ងៃ', defaultRoleOrDetail: 'កត់ត្រាប្រចាំថ្ងៃ' },
  { code: '១.១.៤', labelKm: 'គ្រូមកយឺត ឬអវត្តមានបង្រៀន', defaultRoleOrDetail: 'កត់ត្រាប្រចាំថ្ងៃ' },
  { code: '១.១.៥', labelKm: 'សកម្មភាពកីឡា និងអប់រំកាយ', defaultRoleOrDetail: 'កត់ត្រាប្រចាំសប្តាហ៍' },
  { code: '១.១.៦', labelKm: 'បរិស្ថាន អនាម័យ និងដាំដើមឈើភូមិបៃតង', defaultRoleOrDetail: 'កត់ត្រាប្រចាំខែ' },
  { code: '១.១.៧', labelKm: 'ការសន្សំប្រាក់របស់សិស្ស', defaultRoleOrDetail: 'កត់ត្រាប្រចាំខែ' },
  { code: '១.១.៨', labelKm: 'ការអភិវឌ្ឍអក្ខរកម្មឌីជីថល/ICT', defaultRoleOrDetail: 'កត់ត្រាប្រចាំខែ' },
  { code: '១.១.៩', labelKm: 'ការរៀនពេញមួយថ្ងៃ និងភាសាបរទេស', defaultRoleOrDetail: 'កត់ត្រាប្រចាំសប្តាហ៍' },
  { code: '១.១.១០', labelKm: 'ការអនុវត្តផែនការរៀនសូត្ររបស់សិស្ស', defaultRoleOrDetail: 'កត់ត្រាប្រចាំខែ' },
  { code: '១.១.១១', labelKm: 'ការពិនិត្យភ្នែក ត្រចៀក និងសុខភាពសិស្ស', defaultRoleOrDetail: 'កត់ត្រាប្រចាំឆមាស' },
  { code: '១.១.១២', labelKm: 'សិស្សទទួលអាហារូបករណ៍ និងជំនួយ', defaultRoleOrDetail: 'កត់ត្រាប្រចាំត្រីមាស' },
  { code: '១.១.១៣', labelKm: 'ការទប់ស្កាត់អំពើហិង្សា និងអាហារូបត្ថម្ភ', defaultRoleOrDetail: 'កត់ត្រាប្រចាំខែ' },
  { code: '១.១.១៤', labelKm: 'ការអនុវត្តគម្រោងស្រាវជ្រាវ STEAM', defaultRoleOrDetail: 'កត់ត្រាប្រចាំត្រីមាស' },
  { code: '១.១.១៥', labelKm: 'ការគ្រប់គ្រងសៀវភៅសិក្សាគោល និងសន្លឹកកិច្ចការ', defaultRoleOrDetail: 'កត់ត្រាប្រចាំខែ' },
];

const TEACHER_5_TABLES: RosterItemTemplate[] = [
  { code: '១.១.១៦', labelKm: 'ការផ្សព្វផ្សាយលទ្ធផលតេស្តស្តង់ដា ABCD/EF', defaultRoleOrDetail: 'ផ្សព្វផ្សាយប្រចាំខែ' },
  { code: '១.១.១៧', labelKm: 'ការប្រកួតអានស្ទាត់ប្រចាំសប្តាហ៍', defaultRoleOrDetail: 'កត់ត្រាប្រចាំសប្តាហ៍' },
  { code: '១.១.១៨', labelKm: 'ផែនការបង្រៀន កិច្ចតែងការ និងទាញទិន្នន័យ EdTech', defaultRoleOrDetail: 'កត់ត្រាប្រចាំខែ' },
  { code: '១.១.១៩', labelKm: 'ការបង្រៀនចម្រុះមុខវិជ្ជាផ្សារភ្ជាប់ប្រាក់ចំណូល', defaultRoleOrDetail: 'កត់ត្រាប្រចាំត្រីមាស' },
  { code: '១.១.២០', labelKm: 'ប្រជុំក្រុមបច្ចេកទេស និងការបង្រៀនសាកល្បង', defaultRoleOrDetail: 'កត់ត្រាប្រចាំខែ' },
];

const CLASSROOM_20_GROUPS: RosterItemTemplate[] = [
  { code: 'ស-០១', labelKm: 'ក្រុមតាមដានវត្តមាន និងអវត្តមានសិស្ស', defaultRoleOrDetail: 'ប្រចាំថ្ងៃ' },
  { code: 'ស-០២', labelKm: 'ក្រុមតាមដានសិស្សមកយឺត និងចេញមុនម៉ោង', defaultRoleOrDetail: 'ប្រចាំថ្ងៃ' },
  { code: 'ស-០៣', labelKm: 'ក្រុមតាមដានកាលវិភាគរៀន និងការងារផ្ទះ', defaultRoleOrDetail: 'ប្រចាំសប្តាហ៍' },
  { code: 'ស-០៤', labelKm: 'ក្រុមតាមដានសិស្សប្រើ MoEYS-EdTech App', defaultRoleOrDetail: 'ប្រចាំសប្តាហ៍' },
  { code: 'ស-០៥', labelKm: 'ក្រុមតាមដានក្លឹបសិក្សា និងជួយមិត្ត', defaultRoleOrDetail: 'ប្រចាំសប្តាហ៍' },
  { code: 'ស-០៦', labelKm: 'ក្រុមតាមដានកិច្ចការផ្ទះ និងសន្លឹកកិច្ចការ', defaultRoleOrDetail: 'ប្រចាំសប្តាហ៍' },
  { code: 'ស-០៧', labelKm: 'ក្រុមតាមដានលទ្ធផលតេស្ត និងសិស្សរៀនយឺត', defaultRoleOrDetail: 'ប្រចាំខែ' },
  { code: 'ស-០៨', labelKm: 'ក្រុមតាមដានគម្រោងស្រាវជ្រាវ STEAM', defaultRoleOrDetail: 'ប្រចាំខែ' },
  { code: 'ស-០៩', labelKm: 'ក្រុមតាមដានបំណិនជីវិត និងគន្លងវិជ្ជាជីវៈ', defaultRoleOrDetail: 'ប្រចាំខែ' },
  { code: 'ស-១០', labelKm: 'ក្រុមតាមដានវិន័យ សីលធម៌ និងឯកសណ្ឋាន', defaultRoleOrDetail: 'ប្រចាំថ្ងៃ' },
  { code: 'ស-១១', labelKm: 'ក្រុមតាមដានអនាម័យថ្នាក់ និងបរិស្ថាន', defaultRoleOrDetail: 'ប្រចាំថ្ងៃ' },
  { code: 'ស-១២', labelKm: 'ក្រុមតាមដានសុខភាព ភ្នែក ត្រចៀក', defaultRoleOrDetail: 'ប្រចាំខែ' },
  { code: 'ស-១៣', labelKm: 'ក្រុមតាមដានសិស្សជួបការលំបាកជីវភាព', defaultRoleOrDetail: 'ប្រចាំខែ' },
  { code: 'ស-១៤', labelKm: 'ក្រុមតាមដានសុវត្ថិភាព និងអំពើហិង្សា', defaultRoleOrDetail: 'ប្រចាំសប្តាហ៍' },
  { code: 'ស-១៥', labelKm: 'ក្រុមតាមដានបណ្ណាល័យ និងសៀវភៅគោល', defaultRoleOrDetail: 'ប្រចាំខែ' },
  { code: 'គ-០១', labelKm: 'ក្រុមតាមដានម៉ោងចូល-ចេញបង្រៀនរបស់គ្រូ', defaultRoleOrDetail: 'ប្រចាំថ្ងៃ' },
  { code: 'គ-០២', labelKm: 'ក្រុមតាមដានគ្រូប្រើទិន្នន័យ EdTech App', defaultRoleOrDetail: 'ប្រចាំសប្តាហ៍' },
  { code: 'គ-០៣', labelKm: 'ក្រុមតាមដានការដាក់ និងកែលំហាត់ផ្ទះ', defaultRoleOrDetail: 'ប្រចាំសប្តាហ៍' },
  { code: 'គ-០៤', labelKm: 'ក្រុមតាមដានការជួយសិស្សរៀនយឺតក្នុងម៉ោង', defaultRoleOrDetail: 'ប្រចាំសប្តាហ៍' },
  { code: 'គ-០៥', labelKm: 'ក្រុមតាមដានការដឹកនាំគម្រោង និងបំណិនជីវិត', defaultRoleOrDetail: 'ប្រចាំខែ' },
];

const SCHOOL_7_DOMAINS: RosterItemTemplate[] = [
  { code: 'ក', labelKm: 'លើកកម្ពស់លទ្ធផលសិក្សាសិស្ស (ABC ≥ ៦០%)', defaultRoleOrDetail: 'ស្តង់ដា ១' },
  { code: 'ខ', labelKm: 'ជួយសិស្សប្រឈមបោះបង់ការសិក្សាឱ្យត្រឡប់មករៀន', defaultRoleOrDetail: 'ស្តង់ដា ១ & ៣' },
  { code: 'គ', labelKm: 'កម្មវិធីបំប៉នសិស្សរៀនយឺត (និទ្ទេស E & F)', defaultRoleOrDetail: 'ស្តង់ដា ២' },
  { code: 'ឃ', labelKm: 'បណ្តុះបណ្តាលគ្រូ និងអភិវឌ្ឍវិជ្ជាជីវៈ (CPD)', defaultRoleOrDetail: 'ស្តង់ដា ២' },
  { code: 'ង', labelKm: 'ពិនិត្យ និងជួយសិស្សមានបញ្ហាភ្នែក ត្រចៀក ពិការភាព', defaultRoleOrDetail: 'ស្តង់ដា ២ & ៣' },
  { code: 'ច', labelKm: 'អប់រំបម្រែបម្រួលអាកាសធាតុ និងសាលាបៃតង', defaultRoleOrDetail: 'ស្តង់ដា ៤' },
  { code: 'ឆ', labelKm: 'ការប្រើប្រាស់បច្ចេកវិទ្យាអប់រំ (MoEYS-EdTech / ICT)', defaultRoleOrDetail: 'ស្តង់ដា ២ & ៤' },
];

const MEETING_4_CRITERIA: RosterItemTemplate[] = [
  { code: 'លក្ខខណ្ឌ ១', labelKm: 'មានកាលវិភាគប្រជុំប្រចាំឆ្នាំផ្សព្វផ្សាយជាសាធារណៈ', defaultRoleOrDetail: 'បិទលើក្តារព័ត៌មានសាលា' },
  { code: 'លក្ខខណ្ឌ ២', labelKm: 'មានកំណត់ហេតុប្រជុំ និងរបាយការណ៍លទ្ធផលច្បាស់លាស់', defaultRoleOrDetail: 'ចុះហត្ថលេខាត្រឹមត្រូវ' },
  { code: 'លក្ខខណ្ឌ ៣', labelKm: 'មានបញ្ជីវត្តមានអ្នកចូលរួមគ្រប់ភាគី (គ្រូ គគថ គគស សិស្ស)', defaultRoleOrDetail: 'ភ្ជាប់ជាមួយកំណត់ហេតុ' },
  { code: 'លក្ខខណ្ឌ ៤', labelKm: 'បានផ្សព្វផ្សាយលទ្ធផលប្រជុំជាសាធារណៈ និងផ្ញើជូនការិយាល័យអប់រំ', defaultRoleOrDetail: 'ផ្សព្វផ្សាយសាលា/ភូមិ/Telegram' },
];

const SUBJECT_10_CHECKLIST: RosterItemTemplate[] = [
  { code: 'ម-០១', labelKm: 'ភាសាខ្មែរ', defaultRoleOrDetail: 'មានវិញ្ញាសា ៣ កម្រិត' },
  { code: 'ម-០២', labelKm: 'គណិតវិទ្យា', defaultRoleOrDetail: 'មានវិញ្ញាសា ៣ កម្រិត' },
  { code: 'ម-០៣', labelKm: 'រូបវិទ្យា', defaultRoleOrDetail: 'មានវិញ្ញាសា ៣ កម្រិត' },
  { code: 'ម-០៤', labelKm: 'គីមីវិទ្យា', defaultRoleOrDetail: 'មានវិញ្ញាសា ៣ កម្រិត' },
  { code: 'ម-០៥', labelKm: 'ជីវវិទ្យា', defaultRoleOrDetail: 'មានវិញ្ញាសា ៣ កម្រិត' },
  { code: 'ម-០៦', labelKm: 'ប្រវត្តិវិទ្យា', defaultRoleOrDetail: 'មានវិញ្ញាសា ៣ កម្រិត' },
  { code: 'ម-០៧', labelKm: 'ផែនដីវិទ្យា', defaultRoleOrDetail: 'មានវិញ្ញាសា ៣ កម្រិត' },
  { code: 'ម-០៨', labelKm: 'ភូមិវិទ្យា', defaultRoleOrDetail: 'មានវិញ្ញាសា ៣ កម្រិត' },
  { code: 'ម-០៩', labelKm: 'សីលធម៌-ពលរដ្ឋ', defaultRoleOrDetail: 'មានវិញ្ញាសា ៣ កម្រិត' },
  { code: 'ម-១០', labelKm: 'ភាសាបរទេស', defaultRoleOrDetail: 'មានវិញ្ញាសា ៣ កម្រិត' },
];

export const APPENDIX_TOOLS_BY_BOOK: Record<string, AppendixToolSpec[]> = {
  // =========================================================================
  // PRINCIPAL BOOK 1 (ន-០១)
  // =========================================================================
  'principal-1': [
    {
      id: 'p1-app-1-1',
      bookId: 'principal-1',
      code: 'ឧបសម្ព័ន្ធ ១.១',
      titleKm: 'កាលវិភាគធ្វើតេស្តស្តង់ដាប្រចាំឆ្នាំ (ខែ១១–ខែ១០)',
      subtitleKm: 'កំណត់កាលបរិច្ឆេទតេស្តស្តង់ដាប្រចាំឆ្នាំសិក្សាទាំង ១២ ខែ សម្រាប់បោះពុម្ពផ្សព្វផ្សាយ',
      kind: 'roster-checklist',
      formalDocHeader: 'កាលវិភាគអនុវត្តតេស្តស្តង់ដាប្រចាំឆ្នាំសិក្សា (ឧបសម្ព័ន្ធ ១.១)',
      fields: [
        { key: 'academicYear', labelKm: 'ឆ្នាំសិក្សា', type: 'text', defaultValue: '២០២៥-២០២៦', required: true },
        { key: 'testMode', labelKm: 'ទម្រង់ធ្វើតេស្តគោល', type: 'select', options: ['អនឡាញ (MoEYS-EdTech App)', 'សរសេរផ្ទាល់លើក្រដាស', 'តេស្តអានស្ទាត់ផ្ទាល់មាត់'] },
        { key: 'coordinator', labelKm: 'អ្នកទទួលខុសត្រូវរៀបចំ', type: 'text', placeholder: 'នាយករងបច្ចេកទេស' },
      ],
      rosterTitle: 'កាលវិភាគតេស្តស្តង់ដាទាំង ១២ ខែ (ធីកខែដែលបានកំណត់ និងបំពេញកាលបរិច្ឆេទ)',
      rosterColumn1Label: 'ខែសិក្សា',
      rosterColumn2Label: 'កាលបរិច្ឆេទ / ប្រភេទតេស្តស្តង់ដា',
      rosterItems: ANNUAL_12_MONTHS,
      signatories: ['នាយករងបច្ចេកទេស', 'នាយកសាលា', 'ប្រធាន គគស'],
      mapToSheetRow: (form, checked, notes) => {
        const count = Object.values(checked).filter(Boolean).length;
        const summary = Object.entries(notes)
          .filter(([k]) => checked[k])
          .slice(0, 4)
          .map(([k, v]) => `${k}: ${v}`)
          .join(' | ');
        return {
          date: todayIso(),
          testCycle: 'តេស្តវិនិច្ឆ័យដើមឆ្នាំ',
          monthPeriod: 'ខែទី១',
          gradeClass: 'ទូទាំងសាលា',
          subject: 'គ្រប់មុខវិជ្ជា (សរុប)',
          testMode: form.testMode || 'អនឡាញ (MoEYS-EdTech App)',
          totalTested: '0',
          countABC: '0',
          countDEF: '0',
          publishedPublicly: 'បានផ្សព្វផ្សាយ (✓)',
          remediationAction: `[ឧបសម្ព័ន្ធ ១.១] កាលវិភាគតេស្តប្រចាំឆ្នាំ (${count}/12 ខែ) · ឆ្នាំសិក្សា ${form.academicYear || ''} · ${summary}`,
        };
      },
    },
    {
      id: 'p1-app-1-2',
      bookId: 'principal-1',
      code: 'ឧបសម្ព័ន្ធ ១.២',
      titleKm: 'គំរូវិញ្ញាសាតេស្ត ៣ កម្រិត (មេរៀន ជាតិ និងអន្តរជាតិ)',
      subtitleKm: 'ផ្ទៀងផ្ទាត់វិញ្ញាសាស្តង់ដាទាំង ១០ មុខវិជ្ជា និងបើកតំណភ្ជាប់ធនាគារវិញ្ញាសាផ្លូវការរបស់ក្រសួង',
      kind: 'roster-checklist',
      formalDocHeader: 'តារាងផ្ទៀងផ្ទាត់គំរូវិញ្ញាសាតេស្តស្តង់ដា ៣ កម្រិត ទាំង ១០ មុខវិជ្ជា (ឧបសម្ព័ន្ធ ១.២)',
      externalLinks: [
        { label: 'វិញ្ញាសាកម្រិតមេរៀន (Lesson)', url: 'https://shorturl.at/Sy6pA' },
        { label: 'វិញ្ញាសាកម្រិតថ្នាក់ជាតិ (National)', url: 'https://shorturl.at/NnL5G' },
        { label: 'វិញ្ញាសាអន្តរជាតិ (PISA)', url: 'https://forms.gle/5cEDQFxpSLjTYeKCA' },
      ],
      fields: [
        { key: 'gradeClass', labelKm: 'កម្រិតថ្នាក់', type: 'text', placeholder: 'ឧ. ទី៧–ទី១២', defaultValue: 'ទី៧–ទី១២' },
        { key: 'testCycle', labelKm: 'សម្រាប់វដ្តតេស្ត', type: 'select', options: ['តេស្តប្រចាំខែ', 'តេស្តប្រចាំត្រីមាស', 'តេស្តឆមាសទី១', 'តេស្តឆមាសទី២ / ចុងឆ្នាំ'] },
      ],
      rosterTitle: 'បញ្ជីផ្ទៀងផ្ទាត់វិញ្ញាសាទាំង ១០ មុខវិជ្ជា',
      rosterColumn1Label: 'មុខវិជ្ជាគោល',
      rosterColumn2Label: 'កម្រិតវិញ្ញាសា / គ្រូរៀបចំ',
      rosterItems: SUBJECT_10_CHECKLIST,
      signatories: ['ប្រធានក្រុមបច្ចេកទេស', 'នាយករងបច្ចេកទេស', 'នាយកសាលា'],
      mapToSheetRow: (form, checked) => {
        const ready = Object.values(checked).filter(Boolean).length;
        return {
          date: todayIso(),
          testCycle: form.testCycle || 'តេស្តប្រចាំខែ',
          monthPeriod: 'ខែទី១',
          gradeClass: form.gradeClass || 'ទូទាំងសាលា',
          subject: 'គ្រប់មុខវិជ្ជា (សរុប)',
          testMode: 'អនឡាញ (MoEYS-EdTech App)',
          totalTested: '0',
          countABC: '0',
          countDEF: '0',
          publishedPublicly: 'បានផ្សព្វផ្សាយ (✓)',
          remediationAction: `[ឧបសម្ព័ន្ធ ១.២] បានផ្ទៀងផ្ទាត់វិញ្ញាសាតេស្ត ៣ កម្រិត រួចរាល់ ${ready}/10 មុខវិជ្ជា`,
        };
      },
    },
    {
      id: 'p1-app-1-3a',
      bookId: 'principal-1',
      code: 'ឧបសម្ព័ន្ធ ១.៣.ក',
      titleKm: 'លិខិតឧទ្ទេសនាមគណៈកម្មការអនុរក្ស និងសំណេរ',
      subtitleKm: 'បង្កើត និងបោះពុម្ពលិខិតឧទ្ទេសនាមចាត់តាំងគណៈកម្មការអនុរក្សប្រឡង និងសំណេរប្រចាំសាលា',
      kind: 'form-builder',
      formalDocHeader: 'លិខិតឧទ្ទេសនាមចាត់តាំងគណៈកម្មការអនុរក្ស និងសំណេរ (ឧបសម្ព័ន្ធ ១.៣.ក)',
      fields: [
        { key: 'letterNo', labelKm: 'លេខលិខិតឧទ្ទេសនាម', type: 'text', placeholder: 'ឧ. ០១២/២៦ ល.ឧ.ស' },
        { key: 'examDate', labelKm: 'កាលបរិច្ឆេទប្រឡង', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'chairName', labelKm: 'ប្រធានគណៈកម្មការអនុរក្ស', type: 'text', placeholder: 'ឈ្មោះប្រធាន', required: true },
        { key: 'viceChairName', labelKm: 'អនុប្រធានគណៈកម្មការ', type: 'text', placeholder: 'ឈ្មោះអនុប្រធាន' },
        { key: 'gradeScope', labelKm: 'ចំនួនបន្ទប់ និងថ្នាក់ប្រឡង', type: 'text', placeholder: 'ឧ. ថ្នាក់ទី៧–១២ (១២ បន្ទប់)' },
        { key: 'communityObservers', labelKm: 'តំណាង គគថ / គគស / មាតាបិតាសង្កេត', type: 'text', placeholder: 'ឈ្មោះតំណាងសហគមន៍' },
        {
          key: 'membersList',
          labelKm: 'បញ្ជីឈ្មោះអនុរក្សតាមបន្ទប់ប្រឡង',
          type: 'textarea',
          placeholder: 'បន្ទប់ទី១៖ លោកគ្រូ ... / អ្នកគ្រូ ...\nបន្ទប់ទី២៖ លោកគ្រូ ...',
          fullWidth: true,
          required: true,
        },
      ],
      signatories: ['ប្រធានគណៈកម្មការ', 'នាយកសាលា', 'ប្រធាន គគស'],
      mapToSheetRow: (form) => ({
        date: form.examDate || todayIso(),
        testCycle: 'តេស្តប្រចាំខែ',
        monthPeriod: 'ខែទី១',
        gradeClass: form.gradeScope || 'ទូទាំងសាលា',
        subject: 'គ្រប់មុខវិជ្ជា (សរុប)',
        testMode: 'សរសេរផ្ទាល់លើក្រដាស',
        totalTested: '0',
        countABC: '0',
        countDEF: '0',
        publishedPublicly: 'បានផ្សព្វផ្សាយ (✓)',
        remediationAction: `[ឧបសម្ព័ន្ធ ១.៣.ក គណៈកម្មការអនុរក្ស/សំណេរ] លេខ ${form.letterNo || '—'} · ប្រធាន៖ ${form.chairName || '—'} · សង្កេត៖ ${form.communityObservers || 'គគថ/គគស'}`,
      }),
    },
    {
      id: 'p1-app-1-3b',
      bookId: 'principal-1',
      code: 'ឧបសម្ព័ន្ធ ១.៣.ខ',
      titleKm: 'លិខិតឧទ្ទេសនាមគណៈកម្មការកំណែ (បិទបាំងឈ្មោះ)',
      subtitleKm: 'បង្កើតលិខិតឧទ្ទេសនាមចាត់តាំងគណៈកម្មការកំណែសន្លឹកកិច្ចការតាមគោលការណ៍ Blind Grading',
      kind: 'form-builder',
      formalDocHeader: 'លិខិតឧទ្ទេសនាមចាត់តាំងគណៈកម្មការកំណែសន្លឹកកិច្ចការ (ឧបសម្ព័ន្ធ ១.៣.ខ)',
      fields: [
        { key: 'letterNo', labelKm: 'លេខលិខិតឧទ្ទេសនាម', type: 'text', placeholder: 'ឧ. ០១៣/២៦ ល.ឧ.ស' },
        { key: 'gradingDate', labelKm: 'កាលបរិច្ឆេទកំណែ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'chairName', labelKm: 'ប្រធានគណៈកម្មការកំណែ', type: 'text', required: true },
        { key: 'gradeScope', labelKm: 'កម្រិតថ្នាក់កែសន្លឹកកិច្ចការ', type: 'text', placeholder: 'ឧ. ថ្នាក់ទី៧–១២' },
        {
          key: 'membersList',
          labelKm: 'បញ្ជីឈ្មោះគ្រូកំណែតាមមុខវិជ្ជា (កែឆ្លាស់បិទបាំងឈ្មោះ)',
          type: 'textarea',
          placeholder: '១. ភាសាខ្មែរ៖ ...\n២. គណិតវិទ្យា៖ ...',
          fullWidth: true,
          required: true,
        },
      ],
      signatories: ['ប្រធានគណៈកម្មការកំណែ', 'នាយករងបច្ចេកទេស', 'នាយកសាលា'],
      mapToSheetRow: (form) => ({
        date: form.gradingDate || todayIso(),
        testCycle: 'តេស្តប្រចាំខែ',
        monthPeriod: 'ខែទី១',
        gradeClass: form.gradeScope || 'ទូទាំងសាលា',
        subject: 'គ្រប់មុខវិជ្ជា (សរុប)',
        testMode: 'សរសេរផ្ទាល់លើក្រដាស',
        totalTested: '0',
        countABC: '0',
        countDEF: '0',
        publishedPublicly: 'បានផ្សព្វផ្សាយ (✓)',
        remediationAction: `[ឧបសម្ព័ន្ធ ១.៣.ខ គណៈកម្មការកំណែ] លេខ ${form.letterNo || '—'} · ប្រធាន៖ ${form.chairName || '—'}`,
      }),
    },
    {
      id: 'p1-app-1-3c',
      bookId: 'principal-1',
      code: 'ឧបសម្ព័ន្ធ ១.៣.គ',
      titleKm: 'លិខិតឧទ្ទេសនាមគណៈកម្មការស្រង់ និងបញ្ចូលពិន្ទុ',
      subtitleKm: 'បង្កើតលិខិតឧទ្ទេសនាមចាត់តាំងគណៈកម្មការស្រង់ពិន្ទុ បំប្លែងនិទ្ទេស A–F និងផ្សព្វផ្សាយសាធារណៈ',
      kind: 'form-builder',
      formalDocHeader: 'លិខិតឧទ្ទេសនាមគណៈកម្មការស្រង់ និងបញ្ចូលពិន្ទុ (ឧបសម្ព័ន្ធ ១.៣.គ)',
      fields: [
        { key: 'letterNo', labelKm: 'លេខលិខិតឧទ្ទេសនាម', type: 'text', placeholder: 'ឧ. ០១៤/២៦ ល.ឧ.ស' },
        { key: 'entryDate', labelKm: 'កាលបរិច្ឆេទស្រង់ពិន្ទុ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'chairName', labelKm: 'ប្រធានគណៈកម្មការបញ្ចូលពិន្ទុ', type: 'text', required: true },
        { key: 'gradeScope', labelKm: 'វិសាលភាពថ្នាក់', type: 'text', placeholder: 'ឧ. ទូទាំងសាលា' },
        {
          key: 'membersList',
          labelKm: 'សមាជិកស្រង់ពិន្ទុ គ្រូ ICT និងតំណាង គគស ត្រួតពិនិត្យ',
          type: 'textarea',
          fullWidth: true,
          required: true,
        },
      ],
      signatories: ['ប្រធានគណៈកម្មការបញ្ចូលពិន្ទុ', 'នាយកសាលា', 'ប្រធាន គគស'],
      mapToSheetRow: (form) => ({
        date: form.entryDate || todayIso(),
        testCycle: 'តេស្តប្រចាំខែ',
        monthPeriod: 'ខែទី១',
        gradeClass: form.gradeScope || 'ទូទាំងសាលា',
        subject: 'គ្រប់មុខវិជ្ជា (សរុប)',
        testMode: 'អនឡាញ (MoEYS-EdTech App)',
        totalTested: '0',
        countABC: '0',
        countDEF: '0',
        publishedPublicly: 'បានផ្សព្វផ្សាយ (✓)',
        remediationAction: `[ឧបសម្ព័ន្ធ ១.៣.គ គណៈកម្មការស្រង់/បញ្ចូលពិន្ទុ] លេខ ${form.letterNo || '—'} · ប្រធាន៖ ${form.chairName || '—'}`,
      }),
    },
    {
      id: 'p1-app-2-1',
      bookId: 'principal-1',
      code: 'តារាង ២.១–២.៣',
      titleKm: 'វិភាគ និងគណនានិទ្ទេស ABC និង DEF តាមថ្នាក់ និងមុខវិជ្ជា',
      subtitleKm: 'បញ្ចូលចំនួនសិស្សតាមនិទ្ទេស A, B, C, D, E, F ដើម្បីគណនាភាគរយ ABC/DEF ស្វ័យប្រវត្តិ និងរក្សាទុកចូល Sheet',
      kind: 'abc-analyzer',
      formalDocHeader: 'តារាងបូកសរុបចំណាត់ថ្នាក់និទ្ទេស ABC និង DEF តេស្តស្តង់ដា (តារាង ២.១–២.៣)',
      signatories: ['គ្រូបន្ទុកថ្នាក់/មុខវិជ្ជា', 'ប្រធាន គគថ', 'នាយកសាលា'],
    },
    {
      id: 'p1-app-2-4',
      bookId: 'principal-1',
      code: 'តារាង ២.៤',
      titleKm: 'បញ្ជីតាមដានសិស្សរៀនយឺត (និទ្ទេស E & F) ប្រៀបធៀបដើមឆ្នាំ–តាមកាល',
      subtitleKm: 'កត់ត្រាសិស្សនិទ្ទេស E និង F ដើម្បីតាមដានការវិវត្តពិន្ទុពីដើមឆ្នាំដល់ចុងឆ្នាំសិក្សា',
      kind: 'form-builder',
      formalDocHeader: 'បញ្ជីតាមដានវឌ្ឍនភាពសិស្សរៀនយឺត និទ្ទេស E & F (តារាង ២.៤)',
      supportsStudentPicker: true,
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'studentName', labelKm: 'គោត្តនាម-នាមសិស្ស (E/F)', type: 'text', required: true },
        { key: 'gradeClass', labelKm: 'ថ្នាក់', type: 'text', required: true },
        { key: 'subject', labelKm: 'មុខវិជ្ជារៀនយឺត', type: 'select', options: ['ភាសាខ្មែរ', 'គណិតវិទ្យា', 'រូបវិទ្យា', 'គីមីវិទ្យា', 'ជីវវិទ្យា', 'ភាសាបរទេស', 'គ្រប់មុខវិជ្ជា (សរុប)'] },
        { key: 'baselineGrade', labelKm: 'និទ្ទេសដើមឆ្នាំ', type: 'select', options: ['F (<៥០ ពិន្ទុ)', 'E (៥១–៦០ ពិន្ទុ)', 'D (៦១–៧០ ពិន្ទុ)'] },
        { key: 'currentGrade', labelKm: 'និទ្ទេសបច្ចុប្បន្នក្រោយបំប៉ន', type: 'select', options: ['F (<៥០)', 'E (៥១–៦០)', 'D (៦១–៧០)', 'C (៧១–៧៩)', 'B (៨០–៨៩)', 'A (៩០–១០០)'] },
        { key: 'note', labelKm: 'មូលហេតុចម្បង និងការវិវត្តរបស់សិស្ស', type: 'textarea', fullWidth: true },
      ],
      signatories: ['គ្រូបន្ទុកថ្នាក់', 'គ្រូមុខវិជ្ជា', 'នាយកសាលា'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        testCycle: 'តេស្តប្រចាំខែ',
        monthPeriod: 'ខែទី២',
        gradeClass: form.gradeClass || '',
        subject: form.subject || 'ភាសាខ្មែរ',
        testMode: 'សរសេរផ្ទាល់លើក្រដាស',
        totalTested: '1',
        countABC: ['A', 'B', 'C'].some((g) => (form.currentGrade || '').startsWith(g)) ? '1' : '0',
        countDEF: ['A', 'B', 'C'].some((g) => (form.currentGrade || '').startsWith(g)) ? '0' : '1',
        publishedPublicly: 'បានផ្សព្វផ្សាយ (✓)',
        remediationAction: `[តារាង ២.៤] សិស្ស ${form.studentName || ''} · ដើមឆ្នាំ ${form.baselineGrade || ''} → បច្ចុប្បន្ន ${form.currentGrade || ''} · ${form.note || ''}`,
      }),
    },
    {
      id: 'p1-app-2-5',
      bookId: 'principal-1',
      code: 'តារាង ២.៥',
      titleKm: 'កម្មវិធីបំប៉នសិស្សរៀនយឺត (ជ្រើសវិធានការបំប៉នកូដ ១–២១)',
      subtitleKm: 'ជ្រើសរើស និងកត់ត្រាវិធានការបង្រៀនបំប៉នជាក់លាក់សម្រាប់សិស្សនិទ្ទេស E & F',
      kind: 'form-builder',
      formalDocHeader: 'ផែនការអនុវត្តកម្មវិធីបំប៉នសិស្សរៀនយឺត កូដ ១–២១ (តារាង ២.៥)',
      supportsStudentPicker: true,
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទចាប់ផ្តើមបំប៉ន', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'studentName', labelKm: 'ឈ្មោះសិស្ស / ក្រុមសិស្សបំប៉ន', type: 'text', required: true },
        { key: 'gradeClass', labelKm: 'ថ្នាក់', type: 'text', required: true },
        { key: 'subject', labelKm: 'មុខវិជ្ជាបំប៉ន', type: 'select', options: ['ភាសាខ្មែរ', 'គណិតវិទ្យា', 'រូបវិទ្យា', 'គីមីវិទ្យា', 'ជីវវិទ្យា', 'ភាសាបរទេស'] },
        {
          key: 'programCode',
          labelKm: 'វិធីសាស្ត្របំប៉នគោល (កូដ ១–២១)',
          type: 'select',
          options: [
            'បង្រៀនបំប៉នបន្ថែមម៉ោងក្រោយម៉ោងរៀន',
            'ក្លឹបសិក្សាជួយមិត្ត (សិស្សពូកែជួយសិស្សយឺត)',
            'ហ្វឹកហាត់លំហាត់ឡើងវិញតាម MoEYS-EdTech App',
            'ផ្តល់សន្លឹកកិច្ចការ និងលំហាត់គោលប្រចាំសប្តាហ៍',
            'បង្រៀន ១ ទល់ ១ តាមមេរៀនខ្សោយ',
          ],
          fullWidth: true,
        },
        { key: 'remediationDetail', labelKm: 'ម៉ោងបំប៉ន គ្រូទទួលបន្ទុក និងលទ្ធផលរំពឹងទុក', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['គ្រូបង្រៀនបំប៉ន', 'ប្រធាន គគថ', 'នាយកសាលា'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        testCycle: 'តេស្តប្រចាំខែ',
        monthPeriod: 'ខែទី២',
        gradeClass: form.gradeClass || '',
        subject: form.subject || 'ភាសាខ្មែរ',
        testMode: 'សរសេរផ្ទាល់លើក្រដាស',
        totalTested: '1',
        countABC: '0',
        countDEF: '1',
        publishedPublicly: 'បានផ្សព្វផ្សាយ (✓)',
        remediationAction: `[តារាង ២.៥ បំប៉ន] ${form.studentName || ''} · ${form.programCode || ''} · ${form.remediationDetail || ''}`,
      }),
    },
    {
      id: 'p1-app-2-6',
      bookId: 'principal-1',
      code: 'តារាង ២.៦',
      titleKm: 'កំណត់ត្រាជួបពិគ្រោះជាមួយអាណាព្យាបាលសិស្ស',
      subtitleKm: 'កត់ត្រាការជួបពិភាក្សាជាមួយមាតាបិតា/អាណាព្យាបាលនៅសាលា ផ្ទះសិស្ស ឬផ្ទះគ្រូ',
      kind: 'form-builder',
      formalDocHeader: 'កំណត់ត្រាជួបពិគ្រោះជាមួយអាណាព្យាបាលសិស្សរៀនយឺត (តារាង ២.៦)',
      supportsStudentPicker: true,
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទជួបពិគ្រោះ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'studentName', labelKm: 'ឈ្មោះសិស្ស', type: 'text', required: true },
        { key: 'gradeClass', labelKm: 'ថ្នាក់', type: 'text', required: true },
        { key: 'parentName', labelKm: 'ឈ្មោះមាតាបិតា / អាណាព្យាបាល', type: 'text', required: true },
        { key: 'meetingPlace', labelKm: 'ទីកន្លែងជួបពិគ្រោះ', type: 'select', options: ['នៅសាលារៀន', 'ចុះដល់ផ្ទះសិស្ស', 'នៅផ្ទះគ្រូ / វត្ត / សាលាភូមិ', 'តាមទូរស័ព្ទ / Telegram'] },
        { key: 'agreementNote', labelKm: 'ខ្លឹមសារពិភាក្សា និងការឯកភាពរួមរវាងគ្រូ និងអាណាព្យាបាល', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['អាណាព្យាបាលសិស្ស', 'គ្រូបន្ទុកថ្នាក់', 'ប្រធាន គគថ'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        testCycle: 'តេស្តប្រចាំខែ',
        monthPeriod: 'ខែទី២',
        gradeClass: form.gradeClass || '',
        subject: 'គ្រប់មុខវិជ្ជា (សរុប)',
        testMode: 'សរសេរផ្ទាល់លើក្រដាស',
        totalTested: '1',
        countABC: '0',
        countDEF: '1',
        publishedPublicly: 'បានផ្សព្វផ្សាយ (✓)',
        remediationAction: `[តារាង ២.៦ ជួបអាណាព្យាបាល] សិស្ស ${form.studentName || ''} · អាណាព្យាបាល ${form.parentName || ''} (${form.meetingPlace || ''}) · ${form.agreementNote || ''}`,
      }),
    },
    {
      id: 'p1-app-3-1',
      bookId: 'principal-1',
      code: 'របាយការណ៍ ៣.១–៣.២',
      titleKm: 'របាយការណ៍សរុបលទ្ធផលតេស្តស្តង់ដា ABC / DEF ជូនការិយាល័យអប់រំ',
      subtitleKm: 'បើករបាយការណ៍ផ្នែកទី៣ ដែលគណនាស្វ័យប្រវត្តិពីទិន្នន័យ Google Sheets',
      kind: 'part3-redirect',
    },
  ],

  // =========================================================================
  // PRINCIPAL BOOK 2 (ន-០២)
  // =========================================================================
  'principal-2': [
    {
      id: 'p2-app-1-1',
      bookId: 'principal-2',
      code: 'ឧបសម្ព័ន្ធ ១.១',
      titleKm: 'ផែនការរៀនសូត្រប្រចាំឆ្នាំរបស់សិស្ស (A–F)',
      subtitleKm: 'បង្កើតផែនការសិក្សា ១ ឆ្នាំរបស់សិស្សផ្អែកលើពិន្ទុដើមឆ្នាំ និងគោលដៅប្រចាំខែ សម្រាប់បោះពុម្ពចុះហត្ថលេខា',
      kind: 'form-builder',
      formalDocHeader: 'ផែនការរៀនសូត្រប្រចាំឆ្នាំសិក្សារបស់សិស្ស (ឧបសម្ព័ន្ធ ១.១)',
      supportsStudentPicker: true,
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទរៀបចំ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'studentName', labelKm: 'គោត្តនាម-នាមសិស្ស', type: 'text', required: true },
        { key: 'gradeClass', labelKm: 'ថ្នាក់', type: 'text', required: true },
        { key: 'baselineScore', labelKm: 'ពិន្ទុ/និទ្ទេសដើមឆ្នាំ', type: 'select', options: ['F (<៥០)', 'E (៥១–៦០)', 'D (៦១–៧០)', 'C (៧១–៧៩)', 'B (៨០–៨៩)', 'A (៩០–១០០)'] },
        { key: 'targetGrade', labelKm: 'គោលដៅនិទ្ទេសចុងឆ្នាំ', type: 'select', options: ['និទ្ទេស A (៩០–១០០)', 'និទ្ទេស B (៨០–៨៩)', 'និទ្ទេស C (៧១–៧៩)'] },
        { key: 'weakSubjects', labelKm: 'មុខវិជ្ជាត្រូវពង្រឹងបន្ថែម', type: 'text', placeholder: 'ឧ. គណិតវិទ្យា, រូបវិទ្យា' },
        { key: 'actionPlan', labelKm: 'សកម្មភាពរៀនសូត្រប្រចាំខែ (ស្វ័យសិក្សា EdTech / ក្លឹប / បំប៉ន)', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['សិស្សសាមីខ្លួន', 'អាណាព្យាបាលសិស្ស', 'គ្រូបន្ទុកថ្នាក់', 'ប្រធាន គគថ'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: 'ខែទី១',
        planLevel: 'ផែនការសិស្ស ១ឆ្នាំ (១.១)',
        targetUnit: `${form.studentName || ''} (ថ្នាក់ ${form.gradeClass || ''})`,
        targetArea: 'ក. លើកកម្ពស់លទ្ធផលសិក្សាសិស្ស (ស្តង់ដា ១)',
        completionStatus: 'មានគ្រប់លក្ខខណ្ឌ (✓)',
        monthlyReview: 'បានពិនិត្យ (✓)',
        evidenceReady: 'មាន (✓)',
        scoreOrCount: '1',
        note: `[ឧបសម្ព័ន្ធ ១.១] ដើមឆ្នាំ ${form.baselineScore || ''} → គោលដៅ ${form.targetGrade || ''} · ពង្រឹង៖ ${form.weakSubjects || ''} · ${form.actionPlan || ''}`,
      }),
    },
    {
      id: 'p2-app-1-2',
      bookId: 'principal-2',
      code: 'ឧបសម្ព័ន្ធ ១.២',
      titleKm: 'ផែនការបង្រៀន ៣ឆ្នាំ ១ឆ្នាំ និង ៣ខែ របស់គ្រូមុខវិជ្ជា',
      subtitleKm: 'កំណត់គោលដៅបង្កើនភាគរយសិស្សជាប់ស្តង់ដា ABC ពីឆ្នាំទី១ ដល់ឆ្នាំទី៣ តាមមុខវិជ្ជា',
      kind: 'form-builder',
      formalDocHeader: 'ផែនការបង្រៀន ៣ឆ្នាំ ១ឆ្នាំ និង ៣ខែ របស់គ្រូមុខវិជ្ជា (ឧបសម្ព័ន្ធ ១.២)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'teacherName', labelKm: 'ឈ្មោះគ្រូមុខវិជ្ជា', type: 'text', required: true },
        { key: 'subject', labelKm: 'មុខវិជ្ជាបង្រៀន', type: 'text', placeholder: 'ឧ. គណិតវិទ្យា', required: true },
        { key: 'gradeScope', labelKm: 'ថ្នាក់ទទួលបន្ទុក', type: 'text', placeholder: 'ឧ. ថ្នាក់ទី៩A, ៩B' },
        { key: 'year1Target', labelKm: 'គោលដៅ ABC ឆ្នាំទី១ (%)', type: 'number', placeholder: 'ឧ. 25', defaultValue: '25' },
        { key: 'year2Target', labelKm: 'គោលដៅ ABC ឆ្នាំទី២ (%)', type: 'number', placeholder: 'ឧ. 40', defaultValue: '40' },
        { key: 'year3Target', labelKm: 'គោលដៅ ABC ឆ្នាំទី៣ (%)', type: 'number', placeholder: 'ឧ. 60', defaultValue: '60' },
        { key: 'strategies', labelKm: 'យុទ្ធសាស្ត្របង្រៀន ៣ ខែ និងការជួយសិស្សរៀនយឺត E & F', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['គ្រូមុខវិជ្ជា', 'ប្រធានក្រុមបច្ចេកទេស', 'នាយករងបច្ចេកទេស', 'នាយកសាលា'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: 'ត្រីមាសទី១',
        planLevel: 'ផែនការបង្រៀនគ្រូ ៣ឆ្នាំ-១ឆ្នាំ-៣ខែ (១.២)',
        targetUnit: `${form.teacherName || ''} (${form.subject || ''} · ${form.gradeScope || ''})`,
        targetArea: 'ក. លើកកម្ពស់លទ្ធផលសិក្សាសិស្ស (ស្តង់ដា ១)',
        completionStatus: 'មានគ្រប់លក្ខខណ្ឌ (✓)',
        monthlyReview: 'បានពិនិត្យ (✓)',
        evidenceReady: 'មាន (✓)',
        scoreOrCount: form.year1Target || '0',
        note: `[ឧបសម្ព័ន្ធ ១.២] គោលដៅ ABC៖ ឆ្នាំទី១=${form.year1Target || 0}% → ឆ្នាំទី២=${form.year2Target || 0}% → ឆ្នាំទី៣=${form.year3Target || 0}% · ${form.strategies || ''}`,
      }),
    },
    {
      id: 'p2-app-1-3ab',
      bookId: 'principal-2',
      code: 'ឧបសម្ព័ន្ធ ១.៣.ក/ខ',
      titleKm: 'ផែនការកែលម្អសាលារៀន ៦ឆ្នាំ / ៣ឆ្នាំ / ១ឆ្នាំ (គគស)',
      subtitleKm: 'រៀបចំផែនការអភិវឌ្ឍន៍សាលារៀន ៣ ដំណាក់កាល ភ្ជាប់នឹងថវិកា និងការគាំទ្រសហគមន៍',
      kind: 'form-builder',
      formalDocHeader: 'ផែនការកែលម្អសាលារៀន ៦ឆ្នាំ / ៣ឆ្នាំ / ១ឆ្នាំ (ឧបសម្ព័ន្ធ ១.៣.ក/ខ)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទអនុម័ត', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'planHorizon', labelKm: 'កម្រិតរយៈពេលផែនការ', type: 'select', options: ['ផែនការប្រតិបត្តិប្រចាំឆ្នាំ (១ ឆ្នាំ)', 'ផែនការអភិវឌ្ឍន៍សាលា (៣ ឆ្នាំ)', 'ផែនការយុទ្ធសាស្ត្រសាលា (៦ ឆ្នាំ)'], required: true },
        { key: 'budgetSource', labelKm: 'ប្រភពថវិកា (SIF / សហគមន៍ / ដៃគូ)', type: 'text', placeholder: 'ឧ. ថវិកាដំណើរការសាលា + មូលនិធិ គគស' },
        { key: 'priorityArea', labelKm: 'អាទិភាពស្តង់ដាសាលាគំរូ', type: 'select', options: ['ស្តង់ដា ១៖ លទ្ធផលសិក្សាសិស្ស', 'ស្តង់ដា ២៖ ដំណើរការបង្រៀន-រៀន', 'ស្តង់ដា ៣៖ ការចូលរួមសហគមន៍', 'ស្តង់ដា ៤៖ រដ្ឋបាល និងប្រតិបត្តិការ', 'ស្តង់ដា ៥៖ គណនេយ្យភាព'] },
        { key: 'planDetails', labelKm: 'សកម្មភាពអាទិភាព ថវិកាគ្រោង និងលទ្ធផលរំពឹងទុក', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['នាយកសាលា', 'ប្រធាន គគស', 'ប្រធានការិយាល័យអប់រំ'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: 'ដើមឆ្នាំសិក្សា',
        planLevel: 'ផែនការកែលម្អសាលារៀន ១ឆ្នាំ/៣ឆ្នាំ/៦ឆ្នាំ (១.៣)',
        targetUnit: form.planHorizon || 'ផែនការសាលារៀន',
        targetArea: form.priorityArea || 'សរុបស្តង់ដាសាលាគំរូទាំង ៥ ស្តង់ដា',
        completionStatus: 'មានគ្រប់លក្ខខណ្ឌ (✓)',
        monthlyReview: 'បានពិនិត្យ (✓)',
        evidenceReady: 'មាន (✓)',
        scoreOrCount: '1',
        note: `[ឧបសម្ព័ន្ធ ១.៣.ក/ខ] ថវិកា៖ ${form.budgetSource || ''} · ${form.planDetails || ''}`,
      }),
    },
    {
      id: 'p2-app-1-3',
      bookId: 'principal-2',
      code: 'ឧបសម្ព័ន្ធ ១.៣.គ',
      titleKm: 'គណនាពិន្ទុស្វ័យវាយតម្លៃស្តង់ដាសាលាគំរូទាំង ៥ ស្តង់ដា',
      subtitleKm: 'គណនាពិន្ទុស្វ័យវាយតម្លៃស្តង់ដាសាលាគំរូទាំង ៥ ស្តង់ដា (៤១០/៤១៥ ពិន្ទុ, ជាប់ ≥៦០%) និងរក្សាទុកចូល Sheet',
      kind: 'model-school-calc',
      formalDocHeader: 'តារាងស្វ័យវាយតម្លៃពិន្ទុស្តង់ដាសាលាគំរូទាំង ៥ ស្តង់ដា (ឧបសម្ព័ន្ធ ១.៣.គ)',
      signatories: ['នាយករង', 'នាយកសាលា', 'ប្រធាន គគស'],
    },
    {
      id: 'p2-app-2-1',
      bookId: 'principal-2',
      code: 'តារាង ២.១–២.៣',
      titleKm: 'តារាងតាមដានវិស័យគោលដៅទាំង ៧ របស់សាលារៀន (ក–ឆ)',
      subtitleKm: 'ផ្ទៀងផ្ទាត់ការអនុវត្តផែនការសាលាគ្រប់វិស័យទាំង ៧ ភ័ស្តុតាង និងការពិនិត្យប្រចាំខែ',
      kind: 'roster-checklist',
      formalDocHeader: 'តារាងតាមដានវឌ្ឍនភាពវិស័យគោលដៅទាំង ៧ របស់សាលារៀន (តារាង ២.៣)',
      fields: [
        { key: 'monthPeriod', labelKm: 'ខែ/ត្រីមាសតាមដាន', type: 'select', options: ['ត្រីមាសទី១', 'ត្រីមាសទី២', 'ត្រីមាសទី៣', 'ខែទី១', 'ខែទី២', 'ខែទី៣'] },
        { key: 'reviewer', labelKm: 'អ្នកពិនិត្យវាយតម្លៃ', type: 'text', placeholder: 'នាយកសាលា / គគស' },
      ],
      rosterTitle: 'វិស័យគោលដៅទាំង ៧ ចំណុច (ធីកវិស័យដែលមានភ័ស្តុតាង និងកត់ត្រាវឌ្ឍនភាព)',
      rosterColumn1Label: 'វិស័យគោលដៅ (ក–ឆ)',
      rosterColumn2Label: 'លទ្ធផល និងភ័ស្តុតាងជាក់ស្តែង',
      rosterItems: SCHOOL_7_DOMAINS,
      signatories: ['នាយកសាលា', 'ប្រធាន គគស'],
      mapToSheetRow: (form, checked, notes) => {
        const done = Object.values(checked).filter(Boolean).length;
        const details = Object.entries(notes)
          .filter(([k]) => checked[k])
          .map(([k, v]) => `(${k}) ${v}`)
          .join(' · ');
        return {
          date: todayIso(),
          monthPeriod: form.monthPeriod || 'ត្រីមាសទី១',
          planLevel: 'ផែនការកែលម្អសាលារៀន ១ឆ្នាំ/៣ឆ្នាំ/៦ឆ្នាំ (១.៣)',
          targetUnit: form.reviewer || 'គណៈគ្រប់គ្រងសាលា និង គគស',
          targetArea: 'សរុបស្តង់ដាសាលាគំរូទាំង ៥ ស្តង់ដា',
          completionStatus: done >= 5 ? 'មានគ្រប់លក្ខខណ្ឌ (✓)' : 'កំពុងរៀបចំ',
          monthlyReview: 'បានពិនិត្យ (✓)',
          evidenceReady: 'មាន (✓)',
          scoreOrCount: String(done),
          note: `[តារាង ២.៣] អនុវត្តបាន ${done}/7 វិស័យគោលដៅ · ${details}`,
        };
      },
    },
    {
      id: 'p2-app-3-1',
      bookId: 'principal-2',
      code: 'របាយការណ៍ ៣.១',
      titleKm: 'របាយការណ៍សរុបវឌ្ឍនភាពផែនការ ៣ កម្រិត និងពិន្ទុសាលាគំរូ',
      subtitleKm: 'បើករបាយការណ៍ផ្នែកទី៣ ស្វ័យប្រវត្តិជូនការិយាល័យអប់រំ',
      kind: 'part3-redirect',
    },
  ],

  // =========================================================================
  // PRINCIPAL BOOK 3 (ន-០៣)
  // =========================================================================
  'principal-3': [
    {
      id: 'p3-app-1-1',
      bookId: 'principal-3',
      code: 'ឧបសម្ព័ន្ធ ១.១',
      titleKm: 'លិខិតទទួលស្គាល់ និងរចនាសម្ព័ន្ធ គគថ (៧ នាក់/ថ្នាក់)',
      subtitleKm: 'បំពេញសមាសភាព គគថ ទាំង ៧ នាក់ប្រចាំថ្នាក់រៀន ដើម្បីបោះពុម្ពសៀវភៅរចនាសម្ព័ន្ធ និងរក្សាទុកចូល Sheet',
      kind: 'roster-checklist',
      formalDocHeader: 'លិខិតទទួលស្គាល់សមាសភាព គណៈកម្មការគ្រប់គ្រងថ្នាក់រៀន (គគថ) ៧ នាក់ (ឧបសម្ព័ន្ធ ១.១)',
      fields: [
        { key: 'gradeClass', labelKm: 'ថ្នាក់រៀន', type: 'text', placeholder: 'ឧ. ថ្នាក់ទី៩A', required: true },
        { key: 'electionDate', labelKm: 'កាលបរិច្ឆេទបោះឆ្នោត', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'quarter', labelKm: 'ត្រីមាស', type: 'select', options: ['ត្រីមាសទី១', 'ត្រីមាសទី២', 'ត្រីមាសទី៣', 'ត្រីមាសទី៤'] },
      ],
      rosterTitle: 'បញ្ជីសមាសភាព គគថ ទាំង ៧ នាក់ (មាតាបិតា ៣ + គ្រូ ១ + សិស្ស ៣)',
      rosterColumn1Label: 'តួនាទីក្នុង គគថ',
      rosterColumn2Label: 'គោត្តនាម-នាម និងលេខទូរស័ព្ទ',
      rosterItems: CCT_7_ROSTER,
      signatories: ['ប្រធាន គគថ', 'គ្រូបន្ទុកថ្នាក់', 'នាយកសាលា', 'ប្រធាន គគស'],
      mapToSheetRow: (form, checked, notes) => {
        const membersCount = Object.values(checked).filter(Boolean).length;
        const chair = notes['១'] || '';
        return {
          date: form.electionDate || todayIso(),
          quarter: form.quarter || 'ត្រីមាសទី១',
          committeeType: 'គគថ (គណៈកម្មការគ្រប់គ្រងថ្នាក់រៀន)',
          classOrScope: form.gradeClass || 'ថ្នាក់រៀន',
          electionAndBook: membersCount >= 7 ? 'មានគ្រប់ (✓)' : 'កំពុងរៀបចំ',
          hasActionPlan: 'មាន (✓)',
          parentObsCount: '0',
          communityContributionRiel: '0',
          studentsHelped: '0',
          activitySummary: `[ឧបសម្ព័ន្ធ ១.១] បោះឆ្នោត គគថ ថ្នាក់ ${form.gradeClass || ''} (${membersCount}/7 នាក់) · ប្រធាន៖ ${chair}`,
        };
      },
    },
    {
      id: 'p3-app-1-2',
      bookId: 'principal-3',
      code: 'ឧបសម្ព័ន្ធ ១.២',
      titleKm: 'លិខិតទទួលស្គាល់ និងរចនាសម្ព័ន្ធ គគស (~១៦ នាក់)',
      subtitleKm: 'ចងក្រងសមាសភាព គណៈកម្មការគ្រប់គ្រងសាលារៀន (គគស) សម្រាប់ដាក់ជូនអាជ្ញាធរមូលដ្ឋានទទួលស្គាល់',
      kind: 'roster-checklist',
      formalDocHeader: 'បញ្ជីសមាសភាព និងលិខិតទទួលស្គាល់ គណៈកម្មការគ្រប់គ្រងសាលារៀន (គគស) (ឧបសម្ព័ន្ធ ១.២)',
      fields: [
        { key: 'electionDate', labelKm: 'កាលបរិច្ឆេទបោះឆ្នោត/ទទួលស្គាល់', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'authority', labelKm: 'អាជ្ញាធរទទួលស្គាល់ (ឃុំ/សង្កាត់/ស្រុក)', type: 'text', placeholder: 'ឧ. រដ្ឋបាលឃុំស្រែណូយ' },
      ],
      rosterTitle: 'បញ្ជីសមាសភាព គគស កម្រិតសាលារៀន (១៦ តួនាទីស្តង់ដា)',
      rosterColumn1Label: 'តួនាទីក្នុង គគស',
      rosterColumn2Label: 'គោត្តនាម-នាម និងអង្គភាព/ទូរស័ព្ទ',
      rosterItems: SMC_16_ROSTER,
      signatories: ['ប្រធាន គគស', 'នាយកសាលា', 'មេឃុំ / ចៅសង្កាត់ / អភិបាលស្រុក'],
      mapToSheetRow: (form, checked, notes) => {
        const count = Object.values(checked).filter(Boolean).length;
        return {
          date: form.electionDate || todayIso(),
          quarter: 'ត្រីមាសទី១',
          committeeType: 'គគស (គណៈកម្មការគ្រប់គ្រងសាលារៀន)',
          classOrScope: 'ទូទាំងសាលា',
          electionAndBook: count >= 10 ? 'មានគ្រប់ (✓)' : 'កំពុងរៀបចំ',
          hasActionPlan: 'មាន (✓)',
          parentObsCount: '0',
          communityContributionRiel: '0',
          studentsHelped: '0',
          activitySummary: `[ឧបសម្ព័ន្ធ ១.២] រចនាសម្ព័ន្ធ គគស (${count}/16 រូប) · ប្រធាន៖ ${notes['២'] || '—'} · ទទួលស្គាល់ដោយ៖ ${form.authority || 'អាជ្ញាធរមូលដ្ឋាន'}`,
        };
      },
    },
    {
      id: 'p3-app-2-1a',
      bookId: 'principal-3',
      code: 'តារាង ២.១',
      titleKm: 'កំណត់ត្រាការបោះឆ្នោត និងសកម្មភាពប្រជុំ គគថ / គគស',
      subtitleKm: 'កត់ត្រាដំណើរការបោះឆ្នោតរៀបចំ គគថ/គគស ការអនុម័តផែនការសកម្មភាព និងកិច្ចប្រជុំប្រចាំត្រីមាស',
      kind: 'form-builder',
      formalDocHeader: 'តារាងតាមដានការបោះឆ្នោត និងសកម្មភាព គគថ / គគស (តារាង ២.១)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'quarter', labelKm: 'ត្រីមាស', type: 'select', options: ['ត្រីមាសទី១', 'ត្រីមាសទី២', 'ត្រីមាសទី៣', 'ត្រីមាសទី៤'] },
        { key: 'committeeType', labelKm: 'ប្រភេទគណៈកម្មការ', type: 'select', options: ['គណៈកម្មការគ្រប់គ្រងថ្នាក់រៀន (គគថ)', 'គណៈកម្មការគ្រប់គ្រងសាលារៀន (គគស)'] },
        { key: 'classOrScope', labelKm: 'ថ្នាក់រៀន ឬទូទាំងសាលា', type: 'text', defaultValue: 'ទូទាំងសាលា', required: true },
        { key: 'activitySummary', labelKm: 'ខ្លឹមសារកិច្ចប្រជុំ សេចក្តីសម្រេច និងវឌ្ឍនភាពផែនការសកម្មភាព', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['លេខាធិការ', 'នាយកសាលា', 'ប្រធាន គគថ/គគស'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        quarter: form.quarter || 'ត្រីមាសទី១',
        committeeType: form.committeeType || 'គណៈកម្មការគ្រប់គ្រងសាលារៀន (គគស)',
        classOrScope: form.classOrScope || 'ទូទាំងសាលា',
        electionAndBook: 'មានគ្រប់ (✓)',
        hasActionPlan: 'មាន (✓)',
        parentObsCount: '0',
        communityContributionRiel: '0',
        studentsHelped: '0',
        activitySummary: `[តារាង ២.១] ${form.activitySummary || ''}`,
      }),
    },
    {
      id: 'p3-app-2-1',
      bookId: 'principal-3',
      code: 'តារាង ២.២',
      titleKm: 'កំណត់ត្រាមាតាបិតាចូលសង្កេតថ្នាក់រៀន ១ ម៉ោង',
      subtitleKm: 'កត់ត្រាវត្តមានមាតាបិតាចូលអង្គុយសង្កេតការបង្រៀន-រៀនក្នុងថ្នាក់ ១ ម៉ោង និងមតិកែលម្អ',
      kind: 'form-builder',
      formalDocHeader: 'តារាងកំណត់ត្រាការចូលសង្កេតថ្នាក់រៀន ១ ម៉ោងរបស់មាតាបិតា (តារាង ២.២)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទសង្កេត', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'quarter', labelKm: 'ត្រីមាស', type: 'select', options: ['ត្រីមាសទី១', 'ត្រីមាសទី២', 'ត្រីមាសទី៣', 'ត្រីមាសទី៤'] },
        { key: 'gradeClass', labelKm: 'ថ្នាក់ដែលបានសង្កេត', type: 'text', placeholder: 'ឧ. ថ្នាក់ទី៨B', required: true },
        { key: 'teacherSubject', labelKm: 'គ្រូបង្រៀន និងមុខវិជ្ជា', type: 'text', placeholder: 'ឧ. លោកគ្រូ ... (គណិតវិទ្យា)', required: true },
        { key: 'parentCount', labelKm: 'ចំនួនមាតាបិតាចូលសង្កេត (នាក់)', type: 'number', defaultValue: '2', required: true },
        { key: 'parentNames', labelKm: 'ឈ្មោះមាតាបិតា / សមាជិក គគថ ចូលសង្កេត', type: 'text', placeholder: 'ឈ្មោះមាតាបិតា' },
        { key: 'feedback', labelKm: 'ការសង្កេតឃើញលើការបង្រៀន និងឥរិយាបថរៀនសូត្ររបស់សិស្ស', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['តំណាងមាតាបិតាសង្កេត', 'គ្រូបង្រៀន', 'នាយកសាលា'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        quarter: form.quarter || 'ត្រីមាសទី១',
        committeeType: 'ការសង្កេតថ្នាក់ ១ម៉ោងរបស់មាតាបិតា',
        classOrScope: form.gradeClass || '',
        electionAndBook: 'មានគ្រប់ (✓)',
        hasActionPlan: 'មាន (✓)',
        parentObsCount: form.parentCount || '1',
        communityContributionRiel: '0',
        studentsHelped: '0',
        activitySummary: `[តារាង ២.២] មាតាបិតា ${form.parentCount || 1} នាក់ (${form.parentNames || ''}) សង្កេតថ្នាក់ ${form.gradeClass || ''} (${form.teacherSubject || ''}) · ${form.feedback || ''}`,
      }),
    },
    {
      id: 'p3-app-2-4',
      bookId: 'principal-3',
      code: 'តារាង ២.៤',
      titleKm: 'តារាងតាមដានផលជះ និងវិភាគទានសហគមន៍ (គិតជាប្រាក់រៀល)',
      subtitleKm: 'កត់ត្រាការចូលរួមថវិកា សម្ភារៈ កង់ ឯកសណ្ឋាន ស្បៀង និងចំនួនសិស្សបានទទួលជំនួយ',
      kind: 'form-builder',
      formalDocHeader: 'បញ្ជីកត់ត្រាវិភាគទាន និងផលជះសហគមន៍គាំទ្រសាលារៀន (តារាង ២.៤)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទទទួល/អនុវត្ត', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'quarter', labelKm: 'ត្រីមាស', type: 'select', options: ['ត្រីមាសទី១', 'ត្រីមាសទី២', 'ត្រីមាសទី៣', 'ត្រីមាសទី៤'] },
        { key: 'donorSource', labelKm: 'ប្រភពវិភាគទាន (សប្បុរសជន / វត្ត / គគស / មាតាបិតា)', type: 'text', required: true },
        { key: 'supportType', labelKm: 'ប្រភេទជំនួយ', type: 'select', options: ['ថវិកាបំប៉នសិស្សរៀនយឺត/ពេញមួយថ្ងៃ', 'ជួសជុលអគារ/បរិស្ថានសាលា', 'កង់ / ឯកសណ្ឋាន / សម្ភារៈសិក្សា', 'ស្បៀងអាហារជួយសិស្សក្រីក្រ', 'ឧបករណ៍ ICT / សៀវភៅបណ្ណាល័យ'] },
        { key: 'amountRiel', labelKm: 'តម្លៃសរុបគិតជាប្រាក់រៀល (KHR)', type: 'number', placeholder: 'ឧ. 1500000', required: true },
        { key: 'studentsHelped', labelKm: 'ចំនួនសិស្សបានទទួលផល (នាក់)', type: 'number', defaultValue: '0', required: true },
        { key: 'impactDetail', labelKm: 'បរិយាយលម្អិតអំពីផលជះ និងការផ្សព្វផ្សាយតម្លាភាព', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['ហេរញ្ញិក គគស', 'នាយកសាលា', 'ប្រធាន គគស'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        quarter: form.quarter || 'ត្រីមាសទី១',
        committeeType: 'ផលជះ និងវិភាគទានសហគមន៍',
        classOrScope: 'ទូទាំងសាលា',
        electionAndBook: 'មានគ្រប់ (✓)',
        hasActionPlan: 'មាន (✓)',
        parentObsCount: '0',
        communityContributionRiel: form.amountRiel || '0',
        studentsHelped: form.studentsHelped || '0',
        activitySummary: `[តារាង ២.៤] ${form.supportType || ''} ពី ${form.donorSource || ''} · ${form.impactDetail || ''}`,
      }),
    },
    {
      id: 'p3-app-3-1',
      bookId: 'principal-3',
      code: 'របាយការណ៍ ៣.១',
      titleKm: 'របាយការណ៍សរុបប្រតិបត្តិការ គគថ គគស និងផលជះសហគមន៍',
      subtitleKm: 'បើករបាយការណ៍ផ្នែកទី៣ ស្វ័យប្រវត្តិជូនការិយាល័យអប់រំ',
      kind: 'part3-redirect',
    },
  ],

  // =========================================================================
  // PRINCIPAL BOOK 4 (ន-០៤)
  // =========================================================================
  'principal-4': [
    {
      id: 'p4-app-1-1a',
      bookId: 'principal-4',
      code: 'ឧបសម្ព័ន្ធ ១.១.ក',
      titleKm: 'កិច្ចព្រមព្រៀងលទ្ធផលការងារប្រចាំឆ្នាំរបស់គ្រូមុខវិជ្ជា',
      subtitleKm: 'បង្កើត និងបោះពុម្ពកិច្ចព្រមព្រៀងគ្រូមុខវិជ្ជា (គោលដៅ ABC%, ប្រើ EdTech App, គម្រោង STEAM, CPD)',
      kind: 'form-builder',
      formalDocHeader: 'កិច្ចព្រមព្រៀងលទ្ធផលការងារប្រចាំឆ្នាំរបស់គ្រូមុខវិជ្ជា (ឧបសម្ព័ន្ធ ១.១.ក)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទចុះកិច្ចព្រមព្រៀង', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'staffName', labelKm: 'គោត្តនាម-នាមគ្រូមុខវិជ្ជា', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'gradeLevel', labelKm: 'មុខវិជ្ជា និងថ្នាក់បង្រៀន', type: 'text', placeholder: 'ឧ. គណិតវិទ្យា · ៩A, ៩B', required: true },
        { key: 'cpdGoal', labelKm: 'គោលដៅអភិវឌ្ឍវិជ្ជាជីវៈ (CPD)', type: 'select', options: ['វគ្គបណ្តុះបណ្តាលបច្ចេកទេស/វិធីសាស្ត្រថ្មី', 'អភិវឌ្ឍន៍ជំនាញឌីជីថល/EdTech', 'បរិញ្ញាបត្រ', 'បរិញ្ញាបត្រជាន់ខ្ពស់'] },
        { key: 'commitments', labelKm: 'គោលដៅលទ្ធផលសិស្ស ABC% និងការប្តេជ្ញាជួយសិស្សរៀនយឺត', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['គ្រូមុខវិជ្ជាសាមីខ្លួន', 'នាយករងបច្ចេកទេស', 'នាយកសាលា', 'ប្រធាន គគស'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        staffName: form.staffName || '',
        gender: form.gender || 'ប្រុស',
        staffRole: 'គ្រូមុខវិជ្ជា',
        gradeLevel: form.gradeLevel || '',
        signedAgreement: 'បានធ្វើ (✓)',
        midYearEval: 'មិនទាន់ធ្វើ',
        endYearEval: 'មិនទាន់ធ្វើ',
        outstandingSelected: 'ទេ',
        cpdGoal: form.cpdGoal || 'វគ្គបណ្តុះបណ្តាលបច្ចេកទេស/វិធីសាស្ត្រថ្មី',
        reasonOrNote: `[ឧបសម្ព័ន្ធ ១.១.ក] ${form.commitments || ''}`,
      }),
    },
    {
      id: 'p4-app-1-1b',
      bookId: 'principal-4',
      code: 'ឧបសម្ព័ន្ធ ១.១.ខ',
      titleKm: 'កិច្ចព្រមព្រៀងលទ្ធផលការងារប្រចាំឆ្នាំរបស់គ្រូបន្ទុកថ្នាក់',
      subtitleKm: 'បង្កើតកិច្ចព្រមព្រៀងគ្រូបន្ទុកថ្នាក់ (កាលវិភាគសិស្ស ក្លឹប ១៥+៥ និងការងារ គគថ)',
      kind: 'form-builder',
      formalDocHeader: 'កិច្ចព្រមព្រៀងលទ្ធផលការងារប្រចាំឆ្នាំរបស់គ្រូបន្ទុកថ្នាក់ (ឧបសម្ព័ន្ធ ១.១.ខ)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទចុះកិច្ចព្រមព្រៀង', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'staffName', labelKm: 'គោត្តនាម-នាមគ្រូបន្ទុកថ្នាក់', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'gradeLevel', labelKm: 'ថ្នាក់ទទួលបន្ទុក', type: 'text', placeholder: 'ឧ. ថ្នាក់ទី៩A', required: true },
        { key: 'cpdGoal', labelKm: 'គោលដៅ CPD', type: 'select', options: ['វគ្គបណ្តុះបណ្តាលបច្ចេកទេស/វិធីសាស្ត្រថ្មី', 'អភិវឌ្ឍន៍ជំនាញឌីជីថល/EdTech', 'បរិញ្ញាបត្រ'] },
        { key: 'commitments', labelKm: 'ការប្តេជ្ញាគ្រប់គ្រងថ្នាក់ វត្តមាន សិស្សជួបការលំបាក និង គគថ', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['គ្រូបន្ទុកថ្នាក់', 'ប្រធាន គគថ', 'នាយកសាលា'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        staffName: form.staffName || '',
        gender: form.gender || 'ប្រុស',
        staffRole: 'គ្រូបន្ទុកថ្នាក់',
        gradeLevel: form.gradeLevel || '',
        signedAgreement: 'បានធ្វើ (✓)',
        midYearEval: 'មិនទាន់ធ្វើ',
        endYearEval: 'មិនទាន់ធ្វើ',
        outstandingSelected: 'ទេ',
        cpdGoal: form.cpdGoal || 'វគ្គបណ្តុះបណ្តាលបច្ចេកទេស/វិធីសាស្ត្រថ្មី',
        reasonOrNote: `[ឧបសម្ព័ន្ធ ១.១.ខ] ${form.commitments || ''}`,
      }),
    },
    {
      id: 'p4-app-1-1c',
      bookId: 'principal-4',
      code: 'ឧបសម្ព័ន្ធ ១.១.គ',
      titleKm: 'កិច្ចព្រមព្រៀងលទ្ធផលការងារគ្រូទទួលបន្ទុកកម្រិតថ្នាក់',
      subtitleKm: 'បង្កើតកិច្ចព្រមព្រៀងគ្រូទទួលបន្ទុកកម្រិតថ្នាក់ ដើម្បីសម្របសម្រួលបច្ចេកទេស និងតេស្តស្តង់ដាតាមកម្រិតថ្នាក់',
      kind: 'form-builder',
      formalDocHeader: 'កិច្ចព្រមព្រៀងលទ្ធផលការងារគ្រូទទួលបន្ទុកកម្រិតថ្នាក់ (ឧបសម្ព័ន្ធ ១.១.គ)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'staffName', labelKm: 'គោត្តនាម-នាមគ្រូកម្រិតថ្នាក់', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'gradeLevel', labelKm: 'កម្រិតថ្នាក់ទទួលបន្ទុក', type: 'select', options: ['កម្រិតថ្នាក់ទី៧', 'កម្រិតថ្នាក់ទី៨', 'កម្រិតថ្នាក់ទី៩', 'កម្រិតថ្នាក់ទី១០', 'កម្រិតថ្នាក់ទី១១', 'កម្រិតថ្នាក់ទី១២'], required: true },
        { key: 'commitments', labelKm: 'ភារកិច្ចសម្របសម្រួលក្រុមបច្ចេកទេស និងលទ្ធផលសិស្សប្រចាំកម្រិតថ្នាក់', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['គ្រូទទួលបន្ទុកកម្រិតថ្នាក់', 'នាយករងបច្ចេកទេស', 'នាយកសាលា'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        staffName: form.staffName || '',
        gender: form.gender || 'ប្រុស',
        staffRole: 'គ្រូទទួលបន្ទុកកម្រិតថ្នាក់',
        gradeLevel: form.gradeLevel || '',
        signedAgreement: 'បានធ្វើ (✓)',
        midYearEval: 'មិនទាន់ធ្វើ',
        endYearEval: 'មិនទាន់ធ្វើ',
        outstandingSelected: 'ទេ',
        cpdGoal: 'វគ្គបណ្តុះបណ្តាលបច្ចេកទេស/វិធីសាស្ត្រថ្មី',
        reasonOrNote: `[ឧបសម្ព័ន្ធ ១.១.គ] ${form.commitments || ''}`,
      }),
    },
    {
      id: 'p4-app-1-2a',
      bookId: 'principal-4',
      code: 'ឧបសម្ព័ន្ធ ១.២.ក',
      titleKm: 'កិច្ចព្រមព្រៀងលទ្ធផលការងារគ្រូអាយស៊ីធី (ICT)',
      subtitleKm: 'កិច្ចព្រមព្រៀងគ្រូ ICT លើការគាំទ្រ MoEYS-EdTech App បន្ទប់កុំព្យូទ័រ និងទិន្នន័យសាលា',
      kind: 'form-builder',
      formalDocHeader: 'កិច្ចព្រមព្រៀងលទ្ធផលការងារប្រចាំឆ្នាំរបស់គ្រូ ICT (ឧបសម្ព័ន្ធ ១.២.ក)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'staffName', labelKm: 'គោត្តនាម-នាមគ្រូ ICT', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'commitments', labelKm: 'ភារកិច្ចគ្រប់គ្រងគណនី EdTech App ជួយគ្រូទាញទិន្នន័យ និងថែទាំឧបករណ៍ ICT', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['គ្រូ ICT', 'នាយកសាលា', 'ប្រធាន គគស'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        staffName: form.staffName || '',
        gender: form.gender || 'ប្រុស',
        staffRole: 'គ្រូអាយស៊ីធី (ICT)',
        gradeLevel: 'ផ្នែក ICT / EdTech',
        signedAgreement: 'បានធ្វើ (✓)',
        midYearEval: 'មិនទាន់ធ្វើ',
        endYearEval: 'មិនទាន់ធ្វើ',
        outstandingSelected: 'ទេ',
        cpdGoal: 'អភិវឌ្ឍន៍ជំនាញឌីជីថល/EdTech',
        reasonOrNote: `[ឧបសម្ព័ន្ធ ១.២.ក] ${form.commitments || ''}`,
      }),
    },
    {
      id: 'p4-app-1-2b',
      bookId: 'principal-4',
      code: 'ឧបសម្ព័ន្ធ ១.២.ខ',
      titleKm: 'កិច្ចព្រមព្រៀងលទ្ធផលការងារនាយករងបច្ចេកទេស',
      subtitleKm: 'កិច្ចព្រមព្រៀងនាយករងបច្ចេកទេស លើការដឹកនាំតេស្តស្តង់ដា កិច្ចតែងការ និងប្រជុំបច្ចេកទេស',
      kind: 'form-builder',
      formalDocHeader: 'កិច្ចព្រមព្រៀងលទ្ធផលការងារនាយករងបច្ចេកទេស (ឧបសម្ព័ន្ធ ១.២.ខ)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'staffName', labelKm: 'គោត្តនាម-នាមនាយករងបច្ចេកទេស', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'commitments', labelKm: 'សូចនាករគុណភាពបង្រៀន តេស្តស្តង់ដា និងការគាំទ្រគ្រូមុខវិជ្ជា', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['នាយករងបច្ចេកទេស', 'នាយកសាលា', 'ប្រធាន គគស'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        staffName: form.staffName || '',
        gender: form.gender || 'ប្រុស',
        staffRole: 'នាយករងបច្ចេកទេស',
        gradeLevel: 'គណៈគ្រប់គ្រងបច្ចេកទេស',
        signedAgreement: 'បានធ្វើ (✓)',
        midYearEval: 'មិនទាន់ធ្វើ',
        endYearEval: 'មិនទាន់ធ្វើ',
        outstandingSelected: 'ទេ',
        cpdGoal: 'វគ្គបណ្តុះបណ្តាលបច្ចេកទេស/វិធីសាស្ត្រថ្មី',
        reasonOrNote: `[ឧបសម្ព័ន្ធ ១.២.ខ] ${form.commitments || ''}`,
      }),
    },
    {
      id: 'p4-app-1-2c',
      bookId: 'principal-4',
      code: 'ឧបសម្ព័ន្ធ ១.២.គ',
      titleKm: 'កិច្ចព្រមព្រៀងលទ្ធផលការងារនាយករងរដ្ឋបាល',
      subtitleKm: 'កិច្ចព្រមព្រៀងនាយករងរដ្ឋបាល លើការគ្រប់គ្រងបុគ្គលិក ហិរញ្ញវត្ថុ បរិស្ថាន និងទិន្នន័យសាលា',
      kind: 'form-builder',
      formalDocHeader: 'កិច្ចព្រមព្រៀងលទ្ធផលការងារនាយករងរដ្ឋបាល (ឧបសម្ព័ន្ធ ១.២.គ)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'staffName', labelKm: 'គោត្តនាម-នាមនាយករងរដ្ឋបាល', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'commitments', labelKm: 'សូចនាកររដ្ឋបាល បរិស្ថានសាលា សុវត្ថិភាព និងគណនេយ្យភាពហិរញ្ញវត្ថុ', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['នាយករងរដ្ឋបាល', 'នាយកសាលា', 'ប្រធាន គគស'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        staffName: form.staffName || '',
        gender: form.gender || 'ប្រុស',
        staffRole: 'នាយករងរដ្ឋបាល',
        gradeLevel: 'គណៈគ្រប់គ្រងរដ្ឋបាល',
        signedAgreement: 'បានធ្វើ (✓)',
        midYearEval: 'មិនទាន់ធ្វើ',
        endYearEval: 'មិនទាន់ធ្វើ',
        outstandingSelected: 'ទេ',
        cpdGoal: 'វគ្គបណ្តុះបណ្តាលបច្ចេកទេស/វិធីសាស្ត្រថ្មី',
        reasonOrNote: `[ឧបសម្ព័ន្ធ ១.២.គ] ${form.commitments || ''}`,
      }),
    },
    {
      id: 'p4-app-1-3',
      bookId: 'principal-4',
      code: 'ឧបសម្ព័ន្ធ ១.៣.ក',
      titleKm: 'កិច្ចព្រមព្រៀងលទ្ធផលការងារនាយកសាលា',
      subtitleKm: 'កិច្ចព្រមព្រៀងកំណែទម្រង់ និងពិន្ទុស្តង់ដាសាលាគំរូរបស់នាយកសាលាជាមួយ គគស និងអភិបាលស្រុក/ក្រុង',
      kind: 'form-builder',
      formalDocHeader: 'កិច្ចព្រមព្រៀងលទ្ធផលការងារកំណែទម្រង់សាលារៀនរបស់នាយកសាលា (ឧបសម្ព័ន្ធ ១.៣.ក)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទចុះកិច្ចព្រមព្រៀង', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'principalName', labelKm: 'គោត្តនាម-នាមនាយកសាលា', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'targetModelScore', labelKm: 'គោលដៅពិន្ទុស្តង់ដាសាលាគំរូ (ឧ. ≥ ២៦០/៤១៥)', type: 'text', defaultValue: '≥ ២៦០ / ៤១៥ ពិន្ទុ' },
        { key: 'targetAbcPercent', labelKm: 'គោលដៅភាគរយសិស្សនិទ្ទេស ABC (%)', type: 'number', defaultValue: '60' },
        { key: 'reformTargets', labelKm: 'ការប្តេជ្ញាចិត្តកំណែទម្រង់សាលារៀន ៦ កិច្ចការនាយក និងតម្លាភាពហិរញ្ញវត្ថុ', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['នាយកសាលា', 'ប្រធាន គគស', 'ប្រធានការិយាល័យអប់រំ', 'អភិបាលក្រុង/ស្រុក/ខណ្ឌ'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        staffName: form.principalName || '',
        gender: form.gender || 'ប្រុស',
        staffRole: 'នាយកសាលា',
        gradeLevel: 'ទូទាំងសាលា',
        signedAgreement: 'បានធ្វើ (✓)',
        midYearEval: 'មិនទាន់ធ្វើ',
        endYearEval: 'មិនទាន់ធ្វើ',
        outstandingSelected: 'ទេ',
        cpdGoal: 'វគ្គបណ្តុះបណ្តាលបច្ចេកទេស/វិធីសាស្ត្រថ្មី',
        reasonOrNote: `[ឧបសម្ព័ន្ធ ១.៣.ក] គោលដៅសាលាគំរូ៖ ${form.targetModelScore || ''} · ABC ${form.targetAbcPercent || ''}% · ${form.reformTargets || ''}`,
      }),
    },
    {
      id: 'p4-app-2-1',
      bookId: 'principal-4',
      code: 'តារាង ២.១–២.២',
      titleKm: 'ស្វ័យវាយតម្លៃពាក់កណ្តាល/ចុងឆ្នាំ បុគ្គលិកឆ្នើម & កូដមូលហេតុ (១–៩)',
      subtitleKm: 'កត់ត្រាស្វ័យវាយតម្លៃ ការជ្រើសរើសបុគ្គលិកឆ្នើម ឬមូលហេតុមិនបានចុះកិច្ចព្រមព្រៀង (កូដ ១–៩)',
      kind: 'form-builder',
      formalDocHeader: 'តារាងស្វ័យវាយតម្លៃបុគ្គលិកអប់រំ និងការជ្រើសរើសបុគ្គលិកឆ្នើម (តារាង ២.១–២.២)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទវាយតម្លៃ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'staffName', labelKm: 'ឈ្មោះបុគ្គលិក', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'staffRole', labelKm: 'តួនាទី', type: 'select', options: ['គ្រូមុខវិជ្ជា', 'គ្រូបន្ទុកថ្នាក់', 'គ្រូទទួលបន្ទុកកម្រិតថ្នាក់', 'គ្រូអាយស៊ីធី (ICT)', 'នាយករងបច្ចេកទេស', 'នាយករងរដ្ឋបាល', 'នាយកសាលា'] },
        { key: 'midYearEval', labelKm: 'ស្វ័យវាយតម្លៃពាក់កណ្តាលឆ្នាំ', type: 'select', options: ['បានធ្វើ (✓)', 'មិនទាន់ធ្វើ'] },
        { key: 'endYearEval', labelKm: 'ស្វ័យវាយតម្លៃចុងឆ្នាំ', type: 'select', options: ['បានធ្វើ (✓)', 'មិនទាន់ធ្វើ'] },
        { key: 'outstandingSelected', labelKm: 'ជ្រើសរើសជាបុគ្គលិក/គ្រូឆ្នើមប្រចាំឆ្នាំ', type: 'select', options: ['ទេ', 'បានជ្រើសរើស (✓)'] },
        {
          key: 'reasonCode',
          labelKm: 'មូលហេតុមិនបានធ្វើ (កូដ ១–៩ បើមាន)',
          type: 'select',
          options: [
            'គ្មាន (បានអនុវត្តពេញលេញ)',
            'កូដ ១៖ មិនចូលរួមធ្វើកំណែទម្រង់',
            'កូដ ២៖ ស្ទាក់ស្ទើរ',
            'កូដ ៣៖ នឹងចូលរួមឆ្នាំបន្ទាប់',
            'កូដ ៤៖ នាយកមិននាំធ្វើ',
            'កូដ ៥៖ គគសមិនចូលរួម',
            'កូដ ៦៖ សាមីខ្លួនមិនចូលរួម',
            'កូដ ៧–៩៖ ខ្វះការគាំទ្រ ៣/៤ ពីគ្រូ/គគថ/គគស',
          ],
          fullWidth: true,
        },
      ],
      signatories: ['សាមីខ្លួន', 'នាយកសាលា', 'ប្រធាន គគស'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        staffName: form.staffName || '',
        gender: form.gender || 'ប្រុស',
        staffRole: form.staffRole || 'គ្រូមុខវិជ្ជា',
        gradeLevel: 'វាយតម្លៃប្រចាំឆ្នាំ',
        signedAgreement: form.reasonCode && !form.reasonCode.startsWith('គ្មាន') ? 'មិនទាន់ធ្វើ' : 'បានធ្វើ (✓)',
        midYearEval: form.midYearEval || 'បានធ្វើ (✓)',
        endYearEval: form.endYearEval || 'មិនទាន់ធ្វើ',
        outstandingSelected: form.outstandingSelected || 'ទេ',
        cpdGoal: 'វគ្គបណ្តុះបណ្តាលបច្ចេកទេស/វិធីសាស្ត្រថ្មី',
        reasonOrNote: `[តារាង ២.១–២.២] ${form.reasonCode || ''}`,
      }),
    },
    {
      id: 'p4-app-3-1',
      bookId: 'principal-4',
      code: 'របាយការណ៍ ៣.១',
      titleKm: 'របាយការណ៍សរុបកិច្ចព្រមព្រៀង ស្វ័យវាយតម្លៃ និងបុគ្គលិកឆ្នើម',
      subtitleKm: 'បើករបាយការណ៍ផ្នែកទី៣ ស្វ័យប្រវត្តិជូនការិយាល័យអប់រំ',
      kind: 'part3-redirect',
    },
  ],

  // =========================================================================
  // PRINCIPAL BOOK 5 (ន-០៥)
  // =========================================================================
  'principal-5': [
    {
      id: 'p5-app-1-1',
      bookId: 'principal-5',
      code: 'ឧបសម្ព័ន្ធ ១.១.១–១.១.១៥',
      titleKm: 'តារាងកត់ត្រាទិន្នន័យសិស្សទាំង ១៥ ចំណុច',
      subtitleKm: 'ធីក និងបំពេញសង្ខេបទិន្នន័យសិស្សទាំង ១៥ តារាងប្រចាំខែ រួចបោះពុម្ព ឬរក្សាទុកចូល Sheet',
      kind: 'roster-checklist',
      formalDocHeader: 'តារាងបូកសរុបទិន្នន័យសិស្សទាំង ១៥ ចំណុច របស់ក្រុមប្រឹក្សាសិស្ស (ឧបសម្ព័ន្ធ ១.១.១–១.១.១៥)',
      fields: [
        { key: 'monthPeriod', labelKm: 'ខែរាយការណ៍', type: 'select', options: ['ខែទី១', 'ខែទី២', 'ខែទី៣', 'ខែទី៤', 'ខែទី៥', 'ខែទី៦', 'ខែទី៧', 'ខែទី៨', 'ខែទី៩', 'ខែទី១០'] },
        { key: 'gradeClass', labelKm: 'ថ្នាក់ / ទូទាំងសាលា', type: 'text', defaultValue: 'ទូទាំងសាលា', required: true },
        { key: 'president', labelKm: 'ប្រធានក្រុមប្រឹក្សាសិស្ស', type: 'text', required: true },
      ],
      rosterTitle: 'បញ្ជីតារាងទិន្នន័យសិស្សទាំង ១៥ ចំណុច (ធីកតារាងដែលបានកត់ត្រា)',
      rosterColumn1Label: 'ចំណុចទិន្នន័យសិស្ស (១–១៥)',
      rosterColumn2Label: 'ចំនួន / កំណត់សម្គាល់ប្រចាំខែ',
      rosterItems: STUDENT_15_TABLES,
      signatories: ['ប្រធានក្រុមប្រឹក្សាសិស្ស', 'គ្រូប្រឹក្សា', 'នាយកសាលា'],
      mapToSheetRow: (form, checked, notes) => {
        const done = Object.values(checked).filter(Boolean).length;
        const highlights = Object.entries(notes)
          .filter(([k]) => checked[k])
          .slice(0, 4)
          .map(([k, v]) => `${k}: ${v}`)
          .join(' · ');
        return {
          date: todayIso(),
          monthPeriod: form.monthPeriod || 'ខែទី១',
          councilScope: form.gradeClass === 'ទូទាំងសាលា' ? 'ក្រុមប្រឹក្សាសិស្សសាលារៀន' : 'ក្រុមប្រឹក្សាសិស្សថ្នាក់រៀន',
          gradeClass: form.gradeClass || 'ទូទាំងសាលា',
          councilPresident: form.president || '',
          tablesCompletedCount: String(done),
          monthlyReportSubmitted: 'បានរាយការណ៍ (✓)',
          evidenceVerified: 'បានពិនិត្យ (✓)',
          leadershipListeningMet: 'ប្រជុំជាមួយនាយក/នាយករង (✓)',
          issuesResolved: `[១៥ តារាងសិស្ស] បានកត់ត្រា ${done}/15 តារាង · ${highlights}`,
        };
      },
    },
    {
      id: 'p5-app-1-16',
      bookId: 'principal-5',
      code: 'ឧបសម្ព័ន្ធ ១.១.១៦–១.១.២០',
      titleKm: 'តារាងកត់ត្រាសកម្មភាពគ្រូបង្រៀនទាំង ៥ ចំណុច',
      subtitleKm: 'ផ្ទៀងផ្ទាត់តម្លាភាពការបង្រៀន ផ្សព្វផ្សាយលទ្ធផលតេស្ត អានស្ទាត់ និងការប្រជុំបច្ចេកទេស',
      kind: 'roster-checklist',
      formalDocHeader: 'តារាងកត់ត្រាសកម្មភាពគ្រូបង្រៀនទាំង ៥ ចំណុច របស់ក្រុមប្រឹក្សាសិស្ស (១.១.១៦–១.១.២០)',
      fields: [
        { key: 'monthPeriod', labelKm: 'ខែតាមដាន', type: 'select', options: ['ខែទី១', 'ខែទី២', 'ខែទី៣', 'ខែទី៤', 'ខែទី៥', 'ខែទី៦', 'ខែទី៧', 'ខែទី៨', 'ខែទី៩', 'ខែទី១០'] },
        { key: 'gradeClass', labelKm: 'ថ្នាក់ / ទូទាំងសាលា', type: 'text', defaultValue: 'ទូទាំងសាលា', required: true },
        { key: 'president', labelKm: 'អ្នកកត់ត្រា (ក្រុមប្រឹក្សាសិស្ស)', type: 'text', required: true },
      ],
      rosterTitle: '៥ ចំណុចតាមដានសកម្មភាពគ្រូបង្រៀន',
      rosterColumn1Label: 'សកម្មភាពគ្រូបង្រៀន (១៦–២០)',
      rosterColumn2Label: 'ស្ថានភាពអនុវត្តជាក់ស្តែង',
      rosterItems: TEACHER_5_TABLES,
      signatories: ['ប្រធានក្រុមប្រឹក្សាសិស្ស', 'នាយករងបច្ចេកទេស', 'នាយកសាលា'],
      mapToSheetRow: (form, checked, notes) => {
        const done = Object.values(checked).filter(Boolean).length;
        const summary = Object.entries(notes)
          .filter(([k]) => checked[k])
          .map(([k, v]) => `${k}: ${v}`)
          .join(' · ');
        return {
          date: todayIso(),
          monthPeriod: form.monthPeriod || 'ខែទី១',
          councilScope: 'ក្រុមប្រឹក្សាសិស្សសាលារៀន',
          gradeClass: form.gradeClass || 'ទូទាំងសាលា',
          councilPresident: form.president || '',
          tablesCompletedCount: String(done),
          monthlyReportSubmitted: 'បានរាយការណ៍ (✓)',
          evidenceVerified: 'បានពិនិត្យ (✓)',
          leadershipListeningMet: 'ប្រជុំជាមួយនាយក/នាយករង (✓)',
          issuesResolved: `[៥ តារាងគ្រូ ១.១.១៦–២០] បានកត់ត្រា ${done}/5 តារាង · ${summary}`,
        };
      },
    },
    {
      id: 'p5-app-2-1',
      bookId: 'principal-5',
      code: 'តារាង ២.១–២.២',
      titleKm: 'កំណត់ហេតុកិច្ចប្រជុំស្តាប់យោបល់ក្រុមប្រឹក្សាសិស្ស (១ ម៉ោង)',
      subtitleKm: 'កត់ត្រាបញ្ហាដែលសិស្សលើកឡើង និងការដោះស្រាយរបស់នាយកសាលា គគស និងអាជ្ញាធរ',
      kind: 'form-builder',
      formalDocHeader: 'កំណត់ហេតុកិច្ចប្រជុំស្តាប់យោបល់ក្រុមប្រឹក្សាសិស្ស (តារាង ២.១–២.២)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទប្រជុំ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'monthPeriod', labelKm: 'ខែ', type: 'select', options: ['ខែទី១', 'ខែទី២', 'ខែទី៣', 'ខែទី៤', 'ខែទី៥', 'ខែទី៦', 'ខែទី៧', 'ខែទី៨', 'ខែទី៩', 'ខែទី១០'] },
        { key: 'meetingLevel', labelKm: 'កម្រិតប្រជុំស្តាប់យោបល់', type: 'select', options: ['ប្រជុំជាមួយនាយក/នាយករង (✓)', 'ប្រជុំជាមួយ គគស & អាជ្ញាធរ (✓)', 'បានប្រជុំទាំងពីរកម្រិត (✓)'] },
        { key: 'president', labelKm: 'ប្រធានក្រុមប្រឹក្សាសិស្សចូលរួម', type: 'text', required: true },
        { key: 'studentIssues', labelKm: 'បញ្ហា និងសំណូមពរដែលសិស្សបានលើកឡើង', type: 'textarea', fullWidth: true, required: true },
        { key: 'resolutions', labelKm: 'ដំណោះស្រាយ និងការប្តេជ្ញាចិត្តរបស់គណៈគ្រប់គ្រង / គគស', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['ប្រធានក្រុមប្រឹក្សាសិស្ស', 'នាយកសាលា', 'ប្រធាន គគស'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: form.monthPeriod || 'ខែទី១',
        councilScope: 'ក្រុមប្រឹក្សាសិស្សសាលារៀន',
        gradeClass: 'ទូទាំងសាលា',
        councilPresident: form.president || '',
        tablesCompletedCount: '20',
        monthlyReportSubmitted: 'បានរាយការណ៍ (✓)',
        evidenceVerified: 'បានពិនិត្យ (✓)',
        leadershipListeningMet: form.meetingLevel || 'ប្រជុំជាមួយនាយក/នាយករង (✓)',
        issuesResolved: `[ស្តាប់យោបល់សិស្ស] បញ្ហា៖ ${form.studentIssues || ''} → ដំណោះស្រាយ៖ ${form.resolutions || ''}`,
      }),
    },
    {
      id: 'p5-app-3-1',
      bookId: 'principal-5',
      code: 'របាយការណ៍ ៣.១',
      titleKm: 'របាយការណ៍សរុបសកម្មភាពក្រុមប្រឹក្សាសិស្ស (១៥+៥)',
      subtitleKm: 'បើករបាយការណ៍ផ្នែកទី៣ ស្វ័យប្រវត្តិជូនការិយាល័យអប់រំ',
      kind: 'part3-redirect',
    },
  ],

  // =========================================================================
  // PRINCIPAL BOOK 6 (ន-០៦)
  // =========================================================================
  'principal-6': [
    {
      id: 'p6-app-1-1',
      bookId: 'principal-6',
      code: 'ឧបសម្ព័ន្ធ ១.១',
      titleKm: 'កាលវិភាគប្រជុំពិនិត្យតាមដានប្រចាំខែ ត្រីមាស និងសាលាគំរូ',
      subtitleKm: 'រៀបចំកាលវិភាគប្រជុំពិនិត្យតាមដានពេញមួយឆ្នាំសិក្សា ដើម្បីបោះពុម្ពផ្សព្វផ្សាយនៅសាលា',
      kind: 'roster-checklist',
      formalDocHeader: 'កាលវិភាគប្រជុំពិនិត្យតាមដានលទ្ធផលសិក្សា និងបង្រៀនប្រចាំឆ្នាំ (ឧបសម្ព័ន្ធ ១.១)',
      fields: [
        { key: 'academicYear', labelKm: 'ឆ្នាំសិក្សា', type: 'text', defaultValue: '២០២៥-២០២៦', required: true },
        { key: 'chairperson', labelKm: 'អ្នកដឹកនាំគោល (នាយក / គគស)', type: 'text', defaultValue: 'នាយកសាលា និងប្រធាន គគស' },
      ],
      rosterTitle: 'កាលវិភាគប្រជុំ ១២ ខែ (ខែវិច្ឆិកា – ខែតុលា)',
      rosterColumn1Label: 'ខែសិក្សា',
      rosterColumn2Label: 'កាលបរិច្ឆេទ និងប្រភេទប្រជុំ (ខែ / ត្រីមាស / សាលាគំរូ)',
      rosterItems: ANNUAL_12_MONTHS,
      signatories: ['នាយកសាលា', 'ប្រធាន គគស'],
      mapToSheetRow: (form, checked) => {
        const count = Object.values(checked).filter(Boolean).length;
        return {
          date: todayIso(),
          monthPeriod: 'ខែទី១',
          meetingType: 'ប្រជុំពិនិត្យតាមដានប្រចាំខែ (នាយកដឹកនាំ)',
          chairperson: form.chairperson || 'នាយកសាលា',
          attendeesCount: '0',
          schedulePublished: 'មាន (✓)',
          minutesAndAttendance: 'មាន (✓)',
          evidenceChecked: 'បានផ្ទៀងផ្ទាត់ (✓)',
          reportSentToDoe: 'មិនតម្រូវ',
          publiclyDisseminated: 'បានផ្សព្វផ្សាយ (✓)',
          keyChallengesAndActions: `[ឧបសម្ព័ន្ធ ១.១] បានរៀបចំកាលវិភាគប្រជុំប្រចាំឆ្នាំ ${form.academicYear || ''} ចំនួន ${count}/12 ខែ`,
        };
      },
    },
    {
      id: 'p6-app-1-2a',
      bookId: 'principal-6',
      code: 'ឧបសម្ព័ន្ធ ១.២.ក',
      titleKm: 'កំណត់ហេតុប្រជុំពិនិត្យតាមដានប្រចាំខែ (នាយកសាលាដឹកនាំ)',
      subtitleKm: 'តាក់តែង និងបោះពុម្ពកំណត់ហេតុប្រជុំបច្ចេកទេសប្រចាំខែផ្អែកលើទិន្នន័យ ABC/DEF និង ១៥+៥',
      kind: 'form-builder',
      formalDocHeader: 'កំណត់ហេតុកិច្ចប្រជុំពិនិត្យតាមដានប្រចាំខែ ដឹកនាំដោយនាយកសាលា (ឧបសម្ព័ន្ធ ១.២.ក)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទប្រជុំ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'monthPeriod', labelKm: 'ប្រចាំខែ', type: 'select', options: ['ខែទី១', 'ខែទី២', 'ខែទី៣', 'ខែទី៤', 'ខែទី៥', 'ខែទី៦', 'ខែទី៧', 'ខែទី៨', 'ខែទី៩', 'ខែទី១០'] },
        { key: 'chairperson', labelKm: 'នាយកសាលាដឹកនាំប្រជុំ', type: 'text', required: true },
        { key: 'attendeesCount', labelKm: 'ចំនួនគ្រូ និងសមាជិកចូលរួម (នាក់)', type: 'number', defaultValue: '25', required: true },
        { key: 'agendaReview', labelKm: 'ការពិនិត្យលទ្ធផលតេស្តប្រចាំខែ ABC/DEF និងទិន្នន័យក្រុមប្រឹក្សាសិស្ស ១៥+៥', type: 'textarea', fullWidth: true, required: true },
        { key: 'decisions', labelKm: 'វិធានការកែលម្អការបង្រៀន និងបំប៉នសិស្សរៀនយឺតសម្រាប់ខែបន្ទាប់', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['លេខាធិការអង្គប្រជុំ', 'នាយករងបច្ចេកទេស', 'នាយកសាលា'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: form.monthPeriod || 'ខែទី១',
        meetingType: 'ប្រជុំពិនិត្យតាមដានប្រចាំខែ (នាយកដឹកនាំ)',
        chairperson: form.chairperson || '',
        attendeesCount: form.attendeesCount || '0',
        schedulePublished: 'មាន (✓)',
        minutesAndAttendance: 'មាន (✓)',
        evidenceChecked: 'បានផ្ទៀងផ្ទាត់ (✓)',
        reportSentToDoe: 'មិនតម្រូវ',
        publiclyDisseminated: 'បានផ្សព្វផ្សាយ (✓)',
        keyChallengesAndActions: `[ឧបសម្ព័ន្ធ ១.២.ក] ពិនិត្យទិន្នន័យ៖ ${form.agendaReview || ''} | សម្រេច៖ ${form.decisions || ''}`,
      }),
    },
    {
      id: 'p6-app-1-2b',
      bookId: 'principal-6',
      code: 'ឧបសម្ព័ន្ធ ១.២.ខ',
      titleKm: 'កំណត់ហេតុប្រជុំពិនិត្យតាមដានប្រចាំត្រីមាស (គគស ដឹកនាំ)',
      subtitleKm: 'កំណត់ហេតុប្រជុំវាយតម្លៃលទ្ធផលសាលារៀនប្រចាំត្រីមាស ដឹកនាំដោយប្រធាន គគស និងសហគមន៍',
      kind: 'form-builder',
      formalDocHeader: 'កំណត់ហេតុកិច្ចប្រជុំពិនិត្យតាមដានប្រចាំត្រីមាស ដឹកនាំដោយ គគស (ឧបសម្ព័ន្ធ ១.២.ខ)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទប្រជុំ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'quarter', labelKm: 'ប្រចាំត្រីមាស', type: 'select', options: ['ត្រីមាសទី១', 'ត្រីមាសទី២', 'ត្រីមាសទី៣'] },
        { key: 'chairperson', labelKm: 'ប្រធាន គគស ដឹកនាំប្រជុំ', type: 'text', required: true },
        { key: 'attendeesCount', labelKm: 'ចំនួនអ្នកចូលរួមគ្រប់ភាគី (នាក់)', type: 'number', defaultValue: '35', required: true },
        { key: 'agendaReview', labelKm: 'ការផ្ទៀងផ្ទាត់លទ្ធផលសិក្សា ថវិកា និងផែនការសាលាគំរូ', type: 'textarea', fullWidth: true, required: true },
        { key: 'decisions', labelKm: 'សេចក្តីសម្រេចរបស់ គគស និងការគាំទ្រពីសហគមន៍/អាជ្ញាធរ', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['លេខាធិការ (នាយកសាលា)', 'ប្រធាន គគស', 'តំណាងអាជ្ញាធរមូលដ្ឋាន'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: form.quarter || 'ត្រីមាសទី១',
        meetingType: 'ប្រជុំពិនិត្យតាមដានប្រចាំត្រីមាស (គគសដឹកនាំ)',
        chairperson: form.chairperson || '',
        attendeesCount: form.attendeesCount || '0',
        schedulePublished: 'មាន (✓)',
        minutesAndAttendance: 'មាន (✓)',
        evidenceChecked: 'បានផ្ទៀងផ្ទាត់ (✓)',
        reportSentToDoe: 'បានផ្ញើ (✓)',
        publiclyDisseminated: 'បានផ្សព្វផ្សាយ (✓)',
        keyChallengesAndActions: `[ឧបសម្ព័ន្ធ ១.២.ខ] ត្រីមាស៖ ${form.agendaReview || ''} | សម្រេច គគស៖ ${form.decisions || ''}`,
      }),
    },
    {
      id: 'p6-app-1-2c',
      bookId: 'principal-6',
      code: 'ឧបសម្ព័ន្ធ ១.២.គ',
      titleKm: 'ទម្រង់របាយការណ៍លទ្ធផលសិក្សាប្រចាំត្រីមាស (២ ទំព័រ)',
      subtitleKm: 'រៀបចំរបាយការណ៍ត្រីមាស ២ ទំព័រ (គ្រោង vs សម្រេច A–F + ការប្រឈម ៤ ចំណុច & អាទិភាព ២ បន្ទាប់)',
      kind: 'form-builder',
      formalDocHeader: 'របាយការណ៍លទ្ធផលសិក្សាប្រចាំត្រីមាស ផ្ញើជូនការិយាល័យអប់រំ និងអភិបាលស្រុក (ឧបសម្ព័ន្ធ ១.២.គ)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទរបាយការណ៍', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'quarter', labelKm: 'ប្រចាំត្រីមាស', type: 'select', options: ['ត្រីមាសទី១', 'ត្រីមាសទី២', 'ត្រីមាសទី៣'], required: true },
        { key: 'plannedAbc', labelKm: 'គោលដៅ ABC គ្រោងទុក (%)', type: 'number', placeholder: 'ឧ. 50' },
        { key: 'actualAbc', labelKm: 'លទ្ធផល ABC សម្រេចបានជាក់ស្តែង (%)', type: 'number', placeholder: 'ឧ. 56' },
        { key: 'challenges4', labelKm: 'ទំព័រទី២៖ ការប្រឈមសំខាន់ទាំង ៤ ចំណុច', type: 'textarea', fullWidth: true, required: true, placeholder: '១. ...\n២. ...\n៣. ...\n៤. ...' },
        { key: 'priorities2', labelKm: 'ដំណោះស្រាយ និងអាទិភាពសំខាន់ ២ សម្រាប់ត្រីមាសបន្ទាប់', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['នាយកសាលា', 'ប្រធាន គគស', 'បានឃើញ និងឯកភាព (ការិយាល័យអប់រំ)'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: form.quarter || 'ត្រីមាសទី១',
        meetingType: 'ប្រជុំពិនិត្យតាមដានប្រចាំត្រីមាស (គគសដឹកនាំ)',
        chairperson: 'ប្រធាន គគស និងនាយកសាលា',
        attendeesCount: '0',
        schedulePublished: 'មាន (✓)',
        minutesAndAttendance: 'មាន (✓)',
        evidenceChecked: 'បានផ្ទៀងផ្ទាត់ (✓)',
        reportSentToDoe: 'បានផ្ញើ (✓)',
        publiclyDisseminated: 'បានផ្សព្វផ្សាយ (✓)',
        keyChallengesAndActions: `[គំរូ ១.២.គ] ABC គ្រោង ${form.plannedAbc || 0}% vs សម្រេច ${form.actualAbc || 0}% · ប្រឈម៖ ${form.challenges4 || ''} · អាទិភាព៖ ${form.priorities2 || ''}`,
      }),
    },
    {
      id: 'p6-app-2-1',
      bookId: 'principal-6',
      code: 'តារាង ២.១',
      titleKm: 'តារាងផ្ទៀងផ្ទាត់លក្ខខណ្ឌប្រជុំពិនិត្យតាមដានទាំង ៤ ចំណុច',
      subtitleKm: 'ផ្ទៀងផ្ទាត់កាលវិភាគ កំណត់ហេតុ បញ្ជីវត្តមាន និងការផ្សព្វផ្សាយជាសាធារណៈ',
      kind: 'roster-checklist',
      formalDocHeader: 'តារាងផ្ទៀងផ្ទាត់លក្ខខណ្ឌប្រជុំពិនិត្យតាមដាន ៤ ចំណុច (តារាង ២.១)',
      fields: [
        { key: 'monthPeriod', labelKm: 'ខែ/ត្រីមាស', type: 'select', options: ['ខែទី១', 'ខែទី២', 'ខែទី៣', 'ត្រីមាសទី១', 'ត្រីមាសទី២', 'ត្រីមាសទី៣'] },
        { key: 'chairperson', labelKm: 'អ្នកដឹកនាំប្រជុំ', type: 'text', required: true },
        { key: 'attendeesCount', labelKm: 'ចំនួនអ្នកចូលរួម', type: 'number', defaultValue: '20' },
      ],
      rosterTitle: 'លក្ខខណ្ឌផ្ទៀងផ្ទាត់ទាំង ៤ ចំណុច',
      rosterColumn1Label: 'លក្ខខណ្ឌផ្ទៀងផ្ទាត់',
      rosterColumn2Label: 'ភ័ស្តុតាង / កំណត់សម្គាល់',
      rosterItems: MEETING_4_CRITERIA,
      signatories: ['លេខាធិការ', 'នាយកសាលា', 'ប្រធាន គគស'],
      mapToSheetRow: (form, checked) => ({
        date: todayIso(),
        monthPeriod: form.monthPeriod || 'ខែទី១',
        meetingType: 'ប្រជុំពិនិត្យតាមដានប្រចាំខែ (នាយកដឹកនាំ)',
        chairperson: form.chairperson || '',
        attendeesCount: form.attendeesCount || '0',
        schedulePublished: checked['លក្ខខណ្ឌ ១'] ? 'មាន (✓)' : 'មិនទាន់មាន',
        minutesAndAttendance: checked['លក្ខខណ្ឌ ២'] && checked['លក្ខខណ្ឌ ៣'] ? 'មាន (✓)' : 'មិនទាន់មាន',
        evidenceChecked: 'បានផ្ទៀងផ្ទាត់ (✓)',
        reportSentToDoe: checked['លក្ខខណ្ឌ ៤'] ? 'បានផ្ញើ (✓)' : 'មិនទាន់ផ្ញើ',
        publiclyDisseminated: checked['លក្ខខណ្ឌ ៤'] ? 'បានផ្សព្វផ្សាយ (✓)' : 'មិនទាន់ផ្សព្វផ្សាយ',
        keyChallengesAndActions: `[តារាង ២.១] ផ្ទៀងផ្ទាត់លក្ខខណ្ឌប្រជុំបាន ${Object.values(checked).filter(Boolean).length}/4 ចំណុច`,
      }),
    },
    {
      id: 'p6-app-3-1',
      bookId: 'principal-6',
      code: 'របាយការណ៍ ៣.១',
      titleKm: 'របាយការណ៍សាលារៀនស្តីពីលទ្ធផលប្រជុំពិនិត្យតាមដាន',
      subtitleKm: 'បើករបាយការណ៍ផ្នែកទី៣ ស្វ័យប្រវត្តិជូនការិយាល័យអប់រំ',
      kind: 'part3-redirect',
    },
  ],

  // =========================================================================
  // TEACHER BOOK 1 (គ-០១)
  // =========================================================================
  'teacher-1': [
    {
      id: 't1-app-1-1',
      bookId: 'teacher-1',
      code: 'ឧបសម្ព័ន្ធ ១.១',
      titleKm: 'កាលវិភាគរៀនពេញមួយថ្ងៃ (ចន្ទ–អាទិត្យ ៦ វេន, កូដ ១–១២)',
      subtitleKm: 'បង្កើតកាលវិភាគរៀនពេញមួយថ្ងៃ និងជួយការងារផ្ទះរបស់សិស្ស បោះពុម្ពឱ្យអាណាព្យាបាលចុះហត្ថលេខា និងរក្សាទុកចូល Sheet',
      kind: 'schedule-matrix',
      formalDocHeader: 'កាលវិភាគរៀនសូត្រពេញមួយថ្ងៃ និងជួយកិច្ចការគ្រួសាររបស់សិស្ស (ឧបសម្ព័ន្ធ ១.១)',
    },
    {
      id: 't1-app-1-2',
      bookId: 'teacher-1',
      code: 'ឧបសម្ព័ន្ធ ១.២',
      titleKm: 'តារាងជ្រើសរើសគន្លងអប់រំរបស់សិស្ស',
      subtitleKm: 'កត់ត្រាលទ្ធផលវិទ្យាសាស្ត្រ/សង្គម (ទី៧–៩) និងជម្រើសគន្លងអប់រំ (វិទ្យាសាស្ត្រ សង្គម ឬវិជ្ជាជីវៈ)',
      kind: 'form-builder',
      formalDocHeader: 'តារាងជ្រើសរើសគន្លងអប់រំរបស់សិស្ស (ឧបសម្ព័ន្ធ ១.២)',
      supportsStudentPicker: true,
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'studentName', labelKm: 'គោត្តនាម-នាមសិស្ស', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'gradeClass', labelKm: 'ថ្នាក់', type: 'text', required: true },
        { key: 'scienceAvg', labelKm: 'និទ្ទេសមុខវិជ្ជាវិទ្យាសាស្ត្រ (ទី៧–៩)', type: 'select', options: ['A', 'B', 'C', 'D', 'E', 'F'] },
        { key: 'socialAvg', labelKm: 'និទ្ទេសមុខវិជ្ជាវិទ្យាសាស្ត្រសង្គម (ទី៧–៩)', type: 'select', options: ['A', 'B', 'C', 'D', 'E', 'F'] },
        { key: 'educationPathway', labelKm: 'គន្លងអប់រំជ្រើសរើស', type: 'select', options: ['គន្លងវិទ្យាសាស្ត្រ', 'គន្លងវិទ្យាសាស្ត្រសង្គម', 'គន្លងអប់រំវិជ្ជាជីវៈ'], required: true },
        { key: 'homeroomTeacher', labelKm: 'គ្រូបន្ទុកថ្នាក់', type: 'text' },
        { key: 'careerGoal', labelKm: 'មូលហេតុ និងមុខរបរគោលដៅនាពេលអនាគត', type: 'textarea', fullWidth: true },
      ],
      signatories: ['សិស្សសាមីខ្លួន', 'អាណាព្យាបាលសិស្ស', 'គ្រូបន្ទុកថ្នាក់', 'ប្រធាន គគថ'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: 'ត្រីមាសទី១',
        studentName: form.studentName || '',
        gender: form.gender || 'ប្រុស',
        gradeClass: form.gradeClass || '',
        hasSchedule: 'មាន (✓)',
        parentSigned: 'មាន (✓)',
        cctSigned: 'មាន (✓)',
        educationPathway: form.educationPathway || 'គន្លងវិទ្យាសាស្ត្រ',
        monthlyStatus: 'អនុវត្តបានល្អ',
        homeroomTeacher: form.homeroomTeacher || '',
        note: `[ឧបសម្ព័ន្ធ ១.២] វិទ្យាសាស្ត្រ=${form.scienceAvg || ''} · សង្គម=${form.socialAvg || ''} · គោលដៅ៖ ${form.careerGoal || ''}`,
      }),
    },
    {
      id: 't1-app-2-1',
      bookId: 'teacher-1',
      code: 'តារាង ២.១ – ២.២',
      titleKm: 'សង្ខេបតាមដានកាលវិភាគរៀន និងហត្ថលេខាអាណាព្យាបាល/គគថ',
      subtitleKm: 'មើលស្ថិតិផ្ទៀងផ្ទាត់សិស្សមានកាលវិភាគ និងហត្ថលេខាអាណាព្យាបាល/គគថ ពីទិន្នន័យពិតក្នុង Google Sheet',
      kind: 'live-summary',
      formalDocHeader: 'តារាងសង្ខេបតាមដានសិស្សអនុវត្តកាលវិភាគរៀន (តារាង ២.១ – ២.២)',
    },
    {
      id: 't1-app-2-3',
      bookId: 'teacher-1',
      code: 'តារាង ២.៣ – ២.៤',
      titleKm: 'តាមដានការជ្រើសរើសគន្លងអប់រំ និងឆ្លុះបញ្ចាំងលទ្ធផលប្រចាំខែ',
      subtitleKm: 'កត់ត្រាការឆ្លុះបញ្ចាំងលទ្ធផលសិក្សាប្រចាំខែរបស់សិស្សធៀបនឹងគន្លងអប់រំ',
      kind: 'form-builder',
      formalDocHeader: 'កំណត់ត្រាឆ្លុះបញ្ចាំងលទ្ធផលសិក្សាប្រចាំខែតាមគន្លងអប់រំ (តារាង ២.៣ – ២.៤)',
      supportsStudentPicker: true,
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទឆ្លុះបញ្ចាំង', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'monthPeriod', labelKm: 'ខែឆ្លុះបញ្ចាំង', type: 'select', options: ['ខែទី១', 'ខែទី២', 'ខែទី៣', 'ខែទី៤', 'ខែទី៥', 'ខែទី៦', 'ខែទី៧', 'ខែទី៨', 'ខែទី៩', 'ខែទី១០'] },
        { key: 'studentName', labelKm: 'ឈ្មោះសិស្ស', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'gradeClass', labelKm: 'ថ្នាក់', type: 'text', required: true },
        { key: 'educationPathway', labelKm: 'គន្លងអប់រំ', type: 'select', options: ['គន្លងវិទ្យាសាស្ត្រ', 'គន្លងវិទ្យាសាស្ត្រសង្គម', 'គន្លងអប់រំវិជ្ជាជីវៈ'] },
        { key: 'monthlyStatus', labelKm: 'លទ្ធផលឆ្លុះបញ្ចាំងប្រចាំខែ', type: 'select', options: ['អនុវត្តបានល្អ', 'កំពុងកែលម្អ', 'ត្រូវការជំនួយបន្ថែម'] },
        { key: 'reflectionNote', labelKm: 'ចំណុចខ្លាំង និងចំណុចត្រូវកែលម្អក្នុងខែបន្ទាប់', type: 'textarea', fullWidth: true },
      ],
      signatories: ['សិស្ស', 'គ្រូបន្ទុកថ្នាក់', 'ប្រធាន គគថ'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: form.monthPeriod || 'ខែទី១',
        studentName: form.studentName || '',
        gender: form.gender || 'ប្រុស',
        gradeClass: form.gradeClass || '',
        hasSchedule: 'មាន (✓)',
        parentSigned: 'មាន (✓)',
        cctSigned: 'មាន (✓)',
        educationPathway: form.educationPathway || 'គន្លងវិទ្យាសាស្ត្រ',
        monthlyStatus: form.monthlyStatus || 'អនុវត្តបានល្អ',
        homeroomTeacher: '',
        note: `[តារាង ២.៣–២.៤] ${form.reflectionNote || ''}`,
      }),
    },
    {
      id: 't1-app-3-1',
      bookId: 'teacher-1',
      code: 'របាយការណ៍ ៣.១ – ៣.២',
      titleKm: 'របាយការណ៍លទ្ធផលកាលវិភាគរៀន និងគន្លងអប់រំ',
      subtitleKm: 'បើករបាយការណ៍ផ្នែកទី៣ ស្វ័យប្រវត្តិជូនការិយាល័យអប់រំ',
      kind: 'part3-redirect',
    },
  ],

  // =========================================================================
  // TEACHER BOOK 2 (គ-០២)
  // =========================================================================
  'teacher-2': [
    {
      id: 't2-app-1-1',
      bookId: 'teacher-2',
      code: 'ឧបសម្ព័ន្ធ ១.១',
      titleKm: 'បញ្ជីចាត់តាំងក្រុមសិស្ស ១៥ បូក ៥ របស់ថ្នាក់រៀន',
      subtitleKm: 'ចាត់តាំងប្រធានក្រុម និងសមាជិកសម្រាប់ក្រុមសិស្សទាំង ២០ ក្រុម (១៥ សិស្ស + ៥ គ្រូ) ដើម្បីបោះពុម្ពបិទក្នុងថ្នាក់',
      kind: 'roster-checklist',
      formalDocHeader: 'បញ្ជីចាត់តាំងក្រុមសិស្ស ១៥ បូក ៥ គ្រប់គ្រងទិន្នន័យថ្នាក់រៀន (ឧបសម្ព័ន្ធ ១.១)',
      fields: [
        { key: 'gradeClass', labelKm: 'ថ្នាក់រៀន', type: 'text', placeholder: 'ឧ. ៩A', required: true },
        { key: 'homeroomTeacher', labelKm: 'គ្រូបន្ទុកថ្នាក់', type: 'text', required: true },
        { key: 'monthPeriod', labelKm: 'ខែអនុវត្ត/ប្តូរវេន', type: 'select', options: ['ខែទី១', 'ខែទី២', 'ខែទី៣', 'ខែទី៤', 'ខែទី៥', 'ខែទី៦', 'ខែទី៧', 'ខែទី៨', 'ខែទី៩', 'ខែទី១០'] },
      ],
      rosterTitle: 'បញ្ជីក្រុមសិស្ស ២០ ក្រុម (១៥ ភារកិច្ចសិស្ស + ៥ ភារកិច្ចគ្រូមុខវិជ្ជា)',
      rosterColumn1Label: 'ភារកិច្ចក្រុមសិស្ស',
      rosterColumn2Label: 'ឈ្មោះប្រធានក្រុម និងសមាជិក',
      rosterItems: CLASSROOM_20_GROUPS,
      signatories: ['ប្រធានថ្នាក់', 'គ្រូបន្ទុកថ្នាក់', 'ប្រធាន គគថ'],
      mapToSheetRow: (form, checked) => {
        const activeCount = Object.values(checked).filter(Boolean).length;
        return {
          date: todayIso(),
          monthPeriod: form.monthPeriod || 'ខែទី១',
          gradeClass: form.gradeClass || '',
          groupName: `ក្រុមសិស្ស ១៥+៥ ថ្នាក់ ${form.gradeClass || ''}`,
          dutyGroup: '១៥ ភារកិច្ច៖ វត្តមាន និងវិន័យសិស្ស',
          memberCount: String(activeCount),
          toolsReady: activeCount >= 15 ? 'មានគ្រប់ទាំង ៣ (✓)' : 'មានខ្លះ',
          vulnerableSupport: 'មិនមានករណី',
          helpedCount: '0',
          homeroomTeacher: form.homeroomTeacher || '',
          details: `[ឧបសម្ព័ន្ធ ១.១] បានចាត់តាំងក្រុមសិស្សសកម្មចំនួន ${activeCount}/20 ក្រុម`,
        };
      },
    },
    {
      id: 't2-app-2-1',
      bookId: 'teacher-2',
      code: 'តារាង ២.១',
      titleKm: 'បញ្ជីផ្ទៀងផ្ទាត់ឧបករណ៍ ៣ យ៉ាងរបស់ក្រុម/ក្លឹបសិក្សា',
      subtitleKm: 'កត់ត្រាសកម្មភាពក្លឹបសិក្សា និងពិនិត្យឧបករណ៍ទាំង ៣ (តារាងកត់ត្រា តារាងសរុប និងគំរូរបាយការណ៍)',
      kind: 'form-builder',
      formalDocHeader: 'បញ្ជីតាមដានក្រុម/ក្លឹបសិក្សា និងឧបករណ៍ទាំង ៣ យ៉ាង (តារាង ២.១)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'monthPeriod', labelKm: 'ខែ', type: 'select', options: ['ខែទី១', 'ខែទី២', 'ខែទី៣', 'ខែទី៤', 'ខែទី៥', 'ខែទី៦', 'ខែទី៧', 'ខែទី៨', 'ខែទី៩', 'ខែទី១០'] },
        { key: 'gradeClass', labelKm: 'ថ្នាក់រៀន', type: 'text', required: true },
        { key: 'groupName', labelKm: 'ឈ្មោះក្លឹប/ក្រុមសិក្សា', type: 'text', required: true },
        { key: 'memberCount', labelKm: 'ចំនួនសមាជិក', type: 'number', defaultValue: '6' },
        { key: 'toolsReady', labelKm: 'ស្ថានភាពឧបករណ៍ ៣ យ៉ាង', type: 'select', options: ['មានគ្រប់ទាំង ៣ (✓)', 'មានខ្លះ', 'មិនទាន់មាន'] },
        { key: 'details', labelKm: 'លទ្ធផលការរៀនជួយមិត្ត និងការរាយការណ៍', type: 'textarea', fullWidth: true },
      ],
      signatories: ['ប្រធានក្លឹបសិក្សា', 'គ្រូបន្ទុកថ្នាក់'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: form.monthPeriod || 'ខែទី១',
        gradeClass: form.gradeClass || '',
        groupName: form.groupName || '',
        dutyGroup: 'ក្លឹបស្វ័យសិក្សាជួយមិត្ត',
        memberCount: form.memberCount || '0',
        toolsReady: form.toolsReady || 'មានគ្រប់ទាំង ៣ (✓)',
        vulnerableSupport: 'មិនមានករណី',
        helpedCount: '0',
        homeroomTeacher: '',
        details: `[តារាង ២.១] ${form.details || ''}`,
      }),
    },
    {
      id: 't2-app-2-2',
      bookId: 'teacher-2',
      code: 'តារាង ២.២',
      titleKm: 'ទម្រង់គ្រូបន្ទុកថ្នាក់ជួយសិស្សជួបការលំបាក (៤ ប្រភេទ)',
      subtitleKm: 'កត់ត្រាអន្តរាគមន៍ជួយសិស្សរៀនយឺត រងអំពើហិង្សា ខ្វះសម្ភារៈសិក្សា និងខ្វះស្បៀងអាហារ',
      kind: 'form-builder',
      formalDocHeader: 'កំណត់ត្រាការជួយសង្គ្រោះសិស្សជួបការលំបាក ៤ ប្រភេទ (តារាង ២.២)',
      supportsStudentPicker: true,
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទអន្តរាគមន៍', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'studentName', labelKm: 'ឈ្មោះសិស្សជួបការលំបាក', type: 'text', required: true },
        { key: 'gradeClass', labelKm: 'ថ្នាក់', type: 'text', required: true },
        { key: 'vulnerableSupport', labelKm: 'ប្រភេទការលំបាក', type: 'select', options: ['ជួយសិស្សរៀនយឺត', 'ជួយសិស្សរងអំពើហិង្សា', 'ជួយសម្ភារៈសិក្សា', 'ជួយស្បៀងអាហារ/ជីវភាព'], required: true },
        { key: 'homeroomTeacher', labelKm: 'គ្រូបន្ទុកថ្នាក់ដឹកនាំជួយ', type: 'text' },
        { key: 'details', labelKm: 'សកម្មភាពជួយសង្គ្រោះ និងកិច្ចសហការជាមួយ គគថ / អាជ្ញាធរ', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['គ្រូបន្ទុកថ្នាក់', 'ប្រធាន គគថ', 'នាយកសាលា'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: 'ខែទី១',
        gradeClass: form.gradeClass || '',
        groupName: form.studentName || '',
        dutyGroup: '១៥ ភារកិច្ច៖ សុខភាព អនាម័យ និងសិស្សងាយរងគ្រោះ',
        memberCount: '1',
        toolsReady: 'មានគ្រប់ទាំង ៣ (✓)',
        vulnerableSupport: form.vulnerableSupport || 'ជួយសិស្សរៀនយឺត',
        helpedCount: '1',
        homeroomTeacher: form.homeroomTeacher || '',
        details: `[តារាង ២.២] ${form.details || ''}`,
      }),
    },
    {
      id: 't2-app-3-1',
      bookId: 'teacher-2',
      code: 'របាយការណ៍ ៣.១',
      titleKm: 'របាយការណ៍សរុបប្រចាំខែអំពីការជួយសិស្សជួបការលំបាក',
      subtitleKm: 'បើករបាយការណ៍ផ្នែកទី៣ ស្វ័យប្រវត្តិជូនការិយាល័យអប់រំ',
      kind: 'part3-redirect',
    },
  ],

  // =========================================================================
  // TEACHER BOOK 3 (គ-០៣)
  // =========================================================================
  'teacher-3': [
    {
      id: 't3-app-2-1',
      bookId: 'teacher-3',
      code: 'តារាង ២.១',
      titleKm: 'ស្ទង់មតិឧបករណ៍សិស្ស (ទូរស័ព្ទផ្ទាល់ខ្លួន / គ្រួសារ / សាលា / ក្រដាស)',
      subtitleKm: 'កត់ត្រាស្ថានភាពឧបករណ៍សិស្សម្នាក់ៗ ដើម្បីរៀបចំការគាំទ្រ MoEYS-EdTech App',
      kind: 'form-builder',
      formalDocHeader: 'បញ្ជីស្រង់ស្ថានភាពទូរស័ព្ទវ័យឆ្លាត និងឧបករណ៍សិស្ស (តារាង ២.១)',
      supportsStudentPicker: true,
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'studentName', labelKm: 'គោត្តនាម-នាមសិស្ស', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'gradeClass', labelKm: 'ថ្នាក់', type: 'text', required: true },
        { key: 'educationLevel', labelKm: 'កម្រិតភូមិសិក្សា', type: 'select', options: ['មធ្យមសិក្សាបឋមភូមិ (ទី៧-៩)', 'មធ្យមសិក្សាទុតិយភូមិ (ទី១០-១២)'] },
        { key: 'deviceSource', labelKm: 'ប្រភពឧបករណ៍ប្រើប្រាស់', type: 'select', options: ['ទូរស័ព្ទផ្ទាល់ខ្លួន', 'ទូរស័ព្ទសមាជិកគ្រួសារ', 'កុំព្យូទ័រសាលា/មិត្តភក្តិ', 'ក្រដាសសន្លឹកកិច្ចការ'], required: true },
        { key: 'note', labelKm: 'តម្រូវការគាំទ្រឧបករណ៍ / អ៊ីនធឺណិត', type: 'textarea', fullWidth: true },
      ],
      signatories: ['គ្រូបន្ទុកថ្នាក់', 'គ្រូ ICT សាលា'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: 'ខែទី១',
        studentName: form.studentName || '',
        gender: form.gender || 'ប្រុស',
        gradeClass: form.gradeClass || '',
        educationLevel: form.educationLevel || 'មធ្យមសិក្សាបឋមភូមិ (ទី៧-៩)',
        deviceSource: form.deviceSource || 'ទូរស័ព្ទផ្ទាល់ខ្លួន',
        inGradeExercises: '0',
        aboveGradeExercises: '0',
        baciiNationalCount: '0',
        pisaCount: '0',
        note: `[តារាង ២.១] ${form.note || ''}`,
      }),
    },
    {
      id: 't3-app-2-2',
      bookId: 'teacher-3',
      code: 'តារាង ២.២',
      titleKm: 'កត់ត្រាលំហាត់ស្វ័យសិក្សាទាំង ៤ កម្រិតក្នុង MoEYS-EdTech App',
      subtitleKm: 'កត់ត្រាចំនួនលំហាត់ ក្នុងថ្នាក់ លើសថ្នាក់ បាក់ឌុប/ជាតិ និង PISA របស់សិស្សម្នាក់ៗ',
      kind: 'form-builder',
      formalDocHeader: 'តារាងតាមដានលំហាត់ស្វ័យសិក្សា ៤ កម្រិតក្នុង MoEYS-EdTech App (តារាង ២.២)',
      supportsStudentPicker: true,
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'monthPeriod', labelKm: 'ខែតាមដាន', type: 'select', options: ['ខែទី១', 'ខែទី២', 'ខែទី៣', 'ខែទី៤', 'ខែទី៥', 'ខែទី៦', 'ខែទី៧', 'ខែទី៨', 'ខែទី៩'] },
        { key: 'studentName', labelKm: 'គោត្តនាម-នាមសិស្ស', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'gradeClass', labelKm: 'ថ្នាក់', type: 'text', required: true },
        { key: 'educationLevel', labelKm: 'ភូមិសិក្សា', type: 'select', options: ['មធ្យមសិក្សាបឋមភូមិ (ទី៧-៩)', 'មធ្យមសិក្សាទុតិយភូមិ (ទី១០-១២)'] },
        { key: 'inGradeExercises', labelKm: 'កម្រិត ១៖ លំហាត់ក្នុងថ្នាក់', type: 'number', defaultValue: '0' },
        { key: 'aboveGradeExercises', labelKm: 'កម្រិត ២៖ លំហាត់លើសថ្នាក់', type: 'number', defaultValue: '0' },
        { key: 'baciiNationalCount', labelKm: 'កម្រិត ៣៖ លំហាត់បាក់ឌុប/ជាតិ', type: 'number', defaultValue: '0' },
        { key: 'pisaCount', labelKm: 'កម្រិត ៤៖ លំហាត់ PISA', type: 'number', defaultValue: '0' },
      ],
      signatories: ['គ្រូបន្ទុកថ្នាក់', 'គ្រូ ICT សាលា'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: form.monthPeriod || 'ខែទី១',
        studentName: form.studentName || '',
        gender: form.gender || 'ប្រុស',
        gradeClass: form.gradeClass || '',
        educationLevel: form.educationLevel || 'មធ្យមសិក្សាបឋមភូមិ (ទី៧-៩)',
        deviceSource: 'ទូរស័ព្ទផ្ទាល់ខ្លួន',
        inGradeExercises: form.inGradeExercises || '0',
        aboveGradeExercises: form.aboveGradeExercises || '0',
        baciiNationalCount: form.baciiNationalCount || '0',
        pisaCount: form.pisaCount || '0',
        note: '[តារាង ២.២] កត់ត្រាលំហាត់ស្វ័យសិក្សា ៤ កម្រិត',
      }),
    },
    {
      id: 't3-app-2-3',
      bookId: 'teacher-3',
      code: 'តារាង ២.៣ – ២.៤',
      titleKm: 'តារាងសរុបប្រចាំត្រីមាស (ឧបករណ៍ & លំហាត់ទាំង ៤ កម្រិត)',
      subtitleKm: 'បូកសរុបដោយស្វ័យប្រវត្តិពីទិន្នន័យ Google Sheet តាមប្រភពឧបករណ៍ និងកម្រិតលំហាត់ទាំង ៤',
      kind: 'live-summary',
      formalDocHeader: 'តារាងសរុបប្រចាំត្រីមាស សិស្សប្រើប្រាស់ MoEYS-EdTech App (តារាង ២.៣ – ២.៤)',
    },
    {
      id: 't3-app-3-1',
      bookId: 'teacher-3',
      code: 'របាយការណ៍ ៣.១',
      titleKm: 'របាយការណ៍ប្រចាំខែបឋមភូមិ និងទុតិយភូមិ ជូនការិយាល័យអប់រំ',
      subtitleKm: 'បើករបាយការណ៍ផ្នែកទី៣ ស្វ័យប្រវត្តិជូនការិយាល័យអប់រំ',
      kind: 'part3-redirect',
    },
  ],

  // =========================================================================
  // TEACHER BOOK 4 (គ-០៤)
  // =========================================================================
  'teacher-4': [
    {
      id: 't4-app-2-1',
      bookId: 'teacher-4',
      code: 'តារាង ២.១ – ២.៦',
      titleKm: 'ទម្រង់ទាញទិន្នន័យពី admin.fedrupp.org & រៀបចំកិច្ចតែងការបែងចែកកម្រិត',
      subtitleKm: 'ចូលប្រព័ន្ធ admin.fedrupp.org ទាញទិន្នន័យសិស្ស រៀបចំកិច្ចតែងការជួយសិស្សយឺត និងកត់ត្រាចូល Sheet',
      kind: 'form-builder',
      formalDocHeader: 'កំណត់ត្រាគ្រូមុខវិជ្ជាទាញទិន្នន័យពីអាប់ និងកិច្ចតែងការបែងចែកកម្រិត (តារាង ២.១–២.៦)',
      externalLinks: [
        { label: 'បើកប្រព័ន្ធ admin.fedrupp.org', url: 'https://admin.fedrupp.org/dashboard' },
      ],
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទទាញទិន្នន័យ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'monthPeriod', labelKm: 'ខែ', type: 'select', options: ['ខែទី១', 'ខែទី២', 'ខែទី៣', 'ខែទី៤', 'ខែទី៥', 'ខែទី៦', 'ខែទី៧', 'ខែទី៨', 'ខែទី៩', 'ខែទី១០'] },
        { key: 'teacherName', labelKm: 'ឈ្មោះគ្រូមុខវិជ្ជា', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'gradeLevel', labelKm: 'កម្រិតថ្នាក់បង្រៀន', type: 'select', options: ['ថ្នាក់ទី៧', 'ថ្នាក់ទី៨', 'ថ្នាក់ទី៩', 'ថ្នាក់ទី១០', 'ថ្នាក់ទី១១', 'ថ្នាក់ទី១២'], required: true },
        { key: 'subject', labelKm: 'ឯកទេសមុខវិជ្ជា', type: 'text', required: true },
        { key: 'pulledDataPercent', labelKm: '% មេរៀនបានទាញទិន្នន័យ', type: 'number', defaultValue: '80' },
        { key: 'remediationPlan', labelKm: 'ការវិភាគលំហាត់ខុសញឹកញាប់ និងផែនការជួយសិស្សរៀនយឺត ១ ទល់ ១', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['គ្រូមុខវិជ្ជា', 'ប្រធានក្រុមបច្ចេកទេស', 'នាយករងបច្ចេកទេស'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: form.monthPeriod || 'ខែទី១',
        teacherName: form.teacherName || '',
        gender: form.gender || 'ប្រុស',
        gradeLevel: form.gradeLevel || 'ថ្នាក់ទី៩',
        subject: form.subject || '',
        teacherRole: 'គ្រូមុខវិជ្ជា',
        pulledDataPercent: form.pulledDataPercent || '0',
        testedExercises: 'បានធ្វើ (✓)',
        issuesFoundCount: '0',
        reportedToTup: 'មិនមានបញ្ហា',
        remediationPlan: `[តារាង ២.១–២.៦] ${form.remediationPlan || ''}`,
      }),
    },
    {
      id: 't4-app-2-7',
      bookId: 'teacher-4',
      code: 'តារាង ២.៧',
      titleKm: 'ទម្រង់សាកល្បងលំហាត់ និងរាយការណ៍ចំណុចខ្វះខាតជូនក្រុម TUP',
      subtitleKm: 'រាយការណ៍កំហុសអក្ខរាវិរុទ្ធ សំណួរ ឬចម្លើយក្នុងអាប់ជូនក្រុមការងារ TUP និងសង្ខេបត្រីមាស',
      kind: 'form-builder',
      formalDocHeader: 'របាយការណ៍សាកល្បងលំហាត់ និងចំណុចខ្វះខាតក្នុងអាប់ជូនក្រុម TUP (តារាង ២.៧)',
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទពិនិត្យ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'quarter', labelKm: 'ត្រីមាស', type: 'select', options: ['ត្រីមាសទី១', 'ត្រីមាសទី២', 'ត្រីមាសទី៣'] },
        { key: 'teacherName', labelKm: 'គ្រូមុខវិជ្ជាពិនិត្យ', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'gradeLevel', labelKm: 'កម្រិតថ្នាក់', type: 'select', options: ['ថ្នាក់ទី៧', 'ថ្នាក់ទី៨', 'ថ្នាក់ទី៩', 'ថ្នាក់ទី១០', 'ថ្នាក់ទី១១', 'ថ្នាក់ទី១២'] },
        { key: 'subject', labelKm: 'មុខវិជ្ជា', type: 'text', required: true },
        { key: 'issuesFoundCount', labelKm: 'ចំនួនចំណុចខ្វះខាតរកឃើញ', type: 'number', defaultValue: '1', required: true },
        { key: 'issueDetails', labelKm: 'បរិយាយមេរៀន លំហាត់ដែលខុស និងសំណើកែសម្រួលជូនក្រុម TUP', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['គ្រូមុខវិជ្ជា', 'នាយករងបច្ចេកទេស', 'ក្រុមការងារ TUP'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: form.quarter || 'ត្រីមាសទី១',
        teacherName: form.teacherName || '',
        gender: form.gender || 'ប្រុស',
        gradeLevel: form.gradeLevel || 'ថ្នាក់ទី៩',
        subject: form.subject || '',
        teacherRole: 'គ្រូមុខវិជ្ជា',
        pulledDataPercent: '100',
        testedExercises: 'បានធ្វើ (✓)',
        issuesFoundCount: form.issuesFoundCount || '1',
        reportedToTup: 'បានរាយការណ៍ (✓)',
        remediationPlan: `[របាយការណ៍ TUP ២.៧] ${form.issueDetails || ''}`,
      }),
    },
    {
      id: 't4-app-3-1',
      bookId: 'teacher-4',
      code: 'របាយការណ៍ ៣.១',
      titleKm: 'របាយការណ៍ប្រចាំខែអំពីការប្រើប្រាស់អាប់របស់គ្រូ',
      subtitleKm: 'បើករបាយការណ៍ផ្នែកទី៣ ស្វ័យប្រវត្តិជូនការិយាល័យអប់រំ',
      kind: 'part3-redirect',
    },
  ],

  // =========================================================================
  // TEACHER BOOK 5 (គ-០៥)
  // =========================================================================
  'teacher-5': [
    {
      id: 't5-app-1-1',
      bookId: 'teacher-5',
      code: 'ឧបសម្ព័ន្ធ ១.១',
      titleKm: 'គំរូសំណើគម្រោងស្រាវជ្រាវ STEAM របស់ក្រុមសិស្ស',
      subtitleKm: 'បង្កើត និងបោះពុម្ពសំណើគម្រោងស្រាវជ្រាវចម្រុះមុខវិជ្ជា និងកត់ត្រាចូល Google Sheet',
      kind: 'form-builder',
      formalDocHeader: 'សំណើគម្រោងស្រាវជ្រាវចម្រុះមុខវិជ្ជា STEAM របស់ក្រុមសិស្ស (ឧបសម្ព័ន្ធ ១.១)',
      supportsStudentPicker: true,
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទដាក់សំណើ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'quarter', labelKm: 'ត្រីមាស', type: 'select', options: ['ត្រីមាសទី១', 'ត្រីមាសទី២', 'ត្រីមាសទី៣'] },
        { key: 'projectTopic', labelKm: 'ប្រធានបទគម្រោងស្រាវជ្រាវ STEAM', type: 'text', required: true, fullWidth: true },
        { key: 'studentOrGroup', labelKm: 'ឈ្មោះក្រុម និងសមាជិកសិស្ស', type: 'text', required: true },
        { key: 'gradeClass', labelKm: 'ថ្នាក់', type: 'text', required: true },
        { key: 'leadTeacher', labelKm: 'គ្រូមុខវិជ្ជាដឹកនាំ', type: 'text', required: true },
        { key: 'supportingSubjects', labelKm: 'មុខវិជ្ជាពាក់ព័ន្ធគាំទ្រ', type: 'text', placeholder: 'ឧ. ជីវវិទ្យា, គណិតវិទ្យា, ICT' },
        { key: 'objectivesAndPlan', labelKm: 'គោលបំណង សំណួរស្រាវជ្រាវ ផែនការសកម្មភាព និងលទ្ធផលរំពឹងទុក', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['ប្រធានក្រុមសិស្ស', 'គ្រូមុខវិជ្ជាដឹកនាំ', 'នាយករងបច្ចេកទេស'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        quarter: form.quarter || 'ត្រីមាសទី១',
        studentOrGroup: form.studentOrGroup || '',
        gender: 'ក្រុមចម្រុះ',
        gradeClass: form.gradeClass || '',
        projectTopic: form.projectTopic || '',
        leadTeacher: form.leadTeacher || '',
        hasProposal: 'មាន (✓)',
        hasReport: 'កំពុងសរសេរ',
        presentationStatus: 'មិនទាន់ធ្វើ',
        supportingSubjects: `[សំណើ ១.១] មុខវិជ្ជា៖ ${form.supportingSubjects || ''} · ${form.objectivesAndPlan || ''}`,
      }),
    },
    {
      id: 't5-app-1-2',
      bookId: 'teacher-5',
      code: 'ឧបសម្ព័ន្ធ ១.២',
      titleKm: 'គំរូប្លង់របាយការណ៍ស្រាវជ្រាវ ៤ ជំពូក (STEAM)',
      subtitleKm: 'សរសេរ និងបោះពុម្ពរបាយការណ៍ស្រាវជ្រាវស្តង់ដា ៤ ជំពូក និងរក្សាទុកស្ថានភាពចូល Google Sheet',
      kind: 'form-builder',
      formalDocHeader: 'របាយការណ៍គម្រោងស្រាវជ្រាវចម្រុះមុខវិជ្ជា STEAM ៤ ជំពូក (ឧបសម្ព័ន្ធ ១.២)',
      fields: [
        { key: 'projectTopic', labelKm: 'ចំណងជើងគម្រោងស្រាវជ្រាវ', type: 'text', required: true, fullWidth: true },
        { key: 'studentOrGroup', labelKm: 'ក្រុមសិស្សស្រាវជ្រាវ', type: 'text', required: true },
        { key: 'gradeClass', labelKm: 'ថ្នាក់', type: 'text', required: true },
        { key: 'leadTeacher', labelKm: 'គ្រូដឹកនាំ', type: 'text', required: true },
        { key: 'quarter', labelKm: 'ត្រីមាស', type: 'select', options: ['ត្រីមាសទី១', 'ត្រីមាសទី២', 'ត្រីមាសទី៣'] },
        { key: 'ch1', labelKm: 'ជំពូកទី ១៖ សេចក្តីផ្តើម (លំនាំបញ្ហា សំណួរ និងគោលបំណង)', type: 'textarea', fullWidth: true, required: true },
        { key: 'ch2', labelKm: 'ជំពូកទី ២៖ វិធីសាស្ត្រស្រាវជ្រាវ (ទីតាំង សំណាក និងឧបករណ៍)', type: 'textarea', fullWidth: true, required: true },
        { key: 'ch3', labelKm: 'ជំពូកទី ៣៖ លទ្ធផលស្រាវជ្រាវ និងការពិភាក្សា', type: 'textarea', fullWidth: true, required: true },
        { key: 'ch4', labelKm: 'ជំពូកទី ៤៖ សេចក្តីសន្និដ្ឋាន និងអនុសាសន៍ដល់សហគមន៍', type: 'textarea', fullWidth: true, required: true },
      ],
      signatories: ['ប្រធានក្រុមសិស្ស', 'គ្រូមុខវិជ្ជាដឹកនាំ', 'នាយកសាលា'],
      mapToSheetRow: (form) => ({
        date: todayIso(),
        quarter: form.quarter || 'ត្រីមាសទី២',
        studentOrGroup: form.studentOrGroup || '',
        gender: 'ក្រុមចម្រុះ',
        gradeClass: form.gradeClass || '',
        projectTopic: form.projectTopic || '',
        leadTeacher: form.leadTeacher || '',
        hasProposal: 'មាន (✓)',
        hasReport: 'បានបញ្ចប់ (✓)',
        presentationStatus: 'បានធ្វើបទបង្ហាញថ្នាក់/សាលា (✓)',
        supportingSubjects: `[របាយការណ៍ ៤ ជំពូក ១.២] សន្និដ្ឋាន៖ ${(form.ch4 || '').slice(0, 140)}`,
      }),
    },
    {
      id: 't5-app-2-1',
      bookId: 'teacher-5',
      code: 'តារាង ២.១',
      titleKm: 'សង្ខេបបញ្ជីសិស្សរៀនចម្រុះមុខវិជ្ជាតាមគម្រោងស្រាវជ្រាវ',
      subtitleKm: 'ពិនិត្យវឌ្ឍនភាពសំណើ របាយការណ៍ ៤ ជំពូក និងបទបង្ហាញពីទិន្នន័យពិតក្នុង Google Sheet',
      kind: 'live-summary',
      formalDocHeader: 'តារាងតាមដានគម្រោងស្រាវជ្រាវ STEAM របស់សិស្ស (តារាង ២.១)',
    },
    {
      id: 't5-app-2-2',
      bookId: 'teacher-5',
      code: 'តារាង ២.២',
      titleKm: 'សង្ខេបគ្រូមុខវិជ្ជាដឹកនាំគម្រោងស្រាវជ្រាវ (ត្រីមាស ១–៣)',
      subtitleKm: 'បូកសរុបចំនួនសំណើ របាយការណ៍ និងបទបង្ហាញតាមគ្រូមុខវិជ្ជាដឹកនាំម្នាក់ៗ',
      kind: 'live-summary',
      formalDocHeader: 'តារាងបូកសរុបគ្រូមុខវិជ្ជាជួយសិស្សអនុវត្តគម្រោង STEAM (តារាង ២.២)',
    },
    {
      id: 't5-app-3-1',
      bookId: 'teacher-5',
      code: 'របាយការណ៍ ៣.១',
      titleKm: 'របាយការណ៍ប្រចាំខែលទ្ធផលគម្រោងស្រាវជ្រាវ STEAM',
      subtitleKm: 'បើករបាយការណ៍ផ្នែកទី៣ ស្វ័យប្រវត្តិជូនការិយាល័យអប់រំ',
      kind: 'part3-redirect',
    },
  ],

  // =========================================================================
  // TEACHER BOOK 6 (គ-០៦)
  // =========================================================================
  'teacher-6': [
    {
      id: 't6-app-1-1',
      bookId: 'teacher-6',
      code: 'ឧបសម្ព័ន្ធ ១.១',
      titleKm: 'តារាងកំណត់ចំណង់ចំណូលចិត្តវិជ្ជាជីវៈ និងផ្សារភ្ជាប់គន្លងអប់រំ',
      subtitleKm: 'ជួយសិស្សជ្រើសរើសវិស័យជំនាញទាំង ៤ មុខរបរគោលដៅ និងអ្នកជំនាញមូលដ្ឋាន បោះពុម្ព និងរក្សាទុកចូល Sheet',
      kind: 'form-builder',
      formalDocHeader: 'តារាងកំណត់ចំណង់ចំណូលចិត្តវិជ្ជាជីវៈ និងគន្លងអប់រំរបស់សិស្ស (ឧបសម្ព័ន្ធ ១.១)',
      supportsStudentPicker: true,
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'studentName', labelKm: 'គោត្តនាម-នាមសិស្ស', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'gradeClass', labelKm: 'ថ្នាក់', type: 'text', required: true },
        { key: 'sector', labelKm: 'វិស័យបំណិនជីវិតទាំង ៤', type: 'select', options: ['កសិកម្ម', 'សិប្បកម្ម', 'ពាណិជ្ជកម្ម', 'បច្ចេកវិទ្យា/ឌីជីថល និងផ្សេងៗ'], required: true },
        { key: 'skillActivity', labelKm: 'មុខរបរ / កិច្ចការវិជ្ជាជីវៈគោលដៅ', type: 'text', placeholder: 'ឧ. ដាំបន្លែសរីរាង្គ ឬ រចនា Canva', required: true },
        { key: 'practiceMode', labelKm: 'ទម្រង់អនុវត្តទាំង ៣', type: 'select', options: ['ធ្វើការឱ្យគេយកចំណេះដឹង', 'ធ្វើការឱ្យគេយកកម្រៃ/ប្រាក់ឧបត្ថម្ភ', 'ធ្វើជាម្ចាស់ខ្លួនឯង/គ្រួសារ'] },
        { key: 'mentorOrVenue', labelKm: 'ទីតាំងអនុវត្ត / អ្នកជំនាញមូលដ្ឋាន', type: 'text', placeholder: 'ឧ. កសិដ្ឋានគ្រួសារ / សហគ្រាសមូលដ្ឋាន' },
        { key: 'linkedSteam', labelKm: 'ការផ្សារភ្ជាប់ប្រធានបទ STEAM និងផែនការបង្កើតចំណូល', type: 'textarea', fullWidth: true },
      ],
      signatories: ['សិស្សសាមីខ្លួន', 'អាណាព្យាបាល', 'គ្រូជួយគាំទ្រ', 'ប្រធាន គគថ'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: 'ខែទី១',
        studentName: form.studentName || '',
        gender: form.gender || 'ប្រុស',
        gradeClass: form.gradeClass || '',
        sector: form.sector || 'កសិកម្ម',
        skillActivity: form.skillActivity || '',
        practiceMode: form.practiceMode || 'ធ្វើជាម្ចាស់ខ្លួនឯង/គ្រួសារ',
        mentorOrVenue: form.mentorOrVenue || '',
        monthlyIncomeRiel: '0',
        supportingTeacher: '',
        note: `[ឧបសម្ព័ន្ធ ១.១] ${form.linkedSteam || ''}`,
      }),
    },
    {
      id: 't6-app-2-1',
      bookId: 'teacher-6',
      code: 'តារាង ២.១',
      titleKm: 'កត់ត្រាការអនុវត្តបំណិនជីវិត និងប្រាក់ចំណូលប្រចាំខែ (រៀល)',
      subtitleKm: 'កត់ត្រាផលិតផល និងប្រាក់ចំណូលប្រចាំខែរបស់សិស្សចូល Google Sheet',
      kind: 'form-builder',
      formalDocHeader: 'កំណត់ត្រាលទ្ធផលអនុវត្តបំណិនជីវិត និងប្រាក់ចំណូលប្រចាំខែ (តារាង ២.១)',
      supportsStudentPicker: true,
      fields: [
        { key: 'date', labelKm: 'កាលបរិច្ឆេទ', type: 'date', defaultValue: todayIso(), required: true },
        { key: 'monthPeriod', labelKm: 'ខែ', type: 'select', options: ['ខែទី១', 'ខែទី២', 'ខែទី៣', 'ខែទី៤', 'ខែទី៥', 'ខែទី៦', 'ខែទី៧', 'ខែទី៨', 'ខែទី៩', 'ខែទី១០', 'ខែទី១១', 'ខែទី១២'] },
        { key: 'studentName', labelKm: 'គោត្តនាម-នាមសិស្ស', type: 'text', required: true },
        { key: 'gender', labelKm: 'ភេទ', type: 'select', options: ['ប្រុស', 'ស្រី'] },
        { key: 'gradeClass', labelKm: 'ថ្នាក់', type: 'text', required: true },
        { key: 'sector', labelKm: 'វិស័យជំនាញ', type: 'select', options: ['កសិកម្ម', 'សិប្បកម្ម', 'ពាណិជ្ជកម្ម', 'បច្ចេកវិទ្យា/ឌីជីថល និងផ្សេងៗ'] },
        { key: 'skillActivity', labelKm: 'កិច្ចការវិជ្ជាជីវៈ', type: 'text', required: true },
        { key: 'practiceMode', labelKm: 'ទម្រង់អនុវត្ត', type: 'select', options: ['ធ្វើការឱ្យគេយកចំណេះដឹង', 'ធ្វើការឱ្យគេយកកម្រៃ/ប្រាក់ឧបត្ថម្ភ', 'ធ្វើជាម្ចាស់ខ្លួនឯង/គ្រួសារ'] },
        { key: 'monthlyIncomeRiel', labelKm: 'ប្រាក់ចំណូល/ចំណេញប្រចាំខែ (រៀល)', type: 'number', defaultValue: '0', required: true },
        { key: 'supportingTeacher', labelKm: 'គ្រូជួយគាំទ្រ', type: 'text' },
      ],
      signatories: ['សិស្ស', 'គ្រូបន្ទុកថ្នាក់', 'ប្រធាន គគថ'],
      mapToSheetRow: (form) => ({
        date: form.date || todayIso(),
        monthPeriod: form.monthPeriod || 'ខែទី១',
        studentName: form.studentName || '',
        gender: form.gender || 'ប្រុស',
        gradeClass: form.gradeClass || '',
        sector: form.sector || 'កសិកម្ម',
        skillActivity: form.skillActivity || '',
        practiceMode: form.practiceMode || 'ធ្វើជាម្ចាស់ខ្លួនឯង/គ្រួសារ',
        mentorOrVenue: '',
        monthlyIncomeRiel: form.monthlyIncomeRiel || '0',
        supportingTeacher: form.supportingTeacher || '',
        note: '[តារាង ២.១] កត់ត្រាប្រាក់ចំណូលប្រចាំខែ',
      }),
    },
    {
      id: 't6-app-2-2',
      bookId: 'teacher-6',
      code: 'តារាង ២.២',
      titleKm: 'សង្ខេបសិស្សអនុវត្តបំណិនជីវិតតាមវិស័យទាំង ៤ (ត្រីមាស ១–៣)',
      subtitleKm: 'បូកសរុបចំនួនសិស្ស និងប្រាក់ចំណូលសរុបតាមវិស័យ កសិកម្ម សិប្បកម្ម ពាណិជ្ជកម្ម និងបច្ចេកវិទ្យា',
      kind: 'live-summary',
      formalDocHeader: 'តារាងបូកសរុបសិស្សអនុវត្តបំណិនជីវិតតាមវិស័យទាំង ៤ (តារាង ២.២)',
    },
    {
      id: 't6-app-3-1',
      bookId: 'teacher-6',
      code: 'របាយការណ៍ ៣.១',
      titleKm: 'របាយការណ៍ប្រចាំខែអំពីបំណិនជីវិត និងចំណូលសរុប',
      subtitleKm: 'បើករបាយការណ៍ផ្នែកទី៣ ស្វ័យប្រវត្តិជូនការិយាល័យអប់រំ',
      kind: 'part3-redirect',
    },
  ],
};

export function getAppendixToolsForBook(bookId: string): AppendixToolSpec[] {
  return APPENDIX_TOOLS_BY_BOOK[bookId] || [];
}

export function getAllAppendixTools(): AppendixToolSpec[] {
  return Object.values(APPENDIX_TOOLS_BY_BOOK).flat();
}

export function findAppendixToolByCode(
  bookId: string,
  code: string
): AppendixToolSpec | undefined {
  const list = getAppendixToolsForBook(bookId);
  const exact = list.find((t) => t.code === code);
  if (exact) return exact;
  // Fallback: prefix match when Part 1 guide uses a grouped code like 'ឧបសម្ព័ន្ធ ១.៣.ក/ខ/គ' or 'តារាង ២.៤–២.៦'
  const basePrefix = code.split(/[–\-\/]/)[0].trim();
  return list.find((t) => t.code.startsWith(basePrefix)) || list[0];
}

export interface LiveSummarySection {
  kpis: Array<{ label: string; value: string }>;
  headers: string[];
  rows: string[][];
}

export function buildLiveSummaryForAppendix(
  toolId: string,
  entries: BookEntryRow[]
): LiveSummarySection {
  if (toolId === 't1-app-2-1') {
    const withSchedule = entries.filter((e) => (e.values.hasSchedule || '').includes('មាន')).length;
    const parentSigned = entries.filter((e) => (e.values.parentSigned || '').includes('មាន')).length;
    const cctSigned = entries.filter((e) => (e.values.cctSigned || '').includes('មាន')).length;
    const byClass = new Map<string, { total: number; sched: number; parent: number; cct: number }>();
    entries.forEach((e) => {
      const cls = e.values.gradeClass || 'មិនបញ្ជាក់';
      const cur = byClass.get(cls) || { total: 0, sched: 0, parent: 0, cct: 0 };
      cur.total += 1;
      if ((e.values.hasSchedule || '').includes('មាន')) cur.sched += 1;
      if ((e.values.parentSigned || '').includes('មាន')) cur.parent += 1;
      if ((e.values.cctSigned || '').includes('មាន')) cur.cct += 1;
      byClass.set(cls, cur);
    });
    return {
      kpis: [
        { label: 'សិស្សបានកត់ត្រា', value: String(entries.length) },
        { label: 'មានកាលវិភាគរៀន', value: String(withSchedule) },
        { label: 'ហត្ថលេខាអាណាព្យាបាល', value: String(parentSigned) },
        { label: 'ហត្ថលេខា គគថ', value: String(cctSigned) },
      ],
      headers: ['ថ្នាក់', 'សិស្សសរុប', 'មានកាលវិភាគ', 'ហត្ថលេខាអាណាព្យាបាល', 'ហត្ថលេខា គគថ'],
      rows: Array.from(byClass.entries()).map(([cls, d]) => [
        cls,
        String(d.total),
        String(d.sched),
        String(d.parent),
        String(d.cct),
      ]),
    };
  }

  if (toolId === 't3-app-2-3') {
    const byDevice = new Map<string, { count: number; l1: number; l2: number; l3: number; l4: number }>();
    let totalEx = 0;
    entries.forEach((e) => {
      const dev = e.values.deviceSource || 'មិនបញ្ជាក់';
      const cur = byDevice.get(dev) || { count: 0, l1: 0, l2: 0, l3: 0, l4: 0 };
      const l1 = Number(e.values.inGradeExercises || 0) || 0;
      const l2 = Number(e.values.aboveGradeExercises || 0) || 0;
      const l3 = Number(e.values.baciiNationalCount || 0) || 0;
      const l4 = Number(e.values.pisaCount || 0) || 0;
      cur.count += 1;
      cur.l1 += l1;
      cur.l2 += l2;
      cur.l3 += l3;
      cur.l4 += l4;
      totalEx += l1 + l2 + l3 + l4;
      byDevice.set(dev, cur);
    });
    return {
      kpis: [
        { label: 'កំណត់ត្រាសិស្ស', value: String(entries.length) },
        { label: 'លំហាត់សរុប ៤ កម្រិត', value: totalEx.toLocaleString() },
        {
          label: 'ទូរស័ព្ទផ្ទាល់ខ្លួន',
          value: String(entries.filter((e) => e.values.deviceSource === 'ទូរស័ព្ទផ្ទាល់ខ្លួន').length),
        },
        {
          label: 'ទូរស័ព្ទគ្រួសារ/សាលា',
          value: String(entries.filter((e) => e.values.deviceSource !== 'ទូរស័ព្ទផ្ទាល់ខ្លួន').length),
        },
      ],
      headers: ['ប្រភពឧបករណ៍', 'សិស្ស', 'ក្នុងថ្នាក់', 'លើសថ្នាក់', 'បាក់ឌុប/ជាតិ', 'PISA'],
      rows: Array.from(byDevice.entries()).map(([dev, d]) => [
        dev,
        String(d.count),
        String(d.l1),
        String(d.l2),
        String(d.l3),
        String(d.l4),
      ]),
    };
  }

  if (toolId === 't5-app-2-1' || toolId === 't5-app-2-2') {
    const byTeacher = new Map<string, { projects: number; proposals: number; reports: number; presented: number }>();
    entries.forEach((e) => {
      const key = toolId === 't5-app-2-2' ? e.values.leadTeacher || 'មិនបញ្ជាក់គ្រូ' : e.values.gradeClass || 'មិនបញ្ជាក់ថ្នាក់';
      const cur = byTeacher.get(key) || { projects: 0, proposals: 0, reports: 0, presented: 0 };
      cur.projects += 1;
      if ((e.values.hasProposal || '').includes('មាន')) cur.proposals += 1;
      if ((e.values.hasReport || '').includes('បានបញ្ចប់')) cur.reports += 1;
      if ((e.values.presentationStatus || '').includes('បាន')) cur.presented += 1;
      byTeacher.set(key, cur);
    });
    return {
      kpis: [
        { label: 'គម្រោង STEAM សរុប', value: String(entries.length) },
        { label: 'មានសំណើ (១.១)', value: String(entries.filter((e) => (e.values.hasProposal || '').includes('មាន')).length) },
        { label: 'របាយការណ៍ ៤ ជំពូក (១.២)', value: String(entries.filter((e) => (e.values.hasReport || '').includes('បានបញ្ចប់')).length) },
        { label: 'បានធ្វើបទបង្ហាញ', value: String(entries.filter((e) => (e.values.presentationStatus || '').includes('បាន')).length) },
      ],
      headers: [
        toolId === 't5-app-2-2' ? 'គ្រូមុខវិជ្ជាដឹកនាំ' : 'ថ្នាក់រៀន',
        'គម្រោងសរុប',
        'មានសំណើ',
        'របាយការណ៍ ៤ ជំពូក',
        'បទបង្ហាញ',
      ],
      rows: Array.from(byTeacher.entries()).map(([k, d]) => [
        k,
        String(d.projects),
        String(d.proposals),
        String(d.reports),
        String(d.presented),
      ]),
    };
  }

  // t6-app-2-2: 4 sectors vocational summary
  const sectors = ['កសិកម្ម', 'សិប្បកម្ម', 'ពាណិជ្ជកម្ម', 'បច្ចេកវិទ្យា/ឌីជីថល និងផ្សេងៗ'];
  let totalIncome = 0;
  const rows = sectors.map((sec) => {
    const matched = entries.filter((e) => e.values.sector === sec);
    const female = matched.filter((e) => e.values.gender === 'ស្រី').length;
    const income = matched.reduce((sum, e) => sum + (Number(e.values.monthlyIncomeRiel || 0) || 0), 0);
    totalIncome += income;
    return [sec, String(matched.length), String(female), `${income.toLocaleString()} ៛`];
  });
  return {
    kpis: [
      { label: 'សិស្សអនុវត្តសរុប', value: String(entries.length) },
      { label: 'សិស្សស្រី', value: String(entries.filter((e) => e.values.gender === 'ស្រី').length) },
      { label: 'ចំណូលសរុបប្រចាំខែ', value: `${totalIncome.toLocaleString()} ៛` },
      { label: 'វិស័យសកម្ម', value: String(rows.filter((r) => Number(r[1]) > 0).length) },
    ],
    headers: ['វិស័យជំនាញទាំង ៤', 'សិស្សសរុប', 'សិស្សស្រី', 'ប្រាក់ចំណូលសរុប (រៀល)'],
    rows,
  };
}
