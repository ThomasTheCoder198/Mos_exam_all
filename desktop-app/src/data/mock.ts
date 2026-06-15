// Hardcoded mock data for running the flow without a backend.
import type { ExamSet, Question, Subject, User } from '@/types/domain'

export const MOCK_USER: User = {
  id: 'user-1',
  username: 'candidate',
  fullName: 'Test Candidate',
}

export const MOCK_TOKEN = 'mock-jwt-token'

export const MOCK_SUBJECTS: Subject[] = [
  { id: 'subj-word-2019', name: 'Word Associate', officeApp: 'word', officeVersion: '2019', level: 'specialist' },
  { id: 'subj-excel-2019', name: 'Excel Associate', officeApp: 'excel', officeVersion: '2019', level: 'specialist' },
  { id: 'subj-ppt-2019', name: 'PowerPoint Associate', officeApp: 'ppt', officeVersion: '2019', level: 'specialist' },
  { id: 'subj-excel-365', name: 'Excel Expert', officeApp: 'excel', officeVersion: '365', level: 'expert' },
  { id: 'subj-word-365', name: 'Word Expert', officeApp: 'word', officeVersion: '365', level: 'expert' },
]

// Dev-mode absolute paths — point to real local files so Office can open them.
const SAMPLE = 'T:\\Gemtrix-clone\\sample_exam'
const TESTDATA = 'T:\\Gemtrix-clone\\grading-agent\\TestData'

export const MOCK_EXAM_SETS: ExamSet[] = [
  { id: 'set-excel-1', subjectId: 'subj-excel-2019', name: 'June 2026 Set A', officeVersion: '2019', month: '2026-06', questionFileName: `${TESTDATA}\\exam.xlsx` },
  { id: 'set-excel-2', subjectId: 'subj-excel-2019', name: 'June 2026 Set B', officeVersion: '2019', month: '2026-06', questionFileName: `${TESTDATA}\\exam.xlsx` },
  { id: 'set-word-1', subjectId: 'subj-word-2019', name: 'June 2026 Set A', officeVersion: '2019', month: '2026-06', questionFileName: `${SAMPLE}\\2019_Word_101_Cabins.docx` },
  { id: 'set-ppt-1', subjectId: 'subj-ppt-2019', name: 'June 2026 Set A', officeVersion: '2019', month: '2026-06', questionFileName: `${TESTDATA}\\exam.docx` },
]

// Sample questions for the Excel set. check_params drive the grading agent;
// they are never shown to candidates or logged.
export const MOCK_QUESTIONS: Record<string, Question[]> = {
  'set-excel-1': [
    {
      id: 'q-1',
      index: 1,
      content: 'On the **March** worksheet, filter the **PolicyTable** so only rows where **Policy Type** is **MP** are shown.',
      hints: ['Click the filter arrow on the Policy Type column header.', 'Uncheck Select All, then check only MP.'],
      checkType: 'excel_filter',
      checkParams: { sheet: 'March', table: 'PolicyTable', column: 'Policy Type', criteria: 'MP' },
    },
    {
      id: 'q-2',
      index: 2,
      content: 'On the **Products** worksheet, freeze the top **3** rows.',
      hints: ['Select row 4, then View > Freeze Panes > Freeze Panes.'],
      checkType: 'excel_freeze',
      checkParams: { sheet: 'Products', frozen_rows: 3 },
    },
    {
      id: 'q-3',
      index: 3,
      content: 'On the **January** worksheet, set the print area to **A4:F12**.',
      hints: ['Select A4:F12, then Page Layout > Print Area > Set Print Area.'],
      checkType: 'excel_print',
      checkParams: { sheet: 'January', print_area: 'A4:F12' },
    },
    {
      id: 'q-4',
      index: 4,
      content: 'In cell **B2** of the **Summary** worksheet, enter the value **1500**.',
      hints: ['Click B2 and type 1500.'],
      checkType: 'excel_cell_value',
      checkParams: { sheet: 'Summary', cell: 'B2', value: '1500' },
    },
    {
      id: 'q-5',
      index: 5,
      content: 'Save a copy of this workbook as **Risk.pdf** in your **Documents** folder.',
      hints: ['File > Save As, choose PDF, name it Risk.'],
      checkType: 'file_exists',
      checkParams: { folder: 'Documents', filename: 'Risk', extension: '.pdf' },
    },
  ],
}

export function questionsForSet(examSetId: string): Question[] {
  return MOCK_QUESTIONS[examSetId] ?? MOCK_QUESTIONS['set-excel-1']
}
