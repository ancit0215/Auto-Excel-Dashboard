import JSZip from 'jszip';
import ciYml from '../../auto-excel-dashboard/.github/workflows/ci.yml?raw';
import generateSamplePy from '../../auto-excel-dashboard/assets/generate_sample_data.py?raw';
import initPy from '../../auto-excel-dashboard/src/__init__.py?raw';
import analyzerPy from '../../auto-excel-dashboard/src/analyzer.py?raw';
import inferencePy from '../../auto-excel-dashboard/src/inference.py?raw';
import excelBuilderPy from '../../auto-excel-dashboard/src/excel_builder.py?raw';
import testPipelinePy from '../../auto-excel-dashboard/tests/test_pipeline.py?raw';
import appPy from '../../auto-excel-dashboard/app.py?raw';
import requirementsTxt from '../../auto-excel-dashboard/requirements.txt?raw';
import gitignoreTxt from '../../auto-excel-dashboard/.gitignore?raw';
import licenseTxt from '../../auto-excel-dashboard/LICENSE?raw';
import readmeMd from '../../auto-excel-dashboard/README.md?raw';
import { buildRawSampleXlsx } from './excelBuilder';
import { generateSalesSampleDataset } from './sampleData';

export interface RepoFileEntry {
  path: string;
  folder: string;
  language: string;
  description: string;
  content: string;
}

export const GITHUB_REPO_FILES: RepoFileEntry[] = [
  {
    path: 'README.md',
    folder: 'Root',
    language: 'markdown',
    description: 'Project documentation, architecture diagram, setup guide, and badges',
    content: readmeMd,
  },
  {
    path: 'app.py',
    folder: 'Root',
    language: 'python',
    description: 'Main Streamlit web UI with live KPI/chart preview and .xlsx download',
    content: appPy,
  },
  {
    path: 'src/analyzer.py',
    folder: 'src/',
    language: 'python',
    description: 'Smart file loader, header cleaner, role classifier, and KPI math engine',
    content: analyzerPy,
  },
  {
    path: 'src/inference.py',
    folder: 'src/',
    language: 'python',
    description: 'Chart type inference, Top 10 + Others aggregation, and key insights',
    content: inferencePy,
  },
  {
    path: 'src/excel_builder.py',
    folder: 'src/',
    language: 'python',
    description: 'XlsxWriter native multi-sheet dashboard, OOXML charts, tables & CF engine',
    content: excelBuilderPy,
  },
  {
    path: 'src/__init__.py',
    folder: 'src/',
    language: 'python',
    description: 'Public package exports',
    content: initPy,
  },
  {
    path: 'tests/test_pipeline.py',
    folder: 'tests/',
    language: 'python',
    description: 'Automated pytest suite verifying sheets, formulas, charts, and tables',
    content: testPipelinePy,
  },
  {
    path: 'assets/generate_sample_data.py',
    folder: 'assets/',
    language: 'python',
    description: 'Deterministic sample_sales_data.xlsx generator script',
    content: generateSamplePy,
  },
  {
    path: '.github/workflows/ci.yml',
    folder: '.github/workflows/',
    language: 'yaml',
    description: 'GitHub Actions matrix workflow for Ruff linting and pytest',
    content: ciYml,
  },
  {
    path: 'requirements.txt',
    folder: 'Root',
    language: 'text',
    description: 'Pinned dependencies (streamlit, pandas, xlsxwriter, openpyxl, pytest)',
    content: requirementsTxt,
  },
  {
    path: '.gitignore',
    folder: 'Root',
    language: 'text',
    description: 'Standard Python .gitignore',
    content: gitignoreTxt,
  },
  {
    path: 'LICENSE',
    folder: 'Root',
    language: 'text',
    description: 'MIT open-source license',
    content: licenseTxt,
  },
];

/**
 * Package the entire GitHub-ready `auto-excel-dashboard/` repository into a single downloadable .zip
 * including a genuine binary `assets/sample_sales_data.xlsx`.
 */
export async function buildGitHubRepoZip(): Promise<Uint8Array> {
  const zip = new JSZip();
  const root = zip.folder('auto-excel-dashboard')!;

  for (const file of GITHUB_REPO_FILES) {
    root.file(file.path, file.content);
  }

  // Include a genuine pre-generated sample_sales_data.xlsx inside assets/
  const sampleXlsx = buildRawSampleXlsx(generateSalesSampleDataset());
  root.file('assets/sample_sales_data.xlsx', sampleXlsx);

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
