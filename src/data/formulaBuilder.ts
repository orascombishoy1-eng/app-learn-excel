import type {
  CommonErrorItem,
  DifficultyLevel,
  ExcelFormula,
  FormulaExample,
  FormulaParameter,
} from '../types/academy';
import { DATASET_BY_ID } from './datasets';
import { evaluateFormula } from '../engine/formulaEngine';

export interface FormulaInput {
  name: string;
  categoryId: string;
  isPriority: boolean;
  difficulty: DifficultyLevel;
  versions: string;
  versionNote?: string;
  shortDesc: string;
  detailedDesc: string;
  syntax: string;
  parameters: FormulaParameter[];
  useCases: string[];
  tips: string[];
  commonErrors: CommonErrorItem[];
  alternatives: { name: string; diff: string }[];
  keywords: string[];
  defaultDatasetId: string;
  examples: {
    title: string;
    domain: string;
    level?: DifficultyLevel;
    formula: string;
    datasetId?: string;
    steps: string[];
    explanation: string;
  }[];
}

export function defineFormula(input: FormulaInput): ExcelFormula {
  const flagshipExamples: FormulaExample[] = input.examples.map((ex, i) => {
    const dsId = ex.datasetId || input.defaultDatasetId;
    const dataset = DATASET_BY_ID[dsId] || DATASET_BY_ID.sales;
    const evaluated = evaluateFormula(ex.formula, dataset.rows);
    return {
      id: `${input.name}-ex-${i + 1}`,
      title: ex.title,
      domain: ex.domain,
      level: ex.level || input.difficulty,
      formula: ex.formula,
      datasetId: dsId,
      expectedResult: evaluated.displayValue || '—',
      steps: ex.steps,
      explanation: ex.explanation,
    };
  });

  return {
    id: input.name.toUpperCase(),
    name: input.name.toUpperCase(),
    categoryId: input.categoryId,
    isPriority: input.isPriority,
    difficulty: input.difficulty,
    versions: input.versions,
    versionNote: input.versionNote,
    shortDesc: input.shortDesc,
    detailedDesc: input.detailedDesc,
    syntax: input.syntax,
    parameters: input.parameters,
    useCases: input.useCases,
    tips: input.tips,
    commonErrors: input.commonErrors,
    alternatives: input.alternatives,
    keywords: input.keywords,
    defaultDatasetId: input.defaultDatasetId,
    flagshipExamples,
  };
}
