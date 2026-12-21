import type { AcademyDatabaseState } from '../types/academy';

const LOCAL_KEY = 'excel_egy_academy_state_v1';
const IS_STATIC_MODE = import.meta.env.VITE_STATIC_MODE === 'true';

export const EMPTY_STATE: AcademyDatabaseState = {
  customFormulas: [],
  customExamples: {},
  customCategories: [],
  editedFormulas: {},
  deletedFormulaIds: [],
  folders: [
    { id: 'general', name: 'معادلات يومية أساسية', color: '#0F7652' },
    { id: 'lookup', name: 'البحث وربط الجداول', color: '#0284C7' },
    { id: 'reports', name: 'التقارير والجمع الشرطي', color: '#B45309' },
  ],
  notebook: [],
  folderLinks: {},
  progress: {},
  quizStats: {
    answered: 0,
    correct: 0,
    completedChallenges: [],
    streakDays: 1,
  },
  history: [],
  updatedAt: new Date().toISOString(),
};

export async function loadAcademyState(): Promise<AcademyDatabaseState> {
  if (!IS_STATIC_MODE) {
    try {
      const res = await fetch('/api/state');
      if (res.ok) {
        const serverState = (await res.json()) as AcademyDatabaseState;
        localStorage.setItem(LOCAL_KEY, JSON.stringify(serverState));
        return serverState;
      }
    } catch {
      // Fallback silently to cached localStorage copy
    }
  }
  try {
    const raw = localStorage.getItem(LOCAL_KEY);
    if (raw) return { ...EMPTY_STATE, ...JSON.parse(raw) };
  } catch {
    // ignore corrupt cache
  }
  return EMPTY_STATE;
}

let saveTimer: ReturnType<typeof setTimeout> | null = null;

export function persistAcademyState(state: AcademyDatabaseState): void {
  try {
    localStorage.setItem(LOCAL_KEY, JSON.stringify(state));
  } catch {
    // ignore quota errors
  }
  if (IS_STATIC_MODE) return;
  if (saveTimer) clearTimeout(saveTimer);
  saveTimer = setTimeout(() => {
    fetch('/api/state', {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(state),
    }).catch(() => {
      // Keep localStorage copy safe until next successful sync
    });
  }, 300);
}

export async function resetAcademyState(): Promise<AcademyDatabaseState> {
  if (!IS_STATIC_MODE) {
    try {
      const res = await fetch('/api/state/reset', { method: 'POST' });
      if (res.ok) {
        const data = (await res.json()) as AcademyDatabaseState;
        persistAcademyState(data);
        return data;
      }
    } catch {
      // Fallback to local reset
    }
  }
  const fresh: AcademyDatabaseState = {
    ...EMPTY_STATE,
    updatedAt: new Date().toISOString(),
  };
  try {
    localStorage.setItem(LOCAL_KEY, JSON.stringify(fresh));
  } catch {
    // ignore quota errors
  }
  return fresh;
}
