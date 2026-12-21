import 'dotenv/config';
import express from 'express';
import fs from 'fs';
import path from 'path';

const PORT = Number(process.env.PORT || 3000);
const DATA_DIR = path.resolve(process.cwd(), 'data');
const DB_FILE = path.join(DATA_DIR, 'academy-db.json');

const DEFAULT_DB = {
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
  notebook: [
    {
      id: 'nb-seed-1',
      formulaName: 'SUMIFS',
      title: 'إجمالي مبيعات الفرع والقسم',
      formulaSyntax: '=SUMIFS(D2:D9,B2:B9,"القاهرة",C2:C9,"موبايلات")',
      folderId: 'reports',
      priority: 'high',
      pinned: true,
      status: 'practicing',
      notes: 'خلي بالك إن عمود الجمع D2:D9 بيجي الأول في المعادلة!',
      customExplanation: 'ممتازة لتقارير المدير الأسبوعية لما يطلب أكتر من شرط.',
      customExamples: ['=SUMIFS(D2:D9,B2:B9,"القاهرة",D2:D9,">15000")'],
      updatedAt: new Date().toISOString(),
    },
    {
      id: 'nb-seed-2',
      formulaName: 'XMATCH',
      title: 'جلب آخر ظهور لموظف من تحت لفوق',
      formulaSyntax: '=INDEX(D2:D9,XMATCH("سارة محمود",A2:A9,0,-1))',
      folderId: 'lookup',
      priority: 'high',
      pinned: true,
      status: 'need_learn',
      notes: 'الرقم -1 في آخر معامل هو اللي بيخليها تدور من الآخر للأول.',
      customExplanation: 'أقوى بديل حديث للبحث العكسي.',
      customExamples: [],
      updatedAt: new Date().toISOString(),
    },
  ],
  progress: {
    SUMIFS: { formulaId: 'SUMIFS', status: 'practicing', lastVisited: new Date().toISOString(), practiceCount: 3 },
    VLOOKUP: { formulaId: 'VLOOKUP', status: 'understood', lastVisited: new Date().toISOString(), practiceCount: 5 },
    IF: { formulaId: 'IF', status: 'mastered', lastVisited: new Date().toISOString(), practiceCount: 7 },
    XMATCH: { formulaId: 'XMATCH', status: 'need_learn', lastVisited: new Date().toISOString(), practiceCount: 1 },
  },
  quizStats: {
    answered: 0,
    correct: 0,
    completedChallenges: [],
    streakDays: 1,
  },
  history: [],
  updatedAt: new Date().toISOString(),
};

function ensureDbDir() {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
}

function readDb() {
  ensureDbDir();
  if (!fs.existsSync(DB_FILE)) {
    fs.writeFileSync(DB_FILE, JSON.stringify(DEFAULT_DB, null, 2), 'utf-8');
    return DEFAULT_DB;
  }
  try {
    const raw = fs.readFileSync(DB_FILE, 'utf-8');
    const parsed = JSON.parse(raw);
    return { ...DEFAULT_DB, ...parsed };
  } catch {
    return DEFAULT_DB;
  }
}

function writeDb(nextState: Record<string, unknown>) {
  ensureDbDir();
  const payload = { ...nextState, updatedAt: new Date().toISOString() };
  fs.writeFileSync(DB_FILE, JSON.stringify(payload, null, 2), 'utf-8');
  return payload;
}

async function startServer() {
  const app = express();
  app.use(express.json({ limit: '5mb' }));

  // ---------- Persistence API ----------
  app.get('/api/state', (_req, res) => {
    res.json(readDb());
  });

  app.put('/api/state', (req, res) => {
    const incoming = req.body;
    if (!incoming || typeof incoming !== 'object') {
      res.status(400).json({ error: 'بيانات غير صالحة' });
      return;
    }
    const saved = writeDb(incoming);
    res.json(saved);
  });

  app.post('/api/state/reset', (_req, res) => {
    const reset = writeDb(DEFAULT_DB);
    res.json(reset);
  });

  // ---------- Vite Middleware (Dev) or Static Dist (Prod) ----------
  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: {
        middlewareMode: true,
        hmr: false,
        ws: false,
      },
      appType: 'spa',
    });

    app.get('/@vite/client', async (req, res, next) => {
      try {
        const result = await vite.transformRequest(req.originalUrl);
        if (!result) {
          next();
          return;
        }
        const code = result.code
          .replace(
            'console.debug("[vite] connecting...");',
            '/* HMR WebSocket disabled in middlewareMode */'
          )
          .replace(
            'transport.connect(createHMRHandler(handleMessage));',
            'transport.send = async () => {}; transport.invoke = async () => undefined;'
          );
        res.type('application/javascript').send(code);
      } catch (err) {
        next(err);
      }
    });

    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Excel Academy server running at http://localhost:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Server failed to start:', err);
  process.exit(1);
});
