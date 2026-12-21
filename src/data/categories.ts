import type { FormulaCategory } from '../types/academy';

export const FORMULA_CATEGORIES: FormulaCategory[] = [
  {
    id: 'math',
    name: 'المعادلات الحسابية',
    description: 'الجمع والضرب والأساسيات الحسابية اللي بتبني عليها أي شيت.',
    iconName: 'Calculator',
  },
  {
    id: 'stats',
    name: 'معادلات الإحصاء',
    description: 'المتوسط وأكبر وأصغر قيمة وتحليل الأرقام والترتيب.',
    iconName: 'BarChart3',
  },
  {
    id: 'conditional',
    name: 'معادلات الجمع والعد الشرطي',
    description: 'تجمع وتعد وتطلع المتوسط بشرط واحد أو أكتر من شرط بسهولة.',
    iconName: 'Filter',
  },
  {
    id: 'lookup',
    name: 'معادلات البحث والاسترجاع',
    description: 'تجيب بيانات من جدول تاني زي VLOOKUP وINDEX/MATCH وXMATCH.',
    iconName: 'Search',
  },
  {
    id: 'text',
    name: 'معادلات النصوص',
    description: 'تقص وتدمج وتنضف وتبدل الكلام والأكواد والأسماء.',
    iconName: 'Type',
  },
  {
    id: 'datetime',
    name: 'معادلات التاريخ والوقت',
    description: 'تحسب أيام العمل، العمر، الفرق بين التواريخ، ومواعيد الاستحقاق.',
    iconName: 'CalendarClock',
  },
  {
    id: 'logical',
    name: 'المعادلات المنطقية والشروط',
    description: 'تاخد قرارات جوه الشيت وتتحكم في السيناريوهات المختلفة.',
    iconName: 'GitBranch',
  },
  {
    id: 'dynamic',
    name: 'معادلات المصفوفات الديناميكية',
    description: 'تطلع قوايم وجداول كاملة تلقائي زي FILTER وSORT وUNIQUE.',
    iconName: 'Layers',
  },
  {
    id: 'rounding',
    name: 'معادلات التقريب والأرقام',
    description: 'تقرب الكسور لفوق أو لتحت أو لأقرب مضاعف بدقة.',
    iconName: 'Hash',
  },
  {
    id: 'info',
    name: 'معادلات المعلومات وفحص الأخطاء',
    description: 'تكشف نوع الخلية فاضية ولا رقم ولا نص ولا فيها غلطة.',
    iconName: 'ShieldAlert',
  },
  {
    id: 'financial',
    name: 'المعادلات المالية',
    description: 'أقساط القروض، الفوايد، صافي القيمة الحالية والمشاريع.',
    iconName: 'Wallet',
  },
  {
    id: 'engineering',
    name: 'المعادلات الهندسية',
    description: 'تحويل الوحدات والأنظمة العددية بين الثنائي والعشري والست عشري.',
    iconName: 'Cpu',
  },
  {
    id: 'database',
    name: 'معادلات قواعد البيانات',
    description: 'تعمل تقارير ديناميكية بشروط مرنة على جداول كبيرة بـ D-Functions.',
    iconName: 'Database',
  },
];

export const CATEGORY_BY_ID: Record<string, FormulaCategory> = Object.fromEntries(
  FORMULA_CATEGORIES.map((c) => [c.id, c])
);
