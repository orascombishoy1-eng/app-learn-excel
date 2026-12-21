import type {
  DailyChallenge,
  ErrorGuideItem,
  GlossaryItem,
  QuizQuestion,
  ShortcutItem,
  TemplateItem,
} from '../types/academy';

export const GLOSSARY_ITEMS: GlossaryItem[] = [
  { id: 'g1', termEn: 'Syntax', termAr: 'الصيغة الأساسية للمعادلة', explanation: 'الطريقة والترتيب اللي بتكتب بيه المعادلة ومعاملاتها جوه القوسين عشان Excel يفهمها.', example: 'SUMIFS(sum_range, criteria_range1, criteria1)' },
  { id: 'g2', termEn: 'Argument / Parameter', termAr: 'معامل المعادلة', explanation: 'البيانات اللي بتدخلها جوه قوسين الدالة ومفصولة بفاصلة (,). اللي بين [ ] اختياري والباقي إجباري.', example: 'في VLOOKUP المعامل col_index_num إجباري' },
  { id: 'g3', termEn: 'Absolute Reference ($)', termAr: 'المرجع المطلق (التثبيت)', explanation: 'علامة الدولار $ اللي بتثبت الصف أو العمود عشان ميتحركش لما تسحب المعادلة لتحت أو بالعرض (زرار F4).', example: '$A$2:$D$20' },
  { id: 'g4', termEn: 'Relative Reference', termAr: 'المرجع النسبي', explanation: 'عنوان خلية عادي من غير $، بيتغير لوحده لما تسحب المعادلة لصفوف أو أعمدة تانية.', example: 'B2 * C2' },
  { id: 'g5', termEn: 'Range', termAr: 'نطاق خلايا', explanation: 'مجموعة خلايا متصلة ببعض بتتكتب من أول خلية لآخر خلية وبينهم نقطتين (:).', example: 'A2:D10' },
  { id: 'g6', termEn: 'Spill Range (#)', termAr: 'نطاق التدفق الديناميكي', explanation: 'في Excel 365، المعادلة اللي بترجع أكتر من قيمة بتفرش نتايجها في الخلايا اللي تحتها تلقائي.', example: '=UNIQUE(B2:B9) وبتشار ليها بـ A1#' },
  { id: 'g7', termEn: 'Volatile Function', termAr: 'دالة متقلبة (تتحدث باستمرار)', explanation: 'دالة بتعيد حساب نفسها كل ما تعمل أي تعديل في الشيت حتى لو ملهاش علاقة بيها، فكترتها بتبطّأ الملفات الكبيرة.', example: 'OFFSET, INDIRECT, TODAY, NOW' },
  { id: 'g8', termEn: 'Wildcard (* , ?)', termAr: 'علامات البحث الذكية', explanation: 'النجمة * معناها أي عدد حروف، وعلامة الاستفهام ? معناها حرف واحد فقط.', example: '"*أحمد*" بيجيب أي اسم جواه أحمد' },
  { id: 'g9', termEn: 'Nested Formula', termAr: 'معادلة مركبة / متداخلة', explanation: 'إنك تحط معادلة جوه معادلة تانية عشان تحل مشكلة أعقد في خطوة واحدة.', example: '=IFERROR(INDEX(D2:D9,XMATCH("أحمد",A2:A9,0,-1)),0)' },
  { id: 'g10', termEn: 'Criteria Range', termAr: 'نطاق الشروط (في D-Functions)', explanation: 'جدول صغير مستقل بتكتب فيه العناوين وتحتها الشروط: نفس الصف = AND، صف جديد = OR.', example: 'F1:G2 مع DSUM وDCOUNT' },
];

export const ERROR_GUIDE_ITEMS: ErrorGuideItem[] = [
  {
    code: '#N/A',
    title: 'القيمة مش موجودة (Not Available)',
    meaning: 'معادلة البحث (زي VLOOKUP أو MATCH أو XMATCH) دورت على القيمة وملقتهاش خالص.',
    commonCauses: ['كلمة فيها مسافة زيادة في الأول أو الآخر', 'رقم متخزن كنص في جدول وكرقم في التاني', 'الاسم مختلف في الهمزة أو التاء المربوطة (أحمد/احمد)'],
    fixes: ['استخدم TRIM لتنظيف المسافات', 'وحّد نوع البيانات (VALUE أو Text to Columns)', 'غلف المعادلة بـ IFNA عشان تطلع رسالة شيك'],
    preventionTip: 'استخدم قوائم منسدلة (Data Validation) عشان تمنع الغلطات الإملائية من الأول.',
  },
  {
    code: '#DIV/0!',
    title: 'القسمة على صفر!',
    meaning: 'المعادلة بتحاول تقسم رقم على صفر (0) أو على خلية فاضية.',
    commonCauses: ['المقام فيه صفر فعلي', 'الخلية اللي بتقسم عليها لسه متسجلش فيها رقم', 'AVERAGEIF لقت صفر صفوف مطابقة'],
    fixes: ['غلف المعادلة بـ =IFERROR(A2/B2, 0)', 'أو افحص الأول: =IF(B2=0, 0, A2/B2)'],
    preventionTip: 'دايماً احمي أي معادلة نسبة أو معدل نمو بـ IFERROR.',
  },
  {
    code: '#VALUE!',
    title: 'نوع بيانات غلط!',
    meaning: 'المعادلة خدت نص مكان رقم، أو نطاقات أطوالها مش متساوية، أو تاريخ مكتوب غلط.',
    commonCauses: ['جمع أو ضرب خلية فيها كلمة مع رقم', 'في SUMIFS/COUNTIFS عمود أطول من التاني', 'تاريخ متخزن بصيغة غلط'],
    fixes: ['راجع الخلايا بـ ISNUMBER وISTEXT', 'وحّد بداية ونهاية كل النطاقات', 'استخدم SUM بدل علامة + لو في خلايا نصية'],
    preventionTip: 'راجع تنسيق الأعمدة أول ما تستورد ملف CSV أو PDF.',
  },
  {
    code: '#NAME?',
    title: 'إكسل مش فاهم الاسم ده!',
    meaning: 'غالباً اسم الدالة مكتوب غلط أو كاتب نص من غير علامتين تنصيص " ".',
    commonCauses: ['غلط إملائي زي VLOKUP بدل VLOOKUP', 'نسخة إكسل قديمة ومفيهاش XMATCH أو FILTER', 'نص مكتوب مباشرة بدون ""'],
    fixes: ['استخدم الإكمال التلقائي وإنت بتكتب الدالة', 'تأكد إن نسختك بتدعم الدالة', 'حط أي نص بين علامتين تنصيص إنجليزي " "'],
    preventionTip: 'متكتبش علامات تنصيص عربية أو ذكية “ ” — استخدم " " فقط.',
  },
  {
    code: '#REF!',
    title: 'مرجع خلية مكسور أو مش موجود!',
    meaning: 'الخلية أو العمود اللي المعادلة بتشاور عليه اتمسح، أو رقم العمود في VLOOKUP أكبر من حجم الجدول.',
    commonCauses: ['مسح عمود أو صف كانت المعادلة معتمدة عليه', 'col_index_num في VLOOKUP أكبر من عدد الأعمدة', 'OFFSET خرج بره حدود الشيت'],
    fixes: ['اعمل Ctrl+Z فوراً لو لسه ماسح الصف', 'راجع رقم العمود في VLOOKUP وراجع حدود الجدول'],
    preventionTip: 'استخدم INDEX + MATCH بدل VLOOKUP لأنها مبتبوظش لما تضيف أو تمسح أعمدة.',
  },
  {
    code: '#SPILL!',
    title: 'المصفوفة الديناميكية مخنوقة!',
    meaning: 'معادلة زي FILTER أو SORT أو UNIQUE عايزة تفرش نتايجها لتحت لكن في خلايا مليانة في طريقها.',
    commonCauses: ['خلية مكتوب فيها نص أو مسافة في مسار النتيجة', 'المعادلة محطوطة جوه Excel Table (Ctrl+T)'],
    fixes: ['دوس على العلامة الصفرا وامسح الخلايا اللي في السكة', 'طلع المعادلة بره جدول Ctrl+T'],
    preventionTip: 'سيب مساحة فاضية تحت وعلى جنب معادلات المصفوفات الديناميكية.',
  },
  {
    code: '#NUM!',
    title: 'رقم غير صالح للحساب!',
    meaning: 'الرقم اللي دخلته غير منطقي رياضياً للدالة.',
    commonCauses: ['جذر تربيعي لرقم سالب SQRT(-5)', 'تاريخ البداية أكبر من النهاية في DATEDIF', 'أكتر من صف مطابق في DGET'],
    fixes: ['تأكد إن الأرقام موجبة ومنطقية', 'في DATEDIF حط التاريخ الأقدم الأول'],
    preventionTip: 'راجع شروط الإدخال قبل ما تعتمد النتيجة.',
  },
];

export const SHORTCUTS_LIST: ShortcutItem[] = [
  { keys: 'Alt + =', action: 'الجمع التلقائي AutoSum في ثانية', category: 'معادلات', tip: 'بيحدد الأرقام اللي فوقك أو جنبك ويجمعها فوراً.' },
  { keys: 'F4', action: 'تثبيت مرجع الخلية بـ $ (A1 → $A$1)', category: 'معادلات', tip: 'كل ضغطة بتبدّل بين تثبيت الكل، الصف، العمود، أو إزالة التثبيت.' },
  { keys: 'Ctrl + `', action: 'إظهار أو إخفاء كل المعادلات في الشيت', category: 'معادلات' },
  { keys: 'F2', action: 'تعديل الخلية أو المعادلة وإبراز الخلايا المرجعية', category: 'تحرير' },
  { keys: 'Ctrl + Shift + L', action: 'تشغيل أو قفل الفلتر (AutoFilter)', category: 'بيانات' },
  { keys: 'Ctrl + T', action: 'تحويل الجدول العادي لـ Excel Table رسمي', category: 'بيانات' },
  { keys: 'Ctrl + ;', action: 'كتابة تاريخ النهاردة ثابت (ميتغيرش بكرة)', category: 'تواريخ' },
  { keys: 'Ctrl + Shift + ;', action: 'كتابة الوقت الحالي ثابت', category: 'تواريخ' },
  { keys: 'Ctrl + Arrow', action: 'القفز لآخر خلية مكتوب فيها في أي اتجاه', category: 'تنقل' },
  { keys: 'Ctrl + Shift + Arrow', action: 'تحديد العمود أو الصف بالكامل لحد آخر بيانات', category: 'تحديد' },
  { keys: 'Ctrl + E', action: 'الملء السريع السحري (Flash Fill)', category: 'بيانات', tip: 'بيفصل الأسماء أو الأكواد لوحده من غير معادلات!' },
  { keys: 'Ctrl + 1', action: 'فتح نافذة تنسيق الخلايا (Format Cells)', category: 'تنسيق' },
  { keys: 'Alt + Enter', action: 'النزول لسطر جديد جوه نفس الخلية', category: 'تحرير' },
  { keys: 'Ctrl + Space', action: 'تحديد العمود كله', category: 'تحديد' },
  { keys: 'Shift + Space', action: 'تحديد الصف كله', category: 'تحديد' },
  { keys: 'Ctrl + D', action: 'نسخ المعادلة من الخلية اللي فوق لتحت', category: 'تحرير' },
];

export const TEMPLATES_LIST: TemplateItem[] = [
  {
    id: 'tpl-sales',
    title: 'قالب تقرير مبيعات شهري جاهز بالمعادلات',
    description: 'تقدر تحمّله Excel فوراً وفيه توزيع الموظفين والفروع والمبيعات.',
    domain: 'مبيعات',
    formulasUsed: ['SUMIFS', 'COUNTIFS', 'AVERAGEIFS', 'MAXIFS', 'LARGE'],
    rows: [
      ['الموظف', 'الفرع', 'القسم', 'المبيعات', 'العمولة (5%)'],
      ['أحمد علي', 'القاهرة', 'إلكترونيات', 25000, '=D2*0.05'],
      ['سارة محمود', 'الجيزة', 'موبايلات', 34000, '=D3*0.05'],
      ['كريم سامي', 'القاهرة', 'موبايلات', 19500, '=D4*0.05'],
      ['منى حسن', 'إسكندرية', 'أجهزة', 28000, '=D5*0.05'],
      ['الإجمالي', '', '', '=SUM(D2:D5)', '=SUM(E2:E5)'],
    ],
  },
  {
    id: 'tpl-hr',
    title: 'قالب شؤون موظفين ومدة خدمة ومرتبات',
    description: 'لحساب صافي المرتب ومدة الخدمة والتقييمات التلقائية.',
    domain: 'موارد بشرية',
    formulasUsed: ['DATEDIF', 'IF', 'IFS', 'NETWORKDAYS.INTL', 'AVERAGEIF'],
    rows: [
      ['اسم الموظف', 'القسم', 'تاريخ التعيين', 'المرتب', 'الحافز', 'الصافي'],
      ['محمد طارق', 'الحسابات', '2020-03-15', 14000, 2500, '=D2+E2'],
      ['نور الدين', 'التقنية', '2022-07-01', 24000, 4000, '=D3+E3'],
      ['هدى إبراهيم', 'الموارد البشرية', '2019-01-10', 16500, 2000, '=D4+E4'],
    ],
  },
  {
    id: 'tpl-inventory',
    title: 'قالب جرد مخازن وتنبيه نواقص تلقائي',
    description: 'يكتشفلك الأصناف اللي قربت تخلص ويحسب قيمة البضاعة.',
    domain: 'مخازن',
    formulasUsed: ['IF', 'COUNTIF', 'SUMPRODUCT', 'VLOOKUP', 'MINIFS'],
    rows: [
      ['الكود', 'اسم الصنف', 'الكمية', 'سعر الوحدة', 'القيمة', 'الحالة'],
      ['PRD-101', 'لابتوب ديل', 14, 28500, '=C2*D2', '=IF(C2<=5,"اطلب الآن","متاح")'],
      ['PRD-102', 'شاشة 27 بوصة', 4, 7200, '=C3*D3', '=IF(C3<=5,"اطلب الآن","متاح")'],
      ['PRD-103', 'كيبورد ميكانيكال', 35, 1350, '=C4*D4', '=IF(C4<=5,"اطلب الآن","متاح")'],
    ],
  },
  {
    id: 'tpl-loan',
    title: 'قالب حاسبة القروض والأقساط البنكية',
    description: 'احسب القسط الشهري وإجمالي الفائدة قبل أي قرض أو تقسيط.',
    domain: 'بنوك وتمويل',
    formulasUsed: ['PMT', 'PV', 'FV', 'ROUND'],
    rows: [
      ['البند', 'القيمة'],
      ['مبلغ القرض', 200000],
      ['الفائدة السنوية', 0.18],
      ['عدد الشهور', 36],
      ['القسط الشهري', '=ROUND(PMT(B3/12,B4,B2),2)'],
    ],
  },
];

export const QUIZ_QUESTIONS: QuizQuestion[] = [
  {
    id: 'q1',
    question: 'عايز تجمع مبيعات فرع "القاهرة" في قسم "موبايلات" مع بعض. أنهي معادلة أنسب؟',
    options: ['SUMIF', 'SUMIFS', 'COUNTIFS', 'VLOOKUP'],
    correctIndex: 1,
    explanation: 'SUMIFS بتدعم أكتر من شرط مع بعض (الفرع + القسم)، أما SUMIF لشرط واحد فقط.',
    level: 'beginner',
    categoryId: 'conditional',
  },
  {
    id: 'q2',
    question: 'في مصر الويك إند جمعة وسبت. أنهي معادلة وكود تحسب أيام العمل صح؟',
    options: ['NETWORKDAYS فقط', 'NETWORKDAYS.INTL بكود 7', 'DAYS', 'WEEKNUM'],
    correctIndex: 1,
    explanation: 'كود 7 جوه NETWORKDAYS.INTL بيستبعد الجمعة والسبت تلقائي، عكس NETWORKDAYS العادية اللي بتستبعد السبت والأحد.',
    level: 'intermediate',
    categoryId: 'datetime',
  },
  {
    id: 'q3',
    question: 'أنهي دالة بتعالج خطأ #N/A فقط وتسيب باقي الأخطاء تبان عشان تكتشفها؟',
    options: ['IFERROR', 'ISERR', 'IFNA', 'NOT'],
    correctIndex: 2,
    explanation: 'IFNA معمولة مخصوص لمعادلات البحث عشان تخفي #N/A بس ومبتبلعش #REF! أو #DIV/0!.',
    level: 'intermediate',
    categoryId: 'logical',
  },
  {
    id: 'q4',
    question: 'في XMATCH، إيه القيمة اللي بنحطها في search_mode عشان ندور من الآخر للأول (آخر ظهور)؟',
    options: ['0', '1', '-1', '2'],
    correctIndex: 2,
    explanation: 'الرقم -1 في المعامل الرابع search_mode بيخلي XMATCH تبدأ تدور من تحت لفوق!',
    level: 'advanced',
    categoryId: 'lookup',
  },
  {
    id: 'q5',
    question: 'ليه SUM تحت جدول معمول له Filter مش بتتغير؟ وإيه البديل الصح؟',
    options: ['نستخدم ROUND', 'نستخدم SUBTOTAL(9, ...)', 'نستخدم LEN', 'نستخدم DGET'],
    correctIndex: 1,
    explanation: 'SUBTOTAL بتجمع الصفوف الظاهرة فقط بعد الفلترة وبتتحدث تلقائي.',
    level: 'intermediate',
    categoryId: 'stats',
  },
  {
    id: 'q6',
    question: 'إيه الفرق الأساسي بين DCOUNT و DCOUNTA؟',
    options: [
      'مفيش فرق خالص',
      'DCOUNT بتعد الأرقام بس، وDCOUNTA بتعد أي خلية غير فاضية',
      'DCOUNTA للأرقام بس',
      'DCOUNT بتشتغل في 365 فقط',
    ],
    correctIndex: 1,
    explanation: 'لو بتعد عمود أسماء (نصوص) استخدم DCOUNTA لأن DCOUNT هترجعلك صفر!',
    level: 'advanced',
    categoryId: 'database',
  },
  {
    id: 'q7',
    question: 'عايز تحسب عدد أيام شهر فبراير أو أي شهر تلقائي من تاريخ في خلية A1. أنهي تركيبة صح؟',
    options: ['=DAY(EOMONTH(A1,0))', '=MONTH(A1)', '=DAYS360(A1,A1)', '=EDATE(A1,1)'],
    correctIndex: 0,
    explanation: 'EOMONTH(A1,0) بتجيب آخر يوم في الشهر، وبعدها DAY بتطلع رقمه (28 أو 29 أو 30 أو 31).',
    level: 'advanced',
    categoryId: 'datetime',
  },
  {
    id: 'q8',
    question: 'لو بتشتغل بـ FILTER وظهرلك خطأ #SPILL!، ده سببه إيه؟',
    options: ['اسم الدالة غلط', 'في خلايا مكتوب فيها حاجة في مسار نزول النتايج', 'القسمة على صفر', 'التاريخ غلط'],
    correctIndex: 1,
    explanation: 'FILTER بترجع جدول كامل فمحتاجة خلايا فاضية تنزل فيها من غير عائق.',
    level: 'advanced',
    categoryId: 'dynamic',
  },
];

export const DAILY_CHALLENGES: DailyChallenge[] = [
  {
    id: 'ch-1',
    title: 'تحدي المندوب الذهبي',
    story: 'عندك جدول مبيعات فيه المندوبين والفروع وقيمة المبيعات. المدير عايز يعرف إجمالي مبيعات القاهرة اللي فوق 15000 جنيه بمعادلة واحدة!',
    table: [
      ['المندوب', 'الفرع', 'المبيعات'],
      ['أحمد', 'القاهرة', 12000],
      ['سارة', 'القاهرة', 22000],
      ['منى', 'الجيزة', 30000],
      ['كريم', 'القاهرة', 18000],
    ],
    goal: 'اكتب معادلة تحسب 40000 (مجموع صفقات القاهرة > 15000).',
    expectedFormulaSample: '=SUMIFS(C2:C5,B2:B5,"القاهرة",C2:C5,">15000")',
    expectedValue: '40000',
    hint: 'استخدم SUMIFS وحط عمود المبيعات C2:C5 مرتين: مرة للجمع ومرة للشرط >15000.',
    difficulty: 'intermediate',
  },
  {
    id: 'ch-2',
    title: 'تحدي آخر ظهور للموظف',
    story: 'أحمد اتسجل أكتر من مرة في شيت المبيعات. عايزين نجيب آخر رقم مبيعات سجله أحمد من تحت لفوق!',
    table: [
      ['الموظف', 'الشهر', 'المبيعات'],
      ['أحمد', 'يناير', 11000],
      ['سارة', 'فبراير', 15000],
      ['أحمد', 'مارس', 27500],
      ['منى', 'مارس', 9000],
    ],
    goal: 'استخدم INDEX مع XMATCH (search_mode = -1) عشان ترجع 27500.',
    expectedFormulaSample: '=INDEX(C2:C5,XMATCH("أحمد",A2:A5,0,-1))',
    expectedValue: '27500',
    hint: 'في XMATCH حط آخر معامل -1 عشان تدور من الآخر للأول.',
    difficulty: 'advanced',
  },
  {
    id: 'ch-3',
    title: 'تحدي إخفاء رقم الموبايل',
    story: 'سياسة الخصوصية بتمنع عرض رقم الموبايل كامل في التقرير. عايزين نخفي 5 أرقام من النص بنجوم!',
    table: [
      ['العميل', 'الموبايل'],
      ['ياسر حسن', '01012345678'],
    ],
    goal: 'حوّل 01012345678 إلى 010*****678.',
    expectedFormulaSample: '=REPLACE(B2,4,5,"*****")',
    expectedValue: '010*****678',
    hint: 'دالة REPLACE بتبدأ من الحرف 4 وتبدل 5 حروف بـ "*****".',
    difficulty: 'beginner',
  },
];

export interface NestedBreakdown {
  id: string;
  title: string;
  level: 'متوسط' | 'متقدم' | 'محترف';
  formula: string;
  goal: string;
  layers: { step: string; snippet: string; explanation: string }[];
  resultSample: string;
}

export const NESTED_BREAKDOWNS: NestedBreakdown[] = [
  {
    id: 'nb-1',
    title: 'جلب آخر سعر لمنتج مع حماية من الأخطاء',
    level: 'محترف',
    formula: '=IFNA(INDEX(D2:D9,XMATCH("سارة محمود",A2:A9,0,-1)),"غير مسجل")',
    goal: 'تجيب آخر قيمة مبيعات لموظف حتى لو اسمه متكرر، ومن غير ما يظهر #N/A لو الاسم مش موجود.',
    layers: [
      { step: '1. الطبقة الداخلية', snippet: 'XMATCH("سارة محمود",A2:A9,0,-1)', explanation: 'بتدور من تحت لفوق (-1) وترجعلك رقم آخر صف ظهرت فيه سارة.' },
      { step: '2. الطبقة الوسطى', snippet: 'INDEX(D2:D9, ...)', explanation: 'بتاخد رقم الصف وتدخل تجيب المبيعات المقابلة من عمود D.' },
      { step: '3. الطبقة الخارجية (الحماية)', snippet: 'IFNA(..., "غير مسجل")', explanation: 'لو سارة مش موجودة خالص، بدل #N/A تكتب "غير مسجل" بأمان.' },
    ],
    resultSample: '14000',
  },
  {
    id: 'nb-2',
    title: 'البحث عن كلمة جوه ملاحظات وإرجاع حالة عربية',
    level: 'متوسط',
    formula: '=IF(ISNUMBER(SEARCH("VIP",E2)),"عميل مميز","عميل عادي")',
    goal: 'تحويل ملاحظة نصية مفتوحة لحالة واضحة (عميل مميز / عادي) بدون حساسية لحالة الحروف.',
    layers: [
      { step: '1. البحث غير الحساس', snippet: 'SEARCH("VIP",E2)', explanation: 'لو لقت الكلمة بترجع رقم مكانها (مثلاً 6)، ولو ملقتهاش بترجع #VALUE!.' },
      { step: '2. تحويل النتيجة لصح/غلط', snippet: 'ISNUMBER(...)', explanation: 'الرقم يتحول TRUE وخطأ #VALUE! يتحول FALSE تلقائي!' },
      { step: '3. القرار النهائي', snippet: 'IF(..., "عميل مميز", "عميل عادي")', explanation: 'تطلع نص عربي شيك للتقرير.' },
    ],
    resultSample: 'عميل مميز',
  },
  {
    id: 'nb-3',
    title: 'عد الفروع أو العملاء الفريدين في معادلة واحدة',
    level: 'متوسط',
    formula: '=COUNTA(UNIQUE(B2:B9))',
    goal: 'معرفة كام فرع مختلف عندك بدون تكرار وبدون إنشاء جدول مساعد.',
    layers: [
      { step: '1. إزالة التكرار', snippet: 'UNIQUE(B2:B9)', explanation: 'بتطلع قائمة بكل فرع مرة واحدة فقط في الذاكرة.' },
      { step: '2. العد النهائي', snippet: 'COUNTA(...)', explanation: 'بتعد عدد العناصر اللي طلعت من UNIQUE.' },
    ],
    resultSample: '4',
  },
  {
    id: 'nb-4',
    title: 'معرفة عدد أيام أي شهر ديناميكياً',
    level: 'متقدم',
    formula: '=DAY(EOMONTH("2026-02-10",0))',
    goal: 'يطلعلك 28 في السنة العادية و29 في الكبيسة و30 أو 31 لباقي الشهور تلقائي.',
    layers: [
      { step: '1. هات آخر يوم في الشهر', snippet: 'EOMONTH("2026-02-10",0)', explanation: 'بتوديك مباشرة لتاريخ 2026-02-28.' },
      { step: '2. اسحب رقم اليوم', snippet: 'DAY(...)', explanation: 'بتطلعلك الرقم 28 فقط!' },
    ],
    resultSample: '28',
  },
];
