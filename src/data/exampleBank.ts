import type { CellPrimitive, DifficultyLevel, ExcelFormula, FormulaExample } from '../types/academy';
import { evaluateFormula } from '../engine/formulaEngine';

interface DomainBlueprint {
  domain: string;
  entityCol: string;
  groupCol: string;
  valCol: string;
  entities: [string, string, string, string];
  groups: [string, string];
  vals: [number, number, number, number];
  dates: [string, string, string, string];
  codes: [string, string, string, string];
}

const DOMAIN_BLUEPRINTS: DomainBlueprint[] = [
  { domain: 'مبيعات', entityCol: 'المندوب', groupCol: 'الفرع', valCol: 'المبيعات', entities: ['أحمد حسن', 'منى علي', 'كريم طارق', 'سارة خالد'], groups: ['القاهرة', 'الجيزة'], vals: [14500, 22800, 19200, 11400], dates: ['2026-01-05', '2026-01-19', '2026-02-11', '2026-03-02'], codes: ['SL-CAI-101', 'SL-GIZ-102', 'SL-CAI-103', 'SL-ALX-104'] },
  { domain: 'موارد بشرية', entityCol: 'الموظف', groupCol: 'القسم', valCol: 'المرتب', entities: ['محمد عادل', 'هدى سمير', 'عمر شريف', 'نور محمود'], groups: ['التقنية', 'الحسابات'], vals: [18500, 13200, 24000, 15800], dates: ['2021-04-01', '2022-08-15', '2020-02-10', '2023-11-20'], codes: ['HR-ENG-201', 'HR-FIN-202', 'HR-ENG-203', 'HR-MKT-204'] },
  { domain: 'مخازن', entityCol: 'الصنف', groupCol: 'الفئة', valCol: 'الكمية', entities: ['كيبورد', 'ماوس', 'شاشة', 'راوتر'], groups: ['إكسسوارات', 'أجهزة'], vals: [42, 85, 14, 27], dates: ['2026-02-01', '2026-02-14', '2026-03-05', '2026-03-18'], codes: ['WH-ACC-301', 'WH-ACC-302', 'WH-DEV-303', 'WH-NET-304'] },
  { domain: 'بنوك وتمويل', entityCol: 'العميل', groupCol: 'نوع الحساب', valCol: 'الرصيد', entities: ['طارق فوزي', 'دينا جمال', 'ياسر نبيل', 'ريم أشرف'], groups: ['توفير', 'جاري'], vals: [95000, 48000, 142000, 67500], dates: ['2025-06-12', '2025-09-20', '2026-01-08', '2026-03-15'], codes: ['BK-SAV-401', 'BK-CUR-402', 'BK-SAV-403', 'BK-VIP-404'] },
  { domain: 'عيادات طبية', entityCol: 'الطبيب', groupCol: 'التخصص', valCol: 'الكشوفات', entities: ['د. ماجد سالم', 'د. آية رشاد', 'د. حاتم فتحي', 'د. سلمى عمر'], groups: ['باطنة', 'أطفال'], vals: [110, 145, 92, 130], dates: ['2026-01-03', '2026-01-22', '2026-02-09', '2026-03-11'], codes: ['CL-INT-501', 'CL-PED-502', 'CL-INT-503', 'CL-DEN-504'] },
  { domain: 'مدارس وجامعات', entityCol: 'الطالب', groupCol: 'الفرقة', valCol: 'الدرجة', entities: ['يوسف أيمن', 'ملك مصطفى', 'زياد إيهاب', 'جنى وائل'], groups: ['الأولى', 'الثانية'], vals: [88, 96, 74, 91], dates: ['2026-01-12', '2026-01-25', '2026-02-18', '2026-03-07'], codes: ['ED-GR1-601', 'ED-GR2-602', 'ED-GR1-603', 'ED-GR3-604'] },
  { domain: 'شحن وتوصيل', entityCol: 'السائق', groupCol: 'المنطقة', valCol: 'الشحنات', entities: ['محمود سيد', 'إسلام رضا', 'مصطفى بدر', 'علي زكي'], groups: ['المعادي', 'مدينة نصر'], vals: [58, 74, 49, 66], dates: ['2026-02-03', '2026-02-17', '2026-03-01', '2026-03-22'], codes: ['SH-MAD-701', 'SH-NSR-702', 'SH-MAD-703', 'SH-ZML-704'] },
  { domain: 'تسويق رقمي', entityCol: 'الحملة', groupCol: 'المنصة', valCol: 'النقرات', entities: ['إعلان رمضان', 'عرض الصيف', 'خصم الجمعة', 'حملة التأسيس'], groups: ['فيسبوك', 'إنستجرام'], vals: [3400, 5120, 4680, 2890], dates: ['2026-01-10', '2026-02-05', '2026-02-28', '2026-03-19'], codes: ['MK-FB1-801', 'MK-IG1-802', 'MK-FB2-803', 'MK-TT1-804'] },
  { domain: 'مطاعم وكافيهات', entityCol: 'الطلب', groupCol: 'النوع', valCol: 'السعر', entities: ['كابتشينو', 'برجر دبل', 'تشيز كيك', 'عصير مانجو'], groups: ['مشروبات', 'مأكولات'], vals: [65, 195, 110, 75], dates: ['2026-03-01', '2026-03-02', '2026-03-03', '2026-03-04'], codes: ['RT-DRK-901', 'RT-FOD-902', 'RT-DST-903', 'RT-DRK-904'] },
  { domain: 'عقارات', entityCol: 'الوحدة', groupCol: 'الحي', valCol: 'السعر', entities: ['شقة 140م', 'فيلا مستقلة', 'مكتب إداري', 'محل تجاري'], groups: ['التجمع', 'زايد'], vals: [4200000, 12500000, 3800000, 6100000], dates: ['2025-11-10', '2026-01-15', '2026-02-12', '2026-03-20'], codes: ['RE-TAG-111', 'RE-ZYD-112', 'RE-TAG-113', 'RE-OCT-114'] },
  { domain: 'مصانع وإنتاج', entityCol: 'خط الإنتاج', groupCol: 'الوردية', valCol: 'الوحدات', entities: ['خط 1', 'خط 2', 'خط 3', 'خط 4'], groups: ['صباحي', 'مسائي'], vals: [1250, 1480, 990, 1360], dates: ['2026-01-08', '2026-01-18', '2026-02-07', '2026-02-27'], codes: ['MF-LN1-211', 'MF-LN2-212', 'MF-LN1-213', 'MF-LN3-214'] },
  { domain: 'متاجر إلكترونية', entityCol: 'المنتج', groupCol: 'الوسيلة', valCol: 'الطلب', entities: ['ساعة ذكية', 'باور بانك', 'سماعة أذن', 'حقيبة لاب'], groups: ['دفع إلكتروني', 'عند الاستلام'], vals: [1850, 720, 1150, 940], dates: ['2026-01-14', '2026-02-04', '2026-02-21', '2026-03-14'], codes: ['EC-ELC-311', 'EC-ACC-312', 'EC-AUD-313', 'EC-BAG-314'] },
  { domain: 'سياحة وفنادق', entityCol: 'الغرفة', groupCol: 'الإطلالة', valCol: 'الليلة', entities: ['دبل قياسي', 'سويت عائلي', 'تريبل بلس', 'استوديو'], groups: ['بحر', 'حديقة'], vals: [2800, 6400, 3900, 2200], dates: ['2026-04-01', '2026-04-12', '2026-05-03', '2026-05-19'], codes: ['HT-SEA-411', 'HT-SEA-412', 'HT-GRD-413', 'HT-GRD-414'] },
  { domain: 'صيانة وتوكيلات', entityCol: 'العطل', groupCol: 'الأولوية', valCol: 'التكلفة', entities: ['تغيير شاشة', 'بطارية', 'سوفت وير', 'بوردة'], groups: ['عاجل', 'عادي'], vals: [3200, 1450, 600, 4800], dates: ['2026-01-09', '2026-01-27', '2026-02-15', '2026-03-08'], codes: ['SV-URG-511', 'SV-NRM-512', 'SV-NRM-513', 'SV-URG-514'] },
  { domain: 'صيدليات', entityCol: 'الدواء', groupCol: 'النوع', valCol: 'العبوات', entities: ['فيتامين د', 'مسكن عام', 'مضاد حيوي', 'كريم مرطب'], groups: ['أدوية', 'تجميل'], vals: [180, 310, 95, 140], dates: ['2026-01-06', '2026-02-02', '2026-02-23', '2026-03-16'], codes: ['PH-MED-611', 'PH-MED-612', 'PH-MED-613', 'PH-COS-614'] },
];

const LEVELS: DifficultyLevel[] = ['beginner', 'intermediate', 'advanced', 'pro'];

const LEVEL_MULTIPLIERS = [1, 1.25, 1.5, 2];

function buildDomainTable(bp: DomainBlueprint, variantIdx: number): CellPrimitive[][] {
  const mult = LEVEL_MULTIPLIERS[variantIdx % LEVEL_MULTIPLIERS.length];
  const scale = (n: number) => Math.round(n * mult);
  const yearShift = Math.floor(variantIdx / 15);
  const shiftDate = (d: string) => {
    const y = Number(d.slice(0, 4)) - yearShift;
    return `${y}${d.slice(4)}`;
  };
  return [
    [bp.entityCol, bp.groupCol, bp.valCol, 'التاريخ', 'الكود'],
    [bp.entities[0], bp.groups[0], scale(bp.vals[0]), shiftDate(bp.dates[0]), bp.codes[0]],
    [bp.entities[1], bp.groups[1], scale(bp.vals[1]), shiftDate(bp.dates[1]), bp.codes[1]],
    [bp.entities[2], bp.groups[0], scale(bp.vals[2]), shiftDate(bp.dates[2]), bp.codes[2]],
    [bp.entities[3], bp.groups[1], scale(bp.vals[3]), shiftDate(bp.dates[3]), bp.codes[3]],
  ];
}

function buildScenarioForFormula(
  formulaName: string,
  bp: DomainBlueprint,
  table: CellPrimitive[][],
  idx: number
): { title: string; formula: string; explanation: string; steps: string[]; inlineTable?: CellPrimitive[][] } {
  const lvl = idx % 4;
  const targetEntity = bp.entities[idx % 4];
  const targetGroup = bp.groups[idx % 2];
  const targetVal = Number(table[1 + (idx % 4)][2]);
  const threshold = Math.round(targetVal * 0.85);
  const startDate = String(table[1][3]);
  const endDate = String(table[4][3]);
  const sampleCode = String(table[1 + (idx % 4)][4]);

  switch (formulaName) {
    case 'XMATCH':
      return {
        title: lvl === 2 ? `اعرف آخر موقع لـ "${targetEntity}" في جدول ${bp.domain}` : `اعرف ترتيب "${targetEntity}" جوه بيانات ${bp.domain}`,
        formula: lvl === 2 ? `=XMATCH("${targetEntity}",A2:A5,0,-1)` : lvl === 3 ? `=INDEX(C2:C5,XMATCH("${targetEntity}",A2:A5,0))` : `=XMATCH("${targetEntity}",A2:A5)`,
        explanation: lvl === 3 ? `بنستخدم XMATCH مع INDEX لسحب قيمة ${bp.valCol} المقابلة لـ ${targetEntity}.` : `بتحددلك صف "${targetEntity}" داخل عمود ${bp.entityCol} فوراً.`,
        steps: [`دور على "${targetEntity}" جوه A2:A5.`, 'حدد نوع التطابق (0 تام) واتجاه البحث.'],
      };
    case 'INDEX':
      return {
        title: `استرجع ${bp.valCol} لصف ${1 + (idx % 4)} في شيت ${bp.domain}`,
        formula: lvl === 3 ? `=INDEX(C2:C5,MATCH("${targetEntity}",A2:A5,0))` : `=INDEX(A2:C5,${1 + (idx % 4)},3)`,
        explanation: `بتجيبلك قيمة ${bp.valCol} بدقة من التقاطع المحدد في قطاع ${bp.domain}.`,
        steps: ['حدد الجدول A2:C5.', 'حدد رقم الصف والعمود أو ادمجها مع MATCH.'],
      };
    case 'MATCH':
      return {
        title: lvl === 1 ? `حدد رقم عمود "${bp.valCol}" في تقرير ${bp.domain}` : `اعرف ترتيب "${targetEntity}" في عمود ${bp.entityCol}`,
        formula: lvl === 1 ? `=MATCH("${bp.valCol}",A1:E1,0)` : `=MATCH("${targetEntity}",A2:A5,0)`,
        explanation: 'مفيدة جداً عشان تربطها مع INDEX وتعمل بحث ديناميكي.',
        steps: ['اكتب القيمة المطلوبة.', 'اختار العمود أو الصف وحط 0 للتطابق التام.'],
      };
    case 'VLOOKUP':
      return {
        title: lvl === 2 ? `ابحث عن "${targetEntity}" مع حماية الخطأ في ${bp.domain}` : `هات ${bp.valCol} الخاص بـ "${targetEntity}"`,
        formula: lvl === 2 ? `=IFERROR(VLOOKUP("${targetEntity}",A2:C5,3,FALSE),"غير موجود")` : `=VLOOKUP("${targetEntity}",A2:C5,3,FALSE)`,
        explanation: `بترجعلك ${bp.valCol} المرتبطة مباشرة بـ "${targetEntity}" من أول عمود.`,
        steps: [`دور على "${targetEntity}" في A2:C5.`, 'اسحب العمود رقم 3 بتطابق تام FALSE.'],
      };
    case 'HLOOKUP':
      return {
        title: `هات قيمة الصف التاني لعمود "${bp.valCol}" أفقياً (${bp.domain})`,
        formula: `=HLOOKUP("${bp.valCol}",A1:E5,${2 + (idx % 4)},FALSE)`,
        explanation: 'بتقرأ عنوان العمود من فوق وتنزل أفقياً تجيبلك القيمة من الصف المحدد.',
        steps: ['ابحث عن العنوان في الصف الأول A1:E1.', 'انزل لرقم الصف المطلوب داخل الجدول.'],
      };
    case 'LOOKUP':
      return {
        title: `هات أقرب شريحة من ${bp.valCol} في ${bp.domain}`,
        formula: `=LOOKUP(${threshold},C2:C5,A2:A5)`,
        explanation: 'مفيدة لما يكون العمود مترتب كشرائح أسعار أو عمولات.',
        steps: ['مرر القيمة المطلوبة.', 'اختار نطاق البحث ونطاق النتيجة.'],
      };
    case 'OFFSET':
      return {
        title: lvl >= 2 ? `اجمع أول ${2 + (idx % 2)} قيم من ${bp.valCol} ديناميكياً (${bp.domain})` : `تحرك من A1 واجلب ${bp.valCol} رقم ${1 + (idx % 4)}`,
        formula: lvl >= 2 ? `=SUM(OFFSET(C1,1,0,${2 + (idx % 2)},1))` : `=OFFSET(A1,${1 + (idx % 4)},2)`,
        explanation: 'بتنشئ مرجع متحرك مفيد في الملخصات والرسوم البيانية.',
        steps: ['ابدأ من الخلية المرجعية.', 'حدد عدد الصفوف والأعمدة للإزاحة.'],
      };
    case 'INDIRECT':
      return {
        title: lvl >= 2 ? `اجمع عمود ${bp.valCol} بالمرجع النصي الثابت (${bp.domain})` : `اقرأ خلية ${bp.valCol} من العنوان النصي "C${2 + (idx % 4)}"`,
        formula: lvl >= 2 ? `=SUM(INDIRECT("C2:C5"))` : `=INDIRECT("C${2 + (idx % 4)}")`,
        explanation: 'المرجع النصي مبيتغيرش حتى لو مسحت أو نقلت صفوف في الشيت.',
        steps: ['اكتب عنوان الخلية أو النطاق كنص بين علامتين تنصيص.'],
      };
    case 'HYPERLINK':
      return {
        title: `اعمل رابط شيك لتقرير ${bp.domain} (${targetEntity})`,
        formula: `=HYPERLINK("https://example.com/${sampleCode}","افتح ملف ${targetEntity}")`,
        explanation: 'بيعرض نص واضح بدل الرابط الطويل.',
        steps: ['حط عنوان الرابط ثم النص المعروض للمستخدم.'],
      };
    case 'FILTER':
      return {
        title: lvl >= 2 ? `فلتر ${bp.domain} لمجموعة "${targetGroup}" وأعلى من ${threshold}` : `اعرض كل صفوف "${targetGroup}" في ${bp.domain}`,
        formula: lvl >= 2 ? `=FILTER(A2:C5,(B2:B5="${targetGroup}")*(C2:C5>${threshold}),"مفيش نتائج")` : `=FILTER(A2:C5,B2:B5="${targetGroup}","مفيش نتائج")`,
        explanation: 'جدول النتائج بيتحدث أوتوماتيك مع أي تعديل في البيانات الأصلية.',
        steps: ['حدد الجدول A2:C5.', 'اكتب الشرط بين قوسين ورسالة احتياطية.'],
      };
    case 'SORT':
      return {
        title: `رتب جدول ${bp.domain} ${idx % 2 === 0 ? 'من الأعلى للأقل' : 'من الأقل للأعلى'} حسب ${bp.valCol}`,
        formula: `=SORT(A2:C5,3,${idx % 2 === 0 ? -1 : 1})`,
        explanation: 'نسخة مرتبة ديناميكياً من غير ما تبوّظ الجدول الأصلي.',
        steps: ['حدد الجدول.', 'اختار العمود 3 واتجاه الترتيب.'],
      };
    case 'SORTBY':
      return {
        title: `اعرض أسماء ${bp.entityCol} مرتبين حسب ${bp.valCol} (${bp.domain})`,
        formula: `=SORTBY(A2:A5,C2:C5,${idx % 2 === 0 ? -1 : 1})`,
        explanation: 'بترتب عمود بناءً على عمود تاني من غير ما تعرض العمود التاني!',
        steps: ['حدد عمود العرض A2:A5 ثم عمود الترتيب C2:C5.'],
      };
    case 'UNIQUE':
      return {
        title: lvl >= 2 ? `اعرف عدد ${bp.groupCol} الفريدة في ${bp.domain}` : `طلع قايمة ${bp.groupCol} بدون تكرار (${bp.domain})`,
        formula: lvl >= 2 ? `=COUNTA(UNIQUE(B2:B5))` : `=UNIQUE(B2:B5)`,
        explanation: 'بتشيل التكرار في لحظة بدون ما تعدّل الجدول الأصلي.',
        steps: ['حدد عمود التصنيف B2:B5.'],
      };
    case 'SEQUENCE':
      return {
        title: `ولّد ترقيم لفواتير ${bp.domain} يبدأ من ${(idx + 1) * 100}`,
        formula: `=SEQUENCE(${3 + (idx % 3)},1,${(idx + 1) * 100},${idx % 2 === 0 ? 1 : 5})`,
        explanation: 'توليد أرقام متسلسلة أوتوماتيك بدون سحب بالماوس.',
        steps: ['حدد عدد الصفوف والأعمدة والبداية والزيادة.'],
      };
    case 'CHOOSEROWS':
      return {
        title: `هات أول وآخر صف من تقرير ${bp.domain}`,
        formula: `=CHOOSEROWS(A2:C5,1,-1)`,
        explanation: 'السالب -1 دايماً بيسحبلك آخر صف مهما الجدول كبر.',
        steps: ['مرر الجدول وأرقام الصفوف (1 و-1).'],
      };
    case 'CHOOSECOLS':
      return {
        title: `اختصر تقرير ${bp.domain} لعرض ${bp.entityCol} و${bp.valCol} فقط`,
        formula: `=CHOOSECOLS(A2:E5,1,3)`,
        explanation: 'بتصمملك تقرير مخصص بعمودين فقط في سطر واحد.',
        steps: ['حدد الجدول A2:E5 ثم أرقام الأعمدة المطلوبة.'],
      };
    case 'IF':
      return {
        title: `قيّم أداء "${targetEntity}" في ${bp.domain} حسب هدف ${threshold}`,
        formula: `=IF(C${2 + (idx % 4)}>=${threshold},"حقق الهدف","محتاج تحسين")`,
        explanation: `بتقارن قيمة ${bp.valCol} مع الهدف وتطلع التقييم تلقائي.`,
        steps: ['حط الشرط المنطقي ثم النتيجة لو صح ولو غلط.'],
      };
    case 'IFS':
      return {
        title: `وزع شرائح تقييم ${bp.valCol} في ${bp.domain} بـ 3 مستويات`,
        formula: `=IFS(C${2 + (idx % 4)}>=${Math.round(threshold * 1.2)},"ممتاز",C${2 + (idx % 4)}>=${threshold},"جيد",TRUE,"مقبول")`,
        explanation: 'شروط مرتبة من الأكبر للأصغر مع TRUE في الآخر كقيمة افتراضية.',
        steps: ['اكتب كل شرط وقدامه نتيجته.'],
      };
    case 'AND':
      return {
        title: `تحقق إن السجل من "${targetGroup}" وقيمته >= ${threshold} (${bp.domain})`,
        formula: `=AND(B${2 + (idx % 4)}="${targetGroup}",C${2 + (idx % 4)}>=${threshold})`,
        explanation: 'ترجع TRUE فقط لو الشرطين اتحققوا معاً.',
        steps: ['ادمج الشرطين جوه AND.'],
      };
    case 'OR':
      return {
        title: `افحص لو السجل "${targetGroup}" أو أكبر من ${threshold} (${bp.domain})`,
        formula: `=OR(B${2 + (idx % 4)}="${targetGroup}",C${2 + (idx % 4)}>${threshold})`,
        explanation: 'يكفي شرط واحد يتحقق عشان ترجع TRUE.',
        steps: ['مرر الشرطين جوه OR.'],
      };
    case 'XOR':
      return {
        title: `تأكد إن شرط واحد بس من الاتنين اتحقق في ${bp.domain}`,
        formula: `=XOR(B${2 + (idx % 4)}="${targetGroup}",C${2 + (idx % 4)}>${threshold * 2})`,
        explanation: 'بترجع TRUE فقط لما شرط واحد يكون صح والتاني غلط.',
        steps: ['قارن بين شرطين متعارضين أو مستقلين.'],
      };
    case 'NOT':
      return {
        title: `تأكد إن ${bp.groupCol} مش "${targetGroup}" في ${bp.domain}`,
        formula: `=NOT(B${2 + (idx % 4)}="${targetGroup}")`,
        explanation: 'بتعكس النتيجة المنطقية فوراً.',
        steps: ['حط الشرط جوه NOT.'],
      };
    case 'IFERROR':
      return {
        title: `احمي حساب نسبة ${bp.valCol} في ${bp.domain} من القسمة على صفر`,
        formula: `=IFERROR(C${2 + (idx % 4)}/${idx % 3 === 0 ? 0 : threshold},0)`,
        explanation: 'لو حصل أي خطأ بتبدله بصفر من غير ما يظهر #DIV/0!.',
        steps: ['حط المعادلة الأساسية ثم البديل 0.'],
      };
    case 'IFNA':
      return {
        title: `ابحث في ${bp.domain} وعالج #N/A برسالة شيك`,
        formula: `=IFNA(VLOOKUP("${idx % 2 === 0 ? 'غير مسجل' : targetEntity}",A2:C5,3,FALSE),"مش موجود")`,
        explanation: 'بتحمي البحث من #N/A بس وتسيب الأخطاء التانية واضحة.',
        steps: ['غلف معادلة VLOOKUP جوه IFNA.'],
      };
    case 'SUMIF':
      return {
        title: `اجمع ${bp.valCol} لمجموعة "${targetGroup}" في ${bp.domain}`,
        formula: idx % 2 === 0 ? `=SUMIF(B2:B5,"${targetGroup}",C2:C5)` : `=SUMIF(C2:C5,">${threshold}")`,
        explanation: `بتجمعلك فقط الصفوف المطابقة للشرط في ${bp.domain}.`,
        steps: ['حدد نطاق الشرط، ثم الشرط، ثم نطاق الجمع.'],
      };
    case 'SUMIFS':
      return {
        title: `اجمع ${bp.valCol} لـ "${targetGroup}" والأكبر من ${threshold} (${bp.domain})`,
        formula: `=SUMIFS(C2:C5,B2:B5,"${targetGroup}",C2:C5,">${threshold}")`,
        explanation: 'بتطبق شرطين مع بعض في معادلة واحدة نظيفة.',
        steps: ['حط عمود الجمع الأول C2:C5 وبعدين أزواج الشروط.'],
      };
    case 'COUNTIF':
      return {
        title: `عد كام صف في ${bp.domain} يخص "${targetGroup}"`,
        formula: idx % 2 === 0 ? `=COUNTIF(B2:B5,"${targetGroup}")` : `=COUNTIF(C2:C5,">${threshold}")`,
        explanation: 'بتعدلك عدد السجلات المطابقة للشرط فوراً.',
        steps: ['حدد العمود ثم اكتب الشرط.'],
      };
    case 'COUNTIFS':
      return {
        title: `عد صفوف "${targetGroup}" اللي قيمتها فوق ${threshold} (${bp.domain})`,
        formula: `=COUNTIFS(B2:B5,"${targetGroup}",C2:C5,">${threshold}")`,
        explanation: 'أداة أساسية في تقارير الإحصاء متعدد الشروط.',
        steps: ['ضيف كل نطاق شرط وقدامه الشرط بتاعه.'],
      };
    case 'AVERAGEIF':
      return {
        title: `متوسط ${bp.valCol} لمجموعة "${targetGroup}" في ${bp.domain}`,
        formula: `=AVERAGEIF(B2:B5,"${targetGroup}",C2:C5)`,
        explanation: 'بتحسب المتوسط للمجموعة المطلوبة فقط.',
        steps: ['نطاق الشرط -> الشرط -> عمود الأرقام.'],
      };
    case 'AVERAGEIFS':
      return {
        title: `متوسط ${bp.valCol} لـ "${targetGroup}" بشرط أكبر من 0 (${bp.domain})`,
        formula: `=AVERAGEIFS(C2:C5,B2:B5,"${targetGroup}",C2:C5,">0")`,
        explanation: 'متوسط دقيق مع استبعاد الأصفار وتطبيق شروط متعددة.',
        steps: ['حط عمود المتوسط أولاً ثم الشروط.'],
      };
    case 'MAXIFS':
      return {
        title: `أعلى قيمة لـ ${bp.valCol} في "${targetGroup}" (${bp.domain})`,
        formula: `=MAXIFS(C2:C5,B2:B5,"${targetGroup}")`,
        explanation: 'بتطلعلك القمة جوه المجموعة المطلوبة بس.',
        steps: ['عمود الأرقام -> عمود الشرط -> الشرط.'],
      };
    case 'MINIFS':
      return {
        title: `أقل قيمة لـ ${bp.valCol} في "${targetGroup}" (${bp.domain})`,
        formula: `=MINIFS(C2:C5,B2:B5,"${targetGroup}")`,
        explanation: 'مفيدة لرصد أقل أداء أو أرخص قيمة جوه مجموعة.',
        steps: ['عمود الأرقام -> عمود الشرط -> الشرط.'],
      };
    case 'AGGREGATE':
      return {
        title: lvl >= 2 ? `هات تاني أعلى ${bp.valCol} في ${bp.domain} مع تجاهل الأخطاء` : `اجمع ${bp.valCol} في ${bp.domain} مع تجاهل الصفوف المخفية والأخطاء`,
        formula: lvl >= 2 ? `=AGGREGATE(14,6,C2:C5,2)` : `=AGGREGATE(9,7,C2:C5)`,
        explanation: 'مقاومة للأخطاء والفلتر في نفس الوقت.',
        steps: ['اختر رقم الدالة (9=SUM, 14=LARGE) وخيار التجاهل (6 أو 7).'],
      };
    case 'SUBTOTAL':
      return {
        title: `${idx % 2 === 0 ? 'مجموع' : 'متوسط'} ${bp.valCol} الظاهرة بعد الفلتر (${bp.domain})`,
        formula: `=SUBTOTAL(${idx % 2 === 0 ? 9 : 1},C2:C5)`,
        explanation: 'الرقم بيتحدث تلقائي لما تعمل Filter في الإكسل.',
        steps: ['9 للجمع، 1 للمتوسط، ثم النطاق.'],
      };
    case 'ROUND':
      return {
        title: `قرّب متوسط ${bp.valCol} في ${bp.domain} لأقرب ${idx % 2 === 0 ? 'خانتين عشريتين' : 'عشرة'}`,
        formula: `=ROUND(${(targetVal * 0.3718).toFixed(4)},${idx % 2 === 0 ? 2 : -1})`,
        explanation: 'بتغير القيمة الحقيقية داخل الخلية عشان تتفادى فروق الكسور.',
        steps: ['مرر الرقم وعدد الخانات العشرية.'],
      };
    case 'ROUNDUP':
      return {
        title: `قرّب عدد العبوات المطلوبة في ${bp.domain} لفوق دايماً`,
        formula: `=ROUNDUP(${(targetVal / 7).toFixed(3)},0)`,
        explanation: 'بتضمن إن أي كسر صغير يترفع للرقم الصحيح اللي بعده.',
        steps: ['ضع 0 لرفع الرقم لأقرب عدد صحيح أكبر.'],
      };
    case 'ROUNDDOWN':
      return {
        title: `قص الكسور من نسبة ${bp.valCol} في ${bp.domain}`,
        formula: `=ROUNDDOWN(${(targetVal / 6).toFixed(3)},${idx % 2 === 0 ? 0 : 1})`,
        explanation: 'بتشيل الكسر بدون رفع الرقم نهائياً.',
        steps: ['مرر الرقم ثم عدد الخانات المطلوبة.'],
      };
    case 'AVERAGE':
      return {
        title: `متوسط ${bp.valCol} الكلي في جدول ${bp.domain}`,
        formula: `=AVERAGE(C2:C5)`,
        explanation: 'مقياس سريع لمستوى الأداء العام.',
        steps: ['حدد عمود الأرقام C2:C5.'],
      };
    case 'AVERAGEA':
      return {
        title: `متوسط ${bp.valCol} في ${bp.domain} مع احتساب القيم غير الرقمية صفر`,
        formula: `=AVERAGEA(C2:C5)`,
        explanation: 'لو في نصوص وسط الأرقام بتتحسب صفر بدل ما تتجاهل.',
        steps: ['مرر النطاق كامل.'],
      };
    case 'LARGE':
      return {
        title: `هات تاني أكبر ${bp.valCol} في ${bp.domain}`,
        formula: `=LARGE(C2:C5,${1 + (idx % 3)})`,
        explanation: 'بتجيب الترتيب اللي تحدده من الأكبر للأصغر.',
        steps: ['حدد عمود الأرقام ثم رقم الترتيب k.'],
      };
    case 'SMALL':
      return {
        title: `هات تاني أقل ${bp.valCol} في ${bp.domain}`,
        formula: `=SMALL(C2:C5,${1 + (idx % 3)})`,
        explanation: 'بتجيب الترتيب اللي تحدده من الأصغر للأكبر.',
        steps: ['حدد عمود الأرقام ثم رقم الترتيب k.'],
      };
    case 'LEFT':
      return {
        title: `استخرج كود القسم (${sampleCode.slice(0, 2)}) من سجل ${bp.domain}`,
        formula: `=LEFT(E${2 + (idx % 4)},${2 + (idx % 2)})`,
        explanation: 'بتقص أول حروف من الكود تلقائي.',
        steps: ['حدد الخلية وعدد الحروف من البداية.'],
      };
    case 'RIGHT':
      return {
        title: `استخرج الرقم التسلسلي من آخر كود ${bp.domain}`,
        formula: `=RIGHT(E${2 + (idx % 4)},3)`,
        explanation: 'ممتازة لاستخراج رقم الفاتورة أو التسلسل في آخر الكود.',
        steps: ['حدد الخلية وعدد الحروف من الآخر.'],
      };
    case 'MID':
      return {
        title: `استخرج كود الفرع/التصنيف من وسط كود ${bp.domain}`,
        formula: `=MID(E${2 + (idx % 4)},4,3)`,
        explanation: 'بتقص الحروف الموجودة في وسط الكود بدقة.',
        steps: ['ابدأ من الحرف 4 وخذ 3 حروف.'],
      };
    case 'LEN':
      return {
        title: `احسب عدد حروف كود أو اسم ${bp.entityCol} في ${bp.domain}`,
        formula: `=LEN(${idx % 2 === 0 ? `E${2 + (idx % 4)}` : `A${2 + (idx % 4)}`})`,
        explanation: 'للتحقق من صحة طول الأكواد والأسماء.',
        steps: ['مرر الخلية لـ LEN.'],
      };
    case 'SEARCH':
      return {
        title: `اعرف مكان أول شرطة "-" في كود ${bp.domain}`,
        formula: `=SEARCH("-",E${2 + (idx % 4)})`,
        explanation: 'تستخدم غالباً مع LEFT وMID لتقطيع الأكواد المتغيرة الطول.',
        steps: ['اكتب الرمز المطلوب ثم الخلية.'],
      };
    case 'REPLACE':
      return {
        title: `اخفي الجزء الأوسط من كود ${bp.domain} بنجوم`,
        formula: `=REPLACE(E${2 + (idx % 4)},4,3,"***")`,
        explanation: 'مفيدة لإخفاء البيانات الحساسة أو تحديث بادئة الكود.',
        steps: ['حدد الخلية، البداية 4، الطول 3، والبديل "***".'],
      };
    case 'SUBSTITUTE':
      return {
        title: `استبدل "-" بـ "/" في كود ${bp.domain}`,
        formula: `=SUBSTITUTE(E${2 + (idx % 4)},"-","/")`,
        explanation: 'تنظيف وتوحيد شكل الأكواد بضغطة واحدة.',
        steps: ['مرر الخلية والرمز القديم ثم الجديد.'],
      };
    case 'CONCAT':
    case 'CONCATENATE':
      return {
        title: `ادمج اسم ${bp.entityCol} مع ${bp.groupCol} في ${bp.domain}`,
        formula: `=${formulaName}(A${2 + (idx % 4)}," - ",B${2 + (idx % 4)})`,
        explanation: 'بتطلعلك وصف كامل جاهز للتقرير.',
        steps: ['حط الخلايا والفاصل النصي بالترتيب.'],
      };
    case 'ISBLANK':
      return {
        title: `افحص لو خلية الملاحظات فاضية في ${bp.domain}`,
        formula: `=ISBLANK(${idx % 2 === 0 ? 'G10' : `A${2 + (idx % 4)}`})`,
        explanation: 'بترجع TRUE بس لو الخلية فاضية تماماً.',
        steps: ['مرر الخلية للفحص.'],
      };
    case 'ISERR':
      return {
        title: `افحص خطأ غير #N/A في حسابات ${bp.domain}`,
        formula: idx % 2 === 0 ? '=ISERR(NA())' : `=ISERR(C2/0)`,
        explanation: 'تفرق بين #N/A وباقي الأخطاء الحسابية.',
        steps: ['مرر المعادلة المراد فحصها.'],
      };
    case 'ISERROR':
      return {
        title: `افحص أي خطأ محتمل في معادلة ${bp.domain}`,
        formula: idx % 2 === 0 ? '=ISERROR(10/0)' : `=ISERROR(C2)`,
        explanation: 'بتنفع مع التنسيق الشرطي لتمييز الخلايا التالفة.',
        steps: ['مرر الخلية أو المعادلة.'],
      };
    case 'ISNONTEXT':
      return {
        title: `تأكد إن خلية ${bp.valCol} في ${bp.domain} مش نص`,
        formula: `=ISNONTEXT(C${2 + (idx % 4)})`,
        explanation: 'ترجع TRUE للأرقام والتواريخ والقيم المنطقية والفراغ.',
        steps: ['مرر الخلية لـ ISNONTEXT.'],
      };
    case 'ISNUMBER':
      return {
        title: `تحقق إن ${bp.valCol} متخزنة كرقم حقيقي في ${bp.domain}`,
        formula: `=ISNUMBER(${idx % 2 === 0 ? `C${2 + (idx % 4)}` : `A${2 + (idx % 4)}`})`,
        explanation: 'بتكشف الأرقام المتخزنة كنص قبل ما تبوّظ SUM.',
        steps: ['مرر الخلية للفحص.'],
      };
    case 'ISTEXT':
      return {
        title: `تحقق إن عمود ${bp.entityCol} في ${bp.domain} نص حقيقي`,
        formula: `=ISTEXT(${idx % 2 === 0 ? `A${2 + (idx % 4)}` : `C${2 + (idx % 4)}`})`,
        explanation: 'ترجع TRUE فقط لو البيانات نصوص.',
        steps: ['مرر الخلية المطلوبة.'],
      };
    case 'DSUM':
    case 'DCOUNT':
    case 'DCOUNTA':
    case 'DMAX':
    case 'DMIN':
    case 'DGET': {
      const dbTable: CellPrimitive[][] = table.map((r, rIdx) => [
        ...r.slice(0, 3),
        null,
        rIdx === 0 ? bp.groupCol : rIdx === 1 ? targetGroup : null,
        rIdx === 0 ? bp.valCol : rIdx === 1 ? `>=${threshold}` : null,
      ]);
      const field = formulaName === 'DCOUNTA' || formulaName === 'DGET' ? bp.entityCol : bp.valCol;
      return {
        title: `تطبيق ${formulaName} على قاعدة بيانات ${bp.domain} (${targetGroup})`,
        formula: `=${formulaName}(A1:C5,"${field}",E1:F2)`,
        explanation: `بتطبق جدول الشروط المستقل E1:F2 على بيانات ${bp.domain} بمرونة كاملة.`,
        steps: ['حدد الجدول كامل بالعناوين A1:C5.', `اختار العمود "${field}".`, 'حدد جدول الشروط E1:F2.'],
        inlineTable: dbTable,
      };
    }
    case 'TODAY':
      return {
        title: `اعرف عدد الأيام من تاريخ سجل ${bp.domain} لليوم`,
        formula: `=TODAY()`,
        explanation: 'تتحدث تلقائياً مع تاريخ النظام كل يوم.',
        steps: ['اكتب =TODAY() بدون معاملات.'],
      };
    case 'NOW':
      return {
        title: `ختم وقت طباعة تقرير ${bp.domain}`,
        formula: `=NOW()`,
        explanation: 'تظهر التاريخ والساعة الحالية في الخلية.',
        steps: ['اكتب =NOW() بدون معاملات.'],
      };
    case 'DATE':
      return {
        title: `أنشئ تاريخ استحقاق قياسي لشيت ${bp.domain}`,
        formula: `=DATE(2026,${1 + (idx % 12)},${1 + (idx % 27)})`,
        explanation: 'أضمن طريقة لكتابة التواريخ بدون مشاكل اختلاف اللغة.',
        steps: ['السنة ثم الشهر ثم اليوم.'],
      };
    case 'TIME':
      return {
        title: `احسب وقت وردية ${bp.domain} الساعة ${8 + (idx % 12)}:${(idx * 15) % 60}`,
        formula: `=TIME(${8 + (idx % 12)},${(idx * 15) % 60},0)`,
        explanation: 'بتحول الساعات والدقايق لكسر زمني قابل للجمع والطرح.',
        steps: ['الساعة ثم الدقيقة ثم الثانية.'],
      };
    case 'DATEVALUE':
      return {
        title: `حول تاريخ ${bp.domain} النصي لرقم تسلسلي`,
        formula: `=DATEVALUE("${startDate}")`,
        explanation: 'عشان تقدر تطرح وتجمع التواريخ المستوردة.',
        steps: ['مرر نص التاريخ بين علامتين تنصيص.'],
      };
    case 'TIMEVALUE':
      return {
        title: `حول وقت حضور ${bp.domain} النصي لرقم`,
        formula: `=TIMEVALUE("${String(8 + (idx % 10)).padStart(2, '0')}:30 AM")`,
        explanation: 'مفيدة جداً مع ملفات البصمة والحضور.',
        steps: ['مرر نص الوقت لـ TIMEVALUE.'],
      };
    case 'YEAR':
    case 'MONTH':
    case 'DAY':
      return {
        title: `استخرج ${formulaName === 'YEAR' ? 'السنة' : formulaName === 'MONTH' ? 'الشهر' : 'اليوم'} من تاريخ ${bp.domain}`,
        formula: `=${formulaName}(D${2 + (idx % 4)})`,
        explanation: 'تفكيك التواريخ لعمل تقارير تجميعية مخصصة.',
        steps: ['مرر خلية التاريخ D.'],
      };
    case 'HOUR':
    case 'MINUTE':
    case 'SECOND': {
      const timeStr = `${String(8 + (idx % 14)).padStart(2, '0')}:${String((idx * 7) % 60).padStart(2, '0')}:${String((idx * 11) % 60).padStart(2, '0')}`;
      return {
        title: `استخرج ${formulaName === 'HOUR' ? 'الساعة' : formulaName === 'MINUTE' ? 'الدقيقة' : 'الثانية'} من وقت ${bp.domain}`,
        formula: `=${formulaName}("${timeStr}")`,
        explanation: 'لتحليل أوقات الذروة والورديات بدقة.',
        steps: ['مرر الوقت للدالة.'],
      };
    }
    case 'EOMONTH':
      return {
        title: `تاريخ إغلاق شهر ${bp.domain} بعد ${idx % 4} شهر`,
        formula: `=EOMONTH(D${2 + (idx % 4)},${idx % 4})`,
        explanation: 'بتوديك مباشرة لآخر يوم في الشهر المستهدف.',
        steps: ['مرر التاريخ وعدد الشهور.'],
      };
    case 'EDATE':
      return {
        title: `موعد تجديد عقد ${bp.domain} بعد ${(idx % 4 + 1) * 3} شهور`,
        formula: `=EDATE(D${2 + (idx % 4)},${(idx % 4 + 1) * 3})`,
        explanation: 'بتضيف شهور بنفس رقم اليوم بالظبط.',
        steps: ['مرر التاريخ ثم عدد الشهور المضافة.'],
      };
    case 'NETWORKDAYS':
    case 'NETWORKDAYS.INTL':
      return {
        title: `أيام العمل الفعلية في ${bp.domain} بين ${startDate} و${endDate}`,
        formula: formulaName === 'NETWORKDAYS.INTL' ? `=NETWORKDAYS.INTL("${startDate}","${endDate}",7)` : `=NETWORKDAYS("${startDate}","${endDate}")`,
        explanation: formulaName === 'NETWORKDAYS.INTL' ? 'بتستبعد الجمعة والسبت تلقائي (كود 7 لمصر).' : 'بتستبعد السبت والأحد تلقائي.',
        steps: ['تاريخ البداية ثم النهاية (و7 لمصر في INTL).'],
      };
    case 'WORKDAY':
    case 'WORKDAY.INTL':
      return {
        title: `موعد تسليم ${bp.domain} بعد ${5 + (idx % 20)} يوم عمل`,
        formula: formulaName === 'WORKDAY.INTL' ? `=WORKDAY.INTL("${startDate}",${5 + (idx % 20)},7)` : `=WORKDAY("${startDate}",${5 + (idx % 20)})`,
        explanation: 'بتحسب تاريخ الانتهاء بعد تفادي الويك إند.',
        steps: ['تاريخ البدء وعدد أيام العمل المطلوبة.'],
      };
    case 'DATEDIF': {
      const units = ['Y', 'M', 'D'];
      const u = units[idx % 3];
      return {
        title: `احسب الفرق بالـ ${u === 'Y' ? 'سنين' : u === 'M' ? 'شهور' : 'أيام'} في ${bp.domain}`,
        formula: `=DATEDIF("2020-01-15","${endDate}","${u}")`,
        explanation: 'الدالة الأشهر لحساب العمر وسنين الخدمة بدقة.',
        steps: ['الأقدم الأول، ثم الأحدث، ثم وحدة القياس.'],
      };
    }
    case 'YEARFRAC':
      return {
        title: `احسب نسبة السنة المنقضية في مشروع ${bp.domain}`,
        formula: `=YEARFRAC("2024-01-01","${endDate}")`,
        explanation: 'بتطلع الفرق ككسر عشري من السنة.',
        steps: ['تاريخ البداية ثم النهاية.'],
      };
    case 'WEEKDAY':
      return {
        title: `اعرف ترتيب يوم بداية سجل ${bp.domain} في الأسبوع`,
        formula: `=WEEKDAY(D${2 + (idx % 4)},${(idx % 2) + 1})`,
        explanation: 'بتساعدك تعرف لو التاريخ يوم إجازة أو عمل.',
        steps: ['مرر التاريخ ونظام ترقيم الأيام.'],
      };
    case 'WEEKNUM':
    case 'ISOWEEKNUM':
      return {
        title: `حدد رقم الأسبوع لتقرير ${bp.domain} (${endDate})`,
        formula: `=${formulaName}(D${2 + (idx % 4)})`,
        explanation: 'بتنفع لتجميع المبيعات والمهام أسبوعياً.',
        steps: ['مرر خلية التاريخ.'],
      };
    case 'DAYS':
      return {
        title: `إجمالي الأيام بين أول وآخر سجل في ${bp.domain}`,
        formula: `=DAYS("${endDate}","${startDate}")`,
        explanation: 'تاريخ النهاية الأول ناقص البداية.',
        steps: ['الأحدث أولاً ثم الأقدم.'],
      };
    case 'DAYS360':
      return {
        title: `الفرق بالأيام بالسنة المحاسبية 360 في ${bp.domain}`,
        formula: `=DAYS360("${startDate}","${endDate}")`,
        explanation: 'مستعملة في الفوائد والبنوك على أساس 30 يوم بالشهر.',
        steps: ['البداية الأول ثم النهاية.'],
      };
    default:
      return {
        title: `تطبيق عملي لـ ${formulaName} في ${bp.domain}`,
        formula:
          formulaName === 'SUM' ? '=SUM(C2:C5)'
            : formulaName === 'SUMPRODUCT' ? `=SUMPRODUCT(C2:C5,SEQUENCE(4,1,${1 + (idx % 3)},1))`
              : formulaName === 'XLOOKUP' ? `=XLOOKUP("${targetEntity}",A2:A5,C2:C5,"غير موجود")`
                : formulaName === 'TEXTJOIN' ? `=TEXTJOIN(" | ",TRUE,A2:A5)`
                  : formulaName === 'TRIM' ? `=TRIM("   ${targetEntity}   ")`
                    : formulaName === 'PMT' ? `=PMT(0.18/12,${24 + (idx % 4) * 12},${100000 + idx * 5000})`
                      : formulaName === 'FV' ? `=FV(0.015,${12 + (idx % 4) * 6},-${1000 + idx * 100},0)`
                        : formulaName === 'NPV' ? `=NPV(0.12,C2:C5)`
                          : formulaName === 'CONVERT' ? `=CONVERT(${10 + idx * 5},"km","mi")`
                            : formulaName === 'DEC2BIN' ? `=DEC2BIN(${10 + idx * 3})`
                              : `=${formulaName}(C2:C5)`,
        explanation: `حالة استخدام حقيقية في قطاع ${bp.domain} محسوبة بمحرك إكسل الفعلي.`,
        steps: ['شاهد الجدول التطبيقي.', 'جرب تعدل القيم جوه معمل المعادلات.'],
      };
  }
}

const cache = new Map<string, FormulaExample[]>();

/**
 * Generates a deterministic, genuinely diverse 50+ example bank per formula
 * where EVERY expected result is computed live by the real Excel formula engine.
 */
export function getFormulaExampleBank(formula: ExcelFormula, customExamples: FormulaExample[] = []): FormulaExample[] {
  const key = formula.id;
  let base = cache.get(key);
  if (!base) {
    const out: FormulaExample[] = [...formula.flagshipExamples];
    let i = 0;
    while (out.length < 50) {
      const bp = DOMAIN_BLUEPRINTS[i % DOMAIN_BLUEPRINTS.length];
      const table = buildDomainTable(bp, i);
      const scen = buildScenarioForFormula(formula.name, bp, table, i);
      const gridToEval = scen.inlineTable ?? table;
      const evalRes = evaluateFormula(scen.formula, gridToEval);
      out.push({
        id: `${formula.id}-bank-${i + 1}`,
        title: scen.title,
        domain: bp.domain,
        level: LEVELS[i % 4],
        formula: scen.formula,
        inlineTable: gridToEval,
        expectedResult: evalRes.displayValue || '—',
        steps: scen.steps,
        explanation: scen.explanation,
      });
      i++;
    }
    base = out;
    cache.set(key, base);
  }
  return [...customExamples, ...base];
}
