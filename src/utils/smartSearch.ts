import type { ExcelFormula } from '../types/academy';

export interface SmartSearchMatch {
  formula: ExcelFormula;
  score: number;
  reason: string; // Egyptian Arabic explanation of why this matches
}

// Intent mapping in colloquial Egyptian Arabic
const INTENT_RULES: { patterns: string[]; primary: string[]; reason: string }[] = [
  {
    patterns: ['اجمع المبيعات', 'جمع المبيعات', 'حسب اسم', 'بشرط', 'مجموع بشرط', 'اجمع بشروط', 'جمع شرطي', 'اجمع حسب'],
    primary: ['SUMIFS', 'SUMIF', 'DSUM'],
    reason: 'عشان تجمع أرقام بناءً على شرط واحد أو أكتر من شرط (زي اسم الموظف أو الفرع والشهر)، SUMIFS هي الأقوى والأضمن.',
  },
  {
    patterns: ['عد بشرط', 'كام مرة', 'عدد الموظفين', 'تكرار', 'كام صف', 'كام عميل', 'عد حسب'],
    primary: ['COUNTIFS', 'COUNTIF', 'DCOUNTA', 'DCOUNT'],
    reason: 'عشان تعد الصفوف اللي بتحقق شرط أو أكتر بسرعة من غير ما تفلتر يدوي.',
  },
  {
    patterns: ['متوسط بشرط', 'معدل بشرط', 'متوسط حسب', 'متوسط قسم', 'بدون اصفار', 'بدون أصفار'],
    primary: ['AVERAGEIFS', 'AVERAGEIF', 'AVERAGE'],
    reason: 'عشان تحسب المتوسط لمجموعة معينة فقط أو تستبعد الأصفار من الحسبة.',
  },
  {
    patterns: ['ادور على', 'أدور على', 'اجيب سعر', 'أجيب سعر', 'ربط جدولين', 'جلب بيانات', 'بحث في جدول', 'بحث بالاسم', 'بحث بالكود'],
    primary: ['XLOOKUP', 'VLOOKUP', 'INDEX', 'MATCH'],
    reason: 'عشان تسحب بيانات من جدول تاني باستخدام كود أو اسم مشترك بين الجدولين.',
  },
  {
    patterns: ['ترتيب صف', 'مكان كلمة', 'اخر ظهور', 'آخر ظهور', 'بحث من تحت', 'بحث عكسي'],
    primary: ['XMATCH', 'MATCH', 'LOOKUP'],
    reason: 'عشان تجيب رقم الصف أو آخر ظهور للقيمة جوه عمود.',
  },
  {
    patterns: ['فلتر', 'تصفية', 'استخراج صفوف', 'هات كل الصفوف', 'طلع الجدول'],
    primary: ['FILTER', 'SORT', 'UNIQUE'],
    reason: 'عشان تسحب كل الصفوف المطابقة لشرطك في جدول ديناميكي بيتحدث لوحده.',
  },
  {
    patterns: ['بدون تكرار', 'شيل المكرر', 'قيم فريدة', 'مميز', 'فريد'],
    primary: ['UNIQUE', 'COUNTIF'],
    reason: 'UNIQUE بتطلعلك القائمة بدون تكرار في معادلة واحدة من غير ما تمسح بياناتك.',
  },
  {
    patterns: ['رتب', 'ترتيب تنازلي', 'ترتيب تصاعدي', 'الاعلى للاقل', 'الأعلى للأقل'],
    primary: ['SORT', 'SORTBY', 'LARGE', 'SMALL'],
    reason: 'عشان ترتب الجدول أوتوماتيك بمعادلة من غير ما تلخبط ترتيب البيانات الأصلية.',
  },
  {
    patterns: ['عمر', 'سن', 'مدة خدمة', 'خبرة', 'فرق بين تاريخين', 'تاريخين'],
    primary: ['DATEDIF', 'DAYS', 'YEARFRAC', 'DAYS360'],
    reason: 'DATEDIF هي الأشهر لحساب العمر وسنين الخدمة بالسنين والشهور والأيام.',
  },
  {
    patterns: ['ايام عمل', 'أيام عمل', 'جمعة وسبت', 'اجازات', 'أجازات', 'ويك اند', 'ويك إند', 'ميعاد تسليم'],
    primary: ['NETWORKDAYS.INTL', 'WORKDAY.INTL', 'NETWORKDAYS', 'WORKDAY'],
    reason: 'في مصر اختار دوال .INTL بكود 7 عشان تستبعد الجمعة والسبت والأجازات الرسمية بدقة.',
  },
  {
    patterns: ['اخر الشهر', 'آخر الشهر', 'نهاية الشهر', 'اول الشهر', 'تجديد عقد', 'اضافة شهور'],
    primary: ['EOMONTH', 'EDATE'],
    reason: 'EOMONTH لنهاية وبداية الشهر، وEDATE لإضافة أو طرح شهور بنفس رقم اليوم.',
  },
  {
    patterns: ['اقص', 'أقص', 'كود', 'رقم قومي', 'موبايل', 'حروف من النص', 'تقطيع'],
    primary: ['MID', 'LEFT', 'RIGHT', 'SEARCH', 'LEN'],
    reason: 'دوال النصوص بتقطعلك أي كود أو اسم أو رقم قومي بسهولة.',
  },
  {
    patterns: ['اخفي', 'استبدل', 'تبديل', 'امسح شرطة', 'نضف', 'مسافات'],
    primary: ['SUBSTITUTE', 'REPLACE', 'TRIM'],
    reason: 'SUBSTITUTE بتبدل نص بنص، REPLACE بتبدل حسب المكان، وTRIM بتشيل المسافات الزيادة.',
  },
  {
    patterns: ['ادمج', 'أدمج', 'الاسم الكامل', 'الزق', 'جمع كلام'],
    primary: ['TEXTJOIN', 'CONCAT', 'CONCATENATE'],
    reason: 'عشان تجمع أكتر من خلية نصية مع بعض بفاصل واضح.',
  },
  {
    patterns: ['اخفي خطا', 'إخفاء خطأ', 'قسمة على صفر', 'بدل na', 'div', 'مفيش خطا'],
    primary: ['IFNA', 'IFERROR', 'ISERROR', 'ISERR'],
    reason: 'IFERROR بتعالج كل الأخطاء، وIFNA بتعالج خطأ البحث #N/A فقط بأمان.',
  },
  {
    patterns: ['قرض', 'قسط', 'تقسيط', 'فايدة', 'فائدة', 'استثمار', 'دراسة جدوى'],
    primary: ['PMT', 'FV', 'NPV'],
    reason: 'المعادلات المالية بتحسب الأقساط الشهرية والعائد وصافي القيمة الحالية بدقة.',
  },
  {
    patterns: ['تقريب', 'قرب', 'كسور', 'لفوق', 'لتحت', 'كراتين'],
    primary: ['ROUND', 'ROUNDUP', 'ROUNDDOWN'],
    reason: 'ROUND تقريب عادي، ROUNDUP دايماً لفوق، ROUNDDOWN دايماً لتحت.',
  },
  {
    patterns: ['اعلى تاني', 'تاني اكبر', 'تاني أكبر', 'اصغر تاني', 'اعلى 3', 'أعلى 3'],
    primary: ['LARGE', 'SMALL', 'AGGREGATE'],
    reason: 'LARGE وSMALL بتجيب أي ترتيب تريده (الأول، التاني، التالت...).',
  },
  {
    patterns: ['مع الفلتر', 'بعد الفلترة', 'صفوف مخفية', 'تجاهل اخطاء'],
    primary: ['AGGREGATE', 'SUBTOTAL'],
    reason: 'SUBTOTAL بتتحدث مع الفلتر، وAGGREGATE بتتجاهل كمان الأخطاء!',
  },
  {
    patterns: ['قاعدة بيانات', 'جدول شروط', 'and or', 'شروط معقدة'],
    primary: ['DSUM', 'DCOUNT', 'DCOUNTA', 'DMAX', 'DMIN', 'DGET'],
    reason: 'دوال قواعد البيانات بتستخدم جدول شروط مستقل وتدعم شروط AND وOR معاً.',
  },
  {
    patterns: ['تحويل وحدات', 'كيلو', 'ميل', 'ثنائي', 'هندسة'],
    primary: ['CONVERT', 'DEC2BIN'],
    reason: 'دوال الهندسة بتحول الوحدات والأنظمة العددية بدقة.',
  },
];

function normalizeAr(s: string): string {
  return s
    .toLowerCase()
    .replace(/[أإآ]/g, 'ا')
    .replace(/ة/g, 'ه')
    .replace(/ى/g, 'ي')
    .replace(/[ًٌٍَُِّْ]/g, '')
    .trim();
}

export function smartSearchFormulas(query: string, formulas: ExcelFormula[]): SmartSearchMatch[] {
  const qRaw = query.trim();
  if (!qRaw) return [];
  const q = normalizeAr(qRaw);
  const qUpper = qRaw.toUpperCase();
  const tokens = q.split(/\s+/).filter((t) => t.length >= 2);

  const intentBoost = new Map<string, { boost: number; reason: string }>();
  for (const rule of INTENT_RULES) {
    const hit = rule.patterns.some((p) => q.includes(normalizeAr(p)));
    if (hit) {
      rule.primary.forEach((name, idx) => {
        const prev = intentBoost.get(name);
        const boost = 90 - idx * 14;
        if (!prev || boost > prev.boost) {
          intentBoost.set(name, { boost, reason: rule.reason });
        }
      });
    }
  }

  const results: SmartSearchMatch[] = [];
  for (const f of formulas) {
    let score = 0;
    let reason = f.shortDesc;

    if (f.name === qUpper) {
      score += 150;
      reason = `مطابقة مباشرة لاسم المعادلة ${f.name}.`;
    } else if (f.name.startsWith(qUpper)) {
      score += 100;
      reason = `اسم المعادلة بيبدأ بـ ${qUpper}.`;
    } else if (f.name.includes(qUpper)) {
      score += 70;
      reason = `اسم المعادلة يحتوي على ${qUpper}.`;
    }

    const boostInfo = intentBoost.get(f.name);
    if (boostInfo) {
      score += boostInfo.boost;
      if (boostInfo.boost >= 90) {
        reason = boostInfo.reason;
      } else {
        reason = f.shortDesc;
      }
    }

    const haystack = normalizeAr(
      [f.shortDesc, f.detailedDesc, ...f.keywords, ...f.useCases].join(' ')
    );
    if (haystack.includes(q)) {
      score += 45;
    } else {
      for (const tok of tokens) {
        if (haystack.includes(tok)) score += 16;
      }
    }

    if (score > 0) {
      results.push({ formula: f, score, reason });
    }
  }

  return results.sort((a, b) => b.score - a.score).slice(0, 20);
}
