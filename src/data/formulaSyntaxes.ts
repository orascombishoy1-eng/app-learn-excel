import type { FormulaSyntaxVariant } from '../types/academy';

/**
 * Additional official Excel syntax forms and key practical overload patterns
 * shown directly beneath the primary Syntax block on each formula page.
 */
export const FORMULA_ALTERNATE_SYNTAXES: Record<string, FormulaSyntaxVariant[]> = {
  INDEX: [
    {
      label: 'صيغة المراجع لأكتر من جدول (Reference Form)',
      syntax: 'INDEX(reference, row_num, [column_num], [area_num])',
      description:
        'تستخدمها لما يكون عندك أكتر من نطاق أو جدول منفصلين جوه أقواس (مثلاً (A2:C5, A8:C11))، وتحدد برقم area_num إنت عايز تجيب القيمة من أنهي جدول فيهم (1 للأول، 2 للتاني).',
      example: '=INDEX((A2:D5,A7:D9),2,4,2)',
    },
    {
      label: 'صيغة الصف الواحد أو العمود الواحد',
      syntax: 'INDEX(array, row_num)',
      description:
        'لو النطاق اللي بتشتغل عليه عمود واحد بس أو صف واحد بس، مش محتاج تكتب column_num — Excel هيفهم الترتيب تلقائي من الرقم اللي حطيته.',
      example: '=INDEX(D2:D9,3)',
    },
  ],

  LOOKUP: [
    {
      label: 'صيغة المصفوفة / الجدول الكامل (Array Form)',
      syntax: 'LOOKUP(lookup_value, array)',
      description:
        'بدل ما تديها عمودين منفصلين، بتديها جدول كامل: لو عدد الصفوف أكبر من أو يساوي عدد الأعمدة بتدور في أول عمود وترجع من آخر عمود، ولو الأعمدة أكتر بتدور في أول صف وترجع من آخر صف. لازم أول عمود/صف يكون مترتب تصاعدي.',
      example: '=LOOKUP(20000,A2:D9)',
    },
    {
      label: 'صيغة المتجه الواحد (بحث ورجوع من نفس العمود)',
      syntax: 'LOOKUP(lookup_value, lookup_vector)',
      description:
        'لما تسيب result_vector فاضي، المعادلة بترجعلك أقرب قيمة أقل من أو تساوي قيمة البحث من نفس العمود (ولازم يكون مترتب تصاعدي).',
    },
  ],

  AGGREGATE: [
    {
      label: 'صيغة المصفوفة للدوال من 14 لـ 19 (Array Form)',
      syntax: 'AGGREGATE(function_num, options, array, [k])',
      description:
        'تستخدمها مع الدوال اللي بتحتاج معامل إضافي زي k (مثلاً 14 لـ LARGE، و15 لـ SMALL، و16 لـ PERCENTILE.INC، و17 لـ QUARTILE.INC) عشان تجيب تاني أكبر قيمة أو أصغر قيمة مع تجاهل الأخطاء والصفوف المخفية.',
      example: '=AGGREGATE(14,6,D2:D9,2)',
    },
    {
      label: 'صيغة المرجع للدوال من 1 لـ 13 (Reference Form)',
      syntax: 'AGGREGATE(function_num, options, ref1, [ref2], ...)',
      description:
        'تستخدمها مع دوال زي SUM (9) وAVERAGE (1) وCOUNT (2) وMAX (4) وMIN (5) وتقدر تديلها أكتر من نطاق منفصل.',
      example: '=AGGREGATE(9,6,D2:D9)',
    },
  ],

  XLOOKUP: [
    {
      label: 'الصيغة الكاملة بكل الـ 6 معاملات (مع اتجاه البحث)',
      syntax: 'XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])',
      description:
        'المعامل السادس search_mode بيخليك تبحث من الآخر للأول لو حطيت -1 (زي آخر عملية بيع لنفس العميل)، أو بحث ثنائي سريع (2 / -2) للبيانات المرتبة.',
      example: '=XLOOKUP("سارة محمود",A2:A9,D2:D9,"غير موجود",0,-1)',
    },
    {
      label: 'الصيغة المختصرة للبحث المباشر',
      syntax: 'XLOOKUP(lookup_value, lookup_array, return_array)',
      description:
        'أبسط شكل لو عايز مطابقة تامة سريعة من عمود لعمود من غير ما تضبط رسالة خطأ أو اتجاه بحث.',
      example: '=XLOOKUP("أحمد علي",A2:A9,D2:D9)',
    },
  ],

  XMATCH: [
    {
      label: 'الصيغة المختصرة (مطابقة تامة)',
      syntax: 'XMATCH(lookup_value, lookup_array)',
      description:
        'من غير ما تكتب match_mode ولا search_mode، XMATCH عكس MATCH القديمة: الافتراضي بتاعها هو المطابقة التامة (0) تلقائي!',
      example: '=XMATCH("أحمد علي",A2:A9)',
    },
    {
      label: 'صيغة البحث العكسي أو بعلامات البدل (Wildcards)',
      syntax: 'XMATCH(lookup_value, lookup_array, [match_mode], [search_mode])',
      description:
        'حط match_mode = 2 عشان تبحث بنص جزئي زي "*أحمد*"، وحط search_mode = -1 عشان ترجعلك آخر مكان ظهرت فيه القيمة من تحت لفوق.',
      example: '=XMATCH("سارة*",A2:A9,2,-1)',
    },
  ],

  MATCH: [
    {
      label: 'مطابقة تامة (الأكتر استخداماً)',
      syntax: 'MATCH(lookup_value, lookup_array, 0)',
      description:
        'تكتب 0 في الآخر عشان Excel يدور على نفس القيمة بالظبط حتى لو الجدول مش مترتب.',
      example: '=MATCH("القاهرة",B2:B9,0)',
    },
    {
      label: 'مطابقة تقريبية (تصاعدي 1 أو تنازلي -1)',
      syntax: 'MATCH(lookup_value, lookup_array, 1 | -1)',
      description:
        'الرقم 1 بيدور على أكبر قيمة أقل من أو تساوي هدفك (لازم الترتيب تصاعدي)، والرقم -1 بيدور على أصغر قيمة أكبر من أو تساوي هدفك (لازم الترتيب تنازلي).',
    },
  ],

  VLOOKUP: [
    {
      label: 'بحث مطابق تماماً (Exact Match)',
      syntax: 'VLOOKUP(lookup_value, table_array, col_index_num, FALSE)',
      description:
        'الأضمن والأكثر استخداماً مع الأكواد والأسماء — بتكتب FALSE أو 0 عشان ترجع نتيجة مطابقة 100% ومش لازم الجدول يكون مترتب.',
      example: '=VLOOKUP("P001",A2:D9,3,FALSE)',
    },
    {
      label: 'بحث تقريبي للشرائح (Approximate Match)',
      syntax: 'VLOOKUP(lookup_value, table_array, col_index_num, TRUE)',
      description:
        'مفيدة لشرائح الضرائب والخصومات والتقديرات (0%، 10%، 20%...) — لازم أول عمود يكون مترتب تصاعدي من الصغير للكبير.',
    },
  ],

  HLOOKUP: [
    {
      label: 'بحث أفقي مطابق تماماً',
      syntax: 'HLOOKUP(lookup_value, table_array, row_index_num, FALSE)',
      description:
        'تكتب FALSE أو 0 لما تدور على اسم شهر أو كود في الصف الأول بالظبط.',
    },
    {
      label: 'بحث أفقي تقريبي للشرائح',
      syntax: 'HLOOKUP(lookup_value, table_array, row_index_num, TRUE)',
      description:
        'تكتب TRUE أو 1 مع جداول النسب والشرائح بشرط إن الصف الأول يكون مترتب تصاعدي.',
    },
  ],

  OFFSET: [
    {
      label: 'صيغة الخلية الواحدة',
      syntax: 'OFFSET(reference, rows, cols)',
      description:
        'لو ما كتبتش height وwidth، المعادلة بتتحرك بالصفوف والأعمدة وترجعلك قيمة خلية واحدة بس.',
      example: '=OFFSET(A1,2,3)',
    },
    {
      label: 'صيغة النطاق الديناميكي (بارتفاع وعرض)',
      syntax: 'OFFSET(reference, rows, cols, [height], [width])',
      description:
        'تستخدمها جوه SUM أو AVERAGE أو للرسوم البيانية الديناميكية عشان ترجع نطاق كامل بارتفاع height صف وعرض width عمود.',
      example: '=SUM(OFFSET(D2,0,0,4,1))',
    },
  ],

  INDIRECT: [
    {
      label: 'نظام المراجع العادي A1 (الافتراضي)',
      syntax: 'INDIRECT(ref_text, TRUE)',
      description:
        'لما النص جوه الخلية مكتوب بالطريقة العادية زي "D5" أو "Sheet2!A1:A10" — ومش لازم تكتب TRUE لأنها الافتراضية.',
      example: '=INDIRECT("D2")',
    },
    {
      label: 'نظام الصفوف والأعمدة R1C1',
      syntax: 'INDIRECT(ref_text, FALSE)',
      description:
        'لما النص مكتوب برقم الصف ورقم العمود زي "R5C4" (الصف الخامس العمود الرابع) — هنا لازم تكتب FALSE.',
      example: '=INDIRECT("R2C4",FALSE)',
    },
  ],

  HYPERLINK: [
    {
      label: 'رابط بالاسم الظاهر (موصى به)',
      syntax: 'HYPERLINK(link_location, friendly_name)',
      description:
        'الرابط الفعلي بيكون في أول معامل، والتاني هو الكلام النظيف اللي هيظهر للمستخدم جوه الخلية.',
      example: '=HYPERLINK("https://example.com","افتح موقع الشركة")',
    },
    {
      label: 'رابط بدون اسم مختصر',
      syntax: 'HYPERLINK(link_location)',
      description:
        'لو سبت friendly_name فاضي، Excel هيعرض نص الرابط نفسه جوه الخلية كرابط قابل للضغط.',
    },
  ],

  SUMIF: [
    {
      label: 'صيغة المعاملين (عمود الشرط هو نفسه عمود الجمع)',
      syntax: 'SUMIF(range, criteria)',
      description:
        'لما تكون عايز تجمع الأرقام نفسها بناءً على شرط عليها (مثلاً مجموع المبيعات اللي أكبر من 15000)، مش محتاج تكرر النطاق مرتين.',
      example: '=SUMIF(D2:D9,">15000")',
    },
    {
      label: 'صيغة الـ 3 معاملات (عمود الجمع مختلف عن عمود الشرط)',
      syntax: 'SUMIF(range, criteria, sum_range)',
      description:
        'لما يكون الشرط في عمود (زي المدينة أو الموظف) والأرقام اللي هتجمعها في عمود تاني (زي المبيعات).',
      example: '=SUMIF(B2:B9,"القاهرة",D2:D9)',
    },
  ],

  AVERAGEIF: [
    {
      label: 'صيغة المعاملين (عمود الشرط هو نفسه عمود المتوسط)',
      syntax: 'AVERAGEIF(range, criteria)',
      description:
        'لما تحسب متوسط القيم نفسها بشرط عليها (زي متوسط الفواتير اللي فوق 10000).',
      example: '=AVERAGEIF(D2:D9,">10000")',
    },
    {
      label: 'صيغة الـ 3 معاملات (عمود المتوسط مختلف عن عمود الشرط)',
      syntax: 'AVERAGEIF(range, criteria, average_range)',
      description:
        'لما الشرط يكون نص في عمود (زي القسم أو الفرع) وتحسب متوسط عمود الأرقام المقابل ليه.',
      example: '=AVERAGEIF(B2:B9,"القاهرة",D2:D9)',
    },
  ],

  SUMPRODUCT: [
    {
      label: 'صيغة الضرب والجمع الشرطي (المنطقي)',
      syntax: 'SUMPRODUCT((range1=criteria1)*(range2=criteria2)*values)',
      description:
        'من أقوى حيل Excel: بتضرب الشروط المنطقية (TRUE=1, FALSE=0) في عمود الأرقام عشان تجمع أو تعد بشروط معقدة في أي إصدار.',
      example: '=SUMPRODUCT((B2:B9="القاهرة")*(D2:D9))',
    },
    {
      label: 'صيغة المصفوفات المتوازية (الفاصلة)',
      syntax: 'SUMPRODUCT(array1, [array2], [array3], ...)',
      description:
        'تضرب كل صف في عمود الكمية في السعر المقابل ليه وتجمع الكل مرة واحدة، من غير ما تحتاج عمود مساعد.',
      example: '=SUMPRODUCT(D2:D9,E2:E9)',
    },
  ],

  SUBTOTAL: [
    {
      label: 'الأكواد 1 إلى 11 (تتجاهل الفلتر بس، وتشمل المخفي يدوياً)',
      syntax: 'SUBTOTAL(1..11, ref1, [ref2], ...)',
      description:
        'مثلاً 9 للجمع (SUM) و1 للمتوسط (AVERAGE) — بتتجاهل الصفوف اللي اختفت بالـ AutoFilter بس بتحسب الصفوف اللي إنت عملتلها Hide بإيدك.',
      example: '=SUBTOTAL(9,D2:D9)',
    },
    {
      label: 'الأكواد 101 إلى 111 (تتجاهل الفلتر والمخفي يدوياً معاً)',
      syntax: 'SUBTOTAL(101..111, ref1, [ref2], ...)',
      description:
        'تضيف 100 على رقم الدالة (مثلاً 109 بدل 9) عشان تتجاهل أي صف مخفي سواء بالفلتر أو بإيدك.',
      example: '=SUBTOTAL(109,D2:D9)',
    },
  ],

  DCOUNT: [
    {
      label: 'صيغة عد الأرقام في عمود محدد',
      syntax: 'DCOUNT(database, field, criteria)',
      description:
        'بتحدد اسم العمود (أو رقمه) في field فبتعد الخلايا اللي فيها أرقام بس في العمود ده حسب شروط criteria.',
      example: '=DCOUNT(A1:E9,"المبيعات",G1:G2)',
    },
    {
      label: 'صيغة عد الصفوف المطابقة من غير تحديد عمود',
      syntax: 'DCOUNT(database, , criteria)',
      description:
        'تسيب مكان field فاضي بين الفاصلتين، وساعتها بتعد كل الصفوف اللي بتطابق الشروط بغض النظر عن عمود معين.',
    },
  ],

  DCOUNTA: [
    {
      label: 'صيغة عد الخلايا غير الفاضية في عمود محدد',
      syntax: 'DCOUNTA(database, field, criteria)',
      description:
        'بتعد أي خلية مش فاضية (أرقام أو نصوص) جوه العمود اللي حددته في field وحققت شروط criteria.',
    },
    {
      label: 'صيغة عد الصفوف المطابقة بدون تحديد عمود',
      syntax: 'DCOUNTA(database, , criteria)',
      description:
        'تسيب field فاضي بين الفاصلتين فتعد كل الصفوف المطابقة للشروط في قاعدة البيانات كلها.',
    },
  ],

  IF: [
    {
      label: 'الصيغة المختصرة (بدون قيمة لو الشرط غلط)',
      syntax: 'IF(logical_test, value_if_true)',
      description:
        'لو كتبت معاملين بس، المعادلة بترجع value_if_true لو الشرط صح، ولو غلط بترجع FALSE تلقائي.',
    },
    {
      label: 'الصيغة الكاملة (تحديد نتيجة للصح والغلط)',
      syntax: 'IF(logical_test, value_if_true, value_if_false)',
      description:
        'الشكل الأوضح والأشيع في الشغل: بتحدد بنفسك النص أو الرقم اللي يظهر في الحالتين.',
      example: '=IF(D2>=15000,"ممتاز","يحتاج متابعة")',
    },
  ],

  FILTER: [
    {
      label: 'الصيغة المختصرة (بدون رسالة لو مفيش نتائج)',
      syntax: 'FILTER(array, include)',
      description:
        'تطلعلك الصفوف اللي بتحقق الشرط، لكن لو مفيش أي صف مطابق هترجع خطأ #CALC!.',
      example: '=FILTER(A2:D9,B2:B9="القاهرة")',
    },
    {
      label: 'الصيغة الآمنة (مع بديل if_empty)',
      syntax: 'FILTER(array, include, if_empty)',
      description:
        'تضيف رسالة زي "لا توجد بيانات" عشان تتفادى خطأ #CALC! لما البحث يرجع فاضي.',
      example: '=FILTER(A2:D9,B2:B9="أسوان","مفيش نتائج")',
    },
  ],

  SORT: [
    {
      label: 'الصيغة المختصرة (ترتيب تصاعدي بأول عمود)',
      syntax: 'SORT(array)',
      description:
        'لما ما تحطش معاملات زيادة، بترتب الجدول تصاعدياً من الأصغر للأكبر حسب العمود الأول.',
      example: '=SORT(A2:D9)',
    },
    {
      label: 'صيغة الترتيب المخصص (عمود معين / تنازلي / بالأعمدة)',
      syntax: 'SORT(array, [sort_index], [sort_order], [by_col])',
      description:
        'تحدد رقم العمود في sort_index واتجاه الترتيب في sort_order (1 تصاعدي أو -1 تنازلي) وTRUE لو الترتيب أفقياً بالأعمدة.',
      example: '=SORT(A2:D9,4,-1)',
    },
  ],

  UNIQUE: [
    {
      label: 'الصيغة المختصرة (إزالة التكرار من الصفوف)',
      syntax: 'UNIQUE(array)',
      description:
        'تجيبلك كل القيم المختلفة في عمود أو جدول مرة واحدة بدون تكرار.',
      example: '=UNIQUE(B2:B9)',
    },
    {
      label: 'صيغة القيم الفريدة تماماً (ظهرت مرة واحدة فقط)',
      syntax: 'UNIQUE(array, [by_col], [exactly_once])',
      description:
        'لو حطيت exactly_once = TRUE، المعادلة مش بتشيل التكرار بس — دي بتجيب القيم اللي ما اتكررتش ولا مرة خالص!',
      example: '=UNIQUE(B2:B9,FALSE,TRUE)',
    },
  ],

  SEQUENCE: [
    {
      label: 'صيغة العمود الواحد (من 1 إلى n)',
      syntax: 'SEQUENCE(rows)',
      description:
        'أسرع طريقة تعمل بيها ترقيم تلقائي 1، 2، 3... لحد عدد الصفوف اللي عايزه.',
      example: '=SEQUENCE(5)',
    },
    {
      label: 'صيغة المصفوفة الكاملة ببداية وخطوة',
      syntax: 'SEQUENCE(rows, [columns], [start], [step])',
      description:
        'تحدد عدد الصفوف والأعمدة ورقم البداية والخطوة بين كل رقم واللي بعده (ممكن تبقى سالبة للعد التنازلي).',
      example: '=SEQUENCE(4,2,10,5)',
    },
  ],

  LEFT: [
    {
      label: 'استخراج أول حرف فقط',
      syntax: 'LEFT(text)',
      description:
        'لو ما كتبتش num_chars، Excel بيفترض رقم 1 ويرجعلك أول حرف من الشمال بس.',
      example: '=LEFT(A2)',
    },
    {
      label: 'استخراج عدد محدد من الحروف',
      syntax: 'LEFT(text, num_chars)',
      description:
        'تحدد بالظبط كام حرف عايز تقصه من بداية النص (زي كود الفرع أو أول 3 أرقام).',
      example: '=LEFT(A2,3)',
    },
  ],

  RIGHT: [
    {
      label: 'استخراج آخر حرف فقط',
      syntax: 'RIGHT(text)',
      description:
        'من غير num_chars، Excel بيرجعلك آخر حرف واحد من اليمين تلقائي.',
      example: '=RIGHT(A2)',
    },
    {
      label: 'استخراج عدد محدد من الحروف من الآخر',
      syntax: 'RIGHT(text, num_chars)',
      description:
        'مثالية لفصل آخر 4 أرقام في كود فاتورة أو رقم تليفون.',
      example: '=RIGHT(A2,4)',
    },
  ],

  SUBSTITUTE: [
    {
      label: 'تبديل كل التكرارات في النص',
      syntax: 'SUBSTITUTE(text, old_text, new_text)',
      description:
        'من غير instance_num، بتبدل كل ظهور للنص القديم بالجديد في الخلية كلها.',
      example: '=SUBSTITUTE("أ-ب-ج","-","/")',
    },
    {
      label: 'تبديل ظهور معين بالرقم (مثلاً التاني بس)',
      syntax: 'SUBSTITUTE(text, old_text, new_text, instance_num)',
      description:
        'لو حطيت instance_num = 2، بتبدل تاني شرطة أو تاني كلمة بس وتسيب الباقي زي ما هو.',
      example: '=SUBSTITUTE("أ-ب-ج","-","/",2)',
    },
  ],

  'NETWORKDAYS.INTL': [
    {
      label: 'صيغة رقم كود الإجازة (1 إلى 17)',
      syntax: 'NETWORKDAYS.INTL(start_date, end_date, [weekend_number], [holidays])',
      description:
        'الرقم 7 معناه الإجازة جمعة وسبت (النظام الشائع في مصر)، والرقم 1 معناه سبت وأحد، والرقم 11 معناه أحد بس.',
      example: '=NETWORKDAYS.INTL(DATE(2025,1,1),DATE(2025,1,31),7)',
    },
    {
      label: 'صيغة الكود النصي من 7 أرقام (الأيام المخصصة)',
      syntax: 'NETWORKDAYS.INTL(start_date, end_date, "0000110", [holidays])',
      description:
        'سبع أرقام بالترتيب من الاتنين للأحد: الصفر (0) يوم شغل، والواحد (1) إجازة! يعني "0000110" جمعة وسبت إجازة.',
      example: '=NETWORKDAYS.INTL(DATE(2025,1,1),DATE(2025,1,31),"0000110")',
    },
  ],

  'WORKDAY.INTL': [
    {
      label: 'صيغة رقم كود الإجازة (1 إلى 17)',
      syntax: 'WORKDAY.INTL(start_date, days, [weekend_number], [holidays])',
      description:
        'الرقم 7 للجمعة والسبت إجازة، فتضيف أيام شغل فعلية على تاريخ البداية وتطلع تاريخ التسليم.',
      example: '=WORKDAY.INTL(DATE(2025,1,1),10,7)',
    },
    {
      label: 'صيغة الكود النصي من 7 أرقام (لأي جدول إجازات)',
      syntax: 'WORKDAY.INTL(start_date, days, "0000110", [holidays])',
      description:
        'تتحكم في كل يوم من الأسبوع (اتنين لحد أحد): 0 يوم عمل و1 يوم إجازة، وتنفع حتى لو الإجازة يومين مش ورا بعض.',
      example: '=WORKDAY.INTL(DATE(2025,1,1),10,"0000110")',
    },
  ],

  DATEDIF: [
    {
      label: 'حساب الإجمالي الكامل (سنين / شهور / أيام)',
      syntax: 'DATEDIF(start_date, end_date, "Y" | "M" | "D")',
      description:
        'وحدة "Y" ترجع السنين الكاملة، و"M" الشهور الكاملة، و"D" كل الأيام بين التاريخين.',
      example: '=DATEDIF(DATE(1995,5,10),DATE(2025,5,10),"Y")',
    },
    {
      label: 'حساب الباقي التكميلي للعمر بالظبط (YM / MD / YD)',
      syntax: 'DATEDIF(start_date, end_date, "YM" | "MD" | "YD")',
      description:
        'وحدة "YM" ترجع الشهور المتبقية بعد السنين، و"MD" الأيام المتبقية بعد الشهور، و"YD" الأيام متجاهلاً السنين.',
      example: '=DATEDIF(DATE(2020,1,15),DATE(2025,4,20),"YM")',
    },
  ],

  PMT: [
    {
      label: 'الصيغة المختصرة لقسط القرض العادي',
      syntax: 'PMT(rate, nper, pv)',
      description:
        'لما القرض يتسدد بالكامل (fv=0) والسداد يكون في آخر كل شهر (type=0)، كفاية التلات معاملات الأساسية بس.',
      example: '=PMT(0.12/12,36,100000)',
    },
    {
      label: 'الصيغة الكاملة (قيمة متبقية + دفع أول المدة)',
      syntax: 'PMT(rate, nper, pv, [fv], [type])',
      description:
        'تحط fv لو فيه دفعة أخيرة أو قيمة متبقية، وtype = 1 لو القسط بيتدفع في أول كل فترة بدل آخرها.',
    },
  ],

  FV: [
    {
      label: 'الصيغة المختصرة للادخار الدوري بدون رصيد حالي',
      syntax: 'FV(rate, nper, pmt)',
      description:
        'تحسب هتجمع كام بعد فترة لو بتحط مبلغ ثابت كل شهر وبدأت من صفر.',
    },
    {
      label: 'الصيغة الكاملة (برصيد ابتدائي وتوقيت الدفع)',
      syntax: 'FV(rate, nper, pmt, [pv], [type])',
      description:
        'تضيف pv لو معاك مبلغ حاطه من البداية، وtype = 1 لو الإيداع بيتم في أول كل شهر مش آخره.',
    },
  ],
};
