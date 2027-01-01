# SafeDay — رقابة الخزينة اليومية للفروع 🔐

![SafeDay preview — illustration from SAMPLE values](preview.svg)

> الصورة أعلاه **رسم توضيحي (illustration) مولد من قيم SAMPLE، وليست لقطة شاشة** من التطبيق.

**ماذا يفعل النظام؟:** أمين خزينة ومشرفه يغلقان يوم كل فرع ودرج على حدة في شاشة واحدة — افتتاحي، مقبوضات ومدفوعات، تحويلات للبنك أو الخزنة الرئيسية، قطع برقم اخر سند، حركات غير مرحلة تعدل المتوقع، عد فئات النقدية فئة بعد فئة بعد يومي او مفاجئ او تسليم وبشاهد مستقل، شيكات داخل الخزنة وعهد خارجها منفصلة عن النقدية المعدودة، سجل طلبات عهدة باعتماد وصرف وتسوية، وتوقع نقدية 13 اسبوعا ببنود متكررة ونسبة ثقة وسيناريوهات، وتوزيع النقدية المعدودة على اهداف محددة، عجز أو فائض ظاهر فورا، وقائمة إغلاق من خمسة بنود — وفحوصات الفرق الصفري تثبت أن لا مبلغ ضاع بين الورق والخزنة.

```
الافتتاحي + المقبوضات − المدفوعات − التحويلات الصادرة = المتوقع في الخزنة
المتوقع المعدل = المتوقع + مقبوضات غير مرحلة − مدفوعات غير مرحلة
الفرق بعد التعديل = المعدود من عد الفئات − المتوقع المعدل   (سالب = عجز · موجب = فائض)
اجمالي المساءلة = المعدود + شيكات داخل الخزنة منفصلة + عهد خارج الخزنة
```

> **الإصدار 5 — 01/01/2027:** توقع نقدية متدحرج 13 اسبوعا من بنود داخل وخارج بالتاريخ المتوقع فعلا ونسبة ثقة وتكرار مرة واحدة او اسبوعي او شهري بعدد مرات واضح، مع رصيد بداية تلقائي من اخر معدود لكل فرع او يدوي، وحد امان، وادنى رصيد واول اسبوع ينزل تحته، وايام تغطية بمتوسط المدفوعات اليومية، وسيناريوهات تاخير المقبوضات 7 ايام او زيادة المدفوعات 10% او الضغط المزدوج من دون تغيير البيانات. وتوزيع النقدية المعدودة على اهداف بمستهدف ومخصص وتاريخ احتياج واولوية حتى يظهر غير الموزع صريحا. البنود والاهداف لها نموذج وجدول وتعديل وحذف واستيراد وتصدير وترحيل v4 الى v5 وJSON اصدار 5 وفحوصات صفرية جديدة. ملف Excel الانجليزي اصبح 18 ورقة: Home اولا، تفاصيل بنود التوقع ومرات تكرارها والاسابيع الثلاثة عشر والاهداف قبل Summary، وGuide اخيرا.
>
> **الإصدار 4 — 31/12/2026:** قطع برقم اخر سند، ومقبوضات ومدفوعات غير مرحلة تعدل المتوقع قبل حساب الفرق، وشيكات داخل الخزنة وعهد خارجها تظهر منفصلة ولا تضاف الى النقدية المعدودة مع اجمالي مساءلة يثبتها، ونوع عد يومي او مفاجئ او تسليم بشاهد مستقل ومفاتيح واختام، وجدول تفاصيل رقابة العد والقطع قبل ملخص الرقابة، ومؤشرات للعد المفاجئ والقطع الناقص والشيكات المنفصلة والعهد الخارجية، وسجل طلبات عهدة بطالب وقسم وغرض ومبلغ وتواريخ طلب واحتياج واستحقاق ومعتمد غير الطالب وحالة مطلوب او معتمد او مصروف او مسوى ومتأخرة تلقائيا بعد الاستحقاق ومبلغ مسوى ومتبقي، مع نموذج وجدول واستيراد وتصدير وترحيل بيانات v3 الى v4 وJSON اصدار 4. ملف Excel المرافق اصبح بالانجليزية: Home اولا، اوراق التفاصيل، ثم Summary، وGuide اخيرا، بهوية navy وteal واصفر للادخال وازرق للمعادلات وفحوصات صفرية.
>
> **الإصدار 3 — 29/12/2026:** عد من دون رؤية المبلغ المتوقع أولا، مع مراجع ثان وإعادة عد، ووردية ودرج ونقدية متبقية لليوم التالي وإيداع مقترح ورقم كيس الإيداع، حد مسموح به لتصنيف الفرق فقط، ومتابعة للفرق بمسؤول وموعد استحقاق وحالة وتصنيف، تحليل كل أمين خزينة، ومتابعة التحويلات التي لم يثبت ظهورها بمستند ومعتمد، وعهدة مصروفات نثرية ثابتة بسندات وإيصال وحد صرف واستعاضة، ووضع ليلي محفوظ، ونقل البيانات القديمة كما هي ونسخ v2، واستيراد وتصدير للعهد والسندات. ويبقى من v2: بداية من دون بيانات، بيانات SAMPLE تجريبية اختيارية، مسح بكتابة «مسح»، استيراد بمراجعة قبل الإضافة وأخطاء مرقمة برقم الصف، Excel محلي، JSON بتحقق، قفل شهر ودليل عربي.
>
> **الإصدار 2 — 27/12/2026:** بداية من دون بيانات للاستخدام الحقيقي، بيانات SAMPLE تجريبية اختيارية مكتوب عليها SAMPLE بوضوح، مسح بتأكيد مزدوج وكتابة «مسح»، فروع قابلة للإضافة، استيراد Excel بصيغة xlsx أو xls نصي وCSV للإغلاقات والحركات بعناوين عربية أو إنجليزية ومراجعة قبل الإضافة وأخطاء مرقمة برقم الصف، تصدير تقرير Excel منسق يبنى محليا عمل وCSV، نسخة احتياطية JSON واستعادة بتحقق، محضر تسليم وتوقيعات أمين ومشرف ومستلم مع سبب العجز أو الفائض وملحوظات، قفل شهر وفتح بسبب موثق وسجل تدقيق، دليل عربي، وإصلاح خروج أرقام المؤشرات. البيانات تحفظ محليا في المتصفح فقط وغير مضمونة الحفظ، فاحفظ نسخة احتياطية JSON بانتظام.

## لمن هذا النظام؟

- **أمين خزينة فرع** يعد نقديته آخر اليوم ويريد إثبات أن المعدود يساوي ما يجب أن يكون في الخزنة.
- **مشرف / محاسب فروع** يراجع إغلاقات عدة فروع، يتابع العجز والفائض وقوائم الإغلاق الناقصة، ويعتمد قبل أي تسوية.
- **متعلم محاسبة / Excel** يريد مثالا واحدا متسقا: من الحركة إلى عد الفئات إلى الإغلاق إلى فحوصات الفرق الصفري.

## العرض التجريبي المباشر

🔗 **Live demo:** https://ahmedezzat72.github.io/cash-treasury-daily-control/

يعمل مباشرة من رابط العرض الحي أعلاه، أو افتح `index.html` في المتصفح — ملف واحد، عربي RTL، **من دون أي مكتبات خارجية**، ويحفظ تعديلاتك في متصفحك فقط (حفظ محلي في المتصفح). التصميم متجاوب مع الهاتف (Android/iPhone) والتابلت/iPad بالوضعين واللابتوب والديسكتوب (320–1440px) دون فيض أفقي أو تداخل، والجداول العريضة تمرر داخل حاوياتها، وأهداف اللمس 44px فأكثر.

## المزايا حسب الوحدة

| الوحدة | ما تفعله |
|---|---|
| 🎛️ فلاتر الفرع واليوم | فرع، يوم، حالة إغلاق (مطابق/عجز/فائض/قائمة ناقصة)، نوع حركة، بحث — تحدث المؤشرات والرسوم والجداول معا |
| 📊 المؤشرات والرسوم | مقبوضات/مدفوعات/تحويلات، متوقع ومعدود، صافي الفروق وإجماليها من دون إشارة، نسبة المطابقة واكتمال القوائم + رسما متوقع/معدود وتدفقات الفروع |
| 🧾 الإغلاقات اليومية | صف لكل فرع × يوم بمعادلة الإغلاق كاملة وحالة مطابقة فورية؛ إضافة/تعديل/حذف ومنع تكرار فرع × يوم |
| 💵 عد الفئات | 8 فئات (200 حتى 0.5 جنيه) بعدد وقيمة كل فئة؛ المعدود والفرق يتحدثان أثناء العد |
| ✅ قائمة الإغلاق | 5 بنود: عد بحضور الأمين، مطابقة إيصالات، إشعار إيداع/تحويل، اعتماد مشرف، إغلاق وتسليم مفتاح/ختم |
| 🔁 حركات الخزينة | مقبوضات ومدفوعات وتحويلات صادرة بفئة ومرجع؛ إضافة/تعديل/حذف كاملة |
| 🚨 تنبيهات الرقابة | كل عجز وفائض وقائمة ناقصة بتنبيه صريح — على كامل البيانات، لا يخفيها فلتر |
| 🛡️ فحوصات الفرق الصفري | فحوصات في الويب وExcel يجب أن تظهر 0.00: معادلة المتوقع والمعدل، المعدود من الفئات، صافي الفروق بعد التعديل، اجمالي المساءلة، متبقي طلبات العهدة، انواع العد، استمرارية الافتتاحي، حركة الفترة مع صافي غير المرحل، حركات بلا إغلاق، تكرار فرع × يوم |
| 🎯 متابعة الفرق والإيداع | حد مسموح به، خارج الحد المسموح به، مسؤول واستحقاق وحالة، تحليل أمين وملاحظة عن التكرار، تحويلات لم يثبت ظهورها وعمرها |
| 🔢 رقابة العد والقطع | تفاصيل كل إغلاق قبل الملخص: نوع العد، رقم اخر سند، غير المرحل، المتوقع المعدل، الفرق بعده، شيكات منفصلة، عهد خارج الخزنة، اجمالي المساءلة، شاهد ومفاتيح واختام |
| 🧾 طلبات العهدة | طالب وقسم وغرض ومبلغ وتواريخ طلب واحتياج واستحقاق، معتمد غير الطالب، حالة مطلوب/معتمد/مصروف/مسوى ومتأخرة تلقائيا، مسوى ومتبقي بفحص صفري |
| 🧾 العهدة النثرية | مبلغ ثابت + سندات مفتوحة وإيصال وحد صرف ومعتمد وفرق واستعاضة، والمستعاض لا يحسب ثانية |
| 🌙 الوضع الليلي | محفوظ محليا، تركيز ظاهر، أرقام جدولية وأهداف لمس 44px |
| 🔭 توقع 13 اسبوعا | داخل وخارج بالتاريخ المتوقع ونسبة ثقة وتكرار، اسابيع تفصيلية، ادنى رصيد واول نزول تحت حد الامان، سيناريوهات تاخير وزيادة وضغط من دون تغيير البيانات |
| 🎯 اهداف توزيع النقدية | مستهدف ومخصص ومتبقي وتغطية وتاريخ احتياج واولوية، وغير الموزع = اخر معدود مجمع − المخصص |
| 🗂️ البيانات | استيراد وتصدير إغلاقات وحركات وعهد نثرية وسندات وطلبات عهدة وبنود توقع واهداف، Excel وCSV وJSON اصدار 5 مع ترحيل v4، طباعة ومسح وحفظ محلي |

**بيانات SAMPLE:** 3 فروع خيالية × 3 أيام (من 21/12/2026 إلى 23/12/2026) = 9 إغلاقات و45 حركة و72 صف عد فئات و45 بند قائمة إغلاق (43 مكتملا) و4 طلبات عهدة. مقبوضات **183,250 ج**، مدفوعات **48,850 ج**، تحويلات صادرة **147,000 ج**. قبل التعديل: 5 إغلاقات مطابقة وعجزان وفائضان بمبلغ 50 ج. حركتان غير مرحلتين بمبلغ 50 ج لكل منهما تفسر احد العجزين واحد الفائضين، فيصبح بعد التعديل 7 إغلاقات مطابقة وعجز واحد وفائض واحد بمبلغ 50 ج — صافي الفروق بعد التعديل **0.00** وإجماليها من دون إشارة 100 ج، وخارج الحد المسموح به 25 ج إغلاقان. شيكات منفصلة 4,300 ج وعهد خارج الخزنة 1,150 ج واجمالي المساءلة 69,250 ج، وعد مفاجئ واحد وعد تسليم واحد ولا قطع ناقص. طلبات العهدة 9,500 ج، المسوى 3,300 ج، المتبقي 6,200 ج، وواحدة متأخرة بمتبقي 2,500 ج. أول افتتاحي 29,500 ج وآخر معدود 16,900 ج، وحركة الفترة تربطهما بفرق صفري. توقع SAMPLE يبدا 24/12/2026 برصيد 16,900 ج: داخل مرجح 292,500 ج وخارج مرجح 183,800 ج في 13 اسبوعا، وادنى رصيد 7,700 ج في الاسبوع الثاني تحت حد امان 10,000 ج، ورصيد نهاية الاسبوع 13 مبلغ 125,600 ج. اهداف التوزيع مستهدفها 40,000 ج والمخصص 11,500 ج وغير الموزع 5,400 ج.

## التواريخ والاستيراد والتصدير

- كل التواريخ تظهر وتصدر بصيغة **يوم/شهر/سنة**، مثل 21/12/2026.
- الاستيراد يقبل التاريخ بصيغة يوم/شهر/سنة، أو بصيغة سنة-شهر-يوم، أو خلية تاريخ حقيقية في Excel، وبعناوين أعمدة عربية أو إنجليزية.
- ملف Excel المصدر من التطبيق فيه ورقة «بيانات للاستيراد» تجمع الإغلاقات وحقول القطع والعد والحركات والعهد النثرية وسنداتها وطلبات العهدة وبنود التوقع واهداف التوزيع بعناوين عربية وتواريخ حقيقية منسقة يوم/شهر/سنة وأرقام محفوظة كأرقام، ويمكن استيرادها مرة أخرى من دون فقد الإجماليات. اوراق التقرير التفصيلية تأتي قبل ورقة «ملخص».
- ملفات CSV المصدرة بعناوين عربية وتواريخ يوم/شهر/سنة، ويقبل الاستيراد أيضا الملفات القديمة بعناوين إنجليزية.
- النسخة الاحتياطية الكاملة التي تشمل الإعدادات هي ملف JSON.
- ملف Excel القديم الثنائي بصيغة xls لا يمكن قراءته هنا؛ احفظه أولا بصيغة xlsx أو CSV ثم استورده.

## البدء السريع

**الويب:** افتح `index.html` في أي متصفح حديث على أي جهاز. جرب: اختر إغلاق «فرع الجامعة» بتاريخ 21/12/2026 لترى مدفوعات غير مرحلة 50 ج تفسر العجز قبل التعديل وشيكات منفصلة 2,500 ج وقائمة ناقصة اعتماد المشرف، ثم غير عدد فئة 50 في عد الفئات وشاهد الفرق بعد التعديل يتحرك فورا.

**Excel:** افتح `cash-treasury-daily-control.xlsx` — لا ماكرو ولا روابط خارجية. **الأصفر = إدخال، الأزرق = معادلة.** لإعادة بناء الملف:

```bash
python3 build_workbook.py            # يكتب cash-treasury-daily-control.xlsx بجانبه
python3 build_workbook.py out.xlsx   # أو مسار إخراج اختياري
```

**الاختبارات:**

```bash
python3 tests/run_tests.py
```

**بيانات CSV:** ملف `sample-data.csv` فيه حركات بيانات SAMPLE الخمس والأربعون بعناوين عربية وتواريخ يوم/شهر/سنة، بنفس أعمدة تصدير الويب واستيراده.

## منطق الحساب والافتراضات

- **المتوقع** = الافتتاحي + المقبوضات − المدفوعات − التحويلات الصادرة، لكل فرع × يوم ودرج على حدة.
- **المتوقع المعدل** = المتوقع + مقبوضات غير مرحلة − مدفوعات غير مرحلة، بعد تسجيل رقم اخر سند عند القطع ومراجعة الحركات غير المرحلة قبل الحكم على الفرق.
- **الشيكات والعهد الخارجية:** شيكات داخل الخزنة تعد منفصلة ولا تضاف الى النقدية المعدودة، والعهد خارج الخزنة تذكر منفصلة. اجمالي المساءلة = المعدود + الشيكات المنفصلة + العهد خارج الخزنة.
- **توقع 13 اسبوعا:** المرجح = المبلغ × نسبة الثقة. البند الاسبوعي يضاف كل 7 ايام والشهري في اليوم نفسه من الشهر التالي مع مراعاة نهاية الشهر. المتوقع والمؤكد فقط يدخلان التوقع، والتم فعلا والملغي يبقيان ظاهرين ولا يحسبان. السيناريو حساب عرض فقط ولا يعدل البنود.
- **اهداف التوزيع:** المخصص لا ينقل النقدية. غير الموزع = اخر معدود لكل فرع مجمعا − مجموع المخصص، والسالب تحذير ان التخصيص زاد على الموجود.
- **طلبات العهدة:** المتبقي = مبلغ الطلب − المسوى. المعتمد غير الطالب عند الاعتماد او الصرف، والمسوى لا يزيد على مبلغ الطلب، والمصروف غير المسوى بعد تاريخ الاستحقاق يظهر متأخرا تلقائيا.
- **التحويلات الصادرة** = إيداع بنكي أو تحويل للخزنة الرئيسية؛ التحويل الوارد يسجل ضمن المقبوضات بفئته، حتى تبقى معادلة الإغلاق واحدة وصريحة.
- **المعدود** لا يكتب رقمًا واحدًا أبدًا — هو دائما مجموع (الفئة × العدد) لفئات 200/100/50/20/10/5/1/0.5 جنيه.
- **الفرق بعد التعديل** = المعدود − المتوقع المعدل. النظام **لا يسوي** العجز أو الفائض تلقائيًا؛ يظهره ويطلب تفسيرًا واعتماد مشرف.
- **الاستمرارية:** افتتاحي اليوم لكل فرع = معدود أمس لنفس الفرع، وفحص الفرق الصفري يثبتها.
- عملة واحدة (جنيه) وخزنة واحدة لكل فرع في هذا النموذج التعليمي؛ لا تحويل عملات ولا خزنات فرعية متعددة.

## أوراق ملف Excel — 18 ورقة انجليزية، Home اولا والتفاصيل قبل Summary والدليل اخيرا

| Sheet | Content |
|---|---|
| Home | Links to every sheet and the start order, with Back to Home on every other sheet |
| Settings | Branches, denominations, transaction types, tolerance, float left, cash build up limit and SAMPLE period |
| Daily Closings | 30 rows (9 SAMPLE + spare): receipts, payments and counted by SUMIFS, expected, unposted items, adjusted expected, variance, separate cheques, custody outside safe, total accountability, count type, last voucher, witness, keys and seals |
| Treasury Transactions | 90 rows (45 SAMPLE + spare) with branch, type and positive amount validation |
| Denomination Count | 144 rows (72 SAMPLE + spare): value = denomination x quantity |
| Closing Checklist | 90 rows (45 SAMPLE + spare): 5 items for every closing, Yes or No |
| Handover Signatures | Custodian, supervisor, receiver, expected, adjusted, counted, variance, separate items, accountability, count type, cut off, witness, keys and seals, signature cells |
| Count Control | Detail table for every closing before Summary: cut off, unposted items, adjusted expected, variance, separate cheques, custody outside safe and accountability |
| Variance and Deposit Follow Up | Tolerance flag, follow up owner and status, float left, proposed deposit and transfers not yet appeared |
| Petty Cash Funds | Fixed imprest, counted, open vouchers, expected, difference, replenishment, receipt and limit flags |
| Petty Cash Vouchers | Payout vouchers with receipt, approver, status and replenished date |
| Custody Requests | Requester, department, purpose, amount, request, needed and due dates, approver, status, settled, remaining and derived overdue status |
| Cash Forecast Items | Expected date, in or out, amount, confidence, weighted amount, repeat, occurrences, status and owner |
| Forecast Occurrences | Every occurrence expanded by formula: weekly plus 7 days, monthly EDATE, weighted amount from the item |
| 13 Week Forecast | Week detail: opening, weighted in, weighted out, net, closing and safety buffer flag |
| Cash Envelopes | Goal target, assigned, remaining, coverage, needed date and priority |
| Summary | KPI cards, branch summary and zero difference checks, after all detail sheets |
| Guide | Purpose, formulas, cut off, separate items, count types, custody requests and honest scope — last sheet |

كل الأوراق بهوية navy وteal على خلفية فاتحة، واعداد طباعة A4 (ملاءمة للعرض، عناوين متكررة في الجداول)، تجميد صفوف، وفلاتر، وتنسيق شرطي للعجز والفائض والبنود غير المكتملة وطلبات العهدة المتأخرة. الاصفر ادخال والازرق معادلة.

## حدود النظام بوضوح

نظام **صممه محاسب** (منطق الإغلاق اليومي والرقابة والفحوصات) كعرض ويب تفاعلي وملف Excel ببيانات SAMPLE، وبني **بمساعدة أدوات ذكاء اصطناعي** في كتابة الكود. ليس نظام خزينة مصرفيا، لا يتصل بأي بنك أو حساب حقيقي، ولا يغني عن اعتماد المشرف ومراجعة المحاسب للفروق قبل أي قيد تسوية. لا تدخل بيانات نقدية حقيقية في نسخة العرض العامة.

## English summary

**SafeDay v5** is an Arabic RTL daily branch treasury control suite (single-file web app + 18-sheet English Excel companion: Home first, detail sheets, Summary after the details, Guide last) built entirely on fictional SAMPLE data. Each branch, day and drawer closes with one explicit equation — opening + receipts − payments − outgoing transfers = expected cash — then cut off last voucher number and unposted receipts and payments produce adjusted expected cash, compared against cash counted denomination by denomination (200 down to 0.5 EGP). Cheques inside the safe and custody outside the safe stay separate from counted cash and appear only in total accountability (counted + separate cheques + custody outside). Daily, surprise and handover counts carry an independent witness and keys and seals. A custody request register tracks requester, department, purpose, amount, request, needed and due dates, an approver different from the requester, requested, approved, paid and settled status with derived overdue, settled amount and remaining balance. The seed (3 branches x 3 days, 45 transactions, 4 custody requests) totals 183,250 EGP receipts, 48,850 payments and 147,000 transfers; two unposted 50 EGP items explain one shortage and one surplus, leaving seven exact closings, one −50 shortage and one +50 surplus after adjustment (net 0.00), separate cheques 4,300, custody outside 1,150, accountability 69,250, and custody remaining 6,200 with one overdue request. v5 adds a rolling 13-week cash forecast from expected in and out items by expected date, confidence weighting and once, weekly or monthly repeats, with safety buffer, lowest closing cash, first week below the buffer and late-receipt, higher-payment and combined stress scenarios that never change the base items, plus cash envelopes that assign counted cash to named goals and show unassigned cash plainly. SAMPLE forecast from 24/12/2026 opens at 16,900 EGP, weighted in 292,500, weighted out 183,800, lowest closing 7,700 in week 2 and week 13 closing 125,600; envelopes target 40,000, assigned 11,500 and unassigned 5,400. Blind count with second verifier, tolerance and variance follow-up, deposit proof tracking, imprest petty cash, dark mode, Excel, CSV and JSON v5 import and export with v4 migration, print and localStorage are included. Accountant-designed, AI-assisted build; not a banking system and not connected to any bank.

## وصف المستودع المقترح (GitHub)

- **Description:** Arabic RTL daily branch treasury control — denomination counts, cut off and adjusted expected cash, custody requests, 13-week confidence-weighted cash forecast with scenarios, cash envelopes and zero-difference checks. Web + Excel, SAMPLE data.
- **Topics:** `accounting`, `treasury`, `cash-management`, `cash-count`, `branch-accounting`, `excel`, `arabic`, `rtl`, `small-business`, `finance`
- **Homepage:** https://ahmedezzat72.github.io/cash-treasury-daily-control/

## المؤلف والروابط

- **Ahmed Ezzat Ahmed** — محاسب، Cairo & Remote
- صفحة Ahmed Ezzat Ahmed: https://ahmedezzat72.github.io/
- GitHub: https://github.com/ahmedezzat72
- رابط تجربة التطبيق: https://ahmedezzat72.github.io/cash-treasury-daily-control/

## الترخيص

MIT — استخدمه وعدله بحرية مع الاحتفاظ بإشارة المصدر. البيانات التجريبية خيالية ولا تمثل أي جهة حقيقية.
