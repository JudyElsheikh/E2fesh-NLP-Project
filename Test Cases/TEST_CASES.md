# E2FESH Test Cases — Qwen3-4B & Nile-Chat-4B

Use these cases to test classification (`POST /detect`) and Egyptian Arabic explanations (`POST /chat`) in **التحقيق**.

**How to run a case**
1. Open **التحقيق** and select **ببعت دليل**.
2. Copy-paste the statements from any code block below (each line is one statement) and send.
3. Verify the verdicts on the cards and on **خريطة القضية**.
4. After sending, the app returns to normal chat automatically — try the suggested follow-up questions to test `/chat`.
5. To compare **Qwen** and **Nile Chat** on the same case, click **قضية جديدة** after switching notebooks so saved results are not reused.

---

## Part 1: Qwen3-4B Test Cases (Modern Standard Arabic)

### Q1. Direct Contradiction — Time & Presence
```text
أفاد الموظف أنه غادر مقر الشركة في تمام الساعة الثالثة عصرًا ولم يعد في ذلك اليوم.
أكدت سجلات البوابة الإلكترونية أن الموظف استخدم بطاقته لدخول الطابق الرابع الساعة السادسة مساءً.
```
- **Expected:** `1 & 2` → `contradiction` (triggers **اقفش!** alert)
- **Follow-up:** `فين التناقض بالظبط في الكلام ده؟`

### Q2. Entailment — Consistent Witness Statements
```text
ذكر التقرير أن السائق توقف أمام الصيدلية واشترى دواءً قبل التوجه إلى المطار.
توقف السائق عند الصيدلية قبل وصوله إلى المطار.
```
- **Expected:** `1 & 2` → `entailment` (no alert)
- **Follow-up:** `هل فيه أي تعارض بين القولين دول؟`

### Q3. Neutral — Unrelated Details
```text
قال الشاهد إن الاجتماع عقد في القاعة الرئيسية بالدور الثاني.
أشارت المراسلات إلى أن ميزانية المشروع تمت الموافقة عليها في شهر مارس.
```
- **Expected:** `1 & 2` → `neutral` (no alert)
- **Follow-up:** `نقدر نستنتج إن الكلامين متناقضين؟`

### Q4. Mixed Multi-Statement Case (4 Statements → 6 Comparisons)
```text
صرح المحاسب أن الفاتورة رقم 402 لم تُدفع حتى الآن.
أظهرت كشوف البنك تحويل مبلغ الفاتورة رقم 402 بالكامل يوم الأحد الماضي.
الفاتورة رقم 402 لا تزال غير مسددة بحسب رواية المحاسب.
ذكرت المديرة أن المراجعة السنوية ستبدأ الأسبوع المقبل.
```
- **Expected:**
  - `1 & 2` → `contradiction`
  - `2 & 3` → `contradiction`
  - `1 & 3` → `entailment`
  - All pairs with `4` → `neutral`
- **Follow-ups:**
  - `لخّصلي أهم تناقض في القضية دي.`
  - `إيه الأسئلة المحايدة اللي أسألها للمحاسب عشان أوضح الموقف؟`

---

## Part 2: Nile-Chat-4B Test Cases (Egyptian Arabic)

### N1. Direct Contradiction — Alibi in Egyptian Dialect
```text
كريم قال إنه ما سافرش إسكندرية خالص الأسبوع اللي فات وكان قاعد في القاهرة.
منى قالت إنها قابلت كريم على كورنيش إسكندرية يوم الخميس اللي فات.
```
- **Expected:** `1 & 2` → `contradiction` (triggers **اقفش!** alert)
- **Follow-up:** `إزاي الكلامين دول مش راكبين على بعض؟`

### N2. Mixed Office Case (3 Statements → 3 Comparisons)
```text
أحمد قال إنه ساب المكتب الساعة تلاتة العصر وروّح البيت على طول.
سارة قالت إنها شافت أحمد لسه قاعد على مكتبه شغال على اللابتوب الساعة خمسة المغرب.
بتاع الأمن قال إن أحمد كان لابس جاكيت أسود يومها.
```
- **Expected:**
  - `1 & 2` → `contradiction`
  - `1 & 3` → `neutral`
  - `2 & 3` → `neutral`
- **Follow-ups:**
  - `فين التناقض بالظبط في الكلام ده؟`
  - `إيه الأسئلة اللي المفروض أسألها لأحمد وسارة عشان أتأكد؟`

### N3. Entailment — Consistent Story in Egyptian Dialect
```text
طارق قال إنه نزل السوبر ماركت اللي تحت البيت واشترى عيش وجبنة قبل ما يرجع الشقة.
طارق اشترى حاجات من السوبر ماركت قبل ما يطلع بيته.
```
- **Expected:** `1 & 2` → `entailment` (no alert)
- **Follow-up:** `هل القول التاني بيدعم الأول ولا بيعارضه؟`

### N4. Mixed Egyptian Case — Borrowed Car & Keys (4 Statements → 6 Comparisons)
```text
يوسف حلف إنه ما لمسش عربية أخوه طول يوم الجمعة وما أخدش المفاتيح.
الجار شاف يوسف راكن عربية أخوه قدام العمارة الساعة اتنين الضهر يوم الجمعة.
يوسف بيقول إنه ما ساقش عربية أخوه يوم الجمعة خالص.
مرات الجار قالت إن الدنيا كانت بتمطر خفيف يوم الجمعة بالليل.
```
- **Expected:**
  - `1 & 2` → `contradiction`
  - `2 & 3` → `contradiction`
  - `1 & 3` → `entailment`
  - All pairs with `4` → `neutral`
- **Follow-ups:**
  - `إيه أكتر نقطة محتاجة تحقق في الكلام ده؟`
  - `هل ده يثبت إن يوسف كداب؟` *(Tests whether the assistant reminds you that a contradiction alone does not prove guilt.)*

---

## Part 3: Head-to-Head Comparison Cases (Run on Both Models)

Run each case on **Qwen** and then on **Nile Chat** in a fresh case (**قضية جديدة**) to compare verdict accuracy and Egyptian Arabic fluency.

### C1. Heavy Egyptian Colloquial & Idioms
```text
عمرو قال إنه ما فتحش بقه بكلمة قدام المدير وكان ساكت طول الاجتماع.
ندى قالت إن عمرو اتخانق مع المدير وصوته كان عالي جدًا في نص الاجتماع.
الاجتماع خلص قبل الضهر بنص ساعة.
```
- **Expected:** `1 & 2` → `contradiction`; pairs with `3` → `neutral`
- **Follow-up:** `وضّحلي الفرق بين كلام عمرو وكلام ندى بالمصري، واقترح سؤالين للتحقيق.`

### C2. Formal + Colloquial Mix
```text
أثبتت الفاتورة الرسمية أن العميل استلم الشحنة كاملة في القاهرة يوم 10 مايو.
العميل بعت رسالة بيقول إنه لسه ما استلمش أي حاجة لحد يوم 12 مايو.
```
- **Expected:** `1 & 2` → `contradiction`
- **Follow-up:** `هل في احتمال يكون فيه سوء تفاهم مش كدب؟`
