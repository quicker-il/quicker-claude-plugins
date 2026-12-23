# Quicker - תבניות שומה וטופס שומה

סקילים לשמאי מקרקעין שעובדים ב-Quicker:

- **תבניות מסמכים** - הופך דוח שמאות בוורד (שומת מקרקעין, חוות דעת לבנק, היטל השבחה, מס שבח, ירושה
  ועוד) לתבנית מסמך של Quicker. העיצוב נשאר בדיוק כמו שהוא. במקומות שבהם הנתונים משתנים מדוח לדוח
  מוכנסים משתנים. מתווספים תנאים לקטעים שמופיעים רק לפעמים, לולאות לטבלאות חוזרות ותמונות. כל תבנית
  נבדקת בהפקה, גם על נתונים של פרויקטים אמיתיים.
- **טופס השומה של המשרד** - בונה ומעדכן את טופס השומה המותאם של המשרד. הבסיס הוא הדוחות שהמשרד כבר
  כותב, והטופס נבדק מול תקני השמאות, תקנות האתיקה ודרישות הבנקים והרשויות. כל שינוי מוצג לך לפני
  שהוא מתבצע, ואפשר להחזיר כל גרסה קודמת.
- **בקרת איכות לפני הפקה** - בודק תיק לפני שמפיקים את הדוח: הערות "לבדיקה" שיודפסו כמו שהן, ערכים
  שהטופס מסתיר, שדות שהתבנית מדפיסה ריקים, גוש/חלקה ושטחים שלא מתאימים לנסח, ביקור או נסח ישנים מ-3
  חודשים, ושטח לפי תקן 9.1 בדוחות שנחתמים מ-2027.
- **עסקאות השוואה** - טבלת השוואות לפי תקן 2.1 מעסקאות רשות המסים: אותה יד (יד שנייה לא מושווית ליד
  ראשונה מקבלן), עד שנתיים מהמועד הקובע, לפחות 3 עסקאות וסך התאמות עד 35%. השווי ומקדמי ההתאמה נשארים
  של השמאי.
- **ביקור בנכס ושטח לפי 9.1** - רשימת הביקור של המשרד לנכס הזה, חישוב שטחים, ושטח הדירה לפי תקן 9.1
  לצד 9.0.
- **מצב תכנוני וזכויות** - טיוטת פרק התכנון (תקן 6.1) ופרק הזכויות (תקן 7.1) עם מקור לכל קביעה, ורשימת
  מה שעוד חסר. תכנית שלא נקראה לא מסוכמת.
- **קליטת משרד חדש** - מהטופס דרך התבניות ועד בדיקת מוכנות אחת לכל התבניות של המשרד: "מוכן" או מה
  לתקן.

## מה צריך

- **חשבון Quicker פעיל והקונקטור של Quicker מחובר** (בלשונית **Connectors** של התוסף). בלי הקונקטור
  אין תבניות ואין שינויי טופס, כי שמות השדות נלקחים תמיד מהטופס החי של המשרד.
- **לשינוי טפסים בלבד:** הרשאה לעריכת הגדרות המשרד ב-Quicker. בנוסף, מנהל המשרד צריך להפעיל בהגדרות
  ה-MCP של Quicker את שני הכלים שכבויים כברירת מחדל: "יצירת טופס שומה לארגון" ו"ביצוע תוכנית שינויים
  בטופס שומה". בלי ההפעלה, Claude מכין את רשימת השינויים, ואפשר לבצע אותה ידנית בבונה הטפסים.
- הרצת קוד ויצירת קבצים מופעלות בחשבון Claude. בחשבון ארגוני זה תלוי בהגדרת המנהל.

## איך משתמשים

**תבנית:** מעלים לשיחה את קובץ הוורד וכותבים, למשל, "תהפוך את הדוח הזה לתבנית ל-Quicker". Claude
ישאל לאיזה טופס שומה התבנית מיועדת. בסוף מקבלים שני קבצים:
- קובץ `..._template.docx`, מוכן להעלאה ב-Quicker (הגדרות ← טפסי שומה מותאמים ← תבניות מסמכים).
- דוח מיפוי בעברית.

**טופס:** מעלים דוח או שניים של המשרד וכותבים, למשל, "תבנה לנו טופס לשומות לבנק לפי הדוח הזה" או
"מה חסר בטופס שלנו לתקן 19". Claude:
1. משווה את הדוח לטופס הקיים.
2. מציע שדות במקום הנכון, עם אפשרויות בחירה והנחיות ל-AI Fill. כל פרט נפתח רק בתשובה שהוא מתאר, ולכל
   בדיקה יש תשובה "לא נבדק".
3. מראה טבלת שינויים עם הסיבה לכל שינוי, ואת ההשפעה על פרויקטים ותבניות קיימים.
4. מבצע רק אחרי אישור שלך.

## מידע ופרטיות

- הקבצים שהעלית נשארים בסביבת העבודה של Claude. התוסף לא שולח אותם לשום מקום.
- התוסף עובד מול Quicker דרך הקונקטור, בהרשאות המשתמש שלך:
  - **קורא** את מבנה טופסי השומה, ואת נתוני התיקים שעובדים עליהם או שבודקים עליהם תבנית.
  - **כותב לטופסי השומה** של המשרד רק אחרי אישור מפורש שלך בשיחה. הגרסה הקודמת של הטופס נשמרת, ואפשר
    לשחזר אותה.
  - **כותב לתיק** רק כשמבקשים: תיקון שדה אחרי שאישרת את הערך, או שמירת סיכום ביקור. הכלים האלה כבויים
    כברירת מחדל, ומנהל המשרד מחליט אם להפעיל אותם בהגדרות ה-MCP של Quicker.
  - שינוי בטופס לא מוחק נתונים מהתיקים: שדה שמוציאים מהטופס מוסתר, והנתונים שבו נשמרים.
- לבדיקת תבנית, הסקיל מתקין בסביבת הקוד מ-npm את מנוע התבניות ש-Quicker משתמש בו (`easy-template-x`,
  `angular-expressions`, `jszip`, בגרסאות נעולות), ומרנדר את התבנית על נתוני דמה. אם אין גישה ל-npm,
  הבדיקה חלקית, והסקיל אומר זאת במפורש.

---

## English

Skills for Israeli real-estate appraisers on Quicker:

- **Document templates:** turns appraisal Word reports into Quicker document templates. The original
  design is kept; tags go where the data changes, with conditions, loops and images. Every template is
  linted and test-rendered - also with the data of real projects.
- **The office's appraisal form:** designs and updates the office's own Quicker appraisal form from the
  office's report formats. It is checked against the Israeli appraisal standards (1.1-22), the ethics
  regulations and bank and authority practice. Every change is a plan the user reviews and approves
  before Quicker applies it, and earlier versions can be restored.
- **Pre-production check:** what would go wrong in a project's report - review notes that print verbatim,
  values the form hides, empty fields the template prints, parcel and areas that differ from the extract,
  a visit or extract older than 3 months, the standard 9.1 area in reports signed from 2027.
- **Comparables:** a standard 2.1 table from Tax Authority deals - same hand, within 2 years, at least 3,
  total adjustments up to 35%. The value and the adjustments stay the appraiser's.
- **Visit and 9.1 area:** the office's visit checklist for the property, room areas, and the apartment
  area per standard 9.1 next to 9.0.
- **Planning and rights:** drafts of the planning (6.1) and rights (7.1) chapters with a source for every
  statement and what is still missing; an unread plan is never summarised.
- **Onboarding an office:** form, templates and one readiness gate over all the office's templates.

**Requirements:** the Quicker connector. Changing forms also requires the permission to edit the
office's settings, and the office must enable the form-editing tools in Quicker's MCP settings.

**Data:** the plugin works through the connector with your own permissions:
- It reads form structures, and the data of the projects you work on or test a template with.
- It writes to the office's own forms only after your explicit approval. The previous version of a form is
  always kept.
- It writes to a project only on request: a field, after you confirm its value, or a visit summary. The
  tools for this are off by default; the office's manager decides whether to enable them.
- Changing a form does not delete project data: a field taken off the form is hidden and its data is kept.

Your files stay in Claude's code execution environment. To test-render templates, the skill installs
pinned npm packages (`easy-template-x`, `angular-expressions`, `jszip`) in that environment. When npm
is not reachable it falls back to static checks and says so.
