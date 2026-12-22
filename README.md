# מסדר המסמכים (Office Organizer)

כלי קטן ל-Windows שמסדר מסמכי וורד ומצגות פאוורפוינט בלחיצה. שתי לשוניות:

- **וורד** - הסרת תאריכים ושעות מייצוא וואטסאפ (שתי גרסאות) וסידור פיסוק. העיצוב של הטקסט (הדגשות וכו') נשמר.
- **פאוורפוינט** - שינוי גובה או רוחב של התמונה המסומנת (בס"מ), עם מרכוז אופקי ואנכי אם רוצים.

הוא עובד על המסמך או המצגת הפתוחים (או קובץ שבוחרים / גוררים לחלון). **ביטול הפעולה האחרונה**: כפתור שמחזיר את מה שהכלי עשה.
הוא מסרב לבטל אם בינתיים נעשה שינוי אחר, כדי לא לבטל עבודה של המשתמש. בוורד אפשר גם Ctrl+Z (כל פעולה היא צעד אחד).

## הרצה מהקוד

```
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements-dev.txt
python app.py
```

דורש Microsoft Office מותקן ו-WebView2 (מותקן עם Windows 11 ועם Edge). בדיקות: `pytest`.

הממשק (`office_organizer/ui/`) נפתח גם בדפדפן בלי Office, עם נתוני דמה:
`office_organizer/ui/index.html?mock` (אפשר להוסיף `&doc`, `&undo`, `&ppt`, `&update=ready|downloading|error`).

## לוג ודוח תקלות

האפליקציה כותבת לוג ל-`%APPDATA%\OfficeOrganizer\logs\office-organizer.log` (מתגלגל, עד כ-1.5MB): סביבה (ווינדוס, WebView2,
רישום ההתקנה של Word/PowerPoint וערוץ Click-to-Run, הרשאות מנהל), כל קריאה מהממשק, שגיאות COM עם ה-HRESULT, שגיאות סקריפט
בדף ו-traceback של כל קריסה. אין בו תוכן של מסמכים, ושמות קבצים מופיעים רק כסיומת. אם האפליקציה לא נפתחת בכלל מוצגת הודעה עם
מיקום הלוג. בתחתית החלון הקישור **דוח תקלות** מאפשר להעתיק את הדוח ללוח (להדבקה בהודעה), לשמור אותו כקובץ בשולחן העבודה
או לפתוח את תיקיית הלוגים. שם המשתמש בנתיבים מוחלף ב-`%USERPROFILE%`.

## עדכונים אוטומטיים

האפליקציה בודקת בהפעלה ואחת ל-6 שעות את `latest.json` של ה-release האחרון ב-GitHub. עדכון שנמצא יורד ברקע,
נבדקת החתימה שלו (ed25519, המפתח הציבורי ב-`updater.py`), והוא מחליף את ה-exe במקום. האפליקציה לא מופעלת מחדש
לבד: מופיע באנר "הפעלה מחדש", או שהגרסה החדשה פשוט תיפתח בפעם הבאה. אפשר לכבות ("עדכון אוטומטי") ולבדוק ידנית.

### פרסום גרסה

1. פעם אחת: `python scripts/keygen.py` יוצר את מפתח החתימה ב-`~/.office-organizer/update.key` (לא בריפו! לשמור גיבוי -
   בלעדיו אי אפשר לפרסם עדכון שהעותקים הקיימים יקבלו) וכותב את המפתח הציבורי ל-`updater.py`.
2. מעלים את `__version__` ב-`office_organizer/version.py`, commit + push.
3. `python scripts/release.py` בונה (PyInstaller), חותם ומפרסם GitHub release עם `OfficeOrganizer.exe` ו-`latest.json`.
   `--dry` רק בונה בלי לפרסם. אפשר להעביר קובץ הערות (`notes.md`), אחרת ההערות נלקחות מהודעות ה-commit.

`scripts/make_icon.py` מצייר מחדש את `assets/icon.ico`.

## אתר ההורדה

`site/` הוא דף הנחיתה וההורדה: https://star69995.github.io/office-organizer/ (HTML/CSS/JS סטטי, בלי build).
`.github/workflows/pages.yml` מפרסם אותו ל-GitHub Pages בכל push ל-`main` או `master` שנוגע ב-`site/`.
כפתורי ההורדה ורשימת הגרסאות נטענים בדפדפן מ-GitHub Releases (הקובץ `OfficeOrganizer.exe` של כל גרסה, ההערות וה-SHA-256),
ולכן פרסום גרסה לא דורש שינוי באתר. תצוגה מקומית: `python -m http.server 5240 --directory site`.
צילומי המסך ב-`site/img/` נלקחים מהממשק במצב `?mock`, ו-`og.png` הוא חיתוך 1200x630 של הדף עצמו.

## מקור

האיחוד של "Word Organizer" (PySimpleGUI) ושל הכלי הישן לפאוורפוינט ("PowerPoint Actions").
