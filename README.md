# Voice marks

Enter student marks by voice or by hand and export them to Excel or CSV. The app is in English, with an adjustable speech language for dictation.

- Add a class and paste its student list, one name per line. Lists and marks are stored in the browser on this device.
- Choose the speech language, tap the microphone, then say each student's name and mark. Arabic words and digits, including غائب for absent, are supported. Check the result before saving.
- Tap a grade or the absence button to correct it. Marks can be out of 10 or 20.
- Open **Export**, then **Download Excel** for a workbook with one sheet per class, or **Download CSV** for a plain-text table. Share buttons appear for file formats the browser can share. A browser download is requested, not confirmed, until you find it in Downloads. If the installed app does not download a file, try the same page in a regular Chrome tab.
- After the first load, manual entry and exports work offline. Voice recognition may require a connection. The browser's speech service receives audio to turn it into text, so test using made-up names and marks.

To run locally, use `python3 -m http.server 8000` and open `http://localhost:8000`. No export server or external libraries are used.
