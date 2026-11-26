Place your Excel workbook (.xlsx or .xls) or a CSV export in this folder. The first sheet can use either of these layouts:

- A question table with headers such as No., Topic, Question, Option A, Option B, Option C, Option D, Answer.
- Repeated section titles followed by tables with headers such as No., Question, A, B, C, D, Answer. The section title is used as the topic.

Header wording and column order can vary. The quiz reads the first worksheet and finds the question tables in it.

Run `npm start` from the project root, then open the URL printed in the terminal. The home page shows topics from every workbook. The Vercel build also discovers these files automatically.
