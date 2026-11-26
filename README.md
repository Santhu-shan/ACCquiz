# Quizroom

Quizroom is a static quiz site built from the Excel files in `source/`. The build copies the site and every `.xlsx`, `.xls`, or `.csv` workbook into `public/` and generates the workbook list. The generated `public/` folder is not committed; it is rebuilt for local use and deployment.

## Run locally

1. Put your quiz workbooks in `source/`.
2. Run `npm start` from this folder.
3. Open the URL printed in the terminal.

## Publish with GitHub and Vercel

1. Create a GitHub repository and push this project, including the `source/` folder. Do not upload the generated `public/` folder; it is ignored by Git and rebuilt during deployment.
2. In Vercel, choose **Add New → Project**, import the GitHub repository, and deploy with the included `vercel.json` settings.
3. When deployment finishes, copy the Production URL and share it with your friends. Keep deployment protection disabled for the Production deployment if you want anyone with the link to open it.

Vercel rebuilds the site and workbook list when you push later changes to the connected GitHub branch. The deployed workbook files are public to anyone who can access the quiz site.
"# ACCquiz" 
