const fs = require('node:fs');
const path = require('node:path');

const root = __dirname;
const output = path.join(root, 'public');
const source = path.join(root, 'source');
const frontendFiles = ['index.html', 'styles.css', 'theme.css', 'home-polish.css', 'blue-theme.css', 'app.js'];

fs.rmSync(output, { recursive: true, force: true });
fs.mkdirSync(path.join(output, 'source'), { recursive: true });

for (const filename of frontendFiles) {
  fs.copyFileSync(path.join(root, filename), path.join(output, filename));
}

const workbooks = fs.readdirSync(source)
  .filter(filename => /\.(xlsx|xls|csv)$/i.test(filename))
  .sort((a, b) => a.localeCompare(b));

for (const filename of workbooks) {
  fs.copyFileSync(path.join(source, filename), path.join(output, 'source', filename));
}

fs.writeFileSync(path.join(output, 'workbooks.json'), JSON.stringify(workbooks, null, 2) + '\n');
console.log(`Prepared ${frontendFiles.length} site files and ${workbooks.length} quiz workbooks in public/.`);
