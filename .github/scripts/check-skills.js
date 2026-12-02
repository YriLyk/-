// Checks that skills-lock.json is valid JSON and every SKILL.md has name + description frontmatter.
const fs = require('fs'); const path = require('path');
let bad = 0;
if (fs.existsSync('skills-lock.json')) {
  try { JSON.parse(fs.readFileSync('skills-lock.json', 'utf8')); console.log('skills-lock.json OK'); }
  catch (e) { console.error('skills-lock.json: invalid JSON:', e.message); bad++; }
}
const dir = '.claude/skills';
for (const s of fs.existsSync(dir) ? fs.readdirSync(dir) : []) {
  const f = path.join(dir, s, 'SKILL.md');
  if (!fs.existsSync(f)) { console.error(`${s}: missing SKILL.md`); bad++; continue; }
  const m = fs.readFileSync(f, 'utf8').match(/^---\n([\s\S]*?)\n---/);
  const fm = m ? m[1] : '';
  for (const k of ['name', 'description'])
    if (!new RegExp(`^${k}:\\s*\\S`, 'm').test(fm)) { console.error(`${f}: missing "${k}" in frontmatter`); bad++; }
  if (!bad) console.log(`${f} OK`);
}
process.exit(bad ? 1 : 0);
