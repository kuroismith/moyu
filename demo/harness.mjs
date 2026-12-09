// Builds dist/harness/: the demo pages with the userscript inlined, so the
// spreadsheet UI can be exercised without touching a live forum.
// Usage: node demo/harness.mjs   then serve dist/harness on any static server.
import { readFile, writeFile, mkdir, copyFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const root = join(here, '..');
const out = join(root, 'dist', 'harness');

const userscript = await readFile(join(root, 'stage1st-sheets.user.js'), 'utf8');
const inline = `<script>\n${userscript.replace(/<\/script/gi, '<\\/script')}\n</script>\n`;

const patched = async (page) => {
  const html = await readFile(join(here, page), 'utf8');
  return html.includes('</body>') ? html.replace('</body>', `${inline}</body>`) : html + inline;
};

// Aliases the fixtures link to, so in-page navigation resolves against the
// same static directory without a rewrite proxy.
await mkdir(out, { recursive: true });
const forum = await patched('forum.html');
const thread = await patched('thread.html');
for (const name of ['forum.html', 'forum.php', 'forum-6-1.html']) {
  await writeFile(join(out, name), forum);
}
// Every thread link in the fixture resolves to the same thread page, so any
// row can be opened without a rewrite proxy.
const threadFiles = new Set(['thread.html']);
for (const page of ['forum.html', 'thread.html']) {
  for (const match of (await readFile(join(here, page), 'utf8')).matchAll(/href="(thread-\d+-\d+-\d+\.html)"/g)) {
    threadFiles.add(match[1]);
  }
}
for (const name of threadFiles) {
  await writeFile(join(out, name), thread);
}
await copyFile(join(here, 'forum.html'), join(out, 'plain-forum.html'));
console.log('built', out);
