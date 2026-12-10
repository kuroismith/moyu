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
for (const name of ['forum.html', 'forum-6-1.html', 'forum-4-1.html', 'forum-38-1.html', 'forum-75-1.html', 'forum-101-1.html', 'forum-118-1.html']) {
  await writeFile(join(out, name), forum);
}
await writeFile(join(out, 'index.html'), await patched('index.html'));
// Discuz serves the board list on forum.php, which is the header logo target
// the script follows when the workbook opens on a board or thread page.
await writeFile(join(out, 'forum.php'), await patched('index.html'));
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

// A challenge page and a forum page whose first thread points at it, so the
// WAF-refusal path can be exercised offline.
await writeFile(join(out, 'challenge.html'), await patched('challenge.html'));
await writeFile(join(out, 'thread-999999-1-1.html'), await patched('challenge.html'));
const wafForum = (await readFile(join(here, 'forum.html'), 'utf8'))
  .replace(/(<a href=")thread-\d+-\d+-\d+(\.html" class="s xst">[^<]*墨水屏)/, '$1thread-999999-1-1$2');
await writeFile(join(out, 'forum-waf.html'), wafForum.replace('</body>', `${inline}</body>`));

// A thread whose subject contains 验证 must still mount and open normally.
const titleThread = (await readFile(join(here, 'thread.html'), 'utf8'))
  .replace(/<title>.*?<\/title>/, '<title>谷歌验证码收不到怎么办 - 综合灌水区 - Stage1st</title>')
  .replace(/id="thread_subject">[^<]*/, 'id="thread_subject">谷歌验证码收不到怎么办');
const titleForum = (await readFile(join(here, 'forum.html'), 'utf8'))
  .replace(/(<a href=")thread-\d+-\d+-\d+(\.html" class="s xst">[^<]*墨水屏)/, '$1thread-888888-1-1$2');
await writeFile(join(out, 'thread-888888-1-1.html'), titleThread.replace('</body>', `${inline}</body>`));
await writeFile(join(out, 'forum-title.html'), titleForum.replace('</body>', `${inline}</body>`));
await copyFile(join(here, 'forum.html'), join(out, 'plain-forum.html'));
console.log('built', out);
