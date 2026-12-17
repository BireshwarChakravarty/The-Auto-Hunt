// Builds index.html from src/index.html by inlining code blocks.
//   <!--CODE:path/to/file|Title-->   inlines a repository file
//   <!--CODE:inline:text|Title-->    inlines literal text (Title may contain simple HTML)
// Run: node tools/build.mjs
import { readFileSync, writeFileSync } from 'node:fs';
const esc = s => s.replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const src = readFileSync('src/index.html', 'utf8');
const out = src.replace(/<!--CODE:([\s\S]*?)\|([^|]*?)-->/g, (_, ref, title) => {
  const text = ref.startsWith('inline:') ? ref.slice(7) : readFileSync(ref, 'utf8');
  const prog = ref.startsWith('inline:') || /\.(gs|ya?ml|js|mjs)$/.test(ref);
  return `<div class="code${prog ? ' prog' : ''}"><header><span>${title}</span><button class="copy" type="button">Copy</button></header><pre><code>${esc(text.trimEnd())}</code></pre></div>`;
});
if (out.includes('<!--CODE:')) throw new Error('Unresolved CODE marker');
writeFileSync('index.html', out);
console.log('index.html written,', out.length, 'bytes');
