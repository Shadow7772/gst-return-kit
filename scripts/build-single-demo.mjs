import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { posix } from 'node:path';

const root = process.cwd();
const entry = 'assets/site.js';
const modules = new Map();

function resolveModule(from, spec) {
  return posix.normalize(posix.join(posix.dirname(from), spec));
}

function transformModule(id, code) {
  const exportNames = [];
  let output = code;

  output = output.replace(
    /^import\s+\{([\s\S]*?)\}\s+from\s+['"]([^'"]+)['"];?/gm,
    (match, names, spec) => {
      const target = resolveModule(id, spec);
      const bindings = names
        .split(',')
        .map((name) => name.trim())
        .filter(Boolean)
        .map((name) => {
          const alias = name.split(/\s+as\s+/);
          return alias.length === 2 ? alias[0] + ': ' + alias[1] : alias[0];
        })
        .join(', ');
      return 'const { ' + bindings + ' } = __require(' + JSON.stringify(target) + ');';
    }
  );

  output = output.replace(
    /^export\s+(async\s+function|function|const)\s+([A-Za-z_$][\w$]*)/gm,
    (match, kind, name) => {
      exportNames.push(name);
      return kind + ' ' + name;
    }
  );

  if (exportNames.length) {
    output += '\n' + exportNames.map((name) => 'exports.' + name + ' = ' + name + ';').join('\n') + '\n';
  }

  return output;
}

function collect(id) {
  if (modules.has(id)) return;
  const filename = posix.join(root, id);
  const code = readFileSync(filename, 'utf8');

  const imports = [];
  const importPattern = /^import\s+\{[\s\S]*?\}\s+from\s+['"]([^'"]+)['"];?/gm;
  let match;
  while ((match = importPattern.exec(code))) imports.push(match[1]);

  modules.set(id, transformModule(id, code));
  for (const spec of imports) collect(resolveModule(id, spec));
}

function safeInline(value) {
  return value.replace(/<\/script/gi, '<\\/script');
}

collect(entry);

const definitions = Array.from(modules.entries())
  .map(([id, code]) =>
    '__modules[' + JSON.stringify(id) + '] = function (module, exports, __require) {\n' +
    code +
    '\n};'
  )
  .join('\n\n');

const bundle = [
  '(function () {',
  "  'use strict';",
  '  const __modules = {};',
  definitions,
  '  const __cache = {};',
  '  function __require(id) {',
  '    if (__cache[id]) return __cache[id].exports;',
  '    const module = { exports: {} };',
  '    __cache[id] = module;',
  '    const factory = __modules[id];',
  "    if (!factory) throw new Error('Missing bundled module: ' + id);",
  '    factory(module, module.exports, __require);',
  '    return module.exports;',
  '  }',
  '  __require(' + JSON.stringify(entry) + ');',
  '})();'
].join('\n');

const demoNames = ['sample-gstr1.json', 'sample-gstr2b.json', 'sample-gstr3b.json'];
const demoData = {};
for (const name of demoNames) {
  demoData[name] = JSON.parse(readFileSync(posix.join(root, 'demo', name), 'utf8'));
}

let html = readFileSync('index.html', 'utf8');
const css = readFileSync('assets/site.css', 'utf8');
const icon = readFileSync('icons/icon-32.png').toString('base64');
const ogImage = readFileSync('assets/og-image.png').toString('base64');

function replaceOnce(source, search, replacement, label) {
  if (!source.includes(search)) throw new Error('Could not find ' + label + ' in index.html');
  return source.replace(search, () => replacement);
}

html = replaceOnce(
  html,
  '  <link rel="stylesheet" href="assets/site.css">',
  '  <style>\n' + css.replace(/<\/style/gi, '<\\/style') + '\n  </style>',
  'stylesheet link'
);

html = replaceOnce(
  html,
  '  <script type="module" src="assets/site.js"></script>\n',
  '',
  'module script'
);

html = replaceOnce(
  html,
  '  <script>\n    window.addEventListener(\'load\'',
  '  <script>window.__GST_SINGLE_FILE__ = true;</script>\n  <script>\n    window.addEventListener(\'load\'',
  'boot fallback script'
);

html = html.replace(
  '<strong>The interactive demo needs a local server.</strong>',
  '<strong>The single-file demo could not start its bundled JavaScript.</strong>'
);

html = html.replace(
  'Opening <code>index.html</code> directly blocks ES modules and the live demo. Run <code>start-demo.bat</code> or <code>python -m http.server 8080</code>, then open <a href="http://localhost:8080">http://localhost:8080</a>.',
  'Open the browser console for the failure. This file is self-contained and should run offline without a server.'
);

html = html.replace(
  'href="icons/icon-32.png"',
  'href="data:image/png;base64,' + icon + '"'
);

html = html.split('content="assets/og-image.png"').join(
  'content="data:image/png;base64,' + ogImage + '"'
);

const embeddedData = safeInline(JSON.stringify(demoData));
const inlineBundle = safeInline(bundle);

const injection =
  '  <script>\n' +
  '    window.__GST_DEMO_DATA__ = ' + embeddedData + ';\n' +
  '  </script>\n' +
  '  <script>\n' +
  inlineBundle +
  '\n  </script>\n';

html = replaceOnce(html, '</body>', injection + '</body>', 'body close');

mkdirSync('dist', { recursive: true });
const output = 'dist/gst-return-kit-demo.html';
writeFileSync(output, html);
const bytes = Buffer.byteLength(html);
console.log('Wrote ' + output + ' (' + (bytes / 1024).toFixed(1) + ' KB)');
console.log('Bundled modules: ' + modules.size);
console.log('Embedded demo files: ' + demoNames.length);
