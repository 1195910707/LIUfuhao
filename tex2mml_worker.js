'use strict';

const readline = require('readline');
const temml = require('temml');

/**
 * Normalize outer LaTeX environments that Temml may handle better
 * when unwrapped or mapped to inner aligned/gathered equivalents.
 */
function normalizeTex(tex, display) {
  let s = (tex || '').trim();
  // Unwrap \begin{equation} / \begin{equation*}
  const eqMatch = s.match(/^\\begin\{equation\*?\}([\s\S]*?)\\end\{equation\*?\}$/);
  if (eqMatch) {
    s = eqMatch[1].trim();
  }
  // Map \begin{align} / \begin{align*} -> \begin{aligned}
  s = s.replace(/\\begin\{align\*?\}/g, '\\begin{aligned}');
  s = s.replace(/\\end\{align\*?\}/g, '\\end{aligned}');
  // Map \begin{gather} / \begin{gather*} -> \begin{gathered}
  s = s.replace(/\\begin\{gather\*?\}/g, '\\begin{gathered}');
  s = s.replace(/\\end\{gather\*?\}/g, '\\end{gathered}');
  return s;
}

const rl = readline.createInterface({
  input: process.stdin,
  crlfDelay: Infinity,
});

rl.on('line', (line) => {
  const trimmed = line.trim();
  if (!trimmed) return;
  let req;
  try {
    req = JSON.parse(trimmed);
  } catch (err) {
    process.stdout.write(JSON.stringify({ id: null, ok: false, error: `Invalid JSON: ${err.message}` }) + '\n');
    return;
  }

  const id = req.id !== undefined ? req.id : null;
  const display = !!req.display;
  const rawTex = typeof req.tex === 'string' ? req.tex : '';

  try {
    const tex = normalizeTex(rawTex, display);
    const mathml = temml.renderToString(tex, {
      xml: true,
      displayMode: display,
      throwOnError: true,
      trust: false,
      annotate: false,
    });
    process.stdout.write(JSON.stringify({ id, ok: true, mathml }) + '\n');
  } catch (err) {
    process.stdout.write(
      JSON.stringify({
        id,
        ok: false,
        error: err && err.message ? err.message : String(err),
      }) + '\n'
    );
  }
});

rl.on('close', () => {
  process.exit(0);
});
