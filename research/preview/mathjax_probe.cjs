/* Research only: local SVG -> PNG for a prevalidated synthetic corpus. */
'use strict';
const fs = require('fs');
const path = require('path');
const root = path.resolve(process.argv[2]);
const mj = path.join(root, 'mathjax-full');
const sharp = require(path.join(root, 'sharp'));
const mjVersion = require(path.join(mj, 'package.json')).version;
const sharpVersion = require(path.join(root, 'sharp', 'package.json')).version;
if (mjVersion !== '3.2.1' || sharpVersion !== '0.34.1') throw Error('Use the measured research versions only');
const {mathjax} = require(path.join(mj, 'js/mathjax.js'));
const {TeX} = require(path.join(mj, 'js/input/tex.js'));
const {SVG} = require(path.join(mj, 'js/output/svg.js'));
const {liteAdaptor} = require(path.join(mj, 'js/adaptors/liteAdaptor.js'));
const {RegisterHTMLHandler} = require(path.join(mj, 'js/handlers/html.js'));
require(path.join(mj, 'js/input/tex/ams/AmsConfiguration.js'));
const adaptor = liteAdaptor();
RegisterHTMLHandler(adaptor);
const doc = mathjax.document('', {InputJax: new TeX({packages: ['base','ams'], maxBuffer: 16384,
    formatError: (_jax, error) => {throw error;}}), OutputJax: new SVG({fontCache:'none'})});
const cases = JSON.parse(fs.readFileSync(0, 'utf8'));
if (!Array.isArray(cases) || cases.length > 300) throw Error('Invalid synthetic corpus');
(async () => {
  const t0 = performance.now(), rows = [];
  for (const c of cases) {
    const start = performance.now();
    try {
      if (typeof c.latex !== 'string' || c.latex.length > 16384 || typeof c.inline !== 'boolean') throw Error('Invalid input');
      const node = doc.convert(c.latex, {display: !c.inline, em: 16, ex: 8});
      const svg = adaptor.firstChild(node);
      if (adaptor.kind(svg) !== 'svg') throw Error('Expected SVG');
      const viewBox = adaptor.getAttribute(svg, 'viewBox').split(/\s+/).map(Number);
      if (viewBox.length !== 4 || !viewBox.every(Number.isFinite) || viewBox[2] <= 0 || viewBox[3] <= 0) throw Error('Invalid viewBox');
      // MathJax units: 1000 per em. 12 pt * 5 px/pt = 60 px/em.
      const width = Math.max(1, Math.ceil(viewBox[2] * 0.06));
      const height = Math.max(1, Math.ceil(viewBox[3] * 0.06));
      if (width * height > 16000000) throw Error('Preview exceeds pixel limit');
      adaptor.setAttribute(svg, 'width', String(width));
      adaptor.setAttribute(svg, 'height', String(height));
      const source = adaptor.outerHTML(svg);
      if (source.length > 4000000 || /data-mml-node="merror"|<\s*(?:text|image|use|foreignObject|script|a)\b|\b(?:href|src)\s*=|url\s*\(/i.test(source)) throw Error('Unresolved glyph, error node or nonlocal SVG content');
      const glyphs = [...source.matchAll(/\bdata-c="([0-9A-F]+)"/gi)].map(m=>m[1]);
      if (!glyphs.length) throw Error('No MathJax glyph paths');
      const png = await sharp(Buffer.from(source), {limitInputPixels:16000000}).flatten({background:'#ffffff'}).png().toBuffer();
      rows.push({id:c.id, status:'PASS', ms:performance.now()-start, viewBox, glyphs, png:png.toString('base64')});
    } catch (e) {
      rows.push({id:c.id, status:'BLOCKED', ms:performance.now()-start, detail:String(e.message || e).slice(0,300)});
    }
  }
  process.stdout.write(JSON.stringify({mathjax:mjVersion, sharp:sharpVersion, node:process.version,
    elapsed_ms:performance.now()-t0, rows}));
})().catch(e => { console.error(String(e)); process.exitCode=1; });
