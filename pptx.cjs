'use strict';
const fs = require('node:fs');
const path = require('node:path');
const {createPresentation, writePresentation} = require('./pptx-sdk.cjs');

function object(v, where) {
  if (!v || typeof v !== 'object' || Array.isArray(v)) throw Error(`${where}: expected object`);
}
function keys(v, allowed, where) {
  object(v, where);
  for (const key of Object.keys(v)) if (!allowed.includes(key)) throw Error(`${where}: unknown field ${key}`);
}
function positive(v, where) {
  if (typeof v !== 'number' || !Number.isFinite(v) || v <= 0) throw Error(`${where}: expected positive number`);
}
function xmlStrings(value, at = 'presentation') {
  if (typeof value === 'string') {
    for (const ch of value) {
      const c = ch.codePointAt(0);
      if (!(c === 9 || c === 10 || c === 13 || (c >= 0x20 && c <= 0xD7FF) ||
            (c >= 0xE000 && c <= 0xFFFD) || (c >= 0x10000 && c <= 0x10FFFF))) {
        throw Error(`${at}: character prohibited by XML 1.0`);
      }
    }
  } else if (Array.isArray(value)) {
    value.forEach((v, i) => xmlStrings(v, `${at}[${i}]`));
  } else if (value && typeof value === 'object') {
    for (const [k, v] of Object.entries(value)) {
      xmlStrings(k, `${at} field name`);
      xmlStrings(v, `${at}.${k}`);
    }
  }
}
function build(spec, base) {
  xmlStrings(spec);
  keys(spec, ['schema_version','width','height','author','subject','title','company','theme','slides'], 'presentation');
  if (spec.schema_version !== 1) throw Error('schema_version must be 1');
  positive(spec.width, 'width'); positive(spec.height, 'height');
  if (spec.width < 1 || spec.width > 56 || spec.height < 1 || spec.height > 56) throw Error('slide width and height must be 1..56 inches');
  if (!Array.isArray(spec.slides) || !spec.slides.length) throw Error('slides must be a nonempty array');
  const ppt = createPresentation();
  ppt.defineLayout({name:'CUSTOM', width:spec.width, height:spec.height}); ppt.layout = 'CUSTOM';
  for (const key of ['author','subject','title','company']) {
    if (spec[key] !== undefined) {
      if (typeof spec[key] !== 'string') throw Error(`${key} must be a string`);
      ppt[key] = spec[key];
    }
  }
  if (spec.theme !== undefined) { object(spec.theme, 'theme'); ppt.theme = spec.theme; }
  spec.slides.forEach((page, index) => {
    keys(page, ['background','items','notes'], `slide ${index}`);
    if (!Array.isArray(page.items)) throw Error(`slide ${index}: items must be an array`);
    const slide = ppt.addSlide();
    if (page.background !== undefined) { object(page.background, 'background'); slide.background = page.background; }
    if (page.notes !== undefined) {
      if (typeof page.notes !== 'string') throw Error('notes must be a string');
      slide.addNotes(page.notes);
    }
    page.items.forEach((item, n) => {
      const at = `slide ${index} item ${n}`;
      object(item, at);
      const fields = {
        text:['kind','text','options'], table:['kind','rows','options'],
        shape:['kind','shape','options'], image:['kind','path','data','options'],
        chart:['kind','type','data','options']
      }[item.kind];
      if (!fields) throw Error(`${at}: unsupported kind ${item.kind}`);
      keys(item, fields, at);
      const opts = item.options ?? {}; object(opts, `${at} options`);
      for (const k of ['x','y','w','h']) {
        if (opts[k] !== undefined && (typeof opts[k] !== 'number' || !Number.isFinite(opts[k]))) throw Error(`${at}: ${k} must be finite`);
      }
      if (item.kind === 'text') {
        if (typeof item.text !== 'string' && !Array.isArray(item.text)) throw Error(`${at}: text must be string or rich text array`);
        slide.addText(item.text, opts);
      } else if (item.kind === 'table') {
        if (!Array.isArray(item.rows) || !item.rows.length || item.rows.some(r=>!Array.isArray(r)||!r.length)) throw Error(`${at}: invalid rows`);
        slide.addTable(item.rows, opts);
      } else if (item.kind === 'shape') {
        if (typeof item.shape !== 'string' || !ppt.ShapeType[item.shape]) throw Error(`${at}: unknown shape ${item.shape}`);
        slide.addShape(ppt.ShapeType[item.shape], opts);
      } else if (item.kind === 'image') {
        if (Boolean(item.path) === Boolean(item.data)) throw Error(`${at}: choose one of path or data`);
        if ('path' in opts || 'data' in opts) throw Error(`${at}: image source belongs outside options`);
        if (item.path) {
          if (typeof item.path !== 'string' || /^[a-z]+:\/\//i.test(item.path)) throw Error(`${at}: local image path required`);
          const image = path.resolve(base, item.path);
          if (!fs.statSync(image).isFile()) throw Error(`${at}: image is not a file`);
          slide.addImage({...opts, path:image});
        } else {
          if (typeof item.data !== 'string' || !/^data:image\/[^;]+;base64,/.test(item.data)) throw Error(`${at}: image data URI required`);
          slide.addImage({...opts, data:item.data});
        }
      } else {
        if (typeof item.type !== 'string' || !ppt.ChartType[item.type]) throw Error(`${at}: unknown chart type ${item.type}`);
        if (!Array.isArray(item.data) || !item.data.length) throw Error(`${at}: chart data required`);
        slide.addChart(ppt.ChartType[item.type], item.data, opts);
      }
    });
  });
  return ppt;
}
module.exports = {build};
if (require.main === module) (async () => {
  const [input, output] = process.argv.slice(2);
  if (!input || !output) throw Error('usage: node pptx.cjs SPEC.json OUTPUT.pptx');
  const start = process.hrtime.bigint();
  const ppt = build(JSON.parse(fs.readFileSync(input,'utf8')), path.dirname(path.resolve(input)));
  const bytes = await writePresentation(ppt, output);
  console.log(JSON.stringify({backend:'pptxgenjs', output, bytes, elapsed_ms:Number(process.hrtime.bigint()-start)/1e6}));
})().catch(e => { console.error(e.message); process.exitCode = 1; });
