'use strict';
const fs = require('node:fs');
const PptxGenJS = require('pptxgenjs');

function createPresentation() { return new PptxGenJS(); }
async function writePresentation(ppt, destination) {
  // PptxGenJS 4.0.1 writeFile({compression:true}) loses compression on
  // its nodebuffer branch. stream returns a complete compressed Buffer.
  const bytes = await ppt.stream({compression: true});
  fs.writeFileSync(destination, bytes, {flag: 'wx'});
  return bytes.length;
}
module.exports = {PptxGenJS, createPresentation, writePresentation};
