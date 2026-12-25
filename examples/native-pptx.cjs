// SDK escape: full PptxGenJS, including features beyond the JSON adapter.
'use strict';
const {createPresentation, writePresentation} = require('../pptx-sdk.cjs');
(async () => {
  const ppt = createPresentation();
  ppt.layout = 'LAYOUT_WIDE';
  ppt.defineSlideMaster({title:'BRAND', background:{color:'17365D'},
    objects:[{text:{text:'TEAM • OFFICE',options:{x:0.5,y:0.25,w:8,h:0.4,color:'FFFFFF',fontSize:14}}}]});
  const slide = ppt.addSlide('BRAND');
  slide.addText('Bố cục do agent tự thiết kế', {x:0.7,y:2,w:12,h:1.5,fontFace:'Arial',fontSize:32,color:'FFFFFF'});
  slide.addNotes('Generated through the complete native PptxGenJS API.');
  if (!process.argv[2]) throw Error('Usage: node examples/native-pptx.cjs OUTPUT.pptx');
  await writePresentation(ppt, process.argv[2]);
})().catch(e => {console.error(e.message);process.exitCode=1;});
