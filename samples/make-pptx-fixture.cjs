const pptxgen = require('pptxgenjs');
const fs = require('fs');
const path = require('path');

(async () => {
  const pptx = new pptxgen();
  pptx.layout = 'LAYOUT_16x9';
  pptx.title = 'OOXML Fidelity Kit PPTX Sample';
  pptx.author = 'OOXML Fidelity Kit';

  const s1 = pptx.addSlide();
  s1.addText('Quarterly Review', { x: 0.5, y: 1.6, w: 9, h: 1.1, fontSize: 36, bold: true, color: '1F4E79', align: 'center' });
  s1.addText('OOXML Fidelity Kit · 原始标题', { x: 0.5, y: 2.9, w: 9, h: 0.7, fontSize: 18, color: '555555', align: 'center' });
  s1.addNotes('Speaker notes: keep this untouched.');

  const s2 = pptx.addSlide();
  s2.addText('Highlights', { x: 0.5, y: 0.35, w: 8.8, h: 0.8, fontSize: 30, bold: true, color: '1F4E79' });
  s2.addText([
    { text: 'Native OOXML ', options: { bold: true, color: 'C00000' } },
    { text: 'text stays editable.', options: {} },
  ], { x: 0.7, y: 1.35, w: 8.4, h: 0.6, fontSize: 20 });
  s2.addText([
    { text: 'Bullet one', options: { bullet: true } },
    { text: 'Bullet two with ', options: { bullet: true } },
    { text: 'italic run', options: { italic: true, color: '2E75B6' } },
    { text: ' and plain tail.', options: { bullet: true } },
  ], { x: 0.8, y: 2.15, w: 8.0, h: 1.1, fontSize: 18 });
  s2.addText('Second paragraph in same box', { x: 0.8, y: 3.45, w: 8.0, h: 0.6, fontSize: 16, color: '666666' });
  s2.addNotes('Notes for slide 2');

  const s3 = pptx.addSlide();
  s3.addText('Metrics', { x: 0.5, y: 0.35, w: 8.8, h: 0.8, fontSize: 30, bold: true, color: '1F4E79' });
  s3.addTable([
    [
      { text: 'Metric', options: { bold: true, fill: 'D9EAF7' } },
      { text: 'Value', options: { bold: true, fill: 'D9EAF7' } },
      { text: 'Note', options: { bold: true, fill: 'D9EAF7' } },
    ],
    [{ text: 'Fidelity' }, { text: 'High' }, { text: 'Byte-preserving parts' }],
    [{ text: 'Format' }, { text: 'PPTX' }, { text: 'Editable text + tables' }],
  ], { x: 0.6, y: 1.5, w: 8.7, h: 2.4, fontSize: 16, border: { pt: 1, color: 'BFBFBF' }, colW: [2.4, 2.0, 4.3] });
  s3.addText('Footer stays intact', { x: 0.6, y: 4.5, w: 8.7, h: 0.5, fontSize: 12, color: '888888', align: 'right' });
  s3.addNotes('Notes for slide 3');

  const out = path.join(__dirname, 'pptx_real.pptx');
  const data = await pptx.write({ outputType: 'nodebuffer' });
  fs.writeFileSync(out, data);
  console.log('wrote', out, data.length);
})();
