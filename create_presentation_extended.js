// Add current directory to node path for local node_modules resolution
process.env.NODE_PATH = __dirname + '/node_modules:' + (process.env.NODE_PATH || '');
require('module').Module._initPaths();

const pptxgen = require('pptxgenjs');
const html2pptx = require('./html2pptx.js');
const path = require('path');
const fs = require('fs');

async function createPresentation() {
  const pptx = new pptxgen();
  pptx.layout = 'LAYOUT_16x9';
  pptx.author = 'AI-PMO Project';
  pptx.title = 'AI-PMO Severoavtodor Executive Presentation';

  const slidesDir = path.join(__dirname, 'slides_extended');
  const files = fs.readdirSync(slidesDir)
    .filter(f => /^slide\d+\.html$/.test(f))
    .sort((a,b) => {
      const na = parseInt(a.match(/\d+/)[0], 10);
      const nb = parseInt(b.match(/\d+/)[0], 10);
      return na - nb;
    });

  const slides = [];
  for (const file of files) {
    const htmlFile = path.join(slidesDir, file);
    const { slide, placeholders } = await html2pptx(htmlFile, pptx);
    slides.push({ slide, placeholders });
    console.log(`✓ ${file} created`);
  }

  const outputPath = path.join(__dirname, '..', 'AI_PMO_Severoavtodor_Executive_Presentation_2026.pptx');
  await pptx.writeFile({ fileName: outputPath });
  console.log(`\n✓ Presentation saved: ${outputPath}`);
  console.log(`✓ Total slides: ${slides.length}`);
}

createPresentation().catch(error => {
  console.error('Fatal error:', error);
  process.exit(1);
});
