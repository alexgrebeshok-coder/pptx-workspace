// Add current directory to node path for local node_modules resolution
process.env.NODE_PATH = __dirname + '/node_modules:' + (process.env.NODE_PATH || '');
require('module').Module._initPaths();

const pptxgen = require('pptxgenjs');
const html2pptx = require('./html2pptx.js');
const path = require('path');

async function createPresentation() {
    const pptx = new pptxgen();
    pptx.layout = 'LAYOUT_16x9';
    pptx.author = 'AI-PMO Project';
    pptx.title = 'AI-PMO: Интеллектуальное управление проектами';

    const slidesDir = path.join(__dirname, 'slides');

    // Create all slides
    const slides = [];
    for (let i = 1; i <= 12; i++) {
        const htmlFile = path.join(slidesDir, `slide${i}.html`);
        try {
            const { slide, placeholders } = await html2pptx(htmlFile, pptx);
            slides.push({ slide, placeholders });
            console.log(`✓ Slide ${i} created`);
        } catch (error) {
            console.error(`✗ Error creating slide ${i}:`, error.message);
            throw error;
        }
    }

    // Save presentation
    const outputPath = path.join(__dirname, 'AI-PMO_Public_Presentation.pptx');
    await pptx.writeFile({ fileName: outputPath });
    console.log(`\n✓ Presentation saved: ${outputPath}`);
    console.log(`✓ Total slides: ${slides.length}`);
}

createPresentation().catch(error => {
    console.error('Fatal error:', error);
    process.exit(1);
});
