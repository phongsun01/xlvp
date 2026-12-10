const puppeteer = require('puppeteer');
const fs = require('fs');

const args = process.argv.slice(2);
if (args.length < 2) {
    console.log('Usage: node pdf_generator.js <input.html> <output.pdf>');
    process.exit(1);
}

const inputFile = args[0];
const outputFile = args[1];

(async () => {
  try {
    console.log('Launching browser...');
    const browser = await puppeteer.launch();
    const page = await browser.newPage();
    
    console.log('Reading HTML and Base64 Fonts...');
    let htmlContent = fs.readFileSync(inputFile, 'utf8');
    
    let base64FontsCss = '';
    if (fs.existsSync('base64_fonts.css')) {
        base64FontsCss = fs.readFileSync('base64_fonts.css', 'utf8');
    } else {
        console.warn('Warning: base64_fonts.css not found. Fonts may not render correctly.');
    }
    
    // Remove the external Google Fonts link to ensure it only uses the Base64 ones
    htmlContent = htmlContent.replace(/<link[^>]+href="(https:\/\/fonts\.googleapis\.com\/css2[^"]+)"[^>]*>/g, '');
    
    // Inject Base64 fonts and CSS fix
    const cssFix = `
      <style>
        ${base64FontsCss}
        
        @media print {
          @page { size: A4 portrait; margin: 20mm 18mm; }
          @page:first { margin: 0; }
          .page-cover { height: 297mm !important; width: 210mm !important; padding: 25mm 20mm !important; box-sizing: border-box; margin: 0 !important; }
        }
      </style>
    `;
    htmlContent = htmlContent.replace('</head>', cssFix + '</head>');
    
    console.log('Loading content into page...');
    await page.setContent(htmlContent, { waitUntil: 'load' });
    
    // Give it a tiny bit of time to parse the base64 fonts and calculate layout
    await page.evaluate(() => { document.body.getBoundingClientRect(); });
    await new Promise(r => setTimeout(r, 2000));
    
    console.log('Generating PDF...');
    await page.pdf({
      path: outputFile,
      printBackground: true,
      preferCSSPageSize: true
    });

    console.log('PDF generated successfully at ' + outputFile);
    await browser.close();
  } catch (error) {
    console.error('Error generating PDF:', error);
    process.exit(1);
  }
})();
