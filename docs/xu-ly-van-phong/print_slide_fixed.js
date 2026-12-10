const puppeteer = require('puppeteer');
const path = require('path');
const fs = require('fs');

(async () => {
    try {
        const htmlPath = 'c:\\Users\\gabeo\\Desktop\\Nhap\\draft buoi 0\\AIWF_Buoi0_Deck_Alobase.html';
        
        // Read the HTML, inject the base64 fonts, and save to a temporary HTML so relative paths work
        let htmlContent = fs.readFileSync(htmlPath, 'utf8');
        let base64CssPath = 'c:\\Users\\gabeo\\Desktop\\Nhap\\draft buoi 0\\base64_fonts.css';
        let base64FontsCss = fs.existsSync(base64CssPath) ? fs.readFileSync(base64CssPath, 'utf8') : '';
        
        htmlContent = htmlContent.replace(/<link[^>]+href="(https:\/\/fonts\.googleapis\.com\/css2[^"]+)"[^>]*>/g, '');
        htmlContent = htmlContent.replace('</head>', `<style>${base64FontsCss}</style></head>`);
        
        const tempHtmlPath = 'c:\\Users\\gabeo\\Desktop\\Nhap\\draft buoi 0\\AIWF_Buoi0_Deck_Alobase_temp.html';
        fs.writeFileSync(tempHtmlPath, htmlContent);

        const browser = await puppeteer.launch();
        const page = await browser.newPage();
        
        // Navigate to the file URL so that relative image paths resolve correctly
        await page.goto('file:///' + tempHtmlPath.replace(/\\/g, '/'), { waitUntil: 'networkidle0' });
        
        await page.pdf({
            path: 'c:\\Users\\gabeo\\Desktop\\Nhap\\draft buoi 0\\AIWF_Buoi0_Deck_Alobase.pdf',
            printBackground: true,
            preferCSSPageSize: true, // This tells Puppeteer to use the @page size from the CSS
            landscape: true // Just in case, although preferCSSPageSize should handle it
        });

        await browser.close();
        fs.unlinkSync(tempHtmlPath);
        console.log('PDF generated successfully with correct ratio and background images!');
    } catch (e) {
        console.error(e);
        process.exit(1);
    }
})();
