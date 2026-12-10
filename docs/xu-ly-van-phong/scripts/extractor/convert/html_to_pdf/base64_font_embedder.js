const fs = require('fs');

async function getBase64GoogleFonts(fontUrl) {
    console.log('Fetching Google Fonts CSS...');
    const res = await fetch(fontUrl, {
        headers: {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/114.0.0.0 Safari/537.36'
        }
    });
    let css = await res.text();

    // Find all WOFF2 URLs
    const urlRegex = /url\((https:\/\/[^)]+\.woff2)\)/g;
    let match;
    const downloads = [];

    while ((match = urlRegex.exec(css)) !== null) {
        const url = match[1];
        downloads.push(url);
    }

    // Deduplicate
    const uniqueUrls = [...new Set(downloads)];
    console.log(`Found ${uniqueUrls.length} font files to download.`);

    for (let i = 0; i < uniqueUrls.length; i++) {
        const url = uniqueUrls[i];
        console.log(`Downloading ${i + 1}/${uniqueUrls.length}: ${url}`);
        const fontRes = await fetch(url);
        const arrayBuffer = await fontRes.arrayBuffer();
        const buffer = Buffer.from(arrayBuffer);
        const base64 = buffer.toString('base64');
        const dataUri = `url(data:font/woff2;charset=utf-8;base64,${base64})`;
        
        // Replace in CSS
        css = css.split(`url(${url})`).join(dataUri);
    }

    fs.writeFileSync('base64_fonts.css', css, 'utf8');
    console.log('Successfully saved base64 fonts to base64_fonts.css');
}

// Ensure args are provided
const args = process.argv.slice(2);
if (args.length < 1) {
    console.log('Usage: node base64_font_embedder.js <input.html>');
    process.exit(1);
}

const inputFile = args[0];
const html = fs.readFileSync(inputFile, 'utf8');

// Find Google Fonts URL in HTML
const fontRegex = /<link[^>]+href="(https:\/\/fonts\.googleapis\.com\/css2[^"]+)"[^>]*>/g;
let match = fontRegex.exec(html);

if (match) {
    const fontUrl = match[1];
    console.log('Found Google Fonts URL:', fontUrl);
    getBase64GoogleFonts(fontUrl).then(() => {
        console.log('Done!');
    }).catch(err => {
        console.error('Error fetching fonts:', err);
    });
} else {
    console.log('No Google Fonts URL found in HTML.');
}
