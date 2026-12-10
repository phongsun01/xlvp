const fs = require('fs');
const JSZip = require('jszip');
const xml2js = require('xml-js');

/** Trích text từ một w:r (run) — w:t, w:tab, w:br. */
function extractRunText(r) {
    let s = "";
    if (r['w:t']) {
        const t = r['w:t'];
        if (Array.isArray(t)) {
            s += t.map(x => x._text || x._cdata || '').join('');
        } else {
            s += t._text || t._cdata || '';
        }
    }
    if (r['w:tab']) s += '\t';
    if (r['w:br']) s += '\n';
    return s;
}

/** Gom tất cả w:r từ paragraph (kể cả trong w:ins/w:del) thành một mảng phẳng. */
function collectAllRuns(p) {
    let all = [];
    // Runs trực tiếp
    let direct = p['w:r'];
    if (direct) {
        if (!Array.isArray(direct)) direct = [direct];
        all = all.concat(direct);
    }
    // Runs trong w:ins (track changes: inserted text)
    let ins = p['w:ins'];
    if (ins) {
        if (!Array.isArray(ins)) ins = [ins];
        ins.forEach(i => {
            let ir = i['w:r'];
            if (ir) {
                if (!Array.isArray(ir)) ir = [ir];
                all = all.concat(ir);
            }
        });
    }
    // w:delText trong w:del (track changes: deleted text)
    let del = p['w:del'];
    if (del) {
        if (!Array.isArray(del)) del = [del];
        del.forEach(d => {
            let dt = d['w:delText'];
            if (dt) {
                if (!Array.isArray(dt)) dt = [dt];
                dt.forEach(t => {
                    // w:delText lưu text trực tiếp, wrap trong một "run" ảo để extractRunText xử lý
                    let fakeRun = { 'w:t': t };
                    all.push(fakeRun);
                });
            }
        });
    }
    return all;
}

/** Nối text từ các w:t bên trong 1 paragraph (w:p), kể cả w:tab/w:br và tracked changes. */
function extractText(p) {
    let text = "";
    let runs = collectAllRuns(p);
    runs.forEach(r => {
        text += extractRunText(r);
    });
    return text;
}

/**
 * Đệ quy thu thập TẤT CẢ đoạn văn (w:p), kể cả những đoạn nằm bên trong bảng
 * (w:tbl -> w:tr -> w:tc -> w:p). Văn bản NĐ30 luôn đặt cơ quan/quốc hiệu và
 * nơi nhận/chữ ký trong bảng không viền, nên nếu bỏ qua w:tbl sẽ mất toàn bộ
 * phần header/footer của văn bản.
 */
function collectParagraphs(node, results, inTable) {
    if (!node || typeof node !== 'object') return;

    let paras = node['w:p'];
    if (paras) {
        if (!Array.isArray(paras)) paras = [paras];
        paras.forEach(p => {
            const text = extractText(p).trim();
            if (text) results.push({ text, in_table: !!inTable });
        });
    }

    let tables = node['w:tbl'];
    if (tables) {
        if (!Array.isArray(tables)) tables = [tables];
        tables.forEach(tbl => {
            let rows = tbl['w:tr'];
            if (rows) {
                if (!Array.isArray(rows)) rows = [rows];
                rows.forEach(tr => {
                    let cells = tr['w:tc'];
                    if (cells) {
                        if (!Array.isArray(cells)) cells = [cells];
                        // Mỗi ô (w:tc) có thể tự chứa cả w:p lẫn w:tbl lồng nhau -> đệ quy tiếp
                        cells.forEach(tc => collectParagraphs(tc, results, true));
                    }
                });
            }
        });
    }
}

async function extractDocx(inputPath, outputPath) {
    const data = fs.readFileSync(inputPath);
    const zip = await JSZip.loadAsync(data);

    const documentFile = zip.file("word/document.xml");
    if (!documentFile) {
        throw new Error("File không hợp lệ: không tìm thấy word/document.xml (có thể không phải file .docx thật).");
    }
    const xml = await documentFile.async("string");

    const result = xml2js.xml2js(xml, { compact: true, spaces: 2 });
    const body = result['w:document']['w:body'];

    const results = [];
    collectParagraphs(body, results, false);

    const extractedData = {
        // Danh sách phẳng, giữ tương thích ngược với bản cũ
        paragraphs: results.map(r => r.text),
        // Chi tiết kèm cờ in_table để AI biết đoạn nào thuộc bảng header/footer
        // (cơ quan, quốc hiệu, số ký hiệu, ngày tháng, nơi nhận, chữ ký...)
        // so với đoạn thuộc phần thân văn bản (căn cứ, nội dung, điều khoản...).
        paragraphs_detail: results
    };

    if (extractedData.paragraphs.length === 0) {
        console.warn("Cảnh báo: không trích xuất được đoạn văn nào. Kiểm tra lại file đầu vào.");
    }

    fs.writeFileSync(outputPath, JSON.stringify(extractedData, null, 2));
    console.log(`Extracted text to ${outputPath}`);
}

const args = process.argv.slice(2);
if (args.length < 2) {
    console.error("Usage: node extract_docx.js <input_docx> <output_json>");
    process.exit(1);
}

extractDocx(args[0], args[1]).catch(err => {
    if (err.code === 'ENOENT') {
        console.error(`Lỗi: không tìm thấy file Word đầu vào '${args[0]}'.`);
    } else if (err.code === 'MODULE_NOT_FOUND') {
        console.error("Lỗi: thiếu package phụ thuộc. Chạy: npm install jszip xml-js");
    } else {
        console.error("Error extracting docx:", err.message || err);
    }
    process.exit(1);
});
