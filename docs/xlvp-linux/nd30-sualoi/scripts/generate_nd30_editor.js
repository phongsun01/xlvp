const fs = require('fs');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType, BorderStyle, Footer, PageNumber } = require('docx');

const noBorders = {
    top: { style: BorderStyle.NONE, size: 0, color: "auto" },
    bottom: { style: BorderStyle.NONE, size: 0, color: "auto" },
    left: { style: BorderStyle.NONE, size: 0, color: "auto" },
    right: { style: BorderStyle.NONE, size: 0, color: "auto" },
    insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "auto" },
    insideVertical: { style: BorderStyle.NONE, size: 0, color: "auto" }
};

async function createNd30EditorDocx(jsonPath, outputPath) {
    const rawData = fs.readFileSync(jsonPath, 'utf-8');
    const data = JSON.parse(rawData);

    const isCongVan = !data.ten_loai_van_ban;

    const createTextRun = (text, options = {}) => {
        const normalized = typeof text === 'string' ? text.normalize('NFC') : '';
        return new TextRun({
            text: normalized,
            font: "Times New Roman",
            size: options.size || 28,
            bold: options.bold || false,
            italics: options.italics || false,
            color: options.is_edited ? "FF0000" : (options.color || "000000")
        });
    };

    /**
     * Cho phép highlight ở mức "đoạn chữ" thay vì cả câu. `value` có thể là:
     * - string thuần (không có phần nào bị sửa)
     * - object { text, is_edited } (cả đoạn cùng trạng thái)
     * - mảng segment [{ text, is_edited }, ...] (mỗi đoạn chữ tô đỏ độc lập)
     * Nhờ vậy, nếu chỉ 1-2 từ trong cả câu bị sửa lỗi chính tả, chỉ riêng
     * những từ đó tô đỏ, không tô đỏ nhầm cả câu.
     */
    const buildRuns = (value, baseOptions = {}) => {
        if (Array.isArray(value)) {
            return value.map(seg =>
                createTextRun(typeof seg === 'string' ? seg : (seg.text || ''), {
                    ...baseOptions,
                    is_edited: typeof seg === 'object' ? !!seg.is_edited : false
                })
            );
        }
        if (value && typeof value === 'object') {
            return [createTextRun(value.text || '', { ...baseOptions, is_edited: !!value.is_edited })];
        }
        return [createTextRun(value || '', baseOptions)];
    };

    /** Lấy text thuần từ value (string/object/segment[]) để xử lý regex như strip "Về việc". */
    const getPlainText = (value) => {
        if (Array.isArray(value)) return value.map(s => (typeof s === 'string' ? s : (s.text || ''))).join('');
        if (value && typeof value === 'object') return value.text || '';
        return value || '';
    };

    const leftColumnChildren = [
        new Paragraph({ alignment: AlignmentType.CENTER, children: [createTextRun((data.co_quan_chu_quan || '').toUpperCase(), { size: 24 })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, children: [createTextRun((data.co_quan_ban_hanh || '').toUpperCase(), { size: 26, bold: true })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, children: [createTextRun("-------", { size: 24 })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, children: [createTextRun(data.so_ky_hieu || '', { size: 26 })] })
    ];

    if (isCongVan && data.trich_yeu) {
        const plain = getPlainText(data.trich_yeu);
        if (plain) {
            // Nếu trich_yeu là string thuần: giữ hành vi cũ (tự strip "Về việc").
            // Nếu là object/segment[] (có is_edited): coi như đã được chuẩn bị sẵn, không tự strip.
            const vvValue = typeof data.trich_yeu === 'string'
                ? data.trich_yeu.replace(/^Về việc\s+/i, '')
                : data.trich_yeu;
            leftColumnChildren.push(new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [createTextRun("V/v ", { size: 24 })].concat(buildRuns(vvValue, { size: 24 }))
            }));
        }
    }

    const headerTable = new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: noBorders,
        rows: [
            new TableRow({
                children: [
                    new TableCell({ width: { size: 40, type: WidthType.PERCENTAGE }, children: leftColumnChildren }),
                    new TableCell({
                        width: { size: 60, type: WidthType.PERCENTAGE },
                        children: [
                            new Paragraph({ alignment: AlignmentType.CENTER, children: [createTextRun("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", { size: 24, bold: true })] }),
                            new Paragraph({ alignment: AlignmentType.CENTER, children: [createTextRun("Độc lập - Tự do - Hạnh phúc", { size: 26, bold: true })] }),
                            new Paragraph({ alignment: AlignmentType.CENTER, children: [createTextRun("---------------", { size: 24 })] }),
                            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120 }, children: [createTextRun(data.dia_danh_ngay_thang || '', { size: 28, italics: true })] })
                        ]
                    })
                ]
            })
        ]
    });

    const children = [headerTable, new Paragraph({ text: "" })];

    if (data.ten_loai_van_ban) {
        children.push(new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [createTextRun(data.ten_loai_van_ban.toUpperCase(), { size: 28, bold: true })]
        }));
        if (data.trich_yeu) {
            children.push(new Paragraph({
                alignment: AlignmentType.CENTER,
                children: buildRuns(data.trich_yeu, { size: 28, bold: true })
            }));
            children.push(new Paragraph({ text: "" }));
        }
    }

    if (data.kinh_gui) {
        children.push(new Paragraph({
            alignment: AlignmentType.LEFT,
            indent: { left: 1440 },
            spacing: { before: 240, after: 120 },
            children: [createTextRun("Kính gửi: ", { size: 28 })].concat(buildRuns(data.kinh_gui, { size: 28 }))
        }));
    }

    children.push(new Paragraph({ text: "" }));

    if (data.can_cu && data.can_cu.length > 0) {
        data.can_cu.forEach(cc => {
            children.push(new Paragraph({
                alignment: AlignmentType.JUSTIFIED,
                indent: { firstLine: 720 },
                spacing: { line: 360 },
                children: buildRuns(cc, { size: 28, italics: true })
            }));
        });
    }

    if (data.noi_dung && data.noi_dung.length > 0) {
        data.noi_dung.forEach(block => {
            const paragraphChildren = [];
            if (block.loai === 'dieu' && block.tieu_de) {
                paragraphChildren.push(createTextRun(block.tieu_de + ' ', { size: 28, bold: true, is_edited: !!block.tieu_de_is_edited }));
            }
            if (block.noi_dung) {
                paragraphChildren.push(...buildRuns(block.noi_dung, { size: 28, is_edited: !!block.is_edited }));
            }
            children.push(new Paragraph({
                alignment: AlignmentType.JUSTIFIED,
                indent: { firstLine: 720 },
                spacing: { line: 360, before: 120 },
                children: paragraphChildren
            }));
        });
    }

    children.push(new Paragraph({ text: "" }));

    // Xử lý Footer (Chữ ký)
    let footerTable;
    if (data.nguoi_ky && Array.isArray(data.nguoi_ky) && data.nguoi_ky.length > 0) {
        // Trường hợp nhiều người ký (Hợp đồng, Biên bản...)
        const cells = data.nguoi_ky.map(nk => {
            const nkChildren = [
                new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [createTextRun(nk.chuc_danh.toUpperCase(), { size: 28, bold: true })]
                })
            ];
            for(let i=0; i<4; i++) nkChildren.push(new Paragraph({ text: "" }));
            if (nk.ten) {
                nkChildren.push(new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [createTextRun(nk.ten, { size: 28, bold: true })]
                }));
            }
            return new TableCell({
                width: { size: 100 / data.nguoi_ky.length, type: WidthType.PERCENTAGE },
                children: nkChildren
            });
        });

        footerTable = new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: noBorders,
            rows: [new TableRow({ children: cells })]
        });
    } else {
        // Trường hợp mặc định (Nơi nhận bên trái, 1 người ký bên phải)
        const noiNhanChildren = [];
        if (data.noi_nhan) {
            noiNhanChildren.push(new Paragraph({
                alignment: AlignmentType.LEFT,
                children: [createTextRun("Nơi nhận:", { size: 24, bold: true, italics: true })]
            }));
            data.noi_nhan.forEach(item => {
                noiNhanChildren.push(new Paragraph({ alignment: AlignmentType.LEFT, children: [createTextRun("- " + item, { size: 22 })] }));
            });
        } else {
            noiNhanChildren.push(new Paragraph({ text: "" }));
        }

        const chuKyChildren = [];
        if (data.chuc_danh_nguoi_ky) {
            chuKyChildren.push(new Paragraph({ alignment: AlignmentType.CENTER, children: [createTextRun(data.chuc_danh_nguoi_ky.toUpperCase(), { size: 28, bold: true })] }));
        }
        for(let i=0; i<4; i++) chuKyChildren.push(new Paragraph({ text: "" }));
        if (data.ten_nguoi_ky) {
            chuKyChildren.push(new Paragraph({ alignment: AlignmentType.CENTER, children: [createTextRun(data.ten_nguoi_ky, { size: 28, bold: true })] }));
        }

        footerTable = new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: noBorders,
            rows: [
                new TableRow({
                    children: [
                        new TableCell({ width: { size: 50, type: WidthType.PERCENTAGE }, children: noiNhanChildren }),
                        new TableCell({ width: { size: 50, type: WidthType.PERCENTAGE }, children: chuKyChildren })
                    ]
                })
            ]
        });
    }

    children.push(footerTable);

    const doc = new Document({
        sections: [{
            properties: {
                page: {
                    margin: { top: 1134, bottom: 1134, left: 1701, right: 1134 },
                    size: { width: 11906, height: 16838 }
                }
            },
            footers: {
                default: new Footer({
                    children: [
                        new Paragraph({
                            alignment: AlignmentType.CENTER,
                            children: [
                                new TextRun({ children: [PageNumber.CURRENT], font: "Times New Roman", size: 26 })
                            ]
                        })
                    ]
                })
            },
            children: children
        }]
    });

    const buffer = await Packer.toBuffer(doc);
    fs.writeFileSync(outputPath, buffer);
    console.log(`Successfully generated ${outputPath}`);
}

const args = process.argv.slice(2);
if (args.length < 2) {
    console.error("Usage: node generate_nd30_editor.js <input_json> <output_docx>");
    process.exit(1);
}

createNd30EditorDocx(args[0], args[1]).catch(err => {
    if (err.code === 'ENOENT') {
        console.error(`Lỗi: không tìm thấy file JSON '${args[0]}'.`);
    } else if (err.code === 'MODULE_NOT_FOUND') {
        console.error("Lỗi: thiếu package 'docx'. Chạy: npm install docx");
    } else if (err instanceof SyntaxError) {
        console.error(`Lỗi: file JSON không hợp lệ (${err.message}).`);
    } else {
        console.error("Error creating docx:", err);
    }
    process.exit(1);
});
