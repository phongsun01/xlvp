import os
import sys
import subprocess
import json
import re
from pathlib import Path
from .checkpoint import CheckpointManager
from .live_com import detect_live_office
from .patch import excel_apply_patch, word_apply_patch
from .script_runner import run_excel_script
from .structure import (
    get_document_outline,
    get_structure_map,
    get_workbook_overview,
    read_paragraphs,
    read_range,
    read_tables,
)
from .utils import resolve_binary_path, load_nd30_spec

def _margin_to_mm(val, fallback_mm="20mm"):
    """Convert margin value to mm string cho OfficeCLI.
    - numeric = twips → mm string
    - string (có unit sẵn) → giữ nguyên
    - None/missing → fallback
    """
    if isinstance(val, (int, float)):
        return f"{val * 25.4 / 1440:.0f}mm"
    if isinstance(val, str) and val:
        return val
    return fallback_mm

class XLVPClient:
    def __init__(self, binary_path=None, checkpoint_dir=None):
        self.binary_path = binary_path or resolve_binary_path()
        if not os.path.exists(self.binary_path) and self.binary_path != "officecli" and self.binary_path != "officecli.exe":
            # If specified path doesn't exist, try resolving dynamically
            self.binary_path = resolve_binary_path()
        self.checkpoints = CheckpointManager(checkpoint_dir=checkpoint_dir)

    def execute(self, cmd_args):
        """
        Execute a raw officecli command and return stdout.
        """
        args = [self.binary_path] + cmd_args
        # On Windows, hide command window if executing in background
        startupinfo = None
        if sys.platform.startswith("win"):
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            startupinfo.wShowWindow = 0 # SW_HIDE

        try:
            result = subprocess.run(
                args, 
                capture_output=True, 
                text=True, 
                encoding="utf-8",
                startupinfo=startupinfo
            )
        except FileNotFoundError as exc:
            raise FileNotFoundError(
                f"OfficeCLI binary not found: {self.binary_path!r}. "
                "Install OfficeCLI or use Python fallback (python-docx / openpyxl)."
            ) from exc
        if result.returncode != 0:
            raise RuntimeError(f"OfficeCLI error (exit {result.returncode}): {result.stderr or result.stdout}")
        return result.stdout

    def execute_batch(self, file_path, commands, checkpoint=True, label="officecli.batch"):
        """
        Execute multiple commands using OfficeCLI batch mode.
        """
        commands_json = json.dumps(commands, ensure_ascii=False)
        if checkpoint:
            with self.checkpoints.checkpoint(file_path, label=label):
                return self.execute(["batch", str(file_path), "--commands", commands_json])
        return self.execute(["batch", str(file_path), "--commands", commands_json])

    def undo(self, file_path, steps=1):
        """Restore ``file_path`` back ``steps`` checkpoints."""
        return self.checkpoints.undo(file_path, steps=steps)

    def history(self, file_path):
        """Return checkpoint history entries for ``file_path``."""
        return self.checkpoints.history(file_path)

    def get_outline(self, docx_path):
        return get_document_outline(docx_path)

    def get_structure_map(self, docx_path, preview_chars=80):
        return get_structure_map(docx_path, preview_chars=preview_chars)

    def read_paragraphs(self, docx_path, start=0, count=20):
        return read_paragraphs(docx_path, start=start, count=count)

    def read_tables(self, docx_path, table_index=0, max_rows=50):
        return read_tables(docx_path, table_index=table_index, max_rows=max_rows)

    def get_workbook_overview(self, xlsx_path):
        return get_workbook_overview(xlsx_path)

    def read_range(self, xlsx_path, sheet=None, range_addr="A1:Z50"):
        return read_range(xlsx_path, sheet=sheet, range_addr=range_addr)

    def word_apply_patch(self, docx_path, patches, checkpoint=True):
        return word_apply_patch(
            docx_path,
            patches,
            checkpoint=checkpoint,
            checkpoint_dir=self.checkpoints.root_dir,
        )

    def excel_apply_patch(self, xlsx_path, patches, sheet=None, checkpoint=True):
        return excel_apply_patch(
            xlsx_path,
            patches,
            sheet=sheet,
            checkpoint=checkpoint,
            checkpoint_dir=self.checkpoints.root_dir,
            client=self,
        )

    def run_excel_script(self, xlsx_path, code, read_only=False, timeout_sec=10, checkpoint=True):
        return run_excel_script(
            xlsx_path,
            code,
            read_only=read_only,
            timeout_sec=timeout_sec,
            checkpoint=checkpoint,
            checkpoint_dir=self.checkpoints.root_dir,
        )

    def detect_live_office(self):
        return detect_live_office()

    def convert_markdown_to_docx(self, md_path, docx_path, standard="nd30", checkpoint=True):
        """
        Convert Markdown file to DOCX using OfficeCLI batch mode and NĐ 30 specifications.
        """
        if checkpoint:
            with self.checkpoints.checkpoint(docx_path, label="convert_markdown_to_docx"):
                return self._convert_markdown_to_docx_impl(md_path, docx_path, standard=standard)
        return self._convert_markdown_to_docx_impl(md_path, docx_path, standard=standard)

    def _convert_markdown_to_docx_impl(self, md_path, docx_path, standard="nd30"):
        if not os.path.exists(md_path):
            raise FileNotFoundError(f"Markdown file not found: {md_path}")

        # Load standard spec
        if standard == "nd30":
            spec = load_nd30_spec()
        else:
            # Fallback/Default bare minimum settings
            spec = {
                "page": {"margin_top": 1134, "margin_bottom": 1134, "margin_left": 1701, "margin_right": 850},
                "typography": {"font_family": "Arial", "default_font_size": "11pt", "line_spacing": "1.15"},
                "elements": {}
            }

        # Read Markdown file
        with open(md_path, "r", encoding="utf-8") as f:
            md_content = f.read()

        # Parse frontmatter
        frontmatter = {}
        body_content = md_content
        if md_content.startswith("---"):
            parts = md_content.split("---", 2)
            if len(parts) >= 3:
                fm_text = parts[1]
                body_content = parts[2]
                for line in fm_text.splitlines():
                    line = line.strip()
                    if line and not line.startswith("#") and ":" in line:
                        k, v = line.split(":", 1)
                        # Strip quotes if any
                        val = v.strip().strip('"').strip("'")
                        frontmatter[k.strip()] = val

        # Start building Batch Commands
        batch_cmds = []

        # 1. Create blank document (--force overwrites if exists)
        self.execute(["create", str(docx_path), "--force"])
        
        # Set default font, font size and margins
        page_margins = spec.get("page", {})
        typo = spec.get("typography", {})
        
        # Set document defaults
        batch_cmds.append({
            "command": "set",
            "path": "/",
            "props": {
                "docDefaults.font": typo.get("font_family", "Times New Roman"),
                "docDefaults.fontSize": typo.get("default_font_size", "13pt")
            }
        })

        # Set section margins — OfficeCLI /body/sectPr expects numeric twips
        batch_cmds.append({
            "command": "set",
            "path": "/body/sectPr",
            "props": {
                "marginTop": int(page_margins.get("margin_top", 1134)),
                "marginBottom": int(page_margins.get("margin_bottom", 1134)),
                "marginLeft": int(page_margins.get("margin_left", 1701)),
                "marginRight": int(page_margins.get("margin_right", 850)),
            }
        })

        # 2. Build NĐ 30 Header if requested
        has_nd30_header = frontmatter.get("nd30_header", "false").lower() == "true"
        if has_nd30_header:
            org_parent = frontmatter.get("org_parent", "")
            org_name = frontmatter.get("org_name", "")
            so_ky_hieu = frontmatter.get("so_ky_hieu", "Số:      /STTTT-VP")
            date_str = frontmatter.get("date", "Quảng Ninh, ngày      tháng      năm 202...")

            header_spec = spec.get("header", {})
            elem_spec = spec.get("elements", {})

            # Add Header Table (1 row, 2 columns)
            # colWidths unit: twips. 1/3 and 2/3 ratio. 5.5cm ≈ 3118 twips, 11.0cm ≈ 6236 twips. Total 9354 twips ≈ 16.5cm.
            batch_cmds.append({
                "command": "add",
                "parent": "/body",
                "type": "table",
                "props": {
                    "align": "center",
                    "width": "16.5cm",
                    "colWidths": "3118,6236",
                    "border": "none",
                    "rows": 1,
                    "cols": 2
                }
            })

            # Populate Left Cell (CQ chủ quản, CQ ban hành, Số ký hiệu)
            # Cell 1 paragraph 1 (Cơ quan chủ quản)
            cq_cq = elem_spec.get("co_quan_chu_quan", {})
            batch_cmds.append({
                "command": "set",
                "path": "/body/tbl[1]/row[1]/cell[1]/p[1]",
                "props": {
                    "text": org_parent,
                    "align": cq_cq.get("alignment", "center"),
                    "spaceAfter": "2pt",
                    "lineSpacing": "1.15"
                }
            })
            # Format the text inside the cell paragraph
            batch_cmds.append({
                "command": "set",
                "path": "/body/tbl[1]/row[1]/cell[1]/p[1]/run[1]",
                "props": {
                    "size": cq_cq.get("font_size", "12pt"),
                    "bold": "true" if cq_cq.get("bold", False) else "false",
                    "italic": "true" if cq_cq.get("italic", False) else "false"
                }
            })

            # Cell 1 paragraph 2 (Cơ quan ban hành)
            cq_bh = elem_spec.get("co_quan_ban_hanh", {})
            batch_cmds.append({
                "command": "add",
                "parent": "/body/tbl[1]/row[1]/cell[1]",
                "type": "paragraph",
                "props": {
                    "text": org_name,
                    "align": cq_bh.get("alignment", "center"),
                    "spaceAfter": "4pt",
                    "lineSpacing": "1.15"
                }
            })
            batch_cmds.append({
                "command": "set",
                "path": "/body/tbl[1]/row[1]/cell[1]/p[2]/run[1]",
                "props": {
                    "size": cq_bh.get("font_size", "12pt"),
                    "bold": "true" if cq_bh.get("bold", True) else "false",
                    "italic": "true" if cq_bh.get("italic", False) else "false",
                    "underline": "single"
                }
            })

            # Cell 1 paragraph 3 (Số ký hiệu)
            skh = elem_spec.get("so_ky_hieu", {})
            has_trich_yeu = bool(frontmatter.get("trich_yeu"))
            batch_cmds.append({
                "command": "add",
                "parent": "/body/tbl[1]/row[1]/cell[1]",
                "type": "paragraph",
                "props": {
                    "text": so_ky_hieu,
                    "align": skh.get("alignment", "center"),
                    "spaceAfter": "6pt" if has_trich_yeu else "0pt"
                }
            })
            batch_cmds.append({
                "command": "set",
                "path": "/body/tbl[1]/row[1]/cell[1]/p[3]/run[1]",
                "props": {
                    "size": skh.get("font_size", "13pt"),
                    "bold": "true" if skh.get("bold", False) else "false",
                    "italic": "true" if skh.get("italic", False) else "false"
                }
            })

            # Cell 1 paragraph 4 (Trích yếu công văn - nếu có)
            if has_trich_yeu:
                trich_yeu_text = frontmatter.get("trich_yeu")
                # Format: V/v... (chữ thường, cỡ 12, đứng, căn giữa)
                batch_cmds.append({
                    "command": "add",
                    "parent": "/body/tbl[1]/row[1]/cell[1]",
                    "type": "paragraph",
                    "props": {
                        "text": trich_yeu_text,
                        "align": "center",
                        "spaceAfter": "2pt",
                        "lineSpacing": "1.15"
                    }
                })
                batch_cmds.append({
                    "command": "set",
                    "path": "/body/tbl[1]/row[1]/cell[1]/p[4]/run[1]",
                    "props": {
                        "size": "12pt",
                        "bold": "false",
                        "italic": "false"
                    }
                })
                # Add line separator below subject
                batch_cmds.append({
                    "command": "add",
                    "parent": "/body/tbl[1]/row[1]/cell[1]",
                    "type": "paragraph",
                    "props": {
                        "text": "────────",
                        "align": "center",
                        "spaceAfter": "0pt"
                    }
                })
                batch_cmds.append({
                    "command": "set",
                    "path": "/body/tbl[1]/row[1]/cell[1]/p[5]/run[1]",
                    "props": {
                        "size": "8pt",
                        "bold": "false"
                    }
                })

            # Populate Right Cell (Quốc hiệu, Tiêu ngữ, Ngày tháng)
            # Cell 2 paragraph 1 (Quốc hiệu)
            qh = elem_spec.get("quoc_hieu", {})
            batch_cmds.append({
                "command": "set",
                "path": "/body/tbl[1]/row[1]/cell[2]/p[1]",
                "props": {
                    "text": "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
                    "align": qh.get("alignment", "center"),
                    "spaceAfter": "2pt",
                    "lineSpacing": "1.15"
                }
            })
            batch_cmds.append({
                "command": "set",
                "path": "/body/tbl[1]/row[1]/cell[2]/p[1]/run[1]",
                "props": {
                    "size": qh.get("font_size", "12pt"),
                    "bold": "true" if qh.get("bold", True) else "false",
                    "italic": "true" if qh.get("italic", False) else "false"
                }
            })

            # Cell 2 paragraph 2 (Tiêu ngữ)
            tn = elem_spec.get("tieu_ngu", {})
            batch_cmds.append({
                "command": "add",
                "parent": "/body/tbl[1]/row[1]/cell[2]",
                "type": "paragraph",
                "props": {
                    "text": "Độc lập - Tự do - Hạnh phúc",
                    "align": tn.get("alignment", "center"),
                    "spaceAfter": "4pt",
                    "lineSpacing": "1.15"
                }
            })
            batch_cmds.append({
                "command": "set",
                "path": "/body/tbl[1]/row[1]/cell[2]/p[2]/run[1]",
                "props": {
                    "size": tn.get("font_size", "13pt"),
                    "bold": "true" if tn.get("bold", True) else "false",
                    "italic": "true" if tn.get("italic", False) else "false",
                    "underline": "single"
                }
            })

            # Cell 2 paragraph 3 (Ngày tháng)
            ddtg = elem_spec.get("dia_danh_thoi_gian", {})
            batch_cmds.append({
                "command": "add",
                "parent": "/body/tbl[1]/row[1]/cell[2]",
                "type": "paragraph",
                "props": {
                    "text": date_str,
                    "align": ddtg.get("alignment", "center"),
                    "spaceAfter": "0pt"
                }
            })
            batch_cmds.append({
                "command": "set",
                "path": "/body/tbl[1]/row[1]/cell[2]/p[3]/run[1]",
                "props": {
                    "size": ddtg.get("font_size", "13pt"),
                    "bold": "true" if ddtg.get("bold", False) else "false",
                    "italic": "true" if ddtg.get("italic", True) else "false"
                }
            })

            # Add an empty separating paragraph under the header table
            batch_cmds.append({
                "command": "add",
                "parent": "/body",
                "type": "paragraph",
                "props": {
                    "text": "",
                    "spaceBefore": "12pt"
                }
            })

        # 3. Parse Body Content Line by Line
        # We will split the body_content into paragraphs and signatures
        lines = body_content.splitlines()
        
        # Clean lines
        cleaned_lines = []
        for line in lines:
            line_str = line.strip()
            if line_str:
                cleaned_lines.append(line)
            elif cleaned_lines and cleaned_lines[-1] != "":
                cleaned_lines.append("")

        # Identify signature blocks and Nơi nhận at the end of document
        body_lines = []
        sig_lines = []
        noi_nhan_lines = []
        
        in_sig = False
        in_noi_nhan = False
        
        # Known NĐ 30 signer titles — whitelist chính xác, tránh false positive từ isupper()
        _ND30_SIGNER_TITLES = frozenset([
            "GIÁM ĐỐC", "PHÓ GIÁM ĐỐC", "KT. GIÁM ĐỐC", "Q. GIÁM ĐỐC",
            "TL. GIÁM ĐỐC", "QUYỀN GIÁM ĐỐC",
            "THỦ TRƯỞNG", "PHÓ THỦ TRƯỞNG", "KT. THỦ TRƯỞNG",
            "HIỆU TRƯỞNG", "PHÓ HIỆU TRƯỞNG", "KT. HIỆU TRƯỞNG",
            "CHỦ TỊCH", "PHÓ CHỦ TỊCH", "KT. CHỦ TỊCH",
            "CHỦ TỊCH HỘI ĐỒNG", "CHỦ TỊCH HĐQT",
            "TỔNG GIÁM ĐỐC", "PHÓ TỔNG GIÁM ĐỐC",
            "GIÁM ĐỐC ĐIỀU HÀNH",
            "GIÁM ĐỐC SỞ", "PHÓ GIÁM ĐỐC SỞ",
            "TRƯỞNG PHÒNG", "PHÓ TRƯỞNG PHÒNG",
            "BỘ TRƯỞNG", "THỨ TRƯỞNG",
            "CỤC TRƯỞNG", "PHÓ CỤC TRƯỞNG",
            "VIỆN TRƯỞNG", "PHÓ VIỆN TRƯỞNG",
            "CHÁNH VĂN PHÒNG", "PHÓ CHÁNH VĂN PHÒNG",
            "GIÁM ĐỐC BỆNH VIỆN", "PHÓ GIÁM ĐỐC BỆNH VIỆN",
        ])
        
        for line in cleaned_lines:
            line_str = line.strip()
            # Detect Nơi nhận block
            if "nơi nhận:" in line_str.lower():
                in_noi_nhan = True
                in_sig = False
                noi_nhan_lines.append(line)
                continue
                
            if in_noi_nhan:
                if line_str == "":
                    in_noi_nhan = False
                else:
                    noi_nhan_lines.append(line)
                    continue

            # Detect Signature block: chỉ kích hoạt khi gặp title trong whitelist
            # phối hợp với dấu hiệu bold **GIÁM ĐỐC** (NĐ 30 bắt buộc in đậm chức vụ)
            is_potential_signer_title = False
            raw_title = line_str.replace("**", "").replace("*", "").strip()
            if raw_title in _ND30_SIGNER_TITLES or (line_str.startswith("**") and line_str.endswith("**") and raw_title in _ND30_SIGNER_TITLES):
                is_potential_signer_title = True

            if is_potential_signer_title:
                in_sig = True
                
            if in_sig:
                sig_lines.append(line)
            else:
                body_lines.append(line)

        # Append ./. to the last body line as end-of-document marker
        if body_lines:
            for idx in range(len(body_lines) - 1, -1, -1):
                if body_lines[idx].strip():
                    last_line = body_lines[idx].strip()
                    # If it doesn't end with ./. or /. or ./
                    if not (last_line.endswith("./.") or last_line.endswith("/.") or last_line.endswith("./")):
                        if last_line.endswith("."):
                            body_lines[idx] = body_lines[idx].rstrip(".") + "./."
                        else:
                            body_lines[idx] = body_lines[idx] + "./."
                    break

        # Process main body paragraphs
        elem_spec = spec.get("elements", {})
        nd_spec = elem_spec.get("noi_dung", {})
        
        # Counter tracking số lượng element thực tế thêm vào /body
        # Dùng thay cho len(filter(batch_cmds, ...)) để chính xác và dễ bảo trì
        _body_para_cnt = 0
        
        i = 0
        while i < len(body_lines):
            line = body_lines[i]
            line_str = line.strip()
            
            if line_str == "":
                i += 1
                continue

            # Headings
            if line_str.startswith("#"):
                # Count level
                level = 0
                for char in line_str:
                    if char == "#":
                        level += 1
                    else:
                        break
                
                heading_text = line_str[level:].strip().replace("**", "")
                
                # Heading format
                # Level 1 headings (title of document)
                if level == 1:
                    _body_para_cnt += 1
                    batch_cmds.append({
                        "command": "add",
                        "parent": "/body",
                        "type": "paragraph",
                        "props": {
                            "text": heading_text,
                            "align": "center",
                            "spaceBefore": "12pt",
                            "spaceAfter": "6pt"
                        }
                    })
                    batch_cmds.append({
                        "command": "set",
                        "path": f"/body/p[{_body_para_cnt}]/run[1]",
                        "props": {
                            "bold": "true",
                            "size": "14pt"
                        }
                    })
                else:
                    _body_para_cnt += 1
                    batch_cmds.append({
                        "command": "add",
                        "parent": "/body",
                        "type": "paragraph",
                        "props": {
                            "text": heading_text,
                            "align": "center",
                            "spaceBefore": "6pt",
                            "spaceAfter": "3pt"
                        }
                    })
                    batch_cmds.append({
                        "command": "set",
                        "path": f"/body/p[{_body_para_cnt}]/run[1]",
                        "props": {
                            "bold": "true",
                            "size": "13pt"
                        }
                    })
                i += 1
                continue

            # Regular paragraph
            # Kính gửi block
            if line_str.startswith("Kính gửi:") or line_str.lower().startswith("kính gửi:"):
                _body_para_cnt += 1
                batch_cmds.append({
                    "command": "add",
                    "parent": "/body",
                    "type": "paragraph",
                    "props": {
                        "text": line_str,
                        "align": "center",
                        "spaceBefore": "6pt",
                        "spaceAfter": "6pt"
                    }
                })
                batch_cmds.append({
                    "command": "set",
                    "path": f"/body/p[{_body_para_cnt}]/run[1]",
                    "props": {
                        "bold": "false",
                        "italic": "false"
                    }
                })
            else:
                # Normal body paragraph
                # Check list item
                is_bullet = False
                is_numbered = False
                list_text = line_str
                
                if line_str.startswith("-") or line_str.startswith("*"):
                    is_bullet = True
                    list_text = line_str[1:].strip()
                elif re.match(r'^(\d+\.|\w+\))', line_str):
                    is_numbered = True
                    list_text = line_str

                if is_bullet:
                    _body_para_cnt += 1
                    batch_cmds.append({
                        "command": "add",
                        "parent": "/body",
                        "type": "paragraph",
                        "props": {
                            "text": f"- {list_text}",
                            "align": nd_spec.get("alignment", "justify"),
                            "lineSpacing": nd_spec.get("line_spacing", "1.3"),
                            "indent": "1.75cm",
                            "hangingIndent": "0.5cm",
                            "spaceAfter": "3pt"
                        }
                    })
                elif is_numbered:
                    _body_para_cnt += 1
                    batch_cmds.append({
                        "command": "add",
                        "parent": "/body",
                        "type": "paragraph",
                        "props": {
                            "text": list_text,
                            "align": nd_spec.get("alignment", "justify"),
                            "lineSpacing": nd_spec.get("line_spacing", "1.3"),
                            "indent": "2.0cm",
                            "hangingIndent": "0.75cm",
                            "spaceAfter": "3pt"
                        }
                    })
                else:
                    _body_para_cnt += 1
                    batch_cmds.append({
                        "command": "add",
                        "parent": "/body",
                        "type": "paragraph",
                        "props": {
                            "text": line_str,
                            "align": nd_spec.get("alignment", "justify"),
                            "lineSpacing": nd_spec.get("line_spacing", "1.3"),
                            "firstLineIndent": nd_spec.get("first_line_indent", "1.25cm"),
                            "spaceAfter": "6pt"
                        }
                    })
            i += 1

        # 4. Populate Signature / Nơi nhận footer block at the bottom
        # If we have either signatures or Nơi nhận, construct a footer table
        if sig_lines or noi_nhan_lines:
            # Đếm số table đã thêm vào /body (header table có thể có hoặc không)
            _body_tbl_cnt = len([cmd for cmd in batch_cmds if cmd.get("type") == "table"])
            _body_tbl_cnt += 1
            # Add footer table (1 row, 2 columns)
            # colWidths: 6.0cm (3401 twips) and 10.0cm (5669 twips)
            batch_cmds.append({
                "command": "add",
                "parent": "/body",
                "type": "table",
                "props": {
                    "align": "center",
                    "width": "16cm",
                    "colWidths": "3401,5669",
                    "border": "none",
                    "rows": 1,
                    "cols": 2
                }
            })
            
            tbl_index = _body_tbl_cnt
            
            # Left cell: Nơi nhận
            if noi_nhan_lines:
                nn_spec = elem_spec.get("noi_nhan", {})
                for idx, nn_line in enumerate(noi_nhan_lines):
                    nn_line_str = nn_line.strip()
                    if nn_line_str:
                        # Format the first line "Nơi nhận:" specifically
                        is_header = "Nơi nhận:" in nn_line_str
                        clean_line = nn_line_str.replace("**", "").replace("*", "")
                        
                        if idx == 0:
                            batch_cmds.append({
                                "command": "set",
                                "path": f"/body/tbl[{tbl_index}]/row[1]/cell[1]/p[1]",
                                "props": {
                                    "text": clean_line,
                                    "align": "left",
                                    "spaceAfter": "2pt",
                                    "lineSpacing": "1.15"
                                }
                            })
                            p_idx = 1
                        else:
                            batch_cmds.append({
                                "command": "add",
                                "parent": f"/body/tbl[{tbl_index}]/row[1]/cell[1]",
                                "type": "paragraph",
                                "props": {
                                    "text": clean_line,
                                    "align": "left",
                                    "spaceAfter": "2pt",
                                    "lineSpacing": "1.15"
                                }
                            })
                            p_idx = idx + 1
                            
                        batch_cmds.append({
                            "command": "set",
                            "path": f"/body/tbl[{tbl_index}]/row[1]/cell[1]/p[{p_idx}]/run[1]",
                            "props": {
                                "size": nn_spec.get("font_size", "11pt"),
                                "bold": "true" if is_header else "false",
                                "italic": "true" if is_header else "false"
                            }
                        })

            # Right cell: Signer block
            if sig_lines:
                # Filter out blank lines in sig_lines
                clean_sigs = [line.strip() for line in sig_lines if line.strip()]
                for idx, sig_line in enumerate(clean_sigs):
                    # Clean markdown bold/italic
                    clean_line = sig_line.replace("**", "").replace("*", "")
                    
                    # Usually the last line is the signer name, the first line is the title. Any middle lines are details like (Ký tên, đóng dấu)
                    is_title = idx == 0
                    is_name = idx == (len(clean_sigs) - 1) and len(clean_sigs) > 1
                    is_desc = not is_title and not is_name
                    
                    if is_title:
                        clean_line = clean_line.upper()
                    
                    if idx == 0:
                        batch_cmds.append({
                            "command": "set",
                            "path": f"/body/tbl[{tbl_index}]/row[1]/cell[2]/p[1]",
                            "props": {
                                "text": clean_line,
                                "align": "center",
                                "spaceAfter": "2pt" if is_title or is_desc else "0pt"
                            }
                        })
                        p_idx = 1
                    else:
                        batch_cmds.append({
                            "command": "add",
                            "parent": f"/body/tbl[{tbl_index}]/row[1]/cell[2]",
                            "type": "paragraph",
                            "props": {
                                "text": clean_line,
                                "align": "center",
                                "spaceAfter": "2pt" if is_title or is_desc else "0pt"
                            }
                        })
                        p_idx = idx + 1
                    
                    # Apply styling
                    props = {"size": "13pt"}
                    if is_title:
                        props["bold"] = "true"
                    elif is_name:
                        props["bold"] = "true"
                    elif is_desc:
                        props["italic"] = "true"
                        
                    batch_cmds.append({
                        "command": "set",
                        "path": f"/body/tbl[{tbl_index}]/row[1]/cell[2]/p[{p_idx}]/run[1]",
                        "props": props
                    })

        # 5. Execute commands
        # batch_cmds.append({"command": "save", "path": "/"})
        
        # Run the batch command
        self.execute_batch(docx_path, batch_cmds, checkpoint=False)
        
        # 6. QA Loop: Validate OOXML schema and check formatting issues
        try:
            self.execute(["validate", str(docx_path)])
            self.execute(["view", str(docx_path), "issues"])
        except Exception as e:
            # We log QA warning, but don't fail the conversion since the file is written
            print(f"QA Loop Warning: {e}", file=sys.stderr)
            
        return docx_path
