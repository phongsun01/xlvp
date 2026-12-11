import sys
from pathlib import Path

from docx import Document

from xlvp.cli import main as cli_main
from xlvp.spellcheck import SpellDictionary, audit_paragraphs, check_text


def test_detects_builtin_single_and_multi_word_typos(tmp_path):
    dic = SpellDictionary(learned_store_path=tmp_path / "learned.json")
    text = "Baocao tình hình bàn dao tài sản và sử lý hồ sơ theo qui định."
    issues = check_text(text, dic)

    tokens = [(i.token, i.suggestion) for i in issues]
    assert ("Baocao", "Báo cáo") in tokens
    assert ("bàn dao", "bàn giao") in tokens
    assert ("sử lý", "xử lý") in tokens
    assert ("qui định", "quy định") in tokens


def test_respects_administrative_exceptions_and_doc_codes(tmp_path):
    dic = SpellDictionary(learned_store_path=tmp_path / "learned.json")
    text = (
        "Thực hiện Nghị định 30/2020/NĐ-CP và Hướng dẫn 05-HD/VPTW, "
        "BCH phối hợp BHXH, BHYT kiểm tra CCCD của cán bộ UBND."
    )
    issues = check_text(text, dic)
    assert issues == []


def test_detects_duplicate_consecutive_words(tmp_path):
    dic = SpellDictionary(learned_store_path=tmp_path / "learned.json")
    issues = check_text("Đề nghị các các đơn vị thực hiện đúng tiến độ.", dic)
    assert len(issues) == 1
    assert issues[0].kind == "duplicate_word"
    assert issues[0].suggestion == "các"


def test_learned_store_persistence_and_forget(tmp_path):
    store_file = tmp_path / "learned.json"
    dic = SpellDictionary(learned_store_path=store_file)

    dic.learned.learn_typo("vanphong", "văn phòng")
    dic.learned.learn_exception("bik")  # ghi đè ngoại lệ cho từ trong builtin_typos

    # Nạp lại từ đĩa để kiểm tra persistence
    dic2 = SpellDictionary(learned_store_path=store_file)
    issues = check_text("Nhân viên vanphong đã bik lịch họp.", dic2)
    assert len(issues) == 1
    assert issues[0].token == "vanphong"
    assert issues[0].suggestion == "văn phòng"
    assert issues[0].source == "learned"

    assert dic2.learned.forget_typo("vanphong") is True
    assert dic2.learned.forget_exception("bik") is True
    dic2.learned.clear()
    assert dic2.learned.typos == {}
    assert dic2.learned.exceptions == set()


def test_cli_spellcheck_and_linter_integration(tmp_path, capsys):
    docx_path = tmp_path / "mau_loi.docx"
    doc = Document()
    doc.add_paragraph("Kính gửi UBND tỉnh: cần sử lý baocao theo 30/2020/NĐ-CP.")
    doc.save(docx_path)

    store_file = tmp_path / "cli_learned.json"
    rc = cli_main(["spellcheck", str(docx_path), "--store", str(store_file), "--json"])
    assert rc == 0
    out = capsys.readouterr().out
    assert "sử lý" in out
    assert "baocao" in out
    assert "30/2020/NĐ-CP" not in out

    # Kiểm tra tích hợp trong VietnameseOfficeAuditor
    scripts_dir = Path(__file__).resolve().parent.parent / "scripts"
    if str(scripts_dir) not in sys.path:
        sys.path.insert(0, str(scripts_dir))
    from vietnamese_office_linter import VietnameseOfficeAuditor

    auditor = VietnameseOfficeAuditor(str(docx_path), mode="nd30", spell_store=str(store_file))
    auditor.audit_docx()
    spell_msgs = [a["msg"] for a in auditor.advisories if a["category"] == "SPELLCHECK"]
    assert any("sử lý" in m and "xử lý" in m for m in spell_msgs)
    assert any("baocao" in m and "báo cáo" in m for m in spell_msgs)


def test_audit_paragraphs_returns_indexed_issues(tmp_path):
    dic = SpellDictionary(learned_store_path=tmp_path / "learned.json")
    results = audit_paragraphs(["Đoạn sạch hoàn toàn.", "Có lỗi nghị quyêt ở đây."], dic)
    assert len(results) == 1
    idx, issue = results[0]
    assert idx == 1
    assert issue.token == "nghị quyêt"
    assert issue.suggestion == "nghị quyết"
