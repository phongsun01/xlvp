"""Bộ từ điển kiểm tra chính tả hành chính Việt Nam, ngoại lệ và tự học (pure Python stdlib)."""

from __future__ import annotations

import json
import re
import unicodedata
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Set, Tuple

_DATA_DIR = Path(__file__).resolve().parent / "spellcheck_data"

# Số hiệu văn bản hành chính hợp lệ (ví dụ: 30/2020/NĐ-CP, 05-HD/VPTW, 123/QĐ-UBND)
_DOC_CODE_RE = re.compile(
    r"\b\d+(?:[-/][A-Za-zÀ-Ỹà-ỹ0-9]+)+\b",
    re.UNICODE,
)
_URL_EMAIL_RE = re.compile(
    r"(?:https?://\S+|\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b)",
    re.UNICODE,
)
_WORD_RE = re.compile(r"\b[\wÀ-ỹđĐ]+\b", re.UNICODE)


def _nfc(text: str) -> str:
    return unicodedata.normalize("NFC", text)


def _match_case(source: str, suggestion: str) -> str:
    if not source or not suggestion:
        return suggestion
    if source.isupper():
        return suggestion.upper()
    if source[0].isupper():
        return suggestion[0].upper() + suggestion[1:]
    return suggestion


def default_learned_store_path() -> Path:
    """Đường dẫn mặc định lưu từ điển tự học của người dùng (đa nền tảng)."""
    return Path.home() / ".xlvp" / "spellcheck_learned.json"


@dataclass(frozen=True)
class SpellIssue:
    """Một lỗi chính tả hoặc lặp từ phát hiện được trong văn bản."""

    kind: str  # "typo" | "duplicate_word"
    token: str
    suggestion: str
    start: int
    end: int
    source: str  # "builtin" | "learned" | "rule"

    def to_dict(self) -> Dict[str, object]:
        return asdict(self)


class LearnedSpellStore:
    """Lưu trữ bền vững các cặp sửa lỗi và ngoại lệ do người dùng dạy thêm."""

    def __init__(self, store_path: Optional[Path] = None) -> None:
        self.store_path = Path(store_path) if store_path else default_learned_store_path()
        self.typos: Dict[str, str] = {}
        self.exceptions: Set[str] = set()
        self.load()

    def load(self) -> None:
        if not self.store_path.exists():
            self.typos = {}
            self.exceptions = set()
            return
        try:
            data = json.loads(self.store_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            self.typos = {}
            self.exceptions = set()
            return
        raw_typos = data.get("typos", {})
        self.typos = {
            _nfc(str(k)).strip().lower(): _nfc(str(v)).strip()
            for k, v in raw_typos.items()
            if _nfc(str(k)).strip().lower() != _nfc(str(v)).strip().lower()
        }
        raw_exc = data.get("exceptions", [])
        self.exceptions = {_nfc(str(item)).strip().lower() for item in raw_exc if str(item).strip()}

    def save(self) -> None:
        self.store_path.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "typos": dict(sorted(self.typos.items())),
            "exceptions": sorted(self.exceptions),
        }
        self.store_path.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def learn_typo(self, wrong: str, correct: str) -> None:
        w_norm = _nfc(wrong).strip().lower()
        c_norm = _nfc(correct).strip()
        if not w_norm or not c_norm or w_norm == c_norm.lower():
            return
        self.typos[w_norm] = c_norm
        self.exceptions.discard(w_norm)
        self.save()

    def learn_exception(self, term: str) -> None:
        t_norm = _nfc(term).strip().lower()
        if not t_norm:
            return
        self.exceptions.add(t_norm)
        self.typos.pop(t_norm, None)
        self.save()

    def forget_typo(self, wrong: str) -> bool:
        removed = self.typos.pop(_nfc(wrong).strip().lower(), None) is not None
        if removed:
            self.save()
        return removed

    def forget_exception(self, term: str) -> bool:
        t_norm = _nfc(term).strip().lower()
        if t_norm in self.exceptions:
            self.exceptions.remove(t_norm)
            self.save()
            return True
        return False

    def clear(self) -> None:
        self.typos.clear()
        self.exceptions.clear()
        self.save()


class SpellDictionary:
    """Quản lý 4 lớp từ điển chính tả hành chính (lỗi hay gặp, ngoại lệ, thuật ngữ, tự học)."""

    def __init__(self, learned_store_path: Optional[Path] = None) -> None:
        self.builtin_typos: Dict[str, str] = self._load_typos(_DATA_DIR / "common_typos.json")
        self.builtin_exceptions: Set[str] = self._load_exceptions(_DATA_DIR / "exceptions.json")
        self.office_terms: Set[str] = self._load_terms(_DATA_DIR / "office_terms.txt")
        self.learned = LearnedSpellStore(learned_store_path)

    @staticmethod
    def _load_typos(path: Path) -> Dict[str, str]:
        if not path.exists():
            return {}
        raw = json.loads(path.read_text(encoding="utf-8"))
        return {
            _nfc(str(k)).strip().lower(): _nfc(str(v)).strip()
            for k, v in raw.items()
            if _nfc(str(k)).strip().lower() != _nfc(str(v)).strip().lower()
        }

    @staticmethod
    def _load_exceptions(path: Path) -> Set[str]:
        if not path.exists():
            return set()
        raw = json.loads(path.read_text(encoding="utf-8"))
        return {_nfc(str(x)).strip().lower() for x in raw if str(x).strip()}

    @staticmethod
    def _load_terms(path: Path) -> Set[str]:
        if not path.exists():
            return set()
        terms: Set[str] = set()
        for line in path.read_text(encoding="utf-8").splitlines():
            clean = _nfc(line).strip().lower()
            if clean and not clean.startswith("#"):
                terms.add(clean)
        return terms

    def all_exceptions(self) -> Set[str]:
        return self.builtin_exceptions | self.learned.exceptions

    def all_typos(self) -> Dict[str, Tuple[str, str]]:
        merged: Dict[str, Tuple[str, str]] = {
            k: (v, "builtin") for k, v in self.builtin_typos.items()
        }
        for k, v in self.learned.typos.items():
            merged[k] = (v, "learned")
        return merged

    def is_exception(self, token: str) -> bool:
        return _nfc(token).strip().lower() in self.all_exceptions()

    def stats(self) -> Dict[str, int]:
        return {
            "builtin_typos": len(self.builtin_typos),
            "builtin_exceptions": len(self.builtin_exceptions),
            "office_terms": len(self.office_terms),
            "learned_typos": len(self.learned.typos),
            "learned_exceptions": len(self.learned.exceptions),
        }


def _masked_spans(text: str, exceptions: Set[str]) -> List[Tuple[int, int]]:
    spans: List[Tuple[int, int]] = []
    for rx in (_URL_EMAIL_RE, _DOC_CODE_RE):
        for m in rx.finditer(text):
            spans.append((m.start(), m.end()))
    lower = text.lower()
    for exc in exceptions:
        if any(ch in exc for ch in ("/", "-", ".")):
            start = 0
            while True:
                idx = lower.find(exc, start)
                if idx == -1:
                    break
                spans.append((idx, idx + len(exc)))
                start = idx + len(exc)
    return spans


def _in_spans(start: int, end: int, spans: List[Tuple[int, int]]) -> bool:
    for s_start, s_end in spans:
        if start < s_end and end > s_start:
            return True
    return False


def check_text(
    text: str,
    dictionary: Optional[SpellDictionary] = None,
) -> List[SpellIssue]:
    """Kiểm tra chính tả và lặp từ trên một đoạn văn bản tiếng Việt."""
    if not text or not text.strip():
        return []

    dic = dictionary or SpellDictionary()
    norm = _nfc(text)
    exceptions = dic.all_exceptions()
    typos = dic.all_typos()
    skip_spans = _masked_spans(norm, exceptions)

    issues: List[SpellIssue] = []
    occupied_spans: List[Tuple[int, int]] = []

    # 1. Kiểm tra cụm nhiều từ trước (ưu tiên khớp dài nhất)
    multi_typos = sorted(
        ((k, v) for k, v in typos.items() if " " in k),
        key=lambda item: len(item[0]),
        reverse=True,
    )
    for wrong, (correct, source) in multi_typos:
        pattern = re.compile(rf"(?<!\w){re.escape(wrong)}(?!\w)", re.IGNORECASE | re.UNICODE)
        for m in pattern.finditer(norm):
            if _in_spans(m.start(), m.end(), skip_spans) or _in_spans(m.start(), m.end(), occupied_spans):
                continue
            token = m.group(0)
            if token.lower() in exceptions:
                continue
            issues.append(
                SpellIssue(
                    kind="typo",
                    token=token,
                    suggestion=_match_case(token, correct),
                    start=m.start(),
                    end=m.end(),
                    source=source,
                )
            )
            occupied_spans.append((m.start(), m.end()))

    # 2. Kiểm tra từng từ đơn và lỗi lặp từ liên tiếp
    prev_token_lower: Optional[str] = None
    prev_end = -1
    for m in _WORD_RE.finditer(norm):
        s, e = m.start(), m.end()
        token = m.group(0)
        tok_lower = token.lower()

        if _in_spans(s, e, skip_spans) or _in_spans(s, e, occupied_spans):
            prev_token_lower = tok_lower
            prev_end = e
            continue

        if tok_lower in exceptions:
            prev_token_lower = tok_lower
            prev_end = e
            continue

        if tok_lower in typos:
            correct, source = typos[tok_lower]
            issues.append(
                SpellIssue(
                    kind="typo",
                    token=token,
                    suggestion=_match_case(token, correct),
                    start=s,
                    end=e,
                    source=source,
                )
            )
            occupied_spans.append((s, e))
        elif (
            prev_token_lower == tok_lower
            and not token.isdigit()
            and len(token) >= 2
            and norm[prev_end:s].strip() == ""
            and "\n" not in norm[prev_end:s]
        ):
            issues.append(
                SpellIssue(
                    kind="duplicate_word",
                    token=f"{norm[prev_end - len(token):prev_end]} {token}",
                    suggestion=token,
                    start=prev_end - len(token),
                    end=e,
                    source="rule",
                )
            )

        prev_token_lower = tok_lower
        prev_end = e

    issues.sort(key=lambda item: item.start)
    return issues


def audit_paragraphs(
    paragraphs: Iterable[str],
    dictionary: Optional[SpellDictionary] = None,
) -> List[Tuple[int, SpellIssue]]:
    """Kiểm tra danh sách đoạn văn, trả về (paragraph_index_0_based, SpellIssue)."""
    dic = dictionary or SpellDictionary()
    results: List[Tuple[int, SpellIssue]] = []
    for idx, text in enumerate(paragraphs):
        for issue in check_text(text, dic):
            results.append((idx, issue))
    return results
