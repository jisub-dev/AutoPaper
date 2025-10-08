#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Build an Excel of Figure/Table metadata from pdffigures2 outputs.

요약
- pdfs/ 아래 PDF들을 자동 탐색해 각 파일별로 pdffigures2를 실행하고,
  out-dir/{paper_name}/ 하위에 fig-/data-/fulltext- 산출물을 생성합니다.
- 생성된 JSON을 읽어 Figure/Table 메타데이터를 Excel로 정리합니다.

주의
- '스윕(추가 이미지 추출)', '메타데이터 저장', '친구 코드 가미' 전부 제거된 최소 동작본입니다.
"""

from pathlib import Path
import argparse, json, subprocess, hashlib, sys, re, time, shutil
from datetime import datetime
import unicodedata as U
from typing import List, Dict, Any, Optional
import re
from statistics import median


# ------------------------------
# 유틸
# ------------------------------

# 엑셀 금지 제어문자 제거 헬퍼
_ILLEGAL_XLSX_RE = re.compile(r'[\x00-\x08\x0B\x0C\x0E-\x1F]')

def xlsx_clean(value) -> str:
    if value is None:
        return ""
    s = to_nfc(str(value))
    # 금지 제어문자 제거 + 줄 구분자 정리
    s = _ILLEGAL_XLSX_RE.sub('', s)
    s = s.replace('\ufeff', '')      # BOM
    s = s.replace('\u2028', ' ')     # LINE SEPARATOR
    s = s.replace('\u2029', ' ')     # PARAGRAPH SEPARATOR
    return s.strip()

_JOURNAL_AUTHOR_PATTERNS = [
    r'\bISSN\b', r'\beISSN\b', r'\bDOI\b', r'\bhttp[s]?://', r'\bwww\.',
    r'\bVol\.?\b', r'\bNo\.?\b', r'\bIssue\b', r'\bPages?\b', r'\bp\.\s*\d',
    r'\bJournal\b', r'\bJ\.\s*[A-Z]', r'\bTransactions\b', r'\bProceedings\b',
    r'\b(Received|Accepted|Published)\b', r'\bCopyright\b', r'\bOpen Access\b',
    r'제\s*\d+\s*권', r'제\s*\d+\s*호', r'학회지', r'한국어병학회지',
    r'Corresponding author', r'Author information', r'Authors?\b', r'@',
    # 흔한 저자 표기: "Kim J.-H.", "Min K.-S.", "Smith J."
    r'[A-Z][a-z]+(\s+[A-Z]\.){1,3}',
    # 기관/부서 패턴
    r'Department|University|College|Laboratory|Institute|센터|연구소|대학교',
]

def _is_journal_or_author_line(text: str) -> bool:
    if not text:
        return False
    for pat in _JOURNAL_AUTHOR_PATTERNS:
        if re.search(pat, text, flags=re.I):
            return True
    # 너무 많은 쉼표로 이어진 저자열(이름, 이름, 이름…)
    if text.count(',') >= 3 and len(text) < 180:
        return True
    return False

def _clean_title_noise(t: str) -> str:
    t = re.sub(r'\s+', ' ', t or '').strip()
    ban_patterns = [
        r'\bType of the Paper\b.*',
        r'\bArticle\b.*', r'\bReview\b.*', r'\bCommunication\b.*',
        r'\bShort Communication\b.*', r'\bNote\b.*',
        r'\bResearch (Article|Paper)\b.*',
        r'\bISSN\b.*', r'\bDOI\b.*', r'^\s*Abstract\b.*', r'^\s*Keywords\b.*',
        r'\bReceived\b.*', r'\bAccepted\b.*', r'\bPublished\b.*',
    ]
    for pat in ban_patterns:
        t = re.sub(pat, '', t, flags=re.I).strip()
    t = re.sub(r'[\-–—]\s*$', '', t)
    return t.strip(' .;:,')

def _join_lines(lines):
    s = " ".join(lines)
    # 줄바꿈 하이픈만 제거(단어 내부 하이픈은 유지)
    s = re.sub(r'(?<=\w)-\s+(?=\w)', '', s)
    return _clean_title_noise(s)


def split_order_and_clean(paper_id: str) -> tuple[int, str]:
    """
    '10. 논문_증빙_SCIE' -> (10, '논문_증빙_SCIE')
    '1) Foo' / '3 - Bar' 같은 변형도 느슨하게 지원
    매칭 안 되면 (0, 원문)
    """
    import re
    if not paper_id:
        return 0, ""
    m = re.match(r'^\s*(\d+)\s*[\.)\-:]\s*(.+)$', paper_id)
    if m:
        return int(m.group(1)), m.group(2).strip()
    # 엄격 버전 (정말 '12. '만 허용하려면 위 대신 이걸 사용)
    # m = re.match(r'^\s*(\d+)\s*\.\s*(.+)$', paper_id)
    # if m: return int(m.group(1)), m.group(2).strip()
    return 0, paper_id.strip()


def _norm_path_for_key(p: str) -> str:
    """경로 키 표준화: 슬래시/대소문자/여백 정리."""
    if not p:
        return ""
    p = p.strip().replace("\\", "/")
    # 윈도우/맥 혼용 대비: 드라이브 레터 소문자, 전체 소문자
    return p.lower()


def dedupe_rows(rows: list[dict]) -> list[dict]:
    """
    중복 제거 규칙:
      1) file_path 있으면 (paper_id, normalized file_path)로 고유화 → 캡션 긴 쪽 유지
      2) file_path 없으면 (paper_id, kind, page, name)로 고유화 → 캡션 긴 쪽 유지
    """
    best_by_key = {}

    for r in rows:
        paper_id = r.get("paper_id", "")
        fpath = _norm_path_for_key(r.get("file_path", ""))
        if fpath:
            key = ("P", paper_id, fpath)
        else:
            key = ("M",
                   paper_id,
                   (r.get("kind") or "").strip().lower(),
                   int(r.get("page") if str(r.get("page","")).isdigit() else -1),
                   (r.get("name") or "").strip().lower())

        # 충돌 시 캡션이 더 긴 쪽을 선택
        if key in best_by_key:
            prev = best_by_key[key]
            prev_cap = (prev.get("caption_full") or "")
            curr_cap = (r.get("caption_full") or "")
            if len(curr_cap) > len(prev_cap):
                best_by_key[key] = r
        else:
            best_by_key[key] = r

    return list(best_by_key.values())

def _num_from_name_only(name: str, kind_hint: str = "") -> int | None:
    """name에서만 번호 추출(Figure/Table/그림/표 지원)"""
    it = {"name": name or ""}
    return _extract_number_from_fields(it, kind_hint or "")

def _standard_img_path_from_name(kind: str, name: str, paper_id_raw: str, fig_root: Path) -> str:
    """
    name(예: 'Figure 6', '표 3')에서 번호를 뽑아
    fig_root/{paper_id_raw}/Fig6.png(or Table3.png) 같은 표준 경로를 구성.
    실제 파일이 있으면 그 경로를, 없으면 그래도 표준 경로 문자열을 돌려준다.
    """
    num = _num_from_name_only(name, kind)
    if not num:
        return ""  # 번호를 못 뽑으면 빈 값

    prefix = "Fig" if kind.lower().startswith("fig") or kind == "Figure" else "Table"
    base = fig_root / paper_id_raw
    # 존재 체크 우선순위: png → jpg → jpeg → Fig{n}_*.png 와일드카드
    for cand in [
        base / f"{prefix}{num}.png",
        base / f"{prefix}{num}.jpg",
        base / f"{prefix}{num}.jpeg",
    ]:
        if cand.exists():
            return str(cand)

    # 와일드카드(예: Fig6_something.png)
    for cand in base.glob(f"{prefix}{num}*.png"):
        return str(cand)
    for cand in base.glob(f"{prefix}{num}*.jpg"):
        return str(cand)
    for cand in base.glob(f"{prefix}{num}*.jpeg"):
        return str(cand)

    # 그래도 없으면 표준 경로 문자열이라도 반환(사후 수동 정정용)
    return str(base / f"{prefix}{num}.png")


def shorten_caption(caption: str, skip_chars: int = 10) -> str:
    import re
    if not caption:
        return caption

    s = re.sub(r"\s+", " ", caption.strip())

    # 1) 출처/저작권 꼬리 제거
    s = re.sub(r'\b(Reprinted|Adapted|Modified|Permission).*', '', s, flags=re.I)

    # 2) 첫 문장만 남기기 (소수점, 이니셜은 유지)
    pat = re.compile(r"(?<!\d)(?<!\b[A-Z])\.(?!\d)(?=\s+(?:[A-Z(\[\"']|$))")
    m = None
    for mm in pat.finditer(s):
        if mm.start() >= min(len(s), skip_chars):
            m = mm
            break
    if m:
        return s[: m.end()].strip()
    return s.strip()




def to_nfc(x):
    if x is None:
        return ""
    return U.normalize("NFC", str(x))

def norm(s: str) -> str:
    """이름 매칭 시 사용할 간단한 정규화(영숫자만 남김)"""
    return re.sub(r"[^A-Za-z0-9]+", "", (s or ""))

def _safe_rename(src: Path, dst: Path) -> Path:
    """이미 존재하면 _1, _2… 붙여서 충돌 없이 리네임."""
    dst = dst.with_suffix(src.suffix.lower())
    if not dst.exists():
        src.rename(dst); return dst
    i = 1
    while True:
        cand = dst.with_stem(dst.stem + f"_{i}")
        if not cand.exists():
            src.rename(cand); return cand
        i += 1

def _calculate_title_confidence(text: str, avg_fontsize: float, y_position: float, page_height: float) -> float:
    """
    제목 후보의 신뢰도 점수 계산 (0~100)
    높을수록 실제 제목일 가능성 ↑
    """
    score = 50.0  # 기본 점수
    
    # 1) 길이 점수 (40~120자 최적)
    L = len(text)
    if 40 <= L <= 120:
        score += 20
    elif 20 <= L < 40:
        score += 10
    elif L > 180:
        score -= 20  # 너무 길면 감점
    elif L < 20:
        score -= 15  # 너무 짧으면 감점
    
    # 2) 위치 점수 (상단 25~40%가 최적)
    rel_y = y_position / page_height if page_height > 0 else 0.5
    if 0.25 <= rel_y <= 0.40:
        score += 15
    elif 0.15 <= rel_y < 0.25 or 0.40 < rel_y <= 0.50:
        score += 5
    elif rel_y < 0.15 or rel_y > 0.55:
        score -= 15
    
    # 3) 폰트 크기 (12pt 이상이면 가산점)
    if avg_fontsize >= 14:
        score += 10
    elif avg_fontsize >= 12:
        score += 5
    
    # 4) 저자명 패턴 강력 감점 (핵심!)
    # 한국어 저자명: "박주면 * · 정해근", "문성용·이미희·정경미"
    if re.search(r'[가-힣]{2,4}\s*[·ㆍ,]\s*[가-힣]{2,4}', text):
        score -= 50
    # 영문 저자명: "Yoon Seok Choi 1 and", "Kim, J.-H."
    if re.search(r'\b[A-Z][a-z]+\s+[A-Z][a-z]+\s+[A-Z][a-z]+\s+\d', text):
        score -= 50
    if re.search(r'\b[A-Z][a-z]+,\s*[A-Z]\.-?[A-Z]\.', text):
        score -= 50
    # 기관명: "National Institute", "Research Institute"
    if re.search(r'\b(National|Research|Fisheries|Science)\s+(Institute|Center)', text, re.I):
        score -= 40
    
    # 5) 노이즈 패턴 감점
    if _is_journal_or_author_line(text):
        score -= 40
    
    # 특정 저널 키워드가 있으면 대폭 감점
    noise_keywords = ['ISSN', 'eISSN', 'DOI', 'http://', 'www.', 'pISSN',
                      'Vol.', 'Issue', 'Pages', 'Received', 'Accepted',
                      'Copyright', 'Open Access', '@', 'Department', 'University',
                      'Republic of Korea', 'Geumsan', 'Yeosu', 'Jejudo']
    for kw in noise_keywords:
        if kw.lower() in text.lower():
            score -= 30
            break
    
    # 6) 구조적 특징 가산점
    # - 첫 글자 대문자로 시작
    if text and text[0].isupper():
        score += 5
    # - 마침표로 끝나지 않음 (제목은 보통 마침표 없음)
    if not text.endswith('.'):
        score += 5
    # - 괄호가 너무 많으면 감점 (저자 정보 가능성)
    if text.count('(') + text.count(')') >= 4:
        score -= 10
    # - 숫자 상첨자(저자 소속 표시)가 있으면 감점
    if re.search(r'\d\s*[,·]|[,·]\s*\d', text):
        score -= 25
    
    # 7) Abstract나 Introduction으로 시작하면 제목 아님
    if re.match(r'^\s*(Abstract|Introduction|Keywords|Materials?|Methods?)\b', text, re.I):
        score -= 60
    
    return max(0.0, min(100.0, score))


def _extract_title_candidates(page, page_height: float, region_y_range: tuple) -> list:
    """
    제목 후보들을 추출하고 신뢰도 점수와 함께 반환
    Returns: [(score, joined_text, avg_fontsize, y_position), ...]
    """
    top_min, top_max = region_y_range
    
    blocks = page.get_text("dict").get("blocks", [])
    raw_lines = []
    
    # 1단계: 모든 라인 수집
    for b in blocks:
        if b.get("type") != 0:
            continue
        for ln in b.get("lines", []):
            y0 = float((ln.get("bbox") or [0,0,0,0])[1])
            parts, sizes = [], []
            for sp in ln.get("spans", []):
                txt = (sp.get("text") or "").strip()
                if not txt:
                    continue
                x0 = float((sp.get("bbox") or [0,0,0,0])[0])
                sz = float(sp.get("size", 0.0))
                parts.append((x0, txt))
                sizes.append(sz)
            if not parts:
                continue
            parts.sort(key=lambda t: t[0])
            text = " ".join(p[1] for p in parts).strip()
            if not text:
                continue
            avg_size = sum(sizes) / len(sizes)
            raw_lines.append((y0, avg_size, text))
    
    # 2단계: 반복 텍스트 감지 (저자명이 여러 번 나오는 패턴 제거)
    from collections import Counter
    text_counts = Counter(norm(tx) for _, _, tx in raw_lines)
    repeated_texts = {txt for txt, cnt in text_counts.items() if cnt >= 3}  # 3회 이상 반복
    
    # 추가: 짧은 저자명 패턴 (15자 이하 + 특수문자 많음)
    author_like = set()
    for _, _, tx in raw_lines:
        if len(tx) < 20 and (tx.count('·') >= 2 or tx.count('ㆍ') >= 2 or 
                              tx.count(',') >= 2 or tx.count('*') >= 1):
            author_like.add(norm(tx))
    
    if not raw_lines:
        return []
    
    # 3단계: 필터링 (반복 텍스트 + 저자 패턴 제외)
    filtered = []
    for y, sz, tx in raw_lines:
        if not (top_min <= y <= top_max):
            continue
        
        # 반복 텍스트나 저자 패턴이면 제외
        tx_norm = norm(tx)
        if tx_norm in repeated_texts or tx_norm in author_like:
            continue
        
        # 기존 저널/저자 필터
        if _is_journal_or_author_line(tx):
            continue
        
        tx_clean = _clean_title_noise(tx)
        if len(tx_clean) < 10 or len(tx_clean) > 280:
            continue
        filtered.append((y, sz, tx_clean))
    
    if not filtered:
        return []
    
    # 그룹화 (비슷한 폰트 크기끼리)
    filtered.sort(key=lambda t: (t[0], -t[1]))
    sizes_rounded = [round(sz, 1) for _, sz, _ in filtered]
    from collections import Counter
    mode_sz = Counter(sizes_rounded).most_common(1)[0][0]
    
    cand = [t for t in filtered if abs(round(t[1], 1) - mode_sz) <= 1.5]
    cand.sort(key=lambda t: t[0])
    
    # 연속 라인 그룹화
    y_list = [y for y, _, _ in cand]
    gap_med = median([j - i for i, j in zip(y_list, y_list[1:])]) if len(y_list) > 1 else 12.0
    max_gap = max(10.0, gap_med * 2.0)
    
    groups, grp, prev_y = [], [], None
    ban_re = re.compile(r'^(Abstract|Keywords|Introduction)\b', re.I)
    for y, sz, tx in cand:
        if ban_re.search(tx):
            break
        if prev_y is None or (y - prev_y) <= max_gap:
            grp.append((y, sz, tx))
        else:
            if grp:
                groups.append(grp)
            grp = [(y, sz, tx)]
        prev_y = y
    if grp:
        groups.append(grp)
    
    # 각 그룹을 후보로 변환
    candidates = []
    for g in groups:
        lines = [tx for _, _, tx in g]
        joined = _join_lines(lines)
        avg_sz = sum(sz for _, sz, _ in g) / len(g)
        y_pos = g[0][0]  # 첫 라인의 y 좌표
        
        if len(joined) < 15:
            continue
        
        score = _calculate_title_confidence(joined, avg_sz, y_pos, page_height)
        candidates.append((score, joined, avg_sz, y_pos))
    
    return sorted(candidates, key=lambda x: x[0], reverse=True)

def extract_title_from_pdf(pdf_path: Path, ocr_fallback: bool = False) -> str:
    import fitz
    try:
        doc = fitz.open(str(pdf_path))
        
        # 0) 메타데이터 우선 (신뢰도 높으면)
        meta_title = _clean_title_noise((doc.metadata or {}).get("title") or "")
        if meta_title and len(meta_title) >= 30:
            meta_score = _calculate_title_confidence(meta_title, 12.0, 0.3 * 800, 800)
            if meta_score >= 60:
                return meta_title
        
        page = doc.load_page(0)
        H = float(page.rect.height)
        
        # 1차 시도: 좁은 영역 (20~45%)
        candidates = _extract_title_candidates(page, H, (H * 0.20, H * 0.45))
        
        # 2차 시도: 넓은 영역 (15~50%)
        if not candidates or (candidates and candidates[0][0] < 50):
            candidates_wide = _extract_title_candidates(page, H, (H * 0.15, H * 0.50))
            if candidates_wide:
                candidates.extend(candidates_wide)
                candidates = sorted(set(candidates), key=lambda x: x[0], reverse=True)
        
        # 3차 시도: 더 넓은 영역 (10~55%)
        if not candidates or (candidates and candidates[0][0] < 40):
            candidates_wider = _extract_title_candidates(page, H, (H * 0.10, H * 0.55))
            if candidates_wider:
                candidates.extend(candidates_wider)
                candidates = sorted(set(candidates), key=lambda x: x[0], reverse=True)
        
        # 최종 선택: 신뢰도 60 이상인 것 중 최고점
        best = None
        for score, text, _, _ in candidates:
            if score >= 60:
                best = text
                break
        
        # 신뢰도 60 미만이면 차선책
        if not best and candidates:
            # 길이 40자 이상이면서 가장 높은 점수
            for score, text, _, _ in candidates:
                if len(text) >= 40:
                    best = text
                    break
            # 그것도 없으면 그냥 최고점
            if not best:
                best = candidates[0][1]
        
        # 4) OCR 폴백
        if ocr_fallback and (not best or len(best) < 40):
            try:
                import pytesseract, io
                from PIL import Image
                pix = page.get_pixmap(dpi=300, alpha=False)
                img = Image.open(io.BytesIO(pix.tobytes("png")))
                raw = pytesseract.image_to_string(img, lang="eng", config="--psm 6")
                lines_ocr = [l.strip() for l in raw.splitlines() if l.strip()]
                take = []
                for l in lines_ocr[:12]:
                    if _is_journal_or_author_line(l):
                        continue
                    if re.match(r'^(Abstract|Keywords|Introduction)\b', l, re.I):
                        break
                    take.append(l)
                ocr_title = _join_lines(take)
                ocr_score = _calculate_title_confidence(ocr_title, 12.0, 0.3 * H, H)
                if ocr_score > 50 and len(ocr_title) > len(best or ""):
                    best = ocr_title
            except Exception:
                pass
        
        return best or pdf_path.stem
    
    except Exception:
        return pdf_path.stem

def clean_noise(t: str) -> str:
    t = re.sub(r'\s+', ' ', t or '').strip()

    # 제목에 들어가면 안 되는 흔한 노이즈들 제거
    ban_patterns = [
        r'\bType of the Paper\b.*',           # MDPI 상단
        r'\bArticle\b.*', r'\bReview\b.*', r'\bCommunication\b.*',
        r'\bShort Communication\b.*', r'\bNote\b.*',
        r'\bResearch (Article|Paper)\b.*',
        r'\bReceived\b.*', r'\bAccepted\b.*', r'\bPublished\b.*',
        r'\bAbstract\b.*', r'\bKeywords\b.*',
        r'\bMDPI\b.*', r'\bElsevier\b.*', r'\bSpringer\b.*',
        r'\bWiley\b.*', r'\bTaylor & Francis\b.*', r'\bSAGE\b.*',
        r'\bISSN\b.*', r'\bDOI\b.*'
    ]
    for pat in ban_patterns:
        t = re.sub(pat, '', t, flags=re.IGNORECASE).strip()

    # 남은 괄호/대쉬 꼬리 정리
    t = re.sub(r'[\-–—]\s*$', '', t)
    t = t.strip(' .;:,')
    return t


# def extract_title_from_pdf(pdf_path: Path, ocr_fallback: bool = False) -> str:
#     import fitz
#     try:
#         doc = fitz.open(str(pdf_path))

#         # 0) 메타데이터 우선(저널/저자 라인으로 판단되면 버림)
#         meta_title = _clean_title_noise((doc.metadata or {}).get("title") or "")
#         if meta_title and len(meta_title) >= 30 and not _is_journal_or_author_line(meta_title):
#             return meta_title

#         page = doc.load_page(0)
#         H = float(page.rect.height)
#         # 제목이 들어갈 가능성이 높은 영역(상단 20~45%)
#         top_min, top_max = H * 0.20, H * 0.45

#         # 1) 첫 페이지 텍스트 블록 -> 라인들 수집
#         blocks = page.get_text("dict").get("blocks", [])
#         raw_lines = []  # (y0, avg_font_size, text)
#         for b in blocks:
#             if b.get("type") != 0:
#                 continue
#             for ln in b.get("lines", []):
#                 y0 = float((ln.get("bbox") or [0,0,0,0])[1])
#                 parts, sizes = [], []
#                 for sp in ln.get("spans", []):
#                     txt = (sp.get("text") or "").strip()
#                     if not txt:
#                         continue
#                     x0 = float((sp.get("bbox") or [0,0,0,0])[0])
#                     sz = float(sp.get("size", 0.0))
#                     parts.append((x0, txt))
#                     sizes.append(sz)
#                 if not parts:
#                     continue
#                 parts.sort(key=lambda t: t[0])
#                 text = " ".join(p[1] for p in parts).strip()
#                 if not text:
#                     continue
#                 avg_size = sum(sizes) / len(sizes)
#                 raw_lines.append((y0, avg_size, text))

#         if not raw_lines:
#             raise RuntimeError("no text on page 1")

#         # 2) 영역/필터/길이 기준으로 후보 라인만 남기기
#         filtered = []
#         for y, sz, tx in raw_lines:
#             # 위치: 상단 너무 붙은 저널머리말(0~0.12H)과 중간 이후(>0.55H)는 제외
#             if not (top_min <= y <= top_max):
#                 continue
#             # 저널/저자/메타 라인 제거
#             if _is_journal_or_author_line(tx):
#                 continue
#             # 길이 기준
#             tx_clean = _clean_title_noise(tx)
#             if len(tx_clean) < 10 or len(tx_clean) > 260:
#                 continue
#             filtered.append((y, sz, tx_clean))

#         # 후보가 없으면 영역을 조금 확장(상단 15~50%)
#         if not filtered:
#             for y, sz, tx in raw_lines:
#                 if not (H * 0.15 <= y <= H * 0.50):
#                     continue
#                 if _is_journal_or_author_line(tx):
#                     continue
#                 tx_clean = _clean_title_noise(tx)
#                 if len(tx_clean) < 10 or len(tx_clean) > 260:
#                     continue
#                 filtered.append((y, sz, tx_clean))

#         if not filtered:
#             raise RuntimeError("no candidate lines")

#         # 3) 비슷한 폰트 크기 라인들 묶기 → 연속 그룹 만들기
#         filtered.sort(key=lambda t: (t[0], -t[1]))
#         sizes_rounded = [round(sz, 1) for _, sz, _ in filtered]
#         from collections import Counter
#         mode_sz = Counter(sizes_rounded).most_common(1)[0][0]

#         # 모드 근처(±1.0pt)만 우선 채택
#         cand = [t for t in filtered if abs(round(t[1], 1) - mode_sz) <= 1.0]
#         cand.sort(key=lambda t: t[0])

#         # 라인 사이 간격 중앙값으로 묶기
#         y_list = [y for y, _, _ in cand]
#         gap_med = median([j - i for i, j in zip(y_list, y_list[1:])]) if len(y_list) > 1 else 12.0
#         max_gap = max(10.0, gap_med * 1.8)

#         groups, grp, prev_y = [], [], None
#         ban_re = re.compile(r'^(Abstract|Keywords)\b', re.I)
#         for y, sz, tx in cand:
#             if ban_re.search(tx):
#                 break
#             if prev_y is None or (y - prev_y) <= max_gap:
#                 grp.append((y, sz, tx))
#             else:
#                 if grp:
#                     groups.append(grp)
#                 grp = [(y, sz, tx)]
#             prev_y = y
#         if grp:
#             groups.append(grp)

#         # 4) 가장 "제목 같은" 그룹 고르기: (총 길이, 평균 폰트, 라인 수)로 스코어링
#         scored = []
#         for g in groups:
#             lines = [tx for _, _, tx in g]
#             joined = _join_lines(lines)
#             if _is_journal_or_author_line(joined):
#                 continue
#             L = len(joined)
#             if L < 15 or L > 260:
#                 continue
#             avg_sz = sum(sz for _, sz, _ in g) / len(g)
#             score = (L, avg_sz, len(g))
#             scored.append((score, joined))

#         # 후보 없으면 cand 자체에서 최선 뽑기
#         title = ""
#         if scored:
#             scored.sort(reverse=True)
#             title = scored[0][1]
#         else:
#             fallback = _join_lines([tx for _, _, tx in cand])
#             title = fallback if len(fallback) >= 15 else pdf_path.stem

#         # 5) 너무 짧거나 의심스러우면 파일명으로 폴백
#         if len(title) < 15:
#             title = pdf_path.stem

#         # 6) OCR 폴백 (스캔본 등)
#         if ocr_fallback and len(title) < 40:
#             try:
#                 import pytesseract, io
#                 from PIL import Image
#                 pix = page.get_pixmap(dpi=300, alpha=False)
#                 img = Image.open(io.BytesIO(pix.tobytes("png")))
#                 raw = pytesseract.image_to_string(img, lang="eng", config="--psm 6")
#                 lines_ocr = [l.strip() for l in raw.splitlines() if l.strip()]
#                 # 상단 6~10줄 합치되, 저널/저자 라인은 제외
#                 take = []
#                 for l in lines_ocr[:10]:
#                     if _is_journal_or_author_line(l):
#                         continue
#                     if re.match(r'^(Abstract|Keywords)\b', l, re.I):
#                         break
#                     take.append(l)
#                 ocr_title = _join_lines(take)
#                 if len(ocr_title) > len(title):
#                     title = ocr_title
#             except Exception:
#                 pass

#         return title or pdf_path.stem

#     except Exception:
#         return pdf_path.stem




def build_title_map(pdf_dir: Path, ocr_fallback: bool = False) -> Dict[str, str]:
    title_map = {}
    for pdf in sorted(pdf_dir.rglob("*.pdf")):
        title_map[pdf.stem] = extract_title_from_pdf(pdf, ocr_fallback=ocr_fallback)
    return title_map

def build_pagecount_map(pdf_dir: Path) -> Dict[str, int]:
    import fitz
    m = {}
    for pdf in sorted(pdf_dir.rglob("*.pdf")):
        try:
            with fitz.open(str(pdf)) as doc:
                m[pdf.stem] = doc.page_count
        except Exception:
            m[pdf.stem] = 0
    return m

def normalize_page(raw_page, paper_id: str, page_counts: Dict[str, int]) -> int:
    # 숫자 파싱
    try:
        p = int(raw_page)
    except Exception:
        return -1

    if p < 0:
        return -1

    total = page_counts.get(paper_id, 0)

    if total > 0:
        # 0-based 범위면 +1
        if 0 <= p < total:
            return p + 1
        # 이미 1-based 범위면 그대로
        if 1 <= p <= total:
            return p
        # 이상치 보정(간혹 total+1로 오는 등)
        if p == total + 1:
            return total
        return min(max(1, p), total)
    else:
        # total 모르면 휴리스틱: 0이면 1로, 그 외는 그대로
        return 1 if p == 0 else p



# 실제 번호 추출: name/label/caption 등에서 우선적으로 뽑기 (영문/국문)
_NUM_PATTERNS = [
    r"(?:^|\s)(?:fig(?:ure)?|그림)\s*[-.:]?\s*(\d+)",
    r"(?:^|\s)(?:table|표)\s*[-.:]?\s*(\d+)",
    r"(?:^|\s)(\d+)"
]
_NUM_RES = [re.compile(p, re.IGNORECASE) for p in _NUM_PATTERNS]

def _extract_number_from_fields(it: dict, kind: str) -> int | None:
    """
    Figure/Table 번호를 caption/name/label에서 최대한 정확히 뽑기.
    """
    candidates = [
        it.get("name") or "",
        it.get("label") or "",
        it.get("figLabel") or "",
        it.get("caption") or it.get("figCaption") or it.get("captionText") or "",
        it.get("title") or "",
    ]
    text = " ".join(str(x) for x in candidates if x)

    # 캡션 맨 앞 "Fig. X", "Figure X" 우선
    m = re.match(r'^\s*(?:Fig(?:ure)?|그림|표)\s*\.?\s*(\d+)', text, re.I)
    if m:
        try:
            return int(m.group(1))
        except:
            pass

    # 그 외 패턴들 검사
    for rx in _NUM_RES:
        m = rx.search(text)
        if m:
            try:
                return int(m.group(1))
            except:
                pass
    return None


# 진행 상황 표시
def _fmt_dur(sec: float) -> str:
    sec = int(sec)
    h = sec // 3600
    m = (sec % 3600) // 60
    s = sec % 60
    return f"{h:02d}:{m:02d}:{s:02d}"

def _progress_line(i: int, total: int, start_ts: float, current_pdf: str = "") -> str:
    elapsed = time.time() - start_ts
    done = max(1, i)
    rate = elapsed / done
    eta = max(0, rate * (total - done))
    pct = (done / total) * 100 if total else 100.0
    try:
        width = shutil.get_terminal_size((100, 20)).columns
    except Exception:
        width = 100
    left = f"[{done}/{total}] {pct:6.2f}%  elapsed {_fmt_dur(elapsed)}  ETA {_fmt_dur(eta)}"
    tail = f"  | {current_pdf}"
    bar_space = max(10, width - len(left) - len(tail) - 5)
    filled = int(bar_space * (done / total)) if total else bar_space
    bar = "█" * filled + "·" * (bar_space - filled)
    return f"{left}  [{bar}]{tail}"

# ------------------------------
# pdffigures2 실행
# ------------------------------
def run_pdffigures2(jar: Path, pdf_dir: Path, out_dir: Path,
                    java_bin: str = "java", threads: int = 0, dpi: int = 200):
    """
    각 PDF를 out_dir/{paper}/ 아래로 추출.
    - 1) -m + -d   -> figures + data-*.json
    - 2) -g        -> fulltext-*.json
    """
    out_dir.mkdir(parents=True, exist_ok=True)

    pdf_list = sorted([p for p in pdf_dir.rglob("*") if p.suffix.lower() == ".pdf"])
    total = len(pdf_list)
    if total == 0:
        print(f"[warn] No PDFs under {pdf_dir}", file=sys.stderr)
        return

    start_ts = time.time()
    fail_cnt = 0

    for idx, pdf in enumerate(pdf_list, start=1):
        paper = pdf.stem
        odir = out_dir / paper
        odir.mkdir(parents=True, exist_ok=True)

        log1 = odir / "pdffigures2_data.log"
        stats1 = odir / "stats_data.json"
        cmd1 = [
            java_bin, "-Xmx2G", "-jar", str(jar), str(pdf),
            "-m", str(odir / "fig-"),
            "-d", str(odir / "data-"),
            "-i", str(dpi),
            "-t", str(max(0, threads)),
            "-e", "-s", str(stats1), "-q"
        ]

        log2 = odir / "pdffigures2_fulltext.log"
        stats2 = odir / "stats_fulltext.json"
        cmd2 = [
            java_bin, "-Xmx2G", "-jar", str(jar), str(pdf),
            "-g", str(odir / "fulltext-"),
            "-i", str(dpi),
            "-t", str(max(0, threads)),
            "-e", "-s", str(stats2), "-q"
        ]

        print("\r" + _progress_line(idx-1, total, start_ts, current_pdf=f"{pdf.name} [data]"),
              end="", flush=True)
        try:
            with open(log1, "wb") as lf:
                subprocess.run(cmd1, check=True, stdout=lf, stderr=lf)
        except subprocess.CalledProcessError as e:
            fail_cnt += 1
            with open(log1, "ab") as lf:
                lf.write(f"\n[Python] data-phase returncode={e.returncode}\n".encode("utf-8"))

        print("\r" + _progress_line(idx-1, total, start_ts, current_pdf=f"{pdf.name} [fulltext]"),
              end="", flush=True)
        try:
            with open(log2, "wb") as lf:
                subprocess.run(cmd2, check=True, stdout=lf, stderr=lf)
        except subprocess.CalledProcessError as e:
            fail_cnt += 1
            with open(log2, "ab") as lf:
                lf.write(f"\n[Python] fulltext-phase returncode={e.returncode}\n".encode("utf-8"))

        print("\r" + _progress_line(idx, total, start_ts, current_pdf=pdf.name),
              end="", flush=True)

        # pdffigures2가 만든 결과 이미지들(FigX/TableY) 이름 정리 보조
        try:
            json_paths = sorted(odir.glob("data-*.json")) or sorted(odir.glob("fulltext-*.json"))

            items = []  # {kind, img: Path, num: int|None}
            def _push_item(kind: str, it: dict):
                img = resolve_img_path_from_json(it, odir, paper_id=paper)
                if not img:
                    img = best_match_image(kind, it.get("name") or "", paper, odir)
                if not img:
                    return
                num = _extract_number_from_fields(it, kind)
                items.append({"kind": kind, "img": Path(img), "num": num})

            for jp in json_paths:
                try:
                    payload = json.loads(jp.read_text(encoding="utf-8"))
                except Exception:
                    continue

                if isinstance(payload, list):  # data-*.json
                    for it in payload:
                        kind = it.get("figType") or it.get("type")
                        if kind in ("Figure", "Table"):
                            _push_item(kind, it)
                elif isinstance(payload, dict):  # fulltext-*.json
                    for key, kind in (("figures","Figure"), ("tables","Table")):
                        for it in (payload.get(key) or []):
                            _push_item(kind, it)

            from collections import defaultdict
            by_kind = defaultdict(list)
            for it in items:
                by_kind[it["kind"]].append(it)

            for kind, arr in by_kind.items():
                used = set()
                for it in arr:
                    if it["num"] and it["img"].exists():
                        prefix = "Fig" if kind == "Figure" else "Table"
                        dst = odir / f"{prefix}{it['num']}.png"
                        _safe_rename(it["img"], dst)
                        used.add(it["num"])
                seq = 1
                for it in arr:
                    if it["num"] is None and it["img"].exists():
                        while seq in used:
                            seq += 1
                        prefix = "Fig" if kind == "Figure" else "Table"
                        dst = odir / f"{prefix}{seq}.png"
                        _safe_rename(it["img"], dst)
                        used.add(seq)
                        seq += 1
        except Exception:
            pass

    print()
    elapsed = time.time() - start_ts
    print(f"[done] processed: {total - fail_cnt}/{total}  failed: {fail_cnt}  elapsed: {_fmt_dur(elapsed)}")
    if fail_cnt:
        print(f"[hint] See logs under {out_dir}\\<paper>\\pdffigures2_*.log", file=sys.stderr)

# ------------------------------
# 이미지 경로 결정
# ------------------------------
def resolve_img_path_from_json(it: dict, fig_dir: Path, paper_id: str = "") -> str:
    cand = it.get("renderURL") or it.get("renderURLLocal") or ""
    if not cand:
        return ""
    p = Path(cand)

    if not p.is_absolute():
        primary = fig_dir / p.name
        if primary.exists():
            return str(primary)
        if paper_id:
            nested = fig_dir / paper_id / p.name
            if nested.exists():
                return str(nested)
            nested2 = fig_dir / paper_id / "fig" / p.name
            if nested2.exists():
                return str(nested2)
        deep = fig_dir / cand
        if deep.exists():
            return str(deep)
        return ""
    return str(p) if p.exists() else ""

def best_match_image(kind: str, name: str, paper_id: str, fig_dir: Path, num: int | None = None) -> str:
    search_dirs = [fig_dir]
    if paper_id:
        search_dirs += [fig_dir / paper_id, fig_dir / paper_id / "fig"]

    exts = (".png", ".jpg", ".jpeg")
    cands = []
    for d in search_dirs:
        if d.exists():
            for ext in exts:
                cands += sorted(d.glob(f"*{ext}"))

    if not cands:
        return ""

    def file_number_from_name(p: Path) -> int | None:
        m = re.search(r'(\d+)', p.stem)
        if m:
            try:
                return int(m.group(1))
            except:
                return None
        return None

    nk = norm(name); kk = norm(kind); pid = norm(paper_id)

    # A) 번호가 있으면: Fig/Table + 정확한 번호 우선
    if num and num > 0:
        prefix = "Fig" if kind.lower() == "figure" else "Table"

        # 1) 정확히 'Fig{num}.png' 같은 표준명
        for d in search_dirs:
            for ext in exts:
                cand = d / f"{prefix}{num}{ext}"
                if cand.exists():
                    return str(cand)

        # 2) 파일명 안 숫자가 num인 것
        hits = [c for c in cands if file_number_from_name(c) == num]
        if hits:
            # kind/이름 힌트 더 맞는 걸 우선
            hits.sort(key=lambda p: (kk not in p.name.lower(), nk not in norm(p.name)))
            return str(hits[0])

    # B) 번호가 없으면: paper_id + kind + name 힌트 매칭
    for c in cands:
        s = norm(c.name)
        if pid and (pid in s) and (kk in s) and (nk in s if nk else True):
            return str(c)
    if nk:
        for c in cands:
            s = norm(c.name)
            if (kk in s) and (nk in s):
                return str(c)
    for c in cands:
        if kk.lower() in c.name.lower():
            return str(c)

    # C) 최후 폴백: 그래도 없으면 숫자 큰 순(후반부가 본문일 확률↑), 그다음 사전식
    cands.sort(key=lambda p: (-(file_number_from_name(p) or -1), p.name.lower()))
    return str(cands[0])


# ------------------------------
# BBOX 파싱
# ------------------------------
def bbox_from_any(obj: dict):
    for keys in (("x1","y1","x2","y2"),):
        vals = [obj.get(k) for k in keys]
        if all(v is not None for v in vals):
            try:
                return [float(vals[0]), float(vals[1]), float(vals[2]), float(vals[3])]
            except:
                pass
    region = obj.get("region") or {}
    vals = [region.get(k) for k in ("x1","y1","x2","y2")]
    if all(v is not None for v in vals):
        try:
            return [float(vals[0]), float(vals[1]), float(vals[2]), float(vals[3])]
        except:
            pass
    regions = obj.get("regions")
    if isinstance(regions, list) and regions:
        first = regions[0]
        vals = [first.get(k) for k in ("x1","y1","x2","y2")]
        if all(v is not None for v in vals):
            try:
                return [float(vals[0]), float(vals[1]), float(vals[2]), float(vals[3])]
            except:
                pass
    x = obj.get("x"); y = obj.get("y")
    w = obj.get("width") or obj.get("w")
    h = obj.get("height") or obj.get("h")
    if all(v is not None for v in (x, y, w, h)):
        try:
            return [float(x), float(y), float(x)+float(w), float(y)+float(h)]
        except:
            pass
    rb = obj.get("regionBoundary") or {}
    vals = [rb.get(k) for k in ("x1","y1","x2","y2")]
    if all(v is not None for v in vals):
        try:
            return [float(vals[0]), float(vals[1]), float(vals[2]), float(vals[3])]
        except:
            pass
    return None

# ------------------------------
# JSON 파서
# ------------------------------
def parse_data_json(p: Path, fig_dir: Path, keep_regionless: bool,
                    title_lookup: Optional[Dict[str,str]] = None,
                    page_counts: Optional[Dict[str,int]] = None):
    rows = []
    paper_id_raw = p.stem.replace("data-", "")
    paper_id_nfc = to_nfc(paper_id_raw)
    paper_order, paper_id_clean = split_order_and_clean(paper_id_nfc)

    paper_title = (title_lookup or {}).get(paper_id_nfc, paper_id_nfc)

    data = json.loads(p.read_text(encoding="utf-8"))
    for it in data:
        kind_raw = it.get("figType") or it.get("type")
        if kind_raw not in ("Figure", "Table"):
            continue
        kind = to_nfc(kind_raw)
        page = normalize_page(it.get("page", -1), paper_id_nfc, page_counts or {})
        name = to_nfc(it.get("name") or "")
        caption_full = to_nfc(it.get("caption") or it.get("figCaption") or it.get("captionText") or "")
        caption_short = shorten_caption(caption_full)  # ← 너가 이미 만든 함수 사용

        img_path = to_nfc(_standard_img_path_from_name(kind, name, paper_id_raw, fig_dir))


        rows.append({
            "paper_order": paper_order,          # 🔹 새 컬럼
            "paper_id": paper_id_raw,          # 🔹 숫자 제거 안한 원본 파일 명 제거 한거 쓰려면 paper_id_clean 사용
            "paper_title": paper_title,
            "kind": kind,
            "page": page,
            "name": name,
            "file_path": img_path,
            "caption_full": caption_full,        # 🔹 전체 캡션
            "caption_short": caption_short,            # 🔹 잘라낸 캡션(표시용)
        })
    return rows



def parse_fulltext_json(p: Path, fig_dir: Path, keep_regionless: bool,
                        title_lookup: Optional[Dict[str,str]] = None,
                        page_counts: Optional[Dict[str,int]] = None):
    rows = []
    paper_id_raw = p.stem.replace("fulltext-", "")
    paper_id_nfc = to_nfc(paper_id_raw)
    paper_order, paper_id_clean = split_order_and_clean(paper_id_nfc)

    obj = json.loads(p.read_text(encoding="utf-8"))
    candidates = []
    if isinstance(obj, dict):
        if isinstance(obj.get("figures"), list):
            for it in obj["figures"]:
                it["_kind_hint"] = "Figure"
                candidates.append(it)
        if isinstance(obj.get("tables"), list):
            for it in obj["tables"]:
                it["_kind_hint"] = "Table"
                candidates.append(it)

    paper_title = (title_lookup or {}).get(paper_id_nfc, paper_id_nfc)

    for it in candidates:
        kind = it.get("figType") or it.get("_kind_hint") or it.get("type")
        if kind not in ("Figure", "Table"):
            n = (it.get("name") or "").lower()
            kind = "Table" if n.startswith("table") else "Figure"

        page = normalize_page(it.get("page") or it.get("pageIndex") or -1,
                              paper_id_nfc, page_counts or {})
        name = to_nfc(it.get("name") or "")
        caption_full = to_nfc(it.get("caption") or it.get("figCaption") or it.get("captionText") or "")
        caption_short = shorten_caption(caption_full)

        # bbox 스킵 여부는 기존 로직대로
        # bbox = bbox_from_any(it)
        # if bbox is None and not keep_regionless:
        #     continue

        img_path = to_nfc(_standard_img_path_from_name(kind, name, paper_id_raw, fig_dir))

        rows.append({
            "paper_order": paper_order,
            "paper_id": paper_id_raw,
            "paper_title": paper_title,
            "kind": kind,
            "page": page,
            "name": name,
            "file_path": img_path,
            "caption_full": caption_full,
            "caption_short": caption_short,
        })
    return rows



# ------------------------------
# Excel 작성
# ------------------------------
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

def write_excel(rows, excel_path: Path):
    rows = sorted(
        rows,
        key=lambda r: (
            int(r.get("paper_order", 0)),
            str(r.get("paper_id", "")),
            int(r.get("page", -1))
        )
    )
    wb = Workbook()
    ws = wb.active
    ws.title = "assets"
    headers = [
            "paper_id", "paper_title", "kind", "page", "name",
            "file_path", "caption_full", "caption_short"
        ]    
    ws.append(headers)

    for r in rows:
        row = []
        for h in headers:
            v = r.get(h, "")
            if h == "page":
                # 페이지는 숫자 그대로(문자면 안전하게 변환)
                try:
                    row.append(int(v))
                except Exception:
                    row.append(v if isinstance(v, (int, float)) else xlsx_clean(v))
            else:
                row.append(xlsx_clean(v))   # ← 여기서 반드시 클린징!
        ws.append(row)
        
    from openpyxl.utils import get_column_letter
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=ci)
        cell.font = Font(bold=True)
        if h in ("file_path", "caption_full", "caption_short"):
            ws.column_dimensions[get_column_letter(ci)].width = 60
        elif h in ("paper_title",):
            ws.column_dimensions[get_column_letter(ci)].width = 50
        elif h in ("name",):
            ws.column_dimensions[get_column_letter(ci)].width = 30
        else:
            ws.column_dimensions[get_column_letter(ci)].width = 18
    
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"


    # 줄바꿈 적용 (두 캡션 컬럼 모두)
    for col_name in ("caption_full", "caption_short"):
        if col_name in headers:
            cidx = headers.index(col_name) + 1
            for r in range(2, len(rows) + 2):
                ws.cell(row=r, column=cidx).alignment = Alignment(wrap_text=True)
    
    lookup = wb.create_sheet("lookup")
    lookup["A1"] = "kind_allowed"
    lookup["A2"] = "Figure"
    lookup["A3"] = "Table"
    dv = DataValidation(type="list", formula1="=lookup!$A$2:$A$3", allow_blank=True, showDropDown=True)
    ws.add_data_validation(dv)
    dv.add(f"B2:B{len(rows) + 1000}")
    readme = wb.create_sheet("README")
    readme["A1"] = "Instructions"
    readme["A2"] = (
        "This workbook was built from pdffigures2 outputs.\n"
        "- If captions look off, check the source PDF.\n"
        "- Columns: paper_id, paper_title, kind, page, name, file_path, caption.\n"
    )
    readme.column_dimensions["A"].width = 120
    excel_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(excel_path))
    return str(excel_path)

# ------------------------------
# 메인
# ------------------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf-dir", required=True, help="입력 PDF 디렉토리(플랫/재귀 모두 탐색)")
    ap.add_argument("--jar", required=True, help="pdffigures2.jar 경로")
    ap.add_argument("--out-dir", required=True, help="출력 루트 디렉토리(논문별 서브폴더 생성)")
    ap.add_argument("--excel", required=True, help="생성할 Excel 파일 경로")
    ap.add_argument("--java-bin", default="java", help="java 실행 바이너리 (기본: java)")
    ap.add_argument("--threads", type=int, default=0, help="pdffigures2 -t 스레드 수 (0=default)")
    ap.add_argument("--dpi", type=int, default=200, help="pdffigures2 -i DPI")
    ap.add_argument("--skip-extract", action="store_true", help="이미 out-dir에 결과가 있을 때 추출 단계 생략")
    ap.add_argument("--keep-regionless", action="store_true", help="bbox가 없어도 행을 유지")
    ap.add_argument("--prefer-json", choices=["auto","data","fulltext"], default="auto",
                    help="둘 다 있을 때 어떤 JSON을 우선 파싱할지 (auto=data 우선 후 fulltext 보충)")
    args = ap.parse_args()

    pdf_dir = Path(args.pdf_dir).expanduser()
    jar = Path(args.jar).expanduser()
    out_dir = Path(args.out_dir).expanduser()
    excel_path = Path(args.excel).expanduser()

    pagecount_map = build_pagecount_map(pdf_dir)
    title_map = build_title_map(pdf_dir, ocr_fallback=True)
    
    if not args.skip_extract:
        if not jar.exists():
            print(f"[error] JAR not found: {jar}", file=sys.stderr); sys.exit(1)
        if not pdf_dir.exists():
            print(f"[error] PDF dir not found: {pdf_dir}", file=sys.stderr); sys.exit(1)
        run_pdffigures2(jar, pdf_dir, out_dir, java_bin=args.java_bin, threads=args.threads, dpi=args.dpi)

    rows = []
    data_jsons = sorted(out_dir.rglob("data-*.json"))
    full_jsons = sorted(out_dir.rglob("fulltext-*.json"))

    if args.prefer_json in ("auto", "data"):
        for p in data_jsons:
            rows.extend(parse_data_json(p, out_dir, keep_regionless=args.keep_regionless,
                            title_lookup=title_map, page_counts=pagecount_map))

    if args.prefer_json in ("auto", "fulltext"):
        present = set((r["paper_id"], r["name"], r["kind"]) for r in rows)
        for p in full_jsons:
            extra = parse_fulltext_json(p, out_dir, keep_regionless=args.keep_regionless,
                            title_lookup=title_map, page_counts=pagecount_map)
            for r in extra:
                key = (r["paper_id"], r["name"], r["kind"])
                if key not in present:
                    rows.append(r); present.add(key)


    if not rows:
        print(f"[warn] No rows parsed from {out_dir}/**/data-*.json or fulltext-*.json", file=sys.stderr)

    rows = dedupe_rows(rows)  # ✅ 중복 제거
    

    path = write_excel(rows, excel_path)
    print(f"[OK] Wrote Excel: {path} (rows: {len(rows)})")

if __name__ == "__main__":
    main()
