"""
ILBERTech Platform — FIELD Qualitative Research Project Workbench
Project-based qualitative research management:
- Portable project folders under ILBER_Workspace/Projects/FIELD/<ProjectName>/
- Multi-interview queue with participant codes (K01, K02... or focus group multi-codes)
- Block transcript editor with per-block audio playback, low-confidence word flags,
  quote tagging with themes, line/file field notes, anonymization suggestions, and Review approval
- Project-wide Quotes (.docx + audio jump), Coded Participant Profiles (Word + Excel, custom fields, consent)
- Project search, external Word/TXT transcript import, Word/PDF custom reports, Method Summary, NVivo/MAXQDA export
- Password-encrypted Ethics Key (_ETHICS_KEY_DO_NOT_SHARE.ilberkey) strictly excluded from all exports
"""

import os
import re
import time
import json
import hmac
import hashlib
import shutil
import zipfile
import datetime
import threading
import subprocess
import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctk

import docx
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_COLOR_INDEX

from ilber_core_utils import (
    open_path_crossplatform,
    format_ts_hms,
    add_word_comment_or_note,
)


# ---------------------------------------------------------------------------
# Password-Encrypted Ethics Key Helpers (PBKDF2-HMAC-SHA256 + Keystream + HMAC)
# ---------------------------------------------------------------------------

def _derive_key_and_mac(password: str, salt: bytes):
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 120_000, dklen=64)
    return dk[:32], dk[32:]


def _xor_keystream(data: bytes, enc_key: bytes, nonce: bytes) -> bytes:
    out = bytearray(len(data))
    counter = 0
    pos = 0
    while pos < len(data):
        block = hashlib.sha256(enc_key + nonce + counter.to_bytes(8, "big")).digest()
        chunk = min(32, len(data) - pos)
        for i in range(chunk):
            out[pos + i] = data[pos + i] ^ block[i]
        pos += chunk
        counter += 1
    return bytes(out)


def save_encrypted_ethics_key(filepath: str, password: str, payload: dict):
    salt = os.urandom(16)
    nonce = os.urandom(16)
    enc_key, mac_key = _derive_key_and_mac(password, salt)
    raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    ct = _xor_keystream(raw, enc_key, nonce)
    tag = hmac.new(mac_key, salt + nonce + ct, hashlib.sha256).digest()
    blob = {
        "v": 1,
        "salt": salt.hex(),
        "nonce": nonce.hex(),
        "tag": tag.hex(),
        "ct": ct.hex(),
    }
    with open(filepath, "w", encoding="utf-8") as f:
        json.dump(blob, f, indent=2)


def load_encrypted_ethics_key(filepath: str, password: str) -> dict:
    with open(filepath, "r", encoding="utf-8") as f:
        blob = json.load(f)
    salt = bytes.fromhex(blob["salt"])
    nonce = bytes.fromhex(blob["nonce"])
    tag = bytes.fromhex(blob["tag"])
    ct = bytes.fromhex(blob["ct"])
    enc_key, mac_key = _derive_key_and_mac(password, salt)
    expected_tag = hmac.new(mac_key, salt + nonce + ct, hashlib.sha256).digest()
    if not hmac.compare_digest(tag, expected_tag):
        raise ValueError("Parola hatalı veya dosya bozulmuş / Invalid password.")
    raw = _xor_keystream(ct, enc_key, nonce)
    return json.loads(raw.decode("utf-8"))


# ---------------------------------------------------------------------------
# Anonymization Candidate Detector (Person / Place / Contact)
# ---------------------------------------------------------------------------

_NON_ENTITY_STARTERS = {
    "Ben", "Sen", "Biz", "Siz", "Onlar", "Bu", "Şu", "Evet", "Hayır", "Ama", "Fakat",
    "Çünkü", "Yani", "İşte", "Sonra", "Önce", "Burada", "Orada", "Şimdi", "Zaten",
    "Mesela", "Örneğin", "Tabii", "Aslında", "Bence", "Böyle", "Şöyle", "Nasıl",
    "Neden", "Niye", "Kim", "Hangi", "Kendi", "Hep", "Çok", "Daha", "Bir", "İki",
    "The", "And", "But", "Yes", "No", "Well", "Okay", "Then", "When", "Where",
    "What", "Why", "How", "This", "That", "There", "Here", "They", "We", "You",
    "Konuşmacı", "Görüşmeci", "Speaker", "Interviewer",
}

_PLACE_HINTS = {
    "İstanbul", "Ankara", "İzmir", "Bursa", "Antalya", "Adana", "Konya", "Maltepe",
    "Kadıköy", "Beşiktaş", "Üsküdar", "Bağcılar", "Fatih", "Bakırköy", "Beyoğlu",
    "Türkiye", "Almanya", "Berlin", "Londra", "Paris", "Mahalle", "Mahallesi",
    "İlçe", "İlçesi", "Köy", "Köyü", "Hastane", "Hastanesi", "Üniversitesi", "Okulu",
}


def detect_anonymization_candidates(segments):
    """Scan transcript segments for potential person names, places, and phone/email."""
    found = {}  # original -> {"original": str, "category": str, "replacement": str, "count": int}
    person_idx = 1
    place_idx = 1
    contact_idx = 1

    email_re = re.compile(r"\b[\w\.-]+@[\w\.-]+\.\w{2,}\b")
    phone_re = re.compile(r"\b(?:\+90|0)?\s*5\d{2}[\s\-]?\d{3}[\s\-]?\d{2}[\s\-]?\d{2}\b")
    proper_re = re.compile(r"\b([A-ZÇĞİÖŞÜ][a-zçğıöşü]{2,}(?:\s+[A-ZÇĞİÖŞÜ][a-zçğıöşü]{2,})?)\b")

    for seg in segments or []:
        txt = str(seg.get("text", ""))
        for m in email_re.findall(txt):
            if m not in found:
                found[m] = {"original": m, "category": "İletişim", "replacement": f"[İLETİŞİM_{contact_idx}]", "count": 0}
                contact_idx += 1
            found[m]["count"] += 1
        for m in phone_re.findall(txt):
            if m not in found:
                found[m] = {"original": m, "category": "Telefon", "replacement": f"[TELEFON_{contact_idx}]", "count": 0}
                contact_idx += 1
            found[m]["count"] += 1
        for m in proper_re.findall(txt):
            first_w = m.split()[0]
            if first_w in _NON_ENTITY_STARTERS or m in _NON_ENTITY_STARTERS:
                continue
            if m not in found:
                words = set(m.split())
                if words & _PLACE_HINTS or any(h in m for h in ("Mahalle", "İlçe", "Hastane", "Üniversite", "Okul", "Cadde", "Sokak")):
                    found[m] = {"original": m, "category": "Yer / Kurum", "replacement": f"[YER_{place_idx}]", "count": 0}
                    place_idx += 1
                else:
                    found[m] = {"original": m, "category": "Kişi", "replacement": f"[KİŞİ_{person_idx}]", "count": 0}
                    person_idx += 1
            found[m]["count"] += 1

    return sorted(found.values(), key=lambda x: x["count"], reverse=True)


# ---------------------------------------------------------------------------
# FIELD Project Manager (All paths relative for 100% portability)
# ---------------------------------------------------------------------------

class FieldProjectManager:
    DEFAULT_PROFILE_FIELDS = ["Yaş", "Cinsiyet", "Meslek / Rol", "Eğitim", "Bölge / Mahalle"]

    def __init__(self, project_dir: str):
        self._lock = threading.RLock()
        self.project_dir = os.path.abspath(project_dir)
        self.interviews_dir = self.project_dir
        os.makedirs(self.interviews_dir, exist_ok=True)
        self.project_json_path = os.path.join(self.project_dir, "project.json")
        self.ethics_file_path = os.path.join(self.project_dir, "_ETHICS_KEY_DO_NOT_SHARE.ilberkey")
        self.data = self._load_or_init()

    def _load_or_init(self):
        if os.path.isfile(self.project_json_path):
            try:
                with open(self.project_json_path, "r", encoding="utf-8") as f:
                    d = json.load(f)
                d.setdefault("project_name", os.path.basename(self.project_dir))
                d.setdefault("language", "Auto")
                d.setdefault("speaker_count", 2)
                d.setdefault("analysis_mode", "descriptive")
                d.setdefault("defined_main_themes", [])
                d.setdefault("profile_fields", list(self.DEFAULT_PROFILE_FIELDS))
                d.setdefault("participants", {})
                d.setdefault("interviews", [])
                ind = d.setdefault("inductive", {})
                ind.setdefault("codes", {})
                ind.setdefault("categories", {})
                ind.setdefault("themes", {})
                ind.setdefault("code_aliases", {})
                ind.setdefault("intercoder", {})
                d.setdefault("intercoder_enabled", False)
                return d
            except Exception:
                pass
        d = {
            "project_name": os.path.basename(self.project_dir),
            "created_at": datetime.datetime.now().isoformat(),
            "language": "Auto",
            "speaker_count": 2,
            "analysis_mode": "descriptive",
            "defined_main_themes": [],
            "profile_fields": list(self.DEFAULT_PROFILE_FIELDS),
            "participants": {},
            "interviews": [],
            "intercoder_enabled": False,
            "inductive": {"codes": {}, "categories": {}, "themes": {}, "code_aliases": {}, "intercoder": {}},
        }
        self.save(d)
        return d

    @staticmethod
    def _atomic_replace(src_tmp: str, dst_path: str):
        import time as _t
        for attempt in range(6):
            try:
                os.replace(src_tmp, dst_path)
                return
            except PermissionError:
                if attempt < 5:
                    _t.sleep(0.05)
                else:
                    shutil.copyfile(src_tmp, dst_path)
                    try:
                        os.remove(src_tmp)
                    except Exception:
                        pass

    def save(self, data=None):
        with self._lock:
            if data is not None:
                self.data = data
            tmp_p = self.project_json_path + ".tmp"
            with open(tmp_p, "w", encoding="utf-8") as f:
                json.dump(self.data, f, ensure_ascii=False, indent=2)
            self._atomic_replace(tmp_p, self.project_json_path)
            # Keep .ilber_meta.json synced for My Projects & History cards
            try:
                meta_p = os.path.join(self.project_dir, ".ilber_meta.json")
                with open(meta_p, "w", encoding="utf-8") as mf:
                    json.dump({
                        "section": "FIELD",
                        "project": self.data.get("project_name", os.path.basename(self.project_dir)),
                        "updated_at": datetime.datetime.now().isoformat(),
                    }, mf, ensure_ascii=False, indent=2)
            except Exception:
                pass

    def next_participant_code(self) -> str:
        existing = set(self.data.get("participants", {}).keys())
        for iv in self.data.get("interviews", []):
            for c in iv.get("participant_codes", []):
                existing.add(c)
        n = 1
        while f"K{n:02d}" in existing:
            n += 1
        return f"K{n:02d}"

    def ensure_participant(self, code: str):
        code = code.strip().upper()
        if not code:
            return
        parts = self.data.setdefault("participants", {})
        if code not in parts:
            parts[code] = {
                "code": code,
                "consent": "Onam Alındı",
                "fields": {fld: "" for fld in self.data.get("profile_fields", [])},
            }

    def abs_path(self, rel_path: str) -> str:
        if not rel_path:
            return ""
        if os.path.isabs(rel_path):
            return rel_path
        return os.path.join(self.project_dir, rel_path.replace("/", os.sep))

    def rel_path(self, full_path: str) -> str:
        return os.path.relpath(full_path, self.project_dir).replace("\\", "/")

    def add_interview_record(self, src_media_path: str, participant_codes: list, speaker_count: int, is_focus_group: bool = False):
        codes = [c.strip().upper() for c in participant_codes if c.strip()]
        if not codes:
            codes = [self.next_participant_code()]
        for c in codes:
            self.ensure_participant(c)

        code_tag = "_".join(codes[:3])
        iv_folder_name = code_tag
        iv_dir = os.path.join(self.interviews_dir, iv_folder_name)
        if os.path.exists(iv_dir):
            stamp = datetime.datetime.now().strftime("%H%M%S")
            iv_folder_name = f"{code_tag}_{stamp}"
            iv_dir = os.path.join(self.interviews_dir, iv_folder_name)
        os.makedirs(iv_dir, exist_ok=True)

        dest_media = os.path.join(iv_dir, os.path.basename(src_media_path))
        if os.path.abspath(src_media_path) != os.path.abspath(dest_media):
            shutil.copy2(src_media_path, dest_media)

        iv_id = iv_folder_name
        rec = {
            "id": iv_id,
            "folder_rel": self.rel_path(iv_dir),
            "audio_rel": self.rel_path(dest_media),
            "transcript_rel": self.rel_path(os.path.join(iv_dir, "transcript.json")),
            "notes_rel": self.rel_path(os.path.join(iv_dir, "field_notes.txt")),
            "docx_rel": self.rel_path(os.path.join(iv_dir, f"{code_tag}_Desifre.docx")),
            "participant_codes": codes,
            "is_focus_group": bool(is_focus_group or len(codes) > 1),
            "speaker_count": int(speaker_count),
            "status": "queued",  # queued | ready | reviewed
            "duration_sec": 0.0,
            "general_note": "",
            "created_at": datetime.datetime.now().isoformat(),
        }
        self.data["interviews"].append(rec)
        self.save()
        return rec

    def delete_interview_record(self, iv_id: str):
        """Remove an interview from project.json and delete its folder from disk."""
        ivs = self.data.get("interviews", [])
        target = None
        remaining = []
        for iv in ivs:
            if iv.get("id") == iv_id and target is None:
                target = iv
            else:
                remaining.append(iv)
        self.data["interviews"] = remaining
        self.save()
        if target and target.get("folder_rel"):
            fdir = self.abs_path(target["folder_rel"])
            if os.path.isdir(fdir):
                shutil.rmtree(fdir, ignore_errors=True)

    def clear_queued_interviews(self) -> int:
        """Delete all interviews still in 'queued' status."""
        q_ids = [iv["id"] for iv in self.data.get("interviews", []) if iv.get("status") == "queued"]
        for qid in q_ids:
            self.delete_interview_record(qid)
        return len(q_ids)

    def import_external_transcript(self, doc_path: str, participant_codes: list, optional_audio_path: str = ""):
        """Import a Word (.docx) or TXT (.txt) transcript written elsewhere into the project."""
        codes = [c.strip().upper() for c in participant_codes if c.strip()]
        if not codes:
            codes = [self.next_participant_code()]
        for c in codes:
            self.ensure_participant(c)

        code_tag = "_".join(codes[:3])
        import unicodedata
        raw_stem = unicodedata.normalize("NFC", os.path.basename(doc_path).rsplit(".", 1)[0])
        base_slug = re.sub(r"[^A-Za-z0-9_\-çğıöşüÇĞİÖŞÜ]+", "_", raw_stem).strip("_")[:32] or "IceAktarim"
        stamp = datetime.datetime.now().strftime("%H%M%S")
        iv_folder_name = f"{code_tag}_{base_slug}_{stamp}"
        iv_dir = os.path.join(self.interviews_dir, iv_folder_name)
        os.makedirs(iv_dir, exist_ok=True)

        audio_rel = ""
        if optional_audio_path and os.path.isfile(optional_audio_path):
            dest_audio = os.path.join(iv_dir, os.path.basename(optional_audio_path))
            shutil.copy2(optional_audio_path, dest_audio)
            audio_rel = self.rel_path(dest_audio)

        # Parse paragraphs/lines into blocks
        lines = []
        ext = doc_path.lower().rsplit(".", 1)[-1]
        if ext == "docx":
            d = docx.Document(doc_path)
            for p in d.paragraphs:
                t = p.text.strip()
                if t:
                    lines.append(t)
            for tbl in d.tables:
                for row in tbl.rows:
                    cells = [c.text.strip() for c in row.cells if c.text.strip()]
                    if cells:
                        lines.append(" | ".join(cells))
        else:
            with open(doc_path, "r", encoding="utf-8", errors="replace") as f:
                lines = [ln.strip() for ln in f if ln.strip()]

        ts_re = re.compile(r"^\[(\d{2}:\d{2}(?::\d{2})?)\]\s*(?:([^:]+):\s*)?(.*)$")
        segments = []
        cur_t = 0.0
        for ln in lines:
            m = ts_re.match(ln)
            if m:
                parts = [int(x) for x in m.group(1).split(":")]
                st = parts[0] * 60 + parts[1] if len(parts) == 2 else parts[0] * 3600 + parts[1] * 60 + parts[2]
                spk = (m.group(2) or codes[0]).strip()
                txt = m.group(3).strip()
            else:
                st = cur_t
                spk = codes[0]
                txt = ln
                cur_t += 5.0
            segments.append({
                "start": float(st),
                "end": float(st + 5.0),
                "speaker": spk,
                "text": txt,
                "low_conf_words": [],
                "is_quote": False,
                "quote_theme": "",
                "note": "",
            })

        rec = {
            "id": iv_folder_name,
            "folder_rel": self.rel_path(iv_dir),
            "audio_rel": audio_rel,
            "transcript_rel": self.rel_path(os.path.join(iv_dir, "transcript.json")),
            "notes_rel": self.rel_path(os.path.join(iv_dir, "field_notes.txt")),
            "docx_rel": self.rel_path(os.path.join(iv_dir, f"{code_tag}_Desifre.docx")),
            "participant_codes": codes,
            "is_focus_group": len(codes) > 1,
            "speaker_count": max(1, len(codes)),
            "status": "ready",
            "duration_sec": float(segments[-1]["end"]) if segments else 0.0,
            "general_note": "",
            "created_at": datetime.datetime.now().isoformat(),
        }
        self.save_interview_transcript(rec, segments, general_note="")
        self.data["interviews"].append(rec)
        self.save()
        return rec

    def delete_interview_record(self, iv_id: str):
        """Remove an interview from project.json and delete its folder from disk."""
        ivs = self.data.get("interviews", [])
        target = None
        remaining = []
        for iv in ivs:
            if iv.get("id") == iv_id and target is None:
                target = iv
            else:
                remaining.append(iv)
        self.data["interviews"] = remaining
        self.save()
        if target and target.get("folder_rel"):
            fdir = self.abs_path(target["folder_rel"])
            if os.path.isdir(fdir):
                shutil.rmtree(fdir, ignore_errors=True)

    def clear_queued_interviews(self) -> int:
        """Delete all interviews still in 'queued' status."""
        q_ids = [iv["id"] for iv in self.data.get("interviews", []) if iv.get("status") == "queued"]
        for qid in q_ids:
            self.delete_interview_record(qid)
        return len(q_ids)

    def load_interview_transcript(self, iv_rec: dict) -> list:
        tp = self.abs_path(iv_rec.get("transcript_rel", ""))
        if tp and os.path.isfile(tp):
            try:
                with open(tp, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
        return []

    def save_interview_json_only(self, iv_rec: dict, segments: list, general_note: str = None):
        """Fast thread-safe JSON save for instant UI responsiveness."""
        with self._lock:
            if general_note is not None:
                iv_rec["general_note"] = general_note
            if segments:
                iv_rec["duration_sec"] = max(float(iv_rec.get("duration_sec") or 0.0), float(segments[-1].get("end", 0.0)))
            tp = self.abs_path(iv_rec["transcript_rel"])
            os.makedirs(os.path.dirname(tp), exist_ok=True)
            tmp_tp = tp + ".tmp"
            with open(tmp_tp, "w", encoding="utf-8") as f:
                json.dump(segments, f, ensure_ascii=False, indent=2)
            self._atomic_replace(tmp_tp, tp)
            self.save()

    def export_interview_artifacts(self, iv_rec: dict, segments: list):
        """Generate all Word/Excel/TXT outputs for an interview (safe to run in background thread)."""
        with self._lock:
            np_path = self.abs_path(iv_rec["notes_rel"])
            with open(np_path, "w", encoding="utf-8") as nf:
                nf.write(f"Proje: {self.data.get('project_name')}\n")
                nf.write(f"Katılımcı Kodları: {', '.join(iv_rec.get('participant_codes', []))}\n")
                nf.write(f"Durum: {iv_rec.get('status')}\n")
                nf.write("=" * 55 + "\n")
                nf.write(f"GENEL SAHA NOTU:\n{iv_rec.get('general_note', '').strip() or '(Not girilmedi)'}\n")
                nf.write("=" * 55 + "\nSATIR NOTLARI:\n")
                for s in segments:
                    if str(s.get("note", "")).strip():
                        nf.write(f"[{format_ts_hms(s['start'])}] ({s.get('speaker', '')}): {s['note'].strip()}\n")

            self.export_interview_docx(iv_rec, segments)
            self.export_interview_quotes_docx(iv_rec, segments)
            try:
                self.export_participant_profiles()
            except Exception:
                pass
            try:
                from ilber_core_utils import export_field_outputs
                iv_dir = self.abs_path(iv_rec["folder_rel"])
                b_name = str(iv_rec.get("field_export_base") or os.path.basename(iv_rec.get("audio_rel", "")) or iv_rec["id"])
                meta = dict(iv_rec.get("field_metadata") or {})
                meta.setdefault("date", datetime.datetime.now().strftime("%Y-%m-%d"))
                meta.setdefault("location", "-")
                meta["participant_code"] = ", ".join(iv_rec.get("participant_codes", [])) or iv_rec["id"]
                meta.setdefault("interviewer", "Görüşmeci")
                meta["duration"] = format_ts_hms(float(iv_rec.get("duration_sec", 0.0)))
                meta["context"] = str(iv_rec.get("general_note", "") or "-")
                export_field_outputs(
                    workspace_dir=self.project_dir,
                    base_name=b_name,
                    metadata=meta,
                    segments=segments,
                    suggestions=[],
                    anon_candidates=[],
                    output_dir=iv_dir,
                )
            except Exception:
                pass

    def save_interview_transcript(self, iv_rec: dict, segments: list, general_note: str = None):
        self.save_interview_json_only(iv_rec, segments, general_note=general_note)
        self.export_interview_artifacts(iv_rec, segments)

    def rename_descriptive_theme(self, old_main: str, old_sub: str, new_main: str, new_sub: str) -> int:
        """Update 'Ana tema - Alt tema' labels across all interviews in the project."""
        target_label = f"{new_main.strip()} - {new_sub.strip()}" if new_sub.strip() else new_main.strip()
        updated_blocks = 0
        with self._lock:
            for iv in self.data.get("interviews", []):
                segs = self.load_interview_transcript(iv)
                changed = False
                for s in segs:
                    raw_th = str(s.get("quote_theme", "") or "").strip()
                    if not raw_th:
                        continue
                    cur_m, cur_s = ("", "")
                    for sep in (" - ", " – ", " — ", "-"):
                        if sep in raw_th:
                            l_p, r_p = raw_th.split(sep, 1)
                            cur_m, cur_s = l_p.strip(), r_p.strip()
                            break
                    else:
                        cur_m, cur_s = raw_th, ""
                    if cur_m == old_main.strip() and cur_s == old_sub.strip():
                        s["quote_theme"] = target_label
                        changed = True
                        updated_blocks += 1
                if changed:
                    self.save_interview_json_only(iv, segs)
            self.save()
        return updated_blocks

    def rename_descriptive_main_theme(self, old_main: str, new_main: str) -> int:
        """Rename only the Main Theme part of 'Ana tema - Alt tema' across all interviews."""
        om = old_main.strip()
        nm = new_main.strip()
        if not om or not nm or om == nm:
            return 0
        updated_blocks = 0
        with self._lock:
            for iv in self.data.get("interviews", []):
                segs = self.load_interview_transcript(iv)
                changed = False
                for s in segs:
                    raw_th = str(s.get("quote_theme", "") or "").strip()
                    if not raw_th:
                        continue
                    cur_m, cur_s = ("", "")
                    for sep in (" - ", " – ", " — ", "-"):
                        if sep in raw_th:
                            l_p, r_p = raw_th.split(sep, 1)
                            cur_m, cur_s = l_p.strip(), r_p.strip()
                            break
                    else:
                        cur_m, cur_s = raw_th, ""
                    if cur_m == om:
                        s["quote_theme"] = f"{nm} - {cur_s}" if cur_s else nm
                        changed = True
                        updated_blocks += 1
                if changed:
                    self.save_interview_json_only(iv, segs)
            self.save()
        return updated_blocks

    # ---- Inductive (Content Analysis) Data Model Helpers ----
    @staticmethod
    def _tr_lower(val: str) -> str:
        """Turkish-aware case-folding for code matching."""
        s = str(val or "").strip()
        s = s.replace("İ", "i").replace("I", "ı")
        return s.lower()

    @staticmethod
    def _tr_fold(val: str) -> str:
        """Turkish-character-folded normalization for similarity checks."""
        t = FieldProjectManager._tr_lower(val)
        for a, b in (("ı", "i"), ("ğ", "g"), ("ü", "u"), ("ş", "s"), ("ö", "o"), ("ç", "c")):
            t = t.replace(a, b)
        return re.sub(r"[\s\-_]+", "", t)

    def get_inductive_data(self) -> dict:
        ind = self.data.setdefault("inductive", {})
        ind.setdefault("codes", {})
        ind.setdefault("categories", {})
        ind.setdefault("themes", {})
        return ind

    def _next_inductive_id(self, prefix: str, container: dict) -> str:
        n = 1
        while f"{prefix}{n:03d}" in container:
            n += 1
        return f"{prefix}{n:03d}"

    def find_inductive_code_by_name(self, name: str):
        target = self._tr_lower(name)
        if not target:
            return None
        codes = self.get_inductive_data()["codes"]
        for cid, cobj in codes.items():
            if self._tr_lower(cobj.get("name", "")) == target:
                return cid
        return None

    def get_or_create_inductive_code(self, name: str) -> str:
        clean = str(name or "").strip()
        if not clean:
            return ""
        with self._lock:
            existing = self.find_inductive_code_by_name(clean)
            if existing:
                return existing
            codes = self.get_inductive_data()["codes"]
            cid = self._next_inductive_id("C", codes)
            codes[cid] = {
                "id": cid,
                "name": clean,
                "category_id": None,
                "definition": "",
                "inclusion": "",
                "exclusion": "",
                "example_quote_ids": [],
            }
            self.save()
            return cid

    def rename_inductive_code(self, code_id: str, new_name: str) -> bool:
        clean = str(new_name or "").strip()
        if not clean:
            return False
        with self._lock:
            ind = self.get_inductive_data()
            codes = ind["codes"]
            if code_id not in codes:
                return False
            old_low = self._tr_lower(codes[code_id].get("name", ""))
            if old_low:
                ind.setdefault("code_aliases", {})[old_low] = code_id
            codes[code_id]["name"] = clean
            self.save()
            return True

    def merge_inductive_codes(self, source_ids: list, target_id: str) -> int:
        """Merge source code IDs into target_id and update all transcript segments."""
        with self._lock:
            ind = self.get_inductive_data()
            codes = ind["codes"]
            if target_id not in codes:
                return 0
            src_set = {sid for sid in (source_ids or []) if sid in codes and sid != target_id}
            if not src_set:
                return 0
            aliases = ind.setdefault("code_aliases", {})
            for sid in src_set:
                s_low = self._tr_lower(codes[sid].get("name", ""))
                if s_low:
                    aliases[s_low] = target_id
            for k, v in list(aliases.items()):
                if v in src_set:
                    aliases[k] = target_id
            updated = 0
            for iv in self.data.get("interviews", []):
                segs = self.load_interview_transcript(iv)
                changed = False
                for s in segs:
                    c_list = list(s.get("codes") or [])
                    if any(c in src_set for c in c_list):
                        new_list = []
                        for c in c_list:
                            mapped = target_id if c in src_set else c
                            if mapped not in new_list:
                                new_list.append(mapped)
                        s["codes"] = new_list
                        changed = True
                        updated += 1
                if changed:
                    self.save_interview_json_only(iv, segs)
            for sid in src_set:
                codes.pop(sid, None)
            self.save()
            return updated

    def get_code_category_theme_label(self, code_id: str) -> str:
        ind = self.get_inductive_data()
        cobj = ind["codes"].get(code_id)
        if not cobj:
            return ""
        cat_id = cobj.get("category_id")
        if not cat_id:
            return ""
        cat_obj = ind["categories"].get(cat_id)
        if not cat_obj:
            return ""
        cat_name = cat_obj.get("name", "")
        th_id = cat_obj.get("theme_id")
        th_name = ind["themes"].get(th_id, {}).get("name", "") if th_id else ""
        if cat_name and th_name:
            return f"{cat_name} › {th_name}"
        return cat_name

    def get_inductive_code_usage_counts(self) -> dict:
        counts = {}
        for iv in self.data.get("interviews", []):
            for s in self.load_interview_transcript(iv):
                for cid in (s.get("codes") or []):
                    counts[cid] = counts.get(cid, 0) + 1
        return counts

    def get_speaker_role(self, iv_rec: dict, speaker: str) -> str:
        spk = str(speaker or "").strip()
        roles = iv_rec.get("speaker_roles") or {}
        if spk in roles:
            return "interviewer" if roles[spk] == "interviewer" else "participant"
        low = self._tr_lower(spk)
        if low in ("görüşmeci", "gorusmeci", "interviewer", "moderator", "araştırmacı"):
            return "interviewer"
        return "participant"

    def set_speaker_role(self, iv_rec: dict, speaker: str, role: str):
        spk = str(speaker or "").strip()
        if not spk:
            return
        with self._lock:
            roles = iv_rec.setdefault("speaker_roles", {})
            roles[spk] = "interviewer" if role == "interviewer" else "participant"
            self.save()

    def export_interview_quotes_docx(self, iv_rec: dict, segments: list) -> str:
        """Export marked quotes for a single interview directly inside its own participant subfolder."""
        codes_str = "_".join(iv_rec.get("participant_codes", [])) or iv_rec["id"]
        iv_dir = self.abs_path(iv_rec["folder_rel"])
        os.makedirs(iv_dir, exist_ok=True)
        out_path = os.path.join(iv_dir, f"{codes_str}_Alintilar.docx")
        quotes = [s for s in (segments or []) if s.get("is_quote")]
        doc = docx.Document()
        doc.add_heading(f"FIELD Alıntılar — {codes_str}", 0)
        doc.add_paragraph(f"Proje: {self.data.get('project_name')} | Toplam Alıntı: {len(quotes)}")
        if not quotes:
            doc.add_paragraph("Bu görüşmede alıntı olarak işaretlenmiş satır bulunmuyor.")
        else:
            tbl = doc.add_table(rows=1, cols=4)
            tbl.style = "Table Grid"
            hdr = tbl.rows[0].cells
            hdr[0].text = "Zaman Damgası"
            hdr[1].text = "Konuşmacı"
            hdr[2].text = "Alıntı Metni"
            hdr[3].text = "Saha Yorumu"
            for q in quotes:
                r = tbl.add_row().cells
                r[0].text = format_ts_hms(float(q.get("start", 0.0)))
                r[1].text = str(q.get("speaker", "") or codes_str)
                r[2].text = str(q.get("text", ""))
                r[3].text = str(q.get("note", ""))
        doc.save(out_path)
        return out_path

    def export_interview_docx(self, iv_rec: dict, segments: list):
        docx_path = self.abs_path(iv_rec["docx_rel"])
        os.makedirs(os.path.dirname(docx_path), exist_ok=True)
        doc = docx.Document()
        codes_str = ", ".join(iv_rec.get("participant_codes", []))
        doc.add_heading(f"FIELD Deşifre — {codes_str} ({iv_rec['id']})", 0)

        meta_p = doc.add_paragraph()
        r_m = meta_p.add_run(
            f"Proje: {self.data.get('project_name')} | Katılımcı: {codes_str} | "
            f"Durum: {'Kontrol Edildi' if iv_rec.get('status') == 'reviewed' else 'İnceleniyor'}\n"
        )
        r_m.italic = True

        if iv_rec.get("general_note", "").strip():
            gp = doc.add_paragraph()
            rg = gp.add_run(f"📌 Genel Saha Notu: {iv_rec['general_note'].strip()}")
            rg.bold = True
            rg.font.color.rgb = RGBColor(0x92, 0x40, 0x0E)

        tbl = doc.add_table(rows=1, cols=3)
        tbl.style = "Table Grid"
        hdr = tbl.rows[0].cells
        hdr[0].text = "Zaman"
        hdr[1].text = "Konuşmacı"
        hdr[2].text = "Deşifre Metni (Alıntılar Sarı Vurgulu)"

        for s in segments:
            row = tbl.add_row().cells
            row[0].text = format_ts_hms(float(s.get("start", 0.0)))
            row[1].text = str(s.get("speaker", "") or codes_str)
            p_txt = row[2].paragraphs[0]
            run_txt = p_txt.add_run(str(s.get("text", "")))
            if s.get("is_quote"):
                run_txt.font.highlight_color = WD_COLOR_INDEX.YELLOW
                run_txt.bold = True
                if s.get("quote_theme", "").strip():
                    r_th = p_txt.add_run(f"  [Tema: {s['quote_theme'].strip()}]")
                    r_th.font.color.rgb = RGBColor(0x1D, 0x4E, 0xD8)
                    r_th.bold = True
            note_s = str(s.get("note", "")).strip()
            if note_s:
                add_word_comment_or_note(p_txt, note_s, author="Araştırmacı")

        doc.save(docx_path)
        return docx_path

    def get_all_quotes(self) -> list:
        quotes = []
        for iv in self.data.get("interviews", []):
            segs = self.load_interview_transcript(iv)
            codes_str = ", ".join(iv.get("participant_codes", []))
            for idx, s in enumerate(segs):
                if s.get("is_quote"):
                    quotes.append({
                        "interview_id": iv["id"],
                        "audio_rel": iv.get("audio_rel", ""),
                        "participant": s.get("speaker") or codes_str,
                        "participant_codes": iv.get("participant_codes", []),
                        "start": float(s.get("start", 0.0)),
                        "end": float(s.get("end", 0.0)),
                        "text": str(s.get("text", "")),
                        "theme": str(s.get("quote_theme", "")).strip() or "Genel",
                        "note": str(s.get("note", "")).strip(),
                        "seg_idx": idx,
                    })
        return quotes

    def export_all_quotes_docx(self) -> str:
        out_path = os.path.join(self.project_dir, "Alintilar_Quotes.docx")
        quotes = self.get_all_quotes()
        doc = docx.Document()
        doc.add_heading(f"FIELD Alıntılar (Quotes) — {self.data.get('project_name')}", 0)
        doc.add_paragraph(f"Toplam Alıntı: {len(quotes)} | Oluşturma: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}")

        if not quotes:
            doc.add_paragraph("Henüz alıntı olarak işaretlenmiş satır bulunmuyor.")
        else:
            tbl = doc.add_table(rows=1, cols=5)
            tbl.style = "Table Grid"
            hdr = tbl.rows[0].cells
            hdr[0].text = "Katılımcı Kodu"
            hdr[1].text = "Zaman Damgası"
            hdr[2].text = "Tema"
            hdr[3].text = "Alıntı Metni"
            hdr[4].text = "Saha Notu"
            for q in quotes:
                r = tbl.add_row().cells
                r[0].text = q["participant"]
                r[1].text = format_ts_hms(q["start"])
                r[2].text = q["theme"]
                r[3].text = q["text"]
                r[4].text = q["note"]
        doc.save(out_path)
        return out_path

    def export_participant_profiles(self):
        """Export coded participant profiles (NO real names) to Word (.docx) and Excel (.xlsx)."""
        fields = self.data.get("profile_fields", [])
        parts = self.data.get("participants", {})
        ordered_codes = sorted(parts.keys())

        # 1. Word (.docx)
        docx_path = os.path.join(self.project_dir, "Katilimci_Profilleri.docx")
        doc = docx.Document()
        doc.add_heading(f"Katılımcı Profilleri (Anonim Kodlu) — {self.data.get('project_name')}", 0)
        doc.add_paragraph("Not: Etik kurallar gereği bu dosyada yalnızca katılımcı kodları yer alır; gerçek isimler içermez.")
        cols = ["Katılımcı Kodu", "Onam Durumu"] + fields
        tbl = doc.add_table(rows=1, cols=len(cols))
        tbl.style = "Table Grid"
        for i, h in enumerate(cols):
            tbl.rows[0].cells[i].text = h
        for code in ordered_codes:
            p = parts[code]
            row = tbl.add_row().cells
            row[0].text = code
            row[1].text = p.get("consent", "Onam Alındı")
            for i, fld in enumerate(fields):
                row[2 + i].text = str(p.get("fields", {}).get(fld, ""))
        doc.save(docx_path)

        # 2. Excel (.xlsx)
        import openpyxl
        xlsx_path = os.path.join(self.project_dir, "Katilimci_Profilleri.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Katilimci Profilleri"
        ws.append(cols)
        for code in ordered_codes:
            p = parts[code]
            ws.append([code, p.get("consent", "Onam Alındı")] + [str(p.get("fields", {}).get(fld, "")) for fld in fields])
        wb.save(xlsx_path)
        return docx_path, xlsx_path

    def search_project(self, query: str) -> list:
        q = (query or "").strip().lower()
        if not q:
            return []
        hits = []
        for iv in self.data.get("interviews", []):
            codes_str = ", ".join(iv.get("participant_codes", []))
            if q in iv.get("general_note", "").lower():
                hits.append({
                    "interview_id": iv["id"],
                    "audio_rel": iv.get("audio_rel", ""),
                    "participant": codes_str,
                    "start": 0.0,
                    "kind": "Genel Saha Notu",
                    "snippet": iv["general_note"],
                })
            for s in self.load_interview_transcript(iv):
                txt = str(s.get("text", ""))
                note = str(s.get("note", ""))
                theme = str(s.get("quote_theme", ""))
                if q in txt.lower() or q in note.lower() or q in theme.lower():
                    hits.append({
                        "interview_id": iv["id"],
                        "audio_rel": iv.get("audio_rel", ""),
                        "participant": s.get("speaker") or codes_str,
                        "start": float(s.get("start", 0.0)),
                        "kind": "Alıntı" if s.get("is_quote") else "Deşifre / Not",
                        "snippet": f"{txt}" + (f" [Not: {note}]" if note else ""),
                    })
        return hits

    def get_method_summary_stats(self) -> dict:
        ivs = self.data.get("interviews", [])
        parts = self.data.get("participants", {})
        total_dur = sum(float(iv.get("duration_sec", 0.0)) for iv in ivs)
        reviewed_cnt = sum(1 for iv in ivs if iv.get("status") == "reviewed")
        consent_counts = {}
        for p in parts.values():
            c = p.get("consent", "Onam Alındı")
            consent_counts[c] = consent_counts.get(c, 0) + 1
        return {
            "project_name": self.data.get("project_name"),
            "language": self.data.get("language", "Turkish"),
            "interview_count": len(ivs),
            "reviewed_count": reviewed_cnt,
            "participant_count": len(parts),
            "total_duration_sec": total_dur,
            "avg_duration_sec": (total_dur / len(ivs)) if ivs else 0.0,
            "quote_count": len(self.get_all_quotes()),
            "consent_counts": consent_counts,
        }

    def export_method_summary_docx(self) -> str:
        st = self.get_method_summary_stats()
        out_path = os.path.join(self.project_dir, "Yontem_Ozeti.docx")
        doc = docx.Document()
        doc.add_heading(f"Yöntem ve Veri Toplama Özeti — {st['project_name']}", 0)
        rows = [
            ("Proje Dili", st["language"]),
            ("Toplam Görüşme / Kayıt Sayısı", str(st["interview_count"])),
            ("Kontrol Edilmiş (Onaylı) Görüşme", f"{st['reviewed_count']} / {st['interview_count']}"),
            ("Toplam Katılımcı Sayısı (Kodlu)", str(st["participant_count"])),
            ("Toplam Kayıt Süresi", format_ts_hms(st["total_duration_sec"])),
            ("Ortalama Görüşme Süresi", format_ts_hms(st["avg_duration_sec"])),
            ("İşaretlenen Alıntı Sayısı", str(st["quote_count"])),
            ("Onam Durumu Dağılımı", ", ".join(f"{k}: {v}" for k, v in st["consent_counts"].items()) or "-"),
        ]
        tbl = doc.add_table(rows=1, cols=2)
        tbl.style = "Table Grid"
        tbl.rows[0].cells[0].text = "Gösterge"
        tbl.rows[0].cells[1].text = "Değer"
        for k, v in rows:
            c = tbl.add_row().cells
            c[0].text = k
            c[1].text = v
        doc.save(out_path)
        return out_path

    def export_custom_report(self, selected_quotes: list, selected_notes: list, title: str, fmt: str = "docx") -> str:
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_title = title.strip() or f"FIELD Rapor — {self.data.get('project_name')}"
        meta_line = f"Proje: {self.data.get('project_name')} | Tarih: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}"

        if str(fmt).lower() == "pdf":
            from PIL import Image, ImageDraw, ImageFont

            out_path = os.path.join(self.project_dir, f"FIELD_Rapor_{stamp}.pdf")
            page_w, page_h = 1240, 1754  # A4 @ 150 DPI
            margin_x, margin_y = 90, 90
            max_w = page_w - 2 * margin_x

            def _pick_font(size: int, bold: bool = False):
                cands = (
                    [
                        "C:/Windows/Fonts/arialbd.ttf",
                        "C:/Windows/Fonts/segoeuib.ttf",
                        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
                        "/Library/Fonts/Arial Bold.ttf",
                        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
                    ]
                    if bold
                    else [
                        "C:/Windows/Fonts/arial.ttf",
                        "C:/Windows/Fonts/segoeui.ttf",
                        "/System/Library/Fonts/Supplemental/Arial.ttf",
                        "/Library/Fonts/Arial.ttf",
                        "/System/Library/Fonts/Helvetica.ttc",
                        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                    ]
                )
                for fp in cands:
                    if os.path.isfile(fp):
                        try:
                            return ImageFont.truetype(fp, size=size)
                        except Exception:
                            pass
                return ImageFont.load_default()

            f_title = _pick_font(34, bold=True)
            f_h1 = _pick_font(24, bold=True)
            f_bold = _pick_font(20, bold=True)
            f_reg = _pick_font(20, bold=False)
            f_meta = _pick_font(17, bold=False)

            pages = []
            cur_img = Image.new("RGB", (page_w, page_h), "#FFFFFF")
            draw = ImageDraw.Draw(cur_img)
            y = margin_y

            def _new_page():
                nonlocal cur_img, draw, y
                pages.append(cur_img)
                cur_img = Image.new("RGB", (page_w, page_h), "#FFFFFF")
                draw = ImageDraw.Draw(cur_img)
                y = margin_y

            def _wrap_lines(text_val: str, font_obj):
                lines = []
                for para in str(text_val or "").splitlines() or [""]:
                    words = para.split(" ")
                    cur = ""
                    for w in words:
                        test = f"{cur} {w}".strip() if cur else w
                        if draw.textlength(test, font=font_obj) <= max_w:
                            cur = test
                        else:
                            if cur:
                                lines.append(cur)
                            cur = w
                    if cur:
                        lines.append(cur)
                return lines or [""]

            def _draw_block(text_val: str, font_obj, color: str = "#0F172A", line_gap: int = 10, after_gap: int = 12):
                nonlocal y
                line_h = int(getattr(font_obj, "size", 20) * 1.35) + line_gap
                for ln in _wrap_lines(text_val, font_obj):
                    if y + line_h > page_h - margin_y:
                        _new_page()
                    draw.text((margin_x, y), ln, font=font_obj, fill=color)
                    y += line_h
                y += after_gap

            _draw_block(safe_title, f_title, color="#1E3A8A", after_gap=8)
            _draw_block(meta_line, f_meta, color="#475569", after_gap=20)
            draw.line([(margin_x, y - 10), (page_w - margin_x, y - 10)], fill="#CBD5E1", width=2)

            if selected_quotes:
                _draw_block("Seçilen Alıntılar", f_h1, color="#1E40AF", after_gap=10)
                for q in selected_quotes:
                    hdr_t = f"[{q['participant']} · {format_ts_hms(q['start'])} · {q['theme']}]"
                    _draw_block(hdr_t, f_bold, color="#0F766E", after_gap=2)
                    _draw_block(q["text"], f_reg, color="#0F172A", after_gap=14)

            if selected_notes:
                _draw_block("Seçilen Saha Notları", f_h1, color="#1E40AF", after_gap=10)
                for n in selected_notes:
                    _draw_block(f"[{n['label']}]", f_bold, color="#B45309", after_gap=2)
                    _draw_block(n["note"], f_reg, color="#0F172A", after_gap=14)

            pages.append(cur_img)
            pages[0].save(out_path, "PDF", resolution=150.0, save_all=True, append_images=pages[1:])
            return out_path

        out_path = os.path.join(self.project_dir, f"FIELD_Rapor_{stamp}.docx")
        doc = docx.Document()
        doc.add_heading(safe_title, 0)
        doc.add_paragraph(meta_line)
        if selected_quotes:
            doc.add_heading("Seçilen Alıntılar", level=1)
            for q in selected_quotes:
                p = doc.add_paragraph()
                r = p.add_run(f"[{q['participant']} · {format_ts_hms(q['start'])} · {q['theme']}] ")
                r.bold = True
                p.add_run(q["text"])
        if selected_notes:
            doc.add_heading("Seçilen Saha Notları", level=1)
            for n in selected_notes:
                p = doc.add_paragraph()
                r = p.add_run(f"[{n['label']}] ")
                r.bold = True
                p.add_run(n["note"])
        doc.save(out_path)
        return out_path

    def export_nvivo_maxqda_project(self) -> str:
        out_path = os.path.join(self.project_dir, f"{self.data.get('project_name')}_NVivo_MAXQDA.txt")
        with open(out_path, "w", encoding="utf-8") as f:
            f.write("Dosya\tKatilimci\tZaman\tKonusmaci\tAlinti\tTema\tSahaNotu\tMetin\n")
            for iv in self.data.get("interviews", []):
                codes_str = ",".join(iv.get("participant_codes", []))
                for s in self.load_interview_transcript(iv):
                    line = "\t".join([
                        iv["id"],
                        codes_str,
                        format_ts_hms(float(s.get("start", 0.0))),
                        str(s.get("speaker", "")),
                        "EVET" if s.get("is_quote") else "HAYIR",
                        str(s.get("quote_theme", "")).replace("\t", " "),
                        str(s.get("note", "")).replace("\t", " ").replace("\n", " "),
                        str(s.get("text", "")).replace("\t", " ").replace("\n", " "),
                    ])
                    f.write(line + "\n")
        return out_path

    def export_refi_qda_qdpx(self, dest_path: str = None) -> str:
        """
        Export the entire FIELD project as a standard REFI-QDA 1.0 (.qdpx) archive
        (compatible with NVivo, MAXQDA, ATLAS.ti, and AQDA).
        """
        import uuid
        import xml.etree.ElementTree as ET

        proj_name = str(self.data.get("project_name") or "FIELD_Project")
        if not dest_path:
            dest_path = os.path.join(self.project_dir, f"{proj_name}_REFI_QDA.qdpx")

        root = ET.Element(
            "Project",
            {
                "xmlns": "urn:QDA-XML:project:1.0",
                "name": proj_name,
                "origin": "ILBERTech FIELD",
            },
        )
        users_el = ET.SubElement(root, "Users")
        user_guid = str(uuid.uuid4())
        ET.SubElement(users_el, "User", {"guid": user_guid, "name": "Researcher"})

        # Collect all unique themes/codes from quotes
        code_map = {}
        interviews = self.data.get("interviews", [])
        iv_segments = []
        for iv in interviews:
            segs = self.load_interview_transcript(iv)
            iv_segments.append((iv, segs))
            for s in segs:
                if s.get("is_quote"):
                    theme = str(s.get("quote_theme") or "Genel Alıntı").strip()
                    if theme and theme not in code_map:
                        code_map[theme] = str(uuid.uuid4())

        codebook_el = ET.SubElement(root, "CodeBook")
        codes_el = ET.SubElement(codebook_el, "Codes")
        palette = ["#2563EB", "#7C3AED", "#059669", "#D97706", "#DC2626", "#0891B2"]
        for idx_c, (c_name, c_guid) in enumerate(code_map.items()):
            ET.SubElement(
                codes_el,
                "Code",
                {
                    "guid": c_guid,
                    "name": c_name,
                    "isCodable": "true",
                    "color": palette[idx_c % len(palette)],
                },
            )

        sources_el = ET.SubElement(root, "Sources")
        notes_el = ET.SubElement(root, "Notes")
        source_files = {}

        for iv, segs in iv_segments:
            src_guid = str(uuid.uuid4())
            plain_filename = f"{src_guid}.txt"
            txt_parts = []
            cursor = 0
            selections = []

            for s in segs:
                ts = format_ts_hms(float(s.get("start") or 0.0))
                spk = str(s.get("speaker", "")).strip()
                txt = str(s.get("text", "")).strip()
                line = f"[{ts}] {spk}: {txt}\n"
                start_pos = cursor
                end_pos = cursor + len(line) - 1
                txt_parts.append(line)
                cursor += len(line)

                if s.get("is_quote"):
                    theme = str(s.get("quote_theme") or "Genel Alıntı").strip()
                    selections.append((start_pos, end_pos, code_map[theme], f"{iv['id']} @ {ts}"))

                note_txt = str(s.get("note", "")).strip()
                if note_txt:
                    n_guid = str(uuid.uuid4())
                    n_el = ET.SubElement(notes_el, "Note", {"guid": n_guid, "name": f"{iv['id']} [{ts}]"})
                    ET.SubElement(n_el, "PlainTextContent").text = note_txt

            source_files[f"sources/{plain_filename}"] = "".join(txt_parts)
            tsrc = ET.SubElement(
                sources_el,
                "TextSource",
                {
                    "guid": src_guid,
                    "name": f"{iv['id']} ({', '.join(iv.get('participant_codes', []))})",
                    "plainTextPath": f"internal://{plain_filename}",
                    "creatingUser": user_guid,
                },
            )
            for s0, s1, c_guid, sel_name in selections:
                sel_el = ET.SubElement(
                    tsrc,
                    "PlainTextSelection",
                    {
                        "guid": str(uuid.uuid4()),
                        "name": sel_name,
                        "startPosition": str(s0),
                        "endPosition": str(s1),
                        "creatingUser": user_guid,
                    },
                )
                coding_el = ET.SubElement(sel_el, "Coding", {"guid": str(uuid.uuid4()), "creatingUser": user_guid})
                ET.SubElement(coding_el, "CodeRef", {"targetGUID": c_guid})

        xml_bytes = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        with zipfile.ZipFile(dest_path, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("project.qde", xml_bytes)
            for arc_name, content_str in source_files.items():
                zf.writestr(arc_name, content_str.encode("utf-8"))
        return dest_path

    def export_portable_zip(self, dest_zip_path: str) -> str:
        with zipfile.ZipFile(dest_zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for root, _, files in os.walk(self.project_dir):
                for fn in files:
                    fp = os.path.join(root, fn)
                    arc = os.path.join(os.path.basename(self.project_dir), os.path.relpath(fp, self.project_dir))
                    zf.write(fp, arc)
        return dest_zip_path


# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# Interactive FIELD Project Workbench Panel (Embedded) & Optional Window
# ---------------------------------------------------------------------------

class FieldProjectWorkspacePanel(ctk.CTkFrame):
    """Full project-based qualitative research studio for FIELD (embedded inside main UI)."""

    def __init__(self, parent, master_app, project_dir: str, transcribe_fn=None, diarize_fn=None, lang_map=None, L_fn=None, embedded_transcribe=False):
        self.app = master_app
        self._L_fn = L_fn or getattr(master_app, "L", None)
        pal = self._theme_pal()
        super().__init__(parent, fg_color=pal["canvas_bg"], corner_radius=0)
        self.embedded_transcribe = embedded_transcribe
        self.mgr = FieldProjectManager(project_dir)
        self.transcribe_fn = transcribe_fn
        self.diarize_fn = diarize_fn
        self.lang_map = lang_map or {"Auto": "auto", "Turkish": "tr", "English": "en", "German": "de"}

        self._active_iv_id = None
        self._block_widgets = []
        self._unlocked_ethics = None
        self._ethics_pw = None
        self._is_queue_running = False
        self._aqda_running = False
        self._aqda_run_token = 0
        self._built_tabs = set()
        self._active_tab_key = "queue"
        self._studio_all_segments = []
        self._studio_page = 0
        self._studio_page_size = 50
        self._studio_selected_indices = set()
        self._studio_last_selected_idx = None
        self._studio_ac_popup = None
        self._studio_tooltip = None
        self._playing_btn = None
        self._playing_btn_label = ""
        self._playing_token = 0
        self._playing_started_at = 0.0
        self._playing_base_offset = 0.0
        self._playing_total_dur = 0.0
        self._paused_offsets = {}
        self._on_mode_loaded_cb = None

        self._build_ui()
        self.refresh_all()

    def _theme_pal(self) -> dict:
        """Return active theme colors from master_app (supports all 6 themes)."""
        tname = getattr(self.app, "active_theme_name", "1 · Executive Slate")
        th = {}
        fcfg = {}
        if hasattr(self.app, "_get_theme_defs"):
            defs = self.app._get_theme_defs()
            th = defs.get(tname, defs.get("1 · Executive Slate", {}))
        if hasattr(self.app, "_get_frosted_cfg"):
            fcfg = self.app._get_frosted_cfg(tname)
        return {
            "canvas_bg": th.get("canvas_bg", "#F8FAFC"),
            "card_bg": th.get("card_bg", "#FFFFFF"),
            "card_border": th.get("card_border", "#E2E8F0"),
            "card_shadow": th.get("card_shadow", "#E2E8F0"),
            "card_title": th.get("card_title", "#0F172A"),
            "card_desc": th.get("card_desc", "#64748B"),
            "btn_bg": fcfg.get("btn_bg", "#2563EB"),
            "btn_hov": fcfg.get("sb_btn_hov", "#1D4ED8"),
            "btn_fg": fcfg.get("btn_fg", "#FFFFFF"),
            "is_dark": tname in ("5 · Royal Gold LEX",),
        }

    def _apply_pal_recursive(self, root_w):
        """Harmonize hardcoded light-mode colors inside FIELD sub-tabs with the active theme palette."""
        import tkinter as tk
        pal = self._theme_pal()
        is_dark = pal["is_dark"]
        light_cards = {"#FFFFFF", "#FFF"}
        light_surfaces = {"#F8FAFC", "#F1F5F9", "#F9FAFB", "#F9F9FA", "#EEF2FF", "#EFF6FF", "#FFFBEB", "#FEFCE8", "#FEF3C7", "#FEF9C3", "#F0FDF4", "#FFF7ED", "#EDE9FE", "#E0E7FF", "#DBEAFE", "#F3E8FF", "#F5F3FF", "#FEF2F2", "#E0F2FE", "#D1FAE5"}
        light_borders = {"#E2E8F0", "#CBD5E1", "#E5E7EB", "#C7D2FE", "#FDE68A", "#BFDBFE", "#FECACA", "#BBF7D0", "#FED7AA"}
        dark_texts = {"#0F172A", "#1E293B", "#334155", "#111827", "#1E3A8A", "#1D4ED8", "#3730A3", "#92400E", "#065F46", "#166534", "#991B1B", "#9A3412", "#1E1B4B", "#5B21B6", "#6B21A8", "#0369A1", "#0F766E", "#047857", "#B45309", "GRAY10", "GRAY14"}
        muted_texts = {"#475569", "#64748B", "#6B7280", "#78350F"}

        def _u(val):
            if isinstance(val, (list, tuple)) and val:
                val = val[0]
            return str(val).upper() if isinstance(val, str) else ""

        stack = [root_w]
        while stack:
            w = stack.pop()
            try:
                stack.extend(w.winfo_children())
            except Exception:
                continue
            if isinstance(w, tk.Canvas) and not isinstance(w, ctk.CTkBaseClass):
                if is_dark:
                    try:
                        bg = _u(w.cget("bg"))
                        if bg in light_cards or bg in light_surfaces:
                            w.configure(bg=pal["card_bg"])
                    except Exception:
                        pass
                continue
            if not isinstance(w, (ctk.CTkBaseClass, ctk.CTkScrollableFrame)):
                continue
            try:
                fg = w.cget("fg_color") if hasattr(w, "cget") else None
            except Exception:
                fg = None
            fgu = _u(fg)

            if isinstance(w, ctk.CTkScrollableFrame):
                if is_dark:
                    target_c = pal["card_bg"] if fgu in light_cards else (pal["canvas_bg"] if fgu in light_surfaces else pal["card_bg"])
                    try:
                        w.configure(fg_color=target_c)
                        tk.Frame.configure(w, bg=target_c)
                        if hasattr(w, "_parent_canvas"):
                            w._parent_canvas.configure(bg=target_c)
                        if hasattr(w, "_parent_frame"):
                            w._parent_frame.configure(fg_color=target_c)
                    except Exception:
                        pass
                    try:
                        if _u(w.cget("border_color")) in light_borders:
                            w.configure(border_color=pal["card_border"])
                    except Exception:
                        pass
            elif isinstance(w, ctk.CTkFrame):
                if is_dark:
                    if fgu in light_cards:
                        w.configure(fg_color=pal["card_bg"])
                    elif fgu in light_surfaces:
                        w.configure(fg_color=pal["canvas_bg"])
                try:
                    bd = _u(w.cget("border_color"))
                    if is_dark and bd in light_borders:
                        w.configure(border_color=pal["card_border"])
                except Exception:
                    pass
            elif isinstance(w, ctk.CTkLabel):
                if is_dark:
                    try:
                        tc = _u(w.cget("text_color"))
                        if tc in dark_texts or tc in ("BLACK", "#000000"):
                            w.configure(text_color=pal["card_title"])
                        elif tc in muted_texts:
                            w.configure(text_color=pal["card_desc"])
                    except Exception:
                        pass
                    if fgu in light_cards or fgu in light_surfaces:
                        try:
                            w.configure(fg_color=pal["card_bg"])
                        except Exception:
                            pass
            elif isinstance(w, ctk.CTkOptionMenu):
                if is_dark:
                    try:
                        w.configure(fg_color=pal["canvas_bg"], text_color=pal["card_title"], button_color=pal["btn_bg"], button_hover_color=pal["btn_hov"])
                    except Exception:
                        pass
            elif isinstance(w, (ctk.CTkEntry, ctk.CTkTextbox, ctk.CTkComboBox)):
                if is_dark:
                    if fgu in light_cards or fgu in light_surfaces or fgu == "NONE":
                        try:
                            w.configure(fg_color=pal["canvas_bg"])
                        except Exception:
                            pass
                    try:
                        w.configure(text_color=pal["card_title"])
                    except Exception:
                        pass
                    try:
                        bd = _u(w.cget("border_color"))
                        if bd in light_borders:
                            w.configure(border_color=pal["card_border"])
                    except Exception:
                        pass
                    try:
                        w.configure(button_color=pal["card_border"], button_hover_color=pal["card_shadow"])
                    except Exception:
                        pass
            elif isinstance(w, ctk.CTkButton):
                if fgu in ("#2563EB", "#4F46E5", "#7C3AED"):
                    try:
                        w.configure(fg_color=pal["btn_bg"], hover_color=pal["btn_hov"], text_color=pal["btn_fg"])
                    except Exception:
                        pass
                elif is_dark and (fgu in light_cards or fgu in light_surfaces or fgu == "#E2E8F0"):
                    try:
                        w.configure(fg_color=pal["card_bg"], hover_color=pal["card_shadow"], text_color=pal["card_title"], border_width=1, border_color=pal["card_border"])
                    except Exception:
                        pass
            elif isinstance(w, ctk.CTkCheckBox):
                if is_dark:
                    try:
                        w.configure(text_color=pal["card_title"], fg_color=pal["btn_bg"], hover_color=pal["btn_hov"], border_color=pal["card_border"])
                    except Exception:
                        pass

    def L(self, tr_txt: str, en_txt: str, de_txt: str) -> str:
        if callable(self._L_fn):
            return self._L_fn(tr_txt, en_txt, de_txt)
        return tr_txt

    def get_analysis_mode(self) -> str:
        m = str(self.mgr.data.get("analysis_mode") or "descriptive").strip().lower()
        return "content" if m == "content" else "descriptive"

    def _confirm_interrupt_aqda(self) -> bool:
        """If an AQDA AI analysis is currently running, ask user before interrupting it."""
        if not getattr(self, "_aqda_running", False):
            return True
        ok = messagebox.askyesno(
            self.L("Analiz Devam Ediyor", "Analysis in Progress", "Analyse läuft"),
            self.L(
                "Şu anda devam eden bir AI analizi var.\nÇalışan analizi durdurup seçtiğiniz işleme geçmek istiyor musunuz?",
                "An AI analysis is currently running.\nDo you want to stop it and switch to the selected analysis?",
                "Eine KI-Analyse läuft derzeit.\nMöchten Sie sie abbrechen und wechseln?",
            ),
        )
        if ok:
            self._aqda_run_token += 1
            self._aqda_running = False
            if hasattr(self.app, "cancel_requested"):
                self.app.cancel_requested = True
            return True
        return False

    def set_analysis_mode(self, mode: str):
        norm = "content" if str(mode or "").strip().lower() == "content" else "descriptive"
        prev = self.get_analysis_mode()
        if norm != prev:
            if not self._confirm_interrupt_aqda():
                if callable(self._on_mode_loaded_cb):
                    try:
                        self._on_mode_loaded_cb(prev)
                    except Exception:
                        pass
                return
            messagebox.showinfo(
                self.L("Analiz Modu Değişti", "Analysis Mode Changed", "Analysemodus geändert"),
                self.L(
                    "Mevcut etiketler korunacak, ancak bu modda farklı görünecek.",
                    "Existing tags will be preserved, but will appear differently in this mode.",
                    "Vorhandene Tags bleiben erhalten, werden in diesem Modus jedoch anders angezeigt.",
                ),
            )
        if self.mgr.data.get("analysis_mode") != norm:
            self.mgr.data["analysis_mode"] = norm
            self.mgr.save()
        if "studio" in self._built_tabs:
            self._load_studio_blocks()
        if "aqda" in self._built_tabs or hasattr(self, "aqda_mode_badge"):
            self._refresh_aqda_view()

    def load_project(self, project_dir: str):
        norm_new = os.path.normpath(os.path.abspath(project_dir))
        norm_cur = os.path.normpath(os.path.abspath(self.mgr.project_dir))
        if norm_new != norm_cur:
            self.mgr = FieldProjectManager(project_dir)
            self._active_iv_id = None
            self._unlocked_ethics = None
            self._ethics_pw = None
        if callable(self._on_mode_loaded_cb):
            try:
                self._on_mode_loaded_cb(self.get_analysis_mode())
            except Exception:
                pass
        self.refresh_all()

    # ---- Audio Playback Helper (Cross-Platform via FFmpeg + sounddevice) ----
    def _reset_playing_btn_ui(self):
        btn = self._playing_btn
        lbl = self._playing_btn_label
        self._playing_btn = None
        self._playing_btn_label = ""
        if btn is not None:
            try:
                if btn.winfo_exists():
                    btn.configure(text=lbl or "▶ 00:00:00", fg_color="#0F766E", hover_color="#115E59")
            except Exception:
                pass

    def _toggle_audio_slice(self, btn, base_ts_label: str, audio_rel: str, start_sec: float, duration_sec: float):
        # If this exact segment is currently playing -> Pause and remember offset
        if self._playing_btn is btn:
            if self._playing_started_at > 0.0:
                elapsed = max(0.0, time.monotonic() - self._playing_started_at)
                new_off = self._playing_base_offset + elapsed
                if new_off < max(0.2, self._playing_total_dur - 0.15):
                    self._paused_offsets[btn] = new_off
                else:
                    self._paused_offsets.pop(btn, None)
            self._stop_audio()
            return

        abs_audio = self.mgr.abs_path(audio_rel)
        if not abs_audio or not os.path.isfile(abs_audio):
            messagebox.showwarning(
                self.L("Ses Bulunamadı", "Audio Not Found", "Audio nicht gefunden"),
                self.L("Bu görüşmeye ait ses dosyası bulunamadı.", "Audio file for this interview was not found.", "Audiodatei für dieses Interview wurde nicht gefunden."),
            )
            return

        # Stop any other playing segment first
        self._stop_audio()

        seg_dur = max(0.3, float(duration_sec or 0.0))
        resume_off = float(self._paused_offsets.get(btn, 0.0))
        if resume_off >= seg_dur - 0.15:
            resume_off = 0.0
            self._paused_offsets.pop(btn, None)

        play_start = max(0.0, float(start_sec) + resume_off)
        rem_dur = max(0.2, seg_dur - resume_off)

        self._playing_token += 1
        my_token = self._playing_token
        self._playing_btn = btn
        self._playing_btn_label = f"▶ {base_ts_label}"
        self._playing_base_offset = resume_off
        self._playing_total_dur = seg_dur
        self._playing_started_at = 0.0

        try:
            if btn.winfo_exists():
                btn.configure(text=f"⏸ {base_ts_label}", fg_color="#B45309", hover_color="#92400E")
        except Exception:
            pass

        def _worker():
            try:
                import sounddevice as sd
                from scipy.io import wavfile
                import tempfile

                tmp_wav = os.path.join(tempfile.gettempdir(), "ilber_field_slice.wav")
                creationflags = 0x08000000 if os.name == "nt" else 0
                subprocess.run(
                    [
                        "ffmpeg", "-y", "-ss", str(play_start),
                        "-t", str(rem_dur), "-i", abs_audio,
                        "-ar", "16000", "-ac", "1", tmp_wav,
                    ],
                    capture_output=True,
                    creationflags=creationflags,
                )
                if my_token != self._playing_token:
                    return
                if os.path.isfile(tmp_wav):
                    fs, data = wavfile.read(tmp_wav)
                    if my_token != self._playing_token or len(data) == 0:
                        return
                    self._playing_started_at = time.monotonic()
                    sd.play(data, fs)
                    sd.wait()
                    if my_token == self._playing_token:
                        # Finished naturally to the end of this segment
                        self._paused_offsets.pop(btn, None)
                        self.after(0, self._reset_playing_btn_ui)
            except Exception as ex:
                if my_token == self._playing_token:
                    self.after(0, self._reset_playing_btn_ui)
                    self.after(0, lambda m=str(ex): messagebox.showerror(
                        self.L("Ses Oynatma Hatası", "Audio Playback Error", "Audiowiedergabefehler"), m
                    ))

        threading.Thread(target=_worker, daemon=True).start()

    def _stop_audio(self):
        self._playing_token += 1
        self._playing_started_at = 0.0
        try:
            import sounddevice as sd
            sd.stop()
        except Exception:
            pass
        self._reset_playing_btn_ui()

    # ---- Main Layout (Clean Embedded Tab Bar — no redundant header buttons) ----
    def _build_ui(self):
        pal = self._theme_pal()
        nav_bar = ctk.CTkFrame(self, fg_color=pal["card_bg"], height=48, corner_radius=10, border_width=1, border_color=pal["card_border"])
        nav_bar.pack(fill="x", padx=6, pady=(2, 6))
        nav_bar.pack_propagate(False)

        self._tab_frames = {}
        self._tab_btns = {}
        tab_defs = [
            ("queue", self.L("1. Görüşmeler & Kuyruk", "1. Interviews & Queue", "1. Interviews & Warteschlange")),
            ("studio", self.L("2. Deşifre Stüdyosu", "2. Transcript Studio", "2. Transkript-Studio")),
            ("quotes", self.L("3. Alıntılar", "3. Quotes", "3. Zitate")),
            ("profiles", self.L("4. Katılımcı Profilleri", "4. Participant Profiles", "4. Teilnehmerprofile")),
            ("search", self.L("5. Arama & Rapor", "5. Search & Reports", "5. Suche & Berichte")),
            ("ethics", self.L("6. Etik Anahtar", "6. Ethics Key", "6. Ethik-Schlüssel")),
            ("aqda", self.L("7. AI Nitel Analiz (AQDA)", "7. AI Qualitative Analysis (AQDA)", "7. KI-Analyse (AQDA)")),
        ]
        self._tab_container = ctk.CTkFrame(self, fg_color=pal["canvas_bg"], corner_radius=0)
        self._tab_container.pack(fill="both", expand=True, padx=4, pady=(0, 4))

        for key, lbl in tab_defs:
            frame = ctk.CTkFrame(self._tab_container, fg_color=pal["canvas_bg"], corner_radius=0)
            self._tab_frames[key] = frame
            btn = ctk.CTkButton(
                nav_bar,
                text=lbl,
                height=32,
                corner_radius=8,
                border_width=1,
                border_color=pal["card_border"],
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                command=lambda k=key: self._switch_tab(k),
            )
            btn.pack(side="left", padx=4, pady=7)
            self._tab_btns[key] = btn

        self.t_queue = self._tab_frames["queue"]
        self.t_studio = self._tab_frames["studio"]
        self.t_quotes = self._tab_frames["quotes"]
        self.t_profiles = self._tab_frames["profiles"]
        self.t_search = self._tab_frames["search"]
        self.t_ethics = self._tab_frames["ethics"]
        self.t_aqda = self._tab_frames["aqda"]

        self._tab_builders = {
            "queue": self._build_tab_queue,
            "studio": self._build_tab_studio,
            "quotes": self._build_tab_quotes,
            "profiles": self._build_tab_profiles,
            "search": self._build_tab_search_reports,
            "ethics": self._build_tab_ethics,
            "aqda": self._build_tab_aqda,
        }
        self._switch_tab("queue")

    def _ensure_tab_built(self, key: str):
        if key not in self._built_tabs:
            builder = self._tab_builders.get(key)
            if builder:
                builder()
                self._built_tabs.add(key)
                self._refresh_tab_data(key)
                if key in self._tab_frames:
                    self._apply_pal_recursive(self._tab_frames[key])

    def _refresh_tab_data(self, key: str, skip_studio_reload: bool = False):
        if key == "queue":
            self._refresh_queue_list()
        elif key == "studio":
            self._refresh_studio_selector(reload_blocks=not skip_studio_reload)
        elif key == "quotes":
            self._refresh_quotes_list()
        elif key == "profiles":
            self._refresh_profiles_table()
        elif key == "search":
            self._refresh_method_summary()
        elif key == "aqda":
            if not getattr(self, "_aqda_running", False):
                self._refresh_aqda_view()
        if key in self._tab_frames:
            self._apply_pal_recursive(self._tab_frames[key])

    def _switch_tab(self, key: str):
        self._active_tab_key = key
        pal = self._theme_pal()
        for k, fr in self._tab_frames.items():
            fr.pack_forget()
            b = self._tab_btns[k]
            if k == key:
                b.configure(fg_color=pal["btn_bg"], text_color=pal["btn_fg"], border_color=pal["btn_bg"], hover_color=pal["btn_hov"])
            else:
                b.configure(fg_color=pal["canvas_bg"], text_color=pal["card_title"], border_color=pal["card_border"], hover_color=pal["card_shadow"])
        self._tab_frames[key].pack(fill="both", expand=True)
        try:
            self.update_idletasks()
        except Exception:
            pass
        already_built = key in self._built_tabs
        self._ensure_tab_built(key)
        if already_built and key in ("quotes", "profiles", "search", "aqda"):
            self._refresh_tab_data(key)

    def refresh_all(self, skip_studio_reload: bool = False):
        for k in list(self._built_tabs):
            if k == "studio" and (skip_studio_reload or (self._active_tab_key == "studio" and self._block_widgets)):
                self._refresh_tab_data("studio", skip_studio_reload=True)
            else:
                self._refresh_tab_data(k)

    # =========================================================================
    # TAB 1: GÖRÜŞMELER & KUYRUK
    # =========================================================================
    def _build_tab_queue(self):
        if self.embedded_transcribe:
            pal = self._theme_pal()
            self.t_queue_top = ctk.CTkFrame(self.t_queue, fg_color="transparent")
            self.t_queue_top.pack(fill="both", expand=True, padx=0, pady=(0, 4))

            hdr_bar = ctk.CTkFrame(self.t_queue, fg_color=pal["card_bg"], corner_radius=10, border_width=1, border_color=pal["card_border"])
            hdr_bar.pack(fill="x", padx=6, pady=(2, 2))
            ctk.CTkLabel(
                hdr_bar,
                text=self.L("📋 Proje Görüşmeleri", "📋 Project Interviews", "📋 Projektinterviews"),
                font=ctk.CTkFont(size=12, weight="bold"),
                text_color=pal["card_title"],
            ).pack(side="left", padx=12, pady=6)
            self.q_status_lbl = ctk.CTkLabel(hdr_bar, text="", font=ctk.CTkFont(size=11, weight="bold"), text_color=pal["card_desc"])
            self.q_status_lbl.pack(side="left", padx=8)
            ctk.CTkButton(
                hdr_bar,
                text=self.L("📥 Hazır Word/TXT Döküm Ekle", "📥 Import Word/TXT", "📥 Word/TXT importieren"),
                height=28,
                corner_radius=8,
                fg_color=pal["btn_bg"],
                hover_color=pal["btn_hov"],
                text_color=pal["btn_fg"],
                font=ctk.CTkFont(size=11, weight="bold"),
                command=self._on_import_external_doc,
            ).pack(side="right", padx=10, pady=5)

            self.q_scroll = ctk.CTkScrollableFrame(self.t_queue, height=130, fg_color=pal["card_bg"], corner_radius=10, border_width=1, border_color=pal["card_border"])
            self.q_scroll.pack(fill="x", padx=6, pady=(2, 4))
            return

        guide = ctk.CTkFrame(self.t_queue, fg_color="#EFF6FF", corner_radius=10, border_width=1, border_color="#BFDBFE")
        guide.pack(fill="x", padx=8, pady=(4, 2))
        ctk.CTkLabel(
            guide,
            text=self.L(
                "Adım 1: Ses/video ekle   ➔   Adım 2: 'Kuyruğu İşle'ye bas   ➔   Adım 3: 'Stüdyoda Aç' ile alıntı & not işaretleyip onayla",
                "Step 1: Add audio/video   ➔   Step 2: Click 'Process Queue'   ➔   Step 3: Click 'Open in Studio' to tag quotes & notes",
                "Schritt 1: Audio/Video hinzufügen   ➔   Schritt 2: 'Warteschlange starten'   ➔   Schritt 3: 'Im Studio öffnen'",
            ),
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#1E3A8A",
        ).pack(anchor="w", padx=12, pady=7)

        top = ctk.CTkFrame(self.t_queue, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E2E8F0")
        top.pack(fill="x", padx=8, pady=6)

        r1 = ctk.CTkFrame(top, fg_color="transparent")
        r1.pack(fill="x", padx=12, pady=(8, 4))

        ctk.CTkLabel(r1, text="Proje Dili:", font=ctk.CTkFont(size=12, weight="bold")).pack(side="left", padx=(0, 6))
        self.q_lang_var = ctk.StringVar(value=self.mgr.data.get("language", "Auto"))
        ctk.CTkOptionMenu(
            r1, variable=self.q_lang_var, values=list(self.lang_map.keys()), width=130, height=30,
            command=self._on_project_settings_changed
        ).pack(side="left", padx=(0, 14))

        ctk.CTkLabel(r1, text="Konuşmacı Sayısı:", font=ctk.CTkFont(size=12, weight="bold")).pack(side="left", padx=(0, 6))
        self.q_spk_var = ctk.StringVar(value=str(self.mgr.data.get("speaker_count", 2)))
        ctk.CTkOptionMenu(
            r1, variable=self.q_spk_var, values=["1", "2", "3", "4", "5", "6", "8", "10"], width=70, height=30,
            command=self._on_project_settings_changed
        ).pack(side="left", padx=(0, 14))

        self.btn_run_queue = ctk.CTkButton(
            r1, text="▶ Kuyruğu İşle", width=140, height=32, fg_color="#7C3AED", hover_color="#6D28D9",
            font=ctk.CTkFont(size=12, weight="bold"), command=self._on_run_queue
        )
        self.btn_run_queue.pack(side="right", padx=(6, 0))

        ctk.CTkButton(
            r1, text="🧹 Kuyruğu Temizle", width=145, height=32, fg_color="#E2E8F0", hover_color="#CBD5E1", text_color="#334155",
            font=ctk.CTkFont(size=11, weight="bold"), command=self._on_clear_queue
        ).pack(side="right", padx=6)

        r2 = ctk.CTkFrame(top, fg_color="transparent")
        r2.pack(fill="x", padx=12, pady=(2, 8))

        ctk.CTkButton(
            r2, text="➕ Görüşme Kaydı Ekle (Tek / Toplu)", height=32, fg_color="#0F766E", hover_color="#115E59",
            font=ctk.CTkFont(size=12, weight="bold"), command=self._on_add_interviews
        ).pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            r2, text="📥 Hazır Word/TXT Döküm Ekle", height=32, fg_color="#2563EB", hover_color="#1D4ED8",
            font=ctk.CTkFont(size=12, weight="bold"), command=self._on_import_external_doc
        ).pack(side="left", padx=4)

        self.q_status_lbl = ctk.CTkLabel(self.t_queue, text="", font=ctk.CTkFont(size=12, weight="bold"), text_color="#2563EB")
        self.q_status_lbl.pack(anchor="w", padx=12, pady=(2, 4))

        self.q_scroll = ctk.CTkScrollableFrame(self.t_queue, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E2E8F0")
        self.q_scroll.pack(fill="both", expand=True, padx=8, pady=4)

    def _on_project_settings_changed(self, *args):
        self.mgr.data["language"] = self.q_lang_var.get()
        try:
            self.mgr.data["speaker_count"] = int(self.q_spk_var.get())
        except Exception:
            pass
        self.mgr.save()
        if getattr(self, "hdr_meta", None):
            self.hdr_meta.configure(text=f"Dil: {self.mgr.data.get('language')} · Konuşmacı: {self.mgr.data.get('speaker_count')}")

    def _on_add_interviews(self):
        files = filedialog.askopenfilenames(
            title="Görüşme Ses/Video Kayıtlarını Seçin",
            filetypes=[("Medya Dosyaları", "*.mp3 *.wav *.m4a *.ogg *.flac *.mp4 *.mov *.mkv *.webm"), ("Tüm Dosyalar", "*.*")],
        )
        if not files:
            return
        files = list(files)
        # Ask participant codes (auto-increment for 1-on-1, or comma-separated for focus group)
        suggested = self.mgr.next_participant_code()
        dlg = ctk.CTkInputDialog(
            text=(
                f"{len(files)} dosya seçildi.\n"
                f"Katılımcı kodunu yazın (örn: {suggested} — toplu yüklemede otomatik artar;\n"
                f"Odak grup ise virgülle ayırın: K01, K02, K03):"
            ),
            title="Katılımcı Kodu / Odak Grup",
        )
        raw_code = dlg.get_input()
        if raw_code is None:
            return
        raw_code = raw_code.strip() or suggested
        spk_cnt = int(self.q_spk_var.get())

        if "," in raw_code:
            codes = [c.strip().upper() for c in raw_code.split(",") if c.strip()]
            for fp in files:
                self.mgr.add_interview_record(fp, codes, max(spk_cnt, len(codes)), is_focus_group=True)
        else:
            m = re.match(r"^([A-Za-z]+)(\d+)$", raw_code)
            prefix = m.group(1).upper() if m else "K"
            start_num = int(m.group(2)) if m else 1
            for idx, fp in enumerate(files):
                code = f"{prefix}{start_num + idx:02d}" if (m or len(files) > 1) else raw_code.upper()
                self.mgr.add_interview_record(fp, [code], spk_cnt, is_focus_group=False)

        self.refresh_all()

    def _on_import_external_doc(self):
        doc_fp = filedialog.askopenfilename(
            title=self.L(
                "Başka Yöntemle Yazılmış Döküm Seçin (.docx / .txt)",
                "Select Existing Transcript (.docx / .txt)",
                "Vorhandenes Transkript auswählen (.docx / .txt)",
            ),
            filetypes=[(self.L("Word / Metin", "Word / Text", "Word / Text"), "*.docx *.txt")],
        )
        if not doc_fp:
            return
        audio_fp = ""
        if messagebox.askyesno(
            self.L("Ses Kaydı Bağla", "Attach Audio Recording", "Audioaufnahme verknüpfen"),
            self.L(
                "Bu döküme ait bir ses/video kaydını da proje klasörüne kopyalamak ister misiniz?",
                "Would you like to also copy an audio/video recording for this transcript into the project folder?",
                "Möchten Sie auch eine Audio-/Videoaufnahme für dieses Transkript in den Projektordner kopieren?",
            ),
        ):
            audio_fp = filedialog.askopenfilename(
                title=self.L("İlgili Ses/Video Kaydını Seçin", "Select Related Audio/Video File", "Zugehörige Audio-/Videodatei auswählen"),
                filetypes=[(self.L("Medya", "Media", "Medien"), "*.mp3 *.wav *.m4a *.ogg *.flac *.mp4 *.mov *.mkv *.webm")],
            ) or ""
        suggested = self.mgr.next_participant_code()
        dlg = ctk.CTkInputDialog(
            text=self.L(
                f"Katılımcı kodu (örn: {suggested} veya K01, K02):",
                f"Participant code (e.g., {suggested} or K01, K02):",
                f"Teilnehmercode (z. B. {suggested} oder K01, K02):",
            ),
            title=self.L("Katılımcı Kodu", "Participant Code", "Teilnehmercode"),
        )
        raw_c = (dlg.get_input() or suggested).strip()
        codes = [c.strip().upper() for c in raw_c.split(",") if c.strip()]
        self.mgr.import_external_transcript(doc_fp, codes, optional_audio_path=audio_fp)
        self.refresh_all()

    def _on_run_queue(self):
        if self._is_queue_running:
            return
        queued = [iv for iv in self.mgr.data.get("interviews", []) if iv.get("status") == "queued"]
        if not queued:
            messagebox.showinfo("Kuyruk Boş", "Kuyrukta bekleyen (işlenmemiş) görüşme bulunmuyor.")
            return
        if not self.transcribe_fn or not self.diarize_fn:
            messagebox.showerror("Motor Hatası", "Ses çözümleme motoru bağlı değil.")
            return

        self._is_queue_running = True
        self.btn_run_queue.configure(state="disabled", text="⏳ Kuyruk İşleniyor...")

        def _worker():
            try:
                lang_sel = self.mgr.data.get("language", "Turkish")
                for idx, iv in enumerate(queued, 1):
                    codes_str = ", ".join(iv.get("participant_codes", []))
                    self.after(0, lambda i=idx, n=len(queued), c=codes_str: self.q_status_lbl.configure(
                        text=f"⏳ Kuyruk İşleniyor [{i}/{n}]: {c} — Deşifre & Konuşmacı Ayrımı..."
                    ))
                    audio_abs = self.mgr.abs_path(iv["audio_rel"])
                    raw_segs, _det = self.transcribe_fn(audio_abs, lang_sel)
                    spk_n = int(iv.get("speaker_count", 2))
                    if iv.get("is_focus_group") and len(iv.get("participant_codes", [])) >= 2:
                        spk_labels = list(iv["participant_codes"])[:spk_n]
                    else:
                        spk_labels = ["Görüşmeci"] + list(iv.get("participant_codes", ["K01"])) + [f"Konuşmacı {k}" for k in range(3, 12)]
                        spk_labels = spk_labels[:spk_n]
                    diarized = self.diarize_fn(audio_abs, raw_segs, spk_n, spk_labels)
                    blocks = []
                    for s in diarized:
                        txt = str(s.get("text", "")).strip()
                        # Flag very short or uncertain fragments as low confidence hint
                        low_words = list(s.get("low_conf_words") or [])
                        blocks.append({
                            "start": float(s.get("start", 0.0)),
                            "end": float(s.get("end", 0.0)),
                            "speaker": str(s.get("speaker", spk_labels[0] if spk_labels else "")),
                            "text": txt,
                            "low_conf_words": low_words,
                            "is_quote": False,
                            "quote_theme": "",
                            "note": "",
                        })
                    iv["status"] = "ready"
                    self.mgr.save_interview_transcript(iv, blocks, general_note=iv.get("general_note", ""))
                    self.after(0, self.refresh_all)
                self.after(0, lambda: self.q_status_lbl.configure(text="✅ Kuyruktaki tüm görüşmeler işlendi!"))
            except Exception as ex:
                self.after(0, lambda m=str(ex): self.q_status_lbl.configure(text=f"❌ Hata: {m}"))
            finally:
                self._is_queue_running = False
                self.after(0, lambda: self.btn_run_queue.configure(state="normal", text="▶ Kuyruğu İşle"))

        threading.Thread(target=_worker, daemon=True).start()

    def _refresh_queue_list(self):
        for w in self.q_scroll.winfo_children():
            w.destroy()
        ivs = self.mgr.data.get("interviews", [])
        if not ivs:
            ctk.CTkLabel(
                self.q_scroll,
                text=self.L(
                    "Henüz görüşme eklenmedi. Yukarıdan kayıt veya Word/TXT döküm ekleyin.",
                    "No interviews added yet. Select audio/video files above or import a Word/TXT transcript.",
                    "Noch keine Interviews hinzugefügt. Oben Dateien auswählen oder Word/TXT importieren.",
                ),
                text_color="#64748B",
            ).pack(pady=40)
            return
        pal = self._theme_pal()
        is_dark = pal["is_dark"]
        status_map = {
            "queued": (self.L("⏳ Kuyrukta", "⏳ Queued", "⏳ Warteschlange"), "#2D2212" if is_dark else "#FEF3C7", "#FBBF24" if is_dark else "#92400E"),
            "ready": (self.L("📝 İnceleniyor", "📝 In Review", "📝 In Prüfung"), "#17253B" if is_dark else "#E0F2FE", "#60A5FA" if is_dark else "#0369A1"),
            "reviewed": (self.L("✅ Kontrol Edildi", "✅ Reviewed", "✅ Geprüft"), "#102A22" if is_dark else "#D1FAE5", "#34D399" if is_dark else "#065F46"),
        }
        for iv in ivs:
            row = ctk.CTkFrame(self.q_scroll, fg_color=pal["canvas_bg"], corner_radius=10, border_width=1, border_color=pal["card_border"])
            row.pack(fill="x", padx=8, pady=4)
            st_lbl, st_bg, st_fg = status_map.get(iv.get("status", "queued"), ("📝", pal["card_bg"], pal["card_title"]))
            codes_str = ", ".join(iv.get("participant_codes", []))
            fg_tag = " [Odak Grup]" if iv.get("is_focus_group") else ""
            ctk.CTkLabel(row, text=f" {codes_str}{fg_tag} ", fg_color="#1E1B4B" if is_dark else "#EDE9FE", text_color="#A5B4FC" if is_dark else "#5B21B6", corner_radius=6, font=ctk.CTkFont(size=12, weight="bold")).pack(side="left", padx=10, pady=10)
            ctk.CTkLabel(row, text=iv["id"], font=ctk.CTkFont(size=12, weight="bold"), text_color=pal["card_title"]).pack(side="left", padx=6)
            dur_s = format_ts_hms(float(iv.get("duration_sec") or 0.0))
            ctk.CTkLabel(row, text=f"⏱ {dur_s}", font=ctk.CTkFont(size=11), text_color=pal["card_desc"]).pack(side="left", padx=10)
            ctk.CTkLabel(row, text=f" {st_lbl} ", fg_color=st_bg, text_color=st_fg, corner_radius=6, font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=6)

            ctk.CTkButton(
                row, text=self.L("🗑️ Sil", "🗑️ Delete", "🗑️ Löschen"), width=75, height=28,
                fg_color="#3B181C" if is_dark else "#FEE2E2", hover_color="#5B2127" if is_dark else "#FECACA", text_color="#FCA5A5" if is_dark else "#991B1B",
                font=ctk.CTkFont(size=11, weight="bold"),
                command=lambda iv_id=iv["id"]: self._on_delete_interview(iv_id)
            ).pack(side="right", padx=(4, 10), pady=8)

            ctk.CTkButton(
                row, text=self.L("📂 Klasör", "📂 Folder", "📂 Ordner"), width=85, height=28,
                fg_color=pal["card_bg"], hover_color=pal["card_shadow"], text_color=pal["card_title"], border_width=1, border_color=pal["card_border"],
                font=ctk.CTkFont(size=11, weight="bold"),
                command=lambda r=iv: open_path_crossplatform(self.mgr.abs_path(r["folder_rel"]))
            ).pack(side="right", padx=4, pady=8)

            ctk.CTkButton(
                row, text="📘 Word", width=80, height=28,
                fg_color=pal["card_bg"], hover_color=pal["card_shadow"], text_color=pal["card_title"], border_width=1, border_color=pal["card_border"],
                font=ctk.CTkFont(size=11, weight="bold"),
                command=lambda r=iv: open_path_crossplatform(self.mgr.abs_path(r["docx_rel"]))
            ).pack(side="right", padx=4, pady=8)

            ctk.CTkButton(
                row, text=self.L("🎙️ Stüdyoda Aç", "🎙️ Open in Studio", "🎙️ Im Studio öffnen"), width=135, height=28,
                fg_color=pal["btn_bg"], hover_color=pal["btn_hov"], text_color=pal["btn_fg"],
                font=ctk.CTkFont(size=11, weight="bold"),
                command=lambda iv_id=iv["id"]: self._open_in_studio(iv_id)
            ).pack(side="right", padx=4, pady=8)

    def _on_delete_interview(self, iv_id: str):
        if messagebox.askyesno(
            self.L("Görüşmeyi Sil", "Delete Interview", "Interview löschen"),
            self.L(
                f"'{iv_id}' görüşmesi ve klasörü silinsin mi?",
                f"Delete interview '{iv_id}' and its folder?",
                f"Interview '{iv_id}' und zugehörigen Ordner löschen?",
            ),
        ):
            self.mgr.delete_interview_record(iv_id)
            self.refresh_all()

    def _on_clear_queue(self):
        q_cnt = sum(1 for iv in self.mgr.data.get("interviews", []) if iv.get("status") == "queued")
        if not q_cnt:
            messagebox.showinfo("Kuyruk Temiz", "Kuyrukta bekleyen kayıt yok.")
            return
        if messagebox.askyesno("Kuyruğu Temizle", f"Kuyruktaki {q_cnt} adet işlenmemiş kayıt silinsin mi?"):
            self.mgr.clear_queued_interviews()
            self.refresh_all()

    def _open_in_studio(self, iv_id: str):
        self._ensure_tab_built("studio")
        self._active_iv_id = iv_id
        self.st_iv_var.set(iv_id)
        self._load_studio_blocks()
        self._switch_tab("studio")

    # =========================================================================
    # TAB 2: DEŞİFRE & İNCELEME STÜDYOSU (BLOKLAR + SOLDA SES + ALINTI + NOT)
    # =========================================================================
    def _build_tab_studio(self):
        bar = ctk.CTkFrame(self.t_studio, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E2E8F0")
        bar.pack(fill="x", padx=8, pady=6)

        ctk.CTkLabel(bar, text=self.L("Görüşme:", "Interview:", "Interview:"), font=ctk.CTkFont(size=12, weight="bold")).pack(side="left", padx=(10, 6), pady=8)
        self.st_iv_var = ctk.StringVar(value="")
        self.st_iv_menu = ctk.CTkOptionMenu(bar, variable=self.st_iv_var, values=[""], width=240, height=30, command=lambda _: self._load_studio_blocks())
        self.st_iv_menu.pack(side="left", padx=4, pady=8)

        ctk.CTkButton(
            bar, text=self.L("🕵️ Anonimleştirme Öner", "🕵️ Suggest Anonymization", "🕵️ Anonymisierung"), height=30, fg_color="#0F766E", hover_color="#115E59",
            font=ctk.CTkFont(size=11, weight="bold"), command=self._on_suggest_anonymization
        ).pack(side="left", padx=6)

        ctk.CTkButton(
            bar, text=self.L("💾 Kaydet & Word Güncelle", "💾 Save & Update Word", "💾 Speichern & Word"), height=30, fg_color="#2563EB", hover_color="#1D4ED8",
            font=ctk.CTkFont(size=11, weight="bold"), command=lambda: self._save_studio_blocks(mark_reviewed=False)
        ).pack(side="right", padx=(4, 10))

        ctk.CTkButton(
            bar, text=self.L("✅ Kontrol Edildi Onayla", "✅ Mark Reviewed", "✅ Als geprüft markieren"), height=30, fg_color="#059669", hover_color="#047857",
            font=ctk.CTkFont(size=11, weight="bold"), command=lambda: self._save_studio_blocks(mark_reviewed=True)
        ).pack(side="right", padx=4)

        # General File Field Note
        gn_row = ctk.CTkFrame(self.t_studio, fg_color="#FFFBEB", corner_radius=10, border_width=1, border_color="#FDE68A")
        gn_row.pack(fill="x", padx=8, pady=(0, 6))
        ctk.CTkLabel(gn_row, text=self.L("📌 Dosya Genel Saha Notu:", "📌 General Field Note:", "📌 Allgemeine Feldnotiz:"), font=ctk.CTkFont(size=12, weight="bold"), text_color="#92400E").pack(side="left", padx=10, pady=6)
        self.st_general_note = ctk.CTkEntry(gn_row, height=30, fg_color="#FFFFFF", placeholder_text=self.L("Görüşmenin tamamı hakkında genel gözlem ve saha notu...", "General observations and field notes for this interview...", "Allgemeine Beobachtungen zu diesem Interview..."))
        self.st_general_note.pack(side="left", fill="x", expand=True, padx=(0, 10), pady=6)

        # Content-mode-only bars: Speaker Roles (A4) & Batch Coding (A3)
        self.st_speaker_role_bar = ctk.CTkFrame(self.t_studio, fg_color="#F8FAFC", corner_radius=8, border_width=1, border_color="#CBD5E1")
        self.st_batch_bar = ctk.CTkFrame(self.t_studio, fg_color="#EEF2FF", corner_radius=8, border_width=1, border_color="#C7D2FE")
        self._build_studio_batch_bar()

        # Compact Pagination & Async Save Status Bar
        pg_row = ctk.CTkFrame(self.t_studio, fg_color="#F1F5F9", corner_radius=8)
        pg_row.pack(fill="x", padx=8, pady=(0, 4))
        self.st_pg_row = pg_row
        self.st_btn_prev = ctk.CTkButton(
            pg_row, text=self.L("◀ Önceki", "◀ Prev", "◀ Zurück"), width=85, height=26,
            fg_color="#FFFFFF", hover_color="#E2E8F0", text_color="#1E293B", border_width=1, border_color="#CBD5E1",
            font=ctk.CTkFont(size=11, weight="bold"), command=self._prev_studio_page,
        )
        self.st_btn_prev.pack(side="left", padx=(8, 4), pady=4)
        self.st_page_lbl = ctk.CTkLabel(pg_row, text="", font=ctk.CTkFont(size=11, weight="bold"), text_color="#334155")
        self.st_page_lbl.pack(side="left", padx=6)
        self.st_btn_next = ctk.CTkButton(
            pg_row, text=self.L("Sonraki ▶", "Next ▶", "Weiter ▶"), width=85, height=26,
            fg_color="#FFFFFF", hover_color="#E2E8F0", text_color="#1E293B", border_width=1, border_color="#CBD5E1",
            font=ctk.CTkFont(size=11, weight="bold"), command=self._next_studio_page,
        )
        self.st_btn_next.pack(side="left", padx=4, pady=4)
        self.st_save_status_lbl = ctk.CTkLabel(pg_row, text="", font=ctk.CTkFont(size=11, weight="bold"), text_color="#0F766E")
        self.st_save_status_lbl.pack(side="right", padx=10)

        self.st_scroll = ctk.CTkScrollableFrame(self.t_studio, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E2E8F0")
        self.st_scroll.pack(fill="both", expand=True, padx=8, pady=4)

    def _refresh_studio_selector(self, reload_blocks: bool = True):
        ids = [iv["id"] for iv in self.mgr.data.get("interviews", [])]
        if not ids:
            self.st_iv_menu.configure(values=["(Görüşme Yok)"])
            self.st_iv_var.set("(Görüşme Yok)")
            return
        self.st_iv_menu.configure(values=ids)
        if self._active_iv_id not in ids:
            self._active_iv_id = ids[0]
            reload_blocks = True
        self.st_iv_var.set(self._active_iv_id)
        if reload_blocks:
            self._load_studio_blocks()

    def _get_active_interview(self):
        iv_id = self.st_iv_var.get()
        for iv in self.mgr.data.get("interviews", []):
            if iv["id"] == iv_id:
                return iv
        return None

    def _prev_studio_page(self):
        if self._studio_page > 0:
            self._sync_current_page_to_memory()
            self._studio_page -= 1
            self._render_studio_page()

    def _next_studio_page(self):
        total = len(self._studio_all_segments)
        max_page = max(0, (total - 1) // self._studio_page_size)
        if self._studio_page < max_page:
            self._sync_current_page_to_memory()
            self._studio_page += 1
            self._render_studio_page()

    def _build_studio_batch_bar(self):
        self.st_batch_lbl = ctk.CTkLabel(
            self.st_batch_bar,
            text=self.L("Seçili: 0 satır (Shift: aralık · Ctrl: tekli)", "Selected: 0 line(s) (Shift: range · Ctrl: single)", "Ausgewählt: 0 Zeilen (Shift/Strg)"),
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color="#3730A3",
        )
        self.st_batch_lbl.pack(side="left", padx=(10, 8), pady=5)

        self.st_batch_code_entry = ctk.CTkEntry(
            self.st_batch_bar, width=180, height=26, fg_color="#FFFFFF",
            placeholder_text=self.L("Toplu kod adı...", "Batch code name...", "Batch-Codename..."),
            font=ctk.CTkFont(size=11),
        )
        self.st_batch_code_entry.pack(side="left", padx=4, pady=5)

        ctk.CTkButton(
            self.st_batch_bar, text=self.L("+ Seçililere Kod Ekle", "+ Add Code to Selected", "+ Code hinzufügen"),
            height=26, fg_color="#4F46E5", hover_color="#4338CA", font=ctk.CTkFont(size=11, weight="bold"),
            command=lambda: self._apply_batch_code(remove=False),
        ).pack(side="left", padx=3, pady=5)

        ctk.CTkButton(
            self.st_batch_bar, text=self.L("− Seçililerden Sil", "− Remove from Selected", "− Entfernen"),
            height=26, fg_color="#DC2626", hover_color="#B91C1C", font=ctk.CTkFont(size=11, weight="bold"),
            command=lambda: self._apply_batch_code(remove=True),
        ).pack(side="left", padx=3, pady=5)

        ctk.CTkButton(
            self.st_batch_bar, text=self.L("Seçimi Temizle", "Clear Selection", "Auswahl leeren"),
            height=26, width=105, fg_color="#FFFFFF", hover_color="#E2E8F0", text_color="#334155",
            border_width=1, border_color="#CBD5E1", font=ctk.CTkFont(size=11),
            command=self._clear_studio_selection,
        ).pack(side="right", padx=8, pady=5)

    def _clear_studio_selection(self):
        self._studio_selected_indices.clear()
        self._studio_last_selected_idx = None
        self._render_studio_page()

    def _update_batch_label(self):
        n = len(self._studio_selected_indices)
        if hasattr(self, "st_batch_lbl"):
            self.st_batch_lbl.configure(
                text=self.L(
                    f"Seçili: {n} satır (Shift: aralık · Ctrl: tekli)",
                    f"Selected: {n} line(s) (Shift: range · Ctrl: single)",
                    f"Ausgewählt: {n} Zeile(n) (Shift/Strg)",
                )
            )

    def _toggle_row_selection(self, idx: int, event=None):
        shift = bool(event and (event.state & 0x0001))
        ctrl = bool(event and (event.state & 0x0004 or event.state & 0x0008))
        if shift and self._studio_last_selected_idx is not None:
            lo, hi = min(self._studio_last_selected_idx, idx), max(self._studio_last_selected_idx, idx)
            for i in range(lo, hi + 1):
                self._studio_selected_indices.add(i)
        elif ctrl or event is None:
            if idx in self._studio_selected_indices:
                self._studio_selected_indices.remove(idx)
            else:
                self._studio_selected_indices.add(idx)
            self._studio_last_selected_idx = idx
        else:
            if idx in self._studio_selected_indices and len(self._studio_selected_indices) == 1:
                self._studio_selected_indices.clear()
            else:
                self._studio_selected_indices = {idx}
            self._studio_last_selected_idx = idx
        self._sync_current_page_to_memory()
        self._render_studio_page()

    def _apply_batch_code(self, remove: bool = False):
        if not self._studio_selected_indices:
            messagebox.showinfo(
                self.L("Seçim Yok", "No Selection", "Keine Auswahl"),
                self.L("Önce en az bir satır seçin.", "Please select at least one line first.", "Bitte zuerst mindestens eine Zeile auswählen."),
            )
            return
        raw = self.st_batch_code_entry.get().strip()
        if not raw:
            return
        self._sync_current_page_to_memory()
        parts = [p.strip() for p in raw.split(",") if p.strip()]
        if not parts:
            return
        for p_name in parts:
            if remove:
                cid = self.mgr.find_inductive_code_by_name(p_name)
                if not cid:
                    continue
                for idx in self._studio_selected_indices:
                    if 0 <= idx < len(self._studio_all_segments):
                        c_list = list(self._studio_all_segments[idx].get("codes") or [])
                        if cid in c_list:
                            c_list.remove(cid)
                            self._studio_all_segments[idx]["codes"] = c_list
            else:
                cid = self.mgr.get_or_create_inductive_code(p_name)
                if not cid:
                    continue
                for idx in self._studio_selected_indices:
                    if 0 <= idx < len(self._studio_all_segments):
                        c_list = list(self._studio_all_segments[idx].get("codes") or [])
                        if cid not in c_list:
                            c_list.append(cid)
                            self._studio_all_segments[idx]["codes"] = c_list
        self.st_batch_code_entry.delete(0, "end")
        iv_cur = self._get_active_interview()
        if iv_cur is not None:
            self.mgr.save_interview_json_only(iv_cur, self._studio_all_segments)
        if remove:
            counts = self.mgr.get_inductive_code_usage_counts()
            ind_c = self.mgr.get_inductive_data()["codes"]
            for cid_del in [k for k, v in list(ind_c.items()) if counts.get(k, 0) == 0 and not v.get("category_id") and not str(v.get("definition", "")).strip()]:
                ind_c.pop(cid_del, None)
            self.mgr.save()
        self._render_studio_page()

    def _refresh_content_mode_bars(self):
        mode = self.get_analysis_mode()
        iv = self._get_active_interview()
        if mode != "content" or not iv or not self._studio_all_segments:
            self.st_speaker_role_bar.pack_forget()
            self.st_batch_bar.pack_forget()
            return

        # Populate speaker roles bar (file-level setting)
        for w in self.st_speaker_role_bar.winfo_children():
            w.destroy()
        ctk.CTkLabel(
            self.st_speaker_role_bar,
            text=self.L("🎙 Konuşmacı Rolleri:", "🎙 Speaker Roles:", "🎙 Sprecherrollen:"),
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color="#0F172A",
        ).pack(side="left", padx=(10, 6), pady=5)

        speakers = []
        seen_spk = set()
        for s in self._studio_all_segments:
            sp = str(s.get("speaker", "") or "").strip()
            if sp and sp not in seen_spk:
                seen_spk.add(sp)
                speakers.append(sp)

        role_p = self.L("Katılımcı", "Participant", "Teilnehmende(r)")
        role_i = self.L("Görüşmeci", "Interviewer", "Interviewer(in)")
        for sp in speakers[:8]:
            cur_r = self.mgr.get_speaker_role(iv, sp)
            r_var = ctk.StringVar(value=role_i if cur_r == "interviewer" else role_p)

            def _on_role_chg(choice, spk_name=sp, iv_r=iv):
                new_r = "interviewer" if choice == role_i else "participant"
                self.mgr.set_speaker_role(iv_r, spk_name, new_r)
                self._sync_current_page_to_memory()
                self._render_studio_page()

            ctk.CTkLabel(self.st_speaker_role_bar, text=f"{sp}:", font=ctk.CTkFont(size=11, weight="bold"), text_color="#334155").pack(side="left", padx=(6, 2), pady=5)
            ctk.CTkOptionMenu(
                self.st_speaker_role_bar, variable=r_var, values=[role_p, role_i],
                width=110, height=24, font=ctk.CTkFont(size=11), command=_on_role_chg,
            ).pack(side="left", padx=(0, 6), pady=5)

        self.st_speaker_role_bar.pack(fill="x", padx=8, pady=(0, 4), before=self.st_pg_row)
        self.st_batch_bar.pack(fill="x", padx=8, pady=(0, 4), before=self.st_pg_row)
        self._update_batch_label()

    def _show_code_tooltip(self, widget, text: str):
        self._hide_code_tooltip()
        if not text:
            return
        try:
            tw = ctk.CTkToplevel(self)
            tw.wm_overrideredirect(True)
            tw.attributes("-topmost", True)
            x = widget.winfo_rootx() + 10
            y = widget.winfo_rooty() + widget.winfo_height() + 4
            tw.wm_geometry(f"+{x}+{y}")
            lbl = ctk.CTkLabel(
                tw, text=text, fg_color="#0F172A", text_color="#FFFFFF",
                corner_radius=6, padx=8, pady=4, font=ctk.CTkFont(size=11), wraplength=260, justify="left",
            )
            lbl.pack()
            self._studio_tooltip = tw
        except Exception:
            self._studio_tooltip = None

    def _hide_code_tooltip(self):
        if self._studio_tooltip is not None:
            try:
                self._studio_tooltip.destroy()
            except Exception:
                pass
            self._studio_tooltip = None

    def _hide_ac_popup(self):
        if self._studio_ac_popup is not None:
            try:
                self._studio_ac_popup.destroy()
            except Exception:
                pass
            self._studio_ac_popup = None

    def _open_code_in_workshop(self, code_id: str):
        self._workshop_focus_code_id = code_id
        self._switch_tab("aqda")

    def _attach_code_autocomplete(self, entry_w, add_code_cb, suggest_lbl):
        import difflib

        def _find_matches(typed: str):
            q_low = self.mgr._tr_lower(typed)
            q_fold = self.mgr._tr_fold(typed)
            counts = self.mgr.get_inductive_code_usage_counts()
            codes = self.mgr.get_inductive_data()["codes"]
            exact_hits = []
            similar_best = (0.0, None)
            for cid, cobj in codes.items():
                cname = cobj.get("name", "")
                c_low = self.mgr._tr_lower(cname)
                c_fold = self.mgr._tr_fold(cname)
                cnt = counts.get(cid, 0)
                if not q_low or q_low in c_low or q_fold in c_fold:
                    exact_hits.append((cnt, cname, cid, cobj.get("definition", "")))
                if q_fold and c_low != q_low:
                    ratio = difflib.SequenceMatcher(None, q_fold, c_fold).ratio()
                    if (q_fold == c_fold or ratio >= 0.78) and ratio > similar_best[0]:
                        similar_best = (ratio, (cid, cname))
            exact_hits.sort(key=lambda x: (-x[0], x[1].lower()))
            return exact_hits[:8], similar_best[1]

        def _pick_ac(cname: str):
            self._hide_ac_popup()
            entry_w.delete(0, "end")
            add_code_cb(cname)

        def _show_ac(typed: str):
            hits, sim = _find_matches(typed)
            if sim and self.mgr._tr_lower(typed) and not self.mgr.find_inductive_code_by_name(typed):
                sim_cid, sim_name = sim
                suggest_lbl.configure(
                    text=self.L(
                        f"💡 Bunu mu demek istediniz: \"{sim_name}\"?",
                        f"💡 Did you mean: \"{sim_name}\"?",
                        f"💡 Meinten Sie: \"{sim_name}\"?",
                    )
                )
                suggest_lbl.unbind("<Button-1>")
                suggest_lbl.bind("<Button-1>", lambda _e, nm=sim_name: _pick_ac(nm))
                suggest_lbl.pack(anchor="w", pady=(1, 0))
            else:
                suggest_lbl.pack_forget()

            self._hide_ac_popup()
            if not typed.strip() or not hits:
                return
            try:
                pop = ctk.CTkToplevel(self)
                pop.wm_overrideredirect(True)
                pop.attributes("-topmost", True)
                x = entry_w.winfo_rootx()
                y = entry_w.winfo_rooty() + entry_w.winfo_height() + 2
                pop.wm_geometry(f"280x{min(200, len(hits) * 28 + 8)}+{x}+{y}")
                fr = ctk.CTkScrollableFrame(pop, fg_color="#FFFFFF", border_width=1, border_color="#CBD5E1", corner_radius=6)
                fr.pack(fill="both", expand=True)
                for cnt, cname, cid, cdef in hits:
                    b = ctk.CTkButton(
                        fr, text=f"{cname}  ({cnt})", height=24, anchor="w",
                        fg_color="#F8FAFC", hover_color="#DBEAFE", text_color="#0F172A",
                        font=ctk.CTkFont(size=11), command=lambda nm=cname: _pick_ac(nm),
                    )
                    b.pack(fill="x", padx=2, pady=1)
                    if cdef:
                        b.bind("<Enter>", lambda _e, w=b, d=cdef: self._show_code_tooltip(w, d))
                        b.bind("<Leave>", lambda _e: self._hide_code_tooltip())
                self._studio_ac_popup = pop
            except Exception:
                self._hide_ac_popup()

        def _on_key(ev):
            val = entry_w.get()
            if "," in val:
                parts = [p.strip() for p in val.split(",") if p.strip()]
                entry_w.delete(0, "end")
                self._hide_ac_popup()
                suggest_lbl.pack_forget()
                for p in parts:
                    add_code_cb(p)
                return
            _show_ac(val)

        def _on_enter(_ev):
            val = entry_w.get().strip()
            self._hide_ac_popup()
            suggest_lbl.pack_forget()
            if val:
                entry_w.delete(0, "end")
                for p in [x.strip() for x in val.split(",") if x.strip()]:
                    add_code_cb(p)
            return "break"

        entry_w.bind("<KeyRelease>", _on_key)
        entry_w.bind("<Return>", _on_enter)
        entry_w.bind("<FocusOut>", lambda _e: self.after(180, self._hide_ac_popup))

    def _load_studio_blocks(self):
        self._stop_audio()
        self._paused_offsets.clear()
        self._studio_all_segments = []
        self._studio_selected_indices.clear()
        self._studio_last_selected_idx = None
        self._hide_ac_popup()
        self._hide_code_tooltip()
        self._studio_page = 0
        iv = self._get_active_interview()
        if not iv:
            for w in self.st_scroll.winfo_children():
                w.destroy()
            self._block_widgets = []
            self.st_page_lbl.configure(text="")
            ctk.CTkLabel(self.st_scroll, text=self.L("İncelemek için önce bir görüşme ekleyin veya kuyruğu çalıştırın.", "Add an interview or run the queue first.", "Bitte zuerst ein Interview hinzufügen."), text_color="#64748B").pack(pady=40)
            return
        self._active_iv_id = iv["id"]
        self.st_general_note.delete(0, "end")
        self.st_general_note.insert(0, iv.get("general_note", ""))

        segs = self.mgr.load_interview_transcript(iv)
        if not segs:
            for w in self.st_scroll.winfo_children():
                w.destroy()
            self._block_widgets = []
            self.st_page_lbl.configure(text="")
            ctk.CTkLabel(
                self.st_scroll,
                text=self.L(
                    "Bu görüşme henüz deşifre edilmedi (Durum: Kuyrukta).",
                    "This interview has not been transcribed yet (Status: Queued).",
                    "Dieses Interview wurde noch nicht transkribiert (Status: Warteschlange).",
                ),
                text_color="#94A3B8",
            ).pack(pady=40)
            return

        self._studio_all_segments = [dict(s) for s in segs]
        self._render_studio_page()

    def _render_studio_page(self):
        self._stop_audio()
        self._paused_offsets.clear()
        self._hide_ac_popup()
        self._hide_code_tooltip()
        for w in self.st_scroll.winfo_children():
            w.destroy()
        self._block_widgets = []
        self._refresh_content_mode_bars()

        iv = self._get_active_interview()
        segs = self._studio_all_segments
        if not iv or not segs:
            return

        total = len(segs)
        total_pages = max(1, (total + self._studio_page_size - 1) // self._studio_page_size)
        self._studio_page = max(0, min(self._studio_page, total_pages - 1))
        start_i = self._studio_page * self._studio_page_size
        end_i = min(total, start_i + self._studio_page_size)

        self.st_page_lbl.configure(
            text=self.L(
                f"Sayfa {self._studio_page + 1} / {total_pages}  ({start_i + 1}-{end_i} / {total} satır)",
                f"Page {self._studio_page + 1} / {total_pages}  ({start_i + 1}-{end_i} / {total} lines)",
                f"Seite {self._studio_page + 1} / {total_pages}  ({start_i + 1}-{end_i} / {total} Zeilen)",
            )
        )
        self.st_btn_prev.configure(state="normal" if self._studio_page > 0 else "disabled")
        self.st_btn_next.configure(state="normal" if self._studio_page < total_pages - 1 else "disabled")

        analysis_mode = self.get_analysis_mode()
        ind_codes = self.mgr.get_inductive_data()["codes"]

        for idx in range(start_i, end_i):
            s = segs[idx]
            if not s.get("id"):
                s["id"] = f"{iv['id']}_S{idx:04d}"
            is_sel = (analysis_mode == "content" and idx in self._studio_selected_indices)
            blk = ctk.CTkFrame(
                self.st_scroll,
                fg_color="#EFF6FF" if is_sel else "#F8FAFC",
                corner_radius=10,
                border_width=2 if is_sel else 1,
                border_color="#3B82F6" if is_sel else "#E2E8F0",
            )
            blk.pack(fill="x", padx=6, pady=4)

            # Left column: Audio Play + Timestamp + Speaker (+ Selection & Role in Content mode)
            left = ctk.CTkFrame(blk, fg_color="transparent", width=155)
            left.pack(side="left", fill="y", padx=8, pady=6)
            left.pack_propagate(False)

            audio_rel = iv.get("audio_rel", "")
            seg_start = float(s.get("start", 0.0))
            seg_end = float(s.get("end", 0.0))
            if seg_end > seg_start:
                seg_dur = max(0.3, seg_end - seg_start)
            elif idx + 1 < len(segs) and float(segs[idx + 1].get("start", 0.0)) > seg_start:
                seg_dur = max(0.3, float(segs[idx + 1].get("start", 0.0)) - seg_start)
            else:
                seg_dur = 5.0
            ts_label = format_ts_hms(seg_start)

            top_left = ctk.CTkFrame(left, fg_color="transparent")
            top_left.pack(fill="x", pady=(2, 4))
            if analysis_mode == "content":
                sel_btn = ctk.CTkButton(
                    top_left,
                    text="☑" if is_sel else "☐",
                    width=26,
                    height=28,
                    fg_color="#3B82F6" if is_sel else "#E2E8F0",
                    hover_color="#2563EB" if is_sel else "#CBD5E1",
                    text_color="#FFFFFF" if is_sel else "#334155",
                    font=ctk.CTkFont(size=12, weight="bold"),
                )
                sel_btn.bind("<Button-1>", lambda ev, i=idx: (self._toggle_row_selection(i, ev), "break")[1])
                sel_btn.pack(side="left", padx=(0, 4))

            play_btn = ctk.CTkButton(
                top_left, text=f"▶ {ts_label}", width=105 if analysis_mode == "content" else 135, height=28,
                fg_color="#0F766E" if audio_rel else "#94A3B8", hover_color="#115E59",
                font=ctk.CTkFont(size=11, weight="bold"),
            )
            play_btn.configure(
                command=lambda b=play_btn, lbl=ts_label, ar=audio_rel, st=seg_start, dur=seg_dur: self._toggle_audio_slice(b, lbl, ar, st, dur)
            )
            play_btn.pack(side="left", fill="x", expand=True)

            spk_e = ctk.CTkEntry(left, width=135, height=26, fg_color="#FFFFFF", font=ctk.CTkFont(size=11, weight="bold"))
            spk_e.insert(0, str(s.get("speaker", "")))
            spk_e.pack(pady=2)

            if analysis_mode == "content":
                spk_role = self.mgr.get_speaker_role(iv, s.get("speaker", ""))
                if spk_role == "interviewer":
                    has_codes = bool(s.get("codes"))
                    role_lbl_txt = (
                        self.L("🎙 Görüşmeci (kodlandı)", "🎙 Interviewer (coded)", "🎙 Interviewer (codiert)")
                        if has_codes
                        else self.L("🎙 Görüşmeci (sayım dışı)", "🎙 Interviewer (excluded)", "🎙 Interviewer (ausgeschlossen)")
                    )
                    ctk.CTkLabel(
                        left,
                        text=role_lbl_txt,
                        font=ctk.CTkFont(size=9, weight="bold"),
                        text_color="#B45309" if has_codes else "#64748B",
                    ).pack(anchor="w", padx=2)

            # Center column: Editable Text + Low-Confidence Hint
            mid = ctk.CTkFrame(blk, fg_color="transparent")
            mid.pack(side="left", fill="both", expand=True, padx=6, pady=6)
            txt_box = ctk.CTkTextbox(mid, height=58, wrap="word", fg_color="#FFFFFF", border_width=1, border_color="#CBD5E1", font=ctk.CTkFont(size=12))
            txt_box.insert("1.0", str(s.get("text", "")))
            txt_box.pack(fill="x", expand=True)
            if s.get("low_conf_words"):
                ctk.CTkLabel(
                    mid,
                    text=f"⚠️ Düşük güvenli kelimeler: {', '.join(s['low_conf_words'])}",
                    font=ctk.CTkFont(size=10, weight="bold"),
                    text_color="#B45309",
                ).pack(anchor="w", pady=(2, 0))

            # Right column: Coding controls based on active analysis_mode
            right = ctk.CTkFrame(blk, fg_color="transparent", width=385 if analysis_mode == "content" else 335)
            right.pack(side="right", fill="y", padx=8, pady=6)
            right.pack_propagate(False)

            q_var = ctk.BooleanVar(value=bool(s.get("is_quote", False)))
            theme_e = None
            _lbl_font = ctk.CTkFont(size=10, weight="bold")

            if analysis_mode == "content":
                # Multi-tag code chips + autocomplete input + read-only Category › Theme + Quote + Note
                chips_fr = ctk.CTkFrame(right, fg_color="transparent")
                chips_fr.pack(fill="x")

                cat_theme_lbl = ctk.CTkLabel(
                    right, text="", font=ctk.CTkFont(size=10), text_color="#64748B", anchor="w", cursor="hand2"
                )

                def _render_chips(seg_idx=idx, c_fr=chips_fr, ct_lbl=cat_theme_lbl):
                    for cw in c_fr.winfo_children():
                        cw.destroy()
                    if seg_idx >= len(self._studio_all_segments):
                        return
                    cids = list(self._studio_all_segments[seg_idx].get("codes") or [])
                    row_fr = ctk.CTkFrame(c_fr, fg_color="transparent")
                    row_fr.pack(fill="x")
                    ctk.CTkLabel(row_fr, text=self.L("Kodlar:", "Codes:", "Codes:"), font=_lbl_font, text_color="#334155").pack(side="left", padx=(0, 4))
                    if not cids:
                        ctk.CTkLabel(row_fr, text=self.L("(yok)", "(none)", "(keine)"), font=ctk.CTkFont(size=10), text_color="#94A3B8").pack(side="left")
                    first_linked_cid = None
                    ct_parts = []
                    cur_codes = self.mgr.get_inductive_data()["codes"]
                    cur_line_chars = 8
                    for cid in cids:
                        cobj = cur_codes.get(cid)
                        if not cobj:
                            continue
                        cname = cobj.get("name", cid)
                        cdef = cobj.get("definition", "")
                        if cur_line_chars + len(cname) + 5 > 42:
                            row_fr = ctk.CTkFrame(c_fr, fg_color="transparent")
                            row_fr.pack(fill="x", pady=(2, 0))
                            cur_line_chars = 0
                        cur_line_chars += len(cname) + 5

                        pill = ctk.CTkFrame(row_fr, fg_color="#E0E7FF", corner_radius=6)
                        pill.pack(side="left", padx=2, pady=1)
                        p_lbl = ctk.CTkLabel(pill, text=cname, font=ctk.CTkFont(size=10, weight="bold"), text_color="#1E3A8A", cursor="hand2")
                        p_lbl.pack(side="left", padx=(5, 2), pady=1)
                        if cdef:
                            p_lbl.bind("<Enter>", lambda _e, w=p_lbl, d=cdef: self._show_code_tooltip(w, d))
                            p_lbl.bind("<Leave>", lambda _e: self._hide_code_tooltip())

                        def _edit_chip_name(_ev=None, target_cid=cid, old_nm=cname, si=seg_idx):
                            self._hide_code_tooltip()
                            dlg = ctk.CTkInputDialog(
                                text=self.L(
                                    f"Kodu yeniden adlandır ({old_nm}):",
                                    f"Rename code ({old_nm}):",
                                    f"Code umbenennen ({old_nm}):",
                                ),
                                title=self.L("Kodu Düzenle", "Rename Code", "Code umbenennen"),
                            )
                            new_nm = (dlg.get_input() or "").strip()
                            if new_nm and new_nm != old_nm:
                                existing_cid = self.mgr.find_inductive_code_by_name(new_nm)
                                if existing_cid and existing_cid != target_cid:
                                    self.mgr.merge_inductive_codes([target_cid], existing_cid)
                                    lst = list(self._studio_all_segments[si].get("codes") or [])
                                    lst = [existing_cid if x == target_cid else x for x in lst]
                                    self._studio_all_segments[si]["codes"] = list(dict.fromkeys(lst))
                                else:
                                    self.mgr.rename_inductive_code(target_cid, new_nm)
                                self._render_studio_page()

                        p_lbl.bind("<Button-1>", _edit_chip_name)

                        def _rm_code(target_cid=cid, si=seg_idx, rc=_render_chips, iv_r=iv, p_w=pill):
                            self._hide_code_tooltip()
                            try:
                                p_w.pack_forget()
                            except Exception:
                                pass
                            if si < len(self._studio_all_segments):
                                lst = list(self._studio_all_segments[si].get("codes") or [])
                                if target_cid in lst:
                                    lst.remove(target_cid)
                                self._studio_all_segments[si]["codes"] = lst
                            try:
                                if iv_r is not None:
                                    self.mgr.save_interview_json_only(iv_r, self._studio_all_segments)
                                counts = self.mgr.get_inductive_code_usage_counts()
                                cobj_chk = self.mgr.get_inductive_data()["codes"].get(target_cid)
                                if cobj_chk and counts.get(target_cid, 0) == 0 and not cobj_chk.get("category_id") and not str(cobj_chk.get("definition", "")).strip():
                                    self.mgr.get_inductive_data()["codes"].pop(target_cid, None)
                                    self.mgr.save()
                            except Exception as ex:
                                messagebox.showerror("Save Error", str(ex))
                            self.after(20, rc)

                        ctk.CTkButton(
                            pill,
                            text=self.L("Sil", "Del", "Entf"),
                            width=34,
                            height=20,
                            fg_color="#FEE2E2",
                            hover_color="#FECACA",
                            text_color="#991B1B",
                            corner_radius=4,
                            font=ctk.CTkFont(size=10, weight="bold"),
                            command=_rm_code,
                        ).pack(side="left", padx=(2, 3), pady=1)

                        ct_txt = self.mgr.get_code_category_theme_label(cid)
                        if ct_txt:
                            if first_linked_cid is None:
                                first_linked_cid = cid
                            if ct_txt not in ct_parts:
                                ct_parts.append(ct_txt)

                    if ct_parts:
                        ct_lbl.configure(text=" · ".join(ct_parts))
                        ct_lbl.unbind("<Button-1>")
                        ct_lbl.bind("<Button-1>", lambda _e, fc=first_linked_cid: self._open_code_in_workshop(fc))
                        ct_lbl.pack(anchor="w", pady=(1, 0))
                    else:
                        ct_lbl.pack_forget()

                _render_chips()

                add_row = ctk.CTkFrame(right, fg_color="transparent")
                add_row.pack(fill="x", pady=(3, 0))
                code_add_e = ctk.CTkEntry(
                    add_row, height=24,
                    placeholder_text=self.L("+ kod ekle (Enter / virgül)...", "+ add code (Enter / comma)...", "+ Code hinzufügen..."),
                    fg_color="#FFFFFF", font=ctk.CTkFont(size=11),
                )
                code_add_e.pack(side="left", fill="x", expand=True, padx=(0, 6))
                ctk.CTkCheckBox(
                    add_row, text=self.L("⭐ Alıntı", "⭐ Quote", "⭐ Zitat"),
                    variable=q_var, width=76, font=ctk.CTkFont(size=11, weight="bold"), text_color="#B45309",
                ).pack(side="right")

                suggest_lbl = ctk.CTkLabel(right, text="", font=ctk.CTkFont(size=10, weight="bold"), text_color="#D97706", cursor="hand2")

                def _add_code_cb(code_name: str, si=idx, rc=_render_chips, iv_r=iv):
                    cid = self.mgr.get_or_create_inductive_code(code_name)
                    if not cid:
                        return
                    if si < len(self._studio_all_segments):
                        lst = list(self._studio_all_segments[si].get("codes") or [])
                        if cid not in lst:
                            lst.append(cid)
                        self._studio_all_segments[si]["codes"] = lst
                    if iv_r is not None:
                        self.mgr.save_interview_json_only(iv_r, self._studio_all_segments)
                    rc()

                self._attach_code_autocomplete(code_add_e, _add_code_cb, suggest_lbl)
            else:
                top_r = ctk.CTkFrame(right, fg_color="transparent")
                top_r.pack(fill="x")
                ctk.CTkCheckBox(
                    top_r, text=self.L("⭐ Alıntı", "⭐ Quote", "⭐ Zitat"),
                    variable=q_var, width=80, font=ctk.CTkFont(size=11, weight="bold"), text_color="#B45309",
                ).pack(side="left")
                theme_e = ctk.CTkEntry(
                    top_r, height=24, width=190,
                    placeholder_text=self.L("Ana tema - Alt tema", "Main theme - Subtheme", "Hauptthema - Unterthema"),
                    fg_color="#FFFFFF", font=ctk.CTkFont(size=11),
                )
                if str(s.get("quote_theme", "")).strip():
                    theme_e.insert(0, str(s.get("quote_theme", "")))
                theme_e.pack(side="right")
                ctk.CTkLabel(top_r, text=self.L("Tema:", "Theme:", "Thema:"), font=_lbl_font, text_color="#334155").pack(side="right", padx=(4, 3))

            note_row = ctk.CTkFrame(right, fg_color="transparent")
            note_row.pack(fill="x", pady=(4, 0))
            ctk.CTkLabel(note_row, text=self.L("Not:", "Note:", "Notiz:"), font=_lbl_font, text_color="#92400E").pack(side="left", padx=(0, 4))
            note_e = ctk.CTkEntry(
                note_row, height=25,
                placeholder_text=self.L("Satır saha notu...", "Line field note...", "Zeilen-Feldnotiz..."),
                fg_color="#FFFBEB", font=ctk.CTkFont(size=11),
            )
            if str(s.get("note", "")).strip():
                note_e.insert(0, str(s.get("note", "")))
            note_e.pack(side="left", fill="x", expand=True)

            self._block_widgets.append({
                "seg_idx": idx,
                "base": s,
                "speaker": spk_e,
                "text": txt_box,
                "is_quote": q_var,
                "theme": theme_e,
                "note": note_e,
            })
        self._apply_pal_recursive(self.st_scroll)

    def _sync_current_page_to_memory(self):
        for bw in self._block_widgets:
            idx = bw.get("seg_idx")
            if idx is None or idx >= len(self._studio_all_segments):
                continue
            s = dict(self._studio_all_segments[idx])
            s["speaker"] = bw["speaker"].get().strip()
            s["text"] = bw["text"].get("1.0", "end-1c").strip()
            s["is_quote"] = bool(bw["is_quote"].get())
            if bw.get("theme") is not None:
                s["quote_theme"] = bw["theme"].get().strip()
            s["note"] = bw["note"].get().strip()
            self._studio_all_segments[idx] = s

    def _collect_studio_segments(self):
        self._sync_current_page_to_memory()
        return [dict(s) for s in self._studio_all_segments]

    def _save_studio_blocks(self, mark_reviewed=False):
        iv = self._get_active_interview()
        if not iv or not self._studio_all_segments:
            return
        segs = self._collect_studio_segments()
        if mark_reviewed:
            iv["status"] = "reviewed"
        gen_note = self.st_general_note.get().strip()

        # 1) Fast synchronous JSON save (takes a few ms, never blocks UI)
        self.mgr.save_interview_json_only(iv, segs, general_note=gen_note)
        self.st_save_status_lbl.configure(
            text=self.L(
                "⏳ Kaydedildi — Word/Excel dosyaları arka planda güncelleniyor...",
                "⏳ Saved — Updating Word/Excel files in background...",
                "⏳ Gespeichert — Word/Excel-Dateien werden im Hintergrund aktualisiert...",
            ),
            text_color="#B45309",
        )

        # 2) Heavy Word/Excel/TXT generation in background thread so UI stays 100% responsive
        def _bg_export():
            try:
                self.mgr.export_interview_artifacts(iv, segs)
                self.after(0, lambda: self._on_studio_bg_export_done(mark_reviewed, None))
            except Exception as ex:
                self.after(0, lambda m=str(ex): self._on_studio_bg_export_done(mark_reviewed, m))

        threading.Thread(target=_bg_export, daemon=True).start()

    def _on_studio_bg_export_done(self, mark_reviewed: bool, err_msg):
        if err_msg:
            self.st_save_status_lbl.configure(
                text=self.L(f"⚠️ Dosya güncelleme hatası: {err_msg}", f"⚠️ Export error: {err_msg}", f"⚠️ Exportfehler: {err_msg}"),
                text_color="#DC2626",
            )
            return
        self.refresh_all(skip_studio_reload=True)
        self.st_save_status_lbl.configure(
            text=self.L(
                "✅ Kontrol Edildi & Tüm Dosyalar Güncellendi" if mark_reviewed else "✅ Kaydedildi & Tüm Dosyalar Güncellendi",
                "✅ Marked Reviewed & All Files Updated" if mark_reviewed else "✅ Saved & All Files Updated",
                "✅ Geprüft & Alle Dateien aktualisiert" if mark_reviewed else "✅ Gespeichert & Alle Dateien aktualisiert",
            ),
            text_color="#059669",
        )

    def _on_suggest_anonymization(self):
        if not self._block_widgets:
            return
        segs = self._collect_studio_segments()
        cands = detect_anonymization_candidates(segs)
        if not cands:
            messagebox.showinfo("Anonimleştirme", "Metinde kişi veya yer adı adayı tespit edilmedi.")
            return

        pop = ctk.CTkToplevel(self)
        pop.title("🕵️ Anonimleştirme Önerileri (Kişi / Yer)")
        pop.geometry("620x480")
        pop.attributes("-topmost", True)
        ctk.CTkLabel(pop, text="Aşağıdaki kişi, yer ve iletişim bilgilerini kodlamak istediklerinizi seçin:", font=ctk.CTkFont(size=13, weight="bold")).pack(padx=16, pady=10, anchor="w")

        sc = ctk.CTkScrollableFrame(pop, fg_color="#FFFFFF")
        sc.pack(fill="both", expand=True, padx=16, pady=6)
        vars_list = []
        for c in cands:
            r = ctk.CTkFrame(sc, fg_color="#F8FAFC")
            r.pack(fill="x", pady=3, padx=4)
            v = ctk.BooleanVar(value=True)
            ctk.CTkCheckBox(r, text=f"{c['original']}  ➔  {c['replacement']}  ({c['category']} · {c['count']}x)", variable=v, font=ctk.CTkFont(size=12)).pack(side="left", padx=8, pady=6)
            vars_list.append((v, c))

        def _apply():
            repls = [(c["original"], c["replacement"]) for v, c in vars_list if v.get()]
            for bw in self._block_widgets:
                t = bw["text"].get("1.0", "end-1c")
                for orig, rep in repls:
                    t = re.sub(rf"\b{re.escape(orig)}\b", rep, t)
                bw["text"].delete("1.0", "end")
                bw["text"].insert("1.0", t)
            pop.destroy()
            messagebox.showinfo("Uygulandı", f"{len(repls)} ifade metinde anonimleştirildi. Kalıcı olması için 'Kaydet' butonuna basın.")

        ctk.CTkButton(pop, text="✔ Seçilenleri Metne Uygula", height=36, fg_color="#059669", command=_apply).pack(pady=12)

    # =========================================================================
    # TAB 3: ALINTILAR (QUOTES + AUDIO JUMP + DOCX)
    # =========================================================================
    def _build_tab_quotes(self):
        top = ctk.CTkFrame(self.t_quotes, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E2E8F0")
        top.pack(fill="x", padx=8, pady=6)
        ctk.CTkLabel(top, text=self.L("Tema Filtresi:", "Theme Filter:", "Themenfilter:"), font=ctk.CTkFont(size=12, weight="bold")).pack(side="left", padx=(12, 6), pady=8)
        self.qt_filter_entry = ctk.CTkEntry(top, width=220, height=30, placeholder_text=self.L("Tema veya katılımcı ara...", "Search theme or participant...", "Thema oder Teilnehmer suchen..."))
        self.qt_filter_entry.pack(side="left", padx=4, pady=8)
        self.qt_filter_entry.bind("<KeyRelease>", lambda _: self._refresh_quotes_list())

        ctk.CTkButton(
            top, text=self.L("📘 Alıntılar Word (.docx) Oluştur & Aç", "📘 Export Quotes (.docx)", "📘 Zitate exportieren (.docx)"), height=32, fg_color="#2563EB", hover_color="#1D4ED8",
            font=ctk.CTkFont(size=12, weight="bold"),
            command=lambda: open_path_crossplatform(self.mgr.export_all_quotes_docx())
        ).pack(side="right", padx=12, pady=8)

        self.qt_scroll = ctk.CTkScrollableFrame(self.t_quotes, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E2E8F0")
        self.qt_scroll.pack(fill="both", expand=True, padx=8, pady=4)

    def _refresh_quotes_list(self):
        for w in self.qt_scroll.winfo_children():
            w.destroy()
        q_filter = self.qt_filter_entry.get().strip().lower()
        quotes = self.mgr.get_all_quotes()
        if q_filter:
            quotes = [q for q in quotes if q_filter in q["theme"].lower() or q_filter in q["participant"].lower() or q_filter in q["text"].lower()]
        if not quotes:
            ctk.CTkLabel(self.qt_scroll, text=self.L("Henüz alıntı işaretlenmedi. Deşifre Stüdyosu'ndan satırları ⭐ Alıntı olarak işaretleyin.", "No quotes tagged yet. Mark lines as ⭐ Quote in Transcript Studio.", "Noch keine Zitate markiert."), text_color="#64748B").pack(pady=40)
            return
        for q in quotes:
            row = ctk.CTkFrame(self.qt_scroll, fg_color="#FFFBEB", corner_radius=10, border_width=1, border_color="#FDE68A")
            row.pack(fill="x", padx=6, pady=4)
            hdr = ctk.CTkFrame(row, fg_color="transparent")
            hdr.pack(fill="x", padx=10, pady=(6, 2))
            ctk.CTkLabel(hdr, text=f" {q['participant']} ", fg_color="#EDE9FE", text_color="#5B21B6", corner_radius=6, font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=(0, 6))
            ctk.CTkLabel(hdr, text=f"🏷️ {q['theme']}", fg_color="#DBEAFE", text_color="#1E40AF", corner_radius=6, font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=4)
            q_ts_lbl = f"{format_ts_hms(q['start'])} {self.L('Dinle', 'Listen', 'Anhören')}"
            q_dur = max(0.3, float(q.get("end", 0.0)) - float(q.get("start", 0.0))) if float(q.get("end", 0.0)) > float(q.get("start", 0.0)) else 12.0
            q_btn = ctk.CTkButton(
                hdr, text=f"▶ {q_ts_lbl}", width=115, height=26, fg_color="#0F766E", hover_color="#115E59",
                font=ctk.CTkFont(size=11, weight="bold"),
            )
            q_btn.configure(command=lambda b=q_btn, lbl=q_ts_lbl, ar=q["audio_rel"], st=q["start"], dur=q_dur: self._toggle_audio_slice(b, lbl, ar, st, dur))
            q_btn.pack(side="right")
            ctk.CTkLabel(row, text=q["text"], font=ctk.CTkFont(size=12), text_color="#0F172A", wraplength=1050, justify="left").pack(anchor="w", padx=12, pady=(2, 6))

    # =========================================================================
    # TAB 4: KATILIMCI PROFİLLERİ (KODLU + ÖZEL ALANLAR + ONAM + WORD/EXCEL)
    # =========================================================================
    def _build_tab_profiles(self):
        top = ctk.CTkFrame(self.t_profiles, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E2E8F0")
        top.pack(fill="x", padx=8, pady=6)

        ctk.CTkButton(top, text=self.L("+ Katılımcı Ekle", "+ Add Participant", "+ Teilnehmer"), width=130, height=30, fg_color="#0F766E", command=self._on_add_participant).pack(side="left", padx=8, pady=8)
        ctk.CTkButton(top, text=self.L("+ Alan (Sütun) Ekle", "+ Add Field", "+ Feld hinzufügen"), width=130, height=30, fg_color="#2563EB", command=self._on_add_profile_field).pack(side="left", padx=4, pady=8)
        ctk.CTkButton(top, text=self.L("- Alan Sil", "- Remove Field", "- Feld entfernen"), width=100, height=30, fg_color="#64748B", command=self._on_remove_profile_field).pack(side="left", padx=4, pady=8)

        ctk.CTkButton(
            top, text=self.L("📊 Excel (.xlsx) Çıkar", "📊 Export Excel (.xlsx)", "📊 Excel (.xlsx)"), width=140, height=30, fg_color="#059669",
            font=ctk.CTkFont(size=11, weight="bold"), command=lambda: self._on_export_profiles("xlsx")
        ).pack(side="right", padx=8, pady=8)
        ctk.CTkButton(
            top, text=self.L("📘 Word (.docx) Çıkar", "📘 Export Word (.docx)", "📘 Word (.docx)"), width=140, height=30, fg_color="#1D4ED8",
            font=ctk.CTkFont(size=11, weight="bold"), command=lambda: self._on_export_profiles("docx")
        ).pack(side="right", padx=4, pady=8)
        ctk.CTkButton(
            top, text=self.L("💾 Profilleri Kaydet", "💾 Save Profiles", "💾 Profile speichern"), width=130, height=30, fg_color="#7C3AED",
            font=ctk.CTkFont(size=11, weight="bold"), command=self._save_profiles_from_ui
        ).pack(side="right", padx=4, pady=8)

        self.prof_scroll = ctk.CTkScrollableFrame(self.t_profiles, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E2E8F0")
        self.prof_scroll.pack(fill="both", expand=True, padx=8, pady=4)
        self._prof_entries = {}

    def _consent_choices(self):
        return [
            ("Onam Alındı", self.L("Onam Alındı", "Consent Obtained", "Einwilligung erteilt")),
            ("Sözlü Onam", self.L("Sözlü Onam", "Verbal Consent", "Mündliche Einwilligung")),
            ("Bekliyor", self.L("Bekliyor", "Pending", "Ausstehend")),
            ("Geri Çekildi", self.L("Geri Çekildi", "Withdrawn", "Widerrufen")),
        ]

    def _consent_to_display(self, val: str) -> str:
        v = (val or "").strip()
        for canon, disp in self._consent_choices():
            if v == canon or v == disp:
                return disp
        low = v.lower()
        alias = {
            "consent obtained": "Onam Alındı",
            "einwilligung erteilt": "Onam Alındı",
            "verbal consent": "Sözlü Onam",
            "mündliche einwilligung": "Sözlü Onam",
            "pending": "Bekliyor",
            "ausstehend": "Bekliyor",
            "withdrawn": "Geri Çekildi",
            "widerrufen": "Geri Çekildi",
        }
        canon = alias.get(low, "Onam Alındı")
        return dict(self._consent_choices()).get(canon, disp if False else v or self._consent_choices()[0][1])

    def _consent_to_canonical(self, disp_val: str) -> str:
        v = (disp_val or "").strip()
        for canon, disp in self._consent_choices():
            if v == disp or v == canon:
                return canon
        return v or "Onam Alındı"

    def _profile_field_display(self, fld: str) -> str:
        mapping = {
            "Yaş": ("Yaş", "Age", "Alter"),
            "Cinsiyet": ("Cinsiyet", "Gender", "Geschlecht"),
            "Meslek / Rol": ("Meslek / Rol", "Occupation / Role", "Beruf / Rolle"),
            "Eğitim": ("Eğitim", "Education", "Bildung"),
            "Bölge / Mahalle": ("Bölge / Mahalle", "Region / District", "Region / Stadtteil"),
            "Manuel Profil Notu": ("Manuel Profil Notu", "Manual Profile Note", "Manuelle Profilnotiz"),
        }
        if fld in mapping:
            return self.L(*mapping[fld])
        return fld

    def _refresh_profiles_table(self):
        for w in self.prof_scroll.winfo_children():
            w.destroy()
        self._prof_entries = {}
        fields = self.mgr.data.get("profile_fields", [])
        parts = self.mgr.data.get("participants", {})
        if not parts:
            ctk.CTkLabel(self.prof_scroll, text=self.L("Henüz katılımcı yok. Görüşme eklediğinizde veya '+ Katılımcı Ekle' dediğinizde burada kodlu olarak açılır.", "No participants yet. Add an interview or click '+ Add Participant'.", "Noch keine Teilnehmer vorhanden."), text_color="#64748B").pack(pady=40)
            return

        consent_values = [disp for _, disp in self._consent_choices()]

        hdr = ctk.CTkFrame(self.prof_scroll, fg_color="#F1F5F9")
        hdr.pack(fill="x", padx=6, pady=4)
        ctk.CTkLabel(hdr, text=self.L("Kod", "Code", "Code"), width=70, font=ctk.CTkFont(size=12, weight="bold")).pack(side="left", padx=6, pady=6)
        ctk.CTkLabel(hdr, text=self.L("Onam Durumu", "Consent Status", "Einwilligung"), width=150, font=ctk.CTkFont(size=12, weight="bold")).pack(side="left", padx=6)
        for fld in fields:
            ctk.CTkLabel(hdr, text=self._profile_field_display(fld), width=130, font=ctk.CTkFont(size=12, weight="bold")).pack(side="left", padx=6)
        ctk.CTkLabel(hdr, text="", width=36).pack(side="right", padx=6)

        for code in sorted(parts.keys()):
            p = parts[code]
            row = ctk.CTkFrame(self.prof_scroll, fg_color="#F8FAFC")
            row.pack(fill="x", padx=6, pady=3)
            ctk.CTkLabel(row, text=code, width=70, font=ctk.CTkFont(size=12, weight="bold"), text_color="#5B21B6").pack(side="left", padx=6, pady=6)
            c_var = ctk.StringVar(value=self._consent_to_display(p.get("consent", "Onam Alındı")))
            ctk.CTkOptionMenu(row, variable=c_var, values=consent_values, width=150, height=28).pack(side="left", padx=6)
            fld_map = {}
            for fld in fields:
                e = ctk.CTkEntry(row, width=130, height=28, fg_color="#FFFFFF")
                e.insert(0, str(p.get("fields", {}).get(fld, "")))
                e.pack(side="left", padx=6)
                fld_map[fld] = e
            ctk.CTkButton(
                row,
                text="🗑",
                width=34,
                height=28,
                fg_color="#FEE2E2",
                hover_color="#FECACA",
                text_color="#991B1B",
                font=ctk.CTkFont(size=12, weight="bold"),
                command=lambda c=code: self._on_delete_participant(c),
            ).pack(side="right", padx=6)
            self._prof_entries[code] = (c_var, fld_map)

    def _sync_profiles_to_mgr(self):
        for code, (c_var, fld_map) in self._prof_entries.items():
            if code not in self.mgr.data.get("participants", {}):
                continue
            self.mgr.data["participants"][code]["consent"] = self._consent_to_canonical(c_var.get())
            self.mgr.data["participants"][code]["fields"] = {k: e.get().strip() for k, e in fld_map.items()}

    def _save_profiles_from_ui(self, silent: bool = False):
        for code, (c_var, fld_map) in self._prof_entries.items():
            self.mgr.ensure_participant(code)
            self.mgr.data["participants"][code]["consent"] = self._consent_to_canonical(c_var.get())
            self.mgr.data["participants"][code]["fields"] = {k: e.get().strip() for k, e in fld_map.items()}
        self.mgr.save()
        self._refresh_method_summary()
        if not silent:
            messagebox.showinfo(
                self.L("Kaydedildi", "Saved", "Gespeichert"),
                self.L(
                    "Katılımcı profilleri kaydedildi (yalnızca kodlu, gerçek isim içermez).",
                    "Participant profiles saved (coded only, no real names).",
                    "Teilnehmerprofile gespeichert (nur codiert, keine Klarnamen).",
                ),
            )

    def _on_add_participant(self):
        self._sync_profiles_to_mgr()
        code = self.mgr.next_participant_code()
        self.mgr.ensure_participant(code)
        self.mgr.save()
        self._refresh_profiles_table()
        self._refresh_method_summary()

    def _on_delete_participant(self, code: str):
        linked_ivs = [
            iv.get("id", "")
            for iv in self.mgr.data.get("interviews", [])
            if code in (iv.get("participant_codes") or [])
        ]
        if linked_ivs:
            msg = self.L(
                f"'{code}' katılımcısı şu görüşme(ler)e bağlı: {', '.join(linked_ivs)}.\nYine de katılımcı profilini silmek istiyor musunuz?",
                f"Participant '{code}' is linked to interview(s): {', '.join(linked_ivs)}.\nDelete this participant profile anyway?",
                f"Teilnehmer '{code}' ist mit folgenden Interviews verknüpft: {', '.join(linked_ivs)}.\nProfil trotzdem löschen?",
            )
        else:
            msg = self.L(
                f"'{code}' katılımcı profilini silmek istediğinize emin misiniz?",
                f"Are you sure you want to delete participant '{code}'?",
                f"Möchten Sie das Profil '{code}' wirklich löschen?",
            )
        if not messagebox.askyesno(self.L("Katılımcıyı Sil", "Delete Participant", "Teilnehmer löschen"), msg):
            return
        self._sync_profiles_to_mgr()
        self.mgr.data.get("participants", {}).pop(code, None)
        self.mgr.save()
        self._refresh_profiles_table()
        self._refresh_method_summary()

    def _on_add_profile_field(self):
        dlg = ctk.CTkInputDialog(
            text=self.L("Eklenecek profil alanı adı (örn: Deneyim Yılı):", "New profile field name (e.g. Years of Experience):", "Neuer Feldname (z.B. Berufserfahrung):"),
            title=self.L("Profil Alanı Ekle", "Add Profile Field", "Profilfeld hinzufügen"),
        )
        val = (dlg.get_input() or "").strip()
        if not val:
            return
        fields = self.mgr.data.setdefault("profile_fields", [])
        if any(f.lower() == val.lower() for f in fields):
            messagebox.showinfo(
                self.L("Mevcut Alan", "Field Exists", "Feld vorhanden"),
                self.L(f"'{val}' alanı zaten mevcut.", f"Field '{val}' already exists.", f"Feld '{val}' existiert bereits."),
            )
            return
        self._sync_profiles_to_mgr()
        fields.append(val)
        self.mgr.save()
        self._refresh_profiles_table()

    def _on_remove_profile_field(self):
        fields = self.mgr.data.get("profile_fields", [])
        if not fields:
            return
        dlg = ctk.CTkInputDialog(
            text=self.L(f"Silinecek alan adını yazın ({', '.join(fields)}):", f"Enter field name to remove ({', '.join(fields)}):", f"Zu löschenden Feldnamen eingeben ({', '.join(fields)}):"),
            title=self.L("Alan Sil", "Remove Field", "Feld entfernen"),
        )
        val = (dlg.get_input() or "").strip()
        if not val:
            return
        match = next((f for f in fields if f.lower() == val.lower()), None)
        if not match:
            messagebox.showwarning(
                self.L("Bulunamadı", "Not Found", "Nicht gefunden"),
                self.L(f"'{val}' adında bir alan bulunamadı.", f"No field named '{val}' was found.", f"Kein Feld namens '{val}' gefunden."),
            )
            return
        self._sync_profiles_to_mgr()
        fields.remove(match)
        for p in self.mgr.data.get("participants", {}).values():
            p.get("fields", {}).pop(match, None)
        self.mgr.save()
        self._refresh_profiles_table()

    def _on_export_profiles(self, fmt: str):
        self._save_profiles_from_ui(silent=True)
        docx_p, xlsx_p = self.mgr.export_participant_profiles()
        open_path_crossplatform(xlsx_p if fmt == "xlsx" else docx_p)

    # =========================================================================
    # TAB 5: ARAMA, RAPOR, YÖNTEM ÖZETİ & NVIVO/MAXQDA
    # =========================================================================
    def _build_tab_search_reports(self):
        # Method Summary Box
        ms_box = ctk.CTkFrame(self.t_search, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E2E8F0")
        ms_box.pack(fill="x", padx=8, pady=6)
        self.ms_lbl = ctk.CTkLabel(ms_box, text="", font=ctk.CTkFont(size=12, weight="bold"), text_color="#0F172A", justify="left")
        self.ms_lbl.pack(side="left", padx=14, pady=10)

        ctk.CTkButton(
            ms_box, text="📦 REFI-QDA (.qdpx)", height=32, fg_color="#0F766E",
            font=ctk.CTkFont(size=11, weight="bold"),
            command=lambda: messagebox.showinfo(
                self.L("REFI-QDA Hazır", "REFI-QDA Ready", "REFI-QDA Bereit"),
                self.L(
                    f"NVivo / MAXQDA / ATLAS.ti / AQDA uyumlu paket oluşturuldu:\n{self.mgr.export_refi_qda_qdpx()}",
                    f"REFI-QDA package exported for NVivo / MAXQDA / ATLAS.ti / AQDA:\n{self.mgr.export_refi_qda_qdpx()}",
                    f"REFI-QDA-Paket für NVivo / MAXQDA / ATLAS.ti / AQDA erstellt:\n{self.mgr.export_refi_qda_qdpx()}",
                ),
            ),
        ).pack(side="right", padx=4, pady=8)

        ctk.CTkButton(
            ms_box, text="📊 NVivo / MAXQDA (.txt)", height=32, fg_color="#7C3AED",
            font=ctk.CTkFont(size=11, weight="bold"),
            command=lambda: open_path_crossplatform(self.mgr.export_nvivo_maxqda_project())
        ).pack(side="right", padx=10, pady=8)

        ctk.CTkButton(
            ms_box, text=self.L("📘 Yöntem Özeti (.docx)", "📘 Method Summary (.docx)", "📘 Methodenbericht (.docx)"), height=32, fg_color="#2563EB",
            font=ctk.CTkFont(size=11, weight="bold"),
            command=lambda: open_path_crossplatform(self.mgr.export_method_summary_docx())
        ).pack(side="right", padx=4, pady=8)

        # Search + Custom Report Bar
        sr_bar = ctk.CTkFrame(self.t_search, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E2E8F0")
        sr_bar.pack(fill="x", padx=8, pady=4)
        self.sr_entry = ctk.CTkEntry(sr_bar, width=320, height=32, placeholder_text=self.L("Proje içinde kelime, tema veya not ara...", "Search keyword, theme, or note in project...", "Suchbegriff, Thema oder Notiz..."))
        self.sr_entry.pack(side="left", padx=10, pady=8)
        self.sr_entry.bind("<Return>", lambda _: self._on_search_project())
        ctk.CTkButton(sr_bar, text=self.L("🔍 Ara", "🔍 Search", "🔍 Suchen"), width=80, height=32, fg_color="#0F766E", command=self._on_search_project).pack(side="left", padx=4)

        ctk.CTkButton(sr_bar, text=self.L("📕 Seçili PDF Rapor", "📕 Selected PDF Report", "📕 PDF-Bericht"), height=32, fg_color="#DC2626", font=ctk.CTkFont(size=11, weight="bold"), command=lambda: self._on_export_custom_report("pdf")).pack(side="right", padx=10)
        ctk.CTkButton(sr_bar, text=self.L("📘 Seçili Word Rapor", "📘 Selected Word Report", "📘 Word-Bericht"), height=32, fg_color="#1D4ED8", font=ctk.CTkFont(size=11, weight="bold"), command=lambda: self._on_export_custom_report("docx")).pack(side="right", padx=4)

        self.sr_scroll = ctk.CTkScrollableFrame(self.t_search, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E2E8F0")
        self.sr_scroll.pack(fill="both", expand=True, padx=8, pady=4)
        self._report_quote_vars = []

    def _refresh_method_summary(self):
        st = self.mgr.get_method_summary_stats()
        consent_str = " · ".join(f"{self._consent_to_display(k)}: {v}" for k, v in st["consent_counts"].items()) or "-"
        tot_dur = format_ts_hms(st["total_duration_sec"])
        avg_dur = format_ts_hms(st["avg_duration_sec"])
        self.ms_lbl.configure(
            text=self.L(
                f"📊 Yöntem Özeti: {st['interview_count']} Görüşme ({st['reviewed_count']} Kontrol Edildi) · "
                f"Katılımcı: {st['participant_count']} · Toplam Süre: {tot_dur} "
                f"(Ort: {avg_dur}) · Alıntı: {st['quote_count']}\n"
                f"Onam Durumu: {consent_str}",
                f"📊 Method Summary: {st['interview_count']} Interview(s) ({st['reviewed_count']} Reviewed) · "
                f"Participants: {st['participant_count']} · Total Duration: {tot_dur} "
                f"(Avg: {avg_dur}) · Quotes: {st['quote_count']}\n"
                f"Consent Status: {consent_str}",
                f"📊 Methodenübersicht: {st['interview_count']} Interview(s) ({st['reviewed_count']} Geprüft) · "
                f"Teilnehmende: {st['participant_count']} · Gesamtdauer: {tot_dur} "
                f"(Ø: {avg_dur}) · Zitate: {st['quote_count']}\n"
                f"Einwilligung: {consent_str}",
            )
        )
        # Also populate selectable quotes/notes for custom report when not searching
        if not self.sr_entry.get().strip():
            self._render_report_selector()

    def _render_report_selector(self):
        for w in self.sr_scroll.winfo_children():
            w.destroy()
        self._report_quote_vars = []
        quotes = self.mgr.get_all_quotes()
        ctk.CTkLabel(
            self.sr_scroll,
            text=self.L(
                "Rapor oluşturmak için dahil edilecek Alıntıları seçin (veya yukarıdan proje içi arama yapın):",
                "Select quotes to include in your report (or search within the project above):",
                "Wählen Sie Zitate für den Bericht aus (oder suchen Sie oben im Projekt):",
            ),
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#334155",
        ).pack(anchor="w", padx=10, pady=6)
        if not quotes:
            ctk.CTkLabel(
                self.sr_scroll,
                text=self.L("Henüz işaretlenmiş alıntı yok.", "No marked quotes yet.", "Noch keine markierten Zitate."),
                text_color="#94A3B8",
            ).pack(pady=20)
            return
        for q in quotes:
            v = ctk.BooleanVar(value=True)
            ctk.CTkCheckBox(
                self.sr_scroll,
                text=f"[{q['participant']} · {format_ts_hms(q['start'])} · {q['theme']}] {q['text'][:110]}",
                variable=v,
                font=ctk.CTkFont(size=12),
            ).pack(anchor="w", padx=12, pady=3)
            self._report_quote_vars.append((v, q))

    def _on_search_project(self):
        q = self.sr_entry.get().strip()
        if not q:
            self._render_report_selector()
            return
        for w in self.sr_scroll.winfo_children():
            w.destroy()
        hits = self.mgr.search_project(q)
        if not hits:
            ctk.CTkLabel(
                self.sr_scroll,
                text=self.L(
                    f"'{q}' için eşleşme bulunamadı.",
                    f"No matches found for '{q}'.",
                    f"Keine Treffer für '{q}' gefunden.",
                ),
                text_color="#64748B",
            ).pack(pady=30)
            return
        for h in hits:
            row = ctk.CTkFrame(self.sr_scroll, fg_color="#F8FAFC", corner_radius=8)
            row.pack(fill="x", padx=8, pady=3)
            h_ts_lbl = format_ts_hms(h["start"])
            h_btn = ctk.CTkButton(
                row, text=f"▶ {h_ts_lbl}", width=85, height=26, fg_color="#0F766E", hover_color="#115E59",
            )
            h_btn.configure(command=lambda b=h_btn, lbl=h_ts_lbl, ar=h["audio_rel"], st=h["start"]: self._toggle_audio_slice(b, lbl, ar, st, 12.0))
            h_btn.pack(side="left", padx=8, pady=6)
            ctk.CTkLabel(row, text=f"[{h['participant']} · {h['kind']}] {h['snippet'][:140]}", font=ctk.CTkFont(size=12), anchor="w").pack(side="left", fill="x", expand=True, padx=6)

    def _on_export_custom_report(self, fmt: str):
        sel_q = [q for v, q in self._report_quote_vars if v.get()]
        notes = []
        for iv in self.mgr.data.get("interviews", []):
            if iv.get("general_note", "").strip():
                notes.append({"label": f"{iv['id']} {self.L('Genel Not', 'General Note', 'Allgemeine Notiz')}", "note": iv["general_note"].strip()})
        out_p = self.mgr.export_custom_report(sel_q, notes, title=f"{self.L('FIELD Rapor', 'FIELD Report', 'FIELD Bericht')} — {self.mgr.data.get('project_name')}", fmt=fmt)
        open_path_crossplatform(out_p)

    # =========================================================================
    # TAB 6: ETİK ANAHTAR (PAROLALI KOD–İSİM EŞLEŞTİRME)
    # =========================================================================
    def _build_tab_ethics(self):
        warn = ctk.CTkLabel(
            self.t_ethics,
            text=self.L(
                "🔐 ETİK GÜVENLİK: Katılımcı Kod–İsim eşleştirmesi parolalı ayrı dosyada (_ETHICS_KEY_DO_NOT_SHARE.ilberkey) saklanır ve HİÇBİR Word/Excel/PDF/NVivo çıktısına dahil edilmez.",
                "🔐 ETHICS SECURITY: Participant Code–Name mapping is stored in a separate password-encrypted file (_ETHICS_KEY_DO_NOT_SHARE.ilberkey) and is NEVER included in any Word/Excel/PDF/NVivo export.",
                "🔐 ETHIK-SICHERHEIT: Die Code–Name-Zuordnung wird in einer separaten passwortgeschützten Datei (_ETHICS_KEY_DO_NOT_SHARE.ilberkey) gespeichert und in KEINEM Word/Excel/PDF/NVivo-Export enthalten.",
            ),
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#991B1B",
            wraplength=1050,
            justify="left",
        )
        warn.pack(anchor="w", padx=12, pady=10)

        self.eth_body = ctk.CTkFrame(self.t_ethics, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#FECACA")
        self.eth_body.pack(fill="both", expand=True, padx=10, pady=6)
        self._render_ethics_locked()

    def _render_ethics_locked(self):
        for w in self.eth_body.winfo_children():
            w.destroy()
        exists = os.path.isfile(self.mgr.ethics_file_path)
        msg = (
            self.L(
                "Parolayı girerek Etik Kod–İsim Anahtarının kilidini açın:",
                "Enter your password to unlock the Ethics Code–Name Key:",
                "Passwort eingeben, um den Ethik-Schlüssel zu entsperren:",
            )
            if exists
            else self.L(
                "Bu proje için henüz Etik Anahtar oluşturulmadı. Yeni bir parola belirleyin:",
                "No Ethics Key has been created for this project yet. Set a new password:",
                "Für dieses Projekt wurde noch kein Ethik-Schlüssel erstellt. Neues Passwort festlegen:",
            )
        )
        ctk.CTkLabel(self.eth_body, text=msg, font=ctk.CTkFont(size=13, weight="bold")).pack(pady=(50, 12))
        pw_e = ctk.CTkEntry(self.eth_body, show="*", width=260, height=36, placeholder_text=self.L("Parola...", "Password...", "Passwort..."))
        pw_e.pack(pady=6)

        def _unlock():
            pw = pw_e.get()
            if len(pw) < 4:
                messagebox.showwarning(
                    self.L("Zayıf Parola", "Weak Password", "Schwaches Passwort"),
                    self.L("Lütfen en az 4 karakterli bir parola girin.", "Please enter a password of at least 4 characters.", "Bitte geben Sie ein Passwort mit mindestens 4 Zeichen ein."),
                )
                return
            if exists:
                try:
                    self._unlocked_ethics = load_encrypted_ethics_key(self.mgr.ethics_file_path, pw)
                    self._ethics_pw = pw
                    self._render_ethics_unlocked()
                except Exception as ex:
                    messagebox.showerror(self.L("Erişim Reddedildi", "Access Denied", "Zugriff verweigert"), str(ex))
            else:
                self._unlocked_ethics = {c: "" for c in sorted(self.mgr.data.get("participants", {}).keys())}
                self._ethics_pw = pw
                save_encrypted_ethics_key(self.mgr.ethics_file_path, pw, self._unlocked_ethics)
                self._render_ethics_unlocked()

        ctk.CTkButton(
            self.eth_body,
            text=self.L("🔓 Kilidi Aç / Oluştur", "🔓 Unlock / Create Key", "🔓 Entsperren / Erstellen"),
            width=180,
            height=36,
            fg_color="#DC2626",
            command=_unlock,
        ).pack(pady=12)

    def _render_ethics_unlocked(self):
        for w in self.eth_body.winfo_children():
            w.destroy()
        top = ctk.CTkFrame(self.eth_body, fg_color="transparent")
        top.pack(fill="x", padx=12, pady=8)
        ctk.CTkLabel(
            top,
            text=self.L("🔓 Etik Kod–İsim Eşleştirme Tablosu (Şifreli)", "🔓 Ethics Code–Name Mapping Table (Encrypted)", "🔓 Ethik-Zuordnungstabelle (Verschlüsselt)"),
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color="#065F46",
        ).pack(side="left")

        eth_entries = {}
        def _save_eth():
            payload = {c: e.get().strip() for c, e in eth_entries.items()}
            save_encrypted_ethics_key(self.mgr.ethics_file_path, self._ethics_pw, payload)
            self._unlocked_ethics = payload
            messagebox.showinfo(
                self.L("Şifrelendi", "Encrypted", "Verschlüsselt"),
                self.L("Kod–isim eşleştirmesi parola ile şifrelenerek kaydedildi.", "Code–name mapping saved and encrypted with password.", "Code–Name-Zuordnung passwortgeschützt gespeichert."),
            )

        def _lock_eth():
            self._unlocked_ethics = None
            self._ethics_pw = None
            self._render_ethics_locked()

        ctk.CTkButton(top, text=self.L("🔒 Kilitle", "🔒 Lock", "🔒 Sperren"), width=90, height=30, fg_color="#64748B", command=_lock_eth).pack(side="right", padx=6)
        ctk.CTkButton(top, text=self.L("💾 Şifreli Kaydet", "💾 Save Encrypted", "💾 Verschlüsselt speichern"), width=130, height=30, fg_color="#059669", command=_save_eth).pack(side="right", padx=6)

        sc = ctk.CTkScrollableFrame(self.eth_body, fg_color="#F8FAFC")
        sc.pack(fill="both", expand=True, padx=12, pady=8)
        all_codes = sorted(set(self.mgr.data.get("participants", {}).keys()) | set((self._unlocked_ethics or {}).keys()))
        if not all_codes:
            ctk.CTkLabel(sc, text=self.L("Henüz katılımcı kodu yok.", "No participant codes yet.", "Noch keine Teilnehmercodes."), text_color="#64748B").pack(pady=30)
            return
        for c in all_codes:
            r = ctk.CTkFrame(sc, fg_color="#FFFFFF")
            r.pack(fill="x", pady=3, padx=6)
            ctk.CTkLabel(r, text=c, width=80, font=ctk.CTkFont(size=12, weight="bold"), text_color="#5B21B6").pack(side="left", padx=10, pady=6)
            e = ctk.CTkEntry(
                r,
                width=320,
                height=30,
                placeholder_text=self.L("Gerçek Ad Soyad (yalnızca şifreli anahtarda kalır)", "Real Full Name (stays only in encrypted key)", "Klarname (bleibt nur im verschlüsselten Schlüssel)"),
            )
            e.insert(0, (self._unlocked_ethics or {}).get(c, ""))
            e.pack(side="left", padx=8, pady=6)
            eth_entries[c] = e

    # ---- Portable Export ----
    def _on_export_zip(self):
        dest = filedialog.asksaveasfilename(
            title=self.L("Taşınabilir FIELD Proje Paketi Kaydet", "Save Portable FIELD Project Package", "Portables FIELD-Projektpaket speichern"),
            defaultextension=".zip",
            initialfile=f"{self.mgr.data.get('project_name')}_FIELD_Proje.zip",
            filetypes=[(self.L("ZIP Arşivi", "ZIP Archive", "ZIP-Archiv"), "*.zip")],
        )
        if dest:
            self.mgr.export_portable_zip(dest)
            messagebox.showinfo(
                self.L("Hazır", "Ready", "Bereit"),
                self.L(
                    f"Proje tüm ses kayıtları, deşifreler, notlar ve şifreli etik anahtarıyla paketlendi:\n{dest}",
                    f"Project packaged with all audio recordings, transcripts, notes, and encrypted ethics key:\n{dest}",
                    f"Projekt inklusive Audioaufnahmen, Transkripten, Notizen und verschlüsseltem Ethik-Schlüssel gepackt:\n{dest}",
                ),
            )

    # =========================================================================
    # TAB 7: AI NİTEL ANALİZ (AQDA MOTORU — %100 OFFLINE)
    # =========================================================================
    def _build_tab_aqda(self):
        for w in self.t_aqda.winfo_children():
            w.destroy()
        top_bar = ctk.CTkFrame(self.t_aqda, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E2E8F0")
        top_bar.pack(fill="x", padx=8, pady=6)

        hdr_row = ctk.CTkFrame(top_bar, fg_color="transparent")
        hdr_row.pack(fill="x", padx=14, pady=(10, 4))

        ctk.CTkLabel(
            hdr_row,
            text=self.L(
                "🧠 AQDA Nitel Analiz Motoru (%100 Offline)",
                "🧠 AQDA Qualitative Analysis Engine (100% Offline)",
                "🧠 AQDA Qualitative Analyse-Engine (100% Offline)",
            ),
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#1E3A8A",
        ).pack(side="left")

        self.aqda_mode_badge = ctk.CTkLabel(
            hdr_row,
            text="",
            fg_color="#EEF2FF",
            text_color="#3730A3",
            corner_radius=8,
            padx=10,
            pady=3,
            font=ctk.CTkFont(size=11, weight="bold"),
        )
        self.aqda_mode_badge.pack(side="right")

        self._aqda_ic_var = ctk.BooleanVar(value=bool(self.mgr.data.get("intercoder_enabled", False)))

        def _on_toggle_intercoder():
            self.mgr.data["intercoder_enabled"] = bool(self._aqda_ic_var.get())
            self.mgr.save()
            ws = getattr(self, "_aqda_inductive_ws", None)
            if ws is not None and ws.winfo_exists():
                if not self._aqda_ic_var.get() and ws._active_subtab == "intercoder":
                    ws._active_subtab = "workshop"
                ws._build_ui()
                ws._switch_subtab(ws._active_subtab)

        self.aqda_intercoder_chk = ctk.CTkCheckBox(
            hdr_row,
            text=self.L("🤝 Kodlayıcı Uyumu", "🤝 Intercoder Agreement", "🤝 Codierer-Übereinstimmung"),
            variable=self._aqda_ic_var,
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color="#92400E",
            command=_on_toggle_intercoder,
        )

        # Defined Main Themes Framework row (used in Descriptive mode for out-of-framework & unused checks)
        self.aqda_fw_row = ctk.CTkFrame(top_bar, fg_color="#F8FAFC", corner_radius=8)
        ctk.CTkLabel(
            self.aqda_fw_row,
            text=self.L("Tanımlı Ana Temalar (virgülle):", "Defined Main Themes (comma-sep):", "Definierte Hauptthemen (Komma):"),
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color="#334155",
        ).pack(side="left", padx=(10, 6), pady=5)
        self.aqda_fw_entry = ctk.CTkEntry(
            self.aqda_fw_row,
            height=26,
            placeholder_text=self.L("ör: Ekonomik, Yapısal, Sosyal, Kültürel", "e.g. Economic, Structural, Social, Cultural", "z.B. Wirtschaft, Struktur, Sozial"),
            fg_color="#FFFFFF",
            font=ctk.CTkFont(size=11),
        )
        self.aqda_fw_entry.pack(side="left", fill="x", expand=True, padx=(0, 6), pady=5)
        ctk.CTkButton(
            self.aqda_fw_row,
            text=self.L("Çerçeveyi Kaydet", "Save Framework", "Rahmen speichern"),
            width=120,
            height=26,
            fg_color="#475569",
            hover_color="#334155",
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._save_defined_main_themes,
        ).pack(side="right", padx=(0, 10), pady=5)

        self.aqda_btn_row = ctk.CTkFrame(top_bar, fg_color="transparent")
        self.aqda_btn_row.pack(fill="x", padx=12, pady=(2, 10))

        self._aqda_btns = []
        self._aqda_active_view = "summary"

        self.aqda_status = ctk.CTkLabel(
            self.t_aqda,
            text="",
            font=ctk.CTkFont(size=12),
            text_color="#475569",
        )
        self.aqda_status.pack(anchor="w", padx=12, pady=(2, 4))

        # Flexible stage: switches between rich interactive panels and text output
        self.aqda_stage = ctk.CTkFrame(self.t_aqda, fg_color="transparent")
        self.aqda_stage.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        self.aqda_output = ctk.CTkTextbox(self.aqda_stage, font=ctk.CTkFont(family="Segoe UI", size=12), fg_color="#FFFFFF", border_width=1, border_color="#CBD5E1")
        self.aqda_rich_frame = ctk.CTkFrame(self.aqda_stage, fg_color="#FFFFFF", corner_radius=10, border_width=1, border_color="#CBD5E1")

    def _save_defined_main_themes(self):
        raw = self.aqda_fw_entry.get().strip()
        themes = [t.strip() for t in raw.split(",") if t.strip()]
        self.mgr.data["defined_main_themes"] = themes
        self.mgr.save()
        self._refresh_aqda_view()

    def _show_aqda_text_stage(self, text_val: str):
        self.aqda_rich_frame.pack_forget()
        self.aqda_output.pack(fill="both", expand=True)
        self.aqda_output.delete("1.0", "end")
        self.aqda_output.insert("1.0", text_val)

    def _show_aqda_rich_stage(self):
        self.aqda_output.pack_forget()
        for w in self.aqda_rich_frame.winfo_children():
            w.destroy()
        self.aqda_rich_frame.pack(fill="both", expand=True)

    def _refresh_aqda_view(self):
        if "aqda" not in self._built_tabs and not hasattr(self, "aqda_mode_badge"):
            return
        mode = self.get_analysis_mode()
        for w in self.aqda_btn_row.winfo_children():
            w.destroy()
        self._aqda_btns = []

        if mode == "descriptive":
            if hasattr(self, "aqda_intercoder_chk"):
                self.aqda_intercoder_chk.pack_forget()
            self.aqda_fw_row.pack(fill="x", padx=12, pady=(2, 4))
            self.aqda_btn_row.pack(fill="x", padx=12, pady=(2, 10))
            self.aqda_status.pack(anchor="w", padx=12, pady=(2, 4), before=self.aqda_stage)
            self.aqda_fw_entry.delete(0, "end")
            cur_fw = ", ".join(self.mgr.data.get("defined_main_themes", []) or [])
            if cur_fw:
                self.aqda_fw_entry.insert(0, cur_fw)

            self.aqda_mode_badge.configure(
                text=self.L("📊 Mod: Betimsel Analiz (Tümdengelim)", "📊 Mode: Descriptive Analysis (Deductive)", "📊 Modus: Deskriptive Analyse (Deduktiv)"),
                fg_color="#EEF2FF",
                text_color="#3730A3",
            )
            desc_actions = [
                (self.L("1- Descriptive Summary", "1- Descriptive Summary", "1- Deskriptive Übersicht"), "#0284C7", self._show_descriptive_summary),
                (self.L("2- Consistency Audit", "2- Consistency Audit", "2- Konsistenzprüfung"), "#D97706", self._show_descriptive_consistency_audit),
                (self.L("3- Theme Hierarchy", "3- Theme Hierarchy", "3- Themen-Hierarchie"), "#7C3AED", self._show_descriptive_hierarchy),
                (self.L("4- Alt Tema Matrisi", "4- Subtheme Matrix", "4- Unterthemen-Matrix"), "#0F766E", self._show_descriptive_matrix),
                (self.L("5- Bulgular İskeleti", "5- Findings Skeleton", "5- Ergebnisstruktur"), "#2563EB", self._show_descriptive_findings_skeleton),
            ]
            for txt, col, cmd in desc_actions:
                b = ctk.CTkButton(self.aqda_btn_row, text=txt, height=34, fg_color=col, font=ctk.CTkFont(size=11, weight="bold"), command=cmd)
                b.pack(side="left", padx=3)
                self._aqda_btns.append(b)

            ctk.CTkButton(
                self.aqda_btn_row,
                text="📦 REFI-QDA (.qdpx)",
                height=34,
                fg_color="#0F766E",
                font=ctk.CTkFont(size=11, weight="bold"),
                command=lambda: messagebox.showinfo(
                    self.L("REFI-QDA Hazır", "REFI-QDA Ready", "REFI-QDA Bereit"),
                    self.L(
                        f"NVivo / MAXQDA / ATLAS.ti / AQDA uyumlu paket oluşturuldu:\n{self.mgr.export_refi_qda_qdpx()}",
                        f"REFI-QDA package exported for NVivo / MAXQDA / ATLAS.ti / AQDA:\n{self.mgr.export_refi_qda_qdpx()}",
                        f"REFI-QDA-Paket für NVivo / MAXQDA / ATLAS.ti / AQDA erstellt:\n{self.mgr.export_refi_qda_qdpx()}",
                    ),
                ),
            ).pack(side="right", padx=3)

            ctk.CTkButton(
                self.aqda_btn_row,
                text="📗 Excel (.xlsx)",
                height=34,
                fg_color="#059669",
                font=ctk.CTkFont(size=11, weight="bold"),
                command=self._export_descriptive_excel,
            ).pack(side="right", padx=3)

            ctk.CTkButton(
                self.aqda_btn_row,
                text=self.L("📘 Word (.docx)", "📘 Word (.docx)", "📘 Word (.docx)"),
                height=34,
                fg_color="#1D4ED8",
                font=ctk.CTkFont(size=11, weight="bold"),
                command=self._export_aqda_docx,
            ).pack(side="right", padx=3)

            self._show_descriptive_summary()
        else:
            self.aqda_fw_row.pack_forget()
            self.aqda_btn_row.pack_forget()
            self.aqda_status.pack_forget()
            pal_aq = self._theme_pal()
            self._aqda_ic_var.set(bool(self.mgr.data.get("intercoder_enabled", False)))
            self.aqda_intercoder_chk.configure(
                text_color=pal_aq["card_title"] if pal_aq["is_dark"] else "#92400E",
                fg_color=pal_aq["btn_bg"],
                hover_color=pal_aq["btn_hov"],
                border_color=pal_aq["card_border"] if pal_aq["is_dark"] else "#92400E",
            )
            self.aqda_intercoder_chk.pack(side="right", padx=(0, 10))
            self.aqda_mode_badge.configure(
                text=self.L("📊 Mod: İçeriksel Analiz (Tümevarım)", "📊 Mode: Content Analysis (Inductive)", "📊 Modus: Inhaltsanalyse (Induktiv)"),
                fg_color=pal_aq["canvas_bg"] if pal_aq["is_dark"] else "#F3E8FF",
                text_color=pal_aq["card_title"] if pal_aq["is_dark"] else "#6B21A8",
            )
            self._show_aqda_rich_stage()
            from ilber_field_inductive import InductiveAQDAWorkspace
            focus_cid = getattr(self, "_workshop_focus_code_id", None)
            self._workshop_focus_code_id = None
            ws = InductiveAQDAWorkspace(self.aqda_rich_frame, self, focus_code_id=focus_cid)
            self._aqda_inductive_ws = ws
            ws.pack(fill="both", expand=True)
        self._apply_pal_recursive(self.t_aqda)

    @staticmethod
    def _parse_descriptive_theme(raw_theme: str):
        """Split 'Ana tema - Alt tema' (left = main theme, right = subtheme)."""
        txt = str(raw_theme or "").strip()
        if not txt:
            return "", ""
        for sep in (" - ", " – ", " — ", "-"):
            if sep in txt:
                left, right = txt.split(sep, 1)
                return left.strip(), right.strip()
        return txt, ""

    # ---- Descriptive Analysis Shared Data Collector ----
    def _format_participant_profile_short(self, p_code: str) -> str:
        p_info = self.mgr.data.get("participants", {}).get(p_code, {})
        flds = p_info.get("fields", {})
        parts = [p_code]
        for k in ("Yaş", "Cinsiyet", "Eğitim", "Meslek / Rol", "Bölge / Mahalle"):
            v = str(flds.get(k, "") or "").strip()
            if v:
                parts.append(f"{v} yaş" if k == "Yaş" and v.isdigit() else v)
        return " · ".join(parts)

    def _summarize_group_profiles(self, p_codes: set) -> str:
        if not p_codes:
            return "-"
        participants = self.mgr.data.get("participants", {})
        genders = {}
        edus = {}
        ages = []
        jobs = {}
        for pc in sorted(p_codes):
            flds = participants.get(pc, {}).get("fields", {})
            g = str(flds.get("Cinsiyet", "") or "").strip()
            if g:
                genders[g] = genders.get(g, 0) + 1
            e = str(flds.get("Eğitim", "") or "").strip()
            if e:
                edus[e] = edus.get(e, 0) + 1
            j = str(flds.get("Meslek / Rol", "") or "").strip()
            if j:
                jobs[j] = jobs.get(j, 0) + 1
            a = str(flds.get("Yaş", "") or "").strip()
            m_a = re.search(r"\d+", a)
            if m_a:
                ages.append(int(m_a.group(0)))
        bits = []
        if genders:
            bits.append(", ".join(f"{cnt} {k}" for k, cnt in genders.items()))
        if edus:
            top_e = max(edus.items(), key=lambda kv: kv[1])[0]
            bits.append(f"çoğunluk {top_e}")
        if jobs:
            top_j = ", ".join(k for k, _ in sorted(jobs.items(), key=lambda kv: -kv[1])[:2])
            bits.append(top_j)
        if ages:
            bits.append(f"{min(ages)}-{max(ages)} yaş" if min(ages) != max(ages) else f"{ages[0]} yaş")
        return " · ".join(bits) if bits else self.L("Profil bilgisi girilmedi", "No profile details", "Keine Profildaten")

    def _collect_descriptive_dataset(self) -> dict:
        import difflib
        interviews = self.mgr.data.get("interviews", [])
        all_p = set(self.mgr.data.get("participants", {}).keys())
        for iv in interviews:
            for pc in iv.get("participant_codes", []):
                if pc:
                    all_p.add(pc)
        all_participants = sorted(all_p)
        total_p = len(all_participants)

        defined_fw = [t.strip() for t in (self.mgr.data.get("defined_main_themes") or []) if t.strip()]
        main_tree = {}  # {main_t: {sub_t: [item_dict, ...]}}
        untagged_quotes = []
        unquoted_tagged = []
        missing_subtheme_tags = []
        coded_participants = set()

        for iv in interviews:
            iv_id = iv.get("id", "")
            iv_codes = [c for c in iv.get("participant_codes", []) if c] or [iv_id]
            primary_p = iv_codes[0]
            for s_idx, s in enumerate(self.mgr.load_interview_transcript(iv)):
                th = str(s.get("quote_theme", "") or "").strip()
                is_q = bool(s.get("is_quote", False))
                ts = format_ts_hms(float(s.get("start") or 0.0))
                spk = str(s.get("speaker", "") or primary_p).strip()
                txt = str(s.get("text", "")).strip()
                note = str(s.get("note", "")).strip()

                if is_q and not th:
                    untagged_quotes.append((iv_id, primary_p, ts, txt))
                if th and not is_q:
                    unquoted_tagged.append((iv_id, primary_p, ts, th, txt))

                if not is_q and not th:
                    continue

                coded_participants.add(primary_p)
                main_t, sub_t = self._parse_descriptive_theme(th)
                if th and not sub_t:
                    missing_subtheme_tags.append((iv_id, primary_p, ts, th, txt))
                main_k = main_t or self.L("Genel / Temasız", "General / Unthemed", "Allgemein / Ohne Thema")
                sub_k = sub_t or self.L("Genel / Alt Temasız", "General / No Subtheme", "Allgemein / Ohne Unterthema")
                main_tree.setdefault(main_k, {}).setdefault(sub_k, []).append({
                    "iv_id": iv_id,
                    "seg_idx": s_idx,
                    "p_codes": iv_codes,
                    "primary_p": primary_p,
                    "ts": ts,
                    "speaker": spk,
                    "text": txt,
                    "note": note,
                    "is_quote": is_q,
                    "raw_theme": th,
                    "profile_short": self._format_participant_profile_short(primary_p),
                })

        # Ensure defined main themes appear even if 0 blocks
        for fw_m in defined_fw:
            main_tree.setdefault(fw_m, {})

        # Detect spelling variants among subthemes and main themes (tightened threshold)
        def _norm_st(val: str) -> str:
            t = val.lower().strip()
            for a, b in (("ı", "i"), ("ğ", "g"), ("ü", "u"), ("ş", "s"), ("ö", "o"), ("ç", "c")):
                t = t.replace(a, b)
            return re.sub(r"[\s\-_]+", "", t)

        def _is_spelling_variant(a_raw: str, b_raw: str) -> bool:
            if a_raw.strip().lower() == b_raw.strip().lower():
                return False
            na, nb = _norm_st(a_raw), _norm_st(b_raw)
            if not na or not nb:
                return False
            if na == nb:
                return True
            if min(len(na), len(nb)) < 5:
                return False
            return difflib.SequenceMatcher(None, na, nb).ratio() >= 0.90

        # 1a) Main theme spelling variants
        all_mains = [
            (mk, sum(len(v) for v in smap.values()))
            for mk, smap in main_tree.items()
            if not mk.startswith(("Genel /", "General /", "Allgemein /"))
        ]
        main_variant_groups = []
        used_m_idx = set()
        for i in range(len(all_mains)):
            if i in used_m_idx:
                continue
            m1, c1 = all_mains[i]
            grp = [(m1, c1)]
            for j in range(i + 1, len(all_mains)):
                if j in used_m_idx:
                    continue
                m2, c2 = all_mains[j]
                if _is_spelling_variant(m1, m2):
                    grp.append((m2, c2))
                    used_m_idx.add(j)
            if len(grp) > 1:
                used_m_idx.add(i)
                main_variant_groups.append(grp)

        # 1b) Subtheme spelling variants & identical subthemes across different main themes
        all_sub_pairs = []
        for mk, smap in main_tree.items():
            for sk in smap.keys():
                if not sk.startswith(("Genel /", "General /", "Allgemein /")):
                    all_sub_pairs.append((mk, sk, len(smap[sk])))

        # Identical subtheme names across different main themes (separate warning, NOT spelling variant)
        by_sub_low = {}
        for mk, sk, cnt in all_sub_pairs:
            by_sub_low.setdefault(sk.strip().lower(), []).append((mk, sk, cnt))
        duplicate_subthemes = []
        for _, entries in by_sub_low.items():
            distinct_mains = {m for m, _, _ in entries}
            if len(distinct_mains) > 1:
                duplicate_subthemes.append(entries)

        variant_groups = []
        used_idx = set()
        for i in range(len(all_sub_pairs)):
            if i in used_idx:
                continue
            m1, s1, c1 = all_sub_pairs[i]
            grp = [(m1, s1, c1)]
            for j in range(i + 1, len(all_sub_pairs)):
                if j in used_idx:
                    continue
                m2, s2, c2 = all_sub_pairs[j]
                if _is_spelling_variant(s1, s2):
                    grp.append((m2, s2, c2))
                    used_idx.add(j)
            if len(grp) > 1:
                used_idx.add(i)
                variant_groups.append(grp)

        return {
            "all_participants": all_participants,
            "coded_participants": sorted(coded_participants),
            "total_p": total_p,
            "defined_fw": defined_fw,
            "main_tree": main_tree,
            "untagged_quotes": untagged_quotes,
            "unquoted_tagged": unquoted_tagged,
            "missing_subtheme_tags": missing_subtheme_tags,
            "main_variant_groups": main_variant_groups,
            "variant_groups": variant_groups,
            "duplicate_subthemes": duplicate_subthemes,
        }

    # ---- 1. Descriptive Summary (Table + Trend/Opposing Overview) ----
    def _show_descriptive_summary(self):
        if not self._confirm_interrupt_aqda():
            return
        self._aqda_active_view = "summary"
        ds = self._collect_descriptive_dataset()
        self._show_aqda_rich_stage()

        total_p = ds["total_p"]
        coded_p_cnt = len(ds["coded_participants"])
        active_mains = sum(
            1 for mk, sm in ds["main_tree"].items()
            if not mk.startswith(("Genel /", "General /", "Allgemein /")) and sum(len(v) for v in sm.values()) > 0
        )
        rows = []
        for main_k, sub_map in ds["main_tree"].items():
            for sub_k, items in sub_map.items():
                p_set = sorted({it["primary_p"] for it in items})
                rows.append((main_k, sub_k, len(p_set), len(items), ", ".join(p_set)))
        # Sort first by participant count (desc), then by block/quote count (desc)
        rows.sort(key=lambda r: (-r[2], -r[3], r[0].lower(), r[1].lower()))

        total_quotes = sum(r[3] for r in rows)
        sum_bar = ctk.CTkFrame(self.aqda_rich_frame, fg_color="#F1F5F9", corner_radius=8, border_width=1, border_color="#CBD5E1")
        sum_bar.pack(fill="x", padx=10, pady=(10, 4))
        sum_txt = self.L(
            f"📌 Özet: Kodlanan Katılımcı: {coded_p_cnt}/{total_p}  ·  Ana Tema: {active_mains}  ·  Alt Tema: {len(rows)}  ·  Toplam Alıntı: {total_quotes}",
            f"📌 Summary: Coded Participants: {coded_p_cnt}/{total_p}  ·  Main Themes: {active_mains}  ·  Subthemes: {len(rows)}  ·  Total Quotes: {total_quotes}",
            f"📌 Übersicht: Codierte Teilnehmer: {coded_p_cnt}/{total_p}  ·  Hauptthemen: {active_mains}  ·  Unterthemen: {len(rows)}  ·  Gesamtzitate: {total_quotes}",
        )
        ctk.CTkLabel(sum_bar, text=sum_txt, font=ctk.CTkFont(size=12, weight="bold"), text_color="#0F172A").pack(anchor="w", padx=12, pady=7)

        hdr_card = ctk.CTkFrame(self.aqda_rich_frame, fg_color="#EFF6FF", corner_radius=8)
        hdr_card.pack(fill="x", padx=10, pady=(2, 6))
        if rows:
            top_row = rows[0]
            min_rows = [r for r in rows if r[2] == 1]
            trend_msg = self.L(
                f"Genel Eğilim: En güçlü alt tema '{top_row[0]} - {top_row[1]}' ({top_row[2]}/{total_p} katılımcı, {top_row[3]} alıntı)  |  "
                f"Tek katılımcılı alt tema sayısı: {len(min_rows)}",
                f"General Trend: Top subtheme '{top_row[0]} - {top_row[1]}' ({top_row[2]}/{total_p} participants, {top_row[3]} quotes)  |  "
                f"Single-participant subthemes: {len(min_rows)}",
                f"Gesamttrend: Stärkstes Unterthema '{top_row[0]} - {top_row[1]}' ({top_row[2]}/{total_p}, {top_row[3]} Zitate)  |  "
                f"Einzel-Teilnehmer-Unterthemen: {len(min_rows)}",
            )
        else:
            trend_msg = self.L(
                "Henüz Betimsel Analiz etiketi yok. 2. Sekmede Tema kutusuna 'Ana tema - Alt tema' yazıp '⭐ Alıntı' işaretleyin.",
                "No descriptive tags yet. In Tab 2, enter 'Main theme - Subtheme' and check '⭐ Quote'.",
                "Noch keine deskriptiven Tags. In Tab 2 'Hauptthema - Unterthema' eingeben und '⭐ Zitat' markieren.",
            )
        ctk.CTkLabel(hdr_card, text=trend_msg, font=ctk.CTkFont(size=12, weight="bold"), text_color="#1E3A8A", wraplength=1050, justify="left").pack(anchor="w", padx=12, pady=8)

        scroll = ctk.CTkScrollableFrame(self.aqda_rich_frame, fg_color="#FFFFFF")
        scroll.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        # Table header
        th_row = ctk.CTkFrame(scroll, fg_color="#0F172A", corner_radius=6)
        th_row.pack(fill="x", pady=(2, 4))
        col_specs = [
            (self.L("Ana tema", "Main theme", "Hauptthema"), 170),
            (self.L("Alt tema", "Subtheme", "Unterthema"), 220),
            (self.L(f"Katılımcı (n / {total_p})", f"Participants (n / {total_p})", f"Teilnehmer (n / {total_p})"), 140),
            (self.L("Alıntı", "Quotes", "Zitate"), 75),
            (self.L("Katılımcı kodları", "Participant codes", "Teilnehmercodes"), 340),
        ]
        for cname, cw in col_specs:
            ctk.CTkLabel(th_row, text=cname, width=cw, anchor="w", font=ctk.CTkFont(size=12, weight="bold"), text_color="#FFFFFF").pack(side="left", padx=8, pady=7)

        last_main = None
        for idx, (mk, sk, p_cnt, q_cnt, p_codes_s) in enumerate(rows):
            bg = "#F8FAFC" if idx % 2 == 0 else "#FFFFFF"
            r_fr = ctk.CTkFrame(scroll, fg_color=bg, corner_radius=4, border_width=1, border_color="#E2E8F0")
            r_fr.pack(fill="x", pady=1)
            m_disp = mk if mk != last_main else ""
            last_main = mk
            ctk.CTkLabel(r_fr, text=m_disp, width=170, anchor="w", font=ctk.CTkFont(size=12, weight="bold"), text_color="#0F172A").pack(side="left", padx=8, pady=6)
            ctk.CTkLabel(r_fr, text=sk, width=220, anchor="w", font=ctk.CTkFont(size=12), text_color="#1E293B").pack(side="left", padx=8, pady=6)
            ctk.CTkLabel(r_fr, text=f"{p_cnt} / {total_p}", width=140, anchor="w", font=ctk.CTkFont(size=12, weight="bold"), text_color="#1D4ED8").pack(side="left", padx=8, pady=6)
            ctk.CTkLabel(r_fr, text=str(q_cnt), width=75, anchor="w", font=ctk.CTkFont(size=12, weight="bold"), text_color="#0F766E").pack(side="left", padx=8, pady=6)
            ctk.CTkLabel(r_fr, text=p_codes_s, width=340, anchor="w", font=ctk.CTkFont(size=11), text_color="#475569", wraplength=330, justify="left").pack(side="left", padx=8, pady=6)

        self.aqda_status.configure(
            text=self.L(
                f"1- Descriptive Summary: {len(rows)} alt tema, {sum(r[3] for r in rows)} alıntı listeleniyor.",
                f"1- Descriptive Summary: Showing {len(rows)} subthemes, {sum(r[3] for r in rows)} quotes.",
                f"1- Deskriptive Übersicht: {len(rows)} Unterthemen, {sum(r[3] for r in rows)} Zitate.",
            )
        )

    # ---- 2. Consistency Audit (Spelling, Out-of-Framework, Missing, Distribution) ----
    def _show_descriptive_consistency_audit(self):
        if not self._confirm_interrupt_aqda():
            return
        self._aqda_active_view = "consistency"
        ds = self._collect_descriptive_dataset()
        self._show_aqda_rich_stage()

        scroll = ctk.CTkScrollableFrame(self.aqda_rich_frame, fg_color="#FFFFFF")
        scroll.pack(fill="both", expand=True, padx=10, pady=10)

        # Precompute counts for all 4 sections
        main_vars = ds["main_variant_groups"]
        sub_vars = ds["variant_groups"]
        dup_subs = ds["duplicate_subthemes"]
        s1_issues = len(main_vars) + len(sub_vars) + len(dup_subs)

        fw_low = {f.lower() for f in ds["defined_fw"]}
        out_fw = [mk for mk in ds["main_tree"].keys() if mk.lower() not in fw_low and not mk.startswith(("Genel /", "General /", "Allgemein /"))] if fw_low else []
        s2_issues = len(out_fw)

        n_uq = len(ds["unquoted_tagged"])
        n_ut = len(ds["untagged_quotes"])
        n_ms = len(ds["missing_subtheme_tags"])
        s3_issues = n_uq + n_ut

        coded_ps = ds["coded_participants"]
        unused_mains = [
            mk for mk, sm in ds["main_tree"].items()
            if not mk.startswith(("Genel /", "General /", "Allgemein /")) and sum(len(v) for v in sm.values()) == 0
        ]
        single_p_subs = []
        if len(coded_ps) > 1:
            for mk, sm in ds["main_tree"].items():
                if mk.startswith(("Genel /", "General /", "Allgemein /")):
                    continue
                for sk, items in sm.items():
                    if sk.startswith(("Genel /", "General /", "Allgemein /")):
                        continue
                    pset = {it["primary_p"] for it in items}
                    if len(pset) == 1:
                        single_p_subs.append((mk, sk, next(iter(pset)), len(items)))
        s4_issues = len(unused_mains) + len(single_p_subs)
        total_issues = s1_issues + s2_issues + s3_issues + s4_issues

        # Top-level General Summary bar
        top_sum_fr = ctk.CTkFrame(scroll, fg_color="#F1F5F9", corner_radius=8, border_width=1, border_color="#CBD5E1")
        top_sum_fr.pack(fill="x", pady=(0, 6))
        top_sum_txt = self.L(
            f"📌 Genel Özet: Toplam {total_issues} Sorun  ·  1. Yazım/Çapraz: {s1_issues}  ·  2. Çerçeve Dışı: {s2_issues}  ·  3. Eksik: {s3_issues} (Bilgi: {n_ms})  ·  4. Dağılım: {s4_issues}",
            f"📌 General Summary: {total_issues} Total Issue(s)  ·  1. Spelling/Cross: {s1_issues}  ·  2. Out-of-Framework: {s2_issues}  ·  3. Missing: {s3_issues} (Info: {n_ms})  ·  4. Distribution: {s4_issues}",
            f"📌 Gesamtübersicht: {total_issues} Problem(e)  ·  1. Schreib/Querverweis: {s1_issues}  ·  2. Rahmen: {s2_issues}  ·  3. Fehlend: {s3_issues} (Info: {n_ms})  ·  4. Verteilung: {s4_issues}",
        )
        ctk.CTkLabel(top_sum_fr, text=top_sum_txt, font=ctk.CTkFont(size=12, weight="bold"), text_color="#0F172A", anchor="w").pack(fill="x", padx=12, pady=8)

        def _sec_card(title: str, summary_line: str, bg_c: str, bd_c: str, fg_c: str, default_open: bool = False):
            fr = ctk.CTkFrame(scroll, fg_color=bg_c, corner_radius=10, border_width=1, border_color=bd_c)
            fr.pack(fill="x", pady=5)
            hdr = ctk.CTkFrame(fr, fg_color="transparent")
            hdr.pack(fill="x", padx=12, pady=(8, 2))
            ctk.CTkLabel(hdr, text=title, font=ctk.CTkFont(size=12, weight="bold"), text_color=fg_c).pack(side="left")

            ctk.CTkLabel(
                fr,
                text=summary_line,
                font=ctk.CTkFont(size=11, weight="bold"),
                text_color="#334155",
                anchor="w",
            ).pack(fill="x", padx=14, pady=(0, 6))

            body = ctk.CTkFrame(fr, fg_color="transparent")
            state = {"open": default_open}
            if default_open:
                body.pack(fill="x", padx=4, pady=(0, 6))

            btn_lbl_open = self.L("▲ Gizle", "▲ Hide", "▲ Ausblenden")
            btn_lbl_closed = self.L("▼ Detayları Göster", "▼ Show Details", "▼ Details anzeigen")
            tog_btn = ctk.CTkButton(
                hdr,
                text=btn_lbl_open if default_open else btn_lbl_closed,
                width=125,
                height=24,
                fg_color="#FFFFFF",
                hover_color="#E2E8F0",
                text_color=fg_c,
                border_width=1,
                border_color=bd_c,
                font=ctk.CTkFont(size=11, weight="bold"),
            )

            def _toggle():
                if state["open"]:
                    body.pack_forget()
                    state["open"] = False
                    tog_btn.configure(text=btn_lbl_closed)
                else:
                    body.pack(fill="x", padx=4, pady=(0, 6))
                    state["open"] = True
                    tog_btn.configure(text=btn_lbl_open)

            tog_btn.configure(command=_toggle)
            tog_btn.pack(side="right")
            return body

        # 1) Yazım farkları (Ana temalar + Alt temalar) + Farklı ana temalardaki aynı adlı alt temalar
        s1_summary = (
            self.L("✓ Yazım farkı veya çapraz alt tema çakışması yok.", "✓ No spelling variants or cross-theme duplicates.", "✓ Keine Schreibvarianten oder Duplikate.")
            if s1_issues == 0
            else self.L(
                f"⚠ {len(main_vars)} ana tema yazım farkı · {len(sub_vars)} alt tema yazım farkı · {len(dup_subs)} farklı ana temada aynı adlı alt tema",
                f"⚠ {len(main_vars)} main theme variant(s) · {len(sub_vars)} subtheme variant(s) · {len(dup_subs)} identical subtheme(s) across mains",
                f"⚠ {len(main_vars)} Hauptthema-Varianten · {len(sub_vars)} Unterthema-Varianten · {len(dup_subs)} identische Unterthemen",
            )
        )
        c1 = _sec_card(
            self.L("1. Yazım Farkları & Çapraz Alt Tema Kontrolü", "1. Spelling Variants & Cross-Theme Check", "1. Schreibvarianten & Themenprüfung"),
            s1_summary,
            "#FFFBEB", "#FDE68A", "#92400E",
            default_open=(s1_issues > 0),
        )
        if s1_issues == 0:
            ctk.CTkLabel(c1, text=self.L("✓ Ana tema ve alt temalar arasında yazım farkı tespit edilmedi.", "✓ No spelling variants detected.", "✓ Keine Schreibvarianten gefunden."), text_color="#059669", font=ctk.CTkFont(size=12)).pack(anchor="w", padx=14, pady=(0, 6))
        else:
            for grp in main_vars:
                row_g = ctk.CTkFrame(c1, fg_color="#FEF3C7", corner_radius=6)
                row_g.pack(fill="x", padx=12, pady=3)
                labels_str = "  |  ".join(f'"{m}" ({cnt})' for m, cnt in grp)
                ctk.CTkLabel(
                    row_g,
                    text=self.L(f"⚠ Ana Tema Yazım Farkı: {labels_str}", f"⚠ Main Theme Variant: {labels_str}", f"⚠ Hauptthema-Variante: {labels_str}"),
                    font=ctk.CTkFont(size=11, weight="bold"),
                    text_color="#78350F",
                ).pack(side="left", padx=8, pady=5)
                choices = [m for m, _ in grp]
                default_m = max(grp, key=lambda x: x[1])[0]
                m_var = ctk.StringVar(value=default_m)

                def _merge_main_grp(g=grp, v=m_var):
                    tgt_m = v.get().strip()
                    if not tgt_m:
                        return
                    total_upd = 0
                    for om, _ in g:
                        if om != tgt_m:
                            total_upd += self.mgr.rename_descriptive_main_theme(om, tgt_m)
                    messagebox.showinfo(
                        self.L("Birleştirildi", "Merged", "Zusammengeführt"),
                        self.L(f"{total_upd} blok '{tgt_m}' ana temasında birleştirildi.", f"Merged {total_upd} blocks into '{tgt_m}'.", f"{total_upd} Blöcke zusammengeführt."),
                    )
                    self._show_descriptive_consistency_audit()

                ctk.CTkButton(
                    row_g, text=self.L("🔀 Birleştir", "🔀 Merge", "🔀 Zusammenführen"),
                    width=95, height=26, fg_color="#D97706", hover_color="#B45309", font=ctk.CTkFont(size=11, weight="bold"), command=_merge_main_grp
                ).pack(side="right", padx=6, pady=4)
                ctk.CTkOptionMenu(row_g, variable=m_var, values=choices, width=180, height=26, font=ctk.CTkFont(size=11)).pack(side="right", padx=4, pady=4)

            for grp in sub_vars:
                row_g = ctk.CTkFrame(c1, fg_color="transparent")
                row_g.pack(fill="x", padx=12, pady=3)
                labels_str = "  |  ".join(f'"{m} - {s}" ({cnt})' for m, s, cnt in grp)
                ctk.CTkLabel(row_g, text=f"⚠ {labels_str}", font=ctk.CTkFont(size=11), text_color="#78350F").pack(side="left", padx=4)
                choices = [f"{m} - {s}" for m, s, _ in grp]
                best_m, best_s, _ = max(grp, key=lambda x: x[2])
                s_var = ctk.StringVar(value=f"{best_m} - {best_s}")

                def _merge_sub_grp(g=grp, v=s_var):
                    tm, ts = self._parse_descriptive_theme(v.get())
                    total_upd = 0
                    for om, os_lbl, _ in g:
                        if (om, os_lbl) != (tm, ts):
                            total_upd += self.mgr.rename_descriptive_theme(om, os_lbl, tm, ts)
                    messagebox.showinfo(
                        self.L("Birleştirildi", "Merged", "Zusammengeführt"),
                        self.L(f"{total_upd} blok '{tm} - {ts}' olarak birleştirildi.", f"Merged {total_upd} blocks into '{tm} - {ts}'.", f"{total_upd} Blöcke zusammengeführt."),
                    )
                    self._show_descriptive_consistency_audit()

                ctk.CTkButton(
                    row_g, text=self.L("🔀 Birleştir", "🔀 Merge", "🔀 Zusammenführen"),
                    width=95, height=26, fg_color="#D97706", hover_color="#B45309", font=ctk.CTkFont(size=11, weight="bold"), command=_merge_sub_grp
                ).pack(side="right", padx=6)
                ctk.CTkOptionMenu(row_g, variable=s_var, values=choices, width=210, height=26, font=ctk.CTkFont(size=11)).pack(side="right", padx=4)

            if dup_subs:
                ctk.CTkLabel(
                    c1,
                    text=self.L(
                        "ℹ Farklı Ana Temalarda Aynı Adlı Alt Temalar (yazım farkı değildir; bağlam kontrolü önerilir):",
                        "ℹ Identical Subtheme Names Across Different Main Themes (not spelling variants; check context):",
                        "ℹ Identische Unterthemen in verschiedenen Hauptthemen:",
                    ),
                    font=ctk.CTkFont(size=11, weight="bold"),
                    text_color="#1E3A8A",
                ).pack(anchor="w", padx=14, pady=(8, 2))
                for entries in dup_subs:
                    loc_s = "  |  ".join(f'"{m} - {s}" ({cnt})' for m, s, cnt in entries)
                    ctk.CTkLabel(c1, text=f"  • {loc_s}", font=ctk.CTkFont(size=11), text_color="#334155").pack(anchor="w", padx=16, pady=1)

        # 2) Çerçeve dışı etiketler
        if not fw_low:
            s2_summary = self.L("ℹ Tanımlı ana tema çerçevesi girilmedi.", "ℹ No defined main themes framework entered.", "ℹ Kein Themenrahmen definiert.")
        elif not out_fw:
            s2_summary = self.L("✓ Tüm ana temalar tanımlı çerçeve içinde.", "✓ All main themes match the defined framework.", "✓ Alle Hauptthemen im Rahmen.")
        else:
            s2_summary = self.L(f"⚠ {len(out_fw)} çerçeve dışı ana tema bulundu.", f"⚠ {len(out_fw)} out-of-framework main theme(s) found.", f"⚠ {len(out_fw)} Hauptthema/-en außerhalb des Rahmens.")

        c2 = _sec_card(
            self.L("2. Çerçeve Dışı Ana Temalar", "2. Out-of-Framework Main Themes", "2. Themen außerhalb des Rahmens"),
            s2_summary,
            "#FEF2F2", "#FECACA", "#991B1B",
            default_open=bool(out_fw),
        )
        if not fw_low:
            ctk.CTkLabel(c2, text=self.L("ℹ️ Yukarıdaki 'Tanımlı Ana Temalar' kutusuna ana temalarınızı girerseniz çerçeve dışı etiketler burada denetlenir.", "ℹ️ Enter your defined main themes above to check out-of-framework tags.", "ℹ️ Definierte Hauptthemen oben eingeben."), text_color="#64748B", font=ctk.CTkFont(size=12)).pack(anchor="w", padx=14, pady=(0, 6))
        elif not out_fw:
            ctk.CTkLabel(c2, text=self.L("✓ Tüm ana temalar tanımlı çerçeve içinde.", "✓ All main themes match the defined framework.", "✓ Alle Hauptthemen im Rahmen."), text_color="#059669", font=ctk.CTkFont(size=12)).pack(anchor="w", padx=14, pady=(0, 6))
        else:
            for omk in out_fw:
                ctk.CTkLabel(
                    c2,
                    text=self.L(
                        f"⚠ '{omk}' tanımlı ana tema listesinde yer almıyor.",
                        f"⚠ '{omk}' is not in the defined main themes list.",
                        f"⚠ '{omk}' ist nicht in der definierten Hauptthemenliste.",
                    ),
                    text_color="#991B1B",
                    font=ctk.CTkFont(size=12),
                ).pack(anchor="w", padx=14, pady=2)

        # 3) Eksikler (Tema var alıntı yok, alıntı var tema yok; alt teması olmayan ana tema bilgi olarak)
        if s3_issues == 0 and n_ms == 0:
            s3_summary = self.L("✓ Eksik işaretleme veya alt teması olmayan etiket yok.", "✓ No missing tags, unchecked quotes, or main-only tags.", "✓ Keine fehlenden Markierungen.")
        elif s3_issues == 0:
            s3_summary = self.L(
                f"✓ Uyarı yok · ℹ {n_ms} alt teması olmayan ana tema etiketi (bilgi)",
                f"✓ No warnings · ℹ {n_ms} main theme tag(s) without subtheme (info)",
                f"✓ Keine Warnungen · ℹ {n_ms} Hauptthema-Tag(s) ohne Unterthema (Info)",
            )
        else:
            s3_summary = self.L(
                f"⚠ {n_uq} alıntısız etiket · {n_ut} temasız alıntı  |  ℹ {n_ms} alt temasız ana tema (bilgi)",
                f"⚠ {n_uq} unchecked quote(s) · {n_ut} untagged quote(s)  |  ℹ {n_ms} main-only tag(s) (info)",
                f"⚠ {n_uq} unmarkierte Zitate · {n_ut} Zitate ohne Thema  |  ℹ {n_ms} Tags ohne Unterthema (Info)",
            )
        c3 = _sec_card(
            self.L("3. Eksik İşaretlemeler (Etiket / Alıntı / Alt Tema)", "3. Missing Tags / Quotes / Subthemes", "3. Fehlende Markierungen"),
            s3_summary,
            "#F8FAFC", "#CBD5E1", "#1E293B",
            default_open=(s3_issues > 0 or n_ms > 0),
        )
        if s3_issues == 0 and n_ms == 0:
            ctk.CTkLabel(c3, text=self.L("✓ Etiketsiz alıntı, alıntısız etiket veya alt temasız ana tema bulunmuyor.", "✓ No missing tags or unchecked quotes.", "✓ Keine fehlenden Markierungen."), text_color="#059669", font=ctk.CTkFont(size=12)).pack(anchor="w", padx=14, pady=(0, 6))
        else:
            for iv_id, pp, ts, th, txt in ds["unquoted_tagged"][:25]:
                ctk.CTkLabel(
                    c3,
                    text=self.L(
                        f"⚠ [{iv_id} · {ts}] Tema var ('{th}') ama ⭐ Alıntı işaretli değil: \"{txt[:80]}...\"",
                        f"⚠ [{iv_id} · {ts}] Theme set ('{th}') but ⭐ Quote unchecked: \"{txt[:80]}...\"",
                        f"⚠ [{iv_id} · {ts}] Thema gesetzt ('{th}'), aber ⭐ Zitat nicht markiert: \"{txt[:80]}...\"",
                    ),
                    text_color="#B45309",
                    font=ctk.CTkFont(size=11),
                ).pack(anchor="w", padx=14, pady=1)
            for iv_id, pp, ts, txt in ds["untagged_quotes"][:25]:
                ctk.CTkLabel(
                    c3,
                    text=self.L(
                        f"⚠ [{iv_id} · {ts}] ⭐ Alıntı işaretli ama Tema etiketi boş: \"{txt[:80]}...\"",
                        f"⚠ [{iv_id} · {ts}] ⭐ Quote checked but Theme empty: \"{txt[:80]}...\"",
                        f"⚠ [{iv_id} · {ts}] ⭐ Zitat markiert, aber Thema leer: \"{txt[:80]}...\"",
                    ),
                    text_color="#991B1B",
                    font=ctk.CTkFont(size=11),
                ).pack(anchor="w", padx=14, pady=1)
            for iv_id, pp, ts, th, txt in ds["missing_subtheme_tags"][:25]:
                ctk.CTkLabel(
                    c3,
                    text=self.L(
                        f"ℹ [{iv_id} · {ts}] Alt teması olmayan ana tema etiketi ('{th}'): \"{txt[:80]}...\"",
                        f"ℹ [{iv_id} · {ts}] Main theme tag without subtheme ('{th}'): \"{txt[:80]}...\"",
                        f"ℹ [{iv_id} · {ts}] Hauptthema-Tag ohne Unterthema ('{th}'): \"{txt[:80]}...\"",
                    ),
                    text_color="#475569",
                    font=ctk.CTkFont(size=11),
                ).pack(anchor="w", padx=14, pady=1)

        # 4) Dağılım (Hiç kullanılmamış ana temalar & tek katılımcıya dayanan alt temalar)
        if len(coded_ps) <= 1:
            only_lbl = coded_ps[0] if coded_ps else "-"
            s4_summary = self.L(
                f"ℹ Tek katılımcı ({only_lbl}) kodlandığı için dağılım kontrolü uygulanmadı (en az 2 katılımcı gerekir).",
                f"ℹ Only 1 participant ({only_lbl}) coded; distribution check requires at least 2 participants.",
                f"ℹ Nur 1 Teilnehmender ({only_lbl}) codiert; Verteilungsprüfung erfordert mindestens 2 Teilnehmende.",
            )
        elif s4_issues == 0:
            s4_summary = self.L("✓ Kullanılmamış ana tema veya tek katılımcılı alt tema yok.", "✓ No unused main themes or single-participant subthemes.", "✓ Keine Schwachstellen gefunden.")
        else:
            s4_summary = self.L(
                f"⚠ {len(unused_mains)} kullanılmamış ana tema · {len(single_p_subs)} tek katılımcılı alt tema",
                f"⚠ {len(unused_mains)} unused main theme(s) · {len(single_p_subs)} single-participant subtheme(s)",
                f"⚠ {len(unused_mains)} ungenutzte Hauptthemen · {len(single_p_subs)} Einzel-Teilnehmer-Unterthemen",
            )
        c4 = _sec_card(
            self.L("4. Dağılım Kontrolü (Zayıf Noktalar)", "4. Distribution Check (Weak Spots)", "4. Verteilungsprüfung"),
            s4_summary,
            "#EEF2FF", "#C7D2FE", "#3730A3",
            default_open=(s4_issues > 0),
        )
        if len(coded_ps) <= 1 and not unused_mains:
            only_lbl = coded_ps[0] if coded_ps else "-"
            ctk.CTkLabel(
                c4,
                text=self.L(
                    f"ℹ Yalnızca {only_lbl} kodlandığı için alt tema dağılım uyarıları gösterilmiyor.",
                    f"ℹ Only {only_lbl} is coded; single-participant distribution warnings are omitted.",
                    f"ℹ Nur {only_lbl} codiert; Verteilungswarnungen werden ausgeblendet.",
                ),
                text_color="#475569",
                font=ctk.CTkFont(size=12),
            ).pack(anchor="w", padx=14, pady=(0, 6))
        elif not unused_mains and not single_p_subs:
            ctk.CTkLabel(c4, text=self.L("✓ Kullanılmamış ana tema veya tek katılımcılı alt tema yok.", "✓ No unused main themes or single-participant subthemes.", "✓ Keine Schwachstellen gefunden."), text_color="#059669", font=ctk.CTkFont(size=12)).pack(anchor="w", padx=14, pady=(0, 6))
        else:
            for um in unused_mains:
                ctk.CTkLabel(
                    c4,
                    text=self.L(
                        f"⚠ Kullanılmamış Ana Tema: '{um}' (0 blok)",
                        f"⚠ Unused Main Theme: '{um}' (0 blocks)",
                        f"⚠ Ungenutztes Hauptthema: '{um}' (0 Blöcke)",
                    ),
                    text_color="#991B1B",
                    font=ctk.CTkFont(size=12),
                ).pack(anchor="w", padx=14, pady=2)
            for mk, sk, pc, cnt in single_p_subs:
                ctk.CTkLabel(
                    c4,
                    text=self.L(
                        f"⚠ Tek katılımcıya dayanan alt tema: '{mk} - {sk}' (Sadece {pc}, {cnt} blok)",
                        f"⚠ Single-participant subtheme: '{mk} - {sk}' (Only {pc}, {cnt} block(s))",
                        f"⚠ Unterthema mit nur einem Teilnehmenden: '{mk} - {sk}' (Nur {pc}, {cnt} Block/Blöcke)",
                    ),
                    text_color="#B45309",
                    font=ctk.CTkFont(size=12),
                ).pack(anchor="w", padx=14, pady=2)

        self.aqda_status.configure(text=self.L("2- Consistency Audit tamamlandı.", "2- Consistency Audit complete.", "2- Konsistenzprüfung abgeschlossen."))

    # ---- 3. Theme Hierarchy (2-pane: Left Tree + Move/Merge, Right Quote Panel) ----
    def _show_descriptive_hierarchy(self, selected_pair=None):
        if not self._confirm_interrupt_aqda():
            return
        self._aqda_active_view = "hierarchy"
        ds = self._collect_descriptive_dataset()
        self._show_aqda_rich_stage()
        total_p = ds["total_p"]

        split = ctk.CTkFrame(self.aqda_rich_frame, fg_color="transparent")
        split.pack(fill="both", expand=True, padx=8, pady=8)

        left_pane = ctk.CTkFrame(split, fg_color="#F8FAFC", width=430, corner_radius=10, border_width=1, border_color="#CBD5E1")
        left_pane.pack(side="left", fill="y", padx=(0, 6))
        left_pane.pack_propagate(False)

        right_pane = ctk.CTkFrame(split, fg_color="#FFFFFF", corner_radius=10, border_width=1, border_color="#CBD5E1")
        right_pane.pack(side="right", fill="both", expand=True)

        ctk.CTkLabel(left_pane, text=self.L("🌳 Ana Tema → Alt Tema Ağacı", "🌳 Main Theme → Subtheme Tree", "🌳 Themenbaum"), font=ctk.CTkFont(size=12, weight="bold"), text_color="#1E3A8A").pack(anchor="w", padx=10, pady=(8, 4))
        tree_scroll = ctk.CTkScrollableFrame(left_pane, fg_color="#FFFFFF", corner_radius=8)
        tree_scroll.pack(fill="both", expand=True, padx=8, pady=(0, 6))

        # Bottom move/merge bar on left pane (dropdown selection only)
        mv_bar = ctk.CTkFrame(left_pane, fg_color="#EEF2FF", corner_radius=8)
        mv_bar.pack(fill="x", padx=8, pady=(0, 8))
        mv_lbl = ctk.CTkLabel(mv_bar, text=self.L("Taşımak/birleştirmek için bir alt tema seçin", "Select a subtheme to move/merge", "Unterthema wählen"), font=ctk.CTkFont(size=11, weight="bold"), text_color="#3730A3")
        mv_lbl.pack(anchor="w", padx=8, pady=(6, 2))
        mv_row = ctk.CTkFrame(mv_bar, fg_color="transparent")
        mv_row.pack(fill="x", padx=8, pady=(0, 6))
        mv_tgt_var = ctk.StringVar(value="")
        mv_combo = ctk.CTkOptionMenu(mv_row, variable=mv_tgt_var, values=[""], height=26, font=ctk.CTkFont(size=11))
        mv_combo.pack(side="left", fill="x", expand=True, padx=(0, 4))
        cur_sel = {"main": None, "sub": None}

        def _do_move_merge():
            if not cur_sel["main"] or not cur_sel["sub"]:
                return
            tgt_raw = mv_tgt_var.get().strip()
            if not tgt_raw:
                return
            nm, ns = self._parse_descriptive_theme(tgt_raw)
            if (nm or cur_sel["main"], ns) == (cur_sel["main"], cur_sel["sub"]):
                return
            cnt = self.mgr.rename_descriptive_theme(cur_sel["main"], cur_sel["sub"], nm or cur_sel["main"], ns)
            messagebox.showinfo(
                self.L("Güncellendi", "Updated", "Aktualisiert"),
                self.L(f"{cnt} blok '{nm} - {ns}' olarak güncellendi.", f"Updated {cnt} blocks.", f"{cnt} Blöcke aktualisiert."),
            )
            self._show_descriptive_hierarchy(selected_pair=(nm or cur_sel["main"], ns or ""))

        ctk.CTkButton(mv_row, text=self.L("Taşı/Birleştir", "Move/Merge", "Verschieben"), width=95, height=26, fg_color="#4F46E5", font=ctk.CTkFont(size=11, weight="bold"), command=_do_move_merge).pack(side="right")

        ctk.CTkLabel(right_pane, text=self.L("💬 Seçili Alt Tema Alıntıları (Katılımcı & Profil)", "💬 Selected Subtheme Quotes (Grouped by Participant)", "💬 Zitate nach Teilnehmer"), font=ctk.CTkFont(size=12, weight="bold"), text_color="#1E3A8A").pack(anchor="w", padx=10, pady=(8, 4))
        q_scroll = ctk.CTkScrollableFrame(right_pane, fg_color="#FFFFFF")
        q_scroll.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        def _build_target_options(cur_m: str, cur_s: str) -> list:
            opts = []
            seen = set()
            for m_k, s_map in ds["main_tree"].items():
                if m_k.startswith(("Genel /", "General /", "Allgemein /")):
                    continue
                for s_k in s_map.keys():
                    if s_k.startswith(("Genel /", "General /", "Allgemein /")):
                        continue
                    lbl = f"{m_k} - {s_k}"
                    if lbl not in seen and (m_k, s_k) != (cur_m, cur_s):
                        seen.add(lbl)
                        opts.append(lbl)
                # Also allow moving current subtheme under any other Main Theme
                if cur_s and m_k != cur_m and not cur_s.startswith(("Genel /", "General /", "Allgemein /")):
                    lbl_m = f"{m_k} - {cur_s}"
                    if lbl_m not in seen:
                        seen.add(lbl_m)
                        opts.append(lbl_m)
            return opts or [f"{cur_m} - {cur_s}"]

        def _render_right_quotes(mk: str, sk: str):
            cur_sel["main"], cur_sel["sub"] = mk, sk
            mv_lbl.configure(text=self.L(f"Seçili: {mk} - {sk}", f"Selected: {mk} - {sk}", f"Ausgewählt: {mk} - {sk}"))
            opts = _build_target_options(mk, sk)
            mv_combo.configure(values=opts)
            mv_tgt_var.set(opts[0])
            for w in q_scroll.winfo_children():
                w.destroy()
            items = ds["main_tree"].get(mk, {}).get(sk, [])
            if not items:
                ctk.CTkLabel(q_scroll, text=self.L("Bu başlık altında alıntı yok.", "No quotes under this item.", "Keine Zitate."), text_color="#94A3B8").pack(pady=30)
                return
            by_p = {}
            for it in items:
                by_p.setdefault(it["primary_p"], []).append(it)
            for pc, p_items in by_p.items():
                p_card = ctk.CTkFrame(q_scroll, fg_color="#F8FAFC", corner_radius=8, border_width=1, border_color="#E2E8F0")
                p_card.pack(fill="x", pady=4)
                prof_hdr = self._format_participant_profile_short(pc)
                ctk.CTkLabel(p_card, text=f"👤 {prof_hdr}", font=ctk.CTkFont(size=12, weight="bold"), text_color="#1E3A8A").pack(anchor="w", padx=10, pady=(6, 2))
                for it in p_items:
                    ctk.CTkLabel(p_card, text=f"  [{it['ts']}] \"{it['text']}\"", font=ctk.CTkFont(size=12), text_color="#0F172A", wraplength=540, justify="left").pack(anchor="w", padx=12, pady=(1, 4))
                    if it["note"]:
                        ctk.CTkLabel(p_card, text=f"     📌 {it['note']}", font=ctk.CTkFont(size=11), text_color="#92400E").pack(anchor="w", padx=14, pady=(0, 4))

        first_pair = selected_pair
        for mk, sub_map in ds["main_tree"].items():
            m_items = [it for v in sub_map.values() for it in v]
            m_p = {it["primary_p"] for it in m_items}
            m_warn = " ⚠ kullanılmadı" if len(m_items) == 0 else ""
            m_txt = f"{'▼' if sub_map else '▷'} {mk}   ({len(m_items)} blok · {len(m_p)}/{total_p} katılımcı){m_warn}"
            ctk.CTkLabel(tree_scroll, text=m_txt, font=ctk.CTkFont(size=12, weight="bold"), text_color="#991B1B" if m_warn else "#0F172A", anchor="w").pack(fill="x", padx=6, pady=(6, 2))
            for sk, items in sub_map.items():
                if not first_pair:
                    first_pair = (mk, sk)
                s_p = {it["primary_p"] for it in items}
                s_warn = " ⚠" if len(s_p) == 1 else ""
                btn_txt = f"  ├ {sk}   ({len(items)} blok · {len(s_p)} katılımcı){s_warn}"
                ctk.CTkButton(
                    tree_scroll, text=btn_txt, height=28, anchor="w",
                    fg_color="#EEF2FF" if first_pair == (mk, sk) else "#F8FAFC",
                    hover_color="#DBEAFE", text_color="#B45309" if s_warn else "#1E293B",
                    font=ctk.CTkFont(size=11),
                    command=lambda m=mk, s=sk: _render_right_quotes(m, s),
                ).pack(fill="x", padx=12, pady=1)

        if first_pair and first_pair[0] in ds["main_tree"] and first_pair[1] in ds["main_tree"][first_pair[0]]:
            _render_right_quotes(first_pair[0], first_pair[1])

        self.aqda_status.configure(text=self.L("3- Theme Hierarchy: Sol taraftan alt tema seçip sağda katılımcı profilli alıntıları inceleyebilir veya taşıyabilirsiniz.", "3- Theme Hierarchy: Select a subtheme on the left to inspect or move/merge.", "3- Themen-Hierarchie geladen."))

    # ---- 4. Participant x Subtheme Matrix ----
    def _show_descriptive_matrix(self):
        if not self._confirm_interrupt_aqda():
            return
        self._aqda_active_view = "matrix"
        if not hasattr(self, "_desc_matrix_cell_mode"):
            self._desc_matrix_cell_mode = "count"
        ds = self._collect_descriptive_dataset()
        self._show_aqda_rich_stage()

        p_list = ds["all_participants"]
        pal = self._theme_pal()

        def _get_cell_sum(rk: str, pc: str) -> str:
            return str(self.mgr.data.get("matrix_cell_summaries", {}).get(f"{rk}|{pc}", "") or "")

        def _set_cell_sum(rk: str, pc: str, val: str):
            d = self.mgr.data.setdefault("matrix_cell_summaries", {})
            clean = str(val or "").strip()
            if clean:
                d[f"{rk}|{pc}"] = clean
            else:
                d.pop(f"{rk}|{pc}", None)
            self.mgr.save()

        def _get_row_sum(rk: str) -> str:
            return str(self.mgr.data.get("matrix_row_summaries", {}).get(rk, "") or "")

        def _set_row_sum(rk: str, val: str):
            d = self.mgr.data.setdefault("matrix_row_summaries", {})
            clean = str(val or "").strip()
            if clean:
                d[rk] = clean
            else:
                d.pop(rk, None)
            self.mgr.save()

        def _get_col_sum(pc: str) -> str:
            return str(self.mgr.data.get("participants", {}).get(pc, {}).get("fields", {}).get("Manuel Profil Notu", "") or "")

        def _set_col_sum(pc: str, val: str):
            pobj = self.mgr.ensure_participant(pc)
            pobj.setdefault("fields", {})["Manuel Profil Notu"] = str(val or "").strip()
            self.mgr.save()
            try:
                self._refresh_profiles_table()
            except Exception:
                pass

        # Mode Bar: Hücrede göster: Sayı | Özet
        mbar = ctk.CTkFrame(self.aqda_rich_frame, fg_color="#F8FAFC", corner_radius=8)
        mbar.pack(fill="x", padx=10, pady=(8, 4))
        ctk.CTkLabel(mbar, text=self.L("Hücrede göster:", "Show in cell:", "In Zelle zeigen:"), font=ctk.CTkFont(size=11, weight="bold"), text_color="#0F172A").pack(side="left", padx=(10, 4), pady=5)
        ctk.CTkButton(
            mbar, text=self.L("Sayı", "Count", "Anzahl"), width=60, height=24,
            fg_color="#2563EB" if self._desc_matrix_cell_mode == "count" else "#94A3B8",
            font=ctk.CTkFont(size=10, weight="bold"),
            command=lambda: (setattr(self, "_desc_matrix_cell_mode", "count"), self._show_descriptive_matrix()),
        ).pack(side="left", padx=2, pady=4)
        ctk.CTkButton(
            mbar, text=self.L("Özet", "Summary", "Zusammenfassung"), width=70, height=24,
            fg_color="#2563EB" if self._desc_matrix_cell_mode == "summary" else "#94A3B8",
            font=ctk.CTkFont(size=10, weight="bold"),
            command=lambda: (setattr(self, "_desc_matrix_cell_mode", "summary"), self._show_descriptive_matrix()),
        ).pack(side="left", padx=2, pady=4)

        split = ctk.CTkFrame(self.aqda_rich_frame, fg_color="transparent")
        split.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        mat_left = ctk.CTkFrame(split, fg_color="transparent")
        mat_left.pack(side="left", fill="both", expand=True)

        side_q = ctk.CTkFrame(split, fg_color="#F8FAFC", width=290, corner_radius=8, border_width=1, border_color="#CBD5E1")
        side_q.pack(side="right", fill="y", padx=(6, 0))
        side_q.pack_propagate(False)
        ctk.CTkLabel(side_q, text=self.L("💬 Hücre Alıntıları & Özet", "💬 Cell Quotes & Summary", "💬 Zitate & Zusammenfassung"), font=ctk.CTkFont(size=12, weight="bold"), text_color="#1E3A8A").pack(anchor="w", padx=10, pady=(8, 4))
        side_scroll = ctk.CTkScrollableFrame(side_q, fg_color="#FFFFFF")
        side_scroll.pack(fill="both", expand=True, padx=6, pady=(0, 6))

        def _open_cell_panel(rk: str, row_lbl: str, pc: str, items: list, btn_ref=None, cnt_val=0):
            for w in side_scroll.winfo_children():
                w.destroy()
            hits = [it for it in items if it.get("primary_p") == pc]
            ctk.CTkLabel(side_scroll, text=f"{row_lbl} · {pc} ({len(hits)})", font=ctk.CTkFont(size=11, weight="bold"), text_color="#0F172A", wraplength=250).pack(anchor="w", padx=6, pady=(4, 2))
            ctk.CTkLabel(side_scroll, text=self.L("📝 Hücre Özeti (Otomatik Kayıt):", "📝 Cell Summary (Auto-save):", "📝 Zellenzusammenfassung:"), font=ctk.CTkFont(size=10, weight="bold"), text_color="#1E3A8A").pack(anchor="w", padx=6, pady=(4, 2))
            tb = ctk.CTkTextbox(side_scroll, height=78, wrap="word", fg_color="#FFFFFF", border_width=1, border_color="#CBD5E1", font=ctk.CTkFont(size=11))
            tb.pack(fill="x", padx=6, pady=(0, 6))
            tb.insert("1.0", _get_cell_sum(rk, pc))

            def _save_c(_e=None):
                tv = tb.get("1.0", "end-1c").strip()
                _set_cell_sum(rk, pc, tv)
                if btn_ref is not None and btn_ref.winfo_exists():
                    if self._desc_matrix_cell_mode == "summary":
                        disp = (tv[:9] + "…") if len(tv) > 10 else (tv or "–")
                    else:
                        base_t = f"● ({cnt_val})" if cnt_val > 1 else ("●" if cnt_val == 1 else "–")
                        disp = f"{base_t} 📝" if tv else base_t
                    btn_ref.configure(text=disp)

            tb.bind("<FocusOut>", _save_c)
            tb.bind("<KeyRelease>", lambda _e: _save_c())
            ctk.CTkLabel(side_scroll, text=self.L("Alıntılar:", "Quotes:", "Zitate:"), font=ctk.CTkFont(size=10, weight="bold"), text_color="#475569").pack(anchor="w", padx=6, pady=(2, 2))
            if not hits:
                ctk.CTkLabel(side_scroll, text="–", text_color="#94A3B8").pack(pady=10)
                return
            for it in hits:
                ctk.CTkLabel(side_scroll, text=f"[{it['primary_p']} · {it['ts']}] \"{it['text']}\"", font=ctk.CTkFont(size=11), wraplength=250, justify="left").pack(anchor="w", padx=6, pady=3)

        def _open_row_panel(rk: str, row_lbl: str, btn_ref=None):
            for w in side_scroll.winfo_children():
                w.destroy()
            ctk.CTkLabel(side_scroll, text=f"📋 {self.L('Satır Özeti', 'Row Summary', 'Zeilenzusammenfassung')}: {row_lbl}", font=ctk.CTkFont(size=11, weight="bold"), text_color="#0F172A", wraplength=250).pack(anchor="w", padx=6, pady=(6, 4))
            tb = ctk.CTkTextbox(side_scroll, height=150, wrap="word", fg_color="#FFFFFF", border_width=1, border_color="#CBD5E1", font=ctk.CTkFont(size=11))
            tb.pack(fill="x", padx=6, pady=4)
            tb.insert("1.0", _get_row_sum(rk))

            def _save_r(_e=None):
                tv = tb.get("1.0", "end-1c").strip()
                _set_row_sum(rk, tv)
                if btn_ref is not None and btn_ref.winfo_exists():
                    btn_ref.configure(text=("📝 " + (tv[:8] + "…" if len(tv) > 8 else tv)) if tv else "+")

            tb.bind("<FocusOut>", _save_r)
            tb.bind("<KeyRelease>", lambda _e: _save_r())

        def _open_col_panel(pc: str):
            for w in side_scroll.winfo_children():
                w.destroy()
            ctk.CTkLabel(side_scroll, text=f"👤 {self.L('Vaka Özeti', 'Case Summary', 'Fallzusammenfassung')}: {pc}", font=ctk.CTkFont(size=11, weight="bold"), text_color="#0F172A").pack(anchor="w", padx=6, pady=(6, 4))
            ctk.CTkLabel(side_scroll, text=self.L("4. Katılımcı Profilleri › Manuel Profil Notu ile aynı veridir.", "Synced with Tab 4 › Manual Profile Note.", "Synchron mit Tab 4."), font=ctk.CTkFont(size=10), text_color="#475569", wraplength=250).pack(anchor="w", padx=6, pady=(0, 4))
            tb = ctk.CTkTextbox(side_scroll, height=150, wrap="word", fg_color="#FFFFFF", border_width=1, border_color="#CBD5E1", font=ctk.CTkFont(size=11))
            tb.pack(fill="x", padx=6, pady=4)
            tb.insert("1.0", _get_col_sum(pc))
            tb.bind("<FocusOut>", lambda _e: _set_col_sum(pc, tb.get("1.0", "end-1c").strip()))
            tb.bind("<KeyRelease>", lambda _e: _set_col_sum(pc, tb.get("1.0", "end-1c").strip()))

        # Pinned Header (stays fixed while rows scroll below)
        hdr = ctk.CTkFrame(mat_left, fg_color="#0F172A", corner_radius=6)
        hdr.pack(fill="x", pady=(0, 2))
        ctk.CTkLabel(hdr, text=self.L("Ana Tema / Alt Tema", "Main Theme / Subtheme", "Haupt-/Unterthema"), width=220, anchor="w", font=ctk.CTkFont(size=11, weight="bold"), text_color="#FFFFFF").pack(side="left", padx=6, pady=6)
        cell_w = 72 if self._desc_matrix_cell_mode == "summary" else 56
        for pc in p_list:
            ctk.CTkButton(
                hdr, text=pc, width=cell_w, height=26, fg_color="transparent", hover_color="#1E293B",
                font=ctk.CTkFont(size=11, weight="bold"), text_color="#93C5FD",
                command=lambda p=pc: _open_col_panel(p),
            ).pack(side="left", padx=2, pady=4)
        ctk.CTkLabel(hdr, text=self.L("Profil Özeti", "Profile Summary", "Profilübersicht"), width=180, anchor="w", font=ctk.CTkFont(size=11, weight="bold"), text_color="#FFFFFF").pack(side="left", padx=6, pady=6)
        ctk.CTkLabel(hdr, text=self.L("Özet", "Summary", "Zus."), width=72, anchor="center", font=ctk.CTkFont(size=11, weight="bold"), text_color="#FFFFFF").pack(side="left", padx=4, pady=6)

        scroll = ctk.CTkScrollableFrame(mat_left, fg_color="#FFFFFF")
        scroll.pack(fill="both", expand=True)

        row_idx = 0
        for mk, sub_map in ds["main_tree"].items():
            if not sub_map:
                continue
            grp_fr = ctk.CTkFrame(scroll, fg_color="#E2E8F0", corner_radius=4)
            grp_fr.pack(fill="x", pady=(4, 1))
            ctk.CTkLabel(grp_fr, text=f"▼ {mk}", anchor="w", font=ctk.CTkFont(size=11, weight="bold"), text_color="#1E3A8A").pack(side="left", padx=8, pady=4)
            mk_rk = f"D_MAIN:{mk}"
            mk_rsum = _get_row_sum(mk_rk)
            mk_btn = ctk.CTkButton(
                grp_fr, text=("📝 " + (mk_rsum[:8] + "…" if len(mk_rsum) > 8 else mk_rsum)) if mk_rsum else "+",
                width=72, height=22, fg_color="#CBD5E1", hover_color="#94A3B8", text_color="#1E3A8A", font=ctk.CTkFont(size=10, weight="bold"),
            )
            mk_btn.configure(command=lambda rk=mk_rk, rl=mk, b=mk_btn: _open_row_panel(rk, rl, b))
            mk_btn.pack(side="right", padx=6, pady=2)

            for sk, items in sub_map.items():
                bg = "#F8FAFC" if row_idx % 2 == 0 else "#FFFFFF"
                row_idx += 1
                r_fr = ctk.CTkFrame(scroll, fg_color=bg, corner_radius=4, border_width=1, border_color="#E2E8F0")
                r_fr.pack(fill="x", pady=1)
                ctk.CTkLabel(r_fr, text=f"   {sk}", width=220, anchor="w", font=ctk.CTkFont(size=11), text_color="#0F172A").pack(side="left", padx=6, pady=5)
                rk = f"D:{mk}||{sk}"
                counts_by_p = {}
                for it in items:
                    counts_by_p[it["primary_p"]] = counts_by_p.get(it["primary_p"], 0) + 1
                for pc in p_list:
                    cnt = counts_by_p.get(pc, 0)
                    csum = _get_cell_sum(rk, pc)
                    if self._desc_matrix_cell_mode == "summary":
                        cell_txt = (csum[:9] + "…") if len(csum) > 10 else (csum or "–")
                    else:
                        base_t = f"● ({cnt})" if cnt > 1 else ("●" if cnt == 1 else "–")
                        cell_txt = f"{base_t} 📝" if csum else base_t
                    cb = ctk.CTkButton(
                        r_fr, text=cell_txt, width=cell_w, height=26, anchor="center",
                        fg_color="#DBEAFE" if (cnt or csum) else "#F1F5F9", hover_color="#93C5FD",
                        text_color="#1E3A8A" if (cnt or csum) else "#94A3B8", font=ctk.CTkFont(size=10, weight="bold" if (cnt or csum) else "normal"), corner_radius=4,
                    )
                    cb.configure(command=lambda r_k=rk, rl=f"{mk} › {sk}", p=pc, its=items, b=cb, cv=cnt: _open_cell_panel(r_k, rl, p, its, b, cv))
                    cb.pack(side="left", padx=2, pady=4)
                prof_sum = self._summarize_group_profiles(set(counts_by_p.keys()))
                ctk.CTkLabel(r_fr, text=prof_sum, width=180, anchor="w", font=ctk.CTkFont(size=11), text_color="#475569", wraplength=170, justify="left").pack(side="left", padx=6, pady=4)
                rsum = _get_row_sum(rk)
                rb = ctk.CTkButton(
                    r_fr, text=("📝 " + (rsum[:8] + "…" if len(rsum) > 8 else rsum)) if rsum else "+",
                    width=72, height=26, fg_color="#EEF2FF", hover_color="#C7D2FE", text_color="#1E3A8A", font=ctk.CTkFont(size=10, weight="bold"),
                )
                rb.configure(command=lambda r_k=rk, rl=f"{mk} › {sk}", b=rb: _open_row_panel(r_k, rl, b))
                rb.pack(side="left", padx=4, pady=4)

        self.aqda_status.configure(text=self.L("4- Alt Tema Matrisi: Katılımcıların alt temalara katkısı ve özet alanları gösteriliyor.", "4- Subtheme Matrix: Showing participant contributions and summary fields.", "4- Unterthemen-Matrix geladen."))

    # ---- 5. Bulgular İskeleti (Thesis Findings Skeleton) ----
    def _build_findings_skeleton_lines(self) -> list:
        ds = self._collect_descriptive_dataset()
        total_p = ds["total_p"]
        out = [
            self.L(
                "=== BULGULAR İSKELETİ (BETİMSEL ANALİZ) ===",
                "=== FINDINGS SKELETON (DESCRIPTIVE ANALYSIS) ===",
                "=== ERGEBNISSTRUKTUR (DESKRIPTIVE ANALYSE) ===",
            ),
            "",
        ]
        m_num = 0
        for mk, sub_map in ds["main_tree"].items():
            if not sub_map:
                continue
            m_num += 1
            out.append(f"{m_num}. {mk}")
            m_rsum = str(self.mgr.data.get("matrix_row_summaries", {}).get(f"D_MAIN:{mk}", "") or "").strip()
            if m_rsum:
                out.append(f"{self.L('Özet:', 'Summary:', 'Zusammenfassung:')} {m_rsum}")
            out.append(self.L(
                "[Araştırmacı yorumu: temanın genel değerlendirmesi]",
                "[Researcher commentary: overall evaluation of the theme]",
                "[Kommentar des Forschers: Gesamtbewertung des Themas]",
            ))
            out.append("")
            for s_num, (sk, items) in enumerate(sub_map.items(), 1):
                p_set = {it["primary_p"] for it in items}
                opp_tag = self.L(" (tek katılımcı)", " (single participant)", " (einzelner Teilnehmender)") if len(p_set) == 1 else ""
                out.append(f"{m_num}.{s_num} {sk}{opp_tag}")
                s_rsum = str(self.mgr.data.get("matrix_row_summaries", {}).get(f"D:{mk}||{sk}", "") or "").strip()
                if s_rsum:
                    out.append(f"   {self.L('Özet:', 'Summary:', 'Zusammenfassung:')} {s_rsum}")
                prof_s = self._summarize_group_profiles(p_set)
                out.append(self.L(
                    f"   {len(p_set)}/{total_p} katılımcı · {len(items)} alıntı · Profil: {prof_s}",
                    f"   {len(p_set)}/{total_p} participants · {len(items)} quotes · Profile: {prof_s}",
                    f"   {len(p_set)}/{total_p} Teilnehmer · {len(items)} Zitate · Profil: {prof_s}",
                ))
                for it in items:
                    out.append(f"   | \"{it['text']}\" ({it['primary_p']}, {it['ts']})")
                out.append(self.L("   [Araştırmacı yorumu]", "   [Researcher commentary]", "   [Kommentar des Forschers]"))
                out.append("")
        if m_num == 0:
            out.append(self.L(
                "Henüz 2. Sekmede 'Ana tema - Alt tema' etiketi ve alıntı işaretlenmedi.",
                "No 'Main theme - Subtheme' tags and quotes marked in Tab 2 yet.",
                "Noch keine 'Hauptthema - Unterthema'-Tags in Tab 2 markiert.",
            ))
        return out

    def _show_descriptive_findings_skeleton(self):
        if not self._confirm_interrupt_aqda():
            return
        self._aqda_active_view = "findings"
        lines = self._build_findings_skeleton_lines()
        self._show_aqda_text_stage("\n".join(lines))
        self.aqda_status.configure(text=self.L(
            "5- Bulgular İskeleti hazır. '📘 Word (.docx)' butonuyla doğrudan tezin Bulgular bölümüne aktarabilirsiniz.",
            "5- Findings Skeleton ready. Click '📘 Word (.docx)' to export directly for your thesis.",
            "5- Ergebnisstruktur bereit. Mit '📘 Word (.docx)' exportieren.",
        ))

    def _render_aqda_structured_summary(self):
        if not self._confirm_interrupt_aqda():
            return
        self._aqda_active_view = "content_matrix"
        interviews = self.mgr.data.get("interviews", [])
        lines_out = []
        # Content Analysis (Inductive): Theme -> Category -> Code -> Segments
        tree = {}
        themes_set, cats_set, codes_set = set(), set(), set()
        total_coded = 0
        for iv in interviews:
            iv_id = iv.get("id", "")
            for s in self.mgr.load_interview_transcript(iv):
                cd = str(s.get("code_label", "") or "").strip()
                ct = str(s.get("category_label", "") or "").strip()
                th = str(s.get("quote_theme", "") or "").strip()
                is_q = bool(s.get("is_quote", False))
                if not (cd or ct or th or is_q):
                    continue
                th_k = th or self.L("(Temasız)", "(No Theme)", "(Ohne Thema)")
                ct_k = ct or self.L("(Kategorisiz)", "(No Category)", "(Ohne Kategorie)")
                cd_k = cd or self.L("(Kodsuz Alıntı)", "(Uncoded Quote)", "(Ohne Code)")
                if th:
                    themes_set.add(th)
                if ct:
                    cats_set.add(ct)
                if cd:
                    codes_set.add(cd)
                ts = format_ts_hms(float(s.get("start") or 0.0))
                spk = str(s.get("speaker", "")).strip()
                txt = str(s.get("text", "")).strip()
                note = str(s.get("note", "")).strip()
                tree.setdefault(th_k, {}).setdefault(ct_k, {}).setdefault(cd_k, []).append((iv_id, ts, spk, txt, note))
                total_coded += 1

        lines_out.append(self.L(
            "=== İÇERİKSAL ANALİZ (TÜMEVARIM) — KOD / KATEGORİ / TEMA MATRİSİ ===",
            "=== CONTENT ANALYSIS (INDUCTIVE) — CODE / CATEGORY / THEME MATRIX ===",
            "=== INHALTSANALYSE (INDUKTIV) — CODE / KATEGORIE / THEMA-MATRIX ===",
        ))
        lines_out.append(self.L(
            f"Tema: {len(themes_set)}  |  Kategori: {len(cats_set)}  |  Kod: {len(codes_set)}  |  Kodlanan Birim: {total_coded}\n",
            f"Themes: {len(themes_set)}  |  Categories: {len(cats_set)}  |  Codes: {len(codes_set)}  |  Coded Units: {total_coded}\n",
            f"Themen: {len(themes_set)}  |  Kategorien: {len(cats_set)}  |  Codes: {len(codes_set)}  |  Kodierte Einheiten: {total_coded}\n",
        ))
        if not tree:
            lines_out.append(self.L(
                "Henüz 2. Sekmede (Deşifre Stüdyosu) Kod / Kategori / Tema girilmedi.\n"
                "2. Sekmeden satırlara Kod, Kategori ve Tema ekleyip kaydedin veya yukarıdan 'Otomatik Kod Önerisi' çalıştırın.",
                "No Codes / Categories / Themes have been entered in Tab 2 (Transcript Studio) yet.\n"
                "Add Code, Category, and Theme in Tab 2 and save, or run 'Auto Code Suggestions' above.",
                "In Tab 2 (Transkript-Studio) wurden noch keine Codes/Kategorien/Themen eingegeben.",
            ))
        else:
            for th_k, cat_map in tree.items():
                lines_out.append(f"▸ {self.L('TEMA', 'THEME', 'THEMA')}: {th_k}")
                for ct_k, code_map in cat_map.items():
                    lines_out.append(f"   ↳ {self.L('KATEGORİ', 'CATEGORY', 'KATEGORIE')}: {ct_k}")
                    for cd_k, items in code_map.items():
                        lines_out.append(f"      • {self.L('KOD', 'CODE', 'CODE')}: {cd_k} ({len(items)})")
                        for iv_id, ts, spk, txt, note in items:
                            lines_out.append(f"         - [{iv_id} · {ts} | {spk}]: \"{txt}\"")
                            if note:
                                lines_out.append(f"           └─ {self.L('Saha Notu', 'Field Note', 'Feldnotiz')}: {note}")
                lines_out.append("")

        self._show_aqda_text_stage("\n".join(lines_out))
        self.aqda_status.configure(
            text=self.L(
                "2. Sekmedeki güncel kodlama sonuçları gösteriliyor. AI analizi için yukarıdaki butonları kullanabilirsiniz.",
                "Showing current coding results from Tab 2. Use the AI buttons above for deeper analysis.",
                "Aktuelle Kodierungsergebnisse aus Tab 2 werden angezeigt.",
            )
        )

    def _export_descriptive_excel(self):
        import openpyxl
        ds = self._collect_descriptive_dataset()
        p_list = ds["all_participants"]
        total_p = ds["total_p"]
        out_path = os.path.join(self.mgr.project_dir, f"{self.mgr.data.get('project_name')}_Betimsel_Analiz.xlsx")
        wb = openpyxl.Workbook()

        # Sheet 1: Descriptive Summary
        ws1 = wb.active
        ws1.title = "Descriptive Summary"
        ws1.append(["Ana tema", "Alt tema", f"Katılımcı (n / {total_p})", "Alıntı", "Katılımcı kodları"])
        for mk, sub_map in ds["main_tree"].items():
            for sk, items in sub_map.items():
                p_set = sorted({it["primary_p"] for it in items})
                ws1.append([mk, sk, f"{len(p_set)} / {total_p}", len(items), ", ".join(p_set)])

        # Sheet 2: Participant x Subtheme Matrix
        ws2 = wb.create_sheet("Alt Tema Matrisi")
        is_sum_m = (getattr(self, "_desc_matrix_cell_mode", "count") == "summary")
        cell_sums = self.mgr.data.get("matrix_cell_summaries", {})
        row_sums = self.mgr.data.get("matrix_row_summaries", {})
        if is_sum_m:
            ws2.append([self.L("Alt tema", "Subtheme", "Unterthema")] + p_list + [self.L("Satır Özeti", "Row Summary", "Zeilenzusammenfassung")])
            for mk, sub_map in ds["main_tree"].items():
                for sk, items in sub_map.items():
                    rk = f"D:{mk}||{sk}"
                    row_vals = [f"{mk} - {sk}"] + [str(cell_sums.get(f"{rk}|{pc}", "") or "–") for pc in p_list] + [str(row_sums.get(rk, "") or "–")]
                    ws2.append(row_vals)
        else:
            ws2.append(["Alt tema"] + p_list + ["Profil Özeti", self.L("Satır Özeti", "Row Summary", "Zeilenzusammenfassung")])
            for mk, sub_map in ds["main_tree"].items():
                for sk, items in sub_map.items():
                    rk = f"D:{mk}||{sk}"
                    counts_by_p = {}
                    for it in items:
                        counts_by_p[it["primary_p"]] = counts_by_p.get(it["primary_p"], 0) + 1
                    row_vals = [f"{mk} - {sk}"] + [("●" if counts_by_p.get(pc, 0) > 0 else "") for pc in p_list]
                    row_vals.append(self._summarize_group_profiles(set(counts_by_p.keys())))
                    row_vals.append(str(row_sums.get(rk, "") or "–"))
                    ws2.append(row_vals)

        wb.save(out_path)
        open_path_crossplatform(out_path)

    def _run_aqda_task(self, task_kind: str):
        if self.get_analysis_mode() == "descriptive":
            return
        llm_fn = getattr(self.app, "_run_llm", None)
        if not callable(llm_fn):
            messagebox.showerror("AI Bulunamadı", "Yerel yapay zeka motoru (_run_llm) bu oturumda aktif değil.")
            return
        interviews = self.mgr.data.get("interviews", [])
        if not interviews:
            messagebox.showinfo("Veri Yok", "Analiz için önce projeye en az bir görüşme ekleyin.")
            return

        if not self._confirm_interrupt_aqda():
            return
        self._aqda_run_token += 1
        my_token = self._aqda_run_token
        self._aqda_running = True
        if hasattr(self.app, "cancel_requested"):
            self.app.cancel_requested = False

        self._aqda_active_view = "ai"
        self.aqda_status.configure(text=self.L("⏳ Yerel AI nitel analiz yapıyor, lütfen bekleyin...", "⏳ Local AI is analyzing, please wait...", "⏳ Lokale KI analysiert, bitte warten..."))
        self._show_aqda_text_stage("")

        mode = self.get_analysis_mode()

        def _worker():
            try:
                all_lines = []
                coded_by_theme = {}
                for iv in interviews:
                    p_str = ",".join(iv.get("participant_codes", []))
                    for s in self.mgr.load_interview_transcript(iv):
                        ts = format_ts_hms(float(s.get("start") or 0.0))
                        txt = str(s.get("text", "")).strip()
                        if not txt:
                            continue
                        all_lines.append(f"[{iv['id']} | {p_str} | {ts}] {s.get('speaker', '')}: {txt}")
                        cd = str(s.get("code_label", "") or "").strip()
                        ct = str(s.get("category_label", "") or "").strip()
                        th = str(s.get("quote_theme", "") or "").strip()
                        if mode == "content":
                            if cd or ct or th or s.get("is_quote"):
                                parts = [p for p in (th, ct, cd) if p]
                                key_lbl = " > ".join(parts) if parts else "Genel"
                                coded_by_theme.setdefault(key_lbl, []).append(f"[{iv['id']} | {ts}] {txt}")
                        else:
                            if s.get("is_quote") or th:
                                main_t, sub_t = self._parse_descriptive_theme(th)
                                if main_t and sub_t:
                                    th_lbl = f"{main_t} - {sub_t}"
                                else:
                                    th_lbl = main_t or "Genel"
                                coded_by_theme.setdefault(th_lbl, []).append(f"[{iv['id']} | {ts}] {txt}")

                if my_token != self._aqda_run_token:
                    return

                if task_kind == "suggest":
                    if mode == "content":
                        sys_p = (
                            "Sen nitel araştırma (İçeriksel / Tümevarım Analiz) uzmanısın. Verilen görüşme metinlerini analiz et ve "
                            "tümevarımsal olarak Kod -> Kategori -> Tema yapısında 8-15 öneri çıkar. Her öneri için format:\n"
                            "- **TEMA > KATEGORİ > KOD**: Kısa açıklama | Örnek alıntı veya zaman damgası\n"
                            "Sadece metne dayalı, akademik ve net yanıt ver."
                        )
                    else:
                        sys_p = (
                            "Sen nitel araştırma (Betimsel / Tümdengelim Analiz) uzmanısın. Verilen görüşme metinlerini analiz et ve "
                            "Bulgular iskeleti oluşturacak şekilde 'Ana tema - Alt tema' biçiminde 8-15 öneri çıkar (karşıt görüşleri ayrı alt temada belirt). Her öneri için format:\n"
                            "- **ANA TEMA - ALT TEMA**: Kısa açıklama | Örnek alıntı veya zaman damgası\n"
                            "Sadece metne dayalı, akademik ve net yanıt ver."
                        )
                    user_p = "\n".join(all_lines[:140])
                elif task_kind == "hierarchy":
                    themes = list(coded_by_theme.keys())
                    if not themes:
                        res_txt = "Projede henüz 'Alıntı/Tema' olarak işaretlenmiş segment yok. Önce Deşifre Stüdyosu'ndan veya Otomatik Kod Önerisi'nden kodlar oluşturun."
                        self.after(0, lambda r=res_txt, tk=my_token: self._finish_aqda_task(r, tk))
                        return
                    sys_p = (
                        "Sen nitel araştırma (QDA) uzmanısın. Aşağıdaki düz kod listesini ve örnek alıntıları "
                        "2 seviyeli Hiyerarşik Tema Ağacı (Ana Tema -> Alt Kodlar) halinde grupla."
                    )
                    summary_blocks = [f"Kod: {th} ({len(qs)} alıntı)\nÖrnek: {qs[0]}" for th, qs in coded_by_theme.items()]
                    user_p = "\n\n".join(summary_blocks)
                elif task_kind == "consistency":
                    if not coded_by_theme:
                        res_txt = "Tutarlılık kontrolü için en az 1 kodlanmış alıntı/tema gerekli."
                        self.after(0, lambda r=res_txt, tk=my_token: self._finish_aqda_task(r, tk))
                        return
                    sys_p = (
                        "Sen nitel kodlama denetçisisin. Her tema altındaki alıntıları incele; temayla uyumsuz veya "
                        "başka bir koda taşınması gereken aykırı alıntıları belirt. Hepsi tutarlıysa açıkça onayla."
                    )
                    blocks = []
                    for th, qs in coded_by_theme.items():
                        blocks.append(f"=== TEMA: {th} ===\n" + "\n".join(qs[:12]))
                    user_p = "\n\n".join(blocks)
                else:  # codebook
                    if not coded_by_theme:
                        res_txt = "Codebook (Kod Kitabı) üretmek için projede kodlanmış alıntılar veya temalar olmalıdır."
                        self.after(0, lambda r=res_txt, tk=my_token: self._finish_aqda_task(r, tk))
                        return
                    sys_p = (
                        "Sen nitel araştırma metodolojisi uzmanısın. Verilen kodlar ve örnek alıntılar için "
                        "akademik bir Codebook (Kod Kitabı) hazırla. Her kod için:\n"
                        "1) Tanım, 2) Dahil Etme Kriteri, 3) Hariç Tutma Kriteri, 4) Örnek Alıntı yaz."
                    )
                    blocks = [f"Kod: {th}\nÖrnekler:\n" + "\n".join(qs[:4]) for th, qs in coded_by_theme.items()]
                    user_p = "\n\n".join(blocks)

                res_txt = str(llm_fn(sys_p, user_p, max_tokens=1600, temperature=0.1))
            except Exception as ex:
                res_txt = self.L(f"❌ Analiz hatası: {ex}", f"❌ Analysis error: {ex}", f"❌ Analysefehler: {ex}")
            self.after(0, lambda r=res_txt, tk=my_token: self._finish_aqda_task(r, tk))

        threading.Thread(target=_worker, daemon=True).start()

    def _finish_aqda_task(self, text_out: str, run_token: int = None):
        if run_token is not None and run_token != self._aqda_run_token:
            return
        self._aqda_running = False
        self._show_aqda_text_stage(text_out)
        self.aqda_status.configure(text=self.L("✅ Analiz tamamlandı.", "✅ Analysis complete.", "✅ Analyse abgeschlossen."))
        for b in self._aqda_btns:
            b.configure(state="normal")

    def _export_aqda_docx(self):
        from docx import Document
        from docx.shared import Pt, RGBColor, Inches
        mode = self.get_analysis_mode()
        view = getattr(self, "_aqda_active_view", "summary")
        proj_name = self.mgr.data.get("project_name") or "FIELD"

        if mode == "descriptive" and view in ("summary", "consistency", "matrix", "hierarchy", "findings"):
            ds = self._collect_descriptive_dataset()
            total_p = ds["total_p"]
            doc = Document()

            if view == "consistency":
                out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Consistency_Audit.docx")
                doc.add_heading(f"{proj_name} — Consistency Audit (Tutarlılık Denetimi)", level=1)

                s1_cnt = len(ds["main_variant_groups"]) + len(ds["variant_groups"]) + len(ds["duplicate_subthemes"])
                fw_low = {f.lower() for f in ds["defined_fw"]}
                out_fw = [mk for mk in ds["main_tree"].keys() if mk.lower() not in fw_low and not mk.startswith(("Genel /", "General /", "Allgemein /"))] if fw_low else []
                s2_cnt = len(out_fw)
                s3_cnt = len(ds["unquoted_tagged"]) + len(ds["untagged_quotes"])
                n_ms = len(ds["missing_subtheme_tags"])
                coded_ps = ds["coded_participants"]
                unused_mains = [
                    mk for mk, sm in ds["main_tree"].items()
                    if not mk.startswith(("Genel /", "General /", "Allgemein /")) and sum(len(v) for v in sm.values()) == 0
                ]
                single_p_subs = []
                if len(coded_ps) > 1:
                    for mk, sm in ds["main_tree"].items():
                        if mk.startswith(("Genel /", "General /", "Allgemein /")):
                            continue
                        for sk, items in sm.items():
                            if sk.startswith(("Genel /", "General /", "Allgemein /")):
                                continue
                            pset = {it["primary_p"] for it in items}
                            if len(pset) == 1:
                                single_p_subs.append((mk, sk, next(iter(pset)), len(items)))
                s4_cnt = len(unused_mains) + len(single_p_subs)
                tot_cnt = s1_cnt + s2_cnt + s3_cnt + s4_cnt

                p_gs = doc.add_paragraph()
                r_gs = p_gs.add_run(
                    self.L(
                        f"Genel Özet: Toplam {tot_cnt} Sorun  ·  1. Yazım/Çapraz: {s1_cnt}  ·  2. Çerçeve Dışı: {s2_cnt}  ·  3. Eksik: {s3_cnt} (Bilgi: {n_ms})  ·  4. Dağılım: {s4_cnt}",
                        f"General Summary: {tot_cnt} Total Issue(s)  ·  1. Spelling/Cross: {s1_cnt}  ·  2. Out-of-Framework: {s2_cnt}  ·  3. Missing: {s3_cnt} (Info: {n_ms})  ·  4. Distribution: {s4_cnt}",
                        f"Gesamtübersicht: {tot_cnt} Problem(e)  ·  1. Schreib/Querverweis: {s1_cnt}  ·  2. Rahmen: {s2_cnt}  ·  3. Fehlend: {s3_cnt} (Info: {n_ms})  ·  4. Verteilung: {s4_cnt}",
                    )
                )
                r_gs.bold = True

                # 1. Spelling Variants & Cross-Theme Check
                doc.add_heading("1. Spelling Variants & Cross-Theme Check", level=2)
                if s1_cnt == 0:
                    doc.add_paragraph("✓ No spelling variants or cross-theme duplicates detected.")
                else:
                    for grp in ds["main_variant_groups"]:
                        labels_str = "  |  ".join(f'"{m}" ({cnt})' for m, cnt in grp)
                        doc.add_paragraph(f"⚠ Main Theme Variant: {labels_str}")
                    for grp in ds["variant_groups"]:
                        labels_str = "  |  ".join(f'"{m} - {s}" ({cnt})' for m, s, cnt in grp)
                        doc.add_paragraph(f"⚠ Subtheme Variant: {labels_str}")
                    for entries in ds["duplicate_subthemes"]:
                        loc_s = "  |  ".join(f'"{m} - {s}" ({cnt})' for m, s, cnt in entries)
                        doc.add_paragraph(f"ℹ Identical Subtheme Across Different Main Themes: {loc_s}")

                # 2. Out-of-Framework Main Themes
                doc.add_heading("2. Out-of-Framework Main Themes", level=2)
                if not fw_low:
                    doc.add_paragraph("ℹ No defined main themes framework entered.")
                else:
                    if not out_fw:
                        doc.add_paragraph("✓ All main themes match the defined framework.")
                    else:
                        for omk in out_fw:
                            doc.add_paragraph(f"⚠ '{omk}' is not in the defined main themes list.")

                # 3. Missing Tags / Quotes / Subthemes
                doc.add_heading("3. Missing Tags / Quotes / Subthemes", level=2)
                if s3_cnt == 0 and n_ms == 0:
                    doc.add_paragraph("✓ No missing tags, unchecked quotes, or main-only tags.")
                else:
                    for iv_id, pp, ts, th, txt in ds["unquoted_tagged"]:
                        doc.add_paragraph(f"⚠ [{iv_id} · {ts}] Theme ('{th}') set but Quote unchecked: \"{txt[:120]}\"")
                    for iv_id, pp, ts, txt in ds["untagged_quotes"]:
                        doc.add_paragraph(f"⚠ [{iv_id} · {ts}] Quote checked but Theme empty: \"{txt[:120]}\"")
                    for iv_id, pp, ts, th, txt in ds["missing_subtheme_tags"]:
                        doc.add_paragraph(f"ℹ [{iv_id} · {ts}] Main theme tag without subtheme ('{th}'): \"{txt[:120]}\"")

                # 4. Distribution Check (Weak Spots)
                doc.add_heading("4. Distribution Check (Weak Spots)", level=2)
                if len(coded_ps) <= 1 and not unused_mains:
                    only_lbl = coded_ps[0] if coded_ps else "-"
                    doc.add_paragraph(f"ℹ Only 1 participant ({only_lbl}) is coded; distribution check requires at least 2 participants.")
                elif not unused_mains and not single_p_subs:
                    doc.add_paragraph("✓ No unused main themes or single-participant subthemes.")
                else:
                    for um in unused_mains:
                        doc.add_paragraph(f"⚠ Unused Main Theme: '{um}' (0 blocks)")
                    for mk, sk, pc, cnt in single_p_subs:
                        doc.add_paragraph(f"⚠ Single-participant subtheme: '{mk} - {sk}' (Only {pc}, {cnt} block(s))")

                doc.save(out_path)
                open_path_crossplatform(out_path)
                return

            if view == "summary":
                out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Descriptive_Summary.docx")
                doc.add_heading(f"{proj_name} — {self.L('Betimsel Özet Tablosu', 'Descriptive Summary', 'Deskriptive Übersicht')}", level=1)
                coded_p_cnt = len(ds["coded_participants"])
                active_mains = sum(
                    1 for mk, sm in ds["main_tree"].items()
                    if not mk.startswith(("Genel /", "General /", "Allgemein /")) and sum(len(v) for v in sm.values()) > 0
                )
                rows_sum = []
                for mk, sub_map in ds["main_tree"].items():
                    for sk, items in sub_map.items():
                        p_set = sorted({it["primary_p"] for it in items})
                        rows_sum.append((mk, sk, len(p_set), len(items), ", ".join(p_set)))
                rows_sum.sort(key=lambda r: (-r[2], -r[3], r[0].lower(), r[1].lower()))
                total_quotes = sum(r[3] for r in rows_sum)
                p_sum = doc.add_paragraph()
                r_sum = p_sum.add_run(
                    self.L(
                        f"Özet: Kodlanan Katılımcı: {coded_p_cnt}/{total_p}  ·  Ana Tema: {active_mains}  ·  Alt Tema: {len(rows_sum)}  ·  Toplam Alıntı: {total_quotes}",
                        f"Summary: Coded Participants: {coded_p_cnt}/{total_p}  ·  Main Themes: {active_mains}  ·  Subthemes: {len(rows_sum)}  ·  Total Quotes: {total_quotes}",
                        f"Übersicht: Codierte Teilnehmer: {coded_p_cnt}/{total_p}  ·  Hauptthemen: {active_mains}  ·  Unterthemen: {len(rows_sum)}  ·  Gesamtzitate: {total_quotes}",
                    )
                )
                r_sum.bold = True

                tbl = doc.add_table(rows=1, cols=5)
                tbl.style = "Table Grid"
                hdr = tbl.rows[0].cells
                hdr[0].text = self.L("Ana tema", "Main theme", "Hauptthema")
                hdr[1].text = self.L("Alt tema", "Subtheme", "Unterthema")
                hdr[2].text = self.L(f"Katılımcı (n / {total_p})", f"Participants (n / {total_p})", f"Teilnehmer (n / {total_p})")
                hdr[3].text = self.L("Alıntı", "Quotes", "Zitate")
                hdr[4].text = self.L("Katılımcı kodları", "Participant codes", "Teilnehmercodes")
                last_m = None
                for mk, sk, p_cnt, q_cnt, p_codes_s in rows_sum:
                    r = tbl.add_row().cells
                    r[0].text = mk if mk != last_m else ""
                    last_m = mk
                    r[1].text = sk
                    r[2].text = f"{p_cnt} / {total_p}"
                    r[3].text = str(q_cnt)
                    r[4].text = p_codes_s
                doc.save(out_path)
                open_path_crossplatform(out_path)
                return

            if view == "matrix":
                p_list = ds["all_participants"]
                is_sum_m = (getattr(self, "_desc_matrix_cell_mode", "count") == "summary")
                cell_sums = self.mgr.data.get("matrix_cell_summaries", {})
                row_sums = self.mgr.data.get("matrix_row_summaries", {})
                if is_sum_m:
                    out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Ozet_Matrisi.docx")
                    doc.add_heading(f"{proj_name} — {self.L('Özet Matrisi', 'Summary Matrix', 'Zusammenfassungsmatrix')}", level=1)
                    tbl = doc.add_table(rows=1, cols=2 + len(p_list))
                    tbl.style = "Table Grid"
                    hdr = tbl.rows[0].cells
                    hdr[0].text = self.L("Ana Tema / Alt Tema", "Main Theme / Subtheme", "Haupt-/Unterthema")
                    for i_p, pc in enumerate(p_list, 1):
                        hdr[i_p].text = pc
                    hdr[1 + len(p_list)].text = self.L("Satır Özeti", "Row Summary", "Zeilenzusammenfassung")
                    for mk, sub_map in ds["main_tree"].items():
                        if not sub_map:
                            continue
                        grp_r = tbl.add_row().cells
                        grp_p = grp_r[0].paragraphs[0].add_run(f"▼ {mk}")
                        grp_p.bold = True
                        grp_r[1 + len(p_list)].text = str(row_sums.get(f"D_MAIN:{mk}", "") or "–")
                        for sk, items in sub_map.items():
                            rk = f"D:{mk}||{sk}"
                            r = tbl.add_row().cells
                            r[0].text = f"   {sk}"
                            for i_p, pc in enumerate(p_list, 1):
                                r[i_p].text = str(cell_sums.get(f"{rk}|{pc}", "") or "–")
                            r[1 + len(p_list)].text = str(row_sums.get(rk, "") or "–")
                else:
                    out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Subtheme_Matrix.docx")
                    doc.add_heading(f"{proj_name} — {self.L('Katılımcı × Alt Tema Matrisi', 'Participant × Subtheme Matrix', 'Teilnehmer × Unterthemen-Matrix')}", level=1)
                    tbl = doc.add_table(rows=1, cols=3 + len(p_list))
                    tbl.style = "Table Grid"
                    hdr = tbl.rows[0].cells
                    hdr[0].text = self.L("Ana Tema / Alt Tema", "Main Theme / Subtheme", "Haupt-/Unterthema")
                    for i_p, pc in enumerate(p_list, 1):
                        hdr[i_p].text = pc
                    hdr[1 + len(p_list)].text = self.L("Profil Özeti", "Profile Summary", "Profilübersicht")
                    hdr[2 + len(p_list)].text = self.L("Satır Özeti", "Row Summary", "Zeilenzusammenfassung")
                    for mk, sub_map in ds["main_tree"].items():
                        if not sub_map:
                            continue
                        grp_r = tbl.add_row().cells
                        grp_p = grp_r[0].paragraphs[0].add_run(f"▼ {mk}")
                        grp_p.bold = True
                        grp_r[2 + len(p_list)].text = str(row_sums.get(f"D_MAIN:{mk}", "") or "–")
                        for sk, items in sub_map.items():
                            rk = f"D:{mk}||{sk}"
                            counts_by_p = {}
                            for it in items:
                                counts_by_p[it["primary_p"]] = counts_by_p.get(it["primary_p"], 0) + 1
                            r = tbl.add_row().cells
                            r[0].text = f"   {sk}"
                            for i_p, pc in enumerate(p_list, 1):
                                cnt = counts_by_p.get(pc, 0)
                                r[i_p].text = f"● ({cnt})" if cnt > 0 else ""
                            r[1 + len(p_list)].text = self._summarize_group_profiles(set(counts_by_p.keys()))
                            r[2 + len(p_list)].text = str(row_sums.get(rk, "") or "–")
                doc.save(out_path)
                open_path_crossplatform(out_path)
                return

            if view == "hierarchy":
                out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Theme_Hierarchy.docx")
                doc.add_heading(f"{proj_name} — {self.L('Ana Tema → Alt Tema Ağacı', 'Main Theme → Subtheme Tree', 'Themenbaum')}", level=1)

                for mk, sub_map in ds["main_tree"].items():
                    m_items = [it for v in sub_map.values() for it in v]
                    m_p = {it["primary_p"] for it in m_items}
                    m_warn = self.L(" ⚠ kullanılmadı", " ⚠ unused", " ⚠ ungenutzt") if len(m_items) == 0 else ""
                    pm = doc.add_paragraph()
                    rm = pm.add_run(
                        self.L(
                            f"{'▼' if sub_map else '▷'} {mk}   ({len(m_items)} blok · {len(m_p)}/{total_p} katılımcı){m_warn}",
                            f"{'▼' if sub_map else '▷'} {mk}   ({len(m_items)} blocks · {len(m_p)}/{total_p} participants){m_warn}",
                            f"{'▼' if sub_map else '▷'} {mk}   ({len(m_items)} Blöcke · {len(m_p)}/{total_p} Teilnehmer){m_warn}",
                        )
                    )
                    rm.bold = True
                    for sk, items in sub_map.items():
                        s_p = {it["primary_p"] for it in items}
                        s_warn = " ⚠" if len(s_p) == 1 else ""
                        ps = doc.add_paragraph()
                        ps.paragraph_format.left_indent = Inches(0.3)
                        ps.add_run(
                            self.L(
                                f"├ {sk}   ({len(items)} blok · {len(s_p)} katılımcı){s_warn}",
                                f"├ {sk}   ({len(items)} blocks · {len(s_p)} participants){s_warn}",
                                f"├ {sk}   ({len(items)} Blöcke · {len(s_p)} Teilnehmer){s_warn}",
                            )
                        )
                doc.save(out_path)
                open_path_crossplatform(out_path)
                return

            if view == "findings":
                out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Findings_Skeleton.docx")
                doc.add_heading(
                    f"{proj_name} — {self.L('Bulgular İskeleti', 'Findings Skeleton', 'Ergebnisstruktur')}",
                    level=0,
                )
                m_idx = 0
                for mk, sub_map in ds["main_tree"].items():
                    if not sub_map:
                        continue
                    m_idx += 1
                    doc.add_heading(f"{m_idx}. {mk}", level=1)
                    p_comm = doc.add_paragraph()
                    rc = p_comm.add_run(
                        self.L(
                            "[Araştırmacı yorumu: temanın genel değerlendirmesi]",
                            "[Researcher commentary: overall evaluation of the theme]",
                            "[Kommentar des Forschers: Gesamtbewertung des Themas]",
                        )
                    )
                    rc.italic = True
                    rc.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
                    for s_idx, (sk, items) in enumerate(sub_map.items(), 1):
                        p_set = {it["primary_p"] for it in items}
                        opp = self.L(" (tek katılımcı)", " (single participant)", " (einzelner Teilnehmender)") if len(p_set) == 1 else ""
                        doc.add_heading(f"{m_idx}.{s_idx} {sk}{opp}", level=2)
                        prof_s = self._summarize_group_profiles(p_set)
                        p_meta = doc.add_paragraph()
                        rm = p_meta.add_run(
                            self.L(
                                f"{len(p_set)}/{total_p} katılımcı · {len(items)} alıntı · Profil: {prof_s}",
                                f"{len(p_set)}/{total_p} participants · {len(items)} quotes · Profile: {prof_s}",
                                f"{len(p_set)}/{total_p} Teilnehmer · {len(items)} Zitate · Profil: {prof_s}",
                            )
                        )
                        rm.bold = True
                        rm.font.size = Pt(10)
                        rm.font.color.rgb = RGBColor(0x1E, 0x3A, 0x8A)
                        for it in items:
                            pq = doc.add_paragraph()
                            pq.paragraph_format.left_indent = Inches(0.3)
                            rq = pq.add_run(f"\"{it['text']}\" ")
                            rq.italic = True
                            pq.add_run(f"({it['primary_p']}, {it['ts']})")
                        p_sub_c = doc.add_paragraph()
                        rsc = p_sub_c.add_run(
                            self.L("[Araştırmacı yorumu]", "[Researcher commentary]", "[Kommentar des Forschers]")
                        )
                        rsc.italic = True
                        rsc.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
                doc.save(out_path)
                open_path_crossplatform(out_path)
                return

        content = self.aqda_output.get("1.0", "end").strip()
        if not content:
            messagebox.showinfo(
                self.L("Boş", "Empty", "Leer"),
                self.L("Önce bir analiz çalıştırın.", "Please run an analysis first.", "Bitte führen Sie zuerst eine Analyse durch."),
            )
            return
        out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_AQDA_Analiz.docx")
        doc = Document()
        doc.add_heading(f"{proj_name} — AI Nitel Analiz (AQDA)", level=1)
        for line in content.splitlines():
            s_ln = line.strip()
            if re.match(r"^\d+\.\s+(ANA TEMA|MAIN THEME|HAUPTTHEMA):", s_ln) or s_ln.startswith("▸ "):
                doc.add_heading(s_ln, level=2)
            elif re.match(r"^\d+\.\d+\.\s+(Alt Tema|Subtheme|Unterthema):", s_ln) or s_ln.startswith("↳ "):
                doc.add_heading(s_ln, level=3)
            else:
                doc.add_paragraph(line)
        doc.save(out_path)
        open_path_crossplatform(out_path)


class FieldProjectWorkspaceWindow(ctk.CTkToplevel):
    """Optional standalone window wrapper around FieldProjectWorkspacePanel."""

    def __init__(self, master_app, project_dir: str, transcribe_fn=None, diarize_fn=None, lang_map=None):
        super().__init__(master_app)
        self.title("FIELD Proje & AQDA Stüdyosu")
        self.geometry("1120x740")
        self.minsize(920, 620)
        self.configure(fg_color="#F8FAFC")
        self.panel = FieldProjectWorkspacePanel(
            self,
            master_app=master_app,
            project_dir=project_dir,
            transcribe_fn=transcribe_fn,
            diarize_fn=diarize_fn,
            lang_map=lang_map,
        )
        self.panel.pack(fill="both", expand=True)
