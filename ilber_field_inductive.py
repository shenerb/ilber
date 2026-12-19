import copy
import datetime
import difflib
import json
import os
import re
import threading
import zipfile
from tkinter import filedialog, messagebox
import xml.etree.ElementTree as ET

import customtkinter as ctk


def _fmt_hms(sec: float) -> str:
    seconds = max(0.0, float(sec or 0.0))
    h = int(seconds // 3600)
    m = int((seconds % 3600) // 60)
    s = int(seconds % 60)
    return f"{h:02d}:{m:02d}:{s:02d}"


class InductiveEngine:
    """Rule-based data, audit, hierarchy, matrix, findings, and export engine for Content (Inductive) mode."""

    def __init__(self, mgr):
        self.mgr = mgr
        self._undo_stack = []

    def ensure_schema(self) -> dict:
        ind = self.mgr.get_inductive_data()
        ind.setdefault("ignored_spelling", [])
        ind.setdefault("rejected_suggestions", [])
        ind.setdefault("applied_suggestions", [])
        ind.setdefault("code_aliases", {})
        ic = ind.setdefault("intercoder", {})
        ic.setdefault("coder2_by_iv", {})
        ic.setdefault("unknown_names", [])
        ic.setdefault("first_calc", None)
        ic.setdefault("latest_calc", None)
        return ind

    def prune_unused_codes(self) -> int:
        """Remove orphan codes with 0 segment usages, no category, and no codebook definition."""
        ind = self.ensure_schema()
        counts = self.mgr.get_inductive_code_usage_counts()
        to_del = [
            cid for cid, cobj in ind["codes"].items()
            if counts.get(cid, 0) == 0
            and not cobj.get("category_id")
            and not str(cobj.get("definition", "")).strip()
        ]
        if to_del:
            for cid in to_del:
                ind["codes"].pop(cid, None)
            self.mgr.save()
        return len(to_del)

    def push_undo(self, label: str = ""):
        ind = self.ensure_schema()
        snap = copy.deepcopy(ind)
        iv_segs = {}
        for iv in self.mgr.data.get("interviews", []):
            iv_segs[iv["id"]] = copy.deepcopy(self.mgr.load_interview_transcript(iv))
        self._undo_stack.append((label, snap, iv_segs))
        if len(self._undo_stack) > 20:
            self._undo_stack.pop(0)

    def can_undo(self) -> bool:
        return bool(self._undo_stack)

    def undo(self) -> str:
        if not self._undo_stack:
            return ""
        label, snap, iv_segs = self._undo_stack.pop()
        with self.mgr._lock:
            self.mgr.data["inductive"] = snap
            for iv in self.mgr.data.get("interviews", []):
                if iv["id"] in iv_segs:
                    self.mgr.save_interview_json_only(iv, iv_segs[iv["id"]])
            self.mgr.save()
        return label

    # ---- Category & Theme CRUD ----
    def create_theme(self, name: str, definition: str = "") -> str:
        clean = str(name or "").strip()
        if not clean:
            return ""
        ind = self.ensure_schema()
        for tid, tobj in ind["themes"].items():
            if self.mgr._tr_lower(tobj.get("name", "")) == self.mgr._tr_lower(clean):
                return tid
        tid = self.mgr._next_inductive_id("T", ind["themes"])
        ind["themes"][tid] = {"id": tid, "name": clean, "definition": definition}
        self.mgr.save()
        return tid

    def create_category(self, name: str, theme_id: str = None, definition: str = "") -> str:
        clean = str(name or "").strip()
        if not clean:
            return ""
        ind = self.ensure_schema()
        for cid, cobj in ind["categories"].items():
            if self.mgr._tr_lower(cobj.get("name", "")) == self.mgr._tr_lower(clean):
                if theme_id and not cobj.get("theme_id"):
                    cobj["theme_id"] = theme_id
                    self.mgr.save()
                return cid
        cid = self.mgr._next_inductive_id("K", ind["categories"])
        ind["categories"][cid] = {"id": cid, "name": clean, "theme_id": theme_id or None, "definition": definition}
        self.mgr.save()
        return cid

    def assign_code_to_category(self, code_id: str, category_id):
        ind = self.ensure_schema()
        if code_id in ind["codes"]:
            ind["codes"][code_id]["category_id"] = category_id or None
            self.mgr.save()

    def assign_category_to_theme(self, category_id: str, theme_id):
        ind = self.ensure_schema()
        if category_id in ind["categories"]:
            ind["categories"][category_id]["theme_id"] = theme_id or None
            self.mgr.save()

    def delete_category(self, category_id: str) -> bool:
        ind = self.ensure_schema()
        if category_id not in ind["categories"]:
            return False
        self.push_undo(f"delete_category:{category_id}")
        for cobj in ind["codes"].values():
            if cobj.get("category_id") == category_id:
                cobj["category_id"] = None
        del ind["categories"][category_id]
        self.mgr.save()
        return True

    def delete_theme(self, theme_id: str) -> bool:
        ind = self.ensure_schema()
        if theme_id not in ind["themes"]:
            return False
        self.push_undo(f"delete_theme:{theme_id}")
        for kobj in ind["categories"].values():
            if kobj.get("theme_id") == theme_id:
                kobj["theme_id"] = None
        del ind["themes"][theme_id]
        self.mgr.save()
        return True

    def delete_code(self, code_id: str) -> bool:
        ind = self.ensure_schema()
        if code_id not in ind["codes"]:
            return False
        self.push_undo(f"delete_code:{code_id}")
        for iv in self.mgr.data.get("interviews", []):
            segs = self.mgr.load_interview_transcript(iv)
            changed = False
            for s in segs:
                cids = s.get("codes")
                if isinstance(cids, list) and code_id in cids:
                    s["codes"] = [c for c in cids if c != code_id]
                    changed = True
            if changed:
                self.mgr.save_interview_json_only(iv, segs)
        ind["codes"].pop(code_id, None)
        aliases = ind.get("code_aliases", {})
        for k in [ak for ak, av in aliases.items() if av == code_id]:
            aliases.pop(k, None)
        self.mgr.save()
        return True

    def rename_item(self, level: str, item_id: str, new_name: str) -> bool:
        clean = str(new_name or "").strip()
        if not clean:
            return False
        ind = self.ensure_schema()
        self.push_undo(f"rename:{level}:{item_id}")
        if level == "code" and item_id in ind["codes"]:
            old_low = self.mgr._tr_lower(ind["codes"][item_id].get("name", ""))
            if old_low:
                ind.setdefault("code_aliases", {})[old_low] = item_id
            ind["codes"][item_id]["name"] = clean
        elif level == "category" and item_id in ind["categories"]:
            ind["categories"][item_id]["name"] = clean
        elif level == "theme" and item_id in ind["themes"]:
            ind["themes"][item_id]["name"] = clean
        else:
            return False
        self.mgr.save()
        return True

    def merge_categories(self, source_ids: list, target_id: str):
        ind = self.ensure_schema()
        if target_id not in ind["categories"]:
            return
        self.push_undo(f"merge_cat:{target_id}")
        src_set = {s for s in source_ids if s in ind["categories"] and s != target_id}
        for cobj in ind["codes"].values():
            if cobj.get("category_id") in src_set:
                cobj["category_id"] = target_id
        for sid in src_set:
            ind["categories"].pop(sid, None)
        self.mgr.save()

    def merge_themes(self, source_ids: list, target_id: str):
        ind = self.ensure_schema()
        if target_id not in ind["themes"]:
            return
        self.push_undo(f"merge_theme:{target_id}")
        src_set = {s for s in source_ids if s in ind["themes"] and s != target_id}
        for cat in ind["categories"].values():
            if cat.get("theme_id") in src_set:
                cat["theme_id"] = target_id
        for sid in src_set:
            ind["themes"].pop(sid, None)
        self.mgr.save()

    # ---- Consecutive-Segment Merging & Speaker-Role Filtering ----
    def collect_occurrences(self) -> dict:
        """
        Collect merged occurrences per code_id across all interviews.
        - Interviewer segments are excluded unless explicitly coded (marked with interviewer=True).
        - Consecutive segments in the same interview with the same code_id (and same speaker)
          are merged into a single quote/occurrence and counted once (A3).
        """
        ind = self.ensure_schema()
        codes = ind["codes"]
        interviews = self.mgr.data.get("interviews", [])

        all_p = set(self.mgr.data.get("participants", {}).keys())
        coded_participants = set()
        coded_files = set()
        occ_by_code = {cid: [] for cid in codes}
        untagged_quotes = []
        raw_segments_by_code = {cid: [] for cid in codes}

        for iv in interviews:
            iv_id = iv.get("id", "")
            iv_codes = [c for c in iv.get("participant_codes", []) if c] or [iv_id]
            primary_p = iv_codes[0]
            all_p.update(iv_codes)
            segs = self.mgr.load_interview_transcript(iv)

            # Track active consecutive run per code_id
            active_run = {}  # cid -> merged_occ_dict
            for s_idx, s in enumerate(segs):
                seg_id = str(s.get("id") or f"{iv_id}_S{s_idx:04d}")
                spk = str(s.get("speaker", "") or primary_p).strip()
                role = self.mgr.get_speaker_role(iv, spk)
                cids = [c for c in (s.get("codes") or []) if c in codes]
                is_q = bool(s.get("is_quote", False))
                txt = str(s.get("text", "")).strip()
                note = str(s.get("note", "")).strip()
                ts_start = float(s.get("start") or 0.0)
                ts_end = float(s.get("end") or ts_start)

                if is_q and not cids and role != "interviewer":
                    untagged_quotes.append({
                        "iv_id": iv_id, "seg_idx": s_idx, "seg_id": seg_id,
                        "participant": primary_p, "ts": _fmt_hms(ts_start), "text": txt,
                    })

                if role == "interviewer" and not cids:
                    # Close all open runs and skip uncoded interviewer line
                    active_run.clear()
                    continue

                if cids:
                    coded_files.add(iv_id)
                    if role != "interviewer":
                        coded_participants.add(primary_p)

                # Close runs for codes NOT present on this segment
                for open_cid in list(active_run.keys()):
                    if open_cid not in cids:
                        active_run.pop(open_cid, None)

                for cid in cids:
                    raw_segments_by_code.setdefault(cid, []).append({
                        "seg_id": seg_id, "iv_id": iv_id, "seg_idx": s_idx,
                        "participant": primary_p, "speaker": spk, "role": role,
                        "ts": _fmt_hms(ts_start), "text": txt, "is_quote": is_q, "note": note,
                    })
                    prev_occ = active_run.get(cid)
                    if prev_occ and prev_occ["iv_id"] == iv_id and prev_occ["last_idx"] == s_idx - 1 and prev_occ["speaker"] == spk:
                        prev_occ["text"] = f"{prev_occ['text']} {txt}".strip()
                        prev_occ["last_idx"] = s_idx
                        prev_occ["seg_ids"].append(seg_id)
                        prev_occ["is_quote"] = prev_occ["is_quote"] or is_q
                        if note:
                            prev_occ["note"] = f"{prev_occ['note']} | {note}".strip(" |")
                    else:
                        occ = {
                            "code_id": cid,
                            "iv_id": iv_id,
                            "seg_idx": s_idx,
                            "last_idx": s_idx,
                            "seg_id": seg_id,
                            "seg_ids": [seg_id],
                            "participant": primary_p,
                            "speaker": spk,
                            "role": role,
                            "start": ts_start,
                            "end": ts_end,
                            "ts": _fmt_hms(ts_start),
                            "text": txt,
                            "is_quote": is_q,
                            "note": note,
                        }
                        occ_by_code.setdefault(cid, []).append(occ)
                        active_run[cid] = occ

        return {
            "all_participants": sorted(all_p),
            "coded_participants": sorted(coded_participants),
            "coded_files": sorted(coded_files),
            "total_p": len(all_p),
            "occ_by_code": occ_by_code,
            "raw_segments_by_code": raw_segments_by_code,
            "untagged_quotes": untagged_quotes,
        }

    # ---- B4: Rule-Based Consistency Audit (6 Sections, NO AI) ----
    def run_consistency_audit(self) -> dict:
        ind = self.ensure_schema()
        coll = self.collect_occurrences()
        ignored = {tuple(sorted(p)) for p in ind.get("ignored_spelling", []) if len(p) == 2}

        def _spelling_groups(items_list, level_tag):
            # items_list: [(id, name, count)]
            groups = []
            used = set()
            for i in range(len(items_list)):
                if i in used:
                    continue
                id1, n1, c1 = items_list[i]
                f1 = self.mgr._tr_fold(n1)
                grp = [(id1, n1, c1)]
                for j in range(i + 1, len(items_list)):
                    if j in used:
                        continue
                    id2, n2, c2 = items_list[j]
                    pair_key = tuple(sorted([f"{level_tag}:{id1}", f"{level_tag}:{id2}"]))
                    if pair_key in ignored:
                        continue
                    f2 = self.mgr._tr_fold(n2)
                    if not f1 or not f2:
                        continue
                    ratio = difflib.SequenceMatcher(None, f1, f2).ratio()
                    if f1 == f2 or (min(len(f1), len(f2)) >= 4 and ratio >= 0.86):
                        grp.append((id2, n2, c2))
                        used.add(j)
                if len(grp) > 1:
                    used.add(i)
                    groups.append((level_tag, grp))
            return groups

        t_items = [(tid, t["name"], 0) for tid, t in ind["themes"].items()]
        k_items = [(kid, k["name"], 0) for kid, k in ind["categories"].items()]
        c_items = [(cid, c["name"], len(coll["occ_by_code"].get(cid, []))) for cid, c in ind["codes"].items()]

        # 1. Benzer yazımlar (tema, kategori, kod kendi seviyelerinde)
        spelling_variants = _spelling_groups(t_items, "theme") + _spelling_groups(k_items, "category") + _spelling_groups(c_items, "code")

        # 2. Aynı ad farklı seviyede (tema–kategori–kod)
        by_name_low = {}
        for tid, t in ind["themes"].items():
            by_name_low.setdefault(self.mgr._tr_lower(t["name"]), []).append(("Tema", tid, t["name"]))
        for kid, k in ind["categories"].items():
            by_name_low.setdefault(self.mgr._tr_lower(k["name"]), []).append(("Kategori", kid, k["name"]))
        for cid, c in ind["codes"].items():
            by_name_low.setdefault(self.mgr._tr_lower(c["name"]), []).append(("Kod", cid, c["name"]))
        cross_level_same = []
        for _, entries in by_name_low.items():
            lvls = {e[0] for e in entries}
            if len(lvls) > 1:
                cross_level_same.append(entries)

        # 3. Şüpheli kodlar (çok uzun kod > 65 char veya 8+ kelime, ya da satır metninin kopyası)
        suspicious_codes = []
        for cid, cobj in ind["codes"].items():
            cname = cobj.get("name", "").strip()
            reason = None
            if len(cname) > 65 or len(cname.split()) >= 9:
                reason = "too_long"
            else:
                c_low = self.mgr._tr_lower(cname)
                for occ in coll["occ_by_code"].get(cid, []):
                    t_low = self.mgr._tr_lower(occ.get("text", ""))
                    if t_low and (c_low == t_low or (len(c_low) >= 20 and c_low in t_low and len(c_low) >= len(t_low) * 0.75)):
                        reason = "copy_of_line"
                        break
            if reason:
                suspicious_codes.append((cid, cname, reason))

        # 4. Eksik alanlar (kategorisi/teması olmayan kodlar, kodu olmayan Quote satırları, kullanılmayan kodlar -> bilgi)
        uncategorized_codes = []
        unthemed_codes = []
        unused_codes = []
        for cid, cobj in ind["codes"].items():
            if len(coll["occ_by_code"].get(cid, [])) == 0:
                unused_codes.append((cid, cobj.get("name", "")))
            cat_id = cobj.get("category_id")
            if not cat_id or cat_id not in ind["categories"]:
                uncategorized_codes.append((cid, cobj.get("name", "")))
            else:
                th_id = ind["categories"][cat_id].get("theme_id")
                if not th_id or th_id not in ind["themes"]:
                    unthemed_codes.append((cid, cobj.get("name", ""), ind["categories"][cat_id].get("name", "")))

        # 5. Kod kitabı (tanımı veya örnek alıntısı eksik kodlar)
        codebook_missing = []
        for cid, cobj in ind["codes"].items():
            miss_def = not str(cobj.get("definition", "")).strip()
            miss_ex = len(cobj.get("example_quote_ids") or []) == 0
            if miss_def or miss_ex:
                codebook_missing.append((cid, cobj.get("name", ""), miss_def, miss_ex))

        # 6. Dağılım (tek katılımcıya dayanan kodlar; kodlanmış dosya sayısıyla)
        single_p_codes = []
        if len(coll["coded_files"]) > 1:
            for cid, cobj in ind["codes"].items():
                occs = coll["occ_by_code"].get(cid, [])
                p_occs = [o for o in occs if o.get("role") != "interviewer"]
                pset = {o["participant"] for o in p_occs}
                if len(pset) == 1:
                    single_p_codes.append((cid, cobj.get("name", ""), next(iter(pset)), len(p_occs)))

        return {
            "coll": coll,
            "spelling_variants": spelling_variants,
            "cross_level_same": cross_level_same,
            "suspicious_codes": suspicious_codes,
            "uncategorized_codes": uncategorized_codes,
            "unthemed_codes": unthemed_codes,
            "unused_codes": unused_codes,
            "untagged_quotes": coll["untagged_quotes"],
            "codebook_missing": codebook_missing,
            "single_p_codes": single_p_codes,
            "coded_files_count": len(coll["coded_files"]),
        }

    # ---- B5: Hierarchy Tree Builder (Direct from Data, Sorted by Participant then Block Count) ----
    def build_hierarchy_tree(self) -> dict:
        ind = self.ensure_schema()
        coll = self.collect_occurrences()
        audit = self.run_consistency_audit()

        warn_codes = set()
        for _, grp in audit["spelling_variants"]:
            for item_id, _, _ in grp:
                warn_codes.add(item_id)
        for cid, _, _ in audit["suspicious_codes"]:
            warn_codes.add(cid)
        for cid, _, _, _ in audit["codebook_missing"]:
            warn_codes.add(cid)
        for cid, _, _, _ in audit["single_p_codes"]:
            warn_codes.add(cid)

        themes_out = []
        # Map categories by theme_id
        cats_by_theme = {}
        ungrouped_cats = []
        for kid, kobj in ind["categories"].items():
            tid = kobj.get("theme_id")
            if tid and tid in ind["themes"]:
                cats_by_theme.setdefault(tid, []).append(kobj)
            else:
                ungrouped_cats.append(kobj)

        # Map codes by category_id
        codes_by_cat = {}
        ungrouped_codes = []
        for cid, cobj in ind["codes"].items():
            kid = cobj.get("category_id")
            if kid and kid in ind["categories"]:
                codes_by_cat.setdefault(kid, []).append(cobj)
            else:
                ungrouped_codes.append(cobj)

        def _code_node(cobj):
            cid = cobj["id"]
            occs = [o for o in coll["occ_by_code"].get(cid, []) if o.get("role") != "interviewer"]
            pset = {o["participant"] for o in occs}
            return {
                "id": cid,
                "name": cobj.get("name", ""),
                "definition": cobj.get("definition", ""),
                "occs": occs,
                "blocks": len(occs),
                "participants": len(pset),
                "p_set": pset,
                "warn": cid in warn_codes,
            }

        def _dedup_occs(occs_list: list) -> list:
            """Deduplicate occurrences by underlying segment so Category/Theme levels count each line once."""
            seen_segs = set()
            unique = []
            # Sort first so earliest / longest merged occurrence wins
            ordered = sorted(
                occs_list,
                key=lambda o: (o.get("iv_id", ""), float(o.get("start", 0.0)), int(o.get("seg_idx", 0)), -len(o.get("seg_ids") or [])),
            )
            for o in ordered:
                iv_id = o.get("iv_id", "")
                sids = o.get("seg_ids") or [o.get("seg_id") or f"{iv_id}_{o.get('seg_idx')}"]
                keys = [(iv_id, sid) for sid in sids]
                if any(k in seen_segs for k in keys):
                    continue
                seen_segs.update(keys)
                unique.append(o)
            return unique

        def _cat_node(kobj):
            kid = kobj["id"]
            c_nodes = [_code_node(c) for c in codes_by_cat.get(kid, [])]
            c_nodes.sort(key=lambda x: (-x["participants"], -x["blocks"], x["name"].lower()))
            all_occs = _dedup_occs([o for cn in c_nodes for o in cn["occs"]])
            pset = set().union(*(cn["p_set"] for cn in c_nodes)) if c_nodes else set()
            return {
                "id": kid,
                "name": kobj.get("name", ""),
                "codes": c_nodes,
                "occs": all_occs,
                "blocks": len(all_occs),
                "participants": len(pset),
                "p_set": pset,
                "warn": kid in warn_codes or any(cn["warn"] for cn in c_nodes),
            }

        for tid, tobj in ind["themes"].items():
            k_nodes = [_cat_node(k) for k in cats_by_theme.get(tid, [])]
            k_nodes.sort(key=lambda x: (-x["participants"], -x["blocks"], x["name"].lower()))
            all_occs = _dedup_occs([o for kn in k_nodes for o in kn["occs"]])
            pset = set().union(*(kn["p_set"] for kn in k_nodes)) if k_nodes else set()
            themes_out.append({
                "id": tid,
                "name": tobj.get("name", ""),
                "categories": k_nodes,
                "occs": all_occs,
                "blocks": len(all_occs),
                "participants": len(pset),
                "p_set": pset,
                "warn": tid in warn_codes or any(kn["warn"] for kn in k_nodes),
            })
        themes_out.sort(key=lambda x: (-x["participants"], -x["blocks"], x["name"].lower()))

        ung_cat_nodes = [_cat_node(k) for k in ungrouped_cats]
        ung_cat_nodes.sort(key=lambda x: (-x["participants"], -x["blocks"], x["name"].lower()))
        ung_code_nodes = [_code_node(c) for c in ungrouped_codes]
        ung_code_nodes.sort(key=lambda x: (-x["participants"], -x["blocks"], x["name"].lower()))

        return {
            "total_p": coll["total_p"],
            "all_participants": coll["all_participants"],
            "themes": themes_out,
            "ungrouped_categories": ung_cat_nodes,
            "ungrouped_codes": ung_code_nodes,
            "coll": coll,
        }

    # ---- Frequency Table (Frekans Tablosu) Data Builder ----
    def build_frequency_data(self, f_mode: str = "participants", include_ungrouped: bool = False, split_field: str = "", ungrouped_label: str = "Gruplanmamış", unspecified_label: str = "(Belirtilmemiş)") -> dict:
        """
        Build frequency table data using the exact same deduplicated occurrences as Theme Hierarchy & Matrix.
        - f_mode: 'participants' (unique participants) or 'blocks' (deduplicated blocks).
        - Sorting at every level: f descending, then alphabetical.
        - Category/Theme f is never the sum of child codes; it is computed from deduplicated occurrences.
        """
        tree = self.build_hierarchy_tree()
        coll = tree["coll"]
        coded_n = len(coll["coded_files"])

        # Total unique coded participant blocks across the dataset (consistent with Matrix)
        all_coded_seg_keys = set()
        for occ_list in coll["occ_by_code"].values():
            for o in occ_list:
                if o.get("role") != "interviewer":
                    iv_id = o.get("iv_id", "")
                    for sid in (o.get("seg_ids") or [o.get("seg_id") or f"{iv_id}_{o.get('seg_idx')}"]):
                        all_coded_seg_keys.add((iv_id, sid))
        total_blocks = len(all_coded_seg_keys)
        denom = coded_n if f_mode == "participants" else total_blocks

        def _nat_key(p: str):
            return [int(x) if x.isdigit() else x.lower() for x in re.split(r"(\d+)", str(p or ""))]

        def _sort_key(node: dict):
            val = node["participants"] if f_mode == "participants" else node["blocks"]
            return (-val, str(node.get("name", "")).lower())

        # Profile split values
        participants_meta = self.mgr.data.get("participants", {}) or {}
        split_vals = []
        if split_field:
            vals_seen = set()
            has_unspec = False
            for pcode in coll["coded_participants"]:
                prec = participants_meta.get(pcode) or {}
                pv = str((prec.get("fields") or {}).get(split_field, prec.get(split_field, "")) or "").strip()
                if pv:
                    vals_seen.add(pv)
                else:
                    has_unspec = True
            split_vals = sorted(vals_seen, key=lambda x: x.lower())
            if has_unspec:
                split_vals.append(unspecified_label)

        def _p_split_val(pcode: str) -> str:
            prec = participants_meta.get(pcode) or {}
            pv = str((prec.get("fields") or {}).get(split_field, prec.get(split_field, "")) or "").strip()
            return pv if pv else unspecified_label

        def _calc_metrics(occs: list) -> dict:
            if f_mode == "participants":
                f_val = len({o["participant"] for o in occs})
            else:
                f_val = len(occs)
            pct = round((f_val / denom) * 100.0, 1) if denom > 0 else 0.0
            pcs = sorted({o["participant"] for o in occs}, key=_nat_key)
            split_counts = {}
            split_pcs = {}
            if split_field:
                for pv in split_vals:
                    pv_occs = [o for o in occs if _p_split_val(o["participant"]) == pv]
                    split_counts[pv] = len({o["participant"] for o in pv_occs}) if f_mode == "participants" else len(pv_occs)
                    pv_p = sorted({o["participant"] for o in pv_occs}, key=_nat_key)
                    if pv_p:
                        split_pcs[pv] = pv_p
                p_str = " | ".join(f"{pv}: {', '.join(plist)}" for pv, plist in split_pcs.items())
            else:
                p_str = ", ".join(pcs)
            return {
                "f": f_val,
                "pct": pct,
                "participants": pcs,
                "participants_str": p_str,
                "split_counts": split_counts,
                "occs": occs,
            }

        themes_sorted = sorted(tree["themes"], key=_sort_key)
        theme_tables = []
        for tn in themes_sorted:
            t_met = _calc_metrics(tn["occs"])
            if t_met["f"] <= 0:
                continue
            t_rows = []
            # Theme summary row (with its own f, %, participants)
            t_rows.append({
                "row_type": "theme",
                "theme": tn["name"],
                "theme_disp": tn["name"],
                "category": "",
                "category_disp": "",
                "code": "",
                "code_id": "",
                **t_met,
            })
            cats_sorted = sorted(tn["categories"], key=_sort_key)
            for kn in cats_sorted:
                k_met = _calc_metrics(kn["occs"])
                if k_met["f"] <= 0:
                    continue
                codes_sorted = [cn for cn in sorted(kn["codes"], key=_sort_key) if len(cn["occs"]) > 0]
                if not codes_sorted:
                    continue
                # Category summary row (with its own f, %, participants)
                t_rows.append({
                    "row_type": "category",
                    "theme": tn["name"],
                    "theme_disp": "",
                    "category": kn["name"],
                    "category_disp": kn["name"],
                    "code": "",
                    "code_id": "",
                    **k_met,
                })
                for cn in codes_sorted:
                    c_met = _calc_metrics(cn["occs"])
                    if c_met["f"] <= 0:
                        continue
                    t_rows.append({
                        "row_type": "code",
                        "theme": tn["name"],
                        "theme_disp": "",
                        "category": kn["name"],
                        "category_disp": "",
                        "code": cn["name"],
                        "code_id": cn["id"],
                        "theme_f": t_met["f"],
                        "cat_f": k_met["f"],
                        **c_met,
                    })
            if len(t_rows) > 1:
                theme_tables.append({
                    "theme_id": tn["id"],
                    "theme_name": tn["name"],
                    "theme_metrics": t_met,
                    "rows": t_rows,
                })

        ungrouped_codes = [cn for cn in sorted(tree["ungrouped_codes"], key=_sort_key) if len(cn["occs"]) > 0]
        ungrouped_count = len(ungrouped_codes)
        if include_ungrouped and ungrouped_codes:
            u_rows = []
            first_u = True
            for cn in ungrouped_codes:
                c_met = _calc_metrics(cn["occs"])
                u_rows.append({
                    "row_type": "code",
                    "theme": ungrouped_label,
                    "theme_disp": ungrouped_label if first_u else "",
                    "category": "-",
                    "category_disp": "-" if first_u else "",
                    "code": cn["name"],
                    "code_id": cn["id"],
                    **c_met,
                })
                first_u = False
            theme_tables.append({
                "theme_id": "_ungrouped",
                "theme_name": ungrouped_label,
                "theme_metrics": None,
                "rows": u_rows,
            })

        au = self.run_consistency_audit()
        audit_warn_count = len(au["spelling_variants"]) + len(au["cross_level_same"])

        return {
            "f_mode": f_mode,
            "coded_n": coded_n,
            "total_blocks": total_blocks,
            "denom": denom,
            "split_field": split_field,
            "split_vals": split_vals,
            "theme_tables": theme_tables,
            "ungrouped_count": ungrouped_count,
            "include_ungrouped": include_ungrouped,
            "audit_warn_count": audit_warn_count,
        }

    # ---- Intercoder Agreement (Kodlayıcı Uyumu) Helpers ----
    def resolve_code_name(self, raw_name: str):
        """Normalize (whitespace + Turkish I/ı case-fold) and resolve via current codes or aliases."""
        norm = re.sub(r"\s+", " ", self.mgr._tr_lower(raw_name)).strip()
        if not norm:
            return None
        ind = self.ensure_schema()
        for cid, cobj in ind["codes"].items():
            c_norm = re.sub(r"\s+", " ", self.mgr._tr_lower(cobj.get("name", ""))).strip()
            if c_norm == norm:
                return cid
        aliases = ind.get("code_aliases") or {}
        if norm in aliases and aliases[norm] in ind["codes"]:
            return aliases[norm]
        return None

    def export_intercoder_excel(self, iv_ids: list, out_path: str) -> str:
        import openpyxl
        from openpyxl.worksheet.datavalidation import DataValidation

        ind = self.ensure_schema()
        wb = openpyxl.Workbook()
        ws1 = wb.active
        ws1.title = "Kodlama"
        ws1.append(["Satır no", "Zaman", "Konuşmacı", "Metin", "Kod"])

        multi = len(iv_ids) > 1
        iv_map = {iv["id"]: iv for iv in self.mgr.data.get("interviews", [])}
        for iv_id in iv_ids:
            iv = iv_map.get(iv_id)
            if not iv:
                continue
            iv_codes = [c for c in iv.get("participant_codes", []) if c] or [iv_id]
            primary_p = iv_codes[0]
            segs = self.mgr.load_interview_transcript(iv)
            for s_idx, s in enumerate(segs):
                spk = str(s.get("speaker", "") or primary_p).strip()
                if self.mgr.get_speaker_role(iv, spk) == "interviewer":
                    continue
                row_no = f"{iv_id}:{s_idx + 1}" if multi else (s_idx + 1)
                ts = _fmt_hms(float(s.get("start") or 0.0))
                txt = str(s.get("text", "")).strip()
                # Participant code only (no real names, no profile fields)
                ws1.append([row_no, ts, primary_p, txt, ""])

        ws2 = wb.create_sheet("Kod Kitabı")
        ws2.append(["Kod", "Tanım", "Dahil Etme", "Hariç Tutma", "Örnek Alıntı"])
        coll = self.collect_occurrences()
        sorted_codes = sorted(ind["codes"].values(), key=lambda c: c.get("name", "").lower())
        for cobj in sorted_codes:
            cid = cobj["id"]
            occs = [o for o in coll["occ_by_code"].get(cid, []) if o.get("role") != "interviewer"]
            ex_set = set(cobj.get("example_quote_ids") or [])
            ex_texts = [f"[{o['participant']} · {o['ts']}] {o['text']}" for o in occs if o["seg_id"] in ex_set]
            ws2.append([
                cobj.get("name", ""),
                cobj.get("definition", ""),
                cobj.get("inclusion", ""),
                cobj.get("exclusion", ""),
                "\n".join(ex_texts),
            ])

        if sorted_codes and ws1.max_row >= 2:
            dv = DataValidation(
                type="list",
                formula1=f"='Kod Kitabı'!$A$2:$A${len(sorted_codes) + 1}",
                allow_blank=True,
                errorStyle="warning",
            )
            ws1.add_data_validation(dv)
            dv.add(f"E2:E{ws1.max_row}")

        wb.save(out_path)
        return out_path

    def import_intercoder_excel(self, xlsx_path: str, default_iv_id: str = "") -> dict:
        import openpyxl

        ind = self.ensure_schema()
        wb = openpyxl.load_workbook(xlsx_path, data_only=True)
        ws = wb["Kodlama"] if "Kodlama" in wb.sheetnames else wb.active

        coder2_by_iv = {}
        unknown_names = []
        unknown_seen = set()
        matched_rows = 0

        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row:
                continue
            row_no = row[0] if len(row) > 0 else None
            kod_cell = row[4] if len(row) > 4 else ""
            if row_no is None:
                continue
            raw_no = str(row_no).strip()
            if ":" in raw_no:
                iv_id, idx_s = raw_no.split(":", 1)
                iv_id = iv_id.strip()
            else:
                iv_id = default_iv_id
                idx_s = raw_no
            try:
                seg_idx = int(float(idx_s)) - 1
            except Exception:
                continue
            if not iv_id or seg_idx < 0:
                continue

            matched_rows += 1
            raw_codes = [x.strip() for x in str(kod_cell or "").split(",") if x.strip()]
            resolved_cids = []
            for rc in raw_codes:
                cid = self.resolve_code_name(rc)
                if cid:
                    if cid not in resolved_cids:
                        resolved_cids.append(cid)
                else:
                    norm_u = self.mgr._tr_lower(rc)
                    if norm_u not in unknown_seen:
                        unknown_seen.add(norm_u)
                        unknown_names.append(rc)
                    resolved_cids.append(f"__RAW__:{rc}")
            if resolved_cids:
                coder2_by_iv.setdefault(iv_id, {})[str(seg_idx)] = resolved_cids

        ic = ind["intercoder"]
        ic["coder2_by_iv"] = coder2_by_iv
        ic["unknown_names"] = unknown_names
        self.mgr.save()
        return self.compute_intercoder_agreement()

    def compute_intercoder_agreement(self) -> dict:
        ind = self.ensure_schema()
        ic = ind["intercoder"]
        coder2_by_iv = ic.get("coder2_by_iv") or {}
        codes = ind["codes"]

        agree = 0
        disagree = 0
        per_code = {}  # cid -> {"name", "both", "c1_only", "c2_only"}
        disagree_rows = []

        def _ensure_pc(key_id, disp_name):
            if key_id not in per_code:
                per_code[key_id] = {"name": disp_name, "both": 0, "c1_only": 0, "c2_only": 0}

        def _label_set(c_set):
            out = []
            for c in sorted(c_set):
                if c in codes:
                    out.append(codes[c]["name"])
                elif str(c).startswith("__RAW__:"):
                    out.append(str(c)[8:])
            return ", ".join(out) or "-"

        for iv in self.mgr.data.get("interviews", []):
            iv_id = iv["id"]
            c2_map = coder2_by_iv.get(iv_id, {})
            segs = self.mgr.load_interview_transcript(iv)
            for s_idx, s in enumerate(segs):
                c1_set = {c for c in (s.get("codes") or []) if c in codes}
                raw_c2 = c2_map.get(str(s_idx), [])
                c2_set = set()
                for item in raw_c2:
                    if item in codes:
                        c2_set.add(item)
                    elif str(item).startswith("__RAW__:"):
                        # Re-resolve in case Codebook was updated
                        r_cid = self.resolve_code_name(str(item)[8:])
                        c2_set.add(r_cid if r_cid else item)
                    else:
                        r_cid = self.resolve_code_name(str(item))
                        if r_cid:
                            c2_set.add(r_cid)

                if not c1_set and not c2_set:
                    continue

                if c1_set == c2_set:
                    agree += 1
                else:
                    disagree += 1
                    disagree_rows.append({
                        "iv_id": iv_id,
                        "seg_idx": s_idx,
                        "ts": _fmt_hms(float(s.get("start") or 0.0)),
                        "text": str(s.get("text", "")).strip(),
                        "c1_label": _label_set(c1_set),
                        "c2_label": _label_set(c2_set),
                    })

                for cid in (c1_set | c2_set):
                    nm = codes[cid]["name"] if cid in codes else str(cid).replace("__RAW__:", "")
                    _ensure_pc(cid, nm)
                    if cid in c1_set and cid in c2_set:
                        per_code[cid]["both"] += 1
                    elif cid in c1_set:
                        per_code[cid]["c1_only"] += 1
                    else:
                        per_code[cid]["c2_only"] += 1

        total = agree + disagree
        pct = round((agree / total) * 100.0, 1) if total > 0 else 0.0
        now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")

        per_code_rows = []
        for cid, st in sorted(per_code.items(), key=lambda kv: kv[1]["name"].lower()):
            ctot = st["both"] + st["c1_only"] + st["c2_only"]
            cpct = round((st["both"] / ctot) * 100.0, 1) if ctot > 0 else 0.0
            per_code_rows.append({
                "name": st["name"],
                "both": st["both"],
                "c1_only": st["c1_only"],
                "c2_only": st["c2_only"],
                "pct": cpct,
            })

        res = {
            "date": now_str,
            "total": total,
            "agree": agree,
            "disagree": disagree,
            "pct": pct,
            "per_code": per_code_rows,
            "disagree_rows": disagree_rows,
            "unknown_names": list(ic.get("unknown_names") or []),
        }
        if total > 0 and not ic.get("first_calc"):
            ic["first_calc"] = {"date": now_str, "total": total, "agree": agree, "disagree": disagree, "pct": pct}
        ic["latest_calc"] = {"date": now_str, "total": total, "agree": agree, "disagree": disagree, "pct": pct}
        self.mgr.save()
        res["first_calc"] = ic.get("first_calc")
        return res


class InductiveAQDAWorkspace(ctk.CTkFrame):
    """6-tab Content (Inductive) Qualitative Analysis Workspace (B1-B6)."""

    def __init__(self, parent, panel, focus_code_id: str = None):
        super().__init__(parent, fg_color="transparent")
        self.panel = panel
        self.mgr = panel.mgr
        self.L = panel.L
        self.engine = InductiveEngine(self.mgr)
        self.engine.ensure_schema()

        self._active_subtab = "workshop"
        self._selected_code_ids = set()
        self._workshop_focus_code_id = focus_code_id
        self._cb_selected_cid = None
        self._ai_panel_open = False
        self._ai_suggestions = []  # list of dicts
        self._drag_payload = None
        self._drag_ghost = None
        self._matrix_expanded_themes = set()
        self._matrix_level = "theme"
        self._matrix_group_field = ""
        self._matrix_heatmap = True
        self._matrix_view = "matrix"  # "matrix" or "frequency"
        self._matrix_cell_mode = "count"  # "count" or "summary"
        self._freq_f_mode = "participants"  # "participants" or "blocks"
        self._freq_layout = "per_theme"  # "per_theme" or "single"
        self._freq_include_ungrouped = False
        self._freq_split_field = ""
        self._freq_cols = {"theme": True, "category": True, "code": True, "f": True, "pct": True, "participants": True}
        self._findings_freq_tables = True

        self._build_ui()
        if focus_code_id:
            self._switch_subtab("workshop")
        else:
            self._switch_subtab("workshop")

    def _build_ui(self):
        # Top sub-tab bar (6 or 7 tabs depending on intercoder_enabled) + Exports
        for w in self.winfo_children():
            w.destroy()
        nav = ctk.CTkFrame(self, fg_color="#FFFFFF", corner_radius=10, border_width=1, border_color="#E2E8F0")
        nav.pack(fill="x", padx=4, pady=(0, 6))

        tabs_row = ctk.CTkFrame(nav, fg_color="transparent")
        tabs_row.pack(fill="x", padx=8, pady=(6, 2))

        ic_on = bool(self.mgr.data.get("intercoder_enabled", False))
        self._subtab_btns = {}
        if ic_on:
            subtabs = [
                ("workshop", self.L("1- Kod Atölyesi", "1- Code Workshop", "1- Code-Werkstatt"), "#4F46E5"),
                ("codebook", self.L("2- Kod Kitabı", "2- Codebook", "2- Codebuch"), "#059669"),
                ("audit", self.L("3- Consistency Audit", "3- Consistency Audit", "3- Konsistenzprüfung"), "#D97706"),
                ("intercoder", self.L("4- Kodlayıcı Uyumu", "4- Intercoder Agreement", "4- Codierer-Übereinstimmung"), "#B45309"),
                ("hierarchy", self.L("5- Tema Hiyerarşisi", "5- Theme Hierarchy", "5- Themen-Hierarchie"), "#7C3AED"),
                ("matrix", self.L("6- Matris", "6- Matrix", "6- Matrix"), "#0F766E"),
                ("findings", self.L("7- Bulgular İskeleti", "7- Findings Skeleton", "7- Ergebnisstruktur"), "#2563EB"),
            ]
        else:
            subtabs = [
                ("workshop", self.L("1- Kod Atölyesi", "1- Code Workshop", "1- Code-Werkstatt"), "#4F46E5"),
                ("codebook", self.L("2- Kod Kitabı", "2- Codebook", "2- Codebuch"), "#059669"),
                ("audit", self.L("3- Consistency Audit", "3- Consistency Audit", "3- Konsistenzprüfung"), "#D97706"),
                ("hierarchy", self.L("4- Tema Hiyerarşisi", "4- Theme Hierarchy", "4- Themen-Hierarchie"), "#7C3AED"),
                ("matrix", self.L("5- Matris", "5- Matrix", "5- Matrix"), "#0F766E"),
                ("findings", self.L("6- Bulgular İskeleti", "6- Findings Skeleton", "6- Ergebnisstruktur"), "#2563EB"),
            ]
        for key, lbl, col in subtabs:
            b = ctk.CTkButton(
                tabs_row, text=lbl, height=32, fg_color=col, font=ctk.CTkFont(size=11, weight="bold"),
                command=lambda k=key: self._switch_subtab(k),
            )
            b.pack(side="left", padx=2)
            self._subtab_btns[key] = (b, col)

        # Status + Export buttons row
        exp_row = ctk.CTkFrame(nav, fg_color="transparent")
        exp_row.pack(fill="x", padx=8, pady=(2, 6))

        self.status_lbl = ctk.CTkLabel(exp_row, text="", font=ctk.CTkFont(size=11, weight="bold"), text_color="#334155")
        self.status_lbl.pack(side="left", padx=4)

        ctk.CTkButton(
            exp_row, text="📦 REFI-QDA (.qdpx)", height=28, fg_color="#0F766E",
            font=ctk.CTkFont(size=11, weight="bold"), command=self._export_refi_qda,
        ).pack(side="right", padx=2)
        ctk.CTkButton(
            exp_row, text="📗 Excel (.xlsx)", height=28, fg_color="#059669",
            font=ctk.CTkFont(size=11, weight="bold"), command=self._export_active_excel,
        ).pack(side="right", padx=2)
        ctk.CTkButton(
            exp_row, text="📘 Word (.docx)", height=28, fg_color="#1D4ED8",
            font=ctk.CTkFont(size=11, weight="bold"), command=self._export_active_docx,
        ).pack(side="right", padx=2)

        self.stage = ctk.CTkFrame(self, fg_color="#FFFFFF", corner_radius=10, border_width=1, border_color="#CBD5E1")
        self.stage.pack(fill="both", expand=True, padx=4, pady=(0, 4))

    def _switch_subtab(self, key: str):
        self._active_subtab = key
        self.engine.prune_unused_codes()
        for k, (btn, col) in self._subtab_btns.items():
            btn.configure(fg_color=col if k == key else "#64748B")
        for w in self.stage.winfo_children():
            w.destroy()
        if key == "workshop":
            self._render_workshop()
        elif key == "codebook":
            self._render_codebook()
        elif key == "audit":
            self._render_audit()
        elif key == "intercoder":
            self._render_intercoder()
        elif key == "hierarchy":
            self._render_hierarchy()
        elif key == "matrix":
            self._render_matrix()
        elif key == "findings":
            self._render_findings()
        if hasattr(self.panel, "_apply_pal_recursive"):
            self.panel._apply_pal_recursive(self)

    def _go_to_studio_line(self, iv_id: str, seg_idx: int):
        self.panel._active_iv_id = iv_id
        self.panel._switch_tab("studio")
        if hasattr(self.panel, "st_iv_var"):
            self.panel.st_iv_var.set(iv_id)
            self.panel._load_studio_blocks()
            page_sz = getattr(self.panel, "_studio_page_size", 50)
            self.panel._studio_page = max(0, seg_idx // page_sz)
            self.panel._studio_selected_indices = {seg_idx}
            self.panel._render_studio_page()

    # =========================================================================
    # TAB 1: KOD ATÖLYESİ (B2)
    # =========================================================================
    def _render_workshop(self):
        ind = self.engine.ensure_schema()
        coll = self.engine.collect_occurrences()

        top = ctk.CTkFrame(self.stage, fg_color="#F8FAFC", corner_radius=8)
        top.pack(fill="x", padx=8, pady=6)
        ctk.CTkLabel(
            top,
            text=self.L("🛠 Kod Atölyesi — Kodları birleştirin, kategorilere ve temalara sürükleyip bırakın.", "🛠 Code Workshop — Merge codes and drag-drop into categories & themes.", "🛠 Code-Werkstatt"),
            font=ctk.CTkFont(size=12, weight="bold"), text_color="#0F172A",
        ).pack(side="left", padx=10, pady=6)

        ctk.CTkButton(
            top,
            text=self.L("🤖 AI Öneri Paneli", "🤖 AI Suggestions", "🤖 KI-Vorschläge") + (" ▲" if self._ai_panel_open else " ▼"),
            height=28, fg_color="#7C3AED", hover_color="#6D28D9", font=ctk.CTkFont(size=11, weight="bold"),
            command=self._toggle_ai_panel,
        ).pack(side="right", padx=8, pady=5)

        body = ctk.CTkFrame(self.stage, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        # Left column: Codes list + Merge + Ungrouped Codes
        left_col = ctk.CTkFrame(body, fg_color="#F8FAFC", width=360, corner_radius=8, border_width=1, border_color="#CBD5E1")
        left_col.pack(side="left", fill="y", padx=(0, 6))
        left_col.pack_propagate(False)

        # Center column: Categories & Themes (drop targets)
        mid_col = ctk.CTkFrame(body, fg_color="#FFFFFF", corner_radius=8, border_width=1, border_color="#CBD5E1")
        mid_col.pack(side="left", fill="both", expand=True, padx=(0, 6 if self._ai_panel_open else 0))

        # Right column (optional collapsible AI panel)
        if self._ai_panel_open:
            ai_col = ctk.CTkFrame(body, fg_color="#FAF5FF", width=350, corner_radius=8, border_width=1, border_color="#DDD6FE")
            ai_col.pack(side="right", fill="y")
            ai_col.pack_propagate(False)
            self._render_ai_panel(ai_col)

        # --- Left Column Content ---
        ctk.CTkLabel(left_col, text=self.L("📋 Tüm Kodlar (Kullanım · Katılımcı)", "📋 All Codes (Blocks · Participants)", "📋 Alle Codes"), font=ctk.CTkFont(size=12, weight="bold"), text_color="#1E3A8A").pack(anchor="w", padx=10, pady=(8, 4))

        code_scroll = ctk.CTkScrollableFrame(left_col, fg_color="#FFFFFF", height=250)
        code_scroll.pack(fill="both", expand=True, padx=8, pady=(0, 6))

        codes_sorted = sorted(
            ind["codes"].values(),
            key=lambda c: (-len(coll["occ_by_code"].get(c["id"], [])), c.get("name", "").lower()),
        )

        drop_targets = []  # [(widget, kind, target_id, orig_bg, orig_bd)]

        def _clear_drag_ghost():
            if self._drag_ghost is not None:
                try:
                    self._drag_ghost.destroy()
                except Exception:
                    pass
                self._drag_ghost = None

        def _start_drag(ev, cid, cname):
            _clear_drag_ghost()
            self._drag_payload = ("code", cid, cname)
            try:
                g = ctk.CTkToplevel(self)
                g.wm_overrideredirect(True)
                g.attributes("-topmost", True)
                g.wm_geometry(f"+{ev.x_root + 12}+{ev.y_root + 10}")
                ctk.CTkLabel(
                    g, text=f"🏷️ {cname}", fg_color="#1E3A8A", text_color="#FFFFFF",
                    corner_radius=6, padx=8, pady=4, font=ctk.CTkFont(size=11, weight="bold"),
                ).pack()
                self._drag_ghost = g
            except Exception:
                self._drag_ghost = None

        def _motion_drag(ev):
            if not self._drag_payload:
                return
            if self._drag_ghost is not None:
                try:
                    self._drag_ghost.wm_geometry(f"+{ev.x_root + 12}+{ev.y_root + 10}")
                except Exception:
                    pass
            rx, ry = ev.x_root, ev.y_root
            for w, _, _, obg, obd in drop_targets:
                try:
                    wx, wy = w.winfo_rootx(), w.winfo_rooty()
                    ww, wh = w.winfo_width(), w.winfo_height()
                    if wx <= rx <= wx + ww and wy <= ry <= wy + wh:
                        w.configure(fg_color="#EFF6FF", border_color="#3B82F6")
                    else:
                        w.configure(fg_color=obg, border_color=obd)
                except Exception:
                    pass

        def _end_drag(ev):
            _clear_drag_ghost()
            if not self._drag_payload:
                return
            kind, item_id, _ = self._drag_payload
            self._drag_payload = None
            rx, ry = ev.x_root, ev.y_root
            for w, t_kind, t_id, obg, obd in drop_targets:
                try:
                    w.configure(fg_color=obg, border_color=obd)
                    wx, wy = w.winfo_rootx(), w.winfo_rooty()
                    ww, wh = w.winfo_width(), w.winfo_height()
                    if wx <= rx <= wx + ww and wy <= ry <= wy + wh:
                        if kind == "code" and t_kind == "category":
                            self.engine.assign_code_to_category(item_id, t_id)
                            self._render_workshop_refresh()
                            return
                        if kind == "code" and t_kind == "ungrouped":
                            self.engine.assign_code_to_category(item_id, None)
                            self._render_workshop_refresh()
                            return
                except Exception:
                    pass

        for cobj in codes_sorted:
            cid = cobj["id"]
            occs = [o for o in coll["occ_by_code"].get(cid, []) if o.get("role") != "interviewer"]
            p_cnt = len({o["participant"] for o in occs})
            is_focus = (cid == self._workshop_focus_code_id)
            row = ctk.CTkFrame(code_scroll, fg_color="#DBEAFE" if is_focus else "#F8FAFC", corner_radius=6, border_width=1, border_color="#3B82F6" if is_focus else "#E2E8F0")
            row.pack(fill="x", pady=2, padx=2)

            v = ctk.BooleanVar(value=(cid in self._selected_code_ids))

            def _tog_c(c_id=cid, var=v):
                if var.get():
                    self._selected_code_ids.add(c_id)
                else:
                    self._selected_code_ids.discard(c_id)

            ctk.CTkCheckBox(row, text="", variable=v, width=22, command=_tog_c).pack(side="left", padx=(4, 2), pady=4)
            cname_disp = cobj["name"] if len(cobj["name"]) <= 22 else cobj["name"][:21] + "…"
            lbl_txt = f"{cname_disp} ({len(occs)}·{p_cnt}K)"
            lbl = ctk.CTkLabel(row, text=lbl_txt, font=ctk.CTkFont(size=11, weight="bold"), text_color="#0F172A", anchor="w", cursor="hand2")
            lbl.pack(side="left", fill="x", expand=True, padx=2)
            lbl.bind("<ButtonPress-1>", lambda ev, c=cid, nm=cobj["name"]: _start_drag(ev, c, nm))
            lbl.bind("<B1-Motion>", _motion_drag)
            lbl.bind("<ButtonRelease-1>", _end_drag)

            def _del_code(c_id=cid, c_name=cobj["name"], n_occ=len(occs), has_def=bool(str(cobj.get("definition", "")).strip())):
                if n_occ > 0 or has_def:
                    if not messagebox.askyesno(
                        self.L("Kodu Sil", "Delete Code", "Code löschen"),
                        self.L(
                            f"'{c_name}' kodu silinsin mi? ({n_occ} alıntıdan da kaldırılacak.)",
                            f"Delete code '{c_name}'? (It will also be removed from {n_occ} occurrence(s).)",
                            f"Code '{c_name}' löschen? (Wird aus {n_occ} Stellen entfernt.)",
                        ),
                    ):
                        return
                self.engine.delete_code(c_id)
                self._selected_code_ids.discard(c_id)
                if self._workshop_focus_code_id == c_id:
                    self._workshop_focus_code_id = None
                self._switch_subtab("workshop")

            ctk.CTkButton(
                row, text="×", width=20, height=20, fg_color="transparent", hover_color="#FEE2E2",
                text_color="#DC2626", font=ctk.CTkFont(size=12, weight="bold"), command=_del_code,
            ).pack(side="right", padx=(2, 4))

            cat_lbl = self.mgr.get_code_category_theme_label(cid) or self.L("Gruplanmamış", "Ungrouped", "Ungruppiert")
            if len(cat_lbl) > 18:
                cat_lbl = cat_lbl[:17] + "…"
            ctk.CTkLabel(row, text=cat_lbl, width=112, anchor="w", font=ctk.CTkFont(size=9), text_color="#64748B").pack(side="right", padx=(2, 2))

        # Merge + Assign controls (NO internal IDs shown in dropdowns)
        act_fr = ctk.CTkFrame(left_col, fg_color="#EEF2FF", corner_radius=8)
        act_fr.pack(fill="x", padx=8, pady=(0, 6))

        def _merge_selected():
            sel = [cid for cid in self._selected_code_ids if cid in ind["codes"]]
            if len(sel) < 2:
                messagebox.showinfo(self.L("Birleştirme", "Merge", "Zusammenführen"), self.L("Birleştirmek için en az 2 kod işaretleyin.", "Select at least 2 codes to merge.", "Mindestens 2 Codes auswählen."))
                return
            names = [ind["codes"][c]["name"] for c in sel]
            dlg = ctk.CTkInputDialog(
                text=self.L(f"Hedef kod adını yazın ({', '.join(names)}):", f"Enter target code name ({', '.join(names)}):", f"Ziel-Codename ({', '.join(names)}):"),
                title=self.L("Kodları Birleştir", "Merge Codes", "Codes zusammenführen"),
            )
            tgt_name = (dlg.get_input() or "").strip()
            if not tgt_name:
                return
            tgt_id = next((c for c in sel if self.mgr._tr_lower(ind["codes"][c]["name"]) == self.mgr._tr_lower(tgt_name)), None)
            if not tgt_id:
                tgt_id = self.mgr.get_or_create_inductive_code(tgt_name)
            self.engine.push_undo("merge_codes")
            self.mgr.merge_inductive_codes(sel, tgt_id)
            self._selected_code_ids.clear()
            self._switch_subtab("workshop")

        ctk.CTkButton(act_fr, text=self.L("🔀 Seçili Kodları Birleştir", "🔀 Merge Selected Codes", "🔀 Ausgewählte zusammenführen"), height=28, fg_color="#4F46E5", font=ctk.CTkFont(size=11, weight="bold"), command=_merge_selected).pack(fill="x", padx=8, pady=(6, 4))

        cat_name_to_id = {k["name"]: k["id"] for k in ind["categories"].values()}
        cat_choices = list(cat_name_to_id.keys()) or [self.L("(Önce kategori oluşturun)", "(Create category first)", "(Kategorie erstellen)")]
        cat_assign_var = ctk.StringVar(value=cat_choices[0])
        assign_row = ctk.CTkFrame(act_fr, fg_color="transparent")
        assign_row.pack(fill="x", padx=8, pady=(0, 6))
        ctk.CTkOptionMenu(assign_row, variable=cat_assign_var, values=cat_choices, width=180, height=26, font=ctk.CTkFont(size=11)).pack(side="left", fill="x", expand=True, padx=(0, 4))

        def _assign_selected_to_cat():
            sel = [cid for cid in self._selected_code_ids if cid in ind["codes"]]
            kid = cat_name_to_id.get(cat_assign_var.get())
            if not sel or not kid:
                return
            for cid in sel:
                self.engine.assign_code_to_category(cid, kid)
            self._selected_code_ids.clear()
            self._switch_subtab("workshop")

        ctk.CTkButton(assign_row, text=self.L("Kategoriye Ata", "Assign", "Zuweisen"), width=95, height=26, fg_color="#0F766E", font=ctk.CTkFont(size=11, weight="bold"), command=_assign_selected_to_cat).pack(side="right")

        # Ungrouped codes box (also acts as drop target to unassign)
        ung_codes = [c for c in codes_sorted if not c.get("category_id") or c.get("category_id") not in ind["categories"]]
        ung_fr = ctk.CTkFrame(left_col, fg_color="#FFFBEB", corner_radius=8, border_width=1, border_color="#FDE68A")
        ung_fr.pack(fill="x", padx=8, pady=(0, 8))
        drop_targets.append((ung_fr, "ungrouped", None, "#FFFBEB", "#FDE68A"))
        ctk.CTkLabel(ung_fr, text=self.L(f"📦 Gruplanmamış Kodlar ({len(ung_codes)})", f"📦 Ungrouped Codes ({len(ung_codes)})", f"📦 Ungruppierte Codes ({len(ung_codes)})"), font=ctk.CTkFont(size=11, weight="bold"), text_color="#92400E").pack(anchor="w", padx=8, pady=(5, 2))
        ung_txt = ", ".join(c["name"] for c in ung_codes[:15]) or self.L("✓ Tüm kodlar kategorilere atandı.", "✓ All codes are categorized.", "✓ Alle Codes kategorisiert.")
        ctk.CTkLabel(ung_fr, text=ung_txt, font=ctk.CTkFont(size=10), text_color="#78350F", wraplength=330, justify="left").pack(anchor="w", padx=8, pady=(0, 6))

        # --- Center Column: Themes & Categories Creation + Drop Targets ---
        add_bar = ctk.CTkFrame(mid_col, fg_color="#F1F5F9", corner_radius=8)
        add_bar.pack(fill="x", padx=8, pady=8)

        new_th_e = ctk.CTkEntry(add_bar, width=150, height=28, placeholder_text=self.L("Yeni Tema adı...", "New Theme name...", "Neues Thema..."), fg_color="#FFFFFF")
        new_th_e.pack(side="left", padx=(8, 4), pady=6)

        def _add_th():
            nm = new_th_e.get().strip()
            if nm:
                self.engine.create_theme(nm)
                new_th_e.delete(0, "end")
                self._switch_subtab("workshop")

        ctk.CTkButton(add_bar, text=self.L("+ Tema", "+ Theme", "+ Thema"), width=70, height=28, fg_color="#7C3AED", font=ctk.CTkFont(size=11, weight="bold"), command=_add_th).pack(side="left", padx=(0, 10))

        new_cat_e = ctk.CTkEntry(add_bar, width=150, height=28, placeholder_text=self.L("Yeni Kategori adı...", "New Category name...", "Neue Kategorie..."), fg_color="#FFFFFF")
        new_cat_e.pack(side="left", padx=(0, 4), pady=6)
        theme_name_to_id = {t["name"]: t["id"] for t in ind["themes"].values()}
        no_th_lbl = self.L("(Temasız)", "(No Theme)", "(Ohne Thema)")
        th_opts = [no_th_lbl] + list(theme_name_to_id.keys())
        th_pick_var = ctk.StringVar(value=th_opts[0])
        ctk.CTkOptionMenu(add_bar, variable=th_pick_var, values=th_opts, width=125, height=28, font=ctk.CTkFont(size=11)).pack(side="left", padx=(0, 4))

        def _add_cat():
            nm = new_cat_e.get().strip()
            if not nm:
                return
            tid = theme_name_to_id.get(th_pick_var.get())
            self.engine.create_category(nm, theme_id=tid)
            new_cat_e.delete(0, "end")
            self._switch_subtab("workshop")

        ctk.CTkButton(add_bar, text=self.L("+ Kategori", "+ Category", "+ Kategorie"), width=85, height=28, fg_color="#0F766E", font=ctk.CTkFont(size=11, weight="bold"), command=_add_cat).pack(side="left")

        mid_scroll = ctk.CTkScrollableFrame(mid_col, fg_color="#FFFFFF")
        mid_scroll.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        # Render Themes and Categories as drop zones
        def _render_cat_box(parent_fr, kobj):
            kid = kobj["id"]
            c_box = ctk.CTkFrame(parent_fr, fg_color="#F8FAFC", corner_radius=8, border_width=1, border_color="#CBD5E1")
            c_box.pack(fill="x", padx=10, pady=3)
            drop_targets.append((c_box, "category", kid, "#F8FAFC", "#CBD5E1"))

            c_hdr = ctk.CTkFrame(c_box, fg_color="transparent")
            c_hdr.pack(fill="x", padx=8, pady=(4, 2))
            ctk.CTkLabel(c_hdr, text=f"📁 {kobj['name']}", font=ctk.CTkFont(size=11, weight="bold"), text_color="#0F766E").pack(side="left")

            # Allow changing category's theme (no IDs shown)
            th_vals = [no_th_lbl] + list(theme_name_to_id.keys())
            cur_tid = kobj.get("theme_id")
            cur_t_lbl = ind["themes"][cur_tid]["name"] if cur_tid and cur_tid in ind["themes"] else no_th_lbl
            tv = ctk.StringVar(value=cur_t_lbl)

            def _chg_cat_th(choice, k_id=kid):
                new_tid = theme_name_to_id.get(choice)
                self.engine.assign_category_to_theme(k_id, new_tid)
                self._switch_subtab("workshop")

            assigned = [c for c in codes_sorted if c.get("category_id") == kid]

            def _del_cat(k_id=kid, k_name=kobj["name"], n_codes=len(assigned)):
                if n_codes > 0:
                    if not messagebox.askyesno(
                        self.L("Kategoriyi Sil", "Delete Category", "Kategorie löschen"),
                        self.L(
                            f"'{k_name}' kategorisi silinsin mi? ({n_codes} kod 'Gruplanmamış kodlar'a taşınacak.)",
                            f"Delete category '{k_name}'? ({n_codes} codes will move to 'Ungrouped Codes'.)",
                            f"Kategorie '{k_name}' löschen? ({n_codes} Codes werden nach 'Nicht gruppiert' verschoben.)",
                        ),
                    ):
                        return
                self.engine.delete_category(k_id)
                self._switch_subtab("workshop")

            ctk.CTkButton(
                c_hdr, text="×", width=22, height=22, fg_color="transparent", hover_color="#FEE2E2",
                text_color="#DC2626", font=ctk.CTkFont(size=12, weight="bold"), command=_del_cat,
            ).pack(side="right", padx=(4, 0))
            ctk.CTkOptionMenu(c_hdr, variable=tv, values=th_vals, width=130, height=22, font=ctk.CTkFont(size=10), command=_chg_cat_th).pack(side="right")

            if not assigned:
                ctk.CTkLabel(c_box, text=self.L("   (Kodu buraya sürükleyin veya soldan atayın)", "   (Drag a code here or assign from left)", "   (Code hierher ziehen)"), font=ctk.CTkFont(size=10), text_color="#94A3B8").pack(anchor="w", padx=10, pady=(0, 5))
            else:
                chips_wrap = ctk.CTkFrame(c_box, fg_color="transparent")
                chips_wrap.pack(fill="x", padx=8, pady=(0, 5))
                for ac in assigned:
                    pill = ctk.CTkFrame(chips_wrap, fg_color="#E0E7FF", corner_radius=6)
                    pill.pack(side="left", padx=2, pady=2)
                    p_lbl = ctk.CTkLabel(pill, text=ac["name"], font=ctk.CTkFont(size=10, weight="bold"), text_color="#1E3A8A", cursor="hand2")
                    p_lbl.pack(side="left", padx=(6, 2), pady=1)
                    p_lbl.bind("<ButtonPress-1>", lambda ev, c=ac["id"], nm=ac["name"]: _start_drag(ev, c, nm))
                    p_lbl.bind("<B1-Motion>", _motion_drag)
                    p_lbl.bind("<ButtonRelease-1>", _end_drag)
                    ctk.CTkButton(
                        pill, text="×", width=16, height=16, fg_color="transparent", hover_color="#C7D2FE",
                        text_color="#4338CA", font=ctk.CTkFont(size=10, weight="bold"),
                        command=lambda c_id=ac["id"]: (self.engine.assign_code_to_category(c_id, None), self._switch_subtab("workshop")),
                    ).pack(side="left", padx=(0, 3))

        for tid, tobj in ind["themes"].items():
            t_card = ctk.CTkFrame(mid_scroll, fg_color="#F5F3FF", corner_radius=10, border_width=1, border_color="#DDD6FE")
            t_card.pack(fill="x", pady=5)
            t_cats = [k for k in ind["categories"].values() if k.get("theme_id") == tid]
            t_hdr = ctk.CTkFrame(t_card, fg_color="transparent")
            t_hdr.pack(fill="x", padx=10, pady=(6, 2))
            ctk.CTkLabel(t_hdr, text=f"🏷️ {tobj['name']}", font=ctk.CTkFont(size=12, weight="bold"), text_color="#5B21B6").pack(side="left")

            def _del_th(t_id=tid, t_name=tobj["name"], n_cats=len(t_cats)):
                if n_cats > 0:
                    if not messagebox.askyesno(
                        self.L("Temayı Sil", "Delete Theme", "Thema löschen"),
                        self.L(
                            f"'{t_name}' teması silinsin mi? ({n_cats} kategori 'Temasız Kategoriler'e taşınacak.)",
                            f"Delete theme '{t_name}'? ({n_cats} categories will move to 'Categories Without Theme'.)",
                            f"Thema '{t_name}' löschen? ({n_cats} Kategorien werden verschoben.)",
                        ),
                    ):
                        return
                self.engine.delete_theme(t_id)
                self._switch_subtab("workshop")

            ctk.CTkButton(
                t_hdr, text="×", width=22, height=22, fg_color="transparent", hover_color="#FEE2E2",
                text_color="#DC2626", font=ctk.CTkFont(size=12, weight="bold"), command=_del_th,
            ).pack(side="right")

            if not t_cats:
                ctk.CTkLabel(t_card, text=self.L("  (Bu temaya henüz kategori atanmadı)", "  (No categories assigned to this theme yet)", "  (Noch keine Kategorien)"), font=ctk.CTkFont(size=10), text_color="#64748B").pack(anchor="w", padx=12, pady=(0, 6))
            else:
                for kobj in t_cats:
                    _render_cat_box(t_card, kobj)

        ung_cats = [k for k in ind["categories"].values() if not k.get("theme_id") or k.get("theme_id") not in ind["themes"]]
        if ung_cats:
            uc_card = ctk.CTkFrame(mid_scroll, fg_color="#F8FAFC", corner_radius=10, border_width=1, border_color="#E2E8F0")
            uc_card.pack(fill="x", pady=5)
            ctk.CTkLabel(uc_card, text=self.L("📂 Temasız Kategoriler", "📂 Categories Without Theme", "📂 Kategorien ohne Thema"), font=ctk.CTkFont(size=12, weight="bold"), text_color="#334155").pack(anchor="w", padx=10, pady=(6, 2))
            for kobj in ung_cats:
                _render_cat_box(uc_card, kobj)

        self.status_lbl.configure(text=self.L(
            f"1- Kod Atölyesi: {len(ind['codes'])} kod · {len(ind['categories'])} kategori · {len(ind['themes'])} tema",
            f"1- Code Workshop: {len(ind['codes'])} codes · {len(ind['categories'])} categories · {len(ind['themes'])} themes",
            f"1- Code-Werkstatt: {len(ind['codes'])} Codes · {len(ind['categories'])} Kategorien · {len(ind['themes'])} Themen",
        ))

    def _render_workshop_refresh(self):
        self._switch_subtab("workshop")

    def _toggle_ai_panel(self):
        self._ai_panel_open = not self._ai_panel_open
        self._switch_subtab("workshop")

    def _render_ai_panel(self, parent_fr):
        ctk.CTkLabel(parent_fr, text=self.L("🤖 AI Önerileri (Onaylı)", "🤖 AI Suggestions (Approval Required)", "🤖 KI-Vorschläge"), font=ctk.CTkFont(size=12, weight="bold"), text_color="#5B21B6").pack(anchor="w", padx=10, pady=(8, 2))
        ctk.CTkLabel(parent_fr, text=self.L("Model siz 'Öneri al' demedikçe çalışmaz; hiçbir öneriyi otomatik uygulamaz.", "Model runs only when clicked; nothing is applied without approval.", "Modell läuft nur auf Klick."), font=ctk.CTkFont(size=10), text_color="#64748B", wraplength=320, justify="left").pack(anchor="w", padx=10, pady=(0, 6))

        btn_fr = ctk.CTkFrame(parent_fr, fg_color="transparent")
        btn_fr.pack(fill="x", padx=8, pady=(0, 6))
        self._ai_get_btn = ctk.CTkButton(btn_fr, text=self.L("✨ Öneri al", "✨ Get Suggestions", "✨ Vorschläge holen"), height=28, fg_color="#7C3AED", font=ctk.CTkFont(size=11, weight="bold"), command=self._run_workshop_ai_suggestions)
        self._ai_get_btn.pack(side="left", fill="x", expand=True)

        ai_scroll = ctk.CTkScrollableFrame(parent_fr, fg_color="#FFFFFF")
        ai_scroll.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self._ai_scroll = ai_scroll
        self._populate_ai_cards()

    def _populate_ai_cards(self):
        if not hasattr(self, "_ai_scroll") or not self._ai_scroll.winfo_exists():
            return
        for w in self._ai_scroll.winfo_children():
            w.destroy()
        ind = self.engine.ensure_schema()
        rejected = set(ind.get("rejected_suggestions", []))
        visible = [s for s in self._ai_suggestions if s.get("sig") not in rejected]
        if not visible:
            ctk.CTkLabel(self._ai_scroll, text=self.L("Henüz aktif öneri yok. 'Öneri al' butonuna basın.", "No active suggestions. Click 'Get Suggestions'.", "Keine Vorschläge."), font=ctk.CTkFont(size=11), text_color="#94A3B8", wraplength=290).pack(pady=24)
            return

        for sug in visible:
            card = ctk.CTkFrame(self._ai_scroll, fg_color="#F8FAFC", corner_radius=8, border_width=1, border_color="#DDD6FE")
            card.pack(fill="x", pady=4, padx=2)
            ctk.CTkLabel(card, text=sug["title"], font=ctk.CTkFont(size=11, weight="bold"), text_color="#4C1D95", wraplength=290, justify="left").pack(anchor="w", padx=8, pady=(6, 2))
            ctk.CTkLabel(card, text=sug["detail"], font=ctk.CTkFont(size=10), text_color="#334155", wraplength=290, justify="left").pack(anchor="w", padx=8, pady=(0, 4))

            act = ctk.CTkFrame(card, fg_color="transparent")
            act.pack(fill="x", padx=6, pady=(0, 6))

            def _reject(s_item=sug):
                ind_d = self.engine.ensure_schema()
                if s_item["sig"] not in ind_d["rejected_suggestions"]:
                    ind_d["rejected_suggestions"].append(s_item["sig"])
                    self.mgr.save()
                self._populate_ai_cards()

            def _apply(s_item=sug):
                kind = s_item["kind"]
                if kind == "uncoded_line":
                    iv_id, s_idx, cname = s_item["iv_id"], s_item["seg_idx"], s_item["code_name"]
                    cid = self.mgr.get_or_create_inductive_code(cname)
                    for iv in self.mgr.data.get("interviews", []):
                        if iv["id"] == iv_id:
                            segs = self.mgr.load_interview_transcript(iv)
                            if 0 <= s_idx < len(segs):
                                lst = list(segs[s_idx].get("codes") or [])
                                if cid not in lst:
                                    lst.append(cid)
                                segs[s_idx]["codes"] = lst
                                self.mgr.save_interview_json_only(iv, segs)
                            break
                elif kind == "merge":
                    cids = [c for c in s_item["code_ids"] if c in ind["codes"]]
                    if len(cids) >= 2:
                        names = [ind["codes"][c]["name"] for c in cids]
                        dlg = ctk.CTkInputDialog(text=self.L(f"Hedef kod adını seçin/yazın ({', '.join(names)}):", f"Target code name ({', '.join(names)}):", f"Ziel-Code ({', '.join(names)}):"), title=self.L("Birleştir", "Merge", "Zusammenführen"))
                        tgt = (dlg.get_input() or "").strip()
                        if not tgt:
                            return
                        tgt_id = next((c for c in cids if self.mgr._tr_lower(ind["codes"][c]["name"]) == self.mgr._tr_lower(tgt)), None) or self.mgr.get_or_create_inductive_code(tgt)
                        self.mgr.merge_inductive_codes(cids, tgt_id)
                elif kind == "group":
                    cid, kid = s_item["code_id"], s_item["category_id"]
                    self.engine.assign_code_to_category(cid, kid)

                ind_d = self.engine.ensure_schema()
                ind_d["applied_suggestions"].append({
                    "at": datetime.datetime.now().isoformat(),
                    "kind": kind,
                    "detail": s_item["title"],
                })
                ind_d["rejected_suggestions"].append(s_item["sig"])
                self.mgr.save()
                self._switch_subtab("workshop")

            ctk.CTkButton(act, text=self.L("✓ Uygula", "✓ Apply", "✓ Übernehmen"), width=75, height=24, fg_color="#059669", font=ctk.CTkFont(size=10, weight="bold"), command=_apply).pack(side="left", padx=2)
            ctk.CTkButton(act, text=self.L("✕ Reddet", "✕ Reject", "✕ Ablehnen"), width=70, height=24, fg_color="#DC2626", font=ctk.CTkFont(size=10, weight="bold"), command=_reject).pack(side="left", padx=2)
            if sug.get("iv_id") is not None:
                ctk.CTkButton(act, text=self.L("Satıra git", "Go to line", "Zur Zeile"), width=70, height=24, fg_color="#2563EB", font=ctk.CTkFont(size=10, weight="bold"), command=lambda i=sug["iv_id"], si=sug["seg_idx"]: self._go_to_studio_line(i, si)).pack(side="right", padx=2)

    def _run_workshop_ai_suggestions(self):
        llm_fn = getattr(self.panel.app, "_run_llm", None)
        if not callable(llm_fn):
            messagebox.showerror(self.L("AI Bulunamadı", "AI Unavailable", "KI nicht verfügbar"), self.L("Yerel AI motoru (_run_llm) aktif değil.", "Local AI engine (_run_llm) is not active.", "Lokale KI ist nicht aktiv."))
            return
        self._ai_get_btn.configure(state="disabled", text=self.L("⏳ Analiz...", "⏳ Thinking...", "⏳ Läuft..."))

        ind = self.engine.ensure_schema()
        uncoded = []
        for iv in self.mgr.data.get("interviews", []):
            segs = self.mgr.load_interview_transcript(iv)
            for idx, s in enumerate(segs):
                if self.mgr.get_speaker_role(iv, s.get("speaker", "")) == "interviewer":
                    continue
                if not (s.get("codes") or []) and str(s.get("text", "")).strip():
                    uncoded.append((iv["id"], idx, str(s.get("text", "")).strip()))
        codes_list = [(cid, c["name"]) for cid, c in ind["codes"].items()]
        ung_codes = [(cid, c["name"]) for cid, c in ind["codes"].items() if not c.get("category_id")]
        cats_list = [(kid, k["name"]) for kid, k in ind["categories"].items()]

        def _worker():
            new_sugs = []
            try:
                # 1) Uncoded line suggestions (model returns ONLY line_ref and code_name)
                if uncoded:
                    sample = uncoded[:25]
                    lines_p = "\n".join(f"{iv_id}#{idx}: {txt[:180]}" for iv_id, idx, txt in sample)
                    existing_names = ", ".join(nm for _, nm in codes_list[:40])
                    sys_p = (
                        "Sen nitel kodlama asistanısın. Kodlanmamış satırlara kısa kod öner. "
                        "YALNIZCA şu JSON dizisini döndür: [{\"ref\":\"IV_ID#IDX\",\"code\":\"kısa kod adı\"}]. "
                        "Tema üretme, açıklama yazma."
                    )
                    usr_p = f"Mevcut kodlar: {existing_names}\n\nSatırlar:\n{lines_p}"
                    raw = str(llm_fn(sys_p, usr_p, max_tokens=700, temperature=0.1))
                    m = re.search(r"\[.*\]", raw, re.S)
                    if m:
                        arr = json.loads(m.group(0))
                        lookup = {f"{iv_id}#{idx}": txt for iv_id, idx, txt in sample}
                        for it in arr[:8]:
                            ref = str(it.get("ref", "")).strip()
                            cname = str(it.get("code", "")).strip()
                            if ref in lookup and cname and "#" in ref:
                                iv_id, idx_s = ref.rsplit("#", 1)
                                s_idx = int(idx_s)
                                new_sugs.append({
                                    "sig": f"uncoded:{ref}:{cname.lower()}",
                                    "kind": "uncoded_line",
                                    "title": self.L(f"Kod Önerisi → {cname}", f"Code Suggestion → {cname}", f"Code-Vorschlag → {cname}"),
                                    "detail": f"[{ref}] \"{lookup[ref][:130]}...\"",
                                    "iv_id": iv_id, "seg_idx": s_idx, "code_name": cname,
                                })
                # 2) Merge suggestions
                if len(codes_list) >= 3:
                    c_str = "\n".join(f"{cid}: {nm}" for cid, nm in codes_list[:60])
                    sys_p = "Anlamca aynı olabilecek kod çiftlerini bul. YALNIZCA JSON döndür: [{\"ids\":[\"C001\",\"C002\"],\"reason\":\"kısa neden\"}]."
                    raw = str(llm_fn(sys_p, c_str, max_tokens=500, temperature=0.1))
                    m = re.search(r"\[.*\]", raw, re.S)
                    if m:
                        for it in json.loads(m.group(0))[:5]:
                            cids = [c for c in (it.get("ids") or []) if c in ind["codes"]]
                            if len(cids) >= 2:
                                nms = " / ".join(ind["codes"][c]["name"] for c in cids)
                                new_sugs.append({
                                    "sig": f"merge:{'-'.join(sorted(cids))}",
                                    "kind": "merge",
                                    "title": self.L(f"Birleştirme Önerisi: {nms}", f"Merge Suggestion: {nms}", f"Zusammenführung: {nms}"),
                                    "detail": str(it.get("reason", "")),
                                    "code_ids": cids,
                                })
                # 3) Grouping suggestions (existing categories only)
                if ung_codes and cats_list:
                    u_str = ", ".join(f"{cid}:{nm}" for cid, nm in ung_codes[:30])
                    k_str = ", ".join(f"{kid}:{nm}" for kid, nm in cats_list)
                    sys_p = "Gruplanmamış kodları SADECE verilen mevcut kategorilere eşleştir. Yeni kategori/tema üretme. YALNIZCA JSON: [{\"code_id\":\"C001\",\"category_id\":\"K001\"}]."
                    raw = str(llm_fn(sys_p, f"Kodlar: {u_str}\nMevcut Kategoriler: {k_str}", max_tokens=500, temperature=0.1))
                    m = re.search(r"\[.*\]", raw, re.S)
                    if m:
                        for it in json.loads(m.group(0))[:8]:
                            cid, kid = it.get("code_id"), it.get("category_id")
                            if cid in ind["codes"] and kid in ind["categories"]:
                                new_sugs.append({
                                    "sig": f"group:{cid}:{kid}",
                                    "kind": "group",
                                    "title": self.L(f"Gruplama: {ind['codes'][cid]['name']} → {ind['categories'][kid]['name']}", f"Group: {ind['codes'][cid]['name']} → {ind['categories'][kid]['name']}", f"Gruppe: {ind['codes'][cid]['name']} → {ind['categories'][kid]['name']}"),
                                    "detail": self.L("Mevcut kategoriye atama önerisi.", "Suggested existing category.", "Vorgeschlagene Kategorie."),
                                    "code_id": cid, "category_id": kid,
                                })
            except Exception as ex:
                new_sugs.append({"sig": f"err:{ex}", "kind": "info", "title": "AI Error", "detail": str(ex)})

            def _done():
                self._ai_suggestions = [s for s in new_sugs if s.get("kind") != "info"] or new_sugs
                if hasattr(self, "_ai_get_btn") and self._ai_get_btn.winfo_exists():
                    self._ai_get_btn.configure(state="normal", text=self.L("✨ Öneri al", "✨ Get Suggestions", "✨ Vorschläge holen"))
                self._populate_ai_cards()

            self.after(0, _done)

        threading.Thread(target=_worker, daemon=True).start()

    # =========================================================================
    # TAB 2: KOD KİTABI (B3)
    # =========================================================================
    def _check_draft_data_sufficiency(self, occs: list) -> bool:
        """Rule 2: Return False if coded lines have <15 words or are all questions."""
        texts = [str(o.get("text", "")).strip() for o in (occs or []) if str(o.get("text", "")).strip()]
        if not texts:
            return False
        total_words = len(" ".join(texts).split())
        if total_words < 15:
            return False
        if all(t.endswith("?") for t in texts):
            return False
        return True

    def _validate_draft_suggestion(self, code_name: str, cat_name: str, occs: list, d_v: str, i_v: str, e_v: str, ui_lang: str) -> tuple:
        """
        Validate AI codebook draft against Rules 3, 4, 5:
        - Grounded in coded lines (no ungrounded proper nouns or external concepts/institutions)
        - Format & non-contradiction between inclusion and exclusion
        - UI language consistency
        Returns (ok: bool, reason_code: str)
        """
        corpus = " ".join([str(o.get("text", "")) for o in occs] + [str(code_name or ""), str(cat_name or "")])
        corpus_low = self.mgr._tr_lower(corpus)
        corpus_tokens = set(re.findall(r"[a-zçğıöşüäöüß]{3,}", corpus_low))

        def _stem_in_corpus(w_low: str) -> bool:
            if w_low in corpus_tokens or w_low in corpus_low:
                return True
            if len(w_low) >= 5 and any(ct.startswith(w_low[:4]) or w_low.startswith(ct[:4]) for ct in corpus_tokens if len(ct) >= 4):
                return True
            return False

        # Rule 5: Language sanity
        joined_out = f"{d_v} {i_v} {e_v}"
        if re.search(r"[\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]", joined_out):
            return False, "lang"
        if ui_lang == "en" and any(ch in joined_out for ch in "şŞğĞıİçÇ"):
            return False, "lang"
        if ui_lang == "tr" and re.search(r"\b(use this code|do not use|when the|definition)\b", joined_out.lower()):
            return False, "lang"

        # Rule 4: Inclusion vs Exclusion contradiction check
        _boiler = {
            "bu", "kodu", "kod", "kodun", "kullanın", "kullanmayın", "kullanılır", "kullanılmaz",
            "olduğunda", "olmadığında", "durumda", "durumlarda", "yerlerde", "zaman", "için",
            "olarak", "veya", "ile", "gibi", "dışında", "hariç", "ilgili", "hakkında", "tanım",
            "use", "this", "code", "when", "not", "do", "does", "for", "and", "or", "the", "that",
            "verwenden", "sie", "diesen", "nicht", "wenn", "für", "oder", "und", "der", "die", "das",
        }
        inc_words = {w for w in re.findall(r"[a-zçğıöşüäöüß]{3,}", self.mgr._tr_lower(i_v)) if w not in _boiler}
        exc_words = {w for w in re.findall(r"[a-zçğıöşüäöüß]{3,}", self.mgr._tr_lower(e_v)) if w not in _boiler}
        if inc_words and exc_words:
            overlap = len(inc_words & exc_words) / max(1, min(len(inc_words), len(exc_words)))
            if overlap >= 0.75:
                return False, "contradiction"

        # Rule 3: Grounding check against coded lines
        # 3a. Mid-sentence capitalized words (proper nouns) not in corpus
        for sent in (d_v, i_v, e_v):
            words_raw = re.findall(r"[A-Za-zÇĞIİÖŞÜçğıöşüÄÖÜäöüß]{3,}", sent)
            for wi, w in enumerate(words_raw):
                if wi > 0 and w[0].isupper():
                    if not _stem_in_corpus(self.mgr._tr_lower(w)):
                        return False, "ungrounded"

        # 3b. Content words (>=4 chars, non-boilerplate) must be grounded in the coded lines
        out_content = [
            w for w in re.findall(r"[a-zçğıöşüäöüß]{4,}", self.mgr._tr_lower(joined_out))
            if w not in _boiler
        ]
        if out_content:
            grounded = sum(1 for w in out_content if _stem_in_corpus(w))
            if (grounded / len(out_content)) < 0.35:
                return False, "ungrounded"

        return True, "ok"

    def _render_codebook(self):
        ind = self.engine.ensure_schema()
        coll = self.engine.collect_occurrences()
        codes = ind["codes"]

        split = ctk.CTkFrame(self.stage, fg_color="transparent")
        split.pack(fill="both", expand=True, padx=8, pady=8)

        left = ctk.CTkFrame(split, fg_color="#F8FAFC", width=310, corner_radius=8, border_width=1, border_color="#CBD5E1")
        left.pack(side="left", fill="y", padx=(0, 8))
        left.pack_propagate(False)
        ctk.CTkLabel(left, text=self.L("📖 Kod Listesi (✓ Tam / ⚠ Eksik)", "📖 Code List (✓ Complete / ⚠ Incomplete)", "📖 Codeliste"), font=ctk.CTkFont(size=12, weight="bold"), text_color="#065F46").pack(anchor="w", padx=10, pady=(8, 4))
        c_scroll = ctk.CTkScrollableFrame(left, fg_color="#FFFFFF")
        c_scroll.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        right = ctk.CTkFrame(split, fg_color="#FFFFFF", corner_radius=8, border_width=1, border_color="#CBD5E1")
        right.pack(side="right", fill="both", expand=True)

        codes_sorted = sorted(codes.values(), key=lambda c: c.get("name", "").lower())
        if not codes_sorted:
            ctk.CTkLabel(right, text=self.L("Henüz Studio'da kod oluşturulmadı.", "No codes created in Studio yet.", "Noch keine Codes."), text_color="#64748B").pack(pady=40)
            return
        if self._cb_selected_cid not in codes:
            self._cb_selected_cid = codes_sorted[0]["id"]

        def _render_card(cid: str):
            self._cb_selected_cid = cid
            for w in right.winfo_children():
                w.destroy()
            cobj = codes[cid]
            cat_th = self.mgr.get_code_category_theme_label(cid) or self.L("Gruplanmamış", "Ungrouped", "Ungruppiert")
            ctk.CTkLabel(right, text=f"🏷️ {cobj['name']}   ({cat_th})", font=ctk.CTkFont(size=14, weight="bold"), text_color="#0F172A").pack(anchor="w", padx=14, pady=(10, 2))

            occs = [o for o in coll["occ_by_code"].get(cid, []) if o.get("role") != "interviewer"]
            p_codes = sorted({o["participant"] for o in occs})
            p_codes_str = ", ".join(p_codes) if p_codes else "-"
            ctk.CTkLabel(
                right,
                text=self.L(
                    f"📊 Kullanım: {len(occs)} blok · {len(p_codes)} katılımcı ({p_codes_str})",
                    f"📊 Usage: {len(occs)} block(s) · {len(p_codes)} participant(s) ({p_codes_str})",
                    f"📊 Nutzung: {len(occs)} Blöcke · {len(p_codes)} Teilnehmende ({p_codes_str})",
                ),
                font=ctk.CTkFont(size=11, weight="bold"),
                text_color="#1E3A8A",
            ).pack(anchor="w", padx=14, pady=(0, 4))

            form = ctk.CTkScrollableFrame(right, fg_color="transparent")
            form.pack(fill="both", expand=True, padx=10, pady=4)

            ctk.CTkLabel(form, text=self.L("Tanım * (zorunlu):", "Definition * (required):", "Definition * (erforderlich):"), font=ctk.CTkFont(size=11, weight="bold")).pack(anchor="w", pady=(4, 2))
            def_tb = ctk.CTkTextbox(form, height=70, border_width=1, border_color="#CBD5E1")
            def_tb.insert("1.0", str(cobj.get("definition", "")))
            def_tb.pack(fill="x", pady=(0, 6))

            ctk.CTkLabel(form, text=self.L("Dahil Etme Kuralı (isteğe bağlı):", "Inclusion Criteria (optional):", "Einschlusskriterien:"), font=ctk.CTkFont(size=11, weight="bold")).pack(anchor="w", pady=(2, 2))
            inc_e = ctk.CTkEntry(form, height=28)
            inc_e.insert(0, str(cobj.get("inclusion", "")))
            inc_e.pack(fill="x", pady=(0, 6))

            ctk.CTkLabel(form, text=self.L("Hariç Tutma Kuralı (isteğe bağlı):", "Exclusion Criteria (optional):", "Ausschlusskriterien:"), font=ctk.CTkFont(size=11, weight="bold")).pack(anchor="w", pady=(2, 2))
            exc_e = ctk.CTkEntry(form, height=28)
            exc_e.insert(0, str(cobj.get("exclusion", "")))
            exc_e.pack(fill="x", pady=(0, 6))

            ctk.CTkLabel(form, text=self.L("Not:", "Note:", "Notiz:"), font=ctk.CTkFont(size=11, weight="bold")).pack(anchor="w", pady=(2, 2))
            note_e = ctk.CTkEntry(form, height=28)
            note_e.insert(0, str(cobj.get("note", "")))
            note_e.pack(fill="x", pady=(0, 8))

            # Example quotes (select up to 2 from code's own segments — NOT free text)
            ctk.CTkLabel(form, text=self.L("Örnek Alıntılar (en fazla 2 seçim — bu kodun satırlarından):", "Example Quotes (max 2 from this code's segments):", "Beispielzitate (max. 2):"), font=ctk.CTkFont(size=11, weight="bold"), text_color="#1E3A8A").pack(anchor="w", pady=(4, 2))
            ex_ids = list(cobj.get("example_quote_ids") or [])
            ex_vars = []
            if not occs:
                ctk.CTkLabel(form, text=self.L("Bu kod henüz hiçbir satıra atanmamış.", "No segments assigned to this code yet.", "Keine Segmente."), text_color="#94A3B8", font=ctk.CTkFont(size=11)).pack(anchor="w")
            else:
                for occ in occs[:30]:
                    sid = occ["seg_id"]
                    v = ctk.BooleanVar(value=(sid in ex_ids))

                    def _chk_limit(var=v):
                        if sum(1 for vv, _ in ex_vars if vv.get()) > 2:
                            var.set(False)
                            messagebox.showinfo(self.L("Sınır", "Limit", "Limit"), self.L("En fazla 2 örnek alıntı seçebilirsiniz.", "You can select at most 2 example quotes.", "Maximal 2 Beispielzitate."))

                    cb = ctk.CTkCheckBox(form, text=f"[{occ['participant']} · {occ['ts']}] {occ['text'][:105]}", variable=v, font=ctk.CTkFont(size=11), command=_chk_limit)
                    cb.pack(anchor="w", pady=1)
                    ex_vars.append((v, sid))

            def _clean_md(txt: str) -> str:
                s = re.sub(r"[*_`#]+", "", str(txt or "")).strip()
                return re.sub(r"\s+", " ", s)

            def _suggest_draft():
                llm_fn = getattr(self.panel.app, "_run_llm", None)
                if not callable(llm_fn):
                    messagebox.showerror("AI", self.L("Yerel AI motoru (_run_llm) aktif değil.", "Local AI not active.", "KI nicht aktiv."))
                    return
                if not self._check_draft_data_sufficiency(occs):
                    messagebox.showinfo(
                        self.L("Yetersiz Veri", "Insufficient Data", "Unzureichende Daten"),
                        self.L(
                            "Bu kod için öneri üretecek kadar veri yok. Tanımı kendiniz yazın ya da kodu daha fazla satıra uygulayın.",
                            "There is not enough data to generate a suggestion for this code. Write the definition yourself or apply the code to more lines.",
                            "Für diesen Code liegen nicht genügend Daten vor. Schreiben Sie die Definition selbst oder wenden Sie den Code auf mehr Zeilen an.",
                        ),
                    )
                    return

                sug_btn.configure(state="disabled", text=self.L("⏳ Hazırlanıyor...", "⏳ Drafting...", "⏳ Läuft..."))
                q_txt = "\n".join(f"- {o['text']}" for o in occs[:10])
                cat_id_cur = cobj.get("category_id")
                cat_name_cur = ind["categories"].get(cat_id_cur, {}).get("name", "") if cat_id_cur else ""
                ui_lang_cur = getattr(self.panel.app, "ui_lang", "en")
                target_lang = self.L("Turkish", "English", "German")
                sys_p = (
                    f"You are a qualitative codebook rule assistant. Write strictly in {target_lang}.\n"
                    "RULES:\n"
                    "1. Yalnızca verilen satırlarda geçen bilgiyi kullan. Satırlarda olmayan hiçbir bilgi, kurum, olay ya da kavram ekleme. "
                    "(Use ONLY information explicitly present in the provided lines. Do NOT add any information, institution, event, or concept not present in the lines.)\n"
                    "2. definition: exactly 1 short sentence, do NOT repeat the code name.\n"
                    "3. inclusion: 1 sentence in the form 'Bu kodu ... olduğunda kullanın.' (or 'Use this code when ...' / 'Verwenden Sie diesen Code, wenn ...').\n"
                    "4. exclusion: 1 sentence in the form 'Bu kodu ... olduğunda kullanmayın.' (or 'Do not use this code when ...' / 'Verwenden Sie diesen Code nicht, wenn ...'), non-contradictory with inclusion.\n"
                    "5. Return ONLY valid JSON with NO markdown or asterisks (**):\n"
                    '{"definition": "...", "inclusion": "...", "exclusion": "..."}'
                )
                user_p = f"Code: {cobj['name']}\nCategory: {cat_name_cur or '-'}\nLines:\n{q_txt}"

                def _worker():
                    err = None
                    parsed = None
                    val_reason = "ok"
                    try:
                        raw = str(llm_fn(sys_p, user_p, max_tokens=400, temperature=0.0))
                        m = re.search(r"\{.*\}", raw, re.S)
                        if m:
                            obj = json.loads(m.group(0))
                            d_v = _clean_md(obj.get("definition", ""))
                            # Keep definition to 1 sentence and strip repeated leading code name
                            d_sents = [s.strip() for s in re.split(r"(?<=[.!?])\s+", d_v) if s.strip()]
                            if d_sents:
                                d_v = d_sents[0]
                            i_v = _clean_md(obj.get("inclusion", ""))
                            e_v = _clean_md(obj.get("exclusion", ""))
                            if d_v and i_v and e_v:
                                ok_v, val_reason = self._validate_draft_suggestion(
                                    cobj["name"], cat_name_cur, occs, d_v, i_v, e_v, ui_lang_cur
                                )
                                if ok_v:
                                    parsed = (d_v, i_v, e_v)
                    except Exception as ex:
                        err = str(ex)

                    def _apply_ui():
                        if sug_btn.winfo_exists():
                            sug_btn.configure(state="normal", text=self.L("✨ Taslak öner", "✨ Suggest Draft", "✨ Entwurf vorschlagen"))
                        if not err and not parsed and val_reason == "ungrounded":
                            messagebox.showwarning(
                                self.L("Öneri Reddedildi", "Draft Rejected", "Entwurf abgelehnt"),
                                self.L(
                                    "Bu öneri satırlarda olmayan bilgi içeriyor.",
                                    "This suggestion contains information not present in the coded lines.",
                                    "Dieser Vorschlag enthält Informationen, die nicht in den Zeilen vorkommen.",
                                ),
                            )
                            return
                        if err or not parsed:
                            messagebox.showinfo(
                                self.L("Taslak Üretilemedi", "Draft Unavailable", "Kein Entwurf"),
                                self.L("Model kurallara uygun kural taslağı üretemedi.", "Model could not produce a compliant rule draft.", "Kein gültiger Entwurf."),
                            )
                            return
                        tag = self.L("[Öneri] ", "[Draft] ", "[Entwurf] ")
                        def_tb.delete("1.0", "end")
                        def_tb.insert("1.0", f"{tag}{parsed[0]}")
                        inc_e.delete(0, "end")
                        inc_e.insert(0, f"{tag}{parsed[1]}")
                        exc_e.delete(0, "end")
                        exc_e.insert(0, f"{tag}{parsed[2]}")

                    self.after(0, _apply_ui)

                threading.Thread(target=_worker, daemon=True).start()

            def _save_card():
                d_txt = def_tb.get("1.0", "end-1c").strip()
                if not d_txt:
                    messagebox.showwarning(self.L("Zorunlu Alan", "Required", "Erforderlich"), self.L("Tanım alanı zorunludur.", "Definition is required.", "Definition erforderlich."))
                    return
                cobj["definition"] = d_txt
                cobj["inclusion"] = inc_e.get().strip()
                cobj["exclusion"] = exc_e.get().strip()
                cobj["note"] = note_e.get().strip()
                cobj["example_quote_ids"] = [sid for vv, sid in ex_vars if vv.get()][:2]
                self.mgr.save()
                self._switch_subtab("codebook")

            bot = ctk.CTkFrame(right, fg_color="transparent")
            bot.pack(fill="x", padx=14, pady=8)
            ctk.CTkButton(bot, text=self.L("💾 Kodu Kaydet", "💾 Save Code", "💾 Speichern"), height=32, fg_color="#059669", font=ctk.CTkFont(size=12, weight="bold"), command=_save_card).pack(side="right", padx=4)
            sug_btn = ctk.CTkButton(bot, text=self.L("✨ Taslak öner", "✨ Suggest Draft", "✨ Entwurf vorschlagen"), height=32, fg_color="#7C3AED", font=ctk.CTkFont(size=11, weight="bold"), command=_suggest_draft)
            sug_btn.pack(side="right", padx=4)

        for cobj in codes_sorted:
            cid = cobj["id"]
            is_ok = bool(str(cobj.get("definition", "")).strip()) and bool(cobj.get("example_quote_ids"))
            mark = "✓" if is_ok else "⚠"
            col = "#059669" if is_ok else "#D97706"
            ctk.CTkButton(
                c_scroll,
                text=f"{mark}  {cobj['name']}",
                height=28,
                anchor="w",
                fg_color="#D1FAE5" if cid == self._cb_selected_cid else "#F8FAFC",
                hover_color="#E2E8F0",
                text_color=col if cid != self._cb_selected_cid else "#0F172A",
                font=ctk.CTkFont(size=11, weight="bold"),
                command=lambda c=cid: _render_card(c),
            ).pack(fill="x", pady=1)

        _render_card(self._cb_selected_cid)
        done_cnt = sum(1 for c in codes_sorted if str(c.get("definition", "")).strip() and c.get("example_quote_ids"))
        self.status_lbl.configure(text=self.L(f"2- Kod Kitabı: {done_cnt}/{len(codes_sorted)} kod tamamlandı.", f"2- Codebook: {done_cnt}/{len(codes_sorted)} codes complete.", f"2- Codebuch: {done_cnt}/{len(codes_sorted)} fertig."))

    # =========================================================================
    # TAB 3: CONSISTENCY AUDIT (B4 — 6 Rule-Based Sections, NO AI)
    # =========================================================================
    def _render_audit(self):
        au = self.engine.run_consistency_audit()
        ind = self.engine.ensure_schema()

        scroll = ctk.CTkScrollableFrame(self.stage, fg_color="#FFFFFF")
        scroll.pack(fill="both", expand=True, padx=8, pady=8)

        n1 = len(au["spelling_variants"])
        n2 = len(au["cross_level_same"])
        n3 = len(au["suspicious_codes"])
        n4_info = len(au["uncategorized_codes"]) + len(au["unthemed_codes"]) + len(au["untagged_quotes"]) + len(au.get("unused_codes", []))
        n5 = len(au["codebook_missing"])
        n6 = len(au["single_p_codes"])
        tot = n1 + n2 + n3 + n5 + n6

        sum_fr = ctk.CTkFrame(scroll, fg_color="#F1F5F9", corner_radius=8, border_width=1, border_color="#CBD5E1")
        sum_fr.pack(fill="x", pady=(0, 6))
        ctk.CTkLabel(
            sum_fr,
            text=self.L(
                f"📌 Genel Özet: {tot} Uyarı · 1. Yazım: {n1} · 2. Seviye Çakışması: {n2} · 3. Şüpheli: {n3} · 4. Eksik Alan (Bilgi): {n4_info} · 5. Kod Kitabı: {n5} · 6. Dağılım: {n6}",
                f"📌 Summary: {tot} Issue(s) · 1. Spelling: {n1} · 2. Cross-Level: {n2} · 3. Suspicious: {n3} · 4. Missing (Info): {n4_info} · 5. Codebook: {n5} · 6. Distribution: {n6}",
                f"📌 Übersicht: {tot} Hinweise · 1. Schreib: {n1} · 2. Ebenen: {n2} · 3. Verdächtig: {n3} · 4. Fehlend (Info): {n4_info} · 5. Codebuch: {n5} · 6. Verteilung: {n6}",
            ),
            font=ctk.CTkFont(size=11, weight="bold"), text_color="#0F172A", anchor="w",
        ).pack(fill="x", padx=12, pady=8)

        def _sec(title, bg, bd, fg):
            f = ctk.CTkFrame(scroll, fg_color=bg, corner_radius=8, border_width=1, border_color=bd)
            f.pack(fill="x", pady=4)
            ctk.CTkLabel(f, text=title, font=ctk.CTkFont(size=12, weight="bold"), text_color=fg).pack(anchor="w", padx=12, pady=(6, 4))
            return f

        # 1. Benzer yazımlar
        s1 = _sec(self.L("1. Benzer Yazımlar (Tema / Kategori / Kod)", "1. Spelling Variants (Theme / Category / Code)", "1. Schreibvarianten"), "#FFFBEB", "#FDE68A", "#92400E")
        if not au["spelling_variants"]:
            ctk.CTkLabel(s1, text="✓ " + self.L("Benzer yazım tespit edilmedi.", "No spelling variants.", "Keine Schreibvarianten."), text_color="#059669", font=ctk.CTkFont(size=11)).pack(anchor="w", padx=14, pady=(0, 6))
        else:
            for lvl_tag, grp in au["spelling_variants"]:
                r = ctk.CTkFrame(s1, fg_color="transparent")
                r.pack(fill="x", padx=12, pady=2)
                lbl_s = "  |  ".join(f'"{nm}" ({cnt})' if lvl_tag == "code" else f'"{nm}"' for _, nm, cnt in grp)
                ctk.CTkLabel(r, text=f"⚠ [{lvl_tag}] {lbl_s}", font=ctk.CTkFont(size=11), text_color="#78350F").pack(side="left")
                choices = [f"{iid}: {nm}" for iid, nm, _ in grp]
                tgt_v = ctk.StringVar(value=choices[0])

                def _ignore(lt=lvl_tag, g=grp):
                    for a_i in range(len(g)):
                        for b_i in range(a_i + 1, len(g)):
                            pk = sorted([f"{lt}:{g[a_i][0]}", f"{lt}:{g[b_i][0]}"])
                            if pk not in ind["ignored_spelling"]:
                                ind["ignored_spelling"].append(pk)
                    self.mgr.save()
                    self._switch_subtab("audit")

                def _merge_sp(lt=lvl_tag, g=grp, v=tgt_v):
                    tid = v.get().split(":", 1)[0].strip()
                    sids = [iid for iid, _, _ in g if iid != tid]
                    if lt == "code":
                        self.engine.push_undo("merge_sp_code")
                        self.mgr.merge_inductive_codes(sids, tid)
                    elif lt == "category":
                        self.engine.merge_categories(sids, tid)
                    elif lt == "theme":
                        self.engine.merge_themes(sids, tid)
                    self._switch_subtab("audit")

                ctk.CTkButton(r, text=self.L("Farklı, yoksay", "Ignore", "Ignorieren"), width=95, height=24, fg_color="#64748B", font=ctk.CTkFont(size=10, weight="bold"), command=_ignore).pack(side="right", padx=2)
                ctk.CTkButton(r, text=self.L("Birleştir", "Merge", "Zusammenführen"), width=75, height=24, fg_color="#D97706", font=ctk.CTkFont(size=10, weight="bold"), command=_merge_sp).pack(side="right", padx=2)
                ctk.CTkOptionMenu(r, variable=tgt_v, values=choices, width=150, height=24, font=ctk.CTkFont(size=10)).pack(side="right", padx=4)

        # 2. Aynı ad farklı seviyede
        s2 = _sec(self.L("2. Aynı Ad Farklı Seviyede (Tema – Kategori – Kod)", "2. Same Name Across Levels", "2. Gleicher Name auf verschiedenen Ebenen"), "#FEF2F2", "#FECACA", "#991B1B")
        if not au["cross_level_same"]:
            ctk.CTkLabel(s2, text="✓ " + self.L("Seviye çakışması yok.", "No cross-level duplicates.", "Keine Konflikte."), text_color="#059669", font=ctk.CTkFont(size=11)).pack(anchor="w", padx=14, pady=(0, 6))
        else:
            for entries in au["cross_level_same"]:
                r = ctk.CTkFrame(s2, fg_color="transparent")
                r.pack(fill="x", padx=12, pady=2)
                txt = "  |  ".join(f"{lv}: '{nm}'" for lv, _, nm in entries)
                ctk.CTkLabel(r, text=f"⚠ {txt}", font=ctk.CTkFont(size=11), text_color="#991B1B").pack(side="left")
                code_entry = next((e for e in entries if e[0] == "Kod"), None)
                if code_entry:
                    occs = au["coll"]["occ_by_code"].get(code_entry[1], [])
                    if occs:
                        ctk.CTkButton(r, text=self.L("Satıra git", "Go to line", "Zur Zeile"), width=80, height=24, fg_color="#2563EB", font=ctk.CTkFont(size=10, weight="bold"), command=lambda o=occs[0]: self._go_to_studio_line(o["iv_id"], o["seg_idx"])).pack(side="right", padx=4)

        # 3. Şüpheli kodlar
        s3 = _sec(self.L("3. Şüpheli Kodlar (Çok Uzun / Satır Metni Kopyası)", "3. Suspicious Codes (Too Long / Line Copy)", "3. Verdächtige Codes"), "#FFF7ED", "#FED7AA", "#9A3412")
        if not au["suspicious_codes"]:
            ctk.CTkLabel(s3, text="✓ " + self.L("Şüpheli kod yok.", "No suspicious codes.", "Keine verdächtigen Codes."), text_color="#059669", font=ctk.CTkFont(size=11)).pack(anchor="w", padx=14, pady=(0, 6))
        else:
            for cid, nm, rsn in au["suspicious_codes"]:
                msg = self.L("Çok uzun kod", "Too long", "Zu lang") if rsn == "too_long" else self.L("Satır metninin kopyası", "Copy of line text", "Kopie des Zeilentexts")
                ctk.CTkLabel(s3, text=f"⚠ '{nm}' — {msg}", font=ctk.CTkFont(size=11), text_color="#9A3412").pack(anchor="w", padx=14, pady=1)

        # 4. Eksik alanlar (bilgi)
        s4 = _sec(self.L("4. Eksik Alanlar (Bilgi)", "4. Missing Fields (Info)", "4. Fehlende Felder (Info)"), "#F8FAFC", "#CBD5E1", "#1E293B")
        if n4_info == 0:
            ctk.CTkLabel(s4, text="✓ " + self.L("Eksik kategori/tema veya kodsuz alıntı yok.", "No missing fields.", "Keine fehlenden Felder."), text_color="#059669", font=ctk.CTkFont(size=11)).pack(anchor="w", padx=14, pady=(0, 6))
        else:
            for cid, nm in au["uncategorized_codes"][:20]:
                ctk.CTkLabel(s4, text=f"ℹ {self.L('Kategorisi yok', 'No category', 'Keine Kategorie')}: '{nm}'", font=ctk.CTkFont(size=11), text_color="#475569").pack(anchor="w", padx=14, pady=1)
            for cid, nm, knm in au["unthemed_codes"][:20]:
                ctk.CTkLabel(s4, text=f"ℹ {self.L('Kategorinin teması yok', 'Category has no theme', 'Kategorie ohne Thema')}: '{nm}' ({knm})", font=ctk.CTkFont(size=11), text_color="#475569").pack(anchor="w", padx=14, pady=1)
            for uq in au["untagged_quotes"][:20]:
                ctk.CTkLabel(s4, text=f"ℹ [{uq['participant']} · {uq['ts']}] {self.L('Kodu olmayan Quote satırı', 'Quote without code', 'Zitat ohne Code')}: \"{uq['text'][:80]}...\"", font=ctk.CTkFont(size=11), text_color="#475569").pack(anchor="w", padx=14, pady=1)
            for cid, nm in au.get("unused_codes", [])[:30]:
                ctk.CTkLabel(s4, text=f"ℹ {self.L('Kullanılmayan kod', 'Unused code', 'Ungenutzter Code')}: '{nm}'", font=ctk.CTkFont(size=11), text_color="#475569").pack(anchor="w", padx=14, pady=1)

        # 5. Kod kitabı
        s5 = _sec(self.L("5. Kod Kitabı Eksikleri", "5. Codebook Missing Items", "5. Codebuch-Lücken"), "#F0FDF4", "#BBF7D0", "#166534")
        if not au["codebook_missing"]:
            ctk.CTkLabel(s5, text="✓ " + self.L("Tüm kodların tanımı ve örnek alıntısı tam.", "All codes complete.", "Alle Codes vollständig."), text_color="#059669", font=ctk.CTkFont(size=11)).pack(anchor="w", padx=14, pady=(0, 6))
        else:
            for cid, nm, md, me in au["codebook_missing"][:25]:
                miss = []
                if md:
                    miss.append(self.L("tanım", "definition", "Definition"))
                if me:
                    miss.append(self.L("örnek alıntı", "example quote", "Beispielzitat"))
                ctk.CTkLabel(s5, text=f"⚠ '{nm}' — {self.L('Eksik', 'Missing', 'Fehlend')}: {', '.join(miss)}", font=ctk.CTkFont(size=11), text_color="#B45309").pack(anchor="w", padx=14, pady=1)

        # 6. Dağılım
        s6 = _sec(self.L(f"6. Dağılım Kontrolü (Kodlanmış Dosya: {au['coded_files_count']})", f"6. Distribution Check (Coded Files: {au['coded_files_count']})", f"6. Verteilungsprüfung (Dateien: {au['coded_files_count']})"), "#EEF2FF", "#C7D2FE", "#3730A3")
        if au["coded_files_count"] <= 1:
            ctk.CTkLabel(s6, text=f"ℹ {self.L('Tek kodlanmış dosya olduğu için dağılım uyarısı gösterilmiyor.', 'Only 1 coded file; distribution warnings omitted.', 'Nur 1 codierte Datei.')}", font=ctk.CTkFont(size=11), text_color="#475569").pack(anchor="w", padx=14, pady=(0, 6))
        elif not au["single_p_codes"]:
            ctk.CTkLabel(s6, text="✓ " + self.L("Tek katılımcıya dayanan kod yok.", "No single-participant codes.", "Keine Einzel-Teilnehmer-Codes."), text_color="#059669", font=ctk.CTkFont(size=11)).pack(anchor="w", padx=14, pady=(0, 6))
        else:
            for cid, nm, pc, cnt in au["single_p_codes"]:
                ctk.CTkLabel(s6, text=f"⚠ '{nm}' — {self.L(f'Tek katılımcı ({pc}, {cnt} blok)', f'Single participant ({pc}, {cnt} block(s))', f'Nur {pc} ({cnt})')}", font=ctk.CTkFont(size=11), text_color="#B45309").pack(anchor="w", padx=14, pady=1)

        self.status_lbl.configure(text=self.L("3- Consistency Audit tamamlandı (kural tabanlı, AI'sız).", "3- Consistency Audit complete (rule-based, no AI).", "3- Konsistenzprüfung abgeschlossen."))

    # =========================================================================
    # TAB 4 (OPTIONAL): KODLAYICI UYUMU (INTERCODER AGREEMENT)
    # =========================================================================
    def _render_intercoder(self):
        ind = self.engine.ensure_schema()
        ivs = list(self.mgr.data.get("interviews", []) or [])

        top = ctk.CTkFrame(self.stage, fg_color="#F8FAFC", corner_radius=8, border_width=1, border_color="#CBD5E1")
        top.pack(fill="x", padx=8, pady=(8, 6))

        ctk.CTkLabel(
            top,
            text=self.L(
                "🤝 Kodlayıcı Uyumu — İkinci kodlayıcı için Excel şablonu dışa aktarın, kodlanmış dosyayı yükleyin ve satır bazlı uyumu inceleyin.",
                "🤝 Intercoder Agreement — Export Excel template for 2nd coder, import coded sheet, and review line-level agreement.",
                "🤝 Intercoder-Übereinstimmung — Excel-Vorlage exportieren, codierte Datei importieren und Zeilenübereinstimmung prüfen.",
            ),
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color="#1E293B",
        ).pack(anchor="w", padx=12, pady=(8, 4))

        # Interview selection checkboxes (from Interviews & Queue)
        iv_row = ctk.CTkFrame(top, fg_color="transparent")
        iv_row.pack(fill="x", padx=12, pady=(2, 6))
        ctk.CTkLabel(iv_row, text=self.L("Görüşmeler:", "Interviews:", "Interviews:"), font=ctk.CTkFont(size=11, weight="bold"), text_color="#334155").pack(side="left", padx=(0, 8))

        if not hasattr(self, "_ic_iv_vars"):
            self._ic_iv_vars = {}
        new_vars = {}
        if not ivs:
            ctk.CTkLabel(iv_row, text=self.L("Projede görüşme yok.", "No interviews in project.", "Keine Interviews."), font=ctk.CTkFont(size=11), text_color="#64748B").pack(side="left")
        else:
            for iv in ivs:
                iv_id = iv.get("id", "")
                pcode = iv.get("participant_code") or iv_id
                prev = self._ic_iv_vars.get(iv_id)
                var = prev if prev is not None else ctk.BooleanVar(value=True)
                new_vars[iv_id] = var
                ctk.CTkCheckBox(
                    iv_row,
                    text=pcode,
                    variable=var,
                    width=76,
                    font=ctk.CTkFont(size=11),
                ).pack(side="left", padx=4)
        self._ic_iv_vars = new_vars

        btn_row = ctk.CTkFrame(top, fg_color="transparent")
        btn_row.pack(fill="x", padx=12, pady=(2, 10))

        def _do_export():
            sel_ids = [iv_id for iv_id, v in self._ic_iv_vars.items() if v.get()]
            if not sel_ids:
                messagebox.showwarning(
                    self.L("Uyarı", "Warning", "Warnung"),
                    self.L("Lütfen en az bir görüşme seçin.", "Please select at least one interview.", "Bitte mindestens ein Interview wählen."),
                )
                return
            # Non-blocking warnings from Codebook & Consistency Audit
            au = self.engine.run_consistency_audit()
            ind_cur = self.engine.ensure_schema()
            missing_defs = sum(1 for c in (ind_cur.get("codes") or {}).values() if not str(c.get("definition", "") or "").strip())
            warns = []
            if missing_defs > 0:
                warns.append(self.L(
                    f"• {missing_defs} kodun tanımı eksik; ikinci kodlayıcı bu kodları yorumlamakta zorlanabilir.",
                    f"• {missing_defs} code(s) lack definitions; the 2nd coder may have difficulty interpreting them.",
                    f"• {missing_defs} Code(s) haben keine Definition.",
                ))
            if au["spelling_variants"] or au["cross_level_same"]:
                warns.append(self.L(
                    "• Consistency Audit'te çözülmemiş benzer yazım veya seviye çakışması var.",
                    "• Consistency Audit has unresolved spelling variants or cross-level duplicates.",
                    "• Es gibt ungelöste Schreibvarianten oder Ebenenkonflikte im Audit.",
                ))
            if warns:
                proceed = messagebox.askyesno(
                    self.L("Dışa Aktarım Öncesi Uyarı", "Pre-Export Warning", "Warnung vor Export"),
                    "\n".join(warns) + "\n\n" + self.L("Yine de dışa aktarmak istiyor musunuz?", "Continue exporting anyway?", "Trotzdem exportieren?"),
                )
                if not proceed:
                    return

            proj_name = self.mgr.data.get("project_name") or "FIELD"
            out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Ikinci_Kodlayici_Sablon.xlsx")
            try:
                self.engine.export_intercoder_excel(sel_ids, out_path)
                from ilber_field_project import open_path_crossplatform
                open_path_crossplatform(out_path)
                self.status_lbl.configure(text=self.L(f"Şablon oluşturuldu: {os.path.basename(out_path)}", f"Template created: {os.path.basename(out_path)}", f"Vorlage erstellt: {os.path.basename(out_path)}"))
            except Exception as exc:
                messagebox.showerror(self.L("Hata", "Error", "Fehler"), str(exc))

        def _do_import():
            path = filedialog.askopenfilename(
                title=self.L("İkinci Kodlayıcı Excel Dosyasını Seçin", "Select 2nd Coder Excel File", "Excel-Datei des 2. Codierers wählen"),
                filetypes=[("Excel", "*.xlsx"), ("All Files", "*.*")],
            )
            if not path:
                return
            sel_ids = [iv_id for iv_id, v in self._ic_iv_vars.items() if v.get()]
            default_iv = sel_ids[0] if len(sel_ids) == 1 else (ivs[0].get("id", "") if ivs else "")
            try:
                res = self.engine.import_intercoder_excel(path, default_iv_id=default_iv)
                self.engine.compute_intercoder_agreement()
                unk = res.get("unknown_names") or []
                if unk:
                    messagebox.showwarning(
                        self.L("Bilinmeyen Kodlar", "Unknown Codes", "Unbekannte Codes"),
                        self.L(
                            "Kod kitabında bulunmayan adlar tespit edildi (yoksayıldı):\n• ",
                            "Names not found in codebook were detected (ignored):\n• ",
                            "Nicht im Codebuch gefundene Namen:\n• ",
                        ) + "\n• ".join(unk),
                    )
                self.refresh()
            except Exception as exc:
                messagebox.showerror(self.L("Hata", "Error", "Fehler"), str(exc))

        def _do_recalc():
            self.engine.compute_intercoder_agreement()
            self.refresh()

        ctk.CTkButton(btn_row, text=self.L("📤 İkinci kodlayıcı için dışa aktar", "📤 Export for 2nd coder", "📤 Für 2. Codierer exportieren"), height=30, fg_color="#2563EB", font=ctk.CTkFont(size=11, weight="bold"), command=_do_export).pack(side="left", padx=(0, 8))
        ctk.CTkButton(btn_row, text=self.L("📥 Kodlamayı yükle", "📥 Import coding", "📥 Codierung importieren"), height=30, fg_color="#059669", font=ctk.CTkFont(size=11, weight="bold"), command=_do_import).pack(side="left", padx=(0, 8))
        ctk.CTkButton(btn_row, text=self.L("🔄 Yeniden hesapla", "🔄 Recalculate", "🔄 Neu berechnen"), height=30, fg_color="#7C3AED", font=ctk.CTkFont(size=11, weight="bold"), command=_do_recalc).pack(side="left")

        # Results display
        ic_data = ind.get("intercoder") or {}
        if not (ic_data.get("coder2_by_iv") or {}):
            empty = ctk.CTkFrame(self.stage, fg_color="#FFFFFF", corner_radius=8, border_width=1, border_color="#CBD5E1")
            empty.pack(fill="both", expand=True, padx=8, pady=(0, 8))
            ctk.CTkLabel(
                empty,
                text=self.L(
                    "Henüz ikinci kodlayıcı dosyası yüklenmedi.\n1. Görüşmeleri seçip 'İkinci kodlayıcı için dışa aktar' düğmesine basın.\n2. İkinci kodlayıcı Excel'in 'Kod' sütununu doldursun.\n3. 'Kodlamayı yükle' ile dosyayı içe aktarın.",
                    "No 2nd coder file imported yet.\n1. Select interviews and click 'Export for 2nd coder'.\n2. Have the 2nd coder fill the 'Kod' column in Excel.\n3. Click 'Import coding' to load the file.",
                    "Noch keine Datei des 2. Codierers importiert.",
                ),
                font=ctk.CTkFont(size=12),
                text_color="#64748B",
                justify="left",
            ).pack(padx=20, pady=30, anchor="w")
            self.status_lbl.configure(text=self.L("Kodlayıcı Uyumu hazır.", "Intercoder Agreement ready.", "Intercoder-Übereinstimmung bereit."))
            return

        rep = self.engine.compute_intercoder_agreement()
        scroll = ctk.CTkScrollableFrame(self.stage, fg_color="#FFFFFF", corner_radius=8, border_width=1, border_color="#CBD5E1")
        scroll.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        # Summary KPI bar
        kpi = ctk.CTkFrame(scroll, fg_color="#EEF2FF", corner_radius=8, border_width=1, border_color="#C7D2FE")
        kpi.pack(fill="x", padx=10, pady=(10, 8))
        pct_str = f"{rep['pct']:.1f}%"
        first_dt = rep.get("first_calc") or rep.get("date") or "-"
        latest_dt = rep.get("date") or "-"
        ctk.CTkLabel(
            kpi,
            text=self.L(
                f"📊 Toplam Uyum: {pct_str}   |   Kodlanan Satır: {rep['total']}   |   Görüş Birliği: {rep['agree']}   |   Görüş Ayrılığı: {rep['disagree']}",
                f"📊 Overall Agreement: {pct_str}   |   Coded Lines: {rep['total']}   |   Agree: {rep['agree']}   |   Disagree: {rep['disagree']}",
                f"📊 Gesamtübereinstimmung: {pct_str}   |   Zeilen: {rep['total']}   |   Einig: {rep['agree']}   |   Uneinig: {rep['disagree']}",
            ),
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#1E3A8A",
        ).pack(anchor="w", padx=12, pady=(8, 2))
        ctk.CTkLabel(
            kpi,
            text=self.L(
                f"İlk Hesaplama: {first_dt}   ·   Son Güncelleme: {latest_dt}",
                f"Initial Calculation: {first_dt}   ·   Last Updated: {latest_dt}",
                f"Erstberechnung: {first_dt}   ·   Aktualisiert: {latest_dt}",
            ),
            font=ctk.CTkFont(size=10),
            text_color="#475569",
        ).pack(anchor="w", padx=12, pady=(0, 8))

        if rep.get("unknown_names"):
            uf = ctk.CTkFrame(scroll, fg_color="#FEF3C7", corner_radius=6, border_width=1, border_color="#FDE68A")
            uf.pack(fill="x", padx=10, pady=(0, 8))
            ctk.CTkLabel(
                uf,
                text="⚠ " + self.L("Kod kitabında bulunmayan adlar: ", "Unknown code names: ", "Unbekannte Codes: ") + ", ".join(rep["unknown_names"]),
                font=ctk.CTkFont(size=11),
                text_color="#92400E",
            ).pack(anchor="w", padx=10, pady=6)

        # Per-code table
        ctk.CTkLabel(
            scroll,
            text=self.L("Kod Bazında Uyum", "Agreement by Code", "Übereinstimmung nach Code"),
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#1E293B",
        ).pack(anchor="w", padx=12, pady=(6, 4))

        tbl_f = ctk.CTkFrame(scroll, fg_color="#F8FAFC", corner_radius=6, border_width=1, border_color="#E2E8F0")
        tbl_f.pack(fill="x", padx=10, pady=(0, 10))
        hdr = ctk.CTkFrame(tbl_f, fg_color="#E2E8F0")
        hdr.pack(fill="x")
        cols = [
            (self.L("Kod", "Code", "Code"), 260),
            (self.L("İkisi de", "Both", "Beide"), 80),
            (self.L("Yalnız 1.", "Only 1st", "Nur 1."), 80),
            (self.L("Yalnız 2.", "Only 2nd", "Nur 2."), 80),
            ("%", 70),
        ]
        for lbl, w in cols:
            ctk.CTkLabel(hdr, text=lbl, width=w, anchor="w", font=ctk.CTkFont(size=11, weight="bold"), text_color="#1E293B").pack(side="left", padx=6, pady=4)

        for row in rep["per_code"]:
            rf = ctk.CTkFrame(tbl_f, fg_color="transparent")
            rf.pack(fill="x")
            ctk.CTkLabel(rf, text=row["name"], width=260, anchor="w", font=ctk.CTkFont(size=11), text_color="#0F172A").pack(side="left", padx=6, pady=2)
            ctk.CTkLabel(rf, text=str(row["both"]), width=80, anchor="w", font=ctk.CTkFont(size=11), text_color="#059669").pack(side="left", padx=6, pady=2)
            ctk.CTkLabel(rf, text=str(row["c1_only"]), width=80, anchor="w", font=ctk.CTkFont(size=11), text_color="#B45309").pack(side="left", padx=6, pady=2)
            ctk.CTkLabel(rf, text=str(row["c2_only"]), width=80, anchor="w", font=ctk.CTkFont(size=11), text_color="#7C3AED").pack(side="left", padx=6, pady=2)
            ctk.CTkLabel(rf, text=f"{row['pct']:.1f}%", width=70, anchor="w", font=ctk.CTkFont(size=11, weight="bold"), text_color="#1E293B").pack(side="left", padx=6, pady=2)

        # Disagreement rows
        dis_rows = rep.get("disagree_rows") or []
        ctk.CTkLabel(
            scroll,
            text=self.L(f"Uyuşmayan Satırlar ({len(dis_rows)})", f"Disagreement Lines ({len(dis_rows)})", f"Abweichende Zeilen ({len(dis_rows)})"),
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#991B1B",
        ).pack(anchor="w", padx=12, pady=(6, 4))

        if not dis_rows:
            ctk.CTkLabel(scroll, text="✓ " + self.L("Uyuşmayan satır yok.", "No disagreement lines.", "Keine Abweichungen."), font=ctk.CTkFont(size=11), text_color="#059669").pack(anchor="w", padx=14, pady=(0, 12))
        else:
            for d in dis_rows[:150]:
                df = ctk.CTkFrame(scroll, fg_color="#FEF2F2", corner_radius=6, border_width=1, border_color="#FECACA")
                df.pack(fill="x", padx=10, pady=3)
                top_d = ctk.CTkFrame(df, fg_color="transparent")
                top_d.pack(fill="x", padx=8, pady=(4, 2))
                ctk.CTkLabel(top_d, text=f"[{d['ts']}] {d['text'][:110]}", font=ctk.CTkFont(size=11, weight="bold"), text_color="#1E293B").pack(side="left")
                ctk.CTkButton(
                    top_d,
                    text=self.L("Satıra git", "Go to line", "Zur Zeile"),
                    width=84,
                    height=24,
                    fg_color="#2563EB",
                    font=ctk.CTkFont(size=10, weight="bold"),
                    command=lambda iv_id=d["iv_id"], si=d["seg_idx"]: self._go_to_studio_line(iv_id, si),
                ).pack(side="right")
                ctk.CTkLabel(
                    df,
                    text=f"1. {self.L('Kodlayıcı', 'Coder', 'Codierer')}: {d['c1_label']}   |   2. {self.L('Kodlayıcı', 'Coder', 'Codierer')}: {d['c2_label']}",
                    font=ctk.CTkFont(size=11),
                    text_color="#991B1B",
                ).pack(anchor="w", padx=8, pady=(0, 5))

        self.status_lbl.configure(text=self.L(f"Kodlayıcı Uyumu: {pct_str} ({rep['agree']}/{rep['total']})", f"Intercoder Agreement: {pct_str} ({rep['agree']}/{rep['total']})", f"Übereinstimmung: {pct_str}"))

    # =========================================================================
    # TAB 4: TEMA HİYERARŞİSİ (B5)
    # =========================================================================
    def _render_hierarchy(self):
        tree = self.engine.build_hierarchy_tree()
        ind = self.engine.ensure_schema()
        total_p = tree["total_p"]

        split = ctk.CTkFrame(self.stage, fg_color="transparent")
        split.pack(fill="both", expand=True, padx=8, pady=8)

        left = ctk.CTkFrame(split, fg_color="#F8FAFC", width=440, corner_radius=8, border_width=1, border_color="#CBD5E1")
        left.pack(side="left", fill="y", padx=(0, 8))
        left.pack_propagate(False)

        right = ctk.CTkFrame(split, fg_color="#FFFFFF", corner_radius=8, border_width=1, border_color="#CBD5E1")
        right.pack(side="right", fill="both", expand=True)

        ctk.CTkLabel(left, text=self.L("🌳 Tema → Kategori → Kod Ağacı", "🌳 Theme → Category → Code Tree", "🌳 Themenbaum"), font=ctk.CTkFont(size=12, weight="bold"), text_color="#1E3A8A").pack(anchor="w", padx=10, pady=(8, 4))
        t_scroll = ctk.CTkScrollableFrame(left, fg_color="#FFFFFF")
        t_scroll.pack(fill="both", expand=True, padx=8, pady=(0, 6))

        # Bottom controls: Birleştir, Taşı, Yeniden adlandır + Undo
        ctrl = ctk.CTkFrame(left, fg_color="#EEF2FF", corner_radius=8)
        ctrl.pack(fill="x", padx=8, pady=(0, 8))
        sel_lbl = ctk.CTkLabel(ctrl, text=self.L("Ağaçtan bir başlık seçin", "Select an item from the tree", "Element wählen"), font=ctk.CTkFont(size=11, weight="bold"), text_color="#3730A3")
        sel_lbl.pack(anchor="w", padx=8, pady=(6, 2))

        cur_sel = {"level": None, "id": None, "name": ""}
        tgt_placeholder = self.L("Hedef seçin…", "Select target…", "Ziel wählen…")
        tgt_var = ctk.StringVar(value=tgt_placeholder)
        tgt_menu = ctk.CTkOptionMenu(ctrl, variable=tgt_var, values=[tgt_placeholder], height=26, font=ctk.CTkFont(size=11))
        tgt_menu.pack(fill="x", padx=8, pady=2)
        tgt_action_map = {}

        btn_r = ctk.CTkFrame(ctrl, fg_color="transparent")
        btn_r.pack(fill="x", padx=8, pady=(2, 6))

        ctk.CTkLabel(right, text=self.L("💬 Seçili Başlık Alıntıları (Katılımcı & Profil)", "💬 Selected Item Quotes (Grouped by Participant)", "💬 Zitate"), font=ctk.CTkFont(size=12, weight="bold"), text_color="#1E3A8A").pack(anchor="w", padx=10, pady=(8, 4))
        q_scroll = ctk.CTkScrollableFrame(right, fg_color="#FFFFFF")
        q_scroll.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        def _show_quotes(level: str, item_id: str, name: str, occs: list):
            cur_sel["level"], cur_sel["id"], cur_sel["name"] = level, item_id, name
            sel_lbl.configure(text=f"[{level.upper()}] {name}")
            tgt_action_map.clear()
            opts = [tgt_placeholder]
            if level == "code":
                for k in ind["categories"].values():
                    lbl = self.L(f"📁 Taşı → {k['name']}", f"📁 Move → {k['name']}", f"📁 Verschieben → {k['name']}")
                    tgt_action_map[lbl] = ("cat", k["id"])
                    opts.append(lbl)
                for c in ind["codes"].values():
                    if c["id"] != item_id:
                        lbl = self.L(f"🔀 Birleştir → {c['name']}", f"🔀 Merge → {c['name']}", f"🔀 Zusammenführen → {c['name']}")
                        tgt_action_map[lbl] = ("merge", c["id"])
                        opts.append(lbl)
            elif level == "category":
                for t in ind["themes"].values():
                    lbl = self.L(f"🏷️ Taşı → {t['name']}", f"🏷️ Move → {t['name']}", f"🏷️ Verschieben → {t['name']}")
                    tgt_action_map[lbl] = ("theme", t["id"])
                    opts.append(lbl)
                for k in ind["categories"].values():
                    if k["id"] != item_id:
                        lbl = self.L(f"🔀 Birleştir → {k['name']}", f"🔀 Merge → {k['name']}", f"🔀 Zusammenführen → {k['name']}")
                        tgt_action_map[lbl] = ("merge", k["id"])
                        opts.append(lbl)
            else:
                for t in ind["themes"].values():
                    if t["id"] != item_id:
                        lbl = self.L(f"🔀 Birleştir → {t['name']}", f"🔀 Merge → {t['name']}", f"🔀 Zusammenführen → {t['name']}")
                        tgt_action_map[lbl] = ("merge", t["id"])
                        opts.append(lbl)
            tgt_menu.configure(values=opts)
            tgt_var.set(tgt_placeholder)

            for w in q_scroll.winfo_children():
                w.destroy()
            if not occs:
                ctk.CTkLabel(q_scroll, text=self.L("Bu başlık altında alıntı yok.", "No quotes.", "Keine Zitate."), text_color="#94A3B8").pack(pady=30)
                return
            by_p = {}
            for o in occs:
                by_p.setdefault(o["participant"], []).append(o)
            for pc, p_occs in by_p.items():
                p_occs.sort(key=lambda o: (o.get("iv_id", ""), float(o.get("start", 0.0)), int(o.get("seg_idx", 0))))
                card = ctk.CTkFrame(q_scroll, fg_color="#F8FAFC", corner_radius=8, border_width=1, border_color="#E2E8F0")
                card.pack(fill="x", pady=4)
                prof = self.panel._format_participant_profile_short(pc)
                ctk.CTkLabel(card, text=f"👤 {prof}", font=ctk.CTkFont(size=12, weight="bold"), text_color="#1E3A8A").pack(anchor="w", padx=10, pady=(6, 2))
                for o in p_occs:
                    ctk.CTkLabel(card, text=f"  [{o['ts']}] \"{o['text']}\"", font=ctk.CTkFont(size=11), text_color="#0F172A", wraplength=520, justify="left").pack(anchor="w", padx=12, pady=(1, 3))
                    if o.get("note"):
                        ctk.CTkLabel(card, text=f"     📌 {o['note']}", font=ctk.CTkFont(size=10), text_color="#92400E").pack(anchor="w", padx=14, pady=(0, 3))
            if hasattr(self.panel, "_apply_pal_recursive"):
                self.panel._apply_pal_recursive(q_scroll)

        def _do_move_or_merge():
            lv, iid = cur_sel["level"], cur_sel["id"]
            val = tgt_var.get()
            if not lv or not iid or val not in tgt_action_map:
                return
            act, tid = tgt_action_map[val]
            if act == "cat" and lv == "code":
                self.engine.push_undo("move_code")
                self.engine.assign_code_to_category(iid, tid)
            elif act == "theme" and lv == "category":
                self.engine.push_undo("move_cat")
                self.engine.assign_category_to_theme(iid, tid)
            elif act == "merge":
                if lv == "code":
                    self.engine.push_undo("merge_code")
                    self.mgr.merge_inductive_codes([iid], tid)
                elif lv == "category":
                    self.engine.merge_categories([iid], tid)
                elif lv == "theme":
                    self.engine.merge_themes([iid], tid)
            self._switch_subtab("hierarchy")

        def _do_rename():
            lv, iid = cur_sel["level"], cur_sel["id"]
            if not lv or not iid:
                return
            dlg = ctk.CTkInputDialog(text=self.L(f"Yeni ad ({cur_sel['name']}):", f"New name ({cur_sel['name']}):", f"Neuer Name:"), title=self.L("Yeniden Adlandır", "Rename", "Umbenennen"))
            nm = (dlg.get_input() or "").strip()
            if nm:
                self.engine.rename_item(lv, iid, nm)
                self._switch_subtab("hierarchy")

        def _do_undo():
            if self.engine.undo():
                self._switch_subtab("hierarchy")

        ctk.CTkButton(btn_r, text=self.L("Taşı / Birleştir", "Move / Merge", "Verschieben"), width=110, height=26, fg_color="#4F46E5", font=ctk.CTkFont(size=10, weight="bold"), command=_do_move_or_merge).pack(side="left", padx=2)
        ctk.CTkButton(btn_r, text=self.L("Yeniden Adlandır", "Rename", "Umbenennen"), width=110, height=26, fg_color="#0F766E", font=ctk.CTkFont(size=10, weight="bold"), command=_do_rename).pack(side="left", padx=2)
        ctk.CTkButton(btn_r, text=self.L("↩ Geri Al", "↩ Undo", "↩ Rückgängig"), width=80, height=26, fg_color="#64748B", state="normal" if self.engine.can_undo() else "disabled", font=ctk.CTkFont(size=10, weight="bold"), command=_do_undo).pack(side="right", padx=2)

        first_item = None
        for tn in tree["themes"]:
            w_mark = " ⚠" if tn["warn"] else ""
            t_txt = f"▼ {tn['name']}   ({tn['blocks']} · {tn['participants']}/{total_p}K){w_mark}"
            ctk.CTkButton(t_scroll, text=t_txt, height=28, anchor="w", fg_color="#F5F3FF", hover_color="#EDE9FE", text_color="#4C1D95", font=ctk.CTkFont(size=12, weight="bold"), command=lambda n=tn: _show_quotes("theme", n["id"], n["name"], n["occs"])).pack(fill="x", padx=2, pady=(4, 1))
            if first_item is None:
                first_item = ("theme", tn["id"], tn["name"], tn["occs"])
            for kn in tn["categories"]:
                kw = " ⚠" if kn["warn"] else ""
                k_txt = f"  ├ 📁 {kn['name']}   ({kn['blocks']} · {kn['participants']}/{total_p}K){kw}"
                ctk.CTkButton(t_scroll, text=k_txt, height=26, anchor="w", fg_color="#F8FAFC", hover_color="#E2E8F0", text_color="#0F766E", font=ctk.CTkFont(size=11, weight="bold"), command=lambda n=kn: _show_quotes("category", n["id"], n["name"], n["occs"])).pack(fill="x", padx=8, pady=1)
                for cn in kn["codes"]:
                    cw = " ⚠" if cn["warn"] else ""
                    c_txt = f"     └ {cn['name']}   ({cn['blocks']} · {cn['participants']}K){cw}"
                    ctk.CTkButton(t_scroll, text=c_txt, height=24, anchor="w", fg_color="#FFFFFF", hover_color="#DBEAFE", text_color="#B45309" if cn["warn"] else "#1E293B", font=ctk.CTkFont(size=11), command=lambda n=cn: _show_quotes("code", n["id"], n["name"], n["occs"])).pack(fill="x", padx=14, pady=1)

        if tree["ungrouped_categories"]:
            ctk.CTkLabel(t_scroll, text=self.L("📂 Temasız Kategoriler", "📂 Categories Without Theme", "📂 Kategorien ohne Thema"), font=ctk.CTkFont(size=11, weight="bold"), text_color="#64748B").pack(anchor="w", padx=6, pady=(6, 2))
            for kn in tree["ungrouped_categories"]:
                ctk.CTkButton(t_scroll, text=f"  ├ {kn['name']} ({kn['blocks']} · {kn['participants']}K)", height=25, anchor="w", fg_color="#F8FAFC", text_color="#334155", font=ctk.CTkFont(size=11), command=lambda n=kn: _show_quotes("category", n["id"], n["name"], n["occs"])).pack(fill="x", padx=8, pady=1)
                for cn in kn["codes"]:
                    ctk.CTkButton(t_scroll, text=f"     └ {cn['name']} ({cn['blocks']} · {cn['participants']}K)", height=24, anchor="w", fg_color="#FFFFFF", text_color="#1E293B", font=ctk.CTkFont(size=11), command=lambda n=cn: _show_quotes("code", n["id"], n["name"], n["occs"])).pack(fill="x", padx=14, pady=1)

        if tree["ungrouped_codes"]:
            ctk.CTkLabel(t_scroll, text=self.L("📦 Gruplanmamış Kodlar", "📦 Ungrouped Codes", "📦 Ungruppierte Codes"), font=ctk.CTkFont(size=11, weight="bold"), text_color="#92400E").pack(anchor="w", padx=6, pady=(8, 2))
            for cn in tree["ungrouped_codes"]:
                ctk.CTkButton(t_scroll, text=f"  • {cn['name']} ({cn['blocks']} · {cn['participants']}K)", height=24, anchor="w", fg_color="#FFFBEB", text_color="#78350F", font=ctk.CTkFont(size=11), command=lambda n=cn: _show_quotes("code", n["id"], n["name"], n["occs"])).pack(fill="x", padx=10, pady=1)
                if first_item is None:
                    first_item = ("code", cn["id"], cn["name"], cn["occs"])

        if first_item:
            _show_quotes(*first_item)
        tab_no = 5 if self.mgr.data.get("intercoder_enabled") else 4
        self.status_lbl.configure(text=self.L(f"{tab_no}- Tema Hiyerarşisi (verilerden doğrudan).", f"{tab_no}- Theme Hierarchy (direct from data).", f"{tab_no}- Themen-Hierarchie."))

    # =========================================================================
    # TAB 5: MATRİS (B6)
    # =========================================================================
    def _build_matrix_rows_and_cols(self):
        tree = self.engine.build_hierarchy_tree()
        p_list = tree["all_participants"]
        total_p = len(p_list)

        # Build column groups (either individual participants or grouped by profile field)
        gf = self._matrix_group_field
        if gf:
            groups = {}
            parts = self.mgr.data.get("participants", {})
            for pc in p_list:
                val = str(parts.get(pc, {}).get("fields", {}).get(gf, "") or "").strip() or self.L("(Belirtilmemiş)", "(Unspecified)", "(Ohne Angabe)")
                groups.setdefault(val, []).append(pc)
            col_specs = [(g_lbl, g_pcs) for g_lbl, g_pcs in sorted(groups.items())]
        else:
            col_specs = [(pc, [pc]) for pc in p_list]

        # Build rows based on self._matrix_level ("theme", "category", "code")
        rows = []  # (row_key, label, is_group_hdr, occs, indent)
        lvl = self._matrix_level
        if lvl == "theme":
            for tn in tree["themes"]:
                is_exp = tn["id"] in self._matrix_expanded_themes
                rows.append((f"T:{tn['id']}", f"{'▼' if is_exp else '▶'} {tn['name']}", True, tn["occs"], 0))
                if is_exp:
                    for kn in tn["categories"]:
                        rows.append((f"K:{kn['id']}", f"   └ {kn['name']}", False, kn["occs"], 1))
        elif lvl == "category":
            for tn in tree["themes"]:
                for kn in tn["categories"]:
                    rows.append((f"K:{kn['id']}", f"{tn['name']} › {kn['name']}", False, kn["occs"], 0))
            for kn in tree["ungrouped_categories"]:
                rows.append((f"K:{kn['id']}", kn["name"], False, kn["occs"], 0))
        else:
            for tn in tree["themes"]:
                for kn in tn["categories"]:
                    for cn in kn["codes"]:
                        rows.append((f"C:{cn['id']}", f"{kn['name']} › {cn['name']}", False, cn["occs"], 0))
            for kn in tree["ungrouped_categories"]:
                for cn in kn["codes"]:
                    rows.append((f"C:{cn['id']}", f"{kn['name']} › {cn['name']}", False, cn["occs"], 0))

        # Ungrouped codes at the very end
        if tree["ungrouped_codes"]:
            ung_occs = [o for cn in tree["ungrouped_codes"] for o in cn["occs"]]
            rows.append(("UNG", self.L("📦 Gruplanmamış kodlar", "📦 Ungrouped codes", "📦 Ungruppierte Codes"), False, ung_occs, 0))

        return tree, col_specs, rows, total_p

    def _fmt_freq_pct(self, pct: float) -> str:
        s = f"{float(pct):.1f}"
        lang = str(self.mgr.data.get("language") or getattr(self.panel, "lang", "TR") or "TR").upper()
        if hasattr(self.panel, "app") and hasattr(self.panel.app, "lang_var"):
            lang = str(self.panel.app.lang_var.get() or lang).upper()
        if lang.startswith("TR") or lang.startswith("DE"):
            return s.replace(".", ",")
        return s

    def _render_matrix(self):
        # View Switcher: [Matris] [Frekans Tablosu]
        view_bar = ctk.CTkFrame(self.stage, fg_color="#EEF2FF", corner_radius=8, border_width=1, border_color="#C7D2FE")
        view_bar.pack(fill="x", padx=8, pady=(6, 2))
        ctk.CTkLabel(view_bar, text=self.L("Görünüm:", "View:", "Ansicht:"), font=ctk.CTkFont(size=11, weight="bold"), text_color="#1E3A8A").pack(side="left", padx=(10, 6), pady=5)
        ctk.CTkButton(
            view_bar,
            text=self.L("Matris", "Matrix", "Matrix"),
            width=110,
            height=26,
            fg_color="#2563EB" if self._matrix_view == "matrix" else "#94A3B8",
            font=ctk.CTkFont(size=11, weight="bold"),
            command=lambda: (setattr(self, "_matrix_view", "matrix"), self._switch_subtab("matrix")),
        ).pack(side="left", padx=3, pady=4)
        ctk.CTkButton(
            view_bar,
            text=self.L("Frekans Tablosu", "Frequency Table", "Häufigkeitstabelle"),
            width=145,
            height=26,
            fg_color="#2563EB" if self._matrix_view == "frequency" else "#94A3B8",
            font=ctk.CTkFont(size=11, weight="bold"),
            command=lambda: (setattr(self, "_matrix_view", "frequency"), self._switch_subtab("matrix")),
        ).pack(side="left", padx=3, pady=4)

        if self._matrix_view == "frequency":
            self._render_frequency_table()
            return

        # Controls bar
        ctrl = ctk.CTkFrame(self.stage, fg_color="#F8FAFC", corner_radius=8)
        ctrl.pack(fill="x", padx=8, pady=6)

        ctk.CTkLabel(ctrl, text=self.L("Seviye:", "Level:", "Ebene:"), font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=(10, 4), pady=6)
        lvl_map = {"theme": self.L("Tema", "Theme", "Thema"), "category": self.L("Kategori", "Category", "Kategorie"), "code": self.L("Kod", "Code", "Code")}
        rev_lvl = {v: k for k, v in lvl_map.items()}
        lvl_var = ctk.StringVar(value=lvl_map[self._matrix_level])

        def _on_lvl(ch):
            self._matrix_level = rev_lvl.get(ch, "theme")
            self._switch_subtab("matrix")

        ctk.CTkOptionMenu(ctrl, variable=lvl_var, values=list(lvl_map.values()), width=110, height=26, font=ctk.CTkFont(size=11), command=_on_lvl).pack(side="left", padx=4)

        ctk.CTkLabel(ctrl, text=self.L("Grupla (Profil):", "Group by Profile:", "Gruppieren:"), font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=(12, 4))
        p_fields = [self.L("(Katılımcılar)", "(Participants)", "(Teilnehmer)")] + list(self.mgr.data.get("profile_fields", []))
        cur_gf = self._matrix_group_field or p_fields[0]
        gf_var = ctk.StringVar(value=cur_gf)

        def _on_gf(ch):
            self._matrix_group_field = "" if ch == p_fields[0] else ch
            self._switch_subtab("matrix")

        ctk.CTkOptionMenu(ctrl, variable=gf_var, values=p_fields, width=140, height=26, font=ctk.CTkFont(size=11), command=_on_gf).pack(side="left", padx=4)

        hm_var = ctk.BooleanVar(value=self._matrix_heatmap)
        ctk.CTkCheckBox(ctrl, text=self.L("Renk yoğunluğu", "Heatmap", "Farbverlauf"), variable=hm_var, font=ctk.CTkFont(size=11), command=lambda: (setattr(self, "_matrix_heatmap", hm_var.get()), self._switch_subtab("matrix"))).pack(side="left", padx=12)

        ctk.CTkLabel(ctrl, text=self.L("Hücrede göster:", "Show in cell:", "In Zelle zeigen:"), font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=(10, 4))
        ctk.CTkButton(
            ctrl,
            text=self.L("Sayı", "Count", "Anzahl"),
            width=58,
            height=24,
            fg_color="#2563EB" if self._matrix_cell_mode == "count" else "#94A3B8",
            font=ctk.CTkFont(size=10, weight="bold"),
            command=lambda: (setattr(self, "_matrix_cell_mode", "count"), self._switch_subtab("matrix")),
        ).pack(side="left", padx=2)
        ctk.CTkButton(
            ctrl,
            text=self.L("Özet", "Summary", "Zusammenfassung"),
            width=68,
            height=24,
            fg_color="#2563EB" if self._matrix_cell_mode == "summary" else "#94A3B8",
            font=ctk.CTkFont(size=10, weight="bold"),
            command=lambda: (setattr(self, "_matrix_cell_mode", "summary"), self._switch_subtab("matrix")),
        ).pack(side="left", padx=2)

        tree, col_specs, rows, total_p = self._build_matrix_rows_and_cols()

        split = ctk.CTkFrame(self.stage, fg_color="transparent")
        split.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        # Matrix Area with Frozen Top Row & Frozen Left Column
        mat_wrap = ctk.CTkFrame(split, fg_color="#FFFFFF")
        mat_wrap.pack(side="left", fill="both", expand=True)

        side_q = ctk.CTkFrame(split, fg_color="#F8FAFC", width=300, corner_radius=8, border_width=1, border_color="#CBD5E1")
        side_q.pack(side="right", fill="y", padx=(6, 0))
        side_q.pack_propagate(False)
        ctk.CTkLabel(side_q, text=self.L("💬 Hücre Alıntıları", "💬 Cell Quotes", "💬 Zellenzitate"), font=ctk.CTkFont(size=12, weight="bold"), text_color="#1E3A8A").pack(anchor="w", padx=10, pady=(8, 4))
        side_scroll = ctk.CTkScrollableFrame(side_q, fg_color="#FFFFFF")
        side_scroll.pack(fill="both", expand=True, padx=6, pady=(0, 6))

        def _get_cell_sum(rk: str, cl: str) -> str:
            return str(self.mgr.data.get("matrix_cell_summaries", {}).get(f"{rk}|{cl}", "") or "")

        def _set_cell_sum(rk: str, cl: str, val: str):
            d = self.mgr.data.setdefault("matrix_cell_summaries", {})
            clean = str(val or "").strip()
            if clean:
                d[f"{rk}|{cl}"] = clean
            else:
                d.pop(f"{rk}|{cl}", None)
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

        def _get_col_sum(p_code: str) -> str:
            return str(self.mgr.data.get("participants", {}).get(p_code, {}).get("fields", {}).get("Manuel Profil Notu", "") or "")

        def _set_col_sum(p_code: str, val: str):
            pobj = self.mgr.ensure_participant(p_code)
            pobj.setdefault("fields", {})["Manuel Profil Notu"] = str(val or "").strip()
            self.mgr.save()
            if hasattr(self.panel, "_refresh_profiles_table"):
                try:
                    self.panel._refresh_profiles_table()
                except Exception:
                    pass

        def _show_cell_quotes(r_key: str, row_lbl: str, col_lbl: str, occs: list, col_pcs: list, btn_ref=None, cnt_val=0):
            for w in side_scroll.winfo_children():
                w.destroy()
            pc_set = set(col_pcs)
            hits = [o for o in occs if o["participant"] in pc_set]
            ctk.CTkLabel(side_scroll, text=f"{row_lbl} · {col_lbl} ({len(hits)})", font=ctk.CTkFont(size=11, weight="bold"), text_color="#0F172A", wraplength=260).pack(anchor="w", padx=6, pady=(4, 2))

            # Mandatory Cell Summary box above quotes (auto-saved)
            ctk.CTkLabel(side_scroll, text=self.L("📝 Hücre Özeti (Otomatik Kayıt):", "📝 Cell Summary (Auto-save):", "📝 Zellenzusammenfassung:"), font=ctk.CTkFont(size=10, weight="bold"), text_color="#1E3A8A").pack(anchor="w", padx=6, pady=(4, 2))
            sum_tb = ctk.CTkTextbox(side_scroll, height=78, wrap="word", fg_color="#FFFFFF", border_width=1, border_color="#CBD5E1", font=ctk.CTkFont(size=11))
            sum_tb.pack(fill="x", padx=6, pady=(0, 6))
            sum_tb.insert("1.0", _get_cell_sum(r_key, col_lbl))

            def _save_c_sum(_e=None):
                txt_v = sum_tb.get("1.0", "end-1c").strip()
                _set_cell_sum(r_key, col_lbl, txt_v)
                if btn_ref is not None and btn_ref.winfo_exists():
                    if self._matrix_cell_mode == "summary":
                        disp = (txt_v[:11] + "…") if len(txt_v) > 12 else (txt_v or "–")
                    else:
                        base_t = str(cnt_val) if cnt_val > 0 else "–"
                        disp = f"{base_t} 📝" if txt_v else base_t
                    btn_ref.configure(text=disp)

            sum_tb.bind("<FocusOut>", _save_c_sum)
            sum_tb.bind("<KeyRelease>", lambda _e: _save_c_sum())

            ctk.CTkLabel(side_scroll, text=self.L("Alıntılar:", "Quotes:", "Zitate:"), font=ctk.CTkFont(size=10, weight="bold"), text_color="#475569").pack(anchor="w", padx=6, pady=(2, 2))
            if not hits:
                ctk.CTkLabel(side_scroll, text="–", text_color="#94A3B8").pack(pady=10)
                return
            for o in hits:
                ctk.CTkLabel(side_scroll, text=f"[{o['participant']} · {o['ts']}] \"{o['text']}\"", font=ctk.CTkFont(size=11), wraplength=260, justify="left").pack(anchor="w", padx=6, pady=3)

        def _show_row_summary_editor(r_key: str, row_lbl: str, btn_ref=None):
            for w in side_scroll.winfo_children():
                w.destroy()
            ctk.CTkLabel(side_scroll, text=f"📋 {self.L('Satır Özeti', 'Row Summary', 'Zeilenzusammenfassung')}: {row_lbl}", font=ctk.CTkFont(size=11, weight="bold"), text_color="#0F172A", wraplength=260).pack(anchor="w", padx=6, pady=(6, 4))
            ctk.CTkLabel(side_scroll, text=self.L("Tüm katılımcıların bu tema/kategori hakkındaki görüşlerini karşılaştıran özet (Bulgular İskeleti'ne otomatik eklenir):", "Cross-participant summary for this theme/category (auto-inserted into Findings Skeleton):", "Zusammenfassung (wird in Ergebnisstruktur übernommen):"), font=ctk.CTkFont(size=10), text_color="#475569", wraplength=260, justify="left").pack(anchor="w", padx=6, pady=(0, 4))
            r_tb = ctk.CTkTextbox(side_scroll, height=150, wrap="word", fg_color="#FFFFFF", border_width=1, border_color="#CBD5E1", font=ctk.CTkFont(size=11))
            r_tb.pack(fill="x", padx=6, pady=4)
            r_tb.insert("1.0", _get_row_sum(r_key))

            def _save_r_sum(_e=None):
                txt_v = r_tb.get("1.0", "end-1c").strip()
                _set_row_sum(r_key, txt_v)
                if btn_ref is not None and btn_ref.winfo_exists():
                    btn_ref.configure(text=("📝 " + (txt_v[:9] + "…" if len(txt_v) > 9 else txt_v)) if txt_v else "+")

            r_tb.bind("<FocusOut>", _save_r_sum)
            r_tb.bind("<KeyRelease>", lambda _e: _save_r_sum())

        def _show_col_summary_editor(p_code: str):
            for w in side_scroll.winfo_children():
                w.destroy()
            ctk.CTkLabel(side_scroll, text=f"👤 {self.L('Vaka Özeti', 'Case Summary', 'Fallzusammenfassung')}: {p_code}", font=ctk.CTkFont(size=11, weight="bold"), text_color="#0F172A").pack(anchor="w", padx=6, pady=(6, 4))
            ctk.CTkLabel(side_scroll, text=self.L("Katılımcının tüm görüşmesine dair genel özet (4. Katılımcı Profilleri › Manuel Profil Notu ile aynı veridir):", "Overall interview case summary (synced with Tab 4 › Manual Profile Note):", "Gesamtzusammenfassung (synchron mit Tab 4):"), font=ctk.CTkFont(size=10), text_color="#475569", wraplength=260, justify="left").pack(anchor="w", padx=6, pady=(0, 4))
            c_tb = ctk.CTkTextbox(side_scroll, height=150, wrap="word", fg_color="#FFFFFF", border_width=1, border_color="#CBD5E1", font=ctk.CTkFont(size=11))
            c_tb.pack(fill="x", padx=6, pady=4)
            c_tb.insert("1.0", _get_col_sum(p_code))

            def _save_col_s(_e=None):
                _set_col_sum(p_code, c_tb.get("1.0", "end-1c").strip())

            c_tb.bind("<FocusOut>", _save_col_s)
            c_tb.bind("<KeyRelease>", lambda _e: _save_col_s())

        import tkinter as tk
        # Frozen corner + header + left column + scrollable body using synchronized Canvases
        mat_wrap.grid_rowconfigure(1, weight=1)
        mat_wrap.grid_columnconfigure(1, weight=1)

        col_w = 88
        left_w = 240
        row_h = 32

        corner = ctk.CTkFrame(mat_wrap, fg_color="#0F172A", width=left_w, height=row_h, corner_radius=0)
        corner.grid(row=0, column=0, sticky="nsew")
        corner.pack_propagate(False)
        ctk.CTkLabel(corner, text=self.L("Başlık", "Item", "Element"), font=ctk.CTkFont(size=11, weight="bold"), text_color="#FFFFFF").pack(side="left", padx=8)

        pal = self.panel._theme_pal() if hasattr(self.panel, "_theme_pal") else {"canvas_bg": "#F8FAFC", "card_bg": "#FFFFFF", "card_border": "#E2E8F0", "card_shadow": "#E2E8F0", "card_title": "#0F172A", "card_desc": "#64748B", "is_dark": False}
        is_dark = pal.get("is_dark", False)

        hdr_canvas = tk.Canvas(mat_wrap, height=row_h, bg="#0F172A", highlightthickness=0)
        hdr_canvas.grid(row=0, column=1, sticky="ew")
        left_canvas = tk.Canvas(mat_wrap, width=left_w, bg=pal["canvas_bg"] if is_dark else "#F8FAFC", highlightthickness=0)
        left_canvas.grid(row=1, column=0, sticky="ns")
        body_canvas = tk.Canvas(mat_wrap, bg=pal["card_bg"] if is_dark else "#FFFFFF", highlightthickness=0)
        body_canvas.grid(row=1, column=1, sticky="nsew")

        vbar = ctk.CTkScrollbar(mat_wrap, orientation="vertical")
        vbar.grid(row=1, column=2, sticky="ns")
        hbar = ctk.CTkScrollbar(mat_wrap, orientation="horizontal")
        hbar.grid(row=2, column=1, sticky="ew")

        def _yview(*args):
            body_canvas.yview(*args)
            left_canvas.yview(*args)

        def _xview(*args):
            body_canvas.xview(*args)
            hdr_canvas.xview(*args)

        vbar.configure(command=_yview)
        hbar.configure(command=_xview)
        body_canvas.configure(yscrollcommand=vbar.set, xscrollcommand=hbar.set)

        hdr_inner = ctk.CTkFrame(hdr_canvas, fg_color="#0F172A", corner_radius=0)
        hdr_canvas.create_window((0, 0), window=hdr_inner, anchor="nw")
        left_inner = ctk.CTkFrame(left_canvas, fg_color=pal["canvas_bg"] if is_dark else "#F8FAFC", corner_radius=0)
        left_canvas.create_window((0, 0), window=left_inner, anchor="nw")
        body_inner = ctk.CTkFrame(body_canvas, fg_color=pal["card_bg"] if is_dark else "#FFFFFF", corner_radius=0)
        body_canvas.create_window((0, 0), window=body_inner, anchor="nw")

        all_cols = col_specs + [
            (self.L("Toplam", "Total", "Gesamt"), None),
            (self.L("Katılım", "Part.", "Teiln."), None),
            (self.L("Özet", "Summary", "Zus."), None),
        ]
        for clbl, g_pcs in all_cols:
            is_single_p_col = bool(g_pcs and len(g_pcs) == 1 and not self._matrix_group_field)
            if is_single_p_col:
                ctk.CTkButton(
                    hdr_inner, text=clbl, width=col_w, height=row_h, fg_color="transparent", hover_color="#1E293B",
                    font=ctk.CTkFont(size=10, weight="bold"), text_color="#93C5FD", corner_radius=0,
                    command=lambda pc=g_pcs[0]: _show_col_summary_editor(pc),
                ).pack(side="left", padx=1)
            else:
                ctk.CTkLabel(hdr_inner, text=clbl, width=col_w, height=row_h, font=ctk.CTkFont(size=10, weight="bold"), text_color="#FFFFFF").pack(side="left", padx=1)

        max_cell = 1
        for _, _, _, occs, _ in rows:
            for _, g_pcs in col_specs:
                pc_set = set(g_pcs)
                c = sum(1 for o in occs if o["participant"] in pc_set)
                if c > max_cell:
                    max_cell = c

        def _heat_color(cnt: int):
            if cnt <= 0 or not self._matrix_heatmap:
                return (pal["card_bg"], pal["card_title"]) if is_dark else ("#FFFFFF", "#0F172A")
            ratio = cnt / max(1, max_cell)
            if ratio >= 0.75:
                return "#4F46E5" if is_dark else "#1E40AF", "#FFFFFF"
            if ratio >= 0.45:
                return ("#3730A3", "#FFFFFF") if is_dark else ("#60A5FA", "#0F172A")
            return ("#1E1B4B", "#A5B4FC") if is_dark else ("#DBEAFE", "#1E3A8A")

        for r_key, r_lbl, is_exp_hdr, occs, _ in rows:
            # Left frozen label
            lf = ctk.CTkFrame(left_inner, fg_color=(pal["card_shadow"] if is_exp_hdr else pal["canvas_bg"]) if is_dark else ("#E2E8F0" if is_exp_hdr else "#F8FAFC"), width=left_w, height=row_h, corner_radius=0)
            lf.pack(fill="x", pady=1)
            lf.pack_propagate(False)
            if is_exp_hdr and r_key.startswith("T:"):
                tid = r_key.split(":", 1)[1]
                ctk.CTkButton(
                    lf, text=r_lbl, anchor="w", fg_color="transparent", hover_color=pal["card_border"] if is_dark else "#CBD5E1", text_color=pal["card_title"] if is_dark else "#1E3A8A",
                    font=ctk.CTkFont(size=11, weight="bold"),
                    command=lambda t_id=tid: (self._matrix_expanded_themes.symmetric_difference_update({t_id}), self._switch_subtab("matrix")),
                ).pack(fill="both", expand=True, padx=4)
            else:
                ctk.CTkLabel(lf, text=r_lbl, anchor="w", font=ctk.CTkFont(size=11, weight="bold" if not r_lbl.startswith(" ") else "normal"), text_color=pal["card_title"] if is_dark else "#0F172A").pack(fill="both", expand=True, padx=8)

            # Body cells row
            bf = ctk.CTkFrame(body_inner, fg_color=pal["card_bg"] if is_dark else "#FFFFFF", height=row_h, corner_radius=0)
            bf.pack(fill="x", pady=1)
            for c_lbl, g_pcs in col_specs:
                pc_set = set(g_pcs)
                cnt = sum(1 for o in occs if o["participant"] in pc_set)
                c_sum_txt = _get_cell_sum(r_key, c_lbl)
                bg_c, fg_c = _heat_color(cnt)
                if self._matrix_cell_mode == "summary":
                    cell_disp = (c_sum_txt[:11] + "…") if len(c_sum_txt) > 12 else (c_sum_txt or "–")
                else:
                    base_t = str(cnt) if cnt > 0 else "–"
                    cell_disp = f"{base_t} 📝" if c_sum_txt else base_t
                c_btn = ctk.CTkButton(
                    bf, text=cell_disp, width=col_w, height=row_h - 2, corner_radius=3,
                    fg_color=bg_c, hover_color="#4338CA" if is_dark else "#93C5FD",
                    text_color=fg_c if (cnt > 0 or c_sum_txt) else (pal["card_desc"] if is_dark else "#94A3B8"),
                    font=ctk.CTkFont(size=10 if self._matrix_cell_mode == "summary" else 11, weight="bold" if (cnt > 0 or c_sum_txt) else "normal"),
                )
                c_btn.configure(command=lambda rk=r_key, rl=r_lbl, cl=c_lbl, oc=occs, gp=g_pcs, b=c_btn, cv=cnt: _show_cell_quotes(rk, rl, cl, oc, gp, b, cv))
                c_btn.pack(side="left", padx=1)

            tot_b = len(occs)
            part_cnt = len({o["participant"] for o in occs})
            ctk.CTkLabel(bf, text=str(tot_b), width=col_w, height=row_h - 2, fg_color=pal["canvas_bg"] if is_dark else "#F1F5F9", text_color=pal["card_title"] if is_dark else "#0F172A", font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=1)
            ctk.CTkLabel(bf, text=f"{part_cnt} / {total_p}", width=col_w, height=row_h - 2, fg_color=pal["canvas_bg"] if is_dark else "#F1F5F9", text_color=pal["card_title"] if is_dark else "#0F172A", font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=1)
            r_sum_txt = _get_row_sum(r_key)
            r_sum_btn = ctk.CTkButton(
                bf, text=("📝 " + (r_sum_txt[:9] + "…" if len(r_sum_txt) > 9 else r_sum_txt)) if r_sum_txt else "+",
                width=col_w, height=row_h - 2, corner_radius=3,
                fg_color=pal["canvas_bg"] if is_dark else "#EEF2FF", hover_color="#4338CA" if is_dark else "#C7D2FE",
                text_color=pal["card_title"] if is_dark else "#1E3A8A", font=ctk.CTkFont(size=10, weight="bold"),
            )
            r_sum_btn.configure(command=lambda rk=r_key, rl=r_lbl, b=r_sum_btn: _show_row_summary_editor(rk, rl, b))
            r_sum_btn.pack(side="left", padx=1)

        def _update_scroll_regions(_e=None):
            body_canvas.configure(scrollregion=body_canvas.bbox("all"))
            left_canvas.configure(scrollregion=left_canvas.bbox("all"))
            hdr_canvas.configure(scrollregion=hdr_canvas.bbox("all"))

        body_inner.bind("<Configure>", _update_scroll_regions)
        self.after(50, _update_scroll_regions)
        tab_no = 6 if self.mgr.data.get("intercoder_enabled") else 5
        self.status_lbl.configure(text=self.L(f"{tab_no}- Matris (ilk satır ve ilk sütun sabit).", f"{tab_no}- Matrix (frozen header & first column).", f"{tab_no}- Matrix."))

    def _render_frequency_table(self):
        # Settings bar
        ctrl1 = ctk.CTkFrame(self.stage, fg_color="#F8FAFC", corner_radius=8)
        ctrl1.pack(fill="x", padx=8, pady=(2, 4))

        ctk.CTkLabel(ctrl1, text="f:", font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=(10, 4), pady=5)
        f_map = {
            "participants": self.L("Katılımcı sayısı", "Participant count", "Teilnehmerzahl"),
            "blocks": self.L("Blok sayısı", "Block count", "Blockanzahl"),
        }
        rev_f = {v: k for k, v in f_map.items()}
        f_var = ctk.StringVar(value=f_map[self._freq_f_mode])
        ctk.CTkOptionMenu(
            ctrl1, variable=f_var, values=list(f_map.values()), width=140, height=26, font=ctk.CTkFont(size=11),
            command=lambda ch: (setattr(self, "_freq_f_mode", rev_f.get(ch, "participants")), self._switch_subtab("matrix")),
        ).pack(side="left", padx=4)

        ctk.CTkLabel(ctrl1, text=self.L("Düzen:", "Layout:", "Layout:"), font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=(10, 4))
        lay_map = {
            "per_theme": self.L("Her tema için ayrı tablo", "Separate table per theme", "Pro Thema eine Tabelle"),
            "single": self.L("Tek tablo", "Single table", "Einzeltabelle"),
        }
        rev_lay = {v: k for k, v in lay_map.items()}
        lay_var = ctk.StringVar(value=lay_map[self._freq_layout])
        ctk.CTkOptionMenu(
            ctrl1, variable=lay_var, values=list(lay_map.values()), width=180, height=26, font=ctk.CTkFont(size=11),
            command=lambda ch: (setattr(self, "_freq_layout", rev_lay.get(ch, "per_theme")), self._switch_subtab("matrix")),
        ).pack(side="left", padx=4)

        ctk.CTkLabel(ctrl1, text=self.L("Gruplanmamış:", "Ungrouped:", "Ungruppiert:"), font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=(10, 4))
        ung_map = {
            False: self.L("Dahil etme", "Exclude", "Ausschließen"),
            True: self.L("En sona ekle", "Append at end", "Am Ende anfügen"),
        }
        rev_ung = {v: k for k, v in ung_map.items()}
        ung_var = ctk.StringVar(value=ung_map[self._freq_include_ungrouped])
        ctk.CTkOptionMenu(
            ctrl1, variable=ung_var, values=list(ung_map.values()), width=120, height=26, font=ctk.CTkFont(size=11),
            command=lambda ch: (setattr(self, "_freq_include_ungrouped", rev_ung.get(ch, False)), self._switch_subtab("matrix")),
        ).pack(side="left", padx=4)

        ctk.CTkLabel(ctrl1, text=self.L("Profile göre ayır:", "Split by profile:", "Nach Profil:"), font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=(10, 4))
        none_lbl = self.L("Yok", "None", "Keine")
        pf_opts = [none_lbl] + list(self.mgr.data.get("profile_fields", []))
        sf_var = ctk.StringVar(value=self._freq_split_field or none_lbl)
        ctk.CTkOptionMenu(
            ctrl1, variable=sf_var, values=pf_opts, width=130, height=26, font=ctk.CTkFont(size=11),
            command=lambda ch: (setattr(self, "_freq_split_field", "" if ch == none_lbl else ch), self._switch_subtab("matrix")),
        ).pack(side="left", padx=4)

        # Column toggles row
        ctrl2 = ctk.CTkFrame(self.stage, fg_color="#F8FAFC", corner_radius=8)
        ctrl2.pack(fill="x", padx=8, pady=(0, 4))
        ctk.CTkLabel(ctrl2, text=self.L("Sütunlar:", "Columns:", "Spalten:"), font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=(10, 6), pady=4)
        col_labels = [
            ("theme", self.L("Tema", "Theme", "Thema")),
            ("category", self.L("Kategori", "Category", "Kategorie")),
            ("code", self.L("Kod", "Code", "Code")),
            ("f", "f"),
            ("pct", "%"),
            ("participants", self.L("Katılımcılar", "Participants", "Teilnehmer")),
        ]
        for ck, clbl in col_labels:
            cv = ctk.BooleanVar(value=self._freq_cols.get(ck, True))
            ctk.CTkCheckBox(
                ctrl2, text=clbl, variable=cv, width=78, font=ctk.CTkFont(size=11),
                command=lambda k=ck, v=cv: (self._freq_cols.__setitem__(k, bool(v.get())), self._switch_subtab("matrix")),
            ).pack(side="left", padx=4)

        fdata = self.engine.build_frequency_data(
            f_mode=self._freq_f_mode,
            include_ungrouped=self._freq_include_ungrouped,
            split_field=self._freq_split_field,
            ungrouped_label=self.L("Gruplanmamış Kodlar", "Ungrouped Codes", "Ungruppierte Codes"),
            unspecified_label=self.L("(Belirtilmemiş)", "(Unspecified)", "(Nicht angegeben)"),
        )

        if fdata["audit_warn_count"] > 0:
            aw = ctk.CTkFrame(self.stage, fg_color="#FEF3C7", corner_radius=6, border_width=1, border_color="#FDE68A")
            aw.pack(fill="x", padx=8, pady=(0, 4))
            ctk.CTkLabel(
                aw,
                text="⚠ " + self.L(
                    f"Consistency Audit'te {fdata['audit_warn_count']} sorun var; sayılar etkilenebilir.",
                    f"Consistency Audit has {fdata['audit_warn_count']} issue(s); counts may be affected.",
                    f"Consistency Audit hat {fdata['audit_warn_count']} Problem(e); Zahlen können betroffen sein.",
                ),
                font=ctk.CTkFont(size=11, weight="bold"),
                text_color="#92400E",
            ).pack(anchor="w", padx=10, pady=4)

        split = ctk.CTkFrame(self.stage, fg_color="transparent")
        split.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        tbl_scroll = ctk.CTkScrollableFrame(split, fg_color="#FFFFFF", corner_radius=8, border_width=1, border_color="#CBD5E1")
        tbl_scroll.pack(side="left", fill="both", expand=True)

        side_q = ctk.CTkFrame(split, fg_color="#F8FAFC", width=300, corner_radius=8, border_width=1, border_color="#CBD5E1")
        side_q.pack(side="right", fill="y", padx=(6, 0))
        side_q.pack_propagate(False)
        ctk.CTkLabel(side_q, text=self.L("💬 Hücre Alıntıları", "💬 Cell Quotes", "💬 Zellenzitate"), font=ctk.CTkFont(size=12, weight="bold"), text_color="#1E3A8A").pack(anchor="w", padx=10, pady=(8, 4))
        side_scroll = ctk.CTkScrollableFrame(side_q, fg_color="#FFFFFF")
        side_scroll.pack(fill="both", expand=True, padx=6, pady=(0, 6))

        def _show_freq_quotes(label: str, occs: list):
            for w in side_scroll.winfo_children():
                w.destroy()
            ctk.CTkLabel(side_scroll, text=f"{label} ({len(occs)})", font=ctk.CTkFont(size=11, weight="bold"), text_color="#0F172A", wraplength=260).pack(anchor="w", padx=6, pady=4)
            if not occs:
                ctk.CTkLabel(side_scroll, text="–", text_color="#94A3B8").pack(pady=16)
                return
            for o in occs:
                ctk.CTkLabel(side_scroll, text=f"[{o['participant']} · {o['ts']}] \"{o['text']}\"", font=ctk.CTkFont(size=11), wraplength=260, justify="left").pack(anchor="w", padx=6, pady=3)

        cols = self._freq_cols
        split_vals = fdata["split_vals"]

        if self._freq_layout == "single":
            all_rows = [r for tt in fdata["theme_tables"] for r in tt["rows"]]
            tables_to_draw = [(
                1,
                self.L("Tablo 1. Temalar, kategoriler ve kodlar", "Table 1. Themes, categories and codes", "Tabelle 1. Themen, Kategorien und Codes"),
                all_rows,
            )]
        else:
            tables_to_draw = [
                (
                    idx,
                    self.L(
                        f"Tablo {idx}. {tt['theme_name']} temasına ilişkin kategori ve kodlar",
                        f"Table {idx}. Categories and codes for theme {tt['theme_name']}",
                        f"Tabelle {idx}. Kategorien und Codes zu {tt['theme_name']}",
                    ),
                    tt["rows"],
                )
                for idx, tt in enumerate(fdata["theme_tables"], 1)
            ]

        note_parts = [self.L(f"n = {fdata['coded_n']} görüşme", f"n = {fdata['coded_n']} interviews", f"n = {fdata['coded_n']} Interviews")]
        if not fdata["include_ungrouped"] and fdata["ungrouped_count"] > 0:
            note_parts.append(self.L(
                f"Kategoriye atanmamış {fdata['ungrouped_count']} kod tabloya dahil edilmemiştir.",
                f"{fdata['ungrouped_count']} ungrouped code(s) excluded from table.",
                f"{fdata['ungrouped_count']} nicht gruppierte(r) Code(s) ausgeschlossen.",
            ))
        note_text = self.L("Not: ", "Note: ", "Hinweis: ") + " ".join(note_parts)

        if not tables_to_draw:
            ctk.CTkLabel(tbl_scroll, text=self.L("Gösterilecek tema/kod yok.", "No themes or codes to display.", "Keine Themen oder Codes."), text_color="#64748B").pack(pady=24)

        for _, title_str, rows in tables_to_draw:
            ctk.CTkLabel(tbl_scroll, text=title_str, font=ctk.CTkFont(size=12, weight="bold"), text_color="#0F172A").pack(anchor="w", padx=10, pady=(10, 4))
            tf = ctk.CTkFrame(tbl_scroll, fg_color="#FFFFFF", corner_radius=4, border_width=1, border_color="#CBD5E1")
            tf.pack(fill="x", padx=10, pady=(0, 4))

            hdr = ctk.CTkFrame(tf, fg_color="#F1F5F9")
            hdr.pack(fill="x")
            if cols.get("theme", True):
                ctk.CTkLabel(hdr, text=self.L("Tema", "Theme", "Thema"), width=150, anchor="w", font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=6, pady=4)
            if cols.get("category", True):
                ctk.CTkLabel(hdr, text=self.L("Kategori", "Category", "Kategorie"), width=150, anchor="w", font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=6, pady=4)
            if cols.get("code", True):
                ctk.CTkLabel(hdr, text=self.L("Kod", "Code", "Code"), width=180, anchor="w", font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=6, pady=4)
            if cols.get("f", True):
                if split_vals:
                    for pv in split_vals:
                        ctk.CTkLabel(hdr, text=f"{pv} f", width=75, anchor="center", font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=4, pady=4)
                    ctk.CTkLabel(hdr, text=self.L("Toplam f", "Total f", "Gesamt f"), width=65, anchor="center", font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=4, pady=4)
                else:
                    ctk.CTkLabel(hdr, text="f", width=55, anchor="center", font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=4, pady=4)
            if cols.get("pct", True):
                ctk.CTkLabel(hdr, text="%", width=55, anchor="center", font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=4, pady=4)
            if cols.get("participants", True):
                ctk.CTkLabel(hdr, text=self.L("Katılımcılar", "Participants", "Teilnehmer"), width=190, anchor="w", font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=6, pady=4)

            for r in rows:
                rtype = r.get("row_type", "code")
                row_bg = "#EEF2FF" if rtype == "theme" else ("#F8FAFC" if rtype == "category" else "transparent")
                is_sum = rtype in ("theme", "category")
                rf = ctk.CTkFrame(tf, fg_color=row_bg)
                rf.pack(fill="x")
                if cols.get("theme", True):
                    ctk.CTkLabel(rf, text=r["theme_disp"], width=150, anchor="w", font=ctk.CTkFont(size=11, weight="bold" if r["theme_disp"] else "normal")).pack(side="left", padx=6, pady=2)
                if cols.get("category", True):
                    ctk.CTkLabel(rf, text=r["category_disp"], width=150, anchor="w", font=ctk.CTkFont(size=11, weight="bold" if is_sum and r["category_disp"] else "normal")).pack(side="left", padx=6, pady=2)
                if cols.get("code", True):
                    ctk.CTkLabel(rf, text=r["code"], width=180, anchor="w", font=ctk.CTkFont(size=11)).pack(side="left", padx=6, pady=2)
                q_lbl = r["code"] or r["category"] or r["theme"]
                if cols.get("f", True):
                    if split_vals:
                        for pv in split_vals:
                            ctk.CTkLabel(rf, text=str(r["split_counts"].get(pv, 0)), width=75, anchor="center", font=ctk.CTkFont(size=11, weight="bold" if is_sum else "normal")).pack(side="left", padx=4, pady=2)
                        ctk.CTkButton(
                            rf, text=str(r["f"]), width=65, height=24, fg_color="#EFF6FF", hover_color="#DBEAFE", text_color="#1D4ED8",
                            font=ctk.CTkFont(size=11, weight="bold"),
                            command=lambda lbl=q_lbl, oc=r["occs"]: _show_freq_quotes(lbl, oc),
                        ).pack(side="left", padx=4, pady=2)
                    else:
                        ctk.CTkButton(
                            rf, text=str(r["f"]), width=55, height=24, fg_color="#EFF6FF", hover_color="#DBEAFE", text_color="#1D4ED8",
                            font=ctk.CTkFont(size=11, weight="bold"),
                            command=lambda lbl=q_lbl, oc=r["occs"]: _show_freq_quotes(lbl, oc),
                        ).pack(side="left", padx=4, pady=2)
                if cols.get("pct", True):
                    ctk.CTkLabel(rf, text=self._fmt_freq_pct(r["pct"]), width=55, anchor="center", font=ctk.CTkFont(size=11, weight="bold" if is_sum else "normal")).pack(side="left", padx=4, pady=2)
                if cols.get("participants", True):
                    ctk.CTkLabel(rf, text=r["participants_str"] or "–", width=190, anchor="w", font=ctk.CTkFont(size=11), wraplength=185, justify="left").pack(side="left", padx=6, pady=2)

            ctk.CTkLabel(tbl_scroll, text=note_text, font=ctk.CTkFont(size=10, slant="italic"), text_color="#475569").pack(anchor="w", padx=10, pady=(0, 8))

        tab_no = 6 if self.mgr.data.get("intercoder_enabled") else 5
        self.status_lbl.configure(text=self.L(f"{tab_no}- Frekans Tablosu hazır.", f"{tab_no}- Frequency Table ready.", f"{tab_no}- Häufigkeitstabelle bereit."))

    def _write_apa_freq_table_docx(self, doc, title: str, rows: list, note_text: str, cols: dict, split_vals: list):
        """Write an APA-formatted frequency table to a python-docx Document (no vertical borders, horizontal top/header-bottom/table-bottom only)."""
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn

        p_title = doc.add_paragraph()
        r_t = p_title.add_run(title)
        r_t.bold = True

        headers = []
        if cols.get("theme", True):
            headers.append(self.L("Tema", "Theme", "Thema"))
        if cols.get("category", True):
            headers.append(self.L("Kategori", "Category", "Kategorie"))
        if cols.get("code", True):
            headers.append(self.L("Kod", "Code", "Code"))
        if cols.get("f", True):
            if split_vals:
                for pv in split_vals:
                    headers.append(f"{pv} f")
                headers.append(self.L("Toplam f", "Total f", "Gesamt f"))
            else:
                headers.append("f")
        if cols.get("pct", True):
            headers.append("%")
        if cols.get("participants", True):
            headers.append(self.L("Katılımcılar", "Participants", "Teilnehmer"))

        tbl = doc.add_table(rows=1, cols=len(headers))
        # Clear all default borders
        tbl_pr = tbl._tbl.tblPr
        borders = OxmlElement("w:tblBorders")
        for bname in ("top", "left", "bottom", "right", "insideH", "insideV"):
            el = OxmlElement(f"w:{bname}")
            el.set(qn("w:val"), "none")
            borders.append(el)
        tbl_pr.append(borders)

        def _set_cell_borders(cell, top=False, bottom=False):
            tc_pr = cell._tc.get_or_add_tcPr()
            tcb = OxmlElement("w:tcBorders")
            for bname, on in (("top", top), ("bottom", bottom), ("left", False), ("right", False)):
                el = OxmlElement(f"w:{bname}")
                if on:
                    el.set(qn("w:val"), "single")
                    el.set(qn("w:sz"), "6")
                    el.set(qn("w:space"), "0")
                    el.set(qn("w:color"), "000000")
                else:
                    el.set(qn("w:val"), "none")
                tcb.append(el)
            tc_pr.append(tcb)

        hdr_cells = tbl.rows[0].cells
        for i, htxt in enumerate(headers):
            hdr_cells[i].text = ""
            run = hdr_cells[i].paragraphs[0].add_run(htxt)
            run.bold = True
            _set_cell_borders(hdr_cells[i], top=True, bottom=True)

        for r_idx, r in enumerate(rows):
            rc = tbl.add_row().cells
            vals = []
            if cols.get("theme", True):
                vals.append(r["theme_disp"])
            if cols.get("category", True):
                vals.append(r["category_disp"])
            if cols.get("code", True):
                vals.append(r["code"])
            if cols.get("f", True):
                if split_vals:
                    for pv in split_vals:
                        vals.append(str(r["split_counts"].get(pv, 0)))
                    vals.append(str(r["f"]))
                else:
                    vals.append(str(r["f"]))
            if cols.get("pct", True):
                vals.append(self._fmt_freq_pct(r["pct"]))
            if cols.get("participants", True):
                vals.append(r["participants_str"] or "–")

            is_last = (r_idx == len(rows) - 1)
            for i, vtxt in enumerate(vals):
                rc[i].text = str(vtxt)
                if is_last:
                    _set_cell_borders(rc[i], top=False, bottom=True)

        if note_text:
            p_n = doc.add_paragraph()
            rn = p_n.add_run(note_text)
            rn.italic = True

    # =========================================================================
    # TAB 6: BULGULAR İSKELETİ (B6)
    # =========================================================================
    def _build_findings_data(self, start_sec: int, max_quotes: int, show_codes: bool, include_app: bool, prof_fields: list):
        tree = self.engine.build_hierarchy_tree()
        ind = self.engine.ensure_schema()
        total_p = tree["total_p"]
        parts = self.mgr.data.get("participants", {})

        def _p_meta(pc: str) -> str:
            flds = parts.get(pc, {}).get("fields", {})
            bits = [pc]
            for pf in prof_fields:
                v = str(flds.get(pf, "") or "").strip()
                if v:
                    bits.append(v)
            return ", ".join(bits)

        def _pick_quotes(occs: list, code_id: str = None):
            if not occs or max_quotes <= 0:
                return [], True
            ex_ids = set()
            if code_id and code_id in ind["codes"]:
                ex_ids = set(ind["codes"][code_id].get("example_quote_ids") or [])

            def _okey(o):
                return (str(o.get("iv_id", "")), str(o.get("seg_id", "")), float(o.get("start") or 0.0), str(o.get("text", "")))

            # Priority 1: Codebook example_quote_ids, then Quote-marked rows
            ex_list = [o for o in occs if ex_ids and (o.get("seg_id") in ex_ids or o.get("id") in ex_ids)]
            qm_list = [o for o in occs if o.get("is_quote")]
            selected = []
            seen = set()
            for o in ex_list + qm_list:
                k = _okey(o)
                if k not in seen:
                    seen.add(k)
                    selected.append(o)
                    if len(selected) >= max_quotes:
                        return selected, False

            had_priority = len(selected) > 0
            # Priority 2: Round-robin across participants, ordered by timestamp within each participant
            by_p = {}
            for o in occs:
                if _okey(o) in seen:
                    continue
                by_p.setdefault(str(o.get("participant", "")), []).append(o)
            for p_k in by_p:
                by_p[p_k].sort(key=lambda o: (float(o.get("start") or 0.0), str(o.get("iv_id", ""))))
            p_order = sorted(by_p.keys())
            round_idx = 0
            while len(selected) < max_quotes:
                added_in_round = False
                for p_k in p_order:
                    if round_idx < len(by_p[p_k]):
                        o = by_p[p_k][round_idx]
                        k = _okey(o)
                        if k not in seen:
                            seen.add(k)
                            selected.append(o)
                            added_in_round = True
                            if len(selected) >= max_quotes:
                                break
                if not added_in_round:
                    break
                round_idx += 1

            return selected, (not had_priority)

        return tree, ind, total_p, _p_meta, _pick_quotes

    def _render_findings(self):
        cfg_bar = ctk.CTkFrame(self.stage, fg_color="#F8FAFC", corner_radius=8)
        cfg_bar.pack(fill="x", padx=8, pady=6)

        ctk.CTkLabel(cfg_bar, text=self.L("Başlangıç Bölüm No:", "Start Chapter:", "Startkapitel:"), font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=(8, 3), pady=6)
        sec_e = ctk.CTkEntry(cfg_bar, width=42, height=26)
        sec_e.insert(0, "4")
        sec_e.pack(side="left", padx=(0, 8))

        ctk.CTkLabel(cfg_bar, text=self.L("Kod Başına Alıntı:", "Quotes/Code:", "Zitate/Code:"), font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=(0, 3))
        maxq_e = ctk.CTkEntry(cfg_bar, width=42, height=26)
        maxq_e.insert(0, "3")
        maxq_e.pack(side="left", padx=(0, 8))

        show_codes_v = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(cfg_bar, text=self.L("Kod satırlarını göster", "Show code lines", "Codes zeigen"), variable=show_codes_v, font=ctk.CTkFont(size=11)).pack(side="left", padx=6)

        app_v = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(cfg_bar, text=self.L("Ek 1 & Ek 2", "Appendices 1 & 2", "Anhänge 1 & 2"), variable=app_v, font=ctk.CTkFont(size=11)).pack(side="left", padx=6)

        freq_tbl_v = ctk.BooleanVar(value=getattr(self, "_findings_freq_tables", True))
        ctk.CTkCheckBox(
            cfg_bar,
            text=self.L("Her temanın başına frekans tablosunu ekle", "Add frequency table per theme", "Häufigkeitstabelle pro Thema"),
            variable=freq_tbl_v,
            font=ctk.CTkFont(size=11),
            command=lambda: setattr(self, "_findings_freq_tables", bool(freq_tbl_v.get())),
        ).pack(side="left", padx=6)

        all_pf = list(self.mgr.data.get("profile_fields", []))
        pf_var = ctk.StringVar(value=", ".join(all_pf[:2]))
        ctk.CTkLabel(cfg_bar, text=self.L("Profil Alanları:", "Profile Fields:", "Profilfelder:"), font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=(6, 3))
        pf_e = ctk.CTkEntry(cfg_bar, textvariable=pf_var, width=160, height=26)
        pf_e.pack(side="left", padx=(0, 6))

        preview = ctk.CTkTextbox(self.stage, font=ctk.CTkFont(family="Segoe UI", size=12), fg_color="#FFFFFF", border_width=1, border_color="#CBD5E1")
        preview.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        def _refresh_preview():
            try:
                st_sec = int(sec_e.get().strip() or "4")
            except Exception:
                st_sec = 4
            try:
                mq = max(1, int(maxq_e.get().strip() or "3"))
            except Exception:
                mq = 3
            pfs = [x.strip() for x in pf_var.get().split(",") if x.strip()]
            inc_freq = bool(freq_tbl_v.get())
            self._findings_freq_tables = inc_freq
            self._findings_opts = (st_sec, mq, show_codes_v.get(), app_v.get(), pfs, inc_freq)

            tree, ind, total_p, _p_meta, _pick_quotes = self._build_findings_data(st_sec, mq, show_codes_v.get(), app_v.get(), pfs)
            fdata = self.engine.build_frequency_data(
                f_mode=self._freq_f_mode,
                include_ungrouped=False,
                split_field="",
                ungrouped_label=self.L("Gruplanmamış Kodlar", "Ungrouped Codes", "Ungruppierte Codes"),
                unspecified_label=self.L("(Belirtilmemiş)", "(Unspecified)", "(Nicht angegeben)"),
            ) if inc_freq else None
            ft_by_tid = {tt["theme_id"]: tt for tt in (fdata["theme_tables"] if fdata else [])}
            coded_f = len(tree["coll"]["coded_files"])
            total_f = len(self.mgr.data.get("interviews", []))
            single_file_mode = (coded_f <= 1)
            miss_def_lbl = self.L("tanım eksik", "definition missing", "Definition fehlt")
            lines = []
            if single_file_mode:
                lines.append(self.L(
                    f"ℹ Not: Yalnızca {coded_f}/{total_f} görüşme kodlandı (tek katılımcı etiketi uygulanmadı).",
                    f"ℹ Note: Only {coded_f}/{total_f} interview(s) coded (single-participant tags omitted).",
                    f"ℹ Hinweis: Nur {coded_f}/{total_f} Interview(s) codiert.",
                ))
                lines.append("")
            tbl_counter = 1
            for t_i, tn in enumerate(tree["themes"]):
                t_num = st_sec + t_i
                t_tag = "" if single_file_mode else (self.L(" (tek katılımcı)", " (single participant)", " (einzelner Teilnehmender)") if tn["participants"] == 1 else "")
                lines.append(f"{t_num}. {tn['name']}{t_tag}   [{tn['participants']}/{total_p} · {tn['blocks']} blok]")
                t_rsum = str(self.mgr.data.get("matrix_row_summaries", {}).get(f"T:{tn['id']}", "") or "").strip()
                if t_rsum:
                    lines.append(f"  {self.L('Özet:', 'Summary:', 'Zusammenfassung:')} {t_rsum}")
                if inc_freq and tn["id"] in ft_by_tid and ft_by_tid[tn["id"]]["rows"]:
                    tt = ft_by_tid[tn["id"]]
                    lines.append(self.L(
                        f"  Tablo {tbl_counter}. {tn['name']} temasına ilişkin kategori ve kodlar",
                        f"  Table {tbl_counter}. Categories and codes for theme {tn['name']}",
                        f"  Tabelle {tbl_counter}. Kategorien und Codes zu {tn['name']}",
                    ))
                    for fr in tt["rows"]:
                        lines.append(f"    {fr['category_disp'] or '—'} | {fr['code']} | f={fr['f']} | %{self._fmt_freq_pct(fr['pct'])} | {fr['participants_str'] or '–'}")
                    lines.append(self.L(f"  Not: n = {fdata['coded_n']} görüşme", f"  Note: n = {fdata['coded_n']} interviews", f"  Hinweis: n = {fdata['coded_n']} Interviews"))
                    tbl_counter += 1
                lines.append(self.L("[Araştırmacı yorumu]", "[Researcher commentary]", "[Kommentar des Forschers]"))
                lines.append("")
                for k_i, kn in enumerate(tn["categories"], 1):
                    k_tag = "" if single_file_mode else (self.L(" (tek katılımcı)", " (single participant)", " (einzelner Teilnehmender)") if kn["participants"] == 1 else "")
                    lines.append(f"  {t_num}.{k_i} {kn['name']}{k_tag}   [{kn['participants']}/{total_p} · {kn['blocks']} blok]")
                    k_rsum = str(self.mgr.data.get("matrix_row_summaries", {}).get(f"K:{kn['id']}", "") or "").strip()
                    if k_rsum:
                        lines.append(f"    {self.L('Özet:', 'Summary:', 'Zusammenfassung:')} {k_rsum}")
                    for cn in kn["codes"]:
                        c_tag = "" if single_file_mode else (self.L(" (tek katılımcı)", " (single participant)", " (einzelner Teilnehmender)") if cn["participants"] == 1 else "")
                        if show_codes_v.get():
                            d_val = str(cn.get("definition", "") or "").strip() or miss_def_lbl
                            lines.append(f"    • {cn['name']}{c_tag} ({cn['participants']}/{total_p} · {cn['blocks']}) — {d_val}")
                        qs, fallback = _pick_quotes(cn["occs"], cn.get("id"))
                        if fallback and qs:
                            lines.append(f"      [{self.L('alıntı seçilmedi', 'no quote selected', 'kein Zitat gewählt')}]")
                        for o in qs:
                            lines.append(f"      \"{o['text']}\" ({_p_meta(o['participant'])}, {o['ts']})")
                    lines.append(self.L("  [Araştırmacı yorumu]", "  [Researcher commentary]", "  [Kommentar des Forschers]"))
                    lines.append("")

            if app_v.get():
                lines.append(self.L("=== EK 1: GRUPLANMAMIŞ KODLAR VE ALINTILARI ===", "=== APPENDIX 1: UNGROUPED CODES ===", "=== ANHANG 1 ==="))
                if not tree["ungrouped_codes"]:
                    lines.append("  " + self.L("Gruplanmamış kod yok.", "No ungrouped codes.", "Keine ungruppierten Codes."))
                else:
                    for cn in tree["ungrouped_codes"]:
                        lines.append(f"  • {cn['name']} ({cn['participants']}/{total_p} · {cn['blocks']})")
                        qs, _ = _pick_quotes(cn["occs"], cn.get("id"))
                        for o in qs:
                            lines.append(f"      \"{o['text']}\" ({_p_meta(o['participant'])}, {o['ts']})")
                lines.append("")
                lines.append(self.L("=== EK 2: KOD KİTABI TABLOSU ===", "=== APPENDIX 2: CODEBOOK ===", "=== ANHANG 2: CODEBUCH ==="))
                for cid, cobj in sorted(ind["codes"].items(), key=lambda kv: kv[1]["name"].lower()):
                    d_val = str(cobj.get("definition", "") or "").strip() or miss_def_lbl
                    lines.append(f"  • {cobj['name']}: {d_val}")

            preview.delete("1.0", "end")
            preview.insert("1.0", "\n".join(lines))

        ctk.CTkButton(cfg_bar, text=self.L("↻ Ön İzlemeyi Güncelle", "↻ Update Preview", "↻ Vorschau"), height=26, fg_color="#2563EB", font=ctk.CTkFont(size=11, weight="bold"), command=_refresh_preview).pack(side="right", padx=8)
        _refresh_preview()
        tab_no = 7 if self.mgr.data.get("intercoder_enabled") else 6
        self.status_lbl.configure(text=self.L(f"{tab_no}- Bulgular İskeleti ön izlemesi hazır.", f"{tab_no}- Findings Skeleton preview ready.", f"{tab_no}- Ergebnisstruktur bereit."))

    # =========================================================================
    # B6 EXPORTS: WORD (.docx), EXCEL (.xlsx), REFI-QDA (.qdpx)
    # =========================================================================
    def _export_active_docx(self):
        from docx import Document
        from docx.shared import Inches
        proj_name = self.mgr.data.get("project_name") or "FIELD"
        key = self._active_subtab
        doc = Document()

        if key == "workshop":
            out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Kod_Atolyesi.docx")
            ind = self.engine.ensure_schema()
            coll = self.engine.collect_occurrences()
            doc.add_heading(f"{proj_name} — {self.L('Kod Atölyesi', 'Code Workshop', 'Code-Werkstatt')}", level=1)
            tbl = doc.add_table(rows=1, cols=4)
            tbl.style = "Table Grid"
            hdr = tbl.rows[0].cells
            hdr[0].text = self.L("Kod", "Code", "Code")
            hdr[1].text = self.L("Kategori › Tema", "Category › Theme", "Kategorie › Thema")
            hdr[2].text = self.L("Blok", "Blocks", "Blöcke")
            hdr[3].text = self.L("Katılımcı", "Participants", "Teilnehmer")
            for cobj in sorted(ind["codes"].values(), key=lambda c: c["name"].lower()):
                occs = [o for o in coll["occ_by_code"].get(cobj["id"], []) if o.get("role") != "interviewer"]
                r = tbl.add_row().cells
                r[0].text = cobj["name"]
                r[1].text = self.mgr.get_code_category_theme_label(cobj["id"]) or "-"
                r[2].text = str(len(occs))
                r[3].text = str(len({o["participant"] for o in occs}))

        elif key == "codebook":
            out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Codebook.docx")
            ind = self.engine.ensure_schema()
            coll = self.engine.collect_occurrences()
            doc.add_heading(f"{proj_name} — {self.L('Kod Kitabı (Codebook)', 'Codebook', 'Codebuch')}", level=1)
            tbl = doc.add_table(rows=1, cols=9)
            tbl.style = "Table Grid"
            cols = [
                self.L("Tema", "Theme", "Thema"),
                self.L("Kategori", "Category", "Kategorie"),
                self.L("Kod", "Code", "Code"),
                self.L("Tanım", "Definition", "Definition"),
                self.L("Dahil Etme", "Inclusion", "Einschluss"),
                self.L("Hariç Tutma", "Exclusion", "Ausschluss"),
                self.L("Örnek Alıntı", "Example Quotes", "Beispielzitate"),
                self.L("Blok", "Blocks", "Blöcke"),
                self.L("Katılımcı", "Participants", "Teilnehmer"),
            ]
            for i, h in enumerate(cols):
                tbl.rows[0].cells[i].text = h
            for cid, cobj in sorted(ind["codes"].items(), key=lambda kv: kv[1]["name"].lower()):
                cat_id = cobj.get("category_id")
                cat_obj = ind["categories"].get(cat_id, {}) if cat_id else {}
                th_obj = ind["themes"].get(cat_obj.get("theme_id"), {}) if cat_obj.get("theme_id") else {}
                occs = [o for o in coll["occ_by_code"].get(cid, []) if o.get("role") != "interviewer"]
                ex_set = set(cobj.get("example_quote_ids") or [])
                ex_texts = [f"[{o['participant']} · {o['ts']}] {o['text']}" for o in occs if o["seg_id"] in ex_set]
                r = tbl.add_row().cells
                r[0].text = th_obj.get("name", "-")
                r[1].text = cat_obj.get("name", "-")
                r[2].text = cobj["name"]
                r[3].text = cobj.get("definition", "")
                r[4].text = cobj.get("inclusion", "")
                r[5].text = cobj.get("exclusion", "")
                r[6].text = "\n".join(ex_texts)
                r[7].text = str(len(occs))
                r[8].text = str(len({o["participant"] for o in occs}))

        elif key == "audit":
            out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Consistency_Audit.docx")
            au = self.engine.run_consistency_audit()
            doc.add_heading(f"{proj_name} — {self.L('Tutarlılık Denetimi (Consistency Audit)', 'Consistency Audit', 'Konsistenzprüfung')}", level=1)
            doc.add_heading(self.L("1. Benzer Yazımlar", "1. Spelling Variants", "1. Schreibvarianten"), level=2)
            for lvl, grp in au["spelling_variants"]:
                doc.add_paragraph(f"⚠ [{lvl}] " + " | ".join(nm for _, nm, _ in grp))
            doc.add_heading(self.L("2. Aynı Ad Farklı Seviyede", "2. Same Name Across Levels", "2. Gleicher Name auf verschiedenen Ebenen"), level=2)
            for entries in au["cross_level_same"]:
                doc.add_paragraph("⚠ " + " | ".join(f"{lv}: {nm}" for lv, _, nm in entries))
            doc.add_heading(self.L("3. Şüpheli Kodlar", "3. Suspicious Codes", "3. Verdächtige Codes"), level=2)
            for _, nm, rsn in au["suspicious_codes"]:
                doc.add_paragraph(f"⚠ {nm} ({rsn})")
            doc.add_heading(self.L("4. Eksik Alanlar (Bilgi)", "4. Missing Fields (Info)", "4. Fehlende Felder (Info)"), level=2)
            for _, nm in au["uncategorized_codes"]:
                doc.add_paragraph(f"ℹ {self.L('Kategorisiz', 'Uncategorized', 'Unkategorisiert')}: {nm}")
            for _, nm, knm in au["unthemed_codes"]:
                doc.add_paragraph(f"ℹ {self.L('Temasız', 'Unthemed', 'Ohne Thema')}: {nm} ({knm})")
            doc.add_heading(self.L("5. Kod Kitabı Eksikleri", "5. Codebook Missing Items", "5. Codebuch-Lücken"), level=2)
            for _, nm, md, me in au["codebook_missing"]:
                doc.add_paragraph(f"⚠ {nm} ({self.L('tanım', 'definition', 'Definition')}:{'!' if md else '✓'}, {self.L('örnek', 'example', 'Beispiel')}:{'!' if me else '✓'})")
            doc.add_heading(self.L(f"6. Dağılım (Kodlanmış Dosya: {au['coded_files_count']})", f"6. Distribution (Coded Files: {au['coded_files_count']})", f"6. Verteilung (Dateien: {au['coded_files_count']})"), level=2)
            for _, nm, pc, cnt in au["single_p_codes"]:
                doc.add_paragraph(f"⚠ {nm} — {self.L(f'Tek katılımcı ({pc}, {cnt} blok)', f'Single participant ({pc}, {cnt} block(s))', f'Einzelteilnehmer ({pc}, {cnt})')}")

        elif key == "intercoder":
            out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Kodlayici_Uyumu.docx")
            rep = self.engine.compute_intercoder_agreement()
            doc.add_heading(f"{proj_name} — {self.L('Kodlayıcı Uyumu Raporu', 'Intercoder Agreement Report', 'Intercoder-Übereinstimmungsbericht')}", level=1)
            pct_str = f"{rep['pct']:.1f}%"
            doc.add_paragraph(self.L(
                f"Toplam Uyum: {pct_str} | Kodlanan Satır: {rep['total']} | Görüş Birliği: {rep['agree']} | Görüş Ayrılığı: {rep['disagree']}",
                f"Overall Agreement: {pct_str} | Coded Lines: {rep['total']} | Agree: {rep['agree']} | Disagree: {rep['disagree']}",
                f"Gesamtübereinstimmung: {pct_str} | Zeilen: {rep['total']} | Einig: {rep['agree']} | Uneinig: {rep['disagree']}",
            ))
            doc.add_paragraph(self.L(
                f"İlk Hesaplama Tarihi: {rep.get('first_calc') or '-'} | Son Güncelleme: {rep.get('date') or '-'}",
                f"Initial Calculation Date: {rep.get('first_calc') or '-'} | Last Updated: {rep.get('date') or '-'}",
                f"Erstberechnung: {rep.get('first_calc') or '-'} | Aktualisiert: {rep.get('date') or '-'}",
            ))
            doc.add_heading(self.L("Kod Bazında Uyum Tablosu", "Agreement by Code", "Übereinstimmung nach Code"), level=2)
            tbl = doc.add_table(rows=1, cols=5)
            tbl.style = "Table Grid"
            hdr = tbl.rows[0].cells
            hdr[0].text = self.L("Kod", "Code", "Code")
            hdr[1].text = self.L("İkisi de", "Both", "Beide")
            hdr[2].text = self.L("Yalnız 1.", "Only 1st", "Nur 1.")
            hdr[3].text = self.L("Yalnız 2.", "Only 2nd", "Nur 2.")
            hdr[4].text = "%"
            for row in rep["per_code"]:
                rc = tbl.add_row().cells
                rc[0].text = str(row["name"])
                rc[1].text = str(row["both"])
                rc[2].text = str(row["c1_only"])
                rc[3].text = str(row["c2_only"])
                rc[4].text = f"{row['pct']:.1f}%"
            doc.add_heading(self.L("Yöntem Bölümü İçin Örnek Cümle", "Methods Section Sentence", "Formulierung für den Methodenteil"), level=2)
            doc.add_paragraph(self.L(
                f"Kodlama güvenirliğini değerlendirmek amacıyla bağımsız bir ikinci kodlayıcı aynı kod kitabını kullanarak {rep['total']} kodlanmış satırı değerlendirmiş; iki kodlayıcı arasındaki satır bazlı yüzde uyum oranı %{rep['pct']:.1f} ({rep['agree']}/{rep['total']} görüş birliği) olarak hesaplanmıştır.",
                f"To assess coding reliability, an independent second coder evaluated {rep['total']} coded segments using the same codebook; line-by-line percentage agreement between the two coders was {rep['pct']:.1f}% ({rep['agree']}/{rep['total']} agreements).",
                f"Zur Bewertung der Codierreliabilität codierte eine unabhängige zweite Person {rep['total']} Segmente anhand desselben Codebuchs; die prozentuale Übereinstimmung betrug {rep['pct']:.1f}% ({rep['agree']}/{rep['total']}).",
            ))

        elif key == "hierarchy":
            out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Theme_Hierarchy.docx")
            tree = self.engine.build_hierarchy_tree()
            total_p = tree["total_p"]
            doc.add_heading(f"{proj_name} — {self.L('Tema Hiyerarşisi', 'Theme Hierarchy', 'Themen-Hierarchie')}", level=1)
            for tn in tree["themes"]:
                p = doc.add_paragraph()
                r = p.add_run(
                    self.L(
                        f"▼ {tn['name']}   ({tn['blocks']} blok · {tn['participants']}/{total_p} katılımcı)",
                        f"▼ {tn['name']}   ({tn['blocks']} blocks · {tn['participants']}/{total_p} participants)",
                        f"▼ {tn['name']}   ({tn['blocks']} Blöcke · {tn['participants']}/{total_p} Teilnehmer)",
                    )
                )
                r.bold = True
                for kn in tn["categories"]:
                    pk = doc.add_paragraph()
                    pk.paragraph_format.left_indent = Inches(0.25)
                    rk = pk.add_run(
                        self.L(
                            f"├ {kn['name']}   ({kn['blocks']} blok · {kn['participants']}/{total_p} katılımcı)",
                            f"├ {kn['name']}   ({kn['blocks']} blocks · {kn['participants']}/{total_p} participants)",
                            f"├ {kn['name']}   ({kn['blocks']} Blöcke · {kn['participants']}/{total_p} Teilnehmer)",
                        )
                    )
                    rk.bold = True
                    for cn in kn["codes"]:
                        pc = doc.add_paragraph()
                        pc.paragraph_format.left_indent = Inches(0.5)
                        pc.add_run(
                            self.L(
                                f"└ {cn['name']}   ({cn['blocks']} blok · {cn['participants']} katılımcı)",
                                f"└ {cn['name']}   ({cn['blocks']} blocks · {cn['participants']} participants)",
                                f"└ {cn['name']}   ({cn['blocks']} Blöcke · {cn['participants']} Teilnehmer)",
                            )
                        )
            if tree["ungrouped_codes"]:
                doc.add_heading(self.L("Gruplanmamış Kodlar", "Ungrouped Codes", "Ungruppierte Codes"), level=2)
                for cn in tree["ungrouped_codes"]:
                    doc.add_paragraph(
                        self.L(
                            f"• {cn['name']} ({cn['blocks']} blok · {cn['participants']} katılımcı)",
                            f"• {cn['name']} ({cn['blocks']} blocks · {cn['participants']} participants)",
                            f"• {cn['name']} ({cn['blocks']} Blöcke · {cn['participants']} Teilnehmer)",
                        )
                    )

        elif key == "matrix" and getattr(self, "_matrix_view", "matrix") == "frequency":
            out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Frekans_Tablosu.docx")
            fdata = self.engine.build_frequency_data(
                f_mode=getattr(self, "_freq_f_mode", "participants"),
                include_ungrouped=getattr(self, "_freq_include_ungrouped", False),
                split_field=getattr(self, "_freq_split_field", ""),
                ungrouped_label=self.L("Gruplanmamış Kodlar", "Ungrouped Codes", "Ungruppierte Codes"),
                unspecified_label=self.L("(Belirtilmemiş)", "(Unspecified)", "(Nicht angegeben)"),
            )
            cols = getattr(self, "_freq_cols", {"theme": True, "category": True, "code": True, "f": True, "pct": True, "participants": True})
            note_parts = [self.L(f"n = {fdata['coded_n']} görüşme", f"n = {fdata['coded_n']} interviews", f"n = {fdata['coded_n']} Interviews")]
            if not fdata["include_ungrouped"] and fdata["ungrouped_count"] > 0:
                note_parts.append(self.L(
                    f"Kategoriye atanmamış {fdata['ungrouped_count']} kod tabloya dahil edilmemiştir.",
                    f"{fdata['ungrouped_count']} ungrouped code(s) excluded from table.",
                    f"{fdata['ungrouped_count']} nicht gruppierte(r) Code(s) ausgeschlossen.",
                ))
            note_text = self.L("Not: ", "Note: ", "Hinweis: ") + " ".join(note_parts)
            if getattr(self, "_freq_layout", "per_theme") == "single":
                all_rows = [r for tt in fdata["theme_tables"] for r in tt["rows"]]
                self._write_apa_freq_table_docx(
                    doc,
                    self.L("Tablo 1. Temalar, kategoriler ve kodlar", "Table 1. Themes, categories and codes", "Tabelle 1. Themen, Kategorien und Codes"),
                    all_rows, note_text, cols, fdata["split_vals"],
                )
            else:
                for idx, tt in enumerate(fdata["theme_tables"], 1):
                    self._write_apa_freq_table_docx(
                        doc,
                        self.L(
                            f"Tablo {idx}. {tt['theme_name']} temasına ilişkin kategori ve kodlar",
                            f"Table {idx}. Categories and codes for theme {tt['theme_name']}",
                            f"Tabelle {idx}. Kategorien und Codes zu {tt['theme_name']}",
                        ),
                        tt["rows"], note_text, cols, fdata["split_vals"],
                    )

        elif key == "matrix":
            out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Matrix.docx")
            tree, col_specs, rows, total_p = self._build_matrix_rows_and_cols()
            is_sum_mode = (getattr(self, "_matrix_cell_mode", "count") == "summary")
            cell_sums = self.mgr.data.get("matrix_cell_summaries", {})
            row_sums = self.mgr.data.get("matrix_row_summaries", {})
            if is_sum_mode:
                out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Ozet_Matrisi.docx")
                doc.add_heading(f"{proj_name} — {self.L('Özet Matrisi', 'Summary Matrix', 'Zusammenfassungsmatrix')}", level=1)
                tbl = doc.add_table(rows=1, cols=2 + len(col_specs))
                tbl.style = "Table Grid"
                hdr = tbl.rows[0].cells
                hdr[0].text = self.L("Başlık", "Item", "Element")
                for i, (clbl, _) in enumerate(col_specs, 1):
                    hdr[i].text = clbl
                hdr[1 + len(col_specs)].text = self.L("Satır Özeti", "Row Summary", "Zeilenzusammenfassung")
                for r_key, r_lbl, _, occs, _ in rows:
                    r = tbl.add_row().cells
                    r[0].text = r_lbl
                    for i, (clbl, _) in enumerate(col_specs, 1):
                        r[i].text = str(cell_sums.get(f"{r_key}|{clbl}", "") or "–")
                    r[1 + len(col_specs)].text = str(row_sums.get(r_key, "") or "–")
            else:
                doc.add_heading(f"{proj_name} — {self.L('İçeriksel Matris', 'Content Matrix', 'Inhaltsmatrix')}", level=1)
                tbl = doc.add_table(rows=1, cols=4 + len(col_specs))
                tbl.style = "Table Grid"
                hdr = tbl.rows[0].cells
                hdr[0].text = self.L("Başlık", "Item", "Element")
                for i, (clbl, _) in enumerate(col_specs, 1):
                    hdr[i].text = clbl
                hdr[1 + len(col_specs)].text = self.L("Toplam", "Total", "Gesamt")
                hdr[2 + len(col_specs)].text = self.L("Katılım", "Participation", "Teilnahme")
                hdr[3 + len(col_specs)].text = self.L("Özet", "Summary", "Zus.")
                for r_key, r_lbl, _, occs, _ in rows:
                    r = tbl.add_row().cells
                    r[0].text = r_lbl
                    for i, (_, g_pcs) in enumerate(col_specs, 1):
                        pc_set = set(g_pcs)
                        cnt = sum(1 for o in occs if o["participant"] in pc_set)
                        r[i].text = str(cnt) if cnt > 0 else "–"
                    r[1 + len(col_specs)].text = str(len(occs))
                    r[2 + len(col_specs)].text = f"{len({o['participant'] for o in occs})} / {total_p}"
                    r[3 + len(col_specs)].text = str(row_sums.get(r_key, "") or "–")

        else:  # findings
            out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Findings_Skeleton.docx")
            opts = getattr(self, "_findings_opts", (4, 3, True, True, [], getattr(self, "_findings_freq_tables", True)))
            if len(opts) == 5:
                st_sec, mq, show_codes, include_app, pfs = opts
                inc_freq = getattr(self, "_findings_freq_tables", True)
            else:
                st_sec, mq, show_codes, include_app, pfs, inc_freq = opts
            tree, ind, total_p, _p_meta, _pick_quotes = self._build_findings_data(st_sec, mq, show_codes, include_app, pfs)
            fdata = self.engine.build_frequency_data(
                f_mode=getattr(self, "_freq_f_mode", "participants"),
                include_ungrouped=False,
                split_field="",
                ungrouped_label=self.L("Gruplanmamış Kodlar", "Ungrouped Codes", "Ungruppierte Codes"),
                unspecified_label=self.L("(Belirtilmemiş)", "(Unspecified)", "(Nicht angegeben)"),
            ) if inc_freq else None
            ft_by_tid = {tt["theme_id"]: tt for tt in (fdata["theme_tables"] if fdata else [])}
            coded_f = len(tree["coll"]["coded_files"])
            total_f = len(self.mgr.data.get("interviews", []))
            single_file_mode = (coded_f <= 1)
            miss_def_lbl = self.L("tanım eksik", "definition missing", "Definition fehlt")
            if single_file_mode:
                p_note = doc.add_paragraph()
                r_note = p_note.add_run(self.L(
                    f"ℹ Not: Yalnızca {coded_f}/{total_f} görüşme kodlandı (tek katılımcı etiketi uygulanmadı).",
                    f"ℹ Note: Only {coded_f}/{total_f} interview(s) coded (single-participant tags omitted).",
                    f"ℹ Hinweis: Nur {coded_f}/{total_f} Interview(s) codiert.",
                ))
                r_note.italic = True
            tbl_counter = 1
            for t_i, tn in enumerate(tree["themes"]):
                t_num = st_sec + t_i
                t_tag = "" if single_file_mode else (self.L(" (tek katılımcı)", " (single participant)", " (einzelner Teilnehmender)") if tn["participants"] == 1 else "")
                doc.add_heading(f"{t_num}. {tn['name']}{t_tag}", level=1)
                t_rsum = str(self.mgr.data.get("matrix_row_summaries", {}).get(f"T:{tn['id']}", "") or "").strip()
                if t_rsum:
                    p_ts = doc.add_paragraph()
                    r_ts_lbl = p_ts.add_run(self.L("Özet: ", "Summary: ", "Zusammenfassung: "))
                    r_ts_lbl.bold = True
                    p_ts.add_run(t_rsum)
                if inc_freq and tn["id"] in ft_by_tid and ft_by_tid[tn["id"]]["rows"]:
                    tt = ft_by_tid[tn["id"]]
                    note_txt = self.L(f"Not: n = {fdata['coded_n']} görüşme", f"Note: n = {fdata['coded_n']} interviews", f"Hinweis: n = {fdata['coded_n']} Interviews")
                    self._write_apa_freq_table_docx(
                        doc,
                        self.L(
                            f"Tablo {tbl_counter}. {tn['name']} temasına ilişkin kategori ve kodlar",
                            f"Table {tbl_counter}. Categories and codes for theme {tn['name']}",
                            f"Tabelle {tbl_counter}. Kategorien und Codes zu {tn['name']}",
                        ),
                        tt["rows"],
                        note_txt,
                        {"theme": True, "category": True, "code": True, "f": True, "pct": True, "participants": True},
                        [],
                    )
                    tbl_counter += 1
                pc_t = doc.add_paragraph()
                rc_t = pc_t.add_run(self.L("[Araştırmacı yorumu]", "[Researcher commentary]", "[Kommentar]"))
                rc_t.italic = True
                for k_i, kn in enumerate(tn["categories"], 1):
                    k_tag = "" if single_file_mode else (self.L(" (tek katılımcı)", " (single participant)", " (einzelner Teilnehmender)") if kn["participants"] == 1 else "")
                    doc.add_heading(f"{t_num}.{k_i} {kn['name']}{k_tag}", level=2)
                    k_rsum = str(self.mgr.data.get("matrix_row_summaries", {}).get(f"K:{kn['id']}", "") or "").strip()
                    if k_rsum:
                        p_ks = doc.add_paragraph()
                        r_ks_lbl = p_ks.add_run(self.L("Özet: ", "Summary: ", "Zusammenfassung: "))
                        r_ks_lbl.bold = True
                        p_ks.add_run(k_rsum)
                    for cn in kn["codes"]:
                        c_tag = "" if single_file_mode else (self.L(" (tek katılımcı)", " (single participant)", " (einzelner Teilnehmender)") if cn["participants"] == 1 else "")
                        if show_codes:
                            pc_d = doc.add_paragraph()
                            rc_b = pc_d.add_run(f"{cn['name']}{c_tag} ({cn['participants']}/{total_p} · {cn['blocks']})")
                            rc_b.bold = True
                            d_val = str(cn.get("definition", "") or "").strip() or miss_def_lbl
                            pc_d.add_run(f": {d_val}")
                        qs, fallback = _pick_quotes(cn["occs"], cn.get("id"))
                        if fallback and qs:
                            p_fb = doc.add_paragraph()
                            p_fb.paragraph_format.left_indent = Inches(0.25)
                            r_fb = p_fb.add_run(f"[{self.L('alıntı seçilmedi', 'no quote selected', 'kein Zitat gewählt')}]")
                            r_fb.italic = True
                        for o in qs:
                            pq = doc.add_paragraph()
                            pq.paragraph_format.left_indent = Inches(0.35)
                            rq = pq.add_run(f"\"{o['text']}\" ")
                            rq.italic = True
                            pq.add_run(f"({_p_meta(o['participant'])}, {o['ts']})")
                    pc_k = doc.add_paragraph()
                    rc_k = pc_k.add_run(self.L("[Araştırmacı yorumu]", "[Researcher commentary]", "[Kommentar]"))
                    rc_k.italic = True
            if include_app:
                doc.add_heading(self.L("Ek 1: Gruplanmamış Kodlar", "Appendix 1: Ungrouped Codes", "Anhang 1"), level=1)
                if not tree["ungrouped_codes"]:
                    doc.add_paragraph(self.L("Gruplanmamış kod yok.", "No ungrouped codes.", "Keine ungruppierten Codes."))
                else:
                    for cn in tree["ungrouped_codes"]:
                        p_u = doc.add_paragraph()
                        p_u.add_run(cn["name"]).bold = True
                        qs, _ = _pick_quotes(cn["occs"], cn.get("id"))
                        for o in qs:
                            pq = doc.add_paragraph()
                            pq.paragraph_format.left_indent = Inches(0.35)
                            pq.add_run(f"\"{o['text']}\" ").italic = True
                            pq.add_run(f"({_p_meta(o['participant'])}, {o['ts']})")
                doc.add_heading(self.L("Ek 2: Kod Kitabı", "Appendix 2: Codebook", "Anhang 2: Codebuch"), level=1)
                tbl = doc.add_table(rows=1, cols=3)
                tbl.style = "Table Grid"
                tbl.rows[0].cells[0].text = self.L("Kod", "Code", "Code")
                tbl.rows[0].cells[1].text = self.L("Tanım", "Definition", "Definition")
                tbl.rows[0].cells[2].text = self.L("Kurallar", "Criteria", "Kriterien")
                for _, cobj in sorted(ind["codes"].items(), key=lambda kv: kv[1]["name"].lower()):
                    r = tbl.add_row().cells
                    r[0].text = cobj["name"]
                    r[1].text = str(cobj.get("definition", "") or "").strip() or miss_def_lbl
                    r[2].text = f"{cobj.get('inclusion', '')} / {cobj.get('exclusion', '')}".strip(" /")

        doc.save(out_path)
        from ilber_field_project import open_path_crossplatform
        open_path_crossplatform(out_path)
        return out_path

    def _export_active_excel(self):
        import openpyxl
        proj_name = self.mgr.data.get("project_name") or "FIELD"
        key = self._active_subtab
        wb = openpyxl.Workbook()
        ws = wb.active

        tab_file_map = {
            "workshop": f"{proj_name}_Kod_Atolyesi.xlsx",
            "codebook": f"{proj_name}_Codebook.xlsx",
            "audit": f"{proj_name}_Consistency_Audit.xlsx",
            "intercoder": f"{proj_name}_Kodlayici_Uyumu.xlsx",
            "hierarchy": f"{proj_name}_Theme_Hierarchy.xlsx",
            "matrix": f"{proj_name}_Matrix.xlsx",
            "findings": f"{proj_name}_Findings_Skeleton.xlsx",
        }
        out_path = os.path.join(self.mgr.project_dir, tab_file_map.get(key, f"{proj_name}_Matrix.xlsx"))

        if key == "workshop":
            ws.title = self.L("Kod Atölyesi", "Code Workshop", "Code-Werkstatt")[:31]
            ind = self.engine.ensure_schema()
            coll = self.engine.collect_occurrences()
            ws.append([self.L("Kod", "Code", "Code"), self.L("Kategori › Tema", "Category › Theme", "Kategorie › Thema"), self.L("Blok", "Blocks", "Blöcke"), self.L("Katılımcı", "Participants", "Teilnehmer")])
            for cobj in sorted(ind["codes"].values(), key=lambda c: c["name"].lower()):
                occs = [o for o in coll["occ_by_code"].get(cobj["id"], []) if o.get("role") != "interviewer"]
                ws.append([cobj["name"], self.mgr.get_code_category_theme_label(cobj["id"]) or "-", len(occs), len({o["participant"] for o in occs})])

        elif key == "codebook":
            ws.title = self.L("Kod Kitabı", "Codebook", "Codebuch")[:31]
            ind = self.engine.ensure_schema()
            coll = self.engine.collect_occurrences()
            ws.append([
                self.L("Tema", "Theme", "Thema"), self.L("Kategori", "Category", "Kategorie"),
                self.L("Kod", "Code", "Code"), self.L("Tanım", "Definition", "Definition"),
                self.L("Dahil Etme", "Inclusion", "Einschluss"), self.L("Hariç Tutma", "Exclusion", "Ausschluss"),
                self.L("Örnek Alıntı", "Example Quotes", "Beispielzitate"),
                self.L("Blok", "Blocks", "Blöcke"), self.L("Katılımcı", "Participants", "Teilnehmer"),
            ])
            for cid, cobj in sorted(ind["codes"].items(), key=lambda kv: kv[1]["name"].lower()):
                cat_id = cobj.get("category_id")
                cat_obj = ind["categories"].get(cat_id, {}) if cat_id else {}
                th_obj = ind["themes"].get(cat_obj.get("theme_id"), {}) if cat_obj.get("theme_id") else {}
                occs = [o for o in coll["occ_by_code"].get(cid, []) if o.get("role") != "interviewer"]
                ex_set = set(cobj.get("example_quote_ids") or [])
                ex_texts = [f"[{o['participant']} · {o['ts']}] {o['text']}" for o in occs if o["seg_id"] in ex_set]
                ws.append([
                    th_obj.get("name", "-"), cat_obj.get("name", "-"), cobj["name"],
                    cobj.get("definition", ""), cobj.get("inclusion", ""), cobj.get("exclusion", ""),
                    "\n".join(ex_texts), len(occs), len({o["participant"] for o in occs}),
                ])

        elif key == "audit":
            ws.title = "Consistency Audit"
            au = self.engine.run_consistency_audit()
            ws.append([self.L("Bölüm", "Section", "Abschnitt"), self.L("Durum", "Status", "Status"), self.L("Detay", "Detail", "Detail")])
            for lvl, grp in au["spelling_variants"]:
                ws.append([self.L("1. Benzer Yazımlar", "1. Spelling Variants", "1. Schreibvarianten"), "⚠", f"[{lvl}] " + " | ".join(nm for _, nm, _ in grp)])
            for entries in au["cross_level_same"]:
                ws.append([self.L("2. Seviye Çakışması", "2. Cross-Level", "2. Ebenen"), "⚠", " | ".join(f"{lv}: {nm}" for lv, _, nm in entries)])
            for _, nm, rsn in au["suspicious_codes"]:
                ws.append([self.L("3. Şüpheli Kodlar", "3. Suspicious Codes", "3. Verdächtig"), "⚠", f"{nm} ({rsn})"])
            for _, nm in au["uncategorized_codes"]:
                ws.append([self.L("4. Eksik Alanlar", "4. Missing Fields", "4. Fehlend"), "ℹ", nm])
            for _, nm, md, me in au["codebook_missing"]:
                ws.append([self.L("5. Kod Kitabı", "5. Codebook", "5. Codebuch"), "⚠", f"{nm} (def:{not md}, ex:{not me})"])
            for _, nm, pc, cnt in au["single_p_codes"]:
                ws.append([self.L("6. Dağılım", "6. Distribution", "6. Verteilung"), "⚠", f"{nm} ({pc}, {cnt})"])

        elif key == "intercoder":
            ws.title = self.L("Kodlayıcı Uyumu", "Intercoder Agreement", "Intercoder")[:31]
            rep = self.engine.compute_intercoder_agreement()
            ws.append([self.L("Toplam Uyum (%)", "Overall Agreement (%)", "Übereinstimmung (%)"), round(rep["pct"], 1), self.L("Satır", "Lines", "Zeilen"), rep["total"], self.L("Birlik", "Agree", "Einig"), rep["agree"], self.L("Ayrılık", "Disagree", "Uneinig"), rep["disagree"]])
            ws.append([])
            ws.append([self.L("Kod", "Code", "Code"), self.L("İkisi de", "Both", "Beide"), self.L("Yalnız 1.", "Only 1st", "Nur 1."), self.L("Yalnız 2.", "Only 2nd", "Nur 2."), "%"])
            for row in rep["per_code"]:
                ws.append([row["name"], row["both"], row["c1_only"], row["c2_only"], round(row["pct"], 1)])

        elif key == "hierarchy":
            ws.title = self.L("Tema Hiyerarşisi", "Theme Hierarchy", "Themen-Hierarchie")[:31]
            tree = self.engine.build_hierarchy_tree()
            ws.append([self.L("Seviye", "Level", "Ebene"), self.L("Başlık", "Item", "Element"), self.L("Blok", "Blocks", "Blöcke"), self.L("Katılımcı", "Participants", "Teilnehmer")])
            for tn in tree["themes"]:
                ws.append([self.L("Tema", "Theme", "Thema"), tn["name"], tn["blocks"], tn["participants"]])
                for kn in tn["categories"]:
                    ws.append([self.L("Kategori", "Category", "Kategorie"), f"  {kn['name']}", kn["blocks"], kn["participants"]])
                    for cn in kn["codes"]:
                        ws.append([self.L("Kod", "Code", "Code"), f"    {cn['name']}", cn["blocks"], cn["participants"]])
            for cn in tree["ungrouped_codes"]:
                ws.append([self.L("Gruplanmamış", "Ungrouped", "Ungruppiert"), cn["name"], cn["blocks"], cn["participants"]])

        elif key == "matrix" and getattr(self, "_matrix_view", "matrix") == "frequency":
            out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Frekans_Tablosu.xlsx")
            ws.title = self.L("Frekans Tablosu", "Frequency Table", "Häufigkeitstabelle")[:31]
            fdata = self.engine.build_frequency_data(
                f_mode=getattr(self, "_freq_f_mode", "participants"),
                include_ungrouped=getattr(self, "_freq_include_ungrouped", False),
                split_field=getattr(self, "_freq_split_field", ""),
                ungrouped_label=self.L("Gruplanmamış Kodlar", "Ungrouped Codes", "Ungruppierte Codes"),
                unspecified_label=self.L("(Belirtilmemiş)", "(Unspecified)", "(Nicht angegeben)"),
            )
            split_vals = fdata["split_vals"]
            hdr = [self.L("Tema", "Theme", "Thema"), self.L("Kategori", "Category", "Kategorie"), self.L("Kod", "Code", "Code")]
            if split_vals:
                for pv in split_vals:
                    hdr.append(f"{pv} f")
                hdr.append(self.L("Toplam f", "Total f", "Gesamt f"))
            else:
                hdr.append("f")
            hdr.extend(["%", self.L("Katılımcılar", "Participants", "Teilnehmer")])
            ws.append(hdr)
            for tt in fdata["theme_tables"]:
                for r in tt["rows"]:
                    row_vals = [r["theme"], r["category"], r["code"]]
                    if split_vals:
                        for pv in split_vals:
                            row_vals.append(int(r["split_counts"].get(pv, 0)))
                        row_vals.append(int(r["f"]))
                    else:
                        row_vals.append(int(r["f"]))
                    row_vals.append(float(r["pct"]))
                    row_vals.append(r["participants_str"] or "-")
                    ws.append(row_vals)

        else:  # matrix or findings summary table
            tree, col_specs, rows, total_p = self._build_matrix_rows_and_cols()
            is_sum_mode = (getattr(self, "_matrix_cell_mode", "count") == "summary")
            cell_sums = self.mgr.data.get("matrix_cell_summaries", {})
            row_sums = self.mgr.data.get("matrix_row_summaries", {})
            if is_sum_mode:
                out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_Ozet_Matrisi.xlsx")
                ws.title = self.L("Özet Matrisi", "Summary Matrix", "Zusammenfassungsmatrix")[:31]
                ws.append([self.L("Başlık", "Item", "Element")] + [cl for cl, _ in col_specs] + [self.L("Satır Özeti", "Row Summary", "Zeilenzusammenfassung")])
                for r_key, r_lbl, _, occs, _ in rows:
                    vals = [str(cell_sums.get(f"{r_key}|{cl}", "") or "–") for cl, _ in col_specs]
                    ws.append([r_lbl] + vals + [str(row_sums.get(r_key, "") or "–")])
            else:
                ws.title = self.L("Matris", "Matrix", "Matrix")
                ws.append([self.L("Başlık", "Item", "Element")] + [cl for cl, _ in col_specs] + [self.L("Toplam Blok", "Total Blocks", "Gesamtblöcke"), self.L("Katılım", "Participation", "Teilnahme"), self.L("Özet", "Summary", "Zus.")])
                for r_key, r_lbl, _, occs, _ in rows:
                    vals = [sum(1 for o in occs if o["participant"] in set(gp)) for _, gp in col_specs]
                    ws.append([r_lbl] + vals + [len(occs), len({o["participant"] for o in occs}), str(row_sums.get(r_key, "") or "–")])

        wb.save(out_path)
        from ilber_field_project import open_path_crossplatform
        open_path_crossplatform(out_path)
        return out_path

    def _export_refi_qda(self):
        ind = self.engine.ensure_schema()
        proj_name = self.mgr.data.get("project_name") or "FIELD"
        out_path = os.path.join(self.mgr.project_dir, f"{proj_name}_REFI_QDA.qdpx")

        root = ET.Element("Project", {"xmlns": "urn:QDA-XML:project:1.0", "name": proj_name})
        cb = ET.SubElement(root, "CodeBook")
        codes_el = ET.SubElement(cb, "Codes")
        for cid, cobj in ind["codes"].items():
            desc = cobj.get("definition", "")
            if cobj.get("inclusion"):
                desc += f"\nDahil Etme: {cobj['inclusion']}"
            if cobj.get("exclusion"):
                desc += f"\nHariç Tutma: {cobj['exclusion']}"
            c_el = ET.SubElement(codes_el, "Code", {"guid": cid, "name": cobj["name"], "isCodable": "true"})
            if desc.strip():
                ET.SubElement(c_el, "Description").text = desc.strip()

        qde_xml = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("project.qde", qde_xml)
        messagebox.showinfo(
            self.L("REFI-QDA Hazır", "REFI-QDA Ready", "REFI-QDA Bereit"),
            self.L(f"REFI-QDA paketi oluşturuldu:\n{out_path}", f"REFI-QDA package exported:\n{out_path}", f"REFI-QDA erstellt:\n{out_path}"),
        )
        return out_path
