import os
import sys
import io
import subprocess

# Prevent OpenMP / MKL / HuggingFace Tokenizers threadpool SIGSEGV on macOS & Windows
os.environ.setdefault("KMP_DUPLICATE_LIB_OK", "TRUE")
if sys.platform == "darwin":
    os.environ.setdefault("OMP_NUM_THREADS", "1")
    os.environ.setdefault("MKL_NUM_THREADS", "1")
    os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
    os.environ.setdefault("NUMBA_THREADING_LAYER", "workqueue")
    os.environ.setdefault("NUMBA_NUM_THREADS", "1")
else:
    os.environ.setdefault("OMP_NUM_THREADS", "2")
    os.environ.setdefault("MKL_NUM_THREADS", "2")
os.environ.setdefault("TOKENIZERS_PARALLELISM", "false")
os.environ.setdefault("PYTORCH_ENABLE_MPS_FALLBACK", "1")

# 1. Ensure sys.stdout and sys.stderr are never None in PyInstaller --noconsole builds
#    (prevents tqdm / huggingface / model loaders from crashing on a clean PC)
if sys.stdout is None:
    sys.stdout = io.StringIO()
if sys.stderr is None:
    sys.stderr = io.StringIO()

# 2. Register bundled application directory in PATH so bundled ffmpeg.exe / ffprobe.exe
#    work out-of-the-box on any computer without installing anything externally
_app_dirs = [os.path.dirname(os.path.abspath(__file__))]
if getattr(sys, "frozen", False):
    _app_dirs.insert(0, os.path.dirname(os.path.abspath(sys.executable)))
    if hasattr(sys, "_MEIPASS"):
        _app_dirs.insert(0, sys._MEIPASS)
        if sys._MEIPASS not in sys.path:
            sys.path.append(sys._MEIPASS)
os.environ["PATH"] = os.pathsep.join(_app_dirs) + os.pathsep + os.environ.get("PATH", "")

try:
    import importlib.metadata as _imeta
    _orig_imeta_version = _imeta.version
    _FALLBACK_PKG_VERSIONS = {
        "torch": "2.6.0",
        "torchaudio": "2.6.0",
        "numpy": "1.26.4",
        "transformers": "4.44.2",
        "tokenizers": "0.19.1",
        "huggingface-hub": "0.24.6",
        "huggingface_hub": "0.24.6",
        "safetensors": "0.4.4",
        "tqdm": "4.66.5",
        "regex": "2024.7.24",
        "requests": "2.32.3",
        "packaging": "24.1",
        "filelock": "3.15.4",
        "pyyaml": "6.0.2",
        "sentencepiece": "0.2.0",
    }
    def _safe_imeta_version(pkg_name):
        try:
            return _orig_imeta_version(pkg_name)
        except Exception as e:
            key = str(pkg_name).lower().replace("_", "-")
            if key in _FALLBACK_PKG_VERSIONS:
                return _FALLBACK_PKG_VERSIONS[key]
            raise e
    _imeta.version = _safe_imeta_version
except Exception:
    pass

try:
    import certifi
    if os.path.exists(certifi.where()):
        os.environ.setdefault("SSL_CERT_FILE", certifi.where())
        os.environ.setdefault("REQUESTS_CA_BUNDLE", certifi.where())
except Exception:
    pass

# 3. Prevent any child console window (e.g. ffmpeg called by whisper) from flashing on Windows
if os.name == "nt":
    _orig_popen = subprocess.Popen
    class _NoWindowPopen(_orig_popen):
        def __init__(self, *args, **kwargs):
            if "creationflags" not in kwargs:
                kwargs["creationflags"] = 0x08000000
            else:
                kwargs["creationflags"] |= 0x08000000
            super().__init__(*args, **kwargs)
    subprocess.Popen = _NoWindowPopen

import docx
import re
import shutil
import threading
import time
import datetime
import json
import math
import numpy as np
import customtkinter as ctk
from PIL import Image
from tkinter import filedialog, messagebox
import srt
os.environ.setdefault("translators_default_region", "EN")
os.environ.setdefault("CT2_USE_MKL", "0")


def _lazy_import_whisper():
    """Import numba/torch/whisper on demand so startup UI opens in <0.8 seconds."""
    if "whisper" in sys.modules:
        return sys.modules["whisper"]
    try:
        import numpy as np
        import numpy.core._multiarray_umath  # Ensure NumPy C-API is loaded before torch._C initializes
    except Exception:
        pass
    try:
        import torch
    except Exception:
        pass
    try:
        import types as _types
        import numba as _numba
        if not hasattr(_numba, "jit"):
            def _fallback_jit(*args, **kwargs):
                if len(args) == 1 and callable(args[0]):
                    return args[0]
                return lambda fn: fn
            _numba.jit = _fallback_jit
    except Exception:
        import types as _types
        _fake_numba = _types.ModuleType("numba")
        def _fallback_jit(*args, **kwargs):
            if len(args) == 1 and callable(args[0]):
                return args[0]
            return lambda fn: fn
        _fake_numba.jit = _fallback_jit
        sys.modules["numba"] = _fake_numba
    import whisper as _wh
    return _wh

from ilber_core_utils import (
    resource_path,
    open_path_crossplatform,
    format_ts_hms,
    format_ts_srt,
    format_ts_vtt,
    clean_markdown_text,
    add_formatted_text_to_doc,
    enforce_subtitle_rules,
    write_srt_file,
    write_vtt_file,
    acoustic_diarize_segments,
    detect_anonymization_candidates,
    run_edu_4stage_pipeline,
    save_bilingual_word_doc,
    generate_field_ai_suggestions,
    export_field_outputs,
    extract_text_from_image_offline,
    _clean_ocr_turkish_text,
    resolve_response_language,
    analyze_question_structure_offline,
    solve_question_with_teacher_engine_offline,
    verify_and_fix_answer_option,
    load_glossary_terms,
    translate_texts_high_quality,
    translate_docx_preserve_format,
    translate_pdf_preserve_format,
    translate_xlsx_preserve_format,
    translate_txt_preserve_format,
)
from ilber_ui_dialogs import InteractiveSegmentEditor, FieldResearchStudio, ScreenSnipperOverlay, DocumentTranslationEditor
from ilber_license import SupabaseLicenseManager, PACKAGE_TIERS, generate_signed_license_key


SUPPORTED_MEDIA_EXTS = (
    ("Medya Dosyaları (Ses & Video)", "*.mp3 *.wav *.m4a *.ogg *.flac *.mp4 *.mov *.mkv *.webm"),
    ("Ses Dosyaları", "*.mp3 *.wav *.m4a *.ogg *.flac"),
    ("Video Dosyaları", "*.mp4 *.mov *.mkv *.webm"),
    ("Tüm Dosyalar", "*.*"),
)

SUPPORTED_DOC_EXTS = (
    ("Belgeler (.docx, .pptx, .xlsx, .txt)", "*.docx *.pptx *.xlsx *.txt"),
    ("Word Belgeleri (*.docx)", "*.docx"),
    ("PowerPoint Sunumları (*.pptx)", "*.pptx"),
    ("Excel Tabloları (*.xlsx)", "*.xlsx"),
    ("Metin Dosyaları (*.txt)", "*.txt"),
    ("Tüm Dosyalar", "*.*"),
)

SUPPORTED_GLOSSARY_EXTS = (
    ("Terim Sözlüğü Dosyaları (.xlsx, .csv, .txt, .docx)", "*.xlsx *.csv *.txt *.tsv *.docx"),
    ("Excel Sözlük (*.xlsx)", "*.xlsx"),
    ("CSV / Metin Sözlük (*.csv, *.txt)", "*.csv *.txt *.tsv"),
    ("Word Sözlük (*.docx)", "*.docx"),
    ("Tüm Dosyalar", "*.*"),
)

SUPPORTED_CHAT_EXTS = (
    ("Görsel, PDF, Ses ve Video", "*.png *.jpg *.jpeg *.bmp *.webp *.pdf *.mp3 *.wav *.m4a *.ogg *.flac *.mp4 *.mov *.mkv *.webm"),
    ("Görsel / Fotoğraf Dosyaları", "*.png *.jpg *.jpeg *.bmp *.webp"),
    ("PDF Belgeleri", "*.pdf"),
    ("Tüm Dosyalar", "*.*"),
)

LANG_MAP = {
    "Auto": "auto",
    "OCR Only (Extract Text)": "ocr_only",
    "Sadece OCR (Metne Dönüştür)": "ocr_only",
    "Turkish": "tr",
    "English": "en",
    "German": "de",
    "Spanish": "es",
    "French": "fr",
    "Italian": "it",
    "Russian": "ru",
    "Arabic": "ar",
    "Chinese": "zh",
    "Japanese": "ja",
    "Korean": "ko",
    "Portuguese": "pt",
    "Dutch": "nl",
    "Polish": "pl",
    "Ukrainian": "uk",
    "Persian": "fa",
    "Azerbaijani": "az",
    "Greek": "el",
    "Romanian": "ro",
    "Swedish": "sv",
    "Hindi": "hi",
    "Indonesian": "id",
    "Czech": "cs",
    "Hungarian": "hu",
    "Vietnamese": "vi",
}

TARGET_LANGS = [
    "Turkish", "English", "German", "Spanish", "French",
    "Italian", "Russian", "Arabic", "Chinese", "Japanese",
    "Korean", "Portuguese", "Dutch", "Polish", "Ukrainian",
    "Persian", "Azerbaijani", "Greek", "Romanian", "Swedish",
    "Hindi", "Indonesian", "Czech", "Hungarian", "Vietnamese",
]

EDU_TARGET_LANGS = list(TARGET_LANGS)


UI_DICT = {
    "tr": {
        "btn_back": "← Geri Dön",
        "btn_file": "Dosya Seç",
        "btn_start_proc": "İşlemi Başlat",
        "btn_processing": "⏳ İşleniyor...",
        "btn_record": "🎙️ Mikrofon Kaydını Başlat",
        "btn_record_stop": "⏹️ Kaydı Bitir ve Deşifre Et",
        "log_wait_mic": "🎙️ Mikrofon kaydı başladı. Konuşabilirsiniz...",
        "log_err_file": "❌ Lütfen önce bir ses veya video dosyası seçin!",
        "log_loading": "[1] Yapay Zeka Paketi Yükleniyor... (İlk yükleme birkaç saniye sürebilir)",
        "log_loaded": "✓ Yapay zeka paketi yüklendi.",
        "nav_home": "🏠 Ana Sayfa",
        "nav_chat": "🤖 AI Sohbet & PDF (Ekstra)",
        "nav_files": "📁 Projelerim",
        "nav_history": "⏱️ Geçmiş",
        "nav_settings": "⚙️ Ayarlar",
        "banner_title": "ILBER ile sınırları kaldırın.",
        "badge_tags": "%100 GİZLİ · İNTERNETSİZ · ABONELİKSİZ",
        "banner_sub": "Ses ve videolarınızı yerel yapay zeka ile metne, ders notuna, çeviriye ve akademik veriye dönüştürün.",
        "c1_t": "MIC · Aynı Dilde Deşifre",
        "c1_d": "Ses ve videolarınızı kaynak dilde zaman damgalı metne dönüştürün. Word, TXT, SRT ve VTT olarak dışa aktarın.",
        "c1_b": "MIC  Word/TXT  SRT/VTT",
        "c2_t": "DOC · Format Korumalı Belge & Doküman Çevirici",
        "c2_d": "Word (.docx), PowerPoint (.pptx), Excel (.xlsx) ve TXT belgelerinizi sayfa düzenini, tablolarını ve formatını birebir koruyarak çevirin. İsteğe bağlı Terim Sözlüğü destekler.",
        "c2_b": "DOC  DOCX/PPTX/XLSX  Terim Sözlüğü",
        "c3_t": "GLOBE · Video Çeviri Stüdyosu",
        "c3_d": "Videolarınız için standartlara uygun (42 krk/2 satır) altyazı üretin, çoklu hedef dile çapraz çevirin ve videoya gömün.",
        "c3_b": "GLOBE  Çapraz Çeviri  MP4/SRT/VTT",
        "c4_t": "FIELD · Araştırmacı Araç Kutusu",
        "c4_d": "Nitel araştırmalar için ses üzerinden konuşmacı ayrımı, saha notları ve NVivo/MAXQDA çıktısı.",
        "c4_b": "FIELD  Diarization  NVivo/MAXQDA",
        "c5_t": "DOC · Format Korumalı Belge & Doküman Çevirici",
        "c5_d": "Word (.docx), PDF (.pdf), Excel (.xlsx) ve TXT belgelerinizi sayfa düzenini, tablolarını ve formatını birebir koruyarak çevirin. İsteğe bağlı Terim Sözlüğü destekler.",
        "mic_note": "ℹ️ Bilgi: Amatör araştırmacılar MIC modülünü kullanabilir; ancak konuşmacı ayrımı ve saha notları yalnızca FIELD segmentindedir.",
        "src_lang_lbl": "Kaynak Dil (Otomatik / Elle):",
        "edu_trans_lbl": "Çeviri & Çıktı Biçimi (Çevrimdışı Motor):",
        "edu_trans_none": "Çeviri Yok (Yalnızca Kaynak Dil)",
        "edu_trans_bi": "Çift Dilli Word Tablosu (Kaynak + Çeviri Yan Yana)",
        "tgt_lang_lbl": "Hedef Dil:",
        "globe_multi_lbl": "Hedef Dil (Doğrudan Çapraz Çeviri):",
        "globe_burn_mp4": "Altyazıyı Videoya Göm (.mp4)",
        "field_meta_title": "Görüşme Bilgileri Formu (Saha Künyesi)",
        "field_date": "Tarih:",
        "field_loc": "Yer:",
        "field_pcode": "Katılımcı Kodu:",
        "field_interviewer": "Görüşmeci:",
        "field_spk_count": "Konuşmacı Sayısı:",
        "field_ctx": "Bağlam / Gözlem Notu:",
        "field_trans_chk": "Deşifreyi Başka Dile Çevir (Çevrimdışı Motor)",
        "field_ethics_title": "Çeviri ve Etik Kurul Onay Uyarısı (FIELD)",
        "field_ethics_msg": "Çeviri işlemi seçildi. Ses dosyası bilgisayarınızda kalır ve çeviri tamamen yerel olarak yapılır.\n\nEtik kurul onayınızın çeviri işlemine izin verdiğinden emin misiniz?",
        "title_files": "Projelerim", "search_placeholder": "Proje veya dosya ara...", "btn_upload": "+ Dosya Yükle", "msg_uploaded": "✔ Yüklendi!",
        "quick_access": "Hızlı Erişim", "folder_trans": "Dökümler", "folder_ups": "Yüklemeler", "folder_subs": "Altyazılar", "files_count": "dosya",
        "recent_files": "Son Dosyalar", "no_files": "ILBER_Workspace içinde dosya bulunamadı.",
        "title_history": "İşlem Geçmişi", "stat_trans": "Toplam Deşifre", "stat_subs": "Altyazı & Çeviri", "stat_storage": "Kullanılan Alan",
        "timeline_title": "Son İşlemler", "no_history": "Henüz işlem yok. Geçmişi görmek için bir dosya işleyin.",
        "act_processed": "Dosya İşlendi", "act_transcribed": "Ses Metne Dönüştürüldü", "act_extracted": "Sesten MP3 Çıkarıldı",
        "act_srt": "Altyazı Üretildi (SRT/VTT)", "act_translated": "Video Çevrildi", "file_prefix": "Dosya:",
        "title_settings": "Ayarlar", "pop_edit_title": "Düzenleme Ekranı", "pop_edit_msg": "Metni aşağıda kontrol edip düzenleyebilirsiniz (Ham Markdown işaretleri temizlenmiştir):", "pop_save": "✓ Kaydet ve Dışa Aktar", "pop_report_title": "DOC Ders Özeti ve Tekrar Soruları Kontrolü", "pop_qa_title": "Soru-Cevap / Röportaj Raporu:", "set_sub_pref": "Altyazı Tercihleri", "set_font_size": "Yazı Boyutu", "set_pos": "Ekran Konumu",
        "set_sub_style": "Altyazı Stili", "style_classic": "Klasik Beyaz", "style_yellow": "Sarı Kalın Çerçeveli", "style_black": "Siyah Kutu",
        "set_gen_pref": "Genel Tercihler", "set_def_lang": "Varsayılan Çeviri Dili",
        "set_data_mgmt": "Veri Yönetimi", "set_data_desc": "Çalışma alanındaki tüm dosyaları (Dökümler, Yüklemeler, Altyazılar) kalıcı olarak sil.",
        "set_clear_btn": "Tüm Verileri Temizle", "warn_title": "Uyarı", "warn_desc": "Üretilen tüm dosyaları silmek istediğinize emin misiniz? Bu işlem geri alınamaz.",
        "succ_title": "Başarılı", "succ_desc": "Çalışma alanı başarıyla temizlendi!",
        "chat_placeholder": "Yapay zekaya istediğinizi sorun (veya PDF/Video yükleyip içeriğini sorun)...",
        "chat_send": "Sor",
        "chat_memorize": "Dosyayı (PDF / Video / Ses) Hafızaya Al",
        "btn_open_extra": "Aç →",
        "mic_hint_idle": "Mikrofonla doğrudan ses kaydedip anında metne dönüştürebilirsiniz.",
        "mic_hint_rec": "🔴 Mikrofon kaydı sürüyor... Konuşmanız bitince butona tekrar basın.",
        "mic_hint_done": "✔ Mikrofon kaydı tamamlandı, metne dönüştürülüyor...",
        "busy_thinking": "⏳ Yapay zeka çalışıyor, lütfen bekleyin...",
        "busy_chat": "⏳ Yapay zeka sorunuzu analiz ediyor ve yanıt üretiyor, lütfen bekleyin...",
        "btn_wait_short": "⏳ Bekleyin...",
        "sec_unit": "sn",
        "log_trans_loading": "      [Çevrimdışı Çeviri] Yapay Zeka Çeviri Paketi yükleniyor...",
        "log_trans_loaded": "      ✓ Yapay Zeka Çeviri Paketi hazır.",
        "log_trans_prog": "%100 Çevrimdışı Çeviri",
    },
    "en": {
        "btn_back": "← Go Back",
        "btn_file": "Select File",
        "btn_start_proc": "Start Process",
        "btn_processing": "⏳ Processing...",
        "btn_record": "🎙️ Start Microphone Recording",
        "btn_record_stop": "⏹️ Stop & Transcribe",
        "log_wait_mic": "🎙️ Microphone recording started. You can speak now...",
        "log_err_file": "❌ Please select an audio or video file first!",
        "log_loading": "[1] Loading AI Package... (May take a few seconds)",
        "log_loaded": "✓ AI package loaded.",
        "nav_home": "🏠 Home",
        "nav_chat": "🎓 DOC · AI Tutor",
        "nav_files": "📁 My Projects",
        "nav_history": "⏱️ History",
        "nav_settings": "⚙️ Settings",
        "banner_title": "Remove borders with ILBER.",
        "badge_tags": "100% OFFLINE · PRIVATE · NO SUBSCRIPTION",
        "banner_sub": "Transform your audio and video into transcripts, verified lecture notes, translations, and qualitative research data locally.",
        "c1_t": "MIC · Same-Language Transcription",
        "c1_d": "Transcribe audio or video in its source language with timestamps. Export as Word, TXT, SRT, and VTT.",
        "c1_b": "MIC  Word/TXT  SRT/VTT",
        "c2_t": "DOC · Format-Preserving Document Translator",
        "c2_d": "Translate Word (.docx), PowerPoint (.pptx), Excel (.xlsx), and TXT documents while preserving exact layout, tables, and formatting. Optional Terminology Glossary support.",
        "c2_b": "DOC  DOCX/PPTX/XLSX  Glossary Support",
        "c3_t": "GLOBE · Video Translation Studio",
        "c3_d": "Generate standard subtitles (42 chars/2 lines), cross-translate into multiple languages, and burn into MP4.",
        "c3_b": "GLOBE  Cross-Translate  MP4/SRT/VTT",
        "c4_t": "FIELD · Researcher Toolbox",
        "c4_d": "Audio-based speaker diarization, field notes, and NVivo/MAXQDA exports for qualitative researchers.",
        "c4_b": "FIELD  Diarization  NVivo/MAXQDA",
        "c5_t": "DOC · Format-Preserving Document Translator",
        "c5_d": "Translate Word (.docx), PDF (.pdf), Excel (.xlsx), and TXT documents while preserving exact layout, tables, and formatting. Optional Terminology Glossary support.",
        "mic_note": "ℹ️ Note: Amateur researchers can use MIC; however, speaker diarization and field notes are in the FIELD segment.",
        "src_lang_lbl": "Source Language (Auto / Manual):",
        "edu_trans_lbl": "Translation & Output Mode (Offline Engine):",
        "edu_trans_none": "No Translation (Source Language Only)",
        "edu_trans_bi": "Bilingual Word Table (Source + Translation Side-by-Side)",
        "tgt_lang_lbl": "Target Language:",
        "globe_multi_lbl": "Target Language (Direct Cross-Translation):",
        "globe_burn_mp4": "Burn Subtitles into Video (.mp4)",
        "field_meta_title": "Interview Metadata Form (Field Header)",
        "field_date": "Date:",
        "field_loc": "Location:",
        "field_pcode": "Participant Code:",
        "field_interviewer": "Interviewer:",
        "field_spk_count": "Speaker Count:",
        "field_ctx": "Context / Observation Note:",
        "field_trans_chk": "Translate Transcript (Offline Engine)",
        "field_ethics_title": "Translation & Ethics Board Warning (FIELD)",
        "field_ethics_msg": "Translation selected. The audio file never leaves your computer and translation is performed locally.\n\nPlease confirm that your ethics approval permits translation.",
        "title_files": "My Projects", "search_placeholder": "Search projects or files...", "btn_upload": "+ Upload File", "msg_uploaded": "✔ Uploaded!",
        "quick_access": "Quick Access", "folder_trans": "Transcripts", "folder_ups": "Uploads", "folder_subs": "Subtitles", "files_count": "files",
        "recent_files": "Recent Files", "no_files": "No files found in ILBER_Workspace.",
        "title_history": "History & Activity", "stat_trans": "Total Transcriptions", "stat_subs": "Subtitles & Translations", "stat_storage": "Storage Used",
        "timeline_title": "Recent Activity Timeline", "no_history": "No activity yet. Process a file to see your history here.",
        "act_processed": "Processed File", "act_transcribed": "Audio Transcribed to Text", "act_extracted": "Audio Extracted from Video",
        "act_srt": "Generated Subtitles (SRT/VTT)", "act_translated": "Video Translated & Subbed", "file_prefix": "File:",
        "title_settings": "Settings", "pop_edit_title": "Edit Screen", "pop_edit_msg": "Review and edit the text below (raw Markdown symbols have been cleaned):", "pop_save": "✓ Save and Export", "pop_report_title": "DOC Lecture Summary & Review Questions", "pop_qa_title": "Q&A / Interview Report:", "set_sub_pref": "Subtitle Preferences", "set_font_size": "Font Size", "set_pos": "Screen Position",
        "set_sub_style": "Subtitle Style", "style_classic": "Classic White", "style_yellow": "Yellow Outlined", "style_black": "Black Box",
        "set_gen_pref": "General Preferences", "set_def_lang": "Default Translation Language",
        "set_data_mgmt": "Data Management", "set_data_desc": "Permanently delete all workspace files (Transcripts, Uploads, Subtitles).",
        "set_clear_btn": "Clear Workspace Data", "warn_title": "Warning", "warn_desc": "Are you sure you want to delete all generated files? This cannot be undone.",
        "succ_title": "Success", "succ_desc": "Workspace cleared successfully!",
        "chat_placeholder": "Ask AI anything (or upload a PDF/Video and ask about its content)...",
        "chat_send": "Ask",
        "chat_memorize": "Memorize File (PDF / Video / Audio)",
        "btn_open_extra": "Open →",
        "mic_hint_idle": "Record directly from your microphone and transcribe into text immediately.",
        "mic_hint_rec": "🔴 Recording in progress... Click the button again when finished speaking.",
        "mic_hint_done": "✔ Recording completed, converting speech to text...",
        "busy_thinking": "⏳ AI is working, please wait...",
        "busy_chat": "⏳ AI is analyzing your question and generating a response, please wait...",
        "btn_wait_short": "⏳ Please wait...",
        "sec_unit": "s",
        "log_trans_loading": "      [Offline Translation] Loading AI Translation Package...",
        "log_trans_loaded": "      ✓ AI Translation Package ready.",
        "log_trans_prog": "100% Offline Translation",
    },
    "de": {
        "btn_back": "← Zurück",
        "btn_file": "Datei Auswählen",
        "btn_start_proc": "Prozess Starten",
        "btn_processing": "⏳ Wird bearbeitet...",
        "btn_record": "🎙️ Mikrofonaufnahme Starten",
        "btn_record_stop": "⏹️ Stopp & Transkribieren",
        "log_wait_mic": "🎙️ Mikrofonaufnahme gestartet. Sie können jetzt sprechen...",
        "log_err_file": "❌ Bitte wählen Sie zuerst eine Audio- oder Videodatei aus!",
        "log_loading": "[1] KI-Paket wird geladen... (Kann einige Sekunden dauern)",
        "log_loaded": "✓ KI-Paket geladen.",
        "nav_home": "🏠 Startseite",
        "nav_chat": "🎓 DOC · KI-Lehrer",
        "nav_files": "📁 Meine Projekte",
        "nav_history": "⏱️ Verlauf",
        "nav_settings": "⚙️ Einstellungen",
        "banner_title": "Grenzen überwinden mit ILBER.",
        "badge_tags": "100% OFFLINE · PRIVAT · OHNE ABO",
        "banner_sub": "Verwandeln Sie Audio- und Videodaten lokal in Transkripte, Vorlesungsnotizen, Übersetzungen und Forschungsdaten.",
        "c1_t": "MIC · Gleiche-Sprache-Transkription",
        "c1_d": "Transkribieren Sie Audio oder Video in der Ausgangssprache mit Zeitstempeln. Export als Word, TXT, SRT und VTT.",
        "c1_b": "MIC  Word/TXT  SRT/VTT",
        "c2_t": "DOC · Formatgetreuer Dokumentübersetzer",
        "c2_d": "Übersetzen Sie Word (.docx), PowerPoint (.pptx), Excel (.xlsx) und TXT-Dokumente unter vollständiger Beibehaltung von Layout, Tabellen und Formatierung. Optional mit Fachglossar.",
        "c2_b": "DOC  DOCX/PPTX/XLSX  Glossar (Optional)",
        "c3_t": "GLOBE · Video-Übersetzungsstudio",
        "c3_d": "Erstellen Sie Standard-Untertitel (42 Zeichen/2 Zeilen), Direktübersetzung in mehrere Sprachen & MP4-Export.",
        "c3_b": "GLOBE  Direktübersetzung  MP4/SRT/VTT",
        "c4_t": "FIELD · Forscher-Werkzeugkasten",
        "c4_d": "Audio-Sprechererkennung, Feldnotizen und NVivo/MAXQDA-Export für qualitative Forschung.",
        "c4_b": "FIELD  Diarisierung  NVivo/MAXQDA",
        "c5_t": "DOC · Formatgetreuer Dokumentübersetzer",
        "c5_d": "Übersetzen Sie Word (.docx), PDF (.pdf), Excel (.xlsx) und TXT-Dokumente unter vollständiger Beibehaltung von Layout, Tabellen und Formatierung. Optional mit Fachglossar.",
        "mic_note": "ℹ️ Hinweis: Amateurforscher können MIC nutzen; Sprechererkennung und Feldnotizen befinden sich jedoch im Segment FIELD.",
        "src_lang_lbl": "Ausgangssprache (Auto / Manuell):",
        "edu_trans_lbl": "Übersetzung & Ausgabeformat (Offline-Engine):",
        "edu_trans_none": "Keine Übersetzung (Nur Ausgangssprache)",
        "edu_trans_bi": "Zweisprachige Word-Tabelle (Quelle + Übersetzung)",
        "tgt_lang_lbl": "Zielsprache:",
        "globe_multi_lbl": "Zielsprache (Direktübersetzung):",
        "globe_burn_mp4": "Untertitel in Video einbrennen (.mp4)",
        "field_meta_title": "Interview-Metadatenformular",
        "field_date": "Datum:",
        "field_loc": "Ort:",
        "field_pcode": "Teilnehmercode:",
        "field_interviewer": "Interviewer:",
        "field_spk_count": "Sprecheranzahl:",
        "field_ctx": "Kontext / Beobachtungsnotiz:",
        "field_trans_chk": "Transkript übersetzen (Offline-Engine)",
        "field_ethics_title": "Ethikkommission-Hinweis zur Übersetzung (FIELD)",
        "field_ethics_msg": "Übersetzung ausgewählt. Die Audiodatei verbleibt auf Ihrem Computer und die Übersetzung erfolgt vollständig lokal.\n\nBitte bestätigen Sie, dass Ihr Ethikvotum dies erlaubt.",
        "title_files": "Meine Projekte", "search_placeholder": "Projekte oder Dateien suchen...", "btn_upload": "+ Datei Hochladen", "msg_uploaded": "✔ Hochgeladen!",
        "quick_access": "Schnellzugriff", "folder_trans": "Transkripte", "folder_ups": "Uploads", "folder_subs": "Untertitel", "files_count": "dateien",
        "recent_files": "Letzte Dateien", "no_files": "Keine Dateien in ILBER_Workspace gefunden.",
        "title_history": "Verlauf & Aktivität", "stat_trans": "Gesamte Transkripte", "stat_subs": "Untertitel & Übersetzungen", "stat_storage": "Speicherplatz",
        "timeline_title": "Letzte Aktivitäten", "no_history": "Noch keine Aktivität. Verarbeiten Sie eine Datei.",
        "act_processed": "Datei Verarbeitet", "act_transcribed": "Audio zu Text transkribiert", "act_extracted": "Audio aus Video extrahiert",
        "act_srt": "Untertitel erstellt (SRT/VTT)", "act_translated": "Video übersetzt", "file_prefix": "Datei:",
        "title_settings": "Einstellungen", "pop_edit_title": "Bearbeitungsbildschirm", "pop_edit_msg": "Bitte prüfen und bearbeiten Sie den Text unten (Markdown-Symbole wurden entfernt):", "pop_save": "✓ Speichern und Exportieren", "pop_report_title": "DOC Vorlesungszusammenfassung & Fragen", "pop_qa_title": "Q&A / Interviewbericht:", "set_sub_pref": "Untertitel Präferenzen", "set_font_size": "Schriftgröße", "set_pos": "Bildschirmposition",
        "set_sub_style": "Untertitel Stil", "style_classic": "Klassisch Weiß", "style_yellow": "Gelb Umrandet", "style_black": "Schwarze Box",
        "set_gen_pref": "Allgemeine Einstellungen", "set_def_lang": "Standard Übersetzungssprache",
        "set_data_mgmt": "Datenverwaltung", "set_data_desc": "Löschen Sie alle Arbeitsbereichsdateien dauerhaft.",
        "set_clear_btn": "Arbeitsbereich bereinigen", "warn_title": "Warnung", "warn_desc": "Sind Sie sicher, dass Sie alle Dateien löschen möchten? Dies kann nicht rückgängig gemacht werden.",
        "succ_title": "Erfolg", "succ_desc": "Arbeitsbereich erfolgreich bereinigt!",
        "chat_placeholder": "Fragen Sie die KI etwas (oder laden Sie ein PDF/Video hoch)...",
        "chat_send": "Fragen",
        "chat_memorize": "Datei (PDF / Video / Audio) ins Gedächtnis laden",
        "btn_open_extra": "Öffnen →",
        "mic_hint_idle": "Direkt über das Mikrofon aufnehmen und sofort in Text umwandeln.",
        "mic_hint_rec": "🔴 Aufnahme läuft... Klicken Sie erneut auf die Schaltfläche, wenn Sie fertig sind.",
        "mic_hint_done": "✔ Aufnahme abgeschlossen, Sprache wird in Text umgewandelt...",
        "busy_thinking": "⏳ KI arbeitet, bitte warten...",
        "busy_chat": "⏳ KI analysiert Ihre Frage und erstellt eine Antwort, bitte warten...",
        "btn_wait_short": "⏳ Bitte warten...",
        "sec_unit": "Sek.",
        "log_trans_loading": "      [Offline-Übersetzung] KI-Übersetzungspaket wird geladen...",
        "log_trans_loaded": "      ✓ KI-Übersetzungspaket bereit.",
        "log_trans_prog": "100% Offline-Übersetzung",
    },
}

# --- CONSTANTS ---
PURPLE      = ("#00BCD4", "#00E5FF")
PURPLE_DARK = ("#00838F", "#008B99")
BG          = ("#EBF4F6", "#161324")
CARD        = ("#FFFFFF", "#1E1A33")
CARD2       = ("#D1E8EB", "#262142")
PURPLE_BG   = ("#E0F7FA", "#1A162B")
TEXT        = ("#1F2937", "#FFFFFF")
TEXT_MUTED  = ("#64748B", "#8B949E")
RED         = ("#EF4444", "#FF1744")

ctk.set_appearance_mode("light")


class OutputRedirector:
    def __init__(self, app, logbox):
        self.app = app
        self.logbox = logbox

    def write(self, text):
        if getattr(self.app, "cancel_requested", False):
            raise RuntimeError("__USER_CANCELLED__")
        s = text.strip()
        if not s:
            return
        # Hide internal technical CLI messages from third-party libraries
        if "Detecting language using up to the first" in s or "Use `--language`" in s:
            return
        if s.startswith("Detected language:"):
            lang_name = s.split(":", 1)[-1].strip()
            s = self.app.L(
                f"      ✓ Algılanan Konuşma Dili: {lang_name}",
                f"      ✓ Detected Speech Language: {lang_name}",
                f"      ✓ Erkannte Sprache: {lang_name}",
            )
        self.app.after(0, lambda t=s: self.app._log(self.logbox, t))

    def flush(self):
        if getattr(self.app, "cancel_requested", False):
            raise RuntimeError("__USER_CANCELLED__")


class ILBERTechV2(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.model = None
        self.trans_model = None
        self.trans_tokenizer = None
        self.llm_instance = None
        self.is_processing = False
        self.cancel_requested = False
        self._current_run_id = 0
        self.is_recording = False
        self.ui_lang = "en"
        self.audio_frames = []

        self.pages = {}
        self.log_boxes = {}
        self.page_controls = {}
        self.user_settings = {
            "sub_size": "20",
            "sub_style": "Classic White",
            "sub_pos": "Bottom",
            "def_lang": "English",
        }
        self._load_ui_prefs()

        self.license_mgr = SupabaseLicenseManager()
        if self.license_mgr.try_auto_login(sync_cloud=False):
            self.on_login_success()
            threading.Thread(target=self._bg_sync_license_on_startup, daemon=True).start()
        else:
            self._init_login()

    def _get_ui_prefs_path(self):
        return os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace", "user_ui_prefs.json")

    def _load_ui_prefs(self):
        try:
            p = self._get_ui_prefs_path()
            if not os.path.exists(p):
                return
            with open(p, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                if data.get("ui_lang") in ("en", "tr", "de"):
                    self.ui_lang = data["ui_lang"]
                tname = data.get("active_theme_name")
                if tname and tname in self._get_theme_defs():
                    self.active_theme_name = tname
                us = data.get("user_settings")
                if isinstance(us, dict):
                    for k in ("sub_size", "sub_style", "sub_pos", "def_lang"):
                        if k in us:
                            self.user_settings[k] = us[k]
        except Exception:
            pass

    def _save_ui_prefs(self):
        try:
            p = self._get_ui_prefs_path()
            os.makedirs(os.path.dirname(p), exist_ok=True)
            data = {
                "ui_lang": getattr(self, "ui_lang", "en"),
                "active_theme_name": getattr(self, "active_theme_name", "1 · Executive Slate"),
                "user_settings": dict(getattr(self, "user_settings", {})),
            }
            with open(p, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _bg_sync_license_on_startup(self):
        """Non-blocking cloud license & plan sync after the main UI window is already open."""
        try:
            ok = self.license_mgr.sync_session_in_background()
            if ok:
                self.after(0, self.refresh_license_ui)
            elif not self.license_mgr.is_authenticated:
                self.after(0, self._init_login)
        except Exception:
            pass

    def t(self, key):
        return UI_DICT.get(self.ui_lang, UI_DICT["en"]).get(key, key)

    def L(self, tr_text, en_text, de_text):
        if self.ui_lang == "en":
            return en_text
        if self.ui_lang == "de":
            return de_text
        return tr_text

    def _init_login(self):
        self.withdraw()
        if hasattr(self, "login_window") and self.login_window.winfo_exists():
            self.login_window.destroy()

        self.login_window = ctk.CTkToplevel(self)
        self.login_window.title(self.L(
            "ILBERTech Platform v2.0 — Giriş & Ücretsiz Deneme",
            "ILBERTech Platform v2.0 — Sign In & Free Trial",
            "ILBERTech Platform v2.0 — Anmeldung & Testversion",
        ))
        self.login_window.geometry("940x590")
        self.login_window.resizable(False, False)
        self.login_window.configure(fg_color="#FFFFFF")
        self.login_window.protocol("WM_DELETE_WINDOW", self.destroy)
        try:
            ico_p = resource_path("ilber_logo.ico")
            if os.path.exists(ico_p):
                self.login_window.iconbitmap(ico_p)
        except Exception:
            pass

        # Left Branding Panel
        left_panel = ctk.CTkFrame(self.login_window, width=410, fg_color="#141B2D", corner_radius=0)
        left_panel.pack(side="left", fill="y")
        left_panel.pack_propagate(False)

        brand_box = ctk.CTkFrame(left_panel, fg_color="transparent")
        brand_box.pack(expand=True, padx=36)

        logo_row = ctk.CTkFrame(brand_box, fg_color="transparent")
        logo_row.pack(anchor="w", pady=(0, 14))
        try:
            logo_p = resource_path("ilber_logo.jpg")
            if os.path.exists(logo_p):
                logo_img = ctk.CTkImage(light_image=Image.open(logo_p), size=(54, 54))
                lbl_l = ctk.CTkLabel(logo_row, image=logo_img, text="")
                lbl_l._img_ref = logo_img
                lbl_l.pack(side="left", padx=(0, 14))
        except Exception:
            pass
        ctk.CTkLabel(logo_row, text="ILBERTech", font=ctk.CTkFont(family="Segoe UI", size=30, weight="bold"), text_color="#FFFFFF").pack(side="left")

        ctk.CTkLabel(
            brand_box,
            text="MIC · DOC · GLOBE · FIELD",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color="#38BDF8",
        ).pack(anchor="w", pady=(0, 14))

        ctk.CTkLabel(
            brand_box,
            text=self.L(
                "• %100 Offline & KVKK Uyumlu Yapay Zeka\n"
                "• 🎙️ MIC ($9.99): Ses Kaydı & Deşifre\n"
                "• 🎓 DOC ($19.99): MIC + Belge Çevirici\n"
                "• 🌐 GLOBE ($39.99): MIC + DOC + Video Altyazı Stüdyosu\n"
                "• 🔬 FIELD PRO ($79.99): Tüm 4 Modül + Saha Analizi\n\n"
                "🎁 Yeni hesaplara tüm modüllerde geçerli\n"
                "5 ÜCRETSİZ DENEME HAKKI tanımlanır!",
                "• 100% Offline & Privacy-First Local AI\n"
                "• 🎙️ MIC ($9.99): Audio Recording & Transcription\n"
                "• 🎓 DOC ($19.99): MIC + Format-Preserving Document Translator\n"
                "• 🌐 GLOBE ($39.99): MIC + DOC + Video Subtitle Studio\n"
                "• 🔬 FIELD PRO ($79.99): All 4 Modules + Qualitative Research\n\n"
                "🎁 New accounts automatically receive\n"
                "5 FREE TRIAL CREDITS across all modules!",
                "• 100% Offline & Datenschutz-KI\n"
                "• 🎙️ MIC ($9.99): Aufnahme & Transkription\n"
                "• 🎓 DOC ($19.99): MIC + Dokumentübersetzer\n"
                "• 🌐 GLOBE ($39.99): MIC + DOC + Video-Untertitelstudio\n"
                "• 🔬 FIELD PRO ($79.99): Alle 4 Module + Feldforschung\n\n"
                "🎁 Neue Konten erhalten 5 KOSTENLOSE TESTVORGÄNGE!",
            ),
            font=ctk.CTkFont(family="Segoe UI", size=13),
            text_color="#CBD5E1",
            justify="left",
        ).pack(anchor="w", pady=(0, 20))

        dev_box = ctk.CTkFrame(brand_box, fg_color="#1E293B", corner_radius=10)
        dev_box.pack(fill="x", pady=(8, 0))
        ctk.CTkLabel(
            dev_box,
            text=f"💻 {self.L('Cihaz Kodu', 'Device Code', 'Gerätecode')}: {self.license_mgr.device_code}",
            font=ctk.CTkFont(family="Consolas", size=13, weight="bold"),
            text_color="#F8FAFC",
        ).pack(padx=14, pady=8)

        # Right Form Panel
        right_panel = ctk.CTkFrame(self.login_window, fg_color="#FFFFFF", corner_radius=0)
        right_panel.pack(side="right", fill="both", expand=True)

        form = ctk.CTkFrame(right_panel, fg_color="transparent", width=390)
        form.place(relx=0.5, rely=0.5, anchor="center")

        ctk.CTkLabel(
            form,
            text=self.L("Hesabınıza Giriş Yapın", "Sign In to Your Account", "Bei Ihrem Konto anmelden"),
            font=ctk.CTkFont(family="Segoe UI", size=26, weight="bold"),
            text_color="#0F172A",
        ).pack(anchor="w")
        ctk.CTkLabel(
            form,
            text=self.L(
                "Supabase bulut hesabınızla giriş yapın veya ücretsiz deneme başlatın.",
                "Sign in with your cloud account or start a free trial.",
                "Melden Sie sich mit Ihrem Cloud-Konto an oder starten Sie eine Testversion.",
            ),
            font=ctk.CTkFont(family="Segoe UI", size=13),
            text_color="#64748B",
        ).pack(anchor="w", pady=(4, 18))

        ctk.CTkLabel(
            form,
            text=self.L("E-posta Adresi", "Email Address", "E-Mail-Adresse"),
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color="#1E293B",
        ).pack(anchor="w", pady=(0, 4))
        email_entry = ctk.CTkEntry(form, placeholder_text="name@company.com", width=390, height=42, corner_radius=8, border_color="#CBD5E1", fg_color="#F8FAFC", text_color="#0F172A")
        email_entry.pack(pady=(0, 12))

        ctk.CTkLabel(
            form,
            text=self.L("Şifre", "Password", "Passwort"),
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color="#1E293B",
        ).pack(anchor="w", pady=(0, 4))
        pass_entry = ctk.CTkEntry(form, placeholder_text="••••••••", show="•", width=390, height=42, corner_radius=8, border_color="#CBD5E1", fg_color="#F8FAFC", text_color="#0F172A")
        pass_entry.pack(pady=(0, 8))

        status_lbl = ctk.CTkLabel(form, text="", font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"), text_color="#DC2626", wraplength=380, justify="left")
        status_lbl.pack(anchor="w", pady=(2, 8))

        def do_signin(*args):
            em = email_entry.get().strip()
            pw = pass_entry.get().strip()
            status_lbl.configure(text=self.L("🔄 Sunucuya bağlanılıyor...", "🔄 Connecting to server...", "🔄 Verbindung wird hergestellt..."), text_color="#2563EB")
            self.login_window.update_idletasks()
            ok, msg = self.license_mgr.sign_in(em, pw)
            if ok:
                self.on_login_success()
            else:
                status_lbl.configure(text=f"❌ {msg}", text_color="#DC2626")

        def do_signup():
            em = email_entry.get().strip()
            pw = pass_entry.get().strip()
            status_lbl.configure(text=self.L("🔄 Hesabınız oluşturuluyor...", "🔄 Creating account & assigning 5 Trial Credits...", "🔄 Konto wird erstellt..."), text_color="#2563EB")
            self.login_window.update_idletasks()
            ok, msg = self.license_mgr.sign_up_trial(em, pw)
            if ok:
                messagebox.showinfo(self.L("Hoş Geldiniz!", "Welcome!", "Willkommen!"), msg)
                self.on_login_success()
            else:
                status_lbl.configure(text=f"❌ {msg}", text_color="#DC2626")

        def do_instant_trial():
            self.license_mgr.activate_package_with_key("ILBER-TRIAL")
            self.on_login_success()

        btn_login = ctk.CTkButton(
            form,
            text=self.L("🔐 Giriş Yap", "🔐 Sign In", "🔐 Anmelden"),
            width=390,
            height=44,
            corner_radius=8,
            fg_color="#2563EB",
            hover_color="#1D4ED8",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            command=do_signin,
        )
        btn_login.pack(pady=(4, 8))

        btn_signup = ctk.CTkButton(
            form,
            text=self.L("✨ Yeni Hesap Oluştur & 5 Ücretsiz Deneme Başlat", "✨ Create Account & Start 5 Free Trials", "✨ Konto erstellen & 5 Testvorgänge starten"),
            width=390,
            height=42,
            corner_radius=8,
            fg_color="#10B981",
            hover_color="#059669",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            command=do_signup,
        )
        btn_signup.pack(pady=(0, 8))

        btn_demo = ctk.CTkButton(
            form,
            text=self.L("⚡ Hızlı Test Girişi (Ücretsiz Deneme — 5 Hak)", "⚡ Quick Trial Access (5 Free Credits)", "⚡ Schneller Testzugang (5 Credits)"),
            width=390,
            height=38,
            corner_radius=8,
            fg_color="#F1F5F9",
            text_color="#334155",
            hover_color="#E2E8F0",
            border_width=1,
            border_color="#CBD5E1",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=do_instant_trial,
        )
        btn_demo.pack(pady=(2, 0))

        pass_entry.bind("<Return>", do_signin)

    def on_login_success(self):
        if hasattr(self, "login_window") and self.login_window.winfo_exists():
            self.login_window.destroy()
        try:
            if os.name == "nt":
                import ctypes
                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("ILBERTech.Platform.v2")
            ico_p = resource_path("ilber_logo.ico")
            if os.path.exists(ico_p):
                self.iconbitmap(ico_p)
                self.after(200, lambda: self.iconbitmap(ico_p))
        except Exception:
            pass
        self.title("ILBERTech Platform v2.1 — MIC · DOC · GLOBE · FIELD")
        self.geometry("1320x840")
        self.resizable(True, True)
        self.configure(fg_color=BG)
        for widget in self.winfo_children():
            widget.destroy()
        self.pages.clear()
        self.log_boxes.clear()
        self.page_controls.clear()
        self._build_dashboard()
        self.deiconify()

    def refresh_license_ui(self):
        """Refresh sidebar package badge and home module lock/unlock badges dynamically."""
        try:
            if hasattr(self, "sidebar_plan_lbl") and self.sidebar_plan_lbl.winfo_exists():
                self.sidebar_plan_lbl.configure(text=self.license_mgr.get_plan_display_name(self.ui_lang))
            if hasattr(self, "sidebar_email_lbl") and self.sidebar_email_lbl.winfo_exists():
                self.sidebar_email_lbl.configure(text=self.license_mgr.session.get("email") or "Kullanıcı")
            if "home" in self.pages and self.pages["home"].winfo_exists():
                self._build_home()
        except Exception:
            pass

    def open_package_upgrade_modal(self, locked_pid=None):
        """Open the 4-Tier Package & Email-Based Supabase Cloud Authority Modal ($9.99 / $19.99 / $39.99 / $79.99)."""
        if hasattr(self, "_pkg_modal") and self._pkg_modal.winfo_exists():
            self._pkg_modal.lift()
            self._pkg_modal.focus_force()
            return

        modal = ctk.CTkToplevel(self)
        self._pkg_modal = modal
        modal.title(self.L(
            "ILBERTech — Paketler & Hesap Yetkisi",
            "ILBERTech — Packages & Account Access",
            "ILBERTech — Pakete & Kontozugriff",
        ))
        modal.geometry("920x610")
        modal.resizable(False, False)
        modal.configure(fg_color="#F8FAFC")
        modal.attributes("-topmost", True)
        try:
            ico_p = resource_path("ilber_logo.ico")
            if os.path.exists(ico_p):
                modal.iconbitmap(ico_p)
        except Exception:
            pass

        user_email = self.license_mgr.session.get("email") or "deneme@ilbertech.com"

        # Top Header Banner
        hdr = ctk.CTkFrame(modal, fg_color="#141B2D", corner_radius=0, height=84)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        hdr_left = ctk.CTkFrame(hdr, fg_color="transparent")
        hdr_left.pack(side="left", padx=28, pady=14)
        ctk.CTkLabel(
            hdr_left,
            text=self.L("💎 ILBERTech Modüler Paket & Yetki Merkezi", "💎 ILBERTech Modular Package & Access Center", "💎 ILBERTech Paket- & Zugriffszentrum"),
            font=ctk.CTkFont(family="Segoe UI", size=21, weight="bold"),
            text_color="#FFFFFF",
        ).pack(anchor="w")
        ctk.CTkLabel(
            hdr_left,
            text=f"📧 {self.L('Hesap:', 'Account:', 'Konto:')} {user_email}   |   {self.L('Aktif Yetki:', 'Active Plan:', 'Aktives Paket:')} {self.license_mgr.get_plan_display_name(self.ui_lang)}",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color="#38BDF8",
        ).pack(anchor="w", pady=(3, 0))

        # Locked Module Warning Banner (if triggered by clicking a locked module)
        if locked_pid:
            req_map = {
                "tool_ses_kaydet": ("Paket 1: MIC ($9.99)", "#9333EA"),
                "tool_ai_ozet": ("Paket 2: DOC ($19.99)", "#2563EB"),
                "tool_video_cevir": ("Paket 3: GLOBE ($39.99)", "#10B981"),
                "tool_ai_rapor": ("Paket 4: FIELD PRO ($79.99)", "#EF4444"),
            }
            req_name, _ = req_map.get(locked_pid, ("Üst Paket", "#DC2626"))
            warn_bar = ctk.CTkFrame(modal, fg_color="#FEF2F2", border_width=1, border_color="#EF4444", corner_radius=12)
            warn_bar.pack(fill="x", padx=24, pady=(12, 0))
            if self.license_mgr.session.get("plan") == "trial" and int(self.license_mgr.session.get("trial_remaining", 0)) <= 0:
                w_txt = self.L(
                    "🔒 5 Ücretsiz Deneme Hakkınız tamamlandı! Çalışmaya kesintisiz devam etmek için e-posta hesabınıza tanımlı paketi yükseltin.",
                    "🔒 Your 5 Free Trial operations have been used! Upgrade the package assigned to your email account to continue.",
                    "🔒 Ihre 5 kostenlosen Testvorgänge sind aufgebraucht! Bitte führen Sie ein Upgrade durch.",
                )
            else:
                w_txt = self.L(
                    f"🔒 Bu modül mevcut paketinizde kilitlidir. Açmak için hesabınızın en az '{req_name}' yetkisine sahip olması gerekir.",
                    f"🔒 This module is locked on your current plan. Your account needs '{req_name}' or higher.",
                    f"🔒 Dieses Modul ist in Ihrem aktuellen Tarif gesperrt. '{req_name}' erforderlich.",
                )
            ctk.CTkLabel(warn_bar, text=w_txt, font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"), text_color="#991B1B", wraplength=840, justify="left").pack(padx=16, pady=10, anchor="w")

        # 4 Package Cards Grid
        cards_frame = ctk.CTkFrame(modal, fg_color="transparent")
        cards_frame.pack(fill="x", padx=20, pady=(16, 12))
        for i in range(4):
            cards_frame.grid_columnconfigure(i, weight=1)

        pkg_specs = [
            (
                "paket_1",
                self.L("🎙️ PAKET 1: MIC", "🎙️ PACKAGE 1: MIC", "🎙️ PAKET 1: MIC"),
                "$9.99",
                "#9333EA",
                "#F4EBFF",
                self.L(
                    "✔ MIC (Ses Kaydı & Deşifre)\n🔒 DOC Kilitli\n🔒 GLOBE Kilitli\n🔒 FIELD Kilitli",
                    "✔ MIC (Audio & Transcription)\n🔒 DOC Locked\n🔒 GLOBE Locked\n🔒 FIELD Locked",
                    "✔ MIC (Aufnahme & Transkription)\n🔒 DOC Gesperrt\n🔒 GLOBE Gesperrt\n🔒 FIELD Gesperrt",
                ),
            ),
            (
                "paket_2",
                self.L("🎓 PAKET 2: DOC", "🎓 PACKAGE 2: DOC", "🎓 PAKET 2: DOC"),
                "$19.99",
                "#2563EB",
                "#EBF3FF",
                self.L(
                    "✔ MIC (Ses & Deşifre)\n✔ DOC (Belge Çevirici)\n🔒 GLOBE Kilitli\n🔒 FIELD Kilitli",
                    "✔ MIC (Audio & Transcription)\n✔ DOC (Document Translator)\n🔒 GLOBE Locked\n🔒 FIELD Locked",
                    "✔ MIC (Aufnahme & Transkription)\n✔ DOC (Dokumentübersetzer)\n🔒 GLOBE Gesperrt\n🔒 FIELD Gesperrt",
                ),
            ),
            (
                "paket_3",
                self.L("🌐 PAKET 3: GLOBE", "🌐 PACKAGE 3: GLOBE", "🌐 PAKET 3: GLOBE"),
                "$39.99",
                "#10B981",
                "#E6FBF2",
                self.L(
                    "✔ MIC (Ses & Deşifre)\n✔ DOC (Belge Çevirici)\n✔ GLOBE (Video & Altyazı)\n🔒 FIELD Kilitli",
                    "✔ MIC (Audio & Transcription)\n✔ DOC (Document Translator)\n✔ GLOBE (Video & Subtitle Studio)\n🔒 FIELD Locked",
                    "✔ MIC (Aufnahme & Transkription)\n✔ DOC (Dokumentübersetzer)\n✔ GLOBE (Video & Untertitel)\n🔒 FIELD Gesperrt",
                ),
            ),
            (
                "paket_4",
                self.L("🔬 PAKET 4: FIELD PRO", "🔬 PACKAGE 4: FIELD PRO", "🔬 PAKET 4: FIELD PRO"),
                "$79.99",
                "#EF4444",
                "#FEEBEB",
                self.L(
                    "✔ MIC (Ses & Deşifre)\n✔ DOC (Belge Çevirici)\n✔ GLOBE (Video & Altyazı)\n✔ FIELD (Saha & Mülakat)",
                    "✔ MIC (Audio & Transcription)\n✔ DOC (Document Translator)\n✔ GLOBE (Video & Subtitle Studio)\n✔ FIELD (Qualitative Research)",
                    "✔ MIC (Aufnahme & Transkription)\n✔ DOC (Dokumentübersetzer)\n✔ GLOBE (Video & Untertitel)\n✔ FIELD (Feldforschung)",
                ),
            ),
        ]

        def on_buy_package(pcode, ptitle, pprice):
            messagebox.showinfo(
                f"{ptitle} ({pprice})",
                self.L(
                    f"Kayıtlı E-Posta Adresiniz: {user_email}\n"
                    f"Seçilen Paket: {ptitle} ({pprice})\n\n"
                    f"Ödeme işleminiz tamamlandığında (veya yönetici tarafından '{user_email}' adresinize Supabase üzerinden yetki tanımlandığında) aşağıdaki '🔄 Yetkimi / Paketimi Güncelle' butonuna basmanız yeterlidir!",
                    f"Registered Email: {user_email}\n"
                    f"Selected Plan: {ptitle} ({pprice})\n\n"
                    f"Once your payment is completed (or after your plan is assigned on Supabase), simply click '🔄 Check & Activate My Package' below!",
                    f"Registrierte E-Mail: {user_email}\n"
                    f"Ausgewähltes Paket: {ptitle} ({pprice})\n\n"
                    f"Klicken Sie nach der Freischaltung unten auf '🔄 Mein Paket aktualisieren'!",
                ),
            )

        cur_plan = self.license_mgr.session.get("plan", "trial")
        for idx, (pcode, ptitle, pprice, pcol, pbg, pfeatures) in enumerate(pkg_specs):
            is_cur = (cur_plan == pcode)
            pc = ctk.CTkFrame(
                cards_frame,
                fg_color=pbg if is_cur else "#FFFFFF",
                border_width=2 if is_cur else 1,
                border_color=pcol if is_cur else "#CBD5E1",
                corner_radius=14,
            )
            pc.grid(row=0, column=idx, padx=6, sticky="nsew")
            ctk.CTkLabel(pc, text=ptitle, font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"), text_color=pcol).pack(anchor="w", padx=14, pady=(14, 2))
            ctk.CTkLabel(pc, text=pprice, font=ctk.CTkFont(family="Segoe UI", size=26, weight="bold"), text_color="#0F172A").pack(anchor="w", padx=14, pady=(0, 8))
            ctk.CTkLabel(pc, text=pfeatures, font=ctk.CTkFont(family="Segoe UI", size=12), text_color="#334155", justify="left").pack(anchor="w", padx=14, pady=(0, 12))

            if is_cur:
                ctk.CTkButton(
                    pc,
                    text=self.L("✓ AKTİF PAKETİNİZ", "✓ ACTIVE PLAN", "✓ AKTIVES PAKET"),
                    height=36,
                    state="disabled",
                    fg_color=pcol,
                    text_color_disabled="#FFFFFF",
                    font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                ).pack(fill="x", padx=12, pady=(0, 14))
            else:
                ctk.CTkButton(
                    pc,
                    text=self.L(f"💳 Satın Al ({pprice})", f"💳 Upgrade ({pprice})", f"💳 Kaufen ({pprice})"),
                    height=36,
                    fg_color=pcol,
                    hover_color="#1E293B",
                    font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                    command=lambda c=pcode, t=ptitle, pr=pprice: on_buy_package(c, t, pr),
                ).pack(fill="x", padx=12, pady=(0, 14))

        # Supabase Email Authority Sync Box
        act_card = ctk.CTkFrame(modal, fg_color="#FFFFFF", border_width=1, border_color="#CBD5E1", corner_radius=14)
        act_card.pack(fill="x", padx=24, pady=(8, 14))

        ctk.CTkLabel(
            act_card,
            text=self.L(
                f"☁️ E-Posta Bazlı Otomatik Yetki Sistemi ({user_email})",
                f"☁️ Email-Based Cloud License System ({user_email})",
                f"☁️ E-Mail-basiertes Cloud-Lizenzsystem ({user_email})",
            ),
            font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"),
            text_color="#0F172A",
        ).pack(anchor="w", padx=20, pady=(14, 4))

        ctk.CTkLabel(
            act_card,
            text=self.L(
                "E-posta adresinize Supabase üzerinden paket yetkisi tanımlandığında (veya LemonSqueezy ödemeniz onaylandığında) hiçbir lisans kodu girmenize gerek yoktur. Aşağıdaki butona tıkladığınız anda paketiniz otomatik olarak açılır:",
                "Once your package is assigned to your email on Supabase (or after LemonSqueezy checkout), no license key is needed. Click the button below to unlock your modules automatically:",
                "Sobald Ihr Paket Ihrer E-Mail zugewiesen wurde, klicken Sie unten, um Ihre Module sofort freizuschalten:",
            ),
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color="#475569",
            wraplength=830,
            justify="left",
        ).pack(anchor="w", padx=20, pady=(0, 10))

        msg_lbl = ctk.CTkLabel(act_card, text="", font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"), text_color="#059669")
        msg_lbl.pack(anchor="w", padx=20, pady=(0, 6))

        def sync_from_supabase():
            msg_lbl.configure(
                text=self.L(
                    f"🔄 '{user_email}' için Supabase bulut yetkisi kontrol ediliyor...",
                    f"🔄 Checking Supabase cloud license for '{user_email}'...",
                    f"🔄 Cloud-Lizenz für '{user_email}' wird geprüft...",
                ),
                text_color="#2563EB",
            )
            modal.update_idletasks()
            ok, msg = self.license_mgr.refresh_from_cloud()
            if ok:
                msg_lbl.configure(text=f"✔ {msg}", text_color="#059669")
                self.refresh_license_ui()
            else:
                msg_lbl.configure(text=f"⚠️ {msg}", text_color="#D97706")

        ctk.CTkButton(
            act_card,
            text=self.L(
                "🔄 Yetkimi / Paketimi Güncelle (Supabase Buluttan Sorgula)",
                "🔄 Check & Activate My Package (Sync from Supabase Cloud)",
                "🔄 Mein Paket aktualisieren (Supabase Cloud-Sync)",
            ),
            height=44,
            fg_color="#10B981",
            hover_color="#059669",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            command=sync_from_supabase,
        ).pack(fill="x", padx=20, pady=(0, 16))


    def _get_theme_defs(self):
        return {
            "1 · Executive Slate": {
                "sidebar_bg": "#0B0F19",
                "sidebar_card": "#161F33",
                "sidebar_active": "#1E293B",
                "canvas_bg": "#F1F5F9",
                "hero_bg": "#0F172A",
                "hero_border": "#1E293B",
                "hero_pill_bg": "#1E293B",
                "hero_pill_fg": "#38BDF8",
                "hero_title": "#FFFFFF",
                "hero_sub": "#94A3B8",
                "wave_cols": ("#38BDF8", "#6366F1", "#818CF8"),
                "card_bg": "#FFFFFF",
                "card_border": "#CBD5E1",
                "card_shadow": "#E2E8F0",
                "card_title": "#0F172A",
                "card_desc": "#475569",
                "tag_border": "#E2E8F0",
                "axes": {
                    "tool_ses_kaydet": ("MIC", "#4F46E5", "#EEF2FF", "#4338CA"),
                    "tool_ai_ozet": ("DOC", "#0284C7", "#E0F2FE", "#0369A1"),
                    "tool_video_cevir": ("GLOBE", "#059669", "#D1FAE5", "#047857"),
                    "tool_ai_rapor": ("FIELD", "#D97706", "#FEF3C7", "#B45309"),
                },
            },
            "3 · Swiss Minimal": {
                "sidebar_bg": "#18181B",
                "sidebar_card": "#27272A",
                "sidebar_active": "#27272A",
                "canvas_bg": "#F4F4F5",
                "hero_bg": "#FFFFFF",
                "hero_border": "#E4E4E7",
                "hero_pill_bg": "#18181B",
                "hero_pill_fg": "#FAFAFA",
                "hero_title": "#09090B",
                "hero_sub": "#52525B",
                "wave_cols": ("#18181B", "#52525B", "#71717A"),
                "card_bg": "#FFFFFF",
                "card_border": "#E4E4E7",
                "card_shadow": "#E4E4E7",
                "card_title": "#09090B",
                "card_desc": "#52525B",
                "tag_border": "#D4D4D8",
                "axes": {
                    "tool_ses_kaydet": ("MIC", "#18181B", "#F4F4F5", "#18181B"),
                    "tool_ai_ozet": ("DOC", "#27272A", "#F4F4F5", "#27272A"),
                    "tool_video_cevir": ("GLOBE", "#18181B", "#F4F4F5", "#18181B"),
                    "tool_ai_rapor": ("FIELD", "#27272A", "#F4F4F5", "#27272A"),
                },
            },
            "4 · Nordic Emerald": {
                "sidebar_bg": "#071C19",
                "sidebar_card": "#0D2E2A",
                "sidebar_active": "#134E4A",
                "canvas_bg": "#D8ECE9",
                "hero_bg": "#F8FDFC",
                "hero_border": "#99F6E4",
                "hero_pill_bg": "#CCFBF1",
                "hero_pill_fg": "#0F766E",
                "hero_title": "#042F2E",
                "hero_sub": "#334155",
                "wave_cols": ("#0D9488", "#0284C7", "#059669"),
                "card_bg": "#F8FDFC",
                "card_border": "#99F6E4",
                "card_shadow": "#CCFBF1",
                "card_title": "#042F2E",
                "card_desc": "#334155",
                "tag_border": "#99F6E4",
                "axes": {
                    "tool_ses_kaydet": ("MIC", "#0D9488", "#F0FDFA", "#0F766E"),
                    "tool_ai_ozet": ("DOC", "#0284C7", "#F0F9FF", "#0369A1"),
                    "tool_video_cevir": ("GLOBE", "#059669", "#ECFDF5", "#047857"),
                    "tool_ai_rapor": ("FIELD", "#4F46E5", "#EEF2FF", "#4338CA"),
                },
            },
            "5 · Royal Gold LEX": {
                "sidebar_bg": "#0A1120",
                "sidebar_card": "#152036",
                "sidebar_active": "#1E2D4A",
                "canvas_bg": "#0B1120",
                "hero_bg": "#0F172A",
                "hero_border": "#B45309",
                "hero_pill_bg": "#292018",
                "hero_pill_fg": "#F59E0B",
                "hero_title": "#FFFFFF",
                "hero_sub": "#CBD5E1",
                "wave_cols": ("#F59E0B", "#D97706", "#38BDF8"),
                "card_bg": "#152036",
                "card_border": "#B45309",
                "card_shadow": "#0F172A",
                "card_title": "#FFFFFF",
                "card_desc": "#CBD5E1",
                "tag_border": "#B45309",
                "axes": {
                    "tool_ses_kaydet": ("MIC", "#1E3A8A", "#EFF6FF", "#1E3A8A"),
                    "tool_ai_ozet": ("DOC", "#B45309", "#FEF3C7", "#92400E"),
                    "tool_video_cevir": ("GLOBE", "#0F766E", "#F0FDFA", "#0F766E"),
                    "tool_ai_rapor": ("FIELD", "#7C2D12", "#FFEDD5", "#7C2D12"),
                },
            },
            "6 · Warm Sand": {
                "sidebar_bg": "#1C1917",
                "sidebar_card": "#292524",
                "sidebar_active": "#3F3A36",
                "canvas_bg": "#EBE6DF",
                "hero_bg": "#F7F4EE",
                "hero_border": "#DCD5CA",
                "hero_pill_bg": "#292524",
                "hero_pill_fg": "#FAF8F4",
                "hero_title": "#1C1917",
                "hero_sub": "#78716C",
                "wave_cols": ("#292524", "#78716C", "#A8A29E"),
                "card_bg": "#FAF8F4",
                "card_border": "#DCD5CA",
                "card_shadow": "#E2DDD4",
                "card_title": "#1C1917",
                "card_desc": "#78716C",
                "tag_border": "#D6CFC4",
                "axes": {
                    "tool_ses_kaydet": ("MIC", "#292524", "#EFECE6", "#292524"),
                    "tool_ai_ozet": ("DOC", "#44403C", "#EFECE6", "#44403C"),
                    "tool_video_cevir": ("GLOBE", "#292524", "#EFECE6", "#292524"),
                    "tool_ai_rapor": ("FIELD", "#57534E", "#EFECE6", "#57534E"),
                },
            },
        }

    def _get_frosted_cfg(self, theme_name: str) -> dict:
        """Unified frosted-glass, wallpaper, button, dock, and sidebar styling for all 6 themes."""
        cfg_map = {
            "1 · Executive Slate": {
                "bg_file": "", "c_bg": "#E2E8F0",
                "tint": (255, 255, 255, 245), "edge": (203, 213, 225, 255),
                "pill_bg": "#0F172A", "pill_fg": "#F8FAFC", "title_fg": "#0F172A", "sub_fg": "#475569",
                "btn_bg": "#0F172A", "btn_fg": "#FFFFFF", "rec_tag": "#1E3A8A",
                "dock_bg": "#F1F5F9", "dock_out": "#CBD5E1", "dock_act_bg": "#FFFFFF", "dock_act_fg": "#0F172A", "dock_inact_fg": "#475569",
                "sb_btn_bg": "#2563EB", "sb_btn_hov": "#1D4ED8", "sb_btn_fg": "#FFFFFF",
                "sb_acc": "#60A5FA", "sb_border": "#1E293B", "sb_hov": "#1E293B", "sb_email": "#94A3B8", "sb_sign_fg": "#CBD5E1",
            },
            "3 · Swiss Minimal": {
                "bg_file": "", "c_bg": "#E4E4E7",
                "tint": (255, 255, 255, 255), "edge": (212, 212, 216, 255),
                "pill_bg": "#18181B", "pill_fg": "#FAFAFA", "title_fg": "#09090B", "sub_fg": "#52525B",
                "btn_bg": "#18181B", "btn_fg": "#FAFAFA", "rec_tag": "#18181B",
                "dock_bg": "#F4F4F5", "dock_out": "#D4D4D8", "dock_act_bg": "#FFFFFF", "dock_act_fg": "#09090B", "dock_inact_fg": "#52525B",
                "sb_btn_bg": "#FAFAFA", "sb_btn_hov": "#E4E4E7", "sb_btn_fg": "#09090B",
                "sb_acc": "#E4E4E7", "sb_border": "#3F3F46", "sb_hov": "#3F3F46", "sb_email": "#A1A1AA", "sb_sign_fg": "#D4D4D8",
            },
            "4 · Nordic Emerald": {
                "bg_file": "", "c_bg": "#D8ECE9",
                "tint": (248, 253, 252, 255), "edge": (153, 246, 228, 255),
                "pill_bg": "#0F766E", "pill_fg": "#F0FDFA", "title_fg": "#042F2E", "sub_fg": "#334155",
                "btn_bg": "#0F766E", "btn_fg": "#FFFFFF", "rec_tag": "#0F766E",
                "dock_bg": "#CCFBF1", "dock_out": "#99F6E4", "dock_act_bg": "#FFFFFF", "dock_act_fg": "#042F2E", "dock_inact_fg": "#0F766E",
                "sb_btn_bg": "#0D9488", "sb_btn_hov": "#0F766E", "sb_btn_fg": "#FFFFFF",
                "sb_acc": "#5EEAD4", "sb_border": "#134E4A", "sb_hov": "#134E4A", "sb_email": "#94A3B8", "sb_sign_fg": "#CBD5E1",
            },
            "5 · Royal Gold LEX": {
                "bg_file": "", "c_bg": "#0B1120",
                "tint": (21, 32, 54, 255), "edge": (180, 83, 9, 255),
                "pill_bg": "#292018", "pill_fg": "#F59E0B", "title_fg": "#FFFFFF", "sub_fg": "#CBD5E1",
                "btn_bg": "#B45309", "btn_fg": "#FFFFFF", "rec_tag": "#F59E0B",
                "dock_bg": "#0F172A", "dock_out": "#B45309", "dock_act_bg": "#1E2D4A", "dock_act_fg": "#F59E0B", "dock_inact_fg": "#CBD5E1",
                "sb_btn_bg": "#B45309", "sb_btn_hov": "#92400E", "sb_btn_fg": "#FFFFFF",
                "sb_acc": "#F59E0B", "sb_border": "#B45309", "sb_hov": "#1E2D4A", "sb_email": "#94A3B8", "sb_sign_fg": "#CBD5E1",
            },
            "6 · Warm Sand": {
                "bg_file": "", "c_bg": "#E7E1D7",
                "tint": (250, 248, 244, 255), "edge": (214, 207, 196, 255),
                "pill_bg": "#292524", "pill_fg": "#FAF8F4", "title_fg": "#1C1917", "sub_fg": "#57534E",
                "btn_bg": "#292524", "btn_fg": "#FAF8F4", "rec_tag": "#78716C",
                "dock_bg": "#EFECE6", "dock_out": "#E2DDD4", "dock_act_bg": "#FAF8F4", "dock_act_fg": "#1C1917", "dock_inact_fg": "#57534E",
                "sb_btn_bg": "#FAF8F4", "sb_btn_hov": "#E7E2D8", "sb_btn_fg": "#1C1917",
                "sb_acc": "#FAF8F4", "sb_border": "#44403C", "sb_hov": "#3F3A36", "sb_email": "#A8A29E", "sb_sign_fg": "#D6CFC4",
            },
        }
        return cfg_map.get(theme_name, cfg_map["1 · Executive Slate"])

    def _make_vector_module_icon(self, kind, bg_hex, fg_hex="#FFFFFF", size=50):
        """Render a 4x supersampled anti-aliased vector icon (replacing cartoonish system emojis)."""
        from PIL import ImageDraw
        S = size * 4
        im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        d.rounded_rectangle([0, 0, S - 1, S - 1], radius=int(S * 0.26), fill=bg_hex)
        w = int(S * 0.068)
        cx, cy = S // 2, S // 2
        if kind == "MIC":
            d.rounded_rectangle([cx - 24, cy - 54, cx + 24, cy + 6], radius=24, outline=fg_hex, width=w)
            d.line([cx - 10, cy - 30, cx + 10, cy - 30], fill=fg_hex, width=max(4, w - 4))
            d.line([cx - 10, cy - 15, cx + 10, cy - 15], fill=fg_hex, width=max(4, w - 4))
            d.arc([cx - 44, cy - 38, cx + 44, cy + 30], start=0, end=180, fill=fg_hex, width=w)
            d.line([cx, cy + 30, cx, cy + 54], fill=fg_hex, width=w)
            d.line([cx - 26, cy + 54, cx + 26, cy + 54], fill=fg_hex, width=w)
        elif kind in ("EDU", "DOC"):
            d.rounded_rectangle([cx - 46, cy - 50, cx + 20, cy + 34], radius=12, outline=fg_hex, width=w)
            d.line([cx - 30, cy - 26, cx + 4, cy - 26], fill=fg_hex, width=max(5, w - 3))
            d.line([cx - 30, cy - 8, cx + 4, cy - 8], fill=fg_hex, width=max(5, w - 3))
            d.line([cx - 30, cy + 10, cx - 8, cy + 10], fill=fg_hex, width=max(5, w - 3))
            d.rounded_rectangle([cx - 6, cy - 8, cx + 50, cy + 52], radius=12, fill=bg_hex, outline=fg_hex, width=w)
            d.line([cx + 10, cy + 12, cx + 34, cy + 12], fill=fg_hex, width=max(5, w - 3))
            d.line([cx + 10, cy + 30, cx + 34, cy + 30], fill=fg_hex, width=max(5, w - 3))
        elif kind == "GLOBE":
            r = 48
            d.ellipse([cx - r, cy - r - 6, cx + r, cy + r - 6], outline=fg_hex, width=w)
            d.arc([cx - 24, cy - r - 6, cx + 24, cy + r - 6], start=0, end=360, fill=fg_hex, width=max(5, w - 3))
            d.line([cx - r + 4, cy - 6, cx + r - 4, cy - 6], fill=fg_hex, width=max(5, w - 3))
            d.rounded_rectangle([cx - 40, cy + 34, cx + 40, cy + 54], radius=7, fill=fg_hex)
        elif kind == "FIELD":
            for idx_b, bh in enumerate([26, 52, 78, 40, 68, 30]):
                bx = cx - 50 + idx_b * 20
                d.rounded_rectangle([bx - 4, cy - bh // 2, bx + 4, cy + bh // 2], radius=4, fill=fg_hex)
            d.ellipse([cx - 54, cy - 54, cx - 32, cy - 32], outline=fg_hex, width=max(5, w - 3))
            d.ellipse([cx + 32, cy - 54, cx + 54, cy - 32], outline=fg_hex, width=max(5, w - 3))
        pil_res = im.resize((size, size), Image.Resampling.LANCZOS)
        return ctk.CTkImage(light_image=pil_res, dark_image=pil_res, size=(size, size))

    def _build_dashboard(self):
        themes = self._get_theme_defs()
        if not hasattr(self, "active_theme_name") or self.active_theme_name not in themes:
            self.active_theme_name = "1 · Executive Slate"
        th = themes[self.active_theme_name]

        self.configure(fg_color=th["canvas_bg"])

        # Left Sidebar
        self.sidebar = ctk.CTkFrame(self, width=245, fg_color=th["sidebar_bg"], corner_radius=0)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        brand_frame = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        brand_frame.pack(pady=(32, 22), fill="x")

        logo_row = ctk.CTkFrame(brand_frame, fg_color="transparent")
        logo_row.pack(anchor="w", padx=25)

        try:
            logo_p = resource_path("ilber_logo.jpg")
            if os.path.exists(logo_p):
                logo_img = ctk.CTkImage(light_image=Image.open(logo_p), size=(45, 45))
                ctk.CTkLabel(logo_row, image=logo_img, text="").pack(side="left", padx=(0, 12))
        except Exception:
            pass

        ctk.CTkLabel(logo_row, text="ILBER", font=ctk.CTkFont(family="Segoe UI", size=28, weight="bold"), text_color="#F8FAFC").pack(side="left")

        try:
            from PIL import ImageDraw, ImageFont, ImageFilter
            W, H = 540, 108
            font_candidates = [
                r"C:\Windows\Fonts\segoescb.ttf",
                r"C:\Windows\Fonts\segoesc.ttf",
                r"C:\Windows\Fonts\BRUSHSCI.TTF",
                "/System/Library/Fonts/Supplemental/Brush Script.ttf",
                "/System/Library/Fonts/Supplemental/Apple Chancery.ttf",
            ]
            fnt = None
            for fp in font_candidates:
                if os.path.exists(fp):
                    fnt = ImageFont.truetype(fp, 52)
                    break
            if fnt is not None:
                glow = Image.new("RGBA", (W, H), (0, 0, 0, 0))
                dg = ImageDraw.Draw(glow)
                dg.text((14, 14), "Simple is Best", font=fnt, fill=(0, 229, 255, 255))
                glow_outer = glow.filter(ImageFilter.GaussianBlur(radius=9))
                glow_mid = glow.filter(ImageFilter.GaussianBlur(radius=3))
                neon = Image.alpha_composite(glow_outer, glow_mid)
                dc = ImageDraw.Draw(neon)
                dc.text((14, 14), "Simple is Best", font=fnt, fill=(224, 249, 255, 255))
                neon_img = ctk.CTkImage(light_image=neon, dark_image=neon, size=(180, 36))
                ctk.CTkLabel(brand_frame, image=neon_img, text="").pack(anchor="w", padx=24, pady=(2, 0))
            else:
                raise RuntimeError("No script font")
        except Exception:
            ctk.CTkLabel(brand_frame, text="Simple is Best", font=ctk.CTkFont(family="Segoe Script", size=14, weight="bold", slant="italic"), text_color="#38BDF8").pack(anchor="w", padx=27, pady=(4, 0))

        self.nav_btns = {}
        nav_items = [
            (self.t("nav_home"), "home"),
            (self.t("nav_files"), "files"),
            (self.t("nav_history"), "history"),
            (self.t("nav_settings"), "settings"),
        ]
        for nav, pid in nav_items:
            bg_col = th["sidebar_active"] if pid == "home" else "transparent"
            b = ctk.CTkButton(
                self.sidebar,
                text=nav,
                fg_color=bg_col,
                text_color="#FFFFFF",
                hover_color=th["sidebar_active"],
                anchor="w",
                font=ctk.CTkFont(family="Segoe UI", size=14),
                command=lambda p=pid: self.show_page(p),
            )
            b.pack(fill="x", padx=10, pady=3)
            self.nav_btns[pid] = b

        def change_ui_lang(choice):
            lmap = {"🇬🇧 English": "en", "🇹🇷 Türkçe": "tr", "🇩🇪 Deutsch": "de"}
            new_l = lmap.get(choice, "en")
            if self.ui_lang == new_l:
                return
            prev_page = getattr(self, "current_page", "home")
            saved_ctx = getattr(self, "video_context", "")
            saved_hist = list(getattr(self, "chat_history", []))
            self.ui_lang = new_l
            self._save_ui_prefs()
            for widget in self.winfo_children():
                widget.destroy()
            self.pages.clear()
            self.log_boxes.clear()
            self.page_controls.clear()
            self._build_dashboard()
            self.video_context = saved_ctx
            self.chat_history = saved_hist
            if prev_page in self.pages:
                self.show_page(prev_page)

        def change_ui_theme(choice):
            if getattr(self, "active_theme_name", "") == choice:
                return
            self.active_theme_name = choice
            self._save_ui_prefs()
            prev_page = getattr(self, "current_page", "home")
            for widget in self.winfo_children():
                widget.destroy()
            self.pages.clear()
            self.log_boxes.clear()
            self.page_controls.clear()
            self._build_dashboard()
            if prev_page in self.pages:
                self.show_page(prev_page)

        fcfg = self._get_frosted_cfg(self.active_theme_name)
        lang_frame = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        lang_frame.pack(side="bottom", fill="x", pady=(4, 14), padx=14)
        rev_map = {"en": "🇬🇧 English", "tr": "🇹🇷 Türkçe", "de": "🇩🇪 Deutsch"}
        opt = ctk.CTkOptionMenu(
            lang_frame,
            values=["🇬🇧 English", "🇹🇷 Türkçe", "🇩🇪 Deutsch"],
            command=change_ui_lang,
            fg_color=th["sidebar_active"],
            text_color="#FFFFFF",
            button_color=th["sidebar_active"],
            button_hover_color=fcfg["sb_hov"],
            corner_radius=10,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            height=30,
        )
        opt.set(rev_map.get(self.ui_lang, "🇬🇧 English"))
        opt.pack(fill="x", pady=(4, 0))

        theme_opt = ctk.CTkOptionMenu(
            lang_frame,
            values=list(themes.keys()),
            command=change_ui_theme,
            fg_color=th["sidebar_card"],
            text_color=fcfg["sb_acc"],
            button_color=th["sidebar_card"],
            button_hover_color=fcfg["sb_hov"],
            corner_radius=10,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            height=30,
        )
        theme_opt.set(self.active_theme_name)
        theme_opt.pack(fill="x")

        # Sidebar Account & Package Status Box
        lic_box = ctk.CTkFrame(
            self.sidebar,
            fg_color=th["sidebar_card"],
            corner_radius=14,
            border_width=1,
            border_color=fcfg["sb_border"],
        )
        lic_box.pack(side="bottom", fill="x", padx=14, pady=(4, 4))

        self.sidebar_email_lbl = ctk.CTkLabel(
            lic_box,
            text=self.license_mgr.session.get("email") or "deneme@ilbertech.com",
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color=fcfg["sb_email"],
        )
        self.sidebar_email_lbl.pack(anchor="w", padx=12, pady=(8, 0))

        self.sidebar_plan_lbl = ctk.CTkLabel(
            lic_box,
            text=self.license_mgr.get_plan_display_name(self.ui_lang),
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=fcfg["sb_acc"],
            wraplength=195,
            justify="left",
        )
        self.sidebar_plan_lbl.pack(anchor="w", padx=12, pady=(2, 6))

        ctk.CTkButton(
            lic_box,
            text=self.L("Paketler & Yükselt", "Packages & Upgrade", "Pakete & Upgrade"),
            height=32,
            corner_radius=10,
            fg_color=fcfg["sb_btn_bg"],
            hover_color=fcfg["sb_btn_hov"],
            text_color=fcfg["sb_btn_fg"],
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=lambda: self.open_package_upgrade_modal(),
        ).pack(fill="x", padx=10, pady=(0, 5))

        def do_logout():
            self.license_mgr.logout()
            self._init_login()

        ctk.CTkButton(
            lic_box,
            text=self.L("Oturumu Kapat", "Sign Out", "Abmelden"),
            height=28,
            corner_radius=8,
            fg_color="transparent",
            text_color=fcfg["sb_sign_fg"],
            hover_color=fcfg["sb_hov"],
            font=ctk.CTkFont(family="Segoe UI", size=11),
            command=do_logout,
        ).pack(fill="x", padx=10, pady=(0, 8))

        # Center Main Area
        self.main_area = ctk.CTkFrame(self, fg_color=th["canvas_bg"])
        self.main_area.pack(side="left", fill="both", expand=True)

        self._bg_label = None
        self._warm_bg_src = None
        bg_fname = fcfg["bg_file"]
        if bg_fname:
            bg_candidates = [
                os.path.join(os.path.dirname(os.path.abspath(__file__)), bg_fname),
                os.path.join(getattr(sys, "_MEIPASS", ""), bg_fname) if getattr(sys, "_MEIPASS", "") else "",
            ]
            bg_path = next((p for p in bg_candidates if p and os.path.isfile(p)), None)
            if bg_path:
                try:
                    self._warm_bg_src = Image.open(bg_path).convert("RGB")
                    self._bg_label = ctk.CTkLabel(self.main_area, text="")
                    self._bg_label.place(x=0, y=0, relwidth=1, relheight=1)
                    self._bg_resize_job = None
                    self._bg_last_size = (0, 0)

                    def _do_resize():
                        if not self._bg_label or not self._bg_label.winfo_exists():
                            return
                        w = self.main_area.winfo_width()
                        h = self.main_area.winfo_height()
                        if w < 50 or h < 50 or (w, h) == self._bg_last_size:
                            return
                        self._bg_last_size = (w, h)
                        sw, sh = self._warm_bg_src.size
                        scale = max(w / sw, h / sh)
                        nw, nh = max(1, int(sw * scale)), max(1, int(sh * scale))
                        resized = self._warm_bg_src.resize((nw, nh), Image.Resampling.BILINEAR)
                        left = max(0, (nw - w) // 2)
                        top = max(0, (nh - h) // 2)
                        cropped = resized.crop((left, top, left + w, top + h))
                        cimg = ctk.CTkImage(light_image=cropped, dark_image=cropped, size=(w, h))
                        self._bg_label.configure(image=cimg)
                        self._bg_label._img_ref = cimg
                        self._bg_label.lift()
                        cur_p = self.pages.get(getattr(self, "current_page", "home"))
                        if cur_p is not None:
                            getattr(cur_p, "_parent_frame", cur_p).lift()

                    def _on_bg_resize(_ev=None):
                        if self._bg_resize_job is not None:
                            try:
                                self.after_cancel(self._bg_resize_job)
                            except Exception:
                                pass
                        self._bg_resize_job = self.after(60, _do_resize)

                    self.main_area.bind("<Configure>", _on_bg_resize)
                    self.after(80, _do_resize)
                except Exception:
                    self._bg_label = None

        page_bg = th["canvas_bg"]
        page_rad = 18 if getattr(self, "_bg_label", None) is not None else 0
        self.pages["home"] = ctk.CTkFrame(self.main_area, fg_color=page_bg, corner_radius=0)
        self._build_home()

        self.pages["files"] = ctk.CTkFrame(self.main_area, fg_color=page_bg, corner_radius=page_rad)
        self._build_files()

        self.pages["history"] = ctk.CTkFrame(self.main_area, fg_color=page_bg, corner_radius=page_rad)
        self._build_history()

        self.pages["settings"] = ctk.CTkFrame(self.main_area, fg_color=page_bg, corner_radius=page_rad)
        self._build_settings()

        # Build the 4 core segment pages (MIC, EDU [Format-Preserving Document Translator], GLOBE, FIELD)
        self.create_tool_page("tool_ses_kaydet", self.t("c1_t"), self.t("c1_d"), seg_type="MIC")
        self.create_tool_page("tool_ai_ozet", self.t("c2_t"), self.t("c2_d"), seg_type="EDU")
        self.create_tool_page("tool_video_cevir", self.t("c3_t"), self.t("c3_d"), seg_type="GLOBE")
        self.create_tool_page("tool_ai_rapor", self.t("c4_t"), self.t("c4_d"), seg_type="FIELD")

        self.show_page("home")

    def _build_settings(self):
        parent = self.pages["settings"]
        for widget in parent.winfo_children():
            widget.destroy()

        header = ctk.CTkFrame(parent, fg_color="transparent")
        header.pack(fill="x", padx=40, pady=(40, 20))
        ctk.CTkLabel(header, text=self.t("title_settings"), font=ctk.CTkFont(family="Segoe UI", size=28, weight="bold"), text_color="#111827").pack(side="left")

        scroll = ctk.CTkScrollableFrame(parent, fg_color=self._get_theme_defs().get(getattr(self, "active_theme_name", "1 · Executive Slate"), {}).get("canvas_bg", "transparent"), corner_radius=0)
        scroll.pack(fill="both", expand=True, padx=40)

        def save_setting(key, val):
            self.user_settings[key] = val
            self._save_ui_prefs()

        card1 = ctk.CTkFrame(scroll, fg_color="#FFFFFF", border_width=1, border_color="#E2E8F0", corner_radius=16)
        card1.pack(fill="x", pady=10)
        ctk.CTkLabel(card1, text=self.t("set_sub_pref"), font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"), text_color="#1E293B").pack(anchor="w", padx=25, pady=(25, 10))

        row1 = ctk.CTkFrame(card1, fg_color="transparent")
        row1.pack(fill="x", padx=25, pady=10)

        box1 = ctk.CTkFrame(row1, fg_color="transparent")
        box1.pack(side="left", padx=(0, 40))
        ctk.CTkLabel(box1, text=self.t("set_font_size"), text_color="#64748B", font=ctk.CTkFont(family="Segoe UI", size=13)).pack(anchor="w")
        cb_size = ctk.CTkOptionMenu(box1, values=["16", "20", "24", "28", "32"], command=lambda v: save_setting("sub_size", v), width=150, fg_color="#F8FAFC", text_color="#1E293B", button_color="#E2E8F0", button_hover_color="#CBD5E1")
        cb_size.set(self.user_settings["sub_size"])
        cb_size.pack(anchor="w", pady=(5, 0))

        box2 = ctk.CTkFrame(row1, fg_color="transparent")
        box2.pack(side="left")
        ctk.CTkLabel(box2, text=self.t("set_pos"), text_color="#64748B", font=ctk.CTkFont(family="Segoe UI", size=13)).pack(anchor="w")
        cb_pos = ctk.CTkOptionMenu(box2, values=["Bottom", "Top"], command=lambda v: save_setting("sub_pos", v), width=150, fg_color="#F8FAFC", text_color="#1E293B", button_color="#E2E8F0", button_hover_color="#CBD5E1")
        cb_pos.set(self.user_settings["sub_pos"])
        cb_pos.pack(anchor="w", pady=(5, 0))

        row2 = ctk.CTkFrame(card1, fg_color="transparent")
        row2.pack(fill="x", padx=25, pady=(20, 30))
        ctk.CTkLabel(row2, text=self.t("set_sub_style"), text_color="#64748B", font=ctk.CTkFont(family="Segoe UI", size=13)).pack(anchor="w", pady=(0, 10))

        style_frame = ctk.CTkFrame(row2, fg_color="transparent")
        style_frame.pack(fill="x")

        style_btns = []

        tname = getattr(self, "active_theme_name", "1 · Executive Slate")
        th = self._get_theme_defs().get(tname, {})
        fcfg = self._get_frosted_cfg(tname)
        s_act_bg = fcfg.get("btn_bg", "#0F766E")
        s_act_hov = fcfg.get("sb_btn_hov", "#115E59")
        s_act_fg = fcfg.get("btn_fg", "#FFFFFF")
        s_inact_bg = th.get("canvas_bg", "#F8FAFC")
        s_inact_bd = th.get("card_border", "#E2E8F0")
        s_inact_fg = th.get("card_desc", "#475569")

        def select_style(btn_obj, s_name):
            save_setting("sub_style", s_name)
            for b in style_btns:
                b.configure(fg_color=s_inact_bg, border_color=s_inact_bd, text_color=s_inact_fg, hover_color=s_inact_bd)
            btn_obj.configure(fg_color=s_act_bg, border_color=s_act_bg, text_color=s_act_fg, hover_color=s_act_hov)

        styles = [("Classic White", "style_classic"), ("Yellow Outlined", "style_yellow"), ("Black Box", "style_black")]
        for internal_name, ui_key in styles:
            b = ctk.CTkButton(style_frame, text=self.t(ui_key), height=45, corner_radius=8, font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"))
            if internal_name == self.user_settings["sub_style"]:
                b.configure(fg_color=s_act_bg, border_color=s_act_bg, text_color=s_act_fg, hover_color=s_act_hov, border_width=1)
            else:
                b.configure(fg_color=s_inact_bg, border_color=s_inact_bd, text_color=s_inact_fg, hover_color=s_inact_bd, border_width=1)
            b.configure(command=lambda btn=b, name=internal_name: select_style(btn, name))
            b.pack(side="left", fill="x", expand=True, padx=(0, 10) if internal_name != styles[-1][0] else 0)
            style_btns.append(b)

        card2 = ctk.CTkFrame(scroll, fg_color="#FFFFFF", border_width=1, border_color="#E2E8F0", corner_radius=16)
        card2.pack(fill="x", pady=20)
        ctk.CTkLabel(card2, text=self.t("set_gen_pref"), font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"), text_color="#1E293B").pack(anchor="w", padx=25, pady=(25, 10))

        row3 = ctk.CTkFrame(card2, fg_color="transparent")
        row3.pack(fill="x", padx=25, pady=(10, 30))
        ctk.CTkLabel(row3, text=self.t("set_def_lang"), text_color="#64748B", font=ctk.CTkFont(family="Segoe UI", size=13)).pack(anchor="w")
        cb_lang = ctk.CTkOptionMenu(row3, values=TARGET_LANGS, command=lambda v: save_setting("def_lang", v), width=250, fg_color="#F8FAFC", text_color="#1E293B", button_color="#E2E8F0", button_hover_color="#CBD5E1")
        cb_lang.set(self.user_settings["def_lang"])
        cb_lang.pack(anchor="w", pady=(5, 0))

        card3 = ctk.CTkFrame(scroll, fg_color="#FFFFFF", border_width=1, border_color="#EF4444", corner_radius=16)
        card3.pack(fill="x", pady=10)
        row4 = ctk.CTkFrame(card3, fg_color="transparent")
        row4.pack(fill="x", padx=25, pady=25)
        ctk.CTkLabel(row4, text=self.t("set_data_mgmt"), font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"), text_color="#1E293B").pack(anchor="w")
        ctk.CTkLabel(row4, text=self.t("set_data_desc"), font=ctk.CTkFont(family="Segoe UI", size=13), text_color="#64748B").pack(anchor="w")

        def clear_workspace():
            if messagebox.askyesno(self.t("warn_title"), self.t("warn_desc")):
                ws = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace")
                for s in ["Uploads", "Transcripts", "Subtitles", "Reports", "Projects"]:
                    try:
                        shutil.rmtree(os.path.join(ws, s), ignore_errors=True)
                        os.makedirs(os.path.join(ws, s), exist_ok=True)
                    except Exception:
                        pass
                for sec in ("MIC", "EDU", "GLOBE", "FIELD"):
                    os.makedirs(os.path.join(ws, "Projects", sec), exist_ok=True)
                self._proj_active_subfolder = {}
                for m_id in self.page_controls:
                    self._refresh_project_dropdown(m_id)
                messagebox.showinfo(self.t("succ_title"), self.t("succ_desc"))

        _is_dark_set = (tname == "5 · Royal Gold LEX")
        ctk.CTkButton(
            row4,
            text=self.t("set_clear_btn"),
            fg_color="#3B181C" if _is_dark_set else "#FEF2F2",
            text_color="#FCA5A5" if _is_dark_set else "#EF4444",
            hover_color="#4C1D24" if _is_dark_set else "#FEE2E2",
            border_color="#EF4444",
            border_width=1,
            font=ctk.CTkFont(family="Segoe UI", weight="bold"),
            command=clear_workspace,
        ).pack(anchor="e")

    def _get_auto_project_label(self):
        return self.L("Otomatik (Dosya Adı)", "Auto (File Name)", "Auto (Dateiname)")

    def _get_section_project_names(self, section):
        workspace_dir = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace")
        sec_dir = os.path.join(workspace_dir, "Projects", section.upper())
        os.makedirs(sec_dir, exist_ok=True)
        names = []
        try:
            entries = [
                (os.stat(os.path.join(sec_dir, d)).st_mtime, d)
                for d in os.listdir(sec_dir)
                if os.path.isdir(os.path.join(sec_dir, d))
            ]
            entries.sort(key=lambda x: x[0], reverse=True)
            names = [d for _, d in entries]
        except Exception:
            pass
        return [self._get_auto_project_label()] + names

    def _refresh_project_dropdown(self, mode):
        ctrls = self.page_controls.get(mode, {})
        combo = ctrls.get("project_combo")
        sec = ctrls.get("seg_type")
        if combo and sec in ("MIC", "EDU", "GLOBE", "FIELD"):
            try:
                vals = self._get_section_project_names(sec)
                self.after(0, lambda c=combo, v=vals: c.winfo_exists() and c.configure(values=v))
            except Exception:
                pass

    def _create_project_dir(self, workspace_dir, section, base_name, source_file="", custom_project_name=""):
        """Create or reuse a project folder under ILBER_Workspace/Projects/<SECTION>/<ProjectName>/."""
        sec = section.upper() if section else "MIC"
        raw_custom = str(custom_project_name or "").strip()
        is_auto = (not raw_custom) or raw_custom.startswith(("Otomatik", "Auto"))
        if not is_auto:
            import unicodedata
            safe_proj = re.sub(r"[^A-Za-z0-9_\-çğıöşüÇĞİÖŞÜ ]+", "_", unicodedata.normalize("NFC", raw_custom)).strip().replace(" ", "_")
            safe_proj = safe_proj[:60].strip("_") or "Project"
            folder_name = safe_proj
            display_name = raw_custom
        else:
            import unicodedata
            safe_base = re.sub(r"[^A-Za-z0-9_\-çğıöşüÇĞİÖŞÜ ]+", "_", unicodedata.normalize("NFC", str(base_name or "Project"))).strip().replace(" ", "_")
            safe_base = safe_base[:48].strip("_") or "Project"
            stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            folder_name = f"{safe_base}_{stamp}"
            display_name = safe_base

        proj_dir = os.path.join(workspace_dir, "Projects", sec, folder_name)
        os.makedirs(proj_dir, exist_ok=True)
        try:
            meta_path = os.path.join(proj_dir, ".ilber_meta.json")
            sources = []
            if os.path.isfile(meta_path):
                with open(meta_path, "r", encoding="utf-8") as mf:
                    old_md = json.load(mf)
                    sources = old_md.get("source_files", [])
            src_bn = os.path.basename(source_file) if source_file else ""
            if src_bn and src_bn not in sources:
                sources.append(src_bn)
            with open(meta_path, "w", encoding="utf-8") as mf:
                json.dump({
                    "section": sec,
                    "project": display_name,
                    "updated_at": datetime.datetime.now().isoformat(),
                    "source_files": sources,
                }, mf, ensure_ascii=False, indent=2)
        except Exception:
            pass
        return proj_dir

    def _scan_projects(self, workspace_dir):
        """
        Return a list of project dicts:
        {section, name, folder, mtime, total_size, files: [(path, fname, size, mtime), ...], is_legacy}
        """
        projects_root = os.path.join(workspace_dir, "Projects")
        for sec in ("MIC", "EDU", "GLOBE", "FIELD"):
            os.makedirs(os.path.join(projects_root, sec), exist_ok=True)

        projects = []
        # 1. Structured Projects/<SECTION>/<ProjectFolder>/
        for sec in ("MIC", "EDU", "GLOBE", "FIELD"):
            sec_dir = os.path.join(projects_root, sec)
            if not os.path.isdir(sec_dir):
                continue
            for entry in os.listdir(sec_dir):
                p_dir = os.path.join(sec_dir, entry)
                if not os.path.isdir(p_dir):
                    continue
                proj_name = entry
                meta_file = os.path.join(p_dir, ".ilber_meta.json")
                if os.path.isfile(meta_file):
                    try:
                        with open(meta_file, "r", encoding="utf-8") as mf:
                            md = json.load(mf)
                            if md.get("project"):
                                proj_name = md["project"]
                    except Exception:
                        pass
                p_files = []
                subfolders = []
                max_mtime = os.stat(p_dir).st_mtime
                total_sz = 0
                for fn in sorted(os.listdir(p_dir)):
                    if fn.startswith("."):
                        continue
                    fp = os.path.join(p_dir, fn)
                    if os.path.isfile(fp):
                        if fn.endswith((".json", ".ilberkey")):
                            continue
                        st = os.stat(fp)
                        p_files.append((fp, fn, st.st_size, st.st_mtime))
                        total_sz += st.st_size
                        if st.st_mtime > max_mtime:
                            max_mtime = st.st_mtime
                    elif os.path.isdir(fp) and not fn.startswith("."):
                        sf_files = []
                        sf_mtime = os.stat(fp).st_mtime
                        for sub_root, _, sub_files in os.walk(fp):
                            for sfn in sorted(sub_files):
                                if sfn.startswith(".") or sfn.endswith((".json", ".ilberkey")):
                                    continue
                                sfp = os.path.join(sub_root, sfn)
                                st = os.stat(sfp)
                                sf_files.append((sfp, sfn, st.st_size, st.st_mtime))
                                total_sz += st.st_size
                                if st.st_mtime > sf_mtime:
                                    sf_mtime = st.st_mtime
                                if st.st_mtime > max_mtime:
                                    max_mtime = st.st_mtime
                        if sf_files:
                            subfolders.append({
                                "name": fn,
                                "folder": fp,
                                "files": sf_files,
                                "mtime": sf_mtime,
                            })
                if p_files or subfolders:
                    projects.append({
                        "section": sec,
                        "name": proj_name,
                        "folder": p_dir,
                        "mtime": max_mtime,
                        "total_size": total_sz,
                        "files": p_files,
                        "subfolders": subfolders,
                        "is_legacy": False,
                    })

        # 2. Legacy files in Transcripts / Subtitles / Reports (grouped by section + base name)
        legacy_groups = {}
        for sub in ("Transcripts", "Subtitles", "Reports"):
            sub_dir = os.path.join(workspace_dir, sub)
            if not os.path.isdir(sub_dir):
                continue
            for fn in os.listdir(sub_dir):
                fp = os.path.join(sub_dir, fn)
                if not os.path.isfile(fp) or fn.startswith("."):
                    continue
                sec = "MIC"
                base_guess = fn.rsplit(".", 1)[0]
                if "_GLOBE_" in fn:
                    sec = "GLOBE"
                    base_guess = fn.split("_GLOBE_")[0]
                elif "_EDU_" in fn:
                    sec = "EDU"
                    base_guess = fn.split("_EDU_")[0]
                elif "_FIELD_" in fn:
                    sec = "FIELD"
                    base_guess = fn.split("_FIELD_")[0]
                elif "_MIC" in fn:
                    sec = "MIC"
                    base_guess = fn.split("_MIC")[0]
                key = (sec, base_guess)
                try:
                    st = os.stat(fp)
                except Exception:
                    continue
                if key not in legacy_groups:
                    legacy_groups[key] = {
                        "section": sec,
                        "name": base_guess,
                        "folder": sub_dir,
                        "mtime": st.st_mtime,
                        "total_size": 0,
                        "files": [],
                        "is_legacy": True,
                    }
                g = legacy_groups[key]
                g["files"].append((fp, fn, st.st_size, st.st_mtime))
                g["total_size"] += st.st_size
                if st.st_mtime > g["mtime"]:
                    g["mtime"] = st.st_mtime

        projects.extend(legacy_groups.values())
        projects.sort(key=lambda p: p["mtime"], reverse=True)
        return projects

    def _open_field_project_workbench(self, project_dir):
        """Open a FIELD project directly inside the unified FIELD Studio screen."""
        try:
            self.show_page("tool_ai_rapor")
            ctrls = self.page_controls.get("tool_ai_rapor", {})
            panel = ctrls.get("_field_studio_panel")
            if panel is not None:
                pv = ctrls.get("project_var")
                if pv is not None:
                    pv.set(os.path.basename(os.path.normpath(project_dir)))
                panel.load_project(project_dir)
                panel._switch_tab("studio")
        except Exception as ex:
            try:
                messagebox.showerror("FIELD Studio", f"Proje açılamadı:\n{ex}")
            except Exception:
                pass

    def _import_field_project_zip(self):
        import zipfile
        zip_fp = filedialog.askopenfilename(title="FIELD Proje Paketi Seç (.zip)", filetypes=[("ZIP Arşivi", "*.zip")])
        if not zip_fp:
            return
        ws_dir = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace", "Projects", "FIELD")
        os.makedirs(ws_dir, exist_ok=True)
        try:
            with zipfile.ZipFile(zip_fp, "r") as zf:
                zf.extractall(ws_dir)
            for m_id in self.page_controls:
                self._refresh_project_dropdown(m_id)
            self._build_files()
            messagebox.showinfo("İçe Aktarıldı", "FIELD proje paketi tüm ses, deşifre ve şifreli etik anahtarıyla içe aktarıldı.")
        except Exception as ex:
            messagebox.showerror("Hata", str(ex))

    def _build_history(self):
        parent = self.pages["history"]
        for widget in parent.winfo_children():
            widget.destroy()

        workspace_dir = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace")
        os.makedirs(workspace_dir, exist_ok=True)
        projects = self._scan_projects(workspace_dir)

        tname = getattr(self, "active_theme_name", "1 · Executive Slate")
        th = self._get_theme_defs().get(tname, {})
        fcfg = self._get_frosted_cfg(tname)
        is_dark = (tname == "5 · Royal Gold LEX")
        c_bg = th.get("canvas_bg", "#F8FAFC")
        card_bg = th.get("card_bg", "#FFFFFF")
        card_bd = th.get("card_border", "#E2E8F0")
        title_fg = th.get("card_title", "#111827")
        desc_fg = th.get("card_desc", "#64748B")

        header = ctk.CTkFrame(parent, fg_color="transparent")
        header.pack(fill="x", padx=40, pady=(30, 14))
        ctk.CTkLabel(header, text=self.t("title_history"), font=ctk.CTkFont(family="Segoe UI", size=28, weight="bold"), text_color=title_fg).pack(side="left")

        total_projects = len(projects)
        total_files = sum(len(p["files"]) for p in projects)
        total_size = sum(p["total_size"] for p in projects)

        stats_frame = ctk.CTkFrame(parent, fg_color="transparent")
        stats_frame.pack(fill="x", padx=40, pady=(4, 14))

        def make_stat_card(p_frame, title, val, icon_txt, bg_glass, shadow_color, icon_bg):
            container = ctk.CTkFrame(p_frame, fg_color="transparent", height=90)
            container.pack(side="left", fill="x", expand=True, padx=(0, 16))
            container.pack_propagate(False)
            if not is_dark:
                shadow = ctk.CTkFrame(container, fg_color=shadow_color, corner_radius=16)
                shadow.place(relwidth=1, relheight=0.9, y=8)
            c = ctk.CTkFrame(container, fg_color=card_bg if is_dark else bg_glass, border_width=1, border_color=card_bd if is_dark else "#FFFFFF", corner_radius=16)
            c.place(relwidth=1, relheight=0.9, y=0)
            icon_box = ctk.CTkFrame(c, fg_color=icon_bg, width=40, height=40, corner_radius=12)
            icon_box.pack(side="left", padx=18)
            ctk.CTkLabel(icon_box, text=icon_txt, font=ctk.CTkFont(size=18), text_color="#FFFFFF").place(relx=0.5, rely=0.5, anchor="center")
            tf = ctk.CTkFrame(c, fg_color="transparent")
            tf.pack(side="left", pady=12, fill="both")
            ctk.CTkLabel(tf, text=val, font=ctk.CTkFont(family="Segoe UI", size=20, weight="bold"), text_color=title_fg).pack(anchor="w")
            ctk.CTkLabel(tf, text=title, font=ctk.CTkFont(family="Segoe UI", size=12), text_color=desc_fg).pack(anchor="w")

        make_stat_card(stats_frame, self.L("Toplam Proje", "Total Projects", "Projekte Gesamt"), f"{total_projects}", "📁", "#FFF7E6", "#FDE68A", "#F59E0B")
        make_stat_card(stats_frame, self.L("Üretilen Dosya", "Generated Files", "Erstellte Dateien"), f"{total_files}", "📄", "#EBF3FF", "#BFDBFE", "#2563EB")
        make_stat_card(stats_frame, self.t("stat_storage"), f"{total_size / (1024*1024):.1f} MB", "💾", "#E6FBF2", "#A7F3D0", "#10B981")

        filter_bar = ctk.CTkFrame(parent, fg_color="transparent")
        filter_bar.pack(fill="x", padx=40, pady=(0, 10))
        ctk.CTkLabel(filter_bar, text=self.t("timeline_title"), font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"), text_color=desc_fg).pack(side="left")

        active_sec = getattr(self, "_hist_filter_sec", "ALL")
        sec_colors = {
            "ALL": ("#1E293B", "#E2E8F0"),
            "MIC": ("#7C3AED", "#F3E8FF"),
            "EDU": ("#0284C7", "#E0F2FE"),
            "GLOBE": ("#059669", "#D1FAE5"),
            "FIELD": ("#DC2626", "#FEE2E2"),
        }

        scroll = ctk.CTkScrollableFrame(parent, fg_color=c_bg, corner_radius=0)
        scroll.pack(fill="both", expand=True, padx=40, pady=(0, 20))

        def render_history_rows(sec_filter):
            self._hist_filter_sec = sec_filter
            for w in scroll.winfo_children():
                w.destroy()
            filtered = [p for p in projects if sec_filter == "ALL" or p["section"] == sec_filter]
            if not filtered:
                ctk.CTkLabel(scroll, text=self.t("no_history"), text_color=desc_fg).pack(pady=40)
                return

            for proj in filtered[:50]:
                sec = proj["section"]
                fg_c, bg_c = sec_colors.get(sec, ("#475569", "#F1F5F9"))
                row = ctk.CTkFrame(scroll, fg_color=card_bg, border_width=1, border_color=card_bd, corner_radius=12)
                row.pack(fill="x", pady=5, padx=2)

                top_r = ctk.CTkFrame(row, fg_color="transparent")
                top_r.pack(fill="x", padx=14, pady=(10, 4))

                badge = ctk.CTkLabel(top_r, text=f" {sec} ", fg_color=bg_c, text_color=fg_c, corner_radius=8, font=ctk.CTkFont(size=11, weight="bold"), height=24)
                badge.pack(side="left", padx=(0, 10))
                ctk.CTkLabel(top_r, text=proj["name"], font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"), text_color=title_fg).pack(side="left")

                date_str = datetime.datetime.fromtimestamp(proj["mtime"]).strftime("%b %d, %Y · %H:%M")
                ctk.CTkLabel(top_r, text=date_str, font=ctk.CTkFont(family="Segoe UI", size=12), text_color=desc_fg).pack(side="right")

                chips_r = ctk.CTkFrame(row, fg_color="transparent")
                chips_r.pack(fill="x", padx=14, pady=(2, 10))
                ctk.CTkButton(
                    chips_r,
                    text=self.L("📂 Klasör", "📂 Folder", "📂 Ordner"),
                    height=26,
                    width=82,
                    fg_color=c_bg if is_dark else "#EFF6FF",
                    hover_color=card_bd if is_dark else "#DBEAFE",
                    text_color=title_fg if is_dark else "#1D4ED8",
                    border_width=1 if is_dark else 0,
                    border_color=card_bd,
                    font=ctk.CTkFont(size=11, weight="bold"),
                    corner_radius=8,
                    command=lambda d=proj["folder"]: open_path_crossplatform(d),
                ).pack(side="right", padx=(8, 0), pady=2)

                for fp, fn, sz, _mt in proj["files"][:4]:
                    ext = fn.rsplit(".", 1)[-1].upper() if "." in fn else "FILE"
                    ico = "🎥" if ext in ("MP4", "MOV", "MKV", "WEBM") else "📝" if ext in ("DOCX", "XLSX", "TXT") else "🎬"
                    ctk.CTkButton(
                        chips_r,
                        text=f"{ico} {fn[:24]}{'...' if len(fn) > 24 else ''}",
                        height=26,
                        fg_color=c_bg if is_dark else "#F1F5F9",
                        hover_color=card_bd if is_dark else "#E2E8F0",
                        text_color=title_fg if is_dark else "#334155",
                        font=ctk.CTkFont(size=11),
                        corner_radius=8,
                        command=lambda p=fp: open_path_crossplatform(p),
                    ).pack(side="left", padx=(0, 6), pady=2)
                if len(proj["files"]) > 4:
                    ctk.CTkLabel(chips_r, text=f"+{len(proj['files']) - 4}", font=ctk.CTkFont(size=11, weight="bold"), text_color=desc_fg).pack(side="left", padx=4)

        btn_refs = {}
        def set_hist_sec(s):
            for k, b in btn_refs.items():
                fg_c, _bg_c = sec_colors.get(k, ("#1E293B", "#E2E8F0"))
                act_bg = fcfg["btn_bg"] if is_dark else fg_c
                inact_bg = card_bg if is_dark else "#FFFFFF"
                b.configure(fg_color=act_bg if k == s else inact_bg, text_color="#FFFFFF" if k == s else desc_fg, border_color=act_bg if k == s else card_bd)
            render_history_rows(s)

        for sec_k, sec_lbl in [("ALL", self.L("Tümü", "All", "Alle")), ("MIC", "MIC"), ("DOC", "DOC"), ("GLOBE", "GLOBE"), ("FIELD", "FIELD")]:
            b = ctk.CTkButton(
                filter_bar,
                text=sec_lbl,
                width=74,
                height=28,
                corner_radius=14,
                border_width=1,
                border_color="#CBD5E1",
                font=ctk.CTkFont(size=11, weight="bold"),
                command=lambda k=sec_k: set_hist_sec(k),
            )
            b.pack(side="right", padx=4)
            btn_refs[sec_k] = b

        set_hist_sec(active_sec)

    def _build_files(self):
        parent = self.pages["files"]
        for widget in parent.winfo_children():
            widget.destroy()

        workspace_dir = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace")
        os.makedirs(workspace_dir, exist_ok=True)
        for s in ["Uploads", "Transcripts", "Subtitles", "Reports", "Projects"]:
            os.makedirs(os.path.join(workspace_dir, s), exist_ok=True)

        projects = self._scan_projects(workspace_dir)

        header = ctk.CTkFrame(parent, fg_color="transparent")
        header.pack(fill="x", padx=40, pady=(30, 14))
        ctk.CTkLabel(header, text=self.t("title_files"), font=ctk.CTkFont(family="Segoe UI", size=28, weight="bold"), text_color="#111827").pack(side="left")

        search_box = ctk.CTkEntry(header, placeholder_text=self.t("search_placeholder"), width=260, height=38, corner_radius=18, border_color="#CBD5E1", fg_color="#FFFFFF")
        search_box.pack(side="right")

        upload_status = ctk.CTkLabel(header, text="", text_color="#10B981", font=ctk.CTkFont(family="Segoe UI", size=12))
        upload_status.pack(side="right", padx=12)

        def upload_action():
            filepath = filedialog.askopenfilename(filetypes=SUPPORTED_MEDIA_EXTS)
            if filepath:
                dest = os.path.join(workspace_dir, "Uploads", os.path.basename(filepath))
                shutil.copy2(filepath, dest)
                upload_status.configure(text=self.t("msg_uploaded"))
                self.after(3000, lambda: upload_status.configure(text=""))

        btn_upload = ctk.CTkButton(header, text=self.t("btn_upload"), font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"), fg_color="#2563EB", hover_color="#1D4ED8", height=38, corner_radius=18, command=upload_action)
        btn_upload.pack(side="right", padx=8)

        # 4 Section Cards: MIC Projects, EDU Projects, GLOBE Projects, FIELD Projects
        sec_bar = ctk.CTkFrame(parent, fg_color="transparent")
        sec_bar.pack(fill="x", padx=40, pady=(0, 12))

        tname = getattr(self, "active_theme_name", "1 · Executive Slate")
        th = self._get_theme_defs().get(tname, {})
        is_dark = (tname == "5 · Royal Gold LEX")
        c_bg = th.get("canvas_bg", "#F8FAFC")
        card_bd = th.get("card_border", "#E2E8F0")

        sec_defs = [
            ("MIC", "MIC Projects", "🎙️", "#7C3AED", "#1E1B4B" if is_dark else "#F3E8FF"),
            ("EDU", "DOC Projects", "🎓", "#0284C7", "#0C4A6E" if is_dark else "#E0F2FE"),
            ("GLOBE", "GLOBE Projects", "🎬", "#059669", "#064E3B" if is_dark else "#D1FAE5"),
            ("FIELD", "FIELD Projects", "🔬", "#DC2626", "#3B181C" if is_dark else "#FEE2E2"),
        ]
        selected_sec = {"val": getattr(self, "_proj_selected_sec", "ALL")}
        sec_cards = {}

        sub_hdr = ctk.CTkFrame(parent, fg_color="transparent")
        sub_hdr.pack(fill="x", padx=40, pady=(4, 8))
        list_title_lbl = ctk.CTkLabel(sub_hdr, text="", font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"), text_color="#334155")
        list_title_lbl.pack(side="left")

        show_all_btn = ctk.CTkButton(
            sub_hdr,
            text=self.L("Tüm Bölümleri Göster", "Show All Sections", "Alle anzeigen"),
            height=28,
            width=140,
            fg_color="#E2E8F0",
            hover_color="#CBD5E1",
            text_color="#1E293B",
            font=ctk.CTkFont(size=11, weight="bold"),
            corner_radius=12,
        )
        show_all_btn.pack(side="right")

        ctk.CTkButton(
            sub_hdr,
            text=self.L("📥 FIELD Proje (.zip) İçe Aktar", "📥 Import FIELD (.zip)", "📥 FIELD (.zip) importieren"),
            height=28,
            width=190,
            fg_color="#0F766E",
            hover_color="#115E59",
            text_color="#FFFFFF",
            font=ctk.CTkFont(size=11, weight="bold"),
            corner_radius=12,
            command=self._import_field_project_zip,
        ).pack(side="right", padx=(0, 8))

        scroll = ctk.CTkScrollableFrame(parent, fg_color=c_bg, corner_radius=0)
        scroll.pack(fill="both", expand=True, padx=40, pady=(0, 20))

        def refresh_projects(*args):
            if not scroll.winfo_exists():
                return
            cur_sec = selected_sec["val"]
            self._proj_selected_sec = cur_sec
            query = search_box.get().strip().lower()

            for sk, card_info in sec_cards.items():
                is_sel = (cur_sec == sk)
                card_info["frame"].configure(
                    border_width=2 if is_sel else 1,
                    border_color=card_info["accent"] if is_sel else "#E2E8F0",
                )

            if cur_sec == "ALL":
                list_title_lbl.configure(text=self.L("Tüm Projeler (4 Bölüm)", "All Projects (4 Sections)", "Alle Projekte (4 Bereiche)"))
            else:
                disp_sec = "DOC" if cur_sec == "EDU" else cur_sec
                list_title_lbl.configure(text=f"{disp_sec} Projects")

            for w in scroll.winfo_children():
                w.destroy()

            filtered = []
            for p in projects:
                if cur_sec != "ALL" and p["section"] != cur_sec:
                    continue
                if query:
                    match_proj = query in p["name"].lower() or query in p["section"].lower()
                    match_files = [f for f in p["files"] if query in f[1].lower()]
                    if not match_proj and not match_files:
                        continue
                filtered.append(p)

            if not filtered:
                ctk.CTkLabel(
                    scroll,
                    text=self.L("Bu bölümde henüz proje bulunmuyor.", "No projects found in this section yet.", "Noch keine Projekte in diesem Bereich."),
                    text_color="#94A3B8",
                    font=ctk.CTkFont(size=13),
                ).pack(pady=45)
                return

            sec_badge_map = {s[0]: (s[3], s[4]) for s in sec_defs}
            for p in filtered[:40]:
                sec = p["section"]
                disp_badge = "DOC" if sec == "EDU" else sec
                fg_c, bg_c = sec_badge_map.get(sec, ("#475569", "#F1F5F9"))
                card = ctk.CTkFrame(scroll, fg_color="#FFFFFF", corner_radius=14, border_width=1, border_color="#E2E8F0")
                card.pack(fill="x", pady=6, padx=2)

                c_hdr = ctk.CTkFrame(card, fg_color="#F8FAFC", corner_radius=10)
                c_hdr.pack(fill="x", padx=10, pady=(10, 6))

                ctk.CTkLabel(c_hdr, text=f" {disp_badge} ", fg_color=bg_c, text_color=fg_c, corner_radius=8, font=ctk.CTkFont(size=11, weight="bold"), height=24).pack(side="left", padx=(8, 10), pady=6)
                ctk.CTkLabel(c_hdr, text=f"📂 {p['name']}", font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"), text_color="#0F172A").pack(side="left", pady=6)

                date_str = datetime.datetime.fromtimestamp(p["mtime"]).strftime("%b %d, %Y · %H:%M")
                ctk.CTkButton(
                    c_hdr,
                    text=self.L("📂 Klasörü Aç", "📂 Open Folder", "📂 Ordner öffnen"),
                    height=26,
                    width=110,
                    fg_color="#EFF6FF",
                    hover_color="#DBEAFE",
                    text_color="#1D4ED8",
                    font=ctk.CTkFont(size=11, weight="bold"),
                    corner_radius=8,
                    command=lambda d=p["folder"]: open_path_crossplatform(d),
                ).pack(side="right", padx=(4, 8), pady=6)

                def _rename_proj(proj_item=p):
                    dlg = ctk.CTkInputDialog(
                        text=self.L(
                            f"'{proj_item['name']}' için yeni proje adını yazın:",
                            f"Enter new project name for '{proj_item['name']}':",
                            f"Neuen Projektnamen für '{proj_item['name']}' eingeben:",
                        ),
                        title=self.L("Proje Adını Düzenle", "Rename Project", "Projekt umbenennen"),
                    )
                    new_n = dlg.get_input()
                    if not new_n or not new_n.strip():
                        return
                    new_clean = new_n.strip()
                    import unicodedata
                    safe_new = re.sub(r"[^A-Za-z0-9_\-çğıöşüÇĞİÖŞÜ ]+", "_", unicodedata.normalize("NFC", new_clean)).strip().replace(" ", "_")
                    safe_new = safe_new[:60].strip("_") or "Project"
                    dest_dir = os.path.join(workspace_dir, "Projects", proj_item["section"], safe_new)
                    try:
                        if not proj_item.get("is_legacy") and os.path.isdir(proj_item["folder"]):
                            if os.path.normpath(proj_item["folder"]) != os.path.normpath(dest_dir):
                                if not os.path.exists(dest_dir):
                                    os.rename(proj_item["folder"], dest_dir)
                                else:
                                    for fp_old, fn_old, _, _ in proj_item["files"]:
                                        shutil.move(fp_old, os.path.join(dest_dir, fn_old))
                                    try:
                                        shutil.rmtree(proj_item["folder"], ignore_errors=True)
                                    except Exception:
                                        pass
                        else:
                            os.makedirs(dest_dir, exist_ok=True)
                            for fp_old, fn_old, _, _ in proj_item["files"]:
                                if os.path.isfile(fp_old):
                                    shutil.move(fp_old, os.path.join(dest_dir, fn_old))
                        meta_p = os.path.join(dest_dir, ".ilber_meta.json")
                        md = {"section": proj_item["section"], "project": new_clean, "updated_at": datetime.datetime.now().isoformat()}
                        if os.path.isfile(meta_p):
                            try:
                                with open(meta_p, "r", encoding="utf-8") as mf:
                                    old_md = json.load(mf)
                                    old_md.update(md)
                                    md = old_md
                            except Exception:
                                pass
                        with open(meta_p, "w", encoding="utf-8") as mf:
                            json.dump(md, mf, ensure_ascii=False, indent=2)
                        for m_id in self.page_controls:
                            self._refresh_project_dropdown(m_id)
                        self._build_files()
                    except Exception as ex:
                        messagebox.showerror("Error", str(ex))

                ctk.CTkButton(
                    c_hdr,
                    text=self.L("✏️ Adlandır", "✏️ Rename", "✏️ Umbenennen"),
                    height=26,
                    width=92,
                    fg_color="#F1F5F9",
                    hover_color="#E2E8F0",
                    text_color="#334155",
                    font=ctk.CTkFont(size=11, weight="bold"),
                    corner_radius=8,
                    command=_rename_proj,
                ).pack(side="right", padx=4, pady=6)
                total_cnt = len(p["files"]) + sum(len(sf["files"]) for sf in p.get("subfolders", []))
                ctk.CTkLabel(c_hdr, text=f"{total_cnt} {self.t('files_count')} · {date_str}", font=ctk.CTkFont(size=11), text_color="#64748B").pack(side="right", padx=10)

                active_sub_map = getattr(self, "_proj_active_subfolder", {})
                opened_sub_name = active_sub_map.get(p["folder"])
                opened_sub_obj = next((sf for sf in p.get("subfolders", []) if sf["name"] == opened_sub_name), None)

                def _render_file_row(parent_card, fp, fn, sz):
                    frow = ctk.CTkFrame(parent_card, fg_color="transparent", height=36)
                    frow.pack(fill="x", padx=16, pady=2)
                    frow.pack_propagate(False)
                    ext = fn.rsplit(".", 1)[-1].lower() if "." in fn else ""
                    typ = (
                        "Video" if ext in ("mp4", "mkv", "mov", "webm")
                        else "Audio" if ext in ("wav", "mp3", "m4a", "ogg", "flac")
                        else "Subtitle" if ext in ("srt", "vtt")
                        else "Document"
                    )
                    ico = "🎬" if typ == "Video" else "🎵" if typ == "Audio" else "💬" if typ == "Subtitle" else "📝"
                    sz_str = f"{sz / (1024*1024):.1f} MB" if sz > 1024 * 1024 else f"{sz / 1024:.1f} KB"

                    l_fn = ctk.CTkLabel(frow, text=f"{ico}  {fn}", font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"), text_color="#1E293B", anchor="w")
                    l_fn.pack(side="left", fill="x", expand=True)
                    ctk.CTkLabel(frow, text=typ, font=ctk.CTkFont(size=11), text_color="#64748B", width=80, anchor="w").pack(side="left")
                    ctk.CTkLabel(frow, text=sz_str, font=ctk.CTkFont(size=11), text_color="#64748B", width=80, anchor="e").pack(side="left", padx=(0, 8))
                    for w in (frow, l_fn):
                        try:
                            w.bind("<Button-1>", lambda e, path=fp: open_path_crossplatform(path))
                            w.configure(cursor="hand2")
                        except Exception:
                            pass

                if opened_sub_obj is not None:
                    # Inside subfolder view with Back button
                    sub_nav = ctk.CTkFrame(card, fg_color="#EFF6FF", corner_radius=8)
                    sub_nav.pack(fill="x", padx=14, pady=(2, 6))

                    def _go_back(pf=p["folder"]):
                        m = getattr(self, "_proj_active_subfolder", {})
                        m.pop(pf, None)
                        self._proj_active_subfolder = m
                        refresh_projects()

                    ctk.CTkButton(
                        sub_nav, text=f"← {p['name']}", height=26, width=110, fg_color="#FFFFFF",
                        hover_color="#DBEAFE", text_color="#1E3A8A", font=ctk.CTkFont(size=11, weight="bold"),
                        command=_go_back,
                    ).pack(side="left", padx=8, pady=6)
                    ctk.CTkLabel(
                        sub_nav, text=f"📁 {opened_sub_obj['name']}  ({len(opened_sub_obj['files'])} {self.t('files_count')})",
                        font=ctk.CTkFont(size=12, weight="bold"), text_color="#1E3A8A",
                    ).pack(side="left", padx=6)
                    ctk.CTkButton(
                        sub_nav, text=self.L("📂 Klasörü Aç", "📂 Open Folder", "📂 Ordner öffnen"),
                        height=24, width=105, fg_color="#DBEAFE", hover_color="#BFDBFE", text_color="#1D4ED8",
                        font=ctk.CTkFont(size=11, weight="bold"),
                        command=lambda d=opened_sub_obj["folder"]: open_path_crossplatform(d),
                    ).pack(side="right", padx=8, pady=6)

                    for fp, fn, sz, _mt in opened_sub_obj["files"]:
                        _render_file_row(card, fp, fn, sz)
                else:
                    # Show clickable subfolders first, then project root files
                    for sf in p.get("subfolders", []):
                        srow = ctk.CTkFrame(card, fg_color="#F8FAFC", corner_radius=8, border_width=1, border_color="#E2E8F0", height=40)
                        srow.pack(fill="x", padx=14, pady=3)
                        srow.pack_propagate(False)

                        def _enter_sub(e=None, pf=p["folder"], sname=sf["name"]):
                            m = getattr(self, "_proj_active_subfolder", {})
                            m[pf] = sname
                            self._proj_active_subfolder = m
                            refresh_projects()

                        l_sf = ctk.CTkLabel(
                            srow, text=f"📁  {sf['name']}", font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                            text_color="#1D4ED8", anchor="w",
                        )
                        l_sf.pack(side="left", padx=12, fill="x", expand=True)
                        l_cnt = ctk.CTkLabel(
                            srow, text=f"{len(sf['files'])} {self.t('files_count')}",
                            font=ctk.CTkFont(size=11), text_color="#64748B", width=80,
                        )
                        l_cnt.pack(side="left")
                        l_go = ctk.CTkLabel(
                            srow, text=self.L("İçine Gir →", "Open →", "Öffnen →"),
                            font=ctk.CTkFont(size=11, weight="bold"), text_color="#2563EB", width=80,
                        )
                        l_go.pack(side="right", padx=10)
                        for w in (srow, l_sf, l_cnt, l_go):
                            try:
                                w.bind("<Button-1>", _enter_sub)
                                w.configure(cursor="hand2")
                            except Exception:
                                pass

                    for fp, fn, sz, _mt in p["files"]:
                        _render_file_row(card, fp, fn, sz)
                ctk.CTkFrame(card, fg_color="transparent", height=6).pack()
            self._apply_theme_to_tree(scroll)

        for idx_s, (sk, title, ico, accent, bg_tint) in enumerate(sec_defs):
            sec_projs = [p for p in projects if p["section"] == sk]
            sec_file_cnt = sum(len(p["files"]) + sum(len(sf["files"]) for sf in p.get("subfolders", [])) for p in sec_projs)
            card_f = ctk.CTkFrame(sec_bar, fg_color="#FFFFFF", corner_radius=14, border_width=1, border_color="#E2E8F0", height=88)
            card_f.pack(side="left", fill="x", expand=True, padx=(0, 12 if idx_s < 3 else 0))
            card_f.pack_propagate(False)

            i_box = ctk.CTkFrame(card_f, fg_color=bg_tint, width=42, height=42, corner_radius=12)
            i_box.pack(side="left", padx=(14, 10))
            i_box.pack_propagate(False)
            l_ico = ctk.CTkLabel(i_box, text=ico, font=ctk.CTkFont(size=19), text_color=accent)
            l_ico.place(relx=0.5, rely=0.5, anchor="center")

            tf = ctk.CTkFrame(card_f, fg_color="transparent")
            tf.pack(side="left", fill="both", expand=True, pady=16)
            l_t = ctk.CTkLabel(tf, text=title, font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"), text_color="#0F172A", anchor="w")
            l_t.pack(anchor="w")
            l_c = ctk.CTkLabel(
                tf,
                text=f"{len(sec_projs)} {self.L('proje', 'projects', 'Projekte')} · {sec_file_cnt} {self.t('files_count')}",
                font=ctk.CTkFont(family="Segoe UI", size=11),
                text_color="#64748B",
                anchor="w",
            )
            l_c.pack(anchor="w")

            sec_cards[sk] = {"frame": card_f, "accent": accent}

            def _on_sec_click(event=None, key=sk):
                selected_sec["val"] = "ALL" if selected_sec["val"] == key else key
                refresh_projects()

            for w in (card_f, i_box, l_ico, tf, l_t, l_c):
                try:
                    w.bind("<Button-1>", _on_sec_click)
                    w.configure(cursor="hand2")
                except Exception:
                    pass

        show_all_btn.configure(command=lambda: (selected_sec.update({"val": "ALL"}), refresh_projects()))
        search_box.bind("<KeyRelease>", refresh_projects)
        self.after(150, refresh_projects)

    def _build_home_warm_sand(self, parent, th):
        """Render Home with genuine pre-composited frosted-glass cards over the active theme wallpaper."""
        import tkinter as tk
        from PIL import ImageDraw, ImageFilter, ImageTk

        fcfg = self._get_frosted_cfg(getattr(self, "active_theme_name", "1 · Executive Slate"))
        c_bg = fcfg["c_bg"]
        tint_rgba = fcfg["tint"]
        edge_rgba = fcfg["edge"]
        pill_bg = fcfg["pill_bg"]
        pill_fg = fcfg["pill_fg"]
        title_fg = fcfg["title_fg"]
        sub_fg = fcfg["sub_fg"]
        btn_bg = fcfg["btn_bg"]
        btn_fg = fcfg["btn_fg"]
        dock_bg = fcfg["dock_bg"]
        dock_out = fcfg["dock_out"]
        dock_act_bg = fcfg["dock_act_bg"]
        dock_act_fg = fcfg["dock_act_fg"]
        dock_inact_fg = fcfg["dock_inact_fg"]

        hc = tk.Canvas(parent, bg=c_bg, highlightthickness=0)
        hc.pack(fill="both", expand=True)

        cards_spec = [
            (self.t("c1_t"), self.t("c1_d"), "tool_ses_kaydet"),
            (self.t("c2_t"), self.t("c2_d"), "tool_ai_ozet"),
            (self.t("c3_t"), self.t("c3_d"), "tool_video_cevir"),
            (self.t("c4_t"), self.t("c4_d"), "tool_ai_rapor"),
        ]

        ws_dir = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace")
        recent_projs = self._scan_projects(ws_dir)[:3]
        today_d = datetime.date.today()

        # Pre-render 4 small crisp monochrome icons
        icon_cache = {}
        for _, _, pid in cards_spec:
            unlocked = self.license_mgr.is_module_unlocked(pid)
            v_kind, acc_col, _, _ = th["axes"].get(pid, ("MIC", "#292524", "#EFECE6", "#292524"))
            eff_col = acc_col if unlocked else "#78716C"
            pil_ic = self._make_vector_module_icon(v_kind, eff_col, "#FFFFFF", size=40)
            icon_cache[pid] = pil_ic

        # Helper to draw rounded rectangle on canvas
        def _c_rrect(x1, y1, x2, y2, r, **kw):
            pts = [
                x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r,
                x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
                x1, y2, x1, y2 - r, x1, y1 + r, x1, y1,
            ]
            return hc.create_polygon(pts, smooth=True, **kw)

        resize_job = [None]
        last_sz = [(0, 0)]

        def _layout_home():
            if not hc.winfo_exists():
                return
            w = hc.winfo_width()
            h = hc.winfo_height()
            if w < 120 or h < 120 or (w, h) == last_sz[0]:
                return
            last_sz[0] = (w, h)
            hc.delete("all")

            # 1. Crop & resize wallpaper to viewport (or solid background if no wallpaper)
            bg_src = getattr(self, "_warm_bg_src", None)
            if bg_src is not None:
                sw, sh = bg_src.size
                scale = max(w / sw, h / sh)
                nw, nh = max(1, int(sw * scale)), max(1, int(sh * scale))
                resized = bg_src.resize((nw, nh), Image.Resampling.BILINEAR)
                left = max(0, (nw - w) // 2)
                top = max(0, (nh - h) // 2)
                base_img = resized.crop((left, top, left + w, top + h)).convert("RGBA")
                blurred = base_img.filter(ImageFilter.GaussianBlur(radius=22))
                tint = Image.new("RGBA", (w, h), tint_rgba)
                frosted_full = Image.alpha_composite(blurred, tint)
            else:
                base_img = Image.new("RGBA", (w, h), c_bg)
                frosted_full = Image.new("RGBA", (w, h), tint_rgba)

            # Layout geometry
            pad_x = 38
            gap = 18
            inner_w = max(440, w - 2 * pad_x)
            col_w = (inner_w - gap) // 2
            banner_h = 136
            dock_h = 46
            rec_h = 74
            dy1 = h - dock_h - 24
            y = max(24, min(58, int(h * 0.05)))  # Top Hero Banner
            y_rec = dy1 - rec_h - 26  # Recent Projects above bottom dock
            mid_top = y + banner_h
            mid_bot = y_rec if recent_projs else (dy1 - 20)
            avail_mid = max(340, mid_bot - mid_top)
            card_h = max(172, min(224, (avail_mid - 110) // 2))
            cards_total_h = 2 * card_h + gap
            y_cards = mid_top + max(20, (avail_mid - cards_total_h) // 2)

            glass_rects = []
            glass_rects.append((pad_x, y, pad_x + inner_w, y + banner_h, 18))
            for idx in range(4):
                r_i, c_i = divmod(idx, 2)
                cx = pad_x + c_i * (col_w + gap)
                cy = y_cards + r_i * (card_h + gap)
                glass_rects.append((cx, cy, cx + col_w, cy + card_h, 16))
            if recent_projs:
                n_rc = len(recent_projs)
                rc_w = (inner_w - (n_rc - 1) * 14) // n_rc
                for idx in range(n_rc):
                    rx = pad_x + idx * (rc_w + 14)
                    glass_rects.append((rx, y_rec, rx + rc_w, y_rec + rec_h, 14))

            # Composite frosted glass cards onto base_img with crisp 1px glass edge
            mask_all = Image.new("L", (w, h), 0)
            mdraw = ImageDraw.Draw(mask_all)
            for gx1, gy1, gx2, gy2, gr in glass_rects:
                mdraw.rounded_rectangle([gx1, gy1, gx2, gy2], radius=gr, fill=255)
            composed = Image.composite(frosted_full, base_img, mask_all)
            cdraw = ImageDraw.Draw(composed)
            for gx1, gy1, gx2, gy2, gr in glass_rects:
                cdraw.rounded_rectangle([gx1, gy1, gx2, gy2], radius=gr, outline=edge_rgba, width=1)

            tk_bg = ImageTk.PhotoImage(composed.convert("RGB"))
            hc._bg_tk_ref = tk_img = tk_bg
            hc.create_image(0, 0, anchor="nw", image=tk_img)

            # 3. Hero Banner Content (drawn directly on frosted glass)
            _c_rrect(pad_x + 28, y + 20, pad_x + 285, y + 44, 11, fill=pill_bg, outline="")
            hc.create_text(pad_x + 156, y + 32, text=self.t("badge_tags"), fill=pill_fg, font=("Segoe UI", 9, "bold"))
            hc.create_text(pad_x + 28, y + 58, text=self.t("banner_title"), fill=title_fg, font=("Segoe UI", 22, "bold"), anchor="nw")
            hc.create_text(pad_x + 28, y + 96, text=self.t("banner_sub"), fill=sub_fg, font=("Segoe UI", 10), anchor="nw", width=min(560, inner_w - 300))

            wave_bars = [14, 24, 38, 56, 74, 48, 86, 68, 40, 60, 80, 52, 32, 64, 44, 26, 14]
            wx0 = pad_x + inner_w - 260
            wyc = y + banner_h // 2
            for bi, bh in enumerate(wave_bars):
                bx = wx0 + bi * 13
                hc.create_line(bx, wyc - bh // 2, bx, wyc + bh // 2, fill=th["wave_cols"][bi % len(th["wave_cols"])], width=4, capstyle="round")

            # 4. Module Cards (Frosted Glass + Pill "Open →" button)
            hc._ic_refs = []
            for idx, (title, desc, pid) in enumerate(cards_spec):
                r_i, c_i = divmod(idx, 2)
                cx = pad_x + c_i * (col_w + gap)
                cy = y_cards + r_i * (card_h + gap)
                tag = f"card_{pid}"
                unlocked = self.license_mgr.is_module_unlocked(pid)

                pil_i = icon_cache[pid]._light_image.resize((38, 38), Image.Resampling.LANCZOS)
                tk_i = ImageTk.PhotoImage(pil_i)
                hc._ic_refs.append(tk_i)
                hc.create_image(cx + 22, cy + 20, anchor="nw", image=tk_i, tags=(tag,))

                btn_txt = self.L("Aç  →", "Open  →", "Öffnen  →") if unlocked else self.L("Yükselt", "Upgrade", "Upgrade")
                bx2, bx1 = cx + col_w - 20, cx + col_w - 112
                by1, by2 = cy + 22, cy + 52
                _c_rrect(bx1, by1, bx2, by2, 10, fill=btn_bg if unlocked else "#78716C", outline="", tags=(tag,))
                hc.create_text((bx1 + bx2) // 2, (by1 + by2) // 2, text=btn_txt, fill=btn_fg, font=("Segoe UI", 10, "bold"), tags=(tag,))

                hc.create_text(cx + 22, cy + 72, text=title, fill=title_fg if unlocked else "#78716C", font=("Segoe UI", 13, "bold"), anchor="nw", width=col_w - 44, tags=(tag,))
                hc.create_text(cx + 22, cy + 102, text=desc, fill=sub_fg, font=("Segoe UI", 10), anchor="nw", width=col_w - 44, tags=(tag,))

                hc.tag_bind(tag, "<Button-1>", lambda e, p=pid: self.show_page(p))
                hc.tag_bind(tag, "<Enter>", lambda e: hc.configure(cursor="hand2"))
                hc.tag_bind(tag, "<Leave>", lambda e: hc.configure(cursor=""))

            # 5. Recent Projects Frosted Cards
            if recent_projs:
                n_rc = len(recent_projs)
                rc_w = (inner_w - (n_rc - 1) * 14) // n_rc
                for idx, rp in enumerate(recent_projs):
                    rx = pad_x + idx * (rc_w + 14)
                    rtag = f"rec_{idx}"
                    sec = rp["section"]
                    dt = datetime.datetime.fromtimestamp(rp["mtime"])
                    d_lbl = self.L(f"Bugün {dt.strftime('%H:%M')}", f"Today {dt.strftime('%H:%M')}", f"Heute {dt.strftime('%H:%M')}") if dt.date() == today_d else dt.strftime("%d.%m.%Y · %H:%M")
                    f_cnt = len(rp["files"]) + sum(len(sf["files"]) for sf in rp.get("subfolders", []))
                    hc.create_text(rx + 16, y_rec + 12, text=sec, fill=fcfg["rec_tag"], font=("Segoe UI", 9, "bold"), anchor="nw", tags=(rtag,))
                    hc.create_text(rx + 16, y_rec + 28, text=rp["name"], fill=title_fg, font=("Segoe UI", 11, "bold"), anchor="nw", width=rc_w - 32, tags=(rtag,))
                    hc.create_text(rx + 16, y_rec + 49, text=f"{d_lbl} · {f_cnt} {self.t('files_count')}", fill=sub_fg, font=("Segoe UI", 9), anchor="nw", tags=(rtag,))
                    hc.tag_bind(rtag, "<Button-1>", lambda e, s=sec: (setattr(self, "_proj_selected_sec", s), self.show_page("files")))
                    hc.tag_bind(rtag, "<Enter>", lambda e: hc.configure(cursor="hand2"))
                    hc.tag_bind(rtag, "<Leave>", lambda e: hc.configure(cursor=""))

            # 6. Bottom Floating Pill Dock
            dock_items = [
                ("home", self.t("nav_home")),
                ("files", self.t("nav_files")),
                ("history", self.t("nav_history")),
                ("settings", self.t("nav_settings")),
            ]
            item_w = 122
            dock_w = len(dock_items) * item_w + 16
            dx1 = (w - dock_w) // 2
            _c_rrect(dx1, dy1, dx1 + dock_w, dy1 + dock_h, 22, fill=dock_bg, outline=dock_out)
            for idx, (pid, plbl) in enumerate(dock_items):
                dtag = f"dock_{pid}"
                ix1 = dx1 + 8 + idx * item_w
                iy1 = dy1 + 6
                ix2 = ix1 + item_w - 4
                iy2 = dy1 + dock_h - 6
                if pid == "home":
                    _c_rrect(ix1, iy1, ix2, iy2, 16, fill=dock_act_bg, outline="", tags=(dtag,))
                hc.create_text((ix1 + ix2) // 2, (iy1 + iy2) // 2, text=plbl, fill=dock_act_fg if pid == "home" else dock_inact_fg, font=("Segoe UI", 10, "bold" if pid == "home" else "normal"), tags=(dtag,))
                hc.tag_bind(dtag, "<Button-1>", lambda e, p=pid: self.show_page(p))
                hc.tag_bind(dtag, "<Enter>", lambda e: hc.configure(cursor="hand2"))
                hc.tag_bind(dtag, "<Leave>", lambda e: hc.configure(cursor=""))

        def _on_hc_cfg(_ev=None):
            if resize_job[0] is not None:
                try:
                    self.after_cancel(resize_job[0])
                except Exception:
                    pass
            resize_job[0] = self.after(40, _layout_home)

        hc.bind("<Configure>", _on_hc_cfg)
        self.after(60, _layout_home)

    def _build_home(self):
        parent = self.pages["home"]
        for widget in parent.winfo_children():
            widget.destroy()

        themes = self._get_theme_defs()
        th = themes.get(getattr(self, "active_theme_name", "1 · Executive Slate"), themes["1 · Executive Slate"])

        self._build_home_warm_sand(parent, th)
        return

        banner = ctk.CTkFrame(parent, fg_color=th["hero_bg"], corner_radius=18, border_width=2, border_color=th["hero_border"])
        banner.pack(fill="x", padx=36, pady=(20, 4))

        left_side = ctk.CTkFrame(banner, fg_color="transparent")
        left_side.pack(side="left", fill="both", expand=True, padx=32, pady=22)

        badge_bg = ctk.CTkFrame(left_side, fg_color=th["hero_pill_bg"], corner_radius=12)
        badge_bg.pack(anchor="w", pady=(0, 10))
        ctk.CTkLabel(
            badge_bg,
            text=self.t("badge_tags"),
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=th["hero_pill_fg"],
        ).pack(padx=12, pady=4)

        ctk.CTkLabel(
            left_side,
            text=self.t("banner_title"),
            font=ctk.CTkFont(family="Segoe UI", size=28, weight="bold"),
            text_color=th["hero_title"],
            justify="left",
            anchor="w",
        ).pack(anchor="w", fill="x")
        ctk.CTkLabel(
            left_side,
            text=self.t("banner_sub"),
            font=ctk.CTkFont(family="Segoe UI", size=13),
            text_color=th["hero_sub"],
            justify="left",
            anchor="w",
            wraplength=540,
        ).pack(anchor="w", fill="x", pady=(6, 0))

        right_side = ctk.CTkFrame(banner, fg_color="transparent", width=250, height=120)
        right_side.pack(side="right", padx=28, pady=15)
        right_side.pack_propagate(False)

        import tkinter as tk
        canvas = tk.Canvas(right_side, width=250, height=120, bg=th["hero_bg"], highlightthickness=0)
        canvas.pack(fill="both", expand=True)

        wave_bars = [16, 28, 44, 68, 88, 58, 102, 82, 48, 72, 96, 62, 38, 76, 52, 32, 18]
        center_y = 60
        w_cols = th["wave_cols"]
        for bi, bh in enumerate(wave_bars):
            bx = 16 + bi * 13
            col_b = w_cols[bi % len(w_cols)]
            canvas.create_line(bx, center_y - bh // 2, bx, center_y + bh // 2, fill=col_b, width=5, capstyle="round")

        grid_container = ctk.CTkFrame(parent, fg_color="transparent")
        grid_container.pack(fill="both", expand=True, pady=(4, 4))

        grid = ctk.CTkFrame(grid_container, fg_color="transparent")
        grid.pack(fill="both", expand=True, padx=32, pady=2)
        grid.grid_columnconfigure(0, weight=1, uniform="home_col")
        grid.grid_columnconfigure(1, weight=1, uniform="home_col")
        grid.grid_rowconfigure(0, weight=1)
        grid.grid_rowconfigure(1, weight=1)

        cards = [
            (self.t("c1_t"), self.t("c1_d"), "tool_ses_kaydet", self.t("c1_b")),
            (self.t("c2_t"), self.t("c2_d"), "tool_ai_ozet", self.t("c2_b")),
            (self.t("c3_t"), self.t("c3_d"), "tool_video_cevir", self.t("c3_b")),
            (self.t("c4_t"), self.t("c4_d"), "tool_ai_rapor", self.t("c4_b")),
        ]

        row, col = 0, 0
        for title, desc, pid, badges in cards:
            unlocked = self.license_mgr.is_module_unlocked(pid)
            v_kind, acc_col, pill_bg, pill_fg = th["axes"].get(pid, ("MIC", "#2563EB", "#EFF6FF", "#1D4ED8"))
            eff_col = acc_col if unlocked else "#64748B"

            c_frame = ctk.CTkFrame(
                grid,
                fg_color=th["card_bg"],
                border_width=2,
                border_color=th["card_border"],
                corner_radius=16,
            )
            c_frame.grid(row=row, column=col, padx=10, pady=10, sticky="nsew")

            # Left precision accent bar
            acc_bar = ctk.CTkFrame(c_frame, width=6, fg_color=eff_col, corner_radius=3)
            acc_bar.place(x=0, rely=0.1, relheight=0.8)

            top_row = ctk.CTkFrame(c_frame, fg_color="transparent")
            top_row.pack(fill="x", padx=22, pady=(18, 6))

            vec_img = self._make_vector_module_icon(v_kind, eff_col, "#FFFFFF", size=50)
            lbl_ic = ctk.CTkLabel(top_row, image=vec_img, text="")
            lbl_ic._img_ref = vec_img
            lbl_ic.pack(side="left")

            # Package / License Status Pill on Top-Right of Card
            b_txt, b_fg, b_bg = self.license_mgr.get_module_badge_info(pid, self.ui_lang)
            status_pill = ctk.CTkLabel(
                top_row,
                text=b_txt,
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                text_color=b_fg,
                fg_color=b_bg,
                corner_radius=10,
                padx=10,
                pady=4,
            )
            status_pill.pack(side="right", pady=4)

            ctk.CTkLabel(
                c_frame,
                text=title,
                font=ctk.CTkFont(family="Segoe UI", size=16, weight="bold"),
                text_color=th["card_title"] if unlocked else "#64748B",
                wraplength=420,
                justify="left",
                anchor="w",
            ).pack(anchor="w", padx=22, pady=(4, 0))

            ctk.CTkLabel(
                c_frame,
                text=desc,
                font=ctk.CTkFont(family="Segoe UI", size=12),
                text_color=th["card_desc"],
                wraplength=420,
                justify="left",
                anchor="w",
            ).pack(anchor="w", padx=22, pady=(4, 6))

            badge_frame = ctk.CTkFrame(c_frame, fg_color="transparent")
            badge_frame.pack(fill="x", padx=22, pady=(8, 16), side="bottom")
            for b in badges.split("  "):
                lbl = ctk.CTkLabel(
                    badge_frame,
                    text=b,
                    font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                    text_color=pill_fg if unlocked else "#64748B",
                    fg_color=pill_bg,
                    corner_radius=8,
                    padx=10,
                    pady=4,
                )
                lbl.pack(side="left", padx=(0, 6))

            open_lbl = ctk.CTkLabel(
                badge_frame,
                text=self.L("Aç  →", "Open  →", "Öffnen  →"),
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                text_color="#FFFFFF",
                fg_color=eff_col,
                corner_radius=8,
                padx=12,
                pady=4,
            )
            open_lbl.pack(side="right")

            widgets = [c_frame, top_row, lbl_ic, badge_frame, status_pill, open_lbl] + c_frame.winfo_children() + top_row.winfo_children() + badge_frame.winfo_children()
            for w in widgets:
                try:
                    w.bind("<Button-1>", lambda e, p=pid: self.show_page(p))
                    w.configure(cursor="hand2")
                except Exception:
                    pass

            col += 1
            if col > 1:
                col = 0
                row += 1

        # Bottom "Son açılanlar" (Recent Projects Quick Access) + Offline Engine Footer
        ws_dir = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace")
        recent_projs = self._scan_projects(ws_dir)[:3]

        rec_wrap = ctk.CTkFrame(parent, fg_color="transparent")
        rec_wrap.pack(fill="x", padx=42, pady=(2, 10))

        ctk.CTkLabel(
            rec_wrap,
            text=self.L("Son açılanlar", "Recent Projects", "Zuletzt geöffnet"),
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=th["card_title"],
        ).pack(anchor="w", pady=(0, 6))

        rec_row = ctk.CTkFrame(rec_wrap, fg_color="transparent")
        rec_row.pack(fill="x")

        sec_labels = {
            "MIC": (self.L("MIC · SES DEŞİFRE", "MIC · TRANSCRIPTION", "MIC · TRANSKRIPTION"), "#7C3AED"),
            "EDU": (self.L("DOC · BELGE ÇEVİRİ", "DOC · DOCUMENT TRANSLATOR", "DOC · DOKUMENTE"), "#0284C7"),
            "GLOBE": (self.L("GLOBE · VİDEO STÜDYO", "GLOBE · VIDEO STUDIO", "GLOBE · VIDEOSTUDIO"), "#059669"),
            "FIELD": (self.L("FIELD · SAHA ÇALIŞMASI", "FIELD · QUALITATIVE RESEARCH", "FIELD · FELDFORSCHUNG"), "#EA580C"),
        }

        if not recent_projs:
            empty_c = ctk.CTkFrame(rec_row, fg_color=th["card_bg"], border_width=1, border_color=th["card_border"], corner_radius=12, height=64)
            empty_c.pack(fill="x")
            empty_c.pack_propagate(False)
            ctk.CTkLabel(
                empty_c,
                text=self.L("Henüz açılmış proje yok — Yukarıdaki modüllerden birini başlatın.", "No recent projects yet — Start any module above.", "Noch keine Projekte vorhanden."),
                font=ctk.CTkFont(size=12),
                text_color=th["card_desc"],
            ).place(relx=0.5, rely=0.5, anchor="center")
        else:
            today_d = datetime.date.today()
            for r_idx, rp in enumerate(recent_projs):
                sec = rp["section"]
                tag_txt, tag_col = sec_labels.get(sec, (sec, "#2563EB"))
                rc = ctk.CTkFrame(
                    rec_row,
                    fg_color=th["card_bg"],
                    border_width=1,
                    border_color=th["card_border"],
                    corner_radius=12,
                    height=74,
                )
                rc.pack(side="left", fill="x", expand=True, padx=(0, 12 if r_idx < len(recent_projs) - 1 else 0))
                rc.pack_propagate(False)

                l_tag = ctk.CTkLabel(rc, text=tag_txt, font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold"), text_color=tag_col, anchor="w")
                l_tag.pack(anchor="w", padx=14, pady=(10, 1))

                l_name = ctk.CTkLabel(rc, text=rp["name"], font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"), text_color=th["card_title"], anchor="w")
                l_name.pack(anchor="w", padx=14)

                dt = datetime.datetime.fromtimestamp(rp["mtime"])
                if dt.date() == today_d:
                    d_lbl = self.L(f"Bugün {dt.strftime('%H:%M')}", f"Today {dt.strftime('%H:%M')}", f"Heute {dt.strftime('%H:%M')}")
                elif dt.date() == today_d - datetime.timedelta(days=1):
                    d_lbl = self.L(f"Dün {dt.strftime('%H:%M')}", f"Yesterday {dt.strftime('%H:%M')}", f"Gestern {dt.strftime('%H:%M')}")
                else:
                    d_lbl = dt.strftime("%d.%m.%Y · %H:%M")

                f_cnt = len(rp["files"]) + sum(len(sf["files"]) for sf in rp.get("subfolders", []))
                l_sub = ctk.CTkLabel(
                    rc,
                    text=f"{d_lbl} · {f_cnt} {self.t('files_count')}",
                    font=ctk.CTkFont(family="Segoe UI", size=11),
                    text_color=th["card_desc"],
                    anchor="w",
                )
                l_sub.pack(anchor="w", padx=14, pady=(0, 8))

                def _open_recent(e=None, target_sec=sec):
                    self._proj_selected_sec = target_sec
                    self.show_page("files")

                for w in (rc, l_tag, l_name, l_sub):
                    try:
                        w.bind("<Button-1>", _open_recent)
                        w.configure(cursor="hand2")
                    except Exception:
                        pass

        # Subtle Offline Engine Status Footer
        foot = ctk.CTkFrame(rec_wrap, fg_color="transparent")
        foot.pack(fill="x", pady=(8, 0))
        ctk.CTkLabel(
            foot,
            text=self.L(
                "🔒 ILBER tamamen bilgisayarınızda çalışır. Ses, video, deşifre ve çevirileriniz cihazınızdan asla dışarı çıkmaz.",
                "🔒 ILBER runs entirely on your computer. Your audio, video, transcripts and translations never leave your device.",
                "🔒 ILBER läuft vollständig auf Ihrem Computer. Ihre Audio-, Video-, Transkript- und Übersetzungsdaten verlassen niemals Ihr Gerät.",
            ),
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color=th["card_desc"],
        ).pack(anchor="w")

    def create_tool_page(self, page_id, title, desc, seg_type="MIC"):
        themes = self._get_theme_defs()
        th = themes.get(getattr(self, "active_theme_name", "1 · Executive Slate"), themes["1 · Executive Slate"])
        fcfg = self._get_frosted_cfg(getattr(self, "active_theme_name", "1 · Executive Slate"))

        self.pages[page_id] = ctk.CTkFrame(self.main_area, fg_color=th["canvas_bg"], corner_radius=18 if getattr(self, "_bg_label", None) is not None else 0)
        f = self.pages[page_id]
        ctrls = {"seg_type": seg_type}
        self.page_controls[page_id] = ctrls

        # Header
        top = ctk.CTkFrame(f, fg_color="transparent", height=48)
        top.pack(fill="x", padx=25, pady=(14, 4))
        ctk.CTkButton(
            top, text=self.t("btn_back"), width=90, corner_radius=10,
            fg_color=th["card_bg"], text_color=th["card_title"], hover_color=th["card_shadow"],
            border_width=1, border_color=th["card_border"],
            command=lambda: self.show_page("home"),
        ).pack(side="left")
        ctk.CTkLabel(top, text=title, font=ctk.CTkFont(family="Segoe UI", size=21, weight="bold"), text_color=th["card_title"]).pack(side="left", padx=18)

        ctk.CTkLabel(f, text=desc, text_color=th["card_desc"], font=ctk.CTkFont(family="Segoe UI", size=13), wraplength=960, justify="left").pack(anchor="w", padx=25, pady=(0, 8))

        # Segment-specific info note for MIC
        if seg_type == "MIC":
            note_box = ctk.CTkFrame(f, fg_color=th["card_bg"], border_width=1, border_color=th["card_border"], corner_radius=12)
            note_box.pack(fill="x", padx=25, pady=(0, 8))
            ctk.CTkLabel(note_box, text=self.t("mic_note"), text_color=th["card_desc"], font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"), wraplength=940, justify="left").pack(anchor="w", padx=14, pady=6)

        # Dedicated Prominent Microphone Bar for MIC
        if seg_type == "MIC":
            mic_bar = ctk.CTkFrame(f, fg_color=th["card_bg"], corner_radius=12, border_width=1, border_color=th["card_border"])
            mic_bar.pack(fill="x", padx=25, pady=(0, 6))
            rec_btn = ctk.CTkButton(
                mic_bar,
                text=self.t("btn_record"),
                fg_color=fcfg["btn_bg"],
                hover_color=fcfg["sb_btn_hov"],
                text_color=fcfg["btn_fg"],
                width=300,
                height=40,
                corner_radius=10,
                font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
                command=lambda: self.toggle_recording(rec_btn, page_id),
            )
            rec_btn.pack(side="left", padx=14, pady=8)
            mic_status_lbl = ctk.CTkLabel(
                mic_bar,
                text="",
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                text_color=th["card_desc"],
            )
            mic_status_lbl.pack(side="left", padx=8)
            ctrls["rec_btn"] = rec_btn
            ctrls["mic_status_lbl"] = mic_status_lbl

        # Project Selector / Creator Bar (MIC, EDU, GLOBE, FIELD)
        if seg_type in ("MIC", "EDU", "GLOBE", "FIELD"):
            proj_row = ctk.CTkFrame(f, fg_color=th["card_bg"], corner_radius=12, border_width=1, border_color=th["card_border"])
            proj_row.pack(fill="x", padx=25, pady=(0, 6))

            ctk.CTkLabel(
                proj_row,
                text=self.L("📁 Proje:", "📁 Project:", "📁 Projekt:"),
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                text_color=th["card_title"],
            ).pack(side="left", padx=(12, 8), pady=8)

            project_var = ctk.StringVar(value=self._get_auto_project_label())
            ctrls["project_var"] = project_var
            proj_vals = self._get_section_project_names(seg_type)
            project_combo = ctk.CTkComboBox(
                proj_row,
                variable=project_var,
                values=proj_vals,
                width=270,
                height=32,
                fg_color=th["canvas_bg"],
                border_color=th["card_border"],
                button_color=th["card_border"],
                text_color=th["card_title"],
            )
            project_combo.pack(side="left", padx=(0, 8), pady=8)
            ctrls["project_combo"] = project_combo

            def _on_new_project(sec=seg_type, p_var=project_var, p_cmb=project_combo):
                dlg = ctk.CTkInputDialog(
                    text=self.L(
                        f"{sec} için yeni proje adını yazın (örn: Tez_Mulakatlari):",
                        f"Enter new project name for {sec}:",
                        f"Neuen Projektnamen für {sec} eingeben:",
                    ),
                    title=self.L("Yeni Proje Oluştur", "Create New Project", "Neues Projekt"),
                )
                new_name = dlg.get_input()
                if new_name and new_name.strip():
                    ws_dir = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace")
                    self._create_project_dir(ws_dir, sec, new_name.strip(), custom_project_name=new_name.strip())
                    p_var.set(new_name.strip())
                    vals = self._get_section_project_names(sec)
                    p_cmb.configure(values=vals)

            ctk.CTkButton(
                proj_row,
                text=self.L("+ Yeni Proje", "+ New Project", "+ Neues Projekt"),
                width=115,
                height=32,
                corner_radius=10,
                fg_color=fcfg["btn_bg"],
                hover_color=fcfg["sb_btn_hov"],
                text_color=fcfg["btn_fg"],
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                command=_on_new_project,
            ).pack(side="left", padx=(0, 8), pady=8)

            if seg_type == "FIELD":
                def _resolve_active_field_dir():
                    sel_p = (project_var.get() or "").strip()
                    ws_root = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace", "Projects", "FIELD")
                    os.makedirs(ws_root, exist_ok=True)
                    is_auto = (not sel_p) or sel_p.startswith(("Otomatik", "Auto", "Automatisch"))
                    if is_auto:
                        existing_dirs = [
                            os.path.join(ws_root, d)
                            for d in os.listdir(ws_root)
                            if os.path.isdir(os.path.join(ws_root, d))
                        ]
                        if existing_dirs:
                            existing_dirs.sort(key=lambda p: os.path.getmtime(p), reverse=True)
                            return existing_dirs[0]
                        sel_p = "FIELD_Proje_1"
                        ws_dir = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace")
                        self._create_project_dir(ws_dir, "FIELD", sel_p, custom_project_name=sel_p)
                        project_var.set(sel_p)
                        project_combo.configure(values=self._get_section_project_names("FIELD"))
                    target_dir = os.path.join(ws_root, sel_p)
                    os.makedirs(target_dir, exist_ok=True)
                    return target_dir

                from ilber_field_project import FieldProjectWorkspacePanel
                def _trans_wrapper(audio_path, src_lang):
                    lg = self.log_boxes.get("tool_ai_rapor")
                    return self._transcribe_media(audio_path, src_lang, lg, verbatim=True)

                _field_panel = FieldProjectWorkspacePanel(
                    f,
                    master_app=self,
                    project_dir=_resolve_active_field_dir(),
                    transcribe_fn=_trans_wrapper,
                    diarize_fn=acoustic_diarize_segments,
                    lang_map=LANG_MAP,
                    L_fn=self.L,
                    embedded_transcribe=True,
                )
                _field_panel.pack(fill="both", expand=True, padx=20, pady=(2, 8))
                ctrls["_field_studio_panel"] = _field_panel
                field_trans_view = _field_panel.t_queue_top

                _lbl_desc = self.L("Betimsel (Tümdengelim)", "Descriptive (Deductive)", "Deskriptiv (Deduktiv)")
                _lbl_cont = self.L("İçeriksel (Tümevarım)", "Content (Inductive)", "Inhaltsanalyse (Induktiv)")
                _mode_to_lbl = {"descriptive": _lbl_desc, "content": _lbl_cont}
                _lbl_to_mode = {_lbl_desc: "descriptive", _lbl_cont: "content"}

                ctk.CTkLabel(
                    proj_row,
                    text=self.L("Analiz Türü:", "Analysis Mode:", "Analysemodus:"),
                    font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                    text_color=th["card_title"],
                ).pack(side="left", padx=(6, 4), pady=8)

                _amode_var = ctk.StringVar(value=_mode_to_lbl.get(_field_panel.get_analysis_mode(), _lbl_desc))
                _amode_menu = ctk.CTkOptionMenu(
                    proj_row,
                    variable=_amode_var,
                    values=[_lbl_desc, _lbl_cont],
                    width=195,
                    height=32,
                    corner_radius=10,
                    fg_color=th["canvas_bg"],
                    button_color=fcfg["btn_bg"],
                    button_hover_color=fcfg["sb_btn_hov"],
                    text_color=th["card_title"],
                    font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                    command=lambda choice: _field_panel.set_analysis_mode(_lbl_to_mode.get(choice, "descriptive")),
                )
                _amode_menu.pack(side="left", padx=(0, 8), pady=8)
                ctrls["f_analysis_mode_var"] = _amode_var

                _field_panel._on_mode_loaded_cb = lambda m_code: _amode_var.set(_mode_to_lbl.get(m_code, _lbl_desc))

                def _on_field_proj_change(*_):
                    sel_p = (project_var.get() or "").strip()
                    if sel_p and not sel_p.startswith(("Otomatik", "Auto", "Automatisch")):
                        ws_root = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace", "Projects", "FIELD")
                        t_dir = os.path.join(ws_root, sel_p)
                        if os.path.isdir(t_dir):
                            _field_panel.load_project(t_dir)
                project_var.trace_add("write", _on_field_proj_change)
            else:
                field_trans_view = f

            ctk.CTkLabel(
                proj_row,
                text=self.L(
                    "İpucu: Birden fazla dosya/kayıt aynı proje klasöründe toplanır.",
                    "Tip: Multiple files or recordings are grouped under the same project folder.",
                    "Tipp: Mehrere Dateien werden im selben Projektordner gespeichert.",
                ),
                font=ctk.CTkFont(family="Segoe UI", size=11),
                text_color=th["card_desc"],
            ).pack(side="left", padx=6)

        # File & Source Language Row
        file_var = ctk.StringVar()
        src_var = ctk.StringVar(value="Auto")
        ctrls["file_var"] = file_var
        ctrls["src_var"] = src_var
        ctrls["selected_files"] = []

        if seg_type == "MIC":
            # MIC uses live microphone recording directly into the Project folder (no Select File bar needed)
            ctk.CTkOptionMenu(
                mic_bar,
                variable=src_var,
                values=[k for k in LANG_MAP.keys() if k not in ("Sadece OCR (Metne Dönüştür)", "OCR Only (Extract Text)")],
                width=150,
                height=34,
                corner_radius=10,
                fg_color=th["canvas_bg"],
                text_color=th["card_title"],
                button_color=th["card_border"],
                button_hover_color=th["card_shadow"],
            ).pack(side="right", padx=(0, 14), pady=8)
            ctk.CTkLabel(
                mic_bar,
                text=self.t("src_lang_lbl"),
                font=ctk.CTkFont(size=12, weight="bold"),
                text_color=th["card_title"],
            ).pack(side="right", padx=(8, 6), pady=8)
            file_row = None
        else:
            file_row = ctk.CTkFrame(field_trans_view, fg_color=th["card_bg"], corner_radius=12, border_width=1, border_color=th["card_border"])
            file_row.pack(fill="x", padx=25, pady=6)

            if seg_type == "CHAT":
                ext_filter = SUPPORTED_CHAT_EXTS
                entry_w = 210
            elif seg_type == "EDU":
                ext_filter = SUPPORTED_DOC_EXTS
                entry_w = 390
            else:
                ext_filter = SUPPORTED_MEDIA_EXTS
                entry_w = 440
            ctk.CTkEntry(file_row, textvariable=file_var, state="disabled", width=entry_w, height=36, fg_color=th["canvas_bg"], border_color=th["card_border"], text_color=th["card_title"]).pack(side="left", padx=(10, 6), pady=10)

            def _pick_files(ef=ext_filter, stype=seg_type):
                init_d = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace", "Uploads")
                if stype == "CHAT":
                    picked = filedialog.askopenfilename(initialdir=init_d, filetypes=ef)
                    if picked:
                        ctrls["selected_files"] = [picked]
                        file_var.set(picked)
                else:
                    picked_list = filedialog.askopenfilenames(initialdir=init_d, filetypes=ef)
                    if picked_list:
                        files_arr = list(picked_list)
                        ctrls["selected_files"] = files_arr
                        if len(files_arr) == 1:
                            file_var.set(files_arr[0])
                        else:
                            preview_names = ", ".join(os.path.basename(x) for x in files_arr[:2])
                            extra = f" (+{len(files_arr) - 2})" if len(files_arr) > 2 else ""
                            file_var.set(f"[{len(files_arr)} {self.L('dosya', 'files', 'Dateien')}] {preview_names}{extra}")
                        if stype == "FIELD" and ctrls.get("_field_studio_panel") is not None:
                            fp_panel = ctrls["_field_studio_panel"]
                            existing_names = {os.path.basename(iv.get("audio_rel", "")) for iv in fp_panel.mgr.data.get("interviews", [])}
                            try:
                                spk_n = int(ctrls["f_spks"].get()) if "f_spks" in ctrls else 2
                            except Exception:
                                spk_n = 2
                            for fp_item in files_arr:
                                if os.path.basename(fp_item) in existing_names:
                                    continue
                                next_code = fp_panel.mgr.next_participant_code()
                                fp_panel.mgr.add_interview_record(fp_item, [next_code], spk_n)
                                existing_names.add(os.path.basename(fp_item))
                            fp_panel.refresh_all()

            ctk.CTkButton(
                file_row,
                text=self.t("btn_file") if seg_type == "CHAT" else self.L("📄 Dosya(lar) Seç", "📄 Select File(s)", "📄 Datei(en) wählen"),
                width=125 if seg_type != "CHAT" else 100,
                height=36,
                corner_radius=10,
                fg_color=fcfg["btn_bg"],
                hover_color=fcfg["sb_btn_hov"],
                text_color=fcfg["btn_fg"],
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                command=_pick_files,
            ).pack(side="left", padx=(0, 6), pady=10)

        if seg_type == "CHAT":
            def on_snip_screenshot():
                ws_up = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace", "Uploads")
                os.makedirs(ws_up, exist_ok=True)
                def _after_snip(saved_png):
                    file_var.set(saved_png)
                    start_btn = ctrls.get("start_btn")
                    self.start_pipeline(page_id, saved_png, "Auto", "Turkish", start_btn)
                ScreenSnipperOverlay(self, save_dir=ws_up, ui_lang=self.ui_lang, on_capture=_after_snip)

            def on_paste_clipboard_image(*args):
                import datetime
                from PIL import ImageGrab, Image
                try:
                    clip_data = ImageGrab.grabclipboard()
                except Exception:
                    clip_data = None
                ws_up = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace", "Uploads")
                os.makedirs(ws_up, exist_ok=True)
                saved_png = None
                if isinstance(clip_data, Image.Image):
                    saved_png = os.path.join(ws_up, f"Pano_Goruntusu_{datetime.datetime.now().strftime('%H%M%S')}.png")
                    clip_data.save(saved_png)
                elif isinstance(clip_data, list) and clip_data:
                    first_f = str(clip_data[0])
                    if os.path.exists(first_f):
                        saved_png = first_f
                if saved_png:
                    file_var.set(saved_png)
                    start_btn = ctrls.get("start_btn")
                    self.start_pipeline(page_id, saved_png, "Auto", "Turkish", start_btn)
                    return

                # Also check if the user copied plain text (Ctrl+C) into the clipboard!
                try:
                    clip_txt = self.clipboard_get()
                except Exception:
                    clip_txt = ""
                lg = self.log_boxes.get(page_id)
                if clip_txt and len(clip_txt.strip()) >= 5:
                    cleaned_clip = _clean_ocr_turkish_text(clip_txt.strip())
                    self.video_context = cleaned_clip
                    self.chat_history = []
                    if lg:
                        self._log(lg, self.L(
                            f"\n📄 PANODAN YAPIŞTIRILAN METİN:\n--------------------------------------------------\n{cleaned_clip[:1200]}\n--------------------------------------------------\n ✔ İÇERİK HAFIZAYA ALINDI! Şimdi '🧠 Soruyu Adım Adım Çöz' butonuna basabilirsiniz.\n",
                            f"\n📄 PASTED TEXT FROM CLIPBOARD:\n--------------------------------------------------\n{cleaned_clip[:1200]}\n--------------------------------------------------\n ✔ CONTENT MEMORIZED! You can now click '🧠 Solve Step-by-Step'.\n",
                            f"\n📄 EINGEFÜGTER TEXT AUS DER ZWISCHENABLAGE:\n--------------------------------------------------\n{cleaned_clip[:1200]}\n--------------------------------------------------\n ✔ INHALT GESPEICHERT!\n"
                        ))
                else:
                    if lg:
                        self._log(lg, self.L(
                            "⚠️ Panoda kopyalanmış bir ekran görüntüsü veya metin bulunamadı. (Win+Shift+S ile ekran görüntüsü alabilir, Ctrl+C ile soru metnini kopyalayabilir veya '📸 Ekranı Kırp & Sor' butonunu kullanabilirsiniz.)",
                            "⚠️ No screenshot or text found in clipboard.",
                            "⚠️ Kein Screenshot oder Text in der Zwischenablage gefunden."
                        ))

            ctk.CTkButton(
                file_row,
                text=self.L("📸 Ekranı Kırp & Sor", "📸 Snip & Ask", "📸 Screenshot"),
                height=36,
                fg_color="#DC2626",
                hover_color="#B91C1C",
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                command=on_snip_screenshot,
            ).pack(side="left", padx=(0, 6), pady=10)

            ctk.CTkButton(
                file_row,
                text=self.L("📋 Panodan Yapıştır", "📋 Paste", "📋 Einfügen"),
                height=36,
                fg_color="#0D9488",
                hover_color="#0F766E",
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                command=on_paste_clipboard_image,
            ).pack(side="left", padx=(0, 6), pady=10)

            ctk.CTkButton(
                file_row,
                text=self.L("🧠 Soruyu Adım Adım Çöz", "🧠 Solve Step-by-Step", "🧠 Schrittweise lösen"),
                height=36,
                fg_color="#2563EB",
                hover_color="#1D4ED8",
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                command=lambda: ctrls.get("solve_step_fn") and ctrls["solve_step_fn"](),
            ).pack(side="left", padx=(0, 8), pady=10)
            ctrls["paste_img_fn"] = on_paste_clipboard_image

        if seg_type not in ("CHAT", "MIC") and file_row is not None:
            src_lbl_txt = self.L("Kaynak:", "Source:", "Quelle:") if seg_type == "EDU" else self.t("src_lang_lbl")
            ctk.CTkLabel(file_row, text=src_lbl_txt, font=ctk.CTkFont(size=12, weight="bold"), text_color=th["card_title"]).pack(side="left", padx=(4, 5))
            ctk.CTkOptionMenu(
                file_row,
                variable=src_var,
                values=[k for k in LANG_MAP.keys() if k not in ("Sadece OCR (Metne Dönüştür)", "OCR Only (Extract Text)")],
                width=95 if seg_type == "EDU" else 165,
                height=34,
                corner_radius=10,
                fg_color=th["canvas_bg"],
                text_color=th["card_title"],
                button_color=th["card_border"],
                button_hover_color=th["card_shadow"],
            ).pack(side="left", padx=(0, 6), pady=10)

        if seg_type == "EDU":
            ctk.CTkLabel(file_row, text=self.L("Hedef:", "Target:", "Ziel:"), font=ctk.CTkFont(size=12, weight="bold"), text_color=th["card_title"]).pack(side="left", padx=(2, 5))
            edu_tgt_var = ctk.StringVar(value=self.user_settings.get("def_lang", "Turkish"))
            ctrls["edu_tgt_var"] = edu_tgt_var
            ctk.CTkOptionMenu(
                file_row,
                variable=edu_tgt_var,
                values=EDU_TARGET_LANGS,
                width=145,
                height=34,
                corner_radius=10,
                fg_color=th["canvas_bg"],
                text_color=th["card_title"],
                button_color=th["card_border"],
                button_hover_color=th["card_shadow"],
            ).pack(side="left", padx=(0, 10), pady=10)

        # EDU Options Row (Optional Terminology Glossary & High-Quality Format-Preserving Settings)
        if seg_type == "EDU":
            edu_box = ctk.CTkFrame(f, fg_color=th["card_bg"], corner_radius=12, border_width=1, border_color=th["card_border"])
            edu_box.pack(fill="x", padx=25, pady=4)

            # Row 1: Optional Glossary File Selector + Quick Inline Terms
            g_row1 = ctk.CTkFrame(edu_box, fg_color="transparent")
            g_row1.pack(fill="x", padx=12, pady=(8, 4))

            ctk.CTkLabel(
                g_row1,
                text=self.L(
                    "📚 Terim Sözlüğü (İsteğe Bağlı):",
                    "📚 Terminology Glossary (Optional):",
                    "📚 Fachglossar (Optional):",
                ),
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                text_color=th["card_title"],
            ).pack(side="left", padx=(0, 6))

            _glossary_prefs_file = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace", "user_glossary_prefs.json")
            _saved_glossary_path = ""
            try:
                if os.path.isfile(_glossary_prefs_file):
                    with open(_glossary_prefs_file, "r", encoding="utf-8") as _gf:
                        _gdata = json.load(_gf)
                    _cand_gp = str(_gdata.get("glossary_path", "")).strip()
                    if _cand_gp and os.path.isfile(_cand_gp):
                        _saved_glossary_path = _cand_gp
            except Exception:
                _saved_glossary_path = ""

            glossary_file_var = ctk.StringVar(value=_saved_glossary_path)
            ctrls["glossary_file_var"] = glossary_file_var

            def _pick_and_save_glossary():
                chosen = filedialog.askopenfilename(
                    initialdir=os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace", "Uploads"),
                    filetypes=SUPPORTED_GLOSSARY_EXTS,
                )
                if chosen and os.path.isfile(chosen):
                    glossary_file_var.set(chosen)
                    try:
                        os.makedirs(os.path.dirname(_glossary_prefs_file), exist_ok=True)
                        with open(_glossary_prefs_file, "w", encoding="utf-8") as _gf:
                            json.dump({"glossary_path": chosen}, _gf, ensure_ascii=False, indent=2)
                    except Exception:
                        pass

            ctk.CTkEntry(
                g_row1,
                textvariable=glossary_file_var,
                state="disabled",
                width=230,
                height=30,
                placeholder_text=self.L("Sözlük seçilmedi (Sözlüksüz çalışır)", "No glossary (Works without glossary)", "Kein Glossar ausgewählt"),
                fg_color=th["canvas_bg"],
                border_color=th["card_border"],
                text_color=th["card_title"],
            ).pack(side="left", padx=(0, 6))

            ctk.CTkButton(
                g_row1,
                text=self.L("📂 Sözlük Yükle (.xlsx/.csv/.txt/.docx)", "📂 Load Glossary", "📂 Glossar laden"),
                height=30,
                width=210,
                corner_radius=10,
                fg_color=fcfg["btn_bg"],
                hover_color=fcfg["sb_btn_hov"],
                text_color=fcfg["btn_fg"],
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                command=_pick_and_save_glossary,
            ).pack(side="left", padx=(0, 4))

            ctk.CTkButton(
                g_row1,
                text=self.L("✖ Temizle", "✖ Clear", "✖ Löschen"),
                height=30,
                width=70,
                corner_radius=10,
                fg_color=th["canvas_bg"],
                hover_color=th["card_shadow"],
                text_color=th["card_title"],
                border_width=1,
                border_color=th["card_border"],
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                command=lambda: glossary_file_var.set(""),
            ).pack(side="left", padx=(0, 12))

            ctk.CTkLabel(
                g_row1,
                text=self.L("Hızlı Terim:", "Quick Terms:", "Schnellbegriffe:"),
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                text_color=th["card_title"],
            ).pack(side="left", padx=(0, 4))

            glossary_inline_entry = ctk.CTkEntry(
                g_row1,
                height=30,
                placeholder_text=self.L(
                    "Örn: Kaufvertrag = Satış Sözleşmesi, Kündigung = Fesih",
                    "e.g. Kaufvertrag = Sales Contract, Kündigung = Termination",
                    "z.B. Kaufvertrag = Satış Sözleşmesi",
                ),
                fg_color=th["canvas_bg"],
                border_color=th["card_border"],
                text_color=th["card_title"],
            )
            glossary_inline_entry.pack(side="left", fill="x", expand=True)
            ctrls["glossary_inline_entry"] = glossary_inline_entry

            # Row 2: High-Quality AI Redaction Checkbox + Format Preservation Guarantee Badge
            g_row2 = ctk.CTkFrame(edu_box, fg_color="transparent")
            g_row2.pack(fill="x", padx=12, pady=(2, 8))

            edu_hq_var = ctk.BooleanVar(value=True)
            ctrls["edu_hq_var"] = edu_hq_var
            ctk.CTkCheckBox(
                g_row2,
                text=self.L(
                    "✨ Maksimum Çeviri Kalitesi",
                    "✨ Maximum Translation Quality",
                    "✨ Maximale Übersetzungsqualität",
                ),
                variable=edu_hq_var,
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                text_color=th["card_title"],
                fg_color=fcfg["btn_bg"],
                hover_color=fcfg["sb_btn_hov"],
                border_color=th["card_border"],
            ).pack(side="left", padx=(0, 16))

            edu_edit_var = ctk.BooleanVar(value=True)
            ctrls["edu_edit_var"] = edu_edit_var
            ctk.CTkCheckBox(
                g_row2,
                text=self.L(
                    "✏️ Nihai Belge Oluşturulmadan Önce Düzenleme / Kontrol Ekranı Aç",
                    "✏️ Open Review & Edit Screen Before Finalizing Document",
                    "✏️ Vor dem Speichern Bearbeitungsfenster öffnen",
                ),
                variable=edu_edit_var,
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                text_color=th["card_title"],
                fg_color=fcfg["btn_bg"],
                hover_color=fcfg["sb_btn_hov"],
                border_color=th["card_border"],
            ).pack(side="left")

            ctk.CTkLabel(
                g_row2,
                text=self.L(
                    "✔ Giriş Formatı = Çıkış Formatı (.docx➔.docx · .pptx➔.pptx · .xlsx➔.xlsx)",
                    "✔ Input Format = Output Format (.docx➔.docx · .pptx➔.pptx · .xlsx➔.xlsx)",
                    "✔ Eingabeformat = Ausgabeformat (.docx➔.docx · .pptx➔.pptx · .xlsx➔.xlsx)",
                ),
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                text_color=th["card_desc"],
            ).pack(side="right", padx=6)

        # GLOBE Options Row (Single Target Language Dropdown + MP4 Burn toggle)
        if seg_type == "GLOBE":
            globe_box = ctk.CTkFrame(f, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E2E8F0")
            globe_box.pack(fill="x", padx=25, pady=4)

            g_top = ctk.CTkFrame(globe_box, fg_color="transparent")
            g_top.pack(fill="x", padx=12, pady=8)
            ctk.CTkLabel(g_top, text=self.t("globe_multi_lbl"), font=ctk.CTkFont(size=12, weight="bold"), text_color="#065F46").pack(side="left", padx=(0, 8))

            globe_tgt_var = ctk.StringVar(value=self.user_settings.get("def_lang", "Turkish"))
            ctrls["globe_tgt_var"] = globe_tgt_var
            ctk.CTkOptionMenu(
                g_top,
                variable=globe_tgt_var,
                values=TARGET_LANGS,
                width=180,
                height=34,
                fg_color="#D1FAE5",
                text_color="#065F46",
                button_color="#6EE7B7",
                button_hover_color="#34D399",
            ).pack(side="left", padx=(0, 12))

            burn_mp4_var = ctk.BooleanVar(value=True)
            ctrls["burn_mp4_var"] = burn_mp4_var
            ctk.CTkCheckBox(g_top, text=self.t("globe_burn_mp4"), variable=burn_mp4_var, font=ctk.CTkFont(size=12, weight="bold"), text_color="#1E293B").pack(side="right", padx=10)

        # FIELD Metadata Form (Date, Location, Participant Code, Consent, Context, Model, Pauses, Translation)
        if seg_type == "FIELD":
            field_box = ctk.CTkFrame(field_trans_view, fg_color=th["card_bg"], corner_radius=12, border_width=1, border_color=th["card_border"])
            field_box.pack(fill="x", padx=25, pady=4)

            r1 = ctk.CTkFrame(field_box, fg_color="transparent")
            r1.pack(fill="x", padx=12, pady=(8, 4))

            ctk.CTkLabel(r1, text=self.t("field_date"), font=ctk.CTkFont(size=12, weight="bold"), text_color=th["card_title"]).pack(side="left", padx=(0, 4))
            f_date = ctk.CTkEntry(r1, width=95, height=28, fg_color=th["canvas_bg"], border_color=th["card_border"], text_color=th["card_title"])
            f_date.insert(0, datetime.date.today().strftime("%Y-%m-%d"))
            f_date.pack(side="left", padx=(0, 10))

            ctk.CTkLabel(r1, text=self.t("field_loc"), font=ctk.CTkFont(size=12, weight="bold"), text_color=th["card_title"]).pack(side="left", padx=(0, 4))
            f_loc = ctk.CTkEntry(r1, width=115, height=28, placeholder_text=self.L("İstanbul / Saha", "City / Field Site", "Ort / Feld"), fg_color=th["canvas_bg"], border_color=th["card_border"], text_color=th["card_title"])
            f_loc.pack(side="left", padx=(0, 10))

            ctk.CTkLabel(r1, text=self.t("field_pcode"), font=ctk.CTkFont(size=12, weight="bold"), text_color=th["card_title"]).pack(side="left", padx=(0, 4))
            f_pcode = ctk.CTkEntry(r1, width=65, height=28, fg_color=th["canvas_bg"], border_color=th["card_border"], text_color=th["card_title"])
            f_pcode.insert(0, "K01")
            f_pcode.pack(side="left", padx=(0, 10))

            ctk.CTkLabel(r1, text=self.t("field_interviewer"), font=ctk.CTkFont(size=12, weight="bold"), text_color=th["card_title"]).pack(side="left", padx=(0, 4))
            f_inter = ctk.CTkEntry(r1, width=95, height=28, fg_color=th["canvas_bg"], border_color=th["card_border"], text_color=th["card_title"])
            f_inter.insert(0, self.L("Görüşmeci", "Interviewer", "Interviewer"))
            f_inter.pack(side="left", padx=(0, 10))

            ctk.CTkLabel(r1, text=self.t("field_spk_count"), font=ctk.CTkFont(size=12, weight="bold"), text_color=th["card_title"]).pack(side="left", padx=(0, 4))
            f_spks = ctk.CTkOptionMenu(r1, values=["2", "3", "4", "5", "6"], width=60, height=28, fg_color=th["canvas_bg"], text_color=th["card_title"], button_color=th["card_border"], button_hover_color=th["card_shadow"])
            f_spks.set("2")
            f_spks.pack(side="left", padx=(0, 10))

            ctk.CTkLabel(r1, text=self.L("Etik Onam:", "Consent:", "Einwilligung:"), font=ctk.CTkFont(size=12, weight="bold"), text_color=th["card_title"]).pack(side="left", padx=(0, 4))
            f_consent = ctk.CTkOptionMenu(
                r1,
                values=[
                    self.L("Onam Alındı", "Consent Obtained", "Einwilligung erteilt"),
                    self.L("Sözlü Onam", "Verbal Consent", "Mündliche Einwilligung"),
                    self.L("Bekliyor", "Pending", "Ausstehend"),
                ],
                width=125,
                height=28,
                fg_color=th["canvas_bg"],
                text_color=th["card_title"],
                button_color=th["card_border"],
                button_hover_color=th["card_shadow"],
            )
            f_consent.pack(side="left")

            # Row 2: Context, Model, Pauses, Translation (Participant Profiles are managed in Studio Tab 4)
            r2 = ctk.CTkFrame(field_box, fg_color="transparent")
            r2.pack(fill="x", padx=12, pady=(2, 4))
            ctk.CTkLabel(r2, text=self.t("field_ctx"), font=ctk.CTkFont(size=12, weight="bold"), text_color=th["card_title"]).pack(side="left", padx=(0, 6))
            f_ctx = ctk.CTkEntry(r2, width=240, height=28, placeholder_text=self.L("Görüşme ortamı, gözlemler...", "Interview setting, observations...", "Interview-Umgebung, Notizen..."), fg_color=th["canvas_bg"], border_color=th["card_border"], text_color=th["card_title"])
            f_ctx.pack(side="left", padx=(0, 10))

            ctk.CTkLabel(r2, text=self.L("Model:", "Model:", "Modell:"), font=ctk.CTkFont(size=12, weight="bold"), text_color=th["card_title"]).pack(side="left", padx=(0, 4))
            _m_accurate = self.L("Hassas (large-v3-turbo)", "Accurate (large-v3-turbo)", "Präzise (large-v3-turbo)")
            _m_fast = self.L("Hızlı (medium)", "Fast (medium)", "Schnell (medium)")
            f_model = ctk.CTkOptionMenu(
                r2,
                values=[_m_accurate, _m_fast],
                width=185,
                height=28,
                fg_color=th["canvas_bg"],
                text_color=th["card_title"],
                button_color=th["card_border"],
                button_hover_color=th["card_shadow"],
            )
            f_model.set(_m_accurate)
            f_model.pack(side="left", padx=(0, 10))

            f_pause_chk = ctk.BooleanVar(value=False)
            ctk.CTkCheckBox(r2, text=self.L("Duraksama (.)", "Pauses (.)", "Pausen (.)"), variable=f_pause_chk, font=ctk.CTkFont(size=12, weight="bold"), text_color=th["card_title"], fg_color=fcfg["btn_bg"], hover_color=fcfg["sb_btn_hov"], border_color=th["card_border"]).pack(side="left", padx=(0, 10))

            f_tr_chk = ctk.BooleanVar(value=False)
            f_tr_tgt = ctk.StringVar(value="English")
            ctk.CTkCheckBox(r2, text=self.t("field_trans_chk"), variable=f_tr_chk, font=ctk.CTkFont(size=12, weight="bold"), text_color=th["card_title"], fg_color=fcfg["btn_bg"], hover_color=fcfg["sb_btn_hov"], border_color=th["card_border"]).pack(side="left", padx=(4, 6))
            ctk.CTkOptionMenu(r2, variable=f_tr_tgt, values=TARGET_LANGS, width=115, height=28, fg_color=th["canvas_bg"], text_color=th["card_title"], button_color=th["card_border"], button_hover_color=th["card_shadow"]).pack(side="left")

            r3 = ctk.CTkFrame(field_box, fg_color="transparent")
            r3.pack(fill="x", padx=12, pady=(0, 8))
            f_auto_next_chk = ctk.BooleanVar(value=True)
            ctk.CTkCheckBox(
                r3,
                text=self.L(
                    "Kuyrukta Sıradaki Dosyaya Otomatik Geç (Kapalıysa her dosya sonunda onay ister)",
                    "Auto-Advance to Next Queued File (Uncheck to confirm manually after each file)",
                    "Automatisch zur nächsten Datei (Deaktivieren für manuelle Bestätigung)",
                ),
                variable=f_auto_next_chk,
                font=ctk.CTkFont(size=12, weight="bold"),
                text_color=th["card_title"],
                fg_color=fcfg["btn_bg"],
                hover_color=fcfg["sb_btn_hov"],
                border_color=th["card_border"],
            ).pack(side="left", padx=(0, 6))

            ctrls.update({
                "f_date": f_date,
                "f_loc": f_loc,
                "f_pcode": f_pcode,
                "f_inter": f_inter,
                "f_spks": f_spks,
                "f_consent": f_consent,
                "f_ctx": f_ctx,
                "f_model": f_model,
                "f_pause_chk": f_pause_chk,
                "f_tr_chk": f_tr_chk,
                "f_tr_tgt": f_tr_tgt,
                "f_auto_next_chk": f_auto_next_chk,
            })

        # Bottom Controls Container (packed at bottom FIRST so it is always visible on any screen size)
        bottom_area = ctk.CTkFrame(field_trans_view, fg_color="transparent")
        bottom_area.pack(side="bottom", fill="x", padx=25, pady=(0, 14))

        # Live AI Thinking / Processing Status Banner (hidden when idle)
        status_banner = ctk.CTkFrame(bottom_area, fg_color="#EFF6FF", border_width=1, border_color="#93C5FD", corner_radius=10)
        status_lbl = ctk.CTkLabel(
            status_banner,
            text=self.t("busy_thinking"),
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color="#1D4ED8",
        )
        status_lbl.pack(side="left", padx=14, pady=6)
        banner_stop_btn = ctk.CTkButton(
            status_banner,
            text=self.L("⏹ Durdur", "⏹ Stop", "⏹ Stopp"),
            width=90,
            height=26,
            corner_radius=6,
            fg_color="#DC2626",
            hover_color="#B91C1C",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=lambda pid=page_id: self.stop_pipeline(pid),
        )
        banner_stop_btn.pack(side="right", padx=(4, 12), pady=6)
        status_pbar = ctk.CTkProgressBar(status_banner, mode="indeterminate", width=180, height=10, progress_color="#2563EB")
        status_pbar.pack(side="right", padx=10, pady=8)

        ctrls["status_banner"] = status_banner
        ctrls["status_lbl"] = status_lbl
        ctrls["status_pbar"] = status_pbar

        # Main Log & Output Box (wrap="word" enforced!)
        logbox = ctk.CTkTextbox(
            field_trans_view,
            height=220,
            wrap="word",
            fg_color=th["card_bg"],
            text_color=th["card_title"],
            border_width=1,
            border_color=th["card_border"],
            corner_radius=12,
            font=ctk.CTkFont(family="Segoe UI", size=13),
        )
        logbox.pack(fill="both", expand=True, padx=25, pady=8)
        self.log_boxes[page_id] = logbox

        if seg_type == "CHAT":
            if not hasattr(self, "video_context"):
                self.video_context = ""
            if not hasattr(self, "chat_history"):
                self.chat_history = []
            chat_row = ctk.CTkFrame(bottom_area, fg_color="transparent")
            chat_row.pack(fill="x", pady=(4, 8))

            chat_entry = ctk.CTkEntry(
                chat_row,
                placeholder_text=self.t("chat_placeholder"),
                height=44,
                fg_color="#1F2937",
                text_color="white",
                font=ctk.CTkFont(size=14),
            )
            chat_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))

            send_btn = ctk.CTkButton(
                chat_row,
                text=self.t("chat_send"),
                height=44,
                width=110,
                fg_color="#4C1D95",
                hover_color="#5B21B6",
                font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            )
            send_btn.pack(side="left")

            def _send_question_to_chat(user_q, show_user_msg=True):
                if not user_q:
                    return
                if not self.license_mgr.is_module_unlocked(page_id):
                    self.open_package_upgrade_modal(locked_pid=page_id)
                    return
                if self.license_mgr.session.get("plan") == "trial":
                    rem = self.license_mgr.consume_trial_credit()
                    self.after(0, self.refresh_license_ui)
                    self.after(0, lambda r=rem: self._log(logbox, self.L(
                        f"⏳ [Ücretsiz Deneme Sürümü — Kalan İşlem Hakkınız: {r}/5]",
                        f"⏳ [Free Trial Version — Remaining Credits: {r}/5]",
                        f"⏳ [Kostenlose Testversion — Verbleibende Vorgänge: {r}/5]",
                    )))
                you_lbl = self.L("Siz", "You", "Sie")
                if show_user_msg:
                    self.after(0, lambda: self._log(logbox, f"\n{you_lbl}: {user_q}"))
                else:
                    self.after(0, lambda: self._log(logbox, ""))
                self.after(0, lambda: self._log(logbox, self.t("busy_thinking")))

                def process_chat():
                    self.after(0, lambda: send_btn.configure(state="disabled", text=self.t("btn_wait_short")))
                    self._start_busy_indicator(page_id, self.t("busy_chat"))
                    try:
                        active_lang = resolve_response_language(
                            self.ui_lang,
                            user_q if show_user_msg else "",
                            getattr(self, "video_context", ""),
                        )
                        if active_lang == "en":
                            prompt = (
                                "You are an experienced, patient, warm, and professional private tutor.\n"
                                "CRITICAL LANGUAGE RULE: You MUST respond 100% in ENGLISH. Never respond in Turkish!\n"
                                "Your goal is not just to state the right option, but to teach your student the underlying concept, practical rule, and common exam traps.\n"
                                "NEVER use raw LaTeX (\\( \\), \\[ \\], \\frac, ^{ }, $x$) or raw Markdown (** or #)! Write clean, readable math like '2¹² / 2³ = 2⁹' or 'R(x) = 2x + 3'.\n\n"
                                "ALWAYS STRUCTURE YOUR EXPLANATION WITH THESE 5 SECTIONS:\n"
                                "🎯 1. Understanding the Question (What Is Being Asked?)\n"
                                "💡 2. Teacher's Note (Key Rule & Practical Method)\n"
                                "✍️ 3. Step-by-Step Solution (Let's Solve It Together)\n"
                                "⚠️ 4. Watch Out for Distractor Options (Why Not the Others?)\n"
                                "✅ 5. Final Correct Answer:\n"
                                "CORRECT ANSWER: [Letter]) [Value]"
                            )
                        elif active_lang == "de":
                            prompt = (
                                "Du bist ein sehr erfahrener, geduldiger, herzlicher und professioneller Nachhilfelehrer.\n"
                                "WICHTIGE SPRACHREGEL: Antworte zu 100% auf DEUTSCH. Antworte niemals auf Türkisch!\n"
                                "Dein Ziel ist es, dem Schüler die Logik, die praktische Regel und typische Prüfungsfallen verständlich beizubringen.\n"
                                "Verwende NIEMALS LaTeX-Code (\\( \\), \\[ \\], \\frac, ^{ }, $x$) oder Markdown (** oder #)!\n\n"
                                "VERWENDE IMMER DIESE 5 ABSCHNITTE:\n"
                                "🎯 1. Die Aufgabe verstehen (Was wird gefragt?)\n"
                                "💡 2. Lehrer-Tipp (Wichtige Regel & Praktische Methode)\n"
                                "✍️ 3. Schritt-für-Schritt-Lösung (Gemeinsam lösen)\n"
                                "⚠️ 4. Achtung vor Fallen in den Antwortmöglichkeiten\n"
                                "✅ 5. Endgültige richtige Antwort:\n"
                                "RICHTIGE ANTWORT: [Buchstabe]) [Wert]"
                            )
                        else:
                            prompt = (
                                "Sen öğrencisine özel ders veren çok deneyimli, sabırlı, sıcak kanlı ve profesyonel bir öğretmensin.\n"
                                "Amacın sadece doğru şıkkı söylemek değil; karşındaki öğrencinin konunun mantığını, kuralını ve sınav tuzaklarını tam olarak öğrenmesini sağlamaktır.\n\n"
                                "ÖĞRETMEN ANLATIM KURALLARI (BU KURALLARA HARFİYEN UY):\n"
                                "1. ÜSLUP VE YAZIM:\n"
                                "   - Öğrencinle konuşur gibi anlaşılır, motive edici ve akıcı bir öğretmen dili kullan.\n"
                                "   - ASLA \\( \\), \\[ \\], \\frac{...}{...}, ^{...} veya $x$ gibi LaTeX kodları veya ham Markdown (** veya #) kullanma!\n"
                                "2. ÇÖZÜM ŞABLONU (HER ZAMAN BU 5 BAŞLIKLA ANLAT):\n"
                                "   🎯 1. Soruyu Anlayalım (Bizden Ne İsteniyor?)\n"
                                "   💡 2. Öğretmen Notu (Bilmemiz Gereken Kural & Pratik Yöntem)\n"
                                "   ✍️ 3. Adım Adım Çözüm (Beraber Çözelim)\n"
                                "   ⚠️ 4. Çeldirici Şıklara Dikkat (Neden Diğer Şıklar Değil?)\n"
                                "   ✅ 5. Kesin Doğru Cevap:\n"
                                "   DOĞRU CEVAP: [Şık]) [Değer]"
                            )

                        # First check if our 100% deterministic offline math/logic teacher engine solves the question directly
                        target_q_src = self.video_context[:12000] if getattr(self, "video_context", "") else user_q
                        try:
                            exact_teacher_ans = solve_question_with_teacher_engine_offline(target_q_src, lang=active_lang)
                        except Exception:
                            exact_teacher_ans = None
                        if exact_teacher_ans:
                            ans = exact_teacher_ans
                        else:
                            if getattr(self, "video_context", ""):
                                structured_doc = analyze_question_structure_offline(self.video_context[:12000], lang=active_lang)
                                if active_lang == "en":
                                    context_query = (
                                        f"{structured_doc}\n\n"
                                        f"[STUDENT'S QUESTION / REQUEST]:\n{user_q}\n\n"
                                        f"(IMPORTANT: Explain strictly in ENGLISH like a warm, professional private tutor. Do not use LaTeX.)"
                                    )
                                elif active_lang == "de":
                                    context_query = (
                                        f"{structured_doc}\n\n"
                                        f"[FRAGE DES SCHÜLERS]:\n{user_q}\n\n"
                                        f"(WICHTIG: Erkläre ausschließlich auf DEUTSCH wie ein professioneller Nachhilfelehrer. Verwende kein LaTeX.)"
                                    )
                                else:
                                    context_query = (
                                        f"{structured_doc}\n\n"
                                        f"[ÖĞRENCİNİN SORUSU / İSTEĞİ]:\n{user_q}\n\n"
                                        f"(ÖNEMLİ: Karşındaki öğrenciye profesyonel bir öğretmen gibi sıcak, anlaşılır ve öğretici bir dille Türkçe anlat. LaTeX kodu kullanma.)"
                                    )
                            else:
                                context_query = analyze_question_structure_offline(user_q, lang=active_lang)

                            hist = list(getattr(self, "chat_history", []))[-4:] if show_user_msg else []
                            raw_ans = self._run_llm(prompt, context_query, max_tokens=1100, temperature=0.15, history_messages=hist)
                            ans = clean_markdown_text(raw_ans)
                            if getattr(self, "video_context", ""):
                                ans = verify_and_fix_answer_option(self.video_context, ans, lang=active_lang)
                            else:
                                ans = verify_and_fix_answer_option(user_q, ans, lang=active_lang)

                        self.chat_history.append({"role": "user", "content": user_q})
                        self.chat_history.append({"role": "assistant", "content": ans})
                        self.after(0, lambda: self._log(logbox, f"ILBER AI:\n{ans}\n"))
                    except Exception as e:
                        err_msg = f"❌ Hata: {e}"
                        self.after(0, lambda m=err_msg: self._log(logbox, m))
                    finally:
                        self._stop_busy_indicator(page_id)
                        self.after(0, lambda: send_btn.configure(state="normal", text=self.t("chat_send")))

                threading.Thread(target=process_chat, daemon=True).start()

            def on_global_chat_send(*args):
                user_q = chat_entry.get().strip()
                if not user_q:
                    return
                chat_entry.delete(0, "end")
                _send_question_to_chat(user_q, show_user_msg=True)

            def on_solve_step_by_step():
                if not getattr(self, "video_context", "").strip():
                    self._log(logbox, self.L(
                        "⚠️ Henüz hafızaya alınmış bir soru veya belge yok. Lütfen önce '📸 Ekranı Kırp & Sor', '📋 Panodan Yapıştır' veya '📂 Dosya Seç' ile bir soru yükleyin.",
                        "⚠️ No question or document in memory yet. Please take a screenshot, paste an image, or select a file first.",
                        "⚠️ Noch keine Frage oder kein Dokument im Speicher. Bitte zuerst Screenshot aufnehmen oder Datei auswählen."
                    ))
                    return
                q_txt = self.L(
                    "Bu soruyu bir öğrenciye özel ders veren profesyonel bir öğretmen gibi adım adım, mantığını ve pratik kuralını öğreterek çöz.",
                    "Explain and solve this question step by step like a professional teacher tutoring a student, teaching the logic and practical rules.",
                    "Erklären und lösen Sie diese Frage Schritt für Schritt wie ein professioneller Lehrer im Einzelunterricht."
                )
                _send_question_to_chat(q_txt, show_user_msg=False)

            ctrls["solve_step_fn"] = on_solve_step_by_step
            send_btn.configure(command=on_global_chat_send)
            chat_entry.bind("<Return>", on_global_chat_send)

            action_row = ctk.CTkFrame(bottom_area, fg_color="transparent")
            action_row.pack(pady=(0, 2))
            start_btn = ctk.CTkButton(
                action_row,
                text=self.t("chat_memorize"),
                height=42,
                fg_color="#10B981",
                hover_color="#059669",
                font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
                command=lambda: self.start_pipeline(page_id, file_var.get(), src_var.get(), "Turkish", start_btn),
            )
            start_btn.pack(side="left", padx=(0, 10))
            stop_btn = ctk.CTkButton(
                action_row,
                text=self.L("⏹ İşlemi Durdur", "⏹ Stop Process", "⏹ Prozess stoppen"),
                height=42,
                width=155,
                state="disabled",
                fg_color="#94A3B8",
                hover_color="#B91C1C",
                text_color_disabled="#F1F5F9",
                font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
                command=lambda pid=page_id: self.stop_pipeline(pid),
            )
            stop_btn.pack(side="left")
            ctrls["start_btn"] = start_btn
            ctrls["stop_btn"] = stop_btn
            ctrls["action_row"] = action_row
        else:
            action_row = ctk.CTkFrame(bottom_area, fg_color="transparent")
            action_row.pack(pady=(4, 2))
            start_btn = ctk.CTkButton(
                action_row,
                text=self.t("btn_start_proc"),
                height=44,
                width=210,
                corner_radius=12,
                fg_color=fcfg["btn_bg"],
                hover_color=fcfg["sb_btn_hov"],
                text_color=fcfg["btn_fg"],
                font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
                command=lambda: self.start_pipeline(page_id, file_var.get(), src_var.get(), "Turkish", start_btn),
            )
            start_btn.pack(side="left", padx=(0, 12))
            stop_btn = ctk.CTkButton(
                action_row,
                text=self.L("⏹ İşlemi Durdur", "⏹ Stop Process", "⏹ Prozess stoppen"),
                height=44,
                width=170,
                corner_radius=12,
                state="disabled",
                fg_color=th["card_shadow"],
                hover_color="#B91C1C",
                text_color_disabled=th["card_desc"],
                font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
                command=lambda pid=page_id: self.stop_pipeline(pid),
            )
            stop_btn.pack(side="left")
            ctrls["start_btn"] = start_btn
            ctrls["stop_btn"] = stop_btn
            ctrls["action_row"] = action_row

    def _apply_theme_to_tree(self, root_w):
        """Recursively harmonize My Projects, History, and Settings widgets with the active theme."""
        tname = getattr(self, "active_theme_name", "1 · Executive Slate")
        th = self._get_theme_defs().get(tname, {})
        fcfg = self._get_frosted_cfg(tname)
        is_dark = (tname == "5 · Royal Gold LEX")
        c_bg = th.get("canvas_bg", "#0F1015")
        card_bg = th.get("card_bg", "#181A22")
        card_bd = th.get("card_border", "#2A2E3B")
        card_sh = th.get("card_shadow", "#1E212B")
        title_fg = th.get("card_title", "#F8FAFC")
        desc_fg = th.get("card_desc", "#94A3B8")
        btn_bg = fcfg.get("btn_bg", "#4F46E5")
        btn_hov = fcfg.get("sb_btn_hov", "#4338CA")
        btn_fg = fcfg.get("btn_fg", "#FFFFFF")

        light_cards = {"#FFFFFF", "#FFF"}
        light_surf = {"#F8FAFC", "#F1F5F9", "#F9FAFB", "#EEF2FF", "#EFF6FF", "#F5F3FF", "#ECFDF5", "#FFFBEB", "#FEF3C7", "#E2E8F0", "#DBEAFE"}
        light_bds = {"#E2E8F0", "#CBD5E1", "#E5E7EB", "#F1F5F9", "#BFDBFE", "#C7D2FE"}
        dark_txt = {"#0F172A", "#1E293B", "#334155", "#111827", "#1E3A8A", "#1D4ED8", "#3730A3", "#5B21B6"}
        muted_txt = {"#475569", "#64748B", "#6B7280", "#94A3B8"}
        accent_btns = {"#06B6D4", "#0891B2", "#00BCD4", "#2563EB", "#4F46E5", "#7C3AED", "#0F766E"}

        def _u(v):
            return str(v).upper() if isinstance(v, str) else ""

        stack = [root_w]
        while stack:
            w = stack.pop()
            try:
                stack.extend(w.winfo_children())
            except Exception:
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
                    target_c = card_bg if fgu in light_cards else c_bg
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
                    if _u(w.cget("border_color")) in light_bds:
                        w.configure(border_color=card_bd)
                except Exception:
                    pass
            elif isinstance(w, ctk.CTkFrame):
                if fgu in light_cards:
                    w.configure(fg_color=card_bg)
                elif fgu in light_surf:
                    w.configure(fg_color=c_bg)
                try:
                    if _u(w.cget("border_color")) in light_bds:
                        w.configure(border_color=card_bd)
                except Exception:
                    pass
            elif isinstance(w, ctk.CTkLabel):
                try:
                    tc = _u(w.cget("text_color"))
                    if tc in ("#2563EB", "#1D4ED8"):
                        w.configure(text_color=btn_bg)
                    elif tc in dark_txt or tc in ("BLACK", "#000000"):
                        w.configure(text_color=title_fg)
                    elif tc in muted_txt:
                        w.configure(text_color=desc_fg)
                except Exception:
                    pass
                if is_dark and (fgu in light_cards or fgu in light_surf):
                    try:
                        w.configure(fg_color=card_bg)
                    except Exception:
                        pass
            elif isinstance(w, (ctk.CTkEntry, ctk.CTkOptionMenu, ctk.CTkComboBox)):
                if fgu in light_cards or fgu in light_surf:
                    try:
                        w.configure(fg_color=c_bg if is_dark else card_bg)
                    except Exception:
                        pass
                try:
                    w.configure(text_color=title_fg)
                except Exception:
                    pass
                try:
                    if _u(w.cget("border_color")) in light_bds:
                        w.configure(border_color=card_bd)
                except Exception:
                    pass
                try:
                    w.configure(button_color=card_bd, button_hover_color=card_sh)
                except Exception:
                    pass
            elif isinstance(w, ctk.CTkButton):
                if fgu in accent_btns:
                    try:
                        w.configure(fg_color=btn_bg, hover_color=btn_hov, text_color=btn_fg)
                    except Exception:
                        pass
                elif fgu in ("#EFF6FF", "#DBEAFE"):
                    try:
                        w.configure(fg_color=fcfg.get("dock_bg", card_sh), hover_color=card_bd, text_color=title_fg)
                    except Exception:
                        pass
                elif is_dark and (fgu in light_cards or fgu in light_surf):
                    try:
                        w.configure(fg_color=card_bg, hover_color=card_sh, text_color=title_fg, border_width=1, border_color=card_bd)
                    except Exception:
                        pass

    def show_page(self, name):
        if name in ("tool_ses_kaydet", "tool_ai_ozet", "tool_video_cevir", "tool_ai_rapor"):
            if not self.license_mgr.is_module_unlocked(name):
                self.open_package_upgrade_modal(locked_pid=name)
                return
        self.current_page = name
        for p in self.pages.values():
            p.pack_forget()
        if getattr(self, "_bg_label", None) is not None:
            if name == "home":
                self.pages[name].pack(fill="both", expand=True, padx=0, pady=0)
            else:
                self._bg_label.lift()
                self.pages[name].pack(fill="both", expand=True, padx=28, pady=24)
            getattr(self.pages[name], "_parent_frame", self.pages[name]).lift()
        else:
            self.pages[name].pack(fill="both", expand=True)
        th = self._get_theme_defs().get(getattr(self, "active_theme_name", "1 · Executive Slate"), {})
        act_col = th.get("sidebar_active", "#252D41")
        for pid, b in self.nav_btns.items():
            b.configure(fg_color=act_col if pid == name else "transparent")
        if name == "home":
            self._build_home()
        elif name == "files":
            self._build_files()
            self._apply_theme_to_tree(self.pages["files"])
        elif name == "history":
            self._build_history()
            self._apply_theme_to_tree(self.pages["history"])
        elif name == "settings":
            self._build_settings()
            self._apply_theme_to_tree(self.pages["settings"])

    def ask_user_edit_text(self, text_content, title_text=None):
        editor = ctk.CTkToplevel(self)
        editor.title(title_text if title_text else self.t("pop_edit_title"))
        editor.geometry("880x660")
        editor.attributes("-topmost", True)
        editor.protocol("WM_DELETE_WINDOW", lambda: on_save())

        ctk.CTkLabel(editor, text=self.t("pop_edit_msg"), font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold")).pack(pady=(12, 6), padx=20, anchor="w")

        textbox = ctk.CTkTextbox(editor, width=840, height=520, wrap="word", font=ctk.CTkFont(family="Segoe UI", size=13))
        textbox.pack(pady=6, padx=20, fill="both", expand=True)
        textbox.insert("1.0", clean_markdown_text(text_content))

        def on_save():
            self.edited_text = clean_markdown_text(textbox.get("1.0", "end-1c"))
            editor.destroy()
            if hasattr(self, "user_edit_done"):
                self.user_edit_done.set()

        ctk.CTkButton(editor, text=self.t("pop_save"), fg_color="#10B981", hover_color="#059669", height=44, font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"), command=on_save).pack(fill="x", padx=20, pady=12)

    def open_interactive_segment_editor_sync(self, segments, media_path, title_text, desc_text, btn_text=None):
        """Open InteractiveSegmentEditor on main UI thread and block worker thread until user saves."""
        done_event = threading.Event()
        result_holder = [segments]

        def _launch():
            def _on_done(edited_segs):
                result_holder[0] = edited_segs
                done_event.set()

            InteractiveSegmentEditor(
                self,
                segments=segments,
                media_path=media_path,
                ui_lang=self.ui_lang,
                title_text=title_text,
                desc_text=desc_text,
                btn_text=btn_text or self.t("pop_save"),
                on_complete=_on_done,
            )

        self.after(0, _launch)
        done_event.wait()
        return result_holder[0]

    def open_doc_translation_editor_sync(self, source_texts, translated_texts, doc_name=""):
        """Open DocumentTranslationEditor on main UI thread and block worker thread until user approves/saves."""
        import importlib
        import ilber_ui_dialogs as _iud
        importlib.reload(_iud)
        done_event = threading.Event()
        result_holder = [list(translated_texts)]

        def _launch():
            def _on_done(edited_list):
                result_holder[0] = edited_list
                done_event.set()

            _iud.DocumentTranslationEditor(
                self,
                source_texts=source_texts,
                translated_texts=translated_texts,
                doc_name=doc_name,
                ui_lang=self.ui_lang,
                on_complete=_on_done,
            )

        self.after(0, _launch)
        done_event.wait()
        return result_holder[0]

    def open_field_studio_sync(self, segments, suggestions, anon_candidates, media_path, default_p_code, default_interviewer):
        """Open FieldResearchStudio on main UI thread and block worker thread until researcher saves."""
        done_event = threading.Event()
        result_holder = [segments, suggestions, anon_candidates]

        def _launch():
            def _on_done(ed_segs, ed_suggs, ed_anons):
                result_holder[0] = ed_segs
                result_holder[1] = ed_suggs
                result_holder[2] = ed_anons
                done_event.set()

            FieldResearchStudio(
                self,
                segments=segments,
                suggestions=suggestions,
                anon_candidates=anon_candidates,
                media_path=media_path,
                ui_lang=self.ui_lang,
                default_p_code=default_p_code,
                default_interviewer=default_interviewer,
                on_complete=_on_done,
            )

        self.after(0, _launch)
        done_event.wait()
        return result_holder[0], result_holder[1], result_holder[2]

    def _configure_rich_log_tags(self, tb):
        if getattr(tb, "_rich_tags_ready", False):
            return
        try:
            tb.configure(padx=18, pady=14, spacing1=2, spacing2=3, spacing3=3)
            tb.tag_config("sec_1", font=("Segoe UI", 13, "bold"), foreground="#1E40AF", background="#DBEAFE", spacing1=12, spacing3=6, lmargin1=8, lmargin2=8)
            tb.tag_config("sec_2", font=("Segoe UI", 13, "bold"), foreground="#92400E", background="#FEF3C7", spacing1=12, spacing3=6, lmargin1=8, lmargin2=8)
            tb.tag_config("sec_3", font=("Segoe UI", 13, "bold"), foreground="#3730A3", background="#E0E7FF", spacing1=12, spacing3=6, lmargin1=8, lmargin2=8)
            tb.tag_config("sec_4", font=("Segoe UI", 13, "bold"), foreground="#9A3412", background="#FFEDD5", spacing1=12, spacing3=6, lmargin1=8, lmargin2=8)
            tb.tag_config("sec_5", font=("Segoe UI", 13, "bold"), foreground="#065F46", background="#D1FAE5", spacing1=12, spacing3=6, lmargin1=8, lmargin2=8)
            tb.tag_config("ans_banner", font=("Segoe UI", 15, "bold"), foreground="#065F46", background="#A7F3D0", spacing1=6, spacing3=12, lmargin1=12, lmargin2=12)
            tb.tag_config("step_title", font=("Segoe UI", 12, "bold"), foreground="#0F172A", spacing1=8, spacing3=3, lmargin1=12, lmargin2=20)
            tb.tag_config("math_line", font=("Segoe UI Semibold", 12), foreground="#1D4ED8", background="#F1F5F9", spacing1=2, spacing3=2, lmargin1=26, lmargin2=26)
            tb.tag_config("rule_bullet", font=("Segoe UI", 12), foreground="#334155", spacing1=3, spacing3=3, lmargin1=14, lmargin2=24)
            tb.tag_config("opt_correct", font=("Segoe UI", 12, "bold"), foreground="#047857", background="#ECFDF5", spacing1=4, spacing3=4, lmargin1=14, lmargin2=24)
            tb.tag_config("opt_elim", font=("Segoe UI", 11), foreground="#64748B", spacing1=2, spacing3=2, lmargin1=14, lmargin2=24)
            tb.tag_config("preview_hdr", font=("Segoe UI", 12, "bold"), foreground="#0F766E", background="#F0FDFA", spacing1=6, spacing3=4)
            tb.tag_config("ai_badge", font=("Segoe UI", 13, "bold"), foreground="#4C1D95", spacing1=10, spacing3=4)
            tb.tag_config("user_badge", font=("Segoe UI", 12, "bold"), foreground="#1E3A8A", background="#EFF6FF", spacing1=8, spacing3=4)
            tb.tag_config("body_txt", font=("Segoe UI", 12), foreground="#1E293B", spacing1=2, spacing2=3, spacing3=3, lmargin1=10, lmargin2=16)
            tb._rich_tags_ready = True
        except Exception:
            pass

    def _log(self, box, txt):
        tb = getattr(box, "_textbox", None)
        if tb is None:
            box.insert("end", txt + "\n")
            box.see("end")
            return
        self._configure_rich_log_tags(tb)
        for raw_ln in (txt + "\n").splitlines(True):
            s = raw_ln.strip()
            tag = "body_txt"
            if s.startswith("🎯") or re.match(r"^1\.\s+(Soruyu|Understanding|Die Aufgabe)", s):
                tag = "sec_1"
                raw_ln = "  " + s + "  \n"
            elif s.startswith("💡") or re.match(r"^2\.\s+(Öğretmen|Teacher|Lehrer)", s):
                tag = "sec_2"
                raw_ln = "  " + s + "  \n"
            elif s.startswith("✍️") or re.match(r"^3\.\s+(Adım|Step-by-Step|Schritt)", s):
                tag = "sec_3"
                raw_ln = "  " + s + "  \n"
            elif s.startswith("⚠️ 4.") or re.match(r"^4\.\s+(Çeldirici|Watch Out|Achtung)", s):
                tag = "sec_4"
                raw_ln = "  " + s + "  \n"
            elif s.startswith("✅") or re.match(r"^5\.\s+(Kesin|Final|Endgültige)", s):
                tag = "sec_5"
                raw_ln = "  " + s + "  \n"
            elif re.match(r"^(DOĞRU CEVAP|CORRECT ANSWER|RICHTIGE ANTWORT)\s*:", s, re.I):
                tag = "ans_banner"
                raw_ln = f"   🏆  {s}   \n"
            elif re.search(r"➔\s*(DOĞRU|CORRECT|RICHTIG)\b", s) or (re.match(r"^[•\-]?\s*(Option\s+[A-E]|[A-E]\s+şıkkı)", s, re.I) and re.search(r"\b(matches|correct|doğru|richtig)\b", s, re.I)):
                tag = "opt_correct"
                raw_ln = "  ✔ " + s.lstrip("•- ").strip() + "\n"
            elif re.search(r"➔\s*(Elenir|Eliminated|Ausgeschlossen)\b", s) or re.match(r"^[•\-]?\s*(Option\s+[A-E]|[A-E]\s+şıkkı)", s, re.I):
                tag = "opt_elim"
                raw_ln = "  ✖ " + s.lstrip("•- ").strip() + "\n"
            elif re.match(r"^(•\s*)?(Step\s*\d+|\d+\.\s*(Adım|Yöntem|Schritt)|🔹\s*\d+\.)", s, re.I):
                tag = "step_title"
            elif s.startswith(("📄", "✔ İÇERİK", "✔ CONTENT", "✔ INHALT")):
                tag = "preview_hdr"
            elif s.startswith("ILBER AI:"):
                tag = "ai_badge"
            elif re.match(r"^(Siz|You|Sie)\s*:", s):
                tag = "user_badge"
            elif s.startswith("-") and any(sym in s for sym in ("=", "➔", "÷", "×", "P(", "R(", "f(", "f'(", "lim")):
                tag = "math_line"
            elif not s.startswith(("•", "-", "Since", "So,", "Therefore")) and any(sym in s for sym in ("=", "➔", "÷")) and len(s) < 62:
                tag = "math_line"
            elif s.startswith("•"):
                tag = "rule_bullet"
            tb.insert("end", raw_ln, tag)
        box.see("end")

    def toggle_recording(self, btn, page_id):
        ctrls = self.page_controls.get(page_id, {})
        status_lbl = ctrls.get("mic_status_lbl")
        if not self.is_recording:
            self.is_recording = True
            btn.configure(text=self.t("btn_record_stop"), fg_color="#0F766E")
            if status_lbl:
                status_lbl.configure(text=self.t("mic_hint_rec"), text_color="#DC2626")
            self.audio_frames = []
            self._rec_samplerate = 16000

            def record_thread():
                try:
                    import sounddevice as sd

                    rec_fs = 16000
                    try:
                        dev_info = sd.query_devices(kind="input")
                        if isinstance(dev_info, dict) and dev_info.get("default_samplerate"):
                            rec_fs = int(float(dev_info["default_samplerate"]))
                    except Exception:
                        rec_fs = 16000
                    self._rec_samplerate = rec_fs
                    block_sz = max(1024, int(rec_fs * 0.1))

                    zero_blocks = 0
                    while self.is_recording:
                        with sd.InputStream(samplerate=rec_fs, channels=1, dtype="int16", blocksize=block_sz) as stream:
                            while self.is_recording:
                                data, _ = stream.read(block_sz)
                                flat = data.copy().reshape(-1)
                                max_val = int(np.max(np.abs(flat))) if len(flat) else 0
                                if max_val <= 1:
                                    zero_blocks += 1
                                    # On macOS, while the user clicks 'Allow' on the TCC Microphone popup,
                                    # CoreAudio feeds zeros; break and re-enter InputStream safely without _terminate()
                                    if sys.platform == "darwin" and zero_blocks >= 15 and not self.audio_frames:
                                        zero_blocks = 0
                                        break
                                else:
                                    self.audio_frames.append(flat)
                                # Also keep non-leading frames once speech has started so natural pauses are preserved
                                if self.audio_frames and max_val <= 1:
                                    self.audio_frames.append(flat)
                except Exception as e:
                    self.after(0, lambda err=str(e): self._log(self.log_boxes[page_id], f"❌ {err}"))

            self.rec_thread_obj = threading.Thread(target=record_thread, daemon=True)
            self.rec_thread_obj.start()
            self._log(self.log_boxes[page_id], self.t("log_wait_mic"))
        else:
            self.is_recording = False
            if hasattr(self, "rec_thread_obj") and self.rec_thread_obj.is_alive():
                self.rec_thread_obj.join(timeout=1.5)
            fcfg = self._get_frosted_cfg(getattr(self, "active_theme_name", "1 · Executive Slate"))
            btn.configure(text=self.t("btn_record"), fg_color=fcfg["btn_bg"])
            if status_lbl:
                status_lbl.configure(text=self.t("mic_hint_done"), text_color="#059669")

            if not self.audio_frames:
                self._log(self.log_boxes[page_id], self.L(
                    "❌ Mikrofondan ses sinyali alınamadı (Kayıt boş/sessiz). Mac kullanıyorsanız Sistem Ayarları > Gizlilik ve Güvenlik > Mikrofon bölümünden ILBERTech Platform iznini etkinleştirin.",
                    "❌ No audio signal received from microphone (recording is silent). On macOS, please enable ILBERTech Platform under System Settings > Privacy & Security > Microphone.",
                    "❌ Kein Mikrofonsignal empfangen (Aufnahme ist stumm). Unter macOS aktivieren Sie bitte ILBERTech Platform unter Systemeinstellungen > Datenschutz & Sicherheit > Mikrofon."
                ))
                if sys.platform == "darwin":
                    try:
                        subprocess.Popen(["open", "x-apple.systempreferences:com.apple.preference.security?Privacy_Microphone"])
                    except Exception:
                        pass
                return

            audio_data = np.concatenate(self.audio_frames).astype(np.float32)
            peak = float(np.max(np.abs(audio_data))) if len(audio_data) else 0.0
            if peak < 35.0:
                self._log(self.log_boxes[page_id], self.L(
                    "❌ Mikrofondan yeterli ses seviyesi algılanamadı. Lütfen mikrofonunuzun açık olduğundan ve izin verildiğinden emin olun.",
                    "❌ Microphone signal is too quiet or muted. Please check your microphone input and permissions.",
                    "❌ Mikrofonsignal zu leise oder stummgeschaltet. Bitte überprüfen Sie Mikrofoneingang und Berechtigungen."
                ))
                return

            # Normalize microphone gain so quiet laptop mics are heard clearly by Whisper
            audio_data = np.clip(audio_data * (26000.0 / peak), -32767.0, 32767.0)
            audio_int16 = audio_data.astype(np.int16)

            ws_root = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace")
            rec_base = f"Mikrofon_Kaydi_{datetime.datetime.now().strftime('%H%M%S')}"
            custom_proj = ctrls.get("project_var").get().strip() if "project_var" in ctrls else ""
            proj_dir = self._create_project_dir(ws_root, "MIC", rec_base, custom_project_name=custom_proj)
            out_wav = os.path.join(proj_dir, f"{rec_base}.wav")
            from scipy.io.wavfile import write as write_wav
            rec_fs = getattr(self, "_rec_samplerate", 16000)
            write_wav(out_wav, rec_fs, audio_int16)
            self._log(self.log_boxes[page_id], f"🎙️ {self.L('Ses kaydı proje klasörüne kaydedildi', 'Audio saved to project folder', 'Audio im Projektordner gespeichert')}: {out_wav}")
            self._refresh_project_dropdown(page_id)
            if "file_var" in ctrls:
                ctrls["file_var"].set(out_wav)
            ctrls["selected_files"] = [out_wav]
            start_btn = ctrls.get("start_btn", btn)
            src_val = ctrls.get("src_var").get() if "src_var" in ctrls else "Auto (Otomatik)"
            self.start_pipeline(page_id, out_wav, src_val, "Turkish", start_btn)

    def _start_busy_indicator(self, page_id, base_msg=None):
        if base_msg is None:
            base_msg = self.t("busy_thinking")
        ctrls = self.page_controls.get(page_id, {})
        banner = ctrls.get("status_banner")
        lbl = ctrls.get("status_lbl")
        pbar = ctrls.get("status_pbar")
        if not banner or not lbl or not pbar:
            return
        ctrls["busy_active"] = True
        ctrls["busy_start_ts"] = time.time()
        ctrls["busy_base_msg"] = base_msg

        def _show_and_tick():
            if not ctrls.get("busy_active"):
                return
            try:
                before_w = ctrls.get("action_row") or ctrls.get("start_btn")
                banner.pack(fill="x", pady=(0, 6), before=before_w)
            except Exception:
                banner.pack(fill="x", pady=(0, 6))
            pbar.start()

            def _tick():
                if not ctrls.get("busy_active") or not lbl.winfo_exists():
                    return
                elapsed = int(time.time() - ctrls.get("busy_start_ts", time.time()))
                lbl.configure(text=f"{ctrls.get('busy_base_msg')} ({elapsed} {self.t('sec_unit')})")
                self.after(1000, _tick)

            _tick()

        self.after(0, _show_and_tick)

    def _stop_busy_indicator(self, page_id):
        ctrls = self.page_controls.get(page_id, {})
        ctrls["busy_active"] = False
        banner = ctrls.get("status_banner")
        pbar = ctrls.get("status_pbar")

        def _hide():
            try:
                if pbar and pbar.winfo_exists():
                    pbar.stop()
                if banner and banner.winfo_exists():
                    banner.pack_forget()
            except Exception:
                pass

        self.after(0, _hide)

    def start_pipeline(self, mode, filepath, src, tgt, btn):
        # If user is currently recording on MIC and clicks Start Process, stop recording & transcribe that recording
        if self.is_recording:
            ctrls = self.page_controls.get(mode, {})
            rec_btn = ctrls.get("rec_btn", btn)
            self.toggle_recording(rec_btn, mode)
            return

        if not self.license_mgr.is_module_unlocked(mode):
            self.open_package_upgrade_modal(locked_pid=mode)
            return

        logbox = self.log_boxes[mode]
        if not filepath:
            if mode == "tool_ai_ozet":
                self.after(0, lambda: self._log(logbox, self.L(
                    "❌ Lütfen önce çevrilecek bir belge (.docx, .xlsx veya .txt) seçin!",
                    "❌ Please select a document (.docx, .xlsx, or .txt) to translate first!",
                    "❌ Bitte wählen Sie zuerst ein Dokument (.docx, .xlsx oder .txt) aus!",
                )))
            else:
                self.after(0, lambda: self._log(logbox, self.t("log_err_file")))
            return
        if self.is_processing:
            self.after(0, lambda: self._log(logbox, self.t("btn_processing")))
            return

        # Mandatory Ethics Board Warning for FIELD if translation is checked
        ctrls = self.page_controls.get(mode, {})
        if ctrls.get("seg_type") == "FIELD" and ctrls.get("f_tr_chk") and ctrls["f_tr_chk"].get():
            ok = messagebox.askyesno(self.t("field_ethics_title"), self.t("field_ethics_msg"))
            if not ok:
                return

        if self.license_mgr.session.get("plan") == "trial":
            rem = self.license_mgr.consume_trial_credit()
            self.after(0, self.refresh_license_ui)
            self.after(0, lambda r=rem: self._log(logbox, self.L(
                f"⏳ [Ücretsiz Deneme Sürümü — Kalan İşlem Hakkınız: {r}/5]",
                f"⏳ [Free Trial Version — Remaining Credits: {r}/5]",
                f"⏳ [Kostenlose Testversion — Verbleibende Vorgänge: {r}/5]",
            )))

        self.cancel_requested = False
        self._current_run_id = getattr(self, "_current_run_id", 0) + 1
        run_id = self._current_run_id
        self.is_processing = True
        btn.configure(state="disabled", text=self.t("btn_processing"))
        stop_btn = ctrls.get("stop_btn")
        if stop_btn and stop_btn.winfo_exists():
            stop_btn.configure(
                state="normal",
                fg_color="#DC2626",
                text=self.L("⏹ İşlemi Durdur", "⏹ Stop Process", "⏹ Prozess stoppen"),
            )
        self._start_busy_indicator(mode, self.t("busy_thinking"))
        self._log(logbox, "-" * 52)
        threading.Thread(target=self._run_engine, args=(mode, filepath, src, tgt, logbox, btn, run_id), daemon=True).start()

    def stop_pipeline(self, mode=None):
        """Immediately stops any running transcription, translation, OCR, or video processing across MIC/EDU/GLOBE/FIELD."""
        self.cancel_requested = True
        self.is_processing = False
        self._current_run_id = getattr(self, "_current_run_id", 0) + 1
        if self.is_recording:
            self.is_recording = False

        # Terminate any active child ffmpeg process if running
        try:
            if os.name == "nt":
                subprocess.run(["taskkill", "/F", "/IM", "ffmpeg.exe", "/T"], capture_output=True, creationflags=0x08000000)
            else:
                subprocess.run(["pkill", "-f", "ffmpeg"], capture_output=True)
        except Exception:
            pass

        target_modes = [mode] if mode else list(self.page_controls.keys())
        for m in target_modes:
            self._stop_busy_indicator(m)
            ctrls = self.page_controls.get(m, {})
            s_btn = ctrls.get("start_btn")
            st_btn = ctrls.get("stop_btn")
            if s_btn and s_btn.winfo_exists():
                s_btn.configure(
                    state="normal",
                    text=self.t("chat_memorize") if m == "tool_ai_chat" else self.t("btn_start_proc"),
                )
            if st_btn and st_btn.winfo_exists():
                st_btn.configure(
                    state="disabled",
                    fg_color="#94A3B8",
                    text=self.L("⏹ İşlemi Durdur", "⏹ Stop Process", "⏹ Prozess stoppen"),
                )

        active_log = self.log_boxes.get(mode) if mode else None
        if active_log and active_log.winfo_exists():
            self._log(active_log, self.L(
                "🛑 İşlem kullanıcı tarafından durduruldu. Yeni bir dosya seçebilir veya işlemi tekrar başlatabilirsiniz.",
                "🛑 Process stopped by user. You can select a new file or start again immediately.",
                "🛑 Prozess vom Benutzer gestoppt. Sie können sofort eine neue Datei auswählen oder neu starten.",
            ))

    def _run_llm(self, sys_prompt, user_text, max_tokens=800, temperature=0.1, history_messages=None):
        try:
            import urllib.request
            from llama_cpp import Llama

            workspace_dir = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace", "Models")
            os.makedirs(workspace_dir, exist_ok=True)
            model_path = os.path.join(workspace_dir, "Qwen2.5-3B-Instruct-Q4_K_M.gguf")

            def _download_qwen_gguf():
                url = "https://huggingface.co/bartowski/Qwen2.5-3B-Instruct-GGUF/resolve/main/Qwen2.5-3B-Instruct-Q4_K_M.gguf"
                part_path = model_path + ".part"
                req = urllib.request.Request(url, headers={"User-Agent": "ILBERTech/2.1"})
                with urllib.request.urlopen(req, timeout=30) as resp_dl, open(part_path, "wb") as out_f:
                    while True:
                        if getattr(self, "cancel_requested", False):
                            raise RuntimeError("__USER_CANCELLED__")
                        chunk = resp_dl.read(1024 * 1024)
                        if not chunk:
                            break
                        out_f.write(chunk)
                if os.path.getsize(part_path) < 1_500_000_000:
                    raise RuntimeError("Downloaded GGUF model is incomplete.")
                os.replace(part_path, model_path)

            if os.path.exists(model_path) and os.path.getsize(model_path) < 1_500_000_000:
                try:
                    os.remove(model_path)
                except Exception:
                    pass

            if not os.path.exists(model_path):
                _download_qwen_gguf()

            def _init_llama_instance():
                import platform as _plat
                _use_metal = (_plat.system() == "Darwin" and _plat.machine().lower() in ("arm64", "aarch64"))
                _n_threads = max(1, (os.cpu_count() or 4) - 1)
                inst = None
                if _use_metal:
                    try:
                        inst = Llama(
                            model_path=model_path,
                            n_ctx=4096,
                            n_batch=512,
                            n_gpu_layers=-1,
                            n_threads=_n_threads,
                            verbose=False,
                        )
                    except Exception:
                        inst = None
                if inst is None:
                    inst = Llama(
                        model_path=model_path,
                        n_ctx=4096,
                        n_batch=512,
                        n_threads=_n_threads,
                        verbose=False,
                    )
                return inst

            if self.llm_instance is None:
                try:
                    self.llm_instance = _init_llama_instance()
                except Exception:
                    # Corrupted or truncated GGUF on disk: remove and re-download once
                    try:
                        if os.path.exists(model_path):
                            os.remove(model_path)
                    except Exception:
                        pass
                    _download_qwen_gguf()
                    self.llm_instance = _init_llama_instance()

            # Preserve line breaks (essential for multiple-choice options A/B/C/D/E and tables!)
            short_text = user_text[:11000]

            messages = [{"role": "system", "content": sys_prompt}]
            if history_messages:
                for hm in history_messages[-6:]:
                    messages.append({"role": hm.get("role", "user"), "content": str(hm.get("content", ""))[:1800]})
            messages.append({"role": "user", "content": short_text})

            output = self.llm_instance.create_chat_completion(
                messages=messages,
                max_tokens=max_tokens,
                temperature=temperature,
                repeat_penalty=1.12,
            )
            return output["choices"][0]["message"]["content"]
        except Exception as e:
            return f"AI Hatasi: {str(e)}"

    def _translate_segments_contextual(self, segments, src_code, tgt_code, tgt_lang_label, logbox, label_prefix="FIELD"):
        """
        Context-aware offline translation using local Qwen2.5-3B-Instruct (Apache-2.0).
        Translates dialogue in batches so idioms and academic/domain terms (e.g. department,
        lateral transfer) are translated in context, falling back to M2M100 per missing line.
        """
        if not segments:
            return []
        src_lines = [str(s.get("text", "")).strip() for s in segments]
        if src_code == tgt_code:
            return src_lines
        _non_latin_langs = {"ar", "ru", "zh", "ja", "ko"}
        if src_code in _non_latin_langs or tgt_code in _non_latin_langs:
            return self._translate_lines_m2m100(src_lines, src_code, tgt_code, logbox, label_prefix=label_prefix)

        total = len(segments)
        out_lines = [None] * total
        batch_size = 6
        sys_prompt = (
            f"You are an expert professional translator. "
            f"Translate each numbered line accurately, faithfully, and naturally into {tgt_lang_label}. "
            f"CRITICAL RULES:\n"
            f"1. Translate ALL non-{tgt_lang_label} words into {tgt_lang_label}. Even if a line is a short technical label "
            f"or contains mixed languages (e.g. {tgt_lang_label} with Turkish explanations in parentheses), "
            f"you MUST translate every source-language word into {tgt_lang_label} — NEVER leave source words untranslated.\n"
            f"2. NEVER alter, substitute, or guess facts, proper nouns, cities, university names, numbers, or academic/technical terms "
            f"(for example, 'Fizik' must stay 'Physics', NEVER change it to 'Mechanical' or another field).\n"
            f"3. Translate domain terms accurately in context (e.g., in Turkish-to-English: "
            f"'bölüm' in university context = 'department' not 'section'; 'okumak' = 'study/major'; "
            f"'yatay geçiş' = 'lateral transfer' / 'transfer').\n"
            f"4. Return ONLY the translated numbered lines in the exact format:\n"
            f"[1] <translation>\n[2] <translation>\n"
            f"Do NOT include speaker names, explanations, or extra text. Preserve every line number."
        )

        llm_failed_completely = False
        for start in range(0, total, batch_size):
            if getattr(self, "cancel_requested", False):
                raise RuntimeError("__USER_CANCELLED__")
            chunk = segments[start : start + batch_size]
            prompt_lines = []
            for idx, seg in enumerate(chunk, start=1):
                spk = str(seg.get("speaker", "")).strip()
                txt = str(seg.get("text", "")).strip()
                if spk:
                    prompt_lines.append(f"[{idx}] ({spk}): {txt}")
                else:
                    prompt_lines.append(f"[{idx}] {txt}")
            user_prompt = "\n".join(prompt_lines)

            resp = self._run_llm(sys_prompt, user_prompt, max_tokens=2048, temperature=0.0)
            if not resp or str(resp).startswith("AI Hatasi:"):
                llm_failed_completely = True
                break

            import difflib
            _meta_phrases = (
                "this translation is",
                "a more accurate translation",
                "the original text",
                "here is the translation",
                "translated text:",
                "cannot be translated",
            )
            _de_leak_re = re.compile(
                r"\b(ich|und|der|die|das|nicht|ist|war|eine|einer|einem|einen|meiner|meinung|als|wenn|oder|mit|für|auf|sind|habe|hatte|wird|indem|gesellschaft|sprache|nach|über|durch|ohne|gegen|schon|sehr|mehr|noch|auch|aber|weil|dass|wie|was|wir|ihr|sie|sich|mir|uns|euch|ihm|ihnen|mein|dein|sein|unser|kein|keine|keinen|keiner|alles|viel|viele|immer|jetzt|dann|ganz|leute|menschen|kind|kinder|freundeskreis|muttersprache|hauptsprache|familie|erstellung|sehnsucht|gearbeitet)\b",
                re.IGNORECASE,
            )
            _en_leak_re = re.compile(
                r"\b(the|and|that|this|with|for|from|have|has|had|was|were|are|not|but|they|their|which|would|could|should|about|there|where|when|what|who|how)\b",
                re.IGNORECASE,
            )

            def _has_source_leak(orig_t, cand_t):
                c_low = cand_t.lower()
                if any(mp in c_low for mp in _meta_phrases):
                    return True
                if tgt_code not in ("zh", "ja", "ko") and re.search(r"[\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]", cand_t):
                    return True
                if tgt_code != "tr" and any(ch in cand_t for ch in "şŞğĞıİçÇöÖüÜ"):
                    return True
                if tgt_code == "ar" and (re.search(r"[\u0600-\u06FF][A-Za-z]|[A-Za-z][\u0600-\u06FF]", cand_t) or re.search(r"\b[a-z]{4,}\b", cand_t)):
                    return True
                if len(orig_t) > 12 and any(c.isalpha() for c in orig_t):
                    if difflib.SequenceMatcher(None, orig_t.lower(), c_low).ratio() > 0.55:
                        return True
                if tgt_code == "tr" and src_code == "de" and _de_leak_re.search(cand_t):
                    return True
                if tgt_code == "tr" and src_code == "en" and _en_leak_re.search(cand_t):
                    return True
                return False

            parsed = {}
            for line in str(resp).splitlines():
                m = re.match(r"^\s*\[?(\d+)\]?[\.\):\-]?\s*(.+)$", line.strip())
                if m:
                    num = int(m.group(1))
                    val = m.group(2).strip()
                    # Strip accidental echoed speaker prefix like "(Konuşmacı 1):" or repeated "[1] "
                    val = re.sub(r"^\([^)]{1,30}\)\s*:\s*", "", val).strip()
                    val = re.sub(r"^\[\d+\]\s*", "", val).strip()
                    if 1 <= num <= len(chunk) and val:
                        parsed[num] = val

            for idx in range(1, len(chunk) + 1):
                if idx in parsed:
                    cand = parsed[idx]
                    orig = str(chunk[idx - 1].get("text", "")).strip()
                    if _has_source_leak(orig, cand):
                        single_resp = self._run_llm(
                            f"Translate the following text completely into {tgt_lang_label}. "
                            f"Do NOT include any commentary, notes, explanations, or source-language words. Output ONLY the translation.",
                            orig,
                            max_tokens=512,
                            temperature=0.0,
                        )
                        if single_resp and not str(single_resp).startswith("AI Hatasi:"):
                            s_cand = re.sub(r"^\[\d+\]\s*", "", str(single_resp).strip()).strip()
                            cand = "" if _has_source_leak(orig, s_cand) else s_cand
                        else:
                            cand = ""
                    if cand:
                        out_lines[start + idx - 1] = cand

            pct = min(100, int((start + len(chunk)) / total * 100))
            self.after(0, lambda p=pct, lp=label_prefix: self._log(
                logbox,
                f"      -> {lp} {self.t('log_trans_prog')} (AI Contextual ➔ {tgt_lang_label}): %{p}",
            ))

        # Fallback to M2M100 for any lines that were not parsed or if LLM is unavailable
        missing_indices = [i for i, v in enumerate(out_lines) if not v]
        if missing_indices:
            if llm_failed_completely:
                self.after(0, lambda: self._log(logbox, self.L(
                    "[BİLGİ] Yerel LLM çevirisi kullanılamadı, M2M100 çevirisine geçiliyor...",
                    "[INFO] Local LLM translation unavailable, falling back to M2M100...",
                    "[INFO] Lokales LLM nicht verfügbar, wechsle zu M2M100..."
                )))
            missing_src = [src_lines[i] for i in missing_indices]
            fb_trans = self._translate_lines_m2m100(missing_src, src_code, tgt_code, logbox, label_prefix=label_prefix)
            for idx_m, tr_val in zip(missing_indices, fb_trans):
                out_lines[idx_m] = tr_val

        # Apply built-in domain glossary + persistent user glossary across all modules
        try:
            import ilber_core_utils as _icu_gl
            _combined_gl = dict(_icu_gl._BUILTIN_DOMAIN_GLOSSARY.get((src_code, tgt_code), {}))
            _g_prefs = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace", "user_glossary_prefs.json")
            if os.path.isfile(_g_prefs):
                with open(_g_prefs, "r", encoding="utf-8") as _gf:
                    _gp = str(json.load(_gf).get("glossary_path", "")).strip()
                if _gp and os.path.isfile(_gp):
                    _combined_gl.update(_icu_gl.load_glossary_terms(glossary_path=_gp))
            if _combined_gl:
                _sorted_gl = dict(sorted(_combined_gl.items(), key=lambda kv: len(kv[0]), reverse=True))
                out_lines = [
                    _icu_gl._apply_glossary_direct(src_lines[i], (v if v is not None else ""), _sorted_gl)
                    for i, v in enumerate(out_lines)
                ]
        except Exception:
            pass

        return [v if v is not None else "" for v in out_lines]

    def _translate_lines_opus_mt(self, lines_arr, src_code, tgt_code, logbox, label_prefix=""):
        """
        Fast, commercial-safe (CC-BY-4.0), 100% offline dedicated NMT for EN<->TR
        using Helsinki-NLP/opus-mt-tc-big-en-tr and opus-mt-tc-big-tr-en.
        Eliminates CJK hallucinations and runs ~10x faster than 3B LLMs on CPU.
        """
        if not lines_arr:
            return []
        if src_code == tgt_code:
            return list(lines_arr)
        pair_map = {
            ("en", "tr"): "Helsinki-NLP/opus-mt-tc-big-en-tr",
            ("tr", "en"): "Helsinki-NLP/opus-mt-tc-big-tr-en",
        }
        model_id = pair_map.get((src_code, tgt_code))
        if not model_id:
            return self._translate_lines_m2m100(lines_arr, src_code, tgt_code, logbox, label_prefix=label_prefix)

        try:
            from transformers import MarianMTModel, MarianTokenizer
            if getattr(self, "_opus_cache_id", None) != model_id:
                self.after(0, lambda m=model_id: self._log(logbox, self.L(
                    f"[AI] Hızlı teknik çeviri motoru yükleniyor ({m.split('/')[-1]})...",
                    f"[AI] Loading fast technical translation engine ({m.split('/')[-1]})...",
                    f"[AI] Schnelle technische Übersetzung wird geladen ({m.split('/')[-1]})..."
                )))
                self._opus_tokenizer = MarianTokenizer.from_pretrained(model_id)
                self._opus_model = MarianMTModel.from_pretrained(model_id)
                self._opus_cache_id = model_id

            flat_sentences = []
            line_sentence_ranges = []
            for raw_line in lines_arr:
                clean_line = str(raw_line or "").replace("\n", " ").strip()
                if not clean_line:
                    line_sentence_ranges.append((0, 0))
                    continue
                if len(clean_line) > 220:
                    sents = [s.strip() for s in re.split(r"(?<=[.!?])\s+", clean_line) if s.strip()]
                else:
                    sents = [clean_line]
                start_idx = len(flat_sentences)
                flat_sentences.extend(sents)
                line_sentence_ranges.append((start_idx, len(flat_sentences)))

            translated_flat = []
            chunk_size = 8
            total_sents = max(1, len(flat_sentences))
            for i in range(0, len(flat_sentences), chunk_size):
                if getattr(self, "cancel_requested", False):
                    raise RuntimeError("__USER_CANCELLED__")
                batch = [s if s else " " for s in flat_sentences[i : i + chunk_size]]
                encoded = self._opus_tokenizer(batch, return_tensors="pt", padding=True, truncation=True, max_length=384)
                gen_tokens = self._opus_model.generate(**encoded, max_new_tokens=384)
                t_chunks = self._opus_tokenizer.batch_decode(gen_tokens, skip_special_tokens=True)
                translated_flat.extend([c.strip() for c in t_chunks])
                pct = min(100, int((i + chunk_size) / total_sents * 100))
                self.after(0, lambda p=pct, lp=label_prefix, sc=src_code, tc=tgt_code: self._log(
                    logbox, f"      -> {lp} {self.t('log_trans_prog')} (OPUS-MT {sc.upper()} ➔ {tc.upper()}): %{p}"
                ))

            t_lines_arr = []
            for start_idx, end_idx in line_sentence_ranges:
                if start_idx == end_idx:
                    t_lines_arr.append("")
                else:
                    t_lines_arr.append(" ".join(translated_flat[start_idx:end_idx]))
            return t_lines_arr
        except Exception as e_op:
            self.after(0, lambda err=str(e_op): self._log(logbox, f"[WARN] OPUS-MT fallback ({err})..."))
            return self._translate_lines_m2m100(lines_arr, src_code, tgt_code, logbox, label_prefix=label_prefix)

    def _ensure_m2m100_loaded(self, logbox):
        if self.trans_model is None:
            self.after(0, lambda: self._log(logbox, self.t("log_trans_loading")))
            from transformers import M2M100ForConditionalGeneration, M2M100Tokenizer
            self.trans_model = M2M100ForConditionalGeneration.from_pretrained("facebook/m2m100_418M")
            self.trans_tokenizer = M2M100Tokenizer.from_pretrained("facebook/m2m100_418M")
            self.after(0, lambda: self._log(logbox, self.t("log_trans_loaded")))

    def _translate_lines_m2m100(self, lines_arr, src_code, tgt_code, logbox, label_prefix=""):
        if not lines_arr:
            return []
        if src_code == tgt_code:
            return list(lines_arr)
        self._ensure_m2m100_loaded(logbox)
        supported_m2m = {"en", "tr", "de", "es", "fr", "it", "ru", "ar", "zh", "ja", "ko", "pt", "nl"}
        s_code = src_code if src_code in supported_m2m else "en"
        t_code = tgt_code if tgt_code in supported_m2m else "tr"
        if s_code == t_code:
            return list(lines_arr)

        self.trans_tokenizer.src_lang = s_code
        bos_id = self.trans_tokenizer.get_lang_id(t_code)

        def _prep_sent_for_m2m(raw_s):
            roman_pfx = ""
            m_rom = re.match(r"^((?:VIII|VII|VI|IV|III|II|IX|I|V|X)\.\s+)(.+)$", raw_s)
            core_s = raw_s
            if m_rom:
                roman_pfx, core_s = m_rom.group(1), m_rom.group(2).strip()
            alphas = [c for c in core_s if c.isalpha()]
            if len(alphas) >= 4 and (sum(1 for c in alphas if c.isupper()) / len(alphas)) >= 0.70:
                words = core_s.split(" ")
                norm_words = []
                for wi, w in enumerate(words):
                    # Keep short acronyms (<=4 chars, e.g. ANC) or codes containing digits/hyphens (e.g. SJANIF-1144-C)
                    if (w.isupper() and len(w) <= 4 and w.isalpha()) or (any(ch.isdigit() for ch in w) and any(ch.isalpha() for ch in w)):
                        norm_words.append(w)
                    else:
                        lw = w.replace("I", "ı").replace("İ", "i").lower() if s_code == "tr" else w.lower()
                        if wi == 0 and lw:
                            lw = lw[0].upper() + lw[1:]
                        norm_words.append(lw)
                core_s = " ".join(norm_words)
            return roman_pfx, core_s

        def _is_m2m_hallucination(src_s, tr_s):
            if t_code == "ar":
                if any(tok in tr_s for tok in ("قوله تعالى", "وَقَوْلُهُ تَعَالَى", "تَعَالَى:", "المقالة السابقة")):
                    return True
                if len(re.findall(r"[\u064B-\u065F]", tr_s)) >= 4 and not re.search(r"[\u064B-\u065F]", src_s):
                    return True
            return False

        # Split long multi-sentence paragraphs into individual sentences so M2M100 never drops sentences or loops
        flat_sentences = []
        flat_prefixes = []
        line_sentence_ranges = []
        for raw_line in lines_arr:
            clean_line = raw_line.replace("\n", " ").strip()
            if not clean_line:
                line_sentence_ranges.append((0, 0))
                continue
            if len(clean_line) > 110:
                sents = [s.strip() for s in re.split(r"(?<=[.!?])\s+", clean_line) if s.strip()]
            else:
                sents = [clean_line]
            start_idx = len(flat_sentences)
            for s in sents:
                rpfx, prepped = _prep_sent_for_m2m(s)
                flat_prefixes.append(rpfx)
                flat_sentences.append(prepped)
            line_sentence_ranges.append((start_idx, len(flat_sentences)))

        translated_flat = []
        chunk_size = 4
        total_sents = max(1, len(flat_sentences))
        for i in range(0, len(flat_sentences), chunk_size):
            if getattr(self, "cancel_requested", False):
                raise RuntimeError("__USER_CANCELLED__")
            batch = [s if s else " " for s in flat_sentences[i : i + chunk_size]]
            encoded = self.trans_tokenizer(batch, return_tensors="pt", padding=True, truncation=True, max_length=384)
            gen_tokens = self.trans_model.generate(
                **encoded,
                forced_bos_token_id=bos_id,
                max_new_tokens=384,
                no_repeat_ngram_size=3,
                repetition_penalty=1.25,
            )
            t_chunks = self.trans_tokenizer.batch_decode(gen_tokens, skip_special_tokens=True)
            for j, c in enumerate(t_chunks):
                tr_out = c.strip()
                src_j = batch[j]
                if _is_m2m_hallucination(src_j, tr_out):
                    try:
                        retry_src = src_j.rstrip(",;:")
                        enc1 = self.trans_tokenizer([retry_src], return_tensors="pt", padding=True, truncation=True, max_length=384)
                        gen1 = self.trans_model.generate(
                            **enc1,
                            forced_bos_token_id=bos_id,
                            max_new_tokens=384,
                            num_beams=4,
                            no_repeat_ngram_size=3,
                            repetition_penalty=1.25,
                        )
                        cand1 = self.trans_tokenizer.batch_decode(gen1, skip_special_tokens=True)[0].strip()
                        if cand1 and not _is_m2m_hallucination(src_j, cand1):
                            tr_out = cand1
                        elif hasattr(self, "_run_llm"):
                            llm_tr = self._run_llm(
                                f"Translate accurately into {t_code.upper()}. Output ONLY the translation, no commentary.",
                                retry_src,
                                max_tokens=512,
                                temperature=0.0,
                            )
                            if llm_tr and not str(llm_tr).startswith("AI Hatasi:") and not _is_m2m_hallucination(src_j, str(llm_tr)):
                                tr_out = str(llm_tr).strip()
                    except Exception:
                        pass
                translated_flat.append(flat_prefixes[i + j] + tr_out)
            progress = min(100, int((i + chunk_size) / total_sents * 100))
            self.after(0, lambda p=progress, lp=label_prefix: self._log(logbox, f"      -> {lp} {self.t('log_trans_prog')} ({s_code.upper()} ➔ {t_code.upper()}): %{p}"))

        t_lines_arr = []
        for start_idx, end_idx in line_sentence_ranges:
            if start_idx == end_idx:
                t_lines_arr.append("")
            else:
                t_lines_arr.append(" ".join(translated_flat[start_idx:end_idx]))
        return t_lines_arr

    def _transcribe_media(self, filepath, src_selection, logbox, verbatim=False, model_size=None):
        src_code = LANG_MAP.get(src_selection, "auto")
        target_model = model_size or ("large-v3-turbo" if verbatim else "medium")

        # Decode 16kHz mono float32 audio via FFmpeg (no PyTorch dependency required for faster-whisper)
        from ilber_core_utils import _decode_audio_16k_mono
        audio_arr = _decode_audio_16k_mono(filepath)
        if audio_arr is None or len(audio_arr) == 0:
            whisper = _lazy_import_whisper()
            audio_arr = whisper.load_audio(filepath)

        peak = float(np.max(np.abs(audio_arr))) if len(audio_arr) else 0.0
        if peak < 1e-4:
            raise RuntimeError(self.L(
                "Ses dosyasında konuşma/ses sinyali algılanamadı (dosya tamamen sessiz veya ses kanalı boş).",
                "No audio signal detected in the file (the audio track is completely silent).",
                "In der Datei wurde kein Audiosignal erkannt (die Audiospur ist stumm)."
            ))
        if peak < 0.15:
            audio_arr = np.clip(audio_arr * (0.6 / peak), -1.0, 1.0).astype(np.float32)

        use_cuda = False
        try:
            import torch as _th
            use_cuda = bool(_th.cuda.is_available())
        except Exception:
            use_cuda = False

        # 1. Primary Engine: faster-whisper (CTranslate2, 4-6x faster, MIT License, 100% offline once cached)
        try:
            os.environ.setdefault("CT2_USE_MKL", "0")
            from faster_whisper import WhisperModel
            _app_root = os.path.dirname(os.path.abspath(__file__))
            fw_cache = os.path.join(_app_root, "whisper_models", "faster_whisper")
            os.makedirs(fw_cache, exist_ok=True)
            if getattr(self, "fw_model", None) is None or getattr(self, "fw_model_name", None) != target_model:
                self.after(0, lambda m=target_model: self._log(logbox, self.L(
                    f"[AI] Hızlı konuşma motoru yükleniyor (faster-whisper / {m})...",
                    f"[AI] Loading fast speech engine (faster-whisper / {m})...",
                    f"[AI] Schnelle Spracherkennung wird geladen (faster-whisper / {m})..."
                )))
                device = "cuda" if use_cuda else "cpu"
                compute_type = "float16" if use_cuda else "int8"
                cpu_threads = max(1, min(4, (os.cpu_count() or 4) - 2))
                try:
                    self.fw_model = WhisperModel(
                        target_model,
                        device=device,
                        compute_type=compute_type,
                        cpu_threads=cpu_threads,
                        download_root=fw_cache,
                    )
                    self.fw_model_name = target_model
                except RuntimeError as e_mem:
                    if ("mkl_malloc" in str(e_mem) or "alloc" in str(e_mem).lower()) and target_model != "medium":
                        self.after(0, lambda: self._log(logbox, self.L(
                            "[BİLGİ] Boş RAM large-v3-turbo için yetersiz; faster-whisper 'medium' (int8) modeline geçiliyor...",
                            "[INFO] Insufficient free RAM for large-v3-turbo; switching to faster-whisper 'medium' (int8)...",
                            "[INFO] Nicht genügend freier RAM für large-v3-turbo; wechsle zu faster-whisper 'medium' (int8)..."
                        )))
                        self.fw_model = WhisperModel(
                            "medium",
                            device=device,
                            compute_type=compute_type,
                            cpu_threads=cpu_threads,
                            download_root=fw_cache,
                        )
                        self.fw_model_name = "medium"
                    else:
                        raise
                self.after(0, lambda: self._log(logbox, self.t("log_loaded")))

            fw_kwargs = {
                "beam_size": 5,
                "word_timestamps": True,
                "vad_filter": True,
                "vad_parameters": {"min_silence_duration_ms": 350},
                "condition_on_previous_text": True,
                "no_speech_threshold": 0.6,
                "log_prob_threshold": -1.0,
                "compression_ratio_threshold": 2.4,
            }
            if src_code != "auto":
                fw_kwargs["language"] = src_code

            seg_gen, info = self.fw_model.transcribe(audio_arr, **fw_kwargs)
            detected_lang = str(getattr(info, "language", src_code if src_code != "auto" else "tr")).lower()
            raw_segments = []
            for s in seg_gen:
                txt_s = str(getattr(s, "text", "")).strip()
                if not txt_s:
                    continue
                words_list = []
                low_words = []
                for w in (getattr(s, "words", None) or []):
                    w_str = str(getattr(w, "word", ""))
                    w_prob = float(getattr(w, "probability", 1.0))
                    words_list.append({
                        "start": float(getattr(w, "start", s.start)),
                        "end": float(getattr(w, "end", s.end)),
                        "word": w_str,
                        "probability": w_prob,
                    })
                    if w_prob < 0.55 and w_str.strip():
                        low_words.append(w_str.strip())
                raw_segments.append({
                    "start": float(s.start),
                    "end": float(s.end),
                    "text": txt_s,
                    "speaker": "",
                    "note": "",
                    "low_conf_words": low_words,
                    "words": words_list,
                })
                self.after(0, lambda st=s.start, tx=txt_s: self._log(logbox, f"[{format_ts_hms(st)}] {tx}"))
            return raw_segments, detected_lang
        except ImportError:
            pass
        except Exception as e_fw:
            err_str = str(e_fw)
            if "11001" in err_str or "getaddrinfo" in err_str or "urlopen" in err_str or "LocalEntryNotFoundError" in err_str:
                raise RuntimeError(self.L(
                    f"İLK KURULUM İNDİRMESİ GEREKLİ ({target_model}): Ses tanıma yapay zeka paketi bilgisayarınıza sadece İLK KULLANIMDA 1 kez indirilir ve sonrasında ömür boyu %100 internetsiz (offline) çalışır. Lütfen ilk kurulum için internet bağlantınızı açıp tekrar deneyin.",
                    f"FIRST-TIME MODEL DOWNLOAD REQUIRED ({target_model}): The offline speech AI model is downloaded only ONCE on first use and runs 100% offline forever after. Please connect to the internet once for this initial setup.",
                    f"ERSTMALIGER DOWNLOAD ERFORDERLICH ({target_model}): Das KI-Sprachmodell wird nur einmalig heruntergeladen und läuft danach 100% offline."
                ))
            self.after(0, lambda err=err_str: self._log(logbox, f"[WARN] faster-whisper fallback ({err}), openai-whisper kullanılıyor..."))

        # 2. Fallback Engine: openai-whisper
        whisper = _lazy_import_whisper()
        if self.model is None:
            self.after(0, lambda: self._log(logbox, self.t("log_loading")))
            try:
                self.model = whisper.load_model("medium")
            except Exception as e_load:
                cache_dir = os.path.join(os.path.expanduser("~"), ".cache", "whisper")
                loaded_fallback = False
                for fallback_name in ("medium", "small", "base", "tiny"):
                    pt_file = os.path.join(cache_dir, f"{fallback_name}.pt")
                    if os.path.exists(pt_file) and os.path.getsize(pt_file) > 10 * 1024 * 1024:
                        try:
                            self.model = whisper.load_model(fallback_name)
                            loaded_fallback = True
                            break
                        except Exception:
                            pass
                if not loaded_fallback:
                    err_str = str(e_load)
                    if "11001" in err_str or "getaddrinfo" in err_str or "urlopen" in err_str:
                        raise RuntimeError(self.L(
                            "İLK KURULUM İNDİRMESİ GEREKLİ: Ses tanıma yapay zeka paketi bilgisayarınıza sadece İLK KULLANIMDA 1 kez indirilir ve sonrasında ömür boyu %100 internetsiz (offline) çalışır. Şu an bilgisayarınızda internet bağlantısı olmadığı için ilk kurulum paketi indirilemedi. Lütfen sadece bu ilk işlem için Wi-Fi / internet bağlantınızı açıp tekrar deneyin.",
                            "FIRST-TIME MODEL DOWNLOAD REQUIRED: The offline speech AI engine is downloaded only ONCE on first use and runs 100% offline forever after. Please connect to the internet once for this initial setup.",
                            "ERSTMALIGER DOWNLOAD ERFORDERLICH: Das KI-Sprachmodell wird nur beim allerersten Start einmalig heruntergeladen und läuft danach dauerhaft 100% offline. Bitte verbinden Sie sich einmalig mit dem Internet."
                        ))
                    raise
            self.after(0, lambda: self._log(logbox, self.t("log_loaded")))

        whisper_kwargs = {
            "verbose": True,
            "fp16": use_cuda,
            "condition_on_previous_text": True,
            "no_speech_threshold": 0.6,
            "logprob_threshold": -1.0,
            "compression_ratio_threshold": 2.4,
            "word_timestamps": True,
            "hallucination_silence_threshold": 1.5,
        }
        if src_code != "auto":
            whisper_kwargs["language"] = src_code

        old_stdout = sys.stdout
        sys.stdout = OutputRedirector(self, logbox)
        try:
            result = self.model.transcribe(audio_arr, **whisper_kwargs)
            if not result.get("segments") and src_code == "auto":
                whisper_kwargs["language"] = self.ui_lang if self.ui_lang in ("tr", "en", "de") else "tr"
                result = self.model.transcribe(audio_arr, **whisper_kwargs)
        finally:
            sys.stdout = old_stdout

        detected_lang = result.get("language", src_code if src_code != "auto" else "tr").lower()
        raw_segments = []
        for s in result.get("segments", []):
            txt_s = str(s.get("text", "")).strip()
            if not txt_s:
                continue
            words_list = [
                {
                    "start": float(w.get("start", s["start"])),
                    "end": float(w.get("end", s["end"])),
                    "word": str(w.get("word", "")),
                    "probability": float(w.get("probability", 1.0)),
                }
                for w in (s.get("words") or [])
                if str(w.get("word", "")).strip()
            ]
            low_words = [
                w["word"].strip() for w in words_list if w["probability"] < 0.55 and w["word"].strip()
            ]
            raw_segments.append({
                "start": float(s["start"]),
                "end": float(s["end"]),
                "text": txt_s,
                "speaker": "",
                "note": "",
                "low_conf_words": low_words,
                "words": words_list,
            })
        if not raw_segments and str(result.get("text", "")).strip():
            raw_segments = [{
                "start": 0.0,
                "end": 3.0,
                "text": str(result.get("text", "")).strip(),
                "speaker": "",
                "note": "",
            }]
        return raw_segments, detected_lang

    def _run_engine(self, mode, filepath, src, tgt, logbox, btn, run_id=0):
        try:
            if getattr(self, "cancel_requested", False):
                raise RuntimeError("__USER_CANCELLED__")
            workspace_dir = os.path.join(os.path.expanduser("~"), "Documents", "ILBER_Workspace")
            for sub in ["Uploads", "Transcripts", "Subtitles", "Reports", "Projects"]:
                os.makedirs(os.path.join(workspace_dir, sub), exist_ok=True)
            ctrls = self.page_controls.get(mode, {})
            custom_proj = ctrls.get("project_var").get().strip() if "project_var" in ctrls else ""
            sel_files = ctrls.get("selected_files") or []
            if mode != "tool_ai_chat" and sel_files and (not os.path.isfile(str(filepath)) or len(sel_files) > 1):
                file_queue = [f for f in sel_files if os.path.isfile(f)]
            else:
                file_queue = [filepath]

            if mode == "tool_ai_rapor" and file_queue:
                _fp_panel_q = ctrls.get("_field_studio_panel")
                if _fp_panel_q is not None:
                    _ivs_q = _fp_panel_q.mgr.data.get("interviews", [])
                    _all_names = {os.path.basename(iv.get("audio_rel", "")) for iv in _ivs_q}
                    _done_names = {os.path.basename(iv.get("audio_rel", "")) for iv in _ivs_q if iv.get("status") in ("ready", "reviewed")}
                    # Ensure any file in file_queue is visible as Queued in Project Interviews
                    _added_any = False
                    try:
                        _spk_q = int(ctrls["f_spks"].get()) if "f_spks" in ctrls else 2
                    except Exception:
                        _spk_q = 2
                    for _fq_item in file_queue:
                        if os.path.basename(_fq_item) not in _all_names and os.path.isfile(_fq_item):
                            _nc_q = _fp_panel_q.mgr.next_participant_code()
                            _fp_panel_q.mgr.add_interview_record(_fq_item, [_nc_q], _spk_q)
                            _all_names.add(os.path.basename(_fq_item))
                            _added_any = True
                    if _added_any:
                        self.after(0, lambda p=_fp_panel_q: p.refresh_all(skip_studio_reload=True))

                    _pending_q = [f for f in file_queue if os.path.basename(f) not in _done_names]
                    if _pending_q and len(_pending_q) < len(file_queue):
                        _sk = len(file_queue) - len(_pending_q)
                        self.after(0, lambda sk=_sk, rem=len(_pending_q): self._log(logbox, self.L(
                            f"⏭️ [Kuyruk] Zaten tamamlanmış {sk} dosya atlandı; kaldığı yerden devam ediliyor ({rem} dosya kaldı)...",
                            f"⏭️ [Queue] Skipped {sk} already completed file(s); resuming remaining {rem} file(s)...",
                            f"⏭️ [Warteschlange] {sk} bereits abgeschlossene Datei(en) übersprungen; fahre mit {rem} fort..."
                        )))
                        file_queue = _pending_q

            for q_idx, cur_fp in enumerate(file_queue, 1):
                if getattr(self, "cancel_requested", False):
                    raise RuntimeError("__USER_CANCELLED__")
                if len(file_queue) > 1:
                    self.after(0, lambda i=q_idx, n=len(file_queue), fn=os.path.basename(cur_fp): self._log(logbox, self.L(
                        f"\n📦 [Proje Dosyası {i}/{n}] İşleniyor: {fn}",
                        f"\n📦 [Project File {i}/{n}] Processing: {fn}",
                        f"\n📦 [Projektdatei {i}/{n}] Verarbeitung: {fn}",
                    )))
                self._run_engine_single(mode, cur_fp, src, tgt, logbox, workspace_dir, ctrls, custom_proj)
                if (
                    mode == "tool_ai_rapor"
                    and q_idx < len(file_queue)
                    and not getattr(self, "cancel_requested", False)
                    and ctrls.get("f_auto_next_chk") is not None
                    and not bool(ctrls["f_auto_next_chk"].get())
                ):
                    next_fn = os.path.basename(file_queue[q_idx])
                    cur_fn = os.path.basename(cur_fp)
                    ev = threading.Event()
                    proceed = {"ok": False}

                    def _ask_next(cf=cur_fn, nf=next_fn, qi=q_idx, qn=len(file_queue)):
                        proceed["ok"] = messagebox.askyesno(
                            self.L("Sonraki Dosyaya Geç", "Proceed to Next File", "Zur nächsten Datei"),
                            self.L(
                                f"[{qi}/{qn}] '{cf}' tamamlandı.\n\nSıradaki dosyaya ({nf}) geçilsin mi?\n('Hayır' derseniz kuyruk burada durur.)",
                                f"[{qi}/{qn}] '{cf}' completed.\n\nProceed to next file ({nf})?\n(Click 'No' to stop the queue here.)",
                                f"[{qi}/{qn}] '{cf}' abgeschlossen.\n\nMit der nächsten Datei ({nf}) fortfahren?\n('Nein' stoppt die Warteschlange hier.)",
                            ),
                        )
                        ev.set()

                    self.after(0, _ask_next)
                    ev.wait()
                    if not proceed["ok"] or getattr(self, "cancel_requested", False):
                        self.after(0, lambda: self._log(logbox, self.L(
                            "⏸ Kuyruk kullanıcı isteğiyle durduruldu.",
                            "⏸ Queue stopped by user choice.",
                            "⏸ Warteschlange vom Benutzer gestoppt.",
                        )))
                        break
            self._refresh_project_dropdown(mode)

        except Exception as e:
            if "__USER_CANCELLED__" not in str(e) and not getattr(self, "cancel_requested", False):
                err = f"❌ Error: {str(e)}"
                self.after(0, lambda msg=err: self._log(logbox, msg))
        finally:
            if run_id == getattr(self, "_current_run_id", 0):
                self.is_processing = False
                self._stop_busy_indicator(mode)
                ctrls_fin = self.page_controls.get(mode, {})
                st_btn = ctrls_fin.get("stop_btn")
                if st_btn:
                    self.after(0, lambda b=st_btn: b.winfo_exists() and b.configure(state="disabled", fg_color="#94A3B8"))
                if mode == "tool_ai_chat":
                    self.after(0, lambda: btn.configure(state="normal", text=self.t("chat_memorize")))
                else:
                    self.after(0, lambda: btn.configure(state="normal", text=self.t("btn_start_proc")))

    def _run_engine_single(self, mode, filepath, src, tgt, logbox, workspace_dir, ctrls, custom_proj=""):
        if True:
            base_name = os.path.basename(filepath).rsplit(".", 1)[0]

            # =========================================================================
            # 1. SEGMENT: MIC (Aynı Dilde Deşifre — Word, TXT, SRT, VTT)
            # =========================================================================
            if mode == "tool_ses_kaydet":
                self.after(0, lambda: self._log(logbox, self.L(
                    "[2] MIC: Kayıt yerel olarak zaman damgalı deşifre ediliyor...",
                    "[2] MIC: Transcribing recording locally with timestamps...",
                    "[2] MIC: Aufnahme wird lokal mit Zeitstempeln transkribiert..."
                )))
                segments, detected_lang = self._transcribe_media(filepath, src, logbox, verbatim=True, model_size="large-v3-turbo")
                self.after(0, lambda d=detected_lang: self._log(logbox, self.L(
                    f"      ✓ Tespit edilen kaynak dil: {d.upper()}",
                    f"      ✓ Detected source language: {d.upper()}",
                    f"      ✓ Erkannte Ausgangssprache: {d.upper()}"
                )))

                self.after(0, lambda: self._log(logbox, self.L(
                    "[3] Düzenleme ekranı açılıyor (▶ butonuna tıklayarak o saniyeyi dinleyebilirsiniz)...",
                    "[3] Opening editor screen (click ▶ to listen to that exact second)...",
                    "[3] Bearbeitungsfenster wird geöffnet (klicken Sie auf ▶ zum Anhören)..."
                )))
                edited_segments = self.open_interactive_segment_editor_sync(
                    segments,
                    media_path=filepath,
                    title_text=f"MIC — {self.t('pop_edit_title')} ({base_name})",
                    desc_text=self.L(
                        "Her satırı düzenleyebilirsiniz. ▶ butonuna tıkladığınızda kaydın o saniyesi oynatılır.",
                        "You can edit every line. Click the ▶ button to play that exact audio slice.",
                        "Sie können jede Zeile bearbeiten. Klicken Sie auf ▶, um diesen Abschnitt abzuspielen."
                    ),
                )

                # Export 4 formats: DOCX, TXT, SRT, VTT
                self.after(0, lambda: self._log(logbox, self.L(
                    "[4] Çıktı dosyaları (Word, TXT, SRT, VTT) oluşturuluyor...",
                    "[4] Generating output files (Word, TXT, SRT, VTT)...",
                    "[4] Ausgabedateien (Word, TXT, SRT, VTT) werden erstellt..."
                )))
                mic_projects_root = os.path.normpath(os.path.join(workspace_dir, "Projects", "MIC"))
                fp_dir = os.path.normpath(os.path.dirname(filepath))
                if fp_dir.startswith(mic_projects_root + os.sep):
                    proj_dir = fp_dir
                else:
                    proj_dir = self._create_project_dir(workspace_dir, "MIC", base_name, filepath, custom_project_name=custom_proj)
                srt_path = os.path.join(proj_dir, f"{base_name}_MIC.srt")
                vtt_path = os.path.join(proj_dir, f"{base_name}_MIC.vtt")
                txt_path = os.path.join(proj_dir, f"{base_name}_MIC_Metin.txt")
                docx_path = os.path.join(proj_dir, f"{base_name}_MIC_Desifre.docx")

                write_srt_file(edited_segments, srt_path)
                write_vtt_file(edited_segments, vtt_path)

                with open(txt_path, "w", encoding="utf-8") as tf:
                    for s in edited_segments:
                        tf.write(f"[{format_ts_hms(s['start'])}] {s['text'].strip()}\n")

                doc = docx.Document()
                doc.add_heading(f"MIC Transcript: {base_name}", 0)
                for s in edited_segments:
                    p = doc.add_paragraph()
                    r_ts = p.add_run(f"[{format_ts_hms(s['start'])}] ")
                    r_ts.bold = True
                    p.add_run(s["text"].strip())
                doc.save(docx_path)

                self.after(0, lambda: self._log(logbox, self.L(
                    "✔ MIC İşlemi Tamamlandı! Üretilen Dosyalar:",
                    "✔ MIC Process Completed! Generated Files:",
                    "✔ MIC-Prozess abgeschlossen! Erstellte Dateien:"
                )))
                self.after(0, lambda: self._log(logbox, f"   📝 Word (.docx): {docx_path}"))
                self.after(0, lambda: self._log(logbox, f"   📄 TXT (.txt): {txt_path}"))
                self.after(0, lambda: self._log(logbox, f"   🎬 SRT (.srt): {srt_path}"))
                self.after(0, lambda: self._log(logbox, f"   🌐 WebVTT (.vtt): {vtt_path}"))
                open_path_crossplatform(docx_path)

            # =========================================================================
            # 3. SEGMENT: GLOBE (Video Çeviri Stüdyosu — Çoklu Hedef Dil, 42 Krk/2 Satır, SRT/VTT/MP4/Çift Dilli Word)
            # =========================================================================
            elif mode == "tool_video_cevir":
                self.after(0, lambda: self._log(logbox, self.L(
                    "[2] GLOBE: Video/Ses yerel olarak deşifre ediliyor...",
                    "[2] GLOBE: Transcribing video/audio locally...",
                    "[2] GLOBE: Video/Audio wird lokal transkribiert..."
                )))
                raw_segments, detected_lang = self._transcribe_media(filepath, src, logbox, verbatim=False)
                src_code = LANG_MAP.get(src, "auto")
                if src_code == "auto":
                    src_code = detected_lang

                # Enforce GLOBE Subtitle Standards (max 42 chars/line, max 2 lines, 1s-7s duration)
                self.after(0, lambda: self._log(logbox, self.L(
                    "[3] Altyazı standartları uygulanıyor (Max 42 karakter/satır, max 2 satır, 1-7 sn süre)...",
                    "[3] Applying subtitle standards (Max 42 chars/line, max 2 lines, 1-7s duration)...",
                    "[3] Untertitelstandards werden angewendet (Max. 42 Zeichen/Zeile, max. 2 Zeilen, 1-7s Dauer)..."
                )))
                std_segments = enforce_subtitle_rules(raw_segments, max_chars_per_line=42, max_lines=2, min_dur=1.0, max_dur=7.0)

                # Pre-translation Editor with Video Frame Preview & Audio Player
                edited_src_segments = self.open_interactive_segment_editor_sync(
                    std_segments,
                    media_path=filepath,
                    title_text=self.L(
                        f"GLOBE Aşama 1: Kaynak Altyazı & Video Önizleme ({src_code.upper()})",
                        f"GLOBE Stage 1: Source Subtitles & Video Preview ({src_code.upper()})",
                        f"GLOBE Stufe 1: Ausgangs-Untertitel & Videovorschau ({src_code.upper()})"
                    ),
                    desc_text=self.L(
                        "Çeviri öncesi kaynak altyazıları video önizlemesi ve ses oynatıcı ile kontrol edin.",
                        "Review source subtitles with video frame preview and audio player before translation.",
                        "Prüfen Sie die Ausgangs-Untertitel vor der Übersetzung mit Videovorschau und Audio-Player."
                    ),
                )

                # Save source SRT and VTT inside this GLOBE project folder
                proj_dir = self._create_project_dir(workspace_dir, "GLOBE", base_name, filepath, custom_project_name=custom_proj)
                src_srt_path = os.path.join(proj_dir, f"{base_name}_GLOBE_Kaynak_{src_code}.srt")
                src_vtt_path = os.path.join(proj_dir, f"{base_name}_GLOBE_Kaynak_{src_code}.vtt")
                write_srt_file(edited_src_segments, src_srt_path)
                write_vtt_file(edited_src_segments, src_vtt_path)

                # Determine selected single target language
                tgt_sel = ctrls.get("globe_tgt_var").get() if "globe_tgt_var" in ctrls else self.user_settings.get("def_lang", "Turkish")
                selected_tgt_names = [tgt_sel] if tgt_sel else [self.user_settings.get("def_lang", "Turkish")]

                burn_mp4 = bool(ctrls.get("burn_mp4_var").get()) if "burn_mp4_var" in ctrls else True
                src_lines = [s["text"].replace("\n", " ").strip() for s in edited_src_segments]

                for tgt_name in selected_tgt_names:
                    t_code = LANG_MAP.get(tgt_name, "tr")
                    self.after(0, lambda tn=tgt_name, tc=t_code: self._log(logbox, self.L(
                        f"[4] GLOBE Doğrudan Çapraz Çeviri ({src_code.upper()} ➔ {tc.upper()} - {tn})...",
                        f"[4] GLOBE Direct Cross-Translation ({src_code.upper()} ➔ {tc.upper()} - {tn})...",
                        f"[4] GLOBE Direktübersetzung ({src_code.upper()} ➔ {tc.upper()} - {tn})..."
                    )))
                    t_lines = self._translate_segments_contextual(
                        [{"text": ln} for ln in src_lines],
                        src_code,
                        t_code,
                        tgt_name,
                        logbox,
                        label_prefix=f"GLOBE [{tgt_name}]",
                    )

                    raw_tgt_segs = []
                    for i, s in enumerate(edited_src_segments):
                        raw_tgt_segs.append({
                            "start": s["start"],
                            "end": s["end"],
                            "text": t_lines[i] if i < len(t_lines) else s["text"],
                        })
                    # Enforce 42 chars / 2 lines on translated text too
                    std_tgt_segs = enforce_subtitle_rules(raw_tgt_segs, max_chars_per_line=42, max_lines=2, min_dur=1.0, max_dur=7.0)

                    # Post-translation Editor with Video Preview
                    edited_tgt_segs = self.open_interactive_segment_editor_sync(
                        std_tgt_segs,
                        media_path=filepath,
                        title_text=self.L(
                            f"GLOBE Aşama 2: Çevrilmiş Altyazı Kontrolü ({tgt_name})",
                            f"GLOBE Stage 2: Review Translated Subtitles ({tgt_name})",
                            f"GLOBE Stufe 2: Übersetzte Untertitel prüfen ({tgt_name})"
                        ),
                        desc_text=self.L(
                            f"{tgt_name} altyazılarını dışa aktarmadan ve videoya gömmeden önce kontrol edin.",
                            f"Review the {tgt_name} subtitles before exporting and burning into the video.",
                            f"Prüfen Sie die {tgt_name}-Untertitel vor dem Exportieren und Einbrennen ins Video."
                        ),
                    )

                    out_srt = os.path.join(proj_dir, f"{base_name}_GLOBE_{t_code}.srt")
                    out_vtt = os.path.join(proj_dir, f"{base_name}_GLOBE_{t_code}.vtt")
                    out_bi_docx = os.path.join(proj_dir, f"{base_name}_GLOBE_Cift_Dilli_{src_code}_{t_code}.docx")

                    write_srt_file(edited_tgt_segs, out_srt)
                    write_vtt_file(edited_tgt_segs, out_vtt)
                    save_bilingual_word_doc(
                        edited_src_segments,
                        t_lines,
                        src_code.upper(),
                        tgt_name,
                        out_bi_docx,
                        title_text=f"GLOBE Bilingual Video Transcript ({src_code.upper()} - {tgt_name})",
                    )

                    self.after(0, lambda p=out_srt: self._log(logbox, f"   🎬 SRT: {p}"))
                    self.after(0, lambda p=out_vtt: self._log(logbox, f"   🌐 VTT: {p}"))
                    self.after(0, lambda p=out_bi_docx: self._log(logbox, f"   📝 Word (.docx): {p}"))

                    ext = filepath.lower().rsplit(".", 1)[-1]
                    if burn_mp4 and ext in ("mp4", "mov", "mkv", "webm", "avi"):
                        self.after(0, lambda tn=tgt_name: self._log(logbox, self.L(
                            f"[5] {tn} altyazısı videoya gömülüyor (.mp4)...",
                            f"[5] Burning {tn} subtitles into video (.mp4)...",
                            f"[5] {tn}-Untertitel werden in das Video eingebrannt (.mp4)..."
                        )))
                        out_vid = os.path.join(proj_dir, f"{base_name}_GLOBE_{t_code}.mp4")
                        srt_esc = out_srt.replace("\\", "/").replace(":", "\\:")

                        f_size = self.user_settings.get("sub_size", "20")
                        pos = "8" if self.user_settings.get("sub_pos", "Bottom") == "Top" else "2"
                        style_name = self.user_settings.get("sub_style", "Classic White")
                        style_str = f"FontSize={f_size},Alignment={pos},PrimaryColour=&H00FFFFFF,OutlineColour=&H00000000,BorderStyle=1,Outline=1,Shadow=1"
                        if style_name == "Yellow Outlined":
                            style_str = f"FontSize={f_size},Alignment={pos},PrimaryColour=&H0000FFFF,OutlineColour=&H00000000,BorderStyle=1,Outline=3,Shadow=2,FontName=Arial,Bold=1"
                        elif style_name == "Black Box":
                            style_str = f"FontSize={f_size},Alignment={pos},PrimaryColour=&H00FFFFFF,BackColour=&H80000000,BorderStyle=3,Outline=4,Shadow=0"

                        vf_arg = f"subtitles='{srt_esc}':force_style='{style_str}'"
                        creationflags = 0x08000000 if os.name == "nt" else 0
                        ff_cmd = ["ffmpeg", "-y", "-i", filepath, "-vf", vf_arg, "-c:v", "libx264", "-preset", "ultrafast", "-c:a", "aac", "-b:a", "192k", out_vid]
                        proc = subprocess.Popen(
                            ff_cmd,
                            stdout=subprocess.DEVNULL,
                            stderr=subprocess.PIPE,
                            universal_newlines=True,
                            encoding="utf-8",
                            errors="replace",
                            creationflags=creationflags,
                        )
                        total_dur = max(1.0, float(edited_tgt_segs[-1]["end"])) if edited_tgt_segs else 1.0
                        last_pct_logged = -1
                        buf = ""
                        while True:
                            if getattr(self, "cancel_requested", False):
                                try:
                                    proc.terminate()
                                except Exception:
                                    pass
                                raise RuntimeError("__USER_CANCELLED__")
                            ch = proc.stderr.read(1) if proc.stderr else ""
                            if not ch:
                                if proc.poll() is not None:
                                    break
                                continue
                            if ch in ("\r", "\n"):
                                line = buf.strip()
                                buf = ""
                                if line:
                                    m_dur = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", line)
                                    if m_dur:
                                        total_dur = max(1.0, int(m_dur.group(1)) * 3600 + int(m_dur.group(2)) * 60 + float(m_dur.group(3)))
                                    m_tm = re.search(r"time=(\d+):(\d+):(\d+(?:\.\d+)?)", line)
                                    if m_tm:
                                        cur_s = int(m_tm.group(1)) * 3600 + int(m_tm.group(2)) * 60 + float(m_tm.group(3))
                                        pct = min(99, max(0, int((cur_s / total_dur) * 100)))
                                        ctrls["busy_base_msg"] = self.L(
                                            f"🎥 {tgt_name} altyazı gömülüyor... %{pct}",
                                            f"🎥 Burning {tgt_name} subtitles... {pct}%",
                                            f"🎥 {tgt_name}-Untertitel werden eingebrannt... {pct}%",
                                        )
                                        if pct >= last_pct_logged + 10:
                                            last_pct_logged = (pct // 10) * 10
                                            self.after(0, lambda p=pct: self._log(logbox, self.L(
                                                f"   -> 🎥 Video Altyazı Gömme (MP4 Burn): %{p}",
                                                f"   -> 🎥 Video Subtitle Burning (MP4): {p}%",
                                                f"   -> 🎥 Video-Untertitel einbrennen (MP4): {p}%",
                                            )))
                            else:
                                buf += ch
                        rc = proc.wait()
                        if rc == 0 and os.path.exists(out_vid):
                            self.after(0, lambda: self._log(logbox, self.L(
                                "   -> 🎥 Video Altyazı Gömme (MP4 Burn): %100",
                                "   -> 🎥 Video Subtitle Burning (MP4): 100%",
                                "   -> 🎥 Video-Untertitel einbrennen (MP4): 100%",
                            )))
                            self.after(0, lambda p=out_vid: self._log(logbox, f"   🎥 MP4 Video: {p}"))
                        else:
                            self.after(0, lambda code=rc: self._log(logbox, self.L(
                                f"   ⚠️ MP4 video oluşturulamadı (FFmpeg hata kodu: {code}). SRT/VTT/Word dosyaları kaydedildi.",
                                f"   ⚠️ MP4 video export failed (FFmpeg exit {code}). SRT/VTT/Word files were saved.",
                                f"   ⚠️ MP4-Export fehlgeschlagen (FFmpeg-Code {code}). SRT/VTT/Word wurden gespeichert.",
                            )))

                self.after(0, lambda: self._log(logbox, self.L(
                    "✔ GLOBE İşlemi Başarıyla Tamamlandı!",
                    "✔ GLOBE Process Completed Successfully!",
                    "✔ GLOBE-Prozess erfolgreich abgeschlossen!"
                )))

            # =========================================================================
            # 4. SEGMENT: FIELD (Araştırmacılar & Saha Araç Kutusu — Diarization, Anonimleştirme, Saha Notu, NVivo/MAXQDA)
            # =========================================================================
            elif mode == "tool_ai_rapor":
                sel_model_lbl = ctrls.get("f_model").get() if "f_model" in ctrls else "Hassas (large-v3-turbo)"
                model_size = "medium" if "medium" in sel_model_lbl.lower() else "large-v3-turbo"
                mark_pauses = bool(ctrls.get("f_pause_chk").get()) if "f_pause_chk" in ctrls else False

                self.after(0, lambda ms=model_size: self._log(logbox, self.L(
                    f"[2] FIELD: Araştırma kaydı birebir deşifre ediliyor (Model: {ms})...",
                    f"[2] FIELD: Transcribing research recording verbatim (Model: {ms})...",
                    f"[2] FIELD: Forschungsaufnahme wird wortgetreu transkribiert (Modell: {ms})..."
                )))
                raw_segments, detected_lang = self._transcribe_media(filepath, src, logbox, verbatim=True, model_size=model_size)

                num_spks = int(ctrls.get("f_spks").get()) if "f_spks" in ctrls else 2
                p_code = ctrls.get("f_pcode").get().strip() if "f_pcode" in ctrls else "P01"
                interviewer_lbl = ctrls.get("f_inter").get().strip() if "f_inter" in ctrls else "Görüşmeci"

                self.after(0, lambda n=num_spks: self._log(logbox, self.L(
                    f"[3] FIELD: Yapay zeka ses imzası (Neural Diarization) ile {n} konuşmacı kelime düzeyinde ayrıştırılıyor...",
                    f"[3] FIELD: Separating {n} speakers at word-level via Neural Speaker Diarization...",
                    f"[3] FIELD: {n} Sprecher werden per Neural Speaker Diarization auf Wortebene getrennt..."
                )))
                default_labels = ["Konuşmacı 1", "Konuşmacı 2", "Konuşmacı 3", "Konuşmacı 4", "Konuşmacı 5", "Konuşmacı 6"][:num_spks]
                diarized_segments = acoustic_diarize_segments(
                    filepath,
                    raw_segments,
                    num_speakers=num_spks,
                    speaker_labels=default_labels,
                    mark_pauses=mark_pauses,
                )

                anon_candidates = []
                ai_suggestions = []
                if getattr(self, "cancel_requested", False):
                    raise RuntimeError("__USER_CANCELLED__")

                ed_segments = diarized_segments
                ed_suggestions = ai_suggestions
                ed_anons = anon_candidates

                total_dur_sec = ed_segments[-1]["end"] if ed_segments else 0.0
                metadata = {
                    "date": ctrls.get("f_date").get().strip() if "f_date" in ctrls else "-",
                    "location": ctrls.get("f_loc").get().strip() if "f_loc" in ctrls else "-",
                    "participant_code": p_code,
                    "interviewer": interviewer_lbl,
                    "duration": format_ts_hms(total_dur_sec),
                    "context": ctrls.get("f_ctx").get().strip() if "f_ctx" in ctrls else "-",
                }

                translated_lines = None
                tgt_lang_label = None
                if ctrls.get("f_tr_chk") and ctrls["f_tr_chk"].get():
                    tgt_lang_label = ctrls.get("f_tr_tgt").get() if "f_tr_tgt" in ctrls else "English"
                    tgt_code = LANG_MAP.get(tgt_lang_label, "en")
                    self.after(0, lambda: self._log(logbox, self.L(
                        f"[5.5] FIELD: Metin bağlamsal AI ile {tgt_lang_label} diline çevriliyor...",
                        f"[5.5] FIELD: Translating transcript contextually into {tgt_lang_label}...",
                        f"[5.5] FIELD: Transkript wird kontextbezogen in {tgt_lang_label} übersetzt..."
                    )))
                    translated_lines = self._translate_segments_contextual(
                        ed_segments,
                        detected_lang,
                        tgt_code,
                        tgt_lang_label,
                        logbox,
                        label_prefix="FIELD",
                    )

                self.after(0, lambda: self._log(logbox, self.L(
                    "[6] FIELD Çıktıları (Birebir Word, Okunabilir Word, NVivo/MAXQDA/ATLAS.ti) üretiliyor...",
                    "[6] Generating FIELD Outputs (Verbatim Word, Readable Word, NVivo/MAXQDA/ATLAS.ti)...",
                    "[6] FIELD-Ausgaben (Wortgetreu Word, Lesbar Word, NVivo/MAXQDA/ATLAS.ti) werden erstellt..."
                )))
                _fp_panel = ctrls.get("_field_studio_panel")
                _is_auto_proj = (not custom_proj) or str(custom_proj).startswith(("Otomatik", "Auto", "Automatisch"))
                if _fp_panel is not None and _is_auto_proj:
                    proj_dir = _fp_panel.mgr.project_dir
                else:
                    proj_dir = self._create_project_dir(workspace_dir, "FIELD", f"{p_code}_{base_name}" if p_code else base_name, filepath, custom_project_name=custom_proj)
                iv_out_dir = proj_dir
                quote_docx_p = ""
                prof_docx_p = ""
                prof_xlsx_p = ""
                try:
                    from ilber_field_project import FieldProjectManager
                    fmgr = _fp_panel.mgr if (_fp_panel is not None and os.path.normpath(_fp_panel.mgr.project_dir) == os.path.normpath(proj_dir)) else FieldProjectManager(proj_dir)
                    fmgr.data["language"] = src if src else "Auto"
                    fmgr.data["speaker_count"] = num_spks
                    src_bname = os.path.basename(filepath)
                    existing_iv = next((iv for iv in fmgr.data.get("interviews", []) if os.path.basename(iv.get("audio_rel", "")) == src_bname), None)
                    if existing_iv is not None:
                        iv_rec = existing_iv
                        actual_code = (iv_rec.get("participant_codes") or [fmgr.next_participant_code()])[0]
                    else:
                        actual_code = p_code.strip().upper() if p_code and p_code.strip() else fmgr.next_participant_code()
                        if actual_code in fmgr.data.get("participants", {}) and any(actual_code in iv.get("participant_codes", []) for iv in fmgr.data.get("interviews", [])):
                            actual_code = fmgr.next_participant_code()
                        iv_rec = fmgr.add_interview_record(filepath, [actual_code], num_spks)
                    iv_rec["status"] = "ready"
                    iv_out_dir = fmgr.abs_path(iv_rec["folder_rel"])
                    if "Manuel Profil Notu" not in fmgr.data.get("profile_fields", []):
                        fmgr.data.setdefault("profile_fields", []).append("Manuel Profil Notu")
                    fmgr.ensure_participant(actual_code)
                    fmgr.data["participants"][actual_code]["consent"] = ctrls.get("f_consent").get() if "f_consent" in ctrls else "Onam Alındı"
                    fmgr.data["participants"][actual_code]["fields"] = {
                        "Yaş": ctrls.get("f_age").get().strip() if "f_age" in ctrls else "",
                        "Cinsiyet": ctrls.get("f_gender").get().strip() if "f_gender" in ctrls else "",
                        "Meslek / Rol": ctrls.get("f_job").get().strip() if "f_job" in ctrls else "",
                        "Eğitim": ctrls.get("f_edu").get().strip() if "f_edu" in ctrls else "",
                        "Bölge / Mahalle": metadata.get("location", ""),
                        "Manuel Profil Notu": ctrls.get("f_extra_prof").get().strip() if "f_extra_prof" in ctrls else "",
                    }
                    iv_blocks = [
                        {
                            "start": float(s.get("start", 0.0)),
                            "end": float(s.get("end", 0.0)),
                            "speaker": str(s.get("speaker", "")),
                            "text": str(s.get("text", "")).strip(),
                            "low_conf_words": list(s.get("low_conf_words", [])),
                            "is_quote": bool(s.get("is_quote", False)),
                            "quote_theme": str(s.get("quote_theme", "")).strip(),
                            "note": str(s.get("note", "")).strip(),
                        }
                        for s in ed_segments
                    ]
                    iv_rec["status"] = "ready"
                    iv_rec["field_export_base"] = base_name
                    iv_rec["field_metadata"] = dict(metadata)
                    fmgr.save_interview_transcript(iv_rec, iv_blocks, general_note=metadata.get("context", ""))
                    if _fp_panel is not None:
                        self.after(0, lambda p=_fp_panel: p.refresh_all(skip_studio_reload=True))
                    quote_docx_p = fmgr.export_interview_quotes_docx(iv_rec, iv_blocks)
                    prof_docx_p, prof_xlsx_p = fmgr.export_participant_profiles()
                    # Advance participant code box for the next recording
                    next_c = fmgr.next_participant_code()
                    if "f_pcode" in ctrls:
                        self.after(0, lambda nc=next_c: (ctrls["f_pcode"].delete(0, "end"), ctrls["f_pcode"].insert(0, nc)))
                except Exception:
                    pass
                paths = export_field_outputs(
                    workspace_dir=workspace_dir,
                    base_name=base_name,
                    metadata=metadata,
                    segments=ed_segments,
                    suggestions=ed_suggestions,
                    anon_candidates=ed_anons,
                    translated_lines=translated_lines,
                    tgt_lang_label=tgt_lang_label,
                    output_dir=iv_out_dir,
                )

                self.after(0, lambda: self._log(logbox, self.L(
                    "✔ FIELD Araştırma Paketi Hazır! Proje Klasörüne Kaydedilen Dosyalar:",
                    "✔ FIELD Research Package Ready! Saved to Project Folder:",
                    "✔ FIELD Forschungspaket bereit! Im Projektordner gespeichert:"
                )))
                self.after(0, lambda: self._log(logbox, f"   📘 1. Deşifre (.docx): {paths['verbatim_docx']}"))
                self.after(0, lambda: self._log(logbox, f"   📗 2. Okunabilir (.docx): {paths['readable_docx']}"))
                self.after(0, lambda: self._log(logbox, f"   📊 3. NVivo / MAXQDA (.txt): {paths['qda_txt']}"))
                if quote_docx_p:
                    self.after(0, lambda p=quote_docx_p: self._log(logbox, f"   ⭐ 4. Alıntılar (.docx): {p}"))
                if prof_docx_p:
                    self.after(0, lambda p=prof_docx_p, x=prof_xlsx_p: self._log(logbox, f"   👥 5. Katılımcı Profilleri: {p} | {x}"))

            # =========================================================================
            # 2. SEGMENT: EDU — FORMAT KORUMALI & TERİM SÖZLÜĞÜ DESTEKLİ BELGE ÇEVİRİCİ
            # =========================================================================
            elif mode == "tool_ai_ozet":
                import importlib
                import ilber_core_utils as _icu
                importlib.reload(_icu)
                ext = filepath.lower().rsplit(".", 1)[-1] if "." in filepath else ""
                if ext not in ("docx", "pptx", "xlsx", "txt"):
                    self.after(0, lambda e=ext: self._log(logbox, self.L(
                        f"❌ Desteklenmeyen dosya formatı (.{e}). DOC modülünde Word (.docx), PowerPoint (.pptx), Excel (.xlsx) ve Metin (.txt) belgeleri desteklenmektedir.",
                        f"❌ Unsupported format (.{e}). Currently DOC supports Word (.docx), PowerPoint (.pptx), Excel (.xlsx), and Text (.txt) documents.",
                        f"❌ Nicht unterstütztes Format (.{e}). Derzeit unterstützt DOC .docx, .pptx, .xlsx und .txt."
                    )))
                    return

                tgt_name = ctrls.get("edu_tgt_var").get() if "edu_tgt_var" in ctrls else self.user_settings.get("def_lang", "Turkish")
                tgt_code = LANG_MAP.get(tgt_name, "tr")
                if tgt_code == "ocr_only":
                    tgt_code = "tr"
                src_code = LANG_MAP.get(src, "auto")

                # Load optional glossary (from file and/or inline entry)
                g_file = ctrls.get("glossary_file_var").get().strip() if "glossary_file_var" in ctrls else ""
                g_inline = ctrls.get("glossary_inline_entry").get().strip() if "glossary_inline_entry" in ctrls else ""
                use_hq_ai = bool(ctrls.get("edu_hq_var").get()) if "edu_hq_var" in ctrls else True

                glossary_dict = _icu.load_glossary_terms(g_file, g_inline)
                if glossary_dict:
                    sample_pairs = ", ".join([f"{k} ➔ {v}" for k, v in list(glossary_dict.items())[:6]])
                    self.after(0, lambda cnt=len(glossary_dict), sp=sample_pairs: self._log(logbox, self.L(
                        f"📚 [1] Terim Sözlüğü Yüklendi: {cnt} özel terim aktif ({sp}{'...' if cnt > 6 else ''})",
                        f"📚 [1] Terminology Glossary Loaded: {cnt} custom terms active ({sp}{'...' if cnt > 6 else ''})",
                        f"📚 [1] Fachglossar geladen: {cnt} Fachbegriffe aktiv ({sp}{'...' if cnt > 6 else ''})"
                    )))
                else:
                    self.after(0, lambda: self._log(logbox, self.L(
                        "ℹ️ [1] Terim sözlüğü yüklenmedi — Sözlüksüz doğrudan yüksek kaliteli işlem uygulanıyor.",
                        "ℹ️ [1] No glossary loaded — Running direct high-quality processing without glossary.",
                        "ℹ️ [1] Kein Glossar geladen — Direkte Verarbeitung ohne Glossar."
                    )))

                self.after(0, lambda e=ext.upper(), tn=tgt_name: self._log(logbox, self.L(
                    f"📄 [2] {e} belgesi okunuyor ve orijinal sayfa/tablo/stil yapısı korunarak {tn} diline çevriliyor...",
                    f"📄 [2] Reading {e} document and translating into {tn} while preserving original layout, tables, and styles...",
                    f"📄 [2] {e}-Dokument wird gelesen und unter Beibehaltung des Originalformats in {tn} übersetzt..."
                )))

                def _detect_source_lang_from_texts(sample_texts):
                    return _icu.detect_document_source_lang(sample_texts, src_code=src_code, tgt_code=tgt_code)

                def _batch_translate_doc(texts_list):
                    actual_src = _detect_source_lang_from_texts(texts_list)
                    self.after(0, lambda s_c=actual_src, t_c=tgt_code, n_seg=len(texts_list): self._log(logbox, self.L(
                        f"      ✓ Algılanan Kaynak Dil: {s_c.upper()} ➔ Hedef Dil: {t_c.upper()} (Toplam {n_seg} metin bloğu)",
                        f"      ✓ Detected Source Language: {s_c.upper()} ➔ Target: {t_c.upper()} ({n_seg} text blocks)",
                        f"      ✓ Erkannte Ausgangssprache: {s_c.upper()} ➔ Ziel: {t_c.upper()} ({n_seg} Textblöcke)"
                    )))

                    def _m2m_runner(arr, sc, tc):
                        if (sc, tc) in (("en", "tr"), ("tr", "en")):
                            return self._translate_lines_opus_mt(arr, sc, tc, logbox, label_prefix="DOC")
                        if sc in ("ar", "ru", "zh", "ja", "ko") or tc in ("ar", "ru", "zh", "ja", "ko"):
                            return self._translate_lines_m2m100(arr, sc, tc, logbox, label_prefix="DOC")
                        return self._translate_segments_contextual(
                            [{"text": ln} for ln in arr],
                            sc,
                            tc,
                            tgt_name,
                            logbox,
                            label_prefix="DOC",
                        )

                    def _polish_log(pct):
                        self.after(0, lambda p=pct: self._log(logbox, self.L(
                            f"      -> ✨ AI Cümle Akıcılığı & Terim Sözlüğü Redaksiyonu: %{p}",
                            f"      -> ✨ AI Fluency & Terminology Polishing: {p}%",
                            f"      -> ✨ KI-Stil- & Glossar-Feinschliff: {p}%"
                        )))

                    draft_translations = _icu.translate_texts_high_quality(
                        texts=texts_list,
                        src_code=actual_src,
                        tgt_code=tgt_code,
                        glossary_dict=glossary_dict,
                        m2m_translate_fn=_m2m_runner,
                        llm_fn=self._run_llm if use_hq_ai else None,
                        use_llm_polish=use_hq_ai,
                        log_fn=_polish_log,
                    )

                    open_editor = bool(ctrls.get("edu_edit_var").get()) if "edu_edit_var" in ctrls else True
                    if open_editor and texts_list:
                        self.after(0, lambda: self._log(logbox, self.L(
                            "✏️ [3] Nihai belge oluşturulmadan önce Kontrol & Düzenleme Ekranı açılıyor (Lütfen açılan pencerede kontrol edip '✓ Onayla ve Nihai Belgeyi Oluştur' butonuna basın)...",
                            "✏️ [3] Opening Pre-Export Review & Editor Screen (Please review and click '✓ Approve & Generate Final Document')...",
                            "✏️ [3] Bearbeitungsfenster vor der Dokumenterstellung wird geöffnet..."
                        )))
                        draft_translations = self.open_doc_translation_editor_sync(
                            source_texts=texts_list,
                            translated_texts=draft_translations,
                            doc_name=f"{base_name}.{ext}",
                        )
                    return draft_translations

                proj_dir = self._create_project_dir(workspace_dir, "EDU", base_name, filepath, custom_project_name=custom_proj)
                out_filename = f"{base_name}_EDU_Ceviri_{tgt_code.upper()}.{ext}"
                out_path = os.path.join(proj_dir, out_filename)

                if ext == "docx":
                    count_seg, preview_pairs = _icu.translate_docx_preserve_format(filepath, out_path, _batch_translate_doc)
                elif ext == "pptx":
                    count_seg, preview_pairs = _icu.translate_pptx_preserve_format(filepath, out_path, _batch_translate_doc)
                elif ext == "xlsx":
                    count_seg, preview_pairs = _icu.translate_xlsx_preserve_format(filepath, out_path, _batch_translate_doc)
                else:
                    count_seg, preview_pairs = _icu.translate_txt_preserve_format(filepath, out_path, _batch_translate_doc)

                if preview_pairs:
                    preview_lines = []
                    for idx_p, (s_p, t_p) in enumerate(preview_pairs[:10], 1):
                        s_short = s_p[:140] + ("..." if len(s_p) > 140 else "")
                        t_short = t_p[:140] + ("..." if len(t_p) > 140 else "")
                        if s_short == t_short:
                            preview_lines.append(f"  [{idx_p}] {t_short}")
                        else:
                            preview_lines.append(f"  [{idx_p}] {s_short}\n       ➔ {t_short}")
                    joined_prev = "\n".join(preview_lines)
                    self.after(0, lambda jp=joined_prev: self._log(logbox, self.L(
                        f"\n📄 SONUÇ ÖNİZLEMESİ (İlk Bölümler):\n--------------------------------------------------\n{jp}\n--------------------------------------------------",
                        f"\n📄 OUTPUT PREVIEW (First Segments):\n--------------------------------------------------\n{jp}\n--------------------------------------------------",
                        f"\n📄 ERGEBNISVORSCHAU:\n--------------------------------------------------\n{jp}\n--------------------------------------------------"
                    )))

                self.after(0, lambda c=count_seg, e=ext.upper(): self._log(logbox, self.L(
                    f"\n✔ DOC Format Korumalı Belge Çevirisi Tamamlandı! ({c} bölüm çevrildi · Giriş: .{ext} ➔ Çıkış: .{ext})",
                    f"\n✔ DOC Format-Preserving Document Translation Completed! ({c} segments translated · Input: .{ext} ➔ Output: .{ext})",
                    f"\n✔ DOC Formatgetreue Dokumentübersetzung abgeschlossen! ({c} Abschnitte · .{ext} ➔ .{ext})"
                )))
                self.after(0, lambda p=out_path, e=ext.upper(): self._log(logbox, f"   📁 {e} Çıktı Dosyası: {p}"))
                open_path_crossplatform(out_path)

            elif mode == "tool_ai_chat":
                ext = filepath.lower().rsplit(".", 1)[-1]
                if ext in ("png", "jpg", "jpeg", "bmp", "webp"):
                    self.after(0, lambda: self._log(logbox, self.L(
                        "[2] Görsel / ekran görüntüsü üzerindeki metin ve sorular okunuyor...",
                        "[2] Reading text and questions from image / screenshot...",
                        "[2] Text und Fragen aus Bild / Screenshot werden gelesen..."
                    )))
                    transcript_text = extract_text_from_image_offline(filepath)
                elif ext == "pdf":
                    self.after(0, lambda: self._log(logbox, self.L(
                        "[2] PDF belgesi okunuyor...",
                        "[2] Reading PDF document...",
                        "[2] PDF-Dokument wird gelesen..."
                    )))
                    import pdfplumber
                    pdf_text = []
                    with pdfplumber.open(filepath) as pdf:
                        for idx, page in enumerate(pdf.pages):
                            pt = page.extract_text()
                            if pt and len(pt.strip()) >= 15:
                                pdf_text.append(pt)
                            else:
                                try:
                                    tmp_img_path = os.path.join(TEMP_DIR, f"pdf_page_ocr_{idx}.png")
                                    page.to_image(resolution=200).save(tmp_img_path, format="PNG")
                                    ocr_pt = extract_text_from_image_offline(tmp_img_path)
                                    if ocr_pt:
                                        pdf_text.append(ocr_pt)
                                except Exception:
                                    if pt:
                                        pdf_text.append(pt)
                    transcript_text = "\n".join(pdf_text)
                else:
                    self.after(0, lambda: self._log(logbox, self.L(
                        "[2] Medya dosyası deşifre edilerek hafızaya alınıyor...",
                        "[2] Transcribing media file into memory...",
                        "[2] Mediendatei wird transkribiert und ins Gedächtnis geladen..."
                    )))
                    segs, _ = self._transcribe_media(filepath, src, logbox, verbatim=False)
                    transcript_text = "\n".join([f"[{format_ts_hms(s['start'])}] {s['text']}" for s in segs])

                self.video_context = transcript_text
                self.chat_history = []
                preview_txt = (transcript_text or "").strip()
                if preview_txt:
                    short_preview = preview_txt[:1200] + ("..." if len(preview_txt) > 1200 else "")
                    self.after(0, lambda p=short_preview: self._log(logbox, self.L(
                        f"\n📄 OKUNAN İÇERİK ÖNİZLEMESİ:\n--------------------------------------------------\n{p}\n--------------------------------------------------",
                        f"\n📄 EXTRACTED CONTENT PREVIEW:\n--------------------------------------------------\n{p}\n--------------------------------------------------",
                        f"\n📄 VORSCHAU DES GELESENEN INHALTS:\n--------------------------------------------------\n{p}\n--------------------------------------------------"
                    )))
                    self.after(0, lambda: self._log(logbox, "\n=================================================="))
                    self.after(0, lambda: self._log(logbox, self.L(
                        " ✔ İÇERİK HAFIZAYA ALINDI!",
                        " ✔ CONTENT MEMORIZED!",
                        " ✔ INHALT INS GEDÄCHTNIS GELADEN!"
                    )))
                    self.after(0, lambda: self._log(logbox, self.L(
                        " Artık aşağıdaki sohbet kutusundan soru sorabilir veya '🧠 Soruyu Adım Adım Çöz & Açıkla' butonuna basabilirsiniz.",
                        " You can now ask any question below or click '🧠 Solve & Explain Step-by-Step'.",
                        " Sie können nun unten Fragen stellen oder auf '🧠 Frage Schritt für Schritt lösen & erklären' klicken."
                    )))
                    self.after(0, lambda: self._log(logbox, "==================================================\n"))
                else:
                    self.after(0, lambda: self._log(logbox, self.L(
                        "\n⚠️ UYARI: Seçilen görsel üzerinde okunabilir bir metin bulunamadı. Lütfen soruyu tam çerçeve içine alarak tekrar kırpın veya '📋 Panodan Yapıştır' butonunu kullanın.\n",
                        "\n⚠️ WARNING: No readable text was found in the selected image. Please snip the full question area again or use '📋 Paste Image'.\n",
                        "\n⚠️ WARNUNG: Im ausgewählten Bild wurde kein lesbarer Text gefunden.\n"
                    )))


if __name__ == "__main__":
    import multiprocessing
    multiprocessing.freeze_support()
    if "--selftest" in sys.argv:
        import numpy as np
        wh = _lazy_import_whisper()
        import torch
        import llama_cpp
        from transformers import M2M100ForConditionalGeneration, M2M100Tokenizer
        t_arr = torch.from_numpy(np.zeros(16, dtype=np.float32))
        assert t_arr.shape[0] == 16, "torch.from_numpy bridge failed!"
        assert hasattr(M2M100ForConditionalGeneration, "from_pretrained"), "M2M100 class invalid!"
        ff_res = subprocess.run(["ffmpeg", "-version"], capture_output=True, text=True)
        assert ff_res.returncode == 0, f"Bundled ffmpeg failed: {ff_res.stderr}"
        print(f"[OK] SELFTEST PASSED | NumPy={np.__version__} | PyTorch={torch.__version__} | llama_cpp={llama_cpp.__version__} | FFmpeg=OK")
        sys.exit(0)

    app = ILBERTechV2()
    try:
        app.deiconify()
        app.lift()
        app.attributes("-topmost", True)
        app.after(600, lambda: app.attributes("-topmost", False))
        app.focus_force()
    except Exception:
        pass
    app.mainloop()

