# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_data_files
from PyInstaller.utils.hooks import collect_all

datas = [('C:\\Users\\lenovo\\AppData\\Local\\Programs\\Python\\Python311\\Lib\\site-packages\\customtkinter', 'customtkinter'), ('C:\\Users\\lenovo\\Desktop\\ilber\\icons', 'icons'), ('C:\\Users\\lenovo\\Desktop\\ilber\\ilber_logo.jpg', '.'), ('C:\\Users\\lenovo\\Desktop\\ilber\\ilber_logo.ico', '.'), ('C:\\Users\\lenovo\\Desktop\\ilber\\ilber_finans_terim_bankasi_TR-EN-DE.csv', '.'), ('C:\\Users\\lenovo\\Desktop\\ilber\\ilber_deyimler_TR-EN-DE.csv', '.'), ('C:\\Users\\lenovo\\Desktop\\ilber\\ilber_genel_terim_bankasi_25dil.csv', '.'), ('C:\\Users\\lenovo\\Desktop\\ilber\\diarization_models', 'diarization_models')]
binaries = []
hiddenimports = ['ilber_core_utils', 'ilber_ui_dialogs', 'ilber_license', 'ilber_field_project', 'ilber_field_inductive', 'torch', 'torchaudio', 'whisper', 'faster_whisper', 'ctranslate2', 'sherpa_onnx', 'sacremoses', 'transformers.models.marian', 'tiktoken', 'tiktoken_ext', 'tiktoken_ext.openai_public', 'transformers', 'sentencepiece', 'llama_cpp', 'docx', 'pptx', 'srt', 'pdfplumber', 'sounddevice', '_sounddevice_data', 'scipy.io.wavfile', 'translators']
datas += collect_data_files('whisper')
datas += collect_data_files('tiktoken_ext')
datas += collect_data_files('_sounddevice_data')
datas += collect_data_files('certifi')
datas += collect_data_files('pdfplumber')
tmp_ret = collect_all('faster_whisper')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('ctranslate2')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('sherpa_onnx')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]


a = Analysis(
    ['C:\\Users\\lenovo\\Desktop\\ilber\\ilber_v2.py'],
    pathex=['C:\\Users\\lenovo\\Desktop\\ilber'],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['fitz', 'pymupdf', 'onnxruntime', 'rapidocr_onnxruntime', 'winocr', 'winrt', 'torchvision', 'matplotlib', 'pandas', 'numba', 'llvmlite', 'openpyxl', 'tensorboard', 'notebook', 'IPython', 'pytest'],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='ILBERTech_Platform',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['C:\\Users\\lenovo\\Desktop\\ilber\\ilber_logo.ico'],
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='ILBERTech_Platform',
)
