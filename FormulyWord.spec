# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec file for FormulyWord."""
import os
import sys

block_cipher = None

SP = os.path.join(SPECPATH, 'venv', 'Lib', 'site-packages')

# pix2tex model data (weights, config, tokenizer)
pix2tex_model = os.path.join(SP, 'pix2tex', 'model')

a = Analysis(
    [os.path.join(SPECPATH, 'formula_to_word.py')],
    pathex=[SPECPATH],
    binaries=[],
    datas=[
        (pix2tex_model, os.path.join('pix2tex', 'model')),
        (os.path.join(SP, 'latex2mathml', 'unimathsymbols.txt'), 'latex2mathml'),
    ],
    hiddenimports=[
        # pix2tex and its dependencies
        'pix2tex', 'pix2tex.cli', 'pix2tex.model', 'pix2tex.utils',
        'pix2tex.dataset', 'pix2tex.dataset.latex2png',
        'pix2tex.models',
        # OCR model deps
        'timm', 'timm.models', 'timm.models.vision_transformer',
        'timm.models.helpers', 'timm.models._builder', 'timm.models._registry',
        'timm.layers', 'timm.data',
        'x_transformers', 'x_transformers.x_transformers',
        'x_transformers.autoregressive_wrapper',
        'albumentations', 'albumentations.augmentations',
        'albumentations.augmentations.transforms',
        'albumentations.augmentations.geometric',
        'albumentations.core', 'albumentations.core.transforms_interface',
        'einops', 'einops.layers', 'einops.layers.torch',
        'munch',
        'tokenizers',
        # LaTeX → Word pipeline
        'latex2mathml', 'latex2mathml.converter', 'latex2mathml.commands',
        'lxml', 'lxml.etree', 'lxml._elementpath',
        'docx', 'docx.opc', 'docx.opc.constants', 'docx.opc.package',
        'docx.opc.part', 'docx.opc.pkgwriter', 'docx.opc.phys_pkg',
        'docx.parts', 'docx.parts.document',
        # Image & preview
        'PIL', 'PIL.Image', 'PIL.ImageTk', 'PIL._tkinter_finder',
        'matplotlib', 'matplotlib.pyplot', 'matplotlib.backends.backend_agg',
        # PyTorch (CPU only)
        'torch', 'torch.nn', 'torch.nn.functional',
        'torch.utils', 'torch.utils.data',
        'torchvision', 'torchvision.transforms',
        'torchvision.transforms.functional',
        # Other
        'cv2',
        'Levenshtein',
        'yaml', 'pydantic',
        'numpy',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        # Exclude unused matplotlib backends
        'matplotlib.backends.backend_qt5agg',
        'matplotlib.backends.backend_tkagg',
        'matplotlib.backends.backend_wxagg',
        'matplotlib.backends.backend_gtk3agg',
        'PyQt5', 'PySide2', 'PySide6', 'PyQt6',
        # Other unnecessary
        'IPython', 'jupyter', 'notebook', 'sphinx',
        'pytest',
        'tkinter.test',
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='FormulyWord',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,   # windowed (no console)
    disable_windowed_traceback=False,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=False,
    name='FormulyWord',
)
