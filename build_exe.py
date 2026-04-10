"""
Build script for creating the .exe with PyInstaller.
Run: python build_exe.py
"""
import subprocess
import sys
import os

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
VENV_PYTHON = os.path.join(SCRIPT_DIR, "venv", "Scripts", "python.exe")
VENV_PYINSTALLER = os.path.join(SCRIPT_DIR, "venv", "Scripts", "pyinstaller.exe")
SITE_PACKAGES = os.path.join(SCRIPT_DIR, "venv", "Lib", "site-packages")

# pix2tex data files (model weights, config, tokenizer)
PIX2TEX_DIR = os.path.join(SITE_PACKAGES, "pix2tex")

# Collect pix2tex model data
datas = [
    (os.path.join(PIX2TEX_DIR, "model"), os.path.join("pix2tex", "model")),
]

# Build datas args
datas_args = []
for src, dst in datas:
    datas_args.extend(["--add-data", f"{src}{os.pathsep}{dst}"])

hidden_imports = [
    "pix2tex",
    "pix2tex.cli",
    "pix2tex.model",
    "pix2tex.utils",
    "pix2tex.dataset",
    "timm",
    "timm.models",
    "timm.models.vision_transformer",
    "timm.layers",
    "x_transformers",
    "x_transformers.x_transformers",
    "x_transformers.autoregressive_wrapper",
    "albumentations",
    "albumentations.augmentations",
    "albumentations.core",
    "latex2mathml",
    "latex2mathml.converter",
    "latex2mathml.commands",
    "lxml",
    "lxml.etree",
    "lxml._elementpath",
    "docx",
    "docx.opc",
    "docx.opc.constants",
    "docx.opc.package",
    "docx.opc.part",
    "docx.opc.pkgwriter",
    "docx.opc.phys_pkg",
    "docx.parts",
    "docx.parts.document",
    "PIL",
    "PIL.Image",
    "PIL.ImageTk",
    "matplotlib",
    "matplotlib.pyplot",
    "matplotlib.backends.backend_agg",
    "torch",
    "torch.nn",
    "torch.nn.functional",
    "torchvision",
    "torchvision.transforms",
    "einops",
    "munch",
    "Levenshtein",
    "tokenizers",
    "cv2",
]

hidden_args = []
for h in hidden_imports:
    hidden_args.extend(["--hidden-import", h])

cmd = [
    VENV_PYINSTALLER,
    "--noconfirm",
    "--onedir",        # onedir is faster to build and more reliable than onefile
    "--windowed",       # no console window (GUI app)
    "--name", "FormulyWord",
    "--icon", "NONE",
    *datas_args,
    *hidden_args,
    "--collect-submodules", "pix2tex",
    "--collect-submodules", "timm",
    "--collect-submodules", "x_transformers",
    "--collect-submodules", "albumentations",
    "--collect-submodules", "torch",
    "--collect-submodules", "latex2mathml",
    "--collect-submodules", "docx",
    "--collect-data", "pix2tex",
    "--collect-data", "latex2mathml",
    "--collect-data", "docx",
    os.path.join(SCRIPT_DIR, "formula_to_word.py"),
]

print("=" * 60)
print("Building FormulyWord.exe ...")
print("This may take 5-15 minutes.")
print("=" * 60)

result = subprocess.run(cmd, cwd=SCRIPT_DIR)
if result.returncode == 0:
    dist_dir = os.path.join(SCRIPT_DIR, "dist", "FormulyWord")
    print()
    print("=" * 60)
    print(f"SUCCESS! EXE is in: {dist_dir}")
    print(f"Main file: {os.path.join(dist_dir, 'FormulyWord.exe')}")
    print()
    print("To distribute: copy the entire 'FormulyWord' folder.")
    print("=" * 60)
else:
    print(f"BUILD FAILED with code {result.returncode}")
    sys.exit(1)
