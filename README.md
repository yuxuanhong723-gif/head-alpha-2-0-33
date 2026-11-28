# Robotic Head α2 (Head_α2.0.33)

> 中文版说明见 [README.zh-CN.md](README.zh-CN.md).

An animatronic **robot head** engineering prototype, organised from the original `Head_2.0.33.zip` package and then analysed. It contains:

- a Windows **PySide6** control panel (PC side);
- **MicroPython** firmware for the mouth main controller, eye control and brow control;
- **EasyEDA Pro** projects for the eyes/brows/neck board and the mouth board;
- **Bambu Studio 3MF** print file and an STL collection of all parts;
- an analysis report, file inventory with SHA-256 hashes, architecture and print-plate diagrams, and the scripts used to produce them.

## Repository structure

```text
├─ archive/
│  ├─ Head_2.0.33.zip          # original package (SHA-256 B0299188…7506B37, 96,065,833 bytes)
│  └─ Head_α2.0.33/            # extracted original package
├─ source/Head_α2.0.33/        # working copy of the original files
│  ├─ Code/                    # PC control panel + MicroPython firmware (Mouth.py, eyes.py, Brows.py …)
│  ├─ Electronics (Open in EasyEDA)/   # EasyEDA Pro board projects (.epro)
│  └─ Printing and Assembly/   # BambuPrintfile.3mf, AllComponents.stl
├─ analysis/                   # analysis JSON, inventory CSV, architecture & print-plate PNGs (2026-07-30)
├─ outputs/                    # detailed technical report (DOCX)
└─ scratch/                    # analyze_project.py, build_report.py, report rendering helpers
```

## Known issues (from the analysis report)

This is an engineering prototype; do not power it up with all servos connected without checking first:

1. `Mouth.py` has a syntax error and cannot run as-is.
2. `Brows.py` auto-step parameters and some direct angle writes may drive servos into their end stops at high speed.
3. The `servo.py` module that the firmware depends on is not in the package; `eyes.py` also needs `picozero`.
4. The PC control panel hard-codes `COM16` and loads `image.png` via a relative path.
5. The 3MF has no G-code – re-slice for your printer and material.
6. Review the 5 V power path, common ground, connector current rating and servo peak current before powering up.

See the report in `outputs/` for the full issue list, GPIO mapping, electronics BOM, print settings, reproduction steps and fix roadmap.

## Tools & technologies

Python, PySide6, MicroPython (Raspberry Pi Pico-class boards), hobby servos, EasyEDA Pro, Bambu Studio, 3D printing (STL/3MF).

## Not included (file size limits)

- `Reference Assembly (Open with Microsoft 3D Viewer or Blender).obj` (≈163 MB, in both `archive/Head_α2.0.33/Printing and Assembly/` and `source/Head_α2.0.33/Printing and Assembly/`) – exceeds GitHub's 100 MB per-file limit. It is still contained (compressed) in `archive/Head_2.0.33.zip`.
