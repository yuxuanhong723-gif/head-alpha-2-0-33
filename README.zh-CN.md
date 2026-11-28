# Robotic Head α2（Head_α2.0.33）

这是从 `Head_2.0.33.zip` 整理出的机器人头部工程原型项目，包含：

- Windows/PySide6 控制面板；
- MicroPython 嘴部主控、眼部控制与眉部控制程序；
- EasyEDA Pro 眼/眉/颈板和嘴板工程；
- Bambu Studio 3MF、STL 零件集合和 OBJ 参考装配模型。

## 目录

```text
head-alpha-2-0-33/
├─ README.md
├─ archive/
│  └─ Head_2.0.33.zip
├─ source/
│  └─ Head_α2.0.33/
├─ analysis/
│  ├─ head-alpha-2-0-33_analysis_2026-07-30.json
│  ├─ head-alpha-2-0-33_inventory_2026-07-30.csv
│  ├─ head-alpha-2-0-33_architecture_2026-07-30.png
│  └─ head-alpha-2-0-33_print-plates_2026-07-30.png
├─ outputs/
│  └─ head-alpha-2-0-33_project-report_final_2026-07-30.docx
└─ scratch/
   ├─ analyze_project.py
   ├─ build_report.py
   └─ report-render/
```

`source/` 保留原压缩包目录层级和文件内容；新增分析、报告和构建脚本与原始资产隔离。

## 原始包校验

- 文件：`archive/Head_2.0.33.zip`
- 大小：96,065,833 bytes
- SHA-256：`B0299188560504116F4B50A9DF35C5A7285E8A200BF6FD50E96E734FF7506B37`
- 解压后的原始文件：11 个，共 281,204,732 bytes

## 使用入口

- 详细技术报告：`outputs/head-alpha-2-0-33_project-report_final_2026-07-30.docx`
- 全量文件清单与 SHA-256：`analysis/head-alpha-2-0-33_inventory_2026-07-30.csv`
- 机器可读分析结果：`analysis/head-alpha-2-0-33_analysis_2026-07-30.json`
- 原始代码：`source/Head_α2.0.33/Code/`
- EasyEDA Pro 工程：`source/Head_α2.0.33/Electronics (Open in EasyEDA)/`
- 打印与装配文件：`source/Head_α2.0.33/Printing and Assembly/`

## 重要提示

当前包属于工程原型，不建议未经检查直接接满舵机上电：

1. `Mouth.py` 存在语法错误，当前无法执行。
2. `Brows.py` 的自动步进参数和部分直接写入角度可能造成舵机高速撞限位。
3. 固件依赖的 `servo.py` 未包含在压缩包中；`eyes.py` 还依赖 `picozero`。
4. PC 控制端硬编码 `COM16`，且用相对路径加载 `image.png`。
5. 3MF 不含 G-code，必须在目标打印机和材料配置下重新切片。
6. 上电前应完成 5 V 电源路径、共地、连接器载流和舵机峰值电流审查。

完整问题分级、GPIO 映射、电子 BOM、打印参数、复现步骤与整改路线见详细报告。
