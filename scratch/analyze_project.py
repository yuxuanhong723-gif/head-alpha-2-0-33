from __future__ import annotations

import ast
import csv
import hashlib
import json
import math
import re
import struct
import sys
import zipfile
from collections import Counter, defaultdict
from pathlib import Path
from xml.etree import ElementTree as ET

import numpy as np


PROJECT = Path(r"D:\codex\projects\head-alpha-2-0-33")
SOURCE_ROOT = PROJECT / "source" / "Head_α2.0.33"
ARCHIVE = PROJECT / "archive" / "Head_2.0.33.zip"
ANALYSIS_DIR = PROJECT / "analysis"
ANALYSIS_JSON = ANALYSIS_DIR / "head-alpha-2-0-33_analysis_2026-07-30.json"
INVENTORY_CSV = ANALYSIS_DIR / "head-alpha-2-0-33_inventory_2026-07-30.csv"


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def inventory() -> list[dict]:
    rows = []
    for path in sorted(SOURCE_ROOT.rglob("*"), key=lambda p: str(p).lower()):
        if not path.is_file():
            continue
        rows.append(
            {
                "relative_path": path.relative_to(SOURCE_ROOT).as_posix(),
                "bytes": path.stat().st_size,
                "modified_local": path.stat().st_mtime,
                "sha256": sha256(path),
            }
        )
    return rows


def code_analysis() -> dict:
    code_dir = SOURCE_ROOT / "Code"
    results = []
    all_commands = []
    for path in sorted(code_dir.glob("*.py")):
        text = path.read_text(encoding="utf-8")
        line_count = len(text.splitlines())
        try:
            tree = ast.parse(text, filename=path.name)
            syntax_status = "通过"
            syntax_error = None
            imports = []
            for node in ast.walk(tree):
                if isinstance(node, ast.Import):
                    imports.extend(alias.name for alias in node.names)
                elif isinstance(node, ast.ImportFrom):
                    imports.append(node.module or "")
        except SyntaxError as exc:
            syntax_status = "失败"
            syntax_error = {
                "line": exc.lineno,
                "offset": exc.offset,
                "message": exc.msg,
                "text": (exc.text or "").rstrip(),
            }
            imports = re.findall(r"^(?:from\s+([\w.]+)\s+import|import\s+([\w.]+))", text, re.M)
            imports = [a or b for a, b in imports]

        pins = []
        for match in re.finditer(
            r"(?m)^\s*([A-Za-z_]\w*)\s*=\s*Pin\(\s*(\d+)\s*,\s*Pin\.(IN|OUT)(?:\s*,\s*Pin\.(PULL_UP|PULL_DOWN))?",
            text,
        ):
            pins.append(
                {
                    "name": match.group(1),
                    "gpio": int(match.group(2)),
                    "direction": match.group(3),
                    "pull": match.group(4),
                }
            )

        servos = []
        for match in re.finditer(
            r'[\'"]([A-Za-z0-9_]+)[\'"]\s*:\s*(?:SCFG\(\s*(\d+)\s*,\s*\(([^)]*)\)|Servo\(\s*pin_id\s*=\s*(\d+)\s*\))',
            text,
        ):
            limits = None
            if match.group(3):
                limits = [float(v.strip()) for v in match.group(3).split(",") if v.strip()]
            servos.append(
                {
                    "name": match.group(1),
                    "gpio": int(match.group(2) or match.group(4)),
                    "limits": limits,
                }
            )

        commands = re.findall(r'(?:command\s*==|send_command\()\s*[\'"]([^\'"]+)[\'"]', text)
        all_commands.extend(commands)
        results.append(
            {
                "file": path.name,
                "bytes": path.stat().st_size,
                "lines": line_count,
                "syntax": syntax_status,
                "syntax_error": syntax_error,
                "imports": sorted(set(imports)),
                "pins": pins,
                "servos": servos,
                "commands": sorted(set(commands)),
            }
        )
    return {"files": results, "command_vocabulary": sorted(set(all_commands))}


def parse_easyeda_schematic(text: str) -> dict:
    attrs_by_parent: dict[str, dict[str, str]] = defaultdict(dict)
    record_counts = Counter()
    for raw_line in text.splitlines():
        raw_line = raw_line.strip()
        if not raw_line:
            continue
        try:
            record = json.loads(raw_line)
        except json.JSONDecodeError:
            continue
        if not isinstance(record, list) or not record:
            continue
        record_counts[str(record[0])] += 1
        if record[0] == "ATTR" and len(record) >= 5:
            attrs_by_parent[str(record[2])][str(record[3])] = record[4]

    components = []
    for parent, attrs in attrs_by_parent.items():
        designator = attrs.get("Designator") or attrs.get("Reference") or attrs.get("Ref")
        name = attrs.get("Name") or attrs.get("SymbolName")
        value = attrs.get("Value") or attrs.get("Comment")
        if designator or name or value:
            components.append(
                {
                    "id": parent,
                    "designator": designator,
                    "name": name,
                    "device_id": attrs.get("Device"),
                    "value": value,
                    "manufacturer": attrs.get("Manufacturer"),
                    "supplier_part": attrs.get("Supplier Part"),
                    "footprint": attrs.get("Footprint"),
                }
            )

    components.sort(key=lambda row: (row.get("designator") or "", row.get("name") or ""))
    return {
        "record_counts": dict(record_counts),
        "attribute_keys": sorted({key for attrs in attrs_by_parent.values() for key in attrs}),
        "components": components,
    }


def easyeda_analysis(path: Path) -> dict:
    with zipfile.ZipFile(path) as package:
        project = json.loads(package.read("project.json"))
        schematic_name = next(
            name for name in package.namelist() if name.startswith("SHEET/") and name.endswith(".esch")
        )
        schematic_text = package.read(schematic_name).decode("utf-8")
        parsed = parse_easyeda_schematic(schematic_text)
        devices = project.get("devices") or {}
        bom = []
        for component in parsed["components"]:
            if not component.get("designator"):
                continue
            device = devices.get(component.get("device_id"), {})
            device_attrs = device.get("attributes") or {}
            bom.append(
                {
                    "designator": component.get("designator"),
                    "device_title": device.get("title"),
                    "manufacturer_part": device_attrs.get("Manufacturer Part"),
                    "manufacturer": device_attrs.get("Manufacturer"),
                    "supplier_part": device_attrs.get("Supplier Part"),
                    "value": component.get("value") or device_attrs.get("Value"),
                    "footprint_id": component.get("footprint") or device_attrs.get("Footprint"),
                    "add_into_bom": device_attrs.get("Add into BOM"),
                }
            )
        return {
            "file": path.name,
            "package_entries": len(package.infolist()),
            "title": project.get("config", {}).get("title"),
            "editor_version": project.get("config", {}).get("editorVersion"),
            "board_names": list((project.get("boards") or {}).keys()),
            "pcb_names": list((project.get("pcbs") or {}).values()),
            "schematic_file": schematic_name,
            "schematic": parsed,
            "bom_components": bom,
            "designator_count": len(bom),
            "symbol_count": len(project.get("symbols") or {}),
            "footprint_count": len(project.get("footprints") or {}),
            "device_count": len(project.get("devices") or {}),
        }


def stl_analysis(path: Path) -> dict:
    size = path.stat().st_size
    with path.open("rb") as handle:
        header = handle.read(80)
        triangle_count = struct.unpack("<I", handle.read(4))[0]
    expected = 84 + triangle_count * 50
    dtype = np.dtype(
        [
            ("normal", "<f4", (3,)),
            ("vertices", "<f4", (3, 3)),
            ("attribute", "<u2"),
        ]
    )
    data = np.memmap(path, mode="r", dtype=dtype, offset=84, shape=(triangle_count,))
    vertices = data["vertices"]
    minimum = vertices.min(axis=(0, 1)).astype(float)
    maximum = vertices.max(axis=(0, 1)).astype(float)
    dimensions = maximum - minimum
    return {
        "format": "binary STL",
        "header_ascii": header.rstrip(b"\x00").decode("ascii", errors="replace"),
        "triangles": int(triangle_count),
        "file_bytes": size,
        "expected_bytes": expected,
        "size_consistent": size == expected,
        "bounds_min": minimum.tolist(),
        "bounds_max": maximum.tolist(),
        "dimensions": dimensions.tolist(),
        "units": "STL 本身不记录单位；结合 3MF 项目推定为 mm",
    }


def obj_analysis(path: Path) -> dict:
    counts = Counter()
    minimum = [math.inf, math.inf, math.inf]
    maximum = [-math.inf, -math.inf, -math.inf]
    names = []
    with path.open("r", encoding="utf-8", errors="replace") as handle:
        for line in handle:
            if line.startswith("v "):
                counts["vertices"] += 1
                parts = line.split()
                if len(parts) >= 4:
                    xyz = [float(parts[1]), float(parts[2]), float(parts[3])]
                    minimum = [min(a, b) for a, b in zip(minimum, xyz)]
                    maximum = [max(a, b) for a, b in zip(maximum, xyz)]
            elif line.startswith("vn "):
                counts["normals"] += 1
            elif line.startswith("vt "):
                counts["texture_coordinates"] += 1
            elif line.startswith("f "):
                counts["faces"] += 1
            elif line.startswith("o ") or line.startswith("g "):
                counts["named_groups"] += 1
                if len(names) < 30:
                    names.append(line[2:].strip())
            elif line.startswith("usemtl "):
                counts["material_uses"] += 1
    dimensions = [b - a for a, b in zip(minimum, maximum)]
    return {
        **dict(counts),
        "sample_group_names": names,
        "bounds_min": minimum,
        "bounds_max": maximum,
        "dimensions": dimensions,
        "units": "OBJ 本身不强制记录单位；来源标头显示由 Onshape 生成",
    }


def metadata_map(element: ET.Element) -> dict[str, str]:
    result = {}
    for child in element:
        if child.tag.endswith("metadata"):
            key = child.attrib.get("key") or child.attrib.get("name")
            value = child.attrib.get("value") if "value" in child.attrib else (child.text or "")
            if key:
                result[key] = value
    return result


def three_mf_analysis(path: Path) -> dict:
    with zipfile.ZipFile(path) as package:
        names = package.namelist()
        project_settings = json.loads(package.read("Metadata/project_settings.config"))
        model_settings = ET.fromstring(package.read("Metadata/model_settings.config"))
        model = ET.fromstring(package.read("3D/3dmodel.model"))

        objects = [el for el in model_settings.iter() if el.tag.endswith("object")]
        parts = [el for el in model_settings.iter() if el.tag.endswith("part")]
        plates = [el for el in model_settings.iter() if el.tag.endswith("plate")]
        object_names = [metadata_map(obj).get("name", "") for obj in objects]
        object_name_counts = Counter(name for name in object_names if name)

        model_objects = [el for el in model.iter() if el.tag.endswith("object")]
        build_items = [el for el in model.iter() if el.tag.endswith("item")]
        components = [el for el in model.iter() if el.tag.endswith("component")]
        model_metadata = {}
        for el in model:
            if el.tag.endswith("metadata") and el.attrib.get("name"):
                model_metadata[el.attrib["name"]] = el.text or ""

        plate_images = [name for name in names if re.fullmatch(r"Metadata/plate_\d+\.png", name)]
        object_models = [name for name in names if name.startswith("3D/Objects/") and name.endswith(".model")]
        selected_setting_keys = [
            "printer_model",
            "printer_variant",
            "nozzle_diameter",
            "layer_height",
            "initial_layer_print_height",
            "sparse_infill_density",
            "sparse_infill_pattern",
            "wall_loops",
            "top_shell_layers",
            "bottom_shell_layers",
            "enable_support",
            "support_type",
            "brim_type",
            "brim_width",
            "print_sequence",
            "filament_type",
            "filament_vendor",
            "compatible_printers",
            "curr_bed_type",
        ]
        selected_settings = {
            key: project_settings.get(key) for key in selected_setting_keys if key in project_settings
        }

        plate_jsons = {}
        for name in names:
            if re.fullmatch(r"Metadata/plate_\d+\.json", name):
                data = json.loads(package.read(name))
                plate_jsons[name] = {
                    "object_count": len(data.get("bbox_objects", [])),
                    "object_name_counts": dict(
                        Counter(obj.get("name", "") for obj in data.get("bbox_objects", []) if obj.get("name"))
                    ),
                    "bbox_all": data.get("bbox_all"),
                }

        return {
            "package_entries": len(names),
            "application": model_metadata.get("Application"),
            "creation_date": model_metadata.get("CreationDate"),
            "modification_date": model_metadata.get("ModificationDate"),
            "plate_thumbnail_count": len(plate_images),
            "plate_thumbnail_names": sorted(plate_images),
            "object_model_files": len(object_models),
            "model_settings_objects": len(objects),
            "model_settings_parts": len(parts),
            "model_settings_plates": len(plates),
            "object_name_counts": dict(object_name_counts.most_common()),
            "top_level_model_objects": len(model_objects),
            "component_instances": len(components),
            "build_items": len(build_items),
            "selected_settings": selected_settings,
            "plate_jsons": plate_jsons,
            "contains_gcode": any(name.lower().endswith(".gcode") for name in names),
        }


def archive_analysis() -> dict:
    with zipfile.ZipFile(ARCHIVE) as package:
        entries = package.infolist()
        unpacked = sum(entry.file_size for entry in entries)
        compressed = sum(entry.compress_size for entry in entries)
        return {
            "file": str(ARCHIVE),
            "bytes": ARCHIVE.stat().st_size,
            "sha256": sha256(ARCHIVE),
            "entry_count": len(entries),
            "unpacked_file_bytes": unpacked,
            "compressed_entry_bytes": compressed,
            "compression_ratio": round(unpacked / compressed, 3) if compressed else None,
        }


def main() -> None:
    ANALYSIS_DIR.mkdir(parents=True, exist_ok=True)
    rows = inventory()
    analysis = {
        "project": "Robotic Head α2 / Head_α2.0.33",
        "analysis_date": "2026-07-30",
        "archive": archive_analysis(),
        "inventory_summary": {
            "file_count": len(rows),
            "total_bytes": sum(row["bytes"] for row in rows),
            "by_extension": dict(
                Counter((Path(row["relative_path"]).suffix.lower() or "[none]") for row in rows)
            ),
        },
        "code": code_analysis(),
        "electronics": [
            easyeda_analysis(
                SOURCE_ROOT
                / "Electronics (Open in EasyEDA)"
                / "ProDoc_Eyes_Brow_Neck_2025-04-16.epro"
            ),
            easyeda_analysis(
                SOURCE_ROOT
                / "Electronics (Open in EasyEDA)"
                / "ProDoc_Mouth Board_2025-04-16.epro"
            ),
        ],
        "mechanical": {
            "stl": stl_analysis(SOURCE_ROOT / "Printing and Assembly" / "AllComponents.stl"),
            "obj": obj_analysis(
                SOURCE_ROOT
                / "Printing and Assembly"
                / "Reference Assembly (Open with Microsoft 3D Viewer or Blender).obj"
            ),
            "three_mf": three_mf_analysis(
                SOURCE_ROOT / "Printing and Assembly" / "BambuPrintfile.3mf"
            ),
        },
        "inventory": rows,
    }
    ANALYSIS_JSON.write_text(json.dumps(analysis, ensure_ascii=False, indent=2), encoding="utf-8")
    with INVENTORY_CSV.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(
            handle, fieldnames=["relative_path", "bytes", "modified_local", "sha256"]
        )
        writer.writeheader()
        writer.writerows(rows)
    print(json.dumps(analysis, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"ANALYSIS_FAILED: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise
