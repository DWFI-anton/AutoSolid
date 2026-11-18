from __future__ import annotations

import json
import logging
import os
import queue
import re
import sys
import threading
import traceback
from collections import OrderedDict
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from tkinter import BooleanVar, END, StringVar, Tk, filedialog, messagebox, ttk


APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
SETTINGS_FILE = APP_DIR / "exporter_settings.json"


def asset_path(relative_name: str) -> Path:
    bundle_dir = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return bundle_dir / relative_name


@dataclass
class ExportConfig:
    output_folder: str = r"C:\temp"
    export_x_t: bool = True
    create_excel: bool = True
    create_subassembly_excel: bool = True
    overwrite_existing: bool = False
    skip_suppressed: bool = True
    skip_envelope: bool = True
    skip_excluded_from_bom: bool = True
    only_root_folder: bool = True
    resolve_lightweight: bool = True
    rebuild_assemblies: bool = True
    close_opened_documents: bool = True
    max_filename_length: int = 50
    designation_property: str = "Обозначение"
    description_property: str = "Наименование"
    material_property: str = "МАТЕРИАЛ"


def clean_name(value: str, fallback: str = "_") -> str:
    value = str(value or "").strip()
    value = re.sub(r'[\\/:*?"<>|\[\]{}()%#]', "_", value)
    value = re.sub(r"\s+", " ", value).rstrip(". ")
    return value or fallback


def file_stem(path: str) -> str:
    return Path(path).stem


def load_settings() -> ExportConfig:
    try:
        data = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
        return ExportConfig(**{k: v for k, v in data.items() if k in ExportConfig.__dataclass_fields__})
    except (OSError, ValueError, TypeError):
        return ExportConfig()


def save_settings(config: ExportConfig) -> None:
    SETTINGS_FILE.write_text(json.dumps(asdict(config), ensure_ascii=False, indent=2), encoding="utf-8")


class Exporter:
    """SolidWorks COM exporter. All COM calls are made from one worker thread."""

    DOC_PART = 1
    DOC_ASSEMBLY = 2
    OPEN_SILENT = 1
    SAVE_CURRENT = 0
    SAVE_SILENT = 1

    def __init__(self, config: ExportConfig, event: callable):
        self.config = config
        self.event = event
        self.app = None
        self.root_model = None
        self.root_path = ""
        self.output = Path()
        self.exported: set[str] = set()
        self.overall: OrderedDict[str, dict] = OrderedDict()
        self.subassemblies: OrderedDict[str, dict] = OrderedDict()
        self.stats = {"found": 0, "parts": 0, "subassemblies": 0, "saved": 0,
                      "skipped": 0, "errors": 0, "suppressed": 0,
                      "envelope": 0, "excluded_bom": 0}
        self.total = 0
        self.current = 0
        self.logger = logging.getLogger("autosolid")

    def log(self, message: str) -> None:
        self.logger.info(message)
        self.event("log", message)

    def status(self, text: str) -> None:
        self.event("status", text)

    @staticmethod
    def _items(value):
        if value is None:
            return []
        if isinstance(value, (list, tuple)):
            return list(value)
        try:
            return list(value)
        except TypeError:
            return [value]

    @staticmethod
    def _get(obj, name, default=None):
        try:
            return getattr(obj, name)
        except Exception:
            return default

    def run(self, assembly_path: str) -> None:
        try:
            import pythoncom
            import win32com.client
        except ImportError as exc:
            raise RuntimeError("Не установлены зависимости. Выполните: py -m pip install -r requirements.txt") from exc

        pythoncom.CoInitialize()
        try:
            self._run_com(assembly_path, win32com.client)
        finally:
            pythoncom.CoUninitialize()

    def _run_com(self, assembly_path: str, win32com_client) -> None:
        try:
            self.app = win32com_client.GetActiveObject("SldWorks.Application")
        except Exception as exc:
            raise RuntimeError("Не удалось подключиться к SolidWorks. Запустите SolidWorks и откройте сборку.") from exc

        if not assembly_path:
            try:
                active = self.app.ActiveDoc
                if active is None:
                    raise RuntimeError("В SolidWorks нет активного документа.")
                if int(active.GetType) != self.DOC_ASSEMBLY:
                    raise RuntimeError("Активный документ SolidWorks не является сборкой.")
                assembly_path = str(active.GetPathName or "")
                if not assembly_path:
                    raise RuntimeError("Сначала сохраните активную сборку SolidWorks.")
            except RuntimeError:
                raise
            except Exception as exc:
                raise RuntimeError("Не удалось получить активную сборку SolidWorks.") from exc

        self.root_path = os.path.abspath(assembly_path)
        if not os.path.isfile(self.root_path):
            raise RuntimeError("Файл сборки не найден.")
        if Path(self.root_path).suffix.lower() != ".sldasm":
            raise RuntimeError("Выбранный файл не является сборкой SolidWorks (.sldasm).")

        name = clean_name(file_stem(self.root_path))
        self.output = Path(self.config.output_folder) / name
        self.output.mkdir(parents=True, exist_ok=True)
        log_path = self.output / "AssemblyExport.log"
        handler = logging.FileHandler(log_path, encoding="utf-8")
        self.logger.handlers.clear()
        self.logger.addHandler(handler)
        self.logger.setLevel(logging.INFO)
        self.log(f"START EXPORT | Assembly: {self.root_path}")

        model = self._get_open_doc(self.root_path)
        opened = model is None
        if model is None:
            model = self.app.OpenDoc6(self.root_path, self.DOC_ASSEMBLY, self.OPEN_SILENT, "", 0, 0)
        if model is None:
            raise RuntimeError("SolidWorks не смог открыть сборку.")
        self.root_model = model

        if self.config.resolve_lightweight or self.config.rebuild_assemblies:
            self._prepare_assembly(model)
        self.total = len(self._get_components(model)) or 1
        self.status("Обработка компонентов...")
        self._process_assembly(model, "", str(self.output))

        if self.config.create_excel:
            self.status("Создание спецификаций Excel...")
            self._write_excel_files(name)
        self.status("Готово")
        self.log("SUMMARY: " + json.dumps(self.stats, ensure_ascii=False))
        if opened and self.config.close_opened_documents:
            self._close_doc(model)
        handler.close()
        self.logger.removeHandler(handler)
        self.event("done", {**self.stats, "folder": str(self.output)})

    def _get_open_doc(self, path):
        try:
            return self.app.GetOpenDocumentByName(path)
        except Exception:
            return None

    def _close_doc(self, model):
        try:
            self.app.CloseDoc(model.GetTitle)
        except Exception:
            pass

    def _prepare_assembly(self, model):
        try:
            assy = model
            if self.config.resolve_lightweight:
                assy.ResolveAllLightWeightComponents(True)
            if self.config.rebuild_assemblies:
                model.ForceRebuild3(False)
        except Exception as exc:
            self.log(f"WARNING: update assembly failed: {exc}")

    def _get_components(self, model):
        try:
            config = model.ConfigurationManager.ActiveConfiguration
            root = config.GetRootComponent3(True)
            return self._items(root.GetChildren)
        except Exception as exc:
            self.log(f"ERROR: cannot read assembly tree: {exc}")
            return []

    def _process_assembly(self, model, parent_key, folder):
        for component in self._get_components(model):
            self.stats["found"] += 1
            self.current += 1
            self.event("progress", (self.current, max(self.total, self.current), self._component_name(component)))
            try:
                self._process_component(component, parent_key, folder)
            except Exception as exc:
                self.stats["errors"] += 1
                self.log(f"ERROR component: {exc}")

    def _component_name(self, component):
        return str(self._get(component, "Name2", "component"))

    def _component_path(self, component):
        try:
            return str(component.GetPathName or "")
        except Exception:
            return ""

    def _should_process(self, component, path):
        try:
            if self.config.skip_suppressed and bool(component.IsSuppressed):
                self.stats["skipped"] += 1; self.stats["suppressed"] += 1; return False
            if self.config.skip_envelope and bool(component.IsEnvelope):
                self.stats["skipped"] += 1; self.stats["envelope"] += 1; return False
            if self.config.skip_excluded_from_bom and bool(component.ExcludeFromBOM):
                self.stats["skipped"] += 1; self.stats["excluded_bom"] += 1; return False
        except Exception as exc:
            self.log(f"WARNING: filter read failed: {exc}")
        if not path:
            self.stats["skipped"] += 1
            return False
        if self.config.only_root_folder:
            try:
                root_folder = os.path.dirname(self.root_path).lower() + os.sep
                if not os.path.abspath(path).lower().startswith(root_folder):
                    self.stats["skipped"] += 1
                    return False
            except OSError:
                return False
        return True

    def _process_component(self, component, parent_key, parent_folder):
        path = self._component_path(component)
        if not self._should_process(component, path):
            return
        ext = Path(path).suffix.lower()
        config = str(self._get(component, "ReferencedConfiguration", "") or "")
        if ext == ".sldprt":
            self._process_part(component, path, config, parent_key, parent_folder)
        elif ext == ".sldasm":
            self._process_subassembly(component, path, config, parent_key, parent_folder)

    def _open_model(self, path, doc_type, configuration=""):
        model = self._get_open_doc(path)
        if model is not None:
            return model, False
        model = self.app.OpenDoc6(path, doc_type, self.OPEN_SILENT, configuration or "", 0, 0)
        return model, True

    def _process_part(self, component, path, configuration, parent_key, folder):
        self.stats["parts"] += 1
        model, opened = self._open_model(path, self.DOC_PART, configuration)
        if model is None:
            self.stats["errors"] += 1; return
        try:
            configuration = configuration or str(model.ConfigurationManager.ActiveConfiguration.Name)
            try: model.ShowConfiguration2(configuration)
            except Exception: pass
            designation = self._property(model, configuration, self.config.designation_property)
            description = self._property(model, configuration, self.config.description_property)
            display = clean_name(self._display_name(designation, description, configuration),
                                 file_stem(path) + "_" + configuration)
            length, width, thickness = self._dimensions(model)
            material = self._material(model, configuration)
            subpath = self.subassemblies.get(parent_key, {}).get("path", "") if parent_key else ""
            item = {"PartName": display, "Configuration": configuration, "Quantity": 1,
                    "Length": length, "Width": width, "Rotate": 0, "Thickness": thickness,
                    "Material": material, "Subassembly": subpath}
            self._add_item(self.overall, f"{path.lower()}|{configuration.lower()}|{subpath.lower()}", item)
            if parent_key in self.subassemblies and not self.subassemblies[parent_key]["specification_built"]:
                local = dict(item); local["Subassembly"] = ""
                self._add_item(self.subassemblies[parent_key]["specification"], f"{path.lower()}|{configuration.lower()}", local)
            if self.config.export_x_t:
                self._export_part(model, display, folder)
        finally:
            if opened and self.config.close_opened_documents: self._close_doc(model)

    def _process_subassembly(self, component, path, configuration, parent_key, parent_folder):
        self.stats["subassemblies"] += 1
        model, opened = self._open_model(path, self.DOC_ASSEMBLY, configuration)
        if model is None:
            self.stats["errors"] += 1; return
        key = f"{path.lower()}|{configuration.lower()}"
        try:
            if self.config.resolve_lightweight or self.config.rebuild_assemblies: self._prepare_assembly(model)
            configuration = configuration or str(model.ConfigurationManager.ActiveConfiguration.Name)
            designation = self._property(model, configuration, self.config.designation_property)
            description = self._property(model, configuration, self.config.description_property)
            display = clean_name(self._display_name(designation, description, configuration),
                                 file_stem(path) + " (" + configuration + ")")
            parent_name = self.subassemblies.get(parent_key, {}).get("path", "") if parent_key else ""
            display_path = f"{parent_name} > {display}" if parent_name else display
            folder = Path(parent_folder) / display
            folder.mkdir(parents=True, exist_ok=True)
            if key not in self.subassemblies:
                self.subassemblies[key] = {"display": display, "path": display_path, "folder": str(folder),
                                           "specification": OrderedDict(), "specification_built": False}
            self._process_assembly(model, key, str(folder))
            self.subassemblies[key]["specification_built"] = True
        finally:
            if opened and self.config.close_opened_documents: self._close_doc(model)

    @staticmethod
    def _display_name(designation, description, configuration):
        parts = [str(x).strip() for x in (designation, description) if str(x or "").strip()]
        # Configuration alone is not a useful export name. Returning an empty
        # value activates the file-name fallback and prevents collisions such
        # as _00_.X_T for unrelated parts.
        if not parts:
            return ""
        if configuration: parts.append(f"({configuration.strip()})")
        return " ".join(parts)

    @staticmethod
    def _add_item(specification, key, item):
        if key in specification: specification[key]["Quantity"] += 1
        else: specification[key] = item

    def _property(self, model, configuration, name):
        candidates = []
        for candidate in (name, str(name).upper(), str(name).lower()):
            if candidate and candidate not in candidates:
                candidates.append(candidate)
        for cfg in (configuration, ""):
            try:
                manager = model.Extension.CustomPropertyManager(cfg)
                for candidate in candidates:
                    result = manager.Get4(candidate, False, "", "")
                    values = result if isinstance(result, (tuple, list)) else ()
                    # Get4 normally returns (was_resolved, value, resolved).
                    for index in (2, 1, 0):
                        if index < len(values) and isinstance(values[index], str) and values[index].strip():
                            return values[index].strip()
            except Exception:
                pass
        return ""

    def _material(self, model, configuration):
        value = self._property(model, configuration, self.config.material_property)
        if value: return value
        try: return str(model.GetMaterialIdName2(configuration) or "").strip()
        except Exception: return ""

    @staticmethod
    def _dimensions(model):
        def box_bounds(box, scale):
            if box is None:
                return None
            try:
                box = list(box)
                if len(box) < 6:
                    return None
                values = [float(value) * scale for value in box[:6]]
                bounds = ((values[0], values[3]), (values[1], values[4]), (values[2], values[5]))
                if not any(abs(high - low) for low, high in bounds):
                    return None
                return tuple((min(low, high), max(low, high)) for low, high in bounds)
            except (TypeError, ValueError, IndexError):
                return None

        # Body2.GetBodyBox is measured in the part's own coordinate system.
        # This is important: GetPartBox can reflect the component placement or
        # context in some SolidWorks/COM configurations, producing values such
        # as 2846 mm for a part whose real local length is 680 mm.
        try:
            bodies = model.GetBodies2(0, False)
            bodies = list(bodies or [])
            all_bounds = []
            for body in bodies:
                body_box = getattr(body, "GetBodyBox")
                if callable(body_box):
                    body_box = body_box()
                bounds = box_bounds(body_box, 1000.0)  # SolidWorks API: metres -> mm
                if bounds is not None:
                    all_bounds.append(bounds)
            if all_bounds:
                merged = []
                for axis in range(3):
                    low = min(bounds[axis][0] for bounds in all_bounds)
                    high = max(bounds[axis][1] for bounds in all_bounds)
                    merged.append(high - low)
                return tuple(round(size, 2) for size in sorted(merged, reverse=True))
        except Exception:
            pass

        # Fallback for models where SolidWorks exposes no solid Body2. This is
        # intentionally secondary because it may include contextual placement.
        try:
            part_box = model.GetPartBox(False)
            if callable(part_box):
                part_box = part_box()
            bounds = box_bounds(part_box, 1.0)  # GetPartBox in this setup: mm
            if bounds is not None:
                return tuple(round(high - low, 2) for low, high in sorted(bounds, key=lambda item: item[1] - item[0], reverse=True))
        except Exception:
            pass
        return 0, 0, 0

    def _export_part(self, model, display, folder):
        base = clean_name(display)
        max_base = max(1, int(self.config.max_filename_length) - 4)
        base = base[:max_base]
        target = Path(folder) / f"{base}.X_T"
        key = str(target).lower()
        if key in self.exported or (target.exists() and not self.config.overwrite_existing):
            self.exported.add(key); return
        try:
            # SaveAs has two output parameters. Plain Python integers are passed
            # by value by pywin32 and SolidWorks reports "type mismatch".
            import pythoncom
            from win32com.client import VARIANT
            errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            warnings = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            try:
                result = model.Extension.SaveAs(str(target), self.SAVE_CURRENT, self.SAVE_SILENT,
                                                None, errors, warnings)
            except Exception as first_error:
                # Some SolidWorks versions require ExportData to be an explicit
                # dispatch Variant instead of an untyped None.
                export_data = VARIANT(pythoncom.VT_DISPATCH, None)
                try:
                    result = model.Extension.SaveAs(str(target), self.SAVE_CURRENT, self.SAVE_SILENT,
                                                    export_data, errors, warnings)
                except Exception:
                    raise first_error
            if result:
                self.stats["saved"] += 1; self.exported.add(key)
            else:
                self.stats["errors"] += 1; self.log(f"EXPORT FAILED: {target}")
        except Exception as exc:
            self.stats["errors"] += 1; self.log(f"EXPORT ERROR: {target} | {exc}")

    def _write_excel_files(self, assembly_name):
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font
        except ImportError as exc:
            raise RuntimeError("Для Excel установите зависимости: py -m pip install -r requirements.txt") from exc

        self._write_one_excel(self.output / f"{clean_name(assembly_name)}.xlsx", self.overall, True, Workbook, Font)
        if self.config.create_subassembly_excel:
            for data in self.subassemblies.values():
                self._write_one_excel(Path(data["folder"]) / f"{clean_name(data['display'])}.xlsx",
                                      data["specification"], False, Workbook, Font)

    @staticmethod
    def _write_one_excel(path, spec, include_subassembly, Workbook, Font):
        wb = Workbook(); ws = wb.active; ws.title = "Спецификация"
        headers = ["№", "Наименование", "Длина", "Ширина", "Кол-во", "Повернуть", "Толщина", "Материал"]
        if include_subassembly: headers.append("Подсборка")
        ws.append(headers)
        for cell in ws[1]: cell.font = Font(bold=True)
        for number, item in enumerate(spec.values(), 1):
            row = [number, item["PartName"], item["Length"], item["Width"], item["Quantity"],
                   item["Rotate"], item["Thickness"], item["Material"]]
            if include_subassembly: row.append(item["Subassembly"])
            ws.append(row)
        widths = [6, 45, 12, 12, 10, 12, 12, 20] + ([50] if include_subassembly else [])
        for index, width in enumerate(widths, 1): ws.column_dimensions[chr(64 + index)].width = width
        ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:{chr(64 + len(headers))}{max(2, ws.max_row)}"
        path.parent.mkdir(parents=True, exist_ok=True); wb.save(path)


class App:
    def __init__(self, root: Tk):
        self.root = root; self.root.title("AutoSolid — экспорт сборки"); self.root.geometry("780x680")
        try:
            root.iconbitmap(str(asset_path("assets/autosolid.ico")))
        except Exception:
            pass
        self.config = load_settings(); self.events = queue.Queue(); self.running = False
        self.path = StringVar(); self.output = StringVar(value=self.config.output_folder)
        self.max_filename = StringVar(value=str(self.config.max_filename_length))
        self.designation_property = StringVar(value=self.config.designation_property)
        self.description_property = StringVar(value=self.config.description_property)
        self.material_property = StringVar(value=self.config.material_property)
        self.vars = {name: BooleanVar(value=getattr(self.config, name)) for name in (
            "export_x_t", "create_excel", "create_subassembly_excel", "overwrite_existing",
            "skip_suppressed", "skip_envelope", "skip_excluded_from_bom", "only_root_folder",
            "resolve_lightweight", "rebuild_assemblies", "close_opened_documents")}
        self._build(); self.root.after(100, self._poll)

    def _build(self):
        frame = ttk.Frame(self.root, padding=12); frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="Сборка SolidWorks (.sldasm)").pack(anchor="w")
        line = ttk.Frame(frame); line.pack(fill="x", pady=(3, 10)); ttk.Entry(line, textvariable=self.path).pack(side="left", fill="x", expand=True)
        ttk.Button(line, text="Выбрать…", command=self.choose_file).pack(side="left", padx=(6, 0))
        ttk.Button(line, text="Взять активную", command=self.use_active_assembly).pack(side="left", padx=(6, 0))
        ttk.Label(frame, text="Корневая папка экспорта").pack(anchor="w")
        line = ttk.Frame(frame); line.pack(fill="x", pady=(3, 10)); ttk.Entry(line, textvariable=self.output).pack(side="left", fill="x", expand=True)
        ttk.Button(line, text="Выбрать…", command=self.choose_folder).pack(side="left", padx=(6, 0))
        options = ttk.LabelFrame(frame, text="Что экспортировать и обновлять", padding=8); options.pack(fill="x")
        labels = [("export_x_t", "Экспортировать детали в X_T"), ("create_excel", "Создавать общую спецификацию Excel"),
                  ("create_subassembly_excel", "Создавать спецификации подсборок"), ("overwrite_existing", "Перезаписывать существующие X_T"),
                  ("resolve_lightweight", "Разрешать lightweight-компоненты"), ("rebuild_assemblies", "Перестраивать сборки перед чтением")]
        for i, (key, label) in enumerate(labels): ttk.Checkbutton(options, text=label, variable=self.vars[key]).grid(row=i // 2, column=i % 2, sticky="w", padx=6, pady=3)
        filters = ttk.LabelFrame(frame, text="Пропускать компоненты", padding=8); filters.pack(fill="x", pady=(10, 0))
        for i, (key, label) in enumerate((("skip_suppressed", "Погашенные"), ("skip_envelope", "Envelope"), ("skip_excluded_from_bom", "Исключённые из BOM"), ("only_root_folder", "Не из папки сборки"))):
            ttk.Checkbutton(filters, text=label, variable=self.vars[key]).grid(row=0, column=i, sticky="w", padx=6, pady=3)
        advanced = ttk.LabelFrame(frame, text="Расширенные настройки", padding=8); advanced.pack(fill="x", pady=(10, 0))
        fields = (("Свойство обозначения", self.designation_property), ("Свойство наименования", self.description_property),
                  ("Свойство материала", self.material_property), ("Макс. длина имени X_T", self.max_filename))
        for i, (label, variable) in enumerate(fields):
            ttk.Label(advanced, text=label).grid(row=i // 2, column=(i % 2) * 2, sticky="w", padx=6, pady=3)
            ttk.Entry(advanced, textvariable=variable, width=24).grid(row=i // 2, column=(i % 2) * 2 + 1, sticky="ew", padx=6, pady=3)
        advanced.columnconfigure(1, weight=1); advanced.columnconfigure(3, weight=1)
        ttk.Checkbutton(frame, text="Закрывать документы, открытые приложением", variable=self.vars["close_opened_documents"]).pack(anchor="w", pady=8)
        controls = ttk.Frame(frame); controls.pack(fill="x", pady=6); self.start_button = ttk.Button(controls, text="Начать экспорт", command=self.start); self.start_button.pack(side="left")
        self.progress = ttk.Progressbar(frame, mode="determinate"); self.progress.pack(fill="x", pady=5); self.status = StringVar(value="Готово к работе"); ttk.Label(frame, textvariable=self.status).pack(anchor="w")
        self.log_text = ttk.Treeview(frame, columns=("message",), show="headings", height=16); self.log_text.heading("message", text="Журнал"); self.log_text.pack(fill="both", expand=True, pady=(8, 0))

    def choose_file(self):
        value = filedialog.askopenfilename(filetypes=(("Сборки SolidWorks", "*.sldasm"), ("Все файлы", "*.*")))
        if value: self.path.set(value); self.output.set(str(Path(self.config.output_folder)))

    def use_active_assembly(self):
        self.path.set("")
        self.status.set("Будет обработана активная сборка SolidWorks")

    def choose_folder(self):
        value = filedialog.askdirectory();
        if value: self.output.set(value)

    def start(self):
        if self.running: return
        path = self.path.get().strip()
        if not path and self.status.get() != "Будет обработана активная сборка SolidWorks":
            messagebox.showwarning("Нет сборки", "Выберите файл сборки или нажмите «Взять активную»."); return
        for key, var in self.vars.items(): setattr(self.config, key, var.get())
        self.config.output_folder = self.output.get().strip() or r"C:\temp"; save_settings(self.config)
        try: self.config.max_filename_length = max(8, int(self.max_filename.get()))
        except ValueError: self.config.max_filename_length = 50
        self.config.designation_property = self.designation_property.get().strip() or "Обозначение"
        self.config.description_property = self.description_property.get().strip() or "Наименование"
        self.config.material_property = self.material_property.get().strip() or "МАТЕРИАЛ"
        save_settings(self.config)
        self.running = True; self.start_button.configure(state="disabled"); self.log_text.delete(*self.log_text.get_children()); self.progress["value"] = 0
        threading.Thread(target=self._worker, args=(path,), daemon=True).start()

    def _worker(self, path):
        try: Exporter(self.config, lambda kind, value: self.events.put((kind, value))).run(path)
        except Exception as exc: self.events.put(("error", f"{exc}\n{traceback.format_exc()}"))

    def _poll(self):
        try:
            while True:
                kind, value = self.events.get_nowait()
                if kind == "log": self.log_text.insert("", END, values=(value,)); self.log_text.yview_moveto(1)
                elif kind == "status": self.status.set(value)
                elif kind == "progress": self.progress["maximum"] = value[1]; self.progress["value"] = value[0]; self.status.set(f"{value[2]} — {value[0]}/{value[1]}")
                elif kind == "done": self.running = False; self.start_button.configure(state="normal"); messagebox.showinfo("Экспорт завершён", f"Сохранено X_T: {value['saved']}\nОшибок: {value['errors']}\n\nПапка:\n{value['folder']}")
                elif kind == "error": self.running = False; self.start_button.configure(state="normal"); messagebox.showerror("Ошибка", value)
        except queue.Empty: pass
        self.root.after(100, self._poll)


if __name__ == "__main__":
    root = Tk(); App(root); root.mainloop()
