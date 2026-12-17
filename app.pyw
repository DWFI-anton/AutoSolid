# -*- coding: utf-8 -*-
"""
AutoSolid — экспорт сборки SolidWorks в X_T и спецификации Excel.

Главный исполняемый файл (запускается через pythonw.exe, без консольного окна).
Все COM-вызовы SolidWorks выполняются в одном фоновом потоке, чтобы GUI
оставался отзывчивым.

Основные возможности:
  - Обход дерева сборки (включая подсборки)
  - Экспорт деталей в Parasolid (X_T)
  - Формирование общей и локальных спецификаций Excel
  - Фильтрация погашенных / envelope / исключённых из BOM компонентов
  - Чтение пользовательских свойств (Обозначение, Наименование, Материал)
  - Определение габаритов детали в локальной системе координат
"""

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


# ---------------------------------------------------------------------------
# Пути приложения
# ---------------------------------------------------------------------------

# При запуске из exe (PyInstaller) sys.executable указывает на сам exe,
# иначе — на каталог исходного файла.
APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
SETTINGS_FILE = APP_DIR / "exporter_settings.json"


def asset_path(relative_name: str) -> Path:
    """Путь к ресурсу (иконка и т.п.).

    При сборке PyInstaller файлы попадают во временную папку _MEIPASS.
    """
    bundle_dir = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return bundle_dir / relative_name


# ---------------------------------------------------------------------------
# Конфигурация экспорта
# ---------------------------------------------------------------------------

@dataclass
class ExportConfig:
    """Настройки экспорта, сохраняемые в exporter_settings.json."""

    output_folder: str = r"C:\temp"          # Корневая папка для результатов
    export_x_t: bool = True                  # Экспортировать детали в X_T
    create_excel: bool = True                # Общая спецификация Excel
    create_subassembly_excel: bool = True    # Спецификации по подсборкам
    overwrite_existing: bool = False         # Перезаписывать уже существующие X_T
    skip_suppressed: bool = True             # Пропускать погашенные компоненты
    skip_envelope: bool = True               # Пропускать envelope-компоненты
    skip_excluded_from_bom: bool = True      # Пропускать исключённые из BOM
    skip_simple_box: bool = False            # Не экспортировать простые параллелепипеды в X_T
    only_root_folder: bool = True            # Только файлы из папки корневой сборки
    resolve_lightweight: bool = True         # Разрешать lightweight-компоненты
    rebuild_assemblies: bool = True          # ForceRebuild3 перед чтением
    close_opened_documents: bool = True      # Закрывать документы, открытые программой
    max_filename_length: int = 50            # Максимальная длина имени файла X_T
    designation_property: str = "Обозначение"
    description_property: str = "Наименование"
    material_property: str = "МАТЕРИАЛ"


# ---------------------------------------------------------------------------
# Вспомогательные функции
# ---------------------------------------------------------------------------

def clean_name(value: str, fallback: str = "_") -> str:
    """Очистка строки для использования в имени файла / папки.

    Заменяет недопустимые символы Windows на подчёркивание,
    схлопывает пробелы и убирает хвостовые точки/пробелы.
    """
    value = str(value or "").strip()
    value = re.sub(r'[\\/:*?"<>|\[\]{}()%#]', "_", value)
    value = re.sub(r"\s+", " ", value).rstrip(". ")
    return value or fallback


def file_stem(path: str) -> str:
    """Имя файла без расширения."""
    return Path(path).stem


def load_settings() -> ExportConfig:
    """Загрузить настройки из JSON. При ошибке — значения по умолчанию."""
    try:
        data = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
        # Берём только известные поля dataclass, чтобы старые настройки не ломали код
        return ExportConfig(**{k: v for k, v in data.items() if k in ExportConfig.__dataclass_fields__})
    except (OSError, ValueError, TypeError):
        return ExportConfig()


def save_settings(config: ExportConfig) -> None:
    """Сохранить текущие настройки в JSON рядом с приложением."""
    SETTINGS_FILE.write_text(
        json.dumps(asdict(config), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


# ---------------------------------------------------------------------------
# Экспортёр (логика SolidWorks COM)
# ---------------------------------------------------------------------------

class Exporter:
    """Экспортёр сборки SolidWorks через COM-интерфейс.

    Все вызовы SolidWorks API выполняются в одном worker-потоке.
    События (log / status / progress / done / error) отправляются
    в GUI через callback ``event(kind, value)``.
    """

    # Константы SolidWorks API (swDocumentTypes_e, swOpenDocOptions_e, …)
    DOC_PART = 1
    DOC_ASSEMBLY = 2
    OPEN_SILENT = 1
    SAVE_CURRENT = 0
    SAVE_SILENT = 1

    def __init__(self, config: ExportConfig, event: callable):
        self.config = config
        self.event = event                  # callback для сообщений в GUI
        self.app = None                     # SldWorks.Application
        self.root_model = None              # корневая сборка
        self.root_path = ""                 # абсолютный путь к .sldasm
        self.output = Path()                # папка результатов
        self.exported: set[str] = set()     # уже экспортированные X_T (lowercase)
        self.overall: OrderedDict[str, dict] = OrderedDict()       # общая спецификация
        self.subassemblies: OrderedDict[str, dict] = OrderedDict() # данные подсборок
        self.stats = {
            "found": 0, "parts": 0, "subassemblies": 0, "saved": 0,
            "skipped": 0, "errors": 0, "suppressed": 0,
            "envelope": 0, "excluded_bom": 0, "simple_box": 0,
        }
        self.total = 0
        self.current = 0
        self.logger = logging.getLogger("autosolid")

    def log(self, message: str) -> None:
        """Запись в файл-лог и отправка в GUI."""
        self.logger.info(message)
        self.event("log", message)

    def status(self, text: str) -> None:
        """Обновление строки статуса в GUI."""
        self.event("status", text)

    @staticmethod
    def _items(value):
        """Привести COM-коллекцию / одиночный объект к списку Python."""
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
        """Безопасное получение атрибута COM-объекта."""
        try:
            return getattr(obj, name)
        except Exception:
            return default

    @staticmethod
    def _com_value(obj, name, default=None):
        try:
            value = getattr(obj, name)
            return value() if callable(value) else value
        except Exception:
            return default

    def run(self, assembly_path: str) -> None:
        """Точка входа: инициализация COM и запуск экспорта."""
        try:
            import pythoncom
            import win32com.client
        except ImportError as exc:
            raise RuntimeError(
                "Не установлены зависимости. Выполните: py -m pip install -r requirements.txt"
            ) from exc

        pythoncom.CoInitialize()
        try:
            self._run_com(assembly_path, win32com.client)
        finally:
            pythoncom.CoUninitialize()

    def _run_com(self, assembly_path: str, win32com_client) -> None:
        """Основная логика экспорта (выполняется внутри CoInitialize)."""
        # Подключаемся к уже запущенному SolidWorks
        try:
            self.app = win32com_client.GetActiveObject("SldWorks.Application")
        except Exception as exc:
            raise RuntimeError(
                "Не удалось подключиться к SolidWorks. Запустите SolidWorks и откройте сборку."
            ) from exc

        # Если путь не указан — берём активный документ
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

        # Папка результатов = output_folder / имя_сборки
        name = clean_name(file_stem(self.root_path))
        self.output = Path(self.config.output_folder) / name
        self.output.mkdir(parents=True, exist_ok=True)

        # Лог-файл рядом с результатами
        log_path = self.output / "AssemblyExport.log"
        handler = logging.FileHandler(log_path, encoding="utf-8")
        self.logger.handlers.clear()
        self.logger.addHandler(handler)
        self.logger.setLevel(logging.INFO)
        self.log(f"START EXPORT | Assembly: {self.root_path}")

        # Открываем сборку (или используем уже открытую)
        model = self._get_open_doc(self.root_path)
        opened = model is None
        if model is None:
            model = self.app.OpenDoc6(
                self.root_path, self.DOC_ASSEMBLY, self.OPEN_SILENT, "", 0, 0
            )
        if model is None:
            raise RuntimeError("SolidWorks не смог открыть сборку.")
        self.root_model = model

        # Разрешаем lightweight и перестраиваем при необходимости
        if self.config.resolve_lightweight or self.config.rebuild_assemblies:
            self._prepare_assembly(model)

        self.total = len(self._get_components(model)) or 1
        self.status("Обработка компонентов...")
        self._process_assembly(model, "", str(self.output))

        # Excel-спецификации
        if self.config.create_excel:
            self.status("Создание спецификаций Excel...")
            self._write_excel_files(name)

        self.status("Готово")
        self.log("SUMMARY: " + json.dumps(self.stats, ensure_ascii=False))

        # Закрываем документ, если открывали его сами
        if opened and self.config.close_opened_documents:
            self._close_doc(model)

        handler.close()
        self.logger.removeHandler(handler)
        self.event("done", {**self.stats, "folder": str(self.output)})

    def _get_open_doc(self, path):
        """Вернуть уже открытый документ по пути или None."""
        try:
            return self.app.GetOpenDocumentByName(path)
        except Exception:
            return None

    def _close_doc(self, model):
        """Закрыть документ (игнорируем ошибки)."""
        try:
            self.app.CloseDoc(model.GetTitle)
        except Exception:
            pass

    def _prepare_assembly(self, model):
        """Разрешить lightweight-компоненты и/или ForceRebuild3."""
        try:
            assy = model
            if self.config.resolve_lightweight:
                assy.ResolveAllLightWeightComponents(True)
            if self.config.rebuild_assemblies:
                model.ForceRebuild3(False)
        except Exception as exc:
            self.log(f"WARNING: update assembly failed: {exc}")

    def _get_components(self, model):
        """Список дочерних компонентов активного конфига сборки."""
        try:
            config = model.ConfigurationManager.ActiveConfiguration
            root = config.GetRootComponent3(True)
            return self._items(root.GetChildren)
        except Exception as exc:
            self.log(f"ERROR: cannot read assembly tree: {exc}")
            return []

    def _process_assembly(self, model, parent_key, folder):
        """Рекурсивный обход компонентов сборки."""
        for component in self._get_components(model):
            self.stats["found"] += 1
            self.current += 1
            self.event(
                "progress",
                (self.current, max(self.total, self.current), self._component_name(component)),
            )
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
        """Проверка фильтров: suppressed / envelope / BOM / папка."""
        try:
            # У Component2 это COM-свойства, но в разных версиях pywin32
            # часть из них приходит как значение, а часть — как вызываемый
            # диспетчер.  Через _com_value корректно обрабатываются оба случая.
            if self.config.skip_suppressed and bool(self._com_value(component, "IsSuppressed", False)):
                self.stats["skipped"] += 1
                self.stats["suppressed"] += 1
                return False
            if self.config.skip_envelope and bool(self._com_value(component, "IsEnvelope", False)):
                self.stats["skipped"] += 1
                self.stats["envelope"] += 1
                return False
            if self.config.skip_excluded_from_bom and bool(self._com_value(component, "ExcludeFromBOM", False)):
                self.stats["skipped"] += 1
                self.stats["excluded_bom"] += 1
                return False
        except Exception as exc:
            self.log(f"WARNING: filter read failed: {exc}")

        if not path:
            self.stats["skipped"] += 1
            return False

        # Только файлы, лежащие в папке корневой сборки (и ниже)
        if self.config.only_root_folder:
            try:
                root_folder = os.path.dirname(self.root_path).lower() + os.sep
                if not os.path.abspath(path).lower().startswith(root_folder):
                    self.stats["skipped"] += 1
                    return False
            except OSError:
                return False
        return True

    @staticmethod
    def _unit_vector(values):
        try:
            values = [float(value) for value in values[:3]]
            length = sum(value * value for value in values) ** 0.5
            if length <= 1e-9:
                return None
            return tuple(value / length for value in values)
        except (TypeError, ValueError, IndexError):
            return None

    @staticmethod
    def _parallel(a, b, tolerance=1e-4):
        return abs(abs(sum(x * y for x, y in zip(a, b))) - 1.0) <= tolerance

    def _is_box_by_body_box(self, body):
        """Fallback for Face2 objects that expose no ISurface through COM."""
        try:
            body_box = self._com_value(body, "GetBodyBox")
            body_box = [float(value) for value in list(body_box)]
            if len(body_box) < 6:
                return False
            dimensions = [abs(body_box[index + 3] - body_box[index]) for index in range(3)]
            box_volume = dimensions[0] * dimensions[1] * dimensions[2]
            if box_volume <= 1e-12:
                return False

            if not callable(getattr(body, "GetMassProperties", None)):
                return False
            mass_properties = body.GetMassProperties(1.0)
            values = [float(value) for value in list(mass_properties)]
            if len(values) < 4:
                return False
            volume = values[3]
            return volume > 0 and abs(volume / box_volume - 1.0) <= 1e-4
        except Exception as exc:
            self.log(f"INFO: body-box fallback failed: {exc}")
            return False

    def _is_simple_box(self, model):
        """Return True for a single rectangular solid, including split faces.

        Imported and native SolidWorks bodies can split one planar side into
        several coplanar faces.  Therefore the test must not require exactly
        six B-Rep faces; it checks that all faces lie on only two planes in
        each of three mutually perpendicular directions.
        """
        def fail(reason):
            self.log(f"INFO: simple box check failed: {reason}")
            return False

        try:
            bodies = self._items(model.GetBodies2(0, False))
            if len(bodies) != 1:
                return fail(f"solid bodies={len(bodies)}")
            body = bodies[0]
            faces = self._items(self._com_value(body, "GetFaces"))
            if len(faces) < 6:
                return fail(f"faces={len(faces)}")

            normals = []
            planes = []
            for face in faces:
                surface = self._com_value(face, "GetSurface")
                if surface is None:
                    surface = self._com_value(face, "IGetSurface")
                if surface is None:
                    if self._is_box_by_body_box(body):
                        self.log("INFO: simple box detected by body box and volume")
                        return True
                    return fail("face has no surface")

                if not bool(self._com_value(surface, "IsPlane", False)):
                    return fail("non-planar face")
                params = self._com_value(surface, "PlaneParams")
                # PlaneParams order in SolidWorks is normal.x/y/z followed
                # by rootPoint.x/y/z (the root point is in metres).
                params = list(params)
                normal = self._unit_vector(params[0:3])
                if normal is None:
                    return fail("invalid plane normal")
                normals.append(normal)
                if len(params) < 6:
                    return fail("invalid plane parameters")
                planes.append((normal, tuple(float(value) for value in params[3:6])))

            # Group faces by unoriented normal.  Coplanar split faces end up in
            # the same group, regardless of the orientation returned by COM.
            groups = []
            for normal in normals:
                for group in groups:
                    if self._parallel(normal, group[0]):
                        group.append(normal)
                        break
                else:
                    groups.append([normal])
            if len(groups) != 3:
                return fail(f"normal groups={[len(group) for group in groups]}")

            reference_normals = [group[0] for group in groups]
            for index, first in enumerate(reference_normals):
                for second in reference_normals[index + 1:]:
                    if abs(sum(a * b for a, b in zip(first, second))) > 1e-4:
                        return fail("normal directions are not perpendicular")

            # A rectangular solid has two and only two plane offsets along
            # every normal direction.  Multiple faces at the same offset are
            # allowed because SolidWorks may split a planar side.
            tolerance = 1e-7  # metres, matching PlaneParams rootPoint units
            for reference in reference_normals:
                offsets = []
                for normal, point in planes:
                    if not self._parallel(normal, reference):
                        continue
                    sign = 1.0 if sum(a * b for a, b in zip(normal, reference)) >= 0 else -1.0
                    offset = sign * sum(value * axis for value, axis in zip(point, reference))
                    if not any(abs(offset - existing) <= tolerance for existing in offsets):
                        offsets.append(offset)
                if len(offsets) != 2 or abs(offsets[1] - offsets[0]) <= tolerance:
                    return fail(f"plane offsets={len(offsets)}")
            return True
        except Exception as exc:
            self.log(f"WARNING: simple box check failed: {exc}")
            return False

    def _process_component(self, component, parent_key, parent_folder):
        """Обработать один компонент: деталь или подсборку."""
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
        """Открыть документ (или вернуть уже открытый).

        Returns:
            (model, opened) — opened=True, если документ открыли мы сами.
        """
        model = self._get_open_doc(path)
        if model is not None:
            return model, False
        model = self.app.OpenDoc6(path, doc_type, self.OPEN_SILENT, configuration or "", 0, 0)
        return model, True

    def _activate_configuration(self, model, configuration, rebuild=False):
        """Переключить документ на конфигурацию ссылки из родительской сборки.

        OpenDoc6 не переключает уже открытый документ.  Поэтому при экспорте
        верхней сборки повторная ссылка на тот же файл могла обрабатываться в
        активной конфигурации SolidWorks, а не в ReferencedConfiguration.
        """
        requested = str(configuration or "").strip()
        if not requested:
            try:
                requested = str(model.ConfigurationManager.ActiveConfiguration.Name)
            except Exception:
                requested = ""
        if requested:
            try:
                result = model.ShowConfiguration2(requested)
                if result is False:
                    available = ""
                    try:
                        names = model.GetConfigurationNames()
                        available = "; available=" + ", ".join(str(name) for name in (names or []))
                    except Exception:
                        pass
                    self.log(f"WARNING: configuration was not activated: {requested}{available}")
            except Exception as exc:
                self.log(f"WARNING: cannot activate configuration {requested}: {exc}")
        if rebuild:
            try:
                model.EditRebuild3()
            except Exception:
                try:
                    model.ForceRebuild3(False)
                except Exception as exc:
                    self.log(f"WARNING: rebuild failed for configuration {requested}: {exc}")
        return requested

    def _process_part(self, component, path, configuration, parent_key, folder):
        """Обработать деталь: свойства, габариты, экспорт X_T, запись в спецификации."""
        self.stats["parts"] += 1
        model, opened = self._open_model(path, self.DOC_PART, configuration)
        if model is None:
            self.stats["errors"] += 1
            return
        try:
            configuration = self._activate_configuration(
                model, configuration, rebuild=self.config.rebuild_assemblies
            )

            designation = self._property(model, configuration, self.config.designation_property)
            description = self._property(model, configuration, self.config.description_property)
            display = clean_name(
                self._display_name(designation, description, configuration),
                file_stem(path) + "_" + configuration,
            )
            length, width, thickness = self._dimensions(model)
            material = self._material(model, configuration)
            if not material:
                self.log(f"WARNING: material is empty | file={path} | configuration={configuration}")

            subpath = self.subassemblies.get(parent_key, {}).get("path", "") if parent_key else ""
            item = {
                "PartName": display,
                "Configuration": configuration,
                "Quantity": 1,
                "Length": length,
                "Width": width,
                "Rotate": 0,
                "Thickness": thickness,
                "Material": material,
                "Subassembly": subpath,
            }

            # Общая спецификация (ключ учитывает путь + конфиг + подсборку)
            self._add_item(
                self.overall,
                f"{path.lower()}|{configuration.lower()}|{subpath.lower()}",
                item,
            )

            # Локальная спецификация подсборки (если ещё не «закрыта»)
            if parent_key in self.subassemblies and not self.subassemblies[parent_key]["specification_built"]:
                local = dict(item)
                local["Subassembly"] = ""
                self._add_item(
                    self.subassemblies[parent_key]["specification"],
                    f"{path.lower()}|{configuration.lower()}",
                    local,
                )

            if self.config.export_x_t:
                if self.config.skip_simple_box and self._is_simple_box(model):
                    self.stats["skipped"] += 1
                    self.stats["simple_box"] += 1
                    self.log(f"EXPORT SKIP simple parallelepiped: {display}")
                else:
                    self._export_part(model, display, folder)
        finally:
            if opened and self.config.close_opened_documents:
                self._close_doc(model)

    def _process_subassembly(self, component, path, configuration, parent_key, parent_folder):
        """Обработать подсборку: создать папку и рекурсивно обойти её компоненты."""
        self.stats["subassemblies"] += 1
        model, opened = self._open_model(path, self.DOC_ASSEMBLY, configuration)
        if model is None:
            self.stats["errors"] += 1
            return
        key = f"{path.lower()}|{configuration.lower()}"
        try:
            # Важно сделать это до чтения дерева: _get_components берёт
            # ActiveConfiguration, а не ReferencedConfiguration компонента.
            configuration = self._activate_configuration(
                model, configuration, rebuild=False
            )
            if self.config.resolve_lightweight or self.config.rebuild_assemblies:
                self._prepare_assembly(model)
            if self.config.rebuild_assemblies:
                self._activate_configuration(model, configuration, rebuild=True)
            designation = self._property(model, configuration, self.config.designation_property)
            description = self._property(model, configuration, self.config.description_property)
            display = clean_name(
                self._display_name(designation, description, configuration),
                file_stem(path) + " (" + configuration + ")",
            )
            parent_name = self.subassemblies.get(parent_key, {}).get("path", "") if parent_key else ""
            display_path = f"{parent_name} > {display}" if parent_name else display
            folder = Path(parent_folder) / display
            folder.mkdir(parents=True, exist_ok=True)

            if key not in self.subassemblies:
                self.subassemblies[key] = {
                    "display": display,
                    "path": display_path,
                    "folder": str(folder),
                    "specification": OrderedDict(),
                    "specification_built": False,
                }

            self._process_assembly(model, key, str(folder))
            self.subassemblies[key]["specification_built"] = True
        finally:
            if opened and self.config.close_opened_documents:
                self._close_doc(model)

    @staticmethod
    def _display_name(designation, description, configuration):
        """Собрать отображаемое имя детали из свойств.

        Если оба свойства пустые — возвращаем пустую строку,
        чтобы сработал fallback на имя файла + конфиг.
        Это предотвращает коллизии вида «_00_.X_T».
        """
        parts = [str(x).strip() for x in (designation, description) if str(x or "").strip()]
        if not parts:
            return ""
        if configuration:
            parts.append(f"({configuration.strip()})")
        return " ".join(parts)

    @staticmethod
    def _add_item(specification, key, item):
        """Добавить позицию в спецификацию или увеличить количество."""
        if key in specification:
            specification[key]["Quantity"] += 1
        else:
            specification[key] = item

    def _property(self, model, configuration, name):
        """Прочитать пользовательское свойство (CustomProperty).

        Пробуем разные регистры имени и оба контекста
        (конфигурация / документ).
        Get4 возвращает (was_resolved, value, resolved).
        """
        candidates = []
        text_name = str(name or "").strip()
        for candidate in (
            text_name,
            text_name.upper(),
            text_name.lower(),
            text_name[:1].upper() + text_name[1:].lower(),
        ):
            if candidate and candidate not in candidates:
                candidates.append(candidate)
        contexts = []
        for cfg in (configuration,):
            if cfg and str(cfg).strip() not in contexts:
                contexts.append(str(cfg).strip())
        try:
            active_cfg = str(model.ConfigurationManager.ActiveConfiguration.Name).strip()
            if active_cfg and active_cfg not in contexts:
                contexts.append(active_cfg)
        except Exception:
            pass
        if "" not in contexts:
            contexts.append("")

        for cfg in contexts:
            try:
                manager = model.Extension.CustomPropertyManager(cfg)
                for candidate in candidates:
                    try:
                        import pythoncom
                        from win32com.client import VARIANT

                        # ValOut и ResolvedValOut — [out] BSTR. Передача
                        # обычных Python-строк вызывает Type mismatch в
                        # позднем COM-binding SolidWorks.
                        value_out = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, "")
                        resolved_out = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, "")
                        manager.Get4(candidate, False, value_out, resolved_out)
                        for raw in (resolved_out.value, value_out.value):
                            value = str(raw or "").strip()
                            if value and "SW-MATERIAL@@" not in value.upper():
                                return value
                    except Exception:
                        pass

                    # Get5/Get6 имеют дополнительные [out]-параметры, но
                    # также требуют строго типизированные ByRef-значения.
                    try:
                        import pythoncom
                        from win32com.client import VARIANT
                        value_out = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, "")
                        resolved_out = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, "")
                        was_resolved = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BOOL, False)
                        manager.Get5(candidate, False, resolved_out, value_out, was_resolved)
                        for raw in (resolved_out.value, value_out.value):
                            value = str(raw or "").strip()
                            if value and "SW-MATERIAL@@" not in value.upper():
                                return value
                    except Exception:
                        pass

                # Для связанных свойств (например, SW-Material) некоторые
                # версии SolidWorks через Get4 возвращают только выражение-
                # ссылку. GetAll3 надёжно отдаёт и вычисленное значение.
                get_all = getattr(manager, "GetAll3", None)
                if callable(get_all):
                    result = get_all()
                    if isinstance(result, (tuple, list)) and len(result) >= 4:
                        names = list(result[0] or [])
                        raw_values = list(result[2] or [])
                        resolved_values = list(result[3] or [])
                        wanted = {candidate.casefold() for candidate in candidates}
                        for index, property_name in enumerate(names):
                            if str(property_name).casefold() not in wanted:
                                continue
                            for values in (resolved_values, raw_values):
                                if index < len(values):
                                    value = str(values[index] or "").strip()
                                    if value:
                                        return value
            except Exception:
                pass
        return ""

    def _material(self, model, configuration):
        """Прочитать материал из свойства или из встроенного материала детали."""
        # На практике встречаются варианты «Материал», «МАТЕРИАЛ» и
        # английское «Material».  Get4 сравнивает имена свойств с учётом
        # регистра, поэтому одного upper/lower недостаточно для варианта
        # с заглавной только первой буквой.
        property_names = (
            self.config.material_property,
            "Материал",
            "МАТЕРИАЛ",
            "Material",
        )
        seen = set()
        for property_name in property_names:
            key = str(property_name or "").casefold()
            if key in seen:
                continue
            seen.add(key)
            value = self._property(model, configuration, property_name)
            if value:
                return value

        # Встроенный материал SolidWorks доступен не во всех версиях API
        # одинаково: одни принимают имя конфигурации, другие требуют пустой
        # аргумент или вызываются без аргументов.
        for method_name in ("GetMaterialIdName2", "GetMaterialIdName"):
            getter = getattr(model, method_name, None)
            if not callable(getter):
                continue
            for args in ((configuration,), ("",), ()):
                try:
                    value = str(getter(*args) or "").strip()
                    if value:
                        return value
                except Exception:
                    continue
        return ""

    @staticmethod
    def _dimensions(model):
        """Габариты детали (L × W × T) в мм, отсортированные по убыванию.

        Предпочтительно используем Body2.GetBodyBox — размеры в локальной
        системе координат детали. GetPartBox может учитывать размещение
        компонента в сборке и давать завышенные значения.
        """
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

        # Основной путь: GetBodyBox (метры → мм)
        try:
            bodies = model.GetBodies2(0, False)
            bodies = list(bodies or [])
            all_bounds = []
            for body in bodies:
                body_box = getattr(body, "GetBodyBox")
                if callable(body_box):
                    body_box = body_box()
                bounds = box_bounds(body_box, 1000.0)  # SolidWorks API: метры → мм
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

        # Запасной путь: GetPartBox (уже в мм)
        try:
            part_box = model.GetPartBox(False)
            if callable(part_box):
                part_box = part_box()
            bounds = box_bounds(part_box, 1.0)
            if bounds is not None:
                return tuple(
                    round(high - low, 2)
                    for low, high in sorted(bounds, key=lambda item: item[1] - item[0], reverse=True)
                )
        except Exception:
            pass
        return 0, 0, 0

    def _export_part(self, model, display, folder):
        """Сохранить деталь в формате Parasolid (X_T)."""
        base = clean_name(display)
        max_base = max(1, int(self.config.max_filename_length) - 4)
        base = base[:max_base]
        target = Path(folder) / f"{base}.X_T"
        key = str(target).lower()

        # Уже экспортировали или файл существует и перезапись запрещена
        if key in self.exported or (target.exists() and not self.config.overwrite_existing):
            self.exported.add(key)
            return

        try:
            # SaveAs имеет два выходных параметра (errors, warnings).
            # Обычные int в Python передаются по значению → «type mismatch».
            # Поэтому используем VARIANT с VT_BYREF.
            import pythoncom
            from win32com.client import VARIANT

            errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            warnings = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            try:
                result = model.Extension.SaveAs(
                    str(target), self.SAVE_CURRENT, self.SAVE_SILENT,
                    None, errors, warnings,
                )
            except Exception as first_error:
                # Некоторые версии SolidWorks требуют ExportData как VT_DISPATCH
                export_data = VARIANT(pythoncom.VT_DISPATCH, None)
                try:
                    result = model.Extension.SaveAs(
                        str(target), self.SAVE_CURRENT, self.SAVE_SILENT,
                        export_data, errors, warnings,
                    )
                except Exception:
                    raise first_error

            if result:
                self.stats["saved"] += 1
                self.exported.add(key)
            else:
                self.stats["errors"] += 1
                self.log(f"EXPORT FAILED: {target}")
        except Exception as exc:
            self.stats["errors"] += 1
            self.log(f"EXPORT ERROR: {target} | {exc}")

    def _write_excel_files(self, assembly_name):
        """Создать общую и (опционально) локальные спецификации Excel."""
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font
        except ImportError as exc:
            raise RuntimeError(
                "Для Excel установите зависимости: py -m pip install -r requirements.txt"
            ) from exc

        self._write_one_excel(
            self.output / f"{clean_name(assembly_name)}.xlsx",
            self.overall, True, Workbook, Font,
        )
        if self.config.create_subassembly_excel:
            for data in self.subassemblies.values():
                self._write_one_excel(
                    Path(data["folder"]) / f"{clean_name(data['display'])}.xlsx",
                    data["specification"], False, Workbook, Font,
                )

    @staticmethod
    def _write_one_excel(path, spec, include_subassembly, Workbook, Font):
        """Записать одну книгу Excel со спецификацией."""
        wb = Workbook()
        ws = wb.active
        ws.title = "Спецификация"
        headers = ["№", "Наименование", "Длина", "Ширина", "Кол-во", "Повернуть", "Толщина", "Материал"]
        if include_subassembly:
            headers.append("Подсборка")
        ws.append(headers)
        for cell in ws[1]:
            cell.font = Font(bold=True)

        for number, item in enumerate(spec.values(), 1):
            row = [
                number, item["PartName"], item["Length"], item["Width"],
                item["Quantity"], item["Rotate"], item["Thickness"], item["Material"],
            ]
            if include_subassembly:
                row.append(item["Subassembly"])
            ws.append(row)

        widths = [6, 45, 12, 12, 10, 12, 12, 20] + ([50] if include_subassembly else [])
        for index, width in enumerate(widths, 1):
            ws.column_dimensions[chr(64 + index)].width = width
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{chr(64 + len(headers))}{max(2, ws.max_row)}"
        path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(path)


# ---------------------------------------------------------------------------
# GUI (tkinter)
# ---------------------------------------------------------------------------

class App:
    """Главное окно приложения AutoSolid."""

    def __init__(self, root: Tk):
        self.root = root
        self.root.title("AutoSolid — экспорт сборки")
        self.root.geometry("780x680")
        try:
            root.iconbitmap(str(asset_path("assets/autosolid.ico")))
        except Exception:
            pass

        self.config = load_settings()
        self.events = queue.Queue()   # очередь сообщений от worker-потока
        self.running = False
        self.active_selected = False

        # Переменные tkinter, привязанные к полям
        self.path = StringVar()
        self.active_document = StringVar(value="Активный документ: не выбран")
        self.output = StringVar(value=self.config.output_folder)
        self.max_filename = StringVar(value=str(self.config.max_filename_length))
        self.designation_property = StringVar(value=self.config.designation_property)
        self.description_property = StringVar(value=self.config.description_property)
        self.material_property = StringVar(value=self.config.material_property)

        # Чекбоксы настроек
        self.vars = {
            name: BooleanVar(value=getattr(self.config, name))
            for name in (
                "export_x_t", "create_excel", "create_subassembly_excel", "overwrite_existing",
                "skip_suppressed", "skip_envelope", "skip_excluded_from_bom", "only_root_folder",
                "skip_simple_box",
                "resolve_lightweight", "rebuild_assemblies", "close_opened_documents",
            )
        }

        self._build()
        self.root.after(100, self._poll)  # периодический опрос очереди событий

    def _build(self):
        """Построение интерфейса."""
        frame = ttk.Frame(self.root, padding=12)
        frame.pack(fill="both", expand=True)

        # --- Выбор сборки ---
        ttk.Label(frame, text="Сборка SolidWorks (.sldasm)").pack(anchor="w")
        line = ttk.Frame(frame)
        line.pack(fill="x", pady=(3, 10))
        ttk.Entry(line, textvariable=self.path).pack(side="left", fill="x", expand=True)
        ttk.Button(line, text="Выбрать…", command=self.choose_file).pack(side="left", padx=(6, 0))
        ttk.Button(line, text="Взять активную", command=self.use_active_assembly).pack(side="left", padx=(6, 0))
        ttk.Label(
            frame,
            textvariable=self.active_document,
            wraplength=740,
        ).pack(anchor="w", pady=(0, 10))

        # --- Папка экспорта ---
        ttk.Label(frame, text="Корневая папка экспорта").pack(anchor="w")
        line = ttk.Frame(frame)
        line.pack(fill="x", pady=(3, 10))
        ttk.Entry(line, textvariable=self.output).pack(side="left", fill="x", expand=True)
        ttk.Button(line, text="Выбрать…", command=self.choose_folder).pack(side="left", padx=(6, 0))

        # --- Опции экспорта ---
        options = ttk.LabelFrame(frame, text="Что экспортировать и обновлять", padding=8)
        options.pack(fill="x")
        labels = [
            ("export_x_t", "Экспортировать детали в X_T"),
            ("create_excel", "Создавать общую спецификацию Excel"),
            ("create_subassembly_excel", "Создавать спецификации подсборок"),
            ("overwrite_existing", "Перезаписывать существующие X_T"),
            ("resolve_lightweight", "Разрешать lightweight-компоненты"),
            ("rebuild_assemblies", "Перестраивать сборки перед чтением"),
        ]
        for i, (key, label) in enumerate(labels):
            ttk.Checkbutton(options, text=label, variable=self.vars[key]).grid(
                row=i // 2, column=i % 2, sticky="w", padx=6, pady=3
            )

        # --- Фильтры ---
        filters = ttk.LabelFrame(frame, text="Пропускать компоненты", padding=8)
        filters.pack(fill="x", pady=(10, 0))
        for i, (key, label) in enumerate((
            ("skip_suppressed", "Погашенные"),
            ("skip_envelope", "Envelope"),
            ("skip_excluded_from_bom", "Исключённые из BOM"),
            ("skip_simple_box", "Простые параллелепипеды"),
            ("only_root_folder", "Не из папки сборки"),
        )):
            ttk.Checkbutton(filters, text=label, variable=self.vars[key]).grid(
                row=i // 4, column=i % 4, sticky="w", padx=6, pady=3
            )

        # --- Расширенные настройки ---
        advanced = ttk.LabelFrame(frame, text="Расширенные настройки", padding=8)
        advanced.pack(fill="x", pady=(10, 0))
        fields = (
            ("Свойство обозначения", self.designation_property),
            ("Свойство наименования", self.description_property),
            ("Свойство материала", self.material_property),
            ("Макс. длина имени X_T", self.max_filename),
        )
        for i, (label, variable) in enumerate(fields):
            ttk.Label(advanced, text=label).grid(
                row=i // 2, column=(i % 2) * 2, sticky="w", padx=6, pady=3
            )
            ttk.Entry(advanced, textvariable=variable, width=24).grid(
                row=i // 2, column=(i % 2) * 2 + 1, sticky="ew", padx=6, pady=3
            )
        advanced.columnconfigure(1, weight=1)
        advanced.columnconfigure(3, weight=1)

        ttk.Checkbutton(
            frame,
            text="Закрывать документы, открытые приложением",
            variable=self.vars["close_opened_documents"],
        ).pack(anchor="w", pady=8)

        # --- Кнопка запуска и прогресс ---
        controls = ttk.Frame(frame)
        controls.pack(fill="x", pady=6)
        self.start_button = ttk.Button(controls, text="Начать экспорт", command=self.start)
        self.start_button.pack(side="left")

        self.progress = ttk.Progressbar(frame, mode="determinate")
        self.progress.pack(fill="x", pady=5)
        self.status = StringVar(value="Готово к работе")
        ttk.Label(frame, textvariable=self.status).pack(anchor="w")

        # --- Журнал ---
        self.log_text = ttk.Treeview(frame, columns=("message",), show="headings", height=16)
        self.log_text.heading("message", text="Журнал")
        self.log_text.pack(fill="both", expand=True, pady=(8, 0))

    def choose_file(self):
        value = filedialog.askopenfilename(
            filetypes=(("Сборки SolidWorks", "*.sldasm"), ("Все файлы", "*.*"))
        )
        if value:
            self.path.set(value)
            self.active_selected = False
            self.active_document.set(f"Выбранный документ: {Path(value).name}\n{value}")
            self.output.set(str(Path(self.config.output_folder)))

    def use_active_assembly(self):
        """Использовать активный документ SolidWorks вместо выбора файла."""
        try:
            import pythoncom
            import win32com.client

            pythoncom.CoInitialize()
            try:
                app = win32com.client.GetActiveObject("SldWorks.Application")
                active = app.ActiveDoc
                if active is None:
                    raise RuntimeError("В SolidWorks нет активного документа.")

                title = getattr(active, "GetTitle", "")
                title = title() if callable(title) else title
                path = getattr(active, "GetPathName", "")
                path = path() if callable(path) else path
                title = str(title or Path(str(path or "")).name or "Без имени")
                path = str(path or "")
                doc_type = getattr(active, "GetType", 0)
                doc_type = doc_type() if callable(doc_type) else doc_type
                doc_type = int(doc_type or 0)
                if doc_type != Exporter.DOC_ASSEMBLY:
                    raise RuntimeError(
                        f"Активный документ не является сборкой: {title}"
                    )
                if not path:
                    raise RuntimeError("Активная сборка ещё не сохранена на диске.")
            finally:
                pythoncom.CoUninitialize()
        except Exception as exc:
            self.active_selected = False
            self.active_document.set(f"Активный документ: не удалось получить ({exc})")
            self.status.set("Не удалось получить активный документ SolidWorks")
            return

        self.path.set("")
        self.active_selected = True
        self.active_document.set(f"Активный документ: {title}\n{path}")
        self.status.set(f"Будет обработана активная сборка: {title}")

    def choose_folder(self):
        value = filedialog.askdirectory()
        if value:
            self.output.set(value)

    def start(self):
        """Запуск экспорта в фоновом потоке."""
        if self.running:
            return
        path = self.path.get().strip()
        if not path and not self.active_selected:
            messagebox.showwarning(
                "Нет сборки",
                "Выберите файл сборки или нажмите «Взять активную».",
            )
            return

        # Синхронизируем GUI → config
        for key, var in self.vars.items():
            setattr(self.config, key, var.get())
        self.config.output_folder = self.output.get().strip() or r"C:\temp"
        save_settings(self.config)

        try:
            self.config.max_filename_length = max(8, int(self.max_filename.get()))
        except ValueError:
            self.config.max_filename_length = 50
        self.config.designation_property = self.designation_property.get().strip() or "Обозначение"
        self.config.description_property = self.description_property.get().strip() or "Наименование"
        self.config.material_property = self.material_property.get().strip() or "МАТЕРИАЛ"
        save_settings(self.config)

        self.running = True
        self.start_button.configure(state="disabled")
        self.log_text.delete(*self.log_text.get_children())
        self.progress["value"] = 0
        threading.Thread(target=self._worker, args=(path,), daemon=True).start()

    def _worker(self, path):
        """Worker-поток: создаёт Exporter и запускает экспорт."""
        try:
            Exporter(
                self.config,
                lambda kind, value: self.events.put((kind, value)),
            ).run(path)
        except Exception as exc:
            self.events.put(("error", f"{exc}\n{traceback.format_exc()}"))

    def _poll(self):
        """Периодический опрос очереди событий из worker-потока (в GUI-потоке)."""
        try:
            while True:
                kind, value = self.events.get_nowait()
                if kind == "log":
                    self.log_text.insert("", END, values=(value,))
                    self.log_text.yview_moveto(1)
                elif kind == "status":
                    self.status.set(value)
                elif kind == "progress":
                    self.progress["maximum"] = value[1]
                    self.progress["value"] = value[0]
                    self.status.set(f"{value[2]} — {value[0]}/{value[1]}")
                elif kind == "done":
                    self.running = False
                    self.start_button.configure(state="normal")
                    messagebox.showinfo(
                        "Экспорт завершён",
                        f"Сохранено X_T: {value['saved']}\n"
                        f"Ошибок: {value['errors']}\n\n"
                        f"Папка:\n{value['folder']}",
                    )
                elif kind == "error":
                    self.running = False
                    self.start_button.configure(state="normal")
                    messagebox.showerror("Ошибка", value)
        except queue.Empty:
            pass
        self.root.after(100, self._poll)


# ---------------------------------------------------------------------------
# Точка входа
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    root = Tk()
    App(root)
    root.mainloop()
