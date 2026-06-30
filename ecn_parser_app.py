
import glob
import logging
import os
import re
import shutil
import tempfile
import threading
import tkinter as tk
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from tkinter import filedialog, scrolledtext, ttk
from typing import Callable, Optional

import pdfplumber
import rarfile
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

logger = logging.getLogger("ecn_parser")

"""
Утилиты: парсинг имени папки, парсинг чисел.
"""

def parse_folder_name(name: str) -> tuple[str, str]:
    """
    Разбор имени папки (или файла без расширения) формата:
        номерскважины_куст название месторождения
    Возвращает (номер_скважины, месторождение).
    Если формат не распознан, возвращает (name, 'Н/Д').
    """
    if "_" in name:
        idx = name.index("_")
        well_number = name[:idx].strip()
        field_name = name[idx + 1:].strip()
        if well_number and field_name:
            return well_number, field_name
    return name.strip(), "Н/Д"


def parse_number(value: str) -> Optional[float]:
    """
    Парсинг числа из строки:
    - заменяет запятую на точку
    - убирает посторонние символы (единицы измерения и пр.)
    - возвращает float или None при неудаче
    """
    if value is None:
        return None
    cleaned = value.strip()
    cleaned = cleaned.replace(",", ".")
    # Если в числе больше одной точки считаем, что все кроме последней - это разделители тысяч, и удаляем их
    if cleaned.count(".") > 1:
        cleaned = cleaned.replace(".", "", cleaned.count(".") - 1)
    match = re.search(r"-?\d+\.?\d*", cleaned)
    if match:
        try:
            return float(match.group())
        except ValueError:
            return None
    return None


"""
Парсинг PDF-протоколов испытаний ЭЦН
Определение типа отчёта, извлечение данных для Типа 1 и Типа 2
"""

@dataclass
class TestPoint:
#Одна точка испытания
    flow_rate: float      # Расход, м³/сут
    h_section: float      # H секции, м
    p_section: float      # P секции, кВт


@dataclass
class ParseResult:
#Результат разбора одного PDF
    report_type: str = ""           # "type1", "type2", "unknown"
    points: list[TestPoint] = field(default_factory=list)
    stages: Optional[int] = None    # Кол-во ступеней (для типа 2)
    equipment_id: str = ""          # Equipment ID / Серийный номер насоса
    needs_ocr: bool = False         # PDF без текстового слоя
    error: Optional[str] = None     # Ошибка при парсинге
    ocr_used: bool = False          # Данные получены через OCR


# Определение типа отчёта
# Признаки Типа 1 
TYPE1_KEYWORDS = ["Параметры секции", "Параметрысекции", "Результаты теста ЭЦН", "Результатытеста", "Сер.ном.насоса"]
# Признаки Типа 2 (
TYPE2_KEYWORDS = ["НАПОР/СТ", "Мощн./ст", "Мощн/ст"]
# Минимальная длина текста чтобы считать, что текстовый слой есть
MIN_TEXT_LENGTH = 50


def detect_report_type(text: str) -> str:
    """
    Определяет тип отчёта по извлечённому тексту.
    Возвращает: "type1", "type2" или "unknown"
    """
    has_type1 = any(kw in text for kw in TYPE1_KEYWORDS)
    has_type2 = any(kw in text for kw in TYPE2_KEYWORDS)

    if has_type2:
        return "type2"
    elif has_type1:
        return "type1"
    else:
        return "unknown"


def _parse_type1_from_text(full_text: str) -> list[TestPoint]:
    """
    Парсит данные Типа 1 из текста PDF.
    """
    points = []
    lines = full_text.split("\n")

    # Ищем строку-заголовок таблицы результатов
    header_line_idx = None
    for i, line in enumerate(lines):
        if "Расход" in line and ("секц" in line or "сек." in line or "ст.эт" in line):
            header_line_idx = i
            break
        if "м3/сут" in line and "метр" in line and "кВт" in line:
            header_line_idx = i - 1 # Иногда слово Расход съедается
            break

    # Пропускаем строку единиц измерения (м3/сут, метр, кВт)
    data_start = header_line_idx + 1 if header_line_idx is not None else 0
    for i in range(data_start, min(data_start + 3, len(lines))):
        if "м3/сут" in lines[i] or "метр" in lines[i] or "кВт" in lines[i]:
            data_start = i + 1
            break

    # Парсим строки данных
    for i in range(data_start, len(lines)):
        line = lines[i].strip()
        if not line:
            continue
        # Строка данных начинается с числа (расход)
        values = line.split()
        if not values:
            continue

        first_val = parse_number(values[0])
        if first_val is None or first_val < 0:
            # Не числовая строка — конец таблицы
            if points:
                break
            continue

        # В Тип 1 нам нужно минимум 10 значений
        if len(values) < 10:
            continue

        try:
            flow_str = values[0].replace(",", ".")
            # Универсальное исправление для разделителей тысяч (любое число вида 1.XXX или 2.XXX)
            if re.match(r'^\d\.\d{3}$', flow_str):
                flow_str = flow_str.replace(".", "")
                
            flow_rate = parse_number(flow_str)     # Расход
            h_section = parse_number(values[3])    # Н, секц.
            p_section = parse_number(values[7])    # P сек. (находится на 7-м индексе, а не на 9-м)

            if flow_rate is not None and h_section is not None and p_section is not None:
                points.append(TestPoint(
                    flow_rate=flow_rate,
                    h_section=h_section,
                    p_section=p_section,
                ))
        except (IndexError, ValueError):
            continue

    # Альтернативный подход (для OCR): ищем по позициям (X-координатам) относительно заголовка
    if not points:
        flow_pos = -1
        h_pos = -1
        p_pos = -1
        
        # Пытаемся найти позиции заголовков
        if header_line_idx is not None:
            header_line = lines[header_line_idx]
            # Учитываем возможные ошибки OCR (например, латинская x в слове Расход)
            flow_m = re.search(r'Рас[xх]од', header_line, re.IGNORECASE)
            h_m = re.search(r'[HН][\s,\.]*сек', header_line, re.IGNORECASE)
            p_m = re.search(r'[PР][\s,\.]*сек', header_line, re.IGNORECASE)
            
            if flow_m: flow_pos = flow_m.start()
            if h_m: h_pos = h_m.start()
            if p_m: p_pos = p_m.start()
            
        # Если какие-то заголовки не распознались, используем стандартные позиции
        # (поскольку мы выравниваем текст пробелами при OCR, колонки всегда примерно в одном месте)
        if flow_pos == -1: flow_pos = 35
        if h_pos == -1: h_pos = 95
        if p_pos == -1: p_pos = 190

        for line in lines:
            line_str = line.rstrip('\n') 
            
            if any(stop in line_str for stop in [
                "Данные СКЗ", "виброскорости", "Характеристика насоса",
                "Верх_X", "Критерий", "По результатам", "Page "
            ]):
                if points:
                    break
                continue
            
            # Ищем все числа и их позиции
            tokens = list(re.finditer(r'-?\d+[\.,]?\d*', line_str))
            valid_numbers = []
            for m in tokens:
                t = m.group()
                val = parse_number(t)
                if val is not None:
                    valid_numbers.append({'val': val, 'start': m.start()})
            
            if len(valid_numbers) >= 3:
                def find_closest(target_pos, max_dist=40):
                    best = None
                    best_dist = max_dist
                    for n in valid_numbers:
                        dist = abs(n['start'] - target_pos)
                        if dist < best_dist:
                            best_dist = dist
                            best = n['val']
                    return best
                    
                flow_rate = find_closest(flow_pos, 40)
                h_section = find_closest(h_pos, 40)
                p_section = find_closest(p_pos, 50) # Для мощности даем больший допуск
                        
                if flow_rate is not None and h_section is not None and p_section is not None:
                    if 0 <= flow_rate < 2000 and h_section > 0:
                        points.append(TestPoint(
                            flow_rate=flow_rate,
                            h_section=h_section,
                            p_section=p_section,
                        ))

    return points


def _extract_equipment_id(text: str) -> str:
    """
    Извлекает Equipment ID / серийный номер насоса из текста.
    """
    patterns = [
        r"Equipment\s*ID\s*[:\.]?\s*([\w\-]+)",
        r"Серийный\s*№\s*насоса\s*[:\.]?\s*([\w\-]+)",
        r"[СC]ер\.?\s*ном\.?\s*насоса\s*[:\.]?\s*([\w\-]+)",
    ]
    for pattern in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            return match.group(1)
    return ""


def _extract_stages_from_type1(text: str) -> Optional[int]:
    """
    Извлекает количество ступеней из текста протокола Типа 1.
    """
    # Прямой поиск "Кол-во ступеней"
    match = re.search(r"ступеней\s*[:\.]?\s*(\d+)", text, flags=re.IGNORECASE)
    if match:
        return int(match.group(1))
    # Поиск в заголовке вида "MT5A-100-500 - 20ст."
    match = re.search(r"(\d+)\s*ст\.", text)
    if match:
        return int(match.group(1))
    return None


def parse_type1(pdf_path: str, text_override: str = None, ocr_used: bool = False) -> ParseResult:
    """
    Парсер Типа 1
    Данные уже посчитаны на всю секцию.
    Args:
        pdf_path: путь к PDF файлу
        text_override: если задан, используется вместо извлечения из PDF (для OCR)
    """
    result = ParseResult(report_type="type1")

    try:
        if text_override:
            full_text = text_override
        else:
            full_text = ""
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages:
                    page_text = page.extract_text() or ""
                    full_text += page_text + "\n"

        result.equipment_id = _extract_equipment_id(full_text)
        result.stages = _extract_stages_from_type1(full_text)
        result.points = _parse_type1_from_text(full_text)

        if not result.points:
            result.error = "Тип 1: таблица результатов найдена, но данные не извлечены"

    except Exception as e:
        result.error = f"Ошибка парсинга Тип 1: {e}"

    return result


def _parse_type2_from_text(full_text: str, stages: int, ocr_used: bool = False) -> list[TestPoint]:
    """
    Парсит данные Типа 2 из текста PDF.
    """
    points = []
    lines = full_text.split("\n")

    # Ограничиваем парсинг областью до "Отклонения результатов"
    end_idx = len(lines)
    for i, line in enumerate(lines):
        if "Отклонения результатов" in line:
            end_idx = i
            break

    for line in lines[:end_idx]:
        line_stripped = line.strip()
        # Ищем строки вида "Точка N ...", также с учетом OCR ошибок ("Точка |", "Точка2")
        match = re.match(r"Точка\s*[\|\dlI]*\s+(.*)", line_stripped, flags=re.IGNORECASE)
        if not match:
            continue

        rest = match.group(1)
        values = rest.split()
        
        # Нам нужно как минимум 3 значения с конца
        if len(values) < 3:
            logger.debug(f"Skipping: values len < 3 for line: {line_stripped}")
            continue

        try:
            flow_rate = parse_number(values[-3])      # Расход (м3/сут)
            head_per_stage = parse_number(values[-2])  # НАПОР/СТ (м)
            power_per_stage = parse_number(values[-1]) # Мощн./ст (кВт)

            # Эвристика для исправления потерянных точек в OCR
            if ocr_used:
                if head_per_stage and head_per_stage > 100:
                    logger.debug(f"OCR correction head_per_stage: {head_per_stage} -> {head_per_stage / 100.0}")
                    head_per_stage = head_per_stage / 100.0
                if power_per_stage and power_per_stage > 10:
                    # Мощность на ступень обычно < 1 кВт (например 0.1)
                    corrected = power_per_stage / 10000.0 if power_per_stage > 1000 else power_per_stage / 100.0
                    logger.debug(f"OCR correction power_per_stage: {power_per_stage} -> {corrected}")
                    power_per_stage = corrected

            if flow_rate is not None and head_per_stage is not None and power_per_stage is not None:
                points.append(TestPoint(
                    flow_rate=flow_rate,
                    h_section=head_per_stage * stages,
                    p_section=power_per_stage * stages,
                ))
            else:
                logger.debug(f"Skipping: flow_rate={flow_rate}, head={head_per_stage}, power={power_per_stage}")
        except Exception as e:
            logger.debug(f"Error parsing values: {e} for line: {line_stripped}")
            continue

    # Сортировка по возрастанию расхода
    points.sort(key=lambda p: p.flow_rate)
    return points


def parse_type2(pdf_path: str, text_override: str = None, ocr_used: bool = False) -> ParseResult:
    """
    Парсер Типа 2
    Данные даны на одну ступень — нужно умножить на количество ступеней.

    Args:
        pdf_path: путь к PDF файлу
        text_override: если задан, используется вместо извлечения из PDF (для OCR)
    """
    result = ParseResult(report_type="type2")

    try:
        if text_override:
            full_text = text_override
        else:
            full_text = ""
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages:
                    page_text = page.extract_text() or ""
                    full_text += page_text + "\n"

        result.equipment_id = _extract_equipment_id(full_text)

        # Ищем кол-во ступеней (с защитой от OCR-опечаток в слове 'Кол-во')
        stages_match = re.search(r"ступеней\s*[:\.]?\s*(\d+)", full_text, flags=re.IGNORECASE)
        if stages_match:
            stages = int(stages_match.group(1))
        else:
            result.error = "Тип 2: не найдено поле 'Кол-во ступеней'"
            return result

        result.stages = stages
        result.points = _parse_type2_from_text(full_text, stages, ocr_used=ocr_used)

        if not result.points:
            result.error = "Тип 2: строки 'Точка N' не найдены или данные не извлечены"

    except Exception as e:
        result.error = f"Ошибка парсинга Тип 2: {e}"

    return result


def parse_pdf(pdf_path: str, text_override: str = None, ocr_used: bool = False) -> ParseResult:
    """
    Основная функция парсинга одного PDF-файла.

    1. Извлекает текст из всех страниц.
    2. Если текст пуст — помечает needs_ocr=True.
    3. Определяет тип отчёта.
    4. Вызывает соответствующий парсер.

    Args:
        pdf_path: путь к PDF файлу
        text_override: если задан (напр. из OCR), используется вместо pdfplumber

    Returns:
        ParseResult с данными или ошибкой
    """
    result = ParseResult()

    try:
        if text_override:
            full_text = text_override
        else:
            full_text = ""
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages:
                    page_text = page.extract_text() or ""
                    full_text += page_text + "\n"

        # Проверяем наличие текстового слоя
        if len(full_text.strip()) < MIN_TEXT_LENGTH:
            result.needs_ocr = True
            return result

        # Определяем тип отчёта
        report_type = detect_report_type(full_text)

        if report_type == "type2":
            return parse_type2(pdf_path, text_override=full_text, ocr_used=ocr_used)
        elif report_type == "type1":
            return parse_type1(pdf_path, text_override=full_text, ocr_used=ocr_used)
        else:
            result.report_type = "unknown"
            result.error = f"Неизвестный тип отчёта — не найдены ключевые слова ни Типа 1, ни Типа 2"
            return result

    except Exception as e:
        result.error = f"Ошибка открытия PDF: {e}"
        return result

"""
OCR fallback для PDF без текстового слоя.
Использует paddleocr + pdf2image для извлечения текста из сканов.
"""


_POPPLER_CANDIDATES = [
    r"C:\Program Files\poppler-*\Library\bin",
    r"C:\Program Files\poppler*\bin",
    r"C:\Program Files (x86)\poppler*\bin",
    os.path.expandvars(r"%LOCALAPPDATA%\poppler*\Library\bin"),
    os.path.expandvars(r"%LOCALAPPDATA%\poppler*\bin"),
    r"C:\poppler*\bin",
    r"C:\poppler*\Library\bin",
    r"C:\tools\poppler*\bin",
]

def _find_poppler_bin() -> Optional[str]:
    """Ищет папку bin poppler через glob (поддержка версий в имени)."""
    for pattern in _POPPLER_CANDIDATES:
        matches = glob.glob(pattern)
        for match in matches:
            if os.path.isdir(match):
                # Проверяем что внутри есть pdftoppm
                if os.path.isfile(os.path.join(match, "pdftoppm.exe")) or \
                   os.path.isfile(os.path.join(match, "pdftoppm")):
                    return match
    return None

def _configure_ocr_paths():
    """Настраивает пути к Poppler если он не в PATH."""
    poppler_path = _find_poppler_bin()
    if poppler_path:
        logger.info(f"Poppler найден: {poppler_path}")
    return poppler_path

# Кешируем poppler path при импорте модуля
_POPPLER_PATH = _configure_ocr_paths()

# Кеш экземпляра PaddleOCR (инициализируется лениво)
_OCR_ENGINE = None



def check_ocr_available() -> tuple[bool, str]:
    """
    Проверяет доступность OCR-зависимостей (paddleocr, pdf2image, poppler).

    Returns:
        (доступно: bool, сообщение: str)
    """
    errors = []

    # Проверяем paddleocr
    try:
        import paddleocr
        logger.info(f"PaddleOCR версия: {getattr(paddleocr, '__version__', 'unknown')}")
    except ImportError:
        errors.append("Библиотека paddleocr не установлена (pip install paddlepaddle paddleocr)")

    # Проверяем pdf2image
    try:
        import pdf2image
        # Проверяем poppler
        if _POPPLER_PATH is None:
            try:
                pdf2image.convert_from_bytes(b"%PDF-1.4\n", dpi=72)
            except Exception as e:
                err_str = str(e).lower()
                if "poppler" in err_str or "pdftoppm" in err_str:
                    errors.append(
                        "poppler не найден. Скачайте: https://github.com/oschwartz10612/poppler-windows/releases и добавьте папку bin в PATH"
                    )
                # Другие ошибки (невалидный PDF) — ожидаемы, poppler доступен
    except ImportError:
        errors.append("Библиотека pdf2image не установлена")

    if errors:
        return False, "; ".join(errors)
    return True, "OCR доступен"


def _group_ocr_blocks_to_lines(texts, polys) -> str:
    """Группирует отдельные текстовые блоки в строки на основе их Y-координат."""
    if not texts or not polys:
        return ""
        
    blocks = []
    for text, poly in zip(texts, polys):
        ys = [p[1] for p in poly]
        xs = [p[0] for p in poly]
        min_y, max_y = min(ys), max(ys)
        min_x = min(xs)
        cy = (min_y + max_y) / 2
        h = max_y - min_y
        blocks.append({'text': text, 'cy': cy, 'min_x': min_x, 'h': h})
        
    # Сортируем по Y (сверху вниз)
    blocks.sort(key=lambda b: b['cy'])
    
    lines = []
    current_line = [blocks[0]]
    
    for block in blocks[1:]:
        prev_block = current_line[-1]
        # Порог склейки — 60% от высоты самого большого блока
        threshold = max(prev_block['h'], block['h']) * 0.6
        if abs(block['cy'] - prev_block['cy']) < threshold:
            current_line.append(block)
        else:
            lines.append(current_line)
            current_line = [block]
            
    if current_line:
        lines.append(current_line)
        
    text_lines = []
    # Эвристика: сколько пикселей на один символ. 
    # При dpi=200-300 ширина символа обычно около 15 пикселей.
    char_width = 15.0 
    
    for line in lines:
        # Сортируем блоки внутри строки слева направо
        line.sort(key=lambda b: b['min_x'])
        
        line_str = ""
        for b in line:
            target_index = int(b['min_x'] / char_width)
            
            # Добавляем пробелы, чтобы слово начиналось ровно с нужного индекса
            if len(line_str) < target_index:
                line_str += " " * (target_index - len(line_str))
            elif len(line_str) > target_index:
                # Если слова перекрываются (слишком близко), ставим хотя бы 1 пробел
                line_str += " "
                
            line_str += b['text']
            
        text_lines.append(line_str)
        
    return "\n".join(text_lines)

def _get_ocr_engine():
    """Лениво инициализирует PaddleOCR один раз и кеширует экземпляр на уровне модуля."""
    global _OCR_ENGINE
    if _OCR_ENGINE is None:
        from paddleocr import PaddleOCR
        # Отключаем mkldnn на случай конфликтов
        os.environ["FLAGS_use_mkldnn"] = "0"
        _OCR_ENGINE = PaddleOCR(
            use_doc_orientation_classify=True,
            use_doc_unwarping=True,
            use_textline_orientation=True,
            lang='ru',
            text_det_thresh=0.25
        )
        logger.info("PaddleOCR инициализирован (кеш)")
    return _OCR_ENGINE


def ocr_pdf_to_text(pdf_path: str, dpi: int = 200) -> Optional[str]:
    """
    Конвертирует PDF в изображения и применяет OCR.

    Args:
        pdf_path: путь к PDF файлу
        dpi: разрешение рендера (по умолчанию 200, лучше подходит для размеров символов PaddleOCR)

    Returns:
        Извлечённый текст или None при ошибке
    """
    try:
        import numpy as np
        from pdf2image import convert_from_path
    except ImportError as e:
        logger.error(f"OCR зависимости недоступны: {e}")
        return None

    try:
        # Инициализация PaddleOCR (кешируется на уровне модуля)
        ocr = _get_ocr_engine()

        # Конвертируем PDF в изображения
        convert_kwargs = {"dpi": dpi}
        if _POPPLER_PATH:
            convert_kwargs["poppler_path"] = _POPPLER_PATH

        images = convert_from_path(pdf_path, **convert_kwargs)

        all_text = []
        for i, image in enumerate(images):
            # Конвертируем PIL Image (RGB) в numpy-массив и меняем порядок каналов на BGR
            img_arr = np.array(image)
            img_bgr = img_arr[:, :, ::-1]

            logger.info(f"Запуск PaddleOCR для страницы {i + 1}/{len(images)}...")
            result = ocr.predict(img_bgr)
            
            page_texts = []
            page_polys = []
            for res in result:
                if 'rec_texts' in res and 'dt_polys' in res:
                    page_texts.extend(res['rec_texts'])
                    page_polys.extend(res['dt_polys'])
            
            # Группируем слова в строки
            text = _group_ocr_blocks_to_lines(page_texts, page_polys)
            all_text.append(text)
            logger.info(f"OCR страница {i + 1}/{len(images)}: извлечено строк: {len(text.splitlines())}")

        return "\n".join(all_text)

    except Exception as e:
        logger.error(f"Ошибка OCR для {pdf_path}: {e}")
        return None


def parse_with_ocr(pdf_path: str, ocr_available: Optional[tuple[bool, str]] = None) -> ParseResult:
    """
    Обработка PDF через OCR: конвертация в текст + парсинг.
    Результат помечается флагом ocr_used=True для маркировки
    в Excel как «требует ручной проверки».
    Args:
        pdf_path: путь к PDF файлу
        ocr_available: результат ранее выполненной check_ocr_available() (для горячего цикла);
                       если None — проверка выполняется внутри (прямой вызов)
    Returns:
        ParseResult с данными (или ошибкой)
    """
    # Проверяем доступность OCR (один раз в цикле, либо при прямом вызове)
    if ocr_available is not None:
        available, message = ocr_available
    else:
        available, message = check_ocr_available()
    if not available:
        result = ParseResult()
        result.error = f"OCR недоступен: {message}"
        return result

    # Извлекаем текст через OCR
    ocr_text = ocr_pdf_to_text(pdf_path)
    if ocr_text is None or len(ocr_text.strip()) < 50:
        result = ParseResult()
        result.error = "OCR не смог извлечь достаточно текста из PDF"
        return result

    # Парсим извлечённый текст как обычный PDF
    result = parse_pdf(pdf_path, text_override=ocr_text, ocr_used=True)
    result.ocr_used = True
    return result


"""
Экспорт результатов парсинга в .xlsx файл.
Каждое месторождение — на отдельном листе.
"""


@dataclass
class ExcelRow:
    """Одна строка в итоговом Excel-файле"""
    field_name: str       # Название месторождения
    well_number: str      # Номер скважины
    flow_rate: float      # Расход, м³/сут
    h_section: float      # H секции, м
    p_section: float      # P секции, кВт
    ocr_used: bool = False  # Данные получены через OCR
    section_index: int = 0  # Порядковый номер секции (для заголовков)
    equipment_id: str = ""  # Equipment ID / серийный номер насоса
    stages: int = 0         # Количество ступеней (0 = неизвестно)


# Стили (создаются один раз)
_HEADER_FONT = Font(name="Calibri", bold=True, size=11, color="FFFFFF")
_HEADER_FILL = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
_HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

_DATA_FONT = Font(name="Calibri", size=11)
_DATA_ALIGN = Alignment(horizontal="center", vertical="center")
_NUM_ALIGN = Alignment(horizontal="right", vertical="center")

_OCR_FILL = PatternFill(start_color="FFFF99", end_color="FFFF99", fill_type="solid")

_THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)

_HEADERS = [
    "Скважина",
    "Расход (м³/сут)",
    "H секции (м)",
    "P секции (кВт)",
    "Источник",
]

_COLUMN_WIDTHS = [15, 18, 16, 16, 12]

# Стиль для заголовков секций
_SECTION_FONT = Font(name="Calibri", bold=True, size=11, color="FFFFFF")
_SECTION_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
_SECTION_ALIGN = Alignment(horizontal="left", vertical="center")


def _sanitize_sheet_name(name: str) -> str:
    """
    Приводит имя листа к допустимому формату Excel.
    Убирает запрещённые символы и обрезает до 31 символа.
    """
    forbidden = r'\\/*[]:?'
    result = name
    for ch in forbidden:
        result = result.replace(ch, "_")
    return result[:31] if result else "Лист"


def _build_section_label(section_num: int, row_data: ExcelRow) -> str:
    """Собирает текст заголовка секции."""
    parts = [f"Секция {section_num}"]
    if row_data.stages:
        parts.append(f"число ступеней секции - {row_data.stages}")
    if row_data.equipment_id:
        parts.append(f"Equipment id - {row_data.equipment_id}")
    return "  |  ".join(parts)


def _fill_sheet(ws, rows: list[ExcelRow]) -> None:
    """Заполняет один лист данными с форматированием и заголовками секций."""
    # Заголовки таблицы
    for col_idx, header in enumerate(_HEADERS, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.alignment = _HEADER_ALIGN
        cell.border = _THIN_BORDER

    # Группируем строки по секциям (section_index)
    from itertools import groupby
    current_row = 2
    section_num = 0

    for section_idx, section_rows in groupby(rows, key=lambda r: r.section_index):
        section_rows_list = list(section_rows)
        section_num += 1

        # Вставляем заголовок секции (объединённая строка)
        label = _build_section_label(section_num, section_rows_list[0])
        cell = ws.cell(row=current_row, column=1, value=label)
        cell.font = _SECTION_FONT
        cell.fill = _SECTION_FILL
        cell.alignment = _SECTION_ALIGN
        # Объединяем ячейки заголовка секции через все столбцы
        ws.merge_cells(start_row=current_row, start_column=1,
                       end_row=current_row, end_column=len(_HEADERS))
        # Применяем стиль ко всем ячейкам объединённого диапазона
        for col_idx in range(1, len(_HEADERS) + 1):
            c = ws.cell(row=current_row, column=col_idx)
            c.fill = _SECTION_FILL
            c.border = _THIN_BORDER
        current_row += 1

        # Вставляем данные секции
        for row_data in section_rows_list:
            values = [
                row_data.well_number,
                round(row_data.flow_rate, 2),
                round(row_data.h_section, 2),
                round(row_data.p_section, 4),
                "OCR" if row_data.ocr_used else "Текст",
            ]

            for col_idx, value in enumerate(values, 1):
                cell = ws.cell(row=current_row, column=col_idx, value=value)
                cell.font = _DATA_FONT
                cell.border = _THIN_BORDER

                if col_idx in (2, 3, 4):
                    cell.alignment = _NUM_ALIGN
                else:
                    cell.alignment = _DATA_ALIGN

                if row_data.ocr_used:
                    cell.fill = _OCR_FILL

            current_row += 1

    # Ширина столбцов
    for col_idx, width in enumerate(_COLUMN_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    # Закрепление заголовка
    ws.freeze_panes = "A2"


def export_to_xlsx(rows: list[ExcelRow], output_path: str) -> None:
    """
    Экспортирует данные в Excel-файл.
    Args:
        rows: список строк для записи
        output_path: путь к выходному .xlsx файлу
    """
    # Группировка по месторождению
    groups: dict[str, list[ExcelRow]] = defaultdict(list)
    for row in rows:
        groups[row.field_name].append(row)

    wb = Workbook()

    if not groups:
        # Нет данных — сохраняем пустой файл с сообщением
        ws = wb.active
        ws.title = "Нет данных"
        ws.cell(row=1, column=1, value="Данные не извлечены.")
        wb.save(output_path)
        return

    # Удаляем дефолтный лист, создадим свои
    wb.remove(wb.active)

    for field_name, field_rows in groups.items():
        sheet_name = _sanitize_sheet_name(field_name)

        # Если лист с таким именем уже есть (например из-за обрезки) — добавляем суффикс
        existing_names = [ws.title for ws in wb.worksheets]
        if sheet_name in existing_names:
            i = 2
            while f"{sheet_name[:28]}_{i}" in existing_names:
                i += 1
            sheet_name = f"{sheet_name[:28]}_{i}"

        ws = wb.create_sheet(title=sheet_name)
        _fill_sheet(ws, field_rows)

    wb.save(output_path)


"""
Основная логика обработки: распаковка архива, обход файлов, оркестрация парсинга.
"""


# Автоопределение пути к UnRAR/7z на Windows
_UNRAR_CANDIDATES = [
    r"C:\Program Files\WinRAR\UnRAR.exe",
    r"C:\Program Files (x86)\WinRAR\UnRAR.exe",
    r"C:\Program Files\7-Zip\7z.exe",
    r"C:\Program Files (x86)\7-Zip\7z.exe",
]
for _candidate in _UNRAR_CANDIDATES:
    if os.path.isfile(_candidate):
        if "7z" in os.path.basename(_candidate).lower():
            rarfile.UNRAR_TOOL = _candidate
            rarfile.OPEN_ARGS = None
            rarfile.EXTRACT_ARGS = None
            rarfile.TEST_ARGS = None
        else:
            rarfile.UNRAR_TOOL = _candidate
        break


def setup_file_logging(log_path: str) -> None:
    """
    Настраивает логирование в файл.

    Args:
        log_path: путь к файлу лога
    """
    root_logger = logging.getLogger("ecn_parser")
    root_logger.setLevel(logging.DEBUG)

    # Убираем старые файловые хендлеры (на случай повторного вызова)
    for handler in root_logger.handlers[:]:
        if isinstance(handler, logging.FileHandler):
            root_logger.removeHandler(handler)
            handler.close()

    file_handler = logging.FileHandler(log_path, mode="w", encoding="utf-8")
    file_handler.setLevel(logging.DEBUG)
    formatter = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    file_handler.setFormatter(formatter)
    root_logger.addHandler(file_handler)


@dataclass
class ProcessingSummary:
    """Сводка по обработке архива."""
    total_pdfs: int = 0
    successful: int = 0
    ocr_processed: int = 0
    errors: list[str] = field(default_factory=list)
    output_path: str = ""
    log_path: str = ""
    total_rows: int = 0


def _find_pdfs_in_directory(directory: str) -> list[tuple[str, str, str]]:
    """
    Рекурсивно ищет PDF-файлы в распакованном каталоге.
    Возвращает список кортежей (pdf_path, well_number, field_name).
    Структура архива: подпапки вида `номерскважины_куст название месторождения`.
    Если PDF лежит в корне архива — пробуем парсить имя файла.
    """
    results = []

    for root, dirs, files in os.walk(directory):
        for filename in files:
            if not filename.lower().endswith(".pdf"):
                continue

            pdf_path = os.path.join(root, filename)

            # Определяем папку относительно корня распаковки
            rel_path = os.path.relpath(root, directory)

            if rel_path == ".":
                # PDF в корне — парсим имя файла (без расширения)
                name_without_ext = os.path.splitext(filename)[0]
                well_number, field_name = parse_folder_name(name_without_ext)
            else:
                # PDF в подпапке — парсим имя первой подпапки
                top_folder = rel_path.split(os.sep)[0]
                well_number, field_name = parse_folder_name(top_folder)

            results.append((pdf_path, well_number, field_name))

    return results


def process_archive(
    rar_path: str,
    output_path: str,
    progress_callback: Optional[Callable[[str], None]] = None,
    step_callback: Optional[Callable[[int, int], None]] = None,
) -> ProcessingSummary:
    """
    Основной конвейер обработки .rar-архива.

    1. Распаковывает архив во временную папку.
    2. Находит все PDF внутри.
    3. Парсит каждый PDF (с OCR fallback при необходимости).
    4. Формирует Excel с результатами.
    5. Очищает временную директорию.

    Args:
        rar_path: путь к .rar файлу
        output_path: путь к выходному .xlsx файлу
        progress_callback: функция для обновления прогресса (принимает строку сообщения)
        step_callback: функция для обновления полосы прогресса (текущий шаг, всего шагов)

    Returns:
        ProcessingSummary со сводкой обработки
    """
    summary = ProcessingSummary()
    summary.output_path = output_path
    temp_dir = None

    # Настраиваем логирование в файл рядом с результатом
    log_path = os.path.splitext(output_path)[0] + ".log"
    setup_file_logging(log_path)
    summary.log_path = log_path

    def log(msg: str):
        """Логирование + отправка в GUI."""
        logger.info(msg)
        if progress_callback:
            progress_callback(msg)

    try:
        # Распаковка архива
        temp_dir = tempfile.mkdtemp(prefix="ecn_parser_")
        log(f"Распаковка архива: {os.path.basename(rar_path)}...")

        try:
            with rarfile.RarFile(rar_path) as rf:
                rf.extractall(temp_dir)
        except rarfile.BadRarFile:
            summary.errors.append(f"Файл не является корректным .rar архивом: {rar_path}")
            log("ОШИБКА: файл не является корректным .rar архивом")
            return summary
        except Exception as e:
            summary.errors.append(f"Ошибка распаковки: {e}")
            log(f"ОШИБКА распаковки: {e}")
            return summary

        log("Архив распакован. Поиск PDF-файлов...")

        # Поиск PDF-файлов
        pdf_files = _find_pdfs_in_directory(temp_dir)
        summary.total_pdfs = len(pdf_files)

        if not pdf_files:
            summary.errors.append("В архиве не найдено PDF-файлов")
            log("ОШИБКА: в архиве нет PDF-файлов")
            return summary

        log(f"Найдено PDF: {len(pdf_files)}")

        # Однократная проверка доступности OCR (до горячего цикла по файлам)
        ocr_available = check_ocr_available()
        if not ocr_available[0]:
            log(f"OCR недоступен: {ocr_available[1]}")

        # Парсинг каждого PDF
        all_rows: list[ExcelRow] = []
        section_counter = 0  # Глобальный счётчик секций

        for idx, (pdf_path, well_number, field_name) in enumerate(pdf_files, 1):
            if step_callback:
                step_callback(idx - 1, len(pdf_files))

            pdf_filename = os.path.basename(pdf_path)
            log(f"[{idx}/{len(pdf_files)}] Обработка: {pdf_filename}")

            # Парсим PDF
            result: ParseResult = parse_pdf(pdf_path)

            # Если нужен OCR — пробуем
            if result.needs_ocr:
                log(f"  → Текстовый слой отсутствует, попытка OCR...")
                result = parse_with_ocr(pdf_path, ocr_available=ocr_available)

                if result.error:
                    summary.errors.append(f"{pdf_filename}: {result.error}")
                    log(f"  ✗ OCR ошибка: {result.error}")
                    continue
                else:
                    summary.ocr_processed += 1
                    log(f"  → OCR: извлечено {len(result.points)} точек (требует проверки)")

            elif result.error:
                summary.errors.append(f"{pdf_filename}: {result.error}")
                log(f"  ✗ Ошибка: {result.error}")
                continue

            # Добавляем точки в результаты
            if result.points:
                section_counter += 1
                for point in result.points:
                    all_rows.append(ExcelRow(
                        field_name=field_name,
                        well_number=well_number,
                        flow_rate=point.flow_rate,
                        h_section=point.h_section,
                        p_section=point.p_section,
                        ocr_used=result.ocr_used,
                        section_index=section_counter,
                        equipment_id=result.equipment_id or "",
                        stages=result.stages or 0,
                    ))
                summary.successful += 1
                log(f"  ✓ Тип {result.report_type}: {len(result.points)} точек"
                    + (f" (×{result.stages} ступеней)" if result.stages else "")
                    + (f" [ID: {result.equipment_id}]" if result.equipment_id else ""))
            else:
                summary.errors.append(f"{pdf_filename}: данные не извлечены")
                log(f"  ✗ Данные не извлечены")

        # Экспорт в Excel
        summary.total_rows = len(all_rows)

        if all_rows:
            log(f"\nФормирование Excel: {len(all_rows)} строк...")
            export_to_xlsx(all_rows, output_path)
            log(f"Результат сохранён: {output_path}")
        else:
            log("Нет данных для экспорта.")

        # Итоговая сводка
        log(f"\n{'='*50}")
        log(f"ИТОГО:")
        log(f"  PDF обработано: {summary.successful} из {summary.total_pdfs}")
        if summary.ocr_processed:
            log(f"  Через OCR (требует проверки): {summary.ocr_processed}")
        if summary.errors:
            log(f"  Ошибки: {len(summary.errors)}")
            for err in summary.errors:
                log(f"    • {err}")
        log(f"  Строк в Excel: {summary.total_rows}")
        log(f"  Лог: {log_path}")
        log(f"{'='*50}")

    except Exception as e:
        summary.errors.append(f"Критическая ошибка: {e}")
        log(f"КРИТИЧЕСКАЯ ОШИБКА: {e}")

    finally:
        # Очистка временной директории
        if temp_dir and os.path.exists(temp_dir):
            try:
                shutil.rmtree(temp_dir)
                logger.info(f"Временная директория удалена: {temp_dir}")
            except Exception as e:
                logger.warning(f"Не удалось удалить временную директорию: {e}")

    return summary

# GUI

class ECNParserApp:
    """Главное окно приложения."""

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Парсер протоколов ЭЦН → Excel")
        self.root.geometry("700x520")
        self.root.minsize(600, 450)
        self.root.resizable(True, True)

        # Иконка и цвет фона
        self.root.configure(bg="#F0F0F0")

        self._processing = False
        self._selected_file = None

        self._build_ui()

    def _build_ui(self):
        """Построение интерфейса."""

        # --- Верхний фрейм: заголовок ---
        header_frame = tk.Frame(self.root, bg="#2F5496", height=50)
        header_frame.pack(fill=tk.X)
        header_frame.pack_propagate(False)

        title_label = tk.Label(
            header_frame,
            text="Парсер протоколов испытаний ЭЦН",
            font=("Segoe UI", 14, "bold"),
            fg="white",
            bg="#2F5496",
        )
        title_label.pack(pady=10)

        # --- Фрейм выбора файла ---
        file_frame = tk.LabelFrame(
            self.root,
            text="Входной файл",
            font=("Segoe UI", 10),
            padx=10,
            pady=8,
        )
        file_frame.pack(fill=tk.X, padx=15, pady=(15, 5))

        self.file_path_var = tk.StringVar(value="Файл не выбран")
        file_label = tk.Label(
            file_frame,
            textvariable=self.file_path_var,
            font=("Segoe UI", 9),
            fg="#555555",
            anchor="w",
        )
        file_label.pack(side=tk.LEFT, fill=tk.X, expand=True)

        browse_btn = tk.Button(
            file_frame,
            text="📂 Выбрать .rar",
            font=("Segoe UI", 9, "bold"),
            command=self._browse_file,
            bg="#2F5496",
            fg="white",
            activebackground="#1E3A6E",
            activeforeground="white",
            relief=tk.FLAT,
            padx=12,
            pady=4,
            cursor="hand2",
        )
        browse_btn.pack(side=tk.RIGHT, padx=(10, 0))

        # --- Кнопка запуска ---
        btn_frame = tk.Frame(self.root)
        btn_frame.pack(fill=tk.X, padx=15, pady=8)

        self.start_btn = tk.Button(
            btn_frame,
            text="▶  Начать обработку",
            font=("Segoe UI", 11, "bold"),
            command=self._start_processing,
            bg="#27AE60",
            fg="white",
            activebackground="#1E8C4E",
            activeforeground="white",
            relief=tk.FLAT,
            padx=20,
            pady=8,
            cursor="hand2",
            state=tk.DISABLED,
        )
        self.start_btn.pack(fill=tk.X)

        # --- Прогресс-бар ---
        self.progress = ttk.Progressbar(
            self.root,
            mode="indeterminate",
            length=300,
        )
        self.progress.pack(fill=tk.X, padx=15, pady=(0, 5))

        # --- Лог обработки ---
        log_frame = tk.LabelFrame(
            self.root,
            text="Лог обработки",
            font=("Segoe UI", 10),
            padx=5,
            pady=5,
        )
        log_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 10))

        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            font=("Consolas", 9),
            wrap=tk.WORD,
            state=tk.DISABLED,
            bg="#1E1E1E",
            fg="#D4D4D4",
            insertbackground="white",
            selectbackground="#264F78",
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)

        # Теги для цветного вывода
        self.log_text.tag_config("success", foreground="#4EC9B0")
        self.log_text.tag_config("error", foreground="#F44747")
        self.log_text.tag_config("warning", foreground="#DCDCAA")
        self.log_text.tag_config("info", foreground="#569CD6")
        self.log_text.tag_config("header", foreground="#C586C0")

        # --- Нижний фрейм: кнопка открытия результата ---
        bottom_frame = tk.Frame(self.root, bg="#F0F0F0")
        bottom_frame.pack(fill=tk.X, padx=15, pady=(0, 10))

        self.open_result_btn = tk.Button(
            bottom_frame,
            text="📊 Открыть результат",
            font=("Segoe UI", 9),
            command=self._open_result,
            state=tk.DISABLED,
            bg="#E0E0E0",
            relief=tk.FLAT,
            padx=12,
            pady=4,
            cursor="hand2",
        )
        self.open_result_btn.pack(side=tk.RIGHT)

        self._result_path = None

    def _browse_file(self):
        """Выбор .rar файла."""
        filepath = filedialog.askopenfilename(
            title="Выберите .rar архив с протоколами",
            filetypes=[("RAR архивы", "*.rar"), ("Все файлы", "*.*")],
        )
        if filepath:
            self._selected_file = filepath
            # Показываем короткое имя
            display_name = os.path.basename(filepath)
            self.file_path_var.set(display_name)
            self.start_btn.configure(state=tk.NORMAL)

    def _log(self, message: str):
        """Добавить сообщение в лог (потокобезопасно)."""
        self.root.after(0, self._append_log, message)

    def _append_log(self, message: str):
        """Добавить сообщение в лог (в главном потоке)."""
        self.log_text.configure(state=tk.NORMAL)

        # Определяем тег по содержимому
        tag = None
        if message.startswith("  ✓") or "сохранён" in message.lower():
            tag = "success"
        elif message.startswith("  ✗") or "ОШИБКА" in message or "ошибк" in message.lower():
            tag = "error"
        elif "OCR" in message or "⚠" in message:
            tag = "warning"
        elif message.startswith("===") or message.startswith("ИТОГО"):
            tag = "header"
        elif message.startswith("["):
            tag = "info"

        if tag:
            self.log_text.insert(tk.END, message + "\n", tag)
        else:
            self.log_text.insert(tk.END, message + "\n")

        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _start_processing(self):
        """Запуск обработки в отдельном потоке."""
        if self._processing or not self._selected_file:
            return

        self._processing = True
        self.start_btn.configure(state=tk.DISABLED)
        self.open_result_btn.configure(state=tk.DISABLED)

        # Переключаем прогресс-бар в determinate-режим и сбрасываем в 0
        self.progress.configure(mode="determinate")
        self.progress["maximum"] = 1
        self.progress["value"] = 0

        # Очистка лога
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state=tk.DISABLED)

        # Формируем путь к выходному файлу (рядом с архивом)
        rar_dir = os.path.dirname(self._selected_file)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_name = f"Результаты_ЭЦН_{timestamp}.xlsx"
        output_path = os.path.join(rar_dir, output_name)

        # Запуск в фоновом потоке
        thread = threading.Thread(
            target=self._process_thread,
            args=(self._selected_file, output_path),
            daemon=True,
        )
        thread.start()

    def _process_thread(self, rar_path: str, output_path: str):
        """Фоновый поток обработки."""
        try:
            summary = process_archive(
                rar_path=rar_path,
                output_path=output_path,
                progress_callback=self._log,
                step_callback=self._step,
            )

            if summary.total_rows > 0:
                self._result_path = output_path
                self.root.after(0, lambda: self.open_result_btn.configure(state=tk.NORMAL))

        except Exception as e:
            self._log(f"КРИТИЧЕСКАЯ ОШИБКА: {e}")

        finally:
            self.root.after(0, self._processing_done)

    def _step(self, current: int, total: int):
        """Потокобезопасное обновление прогресс-бара (determinate)."""
        self.root.after(0, self._update_progress, current, total)

    def _update_progress(self, current: int, total: int):
        """Обновление прогресс-бара в главном потоке."""
        if total > 0:
            self.progress.configure(mode="determinate")
            self.progress["maximum"] = total
            self.progress["value"] = current

    def _processing_done(self):
        """Обработка завершена — обновляем UI."""
        self._processing = False
        self.progress["value"] = 0
        self.start_btn.configure(state=tk.NORMAL)

    def _open_result(self):
        """Открыть папку с результатом."""
        if self._result_path and os.path.exists(self._result_path):
            # Открываем папку и выделяем файл
            folder = os.path.dirname(self._result_path)
            try:
                os.startfile(folder)
            except Exception as e:
                self._log(f"Не удалось открыть папку с результатом: {e}")


def main():
    """Точка входа приложения."""
    root = tk.Tk()
    app = ECNParserApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
