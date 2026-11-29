#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
מעבד זמני עבודה - גרסת שרת
יוצר דוחות אקסל (xlsx) בזיכרון מנתוני Google Sheets.
הלוגיקה העסקית זהה למקור; השינויים הם תשתיתיים בלבד:
  - אין כתיבה לדיסק ואין os.startfile
  - כל קובץ גוגל יורד פעם אחת בלבד (דרך פונקציית fetch_file)
  - פלט xlsx דרך openpyxl (במקום xls דרך xlwt)
"""

import io
import math
import logging
import datetime
from typing import Callable, Dict, List, Tuple, Optional
from zoneinfo import ZoneInfo
from dataclasses import dataclass, field
from enum import Enum

import pandas as pd
from openpyxl import Workbook as _XlWorkbook
from openpyxl.styles import Font
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

IL_TZ = ZoneInfo("Asia/Jerusalem")
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
TEXT_MIME = "text/plain"


def now_il() -> datetime.datetime:
    return datetime.datetime.now(IL_TZ)


# ---------------------------------------------------------------------------
# שכבת תאימות: מחליפה את xlwt בלי לשנות את שאר הקוד (sheet.write(row, col, value))
# ---------------------------------------------------------------------------

def _clean(value):
    """מנקה ערכים שאקסל לא מקבל: NaN, טיפוסי numpy, תווים לא חוקיים"""
    if value is None or value is pd.NaT:
        return None
    if hasattr(value, "item") and not isinstance(value, (str, bytes)):
        try:
            value = value.item()
        except Exception:
            pass
    if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
        return ""
    if isinstance(value, str):
        return ILLEGAL_CHARACTERS_RE.sub("", value)
    return value


class Sheet:
    def __init__(self, ws):
        self._ws = ws
        ws.sheet_view.rightToLeft = True

    def write(self, row: int, col: int, value, style=None):
        cell = self._ws.cell(row=row + 1, column=col + 1, value=_clean(value))
        if style == "bold":
            cell.font = Font(bold=True)


class Workbook:
    def __init__(self):
        self._wb = _XlWorkbook()
        self._wb.remove(self._wb.active)

    def add_sheet(self, name: str) -> Sheet:
        return Sheet(self._wb.create_sheet(title=name))

    def to_bytes(self) -> bytes:
        buf = io.BytesIO()
        self._wb.save(buf)
        return buf.getvalue()


# ---------------------------------------------------------------------------

class Month(Enum):
    """enum לחודשים"""
    SEPTEMBER = (9, '9', 'Sep')
    OCTOBER = (10, '10', 'Oct')
    NOVEMBER = (11, '11', 'Nov')
    DECEMBER = (12, '12', 'Dec')
    JANUARY = (1, '1', 'Jan')
    FEBRUARY = (2, '2', 'Feb')
    MARCH = (3, '03-2026', 'Mar')
    APRIL = (4, '04-2026', 'Apr')
    MAY = (5, '05-2026', 'May')
    JUNE = (6, '06-2026', 'June')
    JULY = (7, '07-2026', 'July')

    def __init__(self, number, sheet_name, short_name):
        self.number = number
        self.sheet_name = sheet_name
        self.short_name = short_name

    @classmethod
    def from_number(cls, month_number: int):
        """מחזיר חודש לפי מספר"""
        for month in cls:
            if month.number == month_number:
                return month
        raise ValueError(f"חודש {month_number} לא נמצא")

    @classmethod
    def resolve(cls, key):
        """מקבל שם לשונית (כמו '11' או '03-2026') או מספר חודש"""
        if isinstance(key, str):
            k = key.strip()
            for month in cls:
                if month.sheet_name == k:
                    return month
            if k.isdigit():
                return cls.from_number(int(k))
            valid = ", ".join(m.sheet_name for m in cls)
            raise ValueError(f"לא נמצא חודש עבור הלשונית '{key}'. לשוניות חוקיות: {valid}")
        return cls.from_number(int(key))


@dataclass
class Config:
    """הגדרות הסקריפט"""
    start_day: str = "3"
    delta_days: int = 6
    ignore_days: int = 0
    all_month: int = 1
    month: int = 11

    line: int = 3
    check_supp: str = "עדן"
    check_supp_enabled: bool = False
    default_salary: int = 120


@dataclass
class ProcessingStats:
    """סטטיסטיקות עיבוד"""
    failed_entries: List[Dict] = field(default_factory=list)
    parsing_errors: List[Dict] = field(default_factory=list)
    missing_data: List[Dict] = field(default_factory=list)
    successful_entries: int = 0
    total_entries_processed: int = 0

    @staticmethod
    def _ts() -> str:
        return now_il().strftime('%H:%M:%S')

    def add_failed_entry(self, entry: str, worker: str, row: int, col: int, error: str):
        self.failed_entries.append({
            'entry': entry, 'worker': worker, 'row': row, 'col': col,
            'error': error, 'timestamp': self._ts()
        })

    def add_parsing_error(self, entry: str, error: str, location: str):
        self.parsing_errors.append({
            'entry': entry, 'error': str(error), 'location': location,
            'timestamp': self._ts()
        })

    def add_missing_data(self, data_type: str, identifier: str, details: str):
        self.missing_data.append({
            'data_type': data_type, 'identifier': identifier, 'details': details,
            'timestamp': self._ts()
        })

    def get_summary(self) -> str:
        success_rate = (self.successful_entries / self.total_entries_processed * 100) if self.total_entries_processed > 0 else 0
        return f"""
📊 סיכום עיבוד:
✅ ערכים שעובדו בהצלחה: {self.successful_entries}
❌ ערכים שנכשלו: {len(self.failed_entries)}
⚠️  שגיאות פענוח: {len(self.parsing_errors)}
🔍 נתונים חסרים: {len(self.missing_data)}
📈 אחוז הצלחה: {success_rate:.1f}%
📝 סה"כ ערכים: {self.total_entries_processed}
"""


class GoogleSheetsUrls:
    """מזהי קבצי גוגל"""
    TIMESHEET = "1cR_Zn2_wDTrKKnkK-OOECRTp7lEyr2IfMdA0DwUz4Y4"
    SUPPLIERS = "1QnI1OA9A0oc2s1TC1smjHIZ82y_dRh3_vJ8MEaZVayY"
    LOCATIONS = "1R_ulhAt2wx3lZIlm6G7rV2buby1VwLMA"


class TimesheetProcessor:
    """מעבד זמני עבודה"""

    def __init__(self, config: Config, month: Month, fetch_file: Callable[[str], bytes]):
        self.config = config
        self.month = month
        self.fetch_file = fetch_file          # מקבל מזהה קובץ ומחזיר bytes של xlsx
        self.workers = []
        self.suppliers = []
        self.worker_data = {}
        self.supplier_data = {}
        self.days_to_check = []
        self.stats = ProcessingStats()
        self.logger = self._setup_logger()
        self.worker_detailed_work = {}
        self.location_rows = {'tnu': [], 'ashdod': [], 'arthur': [], 'malaki': [], 'tet': []}
        # קבצי פלט: (שם קובץ, תוכן, mime)
        self.outputs: List[Tuple[str, bytes, str]] = []

    def _setup_logger(self) -> logging.Logger:
        """לוגר לקונסול ולזיכרון (נשמר כקובץ טקסט בסוף הריצה)"""
        logger = logging.Logger(f"TimesheetProcessor.{id(self)}", level=logging.INFO)
        formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s', datefmt='%H:%M:%S')
        formatter.converter = lambda ts: datetime.datetime.fromtimestamp(ts, IL_TZ).timetuple()

        console_handler = logging.StreamHandler()
        console_handler.setFormatter(formatter)
        logger.addHandler(console_handler)

        self.log_stream = io.StringIO()
        memory_handler = logging.StreamHandler(self.log_stream)
        memory_handler.setFormatter(formatter)
        logger.addHandler(memory_handler)
        return logger

    def load_data(self) -> Dict[str, pd.DataFrame]:
        """טוען נתונים מ-Google Sheets (כל קובץ יורד פעם אחת)"""
        urls = GoogleSheetsUrls()
        data = {}
        excel_files: Dict[str, pd.ExcelFile] = {}

        def get_excel(sheet_id: str) -> pd.ExcelFile:
            if sheet_id not in excel_files:
                self.logger.info(f"⬇️ מוריד קובץ {sheet_id[:8]}...")
                excel_files[sheet_id] = pd.ExcelFile(io.BytesIO(self.fetch_file(sheet_id)))
            return excel_files[sheet_id]

        sheets_to_load = [
            ('timesheet', urls.TIMESHEET, self.month.sheet_name),
            ('suppliers_s', urls.SUPPLIERS, 'ס'),
            ('workers', urls.SUPPLIERS, 'ע'),
            ('tnufa', urls.LOCATIONS, 'תנופה'),
            ('tzamarot', urls.LOCATIONS, '2'),
            ('arthur', urls.LOCATIONS, '3'),
            ('ashdod', urls.LOCATIONS, 'אשדוד'),
            ('malaki', urls.LOCATIONS, 'קרית מלאכי'),
            ('tet', urls.LOCATIONS, '6')
        ]

        for sheet_name, sheet_id, tab_name in sheets_to_load:
            try:
                xl = get_excel(sheet_id)
                if sheet_name == 'timesheet':
                    data[sheet_name] = xl.parse(sheet_name=tab_name, header=None)
                else:
                    data[sheet_name] = xl.parse(sheet_name=tab_name)

                self.logger.info(f"✅ נטען: {sheet_name} ({data[sheet_name].shape[0]}x{data[sheet_name].shape[1]})")

            except Exception as e:
                self.logger.error(f"❌ שגיאה בטעינת {sheet_name}: {e}")
                self.stats.add_parsing_error(f"Sheet: {sheet_name}", str(e), "load_data")
                raise

        self.logger.info("✅ כל הנתונים נטענו בהצלחה")
        return data

    def extract_workers(self, df: pd.DataFrame) -> List[str]:
        """מחלץ רשימת עובדים"""
        workers = []
        for i in range(1, len(df.index)):
            if pd.notna(df.iloc[i, 0]):
                worker_name = str(df.iloc[i, 0]).strip()
                if worker_name:
                    workers.append(worker_name)
                    self.worker_detailed_work[worker_name] = []
        return workers

    def get_date_range(self, df: pd.DataFrame) -> Tuple[int, int]:
        """מחזיר טווח תאריכים לעיבוד"""
        if self.config.all_month:
            return 0, df.shape[1]

        start_col, stop_col = 0, 0

        for k in range(df.shape[1]):
            temp = str(df.iloc[0, k])
            date_parts = self._extract_date_parts(temp)

            if date_parts and int(self.config.start_day) == int(date_parts):
                start_col = k
                stop_col = k + self.config.delta_days
                break

        return start_col, stop_col

    def _extract_date_parts(self, date_str: str) -> Optional[str]:
        """מחלץ חלקי תאריך מטקסט"""
        for delimiter in ['-', '/', ' ']:
            parts = date_str.split(delimiter)
            if len(parts) > 1:
                return parts[0]
        return None

    def process_timesheet_data(self, df: pd.DataFrame, data: Dict[str, pd.DataFrame]) -> Dict:
        """מעבד נתוני זמנים"""
        results = {
            'workers': self.extract_workers(df),
            'suppliers': [],
            'worker_hours': {},
            'supplier_hours': {},
            'worker_days': {},
            'supplier_days': {},
            'worker_distance': {},
            'days_processed': []
        }

        start_col, stop_col = self.get_date_range(df)

        workbook = Workbook()
        sheet_tnu = workbook.add_sheet('tnu')
        sheet_ashdod = workbook.add_sheet('ashdod')
        sheet_arthur = workbook.add_sheet('arthur')
        sheet_malaki = workbook.add_sheet('malaki')
        sheet_tet = workbook.add_sheet('tet')

        # איפוס אוסף שורות המיקום
        self.location_rows = {k: [] for k in ('tnu', 'ashdod', 'arthur', 'malaki', 'tet')}

        for worker in results['workers']:
            results['worker_hours'][worker] = 0
            results['worker_days'][worker] = 0
            results['worker_distance'][worker] = 0

        for i in range(1, len(df.index)):
            if pd.isna(df.iloc[i, 0]):
                continue

            worker_name = str(df.iloc[i, 0]).strip()

            for k in range(df.shape[1]):
                if not self._should_process_column(k, start_col, stop_col):
                    continue

                date_val = str(df.iloc[0, k])
                if date_val != 'nan' and date_val not in results['days_processed']:
                    results['days_processed'].append(date_val)

                cell_value = str(df.iloc[i, k])

                if '*' in cell_value:
                    supplier_name, hours = self._parse_supplier_entry(cell_value, worker_name, i, k)
                    distance = self._extract_distance(cell_value)

                    if supplier_name:
                        if supplier_name not in results['suppliers']:
                            results['suppliers'].append(supplier_name)
                            results['supplier_hours'][supplier_name] = 0
                            results['supplier_days'][supplier_name] = 0

                        results['supplier_hours'][supplier_name] += hours
                        results['supplier_days'][supplier_name] += 1
                        results['worker_hours'][worker_name] += hours
                        results['worker_days'][worker_name] += 1
                        results['worker_distance'][worker_name] += distance

                        self.logger.info(f"📍 {worker_name} - {date_val}: {hours} שעות, {distance} ק\"מ")

                        if worker_name not in self.worker_detailed_work:
                            self.worker_detailed_work[worker_name] = []

                        self.worker_detailed_work[worker_name].append({
                            'date': date_val,
                            'location': supplier_name,
                            'hours': hours,
                            'distance': distance
                        })

                        self._create_location_report(cell_value, supplier_name, date_val, worker_name, data)

        # כתיבת טבלאות המיקום: ממוינות לפי תאריך עולה + סה"כ שעות
        self._flush_location_sheets({
            'tnu': sheet_tnu,
            'ashdod': sheet_ashdod,
            'arthur': sheet_arthur,
            'malaki': sheet_malaki,
            'tet': sheet_tet,
        })

        xls_filename = f"{now_il().strftime('%H%M_%Y%m%d')}_supp_{self.month.short_name}.xlsx"
        self.outputs.append((xls_filename, workbook.to_bytes(), XLSX_MIME))

        self.logger.info("🚗 סיכום מרחקים:")
        for worker_name in results['workers']:
            distance = results['worker_distance'].get(worker_name, 0)
            if distance > 0:
                self.logger.info(f"   {worker_name}: {distance} ק\"מ")

        return results

    def _extract_distance(self, cell_value: str) -> int:
        """מחלץ מרחק מתוך התא - פורמט: {מספר}"""
        try:
            if '{' in cell_value and '}' in cell_value:
                start_idx = cell_value.find('{')
                end_idx = cell_value.find('}')
                distance_str = cell_value[start_idx + 1:end_idx].strip()

                if distance_str.isdigit():
                    distance = int(distance_str)
                    self.logger.info(f"🚗 נמצא מרחק: {distance} ק\"מ בערך: {cell_value}")
                    return distance
                else:
                    self.logger.warning(f"⚠️ ערך מרחק לא תקין: '{distance_str}' בערך: {cell_value}")
        except Exception as e:
            self.logger.warning(f"⚠️ שגיאה בחילוץ מרחק מ: {cell_value} - {str(e)}")

        return 0

    def _should_process_column(self, k: int, start_col: int, stop_col: int) -> bool:
        """בודק אם צריך לעבד עמודה זו"""
        if self.config.all_month:
            return True

        if stop_col > 0:
            if self.config.ignore_days:
                return k < start_col or k > stop_col
            else:
                return start_col <= k <= stop_col

        return False

    def _parse_supplier_entry(self, cell_value: str, worker_name: str, row: int, col: int) -> Tuple[Optional[str], int]:
        """מפרק ערך תא המכיל נתוני ספק"""
        try:
            self.stats.total_entries_processed += 1

            if '[' not in cell_value or ']' not in cell_value:
                error_msg = "חסר מספר שעות בסוגריים מרובעות"
                self.logger.warning(f"⚠️ {error_msg}: {cell_value}")
                self.stats.add_failed_entry(cell_value, worker_name, row, col, error_msg)
                return None, 0

            start_bracket = cell_value.find('[')
            end_bracket = cell_value.find(']')
            hours_str = cell_value[start_bracket + 1:end_bracket].strip()

            start_star = cell_value.find('*')
            supplier_name = cell_value[start_star + 1:start_bracket].strip()

            if not hours_str.isdigit():
                error_msg = f"מספר שעות לא תקין: {hours_str}"
                self.logger.warning(f"⚠️ {error_msg} בערך: {cell_value}")
                self.stats.add_failed_entry(cell_value, worker_name, row, col, error_msg)
                return None, 0

            hours = int(hours_str)
            self.stats.successful_entries += 1
            return supplier_name, hours

        except (IndexError, ValueError) as e:
            error_msg = f"שגיאה בפענוח הערך: {str(e)}"
            self.logger.error(f"❌ {error_msg}: {cell_value}")
            self.stats.add_failed_entry(cell_value, worker_name, row, col, error_msg)
            self.stats.add_parsing_error(cell_value, str(e), f"row:{row}, col:{col}")
            return None, 0

    def _create_location_report(self, cell_value: str, supplier_name: str,
                                date_val: str, worker_name: str, data: Dict[str, pd.DataFrame]):
        """אוסף שורות לדוח מיקום - הכתיבה בפועל מתבצעת ב-_flush_location_sheets"""

        location_mapping = {
            "למטרה": ('tnu', data['tnufa'], "תנופה"),
            "לוגיקה אשד": ('ashdod', data['ashdod'], "לוגיקה אשד"),
            "צמרות": ('tnu', data['tzamarot'], "צמרות"),
            "ארתור": ('arthur', data['arthur'], "ארתור"),
            "קרית מלאכי לוגיקה": ('malaki', data['malaki'], "קרית מלאכי לוגיקה"),
            "אולפנה אשדוד": ('tet', data['tet'], "אולפנה אשדוד")
        }

        for location, (counter_key, location_data, display_name) in location_mapping.items():
            if location in supplier_name:
                self._write_location_entry(
                    cell_value, counter_key, location_data, display_name,
                    date_val, worker_name
                )
                break

    def _normalize_string(self, s: str) -> str:
        """מנרמל מחרוזת להשוואה - מסיר רווחים מיותרים ומשאיר רווחים בודדים"""
        return ' '.join(s.strip().split())

    def _write_location_entry(self, cell_value: str, counter_key: str,
                              location_data: pd.DataFrame, display_name: str,
                              date_val: str, worker_name: str):
        """מוסיף שורה לרשימת הדוח של המיקום (ללא כתיבה לאקסל עדיין)"""
        hours = cell_value.split(']')[0].split('[')[1]
        cell_value_normalized = self._normalize_string(cell_value)

        entry = {
            'display_name': display_name,
            'date_val': date_val,
            'hours': hours,
            'worker': f"מורן-{worker_name}",
            'location_name': None,
            'city': None,
        }

        self.logger.info(f"🔍 מחפש התאמה עבור: '{cell_value}' במיקום: {display_name}")

        for idx in range(len(location_data)):
            raw = location_data.iloc[idx, 2]
            if pd.isna(raw) or str(raw) == 'nan':
                continue

            location_name = self._normalize_string(str(raw))
            if location_name in cell_value_normalized:
                self.logger.info(f"   ✅ נמצאה התאמה! שורה {idx}: '{location_name}'")
                entry['location_name'] = raw
                entry['city'] = location_data.iloc[idx, 3]
                break
        else:
            self.logger.warning("   ⚠️ לא נמצאה התאמה! כותב ערך חלקי")

        self.location_rows[counter_key].append(entry)

    def _flush_location_sheets(self, sheets: Dict[str, Sheet]):
        """כותב כל טבלת מיקום: כותרות, שורות ממוינות לפי תאריך עולה, ושורת סה"כ שעות"""
        headers = {8: "שם מפעיל", 7: "יום", 6: "תאריך", 5: "ביס",
                   4: "עיר", 3: "מספר שעות", 2: "שם מדריך"}

        for key, sheet in sheets.items():
            rows = self.location_rows.get(key, [])
            if not rows:
                continue

            for col, title in headers.items():
                sheet.write(0, col, title)

            rows_sorted = sorted(rows, key=lambda r: self._date_sort_key(r['date_val']))

            total_hours = 0
            row = 0
            for row, e in enumerate(rows_sorted, 1):
                day_name = e['date_val'].split(" ")[0]
                day_num = e['date_val'].split(" ")[1].split("/")[0]

                sheet.write(row, 8, e['display_name'])
                sheet.write(row, 7, day_name)
                sheet.write(row, 6, day_num)
                if e['location_name'] is not None:
                    sheet.write(row, 5, e['location_name'])
                    sheet.write(row, 4, e['city'])
                    sheet.write(row, 9, e['location_name'])
                    sheet.write(row, 10, e['city'])

                hours_val = int(e['hours']) if str(e['hours']).isdigit() else e['hours']
                sheet.write(row, 3, hours_val)
                if isinstance(hours_val, int):
                    total_hours += hours_val

                sheet.write(row, 2, e['worker'])

            sheet.write(row + 2, 3, total_hours)
            self.logger.info(f"✅ {key}: {len(rows_sorted)} שורות, סה\"כ {total_hours} שעות")

    def load_salary_data(self, data: Dict[str, pd.DataFrame],
                         workers: List[str], suppliers: List[str]) -> Tuple[Dict, Dict]:
        """טוען נתוני שכר לעובדים וספקים"""

        worker_salaries = {}
        supplier_salaries = {}

        self.logger.info("🔍 טוען נתוני שכר...")

        workers_found = 0
        for worker in workers:
            worker_salaries[worker] = {'hourly_rate': 0, 'id': 0}
            found = False

            for i in range(len(data['workers'])):
                if pd.notna(data['workers'].iloc[i, 0]) and data['workers'].iloc[i, 0] in worker:
                    worker_salaries[worker]['hourly_rate'] = int(data['workers'].iloc[i, 1])
                    worker_salaries[worker]['id'] = data['workers'].iloc[i, 2] if pd.notna(data['workers'].iloc[i, 2]) else 0
                    workers_found += 1
                    found = True
                    break

            if not found:
                self.logger.warning(f"⚠️ לא נמצא שכר לעובד: {worker}")
                self.stats.add_missing_data("worker_salary", worker, "שכר שעתי לא נמצא")

        suppliers_found = 0
        for supplier in suppliers:
            supplier_salaries[supplier] = {'rate': 0, 'vat_exempt': False}
            found = False

            for i in range(len(data['suppliers_s'])):
                if pd.notna(data['suppliers_s'].iloc[i, 0]) and data['suppliers_s'].iloc[i, 0] in supplier:
                    supplier_salaries[supplier]['rate'] = int(data['suppliers_s'].iloc[i, 1])
                    supplier_salaries[supplier]['vat_exempt'] = bool(data['suppliers_s'].iloc[i, 2])
                    suppliers_found += 1
                    found = True
                    break

            if not found:
                self.logger.warning(f"⚠️ לא נמצאו נתונים לספק: {supplier}")
                self.stats.add_missing_data("supplier_data", supplier, "נתוני ספק לא נמצאו")

        self.logger.info(f"✅ נמצאו נתוני שכר ל-{workers_found}/{len(workers)} עובדים")
        self.logger.info(f"✅ נמצאו נתוני ספק ל-{suppliers_found}/{len(suppliers)} ספקים")

        return worker_salaries, supplier_salaries

    def create_reports(self, processed_data: Dict, worker_salaries: Dict,
                       supplier_salaries: Dict) -> str:
        """יוצר דוחות אקסל מפורטים (בזיכרון)"""

        self.logger.info("📊 יוצר דוחות...")

        workbook = Workbook()

        self._create_suppliers_report(workbook, processed_data, supplier_salaries)
        self.logger.info("✅ דוח ספקים נוצר")

        self._create_workers_report(workbook, processed_data, worker_salaries)
        self.logger.info("✅ דוח עובדים נוצר")

        self._create_workers_detailed_report(workbook, worker_salaries)
        self.logger.info("✅ דוח פירוט עובדים נוצר")

        self._create_errors_report(workbook)
        self.logger.info("✅ דוח שגיאות נוצר")

        if self.config.check_supp_enabled:
            self._create_special_supplier_report(workbook, processed_data)
            self.logger.info(f"✅ דוח מיוחד נוצר עבור: {self.config.check_supp}")

        filename = f"{now_il().strftime('%H%M_%Y%m_%d')}_{self.month.short_name}.xlsx"
        self.outputs.insert(0, (filename, workbook.to_bytes(), XLSX_MIME))
        self.logger.info(f"✅ דוח נוצר: {filename}")
        return filename

    @staticmethod
    def _date_sort_key(date_val: str):
        """מפתח מיון לפי (חודש, יום) מתוך טקסט כמו 'שלישי 15/9'"""
        try:
            date_part = date_val.split(" ")[1]       # '15/9'
            pieces = date_part.split("/")
            day = int(pieces[0])
            month = int(pieces[1]) if len(pieces) > 1 else 0
            return (month, day)
        except (IndexError, ValueError):
            return (99, 99)  # תאריך לא תקין יופיע בסוף

    def _create_workers_detailed_report(self, workbook: Workbook, worker_salaries: Dict):
        """יוצר דוח מפורט של עבודות כל עובד"""
        sheet = workbook.add_sheet('פירוט עובדים')
        bold_style = "bold"

        row = 0

        self.logger.info(f"📋 מתחיל ליצור דוח פירוט עבור {len(self.worker_detailed_work)} עובדים")

        for worker_name in sorted(self.worker_detailed_work.keys()):
            work_entries = self.worker_detailed_work[worker_name]

            if not work_entries:
                self.logger.warning(f"⚠️ אין רשומות עבור {worker_name}")
                continue

            self.logger.info(f"✏️ כותב {len(work_entries)} רשומות עבור {worker_name}")

            headers = ['שם עובד', 'יום', 'תאריך', 'מספר שעות']
            for col, header in enumerate(headers):
                sheet.write(row, col, header, bold_style)

            row += 1

            work_entries_sorted = sorted(
                work_entries, key=lambda x: self._date_sort_key(x['date'])
            )

            total_hours = 0

            for entry in work_entries_sorted:
                sheet.write(row, 0, worker_name)
                sheet.write(row, 1, entry['date'].split(" ")[0])
                sheet.write(row, 2, int(entry['date'].split("/")[0].split(" ")[1]))
                sheet.write(row, 3, entry['hours'])
                total_hours += entry['hours']
                row += 1

            sheet.write(row, 0, 'סה"כ', bold_style)
            sheet.write(row, 1, '', bold_style)
            sheet.write(row, 2, '', bold_style)
            sheet.write(row, 3, total_hours, bold_style)
            row += 1

            self.logger.info(f"✅ {worker_name}: סהכ {total_hours} שעות")

            row += 1

        self.logger.info(f"📋 הושלם דוח פירוט עבור {len(self.worker_detailed_work)} עובדים")

    def _create_workers_report(self, workbook: Workbook, processed_data: Dict, worker_salaries: Dict):
        """יוצר דוח עובדים"""
        sheet = workbook.add_sheet('עובדים')

        headers = ['שם עובד', 'שעות', 'מספר ימים', 'מרחק (ק"מ)', 'שכר שעתי', 'משכורת', 'מספר']

        for col, header in enumerate(headers):
            sheet.write(0, col, header)

        for row, worker in enumerate(processed_data['workers'], 1):
            hours = processed_data['worker_hours'].get(worker, 0)
            days = processed_data['worker_days'].get(worker, 0)
            distance = processed_data['worker_distance'].get(worker, 0)
            hourly_rate = worker_salaries.get(worker, {}).get('hourly_rate', 0)
            worker_id = worker_salaries.get(worker, {}).get('id', 0)
            total_salary = hours * hourly_rate + distance

            sheet.write(row, 0, worker)
            sheet.write(row, 1, hours)
            sheet.write(row, 2, days)
            sheet.write(row, 3, distance)
            sheet.write(row, 4, hourly_rate)
            sheet.write(row, 5, total_salary)
            sheet.write(row, 6, worker_id)

    def _create_suppliers_report(self, workbook: Workbook, processed_data: Dict, supplier_salaries: Dict):
        """יוצר דוח ספקים עם החישובים המקוריים בדיוק"""
        sheet = workbook.add_sheet('ספקים')

        supplay = processed_data['suppliers']
        supp_count = []
        supplay_count = []
        supplay_sal = []
        supplay_vat = []
        supplay_total_no_vat = []
        supplay_total_include_vat = []

        for supplier in supplay:
            hours = processed_data['supplier_hours'].get(supplier, 0)
            supp_count.append(hours)

            appearances = processed_data['supplier_days'].get(supplier, 0)
            supplay_count.append(appearances)

            rate = supplier_salaries.get(supplier, {}).get('rate', 0)
            supplay_sal.append(rate)

            vat_exempt = supplier_salaries.get(supplier, {}).get('vat_exempt', False)
            supplay_vat.append(1 if vat_exempt else 0)

            total_cost = hours * rate
            if vat_exempt:
                supplay_total_include_vat.append(total_cost)
                supplay_total_no_vat.append(0)
            else:
                supplay_total_include_vat.append(0)
                supplay_total_no_vat.append(total_cost)

        for index, value in enumerate(supplay):
            if index == 0:
                sheet.write(0, 0, "שם ספק")
            sheet.write(index + 1, 0, value)

        for index, value in enumerate(supp_count):
            if index == 0:
                sheet.write(0, 1, "שעות")
            sheet.write(index + 1, 1, value)

        for index, value in enumerate(supplay_count):
            if index == 0:
                sheet.write(0, 2, "מספר הופעות")
            sheet.write(index + 1, 2, value)

        for index, value in enumerate(supplay_sal):
            if index == 0:
                sheet.write(0, 3, "עלות שעתי")
            sheet.write(index + 1, 3, value)

        for index, value in enumerate(supplay_total_include_vat):
            if index == 0:
                sheet.write(0, 4, "סהכ מעסיק פטור")
            sheet.write(index + 1, 4, value)

        baypass = 100
        for index, value in enumerate(supplay_total_no_vat):
            if index == 0:
                sheet.write(0, 5, "סהכ מעסיק כולל מעמ")
            if index != baypass:
                sheet.write(index + 1, 5, value * 1.18)

        for index, value in enumerate(processed_data['days_processed']):
            if index == 0:
                sheet.write(0, 10, "ימי חישוב")
            sheet.write(index + 1, 10, value)

        suppl_sum_no_vat = 0
        suppl_sum_include_vat = 0
        worker_sum = 0

        for k in range(len(supplay_total_no_vat)):
            suppl_sum_no_vat += supplay_total_no_vat[k]

        for k in range(len(supplay_total_include_vat)):
            suppl_sum_include_vat += supplay_total_include_vat[k]

        workers = processed_data['workers']
        worker_salaries_data = processed_data['worker_salaries']
        for worker in workers:
            hours = processed_data['worker_hours'].get(worker, 0)
            hourly_rate = worker_salaries_data.get(worker, {}).get('hourly_rate', 0)
            distance = processed_data['worker_distance'].get(worker, 0)
            worker_sum += hours * hourly_rate + distance

        sheet.write(0, 7, suppl_sum_include_vat)
        sheet.write(1, 7, suppl_sum_no_vat)
        sheet.write(2, 7, suppl_sum_no_vat * 1.18)
        sheet.write(7, 7, suppl_sum_no_vat * 0.18)

        sheet.write(3, 7, suppl_sum_no_vat + suppl_sum_include_vat)
        sheet.write(4, 7, worker_sum)
        sheet.write(10, 7, suppl_sum_no_vat + suppl_sum_include_vat - worker_sum)

        sheet.write(11, 7, 4200)
        sheet.write(12, 7, 4700)
        sheet.write(14, 7, suppl_sum_no_vat + suppl_sum_include_vat - worker_sum + 4200 + 4700)

        sheet.write(8, 7, suppl_sum_no_vat * 1.18 + suppl_sum_include_vat)

        sheet.write(0, 8, "ברוטו ספקים פטור")
        sheet.write(1, 8, "ברוטו ספקים לא פטור")
        sheet.write(2, 8, "ברוטו ספקים לא פטור כולל מעמ")
        sheet.write(3, 8, "סהכ ללא מעמ")
        sheet.write(4, 8, "שכר עובדים")
        sheet.write(10, 8, "רווח נטו")
        sheet.write(11, 8, "גפן")
        sheet.write(12, 8, "דירה")
        sheet.write(14, 8, "הכנסות")
        sheet.write(7, 8, "מעמ")
        sheet.write(8, 8, "העברות")

        self.logger.info(f"💰 חישובים הושלמו - רווח נטו: {suppl_sum_no_vat + suppl_sum_include_vat - worker_sum}")

    def _create_errors_report(self, workbook: Workbook):
        """יוצר דוח שגיאות"""
        sheet = workbook.add_sheet('שגיאות')

        headers = ['סוג שגיאה', 'ערך', 'עובד', 'שורה', 'עמודה', 'תיאור השגיאה', 'זמן']
        for col, header in enumerate(headers):
            sheet.write(0, col, header)

        row = 1

        for error in self.stats.failed_entries:
            sheet.write(row, 0, 'ערך נכשל')
            sheet.write(row, 1, error['entry'])
            sheet.write(row, 2, error['worker'])
            sheet.write(row, 3, error['row'])
            sheet.write(row, 4, error['col'])
            sheet.write(row, 5, error['error'])
            sheet.write(row, 6, error['timestamp'])
            row += 1

        for error in self.stats.parsing_errors:
            sheet.write(row, 0, 'שגיאת פענוח')
            sheet.write(row, 1, error['entry'])
            sheet.write(row, 2, error['location'])
            sheet.write(row, 3, '')
            sheet.write(row, 4, '')
            sheet.write(row, 5, error['error'])
            sheet.write(row, 6, error['timestamp'])
            row += 1

        for missing in self.stats.missing_data:
            sheet.write(row, 0, 'נתונים חסרים')
            sheet.write(row, 1, missing['identifier'])
            sheet.write(row, 2, missing['data_type'])
            sheet.write(row, 3, '')
            sheet.write(row, 4, '')
            sheet.write(row, 5, missing['details'])
            sheet.write(row, 6, missing['timestamp'])
            row += 1

        summary_row = row + 2
        sheet.write(summary_row, 0, 'סיכום שגיאות:')
        sheet.write(summary_row + 1, 0, f'ערכים שנכשלו: {len(self.stats.failed_entries)}')
        sheet.write(summary_row + 2, 0, f'שגיאות פענוח: {len(self.stats.parsing_errors)}')
        sheet.write(summary_row + 3, 0, f'נתונים חסרים: {len(self.stats.missing_data)}')
        sheet.write(summary_row + 4, 0, f'אחוז הצלחה: {(self.stats.successful_entries / self.stats.total_entries_processed * 100):.1f}%' if self.stats.total_entries_processed > 0 else 'אחוז הצלחה: N/A')

    def _create_special_supplier_report(self, workbook: Workbook, processed_data: Dict):
        """יוצר דוח מיוחד לספק נבחר"""
        sheet = workbook.add_sheet(self.config.check_supp)

        for row, day in enumerate(processed_data['days_processed']):
            sheet.write(row + 1, 0, day)

    # ------------------------------------------------------------------
    # קבצי טקסט (לוג + סיכום שגיאות)
    # ------------------------------------------------------------------

    def _build_errors_text(self) -> str:
        lines = ["=== דוח שגיאות מפורט ===", ""]

        if self.stats.failed_entries:
            lines.append("🚫 ערכים שנכשלו:")
            for i, error in enumerate(self.stats.failed_entries, 1):
                lines += [f"{i}. {error['timestamp']} - עובד: {error['worker']}",
                          f"   ערך: {error['entry']}",
                          f"   מיקום: שורה {error['row']}, עמודה {error['col']}",
                          f"   שגיאה: {error['error']}", ""]

        if self.stats.parsing_errors:
            lines.append("⚠️ שגיאות פענוח:")
            for i, error in enumerate(self.stats.parsing_errors, 1):
                lines += [f"{i}. {error['timestamp']} - {error['location']}",
                          f"   ערך: {error['entry']}",
                          f"   שגיאה: {error['error']}", ""]

        if self.stats.missing_data:
            lines.append("🔍 נתונים חסרים:")
            for i, missing in enumerate(self.stats.missing_data, 1):
                lines += [f"{i}. {missing['timestamp']} - סוג: {missing['data_type']}",
                          f"   מזהה: {missing['identifier']}",
                          f"   פרטים: {missing['details']}", ""]

        lines.append(self.stats.get_summary())
        return "\n".join(lines)

    def add_text_outputs(self):
        ts = now_il().strftime('%H%M_%Y%m%d')
        self.logger.info(self.stats.get_summary())
        if self.stats.failed_entries or self.stats.parsing_errors or self.stats.missing_data:
            self.outputs.append((f"errors_summary_{ts}.txt",
                                 self._build_errors_text().encode("utf-8-sig"), TEXT_MIME))
        self.outputs.append((f"processing_log_{ts}.txt",
                             self.log_stream.getvalue().encode("utf-8-sig"), TEXT_MIME))


def generate(config: Config, month: Month, fetch_file: Callable[[str], bytes]) -> TimesheetProcessor:
    """מריץ את כל התהליך ומחזיר את המעבד; הקבצים ב-processor.outputs"""
    config.month = month.number
    processor = TimesheetProcessor(config, month, fetch_file)
    processor.logger.info(f"🚀 מתחיל עיבוד עבור חודש: {month.short_name}")

    data = processor.load_data()
    processed_data = processor.process_timesheet_data(data['timesheet'], data)

    worker_salaries, supplier_salaries = processor.load_salary_data(
        data, processed_data['workers'], processed_data['suppliers']
    )
    processed_data['worker_salaries'] = worker_salaries
    processed_data['supplier_salaries'] = supplier_salaries

    processor.create_reports(processed_data, worker_salaries, supplier_salaries)
    processor.add_text_outputs()
    return processor
