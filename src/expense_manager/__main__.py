import csv
import datetime
import json
import os
import re
import tempfile

import toga
from persiantools.jdatetime import JalaliDate
from toga.style import Pack
from toga.style.pack import COLUMN, ROW

# ================== تنظیمات و رنگ‌ها ==================
COLOR_BG = "#f4f7f6"
COLOR_PRIMARY = "#3498db"
COLOR_DANGER = "#e74c3c"
COLOR_SUCCESS = "#2ecc71"
COLOR_TEXT = "#2c3e50"
COLOR_CARD = "#d1ece4"  # کمی تیره‌تر برای خوانایی بهتر
COLOR_WHITE = "#ffffff"

# تبدیل ارقام فارسی و عربی به انگلیسی
FA_DIGITS = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")
JALALI_RE = re.compile(r"^\d{4}-\d{1,2}-\d{1,2}$")

DATA_VERSION = 2  # نسخه‌ی ساختار داده برای migration


def normalize_number(text):
    """تبدیل اعداد فارسی/عربی به انگلیسی و حذف کاما و علامت‌های اضافی"""
    if text is None:
        return ""
    return text.translate(FA_DIGITS).replace(",", "").replace("٬", "").strip()


def atomic_write_json(path, data):
    """ذخیره امن فایل JSON برای جلوگیری از خرابی در صورت قطع برق"""
    folder = os.path.dirname(path) or "."
    fd, tmp = tempfile.mkstemp(dir=folder, suffix=".tmp")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=4)
        os.replace(tmp, path)
    except Exception:
        if os.path.exists(tmp):
            os.remove(tmp)
        raise


def csv_safe(value):
    """جلوگیری از CSV injection در Excel (فرمول‌ها)"""
    s = str(value)
    if s and s[0] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + s
    return s


# ================== توابع تبدیل تاریخ ==================
def gregorian_to_jalali_str(g_date_str):
    """تبدیل تاریخ میلادی به شمسی"""
    try:
        g = datetime.date.fromisoformat(g_date_str)
        j = JalaliDate(g)
        return f"{j.year:04d}-{j.month:02d}-{j.day:02d}"
    except Exception:
        return g_date_str


def jalali_to_gregorian_str(j_date_str):
    """تبدیل تاریخ شمسی به میلادی"""
    try:
        parts = j_date_str.split("-")
        j = JalaliDate(int(parts[0]), int(parts[1]), int(parts[2]))
        return j.to_gregorian().isoformat()
    except Exception:
        return None


def jalali_today_str():
    """گرفتن تاریخ شمسی امروز"""
    return JalaliDate.today().strftime("%Y-%m-%d")


class ExpenseManager(toga.App):
    def startup(self):
        self.main_window = toga.MainWindow(title=self.formal_name)
        self.main_window.on_close = self._on_close

        home = os.path.expanduser("~")
        self.data_file = os.path.join(home, "expenses_data.json")
        self.centers_file = os.path.join(home, "expense_centers.json")

        self._raw_data = []
        self._next_id = 1
        self._jalali_cache = {}
        self._selected_id = None

        self.load_centers()
        self._build_ui()
        self.main_window.content = self.main_box
        self.main_window.show()
        self.load_expenses()

    def _on_close(self, widget):
        self.save_expenses()

    def _to_jalali_cached(self, g_date):
        if g_date not in self._jalali_cache:
            self._jalali_cache[g_date] = gregorian_to_jalali_str(g_date)
        return self._jalali_cache[g_date]

    # ================== ساخت رابط کاربری ==================
    def _build_ui(self):
        self.main_box = toga.Box(
            style=Pack(direction=COLUMN, padding=20, background_color=COLOR_BG)
        )

        self.main_box.add(
            toga.Label(
                "💰 مدیریت هزینه‌ها",
                style=Pack(
                    padding=(0, 0, 15, 0),
                    font_size=20,
                    font_weight="bold",
                    color=COLOR_TEXT,
                    text_align="center",
                ),
            )
        )

        self.main_box.add(
            toga.Label("مرکز هزینه:", style=Pack(padding=(5, 0), color=COLOR_TEXT))
        )
        center_row = toga.Box(style=Pack(direction=ROW, padding=5))
        self.center_dropdown = toga.Selection(
            items=list(self.cost_centers), style=Pack(flex=1)
        )
        center_row.add(self.center_dropdown)
        center_row.add(
            toga.Button(
                "+",
                on_press=self.prompt_new_center,
                style=Pack(
                    width=45,
                    padding_left=5,
                    background_color=COLOR_PRIMARY,
                    color=COLOR_WHITE,
                ),
            )
        )
        self.main_box.add(center_row)

        self.main_box.add(
            toga.Label(
                "تاریخ هزینه (شمسی - YYYY-MM-DD):",
                style=Pack(padding=(5, 0), color=COLOR_TEXT),
            )
        )
        self.date_input = toga.TextInput(
            value=jalali_today_str(), style=Pack(padding=8)
        )
        self.main_box.add(self.date_input)

        self.main_box.add(
            toga.Label("عنوان تفصیلی:", style=Pack(padding=(5, 0), color=COLOR_TEXT))
        )
        self.title_input = toga.TextInput(style=Pack(padding=8))
        self.main_box.add(self.title_input)

        self.main_box.add(
            toga.Label("مبلغ (تومان):", style=Pack(padding=(5, 0), color=COLOR_TEXT))
        )
        self.amount_input = toga.TextInput(style=Pack(padding=8))
        self.main_box.add(self.amount_input)

        btn_row = toga.Box(style=Pack(direction=ROW, padding=(15, 0)))
        btn_row.add(
            toga.Button(
                "ثبت",
                on_press=self.add_expense,
                style=Pack(
                    padding=10,
                    flex=1,
                    background_color=COLOR_PRIMARY,
                    color=COLOR_WHITE,
                    font_weight="bold",
                ),
            )
        )
        btn_row.add(
            toga.Button(
                "حذف",
                on_press=self.delete_expense,
                style=Pack(
                    padding=10,
                    flex=1,
                    background_color=COLOR_DANGER,
                    color=COLOR_WHITE,
                    font_weight="bold",
                ),
            )
        )
        btn_row.add(
            toga.Button(
                "گزارش",
                on_press=self.prompt_report,
                style=Pack(
                    padding=10,
                    flex=1,
                    background_color=COLOR_SUCCESS,
                    color=COLOR_WHITE,
                    font_weight="bold",
                ),
            )
        )
        self.main_box.add(btn_row)

        search_box = toga.Box(style=Pack(direction=ROW, padding=(10, 0, 5, 0)))
        search_box.add(
            toga.Label(
                "جستجو:", style=Pack(padding=(0, 5, 0, 0), color=COLOR_TEXT)
            )
        )
        self.search_input = toga.TextInput(
            placeholder="عنوان، مرکز هزینه یا مبلغ...",
            on_change=self._apply_filter,
            style=Pack(flex=1),
        )
        search_box.add(self.search_input)
        self.main_box.add(search_box)

        self.expense_list = toga.Table(
            headings=["تاریخ", "مرکز هزینه", "تفصیلی", "مبلغ"],
            on_select=self._on_row_select,
            style=Pack(flex=1, padding=5),
        )
        self.main_box.add(self.expense_list)

        self.total_label = toga.Label(
            "جمع کل: 0 تومان",
            style=Pack(
                padding=15,
                font_size=14,
                font_weight="bold",
                color=COLOR_TEXT,
                background_color=COLOR_CARD,
                text_align="center",
            ),
        )
        self.main_box.add(self.total_label)

    def _on_row_select(self, widget):
        sel = self.expense_list.selection
        if not sel:
            self._selected_id = None
            return
        j_date, center, title, amount = sel
        for r in self._raw_data:
            if (
                self._to_jalali_cached(r["date"]) == j_date
                and r["center"] == center
                and r["title"] == title
                and r["amount"] == amount
            ):
                self._selected_id = r["id"]
                return
        self._selected_id = None

    def _sorted_raw(self):
        return sorted(self._raw_data, key=lambda r: r["date"], reverse=True)

    def _refresh_display(self):
        display = []
        for r in self._sorted_raw():
            display.append(
                (
                    self._to_jalali_cached(r["date"]),
                    r["center"],
                    r["title"],
                    r["amount"],
                )
            )
        self.expense_list.data = display
        self._update_total_from_display(display)

    def _update_total_from_display(self, display_data):
        total = sum(
            int(r[3]) for r in display_data if isinstance(r[3], (int, float))
        )
        self.total_label.text = f"جمع کل: {total:,} تومان"

    def _apply_filter(self, widget):
        query = normalize_number(self.search_input.value).lower()
        if not query:
            self._refresh_display()
            return

        filtered_display = []
        for r in self._sorted_raw():
            j_date = self._to_jalali_cached(r["date"])
            haystack = normalize_number(
                f"{j_date} {r['center']} {r['title']} {r['amount']}"
            ).lower()
            if query in haystack:
                filtered_display.append(
                    (j_date, r["center"], r["title"], r["amount"])
                )

        self.expense_list.data = filtered_display
        self._update_total_from_display(filtered_display)

    def load_centers(self):
        default = [
            "ایاب و ذهاب",
            "تعمیرات",
            "خرید منزل",
            "خرید شخصی",
            "اقساط",
            "اجاره",
            "درمان",
            "مدرسه",
            "خوراک",
            "قبوض",
            "تفریح و سرگرمی",
            "هدایا و مناسبت",
            "سایر",
        ]
        self.cost_centers = list(default)
        if os.path.exists(self.centers_file):
            try:
                with open(self.centers_file, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                if isinstance(loaded, list):
                    self.cost_centers = [str(x) for x in loaded]
            except Exception as e:
                print(f"خطا در خواندن مراکز هزینه: {e}")
        else:
            self.save_centers()

    def save_centers(self):
        try:
            atomic_write_json(self.centers_file, self.cost_centers)
        except Exception as e:
            self._error("خطای ذخیره", f"ذخیره‌ی مراکز هزینه ناموفق بود:\n{e}")

    def prompt_new_center(self, widget):
        inp = toga.TextInput(style=Pack(padding=5))
        box = toga.Box(
            style=Pack(direction=COLUMN, padding=15, background_color=COLOR_WHITE)
        )
        box.add(inp)

        dialog = toga.Window(title="مرکز هزینه جدید", size=(320, 180))

        def save(_):
            name = inp.value.strip()
            if not name:
                self._error("خطا", "نام مرکز هزینه نمی‌تواند خالی باشد.")
                return
            if name in self.cost_centers:
                self._error("خطا", "این مرکز هزینه از قبل وجود دارد.")
                return
            self.cost_centers.append(name)
            self.center_dropdown.items = list(self.cost_centers)
            self.center_dropdown.value = name
            self.save_centers()
            dialog.close()

        def cancel(_):
            dialog.close()

        btn_row = toga.Box(style=Pack(direction=ROW, padding=(10, 0)))
        btn_row.add(
            toga.Button(
                "ذخیره",
                on_press=save,
                style=Pack(
                    flex=1,
                    padding=8,
                    background_color=COLOR_PRIMARY,
                    color=COLOR_WHITE,
                ),
            )
        )
        btn_row.add(
            toga.Button(
                "انصراف",
                on_press=cancel,
                style=Pack(
                    flex=1,
                    padding=8,
                    padding_left=8,
                    background_color=COLOR_DANGER,
                    color=COLOR_WHITE,
                ),
            )
        )
        box.add(btn_row)

        dialog.content = box
        dialog.show()

    def add_expense(self, widget):
        center = self.center_dropdown.value
        jalali_date = normalize_number(self.date_input.value.strip())
        title = self.title_input.value.strip()
        raw_amount = self.amount_input.value

        if not center:
            self._error("خطا", "لطفاً یک مرکز هزینه انتخاب کنید.")
            return

        if not JALALI_RE.match(jalali_date):
            self._error("خطا", "تاریخ شمسی باید در قالب YYYY-MM-DD باشد.")
            return

        gregorian_date = jalali_to_gregorian_str(jalali_date)
        if not gregorian_date:
            self._error("خطا", "تاریخ شمسی وارد شده معتبر نیست.")
            return

        if not title:
            self._error("خطا", "عنوان تفصیلی را وارد کنید.")
            return

        try:
            amount = int(normalize_number(raw_amount))
            if amount <= 0:
                raise ValueError
        except ValueError:
            self._error("خطا", "مبلغ باید عدد صحیح مثبت باشد.")
            return

        self._raw_data.append(
            {
                "id": self._next_id,
                "date": gregorian_date,
                "center": center,
                "title": title,
                "amount": amount,
            }
        )
        self._next_id += 1

        self.title_input.value = ""
        self.amount_input.value = ""
        self.date_input.value = jalali_today_str()

        self._refresh_display()
        self.save_expenses()

    def delete_expense(self, widget):
        if self._selected_id is None:
            self._on_row_select(None)

        if self._selected_id is None:
            self._error("خطا", "لطفاً ابتدا یک ردیف را انتخاب کنید.")
            return

        for i, r in enumerate(self._raw_data):
            if r["id"] == self._selected_id:
                del self._raw_data[i]
                break

        self._selected_id = None
        self._refresh_display()
        self.save_expenses()

    def prompt_report(self, widget):
        if not self._raw_data:
            self._info("گزارش", "هنوز هیچ هزینه‌ای ثبت نشده است.")
            return

        dates = sorted(r["date"] for r in self._raw_data)
        first_j = self._to_jalali_cached(dates[0]) if dates else jalali_today_str()
        last_j = self._to_jalali_cached(dates[-1]) if dates else jalali_today_str()

        box = toga.Box(
            style=Pack(direction=COLUMN, padding=20, background_color=COLOR_BG)
        )
        box.add(toga.Label("از تاریخ (شمسی):", style=Pack(padding=(5, 0))))
        start_in = toga.TextInput(value=first_j, style=Pack(padding=8))
        box.add(start_in)
        box.add(toga.Label("تا تاریخ (شمسی):", style=Pack(padding=(5, 0))))
        end_in = toga.TextInput(value=last_j, style=Pack(padding=8))
        box.add(end_in)

        dialog = toga.Window(title="گزارش بر اساس تاریخ", size=(420, 320))

        def generate(_):
            start_j = normalize_number(start_in.value.strip()) or "1300-01-01"
            end_j = normalize_number(end_in.value.strip()) or "1500-12-29"

            start_g = jalali_to_gregorian_str(start_j)
            end_g = jalali_to_gregorian_str(end_j)

            if not start_g or not end_g:
                self._error("خطا", "تاریخ شمسی وارد شده معتبر نیست.")
                return
            if start_g > end_g:
                start_g, end_g = end_g, start_g
                start_j, end_j = end_j, start_j

            dialog.close()
            self.show_report_window(start_g, end_g, start_j, end_j)

        def cancel(_):
            dialog.close()

        btn_row = toga.Box(style=Pack(direction=ROW, padding=(10, 0)))
        btn_row.add(
            toga.Button(
                "مشاهده گزارش",
                on_press=generate,
                style=Pack(
                    flex=2,
                    padding=10,
                    background_color=COLOR_SUCCESS,
                    color=COLOR_WHITE,
                    font_weight="bold",
                ),
            )
        )
        btn_row.add(
            toga.Button(
                "انصراف",
                on_press=cancel,
                style=Pack(
                    flex=1,
                    padding=10,
                    padding_left=8,
                    background_color=COLOR_DANGER,
                    color=COLOR_WHITE,
                ),
            )
        )
        box.add(btn_row)

        dialog.content = box
        dialog.show()

    def show_report_window(self, start_g, end_g, start_j, end_j):
        filtered_raw = [r for r in self._raw_data if start_g <= r["date"] <= end_g]
        if not filtered_raw:
            self._info("گزارش", "در این بازه تاریخی هیچ هزینه‌ای ثبت نشده است.")
            return

        total = sum(r["amount"] for r in filtered_raw)
        center_totals = {}
        for r in filtered_raw:
            center_totals[r["center"]] = (
                center_totals.get(r["center"], 0) + r["amount"]
            )
        ordered = sorted(center_totals.items(), key=lambda kv: kv[1], reverse=True)

        display_data = [
            (self._to_jalali_cached(r["date"]), r["center"], r["title"], r["amount"])
            for r in filtered_raw
        ]

        win = toga.Window(title=f"گزارش {start_j} تا {end_j}", size=(720, 560))
        box = toga.Box(
            style=Pack(direction=COLUMN, padding=15, background_color=COLOR_WHITE)
        )

        box.add(
            toga.Table(
                headings=["تاریخ", "مرکز هزینه", "تفصیلی", "مبلغ"],
                data=display_data,
                style=Pack(flex=1, padding=5),
            )
        )

        lines = [
            f"📊 جمع کل: {total:,} تومان   |   تعداد: {len(filtered_raw)} تراکنش",
            "📂 تفکیک:",
        ]
        for center, amt in ordered:
            pct = (amt / total * 100) if total else 0
            lines.append(f"   • {center}: {amt:,} تومان ({pct:.1f}%)")
        box.add(
            toga.Label(
                "\n".join(lines),
                style=Pack(padding=15, background_color=COLOR_CARD, color=COLOR_TEXT),
            )
        )

        def download(_):
            self.download_csv(display_data, start_j, end_j)

        def close_win(_):
            win.close()

        btn_row = toga.Box(style=Pack(direction=ROW, padding=(10, 0)))
        btn_row.add(
            toga.Button(
                "⬇️ دانلود گزارش (CSV)",
                on_press=download,
                style=Pack(
                    flex=2,
                    padding=10,
                    background_color=COLOR_PRIMARY,
                    color=COLOR_WHITE,
                    font_weight="bold",
                ),
            )
        )
        btn_row.add(
            toga.Button(
                "بستن",
                on_press=close_win,
                style=Pack(
                    flex=1,
                    padding=10,
                    padding_left=8,
                    background_color=COLOR_DANGER,
                    color=COLOR_WHITE,
                ),
            )
        )
        box.add(btn_row)

        win.content = box
        win.show()

    def download_csv(self, display_data, start_j, end_j):
        folder = self._downloads_folder()
        filename = f"expense_report_{start_j}_to_{end_j}.csv"
        path = os.path.join(folder, filename)

        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f)
                writer.writerow(
                    ["تاریخ (شمسی)", "مرکز هزینه", "عنوان تفصیلی", "مبلغ (تومان)"]
                )
                for row in display_data:
                    writer.writerow([csv_safe(c) for c in row])
            self._info("دانلود موفق", f"گزارش ذخیره شد:\n{path}")
        except Exception as e:
            self._error("خطای دانلود", f"ذخیره‌ی فایل ناموفق بود:\n{e}")

    @staticmethod
    def _downloads_folder():
        home = os.path.expanduser("~")
        for c in [
            os.path.join(home, "Downloads"),
            os.path.join(home, "دانلودها"),
            home,
        ]:
            if os.path.isdir(c):
                return c
        return home

    def save_expenses(self):
        try:
            payload = {
                "version": DATA_VERSION,
                "records": [dict(r) for r in self._raw_data],
            }
            atomic_write_json(self.data_file, payload)
        except Exception as e:
            self._error("خطای ذخیره", f"ذخیره‌ی هزینه‌ها ناموفق بود:\n{e}")

    def load_expenses(self):
        if not os.path.exists(self.data_file):
            return
        try:
            with open(self.data_file, "r", encoding="utf-8") as f:
                data = json.load(f)
        except Exception as e:
            print(f"خطا در بارگذاری اطلاعات: {e}")
            return

        records = []
        if isinstance(data, dict) and "records" in data:
            records = data["records"]
        elif isinstance(data, list):
            records = data

        max_id = 0
        for row in records:
            migrated = self._migrate_row(row)
            if migrated:
                self._raw_data.append(migrated)
                max_id = max(max_id, migrated["id"])
        self._next_id = max_id + 1

        self._refresh_display()

    def _migrate_row(self, row):
        try:
            if isinstance(row, dict):
                rec = {
                    "id": int(row.get("id") or 0),
                    "date": str(row["date"]),
                    "center": str(row["center"]),
                    "title": str(row["title"]),
                    "amount": int(row["amount"]),
                }
                if rec["id"] <= 0:
                    rec["id"] = 0
                return rec

            if isinstance(row, (list, tuple)):
                n = len(row)
                if n == 4:
                    return {
                        "id": 0,
                        "date": str(row[0]),
                        "center": str(row[1]),
                        "title": str(row[2]),
                        "amount": int(row[3]),
                    }
                if n == 3:
                    return {
                        "id": 0,
                        "date": "2000-01-01",
                        "center": "سایر",
                        "title": str(row[0]),
                        "amount": int(row[2]),
                    }
                if n == 2:
                    return {
                        "id": 0,
                        "date": "2000-01-01",
                        "center": "سایر",
                        "title": str(row[0]),
                        "amount": int(row[1]),
                    }
        except (ValueError, TypeError, KeyError):
            return None
        return None

    def _info(self, title, message):
        try:
            self.main_window.info_dialog(title, message)
        except Exception:
            print(f"[INFO] {title}: {message}")

    def _error(self, title, message):
        try:
            self.main_window.error_dialog(title, message)
        except Exception:
            print(f"[ERROR] {title}: {message}")


def main():
    return ExpenseManager("Expense Manager", "com.example.expensemanager")


if __name__ == "__main__":
    main().main_loop()
