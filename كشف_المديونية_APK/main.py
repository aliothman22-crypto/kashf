# -*- coding: utf-8 -*-
"""واجهة Kivy لبرنامج كشف المديونية (تطبيق Android وسطح المكتب)."""
import os
import threading
import traceback

os.environ.setdefault("KIVY_NO_ARGS", "1")

import arabic_reshaper
from bidi.algorithm import get_display

from kivy.app import App
from kivy.clock import Clock
from kivy.core.text import LabelBase
from kivy.core.window import Window
from kivy.metrics import dp
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.button import Button
from kivy.uix.filechooser import FileChooserListView
from kivy.uix.label import Label
from kivy.uix.popup import Popup
from kivy.uix.scrollview import ScrollView
from kivy.utils import platform

import core

HERE = os.path.dirname(os.path.abspath(__file__))
FONT = "ArabicUI"
LabelBase.register(
    name=FONT,
    fn_regular=os.path.join(HERE, "assets", "DejaVuSans.ttf"),
    fn_bold=os.path.join(HERE, "assets", "DejaVuSans-Bold.ttf"),
)


def ar(text):
    """تشكيل وترتيب النص العربي لعرضه في Kivy (لا يدعم العربية مباشرة)."""
    return get_display(arabic_reshaper.reshape(str(text)))


def android_storage_root():
    """مجلد التخزين الخاص بالتطبيق على الهاتف (يظهر في مدير الملفات)."""
    try:
        from android.storage import primary_external_storage_path  # type: ignore
        return os.path.join(primary_external_storage_path(), "Android", "data", "org.debt.kashf", "files")
    except Exception:
        return None


def pick_start_dir():
    if platform == "android":
        return "/storage/emulated/0"
    return os.path.expanduser("~")


class Label_(Label):
    def __init__(self, **kw):
        kw.setdefault("font_name", FONT)
        kw.setdefault("halign", "right")
        kw.setdefault("valign", "middle")
        super().__init__(**kw)
        self.bind(width=lambda *_: setattr(self, "text_size", (self.width, None)))


class DebtApp(App):
    title = "كشف المديونية"

    def build(self):
        self.debt_path = None
        self.pay_paths = []
        base = android_storage_root() or os.path.join(self.user_data_dir, "output_base")
        self.out_dir = os.path.join(base, "الإخراج")
        core.set_app_dir(self.user_data_dir)
        self.running = False

        root = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(8))

        self.title_lbl = Label_(text=ar("برنامج فصل مديونية الزبائن والتسديدات"),
                                size_hint_y=None, height=dp(44), font_size=dp(18), halign="center")
        root.add_widget(self.title_lbl)

        self.debt_lbl = Label_(text=ar("لم يتم اختيار ملف المديونية"), size_hint_y=None, height=dp(30))
        root.add_widget(self.debt_lbl)
        root.add_widget(self._btn(ar("اختيار ملف المديونية (Excel)"), self.pick_debt))

        self.pay_lbl = Label_(text=ar("ملفات التسديد: 0"), size_hint_y=None, height=dp(30))
        root.add_widget(self.pay_lbl)
        row = BoxLayout(size_hint_y=None, height=dp(48), spacing=dp(8))
        row.add_widget(self._btn(ar("إضافة ملفات تسديد (PDF / Excel)"), self.pick_pays))
        row.add_widget(self._btn(ar("مسح"), self.clear_pays, width_hint=0.3))
        root.add_widget(row)

        self.out_lbl = Label_(text=ar("مجلد الإخراج:") + "\n" + self.out_dir, size_hint_y=None,
                              height=dp(56), font_size=dp(12))
        root.add_widget(self.out_lbl)

        self.run_btn = self._btn(ar("تشغيل"), self.run_clicked, bold=True)
        self.run_btn.background_color = (0.12, 0.31, 0.47, 1)
        self.run_btn.color = (1, 1, 1, 1)
        self.run_btn.size_hint_y = None
        self.run_btn.height = dp(54)
        root.add_widget(self.run_btn)

        self.log = Label_(text="", size_hint_y=None, valign="top", font_size=dp(14))
        self.log.bind(texture_size=lambda *_: setattr(self.log, "height", max(self.log.texture_size[1], dp(40))))
        self.log.bind(width=lambda *_: setattr(self.log, "text_size", (self.log.width, None)))
        scroll = ScrollView()
        scroll.add_widget(self.log)
        root.add_widget(scroll)

        self._ask_permissions()
        return root

    # ---------- عناصر مساعدة
    def _btn(self, text, cb, width_hint=1.0, bold=False):
        b = Button(text=text, font_name=FONT, size_hint=(width_hint, None), height=dp(48),
                   bold=bold, font_size=dp(16))
        b.bind(on_release=lambda *_: cb())
        return b

    def _ask_permissions(self):
        if platform != "android":
            return
        try:
            from android.permissions import request_permissions, Permission  # type: ignore
            request_permissions([Permission.READ_EXTERNAL_STORAGE, Permission.WRITE_EXTERNAL_STORAGE])
        except Exception:
            pass

    def _popup(self, title, body):
        p = Popup(title=ar(title), content=body, size_hint=(0.95, 0.9), title_font=FONT)
        return p

    def _file_popup(self, title, exts, multi, on_ok):
        def flt(folder, name):
            full = os.path.join(folder, name)
            return os.path.isdir(full) or name.lower().endswith(exts)

        chooser = FileChooserListView(path=pick_start_dir(), filters=[flt], multiselect=multi)
        box = BoxLayout(orientation="vertical", spacing=dp(6), padding=dp(6))
        box.add_widget(chooser)
        btns = BoxLayout(size_hint_y=None, height=dp(48), spacing=dp(8))
        popup = self._popup(title, box)

        def ok(*_):
            popup.dismiss()
            on_ok(list(chooser.selection))

        btns.add_widget(self._btn(ar("إلغاء"), popup.dismiss))
        btns.add_widget(self._btn(ar("اختيار"), ok))
        box.add_widget(btns)
        popup.open()

    # ---------- الإجراءات
    def pick_debt(self):
        def done(sel):
            if sel:
                self.debt_path = sel[0]
                self.debt_lbl.text = ar("المديونية: " + os.path.basename(sel[0]))
        self._file_popup("ملف المديونية", (".xlsx", ".xlsm"), False, done)

    def pick_pays(self):
        def done(sel):
            for p in sel:
                if p not in self.pay_paths:
                    self.pay_paths.append(p)
            self._refresh_pays()
        self._file_popup("ملفات التسديد", (".pdf", ".xlsx", ".xlsm"), True, done)

    def clear_pays(self):
        self.pay_paths = []
        self._refresh_pays()

    def _refresh_pays(self):
        self.pay_lbl.text = ar("ملفات التسديد: %d" % len(self.pay_paths))

    def _write_log(self, msg):
        def upd(_dt):
            self.log.text = (self.log.text + "\n" if self.log.text else "") + ar(msg)
        Clock.schedule_once(upd)

    def run_clicked(self):
        if self.running:
            return
        if not self.debt_path:
            self._popup("تنبيه", Label_(text=ar("اختر ملف المديونية أولاً"), font_size=dp(16))).open()
            return
        self.running = True
        self.log.text = ""
        self.run_btn.disabled = True
        threading.Thread(target=self._worker, daemon=True).start()

    def _worker(self):
        try:
            sp = core.run(self.debt_path, self.pay_paths, self.out_dir, log=self._write_log)
            Clock.schedule_once(lambda _d: self._finished(ar("تم الإنشاء بنجاح") + "\n" + ar("الملخص: " + os.path.basename(sp)), True))
        except Exception as e:
            self._write_log("خطأ: %s" % e)
            detail = traceback.format_exc()
            Clock.schedule_once(lambda _d: self._finished(ar("فشل التشغيل: ") + str(e) + "\n\n" + detail[-600:], False))

    def _finished(self, text, ok):
        self.running = False
        self.run_btn.disabled = False
        lbl = Label_(text=text, font_size=dp(15))
        self._popup("تم" if ok else "خطأ", lbl).open()


if __name__ == "__main__":
    Window.clearcolor = (0.97, 0.97, 0.98, 1)
    DebtApp().run()
