import os
import time

from file_manager import get_drives


# ─────────────────────────── Категории расширений ───────────────────────────

EXECUTABLE_EXT = {".exe", ".com", ".scr", ".pif", ".msi", ".cpl"}
SCRIPT_EXT     = {".js", ".vbs", ".vbe", ".jse", ".wsf", ".wsh",
                  ".bat", ".cmd", ".ps1", ".py", ".sh", ".hta"}
MACRO_EXT      = {".docm", ".xlsm", ".xlsb", ".pptm", ".dotm", ".xlam"}
DANGEROUS_EXT  = EXECUTABLE_EXT | SCRIPT_EXT | MACRO_EXT

RISK_ORDER = {"низкий": 1, "средний": 2, "высокий": 3}

# Системные папки Windows, которые есть почти на любом чистом носителе.
# Их не помечаем как «скрытую папку» — иначе чистый носитель даст ложную тревогу.
SYSTEM_DIR_NAMES = {"System Volume Information", "$RECYCLE.BIN", "Config.Msi"}


# ─────────────────────────── Вспомогательное ────────────────────────────────

def _format_size(num_bytes):
    if num_bytes <= 0:
        return "0 Б"
    gb = num_bytes / (1024 ** 3)
    if gb >= 1:
        return f"{gb:.1f} ГБ"
    mb = num_bytes / (1024 ** 2)
    if mb >= 1:
        return f"{mb:.0f} МБ"
    return f"{num_bytes} Б"


def _is_hidden(st, name):
    """Скрытый атрибут (Windows) или точка в имени (Unix)."""
    if hasattr(st, "st_file_attributes"):
        return bool(st.st_file_attributes & 0x2)  # FILE_ATTRIBUTE_HIDDEN
    return name.startswith(".")


def _has_double_ext(name_lower):
    """
    'документ.pdf.exe' -> True
    'фото.jpg'         -> False
    'архив.tar.gz'     -> False (последнее расширение не опасное)
    """
    if name_lower.count(".") < 2:
        return False
    exts = ["." + p for p in name_lower.split(".")[1:]]
    if len(exts) < 2 or exts[-1] not in DANGEROUS_EXT:
        return False
    return any(e not in DANGEROUS_EXT for e in exts[:-1])


# ─────────────────────────── Сессия проверки ────────────────────────────────

class ScanSession:
    """
    Неблокирующий скан. Вызывайте update() каждый кадр.
    Внутри обрабатывает столько файлов, сколько успевает за budget_ms.
    """

    def __init__(self, drive_index):
        drives = get_drives()
        if not 0 <= drive_index < len(drives):
            raise ValueError(f"Нет носителя с номером {drive_index}")

        self.drive = drives[drive_index]
        self.root  = self.drive["path"]

        # стек обхода: (путь, относительный_путь, внутри_скрытой_папки)
        self._stack = [(self.root, "", False)]
        self._iter = None
        self._iter_rel = ""
        self._iter_hidden = False

        self._findings = {}       # path -> finding
        self.scanned   = 0
        self.done      = False
        self.error     = None
        self.elapsed   = 0.0
        self._start    = time.monotonic()

    # ─── Публичный API ──────────────────────────────────────────────────────

    def update(self, budget_ms=16):
        """Обрабатывает порцию файлов. Возвращает состояние для UI."""
        deadline = time.monotonic() + budget_ms / 1000.0
        try:
            while not self.done and time.monotonic() < deadline:
                self._step()
        except Exception as e:
            self.error = str(e)
            self._cleanup()
            self.done = True
        if self.done and self.elapsed == 0.0:
            self.elapsed = time.monotonic() - self._start
        return self._state()

    def cancel(self):
        self._cleanup()
        self._stack.clear()
        self.done = True
        self.elapsed = time.monotonic() - self._start

    # ─── Машина состояний ───────────────────────────────────────────────────

    def _step(self):
        if self._iter is None:
            if not self._stack:
                self.done = True
                return
            dir_path, rel, in_hidden = self._stack.pop()
            try:
                self._iter = os.scandir(dir_path)
                self._iter_rel = rel
                self._iter_hidden = in_hidden
            except OSError:
                return

        try:
            entry = next(self._iter)
        except StopIteration:
            self._iter.close()
            self._iter = None
            return
        except OSError:
            self._cleanup()
            return

        self._process_entry(entry)

    def _process_entry(self, entry):
        rel = os.path.join(self._iter_rel, entry.name) if self._iter_rel else entry.name

        try:
            st = entry.stat(follow_symlinks=False)
            is_dir = entry.is_dir(follow_symlinks=False)
        except OSError:
            return

        is_hidden = _is_hidden(st, entry.name)

        if is_dir:
            in_hidden = self._iter_hidden or is_hidden
            self._stack.append((entry.path, rel, in_hidden))
            if is_hidden and entry.name not in SYSTEM_DIR_NAMES:
                self._add("низкий", "Скрытая папка", rel,
                          "Папка со скрытым атрибутом")
            return

        self.scanned += 1
        self._check_file(entry, rel, is_hidden)

    # ─── Детекторы (по ТЗ) ──────────────────────────────────────────────────

    def _check_file(self, entry, rel, is_hidden):
        name = entry.name
        low  = name.lower()
        ext  = os.path.splitext(low)[1]
        in_root       = not os.path.dirname(rel)
        in_hidden_dir = self._iter_hidden

        # 1) Двойное расширение
        if _has_double_ext(low):
            self._add("высокий", "Двойное расширение", rel,
                      "Имя маскируется под документ (двойное расширение)")

        # 2) Автозапуск
        if low == "autorun.inf":
            self._check_autorun(entry, rel)

        # 3) Ярлыки
        elif ext == ".lnk":
            self._check_lnk(entry, rel, is_hidden, in_root, in_hidden_dir)

        # 4) Исполняемые файлы
        elif ext in EXECUTABLE_EXT:
            if is_hidden or in_hidden_dir:
                self._add("высокий", "Исполняемый файл", rel,
                          "Скрытый исполняемый файл")
            elif in_root:
                self._add("высокий", "Исполняемый файл", rel,
                          "Исполняемый файл в корне носителя")
            else:
                self._add("средний", "Исполняемый файл", rel,
                          "Исполняемый файл на носителе")

        # 5) Скрипты
        elif ext in SCRIPT_EXT:
            if is_hidden or in_hidden_dir or in_root:
                self._add("высокий", "Скрипт", rel,
                          "Скрытый или корневой скрипт")
            else:
                self._add("средний", "Скрипт", rel, "Скриптовый файл")

        # 6) Файлы с макросами
        elif ext in MACRO_EXT:
            self._add("средний", "Макрос", rel,
                      "Файл с поддержкой макросов")

        # 7) Скрытые файлы (безопасного типа)
        elif is_hidden:
            self._add("низкий", "Скрытый файл", rel, "Скрытый файл")

    def _check_autorun(self, entry, rel):
        try:
            with open(entry.path, "r", encoding="utf-8", errors="ignore") as f:
                content = f.read(8192)
        except OSError:
            self._add("средний", "Автозапуск", rel,
                      "Не удалось прочитать autorun.inf")
            return

        refs = []
        for line in content.splitlines():
            s = line.strip()
            if not s or s.startswith((";", "#")) or "=" not in s:
                continue
            key, _, val = s.partition("=")
            if key.strip().lower() not in ("open", "shellexecute", "icon", "action"):
                continue
            vlow = val.strip().strip('"').strip("'").lower()
            if any(vlow.endswith(e) for e in DANGEROUS_EXT) or \
               any(c in vlow for c in ("cmd.exe", "powershell", "wscript", "cscript")):
                refs.append(val.strip())

        if refs:
            self._add("высокий", "Автозапуск", rel,
                      "autorun.inf ссылается на: " + ", ".join(refs[:3]))
        else:
            self._add("средний", "Автозапуск", rel,
                      "autorun.inf без ссылок на исполняемые файлы")

    def _check_lnk(self, entry, rel, is_hidden, in_root, in_hidden_dir):
        try:
            with open(entry.path, "rb") as f:
                data = f.read(8192)
        except OSError:
            self._add("средний", "Ярлык (LNK)", rel, "Не удалось прочитать ярлык")
            return

        suspicious = False
        for marker in (".exe", ".bat", ".cmd", ".ps1", ".vbs", ".js",
                       ".com", ".scr", ".msi", ".hta"):
            if marker.encode("utf-16-le") in data or marker.encode("ascii") in data:
                suspicious = True
                break

        if suspicious:
            self._add("высокий", "Ярлык (LNK)", rel,
                      "Ярлык ссылается на исполняемый файл или скрипт")
        elif in_root or in_hidden_dir or is_hidden:
            self._add("средний", "Ярлык (LNK)", rel,
                      "Ярлык в подозрительном месте")
        else:
            self._add("низкий", "Ярлык (LNK)", rel, "Ярлык на носителе")

    # ─── Накопление находок ─────────────────────────────────────────────────

    def _add(self, risk, type_, path, reason):
        """Одна строка на путь. При нескольких признаках берём максимальный риск."""
        existing = self._findings.get(path)
        if existing:
            if RISK_ORDER[risk] > RISK_ORDER[existing["risk"]]:
                existing["risk"] = risk
                existing["reason"] = reason
            if type_ not in existing["types"]:
                existing["types"].append(type_)
            return
        self._findings[path] = {
            "risk": risk,
            "types": [type_],
            "path": path,
            "reason": reason,
        }

    # ─── Формирование состояния для UI ──────────────────────────────────────

    def _state(self):
        counts = {"высокий": 0, "средний": 0, "низкий": 0}
        for f in self._findings.values():
            counts[f["risk"]] += 1

        state = {
            "done":     self.done,
            "error":    self.error,
            "scanned":  self.scanned,
            "threats":  counts["высокий"] + counts["средний"],
            "counts":   counts,
            "elapsed":  self.elapsed,
            "drive": {
                "letter": self.drive["letter"],
                "label":  self.drive["label"] or "Без метки",
                "type":   self.drive["type"],
                "total":  _format_size(self.drive["total_bytes"]),
            },
            "findings":       None,
            "verdict":        None,
            "recommendation": None,
        }

        if self.done:
            state["findings"] = [
                {
                    "risk": f["risk"],
                    "type": ", ".join(f["types"]),
                    "path": f["path"],
                }
                for f in sorted(self._findings.values(),
                                key=lambda x: (-RISK_ORDER[x["risk"]], x["path"]))
            ]
            state["verdict"], state["recommendation"] = self._verdict(counts)
        return state

    def _verdict(self, counts):
        if self.error:
            return "ошибка", "повторить проверку"
        if counts["высокий"] > 0:
            return "опасно", "карантин + углублённая экспертиза"
        if counts["средний"] > 0:
            return "подозрительно", "карантин"
        return "чисто", "пропустить"

    # ─── Служебное ──────────────────────────────────────────────────────────

    def _cleanup(self):
        if self._iter is not None:
            try: self._iter.close()
            except OSError: pass
            self._iter = None


# ─────────────────────────── Удобная обёртка ────────────────────────────────

def start_scan(drive_index):
    """Начать проверку. Вернуть объект сессии."""
    return ScanSession(drive_index)