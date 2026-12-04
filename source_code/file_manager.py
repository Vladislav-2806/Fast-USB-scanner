import os
import sys


def _format_size(num_bytes: int) -> str:
    """Байты → '14.6 ГБ' / '512 МБ'."""
    if num_bytes <= 0:
        return "0 Б"
    gb = num_bytes / (1024 ** 3)
    if gb >= 1:
        return f"{gb:.1f} ГБ"
    mb = num_bytes / (1024 ** 2)
    if mb >= 1:
        return f"{mb:.0f} МБ"
    return f"{num_bytes} Б"


# ---------------------------------------------------------------------------
# Windows
# ---------------------------------------------------------------------------
def _windows_drives():
    import ctypes
    from ctypes import wintypes

    k32 = ctypes.windll.kernel32

    # Типы из GetDriveTypeW
    TYPE_NAMES = {
        2: "USB",          # DRIVE_REMOVABLE (флешка или карта памяти)
        3: "Локальный",    # DRIVE_FIXED    (внешний HDD/SSD определяется как fixed)
        4: "Сетевой",      # DRIVE_REMOTE
        6: "RAM-диск",     # DRIVE_RAMDISK
    }

    drives = []
    bitmask = k32.GetLogicalDrives()

    for i in range(26):
        if not (bitmask & (1 << i)):
            continue

        letter = chr(ord("A") + i)
        root = f"{letter}:\\"
        drive_type = k32.GetDriveTypeW(root)

        if drive_type in (0, 1, 5):  # unknown / no root / CD-ROM — пропускаем
            continue

        vol_name = ctypes.create_unicode_buffer(261)
        fs_name = ctypes.create_unicode_buffer(261)
        serial = wintypes.DWORD()
        max_len = wintypes.DWORD()
        flags = wintypes.DWORD()

        ok = k32.GetVolumeInformationW(
            root,
            vol_name, 261,
            ctypes.byref(serial),
            ctypes.byref(max_len),
            ctypes.byref(flags),
            fs_name, 261,
        )
        if not ok:
            continue

        free = ctypes.c_ulonglong(0)
        total = ctypes.c_ulonglong(0)
        k32.GetDiskFreeSpaceExW(
            root,
            ctypes.byref(free),
            ctypes.byref(total),
            None,
        )
        if total.value == 0:
            continue

        drives.append({
            "path": root,
            "letter": letter,
            "label": vol_name.value or "",
            "fs": fs_name.value or "",
            "type": TYPE_NAMES.get(drive_type, "Съёмный"),
            "type_code": drive_type,
            "total_bytes": total.value,
            "free_bytes": free.value,
        })

    return drives


# ---------------------------------------------------------------------------
# Linux / macOS (упрощённо)
# ---------------------------------------------------------------------------
def _linux_drives():
    drives, seen = [], set()
    mount_roots = ("/media/", "/run/media/", "/mnt/", "/Volumes/")

    try:
        with open("/proc/mounts", "r", encoding="utf-8", errors="ignore") as f:
            lines = f.readlines()
    except FileNotFoundError:
        lines = []

    for line in lines:
        parts = line.split()
        if len(parts) < 3:
            continue
        device, mountpoint, fstype = parts[0], parts[1], parts[2]

        if not any(mountpoint.startswith(p) for p in mount_roots):
            continue
        if mountpoint in seen:
            continue
        if fstype in ("tmpfs", "devtmpfs", "squashfs", "overlay",
                      "proc", "sysfs", "cgroup", "cgroup2"):
            continue

        try:
            st = os.statvfs(mountpoint)
            total = st.f_blocks * st.f_frsize
            free = st.f_bavail * st.f_frsize
        except OSError:
            continue
        if total == 0:
            continue

        seen.add(mountpoint)
        drives.append({
            "path": mountpoint,
            "letter": mountpoint,
            "label": os.path.basename(mountpoint.rstrip("/")),
            "fs": fstype,
            "type": "Съёмный",
            "type_code": "removable",
            "total_bytes": total,
            "free_bytes": free,
        })

    return drives

def _short_label(label: str, limit: int = 23) -> str:
    if not label:
        return "Без метки"
    return label if len(label) <= limit else label[:limit - 1] + "…"

# ---------------------------------------------------------------------------
# Публичная функция
# ---------------------------------------------------------------------------
def get_drives():
    if sys.platform.startswith("win"):
        raw = _windows_drives()
    else:
        raw = _linux_drives()

    result = []
    for idx, d in enumerate(raw):
        used = d["total_bytes"] - d["free_bytes"]
        d["used_bytes"] = used

        # На Linux заменяем путь на псевдобукву A, B, C...
        if not sys.platform.startswith("win"):
            d["letter"] = f"{chr(ord("A") + idx)}:"

        d["label"] = f"{_short_label(d['label'])}  "
        d["display"] = (
            f"{d['letter']}  "
            f"{_short_label(d['label'])}  "
            f"{d['type']}  "
            f"{_format_size(used)} / {_format_size(d['total_bytes'])}"
        )
        result.append(d)

    return result

def get_drive_info(index: int) -> str:
    drives = get_drives()
    if not 0 <= index < len(drives):
        return ""
    d = drives[index]
    total = _format_size(d["total_bytes"])
    return f'{d["letter"]}  {d["label"] or "Без метки"}  ({d["type"]}, {total})'


if __name__ == "__main__":
    for drive in get_drives():
        print(drive["display"])