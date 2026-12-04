import dearpygui.dearpygui as dpg
from file_manager import get_drives, get_drive_info
from antivirus_algorhytm import start_scan
from export_manager import export_report

import os
import subprocess
import sys
from datetime import datetime

window_size = [800, 500]

session = 0
state = 0

color_scheme = {
    # Базовые
    "bg":              (245, 247, 250),   # #F5F7FA — фон приложения
    "surface":         (255, 255, 255),   # #FFFFFF — карточки, панели
    "primary":         (30, 58, 95),      # #1E3A5F — заголовки, кнопка «Проверить»
    "text":            (44, 62, 80),      # #2C3E50 — основной текст
    "text_secondary":  (107, 122, 140),   # #6B7A8C — подписи, статус-бар
    "border":          (213, 220, 228),   # #D5DCE4 — рамки, разделители
    "accent":          (74, 107, 77),     # #4A6B4D — армейский акцент

    # Статусы
    "success":         (46, 125, 50),     # #2E7D32 — «Чисто»
    "warning":         (184, 134, 11),    # #B8860B — «Есть подозрительные артефакты»
    "danger":          (183, 28, 28),     # #B71C1C — «Опасно»
    "info":            (21, 101, 192),    # #1565C0 — нейтральные сообщения, ссылки
}

BUTTON_COLORS = {
    "primary": {
        "normal":   {"bg": (30, 58, 95),    "fg": (255, 255, 255), "border": (30, 58, 95)},
        "hover":    {"bg": (62, 98, 145),   "fg": (255, 255, 255), "border": (62, 98, 145)},
        "pressed":  {"bg": (22, 44, 72),    "fg": (255, 255, 255), "border": (22, 44, 72)},
        "disabled": {"bg": (213, 220, 228), "fg": (107, 122, 140), "border": (213, 220, 228)},
    },
    "secondary": {
        "normal":   {"bg": (255, 255, 255), "fg": (30, 58, 95),    "border": (30, 58, 95)},
        "hover":    {"bg": (215, 215, 215), "fg": (50, 78, 115),    "border": (50, 78, 115)},
        "pressed":  {"bg": (233, 240, 248), "fg": (22, 44, 72),    "border": (22, 44, 72)},
        "disabled": {"bg": (255, 255, 255), "fg": (160, 170, 182), "border": (213, 220, 228)},
    },
}

flash_count = 0
checking_flash = 0
hovered_flash = -1

show_start_animation = 1

status_bar_percent = 0

export_to_excel = 0

screen_stage = 0

btn_color_states = ["normal", "normal", "normal", "normal", "normal"]

def export_and_open(state):
    if not state or not state.get("done"):
        return False, "Сканирование ещё не завершено"

    if getattr(sys, "frozen", False):
        folder = os.path.dirname(sys.executable)
    else:
        folder = os.path.dirname(os.path.abspath(__file__))

    letter = state["drive"]["letter"].replace(":", "")
    stamp = datetime.now().strftime("%H-%M")
    filename = f"report_{letter}_{stamp}.xlsx"
    filepath = os.path.join(folder, filename)

    ok, msg = export_report(state, filepath)
    if not ok:
        return False, msg

    _open_folder(folder)
    return True, msg

def _open_folder(folder):
    if sys.platform.startswith("win"):
        os.startfile(folder)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", folder])
    else:
        subprocess.Popen(["xdg-open", folder])

def mouse_manager():
    global btn_color_states, flash_count, hovered_flash, checking_flash, screen_stage, show_start_animation, export_to_excel
    global session, state

    mx, my = dpg.get_mouse_pos(local=False)          # глобальные координаты
    rect_min = dpg.get_item_rect_min("cnv")          # где холст начинается на экране
    lx = mx - rect_min[0]
    ly = my - rect_min[1]

    mouseCoords = [lx, ly]
    click = dpg.is_mouse_button_clicked(dpg.mvDir_Left)
    upclick = dpg.is_mouse_button_released(dpg.mvDir_Left)

    if(screen_stage==0):
        if(flash_count and (window_size[0]-160<mouseCoords[0]<window_size[0]-20) and (window_size[1]-60<mouseCoords[1]<window_size[1]-20)):
            btn_color_states[0] = "hover"
            if(click):
                btn_color_states[0] = "pressed"
            if(upclick):
                screen_stage = 1
                session = start_scan(checking_flash)
                show_start_animation = 0
        
        elif((window_size[0]-320<mouseCoords[0]<window_size[0]-180) and (window_size[1]-60<mouseCoords[1]<window_size[1]-20)):
            btn_color_states[1] = "hover"
            if(click):
                btn_color_states[1] = "pressed" 
            if(upclick):
                cancel_btn()
        else:
            btn_color_states[0] = "normal"
            btn_color_states[1] = "normal"

        hovered_flash = -1
        for k in range(flash_count):
            if((20<mouseCoords[0]<window_size[0]-20) and (130+58*k<mouseCoords[1]<190+58*k)):
                hovered_flash = k
                if(click):
                    checking_flash = k
    elif(screen_stage==1):
        if((window_size[0]-160<mouseCoords[0]<window_size[0]-20) and (window_size[1]-130<mouseCoords[1]<window_size[1]-90)):
            btn_color_states[2] = "hover"
            if(click):
                btn_color_states[2] = "pressed"
            if(upclick):
                cancel_btn()
        else:
            btn_color_states[2] = "normal"

    elif(screen_stage==2):
        if((window_size[0]-200<mouseCoords[0]<window_size[0]-20) and (window_size[1]-60<mouseCoords[1]<window_size[1]-20)):
            btn_color_states[3] = "hover"
            if(click):
                btn_color_states[3] = "pressed"
            if(upclick):
                cancel_btn()
        elif(export_to_excel==0 and (window_size[0]-360<mouseCoords[0]<window_size[0]-220) and (window_size[1]-60<mouseCoords[1]<window_size[1]-20)):
            btn_color_states[4] = "hover"
            if(click):
                btn_color_states[4] = "pressed"
            if(upclick):
                export_to_excel = 1
                export_and_open(state)
        else:
            btn_color_states[3] = "normal"
            btn_color_states[4] = "normal"

def show_start_screen():
    global flash_count, show_start_animation

    dpg.draw_text((20, 20), "ЭКСПРЕСС-СКАНЕР СЪЁМНЫХ НОСИТЕЛЕЙ", size=20, color=color_scheme["primary"], parent="cnv", tag="main_text1")
    dpg.bind_item_font("main_text1", font1)

    dpg.draw_text((20, 45), "Проверка USB, карт памяти и внешних дисков", size=16, color=color_scheme["text_secondary"], parent="cnv", tag="main_text2")
    dpg.bind_item_font("main_text2", font1)

    dpg.draw_line((0, 80), (window_size[0], 80), color=color_scheme["border"], thickness=3, parent="cnv")

    dpg.draw_text((20, window_size[1]-52), f"Статус: носитель{" не" if flash_count==0 else ""} выбран", size=18, color=color_scheme["text_secondary"], parent="cnv", tag="status_text1")
    dpg.bind_item_font("status_text1", font2)

    dpg.draw_text((20, 95), "Подключенные носители", size=18, color=color_scheme["text"], parent="cnv", tag="main_text3")
    dpg.bind_item_font("main_text3", font2)

    dpg.draw_rectangle((20, 130), (window_size[0]-20, window_size[1]-80), fill=color_scheme["surface"], color=color_scheme["border"], parent="cnv", rounding=10, thickness=3)
    
    dpg.draw_rectangle((window_size[0]-160, window_size[1]-60), (window_size[0]-20, window_size[1]-20), fill=BUTTON_COLORS["primary"][btn_color_states[0] if flash_count else "disabled"]["bg"], color=BUTTON_COLORS["primary"][btn_color_states[0] if flash_count else "disabled"]["border"], parent="cnv", rounding=10, thickness=3)

    dpg.draw_text((window_size[0]-140, window_size[1]-50), "Проверить", size=18, color=BUTTON_COLORS["primary"][btn_color_states[0] if flash_count else "disabled"]["fg"], parent="cnv", tag="btn_text1")
    dpg.bind_item_font("btn_text1", font1)

    dpg.draw_rectangle((window_size[0]-320, window_size[1]-60), (window_size[0]-180, window_size[1]-20), fill=BUTTON_COLORS["secondary"][btn_color_states[1]]["bg"], color=BUTTON_COLORS["secondary"][btn_color_states[1]]["border"], parent="cnv", rounding=10, thickness=3)
    
    dpg.draw_text((window_size[0]-295, window_size[1]-50), "Обновить", size=18, color=BUTTON_COLORS["secondary"][btn_color_states[1]]["fg"], parent="cnv", tag="btn_text2")
    dpg.bind_item_font("btn_text2", font1)

    drives = get_drives()
    flash_count = len(drives)

    for d, k in zip(drives, range(len(drives))):
        names = [d["letter"], d["label"],  d["type"], d["display"].split("  ")[-1]]

        dpg.draw_rectangle((20, 130+58*k), (window_size[0]-20, 190+58*k), color=color_scheme["border"], fill=color_scheme["surface"] if hovered_flash!=k else (240, 240, 250), parent="cnv", rounding=10, thickness=3)
        dpg.draw_ellipse((40, 150+58*k), (60, 170+58*k), fill=color_scheme["surface"], color=color_scheme["border"], parent="cnv", thickness=3)
        if(checking_flash==k):
            dpg.draw_ellipse((45, 155+58*k), (55, 165+58*k), fill=color_scheme["border"], color=color_scheme["border"], parent="cnv", thickness=3)

        for i in range(len(names)):
            dpg.draw_text((20+[70, 150, 450, 570][i], 150+58*k), names[i], size=18, color=color_scheme[["text", "text", "text_secondary", "text_secondary"][i]], parent="cnv", tag=f"flash_text{i+5*k}")
            dpg.bind_item_font(f"flash_text{i+5*k}", font2)
    
    if(flash_count==0):
        dpg.draw_text((210, 265), "Сьемные носители не найдены", size=24, color=color_scheme["text_secondary"], parent="cnv", tag="inf_text1")
        dpg.bind_item_font("inf_text1", font2)

    if(show_start_animation<255):
        show_start_animation += 3
        dpg.draw_rectangle((0, 0), (window_size[0], window_size[1]), fill=(255, 255, 255, 255-show_start_animation), parent="cnv")

def show_checking_screen():
    global flash_count, checking_flash, status_bar_percent, screen_stage, btn_color_states, show_start_animation
    global state

    dpg.draw_text((20, 20), "ПРОВЕРКА НОСИТЕЛЯ", size=20, color=color_scheme["primary"], parent="cnv", tag="main_text2")
    dpg.bind_item_font("main_text2", font1)

    dpg.draw_line((0, 85), (window_size[0], 85), color=color_scheme["border"], thickness=3, parent="cnv")
    dpg.draw_line((0, window_size[1]-70), (window_size[0], window_size[1]-70), color=color_scheme["border"], thickness=3, parent="cnv")

    dpg.draw_text((20, window_size[1]-45), "Статус: сканирование. Не отключайте носитель!", size=18, color=color_scheme["text"], parent="cnv", tag="status_text2")
    dpg.bind_item_font("status_text2", font2)

    dpg.draw_text((20, 50), f"Устройство: {get_drive_info(checking_flash)}", size=18, color=color_scheme["text_secondary"], parent="cnv", tag="main_text4")
    dpg.bind_item_font("main_text4", font1)

    dpg.draw_rectangle((window_size[0]-160, window_size[1]-130), (window_size[0]-20, window_size[1]-90), fill=BUTTON_COLORS["secondary"][btn_color_states[2]]["bg"], color=BUTTON_COLORS["secondary"][btn_color_states[2]]["border"], parent="cnv", rounding=10, thickness=3)

    dpg.draw_text((window_size[0]-133, window_size[1]-120), "Отменить", size=18, color=BUTTON_COLORS["secondary"][btn_color_states[2]]["fg"], parent="cnv", tag="btn_text3")
    dpg.bind_item_font("btn_text3", font1)

    dpg.draw_text((20, 150), "Анализ файлов...", size=18, color=color_scheme["text_secondary"], parent="cnv", tag="main_text5")
    dpg.bind_item_font("main_text5", font2)

    state = session.update()     # обрабатывает ~16 мс работы, не блокирует UI

    if(status_bar_percent<100):
        status_bar_percent += 0.5
    else:
        status_bar_percent = 100
        screen_stage = 2
        show_start_animation = 0

    dpg.draw_rectangle((20, 180), (20+window_size[0]-150, 210), fill=color_scheme["surface"], color=color_scheme["border"], thickness=3, rounding=5, parent="cnv")
    dpg.draw_rectangle((20, 180), (20+(window_size[0]-150)*(0.01*status_bar_percent), 210), fill=color_scheme["accent"], color=color_scheme["border"], thickness=3, rounding=5, parent="cnv")

    dpg.draw_text((20+window_size[0]-130, 185), f"[ {int(status_bar_percent)}% ]", size=18, color=color_scheme["text_secondary"], parent="cnv", tag="sb_text1")
    dpg.bind_item_font("sb_text1", font2)

    dpg.draw_text((20, 240), f"Обнаружено подозрительных объектов: {state['threats']}", size=18, color=color_scheme["text"], parent="cnv", tag="sb_text2")
    dpg.bind_item_font("sb_text2", font2)

    if(show_start_animation<255):
        show_start_animation += 3
        dpg.draw_rectangle((0, 0), (window_size[0], window_size[1]), fill=(255, 255, 255, 255-show_start_animation), parent="cnv")

def show_result_screen():
    global show_start_animation, export_to_excel, state

    counts = state["counts"]
    findings = state["findings"] or []

    dpg.draw_text((20, 20), "РЕЗУЛЬТАТ ПРОВЕРКИ", size=20, color=color_scheme["primary"], parent="cnv", tag="main_text8")
    dpg.bind_item_font("main_text8", font1)

    dpg.draw_line((0, 55), (window_size[0], 55), color=color_scheme["border"], thickness=3, parent="cnv")

    dpg.draw_rectangle((20, 250), (window_size[0]-20, window_size[1]-80), fill=color_scheme["surface"], color=color_scheme["border"], parent="cnv", rounding=10, thickness=3)
    dpg.draw_line((20, 280), (window_size[0]-20, 280), color=color_scheme["border"], thickness=3, parent="cnv")

    dpg.draw_text((20, window_size[1]-50), "Статус: проверка завершена", size=18, color=color_scheme["text_secondary"], parent="cnv", tag="status_text1")
    dpg.bind_item_font("status_text1", font2)

    dpg.draw_text((20, 75), f"Устройство: {get_drive_info(checking_flash)}", size=18, color=color_scheme["text_secondary"], parent="cnv", tag="main_text9")
    dpg.bind_item_font("main_text9", font2)

    verdict = state["verdict"]

    if verdict == "опасно":
        banner_text = "ОПАСНО: обнаружены признаки вредоносной активности"
        banner_color = color_scheme["danger"]
    elif verdict == "подозрительно":
        banner_text = "ПОДОЗРИТЕЛЬНО: обнаружены подозрительные артефакты"
        banner_color = color_scheme["warning"]
    elif verdict == "ошибка":
        banner_text = "ОШИБКА: сканирование завершилось с ошибкой"
        banner_color = color_scheme["text_secondary"]
    else:
        banner_text = "ЧИСТО: подозрений не выявлено"
        banner_color = color_scheme["success"]

    dpg.draw_rectangle((80, 110), (window_size[0]-80, window_size[1]-300), fill=color_scheme["surface"], color=banner_color, parent="cnv", rounding=10, thickness=4)

    dpg.draw_text((100, 130), banner_text, size=18, color=banner_color, parent="cnv", tag="danger_text1")
    dpg.bind_item_font("danger_text1", font1)

    dpg.draw_text((100, 160), f"Рекомендация: {state['recommendation']}", size=18, color=color_scheme["text_secondary"], parent="cnv", tag="danger_text2")
    dpg.bind_item_font("danger_text2", font1)

    dpg.draw_rectangle((window_size[0]-200, window_size[1]-60), (window_size[0]-20, window_size[1]-20), fill=BUTTON_COLORS["primary"][btn_color_states[3]]["bg"], color=BUTTON_COLORS["primary"][btn_color_states[3]]["border"], parent="cnv", rounding=10, thickness=3)
    dpg.draw_text((window_size[0]-183, window_size[1]-50), "Новая проверка", size=18, color=BUTTON_COLORS["primary"][btn_color_states[3]]["fg"], parent="cnv", tag="btn_text1")
    dpg.bind_item_font("btn_text1", font1)

    if export_to_excel == 0:
        dpg.draw_rectangle((window_size[0]-360, window_size[1]-60), (window_size[0]-220, window_size[1]-20), fill=BUTTON_COLORS["secondary"][btn_color_states[4]]["bg"], color=BUTTON_COLORS["secondary"][btn_color_states[4]]["border"], parent="cnv", rounding=10, thickness=3)
        dpg.draw_text((window_size[0]-338, window_size[1]-50), "Выгрузить", size=18, color=BUTTON_COLORS["secondary"][btn_color_states[4]]["fg"], parent="cnv", tag="btn_text2")
        dpg.bind_item_font("btn_text2", font1)
    else:
        dpg.draw_rectangle((window_size[0]-360, window_size[1]-60), (window_size[0]-220, window_size[1]-20), fill=BUTTON_COLORS["secondary"]["disabled"]["bg"], color=BUTTON_COLORS["secondary"]["disabled"]["border"], parent="cnv", rounding=10, thickness=3)
        dpg.draw_text((window_size[0]-342, window_size[1]-50), "Выгружено", size=18, color=BUTTON_COLORS["secondary"]["disabled"]["fg"], parent="cnv", tag="btn_text2")
        dpg.bind_item_font("btn_text2", font1)

    summary = [
        ("Находки:",                        color_scheme["text"]),
        (f"высокий — {counts['высокий']}",  color_scheme["danger"]),
        (f"средний — {counts['средний']}",  color_scheme["warning"]),
        (f"низкий — {counts['низкий']}",    color_scheme["success"]),
    ]
    for i, (text, color) in enumerate(summary):
        dpg.draw_text((20 + [0, 120, 270, 420][i], 215), text, size=18, color=color, parent="cnv", tag=f"danger_text{3+i}")
        dpg.bind_item_font(f"danger_text{3+i}", font1)

    headers = ["Риск", "Тип угрозы", "Адрес"]
    for i, header in enumerate(headers):
        dpg.draw_text((40 + [0, 130, 420][i], 255), header, size=18, color=color_scheme["text_secondary"], parent="cnv", tag=f"danger_text{10+i}")
        dpg.bind_item_font(f"danger_text{10+i}", font2)

    visible = findings[:5]
    for j, f in enumerate(visible):
        row_y = 255 + 35 + 21 * j

        path = f["path"]
        if len(path) > 30:
            path = path[:29] + "…"

        cells = [
            f["risk"].upper(),
            f["type"],
            path,
        ]
        for i, cell in enumerate(cells):
            dpg.draw_text((40 + [0, 130, 420][i], row_y), cell, size=16, color=color_scheme["text"], parent="cnv", tag=f"danger_text{20+i*10+j}")
            dpg.bind_item_font(f"danger_text{20+i*10+j}", font2)

    rest = len(findings) - len(visible)
    if rest > 0:
        dpg.draw_text((40, 255 + 35 + 21 * 5), f"+ ещё {rest} угроз", size=16, color=color_scheme["text_secondary"], parent="cnv", tag="danger_text80")
        dpg.bind_item_font("danger_text80", font2)

    if show_start_animation < 255:
        show_start_animation += 3
        dpg.draw_rectangle((0, 0), (window_size[0], window_size[1]), fill=(255, 255, 255, 255-show_start_animation), parent="cnv")

def cancel_btn():
    global flash_count, checking_flash, hovered_flash, show_start_animation, status_bar_percent, screen_stage, btn_color_states, export_to_excel

    flash_count = 0
    checking_flash = 0
    hovered_flash = -1

    show_start_animation = 1

    status_bar_percent = 0

    export_to_excel = 0

    screen_stage = 0

    btn_color_states = ["normal", "normal", "normal", "normal", "normal"]

def update_all():
    global flash_count, show_start_animation

    dpg.delete_item("cnv", children_only=True)

    dpg.draw_rectangle((0, 0), (window_size[0], window_size[1]), fill=color_scheme["bg"], parent="cnv")

    if(screen_stage==0): show_start_screen()
    elif(screen_stage==1): show_checking_screen()
    elif(screen_stage==2): show_result_screen()

dpg.create_context()
dpg.create_viewport(title="Экспресс-сканер", width=window_size[0], height=window_size[1])

with dpg.window(tag="mainwindow"):
    dpg.add_drawlist(width=window_size[0], height=window_size[1], tag="cnv")

    with dpg.item_handler_registry(tag="render_handler"):
        dpg.add_item_visible_handler(callback=update_all)
    dpg.bind_item_handler_registry("cnv", "render_handler")

with dpg.font_registry():
    with dpg.font("DejaVuSans-Bold.ttf", 70) as font1:
        dpg.add_font_range_hint(dpg.mvFontRangeHint_Default)
    with dpg.font("DejaVuSans.ttf", 70) as font2:
        dpg.add_font_range_hint(dpg.mvFontRangeHint_Default)

with dpg.theme() as no_pad:
    with dpg.theme_component(dpg.mvWindowAppItem):
        dpg.add_theme_style(dpg.mvStyleVar_WindowPadding, 0, 0)

with dpg.handler_registry():
    # dpg.add_key_press_handler(callback=keyboard_manager)
    dpg.add_mouse_move_handler(callback=mouse_manager)
    dpg.add_mouse_click_handler(callback=mouse_manager)
    dpg.add_mouse_release_handler(callback=mouse_manager)

dpg.bind_item_theme("mainwindow", no_pad)

dpg.set_primary_window("mainwindow", True)
dpg.setup_dearpygui()
dpg.show_viewport()
dpg.start_dearpygui()
dpg.destroy_context()