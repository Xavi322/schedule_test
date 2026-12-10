import os
import re
import json
import openpyxl
import datetime
BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def get_val(sheet, row, col):
    cell = sheet.cell(row=row, column=col)
    if cell.value is not None:
        return str(cell.value).strip()
    for merged in sheet.merged_cells.ranges:
        if cell.coordinate in merged:
            val = sheet.cell(row=merged.min_row, column=merged.min_col).value
            return str(val).strip() if val is not None else ""
    return ""

def get_link_val(sheet, row, col):
    """
    Вытаскивает из ячейки и скрытую ссылку, и видимый текст (пароли, коды).
    Возвращает строку, где все данные склеены.
    """
    cell = sheet.cell(row=row, column=col)
    cell_text = str(cell.value or "").strip()
    
    # Если внутри ячейки зашита скрытая гиперссылка Excel
    if cell.hyperlink and cell.hyperlink.target:
        hyperlink_url = str(cell.hyperlink.target).strip()
        # Если текст поверх ссылки совпадает с ней или пустой, берем только ссылку
        if not cell_text or cell_text == hyperlink_url:
            return hyperlink_url
        # Если текст содержит пароль/информацию, склеиваем их через пробел
        return f"{hyperlink_url} (Информация: {cell_text})"
        
    return cell_text

def load_all_online_links(links_path):
    """
    Умный загрузчик ссылок: сам определяет формат файла.
    Для очников: C - Преподаватель, D - Ссылка, E - Пароль.
    Для ИУП:      C - Ссылка, D - Пароль.
    """
    all_links = []
    if not links_path or not os.path.exists(links_path):
        return all_links
    wb = openpyxl.load_workbook(links_path, data_only=True)
    sheet = wb.active
    
    
    link_col = 4  
    notes_col = 5 
    
    for r in range(1, 6):
        val_c = str(sheet.cell(row=r, column=3).value or "").lower()
        val_d = str(sheet.cell(row=r, column=4).value or "").lower()
       
        if "http" in val_c or "ссылк" in val_c or "zoom" in val_c or "teams" in val_c:
            link_col = 3   # Переключаемся на формат ИУП (ссылка в C)
            notes_col = 4  # Пароль в D
            break

    for r in range(1, sheet.max_row + 1):
        grp = get_val(sheet, r, 1)   # Столбец A - Группа
        subj = get_val(sheet, r, 2)  # Столбец B - Предмет
        
        # Читаем ссылку и пароль по динамически определенным столбцам
        raw_link = get_link_val(sheet, r, link_col)
        notes = get_val(sheet, r, notes_col)
        
        if grp and subj and raw_link:
            url_match = re.search(r'(https?://[^\s()]+)', raw_link)
            if url_match:
                clean_url = url_match.group(1)
                
                # Склеиваем ссылку с паролем, если он есть
                if notes:
                    final_payload = f"{clean_url} | {notes}"
                else:
                    final_payload = clean_url
                    
                all_links.append({
                    "group": grp.lower(),
                    "subject": " ".join(subj.lower().split()),
                    "link": final_payload
                })
    return all_links



def find_matching_link(group_name, subject_text, room_text, all_links):
    if not subject_text or not all_links:
        return None
    room_low = (room_text or "").lower()
    subj_low = subject_text.lower()
    online_markers = ("онлайн", "дист", "эиос", "online", "zoom", "сферум", "вебинар", "teams")
    has_online_word = any(m in room_low or m in subj_low for m in online_markers)
    has_digits_in_room = any(ch.isdigit() for ch in room_low)
    if has_digits_in_room and not has_online_word:
        return None

    grp_low = group_name.lower()
    norm_subject = " ".join(subj_low.split())
    best_link, best_len = None, 0
    for item in all_links:
        if (item["group"] in grp_low or grp_low in item["group"]) and item["subject"] in norm_subject:
            if len(item["subject"]) > best_len:
                best_link = item["link"]
                best_len = len(item["subject"])
    return best_link

def parse_subject_details(subject_text):
    res = {"subject": "", "custom_time": None, "is_removed": False, "remove_reason": None, "moved_from": None}
    if not subject_text:
        return res
    text = subject_text.strip()

    # 1. Проверяем ПЕРЕНОС НА
    move_to = r"[\s\-–—(]*ПЕРЕНОС\s+НА\s+(\d{1,2}[./]\d{1,2}(?:[./]\d{2,4})?)[\s)!.]*$"
    m_to = re.search(move_to, text, flags=re.IGNORECASE)
    if m_to:
        res["is_removed"] = True
        res["remove_reason"] = f"➔ на {m_to.group(1)}"
        text = re.sub(move_to, "", text, flags=re.IGNORECASE).strip()

    # 2. Проверяем ПЕРЕНОС С
    move_from = r"[\s\-–—(]*ПЕРЕНОС\s+С\s+(\d{1,2}[./]\d{1,2}(?:[./]\d{2,4})?)[\s)!.]*$"
    m_from = re.search(move_from, text, flags=re.IGNORECASE)
    if m_from:
        res["moved_from"] = m_from.group(1)
        text = re.sub(move_from, "", text, flags=re.IGNORECASE).strip()

    # 3. Проверяем ОТМЕНА
    cancel = r"[\s\-–—(]*ОТМЕНА[\s)!.]*$"
    if re.search(cancel, text, flags=re.IGNORECASE):
        res["is_removed"] = True
        res["remove_reason"] = "Отмена"
        text = re.sub(cancel, "", text, flags=re.IGNORECASE).strip()

    # 4. УМНЫЙ ПЕРЕХВАТ ВРЕМЕНИ: Ищем паттерн ЧЦ:ММ в самом начале строки
    time_pat = r"^(?:[свСВ]\s*)?(\d{1,2}[:.]\d{2}(?:\s*[-–—]\s*\d{1,2}[:.]\d{2})?)\s*(.*)"
    m_time = re.match(time_pat, text, flags=re.DOTALL)
    if m_time:
        # Проверяем, что это не часть какого-то кода или госта (длина оставшегося текста должна быть осмысленной)
        potential_subject = m_time.group(2).strip(" -–—\n\t")
        if len(potential_subject) > 2:
            res["custom_time"] = m_time.group(1).replace(".", ":")
            text = potential_subject

    res["subject"] = text
    return res


def parse_single_group(sheet, group_col, group_name, all_links):
    # Место проведения ВСЕГДА строго в столбце справа от предмета группы
    room_col = group_col + 1
    
    days_data, day_lookup, current_day = [], {}, None
    g_low = group_name.strip().lower()

    for r in range(2, sheet.max_row + 1):
        day_cell = get_val(sheet, r, 1)
        if day_cell:
            current_day = day_cell.replace("\n", " ")
            if current_day not in day_lookup:
                day_obj = {"day": current_day, "slots": [], "removed": []}
                days_data.append(day_obj)
                day_lookup[current_day] = day_obj

        if not current_day:
            continue

        pair_num = get_val(sheet, r, 2)
        pair_time = get_val(sheet, r, 3).replace("\n", " ")
        raw_subject = get_val(sheet, r, group_col)
        room = get_val(sheet, r, room_col).replace("\n", " ")

        if "номер" in pair_num.lower() or "время" in pair_time.lower() or "пара" in pair_num.lower():
            continue

        # Фильтруем технический мусор, если туда вписано имя группы
        if g_low in raw_subject.lower() or raw_subject.lower() in g_low:
            raw_subject = ""
        if g_low in room.lower() or room.lower() in g_low:
            room = ""

        if not pair_num and not pair_time and not raw_subject:
            continue

        info = parse_subject_details(raw_subject)
        online_link = find_matching_link(group_name, info["subject"], room, all_links)

        if pair_num or pair_time or raw_subject:
            if info["is_removed"]:
                day_lookup[current_day]["removed"].append({"num": pair_num, "subject": info["subject"].replace("\n", " "), "reason": info["remove_reason"]})
                day_lookup[current_day]["slots"].append({"num": pair_num, "time": pair_time, "custom_time": None, "subject": "", "room": "", "moved_from": None, "link": None})
            else:
                day_lookup[current_day]["slots"].append({"num": pair_num, "time": pair_time, "custom_time": info["custom_time"], "subject": info["subject"], "room": room, "moved_from": info["moved_from"], "link": online_link})
    return days_data




def parse_sheet_all_groups(sheet, all_links):
    """Собирает все группы с одного конкретного листа Excel."""
    groups_dict = {}
    skip_w = ("день", "пара", "время", "ауд", "каб", "место", "недел", "дата", "препод", "фио", "кванториум")
    col = 4
    while col <= sheet.max_column:
        title = get_val(sheet, 1, col).replace("\n", " ").strip()
        if title and not any(word in title.lower() for word in skip_w):
            if title not in groups_dict:
                groups_dict[title] = parse_single_group(sheet, col, title, all_links)
            col += 2
        else:
            col += 1
    return groups_dict

def extract_sheet_dates(sheet_name, today):
    """Ищет даты недели в названии листа Excel (например '07.12-13.12' или '7-13.12')."""
    low = sheet_name.lower()
    # 1. Формат с двумя месяцами: 07.12 - 13.12
    full_m = re.search(r"(\d{1,2})\s*\.\s*(\d{1,2})(?:\s*\.\s*(\d{2,4}))?\s*(?:[-–—]+|по)\s*(\d{1,2})\s*\.\s*(\d{1,2})(?:\s*\.\s*(\d{2,4}))?", low)
    if full_m:
        d1, m1, y1 = int(full_m.group(1)), int(full_m.group(2)), full_m.group(3)
        d2, m2, y2 = int(full_m.group(4)), int(full_m.group(5)), full_m.group(6)
        year2 = int(y2) if y2 else (int(y1) if y1 else today.year)
        if year2 < 100: year2 += 2000
        year1 = int(y1) if y1 else year2
        if year1 < 100: year1 += 2000
        if not y1 and m1 == 12 and m2 == 1: year1 = year2 - 1
        try:
            s_d, e_d = datetime.date(year1, m1, d1), datetime.date(year2, m2, d2)
            return s_d, e_d, f"{s_d.strftime('%d.%m')} — {e_d.strftime('%d.%m')}"
        except ValueError:
            pass

    # 2. Сокращенный формат: 07-13.12
    short_m = re.search(r"(?<![.\d])(\d{1,2})\s*(?:[-–—]+|по)\s*(\d{1,2})\s*\.\s*(\d{1,2})(?:\s*\.\s*(\d{2,4}))?", low)
    if short_m:
        d1, d2, month, y_str = int(short_m.group(1)), int(short_m.group(2)), int(short_m.group(3)), short_m.group(4)
        year = int(y_str) if y_str else today.year
        if year < 100: year += 2000
        try:
            s_d, e_d = datetime.date(year, month, d1), datetime.date(year, month, d2)
            return s_d, e_d, f"{s_d.strftime('%d.%m')} — {e_d.strftime('%d.%m')}"
        except ValueError:
            pass
    return None
def extract_weeks_from_workbook(f_path, fallback_label, mode_links, today):
    """Открывает Excel и превращает каждый непустой лист в отдельную неделю."""
    tz_msk = datetime.timezone(datetime.timedelta(hours=3))
    monday = today - datetime.timedelta(days=today.weekday())
    wb = openpyxl.load_workbook(f_path, data_only=True)
    
    extracted = []
    for idx, s_name in enumerate(wb.sheetnames):
        sheet = wb[s_name]
        groups_dict = parse_sheet_all_groups(sheet, mode_links)
        if not groups_dict:
            continue  # Пропускаем пустые технические листы (например, пустой 'Лист2')

        date_info = extract_sheet_dates(s_name, today)
        if date_info:
            s_d, e_d, clean_lbl = date_info
            # Пропускаем недели, которые уже закончились до этого понедельника
            if e_d < monday and len(wb.sheetnames) > 1:
                continue
            is_curr = (s_d <= today <= e_d) or (s_d == monday)
            label = f"📅 {clean_lbl} (Текущая)" if is_curr else f"📅 {clean_lbl}"
            sort_key = s_d
        else:
            # Если вкладка названа просто 'Лист1' или '1 неделя' без дат
            is_curr = (idx == 0)
            label = f"📅 {s_name}" if len(wb.sheetnames) > 1 else fallback_label
            sort_key = today + datetime.timedelta(days=idx)

        extracted.append({
            "sort_key": sort_key.isoformat(),
            "label": label,
            "is_current": is_curr,
            "groups": groups_dict
        })


    extracted.sort(key=lambda x: x["sort_key"])
    return extracted
def generate_week_calendar(filename="schedule.xlsx", links_file="links.xlsx", output_html="index.html"):
    template_path = os.path.join(BASE_DIR, "template.html")
    output_path = os.path.join(BASE_DIR, output_html)
    meta_path = os.path.join(BASE_DIR, "weeks_meta.json")

    tz_msk = datetime.timezone(datetime.timedelta(hours=3))
    today = datetime.datetime.now(tz_msk).date()
    app_data = {}

    if os.path.exists(meta_path):
        with open(meta_path, "r", encoding="utf-8") as mf:
            raw_meta = json.load(mf)

        if isinstance(raw_meta, dict):
            for mode_key, mode_info in raw_meta.items():
                l_path = os.path.join(BASE_DIR, mode_info.get("links_file", links_file))
                if not os.path.exists(l_path):
                    l_path = os.path.join(BASE_DIR, links_file)
                mode_links = load_all_online_links(l_path)

                weeks_list = []
                for w in mode_info.get("weeks", []):
                    f_path = os.path.join(BASE_DIR, w["file"])
                    if os.path.exists(f_path):
                        weeks_list.extend(extract_weeks_from_workbook(f_path, w["label"], mode_links, today))

                if weeks_list:
                    # Страховка: если ни одна неделя не помечена как текущая, выбираем первую
                    if not any(x["is_current"] for x in weeks_list):
                        weeks_list[0]["is_current"] = True
                    app_data[mode_key] = {"title": mode_info.get("title", mode_key), "weeks": weeks_list}

    if not app_data:
        sched_path = os.path.join(BASE_DIR, filename)
        l_path = os.path.join(BASE_DIR, links_file)
        if os.path.exists(sched_path):
            weeks_list = extract_weeks_from_workbook(sched_path, "📅 Текущая неделя", load_all_online_links(l_path), today)
            app_data["main"] = {"title": "🎓 Очное", "weeks": weeks_list}

    with open(template_path, "r", encoding="utf-8") as tf:
        html_content = tf.read()

    html_content = html_content.replace("__APP_DATA_JSON__", json.dumps(app_data, ensure_ascii=False))

    with open(output_path, "w", encoding="utf-8") as out:
        out.write(html_content)
    print(f"✅ Собрано потоков в календарь: {len(app_data)} -> {output_path}")

if __name__ == "__main__":
    generate_week_calendar("schedule.xlsx", "links.xlsx", "index.html")
