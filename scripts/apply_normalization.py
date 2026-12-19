import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import re
from collections import defaultdict
import datetime

from pathlib import Path
BASE_DIR = Path(__file__).resolve().parent.parent
SRC = str(BASE_DIR / 'data' / 'account_backup_original.xlsx')
DST = str(BASE_DIR / 'data' / 'account.xlsx')

def strip_code(s):
    return re.sub(r'^\[\d{4}-\d{5}\]\s*', '', s).strip()

def clean_s(s):
    s = s.strip().lower()
    s = s.replace('ё', 'е')
    s = s.replace('×', 'x').replace('*', 'x')
    # Only replace Cyrillic х with Latin x when used as dimension separator between digits or mm/m
    s = re.sub(r'(?<=\d)\s*х\s*(?=\d)', 'x', s)
    s = re.sub(r'(?<=м)\s*х\s*(?=\d)', 'x', s)
    s = re.sub(r'(?<=m)\s*х\s*(?=\d)', 'x', s)
    s = s.replace(',', '.')
    s = re.sub(r'\s+', ' ', s)
    return s

def normalize_s1(raw):
    if raw is None:
        return None
    s_raw = str(raw).strip()
    if s_raw == '' or s_raw == 'Дуня буня (315)':
        return None
    s = clean_s(s_raw)

    # --- Delivery ---
    if 'доставка' in s:
        return 'Доставка'

    # --- Tools that contain material keywords (must run BEFORE material rules) ---
    if 'пистолет' in s and 'дюбель' not in s:
        return 'Пистолет для пены / герметика'
    if 'валик' in s:
        if 'наливного пола' in s or '220' in s:
            return 'Валик для наливного пола 220мм'
        if 'набор' in s:
            return 'Валик 100мм набор'
        if '100' in s:
            return 'Валик 100мм'
        if '250' in s:
            return 'Валик 250мм'
        if '200' in s:
            return 'Валик 200мм'
        return 'Валик'
    if 'ванночка' in s:
        return 'Ванночка для валика'
    if 'насадка' in s or 'носадка' in s:
        if 'миксер' in s:
            return 'Миксер насадка'
        if 'липучка' in s or 'болгарки' in s:
            return 'Насадка липучка'
        if 'саморез' in s or 'стопр' in s or 'шуруповерт' in s or 'м8' in s:
            return 'Насадка для саморезов'
        return 'Насадка'
    if 'миксер' in s:
        return 'Миксер насадка'

    # --- Adhesives / Glues ---
    if 'вентум' in s and '507' in s:
        return 'Клей плиточный Ventum 507 (25кг)'
    if 'вентум' in s and '508' in s:
        return 'Клей плиточный Ventum 508 (25кг)'
    if 'вентум' in s and '514' in s:
        return 'Клей для газоблока Ventum 514 (25кг)'
    if s == 'ventum' or 'izostop' in s or 'гидроизоляция ventum' in s:
        return 'Гидроизоляция Ventum Izostop 520'
    if 'клей для газоблока' in s:
        return 'Клей для газоблока'
    if 'кафельный клей megamix' in s or 'клей плиточный' in s or 'клей кафельный усиленный' in s:
        return 'Клей плиточный'
    if 'клей майолика' in s:
        return 'Клей майолика'
    if 'клей обойный' in s:
        return 'Клей обойный'
    if 'клей пва' in s:
        return 'Клей ПВА'
    if 'akfix 705' in s or 'двухкомпонентный' in s:
        return 'Клей двухкомпонентный 705'
    if 'монтажный клей' in s or 'клей монтажный' in s:
        return 'Клей монтажный'

    # --- Cement (grouped to match mixed brands/grades across sheets) ---
    if 'цемент' in s:
        return 'Цемент'

    # --- Rotband / Fugen / Putty / Screed ---
    if 'ротбанд' in s or 'rotband' in s:
        if '50' in s and ('rotgyps' in s or 'megamix' in s):
            return 'Rotband 50 Rotgyps Megamix (25кг)'
        return 'Ротбанд Knauf (25кг)'
    if 'фуген' in s:
        return 'Фуген Knauf (25кг)'
    if 'фуга' in s:
        return 'Фуга'
    if 'наливной пол' in s:
        return 'Наливной пол (25кг)'
    if 'элерон 010' in s:
        return 'Наливной пол Eleron 010'
    if 'шпаклевка элерон 001' in s:
        return 'Шпаклевка Eleron 001'
    if 'шпаклевка элерон 01' in s:
        return 'Шпаклевка Eleron 01'
    if 'шпаклевка элерон 05' in s:
        return 'Шпаклевка Eleron 05'
    if 'шпаклевка 01' in s:
        return 'Шпаклевка внутренняя 01'
    if 'шпаклевка 05' in s:
        return 'Шпаклевка внутренняя 05'
    if 'шпаклевка внутренняя' in s or 'внутренняя шпаклёвка' in s or 'внутренняя шпаклевка' in s:
        return 'Шпаклевка внутренняя'
    if 'алебастр' in s:
        return 'Алебастр'
    if 'известь' in s:
        return 'Известь'
    if 'клинец' in s:
        return 'Клинец'
    if 'песок' in s:
        return 'Песок'
    if 'кирпич' in s:
        return 'Кирпич'

    # --- Drywall (GKL) ---
    if 'гипсокартон' in s or 'гипсакартон' in s:
        is_vlago = 'влаго' in s or 'гклв' in s
        is_pot = 'потолоч' in s or '9.5' in s
        if is_vlago and is_pot:
            return 'Гипсокартон влагостойкий потолочный 9.5мм'
        if is_vlago:
            return 'Гипсокартон влагостойкий стеновой 12.5мм'
        if is_pot:
            return 'Гипсокартон потолочный 9.5мм'
        return 'Гипсокартон стеновой 12.5мм'

    # --- Profiles ---
    if 'профиль' in s:
        if '40x40x2' in s:
            return 'Профиль металлический 40x40x2мм'
        if '100x50' in s:
            return 'Профиль J 100x50мм'
        if '75x50' in s:
            return 'Профиль J 75x50мм'
        if '75x40' in s:
            return 'Профиль U 75x40мм'
        if '60x27' in s or (' ж ' in f' {s} ' and '0.4' in s):
            return 'Профиль J 60x27мм'
        if '28x27' in s:
            return 'Профиль U 28x27мм'
        return 'Профиль ГКЛ'

    # --- Wood / Lumber / Reyka ---
    if 'рейка' in s:
        if '30x40' in s:
            return 'Рейка таврико 30x40мм'
        if '45x45' in s:
            return 'Рейка таврико 45x45мм'
        if '60x45' in s:
            return 'Рейка 60x45мм'
    if 'брусок 30x40' in s:
        return 'Рейка таврико 30x40мм'
    if 'брусок 45x45' in s:
        return 'Рейка таврико 45x45мм'
    if 'брус 15смx2.5см' in s:
        return 'Доска деревянная 150x25мм'
    if 'доска деревянная 100x100' in s:
        return 'Доска деревянная 100x100мм'
    if 'доска деревянная 100x50' in s:
        return 'Доска деревянная 100x50мм'
    if 'доска деревянная 150x50' in s:
        return 'Доска деревянная 150x50мм'
    if 'пиломатериалы' in s:
        return 'Пиломатериалы (м³)'
    if 'стропила' in s:
        return 'Стропила (м³)'

    # --- DSP / Fanera / OSB ---
    if '1830x2750' in s:
        return 'ДСП 1830x2750 (5м²)'
    if '1750x3500' in s:
        return 'ДСП 1750x3500 (6м²)'
    if 'фанера' in s and 'osb' in s:
        return 'Фанера OSB 9мм'
    if 'фанера' in s and 'ламинирован' in s:
        return 'Фанера ламинированная 18мм'

    # --- Insulation ---
    if 'пеноплекс 50' in s or 'пенопласт 5см' in s:
        return 'Пеноплекс / Пенопласт 50мм'
    if 'пеноплекс 30' in s:
        return 'Пеноплекс 30мм'
    if 'минвата' in s:
        if '12.69' in s or '12.7' in s:
            return 'Минвата плита 12.7м²'
        if '16.6' in s:
            return 'Минвата рулон 16.6м²'
        if '19.2' in s:
            return 'Минвата рулон 19.2м²'
        if 'фольг' in s:
            return 'Минвата с фольгой 50мм'
        return 'Минвата 50мм'
    if 'базальтовые плиты 50мм 80' in s:
        return 'Базальтовые плиты 50мм 80кг/м³'
    if 'базальтовые плиты 50мм' in s:
        return 'Базальтовые плиты 50мм 40кг/м³'
    if 'синтепон 2мм' in s:
        return 'Синтепон 2мм'
    if 'синтепон 5мм' in s:
        return 'Синтепон 5мм'

    # --- Nails ---
    if 'гвозд' in s and 'дюбель' not in s:
        m = re.search(r'(\d+)\s*(?:mm|мм)?', s)
        return f'Гвоздь {m.group(1)}мм' if m else 'Гвоздь'

    # --- Dowels & Anchors ---
    if 'дюбель' in s and 'пистолет' in s:
        m = re.search(r'(\d+)\s*мм', s)
        return f'Дюбель-гвоздь под пистолет {m.group(1)}мм' if m else 'Дюбель-гвоздь под пистолет'
    if 'дюбель' in s and 'бабоч' in s:
        return 'Дюбель-бабочка'
    if 'дюбель' in s and 'пробка' in s:
        if '8x50' in s:
            return 'Дюбель-пробка 8x50мм'
        return 'Дюбель-пробка'
    if 'дюбель' in s:
        for dim in ['6x40', '6x50', '6x60', '6x80', '8x60', '8x80']:
            if dim in s:
                return f'Дюбель-гвоздь {dim}мм'
        for ln in ['100', '70', '60', '50', '30']:
            if ln in s:
                return f'Дюбель-гвоздь {ln}мм'
        return 'Дюбель-гвоздь'
    if 'анкер' in s:
        if 'химич' in s:
            return 'Анкер химический'
        if 'клин' in s and '6x40' in s:
            return 'Анкер-клин 6x40мм'
        if '10x100' in s:
            return 'Анкер-болт 10x100мм'
        if '10x120' in s:
            return 'Анкер-болт 10x120мм'
        if '10x150' in s:
            return 'Анкер-болт 10x150мм'
        if '12x100' in s or 'м12x10' in s:
            return 'Анкер-болт 12x100мм'
        if '12x120' in s:
            return 'Анкер-болт 12x120мм'
        if '14-100' in s:
            return 'Анкер-болт 14x100мм'
        if '16x100' in s:
            return 'Анкер-болт 16x100мм'
        if '16x150' in s:
            return 'Анкер-болт 16x150мм'
        if '200x16' in s:
            return 'Анкер-болт 16x200мм'
        if '8x80' in s:
            return 'Анкер-болт 8x80мм'
        return 'Анкер-болт'

    # --- Screws (Samorez) ---
    if 'саморез' in s:
        if 'прессшайб' in s or 'по металлу' in s:
            if '4.2x16' in s:
                return 'Саморез по металлу 16мм'
            m = re.search(r'(\d+)\s*мм', s)
            return f'Саморез по металлу {m.group(1)}мм' if m else 'Саморез по металлу'
        if 'кровельн' in s:
            if '5см' in s:
                return 'Саморез кровельный 50мм'
            m = re.search(r'(\d+)\s*мм', s)
            return f'Саморез кровельный {m.group(1)}мм' if m else 'Саморез кровельный'
        if 'желтый' in s:
            if '5x50' in s:
                return 'Саморез желтый 5x50мм'
            if '6x70' in s:
                return 'Саморез желтый 70мм'
            if '6-60' in s:
                return 'Саморез желтый 6x60мм'
        if 'черный' in s or 'потайной' in s or s == 'саморез 30мм':
            m = re.search(r'(\d+)\s*мм', s)
            return f'Саморез черный {m.group(1)}мм' if m else 'Саморез черный'
        if 'оцинкован' in s:
            return 'Саморез оцинкованный 20мм'
        return 'Саморез'

    # --- Bolts, Nuts, Washers, Threaded rods, Tsanga ---
    if 'болт м12x80' in s:
        return 'Болт M12x80мм'
    if 'гайка' in s:
        m = re.search(r'м(\d+)', s)
        return f'Гайка M{m.group(1)}' if m else 'Гайка'
    if 'шайба' in s:
        m = re.search(r'м(\d+)', s)
        return f'Шайба M{m.group(1)}' if m else 'Шайба'
    if 'шпилька' in s:
        m = re.search(r'[mм](\d+)x(\d+)', s)
        return f'Шпилька M{m.group(1)}x{m.group(2)}мм' if m else 'Шпилька'
    if 'цанга' in s:
        m = re.search(r'м(\d+)', s)
        return f'Цанга M{m.group(1)}' if m else 'Цанга'

    # --- Sealants / Foam / Silicone ---
    if 'герметик' in s:
        if 'силикон' in s:
            return 'Герметик силиконовый'
        if 'полиуретан' in s:
            if 's752' in s or 'soma' in s:
                return 'Герметик полиуретановый Somafix'
            return 'Герметик полиуретановый Akfix'
        return 'Герметик'
    if 'пена' in s:
        if 'огнестойк' in s:
            return 'Пена огнестойкая'
        return 'Пена монтажная'

    # --- Primers / Paints / Enamel / Emulsol / Hydroizol ---
    if 'бетоноконтакт' in s or 'бетонокантак' in s:
        return 'Бетоноконтакт'
    if 'тифенгрунт' in s:
        return 'Грунтовка Tiefengrund (10кг)'
    if 'антипас' in s:
        return 'Грунтовка Антипас'
    if 'грунтовка акриловая' in s or 'грунтовка hayat' in s:
        return 'Грунтовка акриловая Megamix'
    if 'грунтовка' in s:
        return 'Грунтовка'
    if 'эмульсол' in s:
        return 'Эмульсол'
    if 'эмульсия' in s or 'краска водоэмульсионная' in s:
        if 'фасад' in s:
            return 'Краска водоэмульсионная фасадная'
        if 'черн' in s:
            return 'Краска водоэмульсионная черная'
        if 'hayat' in s:
            return 'Краска водоэмульсионная Hayat'
        return 'Краска водоэмульсионная'
    if 'краска аэрозольная' in s:
        return 'Краска аэрозольная'
    if 'краска' in s or 'эмаль' in s:
        if 'мокр' in s:
            return 'Эмаль мокрый асфальт'
        return 'Краска / Эмаль'
    if 'колер пуфамикс' in s:
        return 'Колер Pufamix'
    if s == 'лак':
        return 'Лак'
    if 'гидроизол 3мм' in s:
        return 'Гидроизол 3мм'
    if 'гидроизоляция' in s:
        return 'Гидроизоляция'
    if 'мастика битумная' in s:
        return 'Мастика битумная'
    if 'рубероид' in s:
        return 'Рубероид'
    if 'жидкое стекло' in s:
        return 'Жидкое стекло'

    # --- Films / Tapes / Mesh / Perfougol ---
    if 'изолента' in s:
        return 'Изолента'
    if 'пароизоляц' in s:
        return 'Пленка пароизоляционная'
    if 'пленка полиэтилен' in s:
        return 'Пленка полиэтиленовая'
    if 'перфоугол' in s:
        return 'Перфоугол'
    if 'маяк' in s:
        return 'Маяк 3м (6мм)'
    if 'серпянка' in s:
        return 'Серпянка'
    if 'лента бумажная' in s or 'лента армирующая' in s:
        return 'Лента бумажная / армирующая'
    if 'лента уплотнительная' in s:
        return 'Лента уплотнительная 50мм'
    if 'лента сигнальная' in s:
        return 'Лента сигнальная'
    if 'фум лента' in s:
        return 'Фум-лента'
    if 'скотч' in s or 'скот ' in s or 'скоч' in s:
        if 'прозрач' in s:
            return 'Скотч прозрачный'
        return 'Скотч малярный'
    if 'сетка дорожная 10x10 вр-1 d 3.0' in s or 'сетка дорожная 10x10 вр-1 d-3.0' in s:
        return 'Сетка дорожная ВР-1 d3.0мм'
    if 'сетка дорожная 10x10 вр-1 d-4.0' in s:
        return 'Сетка дорожная ВР-1 d4.0мм'
    if 'сетка кладка' in s:
        return 'Сетка кладочная ВР-1 d3.0мм'
    if 'сетка оградитель' in s:
        return 'Сетка оградительная (50м)'
    if 'сетка рабица' in s:
        return 'Сетка рабица'
    if 'арматура 14' in s:
        return 'Арматура 14мм'
    if 'арматура а400 10мм' in s:
        return 'Арматура 10мм'
    if 'уголок 50x50x5' in s:
        return 'Уголок металлический 50x50x5мм'
    if 'проволока вязальная 1.2' in s:
        return 'Проволока вязальная 1.2мм'
    if 'провол' in s and 'ф3' in s:
        return 'Проволока вязальная 3мм'
    if 'леска' in s or 'нить капроновая' in s:
        return 'Леска / нить капроновая'

    # --- Tools & Consumables ---
    if 'бур ' in s:
        m = re.search(r'(\d+)x(\d+)', s)
        return f'Бур {m.group(1)}x{m.group(2)}мм' if m else 'Бур'
    if 'сверло по керамике' in s:
        m = re.search(r'(\d+)', s)
        return f'Сверло по керамике {m.group(1)}мм' if m else 'Сверло по керамике'
    if 'сверло по металлу' in s:
        m = re.search(r'(\d+)', s)
        return f'Сверло по металлу {m.group(1)}мм' if m else 'Сверло по металлу'
    if 'сверло по дереву' in s:
        m = re.search(r'(\d+)', s)
        return f'Сверло по дереву {m.group(1)}мм' if m else 'Сверло по дереву'
    if 'диск алмазный по бетону' in s:
        m = re.search(r'(125|180|105)', s)
        return f'Диск алмазный по бетону {m.group(1)}мм' if m else 'Диск алмазный по бетону'
    if 'диск алмазный по керамике' in s:
        m = re.search(r'(125|180|105)', s)
        return f'Диск алмазный по керамике {m.group(1)}мм' if m else 'Диск алмазный по керамике'
    if 'диск отрезной' in s:
        m = re.search(r'(125|180)', s)
        return f'Диск отрезной {m.group(1)}мм' if m else 'Диск отрезной'
    if 'диск пильный' in s:
        m = re.search(r'(125|180)', s)
        return f'Диск пильный {m.group(1)}мм' if m else 'Диск пильный'
    if 'коронка алмазная' in s or 'каронка алмазная' in s:
        m = re.search(r'(\d+)', s)
        return f'Коронка алмазная {m.group(1)}мм' if m else 'Коронка алмазная'
    if 'черепаш' in s or 'черепах' in s:
        m = re.search(r'(50|100|300|500|1000)', s)
        return f'Черепашка алмазная #{m.group(1)}' if m else 'Черепашка алмазная'
    if 'ведро' in s:
        if '10' in s:
            return 'Ведро 10л'
        if '15' in s:
            return 'Ведро 15л'
        return 'Ведро 18-25л'
    if 'веник' in s:
        return 'Веник'
    if 'весы' in s:
        return 'Весы 40кг'
    if 'ветошь' in s or 'тряпка для пола' in s:
        return 'Ветошь / тряпка'
    if 'кисть' in s:
        m = re.search(r'(\d+)\s*мм', s)
        return f'Кисть {m.group(1)}мм' if m else 'Кисть'
    if 'макловица' in s:
        return 'Макловица'
    if 'шпатель' in s or 'шпатели' in s:
        if 'зубчат' in s:
            return 'Шпатель зубчатый 300мм'
        m = re.search(r'(\d+)\s*мм', s)
        return f'Шпатель {m.group(1)}мм' if m else 'Шпатель'
    if 'терка металлическая' in s:
        return 'Терка металлическая'
    if 'правил' in s:
        m = re.search(r'([12]\.?5?)\s*м', s)
        return f'Правило {m.group(1)}м' if m else 'Правило'
    if 'уровень' in s:
        return 'Уровень 1м'
    if 'лезви' in s:
        return 'Лезвия для ножа'
    if 'нож малярный' in s:
        return 'Нож малярный'
    if 'ножниц' in s and 'металл' in s:
        return 'Ножницы по металлу'
    if 'кусачка' in s:
        return 'Кусачки'
    if 'плоскогубцы' in s:
        return 'Плоскогубцы'
    if 'молоток' in s:
        return 'Молоток 1кг'
    if 'топор' in s:
        return 'Топор'
    if s == 'ключ':
        return 'Ключ'
    if 'черенок' in s:
        return 'Черенок для лопаты'
    if 'шкурка губковая' in s:
        return 'Шкурка губковая'
    if 'наждачная бумага' in s or 'шкурка' in s:
        return 'Шкурка / наждачная бумага'
    if 'перчатки х/б' in s:
        return 'Перчатки х/б'
    if 'зебра' in s:
        return 'Перчатки резиновые Зебра'
    if 'перчатки' in s:
        return 'Перчатки резиновые'
    if 'сапоги диэлект' in s:
        return 'Сапоги диэлектрические'
    if 'сапоги резин' in s:
        return 'Сапоги резиновые'
    if 'маска медицинская' in s:
        return 'Маска / респиратор'
    if 'маркер' in s:
        return 'Маркер'
    if 'марля' in s:
        return 'Марля'
    if 'мешок' in s:
        return 'Мешок пустой'
    if 'клин для плит' in s:
        return 'Клин для плитки'
    if 'зажим 1.4' in s:
        return 'Зажим для плитки 1.4мм'
    if 'аграф' in s:
        return 'Аграф'
    if 'поликор' in s:
        return 'Автошпаклевка Polikor'

    # --- Electrical ---
    if 'кабел' in s:
        if 'пвс' in s:
            m = re.search(r'(\d+x[\d.]+)', s)
            return f'Кабель ПВС {m.group(1)}' if m else 'Кабель ПВС'
        if 'пугнп' in s:
            m = re.search(r'(\d+x[\d.]+)', s)
            if m:
                spec = m.group(1).replace('.0', '')
                return f'Кабель ПУГНП {spec}'
            return 'Кабель ПУГНП'
    if 'автомат 1п 25а' in s:
        return 'Автомат 1P 25A'
    if 'розетка двойная наруж' in s:
        return 'Розетка двойная наружная'
    if 'розетка внутрен' in s:
        return 'Розетка внутренняя одинарная'
    if 'колодка' in s:
        return 'Колодка 3-местная'
    if 'вилка' in s:
        return 'Вилка электрическая'
    if 'прожектор' in s:
        return 'Прожектор 200W'
    if 'гофра 20мм' in s:
        return 'Гофра кабельная 20мм'
    if 'гофра ф25мм' in s:
        return 'Гофра кабельная 25мм'
    if 'гофра ф100мм' in s:
        return 'Гофра алюминиевая 100мм'
    if 'гофра для унитаза' in s:
        return 'Гофра для унитаза'
    if 'шит 8' in s or 'щит 8' in s:
        return 'Электрощит 8 мод.'
    if 'короб 10x10мм' in s:
        return 'Коробка распределительная 100x100мм'

    # --- Plumbing / Pipes ---
    if 'труба канализац' in s or 'канализационная труба' in s:
        m = re.search(r'(\d+)x(\d+)', s)
        if m:
            return f'Труба канализационная {m.group(1)}x{m.group(2)}мм'
        if '50/2м' in s:
            return 'Труба канализационная 50x2000мм'
    if 'труба ппр гвс ф90' in s:
        return 'Труба ППР ГВС 90мм'
    if 'труба pn-20 гвс диам 20' in s:
        return 'Труба ППР ГВС 20мм'
    if 'труба ппр хвс ф25' in s:
        return 'Труба ППР ХВС 25мм'
    if 'труба ппр хвс ф75' in s:
        return 'Труба ППР ХВС 75мм'
    if 'тройник 45' in s and '150x110' in s:
        return 'Тройник канализационный 150x110x150мм'
    if 'тройник 45' in s and '150x150' in s:
        return 'Тройник канализационный 150x150x150мм'
    if 'тройник диам 50' in s:
        return 'Тройник канализационный 50мм'
    if 'тройник стальной' in s:
        return 'Тройник латунный 15мм'
    if 'тройник ппр ф32' in s:
        return 'Тройник ППР 32мм'
    if 'полу отвод диам 50' in s or 'полуотвод диам 50' in s:
        return 'Полуотвод канализационный 50мм'
    if 'отвод диам 50' in s:
        return 'Отвод канализационный 50мм'
    if 'полуотвод ппр ф32' in s:
        return 'Полуотвод ППР 32мм'
    if 'отвод ппр ф32' in s:
        return 'Отвод ППР 32мм'
    if 'муфта ппр ф32' in s:
        return 'Муфта ППР 32мм'
    if 'переходник ппр ф32x20' in s:
        return 'Переходник ППР 32x20мм'
    if 'заглушка ппр ф20' in s:
        return 'Заглушка ППР 20мм'
    if 'клипса ппр ф32' in s:
        return 'Клипса ППР 32мм'
    if 'клипса ф20' in s or 'клипсы ø20' in s:
        return 'Клипса ППР 20мм'
    if 'адаптер н/р ф20' in s:
        return 'Адаптер ППР 20мм 1/2'
    if 'хомут' in s and '40-46' in s:
        return 'Хомут металлический 40мм'
    if 'кран отсекатель' in s:
        return 'Кран отсекатель'
    if 'кран шаравой ду-15' in s or 'кран шаровой' in s:
        return 'Кран шаровой 15мм'
    if 'механизм для унитаза' in s:
        return 'Механизм для унитаза'
    if 'сифон для раквины' in s:
        return 'Сифон для раковины'
    if 'смеситель для раковины' in s:
        return 'Смеситель для раковины'
    if 'шланг для душа' in s:
        return 'Шланг для душа'
    if 'шланг для смесителья 60' in s:
        return 'Шланг для смесителя 60см'
    if 'шланг для смесителья 80' in s:
        return 'Шланг для смесителя 80см'
    if 'вентилятор 20x20' in s:
        return 'Люк / Вентилятор 20x20см'
    if 'вентилятор 20x30' in s:
        return 'Люк / Вентилятор 20x30см'

    # --- Finishing / Decor ---
    if 'пластик белый' in s:
        return 'Пластик белый'
    if 'наконечник для пластика' in s or 'соединитель для пластика' in s:
        return 'Аксессуары для пластика'
    if 'линолеум' in s:
        return 'Линолеум'
    if 'плинтус' in s and 'аксессуар' not in s:
        return 'Плинтус'
    if 'аксессуары для плинтуса' in s:
        return 'Аксессуары для плинтуса'
    if 'порог для пола' in s:
        return 'Порог для пола'
    if 'тяга потолочный' in s:
        return 'Тяга потолочная'
    if 'уголок для кафель' in s:
        return 'Уголок для кафеля (никель)'
    if s == 'уголки':
        return 'Уголок для кафеля (золото)'
    if 'уголок мебельный' in s:
        return 'Уголок мебельный'
    if 'декор пласт' in s:
        return 'Декор пласт'

    return s_raw


def normalize_s2(raw):
    if raw is None:
        return None
    s_raw = str(raw).strip()
    if s_raw == '' or s_raw == '1078 ta qator':
        return None
    no_code = strip_code(s_raw)
    s = clean_s(no_code)

    # --- Rounding ---
    if 'yaxlitlash' in s:
        return 'Округление'

    # --- Delivery ---
    if 'delivery' in s or 'yetkazib berish' in s:
        return 'Доставка'

    # --- Tools before materials ---
    if 'pistolet' in s and 'dyubel' not in s:
        return 'Пистолет для пены / герметика'
    if 'chelak' in s:
        if '15l' in s:
            return 'Ведро 15л'
        if '18l' in s:
            return 'Ведро 18-25л'
        return 'Ведро 10л'
    if 'valik' in s:
        if 'nalivnoy pol' in s:
            return 'Валик для наливного пола 220мм'
        if 'nabor' in s:
            return 'Валик 100мм набор'
        if '100mm' in s:
            return 'Валик 100мм'
        if '250mm' in s:
            return 'Валик 250мм'
        return 'Валик'
    if 'vannochka' in s:
        return 'Ванночка для валика'
    if 'mikser nasadka' in s:
        return 'Миксер насадка'
    if 'durex (lipuchka)' in s:
        return 'Насадка липучка'
    if 'nasadka samorez' in s:
        return 'Насадка для саморезов'

    # --- Adhesives / Glues ---
    if 'kley kafelniy' in s:
        if '507' in s:
            return 'Клей плиточный Ventum 507 (25кг)'
        if '508' in s:
            return 'Клей плиточный Ventum 508 (25кг)'
        return 'Клей плиточный'
    if 'kley gazoblok' in s:
        if '514' in s:
            return 'Клей для газоблока Ventum 514 (25кг)'
        return 'Клей для газоблока'
    if 'izostop' in s:
        return 'Гидроизоляция Ventum Izostop 520'
    if 'kley oboyniy' in s:
        return 'Клей обойный'
    if 'kley pva' in s:
        return 'Клей ПВА'
    if 'kley mdf 705' in s:
        return 'Клей двухкомпонентный 705'
    if 'kley montajniy' in s:
        return 'Клей монтажный'

    # --- Cement ---
    if 'sement' in s:
        return 'Цемент'

    # --- Rotband / Fugen / Putty / Screed ---
    if 'rotband' in s:
        if 'rotgyps' in s or 'megamix' in s:
            return 'Rotband 50 Rotgyps Megamix (25кг)'
        return 'Ротбанд Knauf (25кг)'
    if 'fugen' in s:
        return 'Фуген Knauf (25кг)'
    if 'fuga' in s:
        return 'Фуга'
    if 'nalivnoy pol' in s:
        if '010' in s:
            return 'Наливной пол Eleron 010'
        return 'Наливной пол (25кг)'
    if 'shpaklevka vnutr 001' in s:
        return 'Шпаклевка Eleron 001'
    if 'shpaklevka vnutr 01' in s:
        return 'Шпаклевка Eleron 01'
    if 'shpaklevka vnutr 05' in s:
        return 'Шпаклевка Eleron 05'
    if 'shpaklyevka vnutr' in s:
        if '51(' in s or '602(' in s:
            return 'Шпаклевка внутренняя 01'
        if '52(' in s or '54(' in s:
            return 'Шпаклевка внутренняя 05'
        return 'Шпаклевка внутренняя'
    if 'avtoshpaklyevka polikor' in s:
        return 'Автошпаклевка Polikor'
    if 'alebaster' in s:
        return 'Алебастр'
    if 'ohak' in s:
        return 'Известь'
    if 'klines' in s:
        return 'Клинец'
    if 'qum ' in s:
        return 'Песок'
    if "g'isht" in s:
        return 'Кирпич'

    # --- Drywall (GKL) ---
    if 'gkl gipsokarton' in s:
        is_vlago = 'vlago' in s
        is_pot = 'potolok' in s or '9.5' in s
        if is_vlago and is_pot:
            return 'Гипсокартон влагостойкий потолочный 9.5мм'
        if is_vlago:
            return 'Гипсокартон влагостойкий стеновой 12.5мм'
        if is_pot:
            return 'Гипсокартон потолочный 9.5мм'
        return 'Гипсокартон стеновой 12.5мм'

    # --- Profiles ---
    if 'profil gkl' in s:
        if '100mmx50mm' in s:
            return 'Профиль J 100x50мм'
        if '75mmx50mm' in s:
            return 'Профиль J 75x50мм'
        if '75mmx40mm' in s:
            return 'Профиль U 75x40мм'
        if '60mmx27mm' in s:
            return 'Профиль J 60x27мм'
        if '28mmx27mm' in s:
            return 'Профиль U 28x27мм'
        if '100mmx40mm' in s:
            return 'Профиль U 100x40мм'
        return 'Профиль ГКЛ'
    if 'profil metall (40mmx40mmx2.0mm)' in s:
        return 'Профиль металлический 40x40x2мм'

    # --- Wood / Lumber / Reyka ---
    if 'reyka' in s:
        if '45mmx45mm' in s:
            return 'Рейка таврико 45x45мм'
        if '60mmx45mm' in s:
            return 'Рейка 60x45мм'
        if '3smx4sm' in s or '3x4' in s:
            return 'Рейка таврико 30x40мм'
    if 'taxta (brus m3)' in s:
        return 'Пиломатериалы (м³)'
    if 'taxta (brus)' in s:
        if '10smx10sm' in s:
            return 'Доска деревянная 100x100мм'
        if '10smx5sm' in s:
            return 'Доска деревянная 100x50мм'
        if '15smx2.5sm' in s:
            return 'Доска деревянная 150x25мм'
        if '8smx5.0sm' in s:
            return 'Доска деревянная 80x50мм'

    # --- DSP / Fanera / OSB ---
    if 'dsp 1830' in s:
        return 'ДСП 1830x2750 (5м²)'
    if 'dsp 1750' in s:
        return 'ДСП 1750x3500 (6м²)'
    if 'faner osb' in s:
        return 'Фанера OSB 9мм'
    if 'faner finskiy' in s:
        return 'Фанера ламинированная 18мм'

    # --- Insulation ---
    if 'teploizolyatsiya' in s or 'penoplast' in s:
        if '30mm' in s:
            return 'Пеноплекс 30мм'
        if '50mm' in s:
            return 'Пеноплекс / Пенопласт 50мм'
    if 'minvata' in s:
        if '12.7' in s:
            return 'Минвата плита 12.7м²'
        if '16.6' in s:
            return 'Минвата рулон 16.6м²'
        if '19.2' in s:
            return 'Минвата рулон 19.2м²'
        return 'Минвата 50мм'
    if 'bazalt' in s:
        if '80kg' in s:
            return 'Базальтовые плиты 50мм 80кг/м³'
        return 'Базальтовые плиты 50мм 40кг/м³'
    if 'sintefon' in s:
        if '2mm' in s:
            return 'Синтепон 2мм'
        return 'Синтепон 5мм'

    # --- Nails ---
    if s.startswith('mix (-)'):
        m = re.search(r'(\d+)mm', s)
        return f'Гвоздь {m.group(1)}мм' if m else 'Гвоздь'

    # --- Dowels & Anchors ---
    if 'dyubel mix pistolet' in s:
        if '27' in s:
            return 'Дюбель-гвоздь под пистолет 27мм'
        if '32' in s:
            return 'Дюбель-гвоздь под пистолет 32мм'
        if '42' in s:
            return 'Дюбель-гвоздь под пистолет 42мм'
    if 'dyubel mix' in s:
        m = re.search(r'(\d+)mm', s)
        return f'Дюбель-гвоздь {m.group(1)}мм' if m else 'Дюбель-гвоздь'
    if 'dubl samorez (gvozd)' in s:
        m = re.search(r'ø(\d+)mmx(\d+)mm', s)
        return f'Дюбель-гвоздь {m.group(1)}x{m.group(2)}мм' if m else 'Дюбель-гвоздь'
    if 'dubl plastmassa' in s:
        m = re.search(r'ø(\d+)mmx(\d+)mm', s)
        return f'Дюбель-пробка {m.group(1)}x{m.group(2)}мм' if m else 'Дюбель-пробка'
    if 'babochka' in s:
        return 'Дюбель-бабочка'
    if 'ximicheskiy anker' in s:
        return 'Анкер химический'
    if 'anker klin' in s:
        return 'Анкер-клин 6x40мм'
    if 'anker otvertka' in s:
        return 'Анкер-болт 10x150мм'
    if 'anker-bolt' in s:
        m = re.search(r'ø(\d+)mmx(\d+)mm', s)
        return f'Анкер-болт {m.group(1)}x{m.group(2)}мм' if m else 'Анкер-болт'

    # --- Screws (Samorez) ---
    if 'samorez' in s:
        if 'presshayba' in s:
            m = re.search(r'(\d+)mm', s)
            return f'Саморез по металлу {m.group(1)}мм' if m else 'Саморез по металлу'
        if 'krovelniy' in s:
            m = re.search(r'x(\d+)mm', s)
            return f'Саморез кровельный {m.group(1)}мм' if m else 'Саморез кровельный'
        if 'sariq taxta' in s:
            if '70mm' in s:
                return 'Саморез желтый 70мм'
            m = re.search(r'ø(\d+)mm. (\d+)mm', s)
            return f'Саморез желтый {m.group(1)}x{m.group(2)}мм' if m else 'Саморез желтый'
        if 'qora' in s:
            m = re.search(r'(\d+)mm', s)
            return f'Саморез черный {m.group(1)}мм' if m else 'Саморез черный'

    # --- Bolts, Nuts, Washers, Threaded rods, Tsanga ---
    if 'bolt rossiya (m12. 80mm)' in s:
        return 'Болт M12x80мм'
    if 'gayka' in s:
        m = re.search(r'm(\d+)', s)
        return f'Гайка M{m.group(1)}' if m else 'Гайка'
    if 'shayba' in s:
        m = re.search(r'm(\d+)', s)
        return f'Шайба M{m.group(1)}' if m else 'Шайба'
    if 'shpilka' in s:
        m = re.search(r'm(\d+)', s)
        return f'Шпилька M{m.group(1)}x1000мм' if m else 'Шпилька'
    if 'sanga' in s:
        m = re.search(r'm(\d+)', s)
        return f'Цанга M{m.group(1)}' if m else 'Цанга'

    # --- Sealants / Foam / Silicone ---
    if 'germetika' in s:
        if 'rangsiz' in s:
            return 'Герметик силиконовый'
        if 'kolbasniy' in s:
            if 'akfix' in s:
                return 'Герметик полиуретановый Akfix'
            if 'somafix' in s:
                return 'Герметик полиуретановый Somafix'
        return 'Герметик'
    if 'pena ' in s:
        if 'fire retardant' in s:
            return 'Пена огнестойкая'
        return 'Пена монтажная'

    # --- Primers / Paints / Enamel / Emulsol / Hydroizol ---
    if 'beton kontakt' in s:
        return 'Бетоноконтакт'
    if 'tifengrund' in s:
        return 'Грунтовка Tiefengrund (10кг)'
    if 'antipas' in s:
        return 'Грунтовка Антипас'
    if 'gruntovka akrilovaya' in s:
        return 'Грунтовка акриловая Megamix'
    if 'gruntovka' in s:
        return 'Грунтовка'
    if 'emulsol' in s:
        return 'Эмульсол'
    if 'emulsiya' in s:
        if 'fasad' in s:
            return 'Краска водоэмульсионная фасадная'
        if 'qora' in s:
            return 'Краска водоэмульсионная черная'
        if 'hayat' in s:
            return 'Краска водоэмульсионная Hayat'
        return 'Краска водоэмульсионная'
    if 'aerozol' in s:
        return 'Краска аэрозольная'
    if 'emal' in s:
        if 'mokriy' in s:
            return 'Эмаль мокрый асфальт'
        return 'Краска / Эмаль'
    if 'koler pufamix' in s:
        return 'Колер Pufamix'
    if 'lak yaxta' in s:
        return 'Лак'
    if 'gidroizol ' in s:
        return 'Гидроизол 3мм'
    if 'gidroizolyatsiya' in s:
        return 'Гидроизоляция'
    if 'jidkoye steklo' in s:
        return 'Жидкое стекло'

    # --- Films / Tapes / Mesh / Perfougol ---
    if 'izolenta' in s:
        return 'Изолента'
    if 'plenka polietilen' in s:
        return 'Пленка полиэтиленовая'
    if 'perfaugol' in s:
        return 'Перфоугол'
    if 'mayak' in s:
        return 'Маяк 3м (6мм)'
    if 'serpyanka' in s:
        return 'Серпянка'
    if 'lenta jigarrang' in s or 'lenta stik' in s:
        return 'Лента бумажная / армирующая'
    if 'lenta 52mm' in s:
        return 'Лента уплотнительная 50мм'
    if 'fum lenta' in s:
        return 'Фум-лента'
    if 'skotch' in s or '....... (40m)' in s:
        if 'enli (-)' in s:
            return 'Скотч прозрачный'
        return 'Скотч малярный'
    if 'setka kladka' in s:
        return 'Сетка кладочная ВР-1 d3.0мм'
    if 'armatura' in s:
        if '14mm' in s:
            return 'Арматура 14мм'
        if '10mm' in s:
            return 'Арматура 10мм'
    if 'ugolok metall' in s:
        return 'Уголок металлический 50x50x5мм'
    if 'sim (provoloka)' in s:
        return 'Проволока вязальная 1.2мм'
    if 'leska' in s or 'ip (nitka)' in s:
        return 'Леска / нить капроновая'

    # --- Tools & Consumables ---
    if 'bur sds' in s:
        m = re.search(r'ø(\d+)mmx(\d+)mm', s)
        return f'Бур {m.group(1)}x{m.group(2)}мм' if m else 'Бур'
    if 'sverlo nayza' in s:
        m = re.search(r'ø(\d+)mm', s)
        return f'Сверло по керамике {m.group(1)}мм' if m else 'Сверло по керамике'
    if 'sverlo po metallu' in s:
        m = re.search(r'(\d+)mm', s)
        return f'Сверло по металлу {m.group(1)}мм' if m else 'Сверло по металлу'
    if 'sverlo taxta' in s:
        m = re.search(r'ø(\d+)mm', s)
        return f'Сверло по дереву {m.group(1)}мм' if m else 'Сверло по дереву'
    if 'disk almazniy gulli' in s:
        if '125' in s:
            return 'Диск алмазный по керамике 125мм'
        if '105' in s:
            return 'Диск алмазный по керамике 105мм'
    if 'disk almazniy ochiq' in s:
        return 'Диск алмазный по бетону 180мм'
    if 'disk otreznoy' in s:
        if '125' in s:
            return 'Диск отрезной 125мм'
        if '180' in s:
            return 'Диск отрезной 180мм'
    if 'disk taxta' in s:
        if '180' in s:
            return 'Диск алмазный по керамике 180мм'
        if '125' in s:
            return 'Диск пильный 125мм'
        return 'Диск по дереву 110мм'
    if 'koronka almaznaya' in s:
        m = re.search(r'ø(\d+)mm', s)
        if m and m.group(1) == '75':
            return 'Коронка алмазная 70мм'
        return f'Коронка алмазная {m.group(1)}мм' if m else 'Коронка алмазная'
    if 'cherepaxa' in s:
        m = re.search(r'#(\d+)', s)
        return f'Черепашка алмазная #{m.group(1)}' if m else 'Черепашка алмазная'
    if 'chelak' in s:
        if '15l' in s:
            return 'Ведро 15л'
        if '18l' in s:
            return 'Ведро 18-25л'
        return 'Ведро 10л'
    if 'supurgi' in s:
        return 'Веник'
    if 'tarozi' in s:
        return 'Весы 40кг'
    if 'pol latta' in s:
        return 'Ветошь / тряпка'
    if 'kist ' in s:
        m = re.search(r'(\d+)mm', s)
        return f'Кисть {m.group(1)}мм' if m else 'Кисть'
    if 'maklavitsa' in s:
        return 'Макловица'
    if 'shpatel' in s:
        if 'taroq' in s:
            return 'Шпатель зубчатый 300мм'
        m = re.search(r'(\d+)mm', s)
        return f'Шпатель {m.group(1)}мм' if m else 'Шпатель'
    if 'andava temir' in s:
        return 'Терка металлическая'
    if 'pravilo' in s:
        m = re.search(r'\(([12]\.?5?)m\)', s)
        return f'Правило {m.group(1)}м' if m else 'Правило'
    if 'uroven' in s:
        return 'Уровень 1м'
    if 'lezviya' in s:
        return 'Лезвия для ножа'
    if 'pichoq' in s:
        return 'Нож малярный'
    if 'tunika qaychi' in s:
        return 'Ножницы по металлу'
    if 'kusachka' in s:
        return 'Кусачки'
    if 'ploskogubsi' in s:
        return 'Плоскогубцы'
    if "bolg'a" in s:
        return 'Молоток 1кг'
    if 'bolta' in s:
        return 'Топор'
    if 'klyuch mers' in s:
        return 'Ключ'
    if 'dasta (lopata)' in s:
        return 'Черенок для лопаты'
    if 'shkurka gubka' in s:
        return 'Шкурка губковая'
    if 'shkurka' in s:
        return 'Шкурка / наждачная бумага'
    if 'perchatka x/b' in s:
        return 'Перчатки х/б'
    if 'perchatka rezina zebra' in s:
        return 'Перчатки резиновые Зебра'
    if 'perchatka rezina' in s:
        return 'Перчатки резиновые'
    if 'maska raspirator' in s:
        return 'Маска / респиратор'
    if 'marker' in s:
        return 'Маркер'
    if 'marli' in s:
        return 'Марля'
    if 'qop pustoy' in s:
        return 'Мешок пустой'
    if 'kafel klin' in s:
        return 'Клин для плитки'
    if 'kafel zajim' in s:
        return 'Зажим для плитки 1.4мм'
    if 'agraf' in s:
        return 'Аграф'

    # --- Electrical ---
    if 'kabel pvs' in s:
        m = re.search(r'(\d+x[\d.]+)', s)
        return f'Кабель ПВС {m.group(1)}' if m else 'Кабель ПВС'
    if 'kabel pugnp' in s:
        m = re.search(r'(\d+x[\d.]+)', s)
        if m:
            spec = m.group(1).replace('.0', '')
            return f'Кабель ПУГНП {spec}'
        return 'Кабель ПУГНП'
    if 'avtomat' in s:
        if '25a' in s:
            return 'Автомат 1P 25A'
        if '40a' in s:
            return 'Автомат 1P 40A'
    if 'rozetka 2-talik' in s:
        return 'Розетка двойная наружная'
    if 'rozetka vnutr' in s:
        return 'Розетка внутренняя одинарная'
    if 'kolodka' in s:
        return 'Колодка 3-местная'
    if 'vilka' in s:
        return 'Вилка электрическая'
    if 'projektor' in s:
        return 'Прожектор 200W'
    if 'gofra kabelniy' in s:
        if '25mm' in s:
            return 'Гофра кабельная 25мм'
        return 'Гофра кабельная 20мм'
    if 'gofra alyumin' in s:
        return 'Гофра алюминиевая 100мм'
    if 'gofra unitaz' in s:
        return 'Гофра для унитаза'
    if 'elektr shit' in s:
        if '8"' in s:
            return 'Электрощит 8 мод.'
        return 'Электрощит 4 мод.'
    if 'elektr korobka 100x100' in s:
        return 'Коробка распределительная 100x100мм'

    # --- Plumbing / Pipes ---
    if 'truba kanalizatsionniy' in s:
        m = re.search(r'ø(\d+)mm-(\d+)m', s)
        if m:
            return f'Труба канализационная {m.group(1)}x{int(m.group(2))*1000}мм'
    if 'truba gvs' in s:
        m = re.search(r'ø(\d+)mm', s)
        return f'Труба ППР ГВС {m.group(1)}мм' if m else 'Труба ППР ГВС'
    if 'truba xvs' in s:
        m = re.search(r'ø(\d+)mm', s)
        return f'Труба ППР ХВС {m.group(1)}мм' if m else 'Труба ППР ХВС'
    if 'troynik 90° kanalizatsionniy' in s:
        if '150mm-ø110mm' in s:
            return 'Тройник канализационный 150x110x150мм'
        if '50mm' in s:
            return 'Тройник канализационный 50мм'
    if 'troynik metall latunniy' in s:
        return 'Тройник латунный 15мм'
    if 'troynik ppr' in s:
        m = re.search(r'ø(\d+)mm', s)
        return f'Тройник ППР {m.group(1)}мм' if m else 'Тройник ППР'
    if 'otvod 90° kanalizatsionniy' in s:
        return 'Отвод канализационный 50мм'
    if 'poluotvod 45° kanalizatsionniy' in s:
        return 'Полуотвод канализационный 50мм'
    if 'otvod 90° ppr' in s:
        m = re.search(r'ø(\d+)mm', s)
        return f'Отвод ППР {m.group(1)}мм' if m else 'Отвод ППР'
    if 'poluotvod 45° ppr' in s:
        m = re.search(r'ø(\d+)mm', s)
        return f'Полуотвод ППР {m.group(1)}мм' if m else 'Полуотвод ППР'
    if 'mufta ppr' in s:
        m = re.search(r'ø(\d+)mm', s)
        return f'Муфта ППР {m.group(1)}мм' if m else 'Муфта ППР'
    if 'perexodnik ppr' in s:
        return 'Переходник ППР 32x20мм'
    if 'zaglushka ppr' in s:
        return 'Заглушка ППР 20мм'
    if 'klipsa ppr' in s:
        m = re.search(r'ø(\d+)mm', s)
        return f'Клипса ППР {m.group(1)}мм' if m else 'Клипса ППР'
    if 'adapter ppr' in s:
        return 'Адаптер ППР 20мм 1/2'
    if 'xomut trubniy' in s:
        return 'Хомут металлический 40мм'
    if 'otsekatel kran' in s:
        return 'Кран отсекатель'
    if 'kran sharavoy' in s or 'kran sharovoy' in s:
        m = re.search(r'ø(\d+)mm', s)
        return f'Кран шаровой {m.group(1)}мм' if m else 'Кран шаровой'
    if 'chashagen bachok' in s:
        return 'Механизм для унитаза'
    if 'sifon' in s:
        return 'Сифон для раковины'
    if 'smesitel' in s:
        return 'Смеситель для раковины'
    if 'shlang bachok' in s:
        return 'Шланг для душа'
    if 'shlang smesitel' in s:
        m = re.search(r'(\d+)sm', s)
        return f'Шланг для смесителя {m.group(1)}см' if m else 'Шланг для смесителя'
    if 'lyuk plastmassa' in s:
        if '20smx30sm' in s:
            return 'Люк / Вентилятор 20x30см'
        return 'Люк / Вентилятор 20x20см'

    # --- Finishing / Decor ---
    if 'plastik oddiy' in s:
        return 'Пластик белый'
    if 'nakonechnik (plastik)' in s:
        return 'Аксессуары для пластика'
    if 'linoleum' in s:
        return 'Линолеум'
    if 'plintus zapchast' in s:
        return 'Аксессуары для плинтуса'
    if 'plintus ' in s:
        return 'Плинтус'
    if 'porog pryamoy' in s:
        return 'Порог для пола'
    if 'tyaga potolochniy' in s:
        return 'Тяга потолочная'
    if 'ugol kafelniy' in s:
        if 'nikel' in s:
            return 'Уголок для кафеля (никель)'
        return 'Уголок для кафеля (золото)'
    if 'ugol mebelniy' in s:
        return 'Уголок мебельный'
    if 'dekor plast' in s:
        return 'Декор пласт'

    return no_code


def main():
    wb = openpyxl.load_workbook(SRC)
    s1 = wb['Sheet1']
    s2 = wb['Sheet2']

    s1_names_set = set()
    s2_names_set = set()
    s1_rows_count = 0
    s2_rows_count = 0

    for r in range(2, s1.max_row + 1):
        val = s1.cell(r, 1).value
        norm = normalize_s1(val)
        s1.cell(r, 2).value = norm
        if norm is not None:
            s1_names_set.add(norm)
            s1_rows_count += 1

    for r in range(2, s2.max_row + 1):
        val = s2.cell(r, 8).value
        norm = normalize_s2(val)
        s2.cell(r, 9).value = norm
        if norm is not None:
            s2_names_set.add(norm)
            s2_rows_count += 1

    def to_float(v):
        if isinstance(v, (int, float)):
            return float(v)
        return 0.0

    # Compute Mar-Oct coverage stats
    s1_mar_oct_tot = 0.0
    s1_mar_oct_matched = 0.0
    for r in range(2, s1.max_row + 1):
        norm = s1.cell(r, 2).value
        if norm is None:
            continue
        dt = s1.cell(r, 8).value
        m = str(dt)[:7] if dt else ''
        if '2026-03' <= m <= '2026-10':
            tot = to_float(s1.cell(r, 6).value)
            s1_mar_oct_tot += tot
            if norm in s2_names_set:
                s1_mar_oct_matched += tot

    s2_tot = 0.0
    s2_matched = 0.0
    for r in range(2, s2.max_row + 1):
        norm = s2.cell(r, 9).value
        if norm is None:
            continue
        tot = to_float(s2.cell(r, 14).value)
        s2_tot += tot
        if norm in s1_names_set:
            s2_matched += tot

    # Create Reconciliation sheet with live Excel formulas
    if 'Reconciliation' in wb.sheetnames:
        del wb['Reconciliation']
    ws = wb.create_sheet('Reconciliation')

    all_names = sorted(s1_names_set | s2_names_set)
    # Build sort order: matched first (descending S2 amount), then only S1, then only S2
    s2_amt_py = defaultdict(float)
    s1_amt_py = defaultdict(float)
    for r in range(2, s1.max_row + 1):
        n = s1.cell(r, 2).value
        if n:
            s1_amt_py[n] += to_float(s1.cell(r, 6).value)
    for r in range(2, s2.max_row + 1):
        n = s2.cell(r, 9).value
        if n:
            s2_amt_py[n] += to_float(s2.cell(r, 14).value)

    def sort_key(n):
        in1 = n in s1_names_set
        in2 = n in s2_names_set
        grp = 0 if (in1 and in2) else (1 if in2 else 2)
        return (grp, -abs(s2_amt_py[n]), -abs(s1_amt_py[n]), n)

    all_names.sort(key=sort_key)

    headers = [
        'normalized_name',
        'Status',
        'Sheet1 Qty (All)',
        'Sheet1 Total (All)',
        'Sheet1 Total (Mar-Oct 2026)',
        'Sheet2 Qty',
        'Sheet2 Total',
        'Diff (S1 Mar-Oct - S2)',
        'Diff %',
        'S1 Rows',
        'S2 Rows'
    ]

    hdr_fill = PatternFill('solid', fgColor='1B365D')
    hdr_font = Font(color='FFFFFF', bold=True, size=10)
    ok_fill = PatternFill('solid', fgColor='E8F5E9')
    s1_fill = PatternFill('solid', fgColor='FFF8E1')
    s2_fill = PatternFill('solid', fgColor='FCE4EC')
    thin = Side(style='thin', color='D0D7DE')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 28

    # Dynamic last rows
    s1_last = s1.max_row
    s2_last = s2.max_row

    for idx, name in enumerate(all_names, start=2):
        ws.cell(idx, 1, name)
        # Status formula using COUNTIF (VLOOKUP-equivalent check)
        ws.cell(idx, 2, f'=IF(AND(J{idx}>0,K{idx}>0),"Matched",IF(J{idx}>0,"Sheet1 Only","Sheet2 Only"))')
        ws.cell(idx, 3, f'=SUMIF(Sheet1!$B$2:$B${s1_last},A{idx},Sheet1!$D$2:$D${s1_last})')
        ws.cell(idx, 4, f'=SUMIF(Sheet1!$B$2:$B${s1_last},A{idx},Sheet1!$F$2:$F${s1_last})')
        ws.cell(idx, 5, f'=SUMIFS(Sheet1!$F$2:$F${s1_last},Sheet1!$B$2:$B${s1_last},A{idx},Sheet1!$H$2:$H${s1_last},">=2026-03-01",Sheet1!$H$2:$H${s1_last},"<=2026-10-31")')
        ws.cell(idx, 6, f'=SUMIF(Sheet2!$I$2:$I${s2_last},A{idx},Sheet2!$K$2:$K${s2_last})')
        ws.cell(idx, 7, f'=SUMIF(Sheet2!$I$2:$I${s2_last},A{idx},Sheet2!$N$2:$N${s2_last})')
        ws.cell(idx, 8, f'=E{idx}-G{idx}')
        ws.cell(idx, 9, f'=IF(G{idx}=0,"",H{idx}/G{idx})')
        ws.cell(idx, 10, f'=COUNTIF(Sheet1!$B$2:$B${s1_last},A{idx})')
        ws.cell(idx, 11, f'=COUNTIF(Sheet2!$I$2:$I${s2_last},A{idx})')

        in1 = name in s1_names_set
        in2 = name in s2_names_set
        fill = ok_fill if (in1 and in2) else (s2_fill if in2 else s1_fill)
        for c in range(1, 12):
            cell = ws.cell(idx, c)
            cell.border = border
            if c == 2:
                cell.fill = fill
                cell.alignment = Alignment(horizontal='center')
            if c in (3, 6):
                cell.number_format = '#,##0.00'
            elif c in (4, 5, 7, 8):
                cell.number_format = '#,##0.00;-#,##0.00;0.00'
            elif c == 9:
                cell.number_format = '0.0%'
            elif c in (10, 11):
                cell.number_format = '#,##0'

    # Total row
    tot_r = len(all_names) + 2
    ws.cell(tot_r, 1, 'TOTAL').font = Font(bold=True)
    ws.cell(tot_r, 2, f'=COUNTIF(B2:B{tot_r-1},"Matched")&" matched"').font = Font(bold=True)
    for c in (3, 4, 5, 6, 7, 8, 10, 11):
        col = get_column_letter(c)
        cell = ws.cell(tot_r, c, f'=SUM({col}2:{col}{tot_r-1})')
        cell.font = Font(bold=True)
        cell.number_format = '#,##0' if c in (10, 11) else '#,##0.00;-#,##0.00;0.00'
    ws.cell(tot_r, 9, f'=IF(G{tot_r}=0,"",H{tot_r}/G{tot_r})').number_format = '0.0%'
    ws.cell(tot_r, 9).font = Font(bold=True)
    tot_fill = PatternFill('solid', fgColor='E9ECEF')
    for c in range(1, 12):
        ws.cell(tot_r, c).fill = tot_fill
        ws.cell(tot_r, c).border = border

    # Column widths & freeze panes
    widths = [42, 16, 15, 18, 22, 15, 18, 20, 10, 9, 9]
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = 'B2'
    ws.auto_filter.ref = f'A1:K{tot_r-1}'

    # Adjust normalized_name column widths in Sheet1 & Sheet2
    s1.column_dimensions['B'].width = 40
    s2.column_dimensions['I'].width = 40

    wb.save(DST)

    common = s1_names_set & s2_names_set
    print(f'Saved {DST}')
    print(f'Sheet1 populated rows: {s1_rows_count}, unique normalized names: {len(s1_names_set)}')
    print(f'Sheet2 populated rows: {s2_rows_count}, unique normalized names: {len(s2_names_set)}')
    print(f'Common normalized names: {len(common)}')
    print(f'  Sheet1 Mar-Oct matched value: {s1_mar_oct_matched:,.0f} / {s1_mar_oct_tot:,.0f} ({s1_mar_oct_matched/s1_mar_oct_tot*100:.1f}%)')
    print(f'  Sheet2 matched value:         {s2_matched:,.0f} / {s2_tot:,.0f} ({s2_matched/s2_tot*100:.1f}%)')
    print(f'  Only in S2 count: {len(s2_names_set - s1_names_set)}')
    print(f'  Only in S1 count: {len(s1_names_set - s2_names_set)}')


if __name__ == '__main__':
    main()
